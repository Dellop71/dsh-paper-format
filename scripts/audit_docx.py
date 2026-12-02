#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
audit_docx.py —— 论文排版一次性审计

只做一件事：把 docx 读一遍，按六项清单（页眉页脚 / 题目标题 / 摘要关键词 /
正文文字 / 正文图表 / 参考文献）报出「现状 + 不一致处」，一次给全。

设计原则：不边查边改。审计只读不写，输出一份清单交给后续统一修改。

用法：
    python audit_docx.py <file.docx> [--json]

依赖：python-docx（DSH 运行时自带）
"""
import json
import re
import sys
from collections import Counter

try:
    from docx import Document
    from docx.shared import Pt
except ImportError:  # pragma: no cover
    print(json.dumps({"error": "缺少 python-docx"}, ensure_ascii=False))
    sys.exit(2)


# ---------- 工具 ----------

def emu_to_pt(v):
    if v is None:
        return None
    try:
        return round(v.pt, 1)
    except AttributeError:
        return round(v / 12700, 1)


def first_line_chars(p):
    """读取 w:ind/@w:firstLineChars（单位：1/100 字符）"""
    pPr = p._p.pPr
    if pPr is None:
        return None
    ind = pPr.find('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}ind')
    if ind is None:
        return None
    v = ind.get('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}firstLineChars')
    if v is None:
        return None
    try:
        return int(v) / 100.0
    except ValueError:
        return None


def indent_chars(p, font_pt=None):
    """首行缩进折算成字符：优先 firstLineChars，否则 磅值 / 字号"""
    v = first_line_chars(p)
    if v is not None:
        return round(v, 2)
    pt = emu_to_pt(p.paragraph_format.first_line_indent)
    if pt is None:
        return 0.0
    size = font_pt or para_font_size(p) or 12.0
    return round(pt / size, 2)


def has_seq_field(p):
    """段落里是否含 SEQ 域（Word 的「插入题注」）"""
    xml = p._p.xml
    return 'instrText' in xml and 'SEQ' in xml.upper()


def east_asian_font(run):
    rPr = run._element.rPr
    if rPr is None:
        return None
    fonts = rPr.find('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}rFonts')
    if fonts is None:
        return None
    return fonts.get('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}eastAsia')


def para_font_size(p):
    for r in p.runs:
        if r.font.size:
            return emu_to_pt(r.font.size)
    return None


def is_caption(text):
    return bool(re.match(r'^\s*(图|表|Fig\.?|Table)\s*\d', text.strip()))


def is_heading_style(p):
    name = (p.style.name or '') if p.style is not None else ''
    return name.lower().startswith('heading') or name in ('标题 1', '标题 2', '标题 3')


def short(t, n=24):
    t = re.sub(r'\s+', ' ', t).strip()
    return t if len(t) <= n else t[:n] + '…'


# ---------- 六项检查 ----------

def check_header_footer(doc):
    secs = doc.sections
    hdr, ftr, page_field = [], [], False
    for s in secs:
        ht = ' / '.join(p.text.strip() for p in s.header.paragraphs if p.text.strip())
        ft = ' / '.join(p.text.strip() for p in s.footer.paragraphs if p.text.strip())
        hdr.append(ht or '（空）')
        ftr.append(ft or '（空）')
        for p in list(s.header.paragraphs) + list(s.footer.paragraphs):
            if 'PAGE' in p._p.xml.upper():
                page_field = True
    return {
        '节数': len(secs),
        '页眉': hdr,
        '页脚': ftr,
        '页码域': '有' if page_field else '无',
        '问题': ([] if page_field else ['页脚未使用页码域（PAGE）'])
        + (['页眉为空'] if all(h == '（空）' for h in hdr) else []),
    }


def check_headings(doc):
    styles = Counter()
    fake = []
    for p in doc.paragraphs:
        t = p.text.strip()
        if not t:
            continue
        if is_heading_style(p):
            styles[p.style.name] += 1
        elif len(t) <= 30 and not re.search(r'[。；]', t):
            # 无标题样式但看起来像标题：加粗且字号偏大
            sizes = [emu_to_pt(r.font.size) for r in p.runs if r.font.size]
            bold = any(r.bold for r in p.runs)
            if bold and sizes and max(sizes) >= 12:
                fake.append(short(t))
    return {
        '标题样式': dict(styles) or '未使用标题样式',
        '疑似手打标题': fake[:5],
        '问题': (['有 %d 处疑似手打标题，未使用标题样式' % len(fake)] if fake else [])
        + (['全文未使用标题样式'] if not styles else []),
    }


def check_abstract(doc):
    found = []
    for i, p in enumerate(doc.paragraphs):
        t = p.text.strip()
        if re.match(r'^(摘\s*要|Abstract|关键词|Key\s*words)', t, re.I):
            found.append({
                '位置': i,
                '开头': short(t, 30),
                '样式': p.style.name if p.style is not None else '',
                '字号': para_font_size(p),
                '首行缩进(字符)': indent_chars(p),
            })
    labels = [f['开头'] for f in found]
    miss = [x for x in ['摘要', '关键词'] if not any(x in l for l in labels)]
    return {
        '找到': [f"{f['开头']}（{f['样式'] or '正文'}，{f['字号'] or '默认'} 磅，缩进 {f['首行缩进(字符)']} 字符）" for f in found],
        '问题': (['缺少：' + '、'.join(miss)] if miss else []),
    }


def check_body(doc):
    rows = []
    for i, p in enumerate(doc.paragraphs):
        t = p.text.strip()
        if not t or is_caption(t) or is_heading_style(p):
            continue
        if re.match(r'^(摘\s*要|Abstract|关键词|Key\s*words|参考文献|References)', t, re.I):
            continue
        size = para_font_size(p)
        rows.append({
            '位置': i,
            '首行缩进(字符)': indent_chars(p, size),
            '首行缩进(磅)': emu_to_pt(p.paragraph_format.first_line_indent),
            '行距': p.paragraph_format.line_spacing,
            '字号': size,
            '中文字体': next((east_asian_font(r) for r in p.runs if east_asian_font(r)), None),
        })
    if not rows:
        return {'段落数': 0, '问题': ['未识别到正文段落']}

    indent = Counter(r['首行缩进(字符)'] for r in rows)
    major_indent = indent.most_common(1)[0][0]
    outliers = [r for r in rows if r['首行缩进(字符)'] != major_indent]

    size = Counter(r['字号'] for r in rows if r['字号'])
    major_size = size.most_common(1)[0][0] if size else None
    size_out = [r for r in rows if r['字号'] and r['字号'] != major_size]

    return {
        '段落数': len(rows),
        '首行缩进分布': {str(k): v for k, v in indent.items()},
        '主流首行缩进(字符)': major_indent,
        '缩进异常段落': [{'位置': r['位置'], '缩进': r['首行缩进(字符)']} for r in outliers[:10]],
        '主流字号': major_size,
        '字号异常段落': [{'位置': r['位置'], '字号': r['字号']} for r in size_out[:10]],
        '问题': ([f'{len(outliers)} 段首行缩进与主流值（{major_indent} 字符）不一致'] if outliers else [])
        + ([f'{len(size_out)} 段字号与主流值（{major_size} 磅）不一致'] if size_out else []),
    }


def check_figures(doc):
    caps = []
    for i, p in enumerate(doc.paragraphs):
        t = p.text.strip()
        if is_caption(t):
            caps.append({
                '位置': i,
                '题注': short(t, 28),
                'SEQ域': '有' if has_seq_field(p) else '无',
                '首行缩进(字符)': indent_chars(p),
                '对齐': str(p.alignment) if p.alignment is not None else '默认',
            })
    imgs = len(doc.inline_shapes)
    no_seq = [c for c in caps if c['SEQ域'] == '无']
    indented = [c for c in caps if c['首行缩进(字符)'] not in (None, 0)]
    return {
        '图片数': imgs,
        '题注数': len(caps),
        '题注明细': caps[:10],
        '问题': ([f'{len(no_seq)} 条题注是手打的，未用「插入题注」（无 SEQ 域）'] if no_seq else [])
        + ([f'{len(indented)} 条题注有首行缩进，应取消'] if indented else [])
        + (['有图片但没有题注'] if imgs and not caps else []),
    }


def check_references(doc):
    start = None
    for i, p in enumerate(doc.paragraphs):
        if re.match(r'^\s*(参考文献|References)\s*$', p.text.strip(), re.I):
            start = i
            break
    if start is None:
        return {'状态': '未找到「参考文献」标题', '问题': ['缺少参考文献部分']}
    refs = []
    for p in doc.paragraphs[start + 1:]:
        t = p.text.strip()
        if not t:
            continue
        if is_heading_style(p):
            break
        refs.append(p)
    numbered = sum(1 for p in refs if re.match(r'^\s*[\[\(]?\d+[\]\)\.、]', p.text.strip()))
    hanging = sum(
        1
        for p in refs
        if (p.paragraph_format.first_line_indent or 0) < 0
        or (p.paragraph_format.left_indent or 0) > 0
    )
    return {
        '条目数': len(refs),
        '带序号': numbered,
        '悬挂缩进': hanging,
        '问题': ([f'{len(refs) - numbered} 条无编号'] if refs and numbered < len(refs) else [])
        + ([f'{len(refs) - hanging} 条未设悬挂缩进'] if refs and hanging < len(refs) else []),
    }


def main():
    if len(sys.argv) < 2:
        print('用法：python audit_docx.py <file.docx> [--json]')
        sys.exit(2)
    path = sys.argv[1]
    as_json = '--json' in sys.argv

    doc = Document(path)
    report = {
        '文件': path,
        '1_页眉页脚': check_header_footer(doc),
        '2_题目标题': check_headings(doc),
        '3_摘要关键词': check_abstract(doc),
        '4_正文文字': check_body(doc),
        '5_正文图表': check_figures(doc),
        '6_参考文献': check_references(doc),
    }
    if as_json:
        print(json.dumps(report, ensure_ascii=False, indent=2, default=str))
        return

    names = {
        '1_页眉页脚': '页眉页脚',
        '2_题目标题': '题目标题',
        '3_摘要关键词': '摘要与关键词',
        '4_正文文字': '正文文字',
        '5_正文图表': '正文图表',
        '6_参考文献': '参考文献',
    }
    print(f'# 排版审计：{path}\n')
    print('| 项 | 现状 | 问题 |')
    print('|---|---|---|')
    for k, label in names.items():
        v = report[k]
        brief = {kk: vv for kk, vv in v.items() if kk not in ('问题', '题注明细')}
        problems = v.get('问题') or []
        print(f"| {label} | {short(json.dumps(brief, ensure_ascii=False), 110)} | "
              f"{'；'.join(problems) if problems else '未发现'} |")
    total = sum(len(report[k].get('问题') or []) for k in names)
    print(f'\n共 {total} 项待处理。以上为一次性审计结果，请**全部核对后统一修改**，不要边查边改。')


if __name__ == '__main__':
    main()
