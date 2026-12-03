# dsh-paper-format · 论文排版契约

给 DSH 用的排版插件。解决的问题很具体：**每次让 AI 按模板改格式，它都在「读一段、改一段」之间来回，反复读写同一个文件。**

这个插件把它拆成两遍：

1. **只读一遍**：六项全部查完，出一张清单；
2. **只写一遍**：按清单一次性改完，再整体复核。

## 兼容性

`systemPrompt.section` 与 `commands.register` 按形参个数自动选择对象式或位置参数式签名，适配 DSH 0.2.x 各版本；签名变化时不会静默失效。

## 六项清单

| # | 项 | 查什么 |
|---|---|---|
| 1 | 页眉页脚 | 页眉内容、页码是否用 PAGE 域、首页是否单独设置 |
| 2 | 题目标题 | 是否用标题样式、编号层级、字号字重 |
| 3 | 摘要与关键词 | 中英文摘要是否齐、关键词数量与分隔符 |
| 4 | 正文文字 | 首行缩进 2 字符、行距、字号字体、多余空格 |
| 5 | 正文图表 | 题注是否用「插入题注」（SEQ 域）、题注不缩进、编号连续 |
| 6 | 参考文献 | 编号齐全、悬挂缩进、格式一致 |

## 命令

| 命令 | 作用 |
|---|---|
| `/format-status` | 查看插件状态与 python 路径 |
| `/format-rules` | 打印排版规范（六项默认值） |
| `/format-checklist` | 打印空白核对清单 |
| `/format-audit <文件.docx>` | **确定性审计**：读一遍 docx，输出六项现状与问题，不改文件 |

## 审计器在做什么

`scripts/audit_docx.py` 用 python-docx 直接读 OOXML，不靠猜：

- 首行缩进：优先读 `w:ind/@w:firstLineChars`（字符），没有就按「磅值 ÷ 字号」折算
- 题注：检查段落里有没有 `SEQ` 域——有才是「插入题注」，没有就是手打的
- 正文异常：按属性取多数值，把偏离多数的段落列出来（例如 87 段缩进 2 字符、12 段没缩进）

这样即使没有模板，也能发现**内部不一致**；有模板时再比对绝对值。

## 安装

```bash
# 1) 插件
cp -r dsh-paper-format ~/.dsh/plugins/

# 2) 挂到 profile（与 dsh-paper-language 同样的三处）
#    - profiles/desktop/node_modules/dsh-paper-format  → 目录联接指向插件目录
#    - profiles/desktop/package.json                   → dependencies 加一条
#    - profiles/desktop/cordis.patch.yml               → insert 加 paper-format
```

仓库里附了 `scripts/install.mjs`，`node scripts/install.mjs --check` 可自检。

## 与 dsh-paper-language 的分工

| | 管什么 |
|---|---|
| `dsh-paper-format` | 格式：缩进、题注、页眉页脚、参考文献样式——可确定性检查 |
| `dsh-paper-language` | 语言：句式、判断词、禁用表达、AI 腔 |

格式问题不要靠改句子解决，语言问题也不要靠调格式掩盖。

## License

MIT
