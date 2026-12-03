/**
 * dsh-paper-format —— 论文排版契约插件（宿主侧）
 *
 * 解决一个具体问题：每次让 AI 改格式，它都在「读一段 → 改一段」之间来回，
 * 反复读写同一个文件，既慢又容易漏项。
 *
 * 这个插件的做法是把它拆成两遍：
 *   第一遍：一次性审计全部六项（页眉页脚 / 题目标题 / 摘要关键词 / 正文文字 /
 *           正文图表 / 参考文献），产出问题清单，不改文件；
 *   第二遍：按清单一次性改完，再整体复核。
 *
 * 提供三个命令：
 *   /format-rules [节]        打印格式规范
 *   /format-audit <docx>      跑确定性审计，输出六项现状与问题
 *   /format-checklist         打印空白清单，供逐项填写
 *
 * 兼容策略同 dsh-paper-language：不 import 任何 @deepseek-ai/*，服务缺失时静默降级。
 */
import { existsSync, readFileSync } from 'node:fs';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { spawnSync } from 'node:child_process';
import { homedir } from 'node:os';

const PLUGIN_DIR = dirname(fileURLToPath(import.meta.url));
const RULES_DIR = join(PLUGIN_DIR, 'rules');
const SCRIPT = join(PLUGIN_DIR, 'scripts', 'audit_docx.py');
const DSH_HOME = process.env.DSH_HOME || join(homedir(), '.dsh');

const DEFAULT_CONFIG = {
  order: 5200,
  python: '',
  extraRules: '',
};

let mounted = false;


/**
 * 兼容层：DSH 0.2.x 各版本里 systemPrompt.section / commands.register 的签名
 * 不完全一致。依次尝试对象式与位置参数式，任一成功即返回。
 */
function mountSection(service, opts) {
  // 按形参个数选签名：新版若改为 (name, text)，先按位置参数调，避免对象被当成 name 静默吞掉
  const positional = () => service.section(opts.name, opts.text, { order: opts.order });
  const objectForm = () => service.section(opts);
  const attempts = service.section.length >= 2 ? [positional, objectForm] : [objectForm, positional];
  for (const attempt of attempts) {
    try {
      const dispose = attempt();
      return typeof dispose === 'function' ? dispose : () => undefined;
    } catch {
      /* 换下一种签名 */
    }
  }
  return null;
}

function registerCommand(service, def) {
  const positional = () => service.register(def.name, def.handler);
  const objectForm = () => service.register(def);
  const attempts = service.register.length >= 2 ? [positional, objectForm] : [objectForm, positional];
  for (const attempt of attempts) {
    try {
      const d = attempt();
      return typeof d === 'function' ? d : () => undefined;
    } catch {
      /* 换下一种签名 */
    }
  }
  throw new Error(`命令 ${def.name} 注册失败（所有签名均不兼容）`);
}

function log(ctx, level, msg) {
  try {
    ctx?.logger?.[level]?.(`[dsh-paper-format] ${msg}`);
  } catch {
    /* 日志失败不影响主流程 */
  }
}

function resolveSettings(config) {
  return {
    order: Number.isFinite(config.order) ? config.order : DEFAULT_CONFIG.order,
    python: String(config.python || DEFAULT_CONFIG.python || ''),
    extraRules: String(config.extraRules || ''),
  };
}

/** 找可用的 python：配置 > DSH 运行时 > PATH */
function pythonBin(settings) {
  if (settings.python) return settings.python;
  const candidates = [
    process.env.DSH_PYTHON,
    join(DSH_HOME, 'dsh-runtimes', 'dsh-primary-runtime', 'dependencies', 'python', 'python.exe'),
    join(DSH_HOME, 'dsh-runtimes', 'dsh-primary-runtime', 'dependencies', 'python', 'bin', 'python3'),
  ].filter(Boolean);
  for (const c of candidates) {
    if (existsSync(c)) return c;
  }
  return process.platform === 'win32' ? 'python' : 'python3';
}

function readRules(section) {
  const files = ['format-spec.md'];
  const alias = { spec: 'format-spec.md', 规范: 'format-spec.md', 清单: 'format-spec.md' };
  const target = section ? alias[String(section).trim()] : null;
  if (target) {
    const p = join(RULES_DIR, target);
    return existsSync(p) ? readFileSync(p, 'utf8') : `找不到 ${target}`;
  }
  return files
    .map((f) => join(RULES_DIR, f))
    .filter((f) => existsSync(f))
    .map((f) => readFileSync(f, 'utf8'))
    .join('\n\n---\n\n');
}

function buildContract(dir, extraRules) {
  const text = [
    '## 论文排版契约（paper-format · 强制）',
    '',
    '凡是「按模板改格式」「统一排版」这类任务，走两遍，不要边查边改：',
    '',
    '**第一遍：一次查完六项，出一张清单**',
    '1. 页眉页脚　2. 题目标题　3. 摘要与关键词　4. 正文文字　5. 正文图表　6. 参考文献',
    '',
    '对 docx 先跑 `/format-audit <文件.docx>`（底层是 scripts/audit_docx.py）。',
    '审计只读，不改文件；没有 docx 时也要一次看完六项再动手。',
    '',
    '**第二遍：按清单一次性改完**',
    '清单里六项全部核对完，再开始改；不要发现一项就改一项。改完整体复核一遍。',
    '',
    '**默认规范（模板另有规定时以模板为准）**',
    '- 正文段落：首行缩进 2 字符（用段落设置，不敲空格）',
    '- 图表、题注、表格内容：不缩进',
    '- 图名表名：用「插入题注」生成（SEQ 域），不手打编号',
    '- 正文不加空格：数字与单位、中文与数字之间都不留空格',
    '- 页脚使用页码域（PAGE），不用手打数字',
    '- 参考文献：编号齐全，悬挂缩进统一',
    '',
    '**报告格式**：先给六项清单（项 / 现状 / 问题 / 处理），再给修改结果。',
    extraRules ? `\n**本课题额外要求**\n${extraRules}` : '',
  ].join('\n');
  return text;
}

function cmdStatus(settings) {
  return {
    text: [
      '档位：常驻注入',
      `规则目录：${RULES_DIR}`,
      `审计脚本：${SCRIPT}`,
      `python：${pythonBin(settings)}`,
      '六项：页眉页脚 / 题目标题 / 摘要关键词 / 正文文字 / 正文图表 / 参考文献',
    ].join('\n'),
  };
}

function cmdRules(section) {
  return { text: readRules(section) };
}

function cmdChecklist() {
  return {
    text: [
      '| # | 项 | 现状 | 是否符合模板 | 处理 |',
      '|---|---|---|---|---|',
      '| 1 | 页眉页脚 |  |  |  |',
      '| 2 | 题目标题 |  |  |  |',
      '| 3 | 摘要与关键词 |  |  |  |',
      '| 4 | 正文文字 |  |  |  |',
      '| 5 | 正文图表 |  |  |  |',
      '| 6 | 参考文献 |  |  |  |',
      '',
      '六项全部填完再动手改。',
    ].join('\n'),
  };
}

function cmdAudit(settings, rawInput) {
  const target = String(rawInput || '').trim().replace(/^["']|["']$/g, '');
  if (!target) return { text: '用法：/format-audit <文件.docx>' };
  const file = resolve(target);
  if (!existsSync(file)) return { text: `找不到文件：${file}` };
  const py = pythonBin(settings);
  const r = spawnSync(py, [SCRIPT, file], { encoding: 'utf8', timeout: 120000 });
  if (r.error) return { text: `调用 python 失败：${r.error.message}` };
  if (r.status !== 0) return { text: `审计失败：${(r.stderr || '').slice(0, 800) || `退出码 ${r.status}`}` };
  return { text: r.stdout.trim() };
}

function registerCommands(ctx, settings) {
  const service = ctx.commands || (typeof ctx.get === 'function' ? ctx.get('commands') : undefined);
  if (!service || typeof service.register !== 'function') return undefined;
  const disposers = [];
  const add = (def) => {
    try {
      const d = registerCommand(service, def);
      if (typeof d === 'function') disposers.push(d);
    } catch (error) {
      log(ctx, 'warn', `命令 ${def.name} 注册失败：${error?.message || error}`);
    }
  };

  add({ name: 'format-status', description: '查看排版契约状态', handler: () => cmdStatus(settings) });
  add({
    name: 'format-rules',
    description: '打印排版规范（六项清单与默认值）',
    handler: (input) => cmdRules(input?.rawInput),
  });
  add({ name: 'format-checklist', description: '打印空白核对清单', handler: () => cmdChecklist() });
  add({
    name: 'format-audit',
    description: '审计 docx 的六项排版现状（只读，不改文件）',
    handler: (input) => cmdAudit(settings, input?.rawInput),
  });

  return () => disposers.forEach((d) => { try { d(); } catch { /* 忽略 */ } });
}

export function apply(ctx, config = {}) {
  const settings = resolveSettings(config || {});

  if (typeof ctx.inject === 'function') {
    ctx.inject(['systemPrompt'], (sctx) => {
      const service = sctx.systemPrompt || (typeof sctx.get === 'function' ? sctx.get('systemPrompt') : undefined);
      if (!service || typeof service.section !== 'function') return;
      const mount = () => {
        if (mounted) return () => undefined;
        const dispose = mountSection(service, {
          name: 'paper-format-contract',
          order: settings.order,
          text: () => buildContract(PLUGIN_DIR, settings.extraRules),
          interpolate: false,
        });
        if (!dispose) {
          log(ctx, 'warn', 'systemPrompt.section 签名不兼容，契约未注入');
          return () => undefined;
        }
        mounted = true;
        log(ctx, 'info', `排版契约已注入系统提示（order ${settings.order}）`);
        return () => {
          mounted = false;
          try { dispose(); } catch { /* 忽略 */ }
        };
      };
      if (typeof sctx.effect === 'function') sctx.effect(mount, 'paper-format: system prompt section');
      else mount();
    });

    ctx.inject(['commands'], (cctx) => {
      const dispose = registerCommands(cctx, settings);
      if (typeof cctx.effect === 'function' && typeof dispose === 'function') {
        cctx.effect(() => dispose, 'paper-format: slash commands');
      }
    });
  }

  log(ctx, 'info', 'dsh-paper-format 已加载');
}

export const name = 'dsh-paper-format';
export const inject = ['systemPrompt', 'commands'];
