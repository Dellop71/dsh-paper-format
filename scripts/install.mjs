#!/usr/bin/env node
/**
 * install.mjs —— 把 dsh-paper-format 挂进当前 DSH profile
 *
 * 做三件事（与 dsh-paper-language 相同）：
 *   1) node_modules 目录联接 → 插件目录
 *   2) package.json 的 dependencies 加一条 link:
 *   3) package.json 的 dsh.profile.bundles 加一项
 *   4) cordis.patch.yml 插入 paper-format
 *
 * 用法：
 *   node scripts/install.mjs --check    # 只体检，不改
 *   node scripts/install.mjs            # 执行安装
 */
import { existsSync, readFileSync, writeFileSync, symlinkSync, mkdirSync } from 'node:fs';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { homedir } from 'node:os';

const HERE = dirname(fileURLToPath(import.meta.url));
const PLUGIN_DIR = resolve(HERE, '..');
const DSH_HOME = process.env.DSH_HOME || join(homedir(), '.dsh');
const PROFILES = ['desktop'];

const check = process.argv.includes('--check');
const results = [];

function report(ok, msg) {
  results.push(`${ok ? '✓' : '✗'} ${msg}`);
  return ok;
}

for (const profile of PROFILES) {
  const root = join(DSH_HOME, 'profiles', profile);
  if (!existsSync(root)) continue;

  const link = join(root, 'node_modules', 'dsh-paper-format');
  const pkgPath = join(root, 'package.json');
  const patchPath = join(root, 'cordis.patch.yml');

  // 1) 目录联接
  if (existsSync(join(link, 'index.js'))) {
    report(true, `${profile}: node_modules 联接已存在`);
  } else if (check) {
    report(false, `${profile}: 缺少 node_modules 联接`);
  } else {
    try {
      mkdirSync(join(root, 'node_modules'), { recursive: true });
      symlinkSync(PLUGIN_DIR, link, 'junction');
      report(true, `${profile}: 已创建 node_modules 联接`);
    } catch (e) {
      report(false, `${profile}: 联接创建失败 ${e.message}`);
    }
  }

  // 2) package.json
  if (existsSync(pkgPath)) {
    const pkg = JSON.parse(readFileSync(pkgPath, 'utf8'));
    const depOk = pkg.dependencies?.['dsh-paper-format'];
    const bundles = pkg.dsh?.profile?.bundles || [];
    const bundleOk = bundles.includes('dsh-paper-format');
    if (depOk && bundleOk) {
      report(true, `${profile}: package.json 已登记`);
    } else if (check) {
      report(false, `${profile}: package.json 未登记（dependencies / bundles）`);
    } else {
      pkg.dependencies = pkg.dependencies || {};
      pkg.dependencies['dsh-paper-format'] = `link:${PLUGIN_DIR.replace(/\\/g, '/')}`;
      if (!bundleOk) {
        const at = bundles.indexOf('dsh-paper-language');
        bundles.splice(at >= 0 ? at + 1 : bundles.length, 0, 'dsh-paper-format');
        pkg.dsh = pkg.dsh || {};
        pkg.dsh.profile = pkg.dsh.profile || {};
        pkg.dsh.profile.bundles = bundles;
      }
      writeFileSync(pkgPath, JSON.stringify(pkg, null, 2), 'utf8');
      report(true, `${profile}: package.json 已更新`);
    }
  }

  // 3) cordis.patch.yml
  if (existsSync(patchPath)) {
    const text = readFileSync(patchPath, 'utf8');
    if (text.includes('paper-format')) {
      report(true, `${profile}: cordis.patch.yml 已含 paper-format`);
    } else if (check) {
      report(false, `${profile}: cordis.patch.yml 缺少 paper-format`);
    } else {
      const block = [
        '# ---- dsh-paper-format：论文排版契约 ----',
        '# 六项一次性审计的纪律 + /format-audit 等命令。',
        '- insert:',
        '    - id: paper-format',
        '      name: dsh-paper-format',
        '      config:',
        '        order: 5200',
        "        python: ''",
        "        extraRules: ''",
        '',
      ].join('\n');
      writeFileSync(patchPath, block + text, 'utf8');
      report(true, `${profile}: cordis.patch.yml 已插入`);
    }
  }
}

console.log(results.join('\n'));
if (check && results.some((r) => r.startsWith('✗'))) process.exit(1);
