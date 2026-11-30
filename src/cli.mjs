#!/usr/bin/env node
// SPDX-License-Identifier: MIT
// Copyright (c) 2026 0sunsongyang0 and paperfig-studio contributors
// CLI: topconf-figure <setup|status|search|show|prompt|generate> ...
import fs from 'node:fs';
import path from 'node:path';
import {parseArgs} from 'node:util';
import * as core from './core.mjs';

const HELP = `topconf-figure — 顶会 Figure 1 参考图检索 + Flow2API 起草论文图

用法:
  topconf-figure setup [--force]                 下载检索数据与 CLIP 模型（~85MB）
  topconf-figure status                          检查数据与 flow2api 连接（不生图）
  topconf-figure search "<论文描述>" [选项]       检索参考图
      -p, --pattern framework,pipeline           版式: ${core.PATTERNS.join('|')}
      -v, --venue iclr,neurips                   会议: ${core.VENUES.join('|')}
      -y, --year 2025,2026   -t, --tier spotlight|oral|best   -k, --top 12
  topconf-figure show <id> [<id>...]             下载并打印参考图本地路径
  topconf-figure prompt [生成选项]                只输出组装好的 prompt（不生图）
  topconf-figure generate -o out.png [生成选项]   调用 flow2api 生成一张图（消耗额度，不自动重试）
      --paper "<文本>" | --paper-file paper.md   论文关键信息（必填，除非 --raw-prompt）
      --target overview|architecture|pipeline|results|custom   --intent "<自定义意图>"
      --guide "<设计指南>" | --guide-file guide.md
      -r, --ref <id>（可多次，最多 4）  --ref-path /abs/sketch.png（可多次）
      --ratio 16:9|4:3|1:1|3:4|9:16  --res 1k|2k|4k   --model <flow2api 模型>  --account-id N
      --raw-prompt "<完整 prompt>"
  通用: --json 输出 JSON

环境变量: TOPCONF_FIGURE_HOME(数据目录) TOPCONF_GALLERY_DIR(本地完整 clone)
          FLOW2API_MCP_DIR / FLOW2API_PYTHON / FLOW2API_SERVER`;

const {values: o, positionals: pos} = parseArgs({
  allowPositionals: true,
  options: {
    help: {type: 'boolean', short: 'h'}, json: {type: 'boolean'}, force: {type: 'boolean'},
    pattern: {type: 'string', short: 'p'}, venue: {type: 'string', short: 'v'}, year: {type: 'string', short: 'y'},
    tier: {type: 'string', short: 't'}, top: {type: 'string', short: 'k'},
    paper: {type: 'string'}, 'paper-file': {type: 'string'}, target: {type: 'string'}, intent: {type: 'string'},
    guide: {type: 'string'}, 'guide-file': {type: 'string'}, ref: {type: 'string', short: 'r', multiple: true},
    'ref-path': {type: 'string', multiple: true}, ratio: {type: 'string'}, res: {type: 'string'}, model: {type: 'string'},
    'account-id': {type: 'string'}, output: {type: 'string', short: 'o'}, 'raw-prompt': {type: 'string'},
  },
});
const [cmd, ...rest] = pos;
const out = x => console.log(typeof x === 'string' ? x : JSON.stringify(x, null, 2));
const readOpt = (v, f) => v ?? (f ? fs.readFileSync(f, 'utf8') : undefined);

function buildPrompt() {
  if (o['raw-prompt']) return o['raw-prompt'];
  return core.composePrompt({
    paper_content: readOpt(o.paper, o['paper-file']), target: o.target || 'overview', custom_intent: o.intent,
    design_guide: readOpt(o.guide, o['guide-file']) || '', ratio: o.ratio || '16:9',
    has_references: (o.ref?.length || 0) + (o['ref-path']?.length || 0) > 0,
  });
}

try {
  if (!cmd || o.help) { out(HELP); process.exit(0); }
  if (cmd === 'setup') await core.setup({force: o.force});
  else if (cmd === 'status') {
    const s = {data_home: core.HOME, data_ready: core.isReady()};
    try { s.figures = (await core.loadData()).data.N; } catch (e) { s.data_error = e.message; }
    try { s.flow2api = await core.flow2apiCheck(); } catch (e) { s.flow2api_error = e.message; }
    out(s);
  } else if (cmd === 'search') {
    const r = await core.search({query: rest.join(' '), pattern: o.pattern, venue: o.venue, year: o.year, tier: o.tier, top_k: +(o.top || 12)});
    if (o.json) out(r);
    else {
      out(`候选 ${r.total_candidates} 张 · 语义检索${r.semantic ? '已启用' : '未启用' + (r.semantic_error ? `（${r.semantic_error}）` : '')}`);
      r.results.forEach((f, i) => out(`${String(i + 1).padStart(2)}. [${f.score ?? '-'}] ${f.id}  ${f.venue.toUpperCase()} ${f.year} · ${f.pattern}${f.tier ? ' · ' + f.tier : ''}\n    ${f.title}`));
    }
  } else if (cmd === 'show') {
    if (!rest.length) throw new Error('需要至少一个 id');
    const rows = [];
    for (const id of rest) { const f = await core.getFigure(id); rows.push({...core.figureInfo(f), local_path: await core.ensureImage(f)}); }
    o.json ? out(rows) : rows.forEach(r => out(`${r.id}\t${r.local_path}\t${r.title}`));
  } else if (cmd === 'prompt') {
    out(buildPrompt());
  } else if (cmd === 'generate') {
    if (!o.output) throw new Error('需要 -o /绝对路径/新文件.png');
    const r = await core.generate({
      prompt: buildPrompt(), reference_ids: o.ref || [], reference_paths: o['ref-path'] || [],
      output_path: path.resolve(o.output), model: o.model, ratio: o.ratio || '16:9', resolution: o.res || '1k',
      account_id: o['account-id'] ? +o['account-id'] : undefined,
    });
    out(o.json ? r : `已生成：${r.output_path}${r.width ? `（${r.width}x${r.height}）` : ''}\n模型：${r.model}\n参考图：${r.references.join(', ') || '无'}`);
  } else throw new Error(`未知命令：${cmd}\n\n${HELP}`);
} catch (e) {
  console.error('错误：' + e.message);
  process.exit(1);
}
