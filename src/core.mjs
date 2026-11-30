// SPDX-License-Identifier: MIT
// Copyright (c) 2026 0sunsongyang0 and paperfig-studio contributors
// Portions adapted from Top-Conf Figure Gallery / FigureForge (MIT, (c) 2026 Top-Conf Figure Gallery contributors)
// Shared core for the MCP server and the CLI.
// Retrieval is the unmodified FigureForge algorithm (vendor/retrieval.mjs, MIT,
// https://github.com/qwdwqfwq/topconf-paper-figure-gallery); this file only feeds it
// the same data the browser uses and runs the CLIP text encoder locally in Node.
import fs from 'node:fs';
import fsp from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import crypto from 'node:crypto';
import {spawn} from 'node:child_process';
import {fileURLToPath} from 'node:url';
import {prepareQuery, buildIndex, rank} from '../vendor/retrieval.mjs';
import {ASSETS, ROWS} from '../vendor/retrieval-assets.mjs';

export const REPO = 'qwdwqfwq/topconf-paper-figure-gallery';
export const RAW = process.env.TOPCONF_RAW_BASE || `https://raw.githubusercontent.com/${REPO}/main/`;
export const HOME = process.env.TOPCONF_FIGURE_HOME || path.join(os.homedir(), '.local/share/topconf-figure');
// Optional full clone of the gallery: images and data are read from it instead of downloaded.
export const GALLERY_DIR = process.env.TOPCONF_GALLERY_DIR || '';
export const PATTERNS = ['conceptual', 'framework', 'pipeline', 'architecture', 'taxonomy', 'teaser', 'comparison', 'results'];
export const VENUES = ['iclr', 'icml', 'neurips', 'cvpr', 'acl', 'aaai'];

// Flow2API is optional (direct generation only).  Location: $FLOW2API_MCP_DIR, else the first line of
// a git-ignored `.flow2api_dir` file in the repo root, else ~/flow2api-mcp.
function localFlow2apiDir() {
  try {
    return fs.readFileSync(path.join(path.dirname(fileURLToPath(import.meta.url)), '..', '.flow2api_dir'), 'utf8')
      .split('\n')[0].trim();
  } catch { return ''; }
}
const FLOW2API_DIR = process.env.FLOW2API_MCP_DIR || localFlow2apiDir() || path.join(os.homedir(), 'flow2api-mcp');
export const FLOW2API = {
  python: process.env.FLOW2API_PYTHON || path.join(FLOW2API_DIR, '.venv/bin/python'),
  server: process.env.FLOW2API_SERVER || path.join(FLOW2API_DIR, 'server.py'),
};

const forgeAsset = name => path.join(HOME, 'forge', name);
const log = (...a) => process.stderr.write(a.join(' ') + '\n');

/* ---------------- setup: fetch retrieval data + CLIP text model ---------------- */
async function download(url, dest) {
  // Plain GET of public static files: safe to retry on transient network errors.
  let buf, lastError;
  for (let attempt = 1; attempt <= 3 && !buf; attempt++) {
    try {
      const res = await fetch(url, {signal: AbortSignal.timeout(120000)});
      if (!res.ok) throw Object.assign(new Error(`下载失败 ${res.status} ${url}`), {fatal: res.status === 404});
      buf = Buffer.from(await res.arrayBuffer());
    } catch (e) {
      lastError = e;
      if (e.fatal || attempt === 3) throw new Error(`下载失败（${e.message}）：${url}`);
      await new Promise(r => setTimeout(r, 1000 * attempt));
    }
  }
  await fsp.mkdir(path.dirname(dest), {recursive: true});
  const tmp = dest + '.part-' + process.pid;
  await fsp.writeFile(tmp, buf);
  await fsp.rename(tmp, dest);
  return buf;
}
const sha256 = buf => crypto.createHash('sha256').update(buf).digest('hex');

export async function setup({force = false, onLog = log} = {}) {
  const names = Object.keys(ASSETS).filter(n => !n.startsWith('vendor/'));
  for (const name of names) {
    const dest = forgeAsset(name);
    if (!force && fs.existsSync(dest)) { onLog(`✓ ${name}（已存在）`); continue; }
    const local = GALLERY_DIR && path.join(GALLERY_DIR, 'forge', name);
    let buf;
    if (local && fs.existsSync(local)) {
      buf = await fsp.readFile(local);
      await fsp.mkdir(path.dirname(dest), {recursive: true});
      await fsp.writeFile(dest, buf);
      onLog(`✓ ${name}（复制自本地 clone）`);
    } else {
      onLog(`↓ ${name} (${(ASSETS[name].size / 1048576).toFixed(1)} MB)`);
      buf = await download(RAW + 'forge/' + name, dest);
    }
    if (sha256(buf) !== ASSETS[name].sha256)
      onLog(`  ! ${name} 的 sha256 与发布快照不同（上游可能已更新数据），继续使用；检索会再做行对齐校验。`);
  }
  await loadData(true);
  onLog(`完成：${state.data.N} 张参考图已建立索引。数据目录 ${HOME}`);
}

/* ---------------- data + index ---------------- */
const state = {data: null, index: null, encoder: null, vecCache: new Map()};

export function isReady() {
  return ['data/figures.json', 'data/ids.json', 'data/bm25.json', 'data/image_emb.bin', 'data/text_emb.bin']
    .every(n => fs.existsSync(forgeAsset(n)));
}

function readEmbedding(name, N) {
  const buf = fs.readFileSync(forgeAsset('data/' + name));
  if (buf.length !== N * 512 * 4) throw new Error(`${name} 大小与行数不符`);
  return new Float32Array(buf.buffer.slice(buf.byteOffset, buf.byteOffset + buf.length));
}

export async function loadData(reload = false) {
  if (state.data && !reload) return state;
  if (!isReady()) throw new Error('检索数据未安装。请先运行：topconf-figure setup');
  const json = n => JSON.parse(fs.readFileSync(forgeAsset('data/' + n), 'utf8'));
  const figs = json('figures.json'), ids = json('ids.json'), bm = json('bm25.json');
  const N = ids.length;
  const data = {figs, ids, bm, N, IE: readEmbedding('image_emb.bin', N), TE: readEmbedding('text_emb.bin', N)};
  state.index = buildIndex(data); // throws if rows are misaligned
  state.data = data;
  state.byId = new Map(figs.map((f, i) => [f.id, i]));
  if (N !== ROWS) log(`注意：数据行数 ${N} 与快照 ${ROWS} 不同`);
  return state;
}

async function encoder() {
  if (state.encoder) return state.encoder;
  const T = await import('@huggingface/transformers');
  T.env.allowLocalModels = true;
  T.env.allowRemoteModels = false;
  T.env.localModelPath = forgeAsset('models') + '/';
  const name = 'clip-vit-base-patch32';
  const tokenizer = await T.AutoTokenizer.from_pretrained(name);
  const model = await T.CLIPTextModelWithProjection.from_pretrained(name, {dtype: 'q8'});
  state.encoder = {tokenizer, model};
  return state.encoder;
}

async function embed(text) {
  if (state.vecCache.has(text)) return state.vecCache.get(text);
  const {tokenizer, model} = await encoder();
  const out = await model(tokenizer(text, {padding: true, truncation: true}));
  const v = Array.from(out.text_embeds.data).slice(0, 512);
  const n = Math.hypot(...v);
  if (v.length !== 512 || !Number.isFinite(n) || n === 0) throw new Error('Invalid semantic vector');
  const unit = Float32Array.from(v, x => x / n);
  state.vecCache.set(text, unit);
  return unit;
}

function matchTier(f, t) {
  if (!t || t === 'all') return true;
  if (t === 'best') return f.award === 'best' || f.award === 'honorable';
  if (t === 'oral') return f.tier === 'oral' || !!f.award;
  if (t === 'spotlight') return f.tier === 'spotlight' || f.tier === 'oral' || !!f.award;
  return true;
}

const asList = v => v == null ? [] : (Array.isArray(v) ? v : String(v).split(',')).map(x => String(x).trim().toLowerCase()).filter(Boolean);

export function figureInfo(f, extra = {}) {
  return {
    id: f.id, title: f.title, venue: f.venue, year: f.year, pattern: f.pattern,
    tier: f.award || f.tier || null, size: f.w && f.h ? `${f.w}x${f.h}` : undefined,
    paper: f.paper, image_url: RAW + f.image, ...extra,
  };
}

/** Same filters and scoring as the FigureForge search box. */
export async function search({query = '', pattern, venue, year, tier, top_k = 12, semantic = true} = {}) {
  const {data, index} = await loadData();
  const pats = asList(pattern), vens = asList(venue), yrs = asList(year).map(Number);
  const candidates = data.figs.map((_, i) => i).filter(i => {
    const f = data.figs[i];
    return (!pats.length || pats.includes(f.pattern)) && (!vens.length || vens.includes(f.venue)) &&
      (!yrs.length || yrs.includes(f.year)) && matchTier(f, tier);
  });
  const k = Math.max(1, Math.min(50, top_k | 0 || 12));
  if (!String(query).trim()) {
    return {query, total_candidates: candidates.length, semantic: false,
      results: candidates.slice(0, k).map(i => figureInfo(data.figs[i]))};
  }
  const prepared = prepareQuery(query, index.idf);
  const images = new Float32Array(data.N), texts = new Float32Array(data.N);
  let semanticUsed = false, semanticError;
  if (semantic) {
    try {
      const v = await embed(prepared.clipText);
      for (const i of candidates) {
        let s = 0, t = 0; const b = i * 512;
        for (let j = 0; j < 512; j++) { s += data.IE[b + j] * v[j]; t += data.TE[b + j] * v[j]; }
        images[i] = s; texts[i] = t;
      }
      semanticUsed = true;
    } catch (e) { semanticError = e.message; }
  }
  const scored = rank(index, prepared, candidates, images, texts).slice(0, k);
  return {
    query, total_candidates: candidates.length, semantic: semanticUsed,
    ...(semanticError ? {semantic_error: semanticError} : {}),
    results: scored.map(r => figureInfo(data.figs[r.i], {score: r.score, matched_terms: r.hits.slice(0, 8)})),
  };
}

export async function getFigure(id) {
  const {data, byId} = await loadData();
  const i = byId.get(String(id).trim());
  if (i == null) throw new Error(`未找到参考图 id：${id}`);
  return data.figs[i];
}

/** Local path of a gallery image: full clone > cache > download from GitHub raw. */
export async function ensureImage(fig) {
  if (GALLERY_DIR) {
    const p = path.join(GALLERY_DIR, fig.image);
    if (fs.existsSync(p)) return p;
  }
  const p = path.join(HOME, 'cache', fig.image);
  if (fs.existsSync(p) && fs.statSync(p).size > 0) return p;
  await download(RAW + fig.image.split('/').map(encodeURIComponent).join('/'), p);
  return p;
}

/* ---------------- prompt (adapted from FigureForge step 3 bitmap prompt) ---------------- */
export const TARGETS = {
  overview: {img: 'Design a publication-quality Figure 1 teaser/overview figure that follows the supplied reference composition',
    instr: '一张论文 Figure 1 总览（teaser）图：表达输入、核心方法与输出/效果的语义关系；模块数量、分区方式、阅读方向与信息密度以参考图设计契约为准。'},
  architecture: {img: 'Design a publication-quality method architecture figure that follows the supplied reference composition',
    instr: '一张方法架构图：展示模型内部组件、层次结构、数据流与连接关系；组件数量、嵌套关系、分区和阅读方向以参考图设计契约为准。'},
  pipeline: {img: 'Design a publication-quality pipeline/process figure that follows the supplied reference composition',
    instr: '一张 pipeline 流程图：表达从输入到输出的阶段关系、分支、循环或反馈；阶段布局、方向、容器和箭头组织以参考图设计契约为准。'},
  results: {img: 'Design a publication-quality results figure that follows the supplied reference composition',
    instr: '一张结果展示图：呈现样本、方法、指标和对比关系；面板组织、图表类型、分组方式、图例与阅读方向以参考图设计契约为准。'},
  custom: {img: 'Design a publication-quality scientific figure that follows the supplied reference composition', instr: ''},
};
// Only the aspect ratios Flow2API's Gemini image models actually produce.
const CANVAS = {'16:9': [1600, 900], '4:3': [1600, 1200], '1:1': [1200, 1200], '3:4': [1200, 1600], '9:16': [900, 1600]};
const SHAPE = {'16:9': 'landscape', '4:3': 'four-three', '1:1': 'square', '3:4': 'three-four', '9:16': 'portrait'};
export const RATIOS = Object.keys(CANVAS);
export const RESOLUTIONS = ['1k', '2k', '4k'];

export function modelForRatio(ratio = '16:9', resolution = '1k') {
  if (!SHAPE[ratio]) throw new Error(`不支持的比例 ${ratio}，可选：${RATIOS.join(' ')}`);
  if (!RESOLUTIONS.includes(resolution)) throw new Error(`不支持的分辨率 ${resolution}，可选：${RESOLUTIONS.join(' ')}`);
  return `gemini-3.1-flash-image-${SHAPE[ratio]}${resolution === '1k' ? '' : '-' + resolution}`;
}

export function composePrompt({paper_content, target = 'overview', custom_intent, ratio = '16:9', design_guide = '', has_references = true}) {
  if (!String(paper_content || '').trim()) throw new Error('paper_content 不能为空');
  const tg = TARGETS[target] || TARGETS.overview;
  if (!CANVAS[ratio]) throw new Error(`不支持的比例 ${ratio}，可选：${Object.keys(CANVAS).join(' ')}`);
  const [cw, ch] = CANVAS[ratio];
  const intent = `Drawing intent / 绘图意图：${target}\n${(target === 'custom' && custom_intent) || custom_intent || tg.instr}\n`;
  const rules = `COMPOSITION RULES: Fill the complete ${ratio} rectangular canvas with balanced panels and small even margins/gutters. No missing corner, L-shaped content, or large blank region. Resize/reflow existing modules without inventing content. Never draw planning metadata: Zone labels/numbers, layout coordinates/percentages, role codes or instructions. Show only paper-specific labels; genuine chart axes/measurements are allowed.\n`;
  const guide = design_guide.trim()
    ? `INTERNAL REFERENCE GUIDE, never render its planning text or coordinates. Synthesize panel topology, density, palette, spacing, arrows and hierarchy; reflow geometry to fill the requested rectangle:\n${design_guide.trim()}\n\n` : '';
  const refs = has_references
    ? `Derive a fresh composition from the recurring visual grammar shared by all supplied reference images; no single reference is a master and none is privileged by order. Mirror their common panel divisions, relative proportions, nesting, reading direction, spacing rhythm, palette, stroke language, arrow language and visual density, while inventing new paper-specific contents. Do not copy any one reference's exact composition, subject matter, text, thumbnails, icons or image pixels. `
    : '';
  const body = `Required canvas aspect ratio ${ratio}; compose on a ${cw}×${ch} logical layout grid. Render crisp legible details.\n${guide}`
    + `${tg.img}. ${refs}`
    + `Publication-quality scientific figure for a top-tier ML paper. Use 3-5 dense panels with thick outer containers and finer module borders and a meaningful visual element in every slot; do not create a generic empty grid. `
    + `FILL EVERY SECTION, BUT NEVER WITH COPIES: neighbouring boxes must differ in kind — icon module, small chart, formula, matrix, diagram fragment, photo thumbnail, flow strip, table. `
    + `Every element must be specific to THIS paper: use the reference modules as vocabulary, but fill them with the components, variables, stages and results described below. `
    + `Keep boxes tightly packed with even small gaps. Use dashed frames only for a reason (optional stage, iterative loop, repeated group, outside the core method). `
    + `Axis-aligned rectangles with at most a slight corner radius, crisp straight arrows. Give each panel a different pale background tint; vary module fills from the palette; one or two saturated accents for the key blocks. `
    + `Panel outer borders clearly thicker than module borders; solid for concrete modules, dashed for optional/conceptual/grouped blocks. `
    + `Arrows carry the data flow: short arrows between adjacent panels and inside groups, dashed feedback loops; show an input that comes from a distant panel as a small labeled tag in the receiving panel instead of a long connector across the figure. Give each panel its own hero visual (e.g. decision list, small chart, comparison bars, table) instead of repeating one panel template. Small elements (legend, dataset icon, training-loop inset, result thumbnail) may sit outside the main sections. `
    + `Use short readable English labels; never paragraphs. White background, clean flat vector illustration style. `
    + `FINAL CHECK: no large empty area, no near-duplicate or generic boxes, every box nameable, every dashed frame meaningful, flow readable from the arrows alone, colour varied but not garish.\n`;
  return intent + rules + body + '\nPaper content (figure-critical facts first):\n' + String(paper_content).trim();
}

/* ---------------- generation through the local Flow2API CLI ---------------- */
function run(cmd, args, {timeoutMs}) {
  return new Promise((resolve, reject) => {
    const child = spawn(cmd, args, {stdio: ['ignore', 'pipe', 'pipe']});
    let out = '', err = '';
    child.stdout.on('data', d => { out += d; });
    child.stderr.on('data', d => { err += d; });
    // SIGTERM lets flow2api persist uncertain outcomes; never auto-retried here.
    const timer = setTimeout(() => child.kill('SIGTERM'), timeoutMs);
    child.on('error', e => { clearTimeout(timer); reject(e); });
    child.on('close', code => { clearTimeout(timer); resolve({code, out, err}); });
  });
}

function lastJSON(text) {
  const lines = text.trim().split('\n').reverse();
  for (const l of lines) { try { return JSON.parse(l); } catch {} }
  return null;
}

export async function flow2apiCheck() {
  const r = await run(FLOW2API.python, [FLOW2API.server, '--check'], {timeoutMs: 60000});
  const j = lastJSON(r.out);
  if (r.code !== 0 || !j) throw new Error(`flow2api 连接检查失败：${(r.err || r.out).trim().split('\n').slice(-3).join(' | ')}`);
  return j;
}

/**
 * One generation = one flow2api submission (consumes Flow credits). No retries:
 * on failure/timeout the caller must inspect flow2api logs before resubmitting.
 */
export async function generate({prompt, reference_ids = [], reference_paths = [], output_path, model, ratio = '16:9', resolution = '1k', account_id}) {
  if (!output_path || !path.isAbsolute(output_path) || !/\.png$/i.test(output_path))
    throw new Error('output_path 必须是绝对路径的新 .png 文件');
  if (fs.existsSync(output_path)) throw new Error(`输出文件已存在：${output_path}（请换一个新文件名）`);
  const refs = [];
  for (const id of reference_ids) refs.push(await ensureImage(await getFigure(id)));
  for (const p of reference_paths) {
    if (!path.isAbsolute(p) || !fs.existsSync(p)) throw new Error(`参考图不存在或不是绝对路径：${p}`);
    refs.push(p);
  }
  if (refs.length > 4) throw new Error(`flow2api 最多接受 4 张参考图，当前 ${refs.length} 张`);
  await fsp.mkdir(path.dirname(output_path), {recursive: true});
  const useModel = model || modelForRatio(ratio, resolution);
  const args = [FLOW2API.server, '--generate', prompt, '--output', output_path, '--model', useModel];
  for (const r of refs) args.push('--reference', r);
  if (account_id) args.push('--account-id', String(account_id));
  const r = await run(FLOW2API.python, args, {timeoutMs: 40 * 60 * 1000});
  const j = lastJSON(r.out);
  if (r.code !== 0 || !j || !fs.existsSync(output_path)) {
    const tail = (r.err || r.out).trim().split('\n').slice(-6).join('\n');
    const e = new Error(`生成未完成（结果可能未知，请勿直接重试；先查看 flow2api 管理后台 http://127.0.0.1:38000/manage 的请求日志）：\n${tail}`);
    e.result = j;
    throw e;
  }
  return {...j, model: useModel, references: refs, output_path};
}

export const __dirname = path.dirname(fileURLToPath(import.meta.url));
