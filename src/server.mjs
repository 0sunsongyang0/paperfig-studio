#!/usr/bin/env node
// SPDX-License-Identifier: MIT
// Copyright (c) 2026 0sunsongyang0 and paperfig-studio contributors
// MCP server (stdio): top-conference figure retrieval + drafting via local Flow2API.
import fs from 'node:fs';
import {McpServer} from '@modelcontextprotocol/sdk/server/mcp.js';
import {StdioServerTransport} from '@modelcontextprotocol/sdk/server/stdio.js';
import {z} from 'zod';
import * as core from './core.mjs';

const server = new McpServer({name: 'topconf-figure', version: '0.1.0'}, {
  instructions:
    'Retrieve Figure 1 / teaser references from 3,449 ICLR/ICML/NeurIPS/CVPR/ACL/AAAI papers (FigureForge retrieval: CLIP + BM25) ' +
    'and draft a paper figure with them through the local Flow2API. Typical flow: figure_search -> figure_view (look at the candidates, ' +
    'derive a design guide) -> figure_generate with dry_run=true to review the prompt -> figure_generate. ' +
    'figure_generate consumes Flow credits; never auto-retry a failed or unknown generation.',
});

const text = obj => ({type: 'text', text: typeof obj === 'string' ? obj : JSON.stringify(obj, null, 1)});
const fail = e => ({isError: true, content: [text(`${e.name || 'Error'}: ${e.message}`)]});

server.registerTool('figure_search', {
  title: 'Search top-conference reference figures',
  description: 'Search the Top-Conf Figure Gallery with the FigureForge hybrid retriever (CLIP image/text vectors + BM25 over title+abstract). ' +
    'Query with the paper title/abstract/method story (English works best; Chinese keywords are mapped). Returns ranked figure ids with metadata and relevance score (not accuracy). Free, local.',
  inputSchema: {
    query: z.string().describe('Paper description: title, abstract, or input→method→output story. Empty = browse by filters.'),
    pattern: z.array(z.enum(core.PATTERNS)).optional().describe('Visual pattern filter: framework=system/agent overview, pipeline=staged flow, architecture=model internals, conceptual=visual metaphor, taxonomy, teaser'),
    venue: z.array(z.enum(core.VENUES)).optional(),
    year: z.array(z.number().int()).optional(),
    tier: z.enum(['all', 'spotlight', 'oral', 'best']).optional().describe('spotlight includes oral/award'),
    top_k: z.number().int().min(1).max(50).optional().describe('default 12'),
  },
}, async args => {
  try { return {content: [text(await core.search(args))]}; } catch (e) { return fail(e); }
});

server.registerTool('figure_view', {
  title: 'View reference figures',
  description: 'Download (cached) and return the actual images of gallery figures by id, plus their local file paths and metadata. Use it to inspect candidates and derive layout/palette/hierarchy before generating.',
  inputSchema: {ids: z.array(z.string()).min(1).max(8)},
}, async ({ids}) => {
  try {
    const content = [];
    for (const id of ids) {
      const f = await core.getFigure(id);
      const p = await core.ensureImage(f);
      content.push(text({...core.figureInfo(f), local_path: p}));
      const mime = /\.png$/i.test(p) ? 'image/png' : /\.webp$/i.test(p) ? 'image/webp' : 'image/jpeg';
      content.push({type: 'image', data: fs.readFileSync(p).toString('base64'), mimeType: mime});
    }
    return {content};
  } catch (e) { return fail(e); }
});

server.registerTool('figure_generate', {
  title: 'Draft a paper figure with Flow2API',
  description: 'Compose a FigureForge-style prompt (drawing intent + composition rules + your design guide + paper content) and generate ONE figure via the local Flow2API ' +
    '(Gemini/Nano Banana image models) with up to 4 reference images. dry_run=true only returns the prompt and resolved references (free). ' +
    'A real call consumes Flow credits and may take minutes. Never automatically retry on failure or unknown outcome. ' +
    'Pass `prompt` to bypass composition and use your own full prompt.',
  inputSchema: {
    paper_content: z.string().optional().describe('Figure-critical facts: method components, stages, inputs/outputs, key results. Required unless prompt is given.'),
    target: z.enum(['overview', 'architecture', 'pipeline', 'results', 'custom']).optional().describe('default overview'),
    custom_intent: z.string().optional().describe('Overrides the default drawing-intent sentence'),
    design_guide: z.string().optional().describe('Shared visual grammar you derived from the references: panel layout/zone order, element kinds, palette hex, stroke & arrow style, hierarchy.'),
    prompt: z.string().optional().describe('Full custom prompt; skips composition'),
    reference_ids: z.array(z.string()).max(4).optional().describe('Gallery figure ids to send as reference images (2-3 strongest recommended)'),
    reference_paths: z.array(z.string()).max(4).optional().describe('Extra absolute local image paths (PNG/JPEG/WebP), e.g. the user\'s own sketch'),
    ratio: z.enum(['16:9', '4:3', '1:1', '3:4', '9:16']).optional().describe('default 16:9; the only ratios Flow2API produces'),
    resolution: z.enum(['1k', '2k', '4k']).optional().describe('default 1k (~1376x768 for 16:9); 2k/4k are upscaled and slower'),
    model: z.string().optional().describe('Explicit flow2api model id (overrides ratio-based choice)'),
    output_path: z.string().optional().describe('Fresh absolute .png path (required unless dry_run)'),
    account_id: z.number().int().min(1).optional(),
    dry_run: z.boolean().optional(),
  },
}, async a => {
  try {
    const refIds = a.reference_ids || [], refPaths = a.reference_paths || [];
    if (refIds.length + refPaths.length > 4) throw new Error('最多 4 张参考图');
    const prompt = a.prompt || core.composePrompt({...a, has_references: refIds.length + refPaths.length > 0});
    const model = a.model || core.modelForRatio(a.ratio || '16:9', a.resolution || '1k');
    if (a.dry_run) {
      const refs = [];
      for (const id of refIds) refs.push(core.figureInfo(await core.getFigure(id)));
      return {content: [text({dry_run: true, model, prompt_chars: prompt.length, references: refs, reference_paths: refPaths}), text(prompt)]};
    }
    const r = await core.generate({prompt, reference_ids: refIds, reference_paths: refPaths, output_path: a.output_path, model, account_id: a.account_id});
    return {content: [text(r), {type: 'image', data: fs.readFileSync(r.output_path).toString('base64'), mimeType: 'image/png'}]};
  } catch (e) { return fail(e); }
});

server.registerTool('figure_status', {
  title: 'Check data and Flow2API',
  description: 'Report whether retrieval data is installed and whether the local Flow2API is reachable. Does not generate images.',
  inputSchema: {},
}, async () => {
  const s = {data_home: core.HOME, gallery_dir: core.GALLERY_DIR || null, data_ready: core.isReady(), flow2api: core.FLOW2API};
  try { s.figures = (await core.loadData()).data.N; } catch (e) { s.data_error = e.message; }
  try { s.flow2api_check = await core.flow2apiCheck(); } catch (e) { s.flow2api_error = e.message; }
  return {content: [text(s)]};
});

await server.connect(new StdioServerTransport());
