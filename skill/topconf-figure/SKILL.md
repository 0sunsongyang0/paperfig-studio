---
name: topconf-figure
description: 为论文主图/框架图/流程图检索 3,449 张顶会 Figure 1 参考，写好提示词交给用户在 Flow 或 ChatGPT 出图（无需配置 API），再把拿回的图重建为可编辑单页 PPT，公式按论文字体渲染。用户要画论文 Figure 1、teaser、方法框架图、pipeline/架构图，找顶会同类图找灵感，或要把论文图转成可编辑 PPT 时使用。Find reference figures, hand off a ready prompt, rebuild the returned image as an editable PPTX with paper-matching formulas.
---

# 顶会论文图：参考 → 提示词交接 → 可编辑 PPT

数据来自 [Top-Conf Figure Gallery](https://github.com/qwdwqfwq/topconf-paper-figure-gallery)（FigureForge 检索：CLIP + BM25）。工具：`topconf-figure` MCP（`figure_search` / `figure_view` / `figure_generate` / `figure_status`）或同功能 CLI；PPT 重建用本目录 `scripts/` 下的 figkit。

`$SK` 指本 skill 目录（`~/.claude/skills/topconf-figure`）。Python 一律用 `"$SK/scripts/figpy"` 运行。

## 输入
用户可以带来任意一种，带了什么就用什么、不重复问：
- 论文（.tex / .md / PDF）或口述的方法与结果 → 从**阶段 A** 开始；
- 已经生成好的图（Flow/ChatGPT/其他工具）→ 直接从**阶段 B** 开始；
- 已有 PPT 需要改公式字体或版式 → 阶段 B 的对应步骤；
- 已有 1:1 重建，但用户觉得"AI 味重"、要论文风格 → 同一构建脚本切到**学术风格**（阶段 B 第 4b 步）；
- 不是本 skill 复刻出来的现成 PPT 要改成论文风格 → 用 `ppt-paper-style` skill（`scripts/restyle.py`）。

例：「`/topconf-figure` 给我论文画一张 Figure 1」「`/topconf-figure` 把这张图转成可编辑 PPT，公式用论文字体」「`/topconf-figure` 这张 PPT AI 味太重，改成论文风格」。

## 关键概念
- **交接模式（默认）**：检索、看图、拼提示词全部本地免费、无需 API；出图由用户把提示词和参考图贴到 Flow 网页版或 ChatGPT 完成。**不需要配置 Flow2API**。
- **直连模式（可选）**：`figure_status` 显示 Flow2API 可用且用户明确要求时，才用非 dry_run 的 `figure_generate` 直接出图（消耗额度，失败不自动重试，让用户去 `http://127.0.0.1:38000/manage` 查日志）。
- **可编辑重建**：按源图像素坐标，用原生形状/文本框/箭头重画；只有插画裁剪成透明图片；公式用 pdfLaTeX + 论文同款字体排成透明 PNG。图像模型画的英文小字常拼错，重建时全部按论文改正。
- **两种风格，一份脚本**：`trace`（默认）1:1 复刻草图；`academic` 复用同样的测量，保留布局、内容和小图标，把字体（Times/Arial + 宋体/黑体，按角色统一）、字号层级、配色（色盲友好色板）、线宽、圆角、填充统一到论文图习惯，并保留克制的设计感。

## 阶段 A：参考图 → 提示词（详见 references/handoff.md）
1. **理解需求**：读论文提炼英文 `paper_content`（输入 → 方法组件/阶段 → 输出 + 1–2 个关键结果）；问清图型、比例（默认 16:9）、是否在图里放数字。信息够就不问。
2. **选 target / pattern**：

   | 用户想要 | target | 检索 pattern |
   | --- | --- | --- |
   | Figure 1 总览 / teaser | `overview` | `teaser`、`conceptual`、`framework` |
   | 系统 / agent 全貌 | `overview` | `framework` |
   | 端到端流程 | `pipeline` | `pipeline` |
   | 模型内部结构 | `architecture` | `architecture` |
   | 结果展示 | `results` | 不限 |
   | 任务/能力/数据综述 | `custom` | `taxonomy` |

3. **检索与看图**：`figure_search`（英文描述 + pattern，可加 `tier: "spotlight"`）→ `figure_view` 看 6–8 张 → 选 **3–5 张版式相容**的参考，记下 `local_path`。
4. **写 design_guide**：layout / elements / palette hex / strokes & arrows / hierarchy，只写共性语法；要求各面板主视觉不同，跨栏依赖用短箭头或输入标签而非长弧线。
5. **组装提示词**：`figure_generate` + `dry_run: true`（最多 4 个 reference_ids）。
6. **交接并停下**：按 handoff.md 模板发出「参考图清单（含本地路径）+ 完整提示词 + Flow/ChatGPT 使用步骤 + 发回原图的要求」，然后结束本轮，等用户发图。

## 阶段 B：图 → 可编辑单页 PPT（详见 references/ppt-rebuild.md）
1. `"$SK/scripts/figpy" "$SK/scripts/check_env.py"` 检查环境，缺的按提示装（或运行仓库的 `install.sh`）。
2. **测量**：`scripts/measure.py` 的 `grid`（带坐标网格）、`crop`、`runs`（边框精确位置）、`colors`（取色）、`ink`（文字墨迹的精确边界）、`fontmatch`（哪种已安装字体最像原图文字）；整理版式表。默认目标是 **1:1 复刻**：位置、字号、字距、颜色、渐变、箭头、每个小图标都对上原图。
3. **定公式字体**：`measure.py fonts <实际提交的论文 PDF>`；默认 newtxtext + newtxmath，否则 `set_math_preamble(...)`。
4. **写构建脚本**：复制 `examples/demo/stage_b/build.py` 到项目 `figures/<名字>_pptx/build.py` 改写；每个面板一组。文字用 `trace_text`（按原图墨迹定字号、字距、基线；顺手标 `role=` title/panel/head/body/note），公式用 `trace_math`（论文字体，覆盖在原图公式的位置），小图标用 `trace_icon`（自动定界、彩色抠出原样放回），叠纸卡片用 `doc_card(back=…)`，表格用 `table()`；形状按测量坐标画。
4b. **学术风格（用户嫌 AI 味重时）**：同一脚本 `set_style("academic")`（或 `FIGKIT_STYLE=academic` 运行），详见 references/academic-style.md。默认 `scheme="mixed"`（面板标题黑体/Arial 系，其余宋体/Times 系）、`palette="okabe-ito"`、`print_width_in=6.75`；图标**原样保留**，不改材质。交付时附上 1:1 版与学术版的对比图，以及 `<输出>.caption.txt`（从图里移出的标题）。
5. **核对内容**：图中每个数字和名称都能在论文里找到；图像模型编造的删掉或问用户。
6. **渲染自检**：`save()` 的缩字报告和 `trace:` 复刻报告清零或可解释 → `render()`（全自动用真实办公软件渲染：Windows 用 PowerPoint，其次 WPS；macOS 用 PowerPoint；Linux 用 WPS（pywpsrpc 驱动的私有实例），都不可用时退回 LibreOffice）→ `compare()` → 原图与渲染图**同区域并排放大**逐区核对（字形、对齐、箭头头部、虚线样式、图标、曲线粗细），修到肉眼看不出差别为止。
7. **交付**：PPTX（`save()` 默认把用到的 TrueType 字体嵌入，PowerPoint/LibreOffice 免安装；思源等 CFF 字体无法嵌入；WPS 不读嵌入字体，需要装仓库 `fonts/` 里的字体）+ 预览 + 对照图；说明哪些元素是图片（小图标、公式）、公式怎么改、用了哪些字体（`save()` 的 `font:` 行；1:1 复刻按 `fontmatch` 选的字体，学术风格按字体链：Times New Roman/Arial/宋体/黑体已装则用，否则 Liberation Serif/Sans、思源宋体/黑体）、用哪个软件渲染核对过（对照图上有标注）。学术风格再加 `measure.py style` 的四项指标与色盲检查结果。
8. **（可选）放回论文**：用户选定版本后，备份 → 换图（有资源绑定就重新 bind）→ 按原流程编译 → 核对页数与正文描述；覆盖定稿或提交包前先问。

## 示例
- `examples/demo/`：用一篇**虚构论文**（RouteLite）完整走一遍流程——`stage_a/` 是检索到的 4 张顶会参考、版式指南和交给用户的提示词，`stage_b/ai_draft.png` 是用户在 Flow/ChatGPT 出的图，`stage_b/build.py --render` 把它重建为可编辑 PPT 并生成对照图 `compare.png`；`--style academic --render` 生成学术风格版和对比图 `before_after.png`。新图照这个脚本改写即可。
- `examples/figkit-basics/`：不依赖源图、直接用 figkit 画的小例子，用作工具包冒烟测试。
- `examples/` 下若有你本地的其他示例（例如真实论文的重建脚本），同样可以作为参考。

## 常见坑
- **Arial 回退断词**：WPS（Linux）不会把 Arial 映射到 Liberation Sans/Arimo，回退成更宽的 DejaVu Sans，出现 "Effectivenes/s"。→ 字体用 `Liberation Sans`（figkit 默认），宽度用同一字体文件测量；学术风格的字体链只写本机**已安装**的字体，Linux 上自然落到 Liberation/思源。
- **中英混排**：每个 run 都写 `a:latin` + `a:ea`（figkit 自动），中文走宋体/黑体，英文走 Times/Arial；不要手工只设一个字体名。
- **学术风格缩字**：角色字号是按印刷尺寸定的，草图里的窄框可能放不下粗体长词。→ 看 `shrunk:` 报告；框内标签用衬线（mixed 默认如此），或加宽框。
- **圆角框吃掉文字宽度**：预设圆角形状把文字区内缩约 0.29×圆角半径，标签被压到 8–9 pt。→ 单行标签 `wrap=False`、加高框，看 `save()` 的缩字报告。
- **公式字体对不上**：类文件按引擎切换字体，文件夹里的旧 PDF 可能不是提交版。→ 用 `measure.py fonts` 查**提交版** PDF，必要时请用户截一段公式确认。
- **面板版式雷同**：每栏都是"数据框→两框→弯箭头→注释"会被评为太像。→ 每栏换一个贴合内容的主视觉。
- **长弧线横穿全图**：杂乱且压字。→ 输入标签或直角圆角连线（`elbow`）。
- **编造内容**：AI 生成图里常有论文没有的组件或数字。→ 逐项对照论文。
- **覆盖定稿不留后路**：→ 先备份到 checkpoints，再替换；用户要求的版本与建议不同时，指出问题后按用户的决定执行。

## 注意
- 参考图版权归原论文作者（CC BY 署名）；只借鉴版式语法，不复制具体内容或文字。
- 生成的 PPT 中插画和公式是图片，其余全部可编辑；公式的 TeX 源码存在图片替代文字里。

## 工具不可用时：CLI
```bash
topconf-figure status
topconf-figure search "your paper title and abstract" -p framework,pipeline -k 12
topconf-figure show <id> <id>                        # 下载并打印本地路径
topconf-figure prompt --paper-file paper.md --guide-file guide.md --target overview -r ID1 -r ID2   # = dry_run
```
若 `topconf-figure` 不在 PATH，用 `node <仓库>/src/cli.mjs`；数据未安装时运行仓库的 `install.sh`（或 `topconf-figure setup`）。
