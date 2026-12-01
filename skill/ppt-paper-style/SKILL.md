---
name: ppt-paper-style
description: 把现有 PPT / PPTX 改成科研论文风格（去 AI 味）：中英文论文字体（Times/Arial 配宋体/黑体，每个文字 run 同时设 a:latin 与 a:ea）、字号收敛为 4 级、色盲友好配色、去渐变/阴影/3D、统一线宽箭头与圆角、表格改三线表；布局、内容、图片和图标原样保留，可选把图内大标题移到图注。用户说"把这个 PPT 改成论文风格/科研风格/学术风格""去掉 AI 味""PPT 里的图要放进论文"时使用。Restyle an existing PPTX into paper style, keeping layout, content and icons.
---

# 现有 PPT → 科研论文风格

工具来自同仓库的 topconf-figure skill（安装脚本会一起装好）：`$TF` = `<本 skill 目录>/../topconf-figure`（通常是 `~/.claude/skills/topconf-figure`）。Python 一律用 `"$TF/scripts/figpy"` 运行（Windows 用 `figpy.cmd`）。规则和依据见 `$TF/references/academic-style.md`。

## 先判断走哪条路
- **这份 PPT 是 topconf-figure 从 AI 草图 1:1 复刻出来的**（项目里有 `build.py`）→ 不用后处理，直接在构建脚本上切学术风格：`figpy build.py --style academic --render`（或 `FIGKIT_STYLE=academic figpy build.py`）。文字会按草图墨迹重新排版，效果比后处理好。
- **其他任何 PPT**（PowerPoint/WPS 里手画的框架图、AI 生成的幻灯片、FigureForge 等工具导出的图、组会/汇报里的图）→ 用下面的 `restyle.py`。

## 步骤
1. **环境**：`"$TF/scripts/figpy" "$TF/scripts/check_env.py"`；缺字体就运行仓库的安装脚本。
2. **备份并看原图**：不要覆盖用户的原文件，输出写到新文件（默认 `<原名>_academic.pptx`）。先看一眼原 PPT 属于哪类：
   - 方框加箭头的示意图 → 默认参数；
   - 插画较多（等轴测、卡通、手绘矢量图）→ 默认 `--colors shapes` 会保留自定义矢量图（freeform）的配色和线条；
   - 多页演示稿 → 各页标题保留（`--caption` 只对单页图生效），需要时用 `--slides` 选页。
3. **运行**：
   ```bash
   "$TF/scripts/figpy" "$TF/scripts/restyle.py" in.pptx [out.pptx] --render \
       [--caption] [--scheme mixed|serif|sans] [--colors shapes|palette|keep] [--palette okabe-ito|tol-light|tol-muted|tol-bright] [--levels 4]
   ```
   `--render` 会用 WPS / PowerPoint（都没有时用 LibreOffice）渲染第 1 页的前后两版，生成 `out.png` 和 `out_before_after.png`。
4. **读报告**：
   - `font:` 每类字体实际选了谁；
   - `shapes:` 去掉了多少阴影、发光、3D 效果和渐变；
   - `text:` 原有多少种字号、收敛成几级；
   - `contrast:` 有多少段文字为保证可读改了颜色；
   - `shrunk:` 换字体后放不下、被缩小的文本框；
   - `colour:` 每类色相映射到了色板的哪个颜色；
   - `colour-blind check`：色盲视角下各类填充之间的最小色差；
   - `caption:` 从图里移出去的标题。
5. **核对**：
   - 看 `out_before_after.png`，再把同一区域放大并排对比；
   - `"$TF/scripts/figpy" "$TF/scripts/measure.py" style before.png after.png`：四项指标应落在顶会图的 p10–p90 区间；
   - `measure.py cvd after.png cvd.png`：看三种色盲视角下的效果；
   - 有问题就调整参数重跑（见下表），不要在 PPT 里逐个手改。
6. **交付**：新 PPTX、前后对比图、`.caption.txt`（如有）。同时说明：用了哪些字体（WPS 不读嵌入字体，要装仓库 `fonts/` 里的字体；思源字体 PowerPoint 无法嵌入）；哪些没处理（图片、图表、SmartArt、图片里的文字）；哪些文本框被缩了字。

## 参数怎么选
| 现象 | 调整 |
| --- | --- |
| 想要全衬线（Times + 宋体）或全无衬线（Arial + 黑体） | `--scheme serif` / `--scheme sans`（默认 `mixed`：面板标题无衬线，其余衬线） |
| 自定义矢量插画也想统一配色 | `--colors palette`；完全不想动颜色用 `--colors keep` |
| 颜色太艳或太素 | 换色板：`--palette tol-muted`（素雅）、`tol-light`（粉彩，适合带文字的填充区）、`tol-bright` |
| 字号层级还是太多，或者压得太狠 | `--levels 3` / `--levels 5`；完全不改字号用 `--sizes keep`；按论文印刷尺寸统一用 `--sizes print`（会改粗细，慎用） |
| 单页图顶部有大标题横幅 | `--caption`：标题移到 `.caption.txt`，并裁掉顶部空带 |
| 线条粗细按别的版心宽度计算 | `--print-width 5.5`（NeurIPS / ICLR 正文宽度）；默认 6.75 in 为双栏通栏宽度 |
| 原 PPT 背景是有意设计的 | `--keep-background` |

## 规则
- **图片和小图标原样保留，不改材质**：位图一律不碰（包括 PPT 给图片加的效果）；`--colors shapes`（默认）下，自定义矢量图的颜色和线条也保持不变。
- **学术但不死板**：用克制的色彩层级（面板近白、方框浅色、边框同色系），面板标题取面板色系的深色调，保留适度圆角。不要为了"素"把所有东西改成黑白灰。
- **不改内容**：文字内容一个字都不改，只改字体、字号、颜色、线条和填充。图里的错别字或编造的数字要另外告诉用户，不要顺手改掉。
- 公式如果是图片就保持原样；需要论文字体的公式，用 topconf-figure 的 `math_pic` 重排。

## 已知限制
- 图表（chart）、SmartArt、图片里的文字不处理；
- 字号继承自母版或占位符、没写在 run 上的文字，只换字体，不改字号；
- 换字体后文字变宽时，只按所在文本框缩字（报告 `shrunk:`），不会挪动其他形状；居中或左对齐按原文本框来；
- 逐行拼出来的文本框（例如 1:1 复刻稿）换字体后，居中可能会偏 → 改用 `build.py --style academic`。
