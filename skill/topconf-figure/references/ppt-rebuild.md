# 阶段 B：位图 → 可编辑单页 PPT

输入：用户发回的图（PNG/JPG/WebP，原始分辨率），论文源文件或 PDF（核对内容与公式字体）。
输出：`<项目>/figures/<名字>_editable.pptx` + 渲染预览 + 原图对照图；生成脚本留在 `<项目>/figures/<名字>_pptx/build.py` 以便复现。

`$SK` = 本 skill 目录；用 `"$SK/scripts/figpy"` 运行 Python（有安装脚本建的虚拟环境就用它，否则用 python3）。

## B0 环境
`"$SK/scripts/figpy" "$SK/scripts/check_env.py"`，缺什么按提示装；没有 LibreOffice 也能生成 PPT，只是无法自检渲染（要告诉用户）。

## B1 测量（先量后画，不要凭感觉写坐标）
```bash
M="$SK/scripts/figpy $SK/scripts/measure.py"
$M info fig.png
$M grid fig.png grid.png --step 100                    # 看整体网格，读出各区大致坐标
$M grid fig.png zoom.png --crop 0 140 500 1116 --step 20 --scale 1.5   # 局部细网格
$M runs fig.png --row 600 --col 250                    # 面板/框的边框精确位置（深色像素段）
$M colors fig.png 26,600 37,800 60,200                 # 取色（中位数，避开文字）
$M fonts paper.pdf                                     # 论文实际嵌入的字体 → 公式前导
$M ink fig.png 60 330 260 420                          # 区域内文字墨迹的精确边界（自动分行）
$M fontmatch fig.png 200 140 570 200 "Difficulty Scoring" --bold   # 哪种字体最像（宽度比越接近 1 越好）
```
把结果整理成一张版式表：每个面板/框的像素框、填充/描边色、文字内容与角色（标题/表头/正文/注释）。坐标一律用**源图像素**。

## B2 公式字体
- 必须看**实际提交的 PDF**：`measure.py fonts`。类文件可能按引擎分支（例如某竞赛模板只在 pdfLaTeX 下加载 newtxmath，XeLaTeX 下不加载），文件夹里的旧 main.pdf 可能是另一个引擎编出来的。
- NewTXMI/txmiaX → figkit 默认（newtxtext + newtxmath）；其他字体用 `set_math_preamble(...)`，见 measure.py 的提示。
- 拿不准就截一段论文里的公式给用户确认"是不是这种字体"。

## B3 写构建脚本
以 `$SK/examples/demo/stage_b/build.py` 为模板（复制到项目里改），结构：
1. `prs, S = new_slide(W, H)`（W×H = 源图尺寸；要放到 16:9 而源图略矮时用 `oy` 居中）。
2. 常量：每种文字角色一个字号（`TITLE_PT, HEAD_PT, BODY_PT, NOTE_PT …`），配色表。
3. 每个面板一个组：`grp = S.add_group_shape(); g = grp.shapes`，面板内元素都加到 `g`。
4. 元素映射：
   | 原图元素 | figkit |
   | --- | --- |
   | 面板/卡片/胶囊 | `box(..., r=圆角)`，表头 `top_round`，悬挂标签 `bottom_round` |
   | 文字 | `text(...)` 或 `box(..., lines=...)`；单行短标签 `wrap=False` |
   | 粗箭头/细连线 | `block_arrow`、`poly(..., head=True)`、`elbow`（直角圆角）、`curve`、`fat_arrow` |
   | 小曲线图/坐标轴 | `poly` 画轴、刻度、曲线（数据用论文里的参数/数值算） |
   | 插画（照片、地图、复杂图标） | `crop_keyed`（去纯色背景）/ `crop_icon`（单色图标）/ `crop` → `picture` |
   | 公式、带上下标/希腊字母/函数记号的标签 | `math_pic(..., tex, size)`；表格单元格用 `TeX(r"$...$")` |
5. 能矢量化的都矢量化；只有画不出来的插画才裁剪成图片。

### 1:1 复刻（默认目标）
- **字体**：先用 `measure.py fontmatch` 对几段常规文字和粗体标题挑字体（AI 图常用窄体，如 Roboto Condensed）；`trace_text(family=[候选1, 候选2])` 会逐段自动挑字距最小的那个。
- **文字**：`trace_text(g, SRC, 区域, ["第一行", "第二行"], bold=...)`——字号由原图字高算、字距补到原图字宽、左缘和基线对齐（基线偏移按字体在 LibreOffice 中实测一次并缓存）；每行一个文本框。区域要**只框住文字**：边框、箭头尖、波浪底边、抗锯齿边会让字被压扁或放大，`save()` 的 `trace:` 报告会点名。
- **公式**：`trace_math(g, SRC, 区域, r"$...$")`——用论文字体排版，按原图公式的墨迹高度缩放、以墨迹中心对齐；Times 系数学字体比 AI 图的无衬线公式宽，会以宽度封顶（报告里显示为原高度的百分比），这是用论文字体的必然取舍。
- **小图标**（金币、对勾、叉号、机器人、大脑……）：`trace_icon(g, SRC, 区域, 名字)`——`ink_lines(color=True)` 自动找边界，`crop_keyed` 逐行估计背景（含渐变）去底，保留原色原样放回。图标是什么样，PPT 里就是什么样（学术风格也不改材质）。
- **形状细节**：渐变框 `box(..., grad=(上, 下))`；叠纸卡片 `doc_card`；任意轮廓 `shape_path`；箭头头部用 `poly(..., head_px=(长, 宽))` 按原图像素画；虚线样式 `dash="dot"/"dash"/"long"`；曲线、坐标轴的线宽和颜色照原图取样。
- **核对**：原图与渲染图同区域并排放大（见 demo 的做法），也可以对同一区域分别跑 `ink_lines` 比较坐标，误差应在几个像素内。
- **为两种风格做准备**：文字标 `role=`（title / panel / head / body / note），线标 `role=`（connector / axis / data），表格用 `table()`，叠纸卡片用 `doc_card(back=…)`，公式里的普通词用 `tex_text("…")`。1:1 输出不受影响，切到学术风格时直接可用。

### 学术风格（去 AI 味，见 academic-style.md）
用户觉得 1:1 版"AI 味重"时，**不要重写脚本**，在 `new_slide` 前加 `set_style("academic")`（或 `FIGKIT_STYLE=academic` 运行）：
- 布局、内容、小图标不变；字体按角色统一（默认 mixed：面板标题黑体 + Arial 系，其余宋体 + Times 系，每个 run 同时写 `a:latin` 与 `a:ea`），字号按印刷尺寸分四级（9 / 8 粗 / 8 / 7 pt，`print_width_in` 默认 6.75 in）；
- 颜色映射到色盲友好色板（默认 Okabe–Ito），面板近白、节点浅色、边框同色系；渐变改纯色，叠纸卡片改平整卡片，表格改三线表，线宽和箭头统一，圆角变小；
- 图内大标题移到 `<输出>.caption.txt`，并裁掉留下的空带；面板标题取面板色系的深色调；
- 检查 `save()` 报告里的 `font:` / `colour:` / `colour-blind check` / `shrunk:`，再用 `measure.py style` 与顶会图对比、`measure.py cvd` 看色盲效果，并和 1:1 版并排放大核对。
- 没有构建脚本的现成 PPT：`scripts/restyle.py`（见 `ppt-paper-style` skill）。

## B4 公式规则
- 判定：含希腊字母、上下标、函数记号（如 `F_c(d)`, `P(·)`, `\tau=0.5`）的一律 `math_pic`；纯计数标注（n=108、M=139）可保持普通文字，除非用户要求统一。
- 公式里夹的普通词用 `\textsf{...}`（与幻灯片无衬线字体协调），粗体彩色前缀如 `\textsf{\textbf{\textcolor[HTML]{34466C}{from Q1:}} call type }$c$`。
- 字号与周围文字相同（纯公式可 +0.5–1 pt，Times 系字面偏小）；`math_pic` 只在放不下时缩小，并记入缩字报告。
- 多行用 `\begin{tabular}{@{}c@{}}…\\…\end{tabular}`。
- 图片的替代文字里存了 TeX 源码；要改公式就改脚本重跑，不要在 PPT 里手改。

## B5 内容核对（交付前必做）
- 图里的每个数字、模型名、方法名都要能在论文里找到；原图（AI 生成）里有而论文没有的，删掉或问用户。
- 图像模型常拼错英文小字，重建时全部按论文改正。
- 改了版式（去掉连线、换主视觉）时，检查论文正文里描述这张图的句子是否仍然成立。

## B6 渲染自检
```python
save(prs, OUT)                     # 会列出被压缩超过 15% 的文字/公式 → 加大框或缩短文字
render(OUT, "render.png")          # 全自动：Windows PowerPoint→WPS（COM），macOS PowerPoint，Linux WPS（pywpsrpc）→ LibreOffice
compare("fig.png", "render.png", "compare.png")
```
逐区放大看：文字有无折行/溢出/重叠、公式是否和论文同款、箭头指向、配色、对齐。改完重跑，直到缩字报告清空或每条都说得通。

**用 WPS / PowerPoint 的实际效果自动核对**：`render()` 默认就用真实办公软件——Windows 通过 COM 驱动 PowerPoint 或 WPS（需 `pywin32`），macOS 通过 AppleScript 驱动 PowerPoint，Linux 通过 WPS 自带的 RPC 自动化接口（`pywpsrpc`，见 `scripts/wps_export.py`）。Linux 上会启动一个**私有 WPS 实例**：独立的 HOME、只复制非账号设置、强制多组件模式（WPS 默认的整合模式下 RPC 会报 0x80000008），导出 PDF 后只清理这个实例的进程，用户正在用的 WPS 不受影响。字体基线校准也按实际渲染器分别缓存。指定渲染器：`FIGKIT_RENDERER=wps|powerpoint|libreoffice`。
任意两张图（比如原图和某个软件导出的图）都可以用 `measure.py compare` 生成「原图 | 导出 | 差异热图」三联图并给出平均差异：
```bash
$M compare 原图.png 导出.png 对照.png
```

**字体**：`save()` 默认把幻灯片用到的字体（`a:latin` 和 `a:ea`，含粗体/斜体）以 PowerPoint 的 `.fntdata`（EOT）格式嵌入 PPTX——PowerPoint 和 LibreOffice 直接使用；大字体（中文 TrueType）只嵌入用到的字；CFF 轮廓的 OTF（思源、TeX Gyre）PowerPoint 无法嵌入，会跳过并在报告里说明。WPS 不读嵌入字体，只用已安装字体，所以交付时提醒用 WPS 的人安装仓库 `fonts/` 里的字体（或运行安装脚本）。字体查找不依赖 fontconfig：fontconfig → 系统字体目录（含 .ttc 字体集合）→ 仓库 `fonts/`，Windows/macOS 同样可用；`figkit.py fonts` 列出每个字体类在本机解析到的字体。

## B7 交付
发送 PPTX + `render.png`（+ `compare.png`；学术风格再加 1:1 与学术版的对比图和 `.caption.txt`），说明：哪些是图片（插画、公式）、怎么改公式、字体（`save()` 的 `font:` 行；Linux 上是 Liberation Sans/Serif 与思源宋体/黑体，Windows/macOS 上若装了 Times New Roman/Arial/宋体/黑体就用它们，字宽一致）、用哪个软件渲染核对过（`render()` 自动选；只退回到 LibreOffice 时要明说）。

## B8（可选）放回论文
- 用户选哪张图就用哪张；如果他选的是旧版或有明显瑕疵（断词、旧连线），先指出再按他的决定执行。
- 先备份将被覆盖的图、定稿 PDF、提交包；项目若有资源绑定清单（如 latex-project.json 的哈希），换图后重新 bind。
- 按项目原流程编译，核对页数、图所在页、正文描述句；覆盖定稿/提交包前先问用户。
