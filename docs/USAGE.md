# 使用说明

paperfig-studio 的入口是 Claude skill `topconf-figure`。在 Claude Code（或其他支持 skill + MCP 的客户端）里输入 `/topconf-figure` 加上你的需求即可。部署见 [DEPLOYMENT.md](DEPLOYMENT.md)。

## 整体流程

```
论文 / 需求 ──► 阶段 A：检索 3–5 张顶会参考 → 版式指南 → 提示词
                        │  （skill 把参考图和提示词交给你，然后停下）
                        ▼
              你在 Flow / ChatGPT 里出图，把原图发回
                        │
                        ▼
              阶段 B：1:1 重建为可编辑单页 PPT（公式用论文字体）
                        │
                        ▼
              （可选）放回论文：备份 → 换图 → 重新编译
```

## 场景一：从论文开始画 Figure 1

**你提供**：论文（`.tex` / `.md` / PDF 都行）或一段方法与结果的描述；可选的比例（默认 16:9）、目标会议、配色偏好。

```
/topconf-figure 给我的论文画一张 Figure 1，论文在 paper/main.tex
```

**你得到**：
1. 参考图清单：3–5 张版式相容的顶会 Figure 1，附标题、会议年份、借鉴点和本地图片路径；
2. 一段完整的英文提示词（版式指南 + 论文关键内容）；
3. 使用步骤。

**接下来你要做的**：
1. 打开 Flow（labs.google/flow）或支持出图的 ChatGPT，新建项目/对话；
2. 先上传清单里的参考图，再粘贴提示词，比例选 16:9；
3. 不满意可以让它「保持版式，只改 X」再出一版。图里英文小字拼错没关系，下一步会全部重写；
4. 选一张最满意的，**用原始分辨率**发回给 skill（不要截图缩小）。

> 想改版式：直接说「参考图换成更偏 pipeline 的」「三栏改成四栏」「颜色更克制」之类，skill 会调整指南后重新给提示词。检索、看图、拼提示词都免费，不消耗任何额度。

## 场景二：把图转成可编辑 PPT（1:1 复刻）

**你提供**：一张图（场景一出的图、别的工具出的图、截图都行），最好附上论文，用来核对内容和公式字体。

```
/topconf-figure 把这张图转成可编辑 PPT，公式用论文字体
```

**你得到**（默认放在你项目的 `figures/` 下）：
- `<名字>_editable.pptx`：单页可编辑 PPT；
- 渲染预览 PNG 和对照图（上为原图，下为重建结果）。渲染全自动、优先用真实办公软件：Windows 用 PowerPoint（其次 WPS），macOS 用 PowerPoint，Linux 用 WPS（都不可用时退回 LibreOffice），对照图上会标明；
- `build.py` 重建脚本，改完可一键重新生成。

**重建方式**：
- **文字**：每一行按原图的字高、字宽、基线重新排版，字体按原图自动挑选（如 Roboto / Roboto Condensed），所以位置和大小与原图一致，且都是可编辑文本框；
- **公式**：凡含希腊字母、上下标、函数记号的标签，一律用**论文实际使用的数学字体**排版（默认 newtxtext + newtxmath，会先从论文 PDF 识别），以透明图片覆盖在原位置；图片的「替代文字」里存有 TeX 源码；
- **小图标**（金币、对勾、机器人、图标、地图等）：从原图彩色抠出、去掉背景后原样放回；
- **其余**（面板、卡片、进度条、箭头、曲线图、表格、图例）：全部是原生形状，颜色、渐变、线宽、箭头大小按原图取样；
- 图里的数字和名称会与论文逐项核对，原图（AI 生成）里编造的内容会删掉或问你。

**怎么改**：
- 文字、方框、箭头、颜色：直接在 PowerPoint / WPS 里改；
- 公式：告诉 skill 改哪条，或改 `build.py` 里对应的 TeX 后重新运行；
- 整体重新生成：`skill/topconf-figure/scripts/figpy build.py --render`。

**字体**：生成的 PPT 已**内嵌**所用的 TrueType 字体，PowerPoint（Windows/macOS）和 LibreOffice 打开即显示原样，不必安装（思源宋体/黑体是 CFF 字体，PowerPoint 无法嵌入，需要安装）。WPS 不读取内嵌字体，用 WPS 打开的电脑需要安装这些字体：运行安装脚本，或把仓库的 `fonts/` 文件夹发过去双击安装。

## 场景二（续）：AI 味太重 → 学术风格

```
/topconf-figure 这张 PPT AI 味太重，改成论文风格
```

同一个重建脚本切换到学术风格（`set_style("academic")`，或 `FIGKIT_STYLE=academic` 运行），**布局、内容和小图标都不变**（图标按草图原样保留，不改材质），只统一"论文味"：

- **字体按角色统一**：面板标题用黑体 + Arial 系，其余用宋体 + Times 系（`scheme="mixed"`，也可选全衬线 `serif` 或全无衬线 `sans`）。每个文字 run 同时设置英文字体（`a:latin`）和中文字体（`a:ea`），中英混排正确。电脑上装了 Times New Roman / Arial / 宋体 / 黑体就优先用它们，否则用仓库自带的 Liberation Serif / Sans（字宽与 TNR / Arial 相同）和思源宋体 / 黑体；
- **字号分四级**：按论文里的印刷尺寸换算（面板标题 9 pt、组件名 8 pt 粗、正文 8 pt、注释 7 pt，默认图宽 6.75 in），不再一处一个字号，也不再满屏粗体；
- **配色**：映射到色盲友好色板（默认 Okabe–Ito），面板接近白色、方框浅色、描边同色系；面板标题取面板的深色调；自动做色盲模拟检查；
- **去掉 AI 痕迹**：渐变改纯色，波浪叠纸卡片改平整卡片，表格改三线表，线宽和箭头统一，圆角变小，图内大标题移进图注（另存为 `.caption.txt`）。

示例见 `skill/topconf-figure/examples/demo/stage_b/before_after.png`（上为 1:1 版，下为学术风格版）。问题清单和每一项的依据见 [references/academic-style.md](../skill/topconf-figure/references/academic-style.md)。

## 场景二（再续）：任意现有 PPT → 科研风格

不是本工具复刻出来的 PPT 也能改：PowerPoint/WPS 里自己画的框架图、AI 生成的幻灯片、FigureForge 等工具导出的图、组会汇报稿。

```
/ppt-paper-style 把 figures/framework.pptx 改成论文风格，标题放到图注里
```

skill 会运行 `restyle.py`，输出新的 `<原名>_academic.pptx`（不覆盖原文件）和前后对比图：

- 主题色（含亮度修饰）、渐变、主题自带的阴影/发光/3D 都解析成纯色，阴影和 3D 去掉；
- 字号按字符数收敛为最多 4 级（标题单独保留），每段文字按角色换成论文字体（中英文分别设置），去掉字距微调；换字体后放不下的文本框自动缩字并报告；
- 方框、面板、连接线、表格和文字的颜色映射到色盲友好色板；**图片和小图标原样保留**，自定义矢量插画（等轴测图、手绘图标）默认也不改色（`--colors palette` 才统一）；
- 表格改三线表；线宽、箭头统一，圆角变小；
- 多页演示稿保留各页标题；单页图可以把顶部大标题移到图注（`--caption`）。

图表（chart）、SmartArt 和图片里的文字不处理。由本工具 1:1 复刻出来的 PPT 请直接用 `build.py --style academic` 重建，效果更好。

## 场景三：放回论文

```
/topconf-figure 把这版导出成 PNG，替换论文里的 Figure 1
```

skill 会：先备份将被覆盖的图、定稿 PDF 和提交包 → 换图（项目有资源绑定清单时同步更新哈希）→ 按项目原有流程编译 → 核对页数、图所在页和正文里描述这张图的句子。覆盖定稿或提交包之前会先问你。

## 演示：一篇虚构论文的完整流程

`skill/topconf-figure/examples/demo/` 用虚构论文 RouteLite 完整走了一遍：

| 文件 | 内容 |
| --- | --- |
| `stage_a/paper.md` | 交给提示词的论文关键内容 |
| `stage_a/references.md` | 检索到的 4 张顶会参考（只存链接，不存图片） |
| `stage_a/guide.md` | 从参考图提炼的版式指南 |
| `stage_a/prompt.txt` | 交给用户粘贴到 Flow / ChatGPT 的提示词 |
| `stage_b/ai_draft.png` | 用户出的 AI 草图 |
| `stage_b/build.py` | 1:1 重建脚本 |
| `stage_b/compare.png` | 上：AI 草图；下：重建后的可编辑 PPT |

## 不用 Claude，直接用命令行

```bash
topconf-figure search "your paper title and abstract" -p framework,pipeline -k 12   # 检索参考
topconf-figure show <id> <id>                                                        # 下载参考图并打印路径
topconf-figure prompt --paper-file paper.md --guide-file guide.md --target overview -r <id> -r <id>   # 组装提示词
```
PPT 重建：复制 `examples/demo/stage_b/build.py`，按 `references/ppt-rebuild.md` 修改后运行。Windows 上把下面的 `figpy` 换成 `figpy.cmd`、路径分隔符换成 `\`。测量工具：

```bash
M="skill/topconf-figure/scripts/figpy skill/topconf-figure/scripts/measure.py"
$M grid fig.png grid.png --step 100          # 叠加坐标网格
$M ink fig.png x0 y0 x1 y1                   # 文字墨迹的精确边界
$M fontmatch fig.png x0 y0 x1 y1 "文字" --bold   # 最像原图的字体
$M colors fig.png 100,200 300,400            # 取色
$M fonts paper.pdf                           # 论文的数学字体
```

## 常见问题

**需要 Flow2API 或任何 API key 吗？** 不需要。默认把提示词交给你手动出图；Flow2API 只是可选的直连模式。

**参考图会被放进我的图里吗？** 不会。参考图只用来提炼版式语法（分区、配色、线条、层级），提示词明确要求不复制任何参考图的内容、文字或图标。

**公式字体怎么确定的？** 从论文实际提交的 PDF 里读取嵌入字体（`measure.py fonts`）；注意有些模板会按编译引擎切换字体，所以一定要用实际提交的那份 PDF。

**WPS 打开后文字断行或错位？** WPS 不使用 PPT 里内嵌的字体，说明这台电脑缺少 PPT 里用的字体：运行安装脚本或安装仓库 `fonts/` 里的字体即可。

**支持 Windows 和 macOS 吗？** 支持，提供 `install.ps1`（Windows）和 `install.sh`（macOS/Linux）。字体查找、PDF 栅格化都有不依赖 Linux 工具的实现；渲染核对在 Windows 用 PowerPoint/WPS，macOS 用 PowerPoint。维护者只在 Linux 上实测过，其他平台的问题欢迎提 Issue。

**在 Linux 上是用 WPS 核对的吗？** 是的，自动完成：通过 WPS 自带的 RPC 自动化接口（pywpsrpc）启动一个私有的 WPS 实例导出，不会打扰你正在用的 WPS。也可以对任意两张图运行 `measure.py compare 原图.png 导出.png 对照.png`，得到「原图 | 导出 | 差异热图」三联图。

**AI 草图上的数字能直接用吗？** 不能直接用。重建时会和论文逐项核对，论文里没有的组件或数字会删掉或询问你。
