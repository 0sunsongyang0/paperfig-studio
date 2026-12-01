# paperfig-studio

**论文主图工作台**：从顶会参考图出发写好提示词，交给你在 Flow / ChatGPT 出图，再把结果 **1:1 复刻成可编辑的单页 PPT**，公式按论文字体排版，并自动用 WPS / PowerPoint 渲染核对。以 **MCP 服务 + CLI + Claude skill** 的形式提供，在 Claude Code 里一句 `/topconf-figure` 即可使用；已有的 PPT 想改成论文风格，用 `/ppt-paper-style`。

![完整流程示例：上为 AI 草图，下为 1:1 重建的可编辑 PPT（由 WPS 渲染）](docs/demo.png)

<sub>上：用 skill 写的提示词在 Flow/ChatGPT 生成的草图；下：skill 重建的可编辑 PPT（WPS Office 渲染）。文字均为原生文本框，公式用论文字体（newtxmath），小图标原样抠出，其余为原生形状。示例论文 RouteLite 为虚构，见 [examples/demo](skill/topconf-figure/examples/demo)。</sub>

## 它做什么

1. **找参考**：在 [Top-Conf Figure Gallery](https://github.com/qwdwqfwq/topconf-paper-figure-gallery) 的 3,000+ 张 ICLR / ICML / NeurIPS / CVPR / ACL / AAAI Figure 1 中检索 3–5 张版式参考（CLIP 图文向量 + BM25，本地运行）。
2. **写提示词并交给你**：提炼共性版式语法，组装完整的英文出图提示词，连同参考图交给你粘贴到 **Flow 网页版或 ChatGPT**——**不需要任何 API key 或 Flow2API**。
3. **1:1 转成可编辑 PPT**：每行文字按原图的字高、字宽、基线重新排版（字体自动匹配），公式用**论文实际使用的数学字体**（默认 newtxtext + newtxmath）排版后放回原位，小图标彩色抠出，面板/卡片/箭头/图表/表格为原生形状。
4. **自动核对**：用真实办公软件渲染对照——Linux 用 WPS（自动化私有实例，不影响你正在用的 WPS），Windows 用 PowerPoint / WPS，macOS 用 PowerPoint，都不可用时退回 LibreOffice。
5. **学术风格（去 AI 味）**：同一个重建脚本加 `--style academic`，保留布局、内容和小图标，把字体（面板标题黑体 + Arial 系、正文宋体 + Times 系，中英文分别设置）、字号层级、配色（色盲友好色板）、线宽、圆角、填充统一到论文图习惯；表格改三线表，标题移进图注。依据是对 180 张顶会 Figure 1 的统计，见 [academic-style.md](skill/topconf-figure/references/academic-style.md)。
6. **现有 PPT 改成科研风格**（skill `ppt-paper-style`）：任何 PPTX（PowerPoint/WPS 里画的框架图、AI 生成的幻灯片、其他工具导出的图）一条命令改成论文风格——解析主题色、去掉渐变/阴影/3D、字号收敛为 4 级、中英文论文字体、色盲友好配色、三线表；图片和图标原样保留，自定义矢量插画默认不改色。
7. **字体随身**：所用 TrueType 字体嵌入 PPTX（PowerPoint、LibreOffice 直接可用）；仓库自带 Liberation Serif / Sans、Roboto 和思源宋体 / 黑体子集，安装脚本免管理员装到用户字体目录（WPS 需要已安装的字体）；Times New Roman、Arial、宋体、黑体已安装时优先使用。
8. **（可选）放回论文**：备份 → 换图 → 按项目原流程编译 → 核对正文描述。

支持 **Linux、macOS、Windows**（Windows 原生，无需 WSL）。维护者在 Linux 上完整测试；macOS / Windows 的代码与安装脚本已适配，尚未在真机上运行过，详见部署指南。

## 快速开始

```bash
git clone https://github.com/0sunsongyang0/paperfig-studio.git
cd paperfig-studio
./install.sh            # Linux / macOS：依赖、检索数据、字体、skill、MCP 一次装好；需要 sudo 的系统包只提示不安装
./install.sh --check    # 只检查
```
Windows（PowerShell）：`powershell -ExecutionPolicy Bypass -File .\install.ps1`（加 `-Check` 只检查）。
然后在 Claude Code 里：

```
/topconf-figure 给我的论文画一张 Figure 1，论文在 paper/main.tex
/topconf-figure 把这张图转成可编辑 PPT，公式用论文字体
```

- **部署方式**（环境要求、手动安装、各 MCP 客户端配置、验证、更新卸载、常见问题）：[docs/DEPLOYMENT.md](docs/DEPLOYMENT.md)
- **使用说明**（三个使用场景、交接提示词怎么用、PPT 怎么改、演示示例、命令行用法、常见问题）：[docs/USAGE.md](docs/USAGE.md)

## 组成

| 路径 | 说明 |
| --- | --- |
| `src/server.mjs` · `src/core.mjs` · `src/cli.mjs` | MCP 服务（`figure_search` / `figure_view` / `figure_generate` / `figure_status`）与同功能 CLI |
| `vendor/` | 上游 FigureForge 检索代码（MIT，未修改） |
| `skill/topconf-figure/SKILL.md` | Claude skill：完整工作流 |
| `skill/ppt-paper-style/SKILL.md` | Claude skill：把现有 PPT 改成科研论文风格（调用 `restyle.py`） |
| `skill/topconf-figure/references/` | 提示词交接模板、PPT 重建与 1:1 复刻规程、学术风格（AI 味问题清单） |
| `skill/topconf-figure/scripts/figkit.py` | PPT 重建工具包：形状、按墨迹复刻文字（`trace_text`）、论文字体公式（`trace_math`）、图标抠图（`trace_icon`）、三线表、学术风格（`set_style`）、字体链与嵌入、渲染与对照 |
| `skill/topconf-figure/scripts/restyle.py` | 任意 PPTX → 论文风格的后处理（主题色解析、去效果、字号分级、字体、配色、三线表） |
| `skill/topconf-figure/scripts/measure.py` | 坐标网格、边框、取色、墨迹边界、字体匹配、论文数学字体识别、图片对照、AI 味指标（`style`）、色盲模拟（`cvd`） |
| `skill/topconf-figure/scripts/wps_export.py` | Linux 上通过 WPS RPC（pywpsrpc）自动导出，用于渲染核对 |
| `skill/topconf-figure/scripts/check_env.py` · `figpy` | 环境检查；选择正确的 Python 解释器 |
| `skill/topconf-figure/examples/demo/` | 虚构论文的完整流程：参考清单、提示词、AI 草图、1:1 / 学术风格重建脚本、对照图 |
| `skill/topconf-figure/examples/figkit-basics/` | 不依赖源图的小例子（冒烟测试） |
| `install.sh` · `install.ps1` | 一键部署（Linux/macOS · Windows） |
| `bin/topconf-figure.cmd` · `skill/.../scripts/figpy.cmd` | Windows 下的 CLI 与 Python 启动器 |
| `fonts/` | 自带字体（Liberation Serif / Sans、Roboto、Roboto Condensed、思源宋体 / 黑体 GB2312 子集）及其许可证 |
| `docs/` | 部署指南、使用说明、首页演示图 |

### MCP 工具

| 工具 | 作用 | 费用 |
| --- | --- | --- |
| `figure_search` | 按论文描述 + pattern / venue / year / tier 检索 | 免费 |
| `figure_view` | 返回参考图图像与本地路径 | 免费 |
| `figure_generate` | 组装提示词；`dry_run: true` 只返回提示词（交接模式），否则经 Flow2API 出图 | dry_run 免费 |
| `figure_status` | 检查检索数据与 Flow2API 连接 | 免费 |

## 致谢

本项目建立在 **[Top-Conf Figure Gallery](https://github.com/qwdwqfwq/topconf-paper-figure-gallery)** 与其中的 **FigureForge** 之上：参考图库、检索算法（CLIP + BM25 + RRF）以及出图提示词的结构都来自上游。没有这份精心整理的顶会 Figure 1 图库和开源的检索实现，就不会有这个项目。衷心感谢上游仓库的所有贡献者：

- **[qwdwqfwq](https://github.com/qwdwqfwq)**：项目作者与维护者，整理了数千张顶会 Figure 1 及其论文元数据，开发了 FigureForge 检索与初稿生成。
- **[timelic](https://github.com/timelic)**：画廊灯箱共享元素过渡动画，以及作者名单、图片/论文链接、等级角标等界面细节打磨。
- **[TansyZenix](https://github.com/TansyZenix)**：灯箱焦点限制、SVG 预览 sandbox 隔离、参考图卡片的键盘与无障碍支持，以及数据校验 CI。

同样感谢 **[pywpsrpc](https://github.com/timxx/pywpsrpc)**（MIT）让 Linux 上的 WPS 自动化成为可能，以及图库中每一篇论文的作者。如果这个工具对你有帮助，也请为上游仓库点一个 ⭐，并按上游要求引用：

```bibtex
@misc{topconf_figure_gallery,
  title  = {Top-Conf Figure Gallery: A Curated Gallery of Figure 1 / Teaser Designs from ICLR, ICML, NeurIPS, CVPR, ACL and AAAI (2023-2026)},
  year   = {2026},
  url    = {https://github.com/qwdwqfwq/topconf-paper-figure-gallery}
}
```

## 版权声明

- **本项目代码**：Copyright (c) 2026 0sunsongyang0 and paperfig-studio contributors，采用 [MIT 许可](LICENSE)。各源文件头部有 SPDX 标识。
- **上游代码**：`vendor/` 中的检索代码原样取自 Top-Conf Figure Gallery，`src/core.mjs` 中的提示词组装改编自 FigureForge；二者版权归 Top-Conf Figure Gallery contributors 所有（MIT），完整声明见 [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md)。
- **图库图片**：本仓库**不包含、不分发**任何图库图片；运行时按需从上游仓库下载到本地缓存，仅作版式参考。图片版权归原论文作者与出版方所有（多为 CC BY 4.0；AAAI 论文按学术合理使用收录），**不在**本项目 MIT 许可范围内，详见上游 [IMAGES_POLICY.md](https://github.com/qwdwqfwq/topconf-paper-figure-gallery/blob/main/IMAGES_POLICY.md)。本工具只借鉴版式语法，生成的提示词明确要求不复制任何参考图的内容、文字或图标；使用者应自行确保最终图件不侵犯他人权利。如需下架某张图，请联系上游仓库维护者。
- **自带字体**：`fonts/` 中的 Roboto、Roboto Condensed（Copyright 2011 Google Inc.，Apache-2.0）与 Liberation Sans / Serif（Copyright (c) 2010 Google Corporation、(c) 2012 Red Hat, Inc.，SIL OFL-1.1）按其各自许可证原样再分发；Noto Serif / Sans CJK SC（© Adobe，SIL OFL-1.1）为按 OFL 制作的 GB2312 子集（修改版，保留原名与许可）。均**不属于**本项目的 MIT 许可，详见 [fonts/README.md](fonts/README.md)。
- **演示素材**：`examples/demo` 中的论文 RouteLite、数字和表格均为虚构；`stage_b/ai_draft.png` 由维护者用本工具生成的提示词在图像生成服务中生成，仅用于演示工作流程。
- **第三方依赖**：npm / Python 依赖与外部工具（WPS、LibreOffice、TeX Live、字体等）由用户自行安装，各自遵循其许可证，见 [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md)。
- **商标**：WPS、Microsoft PowerPoint、ChatGPT、Flow、Claude 等名称为其各自所有者的商标，本项目与这些公司无隶属关系。
- **免责**：本软件按「原样」提供，不提供任何明示或暗示的担保；AI 生成的图件内容须由使用者自行核对其准确性。
