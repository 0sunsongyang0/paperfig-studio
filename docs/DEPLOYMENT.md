# 部署指南

本文说明如何在一台新机器上部署 paperfig-studio（MCP 服务 + CLI + Claude skill + PPT 重建工具 + 字体）。整个流程**不需要任何 API key**，也**不需要管理员权限**；Flow2API 只在可选的「直连出图」模式里用到。

| 平台 | 安装脚本 | 测试情况 |
| --- | --- | --- |
| Linux（Debian / Ubuntu 系） | `./install.sh` | 维护者完整测试（含 WPS 自动渲染核对） |
| macOS | `./install.sh` | 支持；脚本与代码已适配，维护者未在真机上测试 |
| Windows 10 / 11 | `install.ps1` | 支持（原生，无需 WSL）；脚本与代码已适配，维护者未在真机上测试 |

> 「已适配」指：字体查找不依赖 fontconfig（扫描系统字体目录 + 仓库自带字体），PDF 栅格化不依赖 poppler（自动改用 pypdfium2），LibreOffice / PowerPoint / WPS 按各平台的默认位置与自动化接口调用。这些替代路径已在 Linux 上关闭 fontconfig 和 poppler 模拟验证，生成的 PPT 与正常路径一致（全部形状位置误差 < 0.5 px）。PowerPoint（Windows/macOS）和 WPS（Windows）的自动渲染接口尚未在真机上运行过，遇到问题请提 Issue。

## 1. 环境要求

| 组件 | 用途 | 必需？ | Ubuntu / Debian | macOS | Windows |
| --- | --- | --- | --- | --- | --- |
| Node.js ≥ 18 + npm | MCP 服务、检索、CLI | 必需 | `sudo apt install nodejs npm` | `brew install node` | [nodejs.org](https://nodejs.org) 安装包 |
| Python ≥ 3.9 | PPT 重建工具 | 转 PPT 时必需 | `sudo apt install python3 python3-venv` | 系统自带或 `brew install python` | [python.org](https://www.python.org) 安装包（勾选 Add to PATH） |
| Python 包 | python-pptx、Pillow、NumPy、lxml、fontTools、pypdfium2、pypdf（+ Linux 有 WPS 时 pywpsrpc，Windows 上 pywin32） | 转 PPT 时必需 | 安装脚本自动装进专用虚拟环境 | 同左 | 同左 |
| 字体 | 1:1 复刻：Roboto、Roboto Condensed、Liberation Sans；学术风格：Liberation Serif / Sans、思源宋体 / 黑体（Noto Serif / Sans CJK SC，GB2312 子集） | 转 PPT 时必需 | **仓库自带**，安装脚本装到用户字体目录（中文子集只在系统没有宋体/黑体类字体时安装） | 同左（系统已有宋体-简/黑体-简则用系统的） | 同左（系统已有宋体/黑体则用系统的） |
| pdfLaTeX + newtx / standalone / xcolor | 公式按论文字体排版 | 转 PPT 时必需 | `sudo apt install texlive-latex-extra texlive-fonts-extra` | `brew install --cask mactex-no-gui` | [MiKTeX](https://miktex.org)（缺的宏包首次使用时自动装）或 TeX Live |
| poppler-utils | PDF 栅格化、读论文字体 | 可选（没有就用 pypdfium2 / pypdf） | `sudo apt install poppler-utils` | `brew install poppler` | 不需要 |
| 真实办公软件 | 自动渲染核对 | 推荐 | WPS Office for Linux | Microsoft PowerPoint | PowerPoint 或 WPS |
| LibreOffice | 以上都不可用时的渲染后备 | 可选 | `sudo apt install libreoffice-impress` | `brew install --cask libreoffice` | [libreoffice.org](https://www.libreoffice.org) |

只用第一阶段（找参考 + 写提示词）时，只需要 Node.js。

## 2. 一键部署

**Linux / macOS**
```bash
git clone https://github.com/0sunsongyang0/paperfig-studio.git
cd paperfig-studio
./install.sh            # 安装并注册
./install.sh --check    # 只检查，不做任何改动
```

**Windows（PowerShell）**
```powershell
git clone https://github.com/0sunsongyang0/paperfig-studio.git
cd paperfig-studio
powershell -ExecutionPolicy Bypass -File .\install.ps1          # 安装并注册
powershell -ExecutionPolicy Bypass -File .\install.ps1 -Check   # 只检查
```

安装脚本依次完成（两个平台步骤相同）：

1. 检查 Node.js；
2. `npm install`（`.npmrc` 已跳过 onnxruntime 的 CUDA 下载）；
3. 下载检索数据与 CLIP 模型（约 85 MB，存到 `~/.local/share/topconf-figure`，Windows 为 `%USERPROFILE%\.local\share\topconf-figure`）；
4. 在该目录下建 Python 虚拟环境 `venv`，安装 PPT 工具需要的包；
5. 把仓库 `fonts/` 里的字体装到**当前用户**的字体目录（Linux `~/.local/share/fonts/paperfig-studio` 并刷新字体缓存；macOS `~/Library/Fonts`；Windows `%LOCALAPPDATA%\Microsoft\Windows\Fonts` 并写入当前用户注册表）。系统里已有同名字体文件的会跳过；思源宋体/黑体子集只在系统里没有任何宋体/黑体类字体（宋体、黑体、宋体-简、黑体-简、完整的思源/Noto CJK 等）时才装，装哪些由 `figkit.py fonts --install-list` 决定；
6. 注册两个 skill（`topconf-figure`、`ppt-paper-style`；Linux/macOS 软链接，Windows 目录联接）、CLI，以及用 `claude mcp add -s user` 注册 MCP 服务（没有 `claude` 命令时打印配置片段）；
7. 运行环境检查，列出缺少的组件和对应安装命令。**需要系统管理员权限的软件（TeX、办公软件等）只提示不安装。**

装完字体后，请重启正在运行的 WPS / PowerPoint / LibreOffice，它们才能看到新字体。

## 3. 手动部署

```bash
npm install
node src/cli.mjs setup                                   # 检索数据
python3 -m venv ~/.local/share/topconf-figure/venv       # Windows: py -3 -m venv %USERPROFILE%\.local\share\topconf-figure\venv
~/.local/share/topconf-figure/venv/bin/python -m pip install python-pptx pillow numpy lxml fonttools pypdfium2 pypdf
#   Linux + WPS 再加 pywpsrpc；Windows 再加 pywin32
```
- 字体：把 `fonts/*.ttf` 装到系统（双击安装或复制到用户字体目录）。
- Skill：把 `skill/topconf-figure` 和 `skill/ppt-paper-style` 链接或复制到 `~/.claude/skills/` 下同名目录（Windows：`%USERPROFILE%\.claude\skills\`）。`ppt-paper-style` 调用的是 `topconf-figure/scripts/` 里的工具，两者要放在同一个 skills 目录下。
- CLI：Linux/macOS 链接 `src/cli.mjs` 到 PATH 里的 `topconf-figure`；Windows 把仓库的 `bin` 目录加入 PATH（内含 `topconf-figure.cmd`）。

## 4. 注册 MCP 服务

任选你用的客户端（路径换成你的仓库绝对路径）：

- **Claude Code**
  ```bash
  claude mcp add -s user topconf-figure -- node /绝对路径/paperfig-studio/src/server.mjs
  claude mcp list        # 应显示 topconf-figure ... Connected
  ```
- **Claude Desktop、Cursor 等使用 JSON 配置的客户端**（Windows 路径里的 `\` 要写成 `\\`）
  ```json
  { "mcpServers": { "topconf-figure": { "command": "node", "args": ["/绝对路径/paperfig-studio/src/server.mjs"] } } }
  ```
- **Codex CLI**（`~/.codex/config.toml`）
  ```toml
  [mcp_servers.topconf-figure]
  command = "node"
  args = ["/绝对路径/paperfig-studio/src/server.mjs"]
  ```
  Codex 的 skill 目录是 `~/.codex/skills/`，同样把 `skill/topconf-figure` 链接过去。

更新代码后需要重启客户端或重连 MCP（Claude Code 里用 `/mcp`），新代码才会生效。

## 5. 字体是怎么处理的

- **测量**：figkit 按「fontconfig → 系统字体目录（含 .ttc 字体集合）→ 仓库 `fonts/`」的顺序找字体文件，用来计算字号和字距，所以即使字体没装上也能正确排版；不依赖 fontconfig，Windows/macOS 同样可用。中英混排时汉字用中文字体测宽，其余用英文字体测宽。
- **选哪种字体（学术风格）**：按字体类的回退链取第一个已安装的——英文衬线 Times New Roman → Liberation Serif → TeX Gyre Termes …；英文无衬线 Arial → Liberation Sans → Helvetica …；宋体 SimSun → 宋体-简 → 思源宋体；黑体 SimHei → 黑体-简 → 思源黑体。商业字体只在已安装时使用、绝不打包。`python3 skill/topconf-figure/scripts/figkit.py fonts` 查看本机的结果；`FIGKIT_PORTABLE=1` 只用仓库自带字体。每个文字 run 同时写英文字体（`a:latin`）和中文字体（`a:ea`），并带 panose 信息，缺字体时办公软件能找相近的替代。
- **嵌入**：生成的 `.pptx` 会把用到的 TrueType 字体（及其粗体/斜体）**嵌入文件**，大的中文 TrueType 字体只嵌入用到的字。PowerPoint（Windows/macOS）和 LibreOffice 打开时直接使用嵌入字体，对方电脑不必安装。思源宋体/黑体、TeX Gyre 是 CFF 轮廓的 OpenType，PowerPoint 无法嵌入，会在 `save()` 报告里注明。
- **WPS**：WPS 不读取 `.pptx` 里的嵌入字体（已在 WPS for Linux 12 上验证），只用系统已安装的字体。所以用 WPS 打开的电脑需要装这些字体：运行安装脚本，或把仓库的 `fonts/` 文件夹发给对方双击安装。
- **中文字体为什么是子集**：完整的思源 SC 字体每个字重 16–27 MB；仓库只带 Regular 字重的 GB2312 子集（6763 个汉字加符号，宋体 4.1 MB + 黑体 3.0 MB），粗体由办公软件合成。系统里有完整的中文字体时优先用系统的。
- 字体许可见 [fonts/README.md](../fonts/README.md)：Roboto 系列为 Apache-2.0，Liberation Sans / Serif 与思源（Noto CJK）为 OFL-1.1，均允许再分发；Roboto 与 Liberation 允许嵌入。

## 6. 验证部署

**Linux / macOS**
```bash
topconf-figure status                                                        # 检索数据是否就绪
skill/topconf-figure/scripts/figpy skill/topconf-figure/scripts/check_env.py # 工具链逐项检查
skill/topconf-figure/scripts/figpy skill/topconf-figure/examples/demo/stage_b/build.py --render
```
**Windows**
```bat
bin\topconf-figure.cmd status
skill\topconf-figure\scripts\figpy.cmd skill\topconf-figure\scripts\check_env.py
skill\topconf-figure\scripts\figpy.cmd skill\topconf-figure\examples\demo\stage_b\build.py --render
```
最后一条会在 `examples/demo/stage_b/out/` 生成可编辑 PPT 和渲染图，并更新 `stage_b/compare.png`（上为 AI 原图，下为重建结果，标注了用哪个软件渲染）。

## 7. 渲染核对用哪个软件

`render()` 全自动选择，并在对照图上标注：

| 平台 | 优先 | 其次 | 后备 |
| --- | --- | --- | --- |
| Linux | WPS（通过 WPS 自带的 RPC 接口 / pywpsrpc，启动一个私有实例，不影响你正在用的 WPS） | — | LibreOffice |
| Windows | PowerPoint（COM，需 pywin32） | WPS（COM） | LibreOffice |
| macOS | PowerPoint（AppleScript） | — | LibreOffice |

指定渲染器：环境变量 `FIGKIT_RENDERER=wps` / `powerpoint` / `libreoffice`。

## 8. 可选：Flow2API 直连出图

默认不需要：skill 会把提示词交给你，你在 Flow 网页版或 ChatGPT 里出图。若想让 skill 直接出图（消耗 Flow 额度、失败不自动重试），先按 Flow2API 项目自身的说明部署，再用以下任一方式告诉本项目它的位置：环境变量 `FLOW2API_MCP_DIR`（或分别设置 `FLOW2API_PYTHON`、`FLOW2API_SERVER`），或在仓库根目录写一个只含该路径的 `.flow2api_dir` 文件（已被 git 忽略）。`topconf-figure status` 会显示是否连通。

## 9. 更新与卸载

```bash
git pull && npm install                                  # 更新（之后重连 MCP）
claude mcp remove topconf-figure -s user                 # 卸载：注销 MCP
rm ~/.claude/skills/topconf-figure ~/.claude/skills/ppt-paper-style ~/.local/bin/topconf-figure
rm -rf ~/.local/share/topconf-figure ~/.cache/figkit     # 检索数据、虚拟环境、公式与字体校准缓存
```
Windows 上对应删除 `%USERPROFILE%\.claude\skills\topconf-figure` 与 `ppt-paper-style`（目录联接）、`%USERPROFILE%\.local\share\topconf-figure`、`%USERPROFILE%\.cache\figkit`。安装脚本装的字体可在系统「字体」设置里卸载（文件名与仓库 `fonts/` 相同）。

## 10. 常见问题

| 现象 | 处理 |
| --- | --- |
| `npm install` 卡在 onnxruntime 下载 | 确认仓库里的 `.npmrc` 存在（`onnxruntime-node-install-cuda=skip`）；网络受限时为 npm 配置代理 |
| `topconf-figure setup` 或看参考图时下载失败 | 数据和图片来自 GitHub（raw.githubusercontent.com）与 Hugging Face，需能访问；也可设 `TOPCONF_GALLERY_DIR` 指向上游仓库的本地完整 clone |
| `check_env` 报找不到字体 | 运行安装脚本；Linux 上装完后可运行 `fc-cache -f`；也可用 `FIGKIT_FONT_DIRS` 指向含字体的文件夹 |
| WPS 里断词或字体不对 | 那台电脑没装 PPT 用到的字体（WPS 不读嵌入字体）：运行安装脚本或安装 `fonts/` 里的字体 |
| 公式渲染报 `pdflatex failed` | 运行 `check_env` 看缺哪个 TeX 宏包（newtx / standalone / xcolor）；MiKTeX 请允许它自动安装宏包 |
| Windows 上 PowerShell 拒绝运行脚本 | 用 `powershell -ExecutionPolicy Bypass -File .\install.ps1` 运行（只对这一次生效） |
| Linux 上 WPS 渲染失败或卡住 | 确认 WPS 能正常打开并已接受用户协议；渲染用的是私有实例（`~/.cache/figkit/wpshome`），失败会自动退回 LibreOffice；残留进程可用 `figpy scripts/wps_export.py --cleanup` 清理 |
| macOS 上 PowerPoint 渲染弹出授权提示 | 首次通过 AppleScript 控制 PowerPoint 时系统会询问「允许终端控制 Microsoft PowerPoint」，允许即可 |
| 没有任何渲染器 | PPT 仍能生成，只是无法自动渲染对照图；可在 PowerPoint / WPS 里「导出为图片」后用 `measure.py compare` 对照 |
