# 部署指南

本文说明如何在一台新机器上部署 paperfig-studio（MCP 服务 + CLI + Claude skill + PPT 重建工具）。整个流程**不需要任何 API key**；Flow2API 只在可选的「直连出图」模式里用到。

> 已在 Linux（Debian / Ubuntu 系）上完整测试。macOS 按下表安装理论可用但未测试；Windows 请在 **WSL2** 中部署。

## 1. 环境要求

| 组件 | 用途 | 必需？ | Ubuntu / Debian | macOS (Homebrew) |
| --- | --- | --- | --- | --- |
| Node.js ≥ 18 + npm | MCP 服务、检索、CLI | 必需 | `sudo apt install nodejs npm` | `brew install node` |
| Python ≥ 3.9 | PPT 重建工具（依赖由脚本装进虚拟环境） | 转 PPT 时必需 | `sudo apt install python3 python3-venv` | 系统自带或 `brew install python` |
| fontconfig + Liberation 字体 | 幻灯片默认字体（与 Arial 等宽） | 转 PPT 时必需 | `sudo apt install fontconfig fonts-liberation` | `brew install fontconfig && brew install --cask font-liberation` |
| pdfLaTeX + newtx / standalone / xcolor | 公式按论文字体排版 | 转 PPT 时必需 | `sudo apt install texlive-latex-extra texlive-fonts-extra` | `brew install --cask mactex-no-gui` |
| poppler-utils | 公式转 PNG、渲染、读取论文字体 | 转 PPT 时必需 | `sudo apt install poppler-utils` | `brew install poppler` |
| WPS Office for Linux + pywpsrpc | Linux 上用 WPS 自动渲染核对（`install.sh` 检测到 WPS 时自动把 pywpsrpc 装进虚拟环境） | Linux 推荐 | 官网下载 WPS Linux 版安装 | — |
| PowerPoint 或 WPS（Windows / macOS） | 用真实办公软件自动渲染核对（Windows 走 COM，需 `pip install pywin32`；macOS 走 AppleScript） | 推荐 | — | 装好 PowerPoint 即可 |
| LibreOffice | 以上都不可用时的渲染后备 | 可选 | `sudo apt install libreoffice-impress` | `brew install --cask libreoffice` |
| Roboto / Roboto Condensed | 演示示例的 1:1 字体（你自己的图按 `fontmatch` 选） | 可选 | `sudo apt install fonts-roboto` | `brew install --cask font-roboto font-roboto-condensed` |

只用第一阶段（找参考 + 写提示词）时，只需要 Node.js。

## 2. 一键部署

```bash
git clone https://github.com/0sunsongyang0/paperfig-studio.git
cd paperfig-studio
./install.sh            # 安装并注册
./install.sh --check    # 只检查，不做任何改动
```

`install.sh` 依次完成：

1. 检查 Node.js；
2. `npm install`（`.npmrc` 已跳过 onnxruntime 的 CUDA 下载）；
3. 下载检索数据与 CLIP 模型（约 85 MB，存到 `~/.local/share/topconf-figure`）；
4. 系统 Python 缺 `python-pptx / pillow / numpy / lxml` 时，在 `~/.local/share/topconf-figure/venv` 建虚拟环境并安装；
5. 把 skill 链接到 `~/.claude/skills/topconf-figure`、CLI 链接到 `~/.local/bin/topconf-figure`，并用 `claude mcp add -s user` 注册 MCP 服务（没有 `claude` 命令时打印配置片段）；
6. 运行环境检查，列出缺少的系统组件和对应安装命令。**需要 sudo 的系统包不会自动安装。**

装完系统包后再运行一次 `./install.sh --check`，所有必需项应显示 `[OK]`。

## 3. 手动部署

```bash
npm install
node src/cli.mjs setup                                             # 检索数据
mkdir -p ~/.claude/skills ~/.local/bin
ln -s "$PWD/skill/topconf-figure" ~/.claude/skills/topconf-figure  # Claude skill
ln -s "$PWD/src/cli.mjs" ~/.local/bin/topconf-figure                # CLI
python3 -m pip install python-pptx pillow numpy lxml               # 或放进你自己的虚拟环境
```

## 4. 注册 MCP 服务

任选你用的客户端：

- **Claude Code**
  ```bash
  claude mcp add -s user topconf-figure -- node /绝对路径/paperfig-studio/src/server.mjs
  claude mcp list        # 应显示 topconf-figure ... Connected
  ```
- **Claude Desktop、Cursor 等使用 JSON 配置的客户端**
  ```json
  { "mcpServers": { "topconf-figure": { "command": "node", "args": ["/绝对路径/paperfig-studio/src/server.mjs"] } } }
  ```
- **Codex CLI**（`~/.codex/config.toml`）
  ```toml
  [mcp_servers.topconf-figure]
  command = "node"
  args = ["/绝对路径/paperfig-studio/src/server.mjs"]
  ```
  Codex 的 skill 目录是 `~/.codex/skills/`，同样把 `skill/topconf-figure` 软链接过去。

更新代码后需要重启客户端或重连 MCP（Claude Code 里用 `/mcp`），新代码才会生效。

## 5. 验证部署

```bash
topconf-figure status                                                        # 检索数据是否就绪
skill/topconf-figure/scripts/figpy skill/topconf-figure/scripts/check_env.py # PPT 工具链逐项检查
skill/topconf-figure/scripts/figpy skill/topconf-figure/examples/figkit-basics/build.py --render
skill/topconf-figure/scripts/figpy skill/topconf-figure/examples/demo/stage_b/build.py --render
```
后两条分别在各自的 `out/` 目录生成可编辑 PPT 和渲染图；demo 还会更新 `stage_b/compare.png`（上为 AI 原图，下为重建结果）。

## 6. 可选：Flow2API 直连出图

默认不需要：skill 会把提示词交给你，你在 Flow 网页版或 ChatGPT 里出图。若想让 skill 直接出图（消耗 Flow 额度、失败不自动重试），先按 Flow2API 项目自身的说明部署，再用以下任一方式告诉本项目它的位置：

- 环境变量 `FLOW2API_MCP_DIR`（或分别设置 `FLOW2API_PYTHON`、`FLOW2API_SERVER`）；
- 在仓库根目录写一个只含该路径的 `.flow2api_dir` 文件（已被 git 忽略）。

`topconf-figure status` 会显示是否连通。

## 7. 更新与卸载

```bash
git pull && npm install                                  # 更新（之后重连 MCP）
claude mcp remove topconf-figure -s user                 # 卸载：注销 MCP
rm ~/.claude/skills/topconf-figure ~/.local/bin/topconf-figure
rm -rf ~/.local/share/topconf-figure ~/.cache/figkit     # 检索数据、虚拟环境、公式与字体校准缓存
```

## 8. 常见问题

| 现象 | 处理 |
| --- | --- |
| `npm install` 卡在 onnxruntime 下载 | 确认仓库里的 `.npmrc` 存在（`onnxruntime-node-install-cuda=skip`）；网络受限时为 npm 配置代理 |
| `topconf-figure setup` 或看参考图时下载失败 | 数据和图片来自 GitHub（raw.githubusercontent.com）与 Hugging Face，需能访问；也可设 `TOPCONF_GALLERY_DIR` 指向上游仓库的本地完整 clone |
| `check_env` 报找不到字体 | 安装后运行 `fc-cache -f`；或用 `FIGKIT_FONT` 指定一个已安装的 Arial 等宽字体 |
| 生成的 PPT 在 WPS 里断词 | 打开 PPT 的电脑缺少 PPT 里用到的字体；安装同名字体（Linux 下 WPS 不会把 Arial 映射到 Liberation Sans，所以默认就用 Liberation Sans） |
| 公式渲染报 `pdflatex failed` | 运行 `check_env.py` 看缺哪个 TeX 宏包（newtx / standalone / xcolor） |
| 没有可用的渲染器 | PPT 仍能生成，只是无法自动渲染对照图；可在 PowerPoint / WPS 里「导出为图片」后用 `measure.py compare` 对照 |
| 想指定渲染器 | 设环境变量 `FIGKIT_RENDERER=powerpoint` / `wps` / `libreoffice`；Windows 的 PowerPoint/WPS 渲染需要 `pip install pywin32` |
| Linux 上 WPS 渲染失败或卡住 | 先确认 WPS 能正常打开并已接受用户协议；渲染用的是私有实例（`~/.cache/figkit/wpshome`），不会影响你正在用的 WPS；残留进程可用 `figpy scripts/wps_export.py --cleanup` 清理，失败时会自动退回 LibreOffice |
