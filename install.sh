#!/usr/bin/env bash
# SPDX-License-Identifier: MIT
# Copyright (c) 2026 0sunsongyang0 and paperfig-studio contributors
# One-shot setup for topconf-figure: MCP server + CLI + Claude skill + editable-PPTX tools.
# Flow2API is NOT required — without it the skill hands you a prompt for Flow / ChatGPT.
#
#   ./install.sh           install what can be installed in user space, then report system tools
#   ./install.sh --check   report only; change nothing
set -euo pipefail
REPO="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
DATA="${TOPCONF_FIGURE_HOME:-$HOME/.local/share/topconf-figure}"
SKILL_SRC="$REPO/skill/topconf-figure"
CHECK=0; [ "${1:-}" = "--check" ] && CHECK=1

say() { printf '\n== %s\n' "$*"; }
run() { if [ "$CHECK" = 1 ]; then echo "  (would run) $*"; else echo "  \$ $*"; "$@"; fi; }

say "1/6 Node.js"
if ! command -v node >/dev/null; then
  echo "  node not found: install Node.js >= 18 (nodejs.org, 'sudo apt install nodejs npm' or 'brew install node'), then re-run"
  exit 1
fi
echo "  node $(node -v)"

say "2/6 npm dependencies"
if [ -d "$REPO/node_modules/@modelcontextprotocol" ]; then echo "  already installed"
else run npm --prefix "$REPO" install; fi

say "3/6 retrieval data (CLIP model + index, ~85 MB, one-time)"
if [ -d "$DATA" ] && [ -n "$(ls -A "$DATA" 2>/dev/null)" ]; then echo "  present in $DATA"
else run node "$REPO/src/cli.mjs" setup; fi

say "4/6 Python packages for the PPT tools"
if python3 -c "import pptx, PIL, numpy, lxml" 2>/dev/null; then
  echo "  system python3 already has python-pptx, pillow, numpy, lxml"
elif [ -x "$DATA/venv/bin/python" ] && "$DATA/venv/bin/python" -c "import pptx, PIL, numpy, lxml" 2>/dev/null; then
  echo "  venv ready: $DATA/venv"
else
  run python3 -m venv "$DATA/venv"
  run "$DATA/venv/bin/pip" install -q python-pptx pillow numpy lxml
fi

if [ "$(uname)" = "Linux" ] && { command -v wpp >/dev/null || [ -d /opt/kingsoft/wps-office ]; }; then
  PY="$DATA/venv/bin/python"; [ -x "$PY" ] || PY=python3
  if "$PY" -c "import os, pywpsrpc; os._exit(0)" 2>/dev/null; then
    echo "  WPS automation (pywpsrpc) ready"
  else
    echo "  WPS for Linux found: installing pywpsrpc so slides are render-checked in WPS automatically"
    [ -x "$DATA/venv/bin/python" ] || run python3 -m venv "$DATA/venv"
    run "$DATA/venv/bin/pip" install -q pywpsrpc python-pptx pillow numpy lxml
  fi
fi

say "5/6 skill, CLI and MCP registration"
if [ -e "$HOME/.claude/skills/topconf-figure" ]; then echo "  skill: $HOME/.claude/skills/topconf-figure"
else run mkdir -p "$HOME/.claude/skills"; run ln -s "$SKILL_SRC" "$HOME/.claude/skills/topconf-figure"; fi
if [ -e "$HOME/.local/bin/topconf-figure" ]; then echo "  CLI: $HOME/.local/bin/topconf-figure"
else run mkdir -p "$HOME/.local/bin"; run ln -s "$REPO/src/cli.mjs" "$HOME/.local/bin/topconf-figure"; fi
if command -v claude >/dev/null; then
  if claude mcp list 2>/dev/null | grep -q '^topconf-figure:'; then echo "  MCP: registered"
  else run claude mcp add -s user topconf-figure -- node "$REPO/src/server.mjs"; fi
else
  echo "  claude CLI not found — add this to your MCP client config:"
  echo "    \"topconf-figure\": {\"command\": \"node\", \"args\": [\"$REPO/src/server.mjs\"]}"
fi

say "6/6 system tools (need sudo/brew, so only checked here)"
"$SKILL_SRC/scripts/figpy" "$SKILL_SRC/scripts/check_env.py" || true

echo
echo "Done. In Claude Code: /topconf-figure  (Flow2API optional; see README for direct generation)."
