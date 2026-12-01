#!/usr/bin/env bash
# SPDX-License-Identifier: MIT
# Copyright (c) 2026 0sunsongyang0 and paperfig-studio contributors
# One-shot setup on Linux and macOS: MCP server + CLI + Claude skills + editable-PPTX tools + fonts.
# (Windows: use install.ps1.)  Flow2API is NOT required — without it the skill hands you a prompt
# for Flow / ChatGPT.  Nothing here needs sudo; system packages are only checked and suggested.
#
#   ./install.sh           install / register everything that lives in user space
#   ./install.sh --check   report only; change nothing
set -euo pipefail
REPO="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
DATA="${TOPCONF_FIGURE_HOME:-$HOME/.local/share/topconf-figure}"
SKILL_SRC="$REPO/skill/topconf-figure"
VENV="$DATA/venv"
OS="$(uname)"
CHECK=0; [ "${1:-}" = "--check" ] && CHECK=1

say() { printf '\n== %s\n' "$*"; }
run() { if [ "$CHECK" = 1 ]; then echo "  (would run) $*"; else echo "  \$ $*"; "$@"; fi; }

say "1/7 Node.js"
if ! command -v node >/dev/null; then
  echo "  node not found: install Node.js >= 18 (nodejs.org, 'sudo apt install nodejs npm' or 'brew install node'), then re-run"
  exit 1
fi
echo "  node $(node -v)"

say "2/7 npm dependencies"
if [ -d "$REPO/node_modules/@modelcontextprotocol" ]; then echo "  already installed"
else run npm --prefix "$REPO" install; fi

say "3/7 retrieval data (CLIP model + index, ~85 MB, one-time)"
if [ -d "$DATA" ] && [ -n "$(ls -A "$DATA" 2>/dev/null)" ]; then echo "  present in $DATA"
else run node "$REPO/src/cli.mjs" setup; fi

say "4/7 Python environment for the PPT tools ($VENV)"
if ! command -v python3 >/dev/null; then
  echo "  python3 not found: install Python >= 3.9 ('sudo apt install python3 python3-venv' or 'brew install python'), then re-run"
  exit 1
fi
PKGS="python-pptx pillow numpy lxml fonttools pypdfium2 pypdf"
MODS="pptx PIL numpy lxml fontTools pypdfium2 pypdf"
if [ "$OS" = "Linux" ] && { command -v wpp >/dev/null || [ -d /opt/kingsoft/wps-office ]; }; then
  PKGS="$PKGS pywpsrpc"; MODS="$MODS pywpsrpc"   # render-check slides in WPS automatically
fi
[ -x "$VENV/bin/python" ] || run python3 -m venv "$VENV"
if [ -x "$VENV/bin/python" ] && "$VENV/bin/python" -c "import os, importlib; [importlib.import_module(m) for m in '$MODS'.split()]; os._exit(0)" 2>/dev/null; then
  echo "  ready: $PKGS"
else
  run "$VENV/bin/python" -m pip install -q $PKGS
fi

say "5/7 fonts (Liberation Serif / Sans, Roboto; Noto CJK SC subsets only if no Songti/Heiti font) for the current user"
if [ "$OS" = "Darwin" ]; then FDEST="$HOME/Library/Fonts"; else FDEST="${XDG_DATA_HOME:-$HOME/.local/share}/fonts/paperfig-studio"; fi
added=0
FCLIST="$(command -v fc-list >/dev/null && fc-list 2>/dev/null || true)"
# figkit decides: every Latin font, and a CJK subset only when no font of its class is installed
LIST=""
if [ -x "$VENV/bin/python" ]; then
  LIST="$("$VENV/bin/python" "$SKILL_SRC/scripts/figkit.py" fonts --install-list 2>/dev/null || true)"
fi
[ -n "$LIST" ] || LIST="$(ls "$REPO"/fonts/*.ttf)"
while IFS= read -r f; do
  [ -n "$f" ] || continue
  b="$(basename "$f")"
  case "$FCLIST" in *"/$b:"*) continue;; esac  # this exact font file is already installed
  if [ -e "$FDEST/$b" ] || [ -e "/Library/Fonts/$b" ]; then continue; fi
  if [ "$CHECK" = 1 ]; then echo "  (would install) $b"; continue; fi
  mkdir -p "$FDEST" && cp "$f" "$FDEST/" && added=$((added + 1)) && echo "  installed $b"
done <<< "$LIST"
if [ "$added" -gt 0 ] && command -v fc-cache >/dev/null; then run fc-cache -f "$FDEST" >/dev/null; fi
if [ "$added" -eq 0 ] && [ "$CHECK" = 0 ]; then echo "  all needed fonts already installed"; fi
[ -x "$VENV/bin/python" ] && "$VENV/bin/python" "$SKILL_SRC/scripts/figkit.py" fonts 2>/dev/null | sed 's/^/  /' || true
echo "  (restart WPS / PowerPoint / LibreOffice if they were open, so they see new fonts)"

say "6/7 skills (topconf-figure, ppt-paper-style), CLI and MCP registration"
for sk in topconf-figure ppt-paper-style; do
  if [ -e "$HOME/.claude/skills/$sk" ]; then echo "  skill: $HOME/.claude/skills/$sk"
  else run mkdir -p "$HOME/.claude/skills"; run ln -s "$REPO/skill/$sk" "$HOME/.claude/skills/$sk"; fi
done
if [ -e "$HOME/.local/bin/topconf-figure" ]; then echo "  CLI: $HOME/.local/bin/topconf-figure"
else run mkdir -p "$HOME/.local/bin"; run ln -s "$REPO/src/cli.mjs" "$HOME/.local/bin/topconf-figure"; fi
if command -v claude >/dev/null; then
  if claude mcp list 2>/dev/null | grep -q '^topconf-figure:'; then echo "  MCP: registered"
  else run claude mcp add -s user topconf-figure -- node "$REPO/src/server.mjs"; fi
else
  echo "  claude CLI not found — add this to your MCP client config:"
  echo "    \"topconf-figure\": {\"command\": \"node\", \"args\": [\"$REPO/src/server.mjs\"]}"
fi

say "7/7 system tools (need sudo/brew, so only checked here)"
if [ -x "$VENV/bin/python" ]; then "$VENV/bin/python" "$SKILL_SRC/scripts/check_env.py" || true
else echo "  (run without --check first to create $VENV)"; fi

echo
echo "Done. In Claude Code: /topconf-figure, /ppt-paper-style  (Flow2API optional; see docs/DEPLOYMENT.md)."
