#!/usr/bin/env python3
# SPDX-License-Identifier: MIT
# Copyright (c) 2026 0sunsongyang0 and paperfig-studio contributors
"""check_env — report what the topconf-figure workflow can do on this machine.

Stage A (references + prompt hand-off) needs only the topconf-figure MCP/CLI data.
Stage B (image -> editable PPTX) needs Python packages, fontconfig + an Arial-metric
font, pdfLaTeX with newtx (formulas) and LibreOffice/poppler (render check).
Flow2API is optional: only the "direct generation" mode uses it.
Exit code 0 when stage B is fully usable.
"""
import importlib
import os
import platform
import shutil
import subprocess
import sys
from pathlib import Path

ok_all = True


def report(name, ok, hint=""):
    global ok_all
    ok_all &= ok or hint.startswith("(optional)")
    print(f"  [{'OK' if ok else '--'}] {name}" + ("" if ok else f"   -> {hint}"))


is_mac = platform.system() == "Darwin"
pkg = (lambda deb, brew: f"brew install {brew}" if is_mac else f"sudo apt install {deb}")

print("Stage A - references & prompt (no API keys needed)")
home = Path(os.environ.get("TOPCONF_FIGURE_HOME", Path.home() / ".local/share/topconf-figure"))
report("retrieval data", any(home.glob("**/*")) if home.exists() else False,
       "run the repo's install.sh (or: node src/cli.mjs setup)")
report("node", bool(shutil.which("node")), pkg("nodejs npm", "node"))

print("Stage B - editable PPTX")
for mod, pipname in (("pptx", "python-pptx"), ("PIL", "pillow"), ("numpy", "numpy"), ("lxml", "lxml")):
    try:
        importlib.import_module(mod)
        report(f"python: {pipname}", True)
    except ImportError:
        report(f"python: {pipname}", False, f"{sys.executable} -m pip install {pipname}  (or run install.sh)")
font = os.environ.get("FIGKIT_FONT", "Liberation Sans")
fam = ""
if shutil.which("fc-match"):
    fam = subprocess.run(["fc-match", "-f", "%{family}", font], capture_output=True, text=True).stdout
report(f"font: {font} (via fontconfig)", font.lower() in fam.lower(),
       pkg("fonts-liberation fontconfig", "--cask font-liberation fontconfig"))
report("pdflatex", bool(shutil.which("pdflatex")), pkg("texlive-latex-extra texlive-fonts-extra", "--cask mactex-no-gui"))
for sty in ("newtxmath.sty", "newtxtext.sty", "standalone.cls", "xcolor.sty"):
    found = bool(shutil.which("kpsewhich")) and subprocess.run(
        ["kpsewhich", sty], capture_output=True, text=True).stdout.strip() != ""
    report(f"tex: {sty}", found, "tlmgr install newtx standalone xcolor  (or the texlive packages above)")
report("pdftocairo / pdftoppm / pdffonts", all(shutil.which(b) for b in ("pdftocairo", "pdftoppm", "pdffonts")),
       pkg("poppler-utils", "poppler"))
report("LibreOffice (render check)", bool(shutil.which("soffice") or shutil.which("libreoffice")),
       pkg("libreoffice-impress", "--cask libreoffice"))

print("Render check with a real office suite")
if sys.platform.startswith("linux"):
    has_wps = bool(shutil.which("wpp")) or os.path.isdir("/opt/kingsoft/wps-office")
    venv = os.path.join(os.environ.get("TOPCONF_FIGURE_HOME", os.path.expanduser("~/.local/share/topconf-figure")),
                        "venv", "bin", "python")
    rpc = any(os.path.exists(p) and subprocess.run([p, "-c", "import os, pywpsrpc; os._exit(0)"],
                                                    capture_output=True).returncode == 0 for p in (sys.executable, venv))
    report("WPS Office for Linux", has_wps, "(optional) install WPS for Linux to render-check in WPS")
    report("pywpsrpc (WPS automation)", rpc, "(optional) run install.sh, or pip install pywpsrpc")
elif sys.platform.startswith("win"):
    try:
        importlib.import_module("win32com.client"); ok = True
    except ImportError:
        ok = False
    report("pywin32 (PowerPoint / WPS automation)", ok, "(optional) pip install pywin32")

print("Optional - fonts used by the 1:1 demo (any installed font works for your own figures)")
for fam, deb in (("Roboto", "fonts-roboto"), ("Roboto Condensed", "fonts-roboto")):
    got = bool(shutil.which("fc-match")) and fam.lower() in subprocess.run(
        ["fc-match", "-f", "%{family}", fam], capture_output=True, text=True).stdout.lower()
    report(f"font: {fam}", got, f"(optional) {pkg(deb, '--cask font-roboto font-roboto-condensed')}")

print("Optional - direct generation through Flow2API")
f2a = os.environ.get("FLOW2API_SERVER") or os.environ.get("FLOW2API_MCP_DIR")
report("Flow2API configured", bool(f2a), "(optional) not needed: hand the prompt to Flow / ChatGPT instead")

print("\nstage B ready" if ok_all else "\nsome stage-B requirements are missing (see hints above)")
sys.exit(0 if ok_all else 1)
