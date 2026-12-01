#!/usr/bin/env python3
# SPDX-License-Identifier: MIT
# Copyright (c) 2026 0sunsongyang0 and paperfig-studio contributors
"""check_env — report what the topconf-figure workflow can do on this machine (Linux, macOS, Windows).

Stage A (references + prompt hand-off) needs only Node.js and the retrieval data.
Stage B (image -> editable PPTX) needs the Python packages, pdfLaTeX with newtx (formulas), a PDF
rasteriser (poppler or pypdfium2) and the fonts (bundled in <repo>/fonts; the installers install them;
the academic style uses the first installed font of each class: Times New Roman / Arial / SimSun / SimHei
when present, else the bundled Liberation Serif / Sans and Noto Serif / Sans CJK SC).
Render check: WPS (Linux, via pywpsrpc) / PowerPoint or WPS (Windows, pywin32) / PowerPoint (macOS),
falling back to LibreOffice.  Flow2API is optional.  Exit code 0 when stage B is fully usable.
"""
import importlib
import os
import platform
import shutil
import subprocess
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
ok_all = True
SYS = platform.system()          # Linux / Darwin / Windows


def report(name, ok, hint=""):
    global ok_all
    ok_all &= ok or hint.startswith("(optional)")
    print(f"  [{'OK' if ok else '--'}] {name}" + ("" if ok else f"   -> {hint}"))


def pkg(deb, brew, win):
    return {"Darwin": f"brew install {brew}", "Windows": win}.get(SYS, f"sudo apt install {deb}")


installer = "install.ps1" if SYS == "Windows" else "install.sh"

print(f"Stage A - references & prompt (no API keys needed)   [{SYS} {platform.machine()}]")
home = Path(os.environ.get("TOPCONF_FIGURE_HOME", Path.home() / ".local/share/topconf-figure"))
report("retrieval data", home.exists() and any(home.glob("**/*")), f"run {installer} (or: node src/cli.mjs setup)")
report("node", bool(shutil.which("node")), pkg("nodejs npm", "node", "install Node.js >= 18 from nodejs.org"))

print("Stage B - editable PPTX")
missing = []
for mod, pipname in (("pptx", "python-pptx"), ("PIL", "pillow"), ("numpy", "numpy"), ("lxml", "lxml"),
                     ("fontTools", "fonttools")):
    try:
        importlib.import_module(mod)
        report(f"python: {pipname}", True)
    except ImportError:
        missing.append(pipname)
        report(f"python: {pipname}", False, f"{sys.executable} -m pip install {pipname}  (or run {installer})")

fk = None
if not missing:
    sys.path.insert(0, str(HERE))
    import figkit as fk                                     # noqa: E402

for fam in ("Liberation Sans", "Roboto", "Roboto Condensed"):          # 1:1 tracing (AI-draft lettering)
    path = fk.find_font(fam) if fk else None
    bundled = bool(path) and Path(path).resolve().parent == fk.BUNDLED_FONTS.resolve()
    report(f"font: {fam}" + (" (bundled copy only - run the installer so WPS/LibreOffice see it)" if bundled else ""),
           bool(path), f"run {installer} (installs the bundled fonts for your user)")
for cls in ("serif", "sans", "serif-cjk", "sans-cjk"):                  # academic style: Times/Arial + Songti/Heiti
    try:
        fam = fk.resolve_font(cls) if fk else None
    except RuntimeError:
        fam = None
    path = fk.find_font(fam) if fam else None
    bundled = bool(path) and Path(path).resolve().parent == fk.BUNDLED_FONTS.resolve()
    report(f"font class {cls}: {fam or '-'}" + (" (bundled copy only - run the installer so WPS sees it)" if bundled
                                                 else ""), bool(fam), f"run {installer}")

report("pdflatex", bool(shutil.which("pdflatex")),
       pkg("texlive-latex-extra texlive-fonts-extra", "--cask mactex-no-gui", "install MiKTeX or TeX Live"))
for sty in ("newtxmath.sty", "newtxtext.sty", "standalone.cls", "xcolor.sty"):
    found = bool(shutil.which("kpsewhich")) and subprocess.run(
        ["kpsewhich", sty], capture_output=True, text=True).stdout.strip() != ""
    report(f"tex: {sty}", found, "MiKTeX installs packages on first use; TeX Live: tlmgr install newtx standalone xcolor")

poppler = all(shutil.which(b) for b in ("pdftocairo", "pdftoppm"))
try:
    importlib.import_module("pypdfium2"); pdfium = True
except ImportError:
    pdfium = False
report("PDF rasteriser (poppler or pypdfium2)", poppler or pdfium,
       f"{sys.executable} -m pip install pypdfium2  (or {pkg('poppler-utils', 'poppler', 'pip install pypdfium2')})")

print("Render check with a real office suite (optional; LibreOffice is the fallback)")
if SYS == "Linux":
    has_wps = bool(shutil.which("wpp")) or os.path.isdir("/opt/kingsoft/wps-office")
    rpc = fk is not None and fk._wps_python() is not None
    report("WPS Office for Linux", has_wps, "(optional) install WPS for Linux to render-check in WPS")
    report("pywpsrpc (WPS automation)", rpc, f"(optional) run {installer}, or pip install pywpsrpc")
elif SYS == "Windows":
    try:
        importlib.import_module("win32com.client"); com = True
    except ImportError:
        com = False
    report("pywin32 (drives PowerPoint / WPS through COM)", com, "(optional) pip install pywin32")
elif SYS == "Darwin":
    report("Microsoft PowerPoint", Path("/Applications/Microsoft PowerPoint.app").exists(),
           "(optional) install PowerPoint to render-check in it")
soffice = any(c and Path(c).exists() for c in (shutil.which("soffice"), shutil.which("libreoffice"),
                                               r"C:\Program Files\LibreOffice\program\soffice.exe",
                                               "/Applications/LibreOffice.app/Contents/MacOS/soffice"))
report("LibreOffice (fallback renderer)", soffice,
       f"(optional) {pkg('libreoffice-impress', '--cask libreoffice', 'install LibreOffice from libreoffice.org')}")

print("Optional - direct generation through Flow2API")
f2a = os.environ.get("FLOW2API_SERVER") or os.environ.get("FLOW2API_MCP_DIR")
report("Flow2API configured", bool(f2a), "(optional) not needed: hand the prompt to Flow / ChatGPT instead")

print("\nstage B ready" if ok_all else "\nsome stage-B requirements are missing (see hints above)")
sys.exit(0 if ok_all else 1)
