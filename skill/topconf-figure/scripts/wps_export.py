#!/usr/bin/env python3
# SPDX-License-Identifier: MIT
# Copyright (c) 2026 0sunsongyang0 and paperfig-studio contributors
"""wps_export — export a .pptx to PDF with WPS Office for Linux, fully automatically.

Uses WPS's own RPC automation API through pywpsrpc (https://github.com/timxx/pywpsrpc, MIT).
It never touches the user's running WPS or settings: a private WPS instance is started with an
isolated HOME whose config copies only the user's non-account settings (no login data) and forces
the multi-component window mode, because RPC fails in WPS's default "integrated" mode
(error 0x80000008).  All processes of that private instance are killed afterwards.

  wps_export.py IN.pptx OUT.pdf       export (exit 0 on success)
  wps_export.py --cleanup             kill leftover processes of the private instance
"""
import os
import re
import shutil
import subprocess
import sys
from pathlib import Path

PRIVATE_HOME = Path(os.environ.get("FIGKIT_CACHE", Path.home() / ".cache" / "figkit")) / "wpshome"
SETTINGS = ("Office.conf", "office.conf", "default.ini", "default_param.ini")   # no AuthInfo / cloud / qing


def prepare_home():
    cfg = PRIVATE_HOME / ".config" / "Kingsoft"
    cfg.mkdir(parents=True, exist_ok=True)
    src = Path.home() / ".config" / "Kingsoft"
    for name in SETTINGS:
        if (src / name).exists():
            shutil.copy2(src / name, cfg / name)
    conf = cfg / "Office.conf"
    text = conf.read_text(errors="ignore") if conf.exists() else ""
    key = r"wpsoffice\Application%20Settings\AppComponentMode"
    text = re.sub(r"(AppComponentMode(?:Install)?=)\w+", r"\1prome_independ", text)
    if "AppComponentMode=" not in text:
        if "[6.0]" not in text:
            text += "\n[6.0]\n"
        text = text.replace("[6.0]\n", f"[6.0]\n{key}=prome_independ\n{key}Install=prome_independ\n", 1)
    conf.write_text(text)


def cleanup():
    """Kill only WPS processes whose HOME is the private home (the user's WPS is left alone)."""
    me = str(PRIVATE_HOME)
    for d in Path("/proc").iterdir():
        if not d.name.isdigit():
            continue
        try:
            cmd = (d / "cmdline").read_bytes()
            if b"kingsoft" not in cmd and b"wpp" not in cmd:
                continue
            env = (d / "environ").read_bytes().split(b"\0")
        except OSError:
            continue
        if f"HOME={me}".encode() in env:
            try:
                os.kill(int(d.name), 9)
            except OSError:
                pass


def export(src, out):
    os.environ["HOME"] = str(PRIVATE_HOME)
    from pywpsrpc.common import S_OK, QtApp
    from pywpsrpc.rpcwppapi import createWppRpcInstance, wppapi
    _app = QtApp(sys.argv)                      # noqa: F841 - required by the RPC client
    hr, rpc = createWppRpcInstance()
    if hr != S_OK:
        raise RuntimeError(f"createWppRpcInstance failed {hr & 0xFFFFFFFF:#x}")
    hr, app = rpc.getWppApplication()
    if hr != S_OK:
        raise RuntimeError(f"getWppApplication failed {hr & 0xFFFFFFFF:#x} (is WPS for Linux installed?)")
    hr, pres = app.Presentations.Open(src, ReadOnly=True, WithWindow=wppapi.MsoTriState.msoFalse)
    if hr != S_OK:
        raise RuntimeError(f"Presentations.Open failed {hr & 0xFFFFFFFF:#x}")
    ret = pres.SaveAs(out, wppapi.PpSaveAsFileType.ppSaveAsPDF)
    pres.Close()
    app.Quit()
    if ret != S_OK or not os.path.exists(out):
        raise RuntimeError(f"SaveAs PDF failed {ret & 0xFFFFFFFF:#x}")


def main():
    if sys.argv[1:] == ["--cleanup"]:
        cleanup()
        os._exit(0)
    if len(sys.argv) != 3:
        sys.exit(__doc__)
    src, out = (os.path.realpath(p) for p in sys.argv[1:3])
    code = 0
    try:
        prepare_home()
        export(src, out)
    except Exception as e:                      # noqa: BLE001
        print(f"wps_export: {e}", file=sys.stderr)
        code = 1
    finally:
        cleanup()
        sys.stdout.flush(); sys.stderr.flush()
        os._exit(code)                          # avoid a known segfault in Qt/sip teardown


if __name__ == "__main__":
    main()
