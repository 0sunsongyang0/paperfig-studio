#!/usr/bin/env python3
# SPDX-License-Identifier: MIT
# Copyright (c) 2026 0sunsongyang0 and paperfig-studio contributors
"""measure — read coordinates and colours off a raster figure before rebuilding it.

  measure.py info   IMG                              size / mode
  measure.py grid   IMG OUT [--step 100] [--crop x0 y0 x1 y1] [--scale 1.0]
                    labelled grid overlay in source pixels (look at OUT to read positions)
  measure.py crop   IMG x0 y0 x1 y1 OUT [--scale 2]  zoomed crop for close inspection
  measure.py runs   IMG (--row Y | --col X)... [--dark 150] [--min 3]
                    dark pixel runs along a row/column -> exact border positions
  measure.py colors IMG X,Y [X,Y ...] [--r 3]        median colour of a (2r+1)^2 patch, as hex
  measure.py fonts  PAPER.pdf                        embedded fonts + matching figkit math preamble
  measure.py ink    IMG x0 y0 x1 y1 [--delta 60] [--gap 3]
                    tight bbox of text/ink in a region, split into lines (for 1:1 text placement)
  measure.py fontmatch IMG x0 y0 x1 y1 "exact text" [--bold] [--fonts "A,B,C"]
                    which installed font reproduces this line: pt size from its ink height,
                    predicted/measured width ratio (closest to 1.00 = best match)
  measure.py compare SOURCE EXPORT OUT [--crop x0 y0 x1 y1]
                    check a slide exported by hand from WPS / PowerPoint (File > Export as image)
                    against the source: source | export | difference heat-map, plus mean difference
  measure.py style  IMG [IMG ...]                   "AI look" metrics (white background, tinted area,
                    saturated pixels, dark ink) next to the range of 180 published Figure 1s
  measure.py cvd    IMG OUT                         the image as seen with deuteranopia, protanopia and
                    tritanopia (Machado et al. 2009), stacked under the original
"""
import argparse
import os
import re
import shutil
import statistics as st
import subprocess
import sys

import numpy as np
from PIL import Image, ImageDraw, ImageFont


def cmd_info(a):
    im = Image.open(a.img)
    print(f"{a.img}: {im.size[0]}x{im.size[1]} {im.mode}")


def cmd_grid(a):
    im = Image.open(a.img).convert("RGB")
    x0, y0, x1, y1 = a.crop or (0, 0, *im.size)
    im = im.crop((x0, y0, x1, y1))
    s = a.scale
    if s != 1:
        im = im.resize((round(im.width * s), round(im.height * s)))
    d = ImageDraw.Draw(im)
    step = a.step
    for gx in range((x0 // step + 1) * step if x0 % step else x0, x1, step):
        X = (gx - x0) * s
        d.line([(X, 0), (X, im.height)], fill=(255, 0, 0) if gx % (step * 5) == 0 else (255, 140, 140), width=1)
        d.text((X + 2, 2), str(gx), fill=(200, 0, 0))
    for gy in range((y0 // step + 1) * step if y0 % step else y0, y1, step):
        Y = (gy - y0) * s
        d.line([(0, Y), (im.width, Y)], fill=(0, 0, 255) if gy % (step * 5) == 0 else (140, 140, 255), width=1)
        d.text((2, Y + 2), str(gy), fill=(0, 0, 200))
    im.save(a.out)
    print(f"grid -> {a.out} ({im.width}x{im.height}); labels are source-pixel coordinates")


def cmd_crop(a):
    im = Image.open(a.img).convert("RGB").crop((a.x0, a.y0, a.x1, a.y1))
    if a.scale != 1:
        im = im.resize((round(im.width * a.scale), round(im.height * a.scale)), Image.LANCZOS)
    im.save(a.out)
    print(f"crop ({a.x0},{a.y0})-({a.x1},{a.y1}) x{a.scale} -> {a.out}; source = crop/{a.scale} + offset")


def _runs(vals, th, minlen):
    out, s = [], None
    for i, v in enumerate(vals + [255]):
        d = v < th
        if d and s is None:
            s = i
        if not d and s is not None:
            if i - s >= minlen:
                out.append((s, i - 1))
            s = None
    return out


def cmd_runs(a):
    im = Image.open(a.img).convert("L")
    W, H = im.size
    px = im.load()
    for y in a.row or []:
        print(f"row y={y}:", _runs([px[x, y] for x in range(W)], a.dark, a.min))
    for x in a.col or []:
        print(f"col x={x}:", _runs([px[x, y] for y in range(H)], a.dark, a.min))


def cmd_colors(a):
    im = Image.open(a.img).convert("RGB")
    for p in a.points:
        x, y = (int(v) for v in p.split(","))
        patch = [im.getpixel((i, j)) for i in range(x - a.r, x + a.r + 1) for j in range(y - a.r, y + a.r + 1)
                 if 0 <= i < im.width and 0 <= j < im.height]
        c = tuple(int(st.median(q[k] for q in patch)) for k in range(3))
        print(f"{x},{y}: #{c[0]:02X}{c[1]:02X}{c[2]:02X}")


MATH_HINTS = [
    (r"NewTXMI|txmiaX|txsys", r"newtxtext + newtxmath (figkit default)"),
    (r"CMMI|CMSY|CMR\d", r"Computer Modern: set_math_preamble(r'\usepackage[T1]{fontenc}')"),
    (r"LMMathItalic|LMRoman", r"Latin Modern: set_math_preamble(r'\usepackage[T1]{fontenc}\usepackage{lmodern}')"),
    (r"STIXTwoMath|STIXMath|STIX", r"STIX: set_math_preamble(r'\usepackage{stix2}')"),
    (r"rtxmi|txmi\b|txsy", r"txfonts: set_math_preamble(r'\usepackage{txfonts}')"),
    (r"Utopia|fourier", r"Fourier/Utopia: set_math_preamble(r'\usepackage{fourier}')"),
    (r"MinionMath|LibertinusMath|Libertinus", r"Libertinus: set_math_preamble(r'\usepackage{libertinus}')"),
]


def _pdf_font_names(pdf):
    """Embedded font names: pdffonts (poppler) if present, else pypdf (pip install pypdf)."""
    if shutil.which("pdffonts"):
        out = subprocess.run(["pdffonts", pdf], capture_output=True, text=True).stdout
        return {l.split()[0] for l in out.splitlines()[2:] if l.strip()}
    try:
        from pypdf import PdfReader
    except ImportError:
        sys.exit("need pdffonts (poppler) or `pip install pypdf` to list a PDF's fonts")
    names = set()

    def walk(font):
        font = font.get_object()
        if "/BaseFont" in font:
            names.add(str(font["/BaseFont"]).lstrip("/"))
        for d in font.get("/DescendantFonts", []):
            walk(d)
    for page in PdfReader(pdf).pages:
        res = page.get("/Resources")
        fonts = res.get_object().get("/Font") if res else None
        for f in (fonts.get_object().values() if fonts else []):
            walk(f)
    return names


def cmd_fonts(a):
    names = sorted({re.sub(r"^[A-Z]{6}\+", "", n) for n in _pdf_font_names(a.pdf)})
    print("embedded fonts:", ", ".join(names) or "(none)")
    hits = [hint for pat, hint in MATH_HINTS if any(re.search(pat, n) for n in names)]
    print("math preamble:", hits[0] if hits else
          "no known math font found - formulas may be text-mode; check a page with equations, "
          "and make sure this is the PDF actually submitted (class files can switch fonts per engine)")


def _ink_lines(img, box, delta, gap):
    x0, y0, x1, y1 = box
    a = np.asarray(Image.open(img).convert("L").crop(box)).astype(float)
    border = np.concatenate([a[0], a[-1], a[:, 0], a[:, -1]])
    bg = np.median(border)
    mask = np.abs(a - bg) > delta
    rows = np.where(mask.any(1))[0]
    lines, start, prev = [], None, None
    for r in rows:
        if start is None:
            start = prev = r
        elif r - prev > gap:
            lines.append((start, prev)); start = r
        prev = r
    if start is not None:
        lines.append((start, prev))
    out = []
    for t, b in lines:
        cols = np.where(mask[t:b + 1].any(0))[0]
        out.append((x0 + cols.min(), y0 + t, x0 + cols.max() + 1, y0 + b + 1))
    return out, bg


def cmd_ink(a):
    lines, bg = _ink_lines(a.img, (a.x0, a.y0, a.x1, a.y1), a.delta, a.gap)
    if not lines:
        return print("no ink found (lower --delta?)")
    xs0, ys0, xs1, ys1 = zip(*lines)
    print(f"bg lum {bg:.0f}; ink bbox ({min(xs0)},{min(ys0)})-({max(xs1)},{max(ys1)}); {len(lines)} line(s)")
    for k, (l, t, r, b) in enumerate(lines):
        print(f"  line {k + 1}: x {l}-{r} (w {r - l}), y {t}-{b} (h {b - t}), centre ({(l + r) / 2:.0f},{(t + b) / 2:.0f})")


def _family_file(family, bold):
    """(font file, face index) for family/style on any OS (fontconfig, platform font folders,
    bundled fonts)."""
    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    from figkit import find_face
    return find_face(family, bold, False)


def cmd_fontmatch(a):
    lines, _ = _ink_lines(a.img, (a.x0, a.y0, a.x1, a.y1), a.delta, 10 ** 6)
    if not lines:
        return print("no ink found")
    l, t, r, b = lines[0]
    W = Image.open(a.img).size[0]
    print(f"measured ink: w {r - l} px, h {b - t} px  (image width {W}px -> slide 13.333 in)")
    fams = [f.strip() for f in a.fonts.split(",")]
    rows = []
    for fam in fams:
        face = _family_file(fam, a.bold)
        if not face:
            print(f"  {fam:28s} not installed"); continue
        f = ImageFont.truetype(face[0], 200, index=face[1])
        L, T, Rr, B = f.getbbox(a.text)
        scale = (b - t) / (B - T)
        rows.append((abs((Rr - L) * scale / (r - l) - 1), fam, 200 * scale * 960 / W, (Rr - L) * scale / (r - l)))
    for _, fam, pt, ratio in sorted(rows):
        print(f"  {fam:28s} size {pt:5.2f} pt   width ratio {ratio:.3f}")


def cmd_compare(a):
    src = Image.open(a.source).convert("RGB")
    exp = Image.open(a.export).convert("RGB")
    W, H = src.size
    exp = exp.resize((W, round(exp.height * W / exp.width)), Image.LANCZOS)
    if exp.height != H:                       # slide is taller/shorter than the source: centre-crop
        top = (exp.height - H) // 2
        exp = exp.crop((0, top, W, top + H)) if exp.height > H else exp.resize((W, H))
    if a.crop:
        src, exp = src.crop(a.crop), exp.crop(a.crop)
    d = np.abs(np.asarray(src, float) - np.asarray(exp, float)).mean(axis=2)
    heat = Image.fromarray(np.clip(d * 3, 0, 255).astype(np.uint8)).convert("RGB")
    vertical = src.width > src.height
    size = (src.width, src.height * 3 + 20) if vertical else (src.width * 3 + 20, src.height)
    out = Image.new("RGB", size, "white")
    for k, im in enumerate((src, exp, heat)):
        out.paste(im, (0, k * (src.height + 10)) if vertical else (k * (src.width + 10), 0))
    out.save(a.out)
    print(f"{a.out}: source / export / difference; mean abs difference {d.mean():.2f} (0-255), "
          f"pixels differing by >60: {(d > 60).mean():.1%}")


# Reference: 180 framework / pipeline / architecture Figure 1s from the gallery (2023-2026, 30 per venue:
# AAAI, ACL, CVPR, ICLR, ICML, NeurIPS), measured at <= 1000 px.  (p10, median, p90)
STYLE_REF = {"white": (0.343, 0.645, 0.788), "tinted": (0.027, 0.106, 0.380),
             "strong": (0.001, 0.017, 0.072), "dark": (0.014, 0.036, 0.095)}
STYLE_DOC = {"white": "near-white background (L*>95, C*<6)", "tinted": "light tinted fills (C*>=6, L*>=80)",
             "strong": "saturated pixels (C*>=40)", "dark": "dark ink: lines + text (L*<35)"}


def _lab(a):
    a = a / 255.0
    a = np.where(a <= 0.04045, a / 12.92, ((a + 0.055) / 1.055) ** 2.4)
    M = np.array([[0.4124, 0.3576, 0.1805], [0.2126, 0.7152, 0.0722], [0.0193, 0.1192, 0.9505]])
    xyz = a @ M.T / np.array([0.9505, 1.0, 1.089])
    f = np.where(xyz > 0.008856, np.cbrt(xyz), 7.787 * xyz + 16 / 116)
    L = 116 * f[..., 1] - 16
    return L, np.hypot(500 * (f[..., 0] - f[..., 1]), 200 * (f[..., 1] - f[..., 2]))


def style_metrics(img):
    im = Image.open(img).convert("RGB")
    im.thumbnail((1000, 1000))
    L, C = _lab(np.asarray(im).astype(float))
    return {"white": float(((L > 95) & (C < 6)).mean()), "tinted": float(((C >= 6) & (L >= 80)).mean()),
            "strong": float((C >= 40).mean()), "dark": float((L < 35).mean())}


def cmd_style(a):
    rows = [(os.path.basename(p), style_metrics(p)) for p in a.imgs]
    w = max(len(n) for n, _ in rows)
    print(f"{'metric':8s} {'published p10-median-p90':>26s}   " + "   ".join(f"{n:>{w}s}" for n, _ in rows))
    for k, (lo, med, hi) in STYLE_REF.items():
        cells = []
        for _, m in rows:
            v = m[k]
            flag = " " if lo <= v <= hi else ("+" if v > hi else "-")
            cells.append(f"{v:>{w - 1}.1%}{flag}")
        print(f"{k:8s} {lo:7.1%} {med:7.1%} {hi:7.1%}      " + "   ".join(cells) + f"   {STYLE_DOC[k]}")
    print("(+ / - : above / below the middle 80 % of published figures)")


CVD = {"deuteranopia": [[0.367322, 0.860646, -0.227968], [0.280085, 0.672501, 0.047413],
                        [-0.011820, 0.042940, 0.968881]],
       "protanopia": [[0.152286, 1.052583, -0.204868], [0.114503, 0.786281, 0.099216],
                      [-0.003882, -0.048116, 1.051998]],
       "tritanopia": [[1.255528, -0.076749, -0.178779], [-0.078411, 0.930809, 0.147602],
                      [0.004733, 0.691367, 0.303900]]}


def cmd_cvd(a):
    im = Image.open(a.img).convert("RGB")
    c = np.asarray(im).astype(float) / 255
    lin = np.where(c <= 0.04045, c / 12.92, ((c + 0.055) / 1.055) ** 2.4)
    tiles = [("original", im)]
    for kind, m in CVD.items():
        sim = np.clip(lin @ np.array(m).T, 0, 1)
        srgb = np.where(sim <= 0.0031308, 12.92 * sim, 1.055 * sim ** (1 / 2.4) - 0.055)
        tiles.append((kind, Image.fromarray((srgb * 255).round().astype(np.uint8))))
    out = Image.new("RGB", (im.width, (im.height + 30) * len(tiles)), "white")
    d = ImageDraw.Draw(out)
    for k, (name, t) in enumerate(tiles):
        d.text((8, k * (im.height + 30) + 8), name, fill=(200, 0, 0))
        out.paste(t, (0, k * (im.height + 30) + 30))
    out.save(a.out)
    print(f"{a.out}: original + deuteranopia + protanopia + tritanopia")


def main():
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = p.add_subparsers(dest="cmd", required=True)
    s = sub.add_parser("info"); s.add_argument("img"); s.set_defaults(f=cmd_info)
    s = sub.add_parser("grid"); s.add_argument("img"); s.add_argument("out")
    s.add_argument("--step", type=int, default=100); s.add_argument("--crop", type=int, nargs=4)
    s.add_argument("--scale", type=float, default=1.0); s.set_defaults(f=cmd_grid)
    s = sub.add_parser("crop"); s.add_argument("img")
    for k in ("x0", "y0", "x1", "y1"):
        s.add_argument(k, type=int)
    s.add_argument("out"); s.add_argument("--scale", type=float, default=2.0); s.set_defaults(f=cmd_crop)
    s = sub.add_parser("runs"); s.add_argument("img"); s.add_argument("--row", type=int, action="append")
    s.add_argument("--col", type=int, action="append"); s.add_argument("--dark", type=int, default=150)
    s.add_argument("--min", type=int, default=3); s.set_defaults(f=cmd_runs)
    s = sub.add_parser("colors"); s.add_argument("img"); s.add_argument("points", nargs="+")
    s.add_argument("--r", type=int, default=3); s.set_defaults(f=cmd_colors)
    s = sub.add_parser("fonts"); s.add_argument("pdf"); s.set_defaults(f=cmd_fonts)
    s = sub.add_parser("ink"); s.add_argument("img")
    for k in ("x0", "y0", "x1", "y1"):
        s.add_argument(k, type=int)
    s.add_argument("--delta", type=float, default=60); s.add_argument("--gap", type=int, default=3)
    s.set_defaults(f=cmd_ink)
    s = sub.add_parser("fontmatch"); s.add_argument("img")
    for k in ("x0", "y0", "x1", "y1"):
        s.add_argument(k, type=int)
    s.add_argument("text"); s.add_argument("--bold", action="store_true"); s.add_argument("--delta", type=float, default=60)
    s.add_argument("--fonts", default="Roboto Condensed,Liberation Sans Narrow,PT Sans Narrow,Open Sans Condensed,"
                                      "Nimbus Sans Narrow,DejaVu Sans Condensed,Liberation Sans")
    s.set_defaults(f=cmd_fontmatch)
    s = sub.add_parser("compare"); s.add_argument("source"); s.add_argument("export"); s.add_argument("out")
    s.add_argument("--crop", type=int, nargs=4); s.set_defaults(f=cmd_compare)
    s = sub.add_parser("style"); s.add_argument("imgs", nargs="+"); s.set_defaults(f=cmd_style)
    s = sub.add_parser("cvd"); s.add_argument("img"); s.add_argument("out"); s.set_defaults(f=cmd_cvd)
    a = p.parse_args()
    a.f(a)


if __name__ == "__main__":
    main()
