#!/usr/bin/env python3
# SPDX-License-Identifier: MIT
# Copyright (c) 2026 0sunsongyang0 and paperfig-studio contributors
"""figkit — rebuild a raster paper figure as an editable single-slide PPTX.

Work in the *source image's pixel coordinates*: call new_slide() once with the
image size, then place everything with pixel boxes (x0, y0, x1, y1).

    import sys; sys.path.insert(0, "<topconf-figure skill>/scripts")
    from figkit import *
    prs, S = new_slide(2000, 1125)                 # source image size (px)
    text(S, 60, 28, 1940, 108, "Title", 36, "#202648", bold=True)
    box(S, 40, 150, 480, 1090, "#E8ECF6", "#3B466E", 8, r=24, name="Panel 1")
    math_pic(S, 100, 200, 400, 240, r"$r = P_{\\mathrm{det}}(\\tau,\\gamma)$", 16)
    save(prs, "fig_editable.pptx")
    render("fig_editable.pptx", "fig_render.png"); compare("fig.png", "fig_render.png", "cmp.png")

Design rules baked in (see references/ppt-rebuild.md):
- Text uses FONT ("Liberation Sans", Arial-metric).  Widths are measured with the
  same font files and sizes shrink until a line fits, so nothing wraps in
  PowerPoint, WPS or LibreOffice.  WPS on Linux does NOT alias Arial, so naming
  "Arial" there falls back to the wider DejaVu Sans and breaks words.
- Autoshapes lose their theme style (no shadow, black text by default).
- Formulas are typeset with pdfLaTeX (default: newtxtext + newtxmath, as in
  papers built with those packages) and placed as transparent PNGs sized in pt;
  the TeX source is stored in the picture's alt text.
"""
from __future__ import annotations

import hashlib
import os
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

import numpy as np
from lxml import etree
from PIL import Image, ImageDraw, ImageFont
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Pt

__all__ = [
    "new_slide", "save", "render", "compare", "R", "TeX", "E", "rgb", "fit_size", "text", "box",
    "top_round", "bottom_round", "block_arrow", "poly", "elbow", "curve", "fat_arrow", "dot",
    "picture", "crop", "crop_keyed", "crop_icon", "math_pic", "render_tex", "set_math_preamble",
    "set_font", "ink_lines", "trace_text", "trace_math", "shape_path", "doc_card", "embed_fonts", "find_font",
    "MSO_SHAPE", "np",
]

# ------------------------------------------------------------------ geometry
SLIDE_W_EMU = 12192000   # standard 16:9 slide width (13.333... in)
PX = 6096.0          # EMU per source pixel (set by new_slide)
PT_PER_PX = 0.48     # typographic points per source pixel (set by new_slide)
OY = 0.0             # vertical offset added to every y (e.g. to centre a figure on a taller slide)
FONT = os.environ.get("FIGKIT_FONT", "Liberation Sans")
FIT_LOG: list[tuple[str, float, float]] = []   # (label, requested pt, fitted pt)
TRACE_LOG: list[str] = []                        # 1:1 tracing warnings (suspicious ink measurements)


def new_slide(width_px, height_px, slide_width_emu=SLIDE_W_EMU, oy=0.0):
    """Blank one-slide deck whose size matches the source image aspect; returns (prs, shapes)."""
    global PX, PT_PER_PX, OY
    PX = slide_width_emu / width_px
    PT_PER_PX = slide_width_emu / 12700 / width_px
    OY = oy
    FIT_LOG.clear()
    TRACE_LOG.clear()
    prs = Presentation()
    prs.slide_width, prs.slide_height = E(width_px), E(height_px)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    return prs, slide.shapes


def E(v):
    return Emu(int(round(v * PX)))


def rgb(h):
    return RGBColor.from_string(h.lstrip("#"))


# --------------------------------------------------------------- font metrics
_FONT_CACHE: dict = {}


def set_font(family):
    """Switch the default slide font (must be installed; widths are measured with it)."""
    global FONT
    FONT = family


BUNDLED_FONTS = Path(__file__).resolve().parents[3] / "fonts"      # <repo>/fonts (shipped with the project)
_STYLE_NAMES = {(False, False): ("regular", "book", "roman", "normal", "medium"), (True, False): ("bold",),
                (False, True): ("italic", "oblique"), (True, True): ("bold italic", "bolditalic", "bold oblique")}
_FONT_INDEX: dict = {}


def _font_dirs():
    home = Path.home()
    if sys.platform.startswith("win"):
        dirs = [Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts",
                Path(os.environ.get("LOCALAPPDATA", home / "AppData/Local")) / "Microsoft/Windows/Fonts"]
    elif sys.platform == "darwin":
        dirs = [Path("/System/Library/Fonts"), Path("/System/Library/Fonts/Supplemental"), Path("/Library/Fonts"),
                home / "Library/Fonts"]
    else:
        dirs = [Path("/usr/share/fonts"), Path("/usr/local/share/fonts"), home / ".local/share/fonts", home / ".fonts"]
    extra = [Path(d) for d in os.environ.get("FIGKIT_FONT_DIRS", "").split(os.pathsep) if d]
    return extra + dirs + [BUNDLED_FONTS]


def _scan_fonts():
    """(family, style) -> file for every TrueType/OpenType file in the platform font folders,
    the bundled fonts and $FIGKIT_FONT_DIRS (no fontconfig needed: Windows, macOS, minimal Linux)."""
    if _FONT_INDEX:
        return _FONT_INDEX
    for d in _font_dirs():
        if not d.is_dir():
            continue
        for f in d.rglob("*"):
            if f.suffix.lower() not in (".ttf", ".otf"):
                continue
            try:
                fam, sty = ImageFont.truetype(str(f), 10).getname()
            except Exception:                                   # unreadable / bitmap fonts
                continue
            _FONT_INDEX.setdefault((fam.lower(), (sty or "regular").lower()), str(f))
    return _FONT_INDEX


def find_font(family, bold=False, italic=False):
    """Path of the installed (or bundled) font file for family + style, or None.
    Order: fontconfig (Linux, unless $FIGKIT_NO_FONTCONFIG), then a scan of the platform font
    folders, then the fonts shipped in <repo>/fonts."""
    style = {(False, False): "Regular", (True, False): "Bold",
             (False, True): "Italic", (True, True): "Bold Italic"}[(bold, italic)]
    if shutil.which("fc-match") and not os.environ.get("FIGKIT_NO_FONTCONFIG"):
        out = subprocess.run(["fc-match", "-f", "%{family}|%{style}|%{file}", f"{family}:style={style}"],
                             capture_output=True, text=True).stdout
        fam, sty, f = (out.split("|") + ["", "", ""])[:3]
        if family.lower() in [x.strip().lower() for x in fam.split(",")] and f:
            want = _STYLE_NAMES[(bold, italic)]
            if any(w in sty.lower() for w in want) or (not bold and not italic):
                return f
    idx = _scan_fonts()
    for st in _STYLE_NAMES[(bold, italic)]:
        if (family.lower(), st) in idx:
            return idx[(family.lower(), st)]
    return None


def _font_file(bold, italic, family=None):
    family = family or FONT
    key = (family, bold, italic)
    if key in _FONT_CACHE:
        return _FONT_CACHE[key]
    path = find_font(family, bold, italic)
    if path is None:
        style = {(False, False): "Regular", (True, False): "Bold",
                 (False, True): "Italic", (True, True): "Bold Italic"}[(bold, italic)]
        raise RuntimeError(f"font '{family}' ({style}) not found; run the installer (it installs the bundled "
                           f"fonts), install it yourself, or point $FIGKIT_FONT_DIRS at a folder that has it")
    _FONT_CACHE[key] = ImageFont.truetype(path, 100)
    return _FONT_CACHE[key]


# ------------------------------------------------------------------ text
def R(text, **st):
    """A styled run: b, i, sub, sup, color, scale (relative size)."""
    return (text, st)


def _runs(line):
    if isinstance(line, str):
        return [R(line)]
    return [line] if isinstance(line, tuple) else line


def _line_width_px(line, size_pt, bold, italic):
    em = size_pt / PT_PER_PX
    w = 0.0
    for t, st in _runs(line):
        f = _font_file(st.get("b", bold), st.get("i", italic), st.get("font"))
        scale = (0.7 if (st.get("sub") or st.get("sup")) else 1.0) * st.get("scale", 1.0)
        w += f.getlength(t) * em / 100 * scale
    return w


def fit_size(lines, size, w, h, bold=False, italic=False, spacing=1.0):
    """Largest size <= `size` (0.25 pt steps) at which every line fits w x h px."""
    while size > 6:
        widest = max(_line_width_px(l, size, bold, italic) for l in lines)
        tall = sum(max(st.get("scale", 1.0) for _, st in _runs(l)) for l in lines) \
            * size / PT_PER_PX * 1.17 * spacing
        if widest <= w * 0.96 and tall <= h * 1.04:
            break
        size -= 0.25
    return size


def _fill_tf(tf, lines, size, color, bold=False, italic=False, align="c", anchor="m",
             spacing=1.0, insets=(0, 0, 0, 0), wrap=True):
    tf.word_wrap = wrap
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.margin_left, tf.margin_top, tf.margin_right, tf.margin_bottom = (E(v) for v in insets)
    tf.vertical_anchor = {"t": MSO_ANCHOR.TOP, "m": MSO_ANCHOR.MIDDLE, "b": MSO_ANCHOR.BOTTOM}[anchor]
    for k, line in enumerate(lines):
        p = tf.paragraphs[0] if k == 0 else tf.add_paragraph()
        p.alignment = {"c": PP_ALIGN.CENTER, "l": PP_ALIGN.LEFT, "r": PP_ALIGN.RIGHT}[align]
        if spacing != 1.0:
            p.line_spacing = spacing
        for t, st in _runs(line):
            r = p.add_run()
            r.text = t
            f = r.font
            f.name = st.get("font", FONT)
            f.size = Pt(round(size * st.get("scale", 1.0) * 100) / 100)
            f.bold = st.get("b", bold)
            f.italic = st.get("i", italic)
            f.color.rgb = rgb(st.get("color", color))
            if st.get("sub"):
                r._r.get_or_add_rPr().set("baseline", "-25000")
            if st.get("sup"):
                r._r.get_or_add_rPr().set("baseline", "30000")
            if st.get("spc"):
                r._r.get_or_add_rPr().set("spc", str(int(round(st["spc"] * 100))))


def _label(lines):
    return " / ".join("".join(t for t, _ in _runs(l)) for l in lines)[:40]


def text(shapes, x0, y0, x1, y1, lines, size, color="#1B1B1F", bold=False, italic=False,
         align="c", anchor="m", spacing=1.0, rot=0, name=None):
    """Text box in source-pixel coordinates.  `lines`: str or list of lines; a line is a
    str or a list of R(...) runs.  rot=270 gives bottom-to-top text (box = the thin strip)."""
    if isinstance(lines, str):
        lines = [lines]
    if rot in (90, 270):
        cx, cy, L, T = (x0 + x1) / 2, (y0 + y1) / 2, y1 - y0, x1 - x0
        x0, x1, y0, y1 = cx - L / 2, cx + L / 2, cy - T / 2, cy + T / 2
    fitted = fit_size(lines, size, x1 - x0, y1 - y0, bold, italic, spacing)
    FIT_LOG.append((name or _label(lines), size, fitted))
    tb = shapes.add_textbox(E(x0), E(y0 + OY), E(x1 - x0), E(y1 - y0))
    if rot:
        tb.rotation = rot
    if name:
        tb.name = name
    _fill_tf(tb.text_frame, lines, fitted, color, bold, italic, align, anchor, spacing)
    return tb


# ------------------------------------------------------------------ shapes
def _plain(shape):
    st = shape._element.find(qn("p:style"))
    if st is not None:
        shape._element.remove(st)
    return shape


def box(shapes, x0, y0, x1, y1, fill=None, line=None, lw=2, dash=False, r=0, kind=None, adj=None,
        name=None, lines=None, size=16, tcolor="#1B1B1F", bold=False, insets=(0, 0, 0, 0),
        anchor="m", spacing=1.0, wrap=True, grad=None):
    """Autoshape (rectangle / rounded rectangle by default) with optional own text.
    r = corner radius in px; lw = line width in px; kind = any MSO_SHAPE."""
    kind = kind or (MSO_SHAPE.ROUNDED_RECTANGLE if r else MSO_SHAPE.RECTANGLE)
    sh = _plain(shapes.add_shape(kind, E(x0), E(y0 + OY), E(x1 - x0), E(y1 - y0)))
    if adj is not None:
        for k, v in enumerate(adj):
            sh.adjustments[k] = v
    elif r:
        sh.adjustments[0] = min(0.5, r / min(x1 - x0, y1 - y0))
    if grad:                                   # (top, bottom) colours: vertical linear gradient
        sh.fill.gradient()
        sh.fill.gradient_angle = 270           # python-pptx: 270 = top -> bottom
        g0, g1 = sh.fill.gradient_stops
        g0.position, g1.position = 0.0, 1.0
        g0.color.rgb, g1.color.rgb = rgb(grad[0]), rgb(grad[1])
    elif fill:
        sh.fill.solid()
        sh.fill.fore_color.rgb = rgb(fill)
    else:
        sh.fill.background()
    if line:
        sh.line.color.rgb = rgb(line)
        sh.line.width = E(lw)
        if dash:
            sh.line.dash_style = MSO_LINE_DASH_STYLE.DASH
    else:
        sh.line.fill.background()
    if name:
        sh.name = name
    if lines:
        # preset geometries inset their text rectangle by ~0.29 x corner radius
        rr = max((sh.adjustments[k] for k in range(len(sh.adjustments))), default=0) if (r or adj) else 0
        geo = 2 * 0.29289 * rr * min(x1 - x0, y1 - y0) if kind != MSO_SHAPE.RECTANGLE else 0
        w = x1 - x0 - insets[0] - insets[2] - (geo if wrap else 0)
        h = y1 - y0 - insets[1] - insets[3] - geo
        fitted = fit_size(lines, size, w, h, bold, False, spacing)
        FIT_LOG.append((name or _label(lines), size, fitted))
        _fill_tf(sh.text_frame, lines, fitted, tcolor, bold, anchor=anchor, spacing=spacing,
                 insets=insets, wrap=wrap)
    return sh


def top_round(shapes, x0, y0, x1, y1, fill, r, **kw):
    """Header strip: rounded top corners, square bottom."""
    return box(shapes, x0, y0, x1, y1, fill, kind=MSO_SHAPE.ROUND_2_SAME_RECTANGLE,
               adj=(r / min(x1 - x0, y1 - y0), 0.0), **kw)


def bottom_round(shapes, x0, y0, x1, y1, fill, r, **kw):
    """Tab hanging from a border: square top, rounded bottom corners."""
    return box(shapes, x0, y0, x1, y1, fill, kind=MSO_SHAPE.ROUND_2_SAME_RECTANGLE,
               adj=(0.0, r / min(x1 - x0, y1 - y0)), **kw)


def block_arrow(shapes, x0, y0, x1, y1, color, direction="down", name=None):
    kind = {"down": MSO_SHAPE.DOWN_ARROW, "right": MSO_SHAPE.RIGHT_ARROW,
            "left": MSO_SHAPE.LEFT_ARROW, "up": MSO_SHAPE.UP_ARROW}[direction]
    return box(shapes, x0, y0, x1, y1, color, kind=kind, adj=(0.42, 0.55), name=name)


def _freeform(shapes, pts, closed):
    k = 100  # local units = 1/100 px
    loc = [(int(round(x * k)), int(round((y + OY) * k))) for x, y in pts]
    fb = shapes.build_freeform(loc[0][0], loc[0][1], scale=PX / k)
    fb.add_line_segments(loc[1:], close=closed)
    return _plain(fb.convert_to_shape())


def _arrowhead(sh, size="med"):
    t = etree.SubElement(sh.line._get_or_add_ln(), qn("a:tailEnd"))
    t.set("type", "triangle"), t.set("w", size), t.set("len", size)


_DASH = {True: MSO_LINE_DASH_STYLE.DASH, "dash": MSO_LINE_DASH_STYLE.DASH, "dot": MSO_LINE_DASH_STYLE.ROUND_DOT,
         "sqdot": MSO_LINE_DASH_STYLE.SQUARE_DOT, "long": MSO_LINE_DASH_STYLE.LONG_DASH,
         "dashdot": MSO_LINE_DASH_STYLE.DASH_DOT}


def poly(shapes, pts, color, lw=2.0, head=False, dash=False, name=None, head_size="med", head_px=None):
    """Open polyline (axes, tier lines, connectors, chart curves).  head=True adds a line-end
    arrowhead (head_size sm/med/lg, relative to lw); head_px=(length, width) instead draws an
    exact filled triangle of that size in px.  dash: True/"dash", "dot", "sqdot", "long", "dashdot"."""
    pts = [tuple(map(float, p)) for p in pts]
    tri = None
    if head_px:
        (x1, y1), (x2, y2) = pts[-2], pts[-1]
        d = np.array([x2 - x1, y2 - y1]); d /= np.linalg.norm(d)
        n = np.array([-d[1], d[0]])
        hl, hw = head_px
        base = np.array([x2, y2]) - d * hl
        tri = [tuple(np.array([x2, y2])), tuple(base + n * hw / 2), tuple(base - n * hw / 2)]
        pts[-1] = tuple(base + d * min(2.0, hl * 0.2))        # line stops just inside the head
    sh = _freeform(shapes, pts, closed=False)
    sh.fill.background()
    sh.line.color.rgb = rgb(color)
    sh.line.width = E(lw)
    if dash:
        sh.line.dash_style = _DASH[dash]
    if tri:
        shape_path(shapes, tri, color, name=(name or "arrow") + " head")
    elif head:
        _arrowhead(sh, head_size)
    if name:
        sh.name = name
    return sh


def elbow(shapes, pts, color, lw=2.6, r=16, name=None):
    """Orthogonal connector through `pts` with rounded corners and an end arrowhead."""
    out = [pts[0]]
    for k in range(1, len(pts) - 1):
        (px, py), (vx, vy), (nx, ny) = pts[k - 1], pts[k], pts[k + 1]
        din = np.array([vx - px, vy - py], float); din /= np.linalg.norm(din)
        dout = np.array([nx - vx, ny - vy], float); dout /= np.linalg.norm(dout)
        a, c, b = np.array([vx, vy]) - din * r, np.array([vx, vy], float), np.array([vx, vy]) + dout * r
        for t in np.linspace(0, 1, 9):
            out.append(tuple((1 - t) ** 2 * a + 2 * (1 - t) * t * c + t ** 2 * b))
    out.append(pts[-1])
    return poly(shapes, out, color, lw, head=True, name=name)


def _bezier(p0, c1, c2, p3, n=48):
    t = np.linspace(0, 1, n)[:, None]
    p0, c1, c2, p3 = (np.array(p, float) for p in (p0, c1, c2, p3))
    return (1 - t) ** 3 * p0 + 3 * (1 - t) ** 2 * t * c1 + 3 * (1 - t) * t ** 2 * c2 + t ** 3 * p3


def curve(shapes, p0, c1, c2, p3, color, lw=2.5, head=True, name=None, head_size="med"):
    """Thin cubic-Bezier connector with an end arrowhead."""
    return poly(shapes, _bezier(p0, c1, c2, p3), color, lw, head=head, name=name, head_size=head_size)


def fat_arrow(shapes, p0, c1, c2, p3, w0, w1, head_len, head_w, fill, name=None):
    """Thick curved block arrow: tapered body along a cubic Bezier plus a triangular head."""
    pts = _bezier(p0, c1, c2, p3, 32)
    tang = np.gradient(pts, axis=0)
    tang /= np.linalg.norm(tang, axis=1, keepdims=True)
    nrm = np.stack([-tang[:, 1], tang[:, 0]], 1)
    w = np.linspace(w0, w1, len(pts))[:, None] / 2
    left, right = pts + nrm * w, pts - nrm * w
    end, d, n = pts[-1], tang[-1], nrm[-1]
    poly_ = list(map(tuple, left)) + [tuple(end + n * head_w / 2), tuple(end + d * head_len),
                                      tuple(end - n * head_w / 2)] + list(map(tuple, right[::-1]))
    sh = _freeform(shapes, poly_, closed=True)
    sh.fill.solid()
    sh.fill.fore_color.rgb = rgb(fill)
    sh.line.fill.background()
    if name:
        sh.name = name
    return sh


def shape_path(shapes, pts, fill=None, line=None, lw=2, name=None, grad=None):
    """Closed custom shape through `pts` (e.g. sampled curves) with fill/line like box()."""
    sh = _freeform(shapes, [tuple(p) for p in pts], closed=True)
    if grad:
        sh.fill.gradient(); sh.fill.gradient_angle = 270
        g0, g1 = sh.fill.gradient_stops
        g0.position, g1.position = 0.0, 1.0
        g0.color.rgb, g1.color.rgb = rgb(grad[0]), rgb(grad[1])
    elif fill:
        sh.fill.solid(); sh.fill.fore_color.rgb = rgb(fill)
    else:
        sh.fill.background()
    if line:
        sh.line.color.rgb = rgb(line); sh.line.width = E(lw)
    else:
        sh.line.fill.background()
    if name:
        sh.name = name
    return sh


def doc_card(shapes, x0, y0, x1, y1, fill, line, lw=3, r=12, rise=0.15, name=None):
    """Document card: rounded top corners, straight sides, wavy bottom that is lowest near
    the left and rises toward the right (rise = right-end lift as a fraction of height)."""
    h = y1 - y0
    pts = []
    for a in np.linspace(np.pi, 1.5 * np.pi, 8):            # top-left corner
        pts.append((x0 + r + r * np.cos(a), y0 + r + r * np.sin(a)))
    for a in np.linspace(1.5 * np.pi, 2 * np.pi, 8):        # top-right corner
        pts.append((x1 - r + r * np.cos(a), y0 + r + r * np.sin(a)))
    yr = y1 - rise * h
    wave = _bezier((x1, yr), (x1 - 0.35 * (x1 - x0), yr - 0.06 * h), (x0 + 0.45 * (x1 - x0), y1 + 0.04 * h),
                   (x0, y1 - 0.05 * h), 40)
    pts += [tuple(p) for p in wave]
    return shape_path(shapes, pts, fill, line, lw, name=name)


def dot(shapes, cx, cy, r, fill, line="#FFFFFF", name=None):
    return box(shapes, cx - r, cy - r, cx + r, cy + r, fill, line, 1.2, kind=MSO_SHAPE.OVAL, name=name)


# ------------------------------------------------------------------ rasters
def picture(shapes, path, x0, y0, x1, y1, name=None):
    pic = shapes.add_picture(str(path), E(x0), E(y0 + OY), E(x1 - x0), E(y1 - y0))
    if name:
        pic.name = name
    return pic


def crop(src, bbox, out):
    """Plain crop of the source image (e.g. a framed map or photo)."""
    Image.open(src).convert("RGB").crop(bbox).save(out)
    return out


def crop_keyed(src, bbox, bg_hex, out, lo=14, hi=46):
    """Crop and make pixels close to the background transparent (soft edge lo..hi).
    bg_hex=None estimates the background per row from the crop's left/right edge pixels,
    which also removes vertical gradients behind an icon — keep a few px of margin."""
    a = np.asarray(Image.open(src).convert("RGB")).astype(float)
    x0, y0, x1, y1 = bbox
    sub = a[y0:y1, x0:x1]
    if bg_hex is None:
        edges = np.concatenate([sub[:, :3], sub[:, -3:]], axis=1)
        bg = np.median(edges, axis=1)[:, None, :]
    else:
        bg = np.array([int(bg_hex.lstrip("#")[i:i + 2], 16) for i in (0, 2, 4)], float)
    alpha = np.clip((np.linalg.norm(sub - bg, axis=2) - lo) / (hi - lo), 0, 1) * 255
    Image.fromarray(np.dstack([sub, alpha]).astype(np.uint8)).save(out)
    return out


def crop_icon(src, bbox, out, color_hex="#FFFFFF", lum_lo=110, lum_hi=235, dark=False):
    """Single-colour icon from a crop: alpha from luminance (light icon on dark bg by default)."""
    a = np.asarray(Image.open(src).convert("RGB")).astype(float)
    x0, y0, x1, y1 = bbox
    lum = a[y0:y1, x0:x1] @ np.array([0.299, 0.587, 0.114])
    alpha = np.clip((lum - lum_lo) / (lum_hi - lum_lo), 0, 1)
    if dark:
        alpha = 1 - alpha
    c = [int(color_hex.lstrip("#")[i:i + 2], 16) for i in (0, 2, 4)]
    img = np.dstack([np.full_like(lum, c[0]), np.full_like(lum, c[1]), np.full_like(lum, c[2]), alpha * 255])
    Image.fromarray(img.astype(np.uint8)).save(out)
    return out


# ------------------------------------------------------------------ formulas
MATH_DPI = 1200
MATH_DIR = Path(os.environ.get("FIGKIT_CACHE", Path.home() / ".cache" / "figkit")) / "math"
MATH_PACKAGES = r"""\usepackage[T1]{fontenc}
\usepackage{newtxtext}
\usepackage{newtxmath}"""


def set_math_preamble(packages: str):
    """Match the paper's math fonts, e.g. r'\\usepackage{lmodern}' for Computer/Latin Modern,
    or r'\\usepackage{mathptmx}'.  Text parts inside formulas use \\textsf{...}."""
    global MATH_PACKAGES
    MATH_PACKAGES = packages


class TeX(str):
    """Marks a value (e.g. a table cell) that should be typeset as a formula."""


def _pdf_to_png(pdf, png, dpi, transparent=False):
    """Rasterise page 1 of a PDF: poppler (pdftocairo/pdftoppm) when available, otherwise
    pypdfium2 (pip install pypdfium2) - so Windows/macOS need no poppler."""
    pdf, png = Path(pdf), Path(png)
    tool = "pdftocairo" if transparent else "pdftoppm"
    if shutil.which(tool) and not os.environ.get("FIGKIT_NO_POPPLER"):
        args = [tool, "-png", "-r", str(dpi), "-singlefile"] + (["-transp"] if transparent else [])
        subprocess.run(args + [str(pdf), str(png.with_suffix(""))], check=True)
        return png
    try:
        import pypdfium2 as pdfium
    except ImportError as e:
        raise RuntimeError("need poppler (pdftoppm/pdftocairo) or `pip install pypdfium2` to rasterise PDFs") from e
    page = pdfium.PdfDocument(str(pdf))[0]
    img = page.render(scale=dpi / 72, fill_color=(255, 255, 255, 0 if transparent else 255)).to_pil()
    img.convert("RGBA" if transparent else "RGB").save(png)
    return png


def render_tex(tex, color="#1B1B1F"):
    """Typeset `tex` at 10 pt with pdfLaTeX; return (png_path, width_pt, height_pt)."""
    MATH_DIR.mkdir(parents=True, exist_ok=True)
    pre = ("\\documentclass[border=0.6pt]{standalone}\n" + MATH_PACKAGES +
           "\n\\usepackage{xcolor}\n\\begin{document}\n")
    key = hashlib.sha1(f"{pre}|{tex}|{color}|{MATH_DPI}".encode()).hexdigest()[:14]
    png = MATH_DIR / f"{key}.png"
    if not png.exists():
        body = "\\fontsize{10pt}{12pt}\\selectfont\\color[HTML]{%s}%s\n\\end{document}\n" % (
            color.lstrip("#").upper(), tex)
        with tempfile.TemporaryDirectory() as tmp:
            (Path(tmp) / "m.tex").write_text(pre + body)
            r = subprocess.run(["pdflatex", "-interaction=nonstopmode", "-halt-on-error", "m.tex"],
                               cwd=tmp, capture_output=True, text=True)
            if r.returncode != 0:
                err = [l for l in r.stdout.splitlines() if l.startswith("!")][:3]
                raise RuntimeError(f"pdflatex failed for {tex!r}: {' | '.join(err) or r.stdout[-400:]}")
            _pdf_to_png(Path(tmp) / "m.pdf", png, MATH_DPI, transparent=True)
    w, h = Image.open(png).size
    return png, w / MATH_DPI * 72, h / MATH_DPI * 72


def math_pic(shapes, x0, y0, x1, y1, tex, size, color=None, align="c", rot=0, name=None):
    """Place a typeset formula at `size` pt inside the box (centred vertically; shrunk only
    if it would overflow — a warning is logged).  rot=270 for bottom-to-top labels."""
    png, wpt, hpt = render_tex(tex, color or "#1B1B1F")
    k = size / 10 / PT_PER_PX
    w, h = wpt * k, hpt * k
    L, T = (y1 - y0, x1 - x0) if rot in (90, 270) else (x1 - x0, y1 - y0)
    s = min(1.0, L / w, T / h)
    FIT_LOG.append((name or tex[:40], size, size * s))
    w, h = w * s, h * s
    cx, cy = (x0 + x1) / 2, (y0 + y1) / 2
    left = cx - w / 2 if rot or align == "c" else (x0 if align == "l" else x1 - w)
    pic = shapes.add_picture(str(png), E(left), E(cy - h / 2 + OY), E(w), E(h))
    if rot:
        pic.rotation = rot
    pic.name = name or "formula"
    pic._element.nvPicPr.cNvPr.set("descr", tex)
    return pic


# ------------------------------------------------------------------ 1:1 tracing
def ink_lines(src, region, delta=60, gap=3, color=False):
    """Tight ink boxes (l, t, r, b) inside `region` of the source image, one per text line.
    Ink = pixels differing from the region's border median by > delta (luminance, or RGB
    distance with color=True for coloured icons on similar-brightness backgrounds)."""
    x0, y0, x1, y1 = region
    im = Image.open(src).convert("RGB").crop(region)
    a = np.asarray(im).astype(float)
    if color:
        border = np.concatenate([a[0], a[-1], a[:, 0], a[:, -1]])
        diff = np.linalg.norm(a - np.median(border, axis=0), axis=2)
    else:
        lum = a @ np.array([0.299, 0.587, 0.114])
        border = np.concatenate([lum[0], lum[-1], lum[:, 0], lum[:, -1]])
        diff = np.abs(lum - np.median(border))
    mask = diff > delta
    rows = np.where(mask.any(1))[0]
    spans, start, prev = [], None, None
    for r in rows:
        if start is None:
            start = prev = r
        elif r - prev > gap:
            spans.append((start, prev)); start = r
        prev = r
    if start is not None:
        spans.append((start, prev))
    out = []
    for t, b in spans:
        cols = np.where(mask[t:b + 1].any(0))[0]
        out.append((x0 + int(cols.min()), y0 + int(t), x0 + int(cols.max()) + 1, y0 + int(b) + 1))
    return out


_CALIB_FILE = Path(os.environ.get("FIGKIT_CACHE", Path.home() / ".cache" / "figkit")) / "calib.json"


def _calib(family, bold, italic):
    """Baseline offset below the text-box top and left ink offset, in em, as the active renderer
    (see render()) draws `family` - measured once per renderer and cached."""
    import json
    data = json.loads(_CALIB_FILE.read_text()) if _CALIB_FILE.exists() else {}
    order = _render_order(RENDER_BACKEND)
    for b in order:                                   # cached result for the preferred renderer
        if f"{family}|{int(bold)}|{int(italic)}|{b}" in data and b == (_WORKING_RENDERER or order[0]):
            return data[f"{family}|{int(bold)}|{int(italic)}|{b}"]
    px, ppx, em = 6096, 0.48, 120.0                       # 2000-px calibration slide
    prs = Presentation(); prs.slide_width, prs.slide_height = Emu(2000 * px), Emu(1125 * px)
    tb = prs.slides.add_slide(prs.slide_layouts[6]).shapes.add_textbox(Emu(200 * px), Emu(200 * px),
                                                                        Emu(900 * px), Emu(200 * px))
    tf = tb.text_frame
    tf.word_wrap, tf.auto_size = False, MSO_AUTO_SIZE.NONE
    tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0
    tf.vertical_anchor = MSO_ANCHOR.TOP
    r = tf.paragraphs[0].add_run(); r.text = "HHHH"
    r.font.name, r.font.size, r.font.bold, r.font.italic = family, Pt(em * ppx), bold, italic
    with tempfile.TemporaryDirectory() as tmp:
        prs.save(Path(tmp) / "c.pptx")
        render(Path(tmp) / "c.pptx", Path(tmp) / "c.png", dpi=150)
        (l, t, _, _), = ink_lines(Path(tmp) / "c.png", (150, 150, 1200, 450))
    key = f"{family}|{int(bold)}|{int(italic)}|{LAST_RENDERER}"
    f = ImageFont.truetype(_font_file(bold, italic, family).path, 1000)
    L, T, _, _ = f.getbbox("HHHH", anchor="ls")
    base = t - T * em / 1000
    data[key] = [(base - 200) / em, (l - L * em / 1000 - 200) / em]
    _CALIB_FILE.parent.mkdir(parents=True, exist_ok=True)
    _CALIB_FILE.write_text(json.dumps(data, indent=1))
    return data[key]


def trace_text(shapes, src, region, lines, bold=False, italic=False, color="#1B1B1F", family=None,
               delta=60, gap=3, match_width=True, boxes=None, name=None, size_lock=None):
    """Re-typeset text so it lands on the source image's ink: one text box per measured line,
    size from the ink height, character spacing stretched/squeezed to the ink width, left edge
    and baseline aligned.  `lines` must list the exact text of each line top to bottom.
    `boxes` overrides measurement; `size_lock` forces one pt size for every line."""
    if isinstance(lines, str):
        lines = [lines]
    boxes = boxes or ink_lines(src, region, delta, gap)
    if len(boxes) > len(lines):                   # drop slivers of borders / waves caught in the region
        hmed = float(np.median([bb[3] - bb[1] for bb in boxes]))
        boxes = [bb for bb in boxes if bb[3] - bb[1] >= 0.4 * hmed]
    if len(boxes) != len(lines):
        raise ValueError(f"{name or lines}: measured {len(boxes)} ink line(s) {boxes} for {len(lines)} text line(s);"
                         " tighten the region or adjust delta/gap")
    fams = family if isinstance(family, (list, tuple)) else [family or FONT]
    if len(fams) > 1:                              # pick the family whose natural width needs least spacing
        def misfit(fam):
            fo = ImageFont.truetype(_font_file(bold, italic, fam).path, 1000)
            out = []
            for txt, bb in zip(lines, boxes):
                L, Tt, Rr, B = fo.getbbox(txt, anchor="ls")
                emf = (bb[3] - bb[1]) / (B - Tt) * 1000
                out.append(abs((bb[2] - bb[0]) / ((Rr - L) * emf / 1000) - 1))
            return max(out) if out else 0
        fams = [min(fams, key=misfit)]
    family = fams[0]
    f = ImageFont.truetype(_font_file(bold, italic, family).path, 1000)
    gb = [f.getbbox(t, anchor="ls") for t in lines]
    ems = [(b - t) / (gB - gT) * 1000 for (l, t, r, b), (gL, gT, gR, gB) in zip(boxes, gb)]
    em = (size_lock / PT_PER_PX) if size_lock else float(np.median(ems))
    kappa, dx = _calib(family, bold, italic)
    made = []
    em_block = em
    for txt, (l, t, r, b), (gL, gT, gR, gB) in zip(lines, boxes, gb):
        em, spc_px, n = em_block, 0.0, len(txt) - 1
        if match_width and n > 0:
            spc_px = ((r - l) - (gR - gL) * em / 1000) / n
            if spc_px < -0.04 * em:               # the draft's glyphs are narrower: shrink a little
                em = (r - l) / ((gR - gL) / 1000 - 0.04 * n)   # instead of squeezing the letters
                spc_px = -0.04 * em
                if em < 0.9 * em_block:
                    TRACE_LOG.append(f"{name or txt!r}: line {txt!r} set {em / em_block:.0%} of its traced size "
                                     f"to fit the ink width (box {(l, t, r, b)}) - region caught extra ink?")
            elif spc_px > 0.12 * em:
                TRACE_LOG.append(f"{name or txt!r}: line {txt!r} needs {spc_px / em:+.2f} em letter spacing "
                                 f"(box {(l, t, r, b)}) - region caught extra ink or the font is too narrow")
                spc_px = 0.12 * em
        base = t - gT * em / 1000
        left = l - gL * em / 1000 - dx * em
        w = (r - l) + 0.8 * em
        tb = shapes.add_textbox(E(left), E(base - kappa * em + OY), E(w), E(1.35 * em))
        tb.name = f"{name or txt[:24]}"
        _fill_tf(tb.text_frame, [[R(txt, font=family, spc=spc_px * PT_PER_PX)]], em * PT_PER_PX, color,
                 bold, italic, align="l", anchor="t", wrap=False)
        made.append(tb)
    FIT_LOG.append((name or lines[0][:40], em_block * PT_PER_PX, em_block * PT_PER_PX))
    return made


def trace_math(shapes, src, region, tex, color="#1B1B1F", delta=60, fit="height", name=None, box=None,
               max_widen=1.03):
    """Place a typeset formula over the source image's ink in `region`: scaled so its ink height
    (fit="height") or width (fit="width") matches, centred on the ink centre."""
    l, t, r, b = box or (lambda bx: (min(x[0] for x in bx), min(x[1] for x in bx),
                                     max(x[2] for x in bx), max(x[3] for x in bx)))(ink_lines(src, region, delta, 10 ** 6))
    png, _, _ = render_tex(tex, color)
    alpha = np.asarray(Image.open(png).convert("RGBA"))[:, :, 3]
    ys, xs = np.where(alpha > 40)
    cl, ct, cr, cb = xs.min(), ys.min(), xs.max() + 1, ys.max() + 1
    H, W = alpha.shape
    s = (b - t) / (cb - ct) if fit == "height" else (r - l) / (cr - cl)
    if fit == "height" and (cr - cl) * s > (r - l) * max_widen:
        s_w = (r - l) * max_widen / (cr - cl)
        if s_w < 0.8 * s:
            TRACE_LOG.append(f"{name or tex!r}: formula set at {s_w / s:.0%} of the draft's ink height to keep "
                             f"its width ({r - l} px)")
        s = s_w
    cx, cy = (l + r) / 2, (t + b) / 2
    left = cx - ((cl + cr) / 2) * s
    top = cy - ((ct + cb) / 2) * s
    pic = shapes.add_picture(str(png), E(left), E(top + OY), E(W * s), E(H * s))
    pic.name = name or "formula"
    pic._element.nvPicPr.cNvPr.set("descr", tex)
    FIT_LOG.append((name or tex[:40], 1, 1))
    return pic


# ------------------------------------------------------------------ font embedding
_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_FONT_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/font"


def _eot(ttf):
    """Wrap a TrueType/OpenType file as uncompressed Embedded OpenType (EOT v2.1), the format
    PowerPoint stores in ppt/fonts/*.fntdata."""
    import struct
    from fontTools.ttLib import TTFont
    raw = Path(ttf).read_bytes()
    t = TTFont(ttf, lazy=True)
    os2, name = t["OS/2"], t["name"]
    pn = os2.panose
    panose = bytes([pn.bFamilyType, pn.bSerifStyle, pn.bWeight, pn.bProportion, pn.bContrast,
                    pn.bStrokeVariation, pn.bArmStyle, pn.bLetterForm, pn.bMidline, pn.bXHeight])
    head = struct.pack("<LLL", 0, len(raw), 0x00020001) + struct.pack("<L", 0) + panose
    head += struct.pack("<BBLHH", 1, 1 if os2.fsSelection & 1 else 0, os2.usWeightClass, os2.fsType, 0x504C)
    head += struct.pack("<LLLL", os2.ulUnicodeRange1, os2.ulUnicodeRange2, os2.ulUnicodeRange3, os2.ulUnicodeRange4)
    head += struct.pack("<LL", getattr(os2, "ulCodePageRange1", 0), getattr(os2, "ulCodePageRange2", 0))
    head += struct.pack("<L", t["head"].checkSumAdjustment) + b"\0" * 16
    for nid in (1, 2, 5, 4):                                  # family, style, version, full name
        b = (name.getDebugName(nid) or "").encode("utf-16-le")
        head += struct.pack("<HH", 0, len(b)) + b
    head += struct.pack("<HH", 0, 0)                          # Padding5, empty RootString
    return struct.pack("<L", len(head) + len(raw)) + head[4:] + raw


def embed_fonts(pptx, font_files=None):
    """Embed every font family the slide uses (regular/bold/italic/bold-italic as used, plus
    regular) into the .pptx, so PowerPoint and WPS show it without the fonts installed.
    font_files optionally maps (family, bold, italic) -> font path; otherwise fontconfig is used.
    Fonts whose licence forbids embedding (OS/2 fsType restricted bit) are skipped."""
    import zipfile
    from fontTools.ttLib import TTFont
    pptx = Path(pptx)
    with zipfile.ZipFile(pptx) as z:
        items = {i.filename: z.read(i.filename) for i in z.infolist()}
    used = {}
    for nm, data in items.items():
        if not (nm.startswith("ppt/slides/slide") and nm.endswith(".xml")):
            continue
        for rpr in etree.fromstring(data).iter(qn("a:rPr"), qn("a:defRPr"), qn("a:endParaRPr")):
            latin = rpr.find(qn("a:latin"))
            if latin is None or not latin.get("typeface"):
                continue
            fam = latin.get("typeface")
            st = used.setdefault(fam, {(False, False)})
            st.add((rpr.get("b") == "1", rpr.get("i") == "1"))
    if not used:
        return []
    ct = etree.fromstring(items["[Content_Types].xml"])
    ctns = ct.nsmap[None]
    if not any(d.get("Extension") == "fntdata" for d in ct):
        etree.SubElement(ct, f"{{{ctns}}}Default", Extension="fntdata", ContentType="application/x-fontdata")
    rels = etree.fromstring(items["ppt/_rels/presentation.xml.rels"])
    rns = rels.nsmap[None]
    pres = etree.fromstring(items["ppt/presentation.xml"])
    old = pres.find(f"{{{_P}}}embeddedFontLst")
    if old is not None:
        pres.remove(old)
    lst = etree.Element(f"{{{_P}}}embeddedFontLst")
    anchor = pres.find(f"{{{_P}}}notesSz")
    anchor.addnext(lst)
    pres.set("embedTrueTypeFonts", "1")
    n, done = 0, []
    for fam, styles in sorted(used.items()):
        entry = None
        for tag, (b, i) in (("regular", (False, False)), ("bold", (True, False)),
                            ("italic", (False, True)), ("boldItalic", (True, True))):
            if (b, i) not in styles:
                continue
            path = (font_files or {}).get((fam, b, i))
            if path is None:
                try:
                    path = _font_file(b, i, fam).path
                except RuntimeError:
                    continue
            if TTFont(path, lazy=True)["OS/2"].fsType & 0x0002:     # restricted licence
                TRACE_LOG.append(f"font {fam!r} ({tag}) forbids embedding; not embedded")
                continue
            n += 1
            rid, target = f"rIdFigkitFont{n}", f"fonts/figkit_font{n}.fntdata"
            items[f"ppt/{target}"] = _eot(path)
            etree.SubElement(rels, f"{{{rns}}}Relationship", Id=rid, Type=_FONT_REL, Target=target)
            if entry is None:
                entry = etree.SubElement(lst, f"{{{_P}}}embeddedFont")
                etree.SubElement(entry, f"{{{_P}}}font", typeface=fam, pitchFamily="2", charset="0")
            etree.SubElement(entry, f"{{{_P}}}{tag}").set(f"{{{_R}}}id", rid)
            done.append(f"{fam} {tag}")
    if not done:
        pres.remove(lst)
    items["[Content_Types].xml"] = etree.tostring(ct, xml_declaration=True, encoding="UTF-8", standalone=True)
    items["ppt/_rels/presentation.xml.rels"] = etree.tostring(rels, xml_declaration=True, encoding="UTF-8",
                                                              standalone=True)
    items["ppt/presentation.xml"] = etree.tostring(pres, xml_declaration=True, encoding="UTF-8", standalone=True)
    tmp = pptx.with_suffix(".tmp.pptx")
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
        for nm in ["[Content_Types].xml"] + [k for k in items if k != "[Content_Types].xml"]:
            z.writestr(nm, items[nm])
    tmp.replace(pptx)
    return done


# ------------------------------------------------------------------ output & QA
def save(prs, out, shrink_warn=0.85, embed=True):
    """Save, embed the fonts the slide uses (embed=False to skip), and report every
    text/formula that had to shrink below `shrink_warn` x its size."""
    out = Path(out)
    out.parent.mkdir(parents=True, exist_ok=True)
    prs.save(out)
    if embed:
        try:
            got = embed_fonts(out)
            if got:
                print("embedded fonts: " + ", ".join(got))
        except ImportError:
            print("  note: fonts not embedded (pip install fonttools to embed them)")
    small = [(l, a, b) for l, a, b in FIT_LOG if b < a * shrink_warn]
    print(f"saved {out}  ({len(FIT_LOG)} text/formula items)")
    for l, a, b in small:
        print(f"  shrunk: {l!r} {a:g}pt -> {b:.2f}pt  (enlarge its box or shorten it)")
    for w in TRACE_LOG:
        print(f"  trace: {w}")
    return out


RENDER_BACKEND = os.environ.get("FIGKIT_RENDERER", "auto")   # auto | powerpoint | wps | libreoffice
LAST_RENDERER = None
_WORKING_RENDERER = None        # first renderer that succeeded in this run
_RENDERER_NAMES = {"powerpoint": "Microsoft PowerPoint", "wps": "WPS Office", "libreoffice": "LibreOffice"}


def _render_libreoffice(pptx, png, dpi):
    soffice = next((c for c in (shutil.which("soffice"), shutil.which("libreoffice"),
                                r"C:\Program Files\LibreOffice\program\soffice.exe",
                                r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
                                "/Applications/LibreOffice.app/Contents/MacOS/soffice") if c and Path(c).exists()), None)
    if not soffice:
        raise RuntimeError("LibreOffice (soffice) not found")
    with tempfile.TemporaryDirectory() as tmp:
        subprocess.run([soffice, "--headless", "--convert-to", "pdf", "--outdir", tmp, str(pptx)],
                       check=True, capture_output=True, timeout=240)
        pdf = Path(tmp) / (pptx.stem + ".pdf")
        _pdf_to_png(pdf, png, dpi)


def _render_com(progid, pptx, png, dpi):
    """Windows: drive PowerPoint ("PowerPoint.Application") or WPS ("KWPP.Application") through COM
    (needs `pip install pywin32`).  Not exercised in this repo's Linux CI - report issues."""
    import win32com.client                                   # noqa: import only exists on Windows
    app = win32com.client.DispatchEx(progid)
    try:
        pres = app.Presentations.Open(str(pptx), True, False, False)   # read-only, no window
        w_in, h_in = pres.PageSetup.SlideWidth / 72, pres.PageSetup.SlideHeight / 72
        pres.Slides(1).Export(str(png), "PNG", int(round(w_in * dpi)), int(round(h_in * dpi)))
        pres.Close()
    finally:
        app.Quit()


def _wps_python():
    """An interpreter that has pywpsrpc (this one, $FIGKIT_WPS_PYTHON, or install.sh's venv)."""
    venv = Path(os.environ.get("TOPCONF_FIGURE_HOME", Path.home() / ".local/share/topconf-figure")) / "venv/bin/python"
    for cand in (os.environ.get("FIGKIT_WPS_PYTHON"), sys.executable, str(venv)):
        if cand and Path(cand).exists() and subprocess.run(
                [cand, "-c", "import os, pywpsrpc; os._exit(0)"], capture_output=True).returncode == 0:
            return cand
    return None


def _render_wps_linux(pptx, png, dpi):
    """Linux: export through WPS's RPC automation (pywpsrpc) in a private, isolated WPS instance."""
    if not (shutil.which("wpp") or Path("/opt/kingsoft/wps-office").exists()):
        raise RuntimeError("WPS Office for Linux not installed")
    py = _wps_python()
    if not py:
        raise RuntimeError("pywpsrpc not installed (pip install pywpsrpc, or run install.sh)")
    helper = Path(__file__).with_name("wps_export.py")
    with tempfile.TemporaryDirectory() as tmp:
        pdf = Path(tmp) / "slide.pdf"
        try:
            r = subprocess.run([py, str(helper), str(pptx), str(pdf)], capture_output=True, text=True, timeout=180)
        finally:
            subprocess.run([py, str(helper), "--cleanup"], capture_output=True, timeout=60)
        if not pdf.exists():
            raise RuntimeError(f"WPS export failed: {(r.stderr or r.stdout).strip()[-300:]}")
        _pdf_to_png(pdf, png, dpi)


def _render_powerpoint_mac(pptx, png, dpi):
    """macOS: export a PDF with Microsoft PowerPoint via AppleScript, then rasterise it."""
    box = Path.home() / "Library/Containers/com.microsoft.Powerpoint/Data/tmp"    # sandbox-writable
    box.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(dir=box) as tmp:
        pdf = Path(tmp) / "slide.pdf"
        src = Path(tmp) / pptx.name
        shutil.copy2(pptx, src)
        script = (f'tell application "Microsoft PowerPoint"\n open POSIX file "{src}"\n'
                  f' save active presentation in POSIX file "{pdf}" as save as PDF\n'
                  f' close active presentation saving no\nend tell')
        subprocess.run(["osascript", "-e", script], check=True, capture_output=True, timeout=240)
        _pdf_to_png(pdf, png, dpi)


def _render_order(backend):
    if backend != "auto":
        return [backend]
    if sys.platform.startswith("win"):
        return ["powerpoint", "wps", "libreoffice"]
    if sys.platform == "darwin":
        return ["powerpoint", "libreoffice"]
    return ["wps", "libreoffice"]   # Linux: WPS via its RPC API (pywpsrpc), else LibreOffice


def render(pptx, png, dpi=150, backend=None):
    """Render slide 1 to a PNG with a real office suite, automatically:
    Windows -> PowerPoint, then WPS (COM); macOS -> PowerPoint (AppleScript);
    Linux -> WPS (RPC via pywpsrpc, private instance), then LibreOffice as the fallback.
    backend / $FIGKIT_RENDERER forces one of: powerpoint, wps, libreoffice."""
    global LAST_RENDERER, _WORKING_RENDERER
    pptx, png = Path(pptx).resolve(), Path(png).resolve()
    errors = []
    for b in _render_order(backend or RENDER_BACKEND):
        try:
            if b == "libreoffice":
                _render_libreoffice(pptx, png, dpi)
            elif b == "powerpoint" and sys.platform == "darwin":
                _render_powerpoint_mac(pptx, png, dpi)
            elif b == "wps" and sys.platform.startswith("linux"):
                _render_wps_linux(pptx, png, dpi)
            elif b in ("powerpoint", "wps"):
                _render_com("PowerPoint.Application" if b == "powerpoint" else "KWPP.Application", pptx, png, dpi)
            else:
                raise RuntimeError(f"unknown renderer {b!r}")
            LAST_RENDERER = b
            _WORKING_RENDERER = _WORKING_RENDERER or b
            return png
        except Exception as e:                                 # try the next renderer
            errors.append(f"{b}: {e}")
    raise RuntimeError("no renderer worked - " + " | ".join(errors))


def compare(src_png, render_png, out_png, width=1600):
    """Source above, rebuilt slide below, for a side-by-side visual check."""
    a, b = (Image.open(p).convert("RGB") for p in (src_png, render_png))
    a = a.resize((width, round(a.height * width / a.width)))
    b = b.resize((width, round(b.height * width / b.width)))
    c = Image.new("RGB", (width, a.height + b.height + 40), "white")
    c.paste(a, (0, 0)); c.paste(b, (0, a.height + 40))
    d = ImageDraw.Draw(c)
    try:
        f = ImageFont.truetype(_font_file(False, False).path, 22)
    except Exception:
        f = None
    who = _RENDERER_NAMES.get(LAST_RENDERER, "office suite")
    d.text((10, a.height + 8), f"^ source        v rebuilt editable PPTX (rendered by {who})", fill=(200, 0, 0), font=f)
    c.save(out_png)
    return out_png


if __name__ == "__main__":
    sys.exit(print(__doc__))
