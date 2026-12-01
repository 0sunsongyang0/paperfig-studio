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
- Every run names a Latin (a:latin) and an East Asian (a:ea) font; CJK characters are
  measured with the latter.  Fonts resolve through FONT_CHAINS (commercial fonts when
  installed, else the bundled Liberation / Noto CJK); `python3 figkit.py fonts` shows them.
- Two looks from one build script: "trace" (default) copies the AI draft 1:1;
  set_style("academic") (or FIGKIT_STYLE=academic) keeps layout, content and icons but
  applies paper conventions - see references/academic-style.md.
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
    "find_face", "resolve_font", "set_style", "academic", "trace_icon", "flat_icon", "table", "stack_images",
    "cvd_simulate", "tex_text", "PALETTES", "FONT_CHAINS", "LAST_INK", "MSO_SHAPE", "np",
]

# ------------------------------------------------------------------ geometry
SLIDE_W_EMU = 12192000   # standard 16:9 slide width (13.333... in)
PX = 6096.0          # EMU per source pixel (set by new_slide)
PT_PER_PX = 0.48     # typographic points per source pixel (set by new_slide)
OY = 0.0             # vertical offset added to every y (e.g. to centre a figure on a taller slide)
SLIDE_PX = (2000, 1125)  # slide size in source pixels (set by new_slide)
FONT = os.environ.get("FIGKIT_FONT", "Liberation Sans")
FIT_LOG: list[tuple[str, float, float]] = []   # (label, requested pt, fitted pt)
TRACE_LOG: list[str] = []                        # 1:1 tracing warnings (suspicious ink measurements)


def new_slide(width_px, height_px, slide_width_emu=SLIDE_W_EMU, oy=0.0):
    """Blank one-slide deck whose size matches the source image aspect; returns (prs, shapes)."""
    global PX, PT_PER_PX, OY, SLIDE_W_IN, SLIDE_PX
    PX = slide_width_emu / width_px
    PT_PER_PX = slide_width_emu / 12700 / width_px
    OY = oy
    SLIDE_W_IN = slide_width_emu / 914400
    SLIDE_PX = (width_px, height_px)
    FIT_LOG.clear()
    TRACE_LOG.clear()
    CAPTION.clear()
    STYLE_LOG.clear()
    PANEL_TITLES.clear()
    prs = Presentation()
    prs.slide_width, prs.slide_height = E(width_px), E(height_px)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    return prs, slide.shapes


def E(v):
    return Emu(int(round(v * PX)))


def rgb(h):
    return RGBColor.from_string(h.lstrip("#"))


# ------------------------------------------------------------------ style presets
STYLE = os.environ.get("FIGKIT_STYLE", "trace")  # "trace" = copy the draft 1:1; "academic" = paper style
ACAD: dict = {}
CAPTION: list[str] = []          # academic style: figure titles moved out of the figure (-> caption)
STYLE_LOG: list[str] = []        # colour mapping / colour-blindness report (printed by save)
SLIDE_W_IN = SLIDE_W_EMU / 914400

# colour-blind-safe qualitative palettes (Okabe & Ito 2008; Tol 2021 - 'light' is meant for labelled fills)
PALETTES = {
    "okabe-ito": {"blue": "#0072B2", "sky": "#56B4E9", "green": "#009E73", "yellow": "#F0E442",
                  "orange": "#E69F00", "vermillion": "#D55E00", "purple": "#CC79A7"},
    "tol-light": {"blue": "#77AADD", "cyan": "#99DDFF", "mint": "#44BB99", "pear": "#BBCC33", "olive": "#AAAA00",
                  "yellow": "#EEDD88", "orange": "#EE8866", "pink": "#FFAABB"},
    "tol-bright": {"blue": "#4477AA", "cyan": "#66CCEE", "green": "#228833", "yellow": "#CCBB44",
                   "red": "#EE6677", "purple": "#AA3377"},
    "tol-muted": {"indigo": "#332288", "cyan": "#88CCEE", "teal": "#44AA99", "green": "#117733",
                  "olive": "#999933", "sand": "#DDCC77", "rose": "#CC6677", "wine": "#882255", "purple": "#AA4499"},
}
# text roles: printed size (pt) at the figure's final width, weight, colour, font class per scheme
ROLE_PT = {"title": 10, "panel": 9, "head": 8, "body": 8, "note": 7}
ROLE_BOLD = {"title": True, "panel": True, "head": True, "body": False, "note": False}
ROLE_COLOR = {"title": "#1A1A1A", "panel": "#1A1A1A", "head": "#1A1A1A", "body": "#1A1A1A", "note": "#404040"}
SCHEMES = {"serif": dict.fromkeys(ROLE_PT, "serif"),            # Times + Songti (SimSun)
           "sans": dict.fromkeys(ROLE_PT, "sans"),              # Arial/Helvetica + Heiti (SimHei)
           "mixed": {"title": "sans", "panel": "sans", "head": "serif", "body": "serif", "note": "serif"}}
# ("mixed": sans display headings over serif text - the 黑体标题 / 宋体正文 convention; box labels stay
#  serif because they must fit the draft's boxes at the role size)
# printed line widths (pt): one per role
LINE_PT = {"connector": 0.9, "border": 0.6, "panel": 0.6, "axis": 0.6, "data": 1.1, "rule": 0.8, "midrule": 0.5}
RADIUS_PT = 2.5                  # printed corner-radius cap (pt); radii are also scaled by 0.6
PANEL_AREA = 0.06                # shapes covering >= 6 % of the slide count as panels (nearly white)
HUE_KEEP = 12                    # degrees of the draft's own hue kept around each palette hue


def set_style(name="academic", scheme="mixed", palette="okabe-ito", print_width_in=6.75, trim=True,
              families=None, arrow=("lg", "med"), accent_titles=True):
    """Choose how the rebuilt figure looks.  "trace" (default) copies the draft 1:1.  "academic" keeps
    the layout and the content but applies the conventions of published figures:
      text    one font, size and weight per role (title / panel / head / body / note), sized for the
              printed figure (print_width_in: 6.75 = full width of a two-column page, 5.5 = NeurIPS/ICLR
              text width); Latin + CJK pairs per `scheme`: "serif" Times + Songti/SimSun, "sans"
              Arial + Heiti/SimHei, "mixed" (default) sans panel titles + serif everything else;
              no letter-spacing tricks;
              the figure title is moved to the caption (written next to the .pptx).
      colour  fills, lines and coloured text are remapped onto a colour-blind-safe `palette`: hues are
              assigned to palette families once for the whole figure, lightness follows the role (big
              panels almost white, boxes light tints, accents mid tones, borders darker); gradients
              become flat fills; near-black lines become dark grey.
      lines   one width per role (connector / border / axis / data), uniform arrowheads, small radii.
      icons   kept exactly as drawn (trace_icon cuts them out in colour; flat_icon is opt-in only);
      shapes  doc_card() drops the wavy bottom and stacked pages; table() draws booktabs rules
              instead of a cell grid; panel titles take their panel's dark hue (accent_titles).
    `families` maps a source colour (hex) to a palette family name to override the automatic choice;
    `trim` crops the empty band a removed title leaves at the top."""
    global STYLE
    STYLE = name
    if name == "academic":
        if scheme not in SCHEMES or palette not in PALETTES:
            raise ValueError(f"scheme in {list(SCHEMES)}, palette in {list(PALETTES)}")
        ACAD.clear()
        ACAD.update(scheme=scheme, palette=palette, print_width_in=print_width_in, trim=trim, arrow=arrow,
                    accent_titles=accent_titles, families={k.upper(): v for k, v in (families or {}).items()})
        PANEL_TITLES.clear()


def academic():
    return STYLE == "academic"


def tex_text(s, role="body"):
    """Words inside a formula in the figure's text face: \\textrm in a serif scheme, \\textsf otherwise
    (the trace style keeps \\textsf, closest to the sans lettering of AI drafts)."""
    serif = academic() and SCHEMES[ACAD["scheme"]][role] == "serif"
    return (r"\textrm{" if serif else r"\textsf{") + s + "}"


def _print_k():
    """Slide points per printed point."""
    return SLIDE_W_IN / ACAD.get("print_width_in", 6.75)


def _pt_px(print_pt):
    """Printed points -> source pixels."""
    return print_pt * _print_k() / PT_PER_PX


def _role(role):
    """(latin family, CJK family, slide pt, bold, colour) of a text role in the academic style."""
    cls = SCHEMES[ACAD["scheme"]][role]
    return (resolve_font(cls), resolve_font(cls + "-cjk"), ROLE_PT[role] * _print_k(), ROLE_BOLD[role],
            ROLE_COLOR[role])


def _text_color(color, role_color):
    """Academic text colour: light text (on a dark fill) and coloured emphasis stay (the latter is
    remapped to the palette at save time); everything dark becomes the role colour."""
    L, C, _ = _lch(color)
    return color if L > 75 or C >= 15 else role_color


def _lw(kind, lw):
    return _pt_px(LINE_PT[kind]) if academic() else lw


def _radius(r):
    return min(r * 0.6, _pt_px(RADIUS_PT)) if academic() and r else r


# colour science: sRGB <-> CIELAB (D65), LCh, gamut-safe tints
_M_XYZ = np.array([[0.4124564, 0.3575761, 0.1804375], [0.2126729, 0.7151522, 0.0721750],
                   [0.0193339, 0.1191920, 0.9503041]])
_WHITE = np.array([0.95047, 1.0, 1.08883])


def _hex2rgb(h):
    h = h.lstrip("#")
    return np.array([int(h[i:i + 2], 16) for i in (0, 2, 4)], float)


def _rgb2lab(rgb255):
    c = np.asarray(rgb255, float) / 255
    lin = np.where(c <= 0.04045, c / 12.92, ((c + 0.055) / 1.055) ** 2.4)
    xyz = lin @ _M_XYZ.T / _WHITE
    f = np.where(xyz > 216 / 24389, np.cbrt(xyz), (24389 / 27 * xyz + 16) / 116)
    return np.stack([116 * f[..., 1] - 16, 500 * (f[..., 0] - f[..., 1]), 200 * (f[..., 1] - f[..., 2])], -1)


def _lab2rgb01(lab):
    """Lab -> sRGB in 0..1 (not clipped, so callers can test the gamut)."""
    lab = np.asarray(lab, float)
    fy = (lab[..., 0] + 16) / 116
    f = np.stack([fy + lab[..., 1] / 500, fy, fy - lab[..., 2] / 200], -1)
    xyz = np.where(f ** 3 > 216 / 24389, f ** 3, (116 * f - 16) / (24389 / 27)) * _WHITE
    lin = xyz @ np.linalg.inv(_M_XYZ).T
    return np.where(lin <= 0.0031308, 12.92 * lin, 1.055 * np.clip(lin, 0, None) ** (1 / 2.4) - 0.055)


def _lch(hx):
    L, a, b = _rgb2lab(_hex2rgb(hx))
    return float(L), float(np.hypot(a, b)), float(np.degrees(np.arctan2(b, a)) % 360)


def _lch_hex(L, C, h):
    """Hex colour for L, C, h; chroma is reduced until the colour is inside sRGB."""
    for _ in range(60):
        c = _lab2rgb01([L, C * np.cos(np.radians(h)), C * np.sin(np.radians(h))])
        if (c >= -0.002).all() and (c <= 1.002).all():
            break
        C *= 0.93
    r, g, b = (int(round(v * 255)) for v in np.clip(c, 0, 1))
    return f"#{r:02X}{g:02X}{b:02X}"


def _hdist(h1, h2):
    d = abs(h1 - h2) % 360
    return min(d, 360 - d)


# tone = (lightness, chroma factor of the family colour, chroma cap); None = the family's own lightness
_TONES = {"tint": (97.5, 0.08, 4), "light": (93, 0.22, 16), "fill": (87, 0.36, 26), "mid": (76, 0.55, 40),
          "accent": (None, 1.0, 70), "line_light": (72, 0.45, 32), "line": (45, 0.7, 48), "text": (33, 0.7, 45),
          "title": (30, 0.75, 50)}


def _tone(fam_hex, tone):
    Lb, Cb, hb = _lch(fam_hex)
    L, k, cap = _TONES[tone]
    return _lch_hex(min(max(Lb, 48), 68) if L is None else L, min(Cb * k, cap), hb)


def _neutral(L, kind, panel):
    if kind == "fill":
        if panel or L >= 97:
            return "#FFFFFF" if L >= 93 else "#F7F7F7"
        return "#F2F2F2" if L >= 88 else "#E3E3E3" if L >= 75 else "#B3B3B3" if L >= 50 else "#4D4D4D"
    if kind == "line":
        if panel:                                                   # frames around panels / legends
            return "#BDBDBD" if L >= 75 else "#8C8C8C"
        return "#BDBDBD" if L >= 75 else "#8C8C8C" if L >= 50 else "#404040"
    return None                                                     # text: keep


def _assign_families(hues):
    """Palette family for each (hue, uses) cluster: clusters used more than once get the assignment
    with the smallest weighted hue distance, one family each while there are enough (distinct source
    hues stay distinct); one-off colours (a single chart marker) share the nearest family."""
    import itertools
    fams = PALETTES[ACAD["palette"]]
    fh = {n: _lch(c)[2] for n, c in fams.items()}
    names = list(fams)
    near = lambda h: min(names, key=lambda n: _hdist(h, fh[n]))
    main = [k for k, (h, w) in enumerate(hues) if w > 1]
    out = [near(h) for h, _ in hues]
    if main and len(main) <= len(names):
        best = min(itertools.permutations(names, len(main)),
                   key=lambda p: sum(hues[k][1] * _hdist(hues[k][0], fh[n]) ** 2 for k, n in zip(main, p)))
        for k, n in zip(main, best):
            out[k] = n
    return out


def _fill_color(hx, fam_hex, panel, offset=0.0, nudge=0.0):
    """Palette version of a fill: panels become a whisper of the family hue; other fills keep their
    lightness order but move into the light range (100 - (100 - L) * 0.6), so text stays readable and
    a bar's fill still stands out from its track; dark fills (that carry white text) stay dark."""
    L, _, _ = _lch(hx)
    Lb, Cb, hb = _lch(fam_hex)
    hb = (hb + nudge) % 360
    if panel:
        return _lch_hex(97.5, min(Cb * 0.08, 4), hb)
    Ln = min(max(L, 35), 52) if L < 50 else min(max(100 - (100 - L) * 0.6 + offset, 60), 95)
    cap = (6 + (100 - Ln) * 1.5) * (1 + max(0, Lb - 65) / 25)      # light hues (yellow) keep more chroma
    Cn = min(Cb * (max(100 - Ln, 0) / max(100 - Lb, 1)) ** 0.6 * 0.9, cap, Cb)
    return _lch_hex(Ln, Cn, hb)


def _line_color(hx, fam_hex, nudge=0.0):
    """Palette version of a line: the family hue at (about) the line's own lightness - light frames stay
    light, borders stay dark - with chroma that falls off towards white."""
    L, _, _ = _lch(hx)
    _, Cb, hb = _lch(fam_hex)
    hb = (hb + nudge) % 360
    Ln = min(max(L, 32), 92)
    return _lch_hex(Ln, min(Cb * (0.7 if Ln < 62 else 0.45), 48 if Ln < 62 else 32 * (100 - Ln) / 28), hb)


PANEL_TITLES: list = []        # text boxes with role "panel" (coloured with their panel's hue at save)


def _academic_colors(prs, slides=None, skip=None):
    """Remap every fill / line / coloured-text colour (srgbClr) of the slides (default: slide 1) onto
    the palette (see set_style): shapes, connectors and table cells; one mapping for the whole deck.
    skip(sp) -> True leaves a shape's own fill and line as they are (e.g. custom-drawn illustrations)."""
    from collections import Counter
    W, H = prs.slide_width, prs.slide_height
    uses, panels = [], []
    solid, rgb_ = qn("a:solidFill"), qn("a:srgbClr")
    for root in [s_._element for s_ in (slides if slides is not None else [prs.slides[0]])]:
        for sp in root.iter(qn("p:sp"), qn("p:cxnSp")):
            spPr = sp.find(qn("p:spPr"))
            if spPr is not None and not (skip and skip(sp)):
                xfrm = spPr.find(qn("a:xfrm"))
                ext = xfrm.find(qn("a:ext")) if xfrm is not None else None
                panel = ext is not None and int(ext.get("cx")) * int(ext.get("cy")) >= PANEL_AREA * W * H
                for el in spPr.findall(f"{solid}/{rgb_}"):
                    uses.append((el, "fill", panel))
                    if panel:
                        off = xfrm.find(qn("a:off"))
                        x, y, cx, cy = (int(v) for v in (off.get("x"), off.get("y"), ext.get("cx"), ext.get("cy")))
                        panels.append(((x, y, x + cx, y + cy), "#" + el.get("val").upper()))
                for el in spPr.findall(f"{qn('a:ln')}/{solid}/{rgb_}"):
                    uses.append((el, "line", panel))
        for tcPr in root.iter(qn("a:tcPr")):                       # table cells
            for el in tcPr.findall(f"{solid}/{rgb_}"):
                uses.append((el, "fill", False))
            for side in ("a:lnL", "a:lnR", "a:lnT", "a:lnB"):
                for el in tcPr.findall(f"{qn(side)}/{solid}/{rgb_}"):
                    uses.append((el, "line", False))
        for rpr in root.iter(qn("a:rPr")):
            el = rpr.find(f"{solid}/{rgb_}")
            if el is not None:
                uses.append((el, "text", False))

    def chromatic(hx, kind):
        L, C, _ = _lch(hx)
        if kind == "text":
            return C >= 15
        if kind == "line" and L < 35 and C < 30:          # near-black navy/brown lines -> neutral grey
            return False
        return C >= 8

    weight = Counter("#" + el.get("val").upper() for el, k, _ in uses if chromatic("#" + el.get("val"), k))
    fixed = dict(ACAD["families"])
    clusters = []                                          # [mean hue, [hex...], weight]
    for hx in sorted(weight, key=lambda x: _lch(x)[2]):
        if hx in fixed:
            continue
        h = _lch(hx)[2]
        if clusters and _hdist(h, clusters[-1][0]) < 15:
            c = clusters[-1]
            c[1].append(hx)
            c[2] += weight[hx]
            v = sum(weight[x] * np.array([np.cos(np.radians(_lch(x)[2])), np.sin(np.radians(_lch(x)[2]))])
                    for x in c[1])
            c[0] = float(np.degrees(np.arctan2(v[1], v[0])) % 360)
        else:
            clusters.append([h, [hx], weight[hx]])
    if len(clusters) > 1 and _hdist(clusters[0][0], clusters[-1][0]) < 15:    # hue wraps around 360
        last = clusters.pop()
        clusters[0][1] += last[1]
        clusters[0][2] += last[2]
    fams = PALETTES[ACAD["palette"]]
    fam_of, nudge = dict(fixed), {}
    for (h, members, w), fam in zip(clusters, _assign_families([(c[0], c[2]) for c in clusters])):
        fam_of.update(dict.fromkeys(members, fam))
        d = (h - _lch(fams[fam])[2] + 180) % 360 - 180          # keep a little of the draft's own hue
        nudge.update(dict.fromkeys(members, float(np.clip(d, -HUE_KEEP, HUE_KEEP))))
        STYLE_LOG.append(f"colour: hue {h:3.0f} x{w:<3d} ({', '.join(members[:4])}{', ...' if len(members) > 4 else ''})"
                         f" -> {fam} {fams[fam]}")
    # representative box fill per family (most used), then push families apart in lightness until
    # they stay distinguishable for deuteranopes and protanopes too
    reps = {}
    for el, kind, panel in uses:
        hx = "#" + el.get("val").upper()
        if kind == "fill" and not panel and hx in fam_of and chromatic(hx, kind):
            reps.setdefault(fam_of[hx], Counter())[hx] += 1
    reps = {f: c.most_common(1)[0][0] for f, c in reps.items()}
    offsets = dict.fromkeys(fams, 0.0)
    for _ in range(10):
        worst = _cvd_pairs({f: _fill_color(h, fams[f], False, offsets[f], nudge.get(h, 0))
                            for f, h in reps.items()})
        if not worst or worst[0][0] >= 8:
            break
        _, a, b, _ = worst[0]
        la, lb = _lch(_fill_color(reps[a], fams[a], False, offsets[a], nudge.get(reps[a], 0)))[0], \
            _lch(_fill_color(reps[b], fams[b], False, offsets[b], nudge.get(reps[b], 0)))[0]
        hi, lo = (a, b) if la >= lb else (b, a)
        if offsets[hi] >= 3 and offsets[lo] <= -6:
            break
        offsets[hi] = min(offsets[hi] + 1, 3)
        offsets[lo] = max(offsets[lo] - 2, -6)
    panel_fam = []
    for (x0, y0, x1, y1), hx in panels:
        if hx in fam_of and chromatic(hx, "fill"):
            panel_fam.append(((x0, y0, x1, y1), fam_of[hx]))
    for el, kind, panel in uses:
        hx = "#" + el.get("val").upper()
        L, _, _ = _lch(hx)
        if hx in fam_of and chromatic(hx, kind):
            fam = fams[fam_of[hx]]
            new = _fill_color(hx, fam, panel, offsets[fam_of[hx]], nudge.get(hx, 0)) if kind == "fill" else \
                _line_color(hx, fam, nudge.get(hx, 0)) if kind == "line" else _tone(fam, "text")
        else:
            new = _neutral(L, kind, panel)
        if new:
            el.set("val", new.lstrip("#"))
    if ACAD.get("accent_titles"):                         # panel titles in their panel's dark hue
        for tb in PANEL_TITLES:
            off, ext = tb._element.find(f".//{qn('a:off')}"), tb._element.find(f".//{qn('a:ext')}")
            cx = int(off.get("x")) + int(ext.get("cx")) // 2
            cy = int(off.get("y")) + int(ext.get("cy")) // 2
            inside = [(r_, f) for r_, f in panel_fam if r_[0] <= cx <= r_[2] and r_[1] <= cy <= r_[3]]
            if inside:
                r_, f = min(inside, key=lambda t: (t[0][2] - t[0][0]) * (t[0][3] - t[0][1]))
                for rpr in tb._element.iter(qn("a:rPr")):          # text colour only, dark text only
                    el = rpr.find(f"{qn('a:solidFill')}/{qn('a:srgbClr')}")
                    if el is not None and _lch("#" + el.get("val"))[0] < 60:
                        el.set("val", _tone(fams[f], "title").lstrip("#"))
    final = {f: _fill_color(h, fams[f], False, offsets[f], nudge.get(h, 0)) for f, h in reps.items()}
    _cvd_report(final, offsets)


# colour-vision-deficiency simulation (Machado, Oliveira & Fernandes 2009, severity 1.0, linear RGB)
CVD = {"deuteranopia": [[0.367322, 0.860646, -0.227968], [0.280085, 0.672501, 0.047413],
                        [-0.011820, 0.042940, 0.968881]],
       "protanopia": [[0.152286, 1.052583, -0.204868], [0.114503, 0.786281, 0.099216],
                      [-0.003882, -0.048116, 1.051998]],
       "tritanopia": [[1.255528, -0.076749, -0.178779], [-0.078411, 0.930809, 0.147602],
                      [0.004733, 0.691367, 0.303900]]}


def cvd_simulate(rgb255, kind):
    """Simulate a colour-vision deficiency on an (..., 3) array of 0-255 sRGB values."""
    c = np.asarray(rgb255, float) / 255
    lin = np.where(c <= 0.04045, c / 12.92, ((c + 0.055) / 1.055) ** 2.4)
    sim = np.clip(lin @ np.array(CVD[kind]).T, 0, 1)
    return np.where(sim <= 0.0031308, 12.92 * sim, 1.055 * sim ** (1 / 2.4) - 0.055) * 255


def _cvd_pairs(rep, kinds=("normal", "deuteranopia", "protanopia")):
    """[(dE, family a, family b, vision)] for every pair of box fills, smallest first (CIE76)."""
    names = list(rep)
    if len(names) < 2:
        return []
    cols = np.array([_hex2rgb(rep[n]) for n in names])
    out = []
    for kind in kinds:
        lab = _rgb2lab(cols if kind == "normal" else cvd_simulate(cols, kind))
        out += [(float(np.linalg.norm(lab[i] - lab[j])), names[i], names[j], kind)
                for i in range(len(names)) for j in range(i + 1, len(names))]
    return sorted(out)


def _cvd_report(rep, offsets=None):
    """Smallest colour difference between the box fills of different palette families, for normal
    vision and the three dichromacies (< 8 is flagged: keep a text label on such boxes)."""
    pairs = _cvd_pairs(rep, ("normal", "deuteranopia", "protanopia", "tritanopia"))
    if not pairs:
        return
    out = []
    for kind in ("normal", "deuteranopia", "protanopia", "tritanopia"):
        d, a, b, _ = min(p for p in pairs if p[3] == kind)
        out.append(f"{kind} {d:.0f}" + (f" ({a}/{b} close)" if d < 8 else ""))
    moved = {f: o for f, o in (offsets or {}).items() if o}
    STYLE_LOG.append("colour-blind check, min dE between box fills: " + ", ".join(out)
                     + (f"; lightness separated: {moved}" if moved else ""))


# --------------------------------------------------------------- font metrics
_FONT_CACHE: dict = {}
EA_FONT = os.environ.get("FIGKIT_EA_FONT")      # East Asian (CJK) font for a:ea; None = from FONT_CHAINS
FONT_NOTES: list[str] = []                       # which family each font class resolved to (printed by save)


def set_font(family, ea=None):
    """Switch the default slide font (must be installed; widths are measured with it).
    `ea` sets the matching CJK font written to a:ea (default: the first installed font of the
    "serif-cjk" or "sans-cjk" chain, whichever class `family` belongs to)."""
    global FONT, EA_FONT
    FONT = family
    if ea:
        EA_FONT = ea


BUNDLED_FONTS = Path(__file__).resolve().parents[3] / "fonts"      # <repo>/fonts (shipped with the project)
_STYLE_NAMES = {(False, False): ("regular", "book", "roman", "normal", "medium"), (True, False): ("bold",),
                (False, True): ("italic", "oblique"), (True, True): ("bold italic", "bolditalic", "bold oblique")}
_FONT_INDEX: dict = {}

# Font classes -> families in order of preference.  Commercial fonts (Times New Roman, Arial, SimSun,
# SimHei, the macOS CJK fonts) are never bundled: they are used when installed, otherwise figkit falls
# back to the redistributable fonts in <repo>/fonts (Liberation Serif / Sans: same widths as Times New
# Roman / Arial; Noto Serif / Sans CJK SC: GB2312 subsets).  The first installed family is written to
# the slide, so a deck built on Windows says "Times New Roman" and one built on Linux "Liberation Serif".
FONT_CHAINS = {
    "serif": ["Times New Roman", "Liberation Serif", "TeX Gyre Termes", "Tinos", "Nimbus Roman", "Times"],
    "sans": ["Arial", "Liberation Sans", "Helvetica", "TeX Gyre Heros", "Arimo", "Nimbus Sans"],
    "serif-cjk": ["SimSun", "Songti SC", "STSong", "Noto Serif CJK SC", "Source Han Serif SC", "Noto Serif SC"],
    "sans-cjk": ["SimHei", "Heiti SC", "STHeiti", "Noto Sans CJK SC", "Source Han Sans SC", "Noto Sans SC"],
}
# (UI fonts such as Microsoft YaHei and PingFang are left out on purpose: papers pair Times with
#  Songti and Arial/Helvetica with Heiti.)
_RESOLVED: dict = {}


def _bundled_families():
    if "_bundled" not in _RESOLVED:
        fams = set()
        for f in BUNDLED_FONTS.glob("*.[ot]tf"):
            try:
                fams.add(ImageFont.truetype(str(f), 10).getname()[0])
            except Exception:
                pass
        _RESOLVED["_bundled"] = fams
    return _RESOLVED["_bundled"]


def resolve_font(cls):
    """First installed family of FONT_CHAINS[cls] ("serif", "sans", "serif-cjk", "sans-cjk").
    $FIGKIT_PORTABLE=1 skips everything that is not bundled in <repo>/fonts, so the deck only names
    fonts the installers ship (useful when the .pptx goes to machines you do not control)."""
    if cls in _RESOLVED:
        return _RESOLVED[cls]
    skipped = []
    for fam in FONT_CHAINS[cls]:
        if os.environ.get("FIGKIT_PORTABLE") and fam not in _bundled_families():
            skipped.append(f"{fam} (not bundled)")
            continue
        if find_face(fam):
            _RESOLVED[cls] = fam
            FONT_NOTES.append(f"{cls}: {fam}" + (f"  [skipped: {', '.join(skipped)}]" if skipped else ""))
            return fam
        skipped.append(f"{fam} (not installed)")
    raise RuntimeError(f"no font of class {cls!r} found ({', '.join(skipped)}); run the installer")


def font_class(family):
    """'serif' or 'sans' for a Latin family (chain membership, then the name)."""
    if family in FONT_CHAINS["serif"] or family in FONT_CHAINS["serif-cjk"]:
        return "serif"
    if family in FONT_CHAINS["sans"] or family in FONT_CHAINS["sans-cjk"]:
        return "sans"
    low = family.lower()
    return "serif" if any(k in low for k in ("serif", "times", "roman", "termes", "song", "ming", "garamond",
                                             "libertin", "palatin", "pagella", "georgia")) and "sans" not in low \
        else "sans"


def _ea_for(latin):
    """CJK partner of a Latin family: Songti/SimSun with serif, Heiti/SimHei with sans."""
    return EA_FONT or resolve_font("serif-cjk" if font_class(latin) == "serif" else "sans-cjk")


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
    """(family, style) -> (file, face index) for every TrueType/OpenType file and collection (.ttc/.otc)
    in $FIGKIT_FONT_DIRS, the platform font folders and the bundled fonts (no fontconfig needed:
    Windows, macOS, minimal Linux).  Earlier folders win, so installed fonts beat the bundled copies."""
    if _FONT_INDEX:
        return _FONT_INDEX
    for d in _font_dirs():
        if not d.is_dir():
            continue
        for f in sorted(d.rglob("*")):
            suf = f.suffix.lower()
            if suf not in (".ttf", ".otf", ".ttc", ".otc"):
                continue
            n = 1
            if suf in (".ttc", ".otc"):
                try:
                    with open(f, "rb") as fh:
                        head = fh.read(12)
                    n = int.from_bytes(head[8:12], "big") if head[:4] == b"ttcf" else 1
                except OSError:
                    continue
            for i in range(min(n, 64)):
                try:
                    fam, sty = ImageFont.truetype(str(f), 10, index=i).getname()
                except Exception:                               # unreadable / bitmap fonts
                    continue
                _FONT_INDEX.setdefault((fam.lower(), (sty or "regular").lower()), (str(f), i))
    return _FONT_INDEX


def find_face(family, bold=False, italic=False):
    """(path, face index) of the installed (or bundled) font for family + style, or None.
    Order: fontconfig (Linux, unless $FIGKIT_NO_FONTCONFIG), then a scan of the platform font
    folders, then the fonts shipped in <repo>/fonts."""
    style = {(False, False): "Regular", (True, False): "Bold",
             (False, True): "Italic", (True, True): "Bold Italic"}[(bold, italic)]
    if shutil.which("fc-match") and not os.environ.get("FIGKIT_NO_FONTCONFIG"):
        out = subprocess.run(["fc-match", "-f", "%{family}|%{style}|%{file}|%{index}", f"{family}:style={style}"],
                             capture_output=True, text=True).stdout
        fam, sty, f, ix = (out.split("|") + ["", "", "", ""])[:4]
        if family.lower() in [x.strip().lower() for x in fam.split(",")] and f:
            want = _STYLE_NAMES[(bold, italic)]
            if any(w in sty.lower() for w in want) or (not bold and not italic):
                return f, int(ix or 0)
    idx = _scan_fonts()
    for st in _STYLE_NAMES[(bold, italic)]:
        if (family.lower(), st) in idx:
            return idx[(family.lower(), st)]
    return None


def find_font(family, bold=False, italic=False):
    """Path of the installed (or bundled) font file for family + style, or None (see find_face)."""
    face = find_face(family, bold, italic)
    return face[0] if face else None


def _face(family, bold=False, italic=False):
    """find_face with style fallback: a missing bold/italic face (e.g. the bundled CJK fonts, which
    ship Regular only) is measured with the regular face; the office suite synthesises the style."""
    for b, i in ((bold, italic), (bold, False), (False, italic), (False, False)):
        face = find_face(family, b, i)
        if face:
            if (b, i) != (bold, italic):
                note = f"{family}: no {' '.join(w for w, on in (('bold', bold), ('italic', italic)) if on)} face, synthesised"
                if note not in FONT_NOTES:
                    FONT_NOTES.append(note)
            return face
    return None


def _pil(family, bold=False, italic=False, size=100):
    key = (family, bold, italic, size)
    if key not in _FONT_CACHE:
        face = _face(family, bold, italic)
        if face is None:
            raise RuntimeError(f"font '{family}' not found; run the installer (it installs the bundled fonts), "
                               f"install it yourself, or point $FIGKIT_FONT_DIRS at a folder that has it")
        _FONT_CACHE[key] = ImageFont.truetype(face[0], size, index=face[1])
    return _FONT_CACHE[key]


def _font_file(bold, italic, family=None):
    return _pil(family or FONT, bold, italic, 100)


def _is_ea(ch):
    """Characters that PowerPoint/WPS draw with the East Asian font (a:ea)."""
    o = ord(ch)
    return (0x2E80 <= o <= 0x9FFF or 0xAC00 <= o <= 0xD7AF or 0xF900 <= o <= 0xFAFF or 0xFE30 <= o <= 0xFE4F
            or 0xFF00 <= o <= 0xFFEF or 0x20000 <= o <= 0x2FFFF)


def _segments(txt):
    out = []
    for ch in txt:
        e = _is_ea(ch)
        if out and out[-1][0] == e:
            out[-1][1] += ch
        else:
            out.append([e, ch])
    return out


def _text_len(txt, latin, ea, bold=False, italic=False, size=100):
    """Advance width of mixed Latin/CJK text: CJK runs measured with `ea`, the rest with `latin`."""
    return sum(_pil(ea if e else latin, bold, italic, size).getlength(s) for e, s in _segments(txt))


def _text_bbox(txt, latin, ea, bold=False, italic=False, size=1000):
    """Ink bbox (l, t, r, b) relative to the baseline origin (anchor 'ls') of mixed Latin/CJK text."""
    x, box_ = 0.0, None
    for e, s in _segments(txt):
        f = _pil(ea if e else latin, bold, italic, size)
        l, t, r, b = f.getbbox(s, anchor="ls")
        if r > l:
            bb = (x + l, t, x + r, b)
            box_ = bb if box_ is None else (min(box_[0], bb[0]), min(box_[1], bb[1]),
                                            max(box_[2], bb[2]), max(box_[3], bb[3]))
        x += f.getlength(s)
    return box_ or (0, 0, 0, 0)


# ------------------------------------------------------------------ text
def R(text, **st):
    """A styled run: b, i, sub, sup, color, scale (relative size)."""
    return (text, st)


def _runs(line):
    if isinstance(line, str):
        return [R(line)]
    return [line] if isinstance(line, tuple) else line


def _line_width_px(line, size_pt, bold, italic, latin=None, ea=None):
    em = size_pt / PT_PER_PX
    w = 0.0
    for t, st in _runs(line):
        lat = st.get("font", latin or FONT)
        scale = (0.7 if (st.get("sub") or st.get("sup")) else 1.0) * st.get("scale", 1.0)
        w += _text_len(t, lat, st.get("ea", ea) or _ea_for(lat), st.get("b", bold), st.get("i", italic), 100) \
            * em / 100 * scale
    return w


def fit_size(lines, size, w, h, bold=False, italic=False, spacing=1.0, latin=None, ea=None):
    """Largest size <= `size` (0.25 pt steps) at which every line fits w x h px."""
    while size > 6:
        widest = max(_line_width_px(l, size, bold, italic, latin, ea) for l in lines)
        tall = sum(max(st.get("scale", 1.0) for _, st in _runs(l)) for l in lines) \
            * size / PT_PER_PX * 1.17 * spacing
        if widest <= w * 0.96 and tall <= h * 1.04:
            break
        size -= 0.25
    return size


_META: dict = {}


def _font_meta(family):
    """(panose, pitchFamily, charset) for a:latin / a:ea, read from the font file: PowerPoint and WPS
    use them to pick a look-alike when the family is missing (e.g. Liberation Serif -> Times New Roman)."""
    if family not in _META:
        pan, cjk = None, family in FONT_CHAINS["serif-cjk"] + FONT_CHAINS["sans-cjk"]
        face = _face(family)
        if face:
            try:
                from fontTools.ttLib import TTFont
                os2 = TTFont(face[0], fontNumber=face[1], lazy=True)["OS/2"]
                p = os2.panose
                pan = "".join(f"{v:02X}" for v in (p.bFamilyType, p.bSerifStyle, p.bWeight, p.bProportion,
                                                   p.bContrast, p.bStrokeVariation, p.bArmStyle, p.bLetterForm,
                                                   p.bMidline, p.bXHeight))
                cjk = cjk or bool(getattr(os2, "ulCodePageRange1", 0) & (1 << 18))      # GB2312 code page
            except Exception:
                pass
        pitch = "2" if cjk else ("18" if font_class(family) == "serif" else "34")   # roman / swiss
        _META[family] = (pan, pitch, "-122" if cjk else "0")                       # -122 = GB2312
    return _META[family]


def _typefaces(rPr, latin, ea):
    """Write a:latin (Latin text), a:ea (Chinese/Japanese/Korean) and a:cs on a run, with panose hints."""
    for tag in ("a:latin", "a:ea", "a:cs"):
        for el in rPr.findall(qn(tag)):
            rPr.remove(el)
    for tag, fam in (("a:latin", latin), ("a:ea", ea), ("a:cs", latin)):
        el = etree.SubElement(rPr, qn(tag))
        el.set("typeface", fam)
        pan, pitch, cs = _font_meta(fam)
        if pan:
            el.set("panose", pan)
        el.set("pitchFamily", pitch)
        el.set("charset", cs)


def _fill_tf(tf, lines, size, color, bold=False, italic=False, align="c", anchor="m",
             spacing=1.0, insets=(0, 0, 0, 0), wrap=True, latin=None, ea=None):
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
            lat = st.get("font", latin or FONT)
            f.size = Pt(round(size * st.get("scale", 1.0) * 100) / 100)
            f.bold = st.get("b", bold)
            f.italic = st.get("i", italic)
            f.color.rgb = rgb(st.get("color", color))
            rPr = r._r.get_or_add_rPr()
            rPr.set("lang", "zh-CN" if any(_is_ea(ch) for ch in t) else "en-US")
            if st.get("sub"):
                rPr.set("baseline", "-25000")
            if st.get("sup"):
                rPr.set("baseline", "30000")
            if st.get("spc"):
                rPr.set("spc", str(int(round(st["spc"] * 100))))
            _typefaces(rPr, lat, st.get("ea", ea) or _ea_for(lat))


def _label(lines):
    return " / ".join("".join(t for t, _ in _runs(l)) for l in lines)[:40]


def text(shapes, x0, y0, x1, y1, lines, size, color="#1B1B1F", bold=False, italic=False,
         align="c", anchor="m", spacing=1.0, rot=0, name=None, role=None):
    """Text box in source-pixel coordinates.  `lines`: str or list of lines; a line is a
    str or a list of R(...) runs.  rot=270 gives bottom-to-top text (box = the thin strip).
    role (title / panel / head / body / note) only matters in the academic style, where it sets
    font, size, weight and colour (default: head if bold else body; a title goes to the caption)."""
    if isinstance(lines, str):
        lines = [lines]
    latin = ea = None
    if academic():
        role = role or ("head" if bold else "body")
        if role == "title":
            CAPTION.append(" ".join("".join(t for t, _ in _runs(l)) for l in lines))
            return None
        latin, ea, size, bold, rc = _role(role)
        color = _text_color(color, rc)
    if rot in (90, 270):
        cx, cy, L, T = (x0 + x1) / 2, (y0 + y1) / 2, y1 - y0, x1 - x0
        x0, x1, y0, y1 = cx - L / 2, cx + L / 2, cy - T / 2, cy + T / 2
    fitted = fit_size(lines, size, x1 - x0, y1 - y0, bold, italic, spacing, latin, ea)
    FIT_LOG.append((name or _label(lines), size, fitted))
    tb = shapes.add_textbox(E(x0), E(y0 + OY), E(x1 - x0), E(y1 - y0))
    if rot:
        tb.rotation = rot
    if name:
        tb.name = name
    _fill_tf(tb.text_frame, lines, fitted, color, bold, italic, align, anchor, spacing, latin=latin, ea=ea)
    if academic() and role == "panel":
        PANEL_TITLES.append(tb)
    return tb


# ------------------------------------------------------------------ shapes
def _plain(shape):
    st = shape._element.find(qn("p:style"))
    if st is not None:
        shape._element.remove(st)
    return shape


def _mean_hex(cols):
    c = np.mean([_hex2rgb(h) for h in cols], 0)
    return "#%02X%02X%02X" % tuple(int(round(v)) for v in c)


def box(shapes, x0, y0, x1, y1, fill=None, line=None, lw=2, dash=False, r=0, kind=None, adj=None,
        name=None, lines=None, size=16, tcolor="#1B1B1F", bold=False, insets=(0, 0, 0, 0),
        anchor="m", spacing=1.0, wrap=True, grad=None, role=None):
    """Autoshape (rectangle / rounded rectangle by default) with optional own text.
    r = corner radius in px; lw = line width in px; kind = any MSO_SHAPE.
    Academic style: gradient -> flat fill, smaller radius, border width by role, text by `role`."""
    kind = kind or (MSO_SHAPE.ROUNDED_RECTANGLE if r else MSO_SHAPE.RECTANGLE)
    latin = ea = None
    if academic():
        if grad:
            fill, grad = _mean_hex(grad), None
        rounded = kind in (MSO_SHAPE.ROUNDED_RECTANGLE, MSO_SHAPE.ROUND_2_SAME_RECTANGLE)
        if adj is not None and rounded:
            m = min(x1 - x0, y1 - y0)
            adj = tuple(_radius(a * m) / m for a in adj)
        r = _radius(r)
        big = (x1 - x0) * (y1 - y0) >= PANEL_AREA * SLIDE_PX[0] * SLIDE_PX[1]
        lw = _lw("panel" if big else "border", lw)
        if lines:
            role = role or ("head" if bold else "body")
            latin, ea, size, bold, rc = _role(role)
            tcolor = _text_color(tcolor, rc)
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
        fitted = fit_size(lines, size, w, h, bold, False, spacing, latin, ea)
        FIT_LOG.append((name or _label(lines), size, fitted))
        _fill_tf(sh.text_frame, lines, fitted, tcolor, bold, anchor=anchor, spacing=spacing,
                 insets=insets, wrap=wrap, latin=latin, ea=ea)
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
    """Line-end triangle; size = "sm" / "med" / "lg" or (width, length), relative to the line width."""
    w, ln = (size, size) if isinstance(size, str) else size
    t = etree.SubElement(sh.line._get_or_add_ln(), qn("a:tailEnd"))
    t.set("type", "triangle"), t.set("w", w), t.set("len", ln)


_DASH = {True: MSO_LINE_DASH_STYLE.DASH, "dash": MSO_LINE_DASH_STYLE.DASH, "dot": MSO_LINE_DASH_STYLE.ROUND_DOT,
         "sqdot": MSO_LINE_DASH_STYLE.SQUARE_DOT, "long": MSO_LINE_DASH_STYLE.LONG_DASH,
         "dashdot": MSO_LINE_DASH_STYLE.DASH_DOT}


def poly(shapes, pts, color, lw=2.0, head=False, dash=False, name=None, head_size="med", head_px=None,
         role="connector"):
    """Open polyline (axes, tier lines, connectors, chart curves).  head=True adds a line-end
    arrowhead (head_size sm/med/lg, relative to lw); head_px=(length, width) instead draws an
    exact filled triangle of that size in px.  dash: True/"dash", "dot", "sqdot", "long", "dashdot".
    Academic style: width from `role` (connector / axis / data / rule / midrule) and the same native
    arrowhead on every arrow."""
    pts = [tuple(map(float, p)) for p in pts]
    if academic():
        lw = _lw(role, lw)
        if head_px:
            head, head_px = True, None
        head_size = ACAD["arrow"]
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
    if academic():
        if grad:
            fill, grad = _mean_hex(grad), None
        lw = _lw("border", lw)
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


def doc_card(shapes, x0, y0, x1, y1, fill, line, lw=3, r=12, rise=0.15, name=None, back=None):
    """Document card: rounded top corners, straight sides, wavy bottom that is lowest near
    the left and rises toward the right (rise = right-end lift as a fraction of height).
    back=(dx, dy, h_shrink) first draws a second sheet behind it, offset by dx/dy px and h_shrink px
    shorter.  Academic style: a plain rounded rectangle, no wave, no stacked sheet."""
    if academic():
        return box(shapes, x0, y0, x1, y1, fill, line, lw, r=r, name=name)
    if back:
        dx, dy, dh = back
        doc_card(shapes, x0 + dx, y0 + dy, x1 + dx, y1 + dy - dh, fill, line, lw, r, rise,
                 name=f"{name} back page" if name else None)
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


def crop_keyed(src, bbox, bg_hex, out, lo=14, hi=46, robust=False):
    """Crop and make pixels close to the background transparent (soft edge lo..hi).
    bg_hex=None estimates the background per row from the crop's left/right edge pixels,
    which also removes vertical gradients behind an icon — keep a few px of margin.
    robust=True: where the left and right edges of a row disagree (a neighbouring mark reaches into
    the crop), the side closer to the crop's overall border colour is used for that row."""
    a = np.asarray(Image.open(src).convert("RGB")).astype(float)
    x0, y0, x1, y1 = bbox
    sub = a[y0:y1, x0:x1]
    if bg_hex is None:
        if robust:
            left, right = np.median(sub[:, :3], axis=1), np.median(sub[:, -3:], axis=1)
            ref = np.median(np.concatenate([sub[0], sub[-1], sub[:, 0], sub[:, -1]]), axis=0)
            pick_l = np.linalg.norm(left - ref, axis=1) <= np.linalg.norm(right - ref, axis=1)
            agree = np.linalg.norm(left - right, axis=1) < 20
            bg = np.where(agree[:, None], (left + right) / 2, np.where(pick_l[:, None], left, right))[:, None, :]
        else:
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


def _calib(family, bold, italic, ea=None, cjk=False):
    """Baseline offset below the text-box top and left ink offset, in em, as the active renderer
    (see render()) draws `family` with `ea` as its East Asian font - measured once per renderer and
    cached.  cjk=True calibrates a line that contains CJK characters (its line box is taller)."""
    import json
    ea = ea or _ea_for(family)
    tag = f"{family}|{int(bold)}|{int(italic)}|{{}}|ea={ea}" + ("|cjk" if cjk else "")
    data = json.loads(_CALIB_FILE.read_text()) if _CALIB_FILE.exists() else {}
    want = _WORKING_RENDERER or _render_order(RENDER_BACKEND)[0]
    if tag.format(want) in data:                       # cached result for the preferred renderer
        return data[tag.format(want)]
    sample = "HH汉字" if cjk else "HHHH"
    px, ppx, em = 6096, 0.48, 120.0                       # 2000-px calibration slide
    prs = Presentation(); prs.slide_width, prs.slide_height = Emu(2000 * px), Emu(1125 * px)
    tb = prs.slides.add_slide(prs.slide_layouts[6]).shapes.add_textbox(Emu(200 * px), Emu(200 * px),
                                                                        Emu(900 * px), Emu(200 * px))
    tf = tb.text_frame
    tf.word_wrap, tf.auto_size = False, MSO_AUTO_SIZE.NONE
    tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0
    tf.vertical_anchor = MSO_ANCHOR.TOP
    r = tf.paragraphs[0].add_run(); r.text = sample
    r.font.size, r.font.bold, r.font.italic = Pt(em * ppx), bold, italic
    _typefaces(r._r.get_or_add_rPr(), family, ea)
    with tempfile.TemporaryDirectory() as tmp:
        prs.save(Path(tmp) / "c.pptx")
        render(Path(tmp) / "c.pptx", Path(tmp) / "c.png", dpi=150)
        (l, t, _, _), = ink_lines(Path(tmp) / "c.png", (150, 150, 1200, 450), gap=10 ** 6)
    L, T, _, _ = _text_bbox(sample, family, ea, bold, italic, 1000)
    base = t - T * em / 1000
    data = json.loads(_CALIB_FILE.read_text()) if _CALIB_FILE.exists() else {}
    data[tag.format(LAST_RENDERER)] = [(base - 200) / em, (l - L * em / 1000 - 200) / em]
    _CALIB_FILE.parent.mkdir(parents=True, exist_ok=True)
    _CALIB_FILE.write_text(json.dumps(data, indent=1))
    return data[tag.format(LAST_RENDERER)]


def _place_line(shapes, txt, ink_left, base, em, latin, ea, bold, italic, color, spc_px=0.0, name=None):
    """One unwrapped text box whose ink starts at ink_left (px) and whose baseline is at `base` (px)."""
    gL = _text_bbox(txt, latin, ea, bold, italic, 1000)[0]
    kappa, dx = _calib(latin, bold, italic, ea, cjk=any(_is_ea(ch) for ch in txt))
    w = _text_len(txt, latin, ea, bold, italic, 1000) * em / 1000 + max(0, spc_px) * len(txt) + 0.8 * em
    tb = shapes.add_textbox(E(ink_left - gL * em / 1000 - dx * em), E(base - kappa * em + OY), E(w), E(1.35 * em))
    tb.name = name or txt[:24]
    _fill_tf(tb.text_frame, [[R(txt, font=latin, ea=ea, spc=spc_px * PT_PER_PX)]], em * PT_PER_PX, color,
             bold, italic, align="l", anchor="t", wrap=False)
    return tb


LAST_INK: list = []      # ink boxes (l, t, r, b) of the lines placed by the last trace_text call


def trace_text(shapes, src, region, lines, bold=False, italic=False, color="#1B1B1F", family=None,
               delta=60, gap=3, match_width=True, boxes=None, name=None, size_lock=None, role=None, align=None):
    """Re-typeset text so it lands on the source image's ink: one text box per measured line,
    size from the ink height, character spacing stretched/squeezed to the ink width, left edge
    and baseline aligned.  `lines` must list the exact text of each line top to bottom.
    `boxes` overrides measurement; `size_lock` forces one pt size for every line.
    Academic style: the role (title / panel / head / body / note; default head if bold else body)
    sets font, size, weight and colour, letter spacing stays normal, and each line keeps the draft's
    baseline and alignment (align l / c / r; default: detected from the block) - a title goes to
    the caption instead.  The placed ink boxes are left in LAST_INK (for chaining a formula)."""
    if isinstance(lines, str):
        lines = [lines]
    boxes = boxes or ink_lines(src, region, delta, gap)
    if len(boxes) > len(lines):                   # drop slivers of borders / waves caught in the region
        hmed = float(np.median([bb[3] - bb[1] for bb in boxes]))
        boxes = [bb for bb in boxes if bb[3] - bb[1] >= 0.4 * hmed]
    if len(boxes) != len(lines):
        raise ValueError(f"{name or lines}: measured {len(boxes)} ink line(s) {boxes} for {len(lines)} text line(s);"
                         " tighten the region or adjust delta/gap")
    LAST_INK.clear()
    if academic():
        return _trace_academic(shapes, region, lines, boxes, bold, italic, color, name, role, align)
    fams = family if isinstance(family, (list, tuple)) else [family or FONT]
    if len(fams) > 1:                              # pick the family whose natural width needs least spacing
        def misfit(fam):
            out = []
            for txt, bb in zip(lines, boxes):
                L, Tt, Rr, B = _text_bbox(txt, fam, _ea_for(fam), bold, italic, 1000)
                emf = (bb[3] - bb[1]) / (B - Tt) * 1000
                out.append(abs((bb[2] - bb[0]) / ((Rr - L) * emf / 1000) - 1))
            return max(out) if out else 0
        fams = [min(fams, key=misfit)]
    family = fams[0]
    ea = _ea_for(family)
    gb = [_text_bbox(t, family, ea, bold, italic, 1000) for t in lines]
    ems = [(b - t) / (gB - gT) * 1000 for (l, t, r, b), (gL, gT, gR, gB) in zip(boxes, gb)]
    em = (size_lock / PT_PER_PX) if size_lock else float(np.median(ems))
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
        made.append(_place_line(shapes, txt, l, t - gT * em / 1000, em, family, ea, bold, italic, color, spc_px,
                                name or txt[:24]))
        LAST_INK.append((l, t, r, b))
    FIT_LOG.append((name or lines[0][:40], em_block * PT_PER_PX, em_block * PT_PER_PX))
    return made


def _trace_academic(shapes, region, lines, boxes, bold, italic, color, name, role, align):
    role = role or ("head" if bold else "body")
    if role == "title":
        CAPTION.append(" ".join(lines))
        return []
    latin, ea, size, bold, rc = _role(role)
    color = _text_color(color, rc)
    em = size / PT_PER_PX
    lefts, rights = [b[0] for b in boxes], [b[2] for b in boxes]
    if align is None:                              # left-aligned block: lefts agree, centres do not
        centres = [(l + r) / 2 for l, r in zip(lefts, rights)]
        spread_l, spread_c = max(lefts) - min(lefts), max(centres) - min(centres)
        align = "l" if len(lines) > 1 and spread_l < 0.25 * em and spread_c > spread_l + 0.25 * em else "c"
    gbs = [_text_bbox(t, latin, ea, bold, italic, 1000) for t in lines]
    widest = max((gR - gL) for gL, _, gR, _ in gbs) * em / 1000
    room = region[2] - region[0]
    if widest > room * 0.98:                       # role size does not fit the draft's text area
        em *= room * 0.98 / widest
    FIT_LOG.append((name or lines[0][:40], size, em * PT_PER_PX))
    cx, left, right = (min(lefts) + max(rights)) / 2, min(lefts), max(rights)
    made = []
    for txt, (l, t, r, b), (gL, gT, gR, gB) in zip(lines, boxes, gbs):
        base = t + (-gT) / (gB - gT) * (b - t)    # the draft's baseline, from the new font's proportions
        w = (gR - gL) * em / 1000
        x = cx - w / 2 if align == "c" else left if align == "l" else right - w
        made.append(_place_line(shapes, txt, x, base, em, latin, ea, bold, italic, color, 0.0, name or txt[:24]))
        LAST_INK.append((x, base + gT * em / 1000, x + w, base + gB * em / 1000))
    if role == "panel":
        PANEL_TITLES.extend(made)
    return made


def trace_math(shapes, src, region, tex, color="#1B1B1F", delta=60, fit="height", name=None, box=None,
               max_widen=1.03, role="body"):
    """Place a typeset formula over the source image's ink in `region`: scaled so its ink height
    (fit="height") or width (fit="width") matches, centred on the ink centre.  Academic style: set at
    the text size of `role` (like math_pic), centred on the draft's formula, shrunk only to fit."""
    l, t, r, b = box or (lambda bx: (min(x[0] for x in bx), min(x[1] for x in bx),
                                     max(x[2] for x in bx), max(x[3] for x in bx)))(ink_lines(src, region, delta, 10 ** 6))
    png, wpt, hpt = render_tex(tex, color)
    alpha = np.asarray(Image.open(png).convert("RGBA"))[:, :, 3]
    ys, xs = np.where(alpha > 40)
    cl, ct, cr, cb = xs.min(), ys.min(), xs.max() + 1, ys.max() + 1
    H, W = alpha.shape
    if academic():
        s = _role(role)[2] / 10 * (wpt / W) / PT_PER_PX           # px per PNG pixel at the role size
        room = max(r - l, region[2] - region[0]) * max_widen
        if (cr - cl) * s > room:
            FIT_LOG.append((name or tex[:40], 1, room / ((cr - cl) * s)))
            s = room / (cr - cl)
    else:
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


# ------------------------------------------------------------------ icons & tables
ICON_DIR = Path(os.environ.get("FIGKIT_CACHE", Path.home() / ".cache" / "figkit")) / "icons"


def flat_icon(png, out, k=2):
    """Flatten a cut-out icon: its opaque pixels are clustered into k flat colours (gloss, gradients
    and highlights disappear), each snapped to the nearest palette hue at its own lightness;
    near-grey clusters stay grey.  Alpha (soft edges) is kept."""
    im = np.asarray(Image.open(png).convert("RGBA")).astype(float)
    rgb_, a = im[..., :3], im[..., 3]
    solid = a > 128
    if solid.sum() < 20:
        Image.fromarray(im.astype(np.uint8)).save(out)
        return out
    lab = _rgb2lab(rgb_[solid])
    cent = np.array([np.percentile(lab, q, axis=0) for q in np.linspace(20, 80, k)])
    for _ in range(15):
        idx = ((lab[:, None] - cent[None]) ** 2).sum(2).argmin(1)
        cent = np.array([lab[idx == j].mean(0) if (idx == j).any() else cent[j] for j in range(k)])
    fams = PALETTES[ACAD.get("palette", "okabe-ito")]
    fh = {n: _lch(c) for n, c in fams.items()}
    new = []
    for L, A, B in cent:
        C, h = float(np.hypot(A, B)), float(np.degrees(np.arctan2(B, A)) % 360)
        if C < 12:
            new.append(_hex2rgb(_lch_hex(L, 0, 0)))
        else:
            n = min(fh, key=lambda f: _hdist(h, fh[f][2]))
            new.append(_hex2rgb(_lch_hex(L, min(C, fh[n][1]) * 0.85, fh[n][2])))
    seen = a > 0
    idx = ((_rgb2lab(rgb_[seen])[:, None] - cent[None]) ** 2).sum(2).argmin(1)
    rgb_[seen] = np.array(new)[idx]
    Image.fromarray(np.dstack([rgb_, a]).astype(np.uint8)).save(out)
    return out


def trace_icon(shapes, src, region, name, delta=45, color=True, pad=3, out_dir=None, flat=False, k=2):
    """Cut a small icon (coin, robot, check mark ...) out of the source in colour and put it back in
    place, exactly as drawn: its box is found with ink_lines(color=...), the background keyed out per
    row (crop_keyed).  The icon itself is never restyled - also not in the academic style; only when
    the background behind it changes (academic panels) the keying ignores rows whose edge pixels are
    ink, so no strip of the old background is left.  flat=True opts in to flat_icon(k)."""
    l, t, r, b = ink_lines(src, region, delta=delta, gap=10 ** 6, color=color)[0]
    bb = (l - pad, t - pad, r + pad, b + pad)
    d = Path(out_dir or ICON_DIR)
    d.mkdir(parents=True, exist_ok=True)
    stem = "".join(c if c.isalnum() else "_" for c in name)
    png = crop_keyed(src, bb, None, d / f"{stem}.png", robust=academic())
    if flat:
        png = flat_icon(png, d / f"{stem}_flat.png", k)
    return picture(shapes, png, *bb, name=name)


def table(shapes, cols, ys, cells, cell=None, fills=None, bold=None, line="#1E1E1E", lw=2.2, name="table"):
    """Table from column spans cols=[(x0, x1), ...] and row boundaries ys (len(cells) + 1 values).
    cells[r][c] is the cell text; cell(shapes, (x0, y0, x1, y1), text, bold) places it (default:
    text() centred at 16 pt); fills[r] = row fill or None; bold[r] = bold row.
    "trace" style: a bordered box per cell, as AI drafts draw tables.  Academic: booktabs - a rule
    above and below the table and under the header row, no vertical lines, row fills kept as tints."""
    fills = fills or [None] * len(cells)
    bold = bold or [False] * len(cells)
    place = cell or (lambda g, bb, s, b: text(g, *bb, s, 16, bold=b))
    X0, X1 = cols[0][0], cols[-1][1]
    for r_, row in enumerate(cells):
        y0, y1 = ys[r_], ys[r_ + 1]
        if academic():
            if fills[r_] and r_ > 0:
                box(shapes, X0, y0, X1, y1, fills[r_], name=f"{name} row {r_} fill")
        else:
            for c0, c1 in cols:
                box(shapes, c0, y0, c1, y1, fills[r_], line, lw, name=f"{name} cell")
        for (c0, c1), s in zip(cols, row):
            place(shapes, (c0 + 4, y0 + 5, c1 - 4, y1 - 5), s, bold[r_])
    if academic():
        for y, kind in ((ys[0], "rule"), (ys[1], "midrule"), (ys[-1], "rule")):
            poly(shapes, [(X0, y), (X1, y)], "#1A1A1A", 2, role=kind, name=f"{name} {kind}")


# ------------------------------------------------------------------ font embedding
_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_FONT_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/font"
EMBED_SUBSET_MB = 2.0     # fonts larger than this (CJK) are embedded as a subset of the characters used


def _eot(raw):
    """Wrap TrueType font data (bytes) as uncompressed Embedded OpenType (EOT v2.1), the format
    PowerPoint stores in ppt/fonts/*.fntdata."""
    import io
    import struct
    from fontTools.ttLib import TTFont
    t = TTFont(io.BytesIO(raw), lazy=True)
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


def _font_bytes(path, index, chars):
    """(TrueType bytes to embed, note) for one face: extracted from a .ttc, subset to `chars` when the
    font is large (CJK) and its licence allows subsetting; (None, reason) when it cannot be embedded."""
    import io
    from fontTools import subset
    from fontTools.ttLib import TTFont
    t = TTFont(path, fontNumber=index)
    fs = t["OS/2"].fsType
    if fs & 0x0002:
        return None, "licence forbids embedding"
    if fs & 0x0200:
        return None, "licence allows bitmap embedding only"
    if "glyf" not in t:
        return None, "PostScript (CFF) outlines - PowerPoint embeds TrueType fonts only; install it instead"
    big = Path(path).stat().st_size > EMBED_SUBSET_MB * 1e6 or path.lower().endswith((".ttc", ".otc"))
    note = ""
    if big and not fs & 0x0100:
        o = subset.Options()
        o.name_IDs, o.name_languages, o.layout_features = ["*"], ["*"], ["*"]
        o.notdef_outline, o.glyph_names = True, False
        s = subset.Subsetter(o)
        s.populate(unicodes={ord(c) for c in chars} | set(range(0x20, 0x7F)))
        s.subset(t)
        note = f" (subset: {len(set(chars))} characters)"
    buf = io.BytesIO()
    t.save(buf)
    return buf.getvalue(), note


def embed_fonts(pptx, font_files=None):
    """Embed every font family the slide uses - Latin (a:latin) and CJK (a:ea) - in the styles used,
    plus regular, so PowerPoint (and LibreOffice) show them without the fonts installed.  WPS ignores
    embedded fonts.  font_files optionally maps (family, bold, italic) -> font path.  Large fonts (CJK)
    are subset to the characters used; fonts whose licence forbids embedding and PostScript-flavoured
    OpenType fonts (which PowerPoint cannot embed) are skipped and reported."""
    import zipfile
    pptx = Path(pptx)
    with zipfile.ZipFile(pptx) as z:
        items = {i.filename: z.read(i.filename) for i in z.infolist()}
    used, chars = {}, {}
    for nm, data in items.items():
        if not (nm.startswith("ppt/slides/slide") and nm.endswith(".xml")):
            continue
        root = etree.fromstring(data)
        for rpr in root.iter(qn("a:rPr"), qn("a:defRPr"), qn("a:endParaRPr")):
            t = rpr.getnext()
            txt = (t.text or "") if t is not None and t.tag == qn("a:t") else ""
            for tag in ("a:latin", "a:ea"):
                el = rpr.find(qn(tag))
                if el is None or not el.get("typeface"):
                    continue
                fam = el.get("typeface")
                part = "".join(c for c in txt if _is_ea(c) == (tag == "a:ea"))
                if tag == "a:ea" and not part:
                    continue                                   # CJK font declared but no CJK text
                used.setdefault(fam, {(False, False)}).add((rpr.get("b") == "1", rpr.get("i") == "1"))
                chars[fam] = chars.get(fam, "") + part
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
    n, done, faces = 0, [], set()
    for fam, styles in sorted(used.items()):
        entry = None
        for tag, (b, i) in (("regular", (False, False)), ("bold", (True, False)),
                            ("italic", (False, True)), ("boldItalic", (True, True))):
            if (b, i) not in styles:
                continue
            path = (font_files or {}).get((fam, b, i))
            face = (path, 0) if path else find_face(fam, b, i)
            if face is None or face in faces:            # style not installed (synthesised) / same file again
                continue
            faces.add(face)
            raw, note = _font_bytes(face[0], face[1], chars.get(fam, ""))
            if raw is None:
                TRACE_LOG.append(f"font {fam!r} ({tag}) not embedded: {note}")
                continue
            n += 1
            rid, target = f"rIdFigkitFont{n}", f"fonts/figkit_font{n}.fntdata"
            items[f"ppt/{target}"] = _eot(raw)
            etree.SubElement(rels, f"{{{rns}}}Relationship", Id=rid, Type=_FONT_REL, Target=target)
            if entry is None:
                pan, pitch, cs = _font_meta(fam)
                entry = etree.SubElement(lst, f"{{{_P}}}embeddedFont")
                f = etree.SubElement(entry, f"{{{_P}}}font", typeface=fam, pitchFamily=pitch, charset=cs)
                if pan:
                    f.set("panose", pan)
            etree.SubElement(entry, f"{{{_P}}}{tag}").set(f"{{{_R}}}id", rid)
            done.append(f"{fam} {tag}{note}")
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
def _trim(prs, margin=None):
    """Academic style: drop the empty band a removed figure title leaves above the content
    (the slide becomes as tall as the content plus the side margin)."""
    shapes = list(prs.slides[0].shapes)
    if not shapes:
        return
    top = min(s.top for s in shapes)
    bottom = max(s.top + s.height for s in shapes)
    m = margin if margin is not None else max(0, min(s.left for s in shapes))
    dy = top - m
    if dy <= 0:
        return
    for s in shapes:
        s.top = s.top - dy
    prs.slide_height = Emu(int(bottom - dy + m))


def save(prs, out, shrink_warn=0.85, embed=True):
    """Save, embed the fonts the slide uses (embed=False to skip), and report every
    text/formula that had to shrink below `shrink_warn` x its size.  Academic style: also remaps
    colours onto the palette, checks colour-blind contrast, trims the title band and writes the
    figure title(s) to <out>.caption.txt."""
    out = Path(out)
    out.parent.mkdir(parents=True, exist_ok=True)
    if academic():
        _academic_colors(prs)
        if ACAD.get("trim") and CAPTION:
            _trim(prs)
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
    for f in FONT_NOTES:
        print(f"  font: {f}")
    if academic():
        print(f"  style: academic (scheme {ACAD['scheme']}, palette {ACAD['palette']}, printed width "
              f"{ACAD['print_width_in']} in -> body text {ROLE_PT['body']} pt)")
        for s in STYLE_LOG:
            print(f"  {s}")
        if CAPTION:
            cap = out.with_suffix(".caption.txt")
            cap.write_text("\n".join(CAPTION) + "\n")
            print(f"  caption: {' / '.join(CAPTION)!r} moved out of the figure -> {cap.name}")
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
    who = _RENDERER_NAMES.get(LAST_RENDERER, "office suite")
    return stack_images([(src_png, "source"), (render_png, f"rebuilt editable PPTX (rendered by {who})")],
                        out_png, width)


def stack_images(items, out_png, width=1600):
    """Stack images [(png, label), ...] top to bottom at one width, each with its label above it
    (e.g. 1:1 rebuild vs academic style)."""
    try:                                                   # a CJK sans also covers Latin labels
        f = _pil(resolve_font("sans-cjk"), True, False, 26)
    except Exception:
        f = None
    ims = []
    for p, _ in items:
        im = Image.open(p).convert("RGB")
        ims.append(im.resize((width, round(im.height * width / im.width)), Image.LANCZOS))
    c = Image.new("RGB", (width, sum(im.height + 44 for im in ims)), "white")
    y = 0
    d = ImageDraw.Draw(c)
    for im, (_, label) in zip(ims, items):
        d.text((10, y + 6), label, fill=(190, 30, 30), font=f)
        c.paste(im, (0, y + 44))
        y += im.height + 44
    c.save(out_png)
    return out_png


if STYLE == "academic":            # FIGKIT_STYLE=academic python3 build.py -> paper style without editing the script
    set_style("academic", scheme=os.environ.get("FIGKIT_SCHEME", "mixed"),
              palette=os.environ.get("FIGKIT_PALETTE", "okabe-ito"))


def _fonts_cli(argv):
    """`figkit.py fonts`: which family each font class resolves to.  `--install-list` prints the bundled
    font files an installer should install: every Latin font, and a CJK subset only when no font of its
    class (serif-cjk / sans-cjk) is installed on the system already."""
    def on_system(fam):
        face = find_face(fam)
        return bool(face) and Path(face[0]).resolve().parent != BUNDLED_FONTS.resolve()
    if "--install-list" in argv:
        for f in sorted(BUNDLED_FONTS.glob("*.[ot]tf")):
            fam = ImageFont.truetype(str(f), 10).getname()[0]
            cls = next((c for c in ("serif-cjk", "sans-cjk") if fam in FONT_CHAINS[c]), None)
            if cls and any(on_system(x) for x in FONT_CHAINS[cls]):
                continue
            print(f)
        return 0
    for cls in FONT_CHAINS:
        try:
            fam = resolve_font(cls)
            where = "installed" if on_system(fam) else "bundled copy only (run the installer so WPS sees it)"
            print(f"{cls:10s} {fam}  [{where}]")
        except RuntimeError as e:
            print(f"{cls:10s} -- {e}")
    return 0


if __name__ == "__main__":
    if sys.argv[1:2] == ["fonts"]:
        sys.exit(_fonts_cli(sys.argv[2:]))
    sys.exit(print(__doc__))
