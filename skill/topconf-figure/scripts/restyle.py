#!/usr/bin/env python3
# SPDX-License-Identifier: MIT
# Copyright (c) 2026 0sunsongyang0 and paperfig-studio contributors
"""restyle — turn an existing .pptx into paper (academic) style; layout, content and pictures stay.

  restyle.py IN.pptx [OUT.pptx] [--scheme mixed|serif|sans] [--palette okabe-ito|tol-light|tol-muted|tol-bright]
             [--colors shapes|palette|keep] [--sizes cluster|keep|print] [--levels 4] [--print-width 6.75]
             [--caption] [--keep-background]
             [--slides 1,3] [--render]

Works on any deck - figures drawn in PowerPoint/WPS, AI-made slides, figkit 1:1 rebuilds:
  colour   theme colours (schemeClr with lumMod/lumOff/tint/shade), gradients and theme fill styles are
           resolved to plain RGB, then remapped onto a colour-blind-safe palette exactly like
           figkit.set_style("academic") (near-white panels, light boxes, same-hue borders, colour-blind
           check); the slide background becomes white.  --colors shapes (default) leaves custom drawings
           (freeforms: illustrations, isometric art) as drawn; palette remaps everything; keep nothing
  effects  shadows, glow, reflection, soft edges, bevels and 3-D (also those coming from the theme)
           are removed
  lines    one printed width per role (connector 0.9 pt, border / panel 0.6 pt; hairlines stay), uniform arrowheads,
           corner radii x0.6 capped at 2.5 pt
  text     roles from the deck's own size levels (title / panel / head / body / note): fonts per scheme
           with Latin (a:latin) + CJK (a:ea) on every run, sizes grouped into at most 4 levels (--levels),
           letter spacing removed, boxes that would overflow shrink to fit (reported)
  tables   booktabs: rules above and below and under the header row, no grid, neutral fills dropped
  kept     pictures and icons exactly as they are, formulas (pictures), charts, SmartArt, positions
  --caption  single-figure decks: the slide title leaves the figure (-> OUT.caption.txt) and the empty
           band at the top is trimmed
Output: OUT (default IN_academic.pptx) with the fonts embedded, a report, and with --render
OUT.png plus OUT_before_after.png (first slide, rendered by WPS / PowerPoint / LibreOffice).
"""
from __future__ import annotations

import argparse
import colorsys
import copy
import sys
from collections import Counter
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import figkit as fk  # noqa: E402
from lxml import etree  # noqa: E402
from pptx import Presentation  # noqa: E402
from pptx.oxml.ns import qn  # noqa: E402
from pptx.opc.constants import RELATIONSHIP_TYPE as RT  # noqa: E402

A = "http://schemas.openxmlformats.org/drawingml/2006/main"
COLOR_TAGS = {qn(f"a:{t}") for t in ("srgbClr", "schemeClr", "sysClr", "prstClr", "scrgbClr", "hslClr")}
FILL_TAGS = {qn(f"a:{t}") for t in ("noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill")}
GEOM_TAGS = {qn("a:custGeom"), qn("a:prstGeom")}
CONNECTOR_GEOMS = {"line", "straightConnector1", "bentConnector2", "bentConnector3", "bentConnector4",
                   "bentConnector5", "curvedConnector2", "curvedConnector3", "curvedConnector4", "curvedConnector5"}
ROUNDED = {"roundRect": 1, "round2SameRect": 2, "round1Rect": 1, "round2DiagRect": 2, "snipRoundRect": 2}
PRESET = {"black": "000000", "white": "FFFFFF", "red": "FF0000", "green": "008000", "blue": "0000FF",
          "yellow": "FFFF00", "gray": "808080", "grey": "808080"}
REPORT: list[str] = []


# ------------------------------------------------------------------ theme colours -> RGB
class Theme:
    def __init__(self, prs):
        master = prs.slide_masters[0]
        self.xml = etree.fromstring(master.part.part_related_by(RT.THEME).blob)
        self.part = master.part.part_related_by(RT.THEME)
        self.scheme = {}
        for el in self.xml.find(f".//{qn('a:clrScheme')}"):
            c = el[0]
            self.scheme[etree.QName(el).localname] = (c.get("lastClr") or c.get("val") or "000000").upper()
        cmap = master._element.find(qn("p:clrMap"))
        self.map = dict(cmap.attrib) if cmap is not None else {}
        self.fills = list(self.xml.find(f".//{qn('a:fillStyleLst')}"))
        self.lines = list(self.xml.find(f".//{qn('a:lnStyleLst')}"))

    def scheme_rgb(self, name, ph=None):
        if name == "phClr" and ph is not None:
            return ph
        name = self.map.get(name, name)
        return self.scheme.get(name, "000000")

    def resolve(self, c, ph=None):
        """RGB hex of a DrawingML colour element (with lumMod/lumOff/tint/shade/satMod applied)."""
        tag = etree.QName(c).localname
        if tag == "srgbClr":
            hx = c.get("val")
        elif tag == "schemeClr":
            hx = self.scheme_rgb(c.get("val"), ph)
        elif tag == "sysClr":
            hx = c.get("lastClr") or ("FFFFFF" if c.get("val") == "window" else "000000")
        elif tag == "prstClr":
            hx = PRESET.get(c.get("val"), "808080")
        elif tag == "scrgbClr":
            hx = "%02X%02X%02X" % tuple(int(round(min(max(int(c.get(k)) / 100000, 0), 1) ** (1 / 2.2) * 255))
                                        for k in ("r", "g", "b"))
        elif tag == "hslClr":
            r, g, b = colorsys.hls_to_rgb(int(c.get("hue")) / 21600000, int(c.get("lum")) / 100000,
                                          int(c.get("sat")) / 100000)
            hx = "%02X%02X%02X" % (round(r * 255), round(g * 255), round(b * 255))
        else:
            hx = "808080"
        r, g, b = (int(hx[i:i + 2], 16) / 255 for i in (0, 2, 4))
        for m in c:
            k, v = etree.QName(m).localname, int(m.get("val", "0")) / 100000
            if k in ("lumMod", "lumOff", "satMod"):
                h, l_, s = colorsys.rgb_to_hls(r, g, b)
                if k == "lumMod":
                    l_ *= v
                elif k == "lumOff":
                    l_ += v
                else:
                    s *= v
                r, g, b = colorsys.hls_to_rgb(h, min(max(l_, 0), 1), min(max(s, 0), 1))
            elif k == "tint":
                r, g, b = (1 - (1 - x) * v for x in (r, g, b))
            elif k == "shade":
                r, g, b = (x * v for x in (r, g, b))
        return "%02X%02X%02X" % tuple(int(round(min(max(x, 0), 1) * 255)) for x in (r, g, b))


def _color_child(el):
    return next((c for c in el if c.tag in COLOR_TAGS), None)


def _solid(hx, alpha=None):
    f = etree.Element(qn("a:solidFill"))
    c = etree.SubElement(f, qn("a:srgbClr"), val=hx)
    if alpha is not None:
        etree.SubElement(c, qn("a:alpha"), val=alpha)
    return f


def _flatten_fill(el, theme, ph=None):
    """solidFill / gradFill -> solidFill with a plain srgbClr (gradient = mean of its stops)."""
    if el.tag == qn("a:solidFill"):
        c = _color_child(el)
        if c is None:
            return el
        alpha = next((m.get("val") for m in c if m.tag == qn("a:alpha")), None)
        new = _solid(theme.resolve(c, ph), alpha)
    elif el.tag == qn("a:gradFill"):
        cols = [theme.resolve(_color_child(gs), ph) for gs in el.iter(qn("a:gs")) if _color_child(gs) is not None]
        if not cols:
            return el
        new = _solid(fk._mean_hex(["#" + c for c in cols]).lstrip("#"))
    else:
        return el
    el.getparent().replace(el, new)
    return new


def _insert_fill(spPr, fill):
    """Put a fill element where the schema wants it: after xfrm / geometry, before a:ln."""
    idx = 0
    for k, ch in enumerate(spPr):
        if ch.tag in GEOM_TAGS or ch.tag == qn("a:xfrm"):
            idx = k + 1
    spPr.insert(idx, fill)


def _ph_color(style, ref):
    el = style.find(qn(f"a:{ref}")) if style is not None else None
    return el, (_color_child(el) if el is not None else None)


# ------------------------------------------------------------------ shapes
def is_drawing(sp):
    """Custom-drawn geometry (freeform): illustrations, isometric art, hand-drawn icons - kept as drawn
    in --colors shapes mode, like pictures."""
    return sp.find(f"{qn('p:spPr')}/{qn('a:custGeom')}") is not None


def _shape_kind(sp, spPr, W, H):
    geom = spPr.find(qn("a:prstGeom"))
    ln = spPr.find(qn("a:ln"))
    arrow = ln is not None and any(e.get("type", "none") != "none" for e in ln if e.tag in (qn("a:headEnd"),
                                                                                         qn("a:tailEnd")))
    open_path = spPr.find(qn("a:custGeom")) is not None and not list(spPr.iter(qn("a:close"))) \
        and spPr.find(qn("a:solidFill")) is None
    if sp.tag == qn("p:cxnSp") or arrow or open_path or (geom is not None and geom.get("prst") in CONNECTOR_GEOMS):
        return "connector"
    ext = spPr.find(f"{qn('a:xfrm')}/{qn('a:ext')}")
    if ext is not None and int(ext.get("cx")) * int(ext.get("cy")) >= fk.PANEL_AREA * W * H:
        return "panel"
    return "border"


def restyle_shapes(prs, slides, theme, k_pt):
    W, H = prs.slide_width, prs.slide_height
    n_fx = n_grad = n_r = 0
    for slide in slides:
        root = slide._element
        bg = root.find(f"{qn('p:cSld')}/{qn('p:bg')}")
        if bg is not None and not ARGS.keep_background:
            bg.getparent().remove(bg)                            # master background: usually white
        for sp in root.iter(qn("p:sp"), qn("p:cxnSp")):          # pictures (icons) are never touched
            spPr = sp.find(qn("p:spPr"))
            style = sp.find(qn("p:style"))
            if spPr is None:
                continue
            for tag in ("a:effectLst", "a:effectDag", "a:scene3d", "a:sp3d"):   # shadows, glow, 3-D
                for el in spPr.findall(qn(tag)):
                    spPr.remove(el)
                    n_fx += 1
            if style is not None:
                er = style.find(qn("a:effectRef"))
                if er is not None and er.get("idx") != "0":
                    er.set("idx", "0")
                    n_fx += 1
            if ARGS.colors != "palette" and is_drawing(sp):
                continue                                         # custom drawings keep fill and lines
            # explicit fill and line from the theme style, so nothing is left to theme gradients
            has_fill = any(ch.tag in FILL_TAGS for ch in spPr)
            fref, fcol = _ph_color(style, "fillRef")
            if not has_fill and fref is not None and fref.get("idx", "0") not in ("0", "1000") and fcol is not None:
                _insert_fill(spPr, _solid(theme.resolve(fcol)))
                if int(fref.get("idx")) >= 2:
                    n_grad += 1
            for el in list(spPr):
                if el.tag in (qn("a:solidFill"), qn("a:gradFill")):
                    if el.tag == qn("a:gradFill"):
                        n_grad += 1
                    _flatten_fill(el, theme)
            ln = spPr.find(qn("a:ln"))
            lref, lcol = _ph_color(style, "lnRef")
            if lref is not None and lref.get("idx", "0") != "0" and lcol is not None:
                if ln is None:
                    ln = etree.SubElement(spPr, qn("a:ln"))
                    fill_pos = [k for k, ch in enumerate(spPr) if ch.tag in FILL_TAGS]
                    if fill_pos:
                        spPr.remove(ln)
                        spPr.insert(fill_pos[-1] + 1, ln)
                if not any(ch.tag in FILL_TAGS for ch in ln):
                    ln.insert(0, _solid(theme.resolve(lcol)))
            if ln is not None:
                for el in list(ln):
                    if el.tag in (qn("a:solidFill"), qn("a:gradFill")):
                        _flatten_fill(el, theme)
                if ln.find(qn("a:noFill")) is None:
                    kind = _shape_kind(sp, spPr, W, H)
                    target = fk.LINE_PT[kind] * k_pt * 12700
                    if int(ln.get("w", "12700")) >= 0.5 * target:     # unify; never thicken hairlines
                        ln.set("w", str(int(round(target))))
                    for end in ln:
                        if end.tag in (qn("a:headEnd"), qn("a:tailEnd")) and end.get("type", "none") != "none":
                            end.set("w", fk.ACAD["arrow"][0])
                            end.set("len", fk.ACAD["arrow"][1])
            geom = spPr.find(qn("a:prstGeom"))
            ext = spPr.find(f"{qn('a:xfrm')}/{qn('a:ext')}")
            if geom is not None and geom.get("prst") in ROUNDED and ext is not None:
                m = min(int(ext.get("cx")), int(ext.get("cy")))
                if m > 0:
                    av = geom.find(qn("a:avLst"))
                    if av is None:
                        av = etree.SubElement(geom, qn("a:avLst"))
                    gds = {g.get("name"): g for g in av.findall(qn("a:gd"))}
                    for k in range(ROUNDED[geom.get("prst")]):
                        nm = "adj" if ROUNDED[geom.get("prst")] == 1 else f"adj{k + 1}"
                        g = gds.get(nm)
                        val = int(g.get("fmla").split()[-1]) if g is not None else 16667
                        r_emu = val / 100000 * m
                        new = min(r_emu * 0.6, fk.RADIUS_PT * k_pt * 12700) / m * 100000
                        if g is None:
                            g = etree.SubElement(av, qn("a:gd"), name=nm)
                        g.set("fmla", f"val {int(round(new))}")
                    n_r += 1
            # text effects (shadows on letters)
            for rpr in sp.iter(qn("a:rPr"), qn("a:defRPr"), qn("a:endParaRPr")):
                for tag in ("a:effectLst", "a:effectDag"):
                    for el in rpr.findall(qn(tag)):
                        rpr.remove(el)
                        n_fx += 1
                for el in list(rpr):
                    if el.tag in (qn("a:solidFill"), qn("a:gradFill")):
                        _flatten_fill(el, theme)
    REPORT.append(f"shapes: {n_fx} shadow/glow/3-D effects removed, {n_grad} gradient fills flattened, "
                  f"{n_r} corner radii reduced")


# ------------------------------------------------------------------ tables
NO_GRID = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"       # "No Style, No Grid"


def _rule(tag, w_emu):
    ln = etree.Element(qn(tag), w=str(int(w_emu)), cap="flat", cmpd="sng", algn="ctr")
    ln.append(_solid("1A1A1A"))
    etree.SubElement(ln, qn("a:prstDash"), val="solid")
    return ln


def _no_line(tag):
    ln = etree.Element(qn(tag), w="0")
    etree.SubElement(ln, qn("a:noFill"))
    return ln


def restyle_tables(slides, theme, k_pt):
    n = 0
    for slide in slides:
        for tbl in slide._element.iter(qn("a:tbl")):
            n += 1
            tblPr = tbl.find(qn("a:tblPr"))
            if tblPr is None:
                tblPr = etree.Element(qn("a:tblPr"))
                tbl.insert(0, tblPr)
            for att in ("bandRow", "bandCol", "firstCol", "lastRow", "lastCol"):
                tblPr.attrib.pop(att, None)
            sid = tblPr.find(qn("a:tableStyleId"))
            if sid is None:
                sid = etree.SubElement(tblPr, qn("a:tableStyleId"))
            sid.text = NO_GRID
            rows = tbl.findall(qn("a:tr"))
            for r, tr in enumerate(rows):
                for tc in tr.findall(qn("a:tc")):
                    tcPr = tc.find(qn("a:tcPr"))
                    if tcPr is None:
                        tcPr = etree.SubElement(tc, qn("a:tcPr"))
                    fill = next((ch for ch in tcPr if ch.tag in FILL_TAGS), None)
                    if fill is not None and fill.tag in (qn("a:solidFill"), qn("a:gradFill")):
                        fill = _flatten_fill(fill, theme)
                    keep = None
                    if fill is not None and fill.tag == qn("a:solidFill") and r > 0:
                        _, C, _ = fk._lch("#" + fill[0].get("val"))
                        keep = fill if C >= 8 else None              # highlighted rows keep a tint
                    for ch in list(tcPr):
                        if ch.tag in FILL_TAGS or ch.tag in (qn("a:lnL"), qn("a:lnR"), qn("a:lnT"), qn("a:lnB"),
                                                             qn("a:lnTlToBr"), qn("a:lnBlToTr")):
                            tcPr.remove(ch)
                    top = _rule("a:lnT", fk.LINE_PT["rule"] * k_pt * 12700) if r == 0 else _no_line("a:lnT")
                    if r == 0:
                        bot = _rule("a:lnB", fk.LINE_PT["midrule"] * k_pt * 12700)
                    elif r == len(rows) - 1:
                        bot = _rule("a:lnB", fk.LINE_PT["rule"] * k_pt * 12700)
                    else:
                        bot = _no_line("a:lnB")
                    for k, el in enumerate((_no_line("a:lnL"), _no_line("a:lnR"), top, bot)):
                        tcPr.insert(k, el)
                    tcPr.insert(4, keep if keep is not None else etree.Element(qn("a:noFill")))
    if n:
        REPORT.append(f"tables: {n} turned into booktabs (top / header / bottom rules, no grid)")


# ------------------------------------------------------------------ text
def _runs(slides):
    """(run rPr, text, shape element, placeholder type) for every text run of the slides."""
    out = []
    for slide in slides:
        for sp in slide._element.iter(qn("p:sp"), qn("p:graphicFrame")):
            ph = sp.find(f".//{qn('p:ph')}")
            ptype = ph.get("type", "body") if ph is not None else None
            for r in sp.iter(qn("a:r"), qn("a:fld")):
                t = r.find(qn("a:t"))
                if t is None or not (t.text or "").strip():
                    continue
                rpr = r.find(qn("a:rPr"))
                if rpr is None:
                    rpr = etree.Element(qn("a:rPr"))
                    r.insert(0, rpr)
                out.append((rpr, t.text, sp, ptype))
    return out


def _levels(weight, k=4):
    """Group font sizes (hundredths of pt, weighted by characters) into at most k levels: sizes within
    8 % merge first, then 1-D k-means on log size.  Returns [(max size, [sizes...])] largest first."""
    import math
    lv = []
    for s_ in sorted(weight, reverse=True):
        if lv and s_ >= lv[-1][0] * 0.92:
            lv[-1][1].append(s_)
        else:
            lv.append([s_, [s_]])
    if len(lv) > k:                       # keep the largest level (the title) apart, k-means the rest
        top = lv[0]
        weight = {x: w for x, w in weight.items() if x not in top[1]}
        k -= 1
        xs = sorted(weight)
        logs = {x: math.log(x) for x in xs}
        cent = [logs[xs[int(round(q * (len(xs) - 1)))]] for q in [i / (k - 1) for i in range(k)]]
        groups = []
        for _ in range(50):
            groups = [[] for _ in range(k)]
            for x in xs:
                groups[min(range(k), key=lambda j: abs(logs[x] - cent[j]))].append(x)
            new = [sum(logs[x] * weight[x] for x in g) / sum(weight[x] for x in g) if g else cent[j]
                   for j, g in enumerate(groups)]
            if new == cent:
                break
            cent = new
        lv = [top] + sorted(([max(g), g] for g in groups if g), key=lambda t: -t[0])
    return [(max(m), m) for _, m in lv]


def restyle_text(prs, slides, theme):
    runs = _runs(slides)
    sized = [(rpr, t) for rpr, t, _, _ in runs if rpr.get("sz")]
    weight = Counter()
    for rpr, t in sized:
        weight[int(rpr.get("sz"))] += len(t)
    levels = _levels(weight, ARGS.levels) if weight else []
    body_i = max(range(len(levels)), key=lambda i: sum(weight[x] for x in levels[i][1])) if levels else 0
    body = levels[body_i][0] if levels else 1800
    level_of, size_of = {}, {}
    for i, (_, members) in enumerate(levels):
        tot, acc, med = sum(weight[x] for x in members), 0, members[0]
        for x in sorted(members):                              # character-weighted median
            acc += weight[x]
            if acc >= tot / 2:
                med = x
                break
        for x in members:
            level_of[x] = i
            size_of[x] = int(round(med / 50) * 50)             # one size per level (0.5 pt steps)

    def role(rpr, ptype):
        if ptype in ("title", "ctrTitle"):
            return "title"
        sz = rpr.get("sz")
        if sz is None:
            return "head" if rpr.get("b") == "1" else "body"
        i = level_of.get(int(sz), body_i)
        if i < body_i:
            top = levels[0][0] >= body * 1.35 and i == 0
            return "title" if top and len(levels) > 2 else "panel"
        if i > body_i:
            return "note"
        return "head" if rpr.get("b") == "1" else "body"

    # runs of one text box whose sizes were within 15 % stay one size (the level of most characters)
    by_shape = {}
    for rpr, t, sp, _ in runs:
        if rpr.get("sz"):
            by_shape.setdefault(id(sp), []).append((rpr, t))
    same = {}
    for group in by_shape.values():
        szs = [int(r.get("sz")) for r, _ in group]
        if len(set(szs)) > 1 and max(szs) <= min(szs) * 1.15:
            votes = Counter()
            for r, t in group:
                votes[int(r.get("sz"))] += len(t)
            pick = votes.most_common(1)[0][0]
            for r, _ in group:
                same[id(r)] = pick
    counts, spc_removed = Counter(), 0
    title_shapes = []
    for rpr, t, sp, ptype in runs:
        rl = role(rpr, ptype)
        counts[rl] += 1
        cls = fk.SCHEMES[fk.ACAD["scheme"]][rl]
        latin, ea = fk.resolve_font(cls), fk.resolve_font(cls + "-cjk")
        sz = rpr.get("sz")
        if sz and ARGS.sizes == "cluster":
            base = same.get(id(rpr), int(sz))
            rpr.set("sz", str(size_of.get(base, base)))
        elif ARGS.sizes == "print":
            rpr.set("sz", str(int(round(fk.ROLE_PT[rl] * fk._print_k() * 100))))
            rpr.set("b", "1" if fk.ROLE_BOLD[rl] else "0")
        if rpr.get("spc"):
            del rpr.attrib["spc"]
            spc_removed += 1
        if not rpr.get("lang"):
            rpr.set("lang", "zh-CN" if any(fk._is_ea(c) for c in t) else "en-US")
        fk._typefaces(rpr, latin, ea)
        el = rpr.find(f"{qn('a:solidFill')}/{qn('a:srgbClr')}")
        if el is not None:
            L, C, _ = fk._lch("#" + el.get("val"))
            if L < 30 and C < 15:
                el.set("val", fk.ROLE_COLOR[rl].lstrip("#"))
        if rl == "title" and sp not in title_shapes:
            title_shapes.append(sp)
        if rl == "panel" and sp.tag == qn("p:sp") and not any(x._element is sp for x in fk.PANEL_TITLES):
            fk.PANEL_TITLES.append(type("Shape", (), {"_element": sp})())
    # theme fonts: text that inherits the theme (placeholders) follows the scheme too
    fs = theme.xml.find(f".//{qn('a:fontScheme')}")
    for tag, rl in (("a:majorFont", "panel"), ("a:minorFont", "body")):
        cls = fk.SCHEMES[fk.ACAD["scheme"]][rl]
        f = fs.find(qn(tag)) if fs is not None else None
        if f is not None:
            f.find(qn("a:latin")).set("typeface", fk.resolve_font(cls))
            f.find(qn("a:ea")).set("typeface", fk.resolve_font(cls + "-cjk"))
    theme.part._blob = etree.tostring(theme.xml, xml_declaration=True, encoding="UTF-8", standalone=True)
    REPORT.append("text: " + ", ".join(f"{k} {v}" for k, v in counts.items()) + " runs; "
                  + ("sizes inherited from the slide layouts (kept)" if not weight else
                     f"{len(weight)} sizes -> {len(levels)} levels "
                     + " / ".join(f"{size_of[lv[1][0]] / 100:g}" for lv in levels) + " pt"
                     if ARGS.sizes == "cluster" else f"{len(weight)} sizes kept ({ARGS.sizes})")
                  + f"; {spc_removed} letter-spacing tweaks removed")
    return title_shapes


def fit_text(prs, slides):
    """Shrink a text box whose lines no longer fit after the font change (reported)."""
    for slide in slides:
        for sp in slide._element.iter(qn("p:sp")):
            body = sp.find(qn("p:txBody"))
            ext = sp.find(f"{qn('p:spPr')}/{qn('a:xfrm')}/{qn('a:ext')}")
            if body is None or ext is None:
                continue
            bp = body.find(qn("a:bodyPr"))
            if bp.find(qn("a:normAutofit")) is not None:
                continue                                          # the office suite shrinks it itself
            grows = bp.find(qn("a:spAutoFit")) is not None        # box grows with its text
            ins = [int(bp.get(k, d)) for k, d in (("lIns", 91440), ("rIns", 91440), ("tIns", 45720), ("bIns", 45720))]
            wrap = bp.get("wrap", "square") != "none"
            rot = bp.get("vert") in ("vert", "vert270", "eaVert")
            W = int(ext.get("cy" if rot else "cx")) - ins[0] - ins[1]
            H = int(ext.get("cx" if rot else "cy")) - ins[2] - ins[3]
            if W <= 0:
                continue
            paras = []
            for p in body.findall(qn("a:p")):
                rs = [(r.find(qn("a:t")).text, r.find(qn("a:rPr"))) for r in p.findall(qn("a:r"))
                      if r.find(qn("a:t")) is not None and (r.find(qn("a:t")).text or "").strip()]
                if rs:
                    paras.append(rs)
            if not paras or H <= 0:
                continue                                          # lines / arrows carry no text

            def need(scale):
                total_h, widest = 0.0, 0.0
                for rs in paras:
                    w, top = 0.0, 0.0
                    for t, rpr in rs:
                        if rpr is None or not rpr.get("sz"):
                            continue
                        pt = int(rpr.get("sz")) / 100 * scale
                        lat = rpr.find(qn("a:latin"))
                        ea = rpr.find(qn("a:ea"))
                        if lat is None:
                            continue
                        w += fk._text_len(t, lat.get("typeface"), ea.get("typeface") if ea is not None else
                                          lat.get("typeface"), rpr.get("b") == "1", rpr.get("i") == "1", 100) \
                            * pt / 100 * 12700
                        top = max(top, pt)
                    lines = max(1, -(-w // W)) if wrap else 1
                    widest = max(widest, w if not wrap else min(w, W))
                    total_h += lines * top * 1.2 * 12700
                return widest, total_h
            widest, total_h = need(1.0)
            if (not wrap and widest > W * 1.02) or (wrap and not grows and total_h > H * 1.15 and len(paras) <= 6):
                scale = 1.0
                while scale > 0.75:
                    scale -= 0.025
                    widest, total_h = need(scale)
                    if (wrap and total_h <= H * 1.15) or (not wrap and widest <= W * 1.02):
                        break
                for rs in paras:
                    for _, rpr in rs:
                        if rpr is not None and rpr.get("sz"):
                            rpr.set("sz", str(int(round(int(rpr.get("sz")) * scale / 25) * 25)))
                name = sp.find(f".//{qn('p:cNvPr')}").get("name")
                REPORT.append(f"shrunk: {name!r} to {scale:.0%} so its text still fits")


RPR_AFTER_FILL = {qn(f"a:{t}") for t in ("effectLst", "effectDag", "highlight", "uLnTx", "uLn", "uFillTx", "uFill",
                                          "latin", "ea", "cs", "sym", "hlinkClick", "hlinkMouseOver", "rtl", "extLst")}


def fix_contrast(slides, theme):
    """After the remap a box may have become light while its text (often white from the theme's
    fontRef) stayed light, or the other way round: give such runs dark (or white) text."""
    n = 0
    for slide in slides:
        for sp in slide._element.iter(qn("p:sp")):
            fill = sp.find(f"{qn('p:spPr')}/{qn('a:solidFill')}/{qn('a:srgbClr')}")
            if fill is None or sp.find(qn("p:txBody")) is None:
                continue
            Lf = fk._lch("#" + fill.get("val"))[0]
            fref = sp.find(f"{qn('p:style')}/{qn('a:fontRef')}")
            fc = _color_child(fref) if fref is not None else None
            default = theme.resolve(fc) if fc is not None else "000000"
            for r in sp.iter(qn("a:r")):
                rpr = r.find(qn("a:rPr"))
                if rpr is None:
                    rpr = etree.Element(qn("a:rPr"))
                    r.insert(0, rpr)
                el = rpr.find(f"{qn('a:solidFill')}/{qn('a:srgbClr')}")
                Lt = fk._lch("#" + (el.get("val") if el is not None else default))[0]
                if abs(Lt - Lf) >= 45:
                    continue
                new = "1A1A1A" if Lf > 55 else "FFFFFF"
                if el is not None:
                    el.set("val", new)
                else:
                    pos = next((k for k, ch in enumerate(rpr) if ch.tag in RPR_AFTER_FILL), len(rpr))
                    rpr.insert(pos, _solid(new))
                n += 1
    if n:
        REPORT.append(f"contrast: {n} text runs recoloured to stay readable on their new fill")


def move_titles(prs, slides, title_shapes):
    if len(prs.slides) > 1:
        REPORT.append("caption: not moved - --caption is for single-figure decks (titles of a talk stay)")
        return []
    caps = []
    for sp in title_shapes:
        txt = " ".join(t.text for t in sp.iter(qn("a:t")) if t.text)
        caps.append(txt.strip())
        sp.getparent().remove(sp)
    if len(prs.slides) == 1 and caps:
        shapes = list(prs.slides[0].shapes)
        if shapes:
            fk._trim(prs)
    return caps


# ------------------------------------------------------------------ main
def main():
    global ARGS
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument("src")
    p.add_argument("out", nargs="?")
    p.add_argument("--scheme", default="mixed", choices=list(fk.SCHEMES))
    p.add_argument("--palette", default="okabe-ito", choices=list(fk.PALETTES))
    p.add_argument("--colors", default="shapes", choices=["shapes", "palette", "keep"],
                   help="shapes (default): remap preset shapes, panels, connectors, tables and text, keep custom "
                        "drawings (freeforms) as drawn; palette: remap everything; keep: change no colour")
    p.add_argument("--sizes", default="cluster", choices=["cluster", "keep", "print"],
                   help="cluster: at most --levels sizes (default); keep; print: figkit's printed role sizes")
    p.add_argument("--levels", type=int, default=4, help="number of text size levels for --sizes cluster")
    p.add_argument("--print-width", type=float, default=6.75, help="printed figure width in inches (line widths)")
    p.add_argument("--caption", action="store_true", help="move slide titles out of the figure (single-figure decks)")
    p.add_argument("--keep-background", action="store_true")
    p.add_argument("--slides", help="comma-separated slide numbers (default: all)")
    p.add_argument("--render", action="store_true", help="render slide 1 before and after; stack them")
    p.add_argument("--no-embed", action="store_true")
    ARGS = p.parse_args()
    src = Path(ARGS.src)
    out = Path(ARGS.out) if ARGS.out else src.with_name(src.stem + "_academic.pptx")
    fk.set_style("academic", scheme=ARGS.scheme, palette=ARGS.palette, print_width_in=ARGS.print_width)
    prs = Presentation(src)
    fk.SLIDE_W_IN = prs.slide_width / 914400
    k_pt = fk._print_k()                                    # slide pt per printed pt
    pick = {int(x) for x in ARGS.slides.split(",")} if ARGS.slides else None
    slides = [s for i, s in enumerate(prs.slides, 1) if pick is None or i in pick]
    theme = Theme(prs)
    restyle_shapes(prs, slides, theme, k_pt)
    restyle_tables(slides, theme, k_pt)
    titles = restyle_text(prs, slides, theme)
    if ARGS.colors != "keep":
        fk._academic_colors(prs, slides, skip=is_drawing if ARGS.colors == "shapes" else None)
    fix_contrast(slides, theme)
    fit_text(prs, slides)
    caps = move_titles(prs, slides, titles) if ARGS.caption else []
    out.parent.mkdir(parents=True, exist_ok=True)
    prs.save(out)
    if not ARGS.no_embed:
        got = fk.embed_fonts(out)
        if got:
            REPORT.append("embedded fonts: " + ", ".join(got))
    print(f"restyled {src.name} -> {out}  ({len(slides)} slide(s), scheme {ARGS.scheme}, palette {ARGS.palette})")
    for line in fk.FONT_NOTES:
        print(f"  font: {line}")
    for line in REPORT + fk.STYLE_LOG:
        print(f"  {line}")
    for w in fk.TRACE_LOG:
        print(f"  note: {w}")
    if caps:
        cap = out.with_suffix(".caption.txt")
        cap.write_text("\n".join(caps) + "\n")
        print(f"  caption: {' / '.join(caps)!r} moved out of the figure -> {cap.name}")
    if ARGS.render:
        before = fk.render(src, out.with_name(out.stem + "_before.png"))
        after = fk.render(out, out.with_suffix(".png"))
        who = fk._RENDERER_NAMES.get(fk.LAST_RENDERER, "office suite")
        fk.stack_images([(before, f"before: {src.name}"), (after, f"after: academic style ({who}, slide 1)")],
                        out.with_name(out.stem + "_before_after.png"))
        print(f"  rendered {after} and {out.stem}_before_after.png")


ARGS = None
if __name__ == "__main__":
    main()
