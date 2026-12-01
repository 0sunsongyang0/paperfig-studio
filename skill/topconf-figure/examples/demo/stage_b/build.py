#!/usr/bin/env python3
# SPDX-License-Identifier: MIT
# Copyright (c) 2026 0sunsongyang0 and paperfig-studio contributors
"""Stage B of the demo: an editable rebuild of the AI draft (ai_draft.png, 2000x1116).

RouteLite is a fictional paper — see ../README.md.  One script, two looks:

  python3 build.py [--render]                      1:1 copy of the draft  -> out/routelite_editable.pptx
  python3 build.py --style academic [--render]     same layout and content in paper style
        [--scheme mixed|serif|sans] [--palette okabe-ito|tol-light|tol-muted|tol-bright]
                                                   -> out/routelite_academic.pptx (+ .caption.txt)

How the 1:1 match is achieved (all generic figkit calls):
- every text line is re-typeset with trace_text(): size from the draft's ink height, character
  spacing matched to its ink width, baseline/left edge aligned (fonts chosen with
  `measure.py fontmatch`: Roboto Condensed for most text, Roboto Bold for the big titles);
- formulas are typeset with the paper fonts (newtxmath) and laid over the draft's ink with
  trace_math();
- every small icon (brain, robots, coins, check / cross marks) is cut out in colour with
  trace_icon(), its box found automatically;
- panels, cards, bars, arrows, chart and table are native shapes at measured coordinates;
  the chart curve is recomputed from stage_a/paper.md.

The academic style (figkit.set_style) reuses every measurement: each text line keeps its baseline
and alignment but gets the font, size and weight of its role (title -> caption, panel, head, body,
note); colours move to a colour-blind-safe palette with near-white panels; gradients, wavy stacked
cards, glossy icons and the cell grid of the table give way to flat fills, plain cards, flat icons
and booktabs rules; lines and arrowheads get one width per role.
"""
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parents[2] / "scripts"))
from figkit import *  # noqa: E402,F401,F403


def arg(flag, default):
    return sys.argv[sys.argv.index(flag) + 1] if flag in sys.argv else default


STYLE_NAME = arg("--style", "trace")
if STYLE_NAME == "academic":
    set_style("academic", scheme=arg("--scheme", "mixed"), palette=arg("--palette", "okabe-ito"))
SRC = HERE / "ai_draft.png"
DEFAULT = HERE / "out" / ("routelite_academic.pptx" if academic() else "routelite_editable.pptx")
OUT = Path(next((a for a in sys.argv[1:] if a.endswith(".pptx")), DEFAULT))
ICONS = OUT.parent / "assets"

BODY_FONT = "Roboto Condensed" if find_face("Roboto Condensed") else "Liberation Sans Narrow"
TITLE_FONT = "Roboto" if find_face("Roboto") else "Liberation Sans"
set_font(BODY_FONT)
FAMS = [BODY_FONT, TITLE_FONT]          # trace_text picks whichever needs the least letter spacing

INK = "#141414"
LANE = "#2A3352"
CARD = {"easy": ("#B5D9AB", "#5C7D50"), "medium": ("#FEDF86", "#AF8B33"), "hard": ("#F58A84", "#9D3E3C")}


def T(g, region, lines, bold=False, family=FAMS, color=INK, **kw):
    return trace_text(g, SRC, region, lines, bold=bold, family=family, color=color, **kw)


def M(g, region, tex, color=INK, **kw):
    return trace_math(g, SRC, region, tex, color, **kw)


def icon(g, region, name, delta=45, color=True):
    return trace_icon(g, SRC, region, name, delta=delta, color=color, out_dir=ICONS)


def main():
    ICONS.mkdir(parents=True, exist_ok=True)
    prs, S = new_slide(2000, 1125, oy=4.5)           # 2000x1116 draft centred on a 16:9 slide
    T(S, (400, 20, 1600, 95), "RouteLite: Cost-Aware Routing of LLM Queries", bold=True, role="title",
      name="Figure title")

    # ================================================================ zone 1
    grp = S.add_group_shape(); grp.name = "Zone 1 - Difficulty Scoring"; g = grp.shapes
    box(g, 18, 119, 741, 986, "#EAE0F2", "#BBA1C4", 3, r=22, name="zone 1")
    T(g, (170, 140, 600, 202), "Difficulty Scoring", bold=True, role="panel")
    T(g, (60, 215, 252, 258), "Input User", bold=True, align="l")
    T(g, (60, 258, 192, 302), "Queries", bold=True, align="l")
    q_end = LAST_INK[-1][2]                           # the formula follows the word wherever it ends
    M(g, (193, 258, 242, 302), r"$(\mathbf{q})$", name="(q)",
      box=(q_end + 8, 262, q_end + 52, 298) if academic() else None)
    cards = [("easy", (60, 310, 265, 470), "q1: easy"),
             ("medium", (60, 488, 265, 652), "q2: medium"),
             ("hard", (60, 673, 265, 862), "q3: hard")]
    for key, (x0, y0, x1, y1), head in cards:
        fill, edge = CARD[key]
        doc_card(g, x0, y0, x1, y1, fill, edge, 3, name=f"{head} card", back=(-13, 6, 18))
    T(g, (70, 330, 255, 375), "q1: easy", bold=True)
    T(g, (68, 377, 258, 422), "What is 2+2?")
    T(g, (70, 500, 255, 542), "q2: medium", bold=True)
    T(g, (70, 547, 258, 626), ["Summarize", "this paper..."])
    T(g, (70, 686, 255, 727), "q3: hard", bold=True)
    T(g, (70, 731, 258, 842), ["Solve this", "complex", "coding task..."])
    curve(g, (266, 383), (302, 383), (300, 560), (330, 572), LANE, 5, head=False)
    curve(g, (266, 755), (302, 755), (300, 584), (330, 572), LANE, 5, head=False)
    poly(g, [(266, 572), (344, 572)], LANE, 5, head_px=(24, 24))
    box(g, 346, 418, 517, 706, "#DBD3E8", "#6A617C", 3, r=12, name="Difficulty scorer")
    T(g, (352, 440, 512, 524), ["Difficulty", "Scorer"], bold=True)
    icon(g, (376, 524, 486, 620), "brain", delta=60, color=False)
    T(g, (360, 624, 505, 660), "Features", role="note")
    M(g, (395, 661, 472, 702), r"$\phi(\mathbf{q})$", name="phi(q)")
    M(g, (316, 716, 548, 762), r"$s(\mathbf{q}) = \sigma(\mathbf{w}^{\top}\phi(\mathbf{q}))$", name="scorer formula")
    for yc, s, solid, light in ((462, 0.15, "#60AC56", "#C7E1BE"), (572, 0.52, "#FCBF54", "#FEEFC9"),
                                (681, 0.87, "#E8665F", "#E7E1EF")):
        poly(g, [(517, yc), (563, yc)], LANE, 5, head_px=(24, 24))
        box(g, 566, yc - 24, 722, yc + 24, light, r=9, name=f"score bar {s}")
        box(g, 567.5, yc - 22.5, 567.5 + s * 153, yc + 22.5, solid, name=f"score fill {s}")
        box(g, 566, yc - 24, 722, yc + 24, None, "#2B2B2B", 3, r=9, name=f"score outline {s}")
        M(g, (574, yc - 20, 716, yc + 20), r"$s = " + f"{s:.2f}" + "$", delta=120, name=f"s={s}")
    M(g, (562, 386, 726, 430), r"$s(\mathbf{q}) \in [0, 1]$", name="score range top", role="note")
    M(g, (562, 716, 726, 762), r"$s(\mathbf{q}) \in [0, 1]$", name="score range bottom", role="note")

    # ================================================================ zone 2
    grp = S.add_group_shape(); grp.name = "Zone 2 - Two-Threshold Routing"; g = grp.shapes
    box(g, 760, 119, 1420, 986, "#DBE8F8", "#A7B8D2", 3, r=22, name="zone 2")
    T(g, (820, 140, 1350, 202), "Two-Threshold Routing", bold=True, role="panel")
    poly(S, [(722, 572), (780, 572)], LANE, 5, head_px=(24, 24), name="scores to router")
    box(g, 781, 476, 917, 680, "#C9D3EC", "#3A4972", 3, r=12, name="Router")
    T(g, (786, 505, 913, 613), ["Two-", "Threshold", "Router"], bold=True)
    M(g, (788, 614, 912, 662), r"$(\theta_1 < \theta_2)$", name="router thresholds")
    poly(g, [(848, 476), (848, 325), (1046, 325)], LANE, 6, head_px=(24, 22), name="easy lane")
    poly(g, [(917, 572), (1046, 572)], LANE, 6, head_px=(24, 22), name="medium lane")
    poly(g, [(848, 680), (848, 825), (1046, 825)], LANE, 6, head_px=(24, 22), name="hard lane")
    M(g, (930, 276, 1018, 317), r"$s < \theta_1$", name="easy rule")
    T(g, (935, 333, 1025, 375), "Easy")
    M(g, (923, 520, 1047, 561), r"$\theta_1 \le s < \theta_2$", name="medium rule")
    T(g, (925, 583, 1045, 623), "Medium")
    M(g, (930, 776, 1018, 817), r"$s \ge \theta_2$", name="hard rule")
    T(g, (935, 832, 1025, 874), "Hard")
    small = ("#B6D0EE", "#A9C6E8")
    box(g, 1050, 237, 1200, 404, None, "#4A6FA5", 3, r=14, name="Small LM", grad=small)
    box(g, 1050, 492, 1200, 637, None, "#4A6FA5", 3, r=14, name="Small LM + Self-Check", grad=small)
    box(g, 1050, 728, 1200, 906, None, "#C0504D", 3, r=14, name="Large LM", grad=("#F7877C", "#FEB46F"))
    T(g, (1058, 250, 1196, 294), "Small LM", bold=True)
    icon(g, (1084, 302, 1168, 388), "robot small", delta=60, color=False)
    T(g, (1056, 505, 1198, 616), ["Small LM", "+", "Self-Check"], bold=True)
    T(g, (1058, 740, 1196, 784), "Large LM", bold=True)
    icon(g, (1078, 776, 1178, 890), "robot large", delta=60, color=False)
    poly(g, [(1126, 640), (1126, 726)], LANE, 3, dash="dot", head_px=(16, 16), name="escalate on fail")
    T(g, (1134, 663, 1180, 695), "Fail", role="note")
    icon(g, (1180, 660, 1214, 698), "fail mark")
    T(g, (1203, 514, 1260, 548), "Pass", role="note")
    icon(g, (1258, 512, 1294, 548), "pass mark")
    for yc in (325, 555, 825):
        poly(g, [(1203, yc), (1255, yc)], LANE, 6, head_px=(24, 22))
    for y0 in (250, 478, 728):
        T(g, (1252, y0, 1416, y0 + 36), "Response", bold=True, role="body")
    icon(g, (1300, 296, 1372, 358), "coin x1")
    icon(g, (1276, 522, 1390, 590), "coin x2")
    icon(g, (1264, 768, 1402, 878), "coin stack")
    T(g, (1275, 361, 1395, 401), "1x Cost", role="note")
    T(g, (1240, 588, 1420, 628), "Variable Cost", role="note")
    T(g, (1268, 889, 1398, 929), "10x Cost", role="note")

    # ================================================================ zone 3
    grp = S.add_group_shape(); grp.name = "Zone 3 - Budget-Aware Calibration"; g = grp.shapes
    box(g, 1438, 119, 1981, 986, "#FFE5D2", "#F2B99B", 3, r=22, name="zone 3")
    T(g, (1450, 140, 1970, 202), "Budget-Aware Calibration", bold=True, role="panel")
    T(g, (1565, 214, 1850, 262), "Calibration Chart", bold=True)
    X = lambda c: 1524 + (c - 1) / 9 * 376                     # relative cost 1x..10x
    Y = lambda a: 516 - (a - 71) * 11.93                       # accuracy %
    poly(g, [(1506, 559), (1506, 268)], "#1E1E1E", 3.5, head_px=(18, 14), name="y axis", role="axis")
    poly(g, [(1504, 558), (1956, 558)], "#1E1E1E", 3.5, head_px=(18, 14), name="x axis", role="axis")
    cs = np.linspace(1, 10, 90)
    poly(g, [(X(c), Y(86 - 15 * np.exp(-(c - 1) / 1.18))) for c in cs], "#2E3A55", 4.5, name="cost-quality curve",
         role="data")
    poly(g, [(1808, 290), (1808, 548)], "#2B2B2B", 2.5, dash=True, name="budget line", role="axis")
    for c, a, col in ((1, 71, "#4F6E8C"), (4.2, 85, "#5DA883"), (10, 86, "#CF715E")):
        dot(g, X(c), Y(a), 10, col, "#1E1E1E", name=f"point {c}x")
    T(g, (1600, 268, 1760, 302), "RouteLite", bold=True, role="note")
    T(g, (1572, 301, 1786, 336), "(Ours, 4.2x, 85%)", role="note")
    T(g, (1838, 263, 1962, 296), "Large LM", bold=True, role="note")
    T(g, (1835, 295, 1968, 328), "(10x, 86%)", role="note")
    T(g, (1534, 484, 1656, 517), "Small LM", bold=True, role="note", align="l")
    T(g, (1534, 516, 1656, 550), "(1x, 71%)", role="note", align="l")
    T(g, (1684, 476, 1780, 510), "Budget", bold=True, role="note", align="r")
    M(g, (1781, 476, 1804, 510), r"$B$", name="budget B", role="note")
    M(g, (1704, 512, 1803, 548), r"$\mathbb{E}[c] \le B$", name="budget formula", role="note")
    acc = ink_lines(SRC, (1458, 325, 1500, 505), delta=60, gap=10 ** 6)[0]
    text(g, acc[0] - 4, acc[1] - 6, acc[2] + 4, acc[3] + 6, "Accuracy (%)", 15.5, INK, rot=270, name="y label",
         role="note")
    T(g, (1625, 564, 1835, 604), "Inference Cost", role="note")
    M(g, (1496, 614, 1950, 664), tex_text("Optimize ") + r"$\theta_1,\ \theta_2$" + tex_text(" to meet Budget ")
      + "$B$", fit="width", name="calibration objective")
    T(g, (1600, 682, 1835, 727), "Effectiveness", bold=True)
    cells = [("Method", "Cost", "Accuracy"), ("Small LM", "1.0x", "71%"), ("Large LM", "10.0x", "86%"),
             ("RouteLite (Ours)", "4.2x", "85%")]
    table(g, [(1467, 1720), (1720, 1818), (1818, 1967)], [733, 786, 838, 890, 943], cells,
          cell=lambda g_, bb, s, b: T(g_, bb, s, bold=b, name=f"table {s}"),
          fills=["#DCDCDC", None, None, "#A9D59E"], bold=[True, False, False, True], line="#1E1E1E", lw=2.2)

    # ================================================================ legend
    grp = S.add_group_shape(); grp.name = "Legend"; g = grp.shapes
    box(g, 18, 1007, 1981, 1106, "#F2F2F2", "#111111", 3, r=16, name="legend strip")
    T(g, (40, 1030, 236, 1088), "Difficulty:", bold=True, align="l")
    for (x0, x1), lab, key in (((245, 400), "Easy", "easy"), ((424, 625), "Medium", "medium"),
                               ((648, 805), "Hard", "hard")):
        fill, edge = CARD[key]
        box(g, x0, 1027, x1, 1088, fill, edge, 2.5, r=8, name=f"legend {lab}")
        T(g, (x0 + 6, 1032, x1 - 6, 1083), lab)
    T(g, (890, 1030, 1004, 1088), "Cost:", bold=True, align="r")
    icon(g, (1008, 1022, 1076, 1092), "legend coin")
    T(g, (1072, 1030, 1366, 1088), "Coin = Cost Unit", align="l")
    T(g, (1424, 1030, 1655, 1088), "Self-Check:", bold=True, align="r")
    icon(g, (1655, 1024, 1718, 1090), "legend pass")
    T(g, (1716, 1030, 1812, 1088), "Pass", align="l")
    icon(g, (1822, 1024, 1880, 1090), "legend fail")
    T(g, (1880, 1030, 1958, 1088), "Fail", align="l")

    save(prs, OUT)
    if "--render" in sys.argv:
        png = render(OUT, OUT.with_suffix(".png"))
        if not academic():
            compare(SRC, png, HERE / "compare.png")
        elif DEFAULT.with_name("routelite_editable.png").exists():
            before_after(DEFAULT.with_name("routelite_editable.png"), png, HERE / "before_after.png")
        print("rendered", png)


def before_after(trace_png, acad_png, out):
    """1:1 rebuild above the academic version, then the left panel and the table side by side
    (the academic slide is shorter: its title band was trimmed, so crops are shifted by dy)."""
    from PIL import Image
    from pptx import Presentation
    tops = [next(s_.top for s_ in Presentation(p_).slides[0].shapes if s_.name.startswith("Zone 1"))
            for p_ in (DEFAULT.with_name("routelite_editable.pptx"), OUT)]
    a, b = Image.open(trace_png).convert("RGB"), Image.open(acad_png).convert("RGB")
    k = a.width / 2000                                   # render px per source px
    dy = (tops[0] - tops[1]) / 6096 * k
    tmp = []
    for name, (x0, y0, x1, y1) in (("zone1", (14, 112, 745, 992)), ("zone3", (1434, 112, 1986, 992))):
        ca = a.crop((x0 * k, y0 * k + 4.5 * k, x1 * k, y1 * k + 4.5 * k))
        cb = b.crop((x0 * k, y0 * k + 4.5 * k - dy, x1 * k, y1 * k + 4.5 * k - dy))
        pair = Image.new("RGB", (ca.width * 2 + 24, ca.height), "white")
        pair.paste(ca, (0, 0)); pair.paste(cb, (ca.width + 24, 0))
        tmp.append(out.with_name(f"_detail_{name}.png")); pair.save(tmp[-1])
    stack_images([(trace_png, "当前 1:1 复刻：字体贴近 AI 草图（Roboto 系），草图原配色、渐变、叠纸卡片、图内大标题"),
                  (acad_png, "学术风格（--style academic）：无衬线面板标题 + Times 系正文，色盲友好浅色调，三线表"),
                  (tmp[0], "细节 ①：左 1:1 / 右 学术风格（标题移入图注，小图标保持原样）"),
                  (tmp[1], "细节 ②：图表与表格（线宽、箭头统一；三线表）")], out, width=1600)
    for t in tmp:
        t.unlink()
    print("before/after ->", out)


if __name__ == "__main__":
    main()
