#!/usr/bin/env python3
# SPDX-License-Identifier: MIT
# Copyright (c) 2026 0sunsongyang0 and paperfig-studio contributors
"""figkit basics — a small fictional three-panel figure drawn directly with figkit (no source image).

All content is invented for demonstration (no real paper, no real results).  It exercises
the patterns the skill relies on, so it doubles as a smoke/regression test for figkit:

- colour-coded panels (frame + header band + hanging tab + title), one group per panel;
- one distinct hero visual per panel: decision list (A), mini chart computed from a formula (B),
  comparison bars + small table (C);
- one font size per text role; every formula typeset with math_pic (newtxtext + newtxmath);
- a cross-panel input shown as a "from A" tag instead of a long connector.

Run:  python3 build.py [out.pptx] [--render]
"""
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parents[1] / "scripts"))
from figkit import *  # noqa: E402,F401,F403

OUT = Path(next((a for a in sys.argv[1:] if a.endswith(".pptx")), HERE / "out" / "figkit_basics.pptx"))

DARK = "#1B1B1F"
NOTE = "#A23A44"
TITLE_PT, HEAD_PT, BODY_PT, SMALL_PT = 20, 16, 13, 10.5
C1, C2 = "#0072B2", "#E69F00"
PANELS = [  # x0, x1, border, body, header band, tab, letter, title
    (24, 528, "#3B466E", "#E8ECF6", "#D5DBE9", "#34466C", "A", "Signals"),
    (548, 1052, "#277B9D", "#DCF1FA", "#D0E7F2", "#2C82A9", "B", "Response Curve"),
    (1072, 1576, "#B26323", "#FFECDC", "#FCD8BE", "#BA5D14", "C", "Evaluation"),
]
PY0, PY1, LW = 132, 872, 7


def panel(S, x0, x1, border, body, band, tab, letter, title):
    grp = S.add_group_shape(); grp.name = f"Panel {letter}"; g = grp.shapes
    cx = (x0 + x1) / 2
    box(g, x0, PY0, x1, PY1, body, border, LW, r=22, name=f"Panel {letter} frame")
    top_round(g, x0 + LW / 2, PY0 + LW / 2, x1 - LW / 2, 230, band, 16, name=f"Panel {letter} band")
    bottom_round(g, cx - 70, PY0 - LW / 2, cx + 70, 180, tab, 12, lines=[f"Step {letter}"], size=17,
                 tcolor="#FFFFFF", bold=True, insets=(0, 3, 0, 0), name=f"Panel {letter} tab")
    text(g, x0 + 14, 186, x1 - 14, 226, title, TITLE_PT, "#111111", bold=True)
    return g


def main():
    prs, S = new_slide(1600, 900)
    text(S, 40, 20, 1560, 92, "figkit demo: from signals to an editable figure", 30, "#202648", bold=True,
         name="Figure title")

    # ---------------------------------------------------------------- panel A
    g = panel(S, *PANELS[0])
    box(g, 44, 250, 508, 330, "#ECECF4", "#6A7298", 2, dash=True, r=12, name="A input")
    math_pic(g, 54, 256, 498, 324, r"\textsf{\textbf{Input:} features }$\mathbf{x}\in\mathbb{R}^{d}$"
             r"\textsf{, label }$y\in\{0,1\}$", BODY_PT, DARK, name="A input formula")
    block_arrow(g, 261, 334, 291, 358, "#45507D")
    box(g, 44, 362, 508, 812, "#238A91", "#1C6870", 2, r=12, name="A rule box")
    top_round(g, 45.5, 363.5, 506.5, 410, "#20737B", 10.5, lines=["Two-step rule"], size=HEAD_PT,
              tcolor="#FFFFFF", bold=True, name="A rule header")
    rows = [(430, 476), (520, 566), (610, 656)]
    leaves = [("Class 1", C1, "#FFFFFF"), ("Class 2", C2, "#2A1A05"), ("Class 3", "#7F7F7F", "#FFFFFF")]
    questions = [r"$x_1 > \theta_1$\textsf{ ?}", r"$\lVert \mathbf{x} \rVert_2 > \theta_2$\textsf{ ?}"]
    for k, (y0, y1) in enumerate(rows):
        lab, fill, tc = leaves[k]
        box(g, 330, y0, 492, y1, fill, "#FFFFFF", 1.5, r=10, lines=[lab], size=BODY_PT, tcolor=tc, bold=True,
            wrap=False, name=f"A leaf {k + 1}")
        if k < 2:
            ym = (y0 + y1) / 2
            box(g, 60, y0, 270, y1, "#1E7A80", "#D2F1EC", 1.5, r=10, name=f"A step {k + 1}")
            math_pic(g, 66, y0 + 4, 264, y1 - 4, questions[k], BODY_PT, "#FFFFFF", name=f"A step {k + 1} label")
            poly(g, [(270, ym), (327, ym)], "#E6F7F4", 2.2, head=True)
            text(g, 276, ym + 1, 320, ym + 21, "yes", SMALL_PT, "#E6F7F4", italic=True)
            text(g, 172, y1 + 6, 212, y1 + 30, "no", SMALL_PT, "#E6F7F4", italic=True, align="l")
    poly(g, [(165, 476), (165, 518)], "#E6F7F4", 2.2, head=True)
    poly(g, [(165, 566), (165, 633), (327, 633)], "#E6F7F4", 2.2, head=True)
    text(g, 60, 690, 492, 800, ["Rules are read top to bottom;", "the first test that holds decides."],
         SMALL_PT + 1, "#E6F7F4")
    text(g, 44, 820, 508, 862, [[R("Note: ", b=True, color=NOTE), R("illustrative values only")]], SMALL_PT + 1, DARK)

    # ---------------------------------------------------------------- panel B
    g = panel(S, *PANELS[1])
    box(g, 568, 250, 1032, 330, "#DDEEF7", "#5A98B5", 2, dash=True, r=12, name="B model")
    math_pic(g, 578, 256, 1022, 324, r"$F(d) = A_{\mathrm{low}} + \dfrac{A_{\mathrm{up}} - A_{\mathrm{low}}}"
             r"{1 + (d/d_{50})^{k}}$", BODY_PT + 1, DARK, name="B model formula")
    block_arrow(g, 785, 334, 815, 358, "#3382A4")
    box(g, 568, 362, 1032, 812, "#F4FAFD", "#2B6E8A", 2, r=12, name="B chart card")
    top_round(g, 569.5, 363.5, 1030.5, 410, "#206F8D", 10.5, lines=["Model curves"], size=HEAD_PT,
              tcolor="#FFFFFF", bold=True, name="B chart header")
    gx0, gx1, gy0, gy1 = 630, 930, 450, 730
    X = lambda d: gx0 + (np.log2(d) - 0) / 8 * (gx1 - gx0)      # d in [1, 256], log scale
    Y = lambda F: gy1 - (F - 0.0) / 1.0 * (gy1 - gy0)
    for tau in (0.5, 0.7):
        poly(g, [(gx0, Y(tau)), (gx1, Y(tau))], "#8FA3B0", 1.2, dash=True)
        math_pic(g, gx1 + 4, Y(tau) - 11, 1026, Y(tau) + 11, r"$\tau{=}" + f"{tau:g}" + "$", SMALL_PT,
                 "#3E5563", align="l", name=f"B tau {tau:g}")
    poly(g, [(gx0, gy0 - 6), (gx0, gy1), (gx1, gy1)], "#4A5A66", 1.6, name="B axes")
    for d in (1, 16, 256):
        poly(g, [(X(d), gy1), (X(d), gy1 + 5)], "#4A5A66", 1.4)
        text(g, X(d) - 24, gy1 + 6, X(d) + 24, gy1 + 26, str(d), SMALL_PT, "#33434F")
    math_pic(g, gx0, gy1 + 26, gx1, gy1 + 50, r"\textsf{distance }$d$\textsf{ (log scale)}", SMALL_PT,
             "#33434F", name="B x title")
    math_pic(g, 576, 520, 606, 660, r"$F(d)$", 12, "#33434F", rot=270, name="B y title")
    params = {"setting 1": (0.1, 0.9, 20, 2.0, C1), "setting 2": (0.2, 0.85, 60, 4.0, C2)}
    for name, (lo, up, d50, k, col) in params.items():
        ds = np.geomspace(1, 256, 64)
        poly(g, [(X(d), Y(lo + (up - lo) / (1 + (d / d50) ** k))) for d in ds], col, 3, name=f"B curve {name}")
    lx = 650
    for lab, col in (("setting 1", C1), ("setting 2", C2)):
        poly(g, [(lx, 428), (lx + 20, 428)], col, 3)
        text(g, lx + 24, 417, lx + 110, 439, lab, SMALL_PT, DARK, align="l")
        lx += 130
    text(g, 568, 820, 1032, 862, [[R("Note: ", b=True, color=NOTE), R("curves drawn from the formula above")]],
         SMALL_PT + 1, DARK)

    # ---------------------------------------------------------------- panel C
    g = panel(S, *PANELS[2])
    box(g, 1092, 250, 1556, 330, "#FEEDDE", "#CF9466", 2, dash=True, r=12, name="C compare card")
    for k, (lab, val, col) in enumerate((("Method A", 0.72, C1), ("Method B", 0.41, "#7F7F7F"))):
        yc = 272 + k * 36
        text(g, 1100, yc - 14, 1190, yc + 14, lab, SMALL_PT + 1, DARK, align="r")
        box(g, 1196, yc - 11, 1196 + val * 260, yc + 11, col, name=f"C bar {lab}")
        text(g, 1202 + val * 260, yc - 14, 1270 + val * 260, yc + 14, f"{val:.2f}", SMALL_PT + 1, DARK,
             bold=True, align="l")
    block_arrow(g, 1309, 334, 1339, 358, "#203C67")
    box(g, 1092, 362, 1556, 812, "#17335A", "#0D1F3E", 2, r=12, name="C eval box")
    top_round(g, 1093.5, 363.5, 1554.5, 410, "#102447", 10.5, lines=["Results"], size=HEAD_PT,
              tcolor="#FFFFFF", bold=True, name="C eval header")
    box(g, 1180, 418, 1468, 450, "#D5DBE9", "#3B466E", 1.8, r=10, name="C input tag")
    math_pic(g, 1186, 421, 1462, 447, r"\textsf{\textbf{\textcolor[HTML]{34466C}{from A:}} class }$c$",
             12, DARK, name="C input tag label")
    math_pic(g, 1104, 462, 1544, 520, r"$\mathrm{Acc} = \frac{1}{N}\sum_{i=1}^{N}\mathbf{1}[\hat{y}_i = y_i]$",
             BODY_PT + 1, "#FFFFFF", name="C metric formula")
    box(g, 1110, 540, 1538, 790, "#D0D0DC", "#4A5578", 1.8, r=10, name="C table")
    cols = [(1120, 1300, "l"), (1300, 1418, "c"), (1418, 1532, "c")]
    table = [(R("metric", b=True), R("Method A", b=True), R("Method B", b=True)),
             ("accuracy", "0.72", "0.41"),
             (TeX(r"$F(d{=}16)$"), "0.65", "0.80"),
             (TeX(r"$d^{*}(\tau{=}0.5)$"), "24", "62")]
    for r_, row in enumerate(table):
        y0 = 552 + r_ * 56
        if r_:
            poly(g, [(1120, y0), (1530, y0)], "#9A9AB0", 1.0)
        for (c0, c1, al), cell in zip(cols, row):
            if isinstance(cell, TeX):
                math_pic(g, c0, y0 + 6, c1, y0 + 50, cell, BODY_PT + 1, DARK, align=al)
            else:
                text(g, c0, y0 + 6, c1, y0 + 50, [cell], BODY_PT, DARK, align=al)
    text(g, 1092, 820, 1556, 862, [[R("Note: ", b=True, color=NOTE), R("numbers are made up for the demo")]],
         SMALL_PT + 1, DARK)

    # ------------------------------------------------------- between panels
    block_arrow(S, 528, 486, 548, 512, "#2E406A", "right", name="A to B")
    block_arrow(S, 1052, 486, 1072, 512, "#B46424", "right", name="B to C")

    save(prs, OUT)
    if "--render" in sys.argv:
        print("rendered", render(OUT, OUT.with_suffix(".png")))


if __name__ == "__main__":
    main()
