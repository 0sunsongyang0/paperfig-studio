# Demo: the full workflow on a fictional paper

**RouteLite is fictional** — the method, the numbers and the table exist only to demonstrate the
workflow; nothing here reports real research.

| Stage | Files |
| --- | --- |
| A · references + prompt | `stage_a/paper.md` (figure-critical facts), `stage_a/guide.md` (design guide derived from the references), `stage_a/references.md` (the 4 gallery figures used, with links), `stage_a/prompt.txt` (what the user pasted into Flow / ChatGPT) |
| AI draft | `stage_b/ai_draft.png` — the image the user generated with that prompt |
| B · 1:1 editable rebuild | `stage_b/build.py` → `out/routelite_editable.pptx` (+ `--render` for a PNG); `stage_b/compare.png` (draft above, rebuilt slide below) |
| B · academic style | `stage_b/build.py --style academic` → `out/routelite_academic.pptx` + `.caption.txt`; with `--render` also `stage_b/before_after.png` (1:1 above, academic below, then two panels side by side) |

In the rebuild every text line is re-typeset onto the draft's ink (`trace_text`), formulas use the
paper fonts (`trace_math`, newtxtext + newtxmath), all small icons are cut out of the draft in colour
(`crop_keyed`), and boxes, cards, bars, arrows, chart and table are native shapes. Fonts needed for
an exact match: Roboto and Roboto Condensed (bundled in `fonts/`, installed by the installers);
without them the script falls back to Liberation Sans / Liberation Sans Narrow.

The academic style reuses every measurement of the 1:1 script and keeps the layout, the content and
the icons (exactly as drawn); text gets one font, size and weight per role (sans panel titles over
serif text, Latin + CJK set on every run), colours move to the Okabe–Ito palette with near-white
panels, and gradients, stacked wavy cards, the cell grid and the in-figure title give way to flat
fills, plain cards, booktabs rules and a caption.  See `../../references/academic-style.md`.

Re-create the prompt:
```bash
topconf-figure prompt --paper-file stage_a/paper.md --guide-file stage_a/guide.md --target overview \
  -r icml2025-0960 -r iclr2025-1955 -r icml2026-1068 -r acl2024-2024.findings-acl.773
```
Rebuild the slide (1:1, then the academic version and the before/after comparison):
```bash
../../../scripts/figpy stage_b/build.py --render
../../../scripts/figpy stage_b/build.py --style academic --render
```
