# Demo: the full workflow on a fictional paper

**RouteLite is fictional** — the method, the numbers and the table exist only to demonstrate the
workflow; nothing here reports real research.

| Stage | Files |
| --- | --- |
| A · references + prompt | `stage_a/paper.md` (figure-critical facts), `stage_a/guide.md` (design guide derived from the references), `stage_a/references.md` (the 4 gallery figures used, with links), `stage_a/prompt.txt` (what the user pasted into Flow / ChatGPT) |
| AI draft | `stage_b/ai_draft.png` — the image the user generated with that prompt |
| B · 1:1 editable rebuild | `stage_b/build.py` → `out/routelite_editable.pptx` (+ `--render` for a PNG); `stage_b/compare.png` (draft above, rebuilt slide below) |

In the rebuild every text line is re-typeset onto the draft's ink (`trace_text`), formulas use the
paper fonts (`trace_math`, newtxtext + newtxmath), all small icons are cut out of the draft in colour
(`crop_keyed`), and boxes, cards, bars, arrows, chart and table are native shapes. Fonts needed for
an exact match: Roboto and Roboto Condensed (`sudo apt install fonts-roboto`); without them the
script falls back to Liberation Sans / Liberation Sans Narrow.

Re-create the prompt:
```bash
topconf-figure prompt --paper-file stage_a/paper.md --guide-file stage_a/guide.md --target overview \
  -r icml2025-0960 -r iclr2025-1955 -r icml2026-1068 -r acl2024-2024.findings-acl.773
```
Rebuild the slide:
```bash
../../../scripts/figpy stage_b/build.py --render
```
