# Third-party notices

## Top-Conf Figure Gallery / FigureForge

- Project: <https://github.com/qwdwqfwq/topconf-paper-figure-gallery>
- Used here:
  - `vendor/retrieval.mjs` and `vendor/retrieval-assets.mjs` — copied from the upstream FigureForge retrieval (`forge/retrieval.mjs`), unmodified;
  - the prompt composition in `src/core.mjs` (`composePrompt`) — adapted from FigureForge's Step 3 bitmap-generation prompt;
  - retrieval data (index, embeddings) and gallery images — downloaded at run time from the upstream repository, not redistributed here.
- Code license (MIT):

```
MIT License

Copyright (c) 2026 Top-Conf Figure Gallery contributors

Permission is hereby granted, free of charge, to any person obtaining a copy
of this software and associated documentation files (the "Software"), to deal
in the Software without restriction, including without limitation the rights
to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
copies of the Software, and to permit persons to whom the Software is
furnished to do so, subject to the following conditions:

The above copyright notice and this permission notice shall be included in all
copies or substantial portions of the Software.

THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
SOFTWARE.
```

- Images: the MIT license does **not** cover the gallery images. Each figure belongs to the
  authors and publishers of the original paper (mostly CC BY 4.0; AAAI figures are used as
  fair-use academic references). See the upstream
  [IMAGES_POLICY.md](https://github.com/qwdwqfwq/topconf-paper-figure-gallery/blob/main/IMAGES_POLICY.md).
  This project only uses them as layout references and never copies their content.

## npm dependencies

Installed by `npm install` under their own licenses: `@modelcontextprotocol/sdk` (MIT),
`@huggingface/transformers` (Apache-2.0), `zod` (MIT), and their transitive dependencies.

## Bundled fonts (`fonts/`)

Redistributed under their own licences (not MIT); full texts and details in `fonts/` and
[fonts/README.md](fonts/README.md):

- Roboto, Roboto Condensed — Copyright 2011 Google Inc. — Apache License 2.0 (`fonts/LICENSE-Apache-2.0.txt`). Unmodified.
- Liberation Sans, Liberation Serif — Digitized data copyright (c) 2010 Google Corporation; Copyright (c) 2012 Red Hat, Inc.
  with Reserved Font Name Liberation — SIL Open Font License 1.1 (`fonts/LICENSE-OFL-1.1.txt`). Unmodified.
- Noto Serif CJK SC (© 2017-2024 Adobe) and Noto Sans CJK SC (© 2014-2021 Adobe), from
  <https://github.com/notofonts/noto-cjk> — SIL Open Font License 1.1 (`fonts/LICENSE-OFL-1.1-NotoCJK.txt`).
  **Modified**: Simplified Chinese face only, subset to GB2312 plus Latin and punctuation, hinting removed;
  "Noto is a trademark of Google Inc."

figkit embeds TrueType fonts whose OS/2 fsType permits it (Roboto, Liberation: fsType 0) into the .pptx
files it writes; PostScript-flavoured OpenType fonts such as Noto CJK are not embedded.

## Colour palettes and colour-vision simulation

The academic style (`figkit.set_style`) uses published colour-blind-safe palettes — Okabe & Ito,
"Color Universal Design" (2008); Paul Tol, "Colour Schemes" (SRON/EPS/TN/09-002, 2021: bright, muted,
light) — as colour values only.  Colour-vision deficiencies are simulated with the matrices of
Machado, Oliveira & Fernandes, "A Physiologically-based Model for Simulation of Color Vision
Deficiency", IEEE TVCG 15(6), 2009 (severity 1.0).

## pywpsrpc

`skill/topconf-figure/scripts/wps_export.py` drives WPS Office for Linux through
[pywpsrpc](https://github.com/timxx/pywpsrpc) (MIT, Copyright (c) cong.zheng); its approach follows
pywpsrpc's `examples/rpcwppapi/wpp_convert.py`.  pywpsrpc is installed from PyPI, not bundled.

## Python / system tools

`python-pptx` (MIT), Pillow (MIT-CMU), NumPy (BSD-3-Clause), lxml (BSD-3-Clause), fontTools (MIT),
pypdfium2 (Apache-2.0 / BSD-3-Clause; bundles PDFium, BSD-3-Clause), pypdf (BSD-3-Clause),
pywin32 (PSF-2.0, Windows only),
WPS Office / Microsoft PowerPoint (proprietary, optional render check), LibreOffice (MPL-2.0), poppler-utils (GPL-2.0, used as external programs),
TeX Live packages `newtx` (LPPL / OFL fonts), `standalone`, `xcolor` (LPPL),
system fonts such as Times New Roman, Arial, SimSun, SimHei, Songti SC (proprietary; used only when installed, never bundled) — all installed separately by the user, not bundled (the fonts in `fonts/` are listed above).
