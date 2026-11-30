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

Redistributed unmodified under their own licences (not MIT); full texts in `fonts/`:

- Roboto, Roboto Condensed — Copyright 2011 Google Inc. — Apache License 2.0 (`fonts/LICENSE-Apache-2.0.txt`).
- Liberation Sans — Digitized data copyright (c) 2010 Google Corporation; Copyright (c) 2012 Red Hat, Inc.
  with Reserved Font Name Liberation — SIL Open Font License 1.1 (`fonts/LICENSE-OFL-1.1.txt`).

figkit embeds these fonts (OS/2 fsType 0 = installable embedding) into the .pptx files it writes.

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
Liberation fonts (OFL-1.1), Roboto / Roboto Condensed (Apache-2.0 / OFL-1.1) — all installed separately by the user, not bundled.
