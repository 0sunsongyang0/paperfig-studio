# Bundled fonts

These fonts are included so that figures rebuilt with figkit look the same on every machine:
`install.sh` / `install.ps1` install them for the current user (no admin rights), and figkit finds
them here even when they are not installed.  They are redistributed under their own licences —
**not** under this project's MIT licence.

| File | Font | Version | Copyright |
| --- | --- | --- | --- |
| `LiberationSans-Bold.ttf` | Liberation Sans Bold | Version 2.1.5 | Digitized data copyright (c) 2010 Google Corporation. Copyright (c) 2012 Red Hat, Inc. |
| `LiberationSans-BoldItalic.ttf` | Liberation Sans Bold Italic | Version 2.1.5 | Digitized data copyright (c) 2010 Google Corporation. Copyright (c) 2012 Red Hat, Inc. |
| `LiberationSans-Italic.ttf` | Liberation Sans Italic | Version 2.1.5 | Digitized data copyright (c) 2010 Google Corporation. Copyright (c) 2012 Red Hat, Inc. |
| `LiberationSans-Regular.ttf` | Liberation Sans Regular | Version 2.1.5 | Digitized data copyright (c) 2010 Google Corporation. Copyright (c) 2012 Red Hat, Inc. |
| `LiberationSerif-Bold.ttf` | Liberation Serif Bold | Version 2.1.5 | Digitized data copyright (c) 2010 Google Corporation. Copyright (c) 2012 Red Hat, Inc. |
| `LiberationSerif-BoldItalic.ttf` | Liberation Serif Bold Italic | Version 2.1.5 | Digitized data copyright (c) 2010 Google Corporation. Copyright (c) 2012 Red Hat, Inc. |
| `LiberationSerif-Italic.ttf` | Liberation Serif Italic | Version 2.1.5 | Digitized data copyright (c) 2010 Google Corporation. Copyright (c) 2012 Red Hat, Inc. |
| `LiberationSerif-Regular.ttf` | Liberation Serif Regular | Version 2.1.5 | Digitized data copyright (c) 2010 Google Corporation. Copyright (c) 2012 Red Hat, Inc. |
| `NotoSerifCJKsc-Regular-GB2312.otf` | Noto Serif CJK SC Regular (思源宋体), **GB2312 subset** | Version 2.003 | © 2017-2024 Adobe |
| `NotoSansCJKsc-Regular-GB2312.otf` | Noto Sans CJK SC Regular (思源黑体), **GB2312 subset** | Version 2.004 | © 2014-2021 Adobe |
| `Roboto-Bold.ttf` | Roboto Bold | Version 2.138; 2017 | Copyright 2011 Google Inc. All Rights Reserved. |
| `Roboto-BoldItalic.ttf` | Roboto Bold Italic | Version 2.138; 2017 | Copyright 2011 Google Inc. All Rights Reserved. |
| `Roboto-Italic.ttf` | Roboto Italic | Version 2.138; 2017 | Copyright 2011 Google Inc. All Rights Reserved. |
| `Roboto-Regular.ttf` | Roboto Regular | Version 2.138; 2017 | Copyright 2011 Google Inc. All Rights Reserved. |
| `RobotoCondensed-Bold.ttf` | Roboto Condensed Bold | Version 2.138; 2017 | Copyright 2011 Google Inc. All Rights Reserved. |
| `RobotoCondensed-BoldItalic.ttf` | Roboto Condensed Bold Italic | Version 2.138; 2017 | Copyright 2011 Google Inc. All Rights Reserved. |
| `RobotoCondensed-Italic.ttf` | Roboto Condensed Italic | Version 2.138; 2017 | Copyright 2011 Google Inc. All Rights Reserved. |
| `RobotoCondensed-Regular.ttf` | Roboto Condensed Regular | Version 2.138; 2017 | Copyright 2011 Google Inc. All Rights Reserved. |

| Family | Licence | Licence file | Upstream |
| --- | --- | --- | --- |
| Roboto, Roboto Condensed | Apache License 2.0 | [LICENSE-Apache-2.0.txt](LICENSE-Apache-2.0.txt) | <https://github.com/googlefonts/roboto> (files from Debian `fonts-roboto-unhinted`) |
| Liberation Sans, Liberation Serif | SIL Open Font License 1.1 | [LICENSE-OFL-1.1.txt](LICENSE-OFL-1.1.txt) | <https://github.com/liberationfonts/liberation-fonts> (files from Debian `fonts-liberation`) |
| Noto Serif CJK SC, Noto Sans CJK SC | SIL Open Font License 1.1 | [LICENSE-OFL-1.1-NotoCJK.txt](LICENSE-OFL-1.1-NotoCJK.txt) (upstream `Serif/LICENSE`, identical to `Sans/LICENSE`) | <https://github.com/notofonts/noto-cjk> (Simplified Chinese face extracted from Debian `fonts-noto-cjk` 2.003 / 2.004) |

Roboto and Liberation files are unmodified.  The two Noto CJK files are **modified versions** under
OFL 1.1, which allows modification; Noto CJK declares no Reserved Font Name, so the subsets keep the
upstream family names (documents that name "Noto Serif CJK SC" then match a full install elsewhere;
"Noto is a trademark of Google Inc.", name table).  The Simplified Chinese face was taken out of the
upstream collection and subset
with fontTools to GB2312 (6,763 hanzi and 682 symbols) plus Basic Latin, Latin-1, Latin Extended-A,
general punctuation, letterlike symbols, arrows, mathematical operators, CJK punctuation and
full-/half-width forms; hinting was dropped, everything else (names, copyright, licence, OpenType
layout) kept, and the version string ends in "GB2312 subset by paperfig-studio".  Why a subset: the
full SC fonts are 16–27 MB per weight; Regular only (bold is synthesised by the office suite) keeps the
two files at 4.1 + 3.0 MB.  The installers add them **only when no Songti / Heiti class font is
installed** (SimSun, SimHei, Songti SC, Heiti SC, a full Noto/Source Han CJK …), so a full install
always wins.

## Which font figkit uses

figkit picks the first installed family of a chain (`FONT_CHAINS` in `figkit.py`) and writes it to the
slide; commercial fonts are used when present but never shipped:

| Class | Chain |
| --- | --- |
| serif | Times New Roman → **Liberation Serif** → TeX Gyre Termes → Tinos → Nimbus Roman → Times |
| sans | Arial → **Liberation Sans** → Helvetica → TeX Gyre Heros → Arimo → Nimbus Sans |
| serif-cjk (宋体) | SimSun → Songti SC → STSong → **Noto Serif CJK SC** → Source Han Serif SC → Noto Serif SC |
| sans-cjk (黑体) | SimHei → Heiti SC → STHeiti → **Noto Sans CJK SC** → Source Han Sans SC → Noto Sans SC |

`python3 skill/topconf-figure/scripts/figkit.py fonts` shows what each class resolves to on this
machine; `FIGKIT_PORTABLE=1` restricts the choice to the bundled fonts.

## Embedding

Roboto and Liberation allow embedding (OS/2 fsType = 0) and are TrueType, so figkit embeds them into
the .pptx it writes (PowerPoint, LibreOffice).  The Noto CJK fonts are OpenType with PostScript (CFF)
outlines, which PowerPoint cannot embed: figkit skips them and says so.  Large TrueType CJK fonts
(e.g. SimSun) are embedded as a subset of the characters on the slide.  WPS Office does not read
fonts embedded in a .pptx at all, which is why the installers put these fonts on the system as well.
