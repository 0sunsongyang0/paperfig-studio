# Bundled fonts

These fonts are included so that figures rebuilt with figkit look the same on every machine:
`install.sh` / `install.ps1` install them for the current user (no admin rights), and figkit finds
them here even when they are not installed.  They are redistributed unmodified under their own
licences — **not** under this project's MIT licence.

| File | Font | Version | Copyright |
| --- | --- | --- | --- |
| `LiberationSans-Bold.ttf` | Liberation Sans Bold | Version 2.1.5 | Digitized data copyright (c) 2010 Google Corporation. Copyright (c) 2012 Red Hat, Inc. |
| `LiberationSans-BoldItalic.ttf` | Liberation Sans Bold Italic | Version 2.1.5 | Digitized data copyright (c) 2010 Google Corporation. Copyright (c) 2012 Red Hat, Inc. |
| `LiberationSans-Italic.ttf` | Liberation Sans Italic | Version 2.1.5 | Digitized data copyright (c) 2010 Google Corporation. Copyright (c) 2012 Red Hat, Inc. |
| `LiberationSans-Regular.ttf` | Liberation Sans Regular | Version 2.1.5 | Digitized data copyright (c) 2010 Google Corporation. Copyright (c) 2012 Red Hat, Inc. |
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
| Liberation Sans | SIL Open Font License 1.1 | [LICENSE-OFL-1.1.txt](LICENSE-OFL-1.1.txt) | <https://github.com/liberationfonts/liberation-fonts> (files from Debian `fonts-liberation`) |

All of them allow embedding (OS/2 fsType = 0), so figkit also embeds them into the generated
.pptx for PowerPoint and LibreOffice.  WPS Office does not read fonts embedded in a .pptx, which is
why the installers put these fonts on the system as well.
