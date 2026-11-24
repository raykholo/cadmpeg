# Self-hosted fonts

The portal serves these files itself (`/assets/fonts/<file>`), so a page never asks Google for
a font: no render-blocking third-party request, and no volunteer IP address sent to a third party.

| File | Family and weights | Licence | Source |
|---|---|---|---|
| `plex-sans-v23-latin.woff2` | IBM Plex Sans, variable 100 to 700 (we use 400, 600) | SIL OFL 1.1, `OFL-IBM-Plex.txt` | https://github.com/IBM/plex (Copyright 2017 IBM Corp., Reserved Font Name "Plex") |
| `plex-mono-v23-400-latin.woff2`, `plex-mono-v23-500-latin.woff2` | IBM Plex Mono 400, 500 | SIL OFL 1.1, `OFL-IBM-Plex.txt` | https://github.com/IBM/plex |
| `archivo-v25-latin.woff2` | Archivo, variable (we use 600, 800) | SIL OFL 1.1, `OFL-Archivo.txt` | https://github.com/Omnibus-Type/Archivo (Copyright 2020 The Archivo Project Authors) |

The woff2 files are the Latin subset (U+0000-00FF and common punctuation: English and German
text) of the Google Fonts distribution of these two open-licensed families, downloaded once on
2026-11-23 and unmodified. The OFL allows bundling, embedding and redistribution with the font
software, provided the licence text travels with it: it sits next to the files here and is served
at `/assets/fonts/OFL-IBM-Plex.txt` and `/assets/fonts/OFL-Archivo.txt`. The fonts are not sold on
their own and keep their names (no modified version).

The booklet source (`recipes.html`) and the social card source (`og-card.html`) use these same
files by relative path. File names carry the upstream version; the portal sends them with a
one-year `immutable` cache, so a new font version gets a new file name.
