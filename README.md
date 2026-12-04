# CAD Fixture Recipes

Recipes for tiny CAD parts, drawings, and Fusion CAM files used for clean-room native import testing (cadmpeg → SolidCraft).

- Source: `recipes.html` (print-styled HTML)
- Output: `cad-fixture-recipes-vX.Y.pdf`
- Build: `python3 tools/booklet_pdf.py render` (headless Chromium; writes the PDF and `booklet-pdf.stamp`)
- Check: `python3 tools/booklet_pdf.py check` (CI and deploy run it: they fail when `recipes.html` or its fonts changed after the last render)

Bump the version line and the `<title>` in `recipes.html`, note it in CHANGELOG.md, render, commit, tag `vX.Y`.

Each recipe has its own revision. When a version changes a recipe, bump the `r` number under its
ID in `recipes.html` (`<td class="id">P04<span class="rev">r3</span></td>`; none means r1) and add
the revision to `revisions` in `expect.json`: `wording` (files made before are still right),
`remake` (the recipe now asks for a different file, with the `redo` text the volunteer will see;
answers the older wording also allowed go in `also`), or `added` (new twins). The portal refuses to
load if the two disagree. A new recipe starts at r1 and needs no entry.

A recipe only some apps can make carries `<span class="only">Inventor only</span>` (or `Fusion only`,
`Inventor and FreeCAD only`, `Inventor, SolidWorks, FreeCAD and Fusion only`) in its Make cell; the other
flows skip it. A program is named only when its Fixture Builder makes what the recipe asks, not just a model
behind a drawing recipe. The Feature history sets (X, E) are Inventor's alone, and
Fusion's own Feature history (F15 onward) sits under `<h3 id="fusion-history">` in the Fusion section.

The [portal](portal/README.md) accepts design files in any format, including unknown formats,
and records optional source program/version context. Programs and scripts are blocked by
extension and content; unknown design formats are stored and marked `unknown` by the checker.

## The fixture scoreboard: why a cell stopped

The scoreboard at <https://progress.dutchmancad.xyz/scoreboard/> shows, per recipe and program, how much of a design's history Dutchman rebuilt. Since 2026-11-24 it also says **why a cell stopped**, for people and for agents.

**People.** The "Top blockers" section ranks, per program, the reasons cells stop by how many cells each blocks. Each reason has an **owner**: `cadmpeg decode` (the file reader does not read it yet), `Dutchman mapping` (read, but no rule to turn it into a SolidCraft feature yet), `SolidCraft` (refused the feature or rebuilt a different shape), `builder` (the fixture file or its build is the problem), or `unclassified` (not traced yet; this bucket is shown, never hidden). Tapping a cell, in the table, the Cards view or the phone Grid sheet, shows its features (rebuilt of total), the first stop (feature number and kind), a **reason code** and a one-line explanation.

**Agents: static public JSON.** Read-only files next to the page, served like the rest of `/scoreboard/`:

| File | What it holds |
|---|---|
| `/scoreboard/blockers.json` | `programs.<program>.blockers[]`: `rank`, `code`, `owner`, `title`, `explain`, `cells`, `examples[]` (`recipe`, `cell`, `page`); also `owners`, `reasons` (every code used), `overall`, `programs_order` (NX last). Each cell counts once, under its first stop. |
| `/scoreboard/cells/<recipe>/<program>.json` | one cell: `status`, `features {rebuilt, total}`, `matches`, `stopped`, `first_stop {kind, index}` (index 1-based; `conversion` with a null index means nothing was reached), `reason {code, owner, title, explain, text}`, `numbers_only`, `app`, `others[]`, `downloads[]`. `<program>` is `inventor`, `fusion`, `solidworks`, `creo`, `catia`, `freecad`, `solidedge`, `alibre`, `onshape` or `nx`. |

```
curl -s https://progress.dutchmancad.xyz/scoreboard/blockers.json | jq '.programs.solidworks.blockers[:3]'
curl -s https://progress.dutchmancad.xyz/scoreboard/cells/P02a/solidworks.json
```

Reason codes are stable short names (`native-not-mapped`, `sc-replay-bodies`, `parts-missing`, ...); a code is never renamed, only added. The table is one rule list in the scoreboard generator's source (`src/fixture-reasons.json`, first match wins).

What is public, and what is not:

- A cell whose file is a volunteer's CC0 contribution lists `downloads[]` (file name, URL, `sha256`, bytes, `licence: "CC0"`), the same files as `/scoreboard/public-files.json`. No other native file is ever linked.
- Cells that come from private rounds, from our own builder outputs or from a volunteer's private file are `numbers_only: true`: numbers, a reason code, the owner and the explanation, with `reason.text` null and no download.
- Reason text is scrubbed of paths, host names, account names, emails, document or feature names from private files (a feature kind plus its index is used instead) and internal tool names. The publish fails if any of that is found.
- The layer is pre-built static files: no new write surface and no server code. It is served by the existing static hosting, which is already cached and rate limited; please fetch the files rather than scrape the page.

**Private view (for the Dutchman team's own tooling).** Two command-line tools, `fixture-why <recipe> <program>` and `fixture-blockers <program>`, show the full story behind the same cells: the first stop with the feature name, the reason code and owner, Dutchman's own reason text, the report rows and cadmpeg loss kinds. `fixture-blockers --by-text` splits a code by Dutchman's text, to find what the `unclassified` bucket needs, and `fixture-blockers all` counts every program. They read private data that is never published, so outside contributors only see the public files above.
