# CAD Fixture Recipes

Recipes for tiny CAD parts, drawings, and Fusion CAM files used for clean-room native import testing (cadmpeg → SolidCraft).

- Source: `recipes.html` (print-styled HTML)
- Output: `cad-fixture-recipes-vX.Y.pdf`
- Build: `flatpak run --filesystem=$PWD com.google.Chrome --headless=new --no-pdf-header-footer --print-to-pdf=$PWD/cad-fixture-recipes-vX.Y.pdf file://$PWD/recipes.html`

Bump the version line in `recipes.html`, note it in CHANGELOG.md, rebuild, commit, tag `vX.Y`.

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
