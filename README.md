# CAD Fixture Recipes

Recipes for tiny, one-change-at-a-time Inventor and Fusion test files used for clean-room native import testing (cadmpeg → SolidCraft).

- Source: `recipes.html` (print-styled HTML)
- Output: `cad-fixture-recipes-vX.Y.pdf`
- Build: `flatpak run --filesystem=$PWD com.google.Chrome --headless=new --no-pdf-header-footer --print-to-pdf=$PWD/cad-fixture-recipes-vX.Y.pdf file://$PWD/recipes.html`

Bump the version line in `recipes.html`, note it in CHANGELOG.md, rebuild, commit, tag `vX.Y`.

When a version changes a recipe someone may already have made, add an entry to `changes` in
`expect.json`: `wording` (files made before are still right) or `remake` (the recipe now asks for a
different file, with the `redo` text the volunteer will see). If the older wording allowed another
result, keep it as `also`, so files made from it are still judged right. New recipes need no entry.
