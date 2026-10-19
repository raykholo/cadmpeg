# CAD Fixture Recipes

Recipes for tiny, one-change-at-a-time Inventor and Fusion test files used for clean-room native import testing (cadmpeg → SolidCraft).

- Source: `recipes.html` (print-styled HTML)
- Output: `cad-fixture-recipes-vX.Y.pdf`
- Build: `flatpak run --filesystem=$PWD com.google.Chrome --headless=new --no-pdf-header-footer --print-to-pdf=$PWD/cad-fixture-recipes-vX.Y.pdf file://$PWD/recipes.html`

Bump the version line in `recipes.html`, note it in CHANGELOG.md, rebuild, commit, tag `vX.Y`.
