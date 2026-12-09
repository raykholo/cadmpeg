# Reference drawings (CC0-1.0)

98 one-page sheets from the saved `generated/freecad-1.1.4` geometry: every
available `a` (15 P, 15 F, 7 A, 29 N), plus all 30 S models including twins,
and the CAM plate and dome (M01a and M07a).
Each has Front, Top, Right, and isometric views, dimensions in millimetres,
and the current recipe's inputs. PNGs are 1000 × 1240 with a 32-colour palette,
under 80 KiB each. PDFs retain vector edges and searchable text.

`manifest.json` records source hashes, overall dimensions, input notes, generation
failures, and requested recipes without a model (with omission reasons). The
model manifest is from booklet 1.30; the original sheets quote booklet 1.52.
There are 186 source models in the checked-in manifest, including the two CAM
reference parts added from booklet 1.53. Non-S twins use
their base sheet as an explicitly labelled reference in the portal.

Overall dimensions come from the geometry's optimal bounding box without
triangulation or shape-tolerance padding. Hidden edges are dashed. Circular
edges seen in true size have diameter/radius leaders. Sheet thickness, flange
height, angle, radius, relief size, and length datum come from the saved sheet
rule and native feature inputs. Recipe inputs that cannot be attached to the
finished edges remain labelled notes; these are references, not fully toleranced
manufacturing drawings. Assembly extents include every placed component; free
in-plane placement can differ between CAD programs even with the same mate.

Regenerate **on the build host**, in a fresh clone/worktree under `~/builds/ref-drawings/`,
using the read-only FreeCAD runner and isolated profile described in
[`generated/README.md`](../generated/README.md):

```sh
python3 -m venv ~/builds/ref-drawings/render-env
~/builds/ref-drawings/render-env/bin/pip install CairoSVG Pillow
DRAWINGS_PYTHON=~/builds/ref-drawings/render-env/bin/python3 \
  generated/freecad/run.sh 1.1.4 generated/freecad/drawings.py
# For a diagnostic subset, append: --only S01a S02a S03a P01a A02a
```

A subset run refreshes those entries in the drawing manifest and preserves the
other sheets. Only workbenches needed by the selected models are loaded.

The generator uses TechDraw's headless hidden-line projection, builds an SVG
sheet, and converts it with CairoSVG/Pillow. No model is recomputed or saved;
source hashes are checked after rendering. All source dependencies and models
must remain beside their manifest, including assembly-linked parts. Copy
`drawings/` back with rsync. Nothing is written to the build host's live deploy checkout.

`recipes.html` links PDFs and PNGs. Its drawing links are absolute public URLs
so Chrome's printed PDF does not contain build-host-local `file://` links. The portal
extracts those links separately from recipe instructions, serves `/drawings/*`,
and copies this directory into each release through `install_content`.

Rebuild the booklet with the README's Chrome command (under SSH on the build host,
`--no-documents-portal` may be needed as an extra `flatpak run` option). The
portal's `/booklet.pdf` serves `cad-fixture-recipes-v1.53.pdf`; no separate booklet
source exists. This change adds references without changing recipe revisions.

CAM reference parts use native Pad, Pocket, Hole, and Fillet features. To add
M01a and M07a to the 1.1.4 model manifest and render their sheets, run:

```sh
generated/freecad/run.sh 1.1.4 generated/freecad/cam.py
generated/freecad/run.sh 1.1.4 generated/freecad/drawings.py --only M01a M07a
```

The part generator checks both volumes against analytic expressions, including
the dome corners where two top-edge fillets meet. CAM setups, tools, and
operations remain in the Fusion files and are checked by hand.

## Volunteer drawings

`volunteer/` holds recipe drawings that volunteers made themselves (not generated).
`portal/recipe-drawings.json` lists each one (recipe file, PDF, the credit handle the
volunteer posted under, and the program it was made in); the portal links a listed
drawing as "Volunteer drawing" next to that recipe file and serves only listed files.
Check each PDF with `inflate_scan.py` and strip author metadata before adding it.
