These CC0-1.0 fixtures were made in FreeCAD from the P, A, S, portable F, and
FreeCAD-only N recipes in [the booklet](../recipes.html), version 1.30, with the
two CAM reference parts from version 1.53 added to 1.1.4. The 1.1.4 set also has
the X02 to X14, E01, E03 and W01 recipes and the F recipes that FreeCAD can make
beyond the portable ones (F19, F20d, F22, F23, F28, F29, F30, F32 to F35, F37),
and N36c; see "X, E, W and more F recipes" below. Each version
directory contains native `.FCStd` documents and a schema-1 `manifest.json`. The
generator, runner, verifier, and generated files are dedicated to CC0. The manifests list
every supported fixture and give reasons for every omitted recipe or twin.

| FreeCAD | P parts | F parts | S parts | A assemblies | N parts | X, E, W parts | CAM parts | Total |
| --- | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: |
| 0.21.2 | 30 | 45 | 30 | 0 | 61 | 0 | 0 | 166 |
| 1.0.2 | 30 | 45 | 30 | 16 | 61 | 0 | 0 | 182 |
| 1.1.4 | 30 | 79 | 30 | 16 | 62 | 52 | 2 | 271 |

Run from the repository root:

```sh
generated/freecad/run.sh 0.21.2 generated/freecad/gen.py
generated/freecad/run.sh 1.0.2 generated/freecad/gen.py
generated/freecad/run.sh 1.1.4 generated/freecad/gen.py
```

The runner selects the read-only distribution at
`~/.local/share/freecad-runners/<version>/squashfs-root/usr/bin/freecadcmd`.
`FREECAD_RUNNERS` overrides the distribution root. HOME and all XDG directories
are isolated under `generated/.tmp/`, with temporary profiles removed at exit.
Execution uses `nice`, one computation thread, software rendering, offscreen Qt,
and hidden documents. Geometry runs in command-line mode; native view providers
are initialized for appearance and assembly documents. No display or GPU is
required. The bootstrap flushes output and exits explicitly to avoid offscreen
Qt/Coin teardown problems. Exceptions and worker timeouts return nonzero.

The driver starts a fresh FreeCAD process for each recipe family, collecting
all failures before returning. Existing P files are reopened, recomputed, and
checked, without resaving. Their original bytes are preserved. Other families
are regenerated; twins reopen their saved base and change the recipe input.
Explicit booklet dependencies, such as F04e from F04c and S13d from S13c, are
recorded in `twin_of`. An individual family can be rerun for diagnosis:

```sh
generated/freecad/run.sh 1.1.4 generated/freecad/gen.py --only-family A05 --result generated/.tmp/A05.json
```

A family run writes its partial manifest to `--result`; rerun the full generator
to refresh the set manifest.

P parts retain their original constrained sketches, native PartDesign history,
spreadsheet expressions, datum planes, and face colours. P14 remains omitted:
planar Sketcher cannot preserve its 3D sketch history. P07 uses a MultiTransform
on older releases and a two-direction LinearPattern on 1.1.4.

Assemblies use the built-in Assembly workbench in 1.0.2 and 1.1.4. External
`App::Link` objects reference P files beside the assembly using relative
filenames. Keep each set together when moving it. Native grounded objects and
joints are solved before saving and after reopening. Mate and Flush map to
native Distance joints; Insert maps to Revolute with circular-edge references;
cylinder-to-plane Tangent maps to Distance with face references. A04 uses the
native Angle joint. Part-local joint coordinate systems identify the exact
selected geometry without interactive snapping. A01 includes grounding and
visibility variants, and A10 uses link material overrides. Component suppression,
component patterns, model states, and saved view representations are omitted.
FreeCAD 0.21.2 has no built-in Assembly workbench, so its entire A series is
listed in `not_made`. The A recipes contain no separate Fixed or Slider case.

Sheet metal requires the local, read-only add-on at
`~/.local/share/freecad-runners/addons/SheetMetal` (under `FREECAD_RUNNERS` when
overridden). Nothing is downloaded. The supplied version used for these sets is
0.8.26, which runs headlessly on all three releases. The runner registers a
symlink in the isolated profile so native proxies can restore safely. The
manifest records the package version in `freecad.addons.SheetMetal`. When absent,
the generator records `null` and the exact omission reason
`SheetMetal add-on not installed`; installing it at that path enables S on the
next full run.

S parts use native SheetMetal proxy features, with a constrained Pad as the
closed base plate and a Spreadsheet holding sheet rules. S03 uses the native
corner-relief tool; its Tear variant is omitted. S04's implicit hem extent and
S10's separate-face Bend lack direct equivalents and are omitted. S08 uses the
native open-contour base with thickness on the outside. S11 records unfolded and
refolded states through the native bend's `unfold` property. S05 and S13d retain
the folded Body tip and a hidden native `FlatPattern`; the original tip is linked
by `Body.FoldedTip`. Flat extents are checked from that feature. The legacy native
unfolder is available headlessly without optional graph libraries.

Portable F models include native Hole extents, Helix, additive primitives,
Revolution, datum planes, coordinate systems, Pad extents, and planar emboss or
deboss. F13's one handedness input also drives the normal section plane. F14 uses
a linked datum-point adapter where an older Sketcher does not expose a point as
a vertex. F16 keeps references between bodies through a SubShapeBinder. F18
uses native PartDesign coordinate systems for joint origins. F21 uses Pad or
Pocket for planar emboss or deboss. F24 uses the native whole-shape LinearPattern
with compound bodies enabled on 1.1.4. Fusion component motion and cosmetic threads
are omitted, along with unsupported feature extents. Base Feature edits, Align/Move,
face patterns, component visibility and the other 1.1.4 additions are described below. Version-specific reasons are in each manifest.

## X, E, W and more F recipes (1.1.4 only)

These recipes are made for FreeCAD 1.1.4 only: the 0.21.2 and 1.0.2 sets were not
regenerated, and a full run there lists each as not made for 1.1.4 only. Their code is in [`freecad/more.py`](freecad/more.py) (X, E, W),
[`freecad/more_f.py`](freecad/more_f.py) (F) and
[`freecad/more_common.py`](freecad/more_common.py) (shared sketch helpers). Run one
family into the existing set, leaving every other file and manifest row as it is:

```sh
generated/freecad/run.sh 1.1.4 generated/freecad/gen.py --add --only-family X10
generated/freecad/run.sh 1.1.4 generated/freecad/gen.py --add --only-family F20 --only-variant d
```

A full `gen.py` run makes them too. Where `expect.json` has no value (X10 to X14,
F30, F32 to F35, F37, and the solid and visible-body counts) the expected volume,
bounds and counts are derived from the recipe text in `more.py` and `more_f.py`,
with the formula beside each. A fixture is `pass` only when the saved file,
reopened, matches them.

How FreeCAD makes what it has no direct feature for (each is also written in the
fixture's `note` in the manifest where the history differs from the booklet):

- A region of a sketch (X02, X03, X05, F29, F33, F34) is chosen with the Pad's or
  Pocket's Profile sub-elements, which name the sketch edges to take. X03's overlap
  square and F33's strips are drawn again in a second sketch, because overlapping
  rectangles are not one profile and edges that meet three at a point cannot be
  picked.
- Split (E03) is the Part workbench: Slice for Split Solid, Cut by a half-space for
  Trim Solid, a stored face split for E03d (Part has no feature that splits one
  face), and a Part Extrusion surface as the tool for E03e.
- Helix and coil (X10, W01) are PartDesign's AdditiveHelix; W01's tube sits on a
  circle perpendicular to the helix start. The flat spirals (X10f, W01f) are a Part
  spiral swept with the circle. W01g uses the helix taper angle. W01h (a pitch that
  changes between two regions) has no FreeCAD helix and is not made.
- F19's base feature is a Part box set as the Body's BaseFeature. F20d has no Thin
  Extrude mode in Pad, so its wall is a ring sketch driven by a thickness cell.
  F23 repeats the Pocket that cut the hole. F22's Align and Move/Copy set the
  second Body's Placement. F28, F30 and F37 use App::Part components; F30 links one
  L-part Body into both owners; F37g consumes the box's Body as the Combine tool.
- N36c locks the circle center with a DistanceX and a DistanceY, which is what the
  sketch editor's Lock does, and dimensions the radius; the Sketcher.Constraint
  constructor has no Lock type.
- Not made: F21c (FreeCAD's text needs a font, whose outlines carry its license).

To verify all saved fixtures, run:

```sh
generated/freecad/run.sh 0.21.2 generated/freecad/verify.py
generated/freecad/run.sh 1.0.2 generated/freecad/verify.py
generated/freecad/run.sh 1.1.4 generated/freecad/verify.py
```

The verifier checks saved geometry, solver degrees of freedom, native feature
history, sheet rules, flat patterns, colours, and parameter propagation. It
perturbs constrained assembly placements and solves again, then copies assemblies
and their dependencies to a temporary folder with spaces and verifies relative
links after relocation. Edits stay in memory, and relocation copies stay under
`generated/.tmp/`. P bytes are also compared with the merged Git baseline.

All applicable `expect.json` values are checked after saving and reopening.
Null values are unchecked; manual answer-key cases receive structural and
recipe-specific checks. A missed value fails the run. Geometry bounds exclude
display triangulation; analytic sheet-edge extrema avoid kernel tolerance
padding. Volume tolerance is relative, length is in millimetres, and angle is
in degrees. Same-version reruns produce identical manifests; newly generated
native document metadata and ZIP timestamps can change.

Manifest fields follow [the example](manifest-example.json), with the agreed
assembly measurement and limit additions:

- `schema`, `set`, `booklet`, and `license` identify the format, versioned set,
  source booklet, and dedication.
- `freecad.version`, `freecad.build`, and `freecad.addons.SheetMetal` record the
  release, all `App.Version()` strings joined with spaces, and the add-on version
  or `null`.
- `tolerance.length_mm`, `tolerance.volume_rel`, and `tolerance.angle_deg` record
  the acceptance tolerances.
- Each fixture has `id`, `recipe`, `variant`, `file`, `kind`, `twin_of`, `change`,
  `expected`, `measured`, and `check`. Base fixtures have null parent and change;
  twin changes preserve the booklet's plain text.
- Part `expected` has `volume_mm3`, `bbox_mm`, and `flat_mm`, including nulls.
  N-series `expected` also has recipe-derived `solids` and `visible_bodies`.
  Assembly `expected` has `bbox_mm`, plus `volume_mm3` if provided in the key.
  Bounds are `[minimum, maximum]` XYZ coordinates. Individual null coordinates
  are unchecked. Answer-key `size` checks use measured extents directly.
- Part `measured` has `solids`, `volume_mm3`, `bbox_mm`, `faces`, `edges`,
  `vertices`, `features`, `sketches`, and `parameters`. F16b/c aggregate two
  Bodies; F24 contains three native patterned solids. Measurements are rounded
  to eight decimal places.
- N-series `measured` also has `area_mm2` (total surface area of counted
  solids), `visible_bodies`, and `bodies` in document order. Each body or link
  instance lists `name`, `label`, `type`, `visible`, and `volume_mm3`; global
  placement is applied. Hidden Bodies still count in geometry; visibility uses
  the object and its enclosing groups and Parts. Binders and helpers are excluded.
  Solid and visible-body counts are checked against `expected` after reopening;
  area is measured only, with no expected value.
- `features` lists native `kind`, `name`, and `label` in Body group order,
  including nested transformations. `sketches` lists `name`, attached `support`,
  `geometry` count, `constraints` count, solver `dof`, and counts `by_type`.
  Every sketch has zero degrees of freedom.
- `parameters` lists `name`, numeric `value`, and `unit` for the recorded
  `plate_w` and helix spreadsheet inputs; dimensionless inputs use an empty unit
  string. Sheet rules remain in each native document's `SheetRules` spreadsheet.
- Assembly `parts` lists link `name`, relative `file`, `placement` with `base`
  and `rotation_deg_axis`, and the added `measured` object containing
  `volume_mm3` and global `bbox_mm` after solving. Assembly `measured` contains
  total `volume_mm3` and overall `bbox_mm`, including hidden components.
- Assembly `joints` lists `kind` and `parts`; nongrounded joints also have
  `references`, `offset_mm`, and `limits`. Limits are null when disabled, or
  `{"min": number, "max": number, "unit": "deg"|"mm"}`. Native joint properties
  retain angles and other joint inputs in the document.
- `check` is `pass` or `fail`. `not_made` lists `recipe` and a one-line `reason`;
  a series or recipe entry covers all its variants, and a full ID covers one.

The implementation uses public scripting APIs and runtime property introspection.
Reference documentation includes
[Sketcher scripting](https://github.com/FreeCAD/FreeCAD-documentation/blob/main/wiki/Sketcher_scripting.md),
[Hole](https://github.com/FreeCAD/FreeCAD-documentation/blob/main/wiki/PartDesign_Hole.md),
[LinearPattern](https://github.com/FreeCAD/FreeCAD-documentation/blob/main/wiki/PartDesign_LinearPattern.md),
and [MultiTransform](https://github.com/FreeCAD/FreeCAD-documentation/blob/main/wiki/PartDesign_MultiTransform.md).
No FreeCAD implementation code is copied or vendored.

Reference drawing sheets for the 1.1.4 set are generated by
[`freecad/drawings.py`](freecad/drawings.py). See [`../drawings/README.md`](../drawings/README.md)
for regeneration, scope, dimension conventions, and omission reporting.

CAM reference parts use native Pad, Pocket, Hole, and Fillet features. To add
M01a and M07a to the 1.1.4 model manifest and render their sheets, run:

```sh
generated/freecad/run.sh 1.1.4 generated/freecad/cam.py
generated/freecad/run.sh 1.1.4 generated/freecad/drawings.py --only M01a M07a
```

The part generator checks both volumes against analytic expressions, including
the dome corners where two top-edge fillets meet. CAM setups, tools, and
operations remain in the Fusion files and are checked by hand.
