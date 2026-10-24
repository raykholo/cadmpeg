These CC0-1.0 fixtures were made in FreeCAD from the P-series recipes in
[the booklet](../recipes.html), version 1.23. Each version directory contains
30 native `.FCStd` parts and a schema-1 `manifest.json`. The sets target FreeCAD
0.21.2, 1.0.2, and 1.1.4. P14a and P14b are omitted because Sketcher has no
3D polyline sketch equivalent that preserves the requested feature history.
The generator, runner, verifier, and generated files are dedicated to CC0.

Run from the repository root:

```sh
generated/freecad/run.sh 0.21.2 generated/freecad/gen.py
generated/freecad/run.sh 1.0.2 generated/freecad/gen.py
generated/freecad/run.sh 1.1.4 generated/freecad/gen.py
```

The runner selects the read-only distribution in
`~/.local/share/freecad-runners/<version>/squashfs-root/usr/bin/freecadcmd`.
Set `FREECAD_RUNNERS` to override that distribution directory. A fresh temporary
HOME and XDG directories live under `generated/.tmp/` and are removed at exit.
Execution uses `nice`, one computation thread, software rendering, offscreen Qt,
and hidden documents. Native view providers persist P15's appearance without
creating document 3D views. The bootstrap flushes output and exits explicitly
after saving to avoid offscreen Qt/Coin shutdown problems. No display or GPU is
required. The runner returns nonzero for script exceptions or process failures.
Additional script arguments are passed in `sys.argv`.

Each model uses a native PartDesign Body, dimensioned sketches, and native
features. There are no static solid replacements. Every twin reopens its saved
`a` before changing the recipe input and recomputing. P07's pattern length is
an expression of its occurrence count, preserving 10 mm spacing when only the
count changes. In 0.21.2 and 1.0.2, two LinearPattern transformations belong to a
MultiTransform; in 1.1.4, a single LinearPattern has two directions. P06 uses
Thickness for the shell. Holes use Hole rather than Pocket. P10 uses a tangent,
dimensioned R10 path and a profile on YZ, normal to the initial +X segment.
P11 uses FreeCAD's default non-ruled square-to-circle AdditiveLoft. P12 uses a
Spreadsheet alias, and P11 and P13 use attached offset datum planes.

The generator reopens every saved file, recomputes it, measures its geometry,
and checks all applicable `expect.json` values. A failed check makes the run
fail after reporting all misses. Bounding boxes use exact geometry with display
triangulation removed from a copy. Volume tolerance is relative to the answer
key; lengths are in millimetres, and volumes are in cubic millimetres. P11 has
only a bounding-box expectation. Null answer-key values are not checked.

To verify the saved sets, including native face colours, twin tree structure,
spreadsheet propagation, and pattern edits, run the verifier with each version:

```sh
generated/freecad/run.sh 0.21.2 generated/freecad/verify.py
generated/freecad/run.sh 1.0.2 generated/freecad/verify.py
generated/freecad/run.sh 1.1.4 generated/freecad/verify.py
```

The verifier edits only documents in memory. Rerunning the generator produces
an identical manifest for the same FreeCAD version. Native file metadata and
ZIP timestamps can change.

Manifest fields follow [the example](manifest-example.json), without assembly
fields:

- `schema`, `set`, `booklet`, and `license` identify the format, versioned set,
  source booklet, and dedication.
- `freecad.version`, `freecad.build`, and `freecad.addons.SheetMetal` record the
  release, all `App.Version()` strings joined by spaces, and the absent add-on
  (`null`). No add-ons are required.
- `tolerance.length_mm`, `tolerance.volume_rel`, and `tolerance.angle_deg` record
  the prescribed tolerances. The P-series answer key has no angle expectations.
- `fixtures` contains `id`, `recipe`, `variant`, `file`, `kind`, `twin_of`,
  `change`, `expected`, `measured`, and `check`. Base fixtures have `null` for
  `twin_of` and `change`; twin changes are the booklet's plain text.
- `expected.volume_mm3`, `expected.bbox_mm`, and `expected.flat_mm` reproduce
  answer-key values or `null`. Bounding boxes are `[minimum, maximum]` XYZ
  coordinates; individual null coordinates are unchecked. The example schema
  has no `size` field, so answer-key size checks run directly against measured
  extents. P-series parts have no flat patterns.
- `measured.solids`, `volume_mm3`, `bbox_mm`, `faces`, `edges`, and `vertices`
  describe the saved Body shape. Floating measurements are rounded to eight
  decimal places after calculation.
- `measured.features` lists native feature `kind`, `name`, and `label` in the
  Body's stored group order, including nested pattern transformations.
- `measured.sketches` lists `name`, attached `support`, `geometry` count,
  `constraints` count, solver `dof`, and constraint counts `by_type`. Every
  sketch must have zero degrees of freedom. Face supports include the face name.
- `measured.parameters` lists `name`, numeric `value`, and `unit` for P12's
  `plate_w`; it is empty for other parts.
- `check` is `pass` or `fail`. `not_made` lists omitted `recipe` and `reason`.

The implementation uses FreeCAD's public scripting API and runtime property
introspection. Reference documentation includes
[Sketcher scripting](https://github.com/FreeCAD/FreeCAD-documentation/blob/main/wiki/Sketcher_scripting.md),
[Hole](https://github.com/FreeCAD/FreeCAD-documentation/blob/main/wiki/PartDesign_Hole.md),
[LinearPattern](https://github.com/FreeCAD/FreeCAD-documentation/blob/main/wiki/PartDesign_LinearPattern.md),
and [MultiTransform](https://github.com/FreeCAD/FreeCAD-documentation/blob/main/wiki/PartDesign_MultiTransform.md).
No FreeCAD source code was read, copied, or vendored.
