# Solid Edge Fixture Builder

Generated script: [build_solidedge.ps1](https://fixtures.dutchmancad.xyz/builders/solidedge/build_solidedge.ps1).

The generated Windows PowerShell script builds native ordered parts, sheet metal and assemblies, saves native/STEP pairs, and writes `results.json` after every recipe. The source is `builders/gen/emit_solidedge.py`; regenerate with `python3 builders/gen/generate.py`. Do not edit the distribution script.

Use Windows PowerShell 5.1, .NET Framework 4.x, and a running Solid Edge 2026 instance in the same interactive user session:

```powershell
powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File .\build_solidedge.ps1 -OutputFolder C:\Users\Public\FixtureOut
```

Every run writes to a new folder `build_solidedge-SolidEdge-<builder version>` inside the parent folder you pass as `-OutputFolder` (do not create the run folder yourself; the builder picks it); if that name (or its `.zip`) exists it takes the first free `-2`, `-3`, and so on. Nothing existing is deleted, emptied or overwritten. The full chosen path is the first line of `FixtureBuilder.log`, the `output` field of every `results.json` row, and the line `Output folder:` printed at the end next to the zip path. Only documents it creates are closed; Solid Edge stays running, and DisplayAlerts is restored. Run one builder/probe at a time.

The verification workflow keeps native files, STEP files and ZIPs local and private. Do not upload or distribute those CAD artifacts. Only redacted results and diagnostic logs leave the CAD machine.

`ok` requires the numeric answer-key checks to pass before the final save. `fail` records a measured-versus-expected mismatch; `failed` records an application or lifecycle error. Both clear the result's file list and remove the builder's incomplete pair. `not_scripted` includes an explicit reason. Results include measured volume in mm³, exact bounds in mm, body/face/edge counts, sheet settings and flat sizes where applicable. Null answer-key values are unchecked; hints are explanatory rather than acceptance targets.

Volumes are read at the kernel's full requested accuracy (`Body.ComputePhysicalProperties` with accuracy 1.0). The plain `Body.Volume` property runs at a reduced default accuracy and is off by up to 0.2 percent on oblique curved geometry; the P14 corner sweep read 300.25 there against 299.43 at full accuracy.

After both files are saved and the build document is closed, each saved native file and the STEP are reopened (the STEP through an installed metric template) and compared with the pre-save measurement: volume, bounds and, for the native file, face count; assemblies compare relationship counts and require at least the recorded occurrence count (a suppressed occurrence is stored in the file but not counted by the live session). A mismatch is `failed` and removes the pair. Results keep the reopened measurements under `readback`.

Acceptance uses the existing fixture tolerances: 0.01 mm for lengths and 1e-4 relative volume. It does not adjust them to observed CAD output. Sheet-rule values and flat dimensions are checked. Twins marked `differs_from`, and chamfer flips whose equal volumes are intentional, are checked against earlier successful native measurements using bounds, volume, face count and a vertex-coordinate fingerprint. Run those bases before their twins.

Assemblies use native ground, planar, angular, axial and tangent relationships. Their gate checks solved status, detailed status, two geometry references and occurrence owners, offsets/angles/orientation, and component/relationship counts. Suppression uses suppression variables; model states use assembly family members; view representations use configurations. Assembly files are privately saved before operations that require a named document.

Sheet-metal edge flanges (S02 and the corner pairs of S03) are built with Solid Edge's multi-edge flange command, even for one edge. On a real Solid Edge 2026 install the single-edge flange command, in ordered sheet-metal mode, makes a feature that reports failure and adds no geometry, so the builder no longer uses it. The multi-edge command takes the flange side (the upward side is the one that rises along +Z), the length, the angle, and for a partial flange a centred extent plus the width; bend radius and neutral factor come from the part's sheet-metal rules, which the recipe sets first. A flange that adds no volume, or does not grow in the requested direction, still fails its recipe. Two points are not yet confirmed on a real install: flanges that are not centred on the edge (S02f, S02g), where the builder still moves the flange to its offsets afterwards and fails the recipe if the measured extent is wrong, and the downward flange side. Bend deduction at 45 and 30 degrees is known to fail in Solid Edge itself (60 and 120 work, and neutral factor works at 45), so recipes that need it will report that failure honestly.

Common recipes (families X, E and D) are shared with the other programs, so their definitions live in those programs' spec files, not in `builders/spec/recipes/solidedge.json`. The Solid Edge selection is a capability table in `builders/gen/emit_solidedge.py` (`COMMON_RECIPES`: recipe id to the spec that defines it) with a second table (`NOT_EXPRESSIBLE`) of designs Solid Edge cannot make exactly, each with a plain reason that becomes the `not_scripted` text. The builder emits every design of a listed recipe in the order P, S, A, X, E, D and carries the answer keys over unchanged. Added by this table: X (18 of 39 designs scripted), E (5 of 16) and D (2 of 20).

What Solid Edge cannot express exactly, and why:

- Region picks. Solid Edge extrudes every closed region of the profile it is given; it has no call to take only some regions of one sketch. Not scripted: X01c, X02b, X02c, X03a to X03c, X05a, X05b, X07b. Picks that together take every region (X01a, X01b, X02a) are the same as extruding the whole profile and are scripted; the order the regions were clicked in leaves no trace in the part.
- Projected-edge profile closure (X04a, X04b), a smooth closed interpolation spline (X09a), the coil with its sizing types, taper and spiral (X10a to X10g), flipping one pattern direction (X12b, X12c), splitting or trimming a solid or its face (E03a to E03e), a second separate solid body from an overlapping extrusion (E02a), an intersect extrusion (E02d), two independent extrusion distances (E01c), a tapered extrusion (E01f), and a base feature that runs to or between planes (E01d, E01e, which Solid Edge only offers for later features).
- Drawings (D01 to D03, D05, D07 to D09) need a Draft document with sheets and views. Their calls have not been checked on an installed Solid Edge, so they are reported as not scripted until a probe has confirmed them; D04a and D06a, the parts those drawings are made from, are scripted.

Equivalent constructions the builder uses: a sketch fillet on the corner of a rectangle is built as the trimmed lines plus a tangent arc (the same sketch outline), and a three-point arc is placed by its centre, start and end, counter-clockwise, whichever way it was drawn. Several closed loops in one sketch (two rectangles, or a circle inside a rectangle) and construction lines use the plain closed-profile check; a single connected chain of lines and arcs keeps the single-chain check.

Before each save, identifiable file-property fields are blanked. Native CAD files can also contain application-maintained identity data outside those properties; keeping the CAD artifacts private is part of this workflow. Errors redact local user/machine names and personal paths.

The recording mock checks dispatch, typed arguments, acceptance and failure lifecycle. Its limited analytic geometry is independent of the answer key; other shapes are stand-ins. Mock coverage means implemented dispatch, not real CAD validation. The running real-install report is kept outside the repository by the operator. See [the API audit](solidedge-api.md) for the installed-library facts and [coverage](../COVERAGE.md) for current implementation coverage.
