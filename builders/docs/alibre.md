# Alibre Design Fixture Builder

Generated script: [build_alibre.ps1](https://fixtures.dutchmancad.xyz/builders/alibre/build_alibre.ps1).

The script builds the part and assembly recipes it can express exactly, saves each as `<id>.AD_PRT` or `<id>.AD_ASM` with `<id>.step` (AP214) next to it, checks volume and bounding box (parts) or the solved placement (assemblies) against the answer key before saving, and writes `results.json` and `FixtureBuilder.log`. The source is `builders/gen/emit_alibre.py` and `builders/gen/alibre_runtime.ps1`; regenerate with `python3 builders/gen/generate.py`. Do not edit the distribution script.

Run it with Windows PowerShell 5.1 on a PC with Alibre Design installed and licensed (measured on Alibre Design Expert 28.1.1; Alibre does not have to be running):

```powershell
powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File .\build_alibre.ps1 -OutputFolder C:\Users\Public\AlibreOut\run1
```

The output folder must not exist or must be empty; nothing existing is deleted or overwritten.

## It never touches an Alibre window you have open

Alibre's API (`AlibreX.AutomationHook`, Program\AlibreX.dll) loads Alibre's own engine into the calling process in standalone mode. The script starts that engine inside its own PowerShell process (the process id is written to `FixtureBuilder.log`), builds in documents it creates itself, closes only those, and ends. It does not attach to a running Alibre, does not send it any call, and does not change any Alibre option. The log ends with the number of Alibre windows before and after, which must match. A second licence seat is not asked for: it ran next to an open Alibre on the same single licence.

Alibre registers its COM helpers (the D-Cubed constraint solver among them) only in the manifest of its own `Alibre Design.exe`, so the script activates that manifest for its thread (CreateActCtx on the exe, no registry change). Without that, the first part fails with a null-reference inside the constraint solver.

## What is scripted

Forty-four designs, every one measured on a real install (Alibre Design Expert 28.1.1) against its answer key: volume to 1e-4 relative and bounding box to 0.01 mm where the key has them.

- Parts (27): P01a, P01b, P02a, P02b, P03a, P03b (counterbore), P04a to P04e (constant and variable fillets), P05a to P05f (chamfers, two distances and distance-angle), P10a, P10b (sweep along a line-arc-line path), P11a, P11b (loft), P13a, P13b, P14a, P14b (sweep along a 3D sketch), P15a (part colour), P16a. Lengths are metres in the API; the script converts from the recipes' millimetres.
- Assemblies (17): A01a to A01e (place, ground, hide, suppress), A02a, A02b (mate), A03a, A03b (flush), A04a, A04b (angle), A05a, A05b (insert), A06a, A06b (tangent), A10a, A10b (component colour). The key of an assembly has no volume, so the script solves the constraints and then checks the resulting placement itself: the gap of a mate or flush, the angle, the common axis of an insert, the distance of the pin's axis from the face for a tangent, and the grounded, hidden, suppressed and colour flags are read back. A placement check that fails makes the design `failed`; nothing is saved.

The calls used are in `builders/mock/alibre_com.py` (`SIGNATURES`), with their argument counts as read from the installed library; the tests count the arguments of every call in the script against that table.

Facts measured on Alibre Design 28.1.1:

- The sketch axes of the ZX plane are world X and minus world Z, so P02's rectangle at z 0 to 40 is sketched at v = minus z.
- `PhysicalProperties(AD_VERY_HIGH).Volume` is in m3 and `GetExtents` returns the part's bounding box in metres. For a loft those extents are the control hull of the spline faces (0.37 mm too wide on P11a), so a loft's box is taken from its edges: the end points of every edge, plus the extents of circular edges.
- `ExportAP214` appends `.stp` to the name it is given; the script renames the file to `<id>.step`.
- Part sessions must be reached by index (`Faces.Item(i)`); enumerating the collections with `foreach` returns objects without geometry.
- Counterbore: `AddCounterBoredHole(sketch, depth, dia, counterbore depth, counterbore dia, ...)`. Its through-all form fails inside Alibre with a null reference for every argument form tried, so P03b is cut to a depth equal to the part's thickness, which removes the same material (the volume matches to 1e-4).
- Variable fillet: `AddVariableRadiusFilletFeature` takes two arrays, one start and one end radius per edge, the start at the edge's start vertex. The key has no volume, so the script checks the end that carries the larger radius from the centre of gravity.
- Chamfer: of `AddEdgeChamferFeature(.., 0, d1, d2, ..)` the first distance runs on the side face and the second on the top face; the angle form takes the distance on the side face and the angle to it. Flipped recipes swap the two legs. The key's volume is the same for both orientations.
- Sweep and loft take sketches (2D or 3D) as paths and profiles; a path is the whole sketch, not its figures.
- Colour: `IADPartSession.Color` is 0xRRGGBB and reaches every feature's `FaceColor`. A component colour is `IADOccurrence.Color`.
- Assemblies: `Occurrences.Add` takes a saved part file, so the parts are saved first and the assembly references them in the output folder; keep the folder together. A mate with offset d puts the faces d apart (away along their normals); Align with its flag set puts a positive offset along the common outward normal. The angle argument is in radians. Alibre refuses an edge or a cylinder as a Mate target, so an Insert is a Mate of the two end faces followed by an Align of the two cylinders (the plane Mate has to come first; a cylinder Align first leaves the pin where it was). A tangent between a cylinder and a plane leaves the pin free to turn about its axis; the axis ends up parallel to the face at one radius.
- Off to the side means 60 mm along +X; each constraint's solved placement is in `results.json` (`placements`).

## What is not scripted, and why

Every other design appears in `results.json` as `not_scripted` with its reason, and the same reason is in `COVERAGE.md`.

- P06a, P06b, shell: `AddShellFeature` was probed; a null multi-thickness collector fails, and listing the face gives a negative or wrong volume.
- P07a, P07b, P08a, P08b: the API has no pattern call.
- P09a, P09b: the API has no mirror-feature call.
- P12a, P12b: equations work (a user parameter, a sketch dimension and an extrude depth can carry one), but the geometry that follows an equation is 100 times the equation value with every unit label, so the model comes out 100 times too big; only a plain value assignment is right.
- P15b: a face colour cannot be set (`IADFace.Color` is read-only); only the part and a whole feature can be coloured.
- S01a to S13d, all 36 sheet-metal recipes: Alibre can create a sheet-metal part (`CreateEmptyPartEx(name, true, ...)`, saved as `.AD_SMP`) but the API has no call that makes a base flange, edge flange, hem, corner relief or flat pattern, and an extrude in a sheet-metal part is a plain extrusion with no thickness or K-factor.
- A07a, A07b: no component-pattern call.
- A08a, A08b: configurations exist, but a component's suppression is not stored per configuration.
- A09a, A09b: the booklet leaves A09 out for Alibre Design.

## Privacy

Before each save the part number and description are blanked. The `.AD_PRT` file is an OLE compound file; its `VERSION` stream records the folder it was saved in and two GUIDs (the volume and the document), and `PROP_DATA` records the save time. The STEP header has blank author and organization. Keep the CAD files private; share results only.
