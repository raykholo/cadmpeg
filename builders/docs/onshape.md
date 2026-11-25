# Onshape Fixture Builder

Generated script: [build_onshape.py](https://fixtures.dutchmancad.xyz/builders/onshape/build_onshape.py).

The generated Python 3 script builds the recipes as native Onshape Part Studio features (sketches, extrude, revolve, hole, fillet, chamfer, shell, loft, sweep, patterns, mirror, split, helix, variables, sheet metal) through the Onshape REST API, with your own API keys. The source is `builders/gen/emit_onshape.py` and `builders/gen/onshape_runtime.py`; regenerate with `python3 builders/gen/generate.py`. Do not edit the distribution script.

```sh
export ONSHAPE_ACCESS_KEY=...   # Onshape: My account, Developer, API keys
export ONSHAPE_SECRET_KEY=...
python3 build_onshape.py ./onshape-fixtures --only P01a P04a --max-calls 40
```

Each run creates ONE new Onshape document with `isPublic: false` and one Part Studio per design. It stops before adding any feature if Onshape reports the new document as public; on a plan whose documents are always public, nothing is built. It never edits or deletes an existing document.

Every run writes to a new folder `build_onshape-Onshape-<builder version>` inside the output folder; if that name exists it takes the first free `-2`, `-3`, and so on. Nothing existing is deleted or overwritten. The folder holds `results.json`, `run.log` (first line: the full folder path) and `trace.json` (each added feature and Onshape's regeneration status).

API calls are counted per year on every Onshape plan (2,500 on Free and Standard). The builder counts its own calls, records `build_calls` on each `results.json` row, and stops at `--max-calls` (default 60). A design costs one call to create its Part Studio (none for the first), one per feature, one FeatureScript evaluation before each feature that selects existing geometry (faces, edges, sketch points, bodies), and one measurement.

A revolve about a world axis turns the profile about a construction line that the profile sketch draws on that axis, as a UI user draws a centreline; Onshape has no default axes to select.

Every feature's parameter ids, kinds and enum values are checked by the tests against Onshape's own featurespecs response (`builders/tests/onshape_featurespecs.json`). The builder posts these features:

- Offset sketch planes (`{base, offset}`, or a normal with a non-zero origin) first get an Offset `cPlane` (`cplaneType`, `entities`, `offset`, `oppositeDirection`); the sketch frame is read back from the created plane.
- Sketches: arcs are stored as counter-clockwise circle segments with coincident constraints at shared ends; `construction` becomes `isConstruction`, and a revolve or coil reuses a construction line that lies on its axis; a sketch fillet on a rectangle corner is drawn as trimmed lines plus an arc; a projected edge is drawn as the closing line of its chain.
- `extrude`: `endBound` (BLIND, THROUGH_ALL, UP_TO_SURFACE with `endBoundEntityFace`), `symmetric`, a second direction (`hasSecondDirection`, `secondDirectionBound`, `secondDirectionDepth`), a start plane (`startOffset`, `startOffsetBound` ENTITY, `startOffsetEntity`), a draft (`hasDraft`, `draftAngle`, `draftPullDirection`; the answer key decides if the sign is right), a symmetric surface extrude for a split tool, and picked sketch regions. `revolve` is `fullRevolve`, or `fullRevolve` false with `endBound` BLIND and `angle`, plus `oppositeDirection`.
- `shell`, `loft` (`sheetProfilesArray` of `sheetProfileEntities`), `sweep` (`profiles`, `path`; a 3D path is one planar sketch per line), `fillet` (also variable: `isVariable` with a `vertexSettings` array), `chamfer` (also OFFSET_ANGLE).
- Feature patterns and mirrors: `linearPattern`, `circularPattern` and `mirror` with `patternType` FEATURE and an `instanceFunction` feature list. A linear direction is a default plane (its normal), a circular axis is the circular edge that lies on the axis, and a mirror plane is a default or offset plane.
- `splitPart` (split solid, trim with `keepBothSides` and `keepFront`, split face), `helix` plus `sweep` for a coil, and `assignVariable` for a user parameter; `#name` expressions in a dimension or depth refer to it.
- Sheet metal: the sketch is extruded to the thickness and converted with `sheetMetalStart` (CONVERT, thickness, radius, K factor, corner relief rule), then `sheetMetalFlange`, `sheetMetalHem` and `sheetMetalCornerBreak`.

Onshape's offset-and-angle chamfer and its flange name no reference face or direction. The builder measures (the reference face area, the model's bounding box) and deletes and rebuilds the feature flipped when the first try went the other way.

Not scripted, each with its reason in `results.json`: appearances (not features), a spline sketch entity, a flat spiral coil, the flat pattern (Refold needs the unfolded faces), part-width flanges and bend or corner reliefs that differ from the model's rule, and assemblies (an Assembly element with its own endpoints).

**Drawings (D13a to D18a).** A drawing companion builds its model (P03a, P03b, P07a, P08a, P06a, P06b) in a Part Studio named `<model> for <drawing>`, checks it against the model's answer key, then makes the drawing element (`POST /drawings/d/{did}/w/{wid}/create`: ISO, millimetres, A4, first angle, title block and border, no views). One modify request adds the Front view at 1:1, the Right view (left of it, first angle), the Top view (below it) and the isometric view at 1:2; a second adds section A-A on the Front view through the top and bottom edges at the recipe's x, and a third labels it. Each linear dimension is a point-to-point dimension on the first of Front, Top and Right whose geometry (`jsongeometry`) holds both points, snapped to an edge end, a circle centre or quadrant, or a point on an edge that crosses the dimension. The title block properties `Title` and `Drawn by` are set from the recipe. The check exports DRAWING_JSON (views, dimensions, error states, dangling flags, measured values); the files are `<id>.pdf`, `<id>.dxf` and `<id>.drawing.json`, and nothing is stored in the document. Dutchman does not fetch a drawing. A drawing costs 33 to 37 API calls in the mock (the Part Studio, its features, the drawing, four modify requests with their status polls, the geometry of three views, the title block, three exports), so run it with `--only D13a --max-calls 50`. A drawing whose model is not in the Onshape spec, or not built by it, is `not_scripted` ("model P03a not made by the Onshape builder").

Selections are found by geometry, as the recipe selectors state them (a point on the edge or face, and its direction or normal), and are posted as deterministic IDs, the form the Onshape UI stores. A selector that matches zero or several entities fails the design.

`ok` requires the measured volume and tight bounding box to match the answer key (volume within 0.05 mm³ or 1e-4 relative, bounds within 0.001 mm). `failed` records an API error, a feature that did not regenerate, or an answer-key mismatch. `not_scripted` names the operation the builder does not build yet.

With `--dutchman <path to dutchman>`, each `ok` design is also fetched with `dutchman onshape fetch` into `<id>.onshape-bundle`, and its STEP member is written as `<id>.step`. A fetch spends its own API calls (recorded as `fetch_calls`).

Documents built on a personal account show that account's name to anyone who can open them. Keep them private unless the account is one meant for publishing.

The recording mock (`builders/mock/onshape_com.py`) answers the calls the runtime makes. Mock coverage means implemented dispatch, not a real Onshape build. See [coverage](../COVERAGE.md).

**Unattended runs.** The script only prints the outcome and the next step (and writes them to `run.log`); it never opens a window, with or without `FIXTURE_UNATTENDED=1`. Onshape builds in the cloud, so there is no zip: send `results.json`.
