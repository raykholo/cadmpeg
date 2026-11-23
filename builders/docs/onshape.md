# Onshape Fixture Builder

Generated script: [build_onshape.py](https://fixtures.dutchmancad.xyz/builders/onshape/build_onshape.py).

The generated Python 3 script builds the recipes as native Onshape Part Studio features (sketch, extrude, revolve, hole, fillet, chamfer, shell, loft, sweep, offset construction plane) through the Onshape REST API, with your own API keys. The source is `builders/gen/emit_onshape.py` and `builders/gen/onshape_runtime.py`; regenerate with `python3 builders/gen/generate.py`. Do not edit the distribution script.

```sh
export ONSHAPE_ACCESS_KEY=...   # Onshape: My account, Developer, API keys
export ONSHAPE_SECRET_KEY=...
python3 build_onshape.py ./onshape-fixtures --only P01a P04a --max-calls 40
```

Each run creates ONE new Onshape document with `isPublic: false` and one Part Studio per design. It stops before adding any feature if Onshape reports the new document as public; on a plan whose documents are always public, nothing is built. It never edits or deletes an existing document.

Every run writes to a new folder `build_onshape-Onshape-<builder version>` inside the output folder; if that name exists it takes the first free `-2`, `-3`, and so on. Nothing existing is deleted or overwritten. The folder holds `results.json`, `run.log` (first line: the full folder path) and `trace.json` (each added feature and Onshape's regeneration status).

API calls are counted per year on every Onshape plan (2,500 on Free and Standard). The builder counts its own calls, records `build_calls` on each `results.json` row, and stops at `--max-calls` (default 60). A design costs one call to create its Part Studio (none for the first), one per feature, one FeatureScript evaluation before each feature that selects existing geometry (faces, edges, sketch points, bodies), and one measurement.

A revolve about a world axis turns the profile about a construction line that the profile sketch draws on that axis, as a UI user draws a centreline; Onshape has no default axes to select.

Sketch planes of the form `{base, offset}` (or a normal with a non-zero origin) first get an Offset `cPlane` feature (`cplaneType`, `entities`, `offset`, `oppositeDirection`, `size`); the sketch frame is read back from the created plane. Sketch arcs are stored as counter-clockwise circle segments with coincident constraints at shared ends. A recipe construction line becomes an `isConstruction` entity, and a revolve reuses one that lies on its axis. `shell` posts `entities`, `thickness` and `oppositeDirection`; `loft` posts a `profileSubqueries` array; `sweep` posts `profiles` and `path`. An extrude states `endBound` (BLIND, THROUGH_ALL, UP_TO_SURFACE with `endBoundEntityFace`), `symmetric` or a second direction (`hasSecondDirection`, `secondDirectionBound`, `secondDirectionDepth`). A partial revolve sends `revolveType` ONE_DIRECTION with `revolveAngle`.

Not scripted, each with its reason in `results.json`: feature patterns and mirrors (the seed-feature list parameter), variable fillets, distance-angle chamfers (Onshape's chamfer takes no reference face), Variable features, appearances, 3D sketches, sheet metal, and assemblies (an Assembly element with its own endpoints).

Selections are found by geometry, as the recipe selectors state them (a point on the edge or face, and its direction or normal), and are posted as deterministic IDs, the form the Onshape UI stores. A selector that matches zero or several entities fails the design.

`ok` requires the measured volume and tight bounding box to match the answer key (volume within 0.05 mm³ or 1e-4 relative, bounds within 0.001 mm). `failed` records an API error, a feature that did not regenerate, or an answer-key mismatch. `not_scripted` names the operation the builder does not build yet.

With `--dutchman <path to dutchman>`, each `ok` design is also fetched with `dutchman onshape fetch` into `<id>.onshape-bundle`, and its STEP member is written as `<id>.step`. A fetch spends its own API calls (recorded as `fetch_calls`).

Documents built on a personal account show that account's name to anyone who can open them. Keep them private unless the account is one meant for publishing.

The recording mock (`builders/mock/onshape_com.py`) answers the calls the runtime makes. Mock coverage means implemented dispatch, not a real Onshape build. See [coverage](../COVERAGE.md).

**Unattended runs.** The script only prints the outcome and the next step (and writes them to `run.log`); it never opens a window, with or without `FIXTURE_UNATTENDED=1`. Onshape builds in the cloud, so there is no zip: send `results.json`.
