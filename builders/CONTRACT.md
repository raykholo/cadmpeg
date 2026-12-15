# Fixture Builders: shared contract (read first, every lane)

Goal: volunteers (and their agents) run ONE script in their own CAD app; it builds every booklet recipe for that app
with real features, saves the native file plus a STEP next to each, blanks personal file properties, and writes one
zip named by the app version, ready for the portal's /bulk upload or a Google Drive / Dropbox link sent to Dutchy.
Apps: Inventor (iLogic rule + Python/win32com), SolidWorks (VBA macro .bas + Python/win32com), Fusion (our add-in
queue job). All front ends are GENERATED from one structured recipe spec, so they cannot drift.

Ground rules: original code only (never copy Autodesk/Dassault samples or another product's text). English. No
personal data in any file, log or test. Python 3.11+ standard library only for the generator and tests (pywin32 is
only imported by the generated Windows scripts, never by tests). Temp files under $TMPDIR (set per lane).

## Layout and ownership (one worktree, each lane writes ONLY its own paths)
- builders/spec/                 SPEC lane: schema.md, schema.json, recipes/inventor.json, recipes/solidworks.json,
                                 recipes/fusion.json (every recipe ID and twin in the booklet's app section).
- builders/gen/core.py           SPEC lane: load + validate spec, resolve twins, iterate recipes, coverage table.
- builders/gen/generate.py       SPEC lane: CLI. `python3 builders/gen/generate.py` writes builders/dist/** by calling
                                 each emitter: emit_inventor.emit(spec) / emit_solidworks.emit(spec) / emit_fusion.emit(spec),
                                 each returning {relative_path: text}. Missing emitter module = skipped with a warning.
- builders/gen/emit_inventor.py + builders/tests/test_inventor*.py + builders/mock/inventor_com.py   INVENTOR lane
- builders/gen/emit_solidworks.py + builders/tests/test_solidworks*.py + builders/mock/solidworks_com.py  SOLIDWORKS lane
- builders/gen/emit_fusion.py + builders/tests/test_fusion*.py + builders/mock/fusion_api.py   FUSION lane
- builders/tests/test_spec*.py, builders/COVERAGE.md (generated)   SPEC lane
- builders/docs/*.md, recipes.html section, portal agents.txt, CHANGELOG, booklet version bump   DOCS lane
- builders/dist/**  generated output, committed (volunteers download these); never hand-edited.

## Recipe spec (schema owned by SPEC lane; this is the agreed shape)
Each recipe: {"id": "P04", "rev": 5, "app": "inventor", "title": "...", "base": "P01a"|null,
  "variants": {"a": {"ops": [...]}, "b": {"from": "a", "edit": [...]}, ...},
  "expect": {copied from expect.json when present}, "scripted": true|false, "why_not": "..."}
Ops are a small, app-neutral vocabulary (units mm, degrees; world axes X Y Z; planes XY XZ YZ):
  sketch{plane|on_face selector, entities:[rect_center{c,w,h}|rect_2pt{p1,p2}|circle{c,r}|line{a,b}|arc{...}|point{p}],
         dims:true}
  extrude{profile:"last"|ref, distance, direction:"+"|"-"|"sym", op:new|join|cut, extent:distance|through_all|to_face}
  revolve{profile, axis:"Z"|"X"|"Y"|ref, angle, op}
  hole{at:[x,y,z] on face selector, type:simple|counterbore|countersink, dia, depth|through_all, cb_dia, cb_depth,
       cs_dia, cs_angle, tip:flat|angle, tip_angle}
  fillet{edges:[selector], r} | fillet_variable{edge:selector, r_start{at:[x,y,z], r}, r_end{at, r}}
  chamfer{edge:selector, mode:distance|two_distances|distance_angle, d1, d2, angle, ref_face:selector, flip:bool}
  pattern_rect{feature:ref, dir1:{axis,count,spacing}, dir2:...} | pattern_circ{feature, axis, count, angle}
  shell{remove_faces:[selector], thickness} | loft{profiles:[ref]} | sweep{profile, path} | thread{face, spec}
  sheetmetal{base_flange|flange|hem|bend|unfold...: app-specific params allowed under "app": {...}}
  assembly{insert:{file|recipe, at}, constraint{type:mate|flush|insert|angle|tangent, a:selector, b:selector, offset},
           pattern, suppress}
  drawing{views:[...], dims:bool}   (only where feasible)
  app_specific{app, op, params}  for features only one app has (allowed; still counted in coverage).
Selectors (geometric, never internal names): {"edge": {"through": [x,y,z], "dir": "X"|"Y"|"Z"}},
  {"face": {"contains": [x,y,z], "normal": "+Z"|"-Y"|...}}, {"vertex": [x,y,z]}. Builders resolve them by
  searching the body's B-rep for the matching entity within 1e-4 mm (edge: a point on it + direction; face: point
  on face + normal). A selector that matches 0 or >1 entities = a recipe error in results.json.
Twins: "from" + "edit" (change params of an earlier op by index or name) or extra ops.
Anything a builder can't do yet: the recipe still appears, with results status "not_scripted" and a reason.
Never skip silently.

## Output a generated script produces at run time
Never delete or overwrite an existing output folder (our rule). Each run creates a NEW folder
<out>/<script name>-<program>-<builder version>/ (then -2, -3, ... when taken), writes the full path as the first line of its
run.log (kept out of the zip) and shows it at the end; results.json rows carry only the folder's own NAME
(output_folder), never a path. The files below go in that folder; the zip's
archive folder is named <App>-<version>-<build>/ e.g. Inventor-2027-Build-123/.
  <RecipeID><variant>.<native ext> + <same>.step (AP214, AP242 if the app offers it) per design;
  results.json: [{"id":"P04d","status":"ok"|"failed"|"not_scripted","error":"<exact app error text>",
                  "files":["P04d.ipt","P04d.step"],"app":"Inventor","version":"2027","build":"...","seconds":1.2}]
  A recipe whose files are saved but whose answer-key check failed (SolidWorks A11 and up: a part is not where expect.json puts it) is
  "failed", never "ok": error "placement check: fail (N of M): ...", "placements" the same text, and its files stay listed, saved and zipped.
  Optional SolidWorks keys: "limits" (what each limit mate stored, or "not stored" / "not read back") and "degraded": true when a limit
  could not be stored (the motion is then free at the saved pose; the card says "no limit"). Text in these keys is file names only.
  FixtureBuilder.log goes in the zip too (Fusion): lines "<time> builder=<builder version> recipe=<id> step=...", no path or
  name, and results.json rows carry "builder": the portal reads the builder version from either, else it records "unknown".
  then one zip <App>-<version>-<build>.zip of those files, written inside the same new folder.
Solid Edge result rows (including unsupported designs):
- Required keys: `id`, `status`, `error`, `files`, `app`, `version`, `build`, `seconds`,
  `output`, `started_utc`. `app` is `SolidEdge`; `output` is the folder name described
  above as output_folder, not a path. `seconds` is nonnegative elapsed seconds;
  `started_utc` is an ISO 8601 UTC timestamp.
- Status is `ok`, `failed`, `not_scripted`, or (Solid Edge only) `fail` for an
  answer-key mismatch. Both failure statuses mean rejection. `ok` has an empty
  error; other statuses have a nonempty error. For an unsupported design, error
  contains its design `why_not` reason; there is no separate required `why_not`
  result key. Failure and unsupported rows have empty files; filenames never contain paths.
- `measured` is optional when execution stops before measurement. Solid geometry
  uses `volume` in mm^3, `bbox` as two XYZ vectors in mm, `size` as three extents
  in mm, integer `bodies`, `faces`, `edges`, and a string `vertex_fingerprint`.
  Optional `flat` dimensions are mm. Optional `solidworks_sheet` (the shared
  expectation key, also used by Solid Edge) contains `thickness` and `bend_radius`
  in mm and dimensionless `k_factor`.
- Drawing measurements use integer `sheets`, per-sheet integer `views`, `dimensions`
  in mm (angles in degrees), integer `pdf_bytes` and `pdf_pages`. Assembly
  measurements, when present, use integer `components`, `relationships`, and a
  `joints` list. Additional diagnostic keys are allowed.

Run in parts, budget, hand-off (Python builders: Fusion, NX, FreeCAD; shared block builders/gen/handoff_runtime.py):
  a run may be split into parts of about 20 recipes that need building (part number from part.txt beside the script, FIXTURE_PART,
  or the RUN_PART line); each part has its own folder and zip, named with -part-k-of-N, and every results.json row of a part
  carries "part": "part k of N", "part_number", "part_count" (a whole run adds none of these). Each recipe has a 120 s budget
  checked between steps; a recipe that goes over is a "failed" row with "skipped": true. Before recipe 1 the builder checks what
  every recipe needs (program modules, licensed workspaces or add-ons, templates, a writable output folder) and stops once with one
  message that names the menu or setting. A person who ran the builder gets the CRC-checked zip copied to the Desktop as the
  operating system resolves it (never built from environment variables), shown, and the message ends "Attach this file in the DM:"
  and the full path; logs and zips never hold that path. Nothing in the volunteer run path starts PowerShell or a command prompt.
Privacy before every save: Inventor iProperties Author, Company, Manager, Last Saved By (if writable), Designer,
  Engineer, Checked By, Creator -> ""; SolidWorks Summary Author/Keywords/Comments + custom props Author/Company/
  DrawnBy/CheckedBy -> ""; never write the user's name, machine name or paths into any file or results.json
  (paths in results.json are file names only).
Oldest target: Inventor 2016, SolidWorks 2018. Use only API members present then, or guard newer ones and report
  "not_scripted: needs <App> <year>+" for that recipe.

## Tests we can run (no CAD apps here)
1. Spec round trip: every recipe ID/twin in the booklet's app sections exists in the spec (none missing), the spec
   validates, generate.py runs, every recipe appears in each emitter's output or its not_scripted list.
2. Mock COM / API: each app lane's mock records every call; the generated Python front end runs against it per
   recipe; assert the ordered call sequence (feature types, key parameters, save + STEP export + property blanking).
3. Syntax: VB.NET/VBA checked where a free checker exists on Linux (e.g. `mono-vbnc`/`vbnc` if installed; otherwise a
   structural lint we write: balanced Sub/Function/If/For/With blocks, no tabs-vs-spaces issues, Option Explicit,
   every Dim used) – say which in the report.
4. Golden coverage: builders/COVERAGE.md = recipe x app (scripted / not yet + why), generated; a test fails if it is
   stale.

## Optional Solid Edge measured readbacks

Result rows may add the following keys inside `measured`. These are live native
readbacks, separate from card notes and from exported STEP geometry. Missing keys
are accepted for older builders. A present key is checked for its recipe; a
malformed value or mismatch fails the row. Existing geometry keys are unchanged.

| Key | Value and units | Recipes |
| --- | --- | --- |
| `round_suppressed` | Boolean read from Round.Suppress | P04f–h |
| `body_faces` | Integer face counts, one per design body in Models.Item creation order; unitless | P18a, P20a–b |
| `thread` | Object described below | P17a–f |
| `occurrence_visible` | Boolean array for the representation's hide targets, in recipe order (A09: ring only); true means visible | A09a–b |

`thread` contains `description` (native table description string),
`nominal_diameter` (mm), `internal`, `left_handed`, `modeled`, `suppressed` (Booleans),
`offset` (mm), and `depth` (mm, or null for full length). All members are required
when the object is present. Description comparison ignores punctuation and case
and permits a class suffix. Offset and finite depth use 0.0001 mm tolerance.
Nominal diameter is recorded as returned by the installed table, including zero;
a nonzero reading must match the recipe within 0.001 mm. Zero does not establish a correct table profile.
Modeled is the AddEx mode validated by the existing face/volume change checks.
The portal checks these builder observations at intake; they do not replace
independent geometry checks or manual review of the installed thread profile.
