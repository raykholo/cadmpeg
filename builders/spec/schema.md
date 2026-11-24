# Fixture recipe schema, version 1

Each app file is an object with `schema_version: 1`, `app`, `units: "mm"`,
`recipes` (ordered array), and `source: "recipes.html"`. Recipe order follows the
booklet, including shared drawings after the app's models. SolidWorks reuses P,
S, A IDs from Inventor except recipes explicitly marked Inventor only. Solid Edge
uses the same P, S and A scope; its tool table does not add drawing recipes.

Each recipe has `id`, integer `rev` (unmarked means 1), `app`, `title`,
`base` (full design ID or null), `variants`, `expect`, and `scripted`.
`source_text` and each variant's `source_text` preserve the precise instructions,
including defaults and manual observations. They are provenance, not executable ops.
`expect` maps variant letters to verbatim entries from expect.json/files; absent
expectations are omitted. `scripted: false` requires `why_not` and is reserved for
requirements outside the vocabulary, not missing emitter implementations.

Ops use a `type` discriminator: sketch, extrude, revolve, hole, fillet,
fillet_variable, chamfer, pattern_rect, pattern_circ, shell, loft, sweep, thread,
sheetmetal, assembly, drawing, app_specific. Hole subtype uses `hole_type` because `type` discriminates the operation.
The remaining keys are the parameters
in CONTRACT.md. `name` optionally gives a stable reference. Coordinates are world
XYZ millimetres (including sketch entities); angles are degrees. Sketch plane is
XY/XZ/YZ, or `{base: "XY", offset: 30}`, or `{normal: "X", origin: [0,0,0]}`;
`on_face` instead selects a support face. Sketch `dims: true` requires dimensions
and constraints. Entity `type` is rect_center, rect_2pt, circle, line, arc, point;
arcs use a/b/through or centre/r/start_angle/end_angle. Construction lines carry
`construction: true`. Profiles may be explicit region references with `pick`
(world interior point) and `sketch` (name), and ordered arrays of these references.
This keeps selection order and holes distinct without relying on internal names.

Selectors are `{edge: {through: [x,y,z], dir: "X"}}`,
`{face: {contains: [x,y,z], normal: "+Z"}}`, or `{vertex: [x,y,z]}`.
Curves may carry `tangent` instead of an axial dir; curved faces carry the local
normal at contains. `component`/`body` scope selectors when geometry overlaps.
Tolerance is 1e-4 mm; zero or multiple matches must fail explicitly.

Variant a has `ops`. Other variants use `from` (earlier letter in the same recipe)
and `edit`, optionally followed by `ops`. An edit is `{index: N, set: {...}}`,
`{name: "ref", set: {...}}`, `{index: N, replace: <op>}`, or
`{index: N, delete: true}`. Indices are zero based in the **fully resolved**
operation list (base recipe ops included). Edits apply in listed order; `set`
updates top-level fields, replacing nested values. `ops` then append. A variant
may instead contain a complete op list and no from, for a new-design twin; it
still inherits recipe base unless `base: null` is set on that variant.

`sheetmetal` uses `action` and `app` (an object of feature parameters).
`assembly` uses `action` and typed insert/constraint/pattern/state parameters.

Assembly recipes A11 and up (placements with turns, nested subassemblies, motions, mirror, circular pattern, flexible,
linked, iPart) use these further `assembly` keys; every position is world mm in the top assembly, every angle degrees:
- `place`: `{part|sub|ipart, name, at:[x,y,z], turn:[[axis,deg],...], grounded, linked?, copy_as?, member?}`. A turn is
  counter-clockwise about a world axis through the part's own origin, applied in order; `at` is where the origin ends up
  (the same part or sub placed twice is two instances of one component/file).
- `subassembly`: `{name, ops:[...]}`, a subassembly saved as its own file `<name>` (Inventor) or a component (Fusion),
  built from `place`/`constraint` ops in its own frame; a later `place` with `sub:<name>` puts an instance of it.
- `motion`: `{kind: rigid|revolute|slider|cylindrical|planar|ball, moving, fixed, at:[x,y,z], axis, limits, pose, offset?}`.
  `at` is the joint point at the home pose, `axis` the world axis of the turn/slide/plane normal. `limits` use the
  expect keys (`rotation_deg`, `travel_mm`, `u_mm`, `v_mm`, `cone_half_angle_deg`); `pose` is `angle_deg`, `travel_mm`,
  `u_mm`/`v_mm`/`angle_deg` or `tilt_deg`+`tilt_axis`. A builder reads every value back and fails if it did not hold.
- `mirror`: `{component, name, plane:{base,offset}, at, part_name}` (the mirror instance sits at `at`).
- `pattern.circular`: `{axis, count, total_deg, orient}` instead of `dir1`/`dir2`.
- `suppress_constraint`: the `name` of an earlier `constraint`; `flexible`: `{component, on}`;
  `move_child`: `{component, child, by:[dx,dy,dz]}` (moves a part of a flexible subassembly);
  `edit_source`: `{component, height}`; `ipart`: `{name, from, parameter, members:[{name,value}]}`.
Their expected placements are in `expect.json` under `assemblies`.
`app_specific` requires `app` (app name), `op` (feature action), and structured
`params`. It is for app-specific feature/history semantics, never an opaque
instruction string. Default-valued settings are represented by `"default"`;
`"other_than_default"` means choose the alternative described by the source.
User expressions retain their formula alongside numeric evaluated values.

`load_spec(app)` returns the raw app object; `load_specs()` maps app to object.
`resolve_variant(spec, recipe_id, variant)` returns the full op list.
`iter_recipes(spec)` yields flattened design dictionaries with `id` (e.g. P04d),
`recipe_id`, `variant`, resolved `ops`, per-design `expect`, and recipe metadata.
`validate_spec(spec)` raises ValueError for invalid specs and returns spec.
Emitter `emit(spec)` receives the raw app object and returns relative path → text.
Emitters declare `SUPPORTED_OPS` (or `supported_ops`) as operation type names;
coverage reports missing operations independently of `scripted` eligibility.

`sheetmetal.action` names the command; `sheetmetal.app` contains its command
parameters (and rule values on base_flange). Fields whose value is `default`
are deliberately left to the app, as requested by the booklet. Relative free
edges and alternative default options in app parameters must be resolved from
the preceding sheet-metal result, never guessed from internal feature names.
Sheet-metal command parameters retain relational selections where the booklet
leaves the native height datum and bend position at their defaults. Resolve these
from the preceding result and report ambiguous geometry explicitly.
`hole.hole_type` distinguishes simple/counterbore/countersink from op `type`.
A multi-point hole's `at` is a list of XYZ points and remains one Hole feature.
Variant `base: null` starts from an empty design instead of the recipe base.
No F31 row is present in the booklet; numbering gaps are intentional.

SolidWorks assembly vocabulary for A11 and up (booklet v1.80); the Inventor and Fusion specs use the forms listed above (`place`, `subassembly.name`, `mirror.plane.base`, `flexible: {component, on}`), Solid Edge writes `turn` as one `{axis, deg}`, `subassembly` as the file name with the ops beside it and `mirror.plane` as an axis letter, and the schema accepts each form. In the SolidWorks spec every assembly op has exactly one of these keys:
`insert` = `{recipe|assembly, name, at, turn, grounded}`: `recipe` is a part design id (P01a), `assembly` the file name of a
subassembly built earlier by a `subassembly` op (A12-sub); `name` is the label the later ops and the answer key use;
`at` is where the part's own origin goes in the assembly (mm), `turn` a list of `{axis, deg}` turns about the WORLD axes,
applied in order, counter-clockwise seen from the positive end (so R = R(last) ... R(first)); `grounded` fixes it.
`subassembly` = `{file, ops}`: the nested ops build one assembly file, saved under that name beside the top file,
before the next op runs (A13 builds A13-pair, then A13-mid which inserts it). `joint` = `{kind, fixed, moving, axis|normal,
point, limits, pose}` with `kind` rigid, revolute, slider, cylindrical, planar or ball: the MOTION the booklet asks for,
not the mates; each program composes it from its own tools (SolidWorks: coincident/concentric mates plus limit mates). `limits`
and `pose` are the answer key's numbers (rotation_deg, travel_mm, u_mm, v_mm, cone_half_angle_deg; pose angle_deg, travel_mm
...). The moving part's `insert` already sits at the pose. `constraint` keeps the older mate, flush, angle, insert and tangent
types and may carry a `name`; `mate` + `suppressed` suppresses that named mate; `component` + `suppressed` / `grounded` /
`visible` as before. `pattern` takes `dir1`/`dir2` (linear) or `circular` = `{axis, count, angle, rotate}`.
`mirror` = `{component, name, plane: {normal, offset}, mode: instance|new_part, part}`, `make_virtual` and
`source_edit` + `update_references` (A23), `flexible` (A24, set on a component; `move` = `{component: "pair2/pin", by: [x, y, z]}` drags a part of a flexible subassembly by that much, mm, in the top assembly's axes), `part_configuration` = `{recipe, name, like, height, active}` (A26)
are specified for every program; a program that has no emitter for one marks the design `scripted: false` with `why_not`.
The answer key (expect.json `assemblies`) is not copied into the spec: `expect` stays empty for A11 and up, and an emitter
that checks placements reads expect.json when it generates.
