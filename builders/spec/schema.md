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

A variant's optional `answer_key` is a per-app answer-key exception, allowed only on
Onshape S02i: `{geometry_of, not_applied, note}`. The emitter drops the op keys named in
`not_applied` (the builder then makes its default), holds the design to the answer key of
twin `geometry_of`, and adds `note` to that key; the builder copies the note into the
design's `results.json` row as `answer_key_note`. The recipe's `expect` stays verbatim.

Ops use a `type` discriminator: sketch, extrude, revolve, hole, fillet,
fillet_variable, chamfer, pattern_rect, pattern_circ, shell, loft, sweep, thread,
sheetmetal, assembly, drawing, app_specific. Hole subtype uses `hole_type` because `type` discriminates the operation.
A chamfer's `mode` is distance, two_distances, distance_angle or vertex; a vertex chamfer takes a `{vertex: [x,y,z]}`
selector as `edge` and the three distances `d1`, `d2`, `d3` (one per edge at the vertex).
The remaining keys are the parameters
in CONTRACT.md. `name` optionally gives a stable reference. Coordinates are world
XYZ millimeters (including sketch entities); angles are degrees. Sketch plane is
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
`{name: "ref", set: {...}}`, `{index: N, replace: <op>}`,
`{index: N, delete: true}`, or `{index: N, suppress: true}` (the operation stays in the tree, suppressed: it gets
`suppressed_in_tree: true` (not the assembly `suppressed` key); an emitter without a suppress route marks the design `scripted: false` with `why_not`). Indices are zero based in the **fully resolved**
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

## Drawing ops and drawing companions

A `drawing` op shows the model recipe named by `model` (`F04a`, `D04a`, `P03a`, ...). Keys: `standard` (ISO), `units` (mm),
`sheet` (A4, A3, Letter), `orientation` (landscape or portrait), `title_block` (`"default"` or `{title, part_number, designer}`),
`views[]`, `dims`, `dimensions[]`, `parts_list`, `balloons`, `centerlines`, `export`, and `sheets[]` for several sheets (each
sheet then carries its own `size`, `orientation`, `views`, `dimensions`).
The drawing's output files are named by the recipe id like every other recipe (`D13a.FCStd`, `D13a.pdf`, `D13a.dxf`, `D11a.dft`).

View `type`: `base`, `projected`, `section`, `detail` and `iso`.
- `base`: `orientation` (Front, Top, ...) and `scale` ("1:1").
- `projected`: `orientation` (Right, Top, ...) or `direction` (`vertical`, `beside`), optional `scale` (it follows the base view's).
- `iso`: an isometric view of the whole model, `scale` its own (the companions use "1:2"). Unlike a projected view it is not
  folded from the base view: it is a view of its own, placed in a free spot of the sheet, and no dimension is read from it
  (an isometric view foreshortens every edge). Every program's schema validation accepts it; Fusion and SolidWorks
  still answer NotScripted for the drawing as a whole; the Inventor Python builder (2026.11.25.1 and newer) builds it, the iso view
  being a base view with an isometric orientation (the iLogic rule route does not script drawings).
- `section`: `label` ("A-A", the section symbol is the part before the dash) and `line: {x, direction}`: a cut line at model
  x (mm) on the Front view, `direction: "vertical"`.
- `detail`: `center`, `diameter`, `scale`.

Dimension `type`: `linear`, `aligned`, `diameter`, `radius`, `angle`. A `diameter` or `radius` dimension is given by its `value` alone and goes on the first view's circle of that size; an `angle` names its two `edges` (two point pairs, model x and y). A linear dimension may carry `between: [[x, y, z], [x, y, z]]`
(two model points, world mm, on a straight edge or between two vertices or circle centers shown by a view) and `value`, the
reading the builder checks (mm). A companion dimension also repeats the value as `expect`; the two are equal (a test holds
them to it) and `value` is the key the builders read.

`export`: `{format: "DXF", pdf: true, version: [2018, 2000], scale: "1:1", text: "not_exploded", all_sheets?}`. The PDF of a sheet is
always written; `pdf: true` states that the recipe asks for it.

### One dimension of each kind (D20)

D20 shows `F04a` in one Top base view (the hole is a circle there) with exactly one dimension, and its variants change only
that dimension: `a` a `diameter` of the hole (5), `b` a `radius` of the hole (2.5), `c` an `angle` of 90 between the
block's front and left edges. A converter that reads dimension kinds gets a controlled set: the same sheet and view, one
dimension that differs. It is not a companion: it has no title-block fields and no linear dimensions.

### Drawing companions

A drawing companion gives a part recipe `X` a standard drawing, so a drawings converter gets a test file for each part. It is a
plain D recipe: it has its own booklet row and id from D10 (D10 F04a, D11 D04a, D12 D06a, D13 P03a, D14 P03b, D15 P07a, D16 P08a,
D17 P06a, D18 P06b, D19 F10a), and its files and results row are named by that id like any other recipe (`D13a.pdf`,
`id: "D13a"`), so a drawing file is never taken for the part's own model. The part it shows is the op's `model` (`X`).

A companion's drawing op has exactly:
- `model: X`, `standard: "ISO"`, `units: "mm"`, `sheet: "A4"`, `orientation: "landscape"` (one sheet);
- `title_block: {title: "<X> drawing", designer: "Fixture Builder"}`;
- views, all at scale 1:1 except the isometric (1:2; use 1:2 for every view of a part larger than about 120 mm, none of the
  first ten is): a Front `base`, two `projected` views (Right, Top), an `iso` view at 1:2 and, when the part has a hole or a
  pocket, a `section` "A-A" with `line: {x: <the hole or pocket center's x>, direction: "vertical"}`;
- `dimensions`: 4 to 6 `linear` dimensions, each with `between` points in model mm, `value` and `expect` in mm; the expected
  values are read from the part's recipe and `expect.json` (bounding box, hole position, wall thickness), never guessed;
- `export: {format: "DXF", pdf: true, ...}`: a PDF and a DXF;
- an assembly (F10a) also carries `parts_list: {placement: "top_right"}`, as D08 does.

A companion is in the spec of the programs whose spec has the model recipe: Inventor and SolidWorks for the P and D04 models
(D12, of D06a, only Inventor), Fusion for F04a and F10a. FreeCAD and Solid Edge have no spec of their own for these: FreeCAD
takes the rows of the Inventor and Fusion specs, and Solid Edge lists them in `COMMON_RECIPES` (emit_solidedge.py), as for D01 to D09.

Fusion F46 uses `app_specific {app: "fusion", op: "body_attribute", params: {kind, value}}`
after Extrude, Fillet and Hole. `kind` is `appearance` (value `red`), `material`
(value `Steel`) or `name` (value `F46 Body`). Each twin resolves to exactly one
final attribute assignment; it adds no geometry or timeline feature. Other builders
report this Fusion property mapping as not yet supported.

Fusion `app_specific` action `timeline_marker` takes exactly `params: {before: <earlier named feature>}`
or `{end: true}`. It sets the marker before that feature's current timeline index or after all items,
respectively. Operations remain in creation order in the spec; a sketch created while rolled back
is inserted at the marker, so final timeline order can differ. F50 exercises this distinction.

Fusion `app_specific` action `design_type` takes exactly `params: {mode: "direct"}`
or `{mode: "parametric"}`. F50b switches to direct before creating its XY sketch
and back to parametric before extruding that existing sketch's named profile.
The sketch has no timeline entry; the subsequent Extrude does.
P20 uses `extrude.body_scope`: `all` cuts both solids; `second` cuts only
 the positive-X solid created by the named `second` extrude. This field is
supported for the P20 two-body through-all cut. SolidWorks selects that
feature's body at mark 8 with UseFeatScope true and UseAutoSelect false;
all-body scope uses UseFeatScope false. Fusion uses participantBodies,
Inventor uses SetAffectedBodies, and Onshape uses booleanScope with a
qCreatedBy BODY query and defaultScope false for the selected-body twin.

## Standard-table threads

P17 uses `thread.face` to select the cylindrical support by point and outward
normal (the hole wall has a radially inward normal). `spec.designation` selects
the standard-table entry; `pitch` is its nominal pitch in mm, including inch
threads (20 TPI = 1.27 mm). We retain this metadata rather than synthesizing a
helical profile. Fusion uses `profile`, nominal `size` (inches for ANSI Unified,
mm for ISO Metric), `class`, `hand`, `internal`, `modeled`, and `full_length`.
Inventor uses `family`, `right_handed`, and a geometric `start_edge` instead;
its ThreadFeatures.Add creates a cosmetic feature, so modeled P17b is declined.
The Fusion common-recipe adapter translates those fields and enables P17b.

We check the initial solids analytically. Standard tables may resize cosmetic
thread faces, and modeled profile topology varies by installed table, so the
final volume and face-count checks are manual, following F17.

P17d/e use numbered inch size #10 (0.190 inch = 4.826 mm), #10-32 UNF,
pitch 25.4/32 = 0.79375 mm, modeled/cosmetic respectively. P17f adds an
`app_specific` parameter operation (`thread_len`, 8, `mm`) before threading.
Its thread spec carries `length: 8` and `length_expression: "thread_len"`,
`full_length: false`, `offset: 0`. The expression is passed as a native length
expression, not evaluated to a number: Fusion uses ValueInput.createByString;
Inventor ThreadFeatures.Add accepts a string expression for ThreadLength.
Inventor declines modeled d for the same reason as b.

Fusion archive F43 keeps its manual placement answer under `expect.json/files/F43a/placement`: `instances`, `bbox`, `solids`, `levels` and `external_refs` use the same meanings as the A-family assembly answers. For F43 r2, the path is `mid/sub/block`: three insertion edges through three assembly designs (top, mid, sub), followed by the leaf part. `levels` counts the assembly designs, so it is 3, excluding P01a. Each occurrence stores both its turn and its translation in its containing frame. The shared `assemblies` table remains the A-family builder contract.

F45 uses `extrude` with `start: "profile"`, `extent: "to_face"`, `direction: "+"` and `op: "new"`. Its `to_face` selects a bounded face by point and local axial normal, with optional `component` name. F45a ends on a separate slab; F45b creates Target before Source using `assembly.component` with nested `ops`, and selects Target’s cylindrical face in assembly context. Neither twin joins the target.

Fusion revolve profiles also accept `{area: 400, centroid: [25, 0, 20]}`: area in mm² and centroid in world mm. Exactly one atomic sketch region must match both within 1e-4 mm² and 1e-4 mm; no match or multiple matches fails. F48 uses this selector for shared-edge loops.

Onshape O-family: extrude `extent: up_to_next` emits native UP_TO_NEXT;
fillet `tangent_propagation: true` extends the selected edge along its tangent loop.
Parameter ops may retain `value_expression` alongside evaluated `value`; sketches
may retain `height_expression` alongside numeric entity height. Expressions use
previously assigned parameter names, converted to Onshape # references.

Tapped holes use `hole_type: simple`, `dia` (nominal diameter in mm),
`thread_standard`, `thread_size`, `depth` (hole depth in mm), and `tapped_depth`
(thread depth in mm). The Onshape builder supports ISO `M6x1` blind holes with
`dia: 6` and `0 < tapped_depth <= depth`. This selects the ISO straight tap,
1.00 mm coarse pitch, fit None, with a 5 mm tap drill. Partial thread metadata,
other standards/sizes, and through tapped holes are refused explicitly.

Fusion extrudes may use `direction: two_sides`, `extent: through_all`, and
`extent2: through_all` with independent `taper` and `taper2` (degrees).
`participant_bodies: []` explicitly assigns an empty participant list; omission
leaves the app default. Nonempty lists are not implemented. F51 tests these
Fusion history semantics; other programs are not applicable. A refused Join
is reported as not_scripted with the exact API exception and manual instructions.

F66b selects `to_vertex` by `body` index and exact `point` in mm; F66c selects `to_body` by index. Both use a native To Object extent. F68b/c use `move_body` with `rotation` (`angle` in degrees, nonzero XYZ `axis`, `origin` in mm); F68c then records a separate translation move.

Solid Edge D21 dimensions use `text_position`: `default`, `left`, `right`, `above`, or `moved`. Only `default` is scripted; other placements are refused with the measured API limitation.
