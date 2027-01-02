# Onshape bundle open items

## ONSHAPE-001 — Evaluated quantity slots

Question: Which numeric quantity slots establish a length or angle unit?

Known: Dimensioned expressions carry unit suffixes. Coordinate fields use metres. A quantity with an explicit supported `units` string has a scale.

Need: The numeric-slot unit encoding and its relation to expression text.

Conflict: An omitted quantity unit permits several scales.

Note: A fillet, chamfer, shell or hole with a missing or out-of-range quantity is unresolved with `history.design-operation-unresolved`. A fillet or chamfer size, a hole diameter or a thread depth whose expression has no value keeps its parameter and charges `parameter.expression-text`. Another feature with an unresolved quantity stays Native with `history.not-supported`.

## ONSHAPE-003 — Exact next-face coverage

Question: Which stored data establish the `UP_TO_NEXT` target when a `booleanScope` selection is nonempty, and for non-planar or nearly parallel faces?

Known: Planar faces of live bodies with closed line boundaries establish exact first intersection and complete coverage for a closed convex line profile. Each body stores `type` and `consumedByComposite`. A `booleanScope` list names target bodies by deterministic ID. The `UP_TO_NEXT` end condition stores no face, no distance and no scope-to-face relation. A non-planar live face, a live loop that is not one closed chain of line edges, and a live plane whose normal has a dot product with the travel direction that is nonzero and at most 64 times the double-precision epsilon in absolute value each prevent the target.

Need: A stored statement of whether a nonempty `booleanScope` list limits the faces that can end the travel to the faces of the listed bodies or leaves every live body a candidate. Stored exact intersection data for a non-planar face, for a loop that is not one closed chain of line edges, and for a plane nearly parallel to the travel direction, with the dot-product threshold at which the stored result changes from an intersection to none.

Conflict: A listed scope lets the faces of unlisted bodies either block or not block the travel.

Note: A feature with a nonempty `booleanScope` list, or with a blocking face of an unsupported form, retains its feature as Native with `history.not-supported`.

## ONSHAPE-004 — Thin sides of mixed curve groups

Question: Which source query fields establish the shared material side of a mixed curve group?

Known: Explicit wall flags and a closed carrier sense establish symmetric walls and one-curve sides, as does a stored line direction over an increasing parameter interval. A reversed interval is ONSHAPE-007.

Need: The selection order, orientation and join rules for mixed carrier groups.

Conflict: Different carrier directions can assign opposite material sides within one group.

Note: Unresolved thin forms retain their feature as Native with `extrude.thin-not-supported`.

## ONSHAPE-005 — Omitted hole construction facts

Question: Which source conventions establish an omitted drill-point angle, depth reference, thread hand and thread presentation?

Known: Explicit `tipAngle` and Boolean `depthToTip` establish an angled blind bottom. A standard value can carry `hand`, `modeled` and `cosmetic` facts.

Need: The omission rules and the source encodings for each hole standard family.

Conflict: Opposite hands and alternate depth references change the construction.

Note: A `Tapped` standard value without `hand` reads as right-handed, an omitted `modeled` or `cosmetic` field reads as `false`, and a blind hole with no `tipAngleStyle`, `tipAngle` or `tipAngleV2` row reads as a 118 degree drill point with the depth measured to the shoulder. Another blind drill point without `depthToTip` also reads the depth to the shoulder. A blind tapped hole without `tappedDepth` reads as a thread over the whole hole depth. Each reading charges `history.hole-default-assumed`. A `Clearance` standard needs no hand. Other required construction facts that do not resolve leave the hole unresolved with `history.design-operation-unresolved`.

## ONSHAPE-006 — Negative revolve quantities

Question: How does a negative one-direction revolve quantity combine with the source axis and direction flag?

Known: Angular variables retain signed values in radians. A neutral one-sided revolve uses positive travel about its stated axis.

Need: The source rule for signed angular travel and its relation to `oppositeDirection`.

Conflict: An absolute parameter value contradicts its signed expression.

Note: A negative revolve quantity retains its feature as Native with `history.not-supported`.

## ONSHAPE-007 — Thin side of a reversed line interval

Question: Does a one-sided thin line use the directed profile or the stored `dirX` and `dirY` carrier when `endParam < startParam`?

Known: A decoded line runs from its `startParam` point to its `endParam` point. `WallSide::Right` is the right side of the open profile seen looking against its normal. The decoder maps a positive `thickness1`, zero `thickness2` and false `flipWall` to `right` for an open line.

Need: A stored one-sided thin extrude over a line with `endParam < startParam`, its sketch frame, wall flags and final STEP body. A matching increasing-interval case establishes the control.

Conflict: Reversing the parameter interval reverses the profile tangent relative to the stored carrier direction.

Note: The decoder retains its current side mapping until stored wall geometry establishes the source convention. A one-sided thin wall over a line with `endParam < startParam` reports `extrude.thin-not-supported` naming ONSHAPE-007 and the side assumed.

## ONSHAPE-010 — Sweep profile frame

Question: Which frame rule does `profileControl: "NONE"` apply along a curved sweep path, which value applies when the parameter is omitted, and at which end does a path start whose curves do not all run one way?

Known: A sweep stores cross-section queries in `profiles` and path queries in `path`. The `profileControl` enum has values `NONE`, `KEEP_ORIENTATION`, `LOCK_FACES`, and `LOCK_DIRECTION`. The lock controls carry query lists. The plain form stores false `hasTwist` and `hasScale` controls.

Need: Build an asymmetric profile and a path with bends in two planes. Save each profile-control value, then save the plain control with its parameter omitted. Compare the parameter rows and section frames in the final body.

Conflict: Different frame rules can rotate an asymmetric section about the path tangent.

Note: The decoder states each `profileControl` value as the orientation of the sweep, and `keepProfileOrientation: true` charges `history.parameter-not-projected`. For a closed path, or a path with a curve that runs the other way, the decoder takes the way in which more of the curves run forward and charges `sweep.path-direction-assumed`.

## ONSHAPE-008 — Offset plane direction and alignment controls

Question: How do `flipNormal` and `flipAlignment` establish the offset plane frame, and which direction does a linear pattern take from a construction plane?

Known: An `OFFSET` `cPlane` stores its support query in `entities` and its length in `offset`. Its controls include Boolean `oppositeDirection`, `flipNormal` and `flipAlignment`. With these controls false, the plane contains `o + d * n` and retains support normal `n`. On a planar face with a zero offset, a sketch on a `flipNormal` plane stores an attachment normal opposite to the outward face normal, with the outward normal read as in ONSHAPE-040. `flipAlignment` changes in-plane alignment, which the IR stores as `u_axis`. Not established: the offset side of a `flipNormal` plane with a non-zero offset and its relation to `oppositeDirection`, `flipNormal` on a default or created datum support, and the in-plane axis under either control.

Need: Build an offset plane on a default plane, place an asymmetric sketch on it, and save with each control changed separately. Compare the cPlane parameters, sketch attachment matrix and final geometry. Pattern one asymmetric body along the offset plane with `oppositeDirection` false and true. Repeat both patterns with `flipNormal` true and with a negative-side offset. Compare the copy positions with the stored body positions. A linear pattern that selects a default plane takes its normal, reversed by `oppositeDirection`; a construction plane pick has no such save.

Conflict: Offset side, normal sense and in-plane alignment affect the placed sketch frame.

Note: The decoder reads `flipNormal` on a planar face with a zero offset from the stored sketch attachment and charges `plane.in-plane-axis-assumed`. Other `flipNormal` forms and a true `flipAlignment` retain the feature as Native with `plane.not-supported`.

## ONSHAPE-009 — Offset plane on a planar face

Question: Which stored fields establish the oriented support frame of an `OFFSET` cPlane on a planar face?

Known: The `entities` query carries a deterministic face id. The rollback face stores `orientation` as `true` or `false` and a `PLANE` surface with `origin` in metres and a `normal` vector. A face sketch stores its attachment sense and in-plane axis in its `plane.normal` and `plane.x` fields. Coplanarity relates that attachment to the surface. The cPlane offset is a signed length. A sketch's stored `plane.x` retains its in-plane rotation relative to the datum plane, so it is not the datum plane's own in-plane axis; the decoder assumes that it is.

Need: Build offset planes on planar faces with each orientation value, attach asymmetric sketches, and save with positive and negative offsets. Compare rollback surface normals, orientation values, sketch attachment matrices and final geometry.

Conflict: Reversing the support normal changes the offset side. The surface normal and orientation value leave the in-plane axis unresolved.

Note: A face-supported offset plane resolves its origin and normal when a sketch on the plane stores an attachment whose normal, taken as the support normal, places the plane at the signed offset from the face. The decoder takes the stored x axis of that sketch as the in-plane axis and charges `plane.in-plane-axis-assumed`. Otherwise the feature stays Native with `plane.not-supported`. A `CURVE_POINT` plane at the end of a helix uses the same sketch x-axis assumption and charges `onshape/plane.in-plane-axis-assumed`. A construction plane on selected references does the same.

## ONSHAPE-040 — Face sketch attachment sense against face orientation

Question: Does the sign of the `sketchMatrix` normal of a face sketch follow the rollback face `orientation` value?

Known: The `sketchMatrix` normal is collinear with the face surface normal and its sign is stored. The face `orientation` value is stored as `true` or `false`. The decoder takes the stored matrix normal as the attachment sense for either orientation value. Body-face extrusions (`extrude.face-orientation-assumed`) and Part Studio rollback evaluations (`history.evaluation-face-sense-assumed`) assume that `orientation: false` reverses the surface normal and `orientation: true` keeps it.

Need: Place sketches on faces whose `orientation` is `false` and on faces whose surface normal points into the solid. Compare the matrix normal sign with the surface normal and the orientation value.

Conflict: The stored sign can equal the surface normal, or the outward normal of the solid. The two readings differ on faces whose `orientation` is `false`.

## ONSHAPE-011 — Assembly mate frames and parameter quantities

Question: Which coordinate frame owns `matedCS` for a path through a
subassembly, and which feature parameters establish enabled mate limits,
offsets, and their signs relative to the evaluated connector frames?

Known: An assembly definition stores mate types and pairs of evaluated
connectors in `featureData.matedEntities`. `matedOccurrence` is an ordered
instance-ID path and can traverse a subassembly. Each `matedCS` stores
three-component `origin`, `xAxis`, `yAxis`, and `zAxis` arrays. Occurrence
transforms hold 16 row-major coefficients in the root assembly frame.
The feature response stores native mate parameters by `parameterId`.

Need: Save two instances of a subassembly with distinct rotations and a mate
to a child with an offset connector. Change the child's placement and compare
`matedCS` with the child and subassembly occurrence transforms. Save a two-part
revolute assembly with a lower angular limit, then an upper angular limit,
then an angular offset. Repeat with a slider's lower and upper travel limits.
Compare feature parameters and evaluated connector frames after each change.

Note: Limit rows are visible by mate type. The remaining limit question is
which connector end owns the bound sign. Bounds use the first-to-second
reading and charge `assembly.mate-limits-assumed`. No captured file establishes
an enabled bound.

Note: The assembly definition and the feature response can both state a mate
parameter. The last list that states a row wins, in the order definition row
list, `featureData` row list, feature response. Different limit or offset rows
charge `assembly.mate-limits-assumed`. No stored data states which list is
current.

Note: Nested frames use the part-local reading and charge
`assembly.mate-frame-assumed`. Unresolved solved sense charges
`assembly.mate-frame-unresolved`; a planar mate then retains its native
response. Enabled or unclassified parameters beyond the plain mate set charge
`assembly.mate-limits-unresolved` with their IDs under their cause. A boolean `enable` switch is
not charged. A switch set to `false` silences the limit or offset parameters
whose names carry its own qualifying words, and a switch with more qualifying
words than a parameter silences that parameter. Source responses remain assets.

## ONSHAPE-012 — Derived insert placement and configuration

Question: How do a stored `placement`, `location`, mate connector value, `configuration`, `partIdentity`, `includeMateConnectors`, `includeProperties` or `preserveActiveSheetMetal` of an `importDerived` feature move, select or add to the inserted bodies?

Known: The feature specification stores `placement` as `AT_ORIGIN` or `AT_MATE_CONNECTOR`, a `location` query list, the mate connector values `mateConnectorIndex`, `mateConnectorId` and `mateConnectorIndexInFeature`, and a `configuration` array and `partIdentity` in the `partStudio` record, and the Boolean controls `includeMateConnectors`, `includeProperties` and `preserveActiveSheetMetal`. Every one of them has a default, and the default places the bodies at their source placement.

Need: `importDerived` features that store a non-default value of one of these fields, with the rollback states before and after each feature and the referenced studio.

## ONSHAPE-013 — Chamfer default setback face

Question: Which face of each selected edge carries `width1` of a `TWO_OFFSETS` chamfer and `width` of an `OFFSET_ANGLE` chamfer when `oppositeDirection` is false?

Known: A `chamfer` feature stores `chamferType`, the setbacks `width`, `width1`, and `width2`, the angle `angle`, the Boolean `oppositeDirection`, and the edge selection `entities`. `oppositeDirection` exchanges the two faces of each edge. The feature record names no reference face.

Need: Build a block and chamfer one edge with `TWO_OFFSETS`, `width1` twice `width2`, with `oppositeDirection` false. Repeat with `OFFSET_ANGLE`. Compare the chamfer face's edges in the final body with the two faces of the selected edge in the rollback state before the chamfer, and with the edge's direction there.

Conflict: The two faces give mirrored chamfer faces.

Note: When `oppositeDirection` is false or absent, the decoder reads the first setback on the face whose loop runs along the edge in the edge's own direction and charges `history.chamfer-side-assumed`; `true` exchanges the faces.


## ONSHAPE-041 — Producer named by an untyped history query

Question: Does a stored query without `historyType` name the feature that created the selected entity, or the latest feature that modified it?

Known: A query can carry a `featureId` or an `operationId` with deterministic IDs. With `historyType: "CREATION"` the named feature is the creator. The rollback states give the feature interval that produced each stored topology ID. A tangent-propagating fillet re-identifies the edges it touches, so a later fillet or chamfer can select an edge whose rollback producer is the earlier fillet while the query names the block.

Need: Select an edge of a block feature, apply a tangent-propagating fillet, then select an edge the fillet created or modified in a second feature from the viewport. Save the second feature's query and the rollback states, once with the selection made before the fillet existed and once after.

Conflict: The named feature is the creator in one reading and the modifier in the other; the rollback producer is the later feature in both.

Note: The decoder keeps both features as dependencies when the named feature is an earlier body feature than the rollback producer, and charges `history.producer-assumed`. A named feature that is not earlier than the producer, or is not a body feature, refuses the operation.


## ONSHAPE-031 — Versioned hole dimensions and table paths

Question: How do unresolved REST lookup paths select table entries for V2 and V3 hole definitions?

Known: The hole feature stores `isV2` and `holeVersion`. The standard library selects versioned rows such as `styleV2`, `endStyleV2`, `holeDiameterV2`, `holeDiameterV3`, `tapDrillDiameterV2` and `tapDrillDiameterV3`. ANSI and ISO tables carry separate lookup paths for clearance, threaded and thread-class controls. A path selects an entry from a standard and style. A V3 marker with V2 rows uses the V2 dimensions; a V3 dimension row keeps the operation unresolved with `hole.version-unsupported`.

Need: The lookup path encoding and table entries for paths that omit resolved dimensions, and the geometry semantics of V3-specific rows.

## ONSHAPE-032 — Face selection witnesses

Question: Which reference direction and trim domain of a rollback face can accompany its deterministic id in a design selection?

Known: A feature input selection can name a rollback face by its deterministic id. In the rollback body details, a face surface has a type, an origin in metres and model coordinates, and, for a plane, a normal. A cylinder surface has a radius. A cone surface has an axis, a radius and a half angle. A torus surface has an axis, a major radius and a minor radius. The selection carries the origin and the unit plane normal as its witness point and direction. The face's loops name edges of the same rollback body.

Need: Save a cylindrical face and compare its rollback surface fields to establish the cylinder axis field. Save a conical face with a nonzero stored radius and its two boundary circles to establish the direction in which the section radius grows along `axis`, and a toroidal face to establish its center and axis. Establish the reference direction of a plane, cylinder, cone or torus, the sphere fields, and the face trim domains on the rollback body-details response, with their frames in a Part Studio.

Note: The decoder assumes that `axis` gives the cylinder direction and charges `topology.cylinder-axis-assumed`. A cylinder surface without `axis` charges `topology.cylinder-axis-missing` and omits the witness direction. Other surface types omit the witness with no loss. In rollback evaluations, the decoder assumes that the section radius of a cone grows along `axis` and charges `history.evaluation-cone-axis-assumed`, and that `origin` and `axis` give the center and axis of revolution of a torus and charges `history.evaluation-torus-axis-assumed`. A sphere surface stays unknown there and charges `history.evaluation-unresolved`.

## ONSHAPE-033 — Centered pattern counts

Question: Do centered patterns store per-side or total counts and extents?

Known: Linear and circular patterns store `isCentered`, `instanceCount` and a distance or angle. A second linear run stores the corresponding `Two` controls.

Need: Save a five-instance pattern with centering disabled and enabled. Compare the parameter rows and instance placements. Repeat with a circular pattern and a second linear direction.

## ONSHAPE-042 — Split front side

Question: Which side of the tool is the front side that `keepFront` keeps in a one-side `PART` split?

Known: A `split` or `splitPart` feature with `splitType` `PART` stores `keepBothSides` and `keepFront`. The feature record names the tool by a query and states no orientation for it. A record with `keepBothSides` false can omit `keepFront`.

Need: Split a block with a plane tool, `keepBothSides` false and `keepFront` true. Repeat with `keepFront` false, and with the plane normal reversed. Compare the kept body with the plane normal in the rollback state before the split.

Conflict: The two sides give complementary kept bodies.

Note: The decoder reads the front side as the side the tool's oriented normal points to, reads an absent `keepFront` as false, and charges `history.split-side-assumed` for each one-side split.

## ONSHAPE-043 — Sketch text metrics and baseline

Question: What units and glyph metric does `ascent` use, which sense does the baseline vector have, and how does `fontName` identify a font?

Known: `BTMSketchTextEntity-1761` stores string fields `text` and `fontName`, numeric fields `baselineStartX`, `baselineStartY`, `baselineDirectionX`, `baselineDirectionY` and `ascent`, and common entity fields `entityId`, `isConstruction`, `parameters` and `controlBoxIds`. Sketch coordinates use metres. The IR text height is cap height.

Need: Create text with flat capital letters and ascenders. Change its font, height and rotation separately. Compare the baseline fields and `ascent` with the glyph outlines and the selected font.

Conflict: Font ascent and cap height can differ.

Note: The glyph outlines of Open Sans have the scale `ascent` / (0.72 × 2048) for each font unit. For another font the decoder reads ascent in metres as cap height. It reads the baseline vector in the text advance direction, and the font name as the IR font identifier. It charges `sketch.text-assumed`.

## ONSHAPE-4065 — Sweep scale interpolation law

Question: How does a `sweep` feature with `hasScale: true` interpolate the cross-section scale from the start of the path to `scaleFactor`?

Known: `sweep` stores Boolean `hasScale` and numeric `scaleFactor` with no stored interpolation-law enum (`onshape.md` §4).

Need: Build a sweep along a straight line with `hasScale: true` and `scaleFactor` equal to `2`, and compare intermediate cross-section radii in the final STEP body at one-quarter, one-half, and three-quarters along the path.

Note: Typed design sweeps with `hasScale: true` assume a linear ramp from `1.0` to `scaleFactor` and charge `sweep.scale-interpolation-assumed`.

## ONSHAPE-4065A — Variable fillet omitted end radius and cross-section defaults

Question: When a variable fillet `vertexSettings` entry names only one endpoint of a selected edge, does the unnamed endpoint take the feature `radius`, and does an omitted `crossSection` on a constant fillet always select `CIRCULAR`?

Known: `fillet` stores `radius`, optional `crossSection`, and (when `isVariable: true`) `vertexSettings` items pairing a `vertex` query with `vertexRadius` (`onshape.md` §4).

Need: Save a variable fillet where one edge has only one vertex item and a distinct feature `radius`, and a constant fillet with `crossSection` omitted; compare final blend radii and cross-section shapes against explicit controls.

Note: The decoder assumes `radius` for an unnamed edge end (`history.fillet-end-radius-assumed`) and `CIRCULAR` for an omitted `crossSection` (`history.fillet-cross-section-assumed`).

## ONSHAPE-4065B — Helix frame on a cylindrical face

Question: Which stored fields establish the advance direction and zero-angle reference of a `helix` defined on a cylindrical face without `axisType`?

Known: A `helix` record with no `axisType` and an `entities` query selecting a cylindrical face stores `helixType: "TURNS"`, `revolutions`, an unused `helicalPitch`, `oppositeDirection`, `startAngle`, and `handedness` (`onshape.md` §4). The face stores its cylinder `origin`, `axis`, and `radius`, with no reference direction.

Need: Build helices on vertical and tilted cylindrical faces with `startAngle` equal to `0` and non-zero, and with `oppositeDirection` toggled. Compare the helix start point and tangent in the exported STEP body against the stored face `axis` and world axes.

Note: The decoder advances along the stored face axis across the axial extent of its boundary edges, takes zero angle from the cross product of the least-magnitude world axis with the face axis, and charges `history.helix-face-frame-assumed`. It turns a nonzero `startAngle` by the right-hand rule about the advance direction, and the same loss names that sense.

## ONSHAPE-4065G — Helix start on an axis line and on a circle

Question: Which stored parameters state the circle of `axisType=CIRCLE` and the radius of `startType=START_ANGLE`, and which direction, origin, and sense do a zero and a positive `startAngle` take?

Known: A `helix` stores `axisType`, `startType`, `startAngle`, `oppositeDirection`, and the `axis` and `startPoint` query lists (`onshape.md` §4). A stored circle has a center, a normal, and a radius. A sketch circle has the sketch x axis, and a circular edge has a stored start point.

Need: Save helices with `START_ANGLE` on a sketch line and on a model edge, and with `CIRCLE` on a sketch circle, a sketch arc, and a circular edge. Use `startAngle` equal to `0` and `30` degrees, both values of `oppositeDirection`, and both values of `handedness`. Compare the start point and the start tangent in the exported STEP body.

Conflict: The angle can turn about the stored axis instead of the advance direction, and can take its sense from `handedness`. An arc can start at its other end.

Note: The decoder reads the radius from `startRadius`, takes the circle from the one query list that selects a circle, and charges `history.helix-start-frame-assumed`.

## ONSHAPE-4065H — Helix end point

Question: Does `endType=END_POINT` fix only the height of a helix, and which parameter stores the point?

Known: A `helix` with `pathType` `TURNS` or `PITCH` stores `endType`, whose `HEIGHT` value uses `height` (`onshape.md` §4).

Need: Save helices whose end point lies off the helix radius, behind the start, and at a different angular position from the end of the turns. Compare the end of the edge in the exported STEP body with the point.

Note: The decoder reads `endPoint`, takes its axial distance from the start as the height, and charges `history.helix-end-point-assumed`.

## ONSHAPE-4065C — Directed sketch region inference and tied-loop selection

Question: Which stored query fields resolve ambiguous circle and ellipse `ORDER` crossings, partial boundary edge lists, whole-loop edge picks, and tied line nets without relying on geometric inference?

Known: `onshape.md` §4 documents canonical circle and ellipse `ORDER` crossing selection (`sketch.region-crossing-order-assumed`), three geometric closures for partial boundaries or whole-loop picks (`sketch.region-boundary-inferred`), and the Euler-count all-faces rule for tied line nets under `qSketchRegion(sketch, true)` (`sketch.region-tied-loops-assumed`). None of these forms stores an explicit face-to-deterministic-ID mapping in the query text.

Need: Save sketches exercising each form with non-symmetric adjacent regions and changed sketch-entity order. Compare deterministic IDs and selected regions in rollback body details against the query payloads. For `ORDER`, include ellipses whose major axis points along the negative sketch x axis and at an oblique angle, each cut by one line, in both line directions.

Conflict: The crossings of an ellipse can count by the counterclockwise angle from the sketch x axis, by the angle from the major axis, by falling angle, or along the crossing line. The stored query does not state which. The decoder uses the angle from the sketch x axis and charges `sketch.region-crossing-order-assumed`.

## ONSHAPE-4065D — Unsupported solid, surface, and shell control conventions

Question: Which sign, material-side, containment, and frame conventions govern `draft`, `rib`, `enclose`, non-default `shell`, `fill`, `boundarySurface`, and `ruledSurface` features?

Known: `onshape.md` §4 records the parameter lists retained natively for `draft` (`draft.form-unsupported`: angle sign and pull-side convention), `rib` (`rib.form-unsupported`: merge scope and wall-side convention), `enclose` (`enclose.cells-unresolved`: cell containment selection), `shell` (`shell.not-supported`: `isHollow` and `oppositeDirection: true`), `fill` (`surface.fill-boundary-unresolved`: traversal and support-side conditions), `boundarySurface` (`surface.boundary-network-unsupported`: u/v profile network), and `ruledSurface` (`surface.ruled-frame-unsupported`: station frames, corner treatment, and vertex overrides).

Need: Save minimal single-feature parts toggling each sign, side, cell, or continuity control separately, with before/after rollback states and final STEP exports.

## ONSHAPE-4065E — Rollback reference-direction convention

Question: Do rollback `PLANE` and `CYLINDER` surfaces and `CIRCLE` edges carry a reference direction outside `normal`/`axis`, or is the frame defined purely by an undocumented canonical basis?

Known: Rollback body-detail responses store `origin` and `normal` for `PLANE`, and `origin`, `axis`, and `radius` for `CYLINDER` and `CIRCLE`, with no stored in-plane or zero-angle reference vector (`onshape.md` §4, `Part Studio rollback evaluations`).

Need: Save a part with planar faces, cylinders, and circular edges rotated to align with each world axis, and compare rollback surface/curve records and exported STEP axis placements.

Note: Rollback evaluations synthesize the reference direction as the axis crossed with world `+X` (or `+Y` when `|axis.x| >= 0.9`) and charge `history.evaluation-reference-direction-assumed`.

## ONSHAPE-047A — Sketch projection of an edge outside the sketch plane

Question: Which direction and which extent does a `PROJECTED` constraint use for an edge that does not lie in the sketch plane?

Known: `projectionType` is `USE` for a curve and `USE_END` for its end. The row stores the source edge or vertex and the sketch entity, and no direction.

Need: Project a tilted line, a circle on a plane that is tilted to the sketch, and a line normal to the sketch. Compare the solved entities with the stored edges.

Conflict: A projection along another direction than the sketch normal gives another curve.

Note: The decoder projects along the sketch normal and keeps the relation only where the solved entity agrees. A tilted circle stays native.

## ONSHAPE-048 — Edge queries without a deterministic id

Question: Which edge does an edge query without a deterministic id select, for each `queryType` and disambiguation?

Known: A `SWEPT_EDGE` query of an extrude can store two sketch curves as `ORIGINAL_DEPENDENCY` originals (`onshape.md`, §3). The two curves share one end, and the rollback state has one straight edge on the line that this end sweeps. `isStart` of a `CAP_EDGE` query states the end of a one-sided or symmetric extrude. It is not settled for an extrude with a second side or a start offset.

Need: Save one body with a fillet on a swept edge and one on each cap edge, active and suppressed. Compare the query text with the deterministic id that the active feature stores. Repeat for an edge from a sketch point, an edge of a closed curve, two curves that share both ends, curves that cross between their ends, and an edge that a later feature splits.

Note: The decoder reads the two-curve `SWEPT_EDGE` form and the `CAP_EDGE` form where exactly one edge matches and charges `history.swept-edge-assumed`. It reads a `SWEPT_FACE` query of one sketch curve where exactly one face matches and charges `history.swept-face-assumed`. It reads a `CAP_FACE` query of a loft by the plane of the section that it names, with the same charge. Each other form is refused.

## ONSHAPE-4408 — Hem fold placement for the outer alignment

Question: Where does the fold of a `sheetMetalHem` with `hemAlignment` `OUTER` lie relative to the selected edge?

Known: `sheetMetalHem` selects `edges` and stores `hemAlignment` with the value `OUTER` or `IN_PLACE`. No parameter of the feature states a fold offset from the selected edge.

Need: Save one hem on the same edge with `hemAlignment` `OUTER` and `IN_PLACE` for each `hemType`. Compare the fold faces and the part extent in the final shape with the selected edge in the rollback state before the hem.

Conflict: A placement at the selected edge can disagree with the final shape that Onshape stores.

Note: The decoder reads the fold as starting at the selected edge and charges `sheet-metal.hem-placement-assumed`.

## ONSHAPE-044 — Legacy symmetric extrusion cap evidence

Known: The decoder reads the `depth` of an `endBound` SYMMETRIC extrude as the
total distance between the caps. For `operationType` NEW, exactly two stored
planes parallel to the sketch plane confirm or refuse this reading.

Need: Save a part with a SYMMETRIC cut and a SYMMETRIC join, with the rollback
state after each feature, and compare the cap distance with `depth`.

Note: Without a confirming state the decoder charges
`history.symmetric-depth-assumed` once for the feature.

## ONSHAPE-4440 — Flange alignment face and height datum

Question: Which face of a `sheetMetalFlange` does `flangeAlignment` `OUTER` or `INNER` keep on the selected edge, and from which point does `distance` run?

Known: `sheetMetalFlange` stores `flangeAlignment` as `INNER`, `OUTER`, `MIDDLE`, or `BEND`, and `distance`, `bendAngle`, and a bend radius (`onshape.md`, `Sheet-metal controls`). No stored field names the face or the height datum.

Need: Save one sheet with a right-angle flange, change only `flangeAlignment` between saves, and compare the positions of the inner and outer flange faces with the selected edge. Repeat with an acute and an obtuse `bendAngle` and compare `distance` with the flange end face.

Conflict: The opposite face reading moves the flange by one sheet thickness.

Note: The decoder reads `OUTER` as the outer face on the edge, `INNER` as the inner face on the edge, and `distance` from the intersection of the outer faces. Each reading charges `sheet-metal.flange-placement-assumed`. A bend whose outer faces are parallel states no height datum.

## ONSHAPE-070 — Region pick that names a construction curve

Question: Which present face does a stored region query select after one of its curves became construction geometry? Do the stored trim vertices constrain it? For a sketch on a face, do the edges of that face also divide the region?

Known: A face query of a sketch region lists its boundary curves, a side for each, and trim vertices that name the curves that meet there. A listed boundary curve or trimming partner can be construction geometry in the solved sketch. `onshape.md` §4 reads such a pick as the one present region that borders, on the stated side, every listed boundary curve that is not construction geometry, and records `sketch.region-construction-assumed`.

Need: Save an extrude of a region beside a line, make the line construction geometry, and save again without a new pick. Do this once with a region on each side of the line, and once on a body face whose edge crosses the region. Compare the end faces with the regions.

## ONSHAPE-075 — Order of two crossings on an edge with one stored end

Question: Does the count of two crossings on a face edge follow the sketch curve or the face edge? Does the count on a conic edge follow the same rule on a clockwise curve, on an ellipse, and on an edge that lists two vertices with an `ORDER`?

Known: A boundary edge can list one `INTERSECT` vertex with a curve that crosses it twice, and an `ORDER` of 0 or 1. `onshape.md` §4 counts the crossings along a directed conic edge where the edge ends at the vertex and against it where the edge starts there, and records `sketch.region-crossing-order-assumed`. On a line edge the count runs along the directed line for both ends. Where the crossing curve is an edge of the sketched face, the count runs along the conic edge for both ends.

Need: Save region picks on a line, an arc drawn in each direction and an ellipse that one circle crosses twice, each with one and with two listed vertices, and one pick where a face edge crosses an arc twice. Compare each `ORDER` with the end face of an extrude.

## ONSHAPE-4065F — Extrude termination on a selected face

Question: Where an extrude ends on a selected face, does the face extend beyond its boundary, and which intersection ends the extrude when its surface has more than one along the travel?

Known: An `UP_TO_SURFACE` extrude stores the face in `endBoundEntityFace`, with an optional `hasOffset`, `offsetDistance` and `offsetOppositeDirection`. It stores no extension control and no intersection choice. A plane that crosses the travel has one intersection. A cylinder can have two.

Need: Save an extrude toward a cylinder that the complete profile meets twice, with the convex half and then the concave half selected. Save an extrude whose profile extends past the boundary of the selected face. Compare the end faces in the rollback state after each extrude.

Conflict: The two intersections of one surface give different lengths.

Note: The decoder reads the face as extended and charges `extrude.face-extension-assumed`. It reads the first intersection and charges `extrude.first-intersection-assumed` where the face is not a stored plane.

## ONSHAPE-045 — Sense of an axis from a circular edge

Question: Which sense does a pattern or revolve take from an `axis` query that selects a circular edge?

Known: The rollback state stores the curve `origin` and `normal`. A full turn of equally spaced instances is the same for both senses.

Need: Pattern one asymmetric body over a partial angle about a circular edge, with `oppositeDirection` false and true. Compare the copy positions with the stored body positions and the stored `normal`.

Conflict: The wrong sense places the instances of a partial turn on the other side of the seed.

Note: The decoder reads the edge on a full-turn circular pattern only.

## ONSHAPE-049 — Region boundary on the edges of the sketched face

Question: How does a region query name a region that edges of the sketched face close, and which face edges does the sketch take?

Known: A sketch stores `disableImprinting`. A region query can list one untrimmed sketch edge that closes no loop with the other sketch curves. The rollback state before the sketch stores the loops of the sketched face with a carrier for each edge. No stored field links the query to those edges.

Need: On one rectangular face, save a sketch with one line across the face, and extrude the region on each side, with `disableImprinting` false and true. Compare the query text and the final body with the stored face loops. Repeat with a face that has a hole in the selected region, and with a sketch loop that crosses the face boundary.

Conflict: Without the face edges the query names no closed region. When the face edges divide a region that the sketch curves close, the query can name the whole region or a part of it.

Note: The decoder uses the face edges when `disableImprinting` is `false` or absent and the sketch curves leave the region open, and charges `sketch.region-face-edge-assumed`. Where the face edges divide a region that the sketch curves close, the decoder reads the one part that borders each listed edge, and charges the same loss. A listed sketch line can cover a straight edge of the sketched face from end to end and run the other way. The decoder then counts the stated side along the face edge, and charges `sketch.region-arrangement-assumed`. A query can list one edge of the sketched face and no sketch curve. It names the edge as the `CAP_EDGE` of an earlier sketch line, alone or in a `MERGE`. The decoder takes the one straight face edge that this line gives along the normal of its sketch, counts the stated side along the stored edge, and charges both losses.

## ONSHAPE-046 — Frame of a construction plane on selected references

Question: Which normal sense, in-plane origin and in-plane axis does a `PLANE_POINT`, `LINE_ANGLE`, `LINE_POINT`, `CURVE_POINT`, `THREE_POINT` or `MID_PLANE` cPlane take, which bisector does a `MID_PLANE` of two inclined planes take, and in which sense about the line does the `angle` of a `LINE_ANGLE` count?

Known: The selected references determine the position and the normal line of the plane, except for two inclined planes, which have two bisector planes. A sketch on the plane stores an attachment frame that is coplanar with the plane.

Need: For each type, place an asymmetric sketch on the plane and save. Repeat with the references selected in another order, with a reversed face or line, and with `flipNormal` and `flipAlignment` changed separately. For `MID_PLANE`, use two planes at 60 degrees. Compare the sketch attachment frames with the references.

Conflict: The normal sense selects the side of an offset plane and the kept side of a split. The two bisectors are perpendicular.

Note: Without a stored sketch frame, the decoder takes the normal of the first plane, the stored direction of the line, the stored curve tangent, or the right-hand normal of the three points in selection order, and charges `plane.frame-assumed`. It states no bisector and charges `plane.frame-unresolved`.

## ONSHAPE-4441A — Off values and scale basis of the shared sheet-metal controls

Question: Which geometry do `clearance`, `flipDirectionUp`, `bendsIncluded` and `tangentPropagation` of a `sheetMetalStart` change, and which length do `defaultBendReliefScale` and `defaultBendReliefDepthScale` multiply?

Known: `sheetMetalStart` stores `clearance` as a length, the other three controls as Booleans, and both scales as unitless quantities (`onshape.md`, `Sheet-metal controls`). It stores these rows for a `THICKEN` process also. No stored field names the length that a scale multiplies.

Need: Save one sheet for each `process`, change one control between saves, and compare the final shapes. For the scales, repeat with a different `thickness` and a different `radius`, and measure the relief width and depth.

Conflict: An off value that changes the final shape needs a loss. A wrong scale basis changes the relief size.

Note: The decoder reads false, an empty query list and a literal zero length as off values without a loss. It keeps every other value as a native option and charges `history.parameter-not-projected`.

## ONSHAPE-050 — Part records without a name

Question: Which stored field links a part record that omits `name` to a final body of the exported STEP file?

Known: A part record states `partId`. A final body in STEP states a name and no part id. An instance states the part name and an instance number, as in `Lid <2>` (`onshape.md`, `Part identity and final geometry`).

Need: Save an assembly with two parts of one Part Studio, rename one instance in the assembly to the name of the other part, and compare the instance names, the part records, and the STEP product names.

Conflict: A renamed instance can state a name that is not the name of its part.

Note: The decoder takes the part name from the instances when all instances of the part agree and the name is unique among the parts and the final bodies, and charges `assembly.part-name-assumed`.

## ONSHAPE-052 — Hole depth from the sketch plane

Question: Where does a `SKETCH` hole start differ from a `PART` start, and which direction does a hole drill from its sketch plane?

Known: A `PART` start measures from the part and a `SKETCH` start from the sketch plane (`onshape.md`). A face of the rollback state in the sketch plane, around a hole position and facing against the drilling direction, puts the part in that plane at the position.

Need: Save blind and through holes with each start for a sketch above the part, inside it, and on a face of one of two stacked bodies, and compare the final shapes.

Conflict: A different start changes the depth of a blind hole and the first body that a hole cuts.

Note: The decoder reads a `SKETCH` start as the part start only where the rollback state shows the part face at every position. That test does not show whether the part also has material above the sketch plane, where a `PART` start can lie higher. The decoder takes the drilling direction as against the sketch normal. Every other `SKETCH` start charges `history.parameter-not-projected`.

## ONSHAPE-051 — Variable fillet radius law between vertices

Question: Which curve does a variable `fillet` follow between two vertex radii with `smoothTransition` false, and with `smoothTransition` true?

Known: The record stores a radius for each vertex and the `smoothTransition` flag (`onshape.md` §4). It stores no interpolation law and no end slopes.

Need: Save one edge with two different vertex radii twice, with `smoothTransition` false and true, and compare the blend radius at intermediate points of each final body.

Note: The decoder reads false as a linear law and true as a smooth law, and charges `history.fillet-interpolation-assumed`.

## ONSHAPE-053 — Flange between two bounding entities

Question: Does a partial `sheetMetalFlange` with two `UP_TO_ENTITY` bounds cover exactly the part of its edge between the two entities, with and without `flipFlangeBounds`, `autoMiter` and `holdAdjacentEdges`?

Known: The record stores a type and an entity for each bound (`onshape.md`, `Sheet-metal controls`). It stores no setback from the edge ends.

Need: Save one edge with a flange between two planes, with each control false and true, and compare the ends of each wall with the planes.

Conflict: A flange that ends elsewhere moves both of its side faces.

Note: The decoder states the setbacks from the stored start and end points of the input edge and charges `sheet-metal.flange-bounds-assumed`. A bound by distance, and a flange with one bound, stay native, because the stored data does not name the end of the edge that they measure from.

## ONSHAPE-054 — Region query that names a curve no file holds

Question: Which face does Onshape select when one boundary of a stored sketch-region query names a sketch entity that the sketch no longer holds?

Known: Such a query can state the other boundaries of the face with their sides (`onshape.md`, sketch-region queries). The stored sketch and its solved sketch hold no entity with the missing id.

Need: Delete and draw again one curve of a selected region, save, and compare the faces that the feature makes with the region that the other boundaries border. Repeat with a divider deleted.

Conflict: A region that Onshape resolves differently gives a different profile.

Note: The decoder takes the one region that borders every other listed curve on its side and has at most one curve that is not listed, and charges `sketch.region-missing-entity-assumed`.

## ONSHAPE-071 — Second extrude direction sense

Question: Does `secondDirectionOppositeDirection` state the second travel in the sense that `oppositeDirection` states the first for every `bodyType`, and for a reversed first side with a false second flag?

Known: The two rows are Booleans. A solid extrude states the sense for the other direction forms (`onshape.md`, Extrude limits).

Need: Save a solid and a surface extrusion with two unequal blind depths, for each value of the two flags, and compare the height ranges of the final bodies.

Conflict: The two senses put the second depth on opposite sides of the sketch plane.

Note: The decoder reads the other forms in the sense of the settled forms, charges `extrude.second-direction-assumed` for a blind second side, and keeps an offset from a face or body native. A solid extrude with two false flags takes the sense of the flag, which only a second side that ends on a face establishes; its blind second side charges the same loss.

## ONSHAPE-047 — Side of an extrusion draft and of an end offset

Question: Does `draftPullDirection: true` make the section of an `extrude` grow or shrink away from the sketch plane, and to which side of the end face does `offsetDistance` move the end?

Known: `extrude` stores `hasDraft`, `draftAngle` and `draftPullDirection`, the same three fields for the second direction, and `hasOffset`, `offsetDistance` and `offsetOppositeDirection` for an end at a face or a body. No field states a side.

Need: Save an extrusion of a circle with a draft of 5 degrees and each value of `draftPullDirection`, and compare the radius of the end cap with the circle. Save an extrusion up to a face with an offset and each value of `offsetOppositeDirection`, and compare the end cap with the face.

Conflict: The opposite reading changes the end section, or moves the end by twice the offset.

Note: The decoder reads `draftPullDirection: true` as a section that narrows away from the sketch plane, and `offsetOppositeDirection: false` as an end before the face. It charges `history.draft-side-assumed` once for a feature with a draft and `history.limit-offset-side-assumed` for a feature with an end offset.

## ONSHAPE-4441 — Sense of the second revolve angle

Question: In which direction does `angleBack` of a `revolve` run from the profile, and how does `startOppositeDirection` change it?

Known: A two-sided revolve stores `hasStartBound`, `startBound`, `angleBack`, and `startOppositeDirection`. The public `opRevolve` documentation gives `angleBack` as the angle where the revolve starts, between 0 and one turn. No stored field of the feature repeats this.

Need: Save one two-sided revolve with an `angle` of 90 degrees and an `angleBack` of 30 degrees, change only `startOppositeDirection` between saves, and measure the turn of the body on each side of the profile.

Conflict: If `angleBack` runs against the turn, the start lies on the other side of the profile.

Note: The decoder reads the angle in the direction of the turn and charges `history.parameter-not-projected`.

## ONSHAPE-066 — Configured suppression without a stored option

Question: Which option selects the suppression of a feature where the current and the default option of the configuration response have different suppressions, and in a Part Studio whose configuration the bundle does not state?

Known: `suppressionState` lists one suppression for each option of a Boolean or list parameter. The configuration string of an `external` entry, or the configuration response of the Part Studio, selects the row (`onshape.md`, feature records). `suppressed` states the last edit.

Need: The feature list and the final bodies of a Part Studio whose current and default options have different suppressions.

Conflict: `suppressed` can state the suppression of another configuration, so a feature can act in the design and not in the stored body.

Note: The decoder takes the row of the current option, or `suppressed` where the bundle states no option, and charges `history.suppression-configuration-assumed`. For a configured parameter it takes the row of the current option and charges `history.parameter-configuration-assumed`.

## ONSHAPE-076 — Boolean scope query without a deterministic id

Question: Which bodies do the `booleanScope` queries select when they store query texts and no deterministic id?

Known: A feature with such a query can change the only body of the state before it. A state with several bodies does not show which of them the query names.

Need: A Part Studio with several bodies and a Boolean on one of them, saved so that its scope query stores no id, with the bodies before and after the feature.

Conflict: A wrong target changes another body.

Note: The decoder reads the only body of the state before the feature and charges `history.scope-body-assumed`. With several bodies the scope stays unread.

## ONSHAPE-077 — Region of a query that several regions fit

Question: Which region does one region query name when its boundary description fits several regions of the sketch and it stores no deterministic id?

Known: The stored bodies before and after the step state the union of the selected regions. It does not state which query names which region.

Need: A sketch with several regions along one line, and one region query of each of them, saved without deterministic ids.

Conflict: A later change of the sketch can add or remove a region that only the query tells apart.

Note: The decoder reads the regions that the stored bodies show as the selection and charges `sketch.region-result-assumed`. Where the bodies do not show them and no listed edge states an end, the decoder takes every region that borders each listed edge on the stated side, and charges `sketch.region-shared-edge-assumed`.

## ONSHAPE-078 — Body of a query that names its maker

Question: Which body does a `SWEPT_BODY` or `COPY` query without a deterministic id select when the feature that it names made several bodies?

Known: A query with an id that names a feature that made one body selects that body. A feature with the operation `ADD` can make a new body beside one that joins an earlier body. A `COPY` query with an id selects one of the bodies that the pattern made.

Need: An extrude of two separate regions and a pattern with three instances, each followed by a Boolean on one of the new bodies, saved so that its query stores no id.

Conflict: A wrong body changes another part.

Note: The decoder reads the body where the named feature made one new body and no other body of it can have joined an earlier one, and charges `history.made-body-assumed`. Otherwise the query stays unread.

## ONSHAPE-079 — Bodies of a union whose queries store no id

Question: Which body does each `tools` query of a union select when it stores no deterministic id?

Known: In a union whose queries store ids, the ids are those of the bodies that the union removes or changes.

Need: A union of three bodies beside one body that it does not select, and a union at the last feature that selects two of three bodies, each saved so that its queries store no id.

Conflict: At the last feature, two queries can select one body, and one body can stay out of the union.

Note: The decoder reads the changed bodies, in no stated order, and charges `history.union-bodies-assumed`.

## ONSHAPE-080 — Sketch frames of another configuration

Question: For which configuration does `sketches.json` state the sketch frames and the solved geometry?

Known: In a Part Studio whose current option is not the default one, a stored frame can lie beside the sketched face of the stored rollback state, parallel to it.

Need: A Part Studio with a list parameter that changes the height of a block and the size of a sketch on its top face, captured with the current option unlike the default one.

Conflict: The solved geometry of a sketch can be that of the default configuration also where its frame lies on the face.

Note: The decoder moves the frame onto the face along its normal, turns a frame that looks into the material to the outward normal, takes the solved geometry as it is, and charges `sketch.plane-assumed`.

## ONSHAPE-081 — Stroke numbers of a sketch text

Question: How does `.sketch_text.stroke-<n>` number the strokes of a text, and which face does each side of a stroke border?

Known: In a text of one character with one outer outline, side `-1` of stroke `0` borders the character, with its counters open.

Need: Extrude single characters of a text of several characters, a character with two outer outlines, and a counter alone, and compare the stored queries with the faces of the resulting bodies.

Conflict: A number can count the curves of an outline, the outlines of a character or the characters of the text.

Note: The decoder reads stroke `0` of a one-character text on side `-1`, charges `sketch.region-boundary-inferred`, and refuses every other stroke pick.

## ONSHAPE-082 — Side of a whole circle or ellipse between two regions

Question: Which region does a query select that lists one whole circle or ellipse that no other curve meets, with side `1` or `-1`?

Known: The side `1` and the side `-1` can both name the region around the circle.

Need: A sketch with a circle inside a rectangle, with the circle drawn about its center and through three points, and one extrude of the disc and one of the region around it for each. Compare the stored sides with the end faces.

Conflict: The disc and the region around it are two different profiles.

Note: The decoder takes the region that the stored bodies show. Where they show none, it takes the disc for `1` and the region around it for `-1`, and charges `sketch.region-ring-side-assumed`. The rest of the sketched face is a region around the circle too. Where the edges of that face are unread, or the sketch has no arrangement, the decoder charges the same loss.

## ONSHAPE-083 — Loop without coedges on a surface without an equation

Question: Which vertex is the loop without coedges of a face whose surface type is `OTHER`?

Known: On a cone, the loop without coedges is the tip. On a plane, it is a point where another part of the body touches the face.

Need: A body with a pointed face of type `OTHER` and a second point that no edge ends on. Compare the two vertices with the tip of the face.

Conflict: A vertex that belongs to another shell of the body can be the only one left.

Note: The decoder reads the one vertex that is left as the one loop that is left, and charges `history.evaluation-boundary-vertex-assumed`.

## ONSHAPE-061 — Vertex sides on ellipses and clockwise arcs

Question: Does the `INTERSECT` vertex side `1` mark the end of the kept part of an ellipse and of a clockwise arc, as it does of a counterclockwise circle?

Known: On counterclockwise circles and arcs the faces of the resulting bodies show that `-1` marks the start and `1` the end (`onshape.md`, directed trimmed sketch regions). No stored state that shows a trimmed ellipse or a trimmed clockwise arc was available.

Need: Extrude regions that a part of an ellipse and a part of a clockwise arc bound, each longer and shorter than half a turn, and compare the faces of the resulting bodies with the vertex sides.

Conflict: The opposite reading keeps the other part of the curve and gives another profile.

Note: The decoder reads the stored direction of the curve and charges `sketch.region-arc-sense-assumed`.

## ONSHAPE-073 — Regions of a sketch on a face with inner loops

Question: Does the stored query of a sketch region name an edge of the sketched face that lies inside the listed sketch curves?

Known: The edges of the sketched face divide the regions of a sketch with `disableImprinting` false (`onshape.md`). A region query lists the sketch curves of its outer loop.

Need: Draw a circle around a hole of a planar face, extrude the region between the circle and the hole, and compare the stored query and the faces of the final body with those of the same sketch on a face without a hole.

Conflict: A region that the sketch curves close alone fills the hole of the face.

Note: The decoder compares a region with the edges of the sketched face where the query does not list the complete boundary. It states a complete listed boundary without that comparison.

## ONSHAPE-074 — Second direction of a sheet-metal extrusion

Question: On which side of the sketch plane does the second end of a `sheetMetalStart` extrusion lie for each value of `oppositeExtrudeDirection` and `secondDirectionOppositeDirection`?

Known: The record stores both flags as Booleans and both depths. A solid `extrude` settles the sense of its own flags (`onshape.md`, Extrude limits), but it names its first flag `oppositeDirection`.

Need: Save a sheet-metal extrusion of one line with two unequal blind depths for each value of the two flags, and compare the height ranges of the final bodies.

Conflict: The two senses put the second depth on opposite sides of the sketch plane.

Note: The decoder keeps such an extrusion native and charges `sheet-metal.form-native`.
