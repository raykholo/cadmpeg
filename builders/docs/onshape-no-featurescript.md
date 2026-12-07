# Onshape selection queries without FeatureScript evaluation

BUILDER_VERSION is 2026.12.06.4. No live requests were made.
`S(E)` below means `qOwnedByBody(qAllModifiableSolidBodies(), EntityType.E)`;
points carry millimeter units, directions are unit vectors.

| Selector kind | Query expression or REST path |
| --- | --- |
| face | `qContainsPoint(qUnion([qParallelPlanes(S(FACE), plane(point, normal)), qSubtraction(S(FACE), qGeometry(S(FACE), GeometryType.PLANE))]), point)`; frame from recipe point, normal and normalized cross(normal, X) (Y when nearly parallel to X) |
| edge, dir | `qContainsPoint(qParallelEdges(S(EDGE), direction), point)` |
| edge, tangent (circular recipe picks) | `qContainsPoint(qGeometry(S(EDGE), GeometryType.CIRCLE), point)` |
| vertex | `qContainsPoint(S(VERTEX), point)` |
| circle_axis | `qNthElement(qCoaxial(qGeometry(S(EDGE), GeometryType.CIRCLE), line(origin, direction)), 0)` (first matching circular edge, as before) |
| plane | `qCreatedBy(makeId("Top"/"Front"/"Right"), EntityType.FACE)` |
| origin | `qCreatedBy(makeId("Origin"), EntityType.VERTEX)` |
| cplane | cached OFFSET feature query and computed frame |
| sketch_edge | `sketchEntityQuery(makeId(feature), EntityType.EDGE, name)` |
| sketch_point / sketch_points | `sketchEntityQuery(makeId(feature), EntityType.VERTEX, name)`; positions from saved sketch entities |
| region | `qContainsPoint(qSketchRegion(makeId(feature)), point)` |
| created | `qCreatedBy(makeId(feature), EntityType.type)` |
| bodies | `GET /partstudios/d/{did}/{wvm}/{wvmid}/e/{eid}/bodydetails?includeGeometricData=true`, solid IDs; callers also need counts and before/after ID sets |
| chamfer reference face | `qLargest(qAdjacent(edgeQuery, AdjacencyType.EDGE, EntityType.FACE))` in `directionOverrides` |

Both BTMIndividualQueryWithOccurrence-811 and BTMInferenceQueryWithOccurrence-1083 inherit
queryString from BTMIndividualQueryBase-139 in the supplied OpenAPI schema. No assembly
selector requires a deterministic-ID REST fallback. The mock trusts query predicates and
retains the posted expressions, supplying synthetic IDs and frames only to its feature simulation.
Feature regeneration ERROR/WARNING remains the selection failure check; REST-resolved singleton
rows still have the exactly-one check.

P05e/f previously measured the reference face before and after chamfering and
compared area loss with edge length times the desired setback, retrying flipped.
The shared P01a base is 20 × 30 × 10 mm: the top reference face has area
600 mm², the other adjacent face 200 mm², and the selected edge is 20 mm long.
The consuming chamfer now selects the largest adjacent face as its direction
override. P05e uses distance 2 mm and angle 30°; P05f reverses direction.
The other setback is 2 tan(30°), so both remove 23.094 mm³, matching the shared
answer key's 5976.91 mm³. No measurement request or retry is needed.

## Recipes still NotScripted

- P15b: face appearance: this builder sets appearance through the part metadata endpoint, which addresses parts only (iden p/pi); it writes no face appearance
- X10f: coil size type spiral (a flat spiral) is not implemented; cached featurespecs library 3132 exposes PathType only TURNS/PITCH/TURNS_PITCH and EndType HEIGHT/END_POINT, with no Spiral enum; endRadius does not establish a zero-height spiral, and a finite fit-point spline cannot preserve the Archimedean curve length exactly
- S02h: Onshape sheetMetalStart defaultBendReliefDepthScale accepts 1.0 to 5.0 times the sheet thickness (library 3132); the recipe needs 0.5
- S04c: Onshape sheetMetalHem SMHemType has only STRAIGHT, ROLLED and TEAR_DROP; no double hem; recipe leaves both lengths and gaps default and supplies no geometric answer key establishing equivalence of two consecutive hems
- A04a, A04b: constraint angle: Exact face angle alone leaves five degrees of freedom. builders/tests/onshape_assembly_featurespecs.json mate offers PLANAR (three freedoms) or FASTENED (zero) with rotationType ABOUT_X/Y/Z and rotation, but neither preserves the angle-only constraint freedoms; geometryMate only provides tangent contact
- A08a, A08b: model_state: model states need a configured suppression on an assembly instance (ring suppressed in second); this builder posts the Model state list input as a BTMConfigurationParameterEnum-105 table on the assembly element, but the only instance suppression it writes is POST /modify suppressionStates, which carries a plain true/false value per instance id and no configured value. The public API schema gives BTMSuppressionStateConfigured-2598 (configurationParameterId, values of BTMConfiguredValueByEnum-1923) as the suppressionState of an assembly tree instance, but no endpoint this builder drives writes an instance's suppressionState, and no stored read shows that field on a Model state assembly. Read an assembly whose instance suppression is configured by Model state (GET /assemblies/d/{did}/w/{wid}/e/{eid} and its /features) to ground the field and its shape
- A09a, A09b: view_representation: view representations require saved assembly display states, not transient occurrence hidden flags; builders/tests/onshape_featurespecs.json contains no assembly display-state write schema. REST write availability is unverified; this is not evidence that Onshape lacks it
- A23b: this builder scripts no virtual component: no endpoint it drives turns a linked instance into a local copy of its source
- A24a, A24b: the flexible state of a subassembly instance is a property whose endpoint and field name are not grounded; dragging a part of a flexible subassembly needs the flexible state of the subassembly instance and a mate inside it, neither of which is in the instance, transform and mate vocabulary this builder drives

Total: 213 recipes, 13 NotScripted.

## Offline validation

- Six requested builder test modules: 164 tests passed.
- Recorded P05e/f payload regression: passed.
- Both generators succeeded; coverage and portal list refreshed.
- git diff --check: passed.

Temporary output used .lane/p05ef-tmp per the lane's first rule and was
removed after testing. No live requests were made. Offline btType checks pass.
