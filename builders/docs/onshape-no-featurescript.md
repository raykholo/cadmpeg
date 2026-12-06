# Onshape selection queries without FeatureScript evaluation

BUILDER_VERSION remains 2026.12.05.40. No live requests were made.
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
| probe | NotScripted: no mapped REST endpoint for reference-face area and edge length |

Both BTMIndividualQueryWithOccurrence-811 and BTMInferenceQueryWithOccurrence-1083 inherit
queryString from BTMIndividualQueryBase-139 in the supplied OpenAPI schema. No assembly
selector requires a deterministic-ID REST fallback. The mock trusts query predicates and
retains the posted expressions, supplying synthetic IDs and frames only to its feature simulation.
Feature regeneration ERROR/WARNING remains the selection failure check; REST-resolved singleton
rows still have the exactly-one check.

## Recipes still NotScripted

- P05e, P05f: offset-and-angle chamfer needs reference-face area and edge-length probes; standard selection queries return no measurements and REST has no mapped probe endpoint
- P15b: face appearance: this builder sets appearance through the part metadata endpoint, which addresses parts only (iden p/pi); it writes no face appearance
- X10f: coil size type spiral (a flat spiral) is not implemented; cached featurespecs library 3132 exposes PathType only TURNS/PITCH/TURNS_PITCH and EndType HEIGHT/END_POINT, with no Spiral enum; endRadius does not establish a zero-height spiral, and a finite fit-point spline cannot preserve the Archimedean curve length exactly
- S02h: Onshape sheetMetalStart defaultBendReliefDepthScale accepts 1.0 to 5.0 times the sheet thickness (library 3132); the recipe needs 0.5
- S04c: Onshape sheetMetalHem SMHemType has only STRAIGHT, ROLLED and TEAR_DROP; no double hem; recipe leaves both lengths and gaps default and supplies no geometric answer key establishing equivalence of two consecutive hems
- A04a, A04b: constraint angle: Exact face angle alone leaves five degrees of freedom. builders/tests/onshape_assembly_featurespecs.json mate offers PLANAR (three freedoms) or FASTENED (zero) with rotationType ABOUT_X/Y/Z and rotation, but neither preserves the angle-only constraint freedoms; geometryMate only provides tangent contact
- A08a, A08b: model_state: model states need a configured suppression on an assembly instance (ring suppressed in second); this builder posts the Model state list input as a BTMConfigurationParameterEnum-105 table on the assembly element, but the only instance suppression it writes is POST /modify suppressionStates, which carries a plain true/false value per instance id and no configured value. The public API schema gives BTMSuppressionStateConfigured-2598 (configurationParameterId, values of BTMConfiguredValueByEnum-1923) as the suppressionState of an assembly tree instance, but no endpoint this builder drives writes an instance's suppressionState, and no stored read shows that field on a Model state assembly. Read an assembly whose instance suppression is configured by Model state (GET /assemblies/d/{did}/w/{wid}/e/{eid} and its /features) to ground the field and its shape
- A09a, A09b: view_representation: view representations require saved assembly display states, not transient occurrence hidden flags; builders/tests/onshape_featurespecs.json contains no assembly display-state write schema. REST write availability is unverified; this is not evidence that Onshape lacks it
- A23b: this builder scripts no virtual component: no endpoint it drives turns a linked instance into a local copy of its source
- A24a, A24b: the flexible state of a subassembly instance is a property whose endpoint and field name are not grounded; dragging a part of a flexible subassembly needs the flexible state of the subassembly instance and a mate inside it, neither of which is in the instance, transform and mate vocabulary this builder drives

Total: 213 recipes, 15 NotScripted.

## Offline validation

- The six requested builder test modules: 161 tests passed.
- Browser discovery: 45 tests passed.
- Final selector, btType and circular-pattern checks: 16 tests passed, including
  three new selector regressions (164 distinct builder tests overall).
- `python3 builders/gen/generate.py`: succeeded; validated all specs and wrote
  coverage plus 54 generated files (198 scripted Onshape recipes, 15 NotScripted).
- `python3 builders/gen/onshape_recipes.py`: succeeded; portal list refreshed.
- `git diff --check`: passed.

Temporary test output used `.lane/nofs3-tmp` to follow the lane's first rule,
which takes precedence over the brief's `/var/tmp/fleet/onshape/nofs3-tmp` path.
No live Onshape validation was performed.
