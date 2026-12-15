# Solid Edge 2026 installed API audit

Generated script: [build_solidedge.ps1](https://fixtures.dutchmancad.xyz/builders/solidedge/build_solidedge.ps1).

All signatures below were read by reflection from the installed Solid Edge 2026 type libraries. They are metadata, not copied vendor documentation or sample code. The implementation is original. Runtime discovery follows the attached application's executable directory, loads installed libraries with LoadTypeLibEx, and converts references in memory with TypeLibConverter. No SDK or redistributed interop binaries are required.

Measured constants: ordered modeling mode is 2; a closed profile uses End(1). A connected open trace uses End(12), combining single-chain and no-self-intersection validation. Two-dimensional line endpoints are 0/1; arc endpoints are 1/2. Three-dimensional sketch endpoints use Sketch3DKeypointType start=1/end=2. These are different enum families.

Array descriptors preserve imported interface types. Profile[] is required for the base extrusion's by-reference array. Homogeneous feature arrays retain their own interfaces. The installed MirrorCopies.Add VARIANT also accepts Object[] containing mixed Hole/Pattern features; mirroring Pattern[] alone does not reproduce that mixed operation. Double[], Int32[] and enum arrays retain numeric element types. The recording mock rejects untyped arrays with DISP_E_TYPEMISMATCH (0x80020005) before recording the call. Edge, vertex, face, occurrence, profile and body collection inputs retain their interface arrays, including pattern curve/fill overloads and rigid-set/cam/path relations. Threads.AddEx uses Face[] for both cylinder arrays; refusal is reported rather than retried with Object[]. Multi-body cutouts use Profile[] and Body[]. The mixed-feature MirrorCopies VARIANT and section-origin variant payloads retain their measured shapes.

Flanges require the complete audited sixteen-argument call, including the full-edge extent code 134, the no-offset offset type code 44, and an offset value of 0. Omitting optional fields can create a failed, unchanged-volume feature. Edge flanges go through the multi-edge flange command (twenty-six arguments), one edge per feature. Its height-measurement argument is the sixth optional one: the outer-face choice gives the recipes' heights (20 on a 2 mm sheet reaches z 20), the inner-face choice is the alternative datum, and leaving it out behaves like the inner-face choice (z 22); a left/right side value there makes the feature fail. Material-outside bend positioning is the thickness-side argument. Partial widths use the from-end extent types with the width or offsets in the two trailing numbers, and the flange's extent is read back from the body faces.

Multi-edge flanges are built one native edge at a time. CloseCorners.Add selects the short thickness edge at the remaining flat base corner, not an upright flange edge. Round, square and intersect treatments carry native gap and size values. Hems use the installed typed fourteen-argument interface; open-hem straight length converts the requested outside datum by subtracting radius plus thickness. Selecting the inner or outer free edge controls folding direction. A flat pattern uses all four Add arguments through the imported interface and then reactivates the folded model.

Body.GetRange can overestimate variable-blend bounds. Acceptance uses Body.GetExactRange. Volume remains an actual body measurement; geometry mismatches are failures, not tolerance changes. A solid creation must change measured volume (increase for additions). Native status is additionally checked at the sheet-feature interfaces where the returned status is reliable. The final answer-key and assembly relationship gates are independent of successful saves.

Assembly AddPlanar needs an explicit NormalsAligned setter after creation. AddAngular's measuring elements are the occurrences; using topology references there produces a missing-geometry relation. Insert uses cylindrical-face axial alignment plus a planar end-face relation. A named, saved assembly is required before family-member and configuration operations. A suppressed/excluded component is absent from the active Occurrences count. Joint acceptance checks status=solved and detailed status=solved, retained native references/owners, numeric relation inputs and counts.

The requested bend-transition choice has no native ordered Flange member or creation argument in the installed inventory. An explicit COM setter probe rejects that member; the recipe reports this specific limitation rather than silently omitting it.

Representative installed signatures:

```text
SolidEdgeFramework.Variables.Add(pName:String, pFormula:String, UnitsType:Object?) -> Object
SolidEdgeFramework.Variables.Query(pFindCriterium:String, NamedBy:Object?, VarType:Object?, CaseInsensitive:Object?) -> Object
SolidEdgeGeometry.Body.GetExactRange(MinRangePoint:Double[]&, MaxRangePoint:Double[]&) -> Void
SolidEdgePart.Flanges.Add(pLocatedEdge:Object, FlangeSide:FeaturePropertyConstants, FlangeLength:Double, ThicknessSide:Object?, InsideRadius:Object?, DimSide:Object?, BRType:Object?, BRWidth:Object?, BRLength:Object?, CRType:Object?, NeutralFactor:Object?, BnParamType:Object?, BendAngle:Object?, FlangeType:Object?, OffsetType:Object?, OffsetValue:Object?) -> Flange
SolidEdgePart.Hems.Add(InputEdge:Object, HemType:HemFeatureConstants, BendRadius1:Double, FlangeLength1:Double, BendSide:HemFeatureConstants?, BRType:HemFeatureConstants?, MiterType:HemFeatureConstants?, BendRadius2:Double?, FlangeLength2:Double?, SweepAngle:Double?, MiterAngle:Double?, BRWidth:Double?, BRLength:Double?, NeutralFactor:Double?) -> Hem
SolidEdgePart.FlatPatterns.Add(ReferenceEdge:Object, ReferenceFace:Object?, ReferenceVertex:Object?, ModelType:Object?) -> FlatPattern
SolidEdgeAssembly.Relations3d.AddPlanar(Plane1:Object, Plane2:Object, NormalsAligned:Boolean, ConstrainingPoint1:Double[]&, ConstrainingPoint2:Double[]&) -> PlanarRelation3d
SolidEdgeAssembly.Relations3d.AddAxial(Axis1:Object, Axis2:Object, NormalsAligned:Boolean) -> AxialRelation3d
SolidEdgeAssembly.Relations3d.AddAngular(Element1:Object, Element2:Object, ReverseElement1Direction:Boolean, ReverseElement2Direction:Boolean, MeasureElement1:Object, MeasureElement2:Object, Angle:Double, MeasureToPositiveSide:Boolean, MeasureFromPositiveSide:Boolean, MeasureCCW:Boolean) -> AngularRelation3d
SolidEdgeAssembly.Relations3d.AddTangent(Element1:Object, Element2:Object, ConstrainingPoint1:Double[]&, ConstrainingPoint2:Double[]&, Offset:Double, IsHalfSpacePositive:Boolean) -> TangentRelation3d
SolidEdgeGeometry.CurveBody.GetExactRange(MinRangePoint:Double[]&, MaxRangePoint:Double[]&) -> Void
SolidEdgePart.FlatPatternModels.Add(DesignModel:Object) -> FlatPatternModel
SolidEdgePart.CloseCorners.Add(InputEdge:Object, ClosureType:Object?, TreatmentType:Object?, TreatmentDiameter:Double?, CornerGap:Double?, OverlapRatio:Double?, Offset:Double?, RectWidth:Double?, CutAngle:Double?) -> CloseCorner
```

Compile gates validate the complete generated VB module under VB10 syntax; unavailable Framework type-library import facilities have throwing compile-only stubs on the Linux gate host. The mocks do not execute a CAD kernel or establish real marshaling or geometric validity. Real recipe verdicts, numbers, probes and remaining work belong in the operator's private running report.

Measured on the installed 2026 CE (11-21): `Body.Volume` is a reduced-accuracy value; `Body.ComputePhysicalProperties(1.0, 1.0, ...)` returns the exact volume (a corner sweep reads 300.254 versus 299.430, a mitered pair of extrusions 299.901 versus 299.430). A connected 3D polyline sweeps as `Models.AddSweptProtrusion` with an edge-based trace curve (the edges of the composite curve derived from the 3D sketch) and one profile-based section. Reading `Status` on a good partial-flange feature can raise an intermittent E_FAIL. `Documents.Open` reopens saved native files; a STEP re-enters with `Documents.OpenWithTemplate(step, metricTemplate, False)` (plain `Open` raises E_FAIL).

Measured on the installed 2026 CE (11-23), beyond the flange facts above: the profile closed check returns a failure for a loop inside a loop unless nesting is allowed in the same check value; a 2D line has no construction property (the profile's toggle command makes one); `Profile.ProjectEdge` puts a model edge into a sketch as geometry; `Models.AddFiniteExtrudedProtrusion` takes the from and to planes after its distance; the general `Models.AddExtrudedProtrusion` call takes both directions' extents and a draft treatment; `Models.AddBody` before a protrusion keeps it a separate body; `Intersects.Add`, `Splits.Add` (plane tool, or the body of an extruded construction surface), `BooleanFeatures.Add` (subtract with a plane and a side) and `SplitFaces.Add` take typed object arrays of bodies, faces and tools; `Models.AddFiniteBaseHelix` builds the helix protrusion; with several bodies the exact physical-properties call reports the whole part for each body, so `Body.Volume` is read per body.

The flat spiral coil (X10f), measured on our test PC on 2026-11-24 with 13 probe runs: `Constructions.HelicalCurves.AddSpiralCurve` (the collection is on `Constructions`, not on the part) builds the curve only when its axis is an edge of a design body or the base coordinate system's axis (`CoordinateSystems.Item(1).Axis(2)` for Y); a profile's axis of revolution, a 2D or 3D sketch line and an edge of a construction surface all leave it failed (`igFeatureFailed`, no edges). The base plane must contain the axis (XY or YZ for Y); the plane square to the axis fails. The start is a space point (`igSpacePoint`, no vertex) at the circle center, with the start and end diameters 2r and 2(r + pitch x turns). About the coordinate-system Y axis, `RightHanded` False winds it right-handed about +Y (from +X toward -Z first; the builder checks a quarter-turn point inside the wire). The curve sits at the far end of the coordinate-system axis (y 30), but sweeping the sketch circle along its one edge puts the solid through the circle: y -1..1, size 59.507 x 2 x 57.017 (the answer key's spiral is 59.512 x 2 x 57.023), 3 faces, 1575.62 mm3. That is 0.22% under a sweep square to the path (pi x 503.09 = 1580.5; Solid Edge reads its own curve as 503.075 mm) because the circle stays in its sketch plane, 4.55 degrees off square at the start, as the helix recipes X10a-e (789.57). Late-bound `HelicalCurve.Edges` raises a type mismatch; the imported signature works.

## Measured Solid Edge 2026 call contracts

The following findings were measured on Solid Edge 2026. Evidence citations name the
reflection inventory or individual probe records; they distinguish installed metadata,
accepted calls and geometry/read-back results. Probe source alone does not establish a
successful runtime result. Lengths in these calls are in meters and angles in radians.

### Arrays and feature creation

Measured on Solid Edge 2026: an untyped VB `Object()` containing COM objects is not a
substitute for an array of the imported interface type. Such calls can raise
`DISP_E_TYPEMISMATCH` (0x80020005) or `E_INVALIDARG` (0x80070057). Use the builder's
`TypedArray` helper to construct the required element type. An `Object[]` explicitly
required by a reflected signature remains an object array; do not replace every array
with one universal interface type. The existing mixed-feature mirror exception above
still applies.

| Builder call | Measured Solid Edge 2026 contract |
| --- | --- |
| Base extrusion | Pass imported `Profile[]` for the profile array. |
| `Rounds.Add` | `Rounds.Add(1, TypedArray("Edge", edges), radii)` groups the selected edges into one edge set; `radii` is a `Double[]`, for example `{0.002}`. The first argument counts edge sets, not individual edges. The one-, two- and three-edge probes saved and reopened successfully. |
| `Rounds.AddVariable` | Edge and vertex arrays use imported `Edge[]` and `Vertex[]`; vertex radii use `Double[]`. |
| `Patterns.AddByRectangular` / `AddByCircular` | The reflected feature argument is `Object[]`; circular axis coordinates are `Double[]`. PatternMethod belongs to `PatternOffsetTypeConstants`: use `sePatternFixedOffset`, not a feature-property constant. |
| `ExtrudedCutouts.AddFiniteMultiBody` / `AddThroughAllMultiBody` | The installed signature requires by-reference `Object[]` profile and target-body arrays. The builder invokes the imported collection interface for these calls. Supply both counts and the selected bodies explicitly. |
| `Threads.AddEx` | Cylinder and end-face selections are arrays, even for one cylinder; the builder supplies object arrays and the physical-thread Boolean. Accepted thread-table setters alone do not prove thread creation. |

Sources, measured on Solid Edge 2026: `se-api-signatures.txt` entries for `Rounds`,
`Patterns`, `ExtrudedCutouts` and `Threads`; `dr1271a_tail.vb` with
`seb-dr1271a.txt` (round SAVED/REOPEN records); `dr1271b_tail.vb` (pattern enum
selection); `dr1273_tail.vb` and `seb-dr1273.txt` (array and thread trials).

The relevant installed signatures measured on Solid Edge 2026 are shown below.
`&` denotes a by-reference parameter. For `Rounds.Add`, the four trailing Object
arguments are optional; the successful probe uses the first three arguments.

```text
Rounds.Add(NumberOfEdgeSets:Int32, EdgeSetArray:Object, RadiusArray:Object, RollAcrossTangentEdges:Object?, RollOrCapAcrossSharpEdges:Object?, RollAlongBlendEdges:Object?, ApplyVertexBlends:Object?) -> Round
Rounds.AddVariable(NumberOfEdgeSets:Int32, EdgeSetArray:Object[]&, NumberOfVertices:Int32, VertexArray:Object[]&, VertexRadiusArray:Double[]&, RollAcrossTangentEdges:Object?, RollOrCapAcrossSharpEdges:Object?, RollAlongBlendEdges:Object?, ApplyVertexBlends:Object?) -> Round
Patterns.AddByRectangular(NumberOfFeatures:Int32, FeatureArray:Object[], ReferencePlane:Object, XDirectionCount:Int32, YDirectionCount:Int32, XDirectionSpacing:Double, YDirectionSpacing:Double, RectangleAngle:Double, PatternMethod:PatternOffsetTypeConstants, ReferenceIndex:Int32) -> Pattern
Patterns.AddByCircular(NumberOfFeatures:Int32, FeatureArray:Object[], ReferencePlane:Object, RadialCount:Int32, AngleSpacing:Double, AxisPoint:Double[], PatternMethod:PatternOffsetTypeConstants, CurveDirection:PatternCurveAnchorSideConstants, ArcPattern:Boolean) -> Pattern
ExtrudedCutouts.AddFiniteMultiBody(NumberOfProfiles:Int32, ProfileArray:Object[]&, ProfileSide:FeaturePropertyConstants, ProfilePlaneSide:FeaturePropertyConstants, Depth:Double, NumberOfBodies:Int32, BodyArray:Object[]&) -> ExtrudedCutout
ExtrudedCutouts.AddThroughAllMultiBody(NumberOfProfiles:Int32, ProfileArray:Object[]&, ProfileSide:FeaturePropertyConstants, ProfilePlaneSide:FeaturePropertyConstants, NumberOfBodies:Int32, BodyArray:Object[]&) -> ExtrudedCutout
ExtrudedCutout.GetBodyArray(MultiBodyCut:Boolean&, NumberOfBodies:Int32&, BodyArray:Object[]&) -> Void
ExtrudedCutout.SetBodyArray(MultiBodyCut:Boolean, NumberOfBodies:Int32, BodyArray:Object[]&) -> Void
Hole.GetBodyArray(MultiBodyCut:Boolean&, NumberOfBodies:Int32&, BodyArray:Object[]&) -> Void
Hole.SetBodyArray(MultiBodyCut:Boolean, NumberOfBodies:Int32, BodyArray:Object[]&) -> Void
Round.Suppress -> Boolean (get/set)
Threads.AddEx(HoleData:Object, NumberOfCylinders:Int32, CylinderArray:Object, CylinderEndArray:Object, bPhysicalThread:Boolean, Reserved1:Object, Reserved2:Object) -> Thread
HoleDataCollection.Add(HoleType:FeaturePropertyConstants, HoleDiameter:Double, CounterboreDiameter:Object?, CounterboreDepth:Object?, CountersinkDiameter:Object?, CountersinkAngle:Object?, BottomAngle:Object?, TreatmentType:Object?, TaperMethod:Object?, Taper:Object?, ThreadMinorDiameter:Object?, ThreadDepthMethod:Object?, ThreadDepth:Object?, VBottomDimType:Object?, TaperDimType:Object?, CounterboreProfileLocationType:Object?, TaperLValue:Object?, TaperRValue:Object?, ThreadExternalDiameter:Object?, ThreadDescription:Object?, IgnoreSavedDefaultValues:Object?) -> HoleData
HoleData.ThreadDataByDescription -> String (set only)
```

`GetBodyArray` reads the multibody flag, target count and target array;
`SetBodyArray` supplies those values. Their presence is measured metadata
(`se-api-signatures.txt`), not proof that every late-bound invocation marshals correctly.
The multibody trial in `seb-dr1273.txt` stopped at “expected two separate Models; got 1”,
so it does not establish a successful multibody creation or getter result.
The builder attempts the getter through dispatch and then reflection, and checks
per-body faces and volumes if neither invocation works. `Round.Suppress` is a native
Boolean property, not deletion: the builder requires True on read-back, an unchanged
Rounds count and restored sharp-edge volume. Its installed get/set signature was
measured on Solid Edge 2026; the recipe acceptance requirements remain distinct from
that metadata evidence.

### Hole and thread constants

These `FeaturePropertyConstants` values were measured on Solid Edge 2026
(`seb-dr1272c.txt`, ENUM record). Hole type and thread treatment are separate choices;
do not assume they form one contiguous range.

| Constant | Value |
| --- | --- |
| `igRegularHole` | 33 |
| `igCounterboreHole` | 34 |
| `igCountersinkHole` | 35 |
| `igCounterdrillHole` | 36 |
| `igTappedHole` | 37 |
| `igTaperedHole` | 38 |
| `igRegularThread` | 164 |
| `igStraightPipeThread` | 165 |
| `igTaperedPipeThread` | 166 |

Measured on Solid Edge 2026: `HoleData.ThreadDataByDescription` has a set-only
String signature. The description setter works through reflection on the imported
`HoleData` interface; late-bound description/data setter trials report
`DISP_E_MEMBERNOTFOUND`. Read `ThreadDescription` and `ThreadNominalDiameter`
after selecting a table row. Reflection success does not establish a usable thread:
subsequent cosmetic and physical `Threads.AddEx` trials can still raise `E_INVALIDARG`.
Sources: `se-api-signatures.txt` and `seb-dr1273.txt` thread trials.

### Dimension offsets and absent members

| Member | Measured Solid Edge 2026 result and source |
| --- | --- |
| `Dimension.SetTextOffsets(Double, Double)` / `GetTextOffsets(Double&, Double&)` | Both signatures exist. After `SetTextOffsets(-0.025, 0)`, the probed dimension still reads `0,0`. An accepted setter is not evidence of retained text displacement; this is the observed case, not a claim that all dimensions ignore offsets. Source: `seb-dr1272b.txt`, MOVE/POSITION and GetTextOffsets records. |
| `PartDocument.UpdateAll` | Absent; the edit probe raises MissingMemberException. Do not infer this member from assembly update operations. Source: `seb-dr1271a.txt`. |
| `ExtrudedProtrusion.SetDistance` | Absent; the probe raises MissingMemberException. `ExtrudedProtrusion.Depth = 0.012` is accepted and reads back successfully; this alone does not prove downstream round geometry updated. Source: `seb-dr1273.txt`. |
| `Occurrence.IsEmbedded` / `Occurrence.IsLocal` | Both absent; occurrence probes raise MissingMemberException. Neither can verify an embedded or local component, and external-file replacement does not establish embedding. Source: `seb-dr1272d.txt`. |

## Assemblies A11 and up (booklet v1.80)

Measured on the installed 2026 CE on our test PC (2026-11-23/24, own hidden instance; probe logs seb-a9feas2..8, seb-b1..b3, builder trials seb-a11r1..r5). The builder checks every result against the booklet's answer key (expect.json `assemblies`): each leaf part's world placement (t, and R where scored) and the free motion of each moving part.

- **Subassemblies (A12, A13, A21, A24):** each is its own case `<design>/<name>`, built once per run as `<name>.asm` beside the top assembly and placed with `Occurrences.AddByFilename`. Grounding inside a sub holds; a placed sub moves as one body with `PutTransform`. `SubOccurrence.GetMatrix` gives the part's matrix in the top assembly frame (columns of R, then t in meters).
- **Free motion:** `Occurrence.Move` and `Rotate` raise E_FAIL, so each pose coordinate is moved both ways with `PutTransform`. A free one keeps the requested pose; a locked one snaps back or the solver settles elsewhere. The solver settles to about 1e-8 m.
- **Rigid (A14):** mate plus two flush face pairs. Solid Edge measures a planar offset against the first face's normal: offset -5 on block2's +X face puts block2 at x +5.
- **Revolute, cylindrical (A15, A17):** `AddAxial` between the parts' base coordinate-system Z axes with `FixedRotate = False` (it defaults to True and locks the turn).
- **Travel limits (A16, A17):** a planar relation between base reference planes with `FixedOffset = False`, `RangedOffset = True`, `RangeLow`/`RangeHigh`. On aligned base planes the range is measured the other way: 0..40 lets the part travel -40..0, so the builder negates it. The limit clamps and stays after reopening.
- **Rotation, cone and in-plane limits (A15, A18, A19c):** not available. `AngularRelation3d.RangedAngle` is accepted but the relation never solves, and there is no cone or box limit. The pose is made and the card says "no limit stored".
- **Ball (A19):** three `Relations3d.AddPoint` connects of the pin's bottom-circle center (`igRelation3dCenterPoint`) to the block's top face and its YZ and XZ base planes. `AddPoint` solves only with the fourth argument (ConnectKeyPoint) left out; every typed value, as an enum or an integer, raises E_FAIL.
- **Mirror (A20a/b):** `Occurrence.Mirror(plane)` on a plane from `AsmRefPlanes.AddParallelByDistance(base, d, igNormalSide, False, False)` makes a new instance of the same file, turned 180 degrees about an axis in the plane (det +1; there is no `AssemblyMirrors.Add`). The assembly XZ base plane's normal is -Y, so the offset is taken along the plane's own normal. **A20c:** a new part file, the source design rebuilt and mirrored with `MirrorParts.AddByBodies(plane, 1, bodies, True)` (the original removed).
- **Patterns (A07, A21, A22):** a `Layouts.Add(XY).Profile` sketch holding a circle at the master and a `RectangularPatterns2d.AddEx` or `CircularPatterns2d.AddByCircleEx` pattern of it (fixed offset), closed with `Profile.End`, then `AssemblyPatterns.Create(name, masters, pattern, circle)` (called through the interface: a late-bound call raises a type mismatch). `AssemblyPattern.Count` is not the copy count (1 for a two-copy pattern), and `Occurrences` lists the copies once or twice, so the builder checks the placements instead of the counts.
- **Linked parts (A23):** every placed part is its own file. A23b has no link to break, so it is not scripted. A23c edits a copy of the source part (`ExtrudedProtrusion.Depth`; there is no Get/SetDistanceExtent), saves it, and the assembly shows the new height.
- **Flexible (A24):** `Occurrence.Adjustable = True`, then the assembly is saved; only after that save does `SubOccurrence.PutMatrix` move a part in that occurrence. Adjustable reads False until the file is reopened. Solid Edge does not solve the subassembly's relations for a part moved that way: a 3 mm lift off its mate stays after `UpdateAll` and after save and reopen (seb-b5). So the builder proves the free moves and the rigid copy's lock, not the flexible part's locked axes.
- **Suppress (A25):** a relation's `Suppress = True` stays. A suppressed part's relations stay in the file, but `GetElement1` raises E_FAIL, so they are not read back.
- **Family of Parts (A26):** a block whose 2 mm top step is suppressed in "Default" and kept in "Tall". Each member's `DocumentName` is set to `<name>_<member>.par` and `Populate()` writes the member file, which the assembly places. `AddFamilyByFilename(master, member)` places the master's active state (12 high for "Default"), and `SwapFamilyMember` raises E_FAIL.

## Public SDK review of the remaining gaps

We checked the [public SDK type-library reference](https://support.industrysoftware.automation.siemens.com/trainings/se/107/api/) alongside the installed 2026 member inventory. The public reference is an older SDK; a member-name inventory alone does not establish signatures or collection ownership. Scripted coverage describes dispatch support, not a measured geometry verdict.

| Recipe | Documented paths checked and result |
| --- | --- |
| S09a, S09b | [ContourFlanges](https://support.industrysoftware.automation.siemens.com/trainings/se/107/api/SolidEdgePart~ContourFlanges_members.html) documents Add, AddEx and AddSync, with no AddByEdge variant. Add/AddEx use a profile and optional chained-edge data; the existing ordered-mode failures remain unresolved. Models.AddBaseContourFlange starts a new base rather than attaching this feature to the existing edge. |
| S02i | [Flanges](https://support.industrysoftware.automation.siemens.com/trainings/se/107/api/SolidEdgePart~Flanges_members.html) offers Add, AddByMatchFace and AddFlangeByFace. The latter two select a matching face or an adjacent reference face; they do not document a bend-transition choice. We retain the installed flange and sheet-rule limitation. |
| S03f | Flange BendReliefType, BendReliefWidth and UseGlobalBendReliefWidth, plus CloseCorners.Add, remain the checked route. Explicit width changes the requested default; the existing full-width/default result fails the required differs_from comparison. We have no documented alternative that establishes the required difference while keeping those defaults. |
| A23b | [Occurrence](https://support.industrysoftware.automation.siemens.com/trainings/se/107/api/SolidEdgeAssembly~Occurrence_members.html) documents Replace as replacement of the referenced file. Occurrences.AddByFilename places an external file reference. Neither establishes embedding the pin as a local copy; A23a already covers linked placement. |
| F10h | [Relations3d.AddRigidSet](https://support.industrysoftware.automation.siemens.com/trainings/se/107/api/SolidEdgeAssembly~Relations3d~AddRigidSet.html) takes a count and an occurrence array. F10h now dispatches this call through reflection with a typed occurrence array, checks solved status and the full 30-degree pose, and challenges all six locked coordinates. Live Solid Edge validation remains required; AddAngular and AddAxial/FixedRotate retain their measured solver limitations for this pose. |
| S10a | [Bends.Add](https://support.industrysoftware.automation.siemens.com/trainings/se/107/api/SolidEdgePart~Bends~Add.html) takes one profile and folds the moving side of a base sheet. [Flanges.AddByMatchFace](https://support.industrysoftware.automation.siemens.com/trainings/se/107/api/SolidEdgePart~Flanges~AddByMatchFace.html) constructs a flange matched to a face or plane; AddFlangeByFace chooses an edge and its connecting reference face. These do not document joining the two separate faces requested here. |
| D07a | We now use [Dimensions.AddDimension](https://support.industrysoftware.automation.siemens.com/trainings/se/107/api/SolidEdgeFrameworkSupport~Dimensions~AddDimension.html) with the collection's DimInitData, ClearCreationData, SetType(igDimTypeRadial = 2), SetNumberOfParents(1) and [SetParentByIndex](https://support.industrysoftware.automation.siemens.com/trainings/se/107/api/SolidEdgeFrameworkSupport~DimInitData~SetParentByIndex.html). We check radial type and measured value. The standalone [D07a probe](../solidedge/probes/D07a.vb) requires an open draft sheet containing the recipe's drawing-view circle; a real-install result is still needed. |

The [DimensionType property page](https://support.industrysoftware.automation.siemens.com/trainings/se/107/api/SolidEdgeFrameworkSupport~Dimension~DimensionType.html) explicitly marks the property read-only, despite its summary saying “sets and returns.” We do not implement a diameter-to-radius setter. AddRadius/AddRadialDiameter retain their earlier measured initialization failure; the generic initializer is a separate documented creation path, with no claim yet that it avoids that failure on a real installation.

## Remaining coverage review (2026-12-11)

The builder retains 281 scripted designs out of 299. The eighteen limitations are S02i, S03f, S10a, A23b, P36a–c, P38d–e, D21a–e and D22b–d/f. S09a and S09b are scripted with explicit contour-flange arguments and F10h with a typed rigid set; they have not had a full run on an installed Solid Edge yet.
P04f-h, P17a-f, P18a, P20a and P20b are scripted from signatures read by reflection on Solid Edge 2026; none of
them has had a full run on an installed Solid Edge yet. Each one fails loudly (never builds something else) when
a call or its read-back does not match.

| Designs | Route and read-back |
|---|---|
| P04f, P04g, P04h | The Round is built as in P04a-c, then `Round.Suppress = True` (Boolean get/set; the same property exists on ExtrudedProtrusion, ExtrudedCutout, RevolvedCutout, Thread and FeatureGroup). `SuppressRound` reads Suppress back True, requires `Rounds.Count` unchanged (suppressed, not deleted) and the volume to rise (the sharp edge is back: 6000 mm3, the recipe's answer). |
| P17a-f | `HoleDataCollection.Add` makes the HoleData; `ThreadDataByDescription` (set only) takes the designation, then `ThreadDescription` is read back and must hold it (several spellings are tried; a row not found is a mismatch, not a pass). `ThreadDiameterOption` is seNominalDiameter for an outside thread and seInternalMinorDiameter for the hole wall (P17c); hand, offset and depth method/length are set and read back. `Threads.AddEx(HoleData, 1, [cylinder face], [end face], bPhysicalThread, ...)` with the face at the top end of the part; bPhysicalThread is the recipe's Modeled flag. `CheckThread` requires Threads.Count at least 1, not suppressed, a cosmetic thread to leave the face count alone (3 or 7 faces) and a modeled one to add faces and change the volume. The selected table row and its nominal diameter are written to the card. P17f: the length is set and read back as a fixed 8 mm; this builder does not bind `thread_len`. See the signature limits below. |
| P18a, P20a, P20b | The second New Solid is a separate design body (`Models.AddBody`, then the extrusion). The cut is `ExtrudedCutouts.AddFiniteMultiBody` / `AddThroughAllMultiBody` with a `BodyArray` of the bodies it is aimed at (all bodies for P20a, the second for P20b, the plate for P18a, found from where its sketch lies); `ExtrudedCutout.GetBodyArray` reads the count back. P18a's linear feature pattern (`Patterns.AddByRectangular`, 3 x 1, 10 mm) is created in the model of the plate. The faces of each design body are read back (P18a 9 and 6, P20a 8 and 8, P20b 6 and 8). |

| Not scripted | Missing evidence or retained failure |
|---|---|
| S02i | MultiEdgeFlanges.Add has no verified bend-transition argument. |
| S03f | UseGlobalBendReliefWidth with default round relief retains the measured identical geometry, failing differs_from. |
| S10a | Bends.Add folds one sheet; no verified call joins the requested two faces. |
| A23b | Occurrence.Replace retains an external reference; no verified embedded-copy operation. |

A27 adds nested subassembly placements and its reusable Pin helper.

### Recipe expectation coverage

`test_every_scripted_expectation_has_a_readback` audits all scripted designs,
including shared recipes. Every numeric leaf must reject a changed measurement;
unknown expectation keys fail the audit. `manual` contains by-hand instructions
shown in card notes, while `hints` describes diagnostic alternatives rather than
acceptance targets. `differs_from` uses the separate twin geometry comparison.

The audit exposed ignored `solids` keys in P20a, P20b, A27b, and A27a, and ignored
`volume`, `bbox`, and `size` keys in A27a. Part solid counts now compare against
measured design bodies. Assembly geometry is measured by importing the saved
STEP with an installed metric part template; solid counts come from the STEP
itself because import can join bodies. A missing import template fails the check
explicitly. The imported document is closed after measurement, including on a
mismatch. These assembly checks still need validation on Solid Edge.


### P17f thread-length expression: signature limits

The measured `se-api-signatures.txt` snapshot supports a numeric depth, but does
not establish a live expression binding:

- Lines 205–208 expose `HoleData.set_ThreadDepthMethod(FeaturePropertyConstants)`,
  `get_ThreadDepthMethod()`, `set_ThreadDepth(Double)` and
  `get_ThreadDepth() As Double`. There is no thread-depth formula setter or
  depth-variable accessor among the reflected HoleData members.
- Lines 32–34 expose `Thread.get_HoleData() As Object`, `set_HoleData(Object)`
  and `GetDimensions(Int32& NumDimensions, Object[]& Dimensions) As Void`.
  The latter supplies no identity or mapping for a thread-depth dimension;
  selecting a dimension by array position would be a guess. The Thread members
  expose no depth formula or depth-variable accessor. `get_SuppressVariable()`
  at line 30 concerns suppression, not length.
- The snapshot has no `Variables` or `Variable` member signatures. In particular,
  it does not establish a variable lookup/formula API or a link from a variable
  to this thread's depth. This is missing evidence, not proof that Solid Edge
  cannot support such a binding.

The card therefore states that the builder sets and reads back 8 mm numerically
and does not bind `thread_len`. The manual check requires creating/binding the
expression, changing `thread_len` to 6 mm, verifying that thread length follows,
and restoring 8 mm. A successful numeric read-back alone cannot pass that check.

### Feature operand recipes

P34 and P35 request one, two and three edges in a single Round or Chamfer.
All six variants use the measured route: one edge set, a typed Edge array
containing one, two or three edges, and one radius for a Round. Each saved
and reopened successfully. Recorded volume and face counts coincide across
counts, so feature operand counts must still be inspected manually.
P36 requests one, two and three holes in one feature. The measured profile
route saved the unchanged block, so all three variants report a gap rather
than claiming a successful hole.
P37 creates the round before changing ExtrudedProtrusion.Depth, then calls
Model.Recompute with no arguments and reads back Depth and Rounds.Count.
It does not call PartDocument.UpdateAll. Final volume, face and edge counts
are read by the normal native measurement path. These recipes are specific
to Solid Edge and introduce no recipes in other applications.

### A28: block angular relations

A28a/b/c exercise `Relations3d.AddAngular` at 30 degrees, 30 degrees
with `ReverseElement2Direction=True`, and 330 degrees. Both blocks are
placed and grounded; this family makes no claim about a locked joint or free
motion. The signature takes two references, two direction booleans, two
measurement elements, radians, and three positive-side/CCW flags.

The measured probe saved, reopened and resaved each variant, but its generic
read-back failed on a ground relation. Saving alone does not establish solved
status. The builder reads only the returned angular relation: solved status,
angle, `GetDefinition` side flags and both occurrence transforms. The API has
no reflected reverse-direction property; the requested reversal is recorded
separately from the measured definition vector and poses. Cards explicitly
identify this unverified read-back boundary. Unsupported angle/flip combinations
raise an unmeasured-route error. These fixtures are CC0.

### View edge display (D21)

D21a–e request hidden lines shown/off, tangent edges on/off, and one hidden edge on a part view. All five are not scripted: the supplied signature inventory contains no DrawingView display property setters, and the display probe stopped at an unmapped AddPartView argument before testing them. The existing part-view route is available, but does not establish a display setter. No speculative COM calls or unchanged views are emitted. Enabling a variant requires a grounded setter and comparison of its value after save and reopen.
