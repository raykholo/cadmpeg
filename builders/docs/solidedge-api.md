# Solid Edge ordered API audit

Generated volunteer script: [build_solidedge.ps1](https://fixtures.dutchmancad.xyz/builders/solidedge/build_solidedge.ps1).

Target: Solid Edge 2026. The 2026 measured facts override the initial task assumptions: Ordered=2, closed Profile.End(1), line start/end=0/1, feature igLeft/igRight/igSymmetric=1/2/3, igFinite=13, igNormal=20, igReverseNormal=192. The mock rejects Ordered=1, End(0), untyped arrays and wrong interface arrays. Open sweep paths use End(8), the documented no-self-intersection validation.

No converted Part interop was found in the searched workspace, Documents/builds, /tmp or /opt locations. The user supplied measured 2026 signatures for base extrusion, loft and sweep: loft/sweep array parameters are Object VARIANTs; base extrusion uses ProfileArray:Object[]& and accepts typed Profile[]. Other signatures below are published contracts. The runtime now prints installed parameter names/types/optional flags on type mismatch or invalid argument. A prior real run saved 42 designs; nine corrections remain to confirm.

Runtime imports use the attached Application.ProcessID, its process MainModule.FileName, and the executable directory. LoadTypeLibEx(..., 2, ...) loads Part.tlb and constant.tlb. TypeLibConverter.ConvertTypeLibToAssembly and ITypeLibImporterNotifySink.ResolveRef recursively convert references in memory. Additional *.tlb files in that directory are discovered for missing types. No SDK, prebuilt interop DLL or hard-coded install path is used. Arrays are Array.CreateInstance(importedInterface, count), populated with SetValue, and assigned to Array locals before late-bound calls. Double(), Integer() and Boolean() locals are used for geometric input/output arrays.

## Operation status

| Operation | Implementation and tests |
|---|---|
| Extrude | Ordered base new; join/cut finite, through-all, to-face AddFromTo; +/−/sym. Synthetic tests exercise extent options absent from the booklet. Two independent sides, between and intersect remain explicit unsupported semantics. |
| Revolve | Full/partial base, join/cut ordered collections, profile axis via SetAxisOfRevolution; radians. |
| Hole | Simple/counterbore/countersink; finite/through-all; flat or angled bottom. All combinations tested. To-face remains unsupported. |
| Fillet | Constant radius with multiple edges/groups; AddVariable with endpoint Vertex() and Double() radii. Intermediate control points require edge splitting and are unsupported. |
| Chamfer | Equal setback, two setbacks, setback/angle; flip changes adjacent reference face. Body.Faces → Face.Edges adjacency uses edge.ID; face.ID compares wrappers. Deterministic bounds ordering when no face selector is supplied. P05c/d/f correction awaits real validation. |
| Patterns | Rectangular feature arrays; circular axis/angle/count, full-circle spacing angle/count. Partial circles use angle/(count−1). Circular AxisPoint now has three XYZ doubles (previously two); this is a proposed correction for P08a/b E_INVALIDARG, pending installed-signature and real geometry confirmation. |
| Mirror | MirrorCopies.Add with a homogeneous feature-interface array; mixed Hole/Pattern mirror is explicitly unsupported pending a proven common interface. |
| Shell | Thinwalls.Add with typed removed Face(); inside/outside. |
| Sweep / loft | One planar path and one section; loft with multiple named profiles. Runtime per-call shape search: Profile[]/Object[], Int32[]/Object[] of Int32/imported enum[], Object[] of Double[2]/Double[n,2]/Nothing origins, Nothing/empty Object[] maps. Imported enum material/extent/tangent values; first accepted shape logged. P10a/b and P11a/b await real confirmation; standalone diagnose_loft.ps1 exercises two offset circles. |
| Planes / sketches | Principal planes found by normals and origin; offset and angle with edge pivot; sketches on selected faces. World XYZ coordinates converted with Profile.Convert3DCoordinate. |
| Geometry / dimensions | Rectangles, lines, arcs, circles, points and hole points; fixed written geometry plus length/diameter reference dimensions. Line coincidence uses end=1/start=0. |
| Assemblies | Occurrences.AddByFilename, initial transform, AddGround/Delete, visibility, CreateReference, AddPlanar and AddAngular. Missing successful native dependency is an error. Insert/tangent and suppression/configuration/representation/appearance mappings remain unsupported. |
| Sheet metal | SheetMetalDocument; material thickness, bend radius, neutral factor globals; base tabs, single full-width flanges with explicit projection side and full-edge type, holes and rectangular patterns. Alternative flange datums, width/relief overrides, multi-edge corners, hems, flat patterns and corner rounds remain unsupported with specific reasons. |

## Loft/flange follow-up from z87

The two-circle diagnostic succeeds in Solid Edge 2026 with the first shape (Profile[], Int32[], Object[] of Double[2], Nothing maps), volume 1.5707963267949E-06 m³. P11's plan already creates independent ProfileSets, closes each profile with End(1), and orders bottom XY then top offset XY (+30/+40 mm). These sections are not coincident in the plan. The top plane uses the existing signed-normal adapter; the diagnostic uses igNormalSide directly.

The substantive difference is the square bottom section: its old (0,0) traversal origin lies inside the square. The emitter now supplies its first corner, transformed with Profile.Convert3DCoordinate, while retaining (0,0) for the periodic circle and retaining the proven argument shape. Siemens' [Origins contract](https://support.industrysoftware.automation.siemens.com/trainings/se/106/api/SolidEdgePart~Models~AddLoftedProtrusion.html) describes automatic traversal points for periodic sections. This is a proposed geometric correction, requiring a real P11 rerun; the Linux mock cannot establish the kernel cause. A runtime preflight logs section roots/normals and rejects coincident planes. The mock tracks offset planes, ProfileSet ownership, End(1), and line boundaries, and rejects coincident planes, shared sets, and polygon origins away from the boundary.

S02 igLeft and igRight both returned features without increasing the 1.2E-05 m³ base volume on z87. The volume guard remains. The generated standalone diagnose_flange.ps1 inventories installed Flanges/Models/EdgebarFeatures signatures first, then creates a fresh unsaved 100×60×2 mm tab for every method × eight edges × two projection sides × three thickness sides × recompute/no-recompute case (192 cases per discovered creation method). It logs actual endpoints, arguments, volumes through both model views and the returned object, and returned Range, with independent catches. It closes each document and restores alerts.

The diagnostic invokes installed MethodInfo signatures rather than guessing positional prefixes. AddByMatchFace gets an outward offset vertical reference plane and igFlangeMatchFace; AddFlangeByFace gets the adjacent broad tab face. Unknown required parameters are explicitly logged as UNBOUND and passed Nothing in exploratory attempts; methods requiring different geometry may fail and do not constitute validated alternatives. EdgebarFeatures availability is probed on model then document. No alternative is enabled in production recipes by this diagnostic. Published contracts: [AddByMatchFace](https://support.industrysoftware.automation.siemens.com/trainings/se/106/api/SolidEdgePart~Flanges~AddByMatchFace.html), [AddFlangeByFace](https://support.industrysoftware.automation.siemens.com/trainings/se/107/api/SolidEdgePart~Flanges~AddFlangeByFace.html).

## Feature signatures (read from the installed type libraries)

Read on 2026-11-21 from Solid Edge 2026 (226.00.01.04): Part.tlb, assembly.tlb and framewrk.tlb loaded with LoadTypeLibEx and converted in memory with TypeLibConverter, then listed by reflection (interface.method, parameter names and types). Only the used prefix of optional parameters is passed; the mock enforces arity, typed-array element types and key interface arguments. Parameters typed `Object` take a VARIANT; `Object[] ByRef` takes a typed interface array (e.g. `Profile[]`).

```text
Application.SetGlobalParameter(Parameter: ApplicationGlobalConstants, Value: Object) -> Void
Chamfers.AddEqualSetback(NumberOfEdgeSets: Int32, EdgeSetArray: Object, SetbackDistance: Double) -> Chamfer
Chamfers.AddSetbackAngle(ReferenceFace: Object, NumberOfEdgeSets: Int32, EdgeSetArray: Object, SetbackDistance: Double, Angle: Double) -> Chamfer
Chamfers.AddUnequalSetback(ReferenceFace: Object, NumberOfEdgeSets: Int32, EdgeSetArray: Object, SetbackDistance1: Double, SetbackDistance2: Double) -> Chamfer
ExtrudedCutouts.AddFinite(Profile: Profile, ProfileSide: FeaturePropertyConstants, ProfilePlaneSide: FeaturePropertyConstants, Depth: Double) -> ExtrudedCutout
ExtrudedCutouts.AddFromTo(Profile: Profile, ProfileSide: FeaturePropertyConstants, FromFaceOrRefPlane: Object, ToFaceOrRefPlane: Object) -> ExtrudedCutout
ExtrudedCutouts.Add(NumberOfProfiles: Int32, ProfileArray: Object[] ByRef, ProfileSide: FeaturePropertyConstants, ExtentType1: FeaturePropertyConstants, ExtentSide1: FeaturePropertyConstants, FiniteDepth1: Double, KeyPointOrTangentFace1: Object, KeyPointFlags1: KeyPointExtentConstants ByRef, FromFaceOrRefPlane: Object, FromFaceOffsetSide: OffsetSideConstants, FromFaceOffsetDistance: Double, TreatmentType1: TreatmentTypeConstants, TreatmentDraftSide1: DraftSideConstants, TreatmentDraftAngle1: Double, TreatmentCrownType1: TreatmentCrownTypeConstants, TreatmentCrownSide1: TreatmentCrownSideConstants, TreatmentCrownCurvatureSide1: TreatmentCrownCurvatureSideConstants, TreatmentCrownRadiusOrOffset1: Double, TreatmentCrownTakeOffAngle1: Double, ExtentType2: FeaturePropertyConstants, ExtentSide2: FeaturePropertyConstants, FiniteDepth2: Double, KeyPointOrTangentFace2: Object, KeyPointFlags2: KeyPointExtentConstants ByRef, ToFaceOrRefPlane: Object, ToFaceOffsetSide: OffsetSideConstants, ToFaceOffsetDistance: Double, TreatmentType2: TreatmentTypeConstants, TreatmentDraftSide2: DraftSideConstants, TreatmentDraftAngle2: Double, TreatmentCrownType2: TreatmentCrownTypeConstants, TreatmentCrownSide2: TreatmentCrownSideConstants, TreatmentCrownCurvatureSide2: TreatmentCrownCurvatureSideConstants, TreatmentCrownRadiusOrOffset2: Double, TreatmentCrownTakeOffAngle2: Double) -> ExtrudedCutout
ExtrudedCutouts.AddThroughAll(Profile: Profile, ProfileSide: FeaturePropertyConstants, ProfilePlaneSide: FeaturePropertyConstants) -> ExtrudedCutout
ExtrudedProtrusions.AddFinite(Profile: Profile, ProfileSide: FeaturePropertyConstants, ProfilePlaneSide: FeaturePropertyConstants, Depth: Double) -> ExtrudedProtrusion
ExtrudedProtrusions.AddFromTo(Profile: Profile, ProfileSide: FeaturePropertyConstants, FromFaceOrRefPlane: Object, ToFaceOrRefPlane: Object) -> ExtrudedProtrusion
ExtrudedProtrusions.Add(NumberOfProfiles: Int32, ProfileArray: Object[] ByRef, ProfileSide: FeaturePropertyConstants, ExtentType1: FeaturePropertyConstants, ExtentSide1: FeaturePropertyConstants, FiniteDepth1: Double, KeyPointOrTangentFace1: Object, KeyPointFlags1: KeyPointExtentConstants ByRef, FromFaceOrRefPlane: Object, FromFaceOffsetSide: OffsetSideConstants, FromFaceOffsetDistance: Double, TreatmentType1: TreatmentTypeConstants, TreatmentDraftSide1: DraftSideConstants, TreatmentDraftAngle1: Double, TreatmentCrownType1: TreatmentCrownTypeConstants, TreatmentCrownSide1: TreatmentCrownSideConstants, TreatmentCrownCurvatureSide1: TreatmentCrownCurvatureSideConstants, TreatmentCrownRadiusOrOffset1: Double, TreatmentCrownTakeOffAngle1: Double, ExtentType2: FeaturePropertyConstants, ExtentSide2: FeaturePropertyConstants, FiniteDepth2: Double, KeyPointOrTangentFace2: Object, KeyPointFlags2: KeyPointExtentConstants ByRef, ToFaceOrRefPlane: Object, ToFaceOffsetSide: OffsetSideConstants, ToFaceOffsetDistance: Double, TreatmentType2: TreatmentTypeConstants, TreatmentDraftSide2: DraftSideConstants, TreatmentDraftAngle2: Double, TreatmentCrownType2: TreatmentCrownTypeConstants, TreatmentCrownSide2: TreatmentCrownSideConstants, TreatmentCrownCurvatureSide2: TreatmentCrownCurvatureSideConstants, TreatmentCrownRadiusOrOffset2: Double, TreatmentCrownTakeOffAngle2: Double) -> ExtrudedProtrusion
ExtrudedProtrusions.AddThroughAll(Profile: Profile, ProfileSide: FeaturePropertyConstants, ProfilePlaneSide: FeaturePropertyConstants) -> ExtrudedProtrusion
Flanges.Add(pLocatedEdge: Object, FlangeSide: FeaturePropertyConstants, FlangeLength: Double, ThicknessSide: Object (optional), InsideRadius: Object (optional), DimSide: Object (optional), BRType: Object (optional), BRWidth: Object (optional), BRLength: Object (optional), CRType: Object (optional), NeutralFactor: Object (optional), BnParamType: Object (optional), BendAngle: Object (optional), FlangeType: Object (optional), OffsetType: Object (optional), OffsetValue: Object (optional)) -> Flange
Holes.AddFinite(Profile: Profile, ProfilePlaneSide: FeaturePropertyConstants, FiniteDepth: Double, Data: HoleData) -> Hole
Holes.AddFromTo(Profile: Profile, FromFaceOrRefPlane: Object, ToFaceOrRefPlane: Object, Data: HoleData) -> Hole
Holes.AddThroughAll(Profile: Profile, ProfilePlaneSide: FeaturePropertyConstants, Data: HoleData) -> Hole
LoftedProtrusions.Add(NumSections: Int32, CrossSections: Object, CrossSectionTypes: Object, Origins: Object, SegmentMaps: Object, MaterialSide: FeaturePropertyConstants, StartExtentType: FeaturePropertyConstants, StartExtentDistance: Double, StartSurfaceOrRefPlane: Object, EndExtentType: FeaturePropertyConstants, EndExtentDistance: Double, EndSurfaceOrRefPlane: Object, StartTangentType: FeaturePropertyConstants, StartTangentMagnitude: Double, EndTangentType: FeaturePropertyConstants, EndTangentMagnitude: Double, NumGuideCurves: Object (optional), GuideCurves: Object (optional)) -> LoftedProtrusion
MirrorCopies.Add(PatternPlane: Object, NumberOfFeatures: Int32, FeatureArray: Object) -> MirrorCopy
Models.AddBaseTab(Profile: Object, ExtentSide: FeaturePropertyConstants) -> Model
Models.AddFiniteExtrudedProtrusion(NumberOfProfiles: Int32, ProfileArray: Object[] ByRef, ProfilePlaneSide: FeaturePropertyConstants, ExtrusionDistance: Double, KeyPointOrTangentFace: Object (optional), KeyPointFlags: Object (optional), FromSurfOrRefPlane: Object (optional), ToSurfOrRefPlane: Object (optional)) -> Model
Models.AddFiniteRevolvedProtrusion(NumberOfProfiles: Int32, ProfileArray: Object[] ByRef, ReferenceAxis: RefAxis, ProfilePlaneSide: FeaturePropertyConstants, AngleofRevolution: Double, KeyPointOrTangentFace: Object (optional), KeyPointFlags: Object (optional)) -> Model
Models.AddLoftedProtrusion(NumSections: Int32, CrossSections: Object, CrossSectionTypes: Object, Origins: Object, SegmentMaps: Object, MaterialSide: FeaturePropertyConstants, StartExtentType: FeaturePropertyConstants, StartExtentDistance: Double, StartSurfaceOrRefPlane: Object, EndExtentType: FeaturePropertyConstants, EndExtentDistance: Double, EndSurfaceOrRefPlane: Object, StartTangentType: FeaturePropertyConstants, StartTangentMagnitude: Double, EndTangentType: FeaturePropertyConstants, EndTangentMagnitude: Double, NumGuideCurves: Object (optional), GuideCurves: Object (optional)) -> Model
Models.AddSweptProtrusion(NumCurves: Int32, TraceCurves: Object, TraceCurveTypes: Object, NumSections: Int32, CrossSections: Object, CrossSectionTypes: Object, Origins: Object, SegmentMaps: Object, MaterialSide: FeaturePropertyConstants, StartExtentType: FeaturePropertyConstants, StartExtentDistance: Double, StartSurfaceOrRefPlane: Object, EndExtentType: FeaturePropertyConstants, EndExtentDistance: Double, EndSurfaceOrRefPlane: Object) -> Model
Occurrence.PutTransform(OriginX: Double, OriginY: Double, OriginZ: Double, AngleX: Double, AngleY: Double, AngleZ: Double) -> Void
Occurrences.AddByFilename(OccurrenceFileName: String, UseSimplifiedPart: Object (optional)) -> Occurrence
Patterns.AddByCircular(NumberOfFeatures: Int32, FeatureArray: Object[], ReferencePlane: Object, RadialCount: Int32, AngleSpacing: Double, AxisPoint: Double[], PatternMethod: PatternOffsetTypeConstants, CurveDirection: PatternCurveAnchorSideConstants, ArcPattern: Boolean) -> Pattern
Patterns.AddByRectangular(NumberOfFeatures: Int32, FeatureArray: Object[], ReferencePlane: Object, XDirectionCount: Int32, YDirectionCount: Int32, XDirectionSpacing: Double, YDirectionSpacing: Double, RectangleAngle: Double, PatternMethod: PatternOffsetTypeConstants, ReferenceIndex: Int32) -> Pattern
Patterns.Add(NumberOfFeatures: Int32, FeatureArray: Object[] ByRef, Profile: Profile, PatternType: PatternTypeConstants) -> Pattern
Profile.Convert3DCoordinate(x3d: Double, y3d: Double, z3d: Double, x2d: Double ByRef, y2d: Double ByRef) -> Void
Profiles.Add(pRefPlaneDisp: Object) -> Profile
Profile.SetAxisOfRevolution(LineForAxis: Object) -> Object
ProfileSets.Add() -> ProfileSet
RefPlanes.AddAngularByAngle(ParentPlane: Object, Angle: Double, NormalSide: ReferenceElementConstants, Pivot: Object, PivotOrigin: ReferenceElementConstants, Local: Object (optional)) -> RefPlane
RefPlanes.AddParallelByDistance(ParentPlane: Object, Distance: Double, NormalSide: ReferenceElementConstants, Pivot: Object (optional), PivotOrigin: Object (optional), Local: Object (optional), FlipNormal: Object (optional)) -> RefPlane
Relations3d.AddAngular(Element1: Object, Element2: Object, ReverseElement1Direction: Boolean, ReverseElement2Direction: Boolean, MeasureElement1: Object, MeasureElement2: Object, Angle: Double, MeasureToPositiveSide: Boolean, MeasureFromPositiveSide: Boolean, MeasureCCW: Boolean) -> AngularRelation3d
Relations3d.AddGround(Occurrence: Occurrence) -> Object
Relations3d.AddPlanar(Plane1: Object, Plane2: Object, NormalsAligned: Boolean, ConstrainingPoint1: Double[] ByRef, ConstrainingPoint2: Double[] ByRef) -> PlanarRelation3d
RevolvedCutouts.AddFinite(Profile: Profile, RefAxis: RefAxis, ProfileSide: FeaturePropertyConstants, ProfilePlaneSide: Object (optional), AngleofRevolution: Object (optional)) -> RevolvedCutout
RevolvedCutouts.Add(NumberOfProfiles: Int32, ProfileArray: Object[] ByRef, RefAxis: RefAxis, ProfileSide: FeaturePropertyConstants, ExtentType1: FeaturePropertyConstants, ExtentSide1: FeaturePropertyConstants, FiniteAngle1: Double, KeyPointOrTangentFace1: Object, KeyPointFlags1: KeyPointExtentConstants ByRef, ExtentType2: FeaturePropertyConstants, ExtentSide2: FeaturePropertyConstants, FiniteAngle2: Double, KeyPointOrTangentFace2: Object, KeyPointFlags2: KeyPointExtentConstants ByRef) -> RevolvedCutout
RevolvedProtrusions.AddFinite(Profile: Profile, RefAxis: RefAxis, ProfileSide: FeaturePropertyConstants, ProfilePlaneSide: Object (optional), AngleofRevolution: Object (optional)) -> RevolvedProtrusion
RevolvedProtrusions.Add(NumberOfProfiles: Int32, ProfileArray: Object[] ByRef, RefAxis: RefAxis, ProfileSide: FeaturePropertyConstants, ExtentType1: FeaturePropertyConstants, ExtentSide1: FeaturePropertyConstants, FiniteAngle1: Double, KeyPointOrTangentFace1: Object, KeyPointFlags1: KeyPointExtentConstants ByRef, ExtentType2: FeaturePropertyConstants, ExtentSide2: FeaturePropertyConstants, FiniteAngle2: Double, KeyPointOrTangentFace2: Object, KeyPointFlags2: KeyPointExtentConstants ByRef) -> RevolvedProtrusion
Rounds.Add(NumberOfEdgeSets: Int32, EdgeSetArray: Object, RadiusArray: Object, RollAcrossTangentEdges: Object (optional), RollOrCapAcrossSharpEdges: Object (optional), RollAlongBlendEdges: Object (optional), ApplyVertexBlends: Object (optional)) -> Round
Rounds.AddVariable(NumberOfEdgeSets: Int32, EdgeSetArray: Object[] ByRef, NumberOfVertices: Int32, VertexArray: Object[] ByRef, VertexRadiusArray: Double[] ByRef, RollAcrossTangentEdges: Object (optional), RollOrCapAcrossSharpEdges: Object (optional), RollAlongBlendEdges: Object (optional), ApplyVertexBlends: Object (optional)) -> Round
SweptProtrusions.Add(NumCurves: Int32, TraceCurves: Object, TraceCurveTypes: Object, NumSections: Int32, CrossSections: Object, CrossSectionTypes: Object, Origins: Object, SegmentMaps: Object, MaterialSide: FeaturePropertyConstants, StartExtentType: FeaturePropertyConstants, StartExtentDistance: Double, StartSurfaceOrRefPlane: Object, EndExtentType: FeaturePropertyConstants, EndExtentDistance: Double, EndSurfaceOrRefPlane: Object) -> SweptProtrusion
Thinwalls.Add(ThicknessSide: FeaturePropertyConstants, CommonThickness: Double, OpenFaces: Object (optional), NumberOfUniqueThicknesses: Object (optional), UniqueThicknessesArray: Object (optional), UniqueThicknessFaceListArray: Object (optional)) -> ThinWall
```

## Feature health and S02 correction

The previous S02a/b saves contained only the 12000 mm³ base. Saving successfully did not prove feature creation. Every solid-feature Add now has an immediate health guard, including base tabs/extrusions/revolutions/sweeps/lofts and every individual round group. A base-model Add returns a Model, so its created feature is obtained through `model.Features.Item(model.Features.Count)`; subsequent Adds validate their returned feature directly. `Status` must equal the installed `FeatureStatusConstants.igFeatureOK`. Any failed, warned, suppressed, rolled-back, missing or unreadable status fails the recipe. Sketches retain their `Profile.End` validation; reference geometry and assembly relations are not solid features with this status contract.

Before each Add, sum current `Model.Body.Volume` values in m³ (zero for an empty document). After checking status, read the volume again. Every solid operation must change it; additive operations must increase it. Base features, protrusions, flanges and patterns/mirrors of additive features use the increase test. Shells and patterns of cuts use the change test. Tolerance is max(1e-15 m³, abs(previous volume) × 1e-9); non-finite/non-positive body volumes fail. An unavailable volume/status API fails closed. Failures follow the normal failed-results, no-saved-pair path. The standalone loft diagnostic also checks its created feature.

The supplied installed 2026 signature is `Flanges.Add`, returning `Flange`; no `EdgebarFlanges.Add` signature was supplied, so the builder does not guess one or switch collections. It now verifies the first fourteen parameter names and the side/length types against the running installation before dispatch. The first thirteen argument positions were already correct, including height/1000 and radians; they alone did not explain the silent skip. The correction replaces hard-coded `2` with an explicit imported projection constant and supplies argument 14, `FlangeType=igFlangeFullEdge`, rather than relying on the optional type default.

For the supported S02 XY tab, the recipe selects the actual upper X edge through (50,60,2) mm, uniquely, from `model.Body.Edges(igQueryAll)`. Its endpoints must be (0,60,2) and (100,60,2) mm, in either order. Proposed projection mapping: +Z → `igLeft` (1), −Z → `igRight` (2). This is edge projection, separate from extrusion plane sides or `igNormal`/`igReverseNormal` (20/192). **The mapping and optional defaults require a real 2026 run**; the installed signature describes parameter types, not geometric orientation. The post-check also requires growth of the body's Z bound in the requested direction, so an inverted flange cannot pass as ok. Heights are 0.020/0.025 m, inside radius 0.001 m, neutral factor 0.44, bend angle π/2 (S02c: π/3). Thickness side, dimension side, reliefs and bend-position defaults remain Missing; alternative datums remain explicitly unsupported.

Before dispatch, capture the chosen edge's actual StartVertex/EndVertex coordinates, the body bounds, and all fourteen call arguments. Any flange dispatch, status, volume or direction failure writes these endpoints (metres) and arguments to FixtureBuilder.log, along with the recipe and failing source step. Selection fails before dispatch when no unique edge matches. The mock now builds the 100×60×2 mm tab topology, refuses foreign edges even if their coordinates match, models Status and volume effects, and supports injected unhealthy/no-effect/wrong-direction results. Its right-angle analytic flange subtracts base and upright outside setbacks and adds the annular bend; it is not a CAD kernel.

Supporting primary API contracts: [Flange.Status](https://support.industrysoftware.automation.siemens.com/trainings/se/107/api/SolidEdgePart~Flange~Status.html), [FeatureStatusConstants](https://support.industrysoftware.automation.siemens.com/trainings/se/107/api/SolidEdgeConstants~FeatureStatusConstants.html), [Body.Volume](https://support.industrysoftware.automation.siemens.com/trainings/se/107/api/SolidEdgeGeometry~Body~Volume.html), [Flanges.Add](https://support.industrysoftware.automation.siemens.com/trainings/se/107/api/SolidEdgePart~Flanges~Add.html). These published contracts supplement the supplied installed signature snapshot; no installed Solid Edge libraries or kernel are available on this Linux host.

## Geometry adapters and lifecycle calls a real run must confirm

```text
Application.ProcessID / Version / DisplayAlerts
Documents.Add(SolidEdge.PartDocument | SolidEdge.SheetMetalDocument | SolidEdge.AssemblyDocument)
RefPlanes.Count / Item(index), RefPlane.GetNormal(ByRef Double()), GetRootPoint(ByRef Double())
ProfileSets.Add(), Profiles.Add(RefPlane)
Profile.Lines2d.AddBy2Points(x1,y1,x2,y2)
Profile.Circles2d.AddByCenterRadius(x,y,r), Arcs2d.AddByCenterStartEnd(cx,cy,sx,sy,ex,ey)
Profile.Points2d.Add(x,y), Holes2d.Add(x,y)
Relations2d.AddKeypoint(line,1,nextLine,0), AddFix(entity)
Dimensions.Constraint=False, AddLength(line), AddCircularDiameter(circle/arc)
Profile.End(1) / End(8), Visible=False; Model collection Item(1)
Body.Faces(igQueryAll), Body.Edges(igQueryAll), collection.Count / Item(index)
Face.GetRange(ByRef Double(), ByRef Double())
Face.GetParamAtPoint(1, ByRef Double(), ByRef Double(), ByRef Double(), ByRef Double(), ByRef Integer())
Face.GetNormal(1, ByRef Double(), ByRef Double())
Face.GetPointAtParam(1, ByRef Double(), ByRef Double())
Face.GetParamOnFace(1, ByRef Double(), ByRef Boolean())
Model.Features.Count / Item(index).Status; FeatureStatusConstants.igFeatureOK
Body.Volume (Double, m³), Body.GetRange(ByRef Double(), ByRef Double())
Edge.GetRange(ByRef Double(), ByRef Double()), Edge.StartVertex / EndVertex / ID; Face.Edges, Face.ID (Edge has no Faces property)
Vertex.GetPointData(ByRef Double())
Occurrence.Relations3d.Count / Item(index).Delete(), Occurrence.Visible=False
Occurrence.OccurrenceDocument.Models.Item(1), PlanarRelation3d.FixedOffset=True / Offset=distance
SummaryInfo.Author/Company/Manager=""; doc.Properties group/property Item().Value=""
Document.SaveAs(nativePath), SaveAs(stepPath), Close(False, Missing.Value, False)
```

Faces require point-on-surface distance ≤ 1e-7 m, matching outward normal, unique parameter and membership in the trimmed face region. Straight axis-aligned edges require point-in-range and zero transverse range within the same tolerance. Zero or multiple matches fail. Base-plane discovery uses normal and root point, not template item numbers; positive offsets/extrusions account for the plane’s signed normal. Variable radii locate actual endpoint vertices.

Primary geometry contracts: [Face.GetParamAtPoint](https://support.industrysoftware.automation.siemens.com/trainings/se/107/api/SolidEdgeGeometry~Face~GetParamAtPoint.html), [Face.GetParamOnFace](https://support.industrysoftware.automation.siemens.com/trainings/se/107/api/SolidEdgeGeometry~Face~GetParamOnFace.html), [Face.GetPointAtParam](https://support.industrysoftware.automation.siemens.com/trainings/se/107/api/SolidEdgeGeometry~Face~GetPointAtParam.html), [Edge.GetRange](https://support.industrysoftware.automation.siemens.com/trainings/se/107/api/SolidEdgeGeometry~Edge~GetRange.html), [reference enum](https://support.industrysoftware.automation.siemens.com/trainings/se/107/api/SolidEdgeConstants~ReferenceElementConstants.html). ReferenceElementConstants uses igNormalSide=2/igReverseNormalSide=1; feature sides use igRight=2/igLeft=1.

The recording mock validates dispatch and typed descriptors; its analytic topology covers axis-aligned extruded boxes, plus base-tab box topology and an analytic full-width flange volume effect. Revolutions and assemblies still use signature stand-ins; non-right-angle flange volume is approximate. It does not execute the generated VB, convert real type libraries, emulate a CAD kernel, or certify SAFEARRAY marshalling, trimmed-surface evaluation or native feature validity. The VB10 gate compiles all generated code; Framework-only type-library-import APIs have throwing signature stubs on the Linux .NET 8 compile host.

## Real-run acceptance

Confirm all listed APIs against the installed 2026 type information; verify native ordered feature history, feature health, volume/bounds, partial revolution direction, symmetric extent distance, face sketch transforms, countersink/drill angles, chamfer flip, pattern index/anchor/circle centre, mirror results, sweep/loft origins and tangent defaults, assembly relation offsets/orientation and saved references, sheet-metal flange side/length/bend defaults, native/STEP geometry and metadata after saves. The measured base extrusion volume is 1.5e-5 m³ for a 50×30×10 mm block. Native assemblies use the earlier native files within the same run folder. Confirm the portal privacy scan on saved bytes.

## Design coverage

51 scripted / 46 explicitly not scripted. This means mock dispatch completion, not a successful CAD run.

| Design | Status / reason |
|---|---|
| P01a | scripted |
| P01b | scripted |
| P02a | scripted |
| P02b | scripted |
| P03a | scripted |
| P03b | scripted |
| P04a | scripted |
| P04b | scripted |
| P04c | scripted |
| P04d | scripted |
| P04e | scripted |
| P05a | scripted |
| P05b | scripted |
| P05c | scripted |
| P05d | scripted |
| P05e | scripted |
| P05f | scripted |
| P06a | scripted |
| P06b | scripted |
| P07a | scripted |
| P07b | scripted |
| P08a | scripted |
| P08b | scripted |
| P09a | scripted |
| P09b | scripted |
| P10a | scripted |
| P10b | scripted |
| P11a | scripted |
| P11b | scripted |
| P12a | Solid Edge mapping not implemented for parameter; preserve requested expression history |
| P12b | Solid Edge mapping not implemented for parameter; preserve requested expression history |
| P13a | scripted |
| P13b | scripted |
| P14a | Solid Edge mapping not implemented for sketch3d; preserve requested application semantics |
| P14b | Solid Edge mapping not implemented for sketch3d; preserve requested application semantics |
| P15a | Solid Edge mapping not implemented for appearance; preserve requested application semantics |
| P15b | Solid Edge mapping not implemented for appearance; preserve requested application semantics |
| P16a | scripted |
| S01a | scripted |
| S01b | scripted |
| S02a | scripted |
| S02b | scripted |
| S02c | scripted |
| S02d | Sheet-metal flange height_datum alternative mapping is not implemented |
| S02e | Sheet-metal flange bend_position alternative mapping is not implemented |
| S02f | Sheet-metal flange option mapping is not implemented: from_corner, offset, width, width_type |
| S02g | Sheet-metal flange option mapping is not implemented: offset1, offset2, width_type |
| S02h | Sheet-metal flange option mapping is not implemented: bend_relief_depth |
| S02i | Sheet-metal flange option mapping is not implemented: bend_transition |
| S03a | Sheet-metal multi-edge flange requires corner-gap and corner-relief mapping |
| S03b | Sheet-metal multi-edge flange requires corner-gap and corner-relief mapping |
| S03c | Sheet-metal multi-edge flange requires corner-gap and corner-relief mapping |
| S03d | Sheet-metal multi-edge flange requires corner-gap and corner-relief mapping |
| S03e | Sheet-metal multi-edge flange requires corner-gap and corner-relief mapping |
| S03f | Sheet-metal multi-edge flange requires corner-gap and corner-relief mapping |
| S04a | Sheet-metal hem mapping is not implemented; native ordered API and saved-state validation required |
| S04b | Sheet-metal hem mapping is not implemented; native ordered API and saved-state validation required |
| S04c | Sheet-metal hem mapping is not implemented; native ordered API and saved-state validation required |
| S04d | Sheet-metal hem mapping is not implemented; native ordered API and saved-state validation required |
| S04e | Sheet-metal hem mapping is not implemented; native ordered API and saved-state validation required |
| S04f | Sheet-metal hem mapping is not implemented; native ordered API and saved-state validation required |
| S04g | Sheet-metal hem mapping is not implemented; native ordered API and saved-state validation required |
| S05a | Sheet-metal multi-edge flange requires corner-gap and corner-relief mapping |
| S06a | Sheet-metal flange option mapping is not implemented: bend_relief, bend_relief_width |
| S06b | Sheet-metal flange option mapping is not implemented: bend_relief, bend_relief_width |
| S06c | Sheet-metal flange option mapping is not implemented: bend_relief, bend_relief_width |
| S06d | Sheet-metal flange option mapping is not implemented: bend_relief, bend_relief_width |
| S07a | Sheet-metal corner_round mapping is not implemented; native ordered API and saved-state validation required |
| S07b | Sheet-metal corner_round mapping is not implemented; native ordered API and saved-state validation required |
| S07c | Sheet-metal corner_round mapping is not implemented; native ordered API and saved-state validation required |
| S13a | scripted |
| S13b | scripted |
| S13c | Mixed feature mirror needs a proven common installed interface array; Hole and Pattern arrays cannot be combined as Object() |
| S13d | Sheet-metal flat_pattern mapping is not implemented; native ordered API and saved-state validation required |
| A01a | scripted |
| A01b | scripted |
| A01c | scripted |
| A01d | scripted |
| A01e | Assembly suppression mapping is not implemented (Occurrence.Status is not a suppression setter) |
| A02a | scripted |
| A02b | scripted |
| A03a | scripted |
| A03b | scripted |
| A04a | scripted |
| A04b | scripted |
| A05a | Assembly insert relationship mapping is not implemented; requires curved geometry references and Relations3d solver options |
| A05b | Assembly insert relationship mapping is not implemented; requires curved geometry references and Relations3d solver options |
| A06a | Assembly tangent relationship mapping is not implemented; requires curved geometry references and Relations3d solver options |
| A06b | Assembly tangent relationship mapping is not implemented; requires curved geometry references and Relations3d solver options |
| A07a | scripted |
| A07b | scripted |
| A08a | Solid Edge mapping not implemented for model_state; preserve requested application semantics |
| A08b | Solid Edge mapping not implemented for model_state; preserve requested application semantics |
| A09a | Solid Edge mapping not implemented for view_representation; preserve requested application semantics |
| A09b | Solid Edge mapping not implemented for view_representation; preserve requested application semantics |
| A10a | Solid Edge mapping not implemented for appearance; preserve requested application semantics |
| A10b | Solid Edge mapping not implemented for appearance; preserve requested application semantics |
