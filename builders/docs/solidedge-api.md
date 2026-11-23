# Solid Edge 2026 installed API audit

Generated script: [build_solidedge.ps1](https://fixtures.dutchmancad.xyz/builders/solidedge/build_solidedge.ps1).

All signatures below were read by reflection from the installed Solid Edge 2026 type libraries. They are metadata, not copied vendor documentation or sample code. The implementation is original. Runtime discovery follows the attached application's executable directory, loads installed libraries with LoadTypeLibEx, and converts references in memory with TypeLibConverter. No SDK or redistributed interop binaries are required.

Measured constants: ordered modeling mode is 2; a closed profile uses End(1). A connected open trace uses End(12), combining single-chain and no-self-intersection validation. Two-dimensional line endpoints are 0/1; arc endpoints are 1/2. Three-dimensional sketch endpoints use Sketch3DKeypointType start=1/end=2. These are different enum families.

Array descriptors preserve imported interface types. Profile[] is required for the base extrusion's by-reference array. Homogeneous feature arrays retain their own interfaces. The installed MirrorCopies.Add VARIANT also accepts Object[] containing mixed Hole/Pattern features; mirroring Pattern[] alone does not reproduce that mixed operation. Double[], Int32[] and enum arrays retain numeric element types.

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
