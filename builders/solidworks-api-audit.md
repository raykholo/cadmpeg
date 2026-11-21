# SolidWorks dispatch audit (2018+)

## SolidWorks 2026 round 3, builder 2026.11.21.3

Round 2 (2026.11.21.2, revision 34.4.0): 23 ok, 14 failed, 62 not scripted.
Every failing sketch-entity call logged `coordinates(m)=0,0,0,0,0,0`: the
CreatePoint -> MultiplyTransform(ModelToSketchTransform) -> MathPoint.ArrayData
path returned (0,0,0) for every point, even with the owned CDbl copy. Recipes
whose points sit at the sketch origin built by coincidence.

Revision 34+ now treats a non-zero model point that maps to exactly (0,0,0) as
the defect, unless the exact default-plane mapping also puts it at the sketch
origin (offset-plane centres such as P11/P13 are genuinely zero). Recovery, in
order, each a named per-recipe mitigation:

1. `localpoint-zero-detected`: the defect was seen.
2. `localpoint-matrix`: the point is multiplied in VBA by the transform's own
   [IMathTransform.ArrayData](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IMathTransform~ArrayData.html):
   16 doubles, rotation rows 0-8, translation 9-11, scale 12, 13-15 unused,
   applied to a row vector: local = (p x R) * scale + t. The matrix must have
   orthonormal rotation rows and a non-zero scale.
3. `localpoint-matrix-mismatch`: on a default plane the matrix result disagreed
   with the exact plane mapping and was not used.
4. `localpoint-planemap`: the exact default-plane mapping: XY (Front) x=X, y=Y;
   XZ (Top) x=X, y=-Z; YZ (Right) x=-Z, y=Y; sketch z = 0. Offset planes keep
   their base plane's axes.
5. A sketch on a model face with no usable matrix fails with "refusing to draw
   at the sketch origin" instead of drawing there.

Each recovery writes a `step=LocalPoint` log line with the model point, the
plane, the path and (once per recipe) the raw matrix, so the next run shows
which layer is broken. Below revision 34 the original path is unchanged. The
mock's Top/Right planes previously had inverted normals (sketch y = +Z on Top);
it now builds real 16-value transforms with SolidWorks' plane axes.

The remaining failures do not depend on the zero coordinates (their bodies come
from origin-centred rectangles and circles that built in P04a/P05a/P03a/P16a):

* P04c, A05a/b: the first entity (append=False) was selected by MultiSelect2,
  every appended second entity failed the `= 1` return test. On an append the
  builder now compares ISelectionMgr.GetSelectedObjectCount2(-1) before and
  after and accepts a growth of exactly one (`multiselect2-append-count`,
  primary-failed = return was not 1, fallback-ok = the selection grew by one).
  The failure message carries `selected-before`/`after`.
* P05c/d: distance-distance chamfers returned no feature while distance-angle
  chamfers (P05a/b) built. The API Help names Width and OtherDist as the two
  distances of swChamferDistanceDistance; the earlier note below kept them only
  in VertexChamDist1/2 with Width = 0. Revision 34+ fills both slot pairs
  (`chamfer-dd-both-slots`); earlier revisions keep the legacy arguments.
* P04d/e: the variable-radius FeatureFillet3 returned no feature after a
  successful selection. The cause is not established. On revision 34+ a fillet
  or chamfer that returns nothing now reports the selection count by mark
  (`selected=n mark0=n mark1=n`), which separates a lost mark from a rejected
  feature definition.

## SolidWorks 2026 compatibility, builder 2026.11.21.1

The November 21 field run has 15 successes, 22 failures and 62 skips (15 of
the skips are dependencies of P02a). Revision 34 is SolidWorks 2026; revisions
32/33 are 2024/2025. The previous generated macro only guarded `major < 26`.
There was no existing 2026-specific branch to correct.

New behavior is guarded at revision 34: copy math-point coordinates into an
owned VBA array, create sketch entities with AddToDB enabled only during the
creation call, and try document-level MultiSelect2 if topology Select4 returns
False. Preserve the previous AddToDB value on success and on recipe failure;
dimensions run after restoration. The legacy paths remain for earlier releases.

Additional independently recorded contracts:

| Interface | Member | Signature | Result |
|---|---|---|---|
| IModelDocExtension | [MultiSelect2](https://help.solidworks.com/2026/English/api/sldworksapi/SOLIDWORKS.Interop.sldworks~SOLIDWORKS.Interop.sldworks.IModelDocExtension~MultiSelect2.html) | Objects O, AppendFlag B, Data O | Integer count; require 1 for the single resolved object |
| ISketchManager | [AddToDB](https://help.solidworks.com/2024/english/api/sldworksapi/solidworks.interop.sldworks~solidworks.interop.sldworks.isketchmanager~addtodb.html) | Boolean get/put | Avoids grid/entity snapping; restore operating mode afterward |

These are compatibility mitigations, not proof of a documented API break in
2026. The field log cannot distinguish math-array lifetime, inferencing/snapping,
command state or a SolidWorks dispatch defect. In particular, ArrayData sharing
is a low-confidence hypothesis: two-point rectangles and 2D lines make two
LocalPoint calls, whereas centered rectangles make one and 3D lines bypass it.
No reviewed API documentation establishes a new coordinate unit or Select4
signature in 2026. New errors include operation inputs in mm, actual call
coordinates in metres, selection marks and append state. The VBA log records
successful use of the fallback and the builder version, so the next run can
separate selection-path recovery from new downstream failures.

Reviewed against the official API Help declarations and parameter descriptions,
including the interface hierarchy and automation property access rules. The
independent executable contract is `builders/mock/solidworks_signatures.py`;
its entries are not inferred from the emitter or mock's Python signatures.

B = Boolean; I = VBA Long (COM Integer/Short as declared by that member);
D = Double; S = String; O = object/VARIANT (including Nothing or Empty where
applicable); A = SAFEARRAY(Double); L = ByRef Long. Types below are in call order.
A property put adds the assigned value after its index arguments.

## Corrections and interface conversions

- `ISketch.GetFeature()` does not exist. After closing the sketch, use
  `IModelDoc2.FeatureByPositionReverse(0)`. `ActiveSketch` and
  `ModelToSketchTransform` remain property gets.
- `SetUserPreferenceToggle` is a two-argument Sub, not a Boolean function.
  Keep the swInputDimValOnCreate=10 guard and all original preference restoration.
- Use `FeatureExtrusion3` (23 args, introduced 2014) and `FeatureCut4` (27 args,
  introduced 2017, adding OptimizeGeometry=False). The previous extrusion/cut
  variants were documented legacy calls; these are upgrades, not invented names.
- `CreatePoint` takes one array of three doubles, not three scalar arguments
  and not a variant-element array. VBA now uses Double(2); Python VT_ARRAY|VT_R8.
  `CreateTransform` and appearance puts likewise use arrays of doubles.
- `GetBodies2` and part appearance belong to IPartDoc. Component insertion,
  mates, fixing and unfixing belong to IAssemblyDoc. Face/edge selection uses
  IEntity. VBA now obtains these through typed assignments, and Python uses
  QueryInterface with IIDs from the installed type library. The mock rejects
  calls through the original document/face dispatch that require another interface.
- `CustomPropertyManager(config)` is an indexed PROPERTYGET. Python now uses
  DISPATCH_PROPERTYGET explicitly, as SummaryInfo already used PROPERTYPUT.
- Component-pattern Select4 now uses an ISelectData with Mark=1 (previously
  Nothing/mark 0), as required by FeatureLinearPattern3.
- Null geometry/math/dimension results now fail with a named step before the
  next dereference. VBA dimension access checks GetDimension2 before SystemValue.

## Calls retained after review

The feature calls below have the documented owners, argument order and arity.
In particular FeatureRevolve2=20, FeatureFillet3=14, InsertFeatureChamfer=8,
HoleWizard5=27, InsertProtrusionBlend2=18, InsertProtrusionSwept3=17,
FeatureLinearPattern3=10 and FeatureCircularPattern4=7. The last four are
legacy variants documented in 2018; newer feature-data workflows are not needed
for these recipes. InsertRefPlane returns IRefPlane, so retrieve its IFeature
through FeatureByPositionReverse before selecting it as a feature. AddMate5
returns IMate2, not IFeature. InsertFeatureShell is a Sub; check the last feature
and its type afterward. Chamfer distance-distance values belong in arguments
6/7 (VertexChamDist1/2), despite the misleading names; that call was already right.

SaveAs remains IModelDocExtension.SaveAs(Name, Version, Options, ExportData,
ByRef Errors, ByRef Warnings): six arguments. SaveAs3 was introduced after 2018.
SelectByID2 is not emitted. If added, its documented signature has **nine**
arguments (including Callout and SelectOption), not eight.

## Method inventory

Each member links directly to its owning interface's official declaration.
“Void” means no return-value check is valid.

| Interface | Method | Arity | Ordered argument types | Return note |
|---|---|---:|---|---|
| ISldWorks | [GetUserPreferenceToggle](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.ISldWorks~GetUserPreferenceToggle.html) | 1 | I |  |
| ISldWorks | [SetUserPreferenceToggle](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.ISldWorks~SetUserPreferenceToggle.html) | 2 | I B | Void |
| ISldWorks | [GetUserPreferenceStringValue](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.ISldWorks~GetUserPreferenceStringValue.html) | 1 | I |  |
| ISldWorks | [GetUserPreferenceIntegerValue](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.ISldWorks~GetUserPreferenceIntegerValue.html) | 1 | I |  |
| ISldWorks | [SetUserPreferenceIntegerValue](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.ISldWorks~SetUserPreferenceIntegerValue.html) | 2 | I I |  |
| ISldWorks | [GetExecutablePath](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.ISldWorks~GetExecutablePath.html) | 0 | — |  |
| ISldWorks | [GetCurrentLanguage](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.ISldWorks~GetCurrentLanguage.html) | 0 | — |  |
| ISldWorks | [NewDocument](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.ISldWorks~NewDocument.html) | 4 | S I D D |  |
| ISldWorks | [RevisionNumber](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.ISldWorks~RevisionNumber.html) | 0 | — |  |
| ISldWorks | [GetMathUtility](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.ISldWorks~GetMathUtility.html) | 0 | — |  |
| ISldWorks | [OpenDoc6](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.ISldWorks~OpenDoc6.html) | 6 | S I I S L L |  |
| ISldWorks | [ActivateDoc3](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.ISldWorks~ActivateDoc3.html) | 4 | S B I L |  |
| ISldWorks | [CloseDoc](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.ISldWorks~CloseDoc.html) | 1 | S | Void |
| IModelDoc2 | [FirstFeature](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IModelDoc2~FirstFeature.html) | 0 | — |  |
| IModelDoc2 | [ClearSelection2](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IModelDoc2~ClearSelection2.html) | 1 | B | Void |
| IModelDoc2 | [AddDimension2](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IModelDoc2~AddDimension2.html) | 3 | D D D |  |
| IModelDoc2 | [InsertFeatureShell](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IModelDoc2~InsertFeatureShell.html) | 2 | D B | Void |
| IModelDoc2 | [InsertAxis2](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IModelDoc2~InsertAxis2.html) | 1 | B |  |
| IModelDoc2 | [FeatureByPositionReverse](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IModelDoc2~FeatureByPositionReverse.html) | 1 | I |  |
| IModelDoc2 | [EditSketch](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IModelDoc2~EditSketch.html) | 0 | — | Void |
| IModelDoc2 | [GraphicsRedraw2](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IModelDoc2~GraphicsRedraw2.html) | 0 | — | Void |
| IModelDoc2 | [GetConfigurationNames](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IModelDoc2~GetConfigurationNames.html) | 0 | — |  |
| IModelDoc2 | [GetTitle](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IModelDoc2~GetTitle.html) | 0 | — |  |
| IModelDoc2 | [EditRebuild3](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IModelDoc2~EditRebuild3.html) | 0 | — |  |
| IPartDoc | [GetBodies2](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IPartDoc~GetBodies2.html) | 2 | I B |  |
| IAssemblyDoc | [AddComponent5](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IAssemblyDoc~AddComponent5.html) | 8 | S I S B S D D D |  |
| IAssemblyDoc | [AddMate5](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IAssemblyDoc~AddMate5.html) | 15 | I I B D D D D D D D D B B I L | IMate2 |
| IAssemblyDoc | [FixComponent](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IAssemblyDoc~FixComponent.html) | 0 | — | Void |
| IAssemblyDoc | [UnfixComponent](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IAssemblyDoc~UnfixComponent.html) | 0 | — | Void |
| IModelDocExtension | [SelectByRay](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IModelDocExtension~SelectByRay.html) | 11 | D D D D D D D I B I I |  |
| IModelDocExtension | [SaveAs](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IModelDocExtension~SaveAs.html) | 6 | S I I O L L |  |
| ISketchManager | [InsertSketch](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.ISketchManager~InsertSketch.html) | 1 | B | Void |
| ISketchManager | [Insert3DSketch](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.ISketchManager~Insert3DSketch.html) | 1 | B | Void |
| ISketchManager | [CreateCornerRectangle](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.ISketchManager~CreateCornerRectangle.html) | 6 | D D D D D D |  |
| ISketchManager | [CreateCircleByRadius](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.ISketchManager~CreateCircleByRadius.html) | 4 | D D D D |  |
| ISketchManager | [CreateLine](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.ISketchManager~CreateLine.html) | 6 | D D D D D D |  |
| ISketchManager | [CreateCenterLine](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.ISketchManager~CreateCenterLine.html) | 6 | D D D D D D |  |
| ISketchManager | [CreatePoint](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.ISketchManager~CreatePoint.html) | 3 | D D D |  |
| ISketchManager | [Create3PointArc](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.ISketchManager~Create3PointArc.html) | 9 | D D D D D D D D D |  |
| IFeatureManager | [FeatureExtrusion3](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IFeatureManager~FeatureExtrusion3.html) | 23 | B B B I I D D B B B B D D B B B B B B B I D B |  |
| IFeatureManager | [FeatureCut4](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IFeatureManager~FeatureCut4.html) | 27 | B B B I I D D B B B B D D B B B B B B B B B B I D B B |  |
| IFeatureManager | [FeatureRevolve2](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IFeatureManager~FeatureRevolve2.html) | 20 | B B B B B B I I D D B B D D I D D B B B |  |
| IFeatureManager | [FeatureFillet3](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IFeatureManager~FeatureFillet3.html) | 14 | I D D D I I I O O O O O O O |  |
| IFeatureManager | [InsertFeatureChamfer](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IFeatureManager~InsertFeatureChamfer.html) | 8 | I I D D D D D D |  |
| IFeatureManager | [InsertRefPlane](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IFeatureManager~InsertRefPlane.html) | 6 | I D I D I D | IRefPlane |
| IFeatureManager | [HoleWizard5](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IFeatureManager~HoleWizard5.html) | 27 | I I I S I D D D D D D D D D D D D D D D S B B B B B B |  |
| IFeatureManager | [FeatureLinearPattern3](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IFeatureManager~FeatureLinearPattern3.html) | 10 | I D I D B B S S B B |  |
| IFeatureManager | [FeatureCircularPattern4](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IFeatureManager~FeatureCircularPattern4.html) | 7 | I D B S B B B |  |
| IFeatureManager | [InsertMirrorFeature](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IFeatureManager~InsertMirrorFeature.html) | 4 | B B B B |  |
| IFeatureManager | [InsertProtrusionBlend2](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IFeatureManager~InsertProtrusionBlend2.html) | 18 | B B B D I I D D B B B D D I B B B I |  |
| IFeatureManager | [InsertProtrusionSwept3](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IFeatureManager~InsertProtrusionSwept3.html) | 17 | B B I B B I I B D D I I B B B D B |  |
| IFeature | [GetTypeName2](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IFeature~GetTypeName2.html) | 0 | — |  |
| IFeature | [GetNextFeature](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IFeature~GetNextFeature.html) | 0 | — |  |
| IFeature | [Select2](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IFeature~Select2.html) | 2 | B I |  |
| ISketchSegment | [Select4](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.ISketchSegment~Select4.html) | 2 | B O |  |
| ISketchPoint | [Select4](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.ISketchPoint~Select4.html) | 2 | B O |  |
| ISelectionMgr | [CreateSelectData](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.ISelectionMgr~CreateSelectData.html) | 0 | — |  |
| IMathUtility | [CreatePoint](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IMathUtility~CreatePoint.html) | 1 | A |  |
| IMathUtility | [CreateTransform](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IMathUtility~CreateTransform.html) | 1 | A |  |
| IMathPoint | [MultiplyTransform](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IMathPoint~MultiplyTransform.html) | 1 | O |  |
| IDisplayDimension | [GetDimension2](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IDisplayDimension~GetDimension2.html) | 1 | I |  |
| ICustomPropertyManager | [Delete2](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.ICustomPropertyManager~Delete2.html) | 1 | S |  |
| ICustomPropertyManager | [Add3](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.ICustomPropertyManager~Add3.html) | 4 | S I S I |  |
| IComponent2 | [Select4](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IComponent2~Select4.html) | 3 | B O B |  |
| IComponent2 | [GetModelDoc2](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IComponent2~GetModelDoc2.html) | 0 | — |  |
| IComponent2 | [GetCorrespondingEntity](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IComponent2~GetCorrespondingEntity.html) | 1 | O |  |
| IComponent2 | [SetSuppression2](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IComponent2~SetSuppression2.html) | 1 | I |  |
| IEntity | [Select4](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IEntity~Select4.html) | 2 | B O |  |
| IBody2 | [GetFaces](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IBody2~GetFaces.html) | 0 | — |  |
| IBody2 | [GetEdges](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IBody2~GetEdges.html) | 0 | — |  |
| IFace2 | [GetClosestPointOn](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IFace2~GetClosestPointOn.html) | 3 | D D D |  |
| IEdge | [GetClosestPointOn](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IEdge~GetClosestPointOn.html) | 3 | D D D |  |
| IEdge | [GetCurve](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IEdge~GetCurve.html) | 0 | — |  |
| IEdge | [GetStartVertex](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IEdge~GetStartVertex.html) | 0 | — |  |
| IEdge | [GetEndVertex](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IEdge~GetEndVertex.html) | 0 | — |  |
| IVertex | [GetPoint](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IVertex~GetPoint.html) | 0 | — |  |
| ICurve | [Evaluate2](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.ICurve~Evaluate2.html) | 2 | D I |  |

## Property inventory

Read/write entries show the index/get signature and the complete put signature.
A dash in the put column means read only. No zero-index property is invoked as
a method. Indexed properties use the documented index argument(s).

| Interface | Property | Get/index types | Put types |
|---|---|---|---|
| ISldWorks | [Visible](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.ISldWorks~Visible.html) | (no index) | B |
| IModelDoc2 | [ShowFeatureErrorDialog](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IModelDoc2~ShowFeatureErrorDialog.html) | (no index) | B |
| IModelDoc2 | [SketchManager](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IModelDoc2~SketchManager.html) | (no index) | — |
| IModelDoc2 | [FeatureManager](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IModelDoc2~FeatureManager.html) | (no index) | — |
| IModelDoc2 | [Extension](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IModelDoc2~Extension.html) | (no index) | — |
| IModelDoc2 | [SelectionManager](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IModelDoc2~SelectionManager.html) | (no index) | — |
| IModelDoc2 | [SummaryInfo](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IModelDoc2~SummaryInfo.html) | I | I S |
| IPartDoc | [MaterialPropertyValues](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IPartDoc~MaterialPropertyValues.html) | (no index) | A |
| ISketchManager | [ActiveSketch](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.ISketchManager~ActiveSketch.html) | (no index) | — |
| ISketch | [ModelToSketchTransform](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.ISketch~ModelToSketchTransform.html) | (no index) | — |
| ISketchSegment | [ConstructionGeometry](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.ISketchSegment~ConstructionGeometry.html) | (no index) | B |
| IModelDocExtension | [CustomPropertyManager](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IModelDocExtension~CustomPropertyManager.html) | S | — |
| ISelectData | [Mark](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.ISelectData~Mark.html) | (no index) | I |
| IMathPoint | [ArrayData](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IMathPoint~ArrayData.html) | (no index) | A |
| IMathTransform | [ArrayData](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IMathTransform~ArrayData.html) | (no index) | A |
| IDimension | [SystemValue](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IDimension~SystemValue.html) | (no index) | D |
| IFace2 | [Normal](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IFace2~Normal.html) | (no index) | — |
| IFace2 | [MaterialPropertyValues](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IFace2~MaterialPropertyValues.html) | (no index) | A |
| IComponent2 | [Transform2](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IComponent2~Transform2.html) | (no index) | O |
| IComponent2 | [Visible](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IComponent2~Visible.html) | (no index) | I |
| IComponent2 | [MaterialPropertyValues](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IComponent2~MaterialPropertyValues.html) | (no index) | A |

## Evidence and practical limits

The original field results have descriptions but no step or Erl, so **exact
failing statements cannot be recovered from those rows**. The regression fixture
preserves all 35 failed IDs and descriptions, without depending on the volunteer's
external filesystem. All 35 designs execute under the stricter recording mock.
The 28 unsupported-member failures share sketches that previously called the
nonexistent GetFeature; this is a candidate mapping, not proof of their location.
P02a/b and P07a/b had type mismatches and exercise typed math/transform arrays.
P10a/b and D04a had null-object errors and exercise line/arc/dimension results,
now guarded. Their original root causes remain unproven until a new real run.
The 47 real gaps remain unsupported; the 17 assembly skips in that field run
were dependency skips, not additional implementation gaps.

Both front ends set the design/API step before API statement groups; VBA also
numbers executable statements and reports `step (line Erl): Err.Description`.
Python reports the corresponding design/API step with the original exception.
The mock logs and validates each dispatch's owner, name, arity, scalar input types,
ByRef Longs, property access kind and double-array marshaling before normalizing
its older human-readable log. Independent VBA lint checks method/property names,
owners and arities across the generated macro, including synthetic cut coverage.

A recording double cannot certify topology, feature success, database availability
or COM runtime behavior. No real SolidWorks or VBA compiler is available on this
host. The queried SolidWorks interfaces and pywin32 dispatch path still need
Windows validation; no undocumented signature has been substituted silently.

The standard installed SOLIDWORKS VBA type-library reference is required by the
explicit interface assignments. The Python native-COM plumbing follows
[pywin32 QueryInterface](https://github.com/mhammond/pywin32/blob/main/com/win32com/src/PyIUnknown.cpp)
and [type information](https://github.com/mhammond/pywin32/blob/main/com/win32com/client/build.py).
The interface conversions follow the official
[SOLIDWORKS hierarchy guide](https://help.solidworks.com/2025/English/api/sldworksapiprogguide/GettingStarted/Understanding_the_SolidWorks_API_Class_Hierarchy.htm).

## SW 2023 SP5 revolve stop and incremental reporting (2026-11-20)

The field report cannot establish the failing COM statement: the supplied screenshot
shows an extruded part and no error, and the old runner did not checkpoint results.
The following distinguishes verified defects from the change to axis construction.

### Revolve contract

[FeatureRevolve2 API Help](https://help.solidworks.com/2021/English/api/sldworksapi/SOLIDWORKS.Interop.sldworks~SOLIDWORKS.Interop.sldworks.IFeatureManager~FeatureRevolve2.html)
and the [2024 declaration and angle descriptions](https://help.solidworks.com/2024/english/api/sldworksapi/solidworks.interop.sldworks~solidworks.interop.sldworks.ifeaturemanager~featurerevolve2.html)
confirm **20**, not 18, arguments. The names in the field request also total 20.
The ordered parameter names are recorded independently in
`mock/solidworks_signatures.py::REVOLVE_PARAMETERS`; the type signature remains
`BBBBBBIIDDBBDDIDDBBB`. Both existing front ends already passed this signature
and converted the recipe's degrees to radians in argument 9. Reducing the call
to 18 arguments would introduce a dispatch error, so the 20-argument call is
retained. The independent mock rejects 18 arguments and wrong Boolean/integer
positions before dispatch. Tests cover both 360 and 270 degrees.

The help specifies profile mark 0 and axis mark 4 **or** 16. Thus the old mark 4
was not itself a documented signature violation. Previously the runner reopened
the profile, created a centerline, closed the sketch, then selected the retained
segment object. It now creates an explicit world reference axis from a separate
construction sketch, clears selections, selects the original profile at 0, and
selects the reference axis at 16. This avoids depending on the profile's edit
state and a sketch-segment reference across sketch closure. It also avoids
looking up localized axis names. See
[InsertAxis2](https://help.solidworks.com/2022/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IModelDoc2~InsertAxis2.html):
one Boolean AutoSize argument, Boolean success result. Axis creation, lookup,
and both selections are checked before FeatureRevolve2. The mock tracks cleared
and appended selections and rejects missing profiles, missing axes, and unmarked
axes; it accepts documented construction centerlines as well as reference axes.
The old centerline approach is not proven to have caused the volunteer's stop.

### Review of features used after P01

Each row was checked against its linked declaration, parameter order, and
selection remarks. No further argument-count/order mismatch was found. The
independent mock's typed dispatch inventory agrees with these declarations;
we did not change correct legacy calls merely because newer variants exist.
Lengths are passed in metres; angles in radians.

| API / reviewed declaration | Arguments | Selection / parameter checks |
|---|---:|---|
| [InsertProtrusionSwept3](https://help.solidworks.com/2017/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IFeatureManager~InsertProtrusionSwept3.html) | 17 | Profile 1, path 4; guide 2 unused. Propagate, Alignment, TwistCtrlOption, KeepTangency, BAdvancedSmoothing, StartMatchingType, EndMatchingType, IsThinBody, Thickness1, Thickness2, ThinType, PathAlign, Merge, UseFeatScope, UseAutoSelect, TwistAngle, BMergeSmoothFaces. |
| [InsertProtrusionBlend2](https://help.solidworks.com/2018/english/api/sldworksapi/SOLIDWORKS.Interop.sldworks~SOLIDWORKS.Interop.sldworks.IFeatureManager~InsertProtrusionBlend2.html) | 18 | Profiles selected in recipe order, mark 1. Closed, KeepTangency, ForceNonRational, TessToleranceFactor, StartMatchingType, EndMatchingType, StartTangentLength, EndTangentLength, StartTangentDir, EndTangentDir, IsThinBody, Thickness1, Thickness2, ThinType, Merge, UseFeatScope, UseAutoSelect, GuideCurveInfluence. |
| [HoleWizard5](https://help.solidworks.com/2021/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IFeatureManager~HoleWizard5.html) | 27 | GenericHoleType, StandardIndex, FastenerTypeIndex, SSize, EndType, Diameter, Depth, Length, Value1 through Value12, ThreadClass, RevDir, FeatureScope, AutoSelect, AssemblyFeatureScope, AutoSelectComponents, PropagateFeatureToParts. Support selected by ray at the requested model point, mark 0. |
| [FeatureFillet3](https://help.solidworks.com/2024/english/api/sldworksapi/solidworks.interop.sldworks~solidworks.interop.sldworks.ifeaturemanager~featurefillet3.html) | 14 | Edges at 1. Options, R1, R2, Rho, Ftyp, OverflowType, ConicRhoType, Radii, Dist2Arr, RhoArr, SetBackDistances, PointRadiusArray, PointDist2Array, PointRhoArray. Variable endpoint radii use Radii; unused arrays Empty/None. |
| [InsertFeatureChamfer](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IFeatureManager~InsertFeatureChamfer.html) | 8 | Options, ChamferType, Width, Angle, OtherDist, VertexChamDist1, VertexChamDist2, VertexChamDist3. Distance-distance values remain in positions 6/7; angle-distance uses 3/4. |
| [FeatureLinearPattern3](https://help.solidworks.com/2015/english/api/sldworksapi/SOLIDWORKS.Interop.sldworks~SOLIDWORKS.Interop.sldworks.IFeatureManager~FeatureLinearPattern3.html) | 10 | Num1, Spacing1, Num2, Spacing2, FlipDir1, FlipDir2, DName1, DName2, GeometryPattern, VaryInstance. Part directions 1/2, features 4; assembly components 1, directions 2/4. |
| [FeatureCircularPattern4](https://help.solidworks.com/2024/english/api/sldworksapi/solidworks.interop.sldworks~solidworks.interop.sldworks.ifeaturemanager~featurecircularpattern4.html) | 7 | Number, Spacing, FlipDirection, DName, GeometryPattern, EqualSpacing, VaryInstance. Axis 1, features 4; EqualSpacing=True makes Spacing the total angle in radians. |
| [InsertMirrorFeature](https://help.solidworks.com/2024/English/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IFeatureManager~InsertMirrorFeature.html?format=P&value=) | 4 | BMirrorBody, BGeometryPattern, BMerge, BKnit. Feature seeds 1, mirror plane 2. |
| [InsertRefPlane](https://help.solidworks.com/2022/English/api/sldworksapi/SOLIDWORKS.Interop.sldworks~SOLIDWORKS.Interop.sldworks.IFeatureManager~InsertRefPlane.html) | 6 | Three ordered constraint/integer and distance-or-angle/double pairs; reference marks 0/1/2. Offset planes use the first reference at 0. Returns IRefPlane, then the runner retrieves the newest IFeature. |

Some 2023 Help URLs returned only the site's navigation shell; the linked
2015–2024 declarations provide the readable contracts for these retained APIs.
Actual installed SolidWorks 2023 dispatch and kernel behavior still require a
real run, especially Hole Wizard database defaults and geometric validity.

### Durable results and failure handling

Both front ends create valid empty JSON on startup and rewrite the whole result
array after every recipe, before closing its document, including failed and
not-scripted rows. Cleanup changes rewrite the same row instead of appending a
duplicate. Python replaces the file from a completed UTF-8 temporary file; VBA
uses its UTF-8 writer. VBA JSON quoting now escapes all control characters.

A recipe error appends a timestamped `FixtureBuilder.log` entry containing recipe,
step, Erl, Err.Number and Err.Description before persisting the failed row.
Python uses its traceback line and HRESULT/errno equivalents. Errors are cleaned
of unrelated paths as before. Logs are packaged alongside results when present.
VBA uses `Resume Finished` to leave its active handler before reporting/cleanup;
cleanup failures are logged and checkpointed, and reporting failures propagate
to the final visible error rather than disappearing under `On Error Resume Next`.
Diagnostic formatting and I/O helpers preserve the failing CAD step.

[ShowFeatureErrorDialog](https://help.solidworks.com/2020/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IModelDoc2~ShowFeatureErrorDialog.html)
is disabled for document work, alongside the existing input-dimension, rebuild,
and save-update guards. The output folder now comes from OUTPUT_FOLDER (fallback
CurDir$), eliminating the startup InputBox. The sole MsgBox occurs at completion
or fatal shutdown after preference restoration. A COM server crash or call that
never returns cannot be caught by an in-process macro; completed rows remain on
disk, while a real SolidWorks run is needed to exclude such a host failure.

Validation: `python3 builders/gen/generate.py` succeeded. With the lane TMPDIR,
the requested five unittest modules passed: **65 tests, 18.942 seconds, OK**.
This includes failure injection at recipe 3, first-recipe persistence, log-before-
result ordering, continuation after failure/cleanup failure, revolve arity/types,
axis marks, radians, and generated VBA lint/dispatch/handler checks.
