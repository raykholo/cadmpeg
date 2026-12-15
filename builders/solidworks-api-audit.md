# SolidWorks dispatch audit (2018+)

## Round 4 (sheet metal), builder 2026.11.22.1

### Round-3 field run and its three causes

a volunteer's run of 2026.11.21.3 on SolidWorks 2026 (revision 34.4.0): 40 ok,
12 failed, 47 not scripted, no regressions. The 12 failures had three causes.

* Second selection (P04c, A02a/b, A03a/b, A04a/b, A05a/b). Every row logged
  `append=True mark=1 selected-before=2 after=2` after
  `select4->multiselect2 count=2 primary-failed=2 fallback-ok=1`. The builder
  read the "before" count after a Select4 that returned False, and Select4 had
  in fact selected the entity; MultiSelect2 then selected nothing new, so the
  count never grew. The baseline is now read before Select4. A Select4 that
  returns False but grew the selection (appending: by exactly one; replacing:
  from empty to one) is accepted (`select4-false-but-selected`, primary-failed
  = returned False, fallback-ok = the count proved it selected), so the
  fallback never selects twice. A replacing pick over an existing selection
  still falls back to MultiSelect2, which replaces it. Errors carry
  `selected-before`, `after-select4` and `after`. The assembly face points are
  in the component part's own frame (Geom runs on the component's model
  document, then GetCorrespondingEntity maps it): A02a's block face +Z through
  [0,0,10] mm logged 0,0,0.01 m, which is right.
* P04d/e variable fillet: FeatureFillet3 returned no feature with the edge at
  mark 1 (`selected=1 mark0=0 mark1=1`). The
  [FeatureFillet3 Help](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IFeatureManager~FeatureFillet3.html)
  says every array scales with the selected edges or the call fails, and its
  only variable-radius example passes 0 (not Empty) for every unused array and
  options Propagate|UniformRadius|AttachEdges|KeepFeatures. The builder keeps
  its first call and, if it returns nothing, retries once in the example's
  shape (`fillet3-variable-doc-example`, options 195, arrays 0, same radii in
  vertex order). This is a documented-shape retry, not a proven cause; a
  failure now reports both attempts and the selection counts.
* A01e: `SetSuppression2` returned success. Its return is
  [swSuppressionError_e](https://help.solidworks.com/2024/english/api/swconst/SolidWorks.Interop.swconst~SolidWorks.Interop.swconst.swSuppressionError_e.html), where
  swSuppressionChangeOk = 2 and 0 is swSuppressionBadComponent; the builder
  tested `<> 0`. It now requires 2 and names the status otherwise. The mock
  returned 0 for success and is corrected (and its enum name for state 2 is
  swComponentFullyResolved, as documented).

### Sheet-metal calls

Signatures from the 2024 API Help pages linked below (the base flange page also
checked on the 2026 Help), recorded in `mock/solidworks_signatures.py`. Every
member, and every enum value used, was also read from the
SolidWorks.Interop.sldworks / swconst 25.5.0 (SolidWorks 2017) and 32.1.0
(2024) NuGet assemblies: all exist in 2017, so the 2018 floor holds, and the
enum values are identical in both.

| Interface | Member | Ordered argument types | Returns / notes | Confidence |
|---|---|---|---|---|
| IFeatureManager | [InsertSheetMetalBaseFlange2](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IFeatureManager~InsertSheetMetalBaseFlange2.html) | D B D D D B I I I O B I D D D B B B B | IFeature; obsolete since CreateDefinition(swFmBaseFlange), still in the 2026 Help; 2010+ | medium |
| IFeatureManager | [CreateCustomBendAllowance](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IFeatureManager~CreateCustomBendAllowance.html) | — | ICustomBendAllowance; Type=2 (K-factor), KFactor | high |
| IModelDoc2 | [InsertSketchForEdgeFlange](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IModelDoc2~InsertSketchForEdgeFlange.html) | O D B | sketch feature; FlangeEdge, DAngle (rad), FlipDir | medium |
| ISketchManager | [SketchUseEdge3](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.ISketchManager~SketchUseEdge3.html) | B B | Boolean; 2016+ (the Help example uses the obsolete SketchUseEdge) | medium |
| ISketch | [GetSketchSegments](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.ISketch~GetSketchSegments.html) | — | array of ISketchSegment | high |
| ISketchLine | [GetStartPoint2](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.ISketchLine~GetStartPoint2.html) / GetEndPoint2 | — | ISketchPoint (X, Y in sketch metres) | high |
| IFeatureManager | [CreateDefinition](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IFeatureManager~CreateDefinition.html) | I | swFmEdgeFlange = 37 gives IEdgeFlangeFeatureData | medium |
| IEdgeFlangeFeatureData | [AddEdges](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IEdgeFlangeFeatureData~AddEdges.html) | O O | swEdgeFlangeError_e, 0 = no error; 2012 SP02+ | medium |
| IFeatureManager | [CreateFeature](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IFeatureManager~CreateFeature.html) | O | IFeature | medium |
| IFeatureManager | [InsertSheetMetalHem2](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IFeatureManager~InsertSheetMetalHem2.html) | I I B D D D D D O B I I B D D D | IFeature; 2011 SP03+, not obsolete | medium |
| IModelDoc2 | [InsertSheetMetalBreakCorner](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IModelDoc2~InsertSheetMetalBreakCorner.html) | I D | Sub; check newest feature is BreakCorner | medium |
| IModelDocExtension | [DeleteSelection2](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IModelDocExtension~DeleteSelection2.html) | I | Boolean; removes a hem folded the wrong way | high |
| IModelDoc2 | [EditUndo2](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IModelDoc2~EditUndo2.html) | I | Sub; undoes a base flange built on the wrong side | medium |
| IFeature | [GetDefinition](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IFeature~GetDefinition.html) | — | ISheetMetalFeatureData (Thickness, BendRadius, GetCustomBendAllowance) | high |
| IFeature | [IsSuppressed2](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IFeature~IsSuppressed2.html) | I O | array of Boolean; swThisConfiguration = 1 | high |
| IBody2 | [GetMassProperties](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IBody2~GetMassProperties.html) | D | array; index 3 = volume (m3) of a solid body | high |
| IBody2 | [GetExtremePoint](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IBody2~GetExtremePoint.html) | D D D R R R | Boolean; exact extreme point along a direction | high |

Enum values: swFeatureNameID_e swFmEdgeFlange = 37; swBendAllowanceTypes_e
K-factor = 2; swSheetMetalReliefTypes_e Rectangular 1, Obround 3;
swFlangePositionTypes_e material inside 1, outside 2; swFlangeDimTypes_e outer
virtual sharp 1, inner 2; swFlangeOffsetTypes_e blind 1; swHemTypes_e open 0,
closed 1; swHemPositionTypes_e inside 1; swBreakCornerTypes_e fillet 1;
swReliefTearTypes_e rip 1; swInConfigurationOpts_e this configuration 1.

How each recipe op maps:

* base_flange: the closed sketch is selected at mark 0 and passed to
  InsertSheetMetalBaseFlange2 with thickness, bend radius and a custom bend
  allowance (K-factor), relief Rectangular ratio 0.5. As the first feature it
  creates Sheet-Metal1, so these are the part's defaults (volunteer S01b
  feedback: thickness on the Sheet-Metal feature, Base-Flange1 has no
  override). The Help does not say which side ThickenDir thickens, so the
  builder measures it: if the plate lies on the wrong side of the sketch it
  undoes once (EditUndo2) and rebuilds with ThickenDir reversed
  (`baseflange-thicken-reverse`, logged on every revision). corner_relief and
  corner_gap have no Sheet-Metal setting in SolidWorks; this is logged.
* flange (one edge): the Help's IEdgeFlangeFeatureData example, step by step:
  InsertSketchForEdgeFlange, EditSketch, SketchUseEdge3 on the edge, three
  lines from the converted line's end points, close, CreateDefinition(37),
  AddEdges(edges, sketches), set BendAngle, OffsetType blind, OffsetDistance,
  OffsetDimType, PositionType, default bend allowance and radius, then
  CreateFeature. The profile's far side is offset along the perpendicular
  whose model direction (from the sketch's ModelToSketchTransform.ArrayData,
  not MathPoint) points the requested way. Defaults are SolidWorks': length to
  the outer virtual sharp, material inside (S02a's 15428.32 mm3 is exactly
  that). The "alternative" twins pick inner virtual sharp (S02d) and material
  outside (S02e) and log the choice. Part-width flanges (S02f/g) draw a
  four-sided profile on the edge between the computed end points instead of
  converting the whole edge (lower confidence). Reliefs: "round" is Obround,
  "straight" and "default" Rectangular; an explicit width or depth turns the
  ratio off and the other value is 0.5 x thickness, which is what the
  volunteers' 2023/2024 builds showed for S02h (depth 1.00, width 1.00); a
  shape with no width uses ratio 0.5.
* hem (single): InsertSheetMetalHem2, open when the gap is > 0, position
  inside, PCBA Nothing (parent bend allowance), default relief. The recipe's
  free-edge point (z 22) is above the SolidWorks flange top (20, outer virtual
  sharp), so the edge is taken at the measured flange top
  (`hem-edge-at-flange-top`, logged). The fold side is measured: a hem that
  went the wrong way is deleted (DeleteSelection2) and rebuilt with Reverse
  (`hem-reverse-retry`).
* corner_round: the corner thickness edges, then InsertSheetMetalBreakCorner
  fillet with the radius; the newest feature must be BreakCorner.
* flat_pattern saved folded: SolidWorks keeps a Flat-Pattern feature in every
  sheet-metal part, suppressed while folded; the builder requires it present
  and suppressed. Because Flat-Pattern stays last in the tree, every "newest
  feature" lookup (sketch, plane, axis, shell) now skips it.

Still not scripted, each with its reason in results.json: S03a-f and S05a
(several edges in one flange: the round/square/tear corner relief and its size
need the Corner Relief feature, ICornerReliefFeatureData, which is SolidWorks
2022+ and selects each corner by three faces); S02i (IEdgeFlangeFeatureData
has no bend-transition member); S04c-e (double, teardrop, rolled hems "with
values as they come": the PropertyManager defaults are not exposed, and
InsertSheetMetalHem2 needs explicit values).

### expect.json checks

The builder now fails any part recipe whose result differs from expect.json,
before it saves anything: volume (sum of IBody2.GetMassProperties index 3,
tolerance max(0.05 mm3, 1e-4 relative)), each non-null bbox bound
(IBody2.GetExtremePoint, 0.01 mm), size extents, and solidworks_sheet
thickness, bend radius and K-factor (Sheet-Metal feature data; the bend
allowance must be K-factor). The measured values are logged per recipe
(`step=expect check`). Values marked manual, hints, differs_from and flat stay
for a person.

### What a volunteer's run will confirm

The mock records dispatch shape only; nothing here has run on SolidWorks. The
next run shows whether: Select4 now succeeds by count with no MultiSelect2 in
the nine selection recipes; the variable fillet builds on the retry (or still
fails, then with both attempts logged); A01e passes; each sheet-metal call
returns a feature; the base flange lands on +Z first time (no
`baseflange-thicken-reverse`); the edge-flange profile is accepted and the
expect checks match (S02a 15428.32, S04a 16970.8, S07 and S13 volumes); and
whether the hem needed `hem-reverse-retry`. The expect checks also cover the
previously scripted P recipes for the first time, so a P recipe that used to
report ok with wrong geometry will now fail with the measured numbers.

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

## Round 5 (base flange, variable fillet, Corner Relief, chamfer reference face, equations), builder 2026.11.22.2

### What a volunteer's round-4 run showed (SolidWorks 2026, revision 34.4.0, builder 2026.11.22.1)

42 ok, 35 failed, 22 not scripted. The 35 failures were:

- **25 sheet-metal recipes**: every one stopped at the same line,
  `InsertSheetMetalBaseFlange2 returned no feature: Thickness(m)=0.002 ThickenDir=False Radius(m)=0.001 KFactor=0.44`,
  with the closed rectangle sketch selected (`Select2` on the sketch feature succeeded).
- **8 assemblies (A02 to A05)**: `AddMate5` succeeded but the builder treated its `Errors` value as a failure.
  `swAddMateError_NoError` is **1** (read from the swconst 25.5.0 and 32.1.0 interop assemblies), not 0. Fixed before this round
  (the mock's default is 1 and its table is the interop's); `test_solidworks_round5.MateSuccessTests` pins 1 as ok and 0 and 4 as
  failures that name the value.
- **2 variable fillets (P04d, P04e)**: both `FeatureFillet3` shapes returned nothing (`selected=1 mark0=0 mark1=1`; first call
  options=33 with Empty arrays; the doc-example retry, options 195 with 0 arrays, also failed).

### Method of this round, and what could not be checked

The SolidWorks API Help pages (help.solidworks.com) are rendered by script: a plain fetch returns only the site navigation, so
**no parameter table or example listing could be read while writing this round**. Every member name, signature and enum value
below was read from the interop assemblies (`SolidWorks.Interop.sldworks` and `swconst`, 25.5.0 = SolidWorks 2017 and 32.1.0 =
SolidWorks 2024, dumped with the reflection tool in the scratchpad). That fixes names, argument counts, types and enum values. It
does **not** fix what a value *means* when the Help does not say; those places are marked "unverified" and the next field run is
the test of them. Where this audit says "doc example shape" it is a reconstruction of the Help's "Create Sheet Metal Base
Flange" example from memory, low confidence.

### 1. Base flange

`IFeatureManager.InsertSheetMetalBaseFlange2` (19 arguments, 2010+, obsolete in favour of `CreateDefinition(swFmBaseFlange)`),
[Help](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IFeatureManager~InsertSheetMetalBaseFlange2.html).
Round 4 passed `(t, ThickenDir, r, 0.01, 0.01, False, 0, 0, 0, allowance, False, Rectangular, t/2, t/2, 0.5, True, True, True, True)`.
Suspects, from the interop's argument list and the semantics of a first feature:

| Argument | Round 4 | Round 5 first call | Why |
|---|---|---|---|
| ExtrudeDist2 | 0.01 | 0 | a closed profile has one direction; a second distance with `DirToUse` one direction is contradictory |
| DirToUse | 0 | 1 | `IBaseFlangeFeatureData.OffsetDirections` is a direction count (1 or 2); 0 is not a valid count. Unverified for the method |
| UseDefaultRelief | False | True | with False the relief arguments must all be valid; True takes the sheet-metal default and is what the example does |
| UseFeatScope / UseAutoSelect | True / True | False / False | the base flange is the first body; there is nothing to scope or auto-select, and the Help says that with UseAutoSelect False bodies are selected at mark 8 |
| EndCondition1/2 | 0 | 0 (`swEndCondBlind`) | unchanged; `swEndConditions_e` Blind = 0 |

The sketch is selected at mark 0 immediately before each attempt (selection cleared first) and the sketch has been closed by
the recipe's sketch step, as the Help's example does.

Fallback chain, each failure kept in the final error text:

1. corrected call above (`SelectionSummary` logged);
2. `baseflange-doc-example`: the example's shape: default bend allowance (`PCBA = Nothing`), `DirToUse = 0`, default relief,
   ratio 0.5, Merge True, FeatScope and AutoSelect False. Because no allowance object is passed, the K-factor is then set on
   the Sheet-Metal feature: `IFeature.GetDefinition` -> `ISheetMetalFeatureData` (`AccessSelections`, `BendAllowanceType =
   swBendAllowanceKFactor (2)`, `KFactor`, `ReleaseSelectionAccess`) -> `IFeature.ModifyDefinition(Data, TopDoc, Component)`
   (Boolean). A `ModifyDefinition` that returns False fails the recipe; it is not ignored (the expect.json check also reads the
   K-factor back);
3. `baseflange-featuredata`: `CreateDefinition(swFmBaseFlange = 34)` -> `IBaseFlangeFeatureData`:
   `Initialize(UseMaterialSheetMetalParameters False, OverrideDefaultBendAllowance True, CustomBendAllowance, OverrideDefaultBendRelief False,
   ReliefType Rectangular, UseReliefRatio True, ReliefRatio 0.5, ReliefWidth 0, ReliefDepth 0)`, then `Thickness`,
   `ReverseThickness`, `BendRadius`, `UseGaugeTable = False`, the profile selected, `CreateFeature`. Member names and the nine
   `Initialize` parameters are from the 32.1.0 interop. Confidence: names and types high, behaviour medium.

The existing wrong-side check (measured extremes, one `EditUndo2` and a rebuild with ThickenDir reversed) wraps all three. The
mock's `swEndConditions_e` validation of argument 9 (DirToUse) was removed: DirToUse is not an end condition.

Confidence that attempt 1 fixes the field failure: **medium-low**. The corrections are reasoned, not documented; attempts 2 and 3
exist because of that. What a volunteer confirms: which attempt returned the feature (the `mitigations` field of the row names it).

### 2. Variable fillet through feature data

`FeatureManager.CreateDefinition(swFmFillet = 1)` -> `ISimpleFilletFeatureData2` (interop members: `Initialize(FilletType)`,
`Edges`, `DefaultRadius`, `FilletItemsCount`, `GetFilletItemAtIndex(Index)`, `SetRadius(FilletItem, Radius)`); `Initialize(
swFeatureFilletType_VariableRadius = 1)`; the edge set through `Edges`; **one `SetRadius` per fillet item**. The interop does not
say what a fillet item is for a variable-radius fillet, so the code refuses to guess: it requires exactly two items, each of which
answers `GetPoint` (a vertex) and matches one end vertex of the edge, and assigns that end's radius; anything else fails with the
item count/type in the message. `IVariableFilletFeatureData` (the read-back interface of an existing feature) has `TransitionType`,
`ISimpleFilletFeatureData2` has no transition member, so a `straight` transition cannot be set on this route and fails with that
sentence (P04d/e use the default). Mitigation `fillet-variable-featuredata`; the error text of a recipe that still fails carries the
first call, the doc-example retry and this route. Confidence: names high, the item-to-vertex assumption low (guarded).

### 3. Tuesday's recipes (SolidWorks 2026)

**S03a-f, S05a: two edge flanges with a Corner Relief.** Gated on revision >= 30 (SolidWorks 2022): `ICornerReliefFeatureData` is
absent from the 25.5.0 interop and present in 32.1.0. Below 30 the row is `not_scripted` with "the Corner Relief feature
(ICornerReliefFeatureData) needs SolidWorks 2022 (revision 30) or newer; this is revision N", before any document is created
(Python `version_gate`, VBA `VersionGate`). Workflow:

1. one edge-flange feature on both edges: one `InsertSketchForEdgeFlange` profile per edge, `AddEdges(edges, sketches)` with two
   dispatch arrays, `GapDistance = corner_gap` (the multi-edge gap between adjacent flanges);
2. `CreateDefinition(swFmCornerRelief = 120)` -> `ICornerReliefFeatureData`: `Initialize(swCornerReliefBendType_TwoBend = 0)`,
   `CollectAllCorners(ReliefType, ByRef Corners)` returning `swCornerReliefError_e` (0 = none), each corner an `ISMCornerReliefData`,
   `CreateFeature`.

Relief type mapping, exact: round -> `swCornerCircularRelief` 0, square -> `swCornerSquareRelief` 1, tear -> `swCornerTearRelief` 3.
**Unverified:** the relief size. `ISMCornerReliefData` has `SlotLength`, `SlotWidth`, `RatioToThickness`, `CenterOnBendLines`,
`TangentToBend`, `AddFilletedCorners`, `CornerFilletDiameter`; none is documented as "diameter" or "side". The builder sets
`RatioToThickness = False` and `SlotLength = SlotWidth = corner_relief_size` for round and square, nothing for tear, reads each corner
back with `GetCornerAtIndex` and fails if the value did not stick, and writes an `option` line to the log saying so. Whether a
4 mm relief really comes out 4 mm is for a volunteer: compare S03a with S03d (size 5) in the flat pattern. S03f's `bend_relief round` goes
to the edge flange's `AutoReliefType` (Obround) as before. S05a also checks the folded flat pattern as before.

**P05e/f: chamfer by reference face.** `InsertFeatureChamfer(Options, swChamferAngleDistance, Width, Angle, 0, 0, 0, 0)` with the
Flip option bit (`swFeatureChamferFlipDirection` 1) as in round 2. The Help does not say which face `Width` lands on, so it is
**measured**: after the call the reference face's closest point to the old edge is `d1` away when the distance runs along it and
`d1*tan(angle)` away otherwise (the removed volume is the same either way, so the volume check cannot tell). The recipe's `flip=false`
wants the distance along `ref_face`, `flip=true` along the other face. A wrong orientation is deleted
(`Select2` + `DeleteSelection2(0)`) and rebuilt once with the Flip bit toggled (mitigation `chamfer-ref-face-flip-retry`); a
measurement matching neither fails. At 45 degrees the two are indistinguishable and the first result is kept.

**P12a/b: driving parameter expressions.** `IModelDoc2.GetEquationMgr` -> `IEquationMgr.Add2(Index, Equation, Solve)` (index of the
new equation, -1 on failure; `Index = GetCount()` appends). The parameter op adds a global variable `"plate_w" = 20.0mm`; the sketch's
`width_expression` and the extrude's `distance_expression` add `"D1@Sketch1" = "plate_w"` and `"D1@Boss-Extrude1" = "plate_w"/2`.
Dimension names come from `IDimension.FullName` (the extrude's depth through `IFeature.GetFirstDisplayDimension`), never from a
guessed string. After the rebuild every driven dimension's `SystemValue` must equal the expression's value computed by the
builder, else the recipe fails: P12a/b have equal values with or without the equation, so only this read-back proves the equation
drives. Other `*_expression` keys, unknown names, units other than mm and anything but `+ - * / ( )` stay NotScripted with the
reason.

### Signatures recorded in `builders/mock/solidworks_signatures.py`

`IFeature.ModifyDefinition` (OOO), `IFeature.GetFirstDisplayDimension`, `ISheetMetalFeatureData.AccessSelections` /
`ReleaseSelectionAccess` and `BendAllowanceType` / `KFactor`, `IBaseFlangeFeatureData.Initialize` (9) and four properties,
`ISimpleFilletFeatureData2` (`Initialize`, `GetFilletItemAtIndex`, `SetRadius`, `Edges`, `DefaultRadius`), `ICornerReliefFeatureData`
(`Initialize`, `CollectAllCorners`, `GetCornerAtIndex`), `ISMCornerReliefData` (`ReliefType`, `SlotLength`, `SlotWidth`,
`RatioToThickness`), `IEdgeFlangeFeatureData.GapDistance`, `IEquationMgr` (`Add2`, `GetCount`, `EvaluateAll`, indexed `Value` and
`Equation`), `IModelDoc2.GetEquationMgr`, `IDimension.FullName`. Each is from the interop dumps above; the Help page for each is the
2024 `.../sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.<Interface>~<Member>.html` page, not read this round.

### New mitigations

`baseflange-doc-example`, `baseflange-featuredata`, `fillet-variable-featuredata`, `chamfer-ref-face-flip-retry` (all logged on every
revision, with `primary-failed` and `fallback-ok` counts).

### What the next volunteer run will confirm

1. Which base-flange attempt succeeds (S01 to S13 rows, `mitigations`), or the full three-part error.
2. P04d/e: whether the feature-data route builds, or which of the item-count / not-a-vertex guards fired.
3. S03a-f and S05a: the multi-edge flange and Corner Relief build, and whether `CollectAllCorners` finds the corner; the relief size
   in the flat pattern (S03a vs S03d), the gap (S03a vs S03e).
4. P05e/f: whether `chamfer-ref-face-flip-retry` fired, and the orientation of the 2 mm leg.
5. P12a/b: `AddEquation` log entries and the `SystemValue` read-back.
6. A02 to A05: ok now that `swAddMateError_NoError = 1` is the success value.

## Round 6 (tangent mate, configurations, display states, drawing), builder 2026.11.22.3

Scope: A06a/b (tangent mate), A08a/b (configurations), A09a/b (display states) are scripted; D05a stays NotScripted with a
narrower reason. 94 of 99 SolidWorks designs are now scripted (88 before).

### Method, and what could not be checked

help.solidworks.com returned "Access Denied" to a plain fetch, so **no Help page was read this round**. Every member name,
signature and enum value below was read from the interop assemblies (SolidWorks.Interop.sldworks and swconst, 25.5.0 = SolidWorks 2017
and 32.1.0 = 2024, with the reflection dumper in the scratchpad); each member used here exists in both, so the 2018 floor holds.
Argument counts, types and enum values are therefore fixed. What a value *means* where the interop is silent is marked
"unverified": the next volunteer run is the test of those, and each such place fails loudly (it never records a pass it did not
measure).

### 1. Tangent mate (A06a, A06b)

Recipe: P16a (a pin, Ø5 x 20, axis Z) is inserted at the origin, P01a is grounded; the pin's cylindrical face (`contains
[2.5, 0, 10]`, normal +X) is made tangent to P01a's top face (z = 10, normal +Z), `solution` outside (a) or inside (b). Inventor's
`AddTangentConstraint(..., inside, offset)` means the cylinder lies on the side of the plane the face normal points to (outside) or
behind it (inside); that is what is built here.

- `IAssemblyDoc.AddMate5(MateTypeFromEnum, AlignFromEnum, Flip, Distance, DistanceAbsUpperLimit, DistanceAbsLowerLimit,
  GearRatioNumerator, GearRatioDenominator, Angle, AngleAbsUpperLimit, AngleAbsLowerLimit, ForPositioningOnly, LockRotation,
  WidthMateOption, ByRef ErrorStatus) -> IMate2` (already used by A02 to A05; 15 arguments). New values: `swMateTANGENT = 4`;
  `swMateAlignANTI_ALIGNED = 1` for outside, `swMateAlignALIGNED = 0` for inside; offset 0, ratio 1:1, angle 0, centred width.
  Success is `swAddMateError_NoError = 1`.
- **Which alignment is which side is unverified** (the interop has no text). The reasoning: anti-aligned puts the two face normals
  opposite, a cylinder resting on top of a plane has its surface normal pointing down at the contact. So the side is not trusted:
  `tangent_side` measures it after the mate and the builder retries once with the other alignment.
- Measured side: `IComponent2.GetBox(IncludeRefPlanes, IncludeSketches) -> double[6]` (xmin, ymin, zmin, xmax, ymax, zmax, metres).
  Unverified: that the box is in assembly coordinates and tight for a cylinder (the interop does not say). Outside means the box
  along the plane normal starts within 0.05 mm of the plane and rises; inside means it ends within 0.05 mm of the plane and falls.
  A loose box would make a correct mate fail, never pass a wrong one; the error prints both measurements in mm.
- Retry: `RecordMitigation tangent-other-alignment` (always, primary-failed), `IModelDoc2.EditUndo2(1)` (as the base-flange
  thickness retry does), a second selection and `AddMate5` with the other alignment, then the same measurement. Wrong both ways
  fails with both alignments' measurements in the error. `AddMate5` errors fail at once (they name the alignment, both components
  and the solution).
- Selecting the cylinder: `IFace2.Normal` is one vector and a cylinder has none, so the existing planar selector would not find
  it. A cylinder selector (`resolve(..., cylindrical=True)`, VBA `CylinderFace`) takes only faces whose
  `IFace2.GetSurface().IsCylinder()` is true and compares the radial direction at the point (from `ISurface.CylinderParams`: origin
  xyz, axis xyz, radius) with the recipe normal, ignoring the sense of the face (|dot| = 1). Only the tangent mate uses it; every
  other selector is unchanged. The `[2.5, 0, 10]` point is on P16's cylinder, whose radial direction there is +X.

### 2. Configurations (A08a, A08b)

Recipe: A01a plus a second configuration "second" in which P02a (the ring) is suppressed; (a) saved with the first configuration
active (the recipe's "master"; SolidWorks names it Default), (b) saved with "second" active.

- `IModelDoc2.ConfigurationManager` -> `IConfigurationManager.AddConfiguration(Name, Comment, AlternateName, Options,
  ParentConfigName, Description) -> IConfiguration` (Options `swConfigurationOptions2_e`: 0 here, no flags; the 2024-only
  `AddConfiguration2` is not used). A new configuration is activated by SolidWorks (not stated in the interop: unverified), so the
  builder reads `ActiveConfiguration.Name` and, if it is not the new one, calls `IModelDoc2.ShowConfiguration2(Name) -> Boolean`
  (mitigation `configuration-activate-after-add`).
- In the new configuration the ring is suppressed with `IComponent2.SetSuppression2(swComponentSuppressed = 0)` (the same call
  and success value, `swSuppressionChangeOk = 2`, as A01e). That it applies to the active configuration only is unverified.
- The requested configuration is made active with `ShowConfiguration2` and `ActiveConfiguration.Name` is checked.
- **Read-back from the saved file.** After both saves the assembly is closed, the saved `.sldasm` is reopened
  (`OpenDoc6(path, swDocASSEMBLY, swOpenDocOptions_Silent, ...)`) and checked: `GetConfigurationNames` is exactly {first, "second"};
  `ActiveConfiguration.Name` is the saved one; for each configuration (`ShowConfiguration2`) every component's
  `IComponent2.IsSuppressed()` is true exactly for the ring in "second" and false everywhere else. Components are found with
  `IAssemblyDoc.GetComponents(True)` keyed by `IComponent2.Name2` (suppressed components are assumed listed: unverified). A
  mismatch fails the recipe and removes its files. The reopened document is closed again; the original one is not closed twice.

### 3. Display states (A09a, A09b)

Recipe: A01a plus a display state "View1" in which the ring is hidden; (a) saved with Default active, (b) with View1 active.

- `IConfiguration.GetDisplayStates() -> string[]`, `IConfiguration.CreateDisplayState(Name) -> Boolean`,
  `IConfiguration.ApplyDisplayState(Name) -> Boolean` (the 2018 floor has all three), on `ConfigurationManager.ActiveConfiguration`.
  A new assembly is required to have exactly one display state (its name, `<Default>_Display State 1`, is read, not assumed);
  anything else fails naming the list. There is no member that returns the active display state, so the active one is read through
  component visibility.
- The ring is hidden with `IComponent2.Visible = swComponentHidden (0)` while View1 is applied (the same property A01d uses), then
  read back; if the put did not take, fallback `IComponent2.SetVisibility(0, swSpecifyDisplayState = 3, ["View1"])` (a Sub; the
  option's enum name `swDisplayStateOpts_e` and that it applies here is unverified, 3 means "specify" in both candidate enums) under
  mitigation `displaystate-setvisibility`. Still visible after both fails the recipe.
- The wanted state is applied again (Default for a), then the saved file is reopened and read back: both state names present;
  as opened, the ring's `Visible` is 1 in the saved state and 0 in View1 only; each state is applied and checked in turn.
  Unverified: that `Visible` reads the active display state's value and that display states are not linked to configurations (the
  default `LinkDisplayStatesToConfigurations` is not changed).

### 4. Drawing (D05a), still not scripted

Interop facts: `IDrawingDoc.CreateDrawViewFromModelView3(ModelName, ViewName, X, Y, Z) -> IView` and
`CreateUnfoldedViewAt3(X, Y, Z, NotAligned) -> IView` (projected view) exist in both assemblies; the L bracket (sketched on XZ,
extruded along Y) shows in the Top view; the DXF is `IModelDocExtension.SaveAs` with `swUserPreferenceIntegerValue_e.swDxfVersion`
(`swDxfFormat_e.swDxfFormat_R2018 = 8`). What is not implemented is the four linear dimensions: each needs a drawing-view edge or
vertex selected by its position on the sheet (the view-to-sheet transform of the model point, `IView` outline and scale) and then
`AddDimension2` and a read-back equal to 40, 30, 5 and 25; the 25 (hole centre from x = 0) is only visible in the view that looks
down the hole axis. Without them the drawing would not match the recipe, so D05a stays NotScripted (the reason says exactly this).
A drawing was not built partly: no `IDrawingDoc` call is emitted.

### Signatures recorded in `builders/mock/solidworks_signatures.py`

`IConfigurationManager.AddConfiguration` (SSSISS) and `.ActiveConfiguration`; `IConfiguration.GetDisplayStates`,
`.CreateDisplayState`, `.ApplyDisplayState`, `.Name`; `IModelDoc2.ShowConfiguration2` and `.ConfigurationManager`;
`IAssemblyDoc.GetComponents`; `IComponent2.GetBox` (BB), `.IsSuppressed`, `.SetVisibility` (IIO, a Sub), `.Name2`;
`IFace2.GetSurface`; `ISurface.IsCylinder`, `.CylinderParams`. Enums added to the mock: `swMateTANGENT`, `swDisplayStateOpts_e`,
`swConfigurationOptions2_e`.

### New mitigations

`tangent-other-alignment`, `configuration-activate-after-add`, `displaystate-setvisibility` (all logged on every revision, with
`primary-failed` and `fallback-ok` counts).

### What the next volunteer run will confirm

1. A06a/b: whether anti-aligned is outside (no `tangent-other-alignment` entry means yes), whether `GetBox` is assembly-space and
   tight (the log prints the measured extent), and whether the cylindrical selector found the pin face.
2. A08a/b: that `AddConfiguration` activates the new configuration, that `SetSuppression2` applies to it only, and the saved-file
   read-back line in `FixtureBuilder.log` (`saved file read back: configurations=...`).
3. A09a/b: that `Visible = 0` is stored per display state, and the read-back line (`display states=...`).
4. A recipe that fails here fails with the measured values in its error; nothing is recorded as built that was not measured.

## Round 7 (hems, bend transition, drawing), builder 2026.11.22.4

Scope: D05a (the drawing) is scripted, 95 of 99 SolidWorks designs now. S04c, S04d and S04e (double, teardrop and rolled hems)
and S02i (bend transition) stay NotScripted, each with the exact fact that stops it. Nothing was published on the strength of a
guess: every call below is a member that exists in the interop, and what a value means where the interop is silent is marked
"unverified" and fails loudly at run time.

### Method

help.solidworks.com is not readable from here, so no Help page was read. Every name, signature and enum value was read from the
interop assemblies (SolidWorks.Interop.sldworks and swconst 25.5.0 = SolidWorks 2017, and 32.1.0 = 2024) with the reflection dumper in
the scratchpad. Each member and value used exists in both, which is the 2018 floor. The one thing that exists only in 2024 in this area,
`swDxfFormat_R2018 = 8`, is not used: the DXF is written as `swDxfFormat_R2000 = 3`, which the recipe allows ("AutoCAD 2018 (or 2000)").
Round 6's audit said the DXF version would be R2018; that value is absent from the 2017 swconst, so it could not have worked at the floor.

### 1. Hems (S04c double, S04d teardrop, S04e rolled): not scripted

The plan was to build them with `IFeatureManager.CreateDefinition(swFmHem)`, which returns feature data pre-filled with SolidWorks' own
defaults, setting only the hem type, the edge and the side, and reading the left-alone defaults back for the hand check. It cannot be
done:

- `swFeatureNameID_e` has no hem member. In swconst 25.5.0 (2017) the values run 0 to 86 and end at `swFmCrossBreak = 86`; in 32.1.0 (2024)
  they run 0 to 127 and end at `swFmMateController = 127`. The sheet-metal members are `swFmSheetMetal = 30`, `swFmFlattenBends = 31`,
  `swFmProcessBends = 32`, `swFmOneBend = 33`, `swFmBaseFlange = 34`, `swFmSketchBend = 35`, `swFmSM3dBend = 36`, `swFmEdgeFlange = 37`,
  `swFmFlatPattern = 38`, `swFmBreakCorner = 70`, `swFmCornerTrim = 71`, `swFmCrossBreak = 86`, then (2024 only) `swFmSweptFlange = 117`,
  `swFmSMGusset = 118`, `swFmCornerRelief = 120`. None is a hem.
- `IHemFeatureData` exists in both assemblies (Type, Length, GapDistance, Angle, Radius, BendPosition, MiterGap, ReverseDirection,
  Edges, UseDefaultBendAllowance, GetCustomBendAllowance / SetCustomBendAllowance), but nothing creates one: it is what
  `IFeature.GetDefinition` returns for a hem that already exists.
- The creation calls are `IFeatureManager.InsertSheetMetalHem` (two overloads) and `InsertSheetMetalHem2`. All take explicit
  Type, Position, Reverse, DLength, DGap, DAngle, DRad and DMiterGap. The recipe's "its other values as they come" are exactly the
  values these need, and the interop has no member that returns the PropertyManager's. Passing numbers of our own choosing would
  build a hem that is not "as it comes", so it is not done.
- Round 26 re-check (hem lane, sw-hems): the route through `InsertSheetMetalHem2` with `swHemTypeTearDrop = 2` / `swHemTypeRolled = 3` was looked at again.
  The Help (2011, 2017, 2025 pages of InsertSheetMetalHem2, read through a search summary; the page itself would not load from here) lists
  DAngle (hem angle) and DRad (hem radius) as "valid only for tear-drop or rolled hems", so the call can make the type. Its examples
  (Insert Sheet Metal Hem Example, VBA / VB.NET / C#, 2011 to 2021) build only an open hem (Position Outside, angle 0, radius 0.005 m), and no
  page documents what angle or radius the PropertyManager proposes for a tear-drop or rolled hem. IHemFeatureData has no Initialize and no
  CreateDefinition id, so nothing returns those proposals. Confidence: high that the creation call accepts the types, medium that the
  Help has no default (a search summary, not the page), high that no member reads the PropertyManager defaults (the interop dump above).
  S04d and S04e stay NotScripted, with the reason text now saying exactly this; the by-hand guide stays.
- Retained: S04a and S04b (single hem, explicit gap and length) are unchanged and still use `InsertSheetMetalHem2` as before.
- A note on the spec, not changed here (it is not this builder's file): the capability note on S04c says SolidWorks has no Double hem type.
  `swHemTypes_e` has `swHemTypeDouble = 4` in both assemblies (Open 0, Closed 1, TearDrop 2, Rolled 3, Double 4); what is missing is a
  way to get the defaults, not the type.

### 2. S02i (flange bend transition): not scripted

`IEdgeFlangeFeatureData` has 26 members in 25.5.0 (Edge, UseDefaultBendRadius, BendRadius, BendAngle, OffsetType, OffsetReference,
ReverseOffset, OffsetDistance, OffsetDimType, PositionType, UsePositionTrimSideBends, UsePositionOffset, PositionOffsetType,
PositionOffsetReference, PositionOffsetDistance, ReversePositionOffset, AutoReliefType, UseReliefRatio, ReliefRatio, ReliefWidth,
ReliefDepth, ReliefTearType, UseDefaultBendAllowance, UseDefaultBendRelief, Edges, GapDistance) and 30 in 32.1.0. The four added in 2024
are AngleReference, LockAngle, PerpendicularToFace and NormalToFlangePlane. No member at either version is a bend transition, so it stays
NotScripted (the reason now says what was counted).

### 3. Drawing (D05a)

The recipe: a drawing of D04a on one sheet at 1:1 from the default drawing template, a base view that shows the L, two views projected
from it (one above or below, one beside), the four linear dimensions 40, 30, 5 and 25, saved beside D04a with the sheet exported as DXF.
Its expect is empty, so the builder's own read-back is the only check.

**Order.** D04a must have been built (its `.sldprt` is in the output folder, else NotScripted "the model D04a was not built successfully").
The model is opened (`OpenDoc6(path, swDocPART = 1, swOpenDocOptions_Silent = 1)`), so the new drawing is the active document. A new document
from the default drawing template (`resolve_template(..., 'drawing')`, the same discovery as parts and assemblies; the template's file name is
logged, because the recipe asks for the metric one and this builder takes the install's default) is created with `ISldWorks.NewDocument`.
Properties are blanked, the drawing is saved as `D05a.slddrw`, the sheet is exported as `D05a.dxf`, and the read-back below runs on the open
drawing. Any mismatch fails the recipe and removes both files. The rebuild is not called on a drawing (its result is not defined for one).

**Calls** (all members exist in 25.5.0 and 32.1.0; argument types are the interop's: D double, I integer, B boolean, S string, O object).

| Interface | Member | Ordered arguments | Returns / notes | Confidence |
|---|---|---|---|---|
| IDrawingDoc | GetCurrentSheet | - | ISheet | high |
| ISheet | SetScale | D D B B (Numerator, Denominator, ScaleAnnoPosition, ScaleAnnoTextHeight) | Boolean; called with 1, 1 before any view | high |
| IDrawingDoc | CreateDrawViewFromModelView3 | S S D D D (ModelName, ViewName, LocX, LocY, LocZ) | IView; the base view, ViewName `*Top`, ModelName the full path of D04a.sldprt | medium |
| IModelDocExtension | SelectByID2 | S S D D D B I O I | Boolean; selects the base view: Name = its `IView.GetName2()`, Type `DRAWINGVIEW` | medium |
| IDrawingDoc | CreateUnfoldedViewAt3 | D D D B (X, Y, Z, NotAligned) | IView; the projected view of the selected view, in the direction of the point given relative to it (below: vertical, right: beside) | medium |
| IView | ScaleDecimal / UseSheetScale (properties) | D / I | read after creation; a view that is not 1:1 gets `UseSheetScale = 0`, `ScaleDecimal = 1` | high |
| IView | ModelToViewTransform (property), IMathTransform.ArrayData | - | 16 doubles: rotation 0-8, translation 9-11, scale 12; the same layout and row-vector convention as every transform here; only the axis the view looks along is read from it | medium |
| IView | GetVisibleEntities2 | O I (Component2 = Nothing, swViewEntityType_e `swViewEntityType_Edge` = 1) | array of IEdge | medium |
| IEdge / IVertex / ICurve | GetCurve, GetStartVertex, GetEndVertex, GetPoint, IsLine, IsCircle, CircleParams (property: centre xyz, axis xyz, radius) | - | the geometry of each visible edge | high |
| IDrawingDoc | ActivateView | S | Boolean; the view the dimension goes into | medium |
| ISelectData | View (property) | O | the view an edge is selected in | medium |
| IEntity | Select4 | B O | the edge, with `data.View` set; the existing selection fallbacks apply on 2026 | medium |
| IView | SelectEntity | O B | Boolean; fallback when Select4 fails (mitigation below) | medium |
| IModelDoc2 | AddDimension2 | D D D | IDisplayDimension (already used for sketches); here the text position on the sheet | medium |
| IDisplayDimension | GetDimension2(0), IDimension.SystemValue | I; - | the value in metres | high |
| IDrawingDoc / IView / IDisplayDimension | GetFirstView, IView.GetFirstDisplayDimension5, IView.GetNextView, IDisplayDimension.GetNext3 | - | the read-back walk over every dimension in the drawing | high |
| IView | GetName2, GetOutline | -; - | the name; (xmin, ymin, xmax, ymax) on the sheet, metres | high; the order of GetOutline is unverified and only places the text |
| ISldWorks | GetUserPreferenceIntegerValue / SetUserPreferenceIntegerValue | I; I I | key `swDxfVersion = 0` set to `swDxfFormat_R2000 = 3`, read back, restored in a finally | high |
| IModelDocExtension | SaveAs | S I I O L L | `.slddrw`, then `.dxf` (extension picks the format; already used for STEP) | medium |

**Selecting the edge for each dimension (the projection).** No edge is picked by sheet position. The visible edges of each view are read
from the view, flattened along the axis the view looks along (read from the rotation in `ModelToViewTransform`: its z column, cross-checked
against the z row; the standard views are single-axis rotations, for which both readings give the same axis), and compared with the recipe's
model points flattened the same way, to 1e-6 m. For each dimension the views are tried in order (base, vertical, beside) and the first view
that can show it is used:

- the two points are the two ends of one line: that edge is selected alone, and SolidWorks dimensions its length (40, 30 and 5: the L's own
  edges in the Top view; the projection ignores which of the two depths the points lie on, so y = 0 edges match the visible y = 30 ones);
- otherwise each point needs a reference: a circle centred on it, else a line through it perpendicular to the direction between the points.
  The Top view cannot give the 25 (the hole is seen edge-on and the second point has no reference), the vertical projected view looks down
  the hole axis, so there the 25 is the wall line at x = 0 and the hole's circle. A view that cannot give a dimension is skipped; if none
  can, the recipe fails naming the dimension.

**Unverified, and how each fails.** (a) The coordinates `GetVisibleEntities2` edges report: taken as model coordinates; if any edge point lies
outside D04a's box (expect.json bbox) they are tried as view coordinates (the transform undone); if that does not fit either the recipe fails
and prints both and the transform. The log says which one held. (b) `*Top` as the view name; `DRAWINGVIEW` as the select type; that the
view projected below is the Front (third angle) or Back (first angle) view, either of which looks down the hole axis (a view that looks along
anything else fails); (c) that selecting a line and a circle edge and calling `AddDimension2` measures to the circle's centre; if it measures
to the tangent the value is 22 or 28 and the recipe fails with both numbers; (d) that `NewDocument` with a drawing template needs no paper size
(0, 0, 0 is passed; the template's sheet is used); (e) that the DXF export needs no prompt with `swSaveAsOptions_Silent`. The DXF scale and
text options (`swDxfOutputNoScale = 136`, `swDxfOutputFonts = 1`, both swUserPreferenceIntegerValue_e) are left at the user's settings: the
interop gives no meaning for their values, so they are not set; the 1:1 sheet and views make the scale moot, and the log says that text options
were not set.

**Read-back.** After the four dimensions are added (each checked against its own value, to 1e-6 mm, right after it is created) the drawing is
walked with `GetFirstView` / `GetNextView` and `GetFirstDisplayDimension5` / `GetNext3`, and the multiset of values read from the drawing
(`SystemValue`, metres, converted to mm, rounded to 4 decimals) must be exactly {40, 30, 5, 25}: a missing, wrong or extra dimension fails. Then
the DXF file must exist and not be empty. Not read back: the saved `.slddrw` is not reopened (A08 and A09 do that for their states).

### Signatures recorded in `builders/mock/solidworks_signatures.py`

`IDrawingDoc` (GetCurrentSheet, CreateDrawViewFromModelView3 SSDDD, CreateUnfoldedViewAt3 DDDB, ActivateView S, GetFirstView), `ISheet.SetScale`
(DDBB), `IView` (GetName2, GetVisibleEntities2 OI, GetOutline, SelectEntity OB, GetFirstDisplayDimension5, GetNextView; properties
ModelToViewTransform, ScaleDecimal, UseSheetScale), `IModelDocExtension.SelectByID2` (SSDDDBIOI), `IDisplayDimension.GetNext3`, `ICurve`
(IsLine, IsCircle; property CircleParams), `ISelectData.View`. Enums added to the mock: `swDxfFormat_e` (2017 values only, so R2018 is rejected),
`swViewEntityType_e`, `swDxfVersion = 0` in `swUserPreferenceIntegerValue_e`.

### New mitigations

`drawing-view-scale-explicit` (a view that is not 1:1 after `SetScale(1, 1)` is given the scale itself and re-read; fails if it will not take) and
`drawing-select-entity-via-view` (Select4 failed for a view edge: `IView.SelectEntity`; fails if that does too). Both log on every revision, with
`primary-failed` and `fallback-ok` counts.

### What the volunteer's run will confirm

1. D05a's rows in `FixtureBuilder.log` (step `option`): the template file name, which axis each view looks along, for each dimension which view
   it went into and whether the entity coordinates were model or view coordinates, the value measured, and the read-back list; the DXF size.
2. Whether the first view of a drawing is the sheet view with no dimensions (the read-back assumes it holds none).
3. That the 25 measures to the circle's centre. If it does not, D05a fails with "measured 22 mm (or 28), not 25 mm" and the log names the edges.
4. Whether the default template is metric (the file name tells), and that the DXF opens as R2000 with the L, the hole and the dimensions.
5. A failed D05a leaves no `.slddrw` or `.dxf` and says which check failed, with the numbers.
6. S04c, S04d, S04e and S02i report `not_scripted` with the reasons above; nothing about them is recorded as built.

### Field result of builder 2026.11.22.3 (SolidWorks 2026 rev 34.4.0) and the follow-up in .4

The first real run of builder .3 gave **55 ok / 39 failed / 5 not scripted**, with no regression against round 5 and 6. Newly ok: A02a-A05a,
A09a/b, P05e/f, P12a/b. Six items were fixed in .4 (the version string stays 2026.11.22.4; nothing else was bumped). Every API member named
below was read from the 25.5.0 (2017) and 32.1.0 (2024) interop dumps and exists in both; what a value means where the interop is silent is
unverified and fails with the numbers.

1. **Output folder (every builder).** The macro makes its own new folder, `FixtureBuilder-SolidWorks-<BUILDER_VERSION>`, under the parent
   (`OUTPUT_FOLDER`, else `Documents\FixtureBuilder`); when that name, or a zip with that name, exists it tries `-2`, `-3`, ... until a name
   is free. It never deletes or reuses a folder; the "Output folder already exists" error is gone. The zip is named after the folder, and the
   `setup` line of `FixtureBuilder.log` carries the full path ("SolidWorks revision ...; output folder ..."). The Python twin does the same
   (`new_output_folder`, `log_setup`; the zip is `folder.name + '.zip'`, because `with_suffix` would eat the version's last dot).
   `builders/docs/solidworks.md` no longer asks volunteers for a fresh empty folder.
2. **Base flange side (all 25 sheet-metal recipes).** On 34.4.0 `InsertSheetMetalBaseFlange2` returns nothing, and the feature-data route
   (`baseflange-featuredata`) builds the plate but at z -2..0 for both `ReverseThickness = False` and `True`. `IBaseFlangeFeatureData`
   has two reverse members, `ReverseThickness` and `ReverseDirection`, plus `AccessSelections` / `ReleaseSelectionAccess`; the data set
   after `Initialize` and `Thickness` already was in the right order, so the flag set before `CreateFeature` is simply not honoured. The
   order is now: (0) the recipe's side; (1) undo and rebuild with the reverse flag (`baseflange-thicken-reverse`, as before); (2) on the
   feature-data route only, undo and rebuild with `IBaseFlangeFeatureData.ReverseDirection = True` and `ReverseThickness = False` (`baseflange-reverse-direction`);
   (3) undo, rebuild as recipe says, then flip the built feature: `IFeature.GetDefinition`, `IBaseFlangeFeatureData.AccessSelections`,
   toggle `ReverseThickness` (and, if the plate is still wrong, put it back and toggle `ReverseDirection`), `IFeature.ModifyDefinition`,
   `ReleaseSelectionAccess`, measure again (`baseflange-modify-reverse`). The measured extent decides each step, never the flag; a plate on
   the wrong side after all of it fails with the extent and every toggle tried. The values read back from both members are logged.
   Confidence: medium; which step fixes it is exactly what the next run shows (the log has one mitigation line per step that fired).
3. **A06a/b tangent side.** The mate was right, the check too strict: `IComponent2.GetBox` is padded (about 0.44 mm), so alignment 1 gave
   -0.4401..5.4401 mm (centre +2.5 = the pin radius, outside) and alignment 0 gave -5.44..0.44 mm (centre -2.5, inside). The side is now
   judged by the box **centre** along the plane normal against the cylinder radius: outside needs |centre - radius| <= 0.05 mm, inside
   |centre + radius| <= 0.05 mm (`SIDE_TOL`). The radius is read from the face (`IFace2.GetSurface` -> `ISurface.CylinderParams`, element 6).
   Both alignments' box, centre and radius are in the log line "tangent mate side check" and in the failure text. A06b should now take
   alignment 0 first time. Confidence: high for the numbers above; the next run confirms the pin's exact radius reading.
4. **A08a/b suppression.** `SetSuppression2(0)` returned something other than 2 on the component object fetched before
   `AddConfiguration`/`ShowConfiguration2`. The component is fetched again in the now-active configuration (`IAssemblyDoc.GetComponentByName`
   by its `Name2`) before each `SetSuppression2`; every return value is kept; if it is still not `swSuppressionChangeOk`, `EditRebuild3`
   runs and the component is fetched and suppressed once more (`configuration-suppress-rebuild`). `active` still decides which configuration
   is active at save (`params.active`: master or the new name; the recipe's "model state" wording is a configuration in SolidWorks).
   Confidence: medium; the run shows the return value if it still fails.
5. **A05b `AddMate5 error 0`.** A05b differs from A05a only in `offset: 2`: A05a is concentric + coincident (kind 0), A05b is concentric +
   **distance** (swMateDISTANCE = 5, distance/upper/lower 0.002 m, flip False, align anti-aligned). No argument is evidently wrong, so no
   guess was made: the error now names all 14 `AddMate5` arguments, the mate type, whether it was the concentric pass, both selectors, and
   the selection counts (VBA: the selectors are in `callInputs`). Confidence: none that A05b passes; the next run names which mate failed and
   with what.
6. **P04d/e variable fillet.** `FilletItemsCount` was -1 right after `Edges`. `ISimpleFilletFeatureData2.AccessSelections` /
   `ReleaseSelectionAccess` exist; when the count is not 2 the data now calls `AccessSelections(doc, Nothing)`, sets `Edges` again, reads the count
   (`fillet-variable-access-selections`), and releases the access before `CreateFeature`. If the count is still wrong the message gives
   both counts and the `AccessSelections` result. Confidence: low-medium; the interop gives no other documented way to the vertex items.

Mock and signatures: `IAssemblyDoc.GetComponentByName` (S), `IBaseFlangeFeatureData.AccessSelections` / `ReleaseSelectionAccess` /
`ReverseDirection`, `ISimpleFilletFeatureData2.AccessSelections` / `ReleaseSelectionAccess` were added to
`builders/mock/solidworks_signatures.py`. The mock's `GetBox` is padded by 0.44 mm and has injectable `featuredata_side`,
`stale_components_after_add`, `suppress_needs_rebuild` and `fillet_items_need_access` defects. Tests: `builders/tests/test_solidworks_round7.py`
(`OutputFolderTests`, `BaseFlangeSideTests`, `TangentCentreTests`, `ConfigurationSuppressionTests`, `MateErrorTextTests`,
`VariableFilletItemsTests`, `AuditSectionTests`).

## Round 8 (the 20 failures of the 2026.11.22.5 field run), builder 2026.11.22.6

### Field result of 2026.11.22.5

A volunteer, SolidWorks 2026 (revision 34.4.0): 75 ok, 20 failed, 4 not scripted, no regressions against the run before it. The 4 not scripted
are S02i, S04c, S04d and S04e (unchanged, reasons in Round 7). The 20 failures and what this round does about each:

| Recipes | Field error | Cause found | Change |
|---|---|---|---|
| S03a-f, S05a | `CollectAllCorners returned swCornerReliefError_e 2` after `Initialize(TwoBend)` | 2 is `swCornerReliefError_InvalidBody` (swconst 25.5.0 and 32.1.0): the feature data has no body to search | `corner-relief-body-scope` |
| S04a, S04b, S04g | `Hem folded away from the requested side with both Reverse values` | `swHemPositionTypeInside` was passed as 1; it is **0** (1 is Outside) | enum value, plus the measured numbers in the message |
| S04f | volume 17470.80 vs 16970.80 (+500.00 mm3) | the same wrong Position (an outside hem carries other material) | same enum value; unverified until the next run |
| S07a-c | volumes 11991 / 11975 / 11964 vs 11996.14 / 11989.27 / 11984.55 | `swBreakCornerTypeFillet` was passed as 1; it is **0** (1 is Chamfer) | enum value |
| A08a | `CloseDoc: Cannot activate saved configuration Default` | `ShowConfiguration2` returns False for the configuration that is already active | `showconfiguration-already-active`, `showconfiguration-false-but-active` |
| A08b | `ShowConfiguration2: Cannot activate configuration second` | the same | the same |
| A05b | `AddMate5 error 0` | not found; 0 is `swAddMateError_ErrorUknown`; the limits are the one argument pair that is not plain | `distance-mate-no-limits` (one retry) |
| P04d, P04e | `AccessSelections: Automation error, object disconnected` | no route left | fails early with that reason |
| D05a | `The drawing view is not an axis-aligned view` | the old test required the z column and the z row to name the same axis | signed axis permutation accepted |

Method as in Round 7: every name, signature and value below was read from the interop assemblies (SolidWorks.Interop.sldworks and swconst
25.5.0 = SolidWorks 2017, 32.1.0 = 2024) with the reflection dumper; help.solidworks.com is not readable. Each member exists in both.

### How the two wrong values were found

Round 4 took `swHemPositionTypeInside = 1` and `swBreakCornerTypeFillet = 1` from the documentation pages. The interop says
`swHemPositionTypes_e`: Inside 0, Outside 1; `swBreakCornerTypes_e`: Fillet 0, Chamfer 1; and `swHemTypes_e`: Open 0, Closed 1, TearDrop 2,
Rolled 3, Double 4 (the mock's table had Inside/Outside as 1/2 and Fillet/Chamfer as 1/2, which is how the tests missed it). A sweep of every
other name in `SW_CONSTANTS` against the interop (swSheetMetalReliefTypes_e, swReliefTearTypes_e, swFlange*_e, swBendAllowanceTypes_e,
swFeatureFilletType_e, swCornerReliefBendType_e, swEndConditions_e, swChamferType_e, swAddMateError_e, swMateType_e, swMateAlign_e,
swComponentVisibilityState_e, swDisplayStateOpts_e, swDocumentTypes_e, swViewEntityType_e, swDxfFormat_e, swInConfigurationOpts_e,
swSuppressionError_e, swBodyType_e, swOpenDocOptions_e, swMateWidthOptions_e) found no other mismatch.

The S07 volumes prove the break-corner mix-up on their own: the base is 100 x 60 x 2 = 12000 mm3. A quarter-circle spandrel (fillet) removes
t r^2 (1 - pi/4) per corner: 3.86, 10.73 and 15.45 mm3, giving the expected 11996.14, 11989.27 and 11984.55. A triangle (chamfer) removes
t r^2 / 2: 9, 25 and 36 mm3, giving exactly the field's 11991, 11975 and 11964.

### 1. Corner Relief (S03a-f, S05a): `corner-relief-body-scope`

`ICornerReliefFeatureData` has `GetBodyScope()` -> Object and `SetBodyScope(SheetBody)` -> Int32 (swCornerReliefError_e). The first
`CollectAllCorners` is unchanged; when it returns `swCornerReliefError_InvalidBody` (2), the part's one solid body (`IPartDoc.GetBodies2(swSolidBody)`)
is passed to `SetBodyScope`, `CollectAllCorners` is called again, and if that returns 2 again `Initialize(TwoBend)` is called once more and
`CollectAllCorners` a third time. Anything else is a failure naming every step (bodies in the part, `GetBodyScope` before, the `SetBodyScope`
return). A part with more than one solid body fails: there is no one body to choose. Confidence: medium that the body scope is what error 2 asks
for (the name says so; the interop has no other member that takes a body). Not verified: that the corners collected afterwards are the two the
multi-edge flange made, and that a size set on them sticks; the existing read-back of SlotLength/SlotWidth still fails the recipe if it does not.
The next run shows `corner-relief-body-scope` with `fallback_ok` 1 per recipe, or the failure text.

### 2. Hem side and S04f volume: `swHemPositionTypeInside = 0`

The macro asked for an Outside hem and labelled it "Inside". With the value fixed, the side check is unchanged but its failure now carries the
numbers: the +axis extreme of the body before the hem and after each `Reverse` value, so a wrong measurement shows at once (the earlier A06
mistake was a padded box). S04f's +500.00 mm3 is exactly 100 mm x 2 mm x 2.5 mm; it is attributed to the Outside position because that is the one wrong
argument found in the call (an outside hem leaves the flange wall at full height and adds the bend beyond it). That is a hypothesis: if S04f still differs
after this round, the next candidates are `DGap` and `DLength` (what they measure from) and the log will have both volumes. Confidence: medium-high
for the side, medium for the volume.

### 3. Corner round (S07a-c): `swBreakCornerTypeFillet = 0`

No other change. `InsertSheetMetalBreakCorner(Type, Distance)` was always called with the right radius on the right edges; the type was Chamfer.
Confidence: high (the arithmetic above reproduces all three field volumes to 0.01 mm3).

### 4. Configurations (A08a/b): `showconfiguration-already-active`, `showconfiguration-false-but-active`

The field shows `IModelDoc2.ShowConfiguration2` returning False for exactly the configuration that was already active: the new one right after
`AddConfiguration` (A08b, wanted `second`) and the one a reopened file starts in (A08a read-back, `Default` first), while every switch to a
different configuration returned True (A08a's own switch back to Default passed). The macro now reads the active configuration first and does
not call `ShowConfiguration2` for it (`showconfiguration-already-active`, a count); otherwise it calls it, and a False counts only when the
active configuration is not the wanted one afterwards (then the failure names the return and the active name); a False with the right
configuration active is accepted and counted (`showconfiguration-false-but-active`, with `fallback_ok`). The read-back of the saved file still
checks which components are suppressed in each configuration. Confidence: high for the cause (it explains both failures and both successes);
the next run shows A08a count 1 and A08b count 2 for `showconfiguration-already-active`.

### 5. Distance mate (A05b): `distance-mate-no-limits`

`AddMate5` error 0 (`swAddMateError_ErrorUknown`) came with Type 5, Align 1, Distance = DistUpper = DistLower = 0.002 m. The two limit arguments
are for limit-distance mates; for a plain distance mate they are 0. When the call returns error 0 for `swMateDISTANCE`, it is repeated once with
the limits 0 and every other argument (selections, alignment, flip) unchanged; if the failed call left anything but 2 objects selected the
retry is not made and the failure says so. The alignment is not changed on purpose: a distance mate on the other side would build a wrong
assembly that nothing checks. If both fail, the error keeps all 14 arguments, both selectors, the selection counts and the retry. Confidence:
low that this is the cause; the next run shows it.

### 6. Variable fillet (P04d/e): fails early, with the reason

Both `FeatureFillet3` shapes returned no feature, and on the feature-data route `FilletItemsCount` is -1 after `Edges`, so the one member
that exposes the items, `AccessSelections`, is called: it raises "Automation error: the object invoked has disconnected from its clients".
No member of `ISimpleFilletFeatureData2` reaches the fillet items without it, so the recipe now fails at that point with the text "variable
fillet cannot be built on this SolidWorks revision: ISimpleFilletFeatureData2.AccessSelections failed with ...", the count it read, and that
both `FeatureFillet3` shapes returned no feature. The reason is kept for the rest of the run: the second variable fillet fails at once with
the same text ("not repeated") instead of running the three routes again. They stay failures, not NotScripted: this is not shown to be
impossible in the API, only not reachable by any call the interop documents on 34.4.0. Confidence: that the failure is clean, high; that no
route exists, not known.

### 7. Drawing (D05a): signed axis permutation

The failing view is the one projected beside the Top view. Its rotation rows are (0, 0, 1), (-1, 0, 0), (0, -1, 0) (to 1e-15): a signed
axis permutation, not a diagonal one, so its z column (1, 0, 0) names X and its z row (0, -1, 0) names Y, and the old "column and row agree"
test failed it. The convention itself is confirmed by the same data: the transform's origin (0.16, 0.15, 0) m, run through the rows as
row vectors, is the model box centre (20, 15, 15 mm) at the sheet position the view was placed at (0.16, 0.15). `drawing_axis` / `ViewDrop`
now require that every row and every column holds exactly one +-1 and two zeros (1e-9) and take the axis from the z column; a tilted or
oblique view still fails with that message. The recipe points need no mapping through the view: they are flattened along the viewing axis in
model coordinates, as the visible edges are, and the view-coordinate fallback uses the full inverse of the transform. Confidence: high for the
axis; the next run shows the dimensions chosen and the read-back.

### Mock, signatures, tests

`ICornerReliefFeatureData.GetBodyScope` / `SetBodyScope` were added to `builders/mock/solidworks_signatures.py`. The mock gained the
injectable field defects `corner_relief_needs_body_scope` (and `corner_relief_scope_ignored`), `hem_outside_defect`,
`distance_mate_limits_error` (True, or `'always'`), `show_configuration_false_when_active`, `fillet_access_selections_disconnects` and
`view_permuted_projection`, and a corner round now changes the mock volume by the difference between a fillet and the type asked for. Its
enum tables for hem position, break corner type and hem type were corrected. Tests: `builders/tests/test_solidworks_round8.py`; the VBA lint
(`test_solidworks_vba_lint.py`) now also fails any bare reference to a function that has required parameters.

### What the next field run confirms

S03a-f and S05a (corner relief with body scope), S04a/b/f/g (hem side and volume), S07a-c (volumes), A08a/b (configurations), D05a (drawing).
Unverified and likely to still fail: A05b (distance mate) and P04d/e (variable fillet).

## Round 9 (helix and spiral, W01a-h), builder 2026.11.22.7

W01 (a tube swept along a helix, a spiral, a tapered helix and a variable-pitch helix) is scripted. New operations: `app_specific` /
`helix_spiral`, `app_specific` / `plane_normal_to_curve`, and a sketch with `on_plane` and `pierce`; the sweep takes the helix as its path.
Every member and value below was read from the SolidWorks 2024 interop (SolidWorks.Interop.sldworks, swconst 32.1.0); the mock's enum table
carries the same values and is not their source.

### Calls and values

| Call | Signature | Use |
|---|---|---|
| `IModelDoc2.InsertHelix` | `(Reversed, Clockwised, Tapered, Outward As Boolean, Helixdef As Long, Height, Pitch, Revolution, TaperAngle, Startangle As Double)`, a Sub | W01a-g; metres and radians; the circle sketch is selected first |
| `IFeatureManager.InsertVariablePitchHelix` | `(Reversed, Clockwise As Boolean, Helixdef As Long, Startangle As Double) As Boolean` | W01h |
| `IFeatureManager.AddVariablePitchHelixFirstPitchAndDiameter` | `(FirstPitch, FirstDiameter As Double) As Boolean` | W01h region 1 |
| `IFeatureManager.AddVariablePitchHelixSegment` | `(Height, Diameter, Pitch As Double) As Boolean` | W01h region 2 |
| `IFeatureManager.EndVariablePitchHelix` | `() As Feature` | W01h |
| `IHelixFeatureData` (from `IFeature.GetDefinition`) | `DefinedBy, Height, Pitch, Revolution, StartingAngle, ReverseDirection, Clockwise, Taper, TaperAngle, TaperOutward, VariablePitch, PitchCount` | read-back, logged |
| `IFeatureManager.InsertRefPlane` | `(Perpendicular 2, 0, Coincident 4, 0, 0, 0)` | the plane normal to the helix at its start |
| `IModelDocExtension.SelectByID2` | type `VERTEX`, `POINT` or `EXTSKETCHPOINT` at the start point (mark 1); `REFERENCECURVES` by name | selections |
| `IModelDoc2.SketchAddConstraints` | `("sgATPIERCE")`, a Sub | Pierce relation of the circle centre to the helix |
| `ISketchArc.GetCenterPoint2` | `() As SketchPoint` | the point the Pierce relation is made from |

`swHelixDefinedBy_e`: PitchAndRevolution 0, HeightAndRevolution 1, HeightAndPitch 2, Spiral 3. `swRefPlaneReferenceConstraints_e`: Parallel 1,
Perpendicular 2, Coincident 4, Distance 8, Angle 16, Tangent 32. `InsertHelix` returns nothing, so the new feature is found as the newest
feature, must differ from the one before the call and its type name must contain "helix" or "spiral"; otherwise the recipe fails with
"InsertHelix created no helix feature (the newest feature is ...)".

### What each variant calls

a, b, c: `InsertHelix(Reversed, Clockwised, False, False, 0, 0.02, 0.005, 4, 0, 0)`, with Reversed for b and Clockwised False for c. d: Helixdef 1 (height 0.02,
revolutions 4). e: Helixdef 2 (height 0.02, pitch 0.005). f: Helixdef 3 (a spiral: pitch 0.005, revolutions 4, no height, no taper). g: Tapered True, Outward True,
TaperAngle 10 degrees in radians. h: `InsertVariablePitchHelix(False, True, 0, 0)`, `AddVariablePitchHelixFirstPitchAndDiameter(0.005, 0.02)`,
`AddVariablePitchHelixSegment(4, 0.02, 0.008)`, `EndVariablePitchHelix`.

After each helix the definition is read back and logged (log step `helix read-back`): DefinedBy, Height, Pitch, Revolution (and StartingAngle,
Clockwise, ReverseDirection, Taper, TaperAngle, TaperOutward, VariablePitch, PitchCount). **W01h's Height is in that line**, which is the number the fixtures
lead asked for. For a, b, c, d, e, f, g the Height, Pitch and Revolution that the recipe fixes must read back equal (1e-9 m, 1e-6 revolutions), else the
recipe fails with both values; the line is logged first. For h only `VariablePitch` False fails.

### The profile plane and the profile circle

The plane is made with the helix selected (mark 0, `Select2`, by name as `REFERENCECURVES` when that selects nothing) and its start point selected
(mark 1, `SelectByID2` at the recipe's start point), then `InsertRefPlane(2, 0, 4, 0, 0, 0)`. The circle's centre is not assumed to be at the sketch
origin or the plane exactly normal to Z: the recipe's model point is carried into the sketch by `ModelToSketchTransform` (with the existing
zero-point and matrix mitigations), its sketch z must be 0 within 1e-6 m (else the recipe fails: the plane does not contain the helix start), and the
centre is logged (step `profile circle`). A Pierce relation between the centre and the helix is added as well.

### Mitigations (all logged on every revision)

`feature-select2-false-but-selected` (Select2 returned False but the count grew), `feature-select-by-name` (Select2 selected nothing; SelectByID2 by
name), `start-point-select-type` (the first point type did not select), `variable-helix-call-returned-false` (a Boolean variable-pitch call returned
False; the feature and its read-back decide), `pierce-relation-skipped` (the Pierce relation failed; the centre is already at the helix start).

### Not verified against SolidWorks (what the first field run shows)

1. Which `SelectByID2` type selects a helix end point (the order tried is VERTEX, POINT, EXTSKETCHPOINT); the failure text names what each returned.
2. Whether `Select2(False, 0)` on the helix is what the plane's Perpendicular reference wants (fallback: by name as REFERENCECURVES).
3. A sweep whose path is a reference curve selected with `Select2(True, 4)`; the sweep call is the existing `InsertProtrusionSwept3`.
4. The variable-pitch sequence: the Helixdef (PitchAndRevolution is used) and whether the `Height` argument of `AddVariablePitchHelixSegment` takes
   the cumulative revolutions (used) or a height. The read-back's Height and Revolution show which.
5. Spiral direction (Outward is not passed for a spiral); a spiral that winds inward fails the size check, not a call.
6. That the type name of a helix feature contains "helix" (`swTnHelix`), else the first helix fails with the actual name.
7. The Pierce relation string `sgATPIERCE`.

Tests: `builders/tests/test_solidworks_round9.py`.

## Round 13 (W01 sweep along a helix, from the builder 2026.11.23.2 run on SolidWorks 2026)

Signatures read from the 32.1.0 interop dump (`ICurve`, `IFace2`, `ISweepFeatureData`, `IFeatureManager`).

| API | Signature | Used for |
|---|---|---|
| `ICurve.GetLength3` | `(StartParam, EndParam) As Double` | diagnostic: the helix edge length (mm in the probe note), never fatal |
| `IFace2.GetBox` | `() As Variant` (six doubles, m) | diagnostic: the centre of each planar face of the swept body (the two end caps) |
| `ISketchPoint.X / Y / Z` | `As Double` (sketch coordinates, m) | diagnostic: where the circle centre is after (or without) the Pierce relation |
| `IFeatureManager.CreateDefinition(swFmSweep = 17)`, `CreateFeature` | `(Type As Long) As Object`, `(Data) As IFeature` | candidate `featuredata`: the sweep made from `ISweepFeatureData` with the profile (mark 1) and path (mark 4) selected |
| `ISweepFeatureData.TwistControlType / Merge / FeatureScope / AutoSelect / MergeSmoothFaces` | `Short` / `Boolean` | the same values the legacy call passes (follow path 0, merge, feature scope, auto select, merge smooth faces) |
| `IFeatureManager.InsertProtrusionSwept4` | `InsertProtrusionSwept3`'s 17 arguments, then `CircularProfile As Boolean, CircularProfileDiameter As Double, Direction As Long` | candidate `circular-profile`: the tube on the path alone, no profile sketch or plane |

Why (field run r1232): the plane was right in every run, the sweep short. The numbers fit a circle at another crossing of the profile plane with
the helix (nine crossings for four turns; W01b is half a turn, W01c a 1.6 mm stub before the curve end, W01a/d/e/g end near y = 17.5), so the first
candidates leave the Pierce relation out. Unverified on hardware: that this is the cause; that `featuredata` and `circular-profile` build on 2026.

## Round 11 (W01 helix, from the builder .8 run on SolidWorks 2026)

Signatures read from the 32.1.0 interop dump (`IReferenceCurve`, `IHelixFeatureData`, `IEntity`) and swconst `swVariablePitchHelixRegionParameter_e`
(Revolution 0, Pitch 1, Height 2, Diameter 3), `swSetHelixRegionParameterStatus_e` (Succeeded, Failed, InvalidInput).

| API | Signature | Used for |
|---|---|---|
| `IReferenceCurve.GetSegmentCount / GetNextSegment` | `() As Long` / `() As Object` | the last edge of the helix (its end point), the path as every edge segment |
| `IEntity.Select4` on an `IVertex` / `IEdge` | `(Append As Boolean, Data As SelectData) As Boolean` | the curve's own start or end vertex (mark 1), the path edges (mark 4) |
| `IHelixFeatureData.VariablePitch` (set), `SetRegionParameterAtIndex` | `(Index, Parameter As Long, PitchValue As Double) As Long` | W01h: a constant helix edited into a variable-pitch helix |
| `IHelixFeatureData.InsertRecord / AddLastRecord / GetRegionParameterAtIndex` | `(Index) As Boolean` / `(HelixPointValue) As Boolean` / `(Index, RegionParameter) As Double` | W01h missing record, region read-back |
| `IFeature.ModifyDefinition` | `(Data, TopDoc, Component) As Boolean` | applies the edited helix definition |

Unverified on hardware: that the vertex taken from `IEdge.GetStartVertex` selects the true start; that the edge segments or the by-name path make the
sweep follow the whole helix; the layout of `HelixPointValue` (assumed revolution, pitch, height, diameter); that a variable-pitch helix can be made by
editing a constant helix through `IHelixFeatureData`. The read-back (PitchCount, VariablePitch) and the volume check decide.

## The drawings package (FixtureDrawings)

Signatures read from the `SolidWorks.Interop.sldworks` 25.5.0 (SolidWorks 2017) and 32.1.0 (2024) assemblies (member lists and return types by
metadata; every member below exists in both, with the same arguments and return type) and from swconst 32.1.0 for the enums. The package reuses D05a's
calls unchanged (`CreateDrawViewFromModelView3`, `CreateUnfoldedViewAt3`, `SelectByID2`, `ActivateView`, `GetVisibleEntities2`, `AddDimension2`,
`GetFirstDisplayDimension5`, `SaveAs`); these are the calls it adds.

| API | Signature | Used for |
|---|---|---|
| `IDrawingDoc.CreateSectionViewAt5` | `(X, Y, Z As Double, SectionLabel As String, Options As Long, ExcludedComponents As Object, SectionDepth As Double) As IView` | the section view from the line selected in the active view; Options 0, no excluded components, depth 0 |
| `ISketchManager.CreateLine` / `ISketchSegment.Select4` | `(X1, Y1, Z1, X2, Y2, Z2) As ISketchSegment` / `(Append, Data) As Boolean` | the section line in the activated base view (sheet metres); `Select4` only when the new line is not left selected (`drawing-section-line-reselect`) |
| `IModelDocExtension.DeleteSelection2` | `(DeleteOptions As Long) As Boolean`; `swDelete_Absorbed = 2` | deleting a projected view on the wrong axis before it is placed on the opposite side (`drawing-projection-opposite-side`) |
| `IView.GetSection` / `IDrSection.GetLabel` | `() As IDrSection` / `() As String` | the section view's label read back (the letter of `A-A`) |
| `ISheet.GetProperties2` | `() As Variant` (double array: PaperSz, Templ, Scale1, Scale2, FirstAngle, Width, Height, SameCustomPropAsSheetInDocProp) | the sheet's size, scale and projection read back; its width and height place the views |
| `ISheet.SetProperties2` | `(PaperSz, Templ As Long, Scale1, Scale2 As Double, FirstAngle As Boolean, Width, Height As Double, SameCustomPropAsSheetInDocProp As Boolean)`, **returns nothing (void)** | the sheet size when the template's differs (`drawing-sheet-size-set`); never checked for a result, read back instead |
| `IModelDocExtension.GetUserPreferenceInteger` / `SetUserPreferenceInteger` | `(UserPref, UserPrefOption As Long) As Long` / `(UserPref, UserPrefOption, Value As Long) As Boolean` | the drawing's standard (`swDetailingDimensionStandard` 13: ANSI 1, ISO 2, DIN 3, JIS 4, BS 5, GOST 6, GB 7) and linear units (`swUnitsLinear` 47: `swLengthUnit_e` mm 0, cm 1, m 2, inches 3), option `swDetailingNoOptionSpecified` 0 |
| `ICustomPropertyManager.Get5` | `(FieldName As String, UseCached As Boolean, ByRef ValOut As String, ByRef ResolvedValOut As String, ByRef WasResolved As Boolean) As Long`; `swCustomInfoGetResult_e` cached 0, not present 1, resolved 2 | the title block text read back from the drawing's custom properties (`Get6` is not in the 25.5.0 interop, so `Get5`, which both have) |
| `ISheet.TitleBlock` (property), `ITitleBlock.GetNotes`, `INote.GetText` | `As ITitleBlock`, `() As Variant` (INote array), `() As String` | whether the template's title block notes show the text (`title-block-property-only` when they do not, or when there is no title block) |
| `ISldWorks.OpenDoc6` option `swOpenDocOptions_ReadOnly` | `swOpenDocOptions_e`: Silent 1, ReadOnly 2 (added) | the part is opened read-only and never saved, so nothing is written to the builder's run folder |
| `ICurve.CircleParams` | `As Variant` (double array: centre X, Y, Z, axis X, Y, Z, radius) | the axis, to tell a circle edge seen face-on (the view looks along the axis) from one seen edge-on (it shows as a straight line) |
| `IDisplayDimension.GetType` | `() As Long` (`swDimensionType_e`) | logged for the edge-on circle pair, to show which dimension SolidWorks made; never a failure on its own (the member name is unverified: it is read inside a guard) |
| `IModelDoc2.AddDimension2` on one selected circle edge | `(X, Y, Z As Double) As IDisplayDimension` | a diameter dimension (the disc's 60 in D16a; `drawing-dimension-circle-diameter`); read back at 60, not 30 |
| `IModelDoc2.AddDimension2` on two selected circle edges | as above | the distance between their centres: two holes (D15a, D16a), the disc and a hole, or the disc's two rims seen edge-on (its thickness 5; `drawing-dimension-edge-on-circles`) |
| `IModelDocExtension.SaveAs` with a `.pdf` path | as for `.slddrw` and `.dxf` | the PDF; the file is checked to exist and to be non-empty |

Views: `CreateDrawViewFromModelView3` is also given `*Isometric` (its transform must not be a signed axis permutation), and the booklet's Front, Top, Right,
Back, Bottom and Left map to the SolidWorks views that look along the same model axis (`*Top`, `*Front`, `*Right`, `*Bottom`, `*Back`, `*Left`).

Unverified on hardware: that `ModelToViewTransform` maps model metres to sheet metres (translation = the view's place, scale in slot 12; the round 8
field note says the translation is the sheet position, and the package refuses to draw a section line when the model box does not land inside the view's
`GetOutline`); that `CreateLine` in an activated view takes sheet coordinates and leaves the line selected; that `CreateSectionViewAt5` takes the
letter alone (`A`, not `A-A`) and returns a view whose transform looks along the cut normal; the answer of `ISheet.TitleBlock` on a template without a
title block (the package treats an error or Nothing alike); what `INote.GetText` returns for a note that links a property (the link text, probably).

Companion recipes D10a to D18a (D19a, the parts list, is not in the SolidWorks spec; D10a and D12a are the plates of F04a and D06a): every dimension is made from the model edges a view lists
(`GetVisibleEntities2` gives edges, never a cylinder's silhouette), by the same plan as D05a's: a line whose ends are the two points, an edge to a hole's
centre, two circles centre to centre, two parallel edges (a wall's thickness), and the two forms above. Unverified on hardware: that a lone circle edge
selected in a view makes `AddDimension2` add a diameter dimension (not a radius) in every drawing template; that two circle edges seen edge-on make a linear
dimension between their centres; that `GetVisibleEntities2` lists a disc's outline circles when the view looks across their axis (and no seam edge on the
cylinder); that a shell's inner floor and corner edges are listed in the Top view (open side) and not in the side views; that `ICurve.CircleParams` axis is a
model-space axis in the view's own coordinates (the package undoes the rotation of the view's transform when the entity points are view coordinates).

Order of the plan: D05a's own plan (a line whose ends are the points, else two references: a circle centred on the point, or a line through it perpendicular to the
measuring direction) is always tried first, exactly as before; the diameter and edge-on forms run only when it finds nothing, and a circle whose axis is zero
or not a unit vector is neither. If SolidWorks reports a disc's rims as line edges, the ordinary plan makes both dimensions (the mock's `edge_on_rims_as_lines`).

## F04a and D06a (plates with a Hole Wizard hole), no new API

Nothing new is called. F04a is `F01a` (the 20 x 30 centred rectangle, extruded 10) plus a simple 5 mm through hole at the top-face centre; D06a is a
five-line profile on XY, extruded 10, plus a simple 10 mm through hole at (20, 20). Every operation is one the emitter already has and the field
has run: `CreateCornerRectangle` or `CreateLine` with `AddDimension2`, `FeatureExtrusion3`, then `SelectByRay` on the top face and `HoleWizard5` with
the arguments from `hole_arguments` (shared by the Python twin and the macro, so the two cannot differ). D04a already runs this path
(line sketch, extrude, simple through hole) in the field.

- **Base.** F04's base `F01a` is the same part as `P01a`. A SolidWorks spec resolves a base within itself, so it needs either an `F01` entry (the
  fusion one with app solidworks) or an F04 entry whose base reads `P01a`; without either, loading fails with `unknown design: F01a`. The builder
  does not special-case the id.
- **D06a's sloped line.** The sketch dimensions every line as it is created (as D04a does), so the sloped line gets an aligned dimension of
  28.284 mm that the booklet's "60, 20, 40, 40" does not list; it follows the other dimensions and is redundant. Unverified on hardware: whether
  SolidWorks makes that fifth dimension driven silently or stops it. If it stops it, D06a's row says `dimension creation failed` for the
  fourth line (the sloped one), and the sketch needs to skip the dimension of a line that is neither horizontal nor vertical.
- **Other F04 variants.** If the SolidWorks spec carries b, c and e (counterbore, blind, drill tip angle) they build by the same path; d (Extents
  To a face) is `not_scripted` with `hole: only blind and through-all end conditions are implemented`.
- **Checks.** Volume (relative 1e-4) and the six extreme points against expect.json: F04a 5803.65 and D06a 21214.6 mm3, boxes as in the answer key.
  `builders/tests/test_solidworks_f04_d06.py` runs both through the mock and the twin and compares the macro's feature calls with the twin's.

## F10a (a block and a pin made inside the assembly recipe) and D19a (its drawing with a parts list)

help.solidworks.com was not readable in this lane (the pages answer navigation only), and no interop dump was at hand. Everything below that is marked
"from memory" is the API as the author remembers it from the Help and the interop, and is **unverified on hardware and unchecked against the interop**;
the mock and the signature table (`builders/mock/solidworks_signatures.py`) hold exactly these names and argument counts, so a wrong one fails the
first real run at that call, with the call's inputs in the row.

**F10a** uses calls the builder already makes: `NewDocument` (part template), `CreateCornerRectangle` / `CreateCircleByRadius`, `FeatureExtrusion3`, `SaveAs`
for each component part, then `OpenDoc6`, `AddComponent5`, `FixComponent` and `AddMate5` (Coincident, planes and faces) as A11 and up. New: the order
(parts first, in a part document of their own, each saved as `<name>.sldprt` after the privacy blanking, then closed and the assembly activated again),
and the placement answer worked out from the recipe (expect.json has none for F10).

**D19a** (the drawings package):

| Interface | Member | Arguments | Returns | Source | Confidence |
|---|---|---|---|---|---|
| IView | InsertBomTable4 | UseAnchorPoint B, X D, Y D, AnchorType I (swBOMConfigurationAnchorType_e), BomType I (swBomType_e), Configuration S, TableTemplate S, Hidden B, IndentedNumberingType I (swNumberingType_e), DetailedCutList B | IBomTableAnnotation (Nothing on failure) | from memory of the API Help ("IView::InsertBomTable4"; InsertBomTable3 and 2 are its older forms) | medium |
| IView | GetVisibleComponents | none | array of IComponent2 | from memory (IView::GetVisibleComponents) | medium |
| IView | GetVisibleEntities2 | Component O (the component whose edges are wanted), swViewEntityType_e I | array of IEdge | as for D05a; the Help's remark that Nothing is for a part's view is from memory | medium |
| IView | GetVisibleEntities2 (silhouettes) | Component O, `swViewEntityType_SilhouetteEdge` I (4, swconst type library) | array of ISilhouetteEdge (GetCurve, GetStartPoint/GetEndPoint as IMathPoint ArrayData, no vertices); a straight one is a cylinder's side outline | asked only when no model edge gives a dimension (2026.12.01.1); the constant 4 is from the swconst type library | medium |
| IComponent2 | Transform2 / GetTotalTransform(True) | Boolean I (GetTotalTransform) | IMathTransform (ArrayData: rotation 0-8, translation 9-11 in meters, scale 12) | the frame of a drawing view component's edge points (2026.12.01.1); either read failing falls back to the plan's placement | medium |
| ITableAnnotation (queried from the IBomTableAnnotation answer) | RowCount, ColumnCount, Text(Row, Col) | | Long, Long, String | from memory (ITableAnnotation) | medium |
| WScript.Shell (Windows Script Host, not SolidWorks) | SpecialFolders("Desktop") | String | the Desktop folder's path, or "" when Windows names none | the hand-over of the zip (2026.12.02.1): the one place the Desktop comes from; never USERPROFILE plus "\Desktop" or a typed path | high (Windows Script Host documentation) |
| Shell.Application | Namespace(0).Self.Path | ssfDESKTOP = 0 | the Desktop folder's path | asked only when SpecialFolders answers "" (2026.12.02.1) | high |
| ISldWorks | NewPart | none | IModelDoc2 (Nothing or an error when it cannot) | a part without a template file; tried when no template exists (2026.12.02.1), checked with one test document that is closed | medium (API Help: ISldWorks::NewPart) |
| ISldWorks | NewAssembly | none | IModelDoc2 | the same for an assembly | medium |
| ISldWorks | NewDocument("", 0, 0, 0) / NewDocument("", 12, 0.2794, 0.4318) | empty template, paper size (swDwgPaperAsize...), width, height | IModelDoc2 | the second fallback for a part or assembly, and the one for a drawing (11 x 17 in sheet) | medium |
| ISldWorks | GetDocumentTemplate(mode, "", 0, 0, 0) | Options I (1 part, 2 assembly, 3 drawing), FileName S, DocumentType I, Width D, Height D | String (a template path or "") | asked after the default template and before the folder search (2026.12.02.1) | medium |
| IModelDocExtension | DeleteSelection2(3) | swDeleteSelectionOptions_e (Children + Absorbed) | Boolean | clears the features after the origin of a shipped part, to make a part template; IModelDoc2.EditDelete when it answers False | medium |
| WinHttp.WinHttpRequest.5.1 | Open, Send, Status, ResponseBody / ResponseText, Option(9) = 2048 (TLS 1.2), SetTimeouts | | | the launcher's download and upload (2026.12.02.1; no PowerShell) | high (Windows documentation) |
| System.Security.Cryptography.SHA256Managed (.NET through COM) | ComputeHash_2(byte array) | | byte array | the launcher's SHA-256 of FixtureBuilder.bas (no PowerShell) | high; unverified on hardware without .NET 3.5/4 |
| Scripting.FileSystemObject | CopyFile(source, destination, overwrite) | String, String, Boolean | none; raises on a Desktop that cannot be written | copies the one checked zip to the Desktop; the copy is read back (exists, same size) and a partial copy is deleted (2026.12.02.1) | high |

Enum values (from memory of swconst; the mock validates them): swBOMConfigurationAnchor_TopLeft 1, TopRight 2, BottomLeft 3, BottomRight 4;
swBomType_TopLevelOnly 2 (PartsOnly 1, Indented 3); swNumberingType_Detailed 1 (None 0, Flat 2).

What the package does: opens the assembly with `OpenDoc6` as an assembly (type 2), silent and read-only (1 + 2), like the parts; the drawing's base view is selected
(`SelectByID2`, DRAWINGVIEW) and `InsertBomTable4(False, X, Y, TopRight, TopLevelOnly, <the model's active configuration>, <template>, False, Detailed, False)`
makes the table at the sheet corner (UseAnchorPoint False, so X and Y are the corner). The template is the install's
`lang\<language>\bom-standard.sldbomtbt`, exactly: absent or in a personal folder fails the drawing ("no usable BOM template (bom-standard.sldbomtbt) outside
personal folders"); no other file and not the empty path (SolidWorks's own default) is used, and only the file name is logged. The answer is a
BomTableAnnotation; RowCount, ColumnCount and Text are ITableAnnotation's, so the answer is queried for it (VBA: `Set tableAnnotation = result` with the variable
typed `SldWorks.TableAnnotation`; twin: `api_interface(result, 'TableAnnotation')`; the mock answers the rows only to that query). Read back: the row holding a QTY. cell is the header; PART NUMBER and QTY.
columns; every other row is (part name without `<...>` and the extension, quantity: digits only, "1.5" fails) and the multiset must equal the assembly's components (block 1, pin 1).

Unverified, and how each fails: (a) the signature and enum values above: a wrong argument count or value is an error at `InsertBomTable4` naming the call's
inputs; (b) that the default template names its columns PART NUMBER and QTY. and has the header in the first row: the drawing fails with the header's text
(a template with other column names fails the read-back, it does not guess); (c) that the part number cell reads the file name (`block`, `pin`): a table that
shows something else fails the read-back showing what it reads; (d) the coordinates `GetVisibleEntities2(component, edge)` reports for an assembly view: taken as
assembly coordinates when they fit the component's box, else as the part's own moved to its place (mitigation `drawing-assembly-edges-part-space`), else the
recipe fails naming the component; (e) that `GetVisibleEntities2(Nothing, ...)` returns nothing for an assembly view: the package never relies on it (it asks per
component); (f) that the five dimensions can be made on an assembly view's component edges by the plan D05a uses (`AddDimension2` after selecting edges with
`Select4`): untested, a failure names the dimension and the view.

## Round 23 (SolidWorks 2021, revision 29.5.1: the base flange and its K-factor, S01a and S02a; builder 2026.11.25.1)

Field: every sheet-metal recipe failed at one point. `InsertSheetMetalBaseFlange2` returned no feature in both forms; `IBaseFlangeFeatureData.Initialize`,
`SetCustomBendAllowance` and `GetCustomBendAllowance` on the data raised Err 438; the base flange built without `Initialize` read back `Type=2 KFactor=0.5`
and no way of putting 0.44 on it took (the Sheet-Metal members, the allowance object, the base flange's own definition: `ModifyDefinition` True each time).

Method: the 2021 Help pages are script-rendered (a plain fetch returns only the navigation), so the facts below come from Markdown copies of the Help in
public repositories (`streetartist/solidworks-automation`, `docs/sldworksapi/`, which is the 2022-era Help), from search excerpts of the Help itself, and from
two public records of API runs. What was read and where is named per fact; nothing was run on SolidWorks.

### What the Help says

| Fact | Source | Confidence |
|---|---|---|
| `IBaseFlangeFeatureData.Initialize` is "Availability: SOLIDWORKS 2022 FCS, Revision Number 30". Revision 29 (SolidWorks 2021) has no such member, so Err 438 is the Help's answer and not a binding fault: `CreateDefinition(swFmBaseFlange)` does return the base flange data (its `Thickness`, `BendRadius`, `ReverseThickness`, `UseGaugeTable` set without error and `CreateFeature` built the flange). | [Initialize, 2025 Help](https://help.solidworks.com/2025/English/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IBaseFlangeFeatureData~Initialize.html) (availability line, from a search excerpt) | high |
| `IBaseFlangeFeatureData` has `GetCustomBendAllowance` (valid only when `UseDefaultBendAllowance` is False; the Help says to change the allowance through the parent Sheet-Metal feature) and has **no `SetCustomBendAllowance`** at all (that pair is on `ISheetMetalFeatureData`, `IEdgeFlangeFeatureData`, `IBendsFeatureData`). The Err 438 of `SetCustomBendAllowance` on the base flange data is therefore expected on every release. | [IBaseFlangeFeatureData members](https://help.solidworks.com/2022/English/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IBaseFlangeFeatureData_members.html), [GetCustomBendAllowance](https://help.solidworks.com/2022/English/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IBaseFlangeFeatureData~GetCustomBendAllowance.html) | high (member list read) |
| Before 2022 the base flange's K-factor is a member of the base flange data itself: `OverrideKFactor` ("override the K-factor value specified in the gauge table"), `KFactor`, `TableKFactor`, with `OverrideRadius`, `OverrideThickness`, `GaugeTablePath`, `UseGaugeTable`. The 2017 member list has `OverrideKFactor`, `KFactor`-family and `ReverseThickness`. | [2017 member list](https://help.solidworks.com/2017/English/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IBaseFlangeFeatureData_members.html) (search excerpt), [KFactor](https://help.solidworks.com/2022/English/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IBaseFlangeFeatureData~KFactor.html); the example named for them is [Create Base-Flange Feature Using Gauge Table](https://help.solidworks.com/2021/English/api/sldworksapi/Create_Base-Flange_Feature_Using_Gauge_Table_Example_VB.htm) (the 2021 page; its code could not be read) | medium: the member names are certain, that they take on 2021 is not |
| `ISheetMetalFeatureData.KFactor`, `BendAllowanceType`, `BendAllowance`, `BendTableFile` are **obsolete**, "superseded by `GetCustomBendAllowance` and `SetCustomBendAllowance`". The gauge table is a method pair, `GetUseGaugeTable(ByRef UseGaugeTable, ByRef GaugeTableFile) As swSheetMetalModifierError_e` and `SetUseGaugeTable(UseGaugeTable, GaugeTableFile)`, not a property. `UseMaterialSheetMetalParameters` is a property ("whether to use the properties of the material applied when creating this sheet metal feature"). | [ISheetMetalFeatureData members](https://help.solidworks.com/2022/English/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.ISheetMetalFeatureData_members.html), [GetUseGaugeTable](https://help.solidworks.com/2022/English/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.ISheetMetalFeatureData~GetUseGaugeTable.html) | high (member list read) |
| The Help example for `IBaseFlangeFeatureData` (2022) makes the data, reads `GetCustomBendAllowance` BEFORE `Initialize` and sets `Type`/`BendAllowance` on that object, calls `Initialize(..., cba, ...)`, `CreateFeature`, then changes the parent Sheet-Metal feature (`SHFeat.GetParents`, `GetDefinition`, `GetCustomBendAllowance`, `SetOverrideDefaultParameter2`, `ModifyDefinition(smFeatData, swModel, Nothing)`). | [IBaseFlangeFeatureData, 2022](https://help.solidworks.com/2022/English/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IBaseFlangeFeatureData.html) | high for 2022; none of it exists on 2021 |
| `InsertSheetMetalBaseFlange2`: 19 arguments (Thickness, ThickenDir, Radius, ExtrudeDist1, ExtrudeDist2, FlipExtruDir, EndCondition1, EndCondition2, DirToUse, PCBA, UseDefaultRelief, ReliefType, ReliefWidth, ReliefDepth, ReliefRatio, UseReliefRatio, Merge, UseFeatScope, UseAutoSelect); "when UseAutoSelect is false and bodies are selected ..., use selection mark 8 for the bodies". `InsertSheetMetalBaseFlange` (obsolete) is the same list without the last three (16). | [InsertSheetMetalBaseFlange2](https://help.solidworks.com/2024/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IFeatureManager~InsertSheetMetalBaseFlange2.html), [InsertSheetMetalBaseFlange](https://help.solidworks.com/2013/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IFeatureManager~InsertSheetMetalBaseFlange.html) | high |
| The Help's own example (VBA, 2016) calls it with `(0.002, False, 0.004, 0.02, 0.01, False, 0, 0, 1, customBendAllowanceData, False, 2, 0.0001, 0.0001, 0.5, True, False, True, True)`: a real `ICustomBendAllowance` as PCBA, DirToUse 1, UseDefaultRelief False with relief type Tear (2) and 0.0001 / 0.0001, Merge False, UseFeatScope True, UseAutoSelect True. The builder's corrected call and doc-example shape had the opposite flags (UseDefaultRelief True, Merge True, UseFeatScope False, UseAutoSelect False). | [Insert Sheet Metal Base Flange Example (VBA), 2016](https://help.solidworks.com/2016/english/api/sldworksapi/Insert_Sheet_Metal_Base_Flange_Example_VB.htm) (the call as quoted by a search excerpt; the page itself is script-rendered) | medium-high |

### What public records of API runs add

- `soheil-mp/solidworks-mcp`, `docs/solidworks-api-notes.md`, "Sheet metal, Base flange (VERIFIED, exact volume)": a closed, selected sketch and
  `InsertSheetMetalBaseFlange2(t, False, r, 0.02, 0.01, False, 0, 0, 1, null, False, 0, 0.0001, 0.0001, 0.5, True, False, True, True)` made `Base-Flange1`; for
  a closed profile `ThickenDir` changes nothing and `IBaseFlangeFeatureData.ReverseDirection` through `ModifyDefinition` moves the plate.
- `luigidoria/CADapter`, `solidworks/docs/SHEET_METAL.md`: "`InsertSheetMetalBaseFlange2` (19 args) is a silent no-op. The v1 (16 args) builds",
  and "`ModifyDefinition` returns True and changes nothing on `ISheetMetalFeatureData` ... The K-factor does not move globally in any of 8 combinations; it
  changes per flange."

### What the builder does about it (rungs, in order; revisions before 30 only where said)

1. corrected call (unchanged), then on revisions before 30: `baseflange-insert-verified-form` (the Help example's form, a K-factor allowance as PCBA),
   `baseflange-insert-verified-form-no-allowance` (PCBA Nothing, the K-factor set afterwards), `baseflange-insert-v1` (the older 16-argument method, same form).
   Each success reads the K-factor back and runs the K-factor rungs only when it is wrong.
2. the existing doc-example shape and the feature-data route (`Initialize` is tried and its 438 logged); without `Initialize`, `OverrideKFactor` and `KFactor`
   are set on the data before `CreateFeature` (inside `baseflange-kfactor-on-data`).
3. K-factor rungs after a base flange built without it: the Sheet-Metal members, the allowance object (`sheetmetal-kfactor-allowance-object`), the base flange's
   definition with an allowance (`baseflange-kfactor-modify`), then `sheetmetal-kfactor-gauge-off` (logs `GetUseGaugeTable`, `UseMaterialSheetMetalParameters`,
   `BendRadius`, `Thickness`; then `SetUseGaugeTable(False, "")`, `UseMaterialSheetMetalParameters = False` and the allowance object in ONE `ModifyDefinition`)
   and `baseflange-kfactor-members-modify` (`UseGaugeTable = False`, `OverrideKFactor = True`, `KFactor = k` on the built flange's definition).
4. `kfactor-continue-diagnostic`: when none takes, the recipe is carried on to its end so that one field run reports the next problem (edge flanges, hems), nothing
   is saved, and the row stays `failed` with the K-factor error first and the later outcome appended.
5. Wrong side: a flange built by the insert call that is on the wrong side goes to the `ModifyDefinition` toggle (`baseflange-modify-reverse`) instead of being
   refused (the verified call thickens toward -normal whatever `ThickenDir` is).

### Cause, and what stays unverified

Most likely cause (medium-high): the two insert forms were not the form the Help example and the working calls use (UseDefaultRelief, Merge, UseFeatScope,
UseAutoSelect inverted), and 2021 has no `Initialize`, so the only K-factor route left was the Sheet-Metal feature, where something in force kept 0.5. What
that something is (a gauge table, the material's sheet-metal parameters, or a base flange K-factor of its own) is not known; the log of the next run says
(`Sheet-Metal feature state: UseGaugeTable=... UseMaterialSheetMetalParameters=...`). Unverified on hardware: that either verified form builds on 2021 (the Help
example is from 2016, the verified record is not dated); that the older 16-argument method builds there; that `OverrideKFactor` and `KFactor` exist and take on 2021
(2017 member list, name only); that `GetUseGaugeTable` accepts late-bound typed ByRef variables; that `UseMaterialSheetMetalParameters` can be set on a base flange's
Sheet-Metal feature; that the 2021 Help (which could not be read) does not differ from the 2022 copies used here.

## Privacy: the output folder's path is stored inside the files (builder 2026.11.25.3)

A SolidWorks assembly (.sldasm) and drawing (.slddrw) keep the absolute path of every file they reference, in their compressed streams. Real
volunteer files held `C:\Users\<Windows user name>\Documents\FixtureBuilder\FixtureBuilder-SolidWorks-<version>\<part>.SLDPRT`; on one machine
the path went through a company OneDrive folder, so the employer's name was in the files too. No API call changes this: the path of a saved
referenced document is what the file stores, so the only control is where the builder saves.

| Behaviour | Where |
|---|---|
| Default output root `%PUBLIC%\Documents\FixtureBuilder` (`C:\Users\Public\Documents\FixtureBuilder`), `C:\FixtureBuilder` when `PUBLIC` is empty; made when missing | `DefaultOutputRoot`, `EnsureFolder`; twin `default_output_root` |
| An output folder is refused before a preference is touched or a folder made: inside `%USERPROFILE%`; a folder named `%USERNAME%` (whole name only); a folder whose name contains `OneDrive`; under `\Users\<name>` other than Public. All case-insensitive | `PersonalPathReason`; twin `personal_path_reason` |
| The launcher refuses a saved `OutputRoot` that fails the check, and `settings` refuses such an answer | `FixtureLauncher.bas` |
| The first log line says `personal-path check: passed`; a refused path is never written to the log or the zip, because nothing is built then | `AppendLog` setup line |

Unverified on hardware: the values of `Environ$("USERPROFILE")`, `Environ$("USERNAME")` and `Environ$("PUBLIC")` on a locked-down or
domain machine (a redirected profile, a missing `PUBLIC`); that `C:\Users\Public\Documents` is writable for every account; that SolidWorks
stores the path as it was when the file was saved (a file saved here and opened elsewhere keeps this path).

### Privacy addenda: the saving user, the template path, the sweep

**SolidWorks stamps the saving Windows user in each file, and the API gives no way to prevent it.** Volunteer files (SolidWorks 2021, 2023, 2026) held the Windows user name about six times outside any path, in a UTF-16 header field, although the builder set SummaryInfo Author, Comment and Saved By to "" before the save. What was looked for, and what was found (the SolidWorks Web Help pages are rendered by JavaScript and could not be read by a plain fetch, so the evidence below is the secondary material that quotes them; nothing was run on hardware):

| Idea | Evidence | Result |
|---|---|---|
| Write `IModelDoc2.SummaryInfo(swSumInfoSavedBy)` before the save | The CodeStack write sample sets only Author, Keywords, Comment, Title and Subject ([write summary information](https://jiaqiwang969.github.io/solidworks-GPT/docs/codestack/solidworks-api/data-storage/custom-properties/write-summary-information)); the read sample only reads Saved By ([read summary information](https://jiaqiwang969.github.io/solidworks-GPT/docs/codestack/solidworks-api/data-storage/custom-properties/read-summary-information)); a search of SolidWorks' own "Get and Set File Summary Information" example reports a comment marking Saved By read-only ([2020 help example](https://help.solidworks.com/2020/English/api/sldworksapi/get_and_set_file_summary_information_example_vb.htm), page body not readable here) | Not writable, or overwritten at save. The builder still tries, ignores a refusal, and reads the field back |
| Set Saved By after the save and save again | A second save stamps again; the first line above | No |
| A user name or author preference | An Eng-Tips thread reports the Windows account name of the active user is written, with no setting, and that changing the Windows display name did not change SolidWorks ([Last Saved By](https://www.eng-tips.com/threads/quot-last-saved-by-quot.165416)); a SolidWorks forum thread reports the property is overwritten on every save ([forum thread 161602](https://forum.solidworks.com/thread/161602)); the Document Manager's `ISwDMDocument.LastSavedBy` is read-only ([help](https://help.solidworks.com/2017/English/api/swdocmgrapi/SolidWorks.Interop.swdocumentmgr~SolidWorks.Interop.swdocumentmgr.ISwDMDocument~LastSavedBy.html)) | No such preference found |
| A SaveAs option that skips the summary | `IModelDocExtension.SaveAs` options are the `swSaveAsOptions_e` flags (silent, copy, save referenced, ...); none was found that skips the stamp | No |

So: only running SolidWorks under a neutral Windows account avoids it. The builder therefore (a) shows the notice `SolidWorks writes your Windows user name into each file it saves. These files stay private unless you choose CC0; to avoid this, run SolidWorks under a neutral Windows account.` once per run, OK/Cancel, in the launcher's first prompt (or the builder's own start when it is run by hand), (b) sets the settable summary fields to the neutral `Fixture Builder` (Author = 2, and Saved By = 5 inside a guard; Keywords = 3 and Comment = 4 blank), (c) reads all four back after every save and logs `author|keywords|comment|savedby` as `Fixture Builder`, `blank` or `set by SolidWorks (redacted)`, never a value, and (d) logs `SolidWorks stamps the saving user in each file: not removable by the API`. The `swSummInfoField_e` values used are Author 2, Keywords 3, Comment 4, Saved By 5 (the earlier mock table had Keywords 4 and Comment 5, which wrote the wrong fields).

Unverified on hardware: that the Saved By write is refused or ignored rather than kept; that the read-back sees the SolidWorks stamp after `SaveAs` (the mock models it); the header field outside the summary fields, which no API member reaches.

**Template paths.** A drawing stores the path of its sheet format and template. Before anything is built the part, assembly and drawing templates are resolved and a template under a personal path (same rules as the output folder) is refused with a message that does not repeat the path; the log says `template path: neutral`.

**Sweep.** Before the zip, every file in the output folder is visited (not only the files `results.json` lists). Text files are scrubbed (`%USERPROFILE%` in its plain, doubled-backslash and forward-slash forms, the folder after `\Users\` unless it is Public, the Windows user name inside a folder name when it has 3 or more characters and is not a common word, else only as a whole folder name) to `<user>`; a text file that cannot be read or written is retried, truncated to zero bytes, then deleted, and the run log records `privacy sweep: <file> truncated|removed (unreadable)`; lock files `~$*` and `.tmp`, `.temp`, `.partial` files are deleted. The SolidWorks binary files (`.sldprt`, `.sldasm`, `.slddrw`) cannot be inflated in VBA, so the sweep cannot clean them: that is prevented at the source (the output root and the templates).

**The machine name.** No SolidWorks API documentation found says that a part, assembly or drawing records the computer name (a search turned up only forum questions without a confirmed answer, such as the [workstation fingerprint thread](https://3dswym.3dexperience.3ds.com/question/solidworks-user-forum/solidworks-workstation-fingerprint-in-solidworks-files_7Sy-We-aSiGQ4GDPLNiFZA), and the [Customer Experience Improvement Program](https://www.solidworks.com/sw/support/customer-experience-improvement-program.htm) log that carries the computer name is a separate local file). Inflated streams of real SolidWorks 2021, 2023 and 2026 parts held no `USER=` or `MC=` key and no Parasolid text header (checked by the fixtures lead). So the notice names only the Windows user name; the machine name is not mentioned in the guide.

**Non-latin user names and the STEP header.** The user name and profile are read through `WScript.Shell.ExpandEnvironmentStrings` (UTF-16), not `Environ$`, which would turn a Cyrillic or CJK name into `?` before any rule saw it. VBA's `Print #` writes the log in the ANSI codepage, so every log line is scrubbed while it is still a UTF-16 string, before it is written. The sweep detects the encoding of each text file (UTF-16 LE/BE with a mark, UTF-8 with or without a mark, else ANSI through binary `Get`/`Put`, which convert with the system codepage) and writes it back in the same one. A user name of fewer than 3 characters (a two-character CJK name is common) is matched only as a whole folder name, as for Latin names. STEP files from SolidWorks 2021, 2023 and 2026 carry `FILE_NAME` as the bare file name with empty author and organisation (checked by the fixtures lead); the guard after each export (`StepHeaderGuard` / `step_header_guard`) keeps it so. Unverified on hardware: `ExpandEnvironmentStrings` on a non-latin profile, ADODB's `unicode`/`unicodeFFFE` charsets writing the byte-order mark as the twin does, the ANSI `Get`/`Put` round trip.

**Machine, share and tail needles.** `COMPUTERNAME`, `USERDOMAIN` and `LOGONSERVER` (leading backslashes stripped) are matched as whole folder names or tokens only, and only when they are guarded words (3 or more characters, not in admin/user/users/owner/public/default/test/cad/work/data/home); the profile folder's leaf name (`jsmith.ACME`) is a second user-name needle, replaced longest first; `OneDrive`, `OneDriveCommercial`, `OneDriveConsumer` and the redirected Documents folder (`WScript.Shell.SpecialFolders("MyDocuments")`; the twin reads it through `environment_value('MYDOCUMENTS')`, which asks `SHGetFolderPath` on Windows) are roots an output folder may not be under. A UNC share is refused and a `\\server\share` prefix scrubbed to `<share>`. Under `\Users\<x>` (not Public) and under the profile, OneDrive and Documents roots the whole path tail is replaced, not just the name. Unverified on hardware: the values of `COMPUTERNAME`, `USERDOMAIN`, `LOGONSERVER` and the OneDrive variables on a domain or Entra-joined machine; `SpecialFolders("MyDocuments")` on a redirected folder.

**Word boundaries, exempt folders, stray files.** Name and machine needles of 4 or more characters that are not common words match wherever the characters on both sides are not ASCII letters or digits, so they hit at the start of a file, alone on a line, after a tab, inside `["..."]` and after a binary length byte; shorter ones, and common words, only as a whole folder name (`\name\`). That makes a two- or three-character Cyrillic or CJK user name a whole-folder-name needle only. Under `Users` only `Public`, `Default`, `All Users` and `Shared` exactly are exempt. After a `\Users\<x>\` or `\\server\share` head everything to the end of the line, a quote or `<` `>` `|` is replaced, spaces and parentheses included. The sweep covers every file in the output folder: text-like files are scrubbed in their own encoding, `.tmp`, `.temp`, `.partial` and `~$` files deleted, and a file that is neither text nor named in `results.json` (a stray `.bin`, an unlisted `.sldprt`) is searched byte for byte (UTF-8, UTF-16-LE, ANSI) and deleted on a hit, a cap or an error. Unverified on hardware: `Chr`/`Asc` round trips of the ANSI form of a non-latin name under a non-1252 codepage; ADODB reading a 4 MB file as ISO-8859-1.

### 2026.11.30.1 assembly reference retry

IView.SetDisplayMode3(UseParent B, DisplayMode I, Facetted B, Edges B) -> B is used only after no ordinary assembly view supplies the requested references. DisplayMode 1 requests hidden lines visible. The view's per-component edges are then fetched again; all five dimension values still have to read back correctly. Signature and enum value are from prior API knowledge, unverified against installed interop in this lane. Live SolidWorks 2026 confirmation is required. The supplied excerpt proves component lookup succeeds and three dimensions measure correctly, but contains no pin edge/axis records that establish why the fourth reference is missing. The mock regression models an obscured seating rim and the existing nonidentity pin translation; it is evidence for the retry implementation, not proof of the field cause.

### P20: multi-body through-all cut

We create each block with FeatureExtrusion3 Merge false. FeatureCut4 uses
T1 = 1 (Through All), Dir true (toward −Z from the offset XY sketch).
For a, UseFeatScope false applies the cut to all bodies. For b, UseFeatScope
true and UseAutoSelect false use the solid selected at mark 8. We obtain it
from the named second boss through IFeature.GetFaces, then IFace2.GetBody,
and select it with IBody2.Select2(append, ISelectData). Both front ends use
these same arguments. The recording mock checks the body-selection mark;
the regression test checks both scope flags and the through-all end condition.

## W05 (Insert Part: a part whose first body is an inserted part), builder 2026.12.09.1

Why: a SolidWorks part whose base body is an inserted part stops in conversion because nothing before its first cut makes a body. The saved file
holds the inserted-part feature's own objects (the component feature, its reference planes and faces) instead of a sketch and an Extrude, so the
feature has to be decoded from controlled saves. W05a is the inserted block alone, W05b adds a 6 x 6 Through All cut on its top face, W05c is W05b
with the link to the source part broken.

Call: `IPartDoc.InsertPart3(FileName As String, Options As swInsertPartOptions_e, ConfigName As String) As IFeature` ("Inserts the specified
part in the specified configuration into this part"; Options is a bitmask, "Part insertion options"). Members used, by value:
swInsertPartImportSolids 0x1 (Transfer: Solid bodies) and swInsertPartBreakLink 0x200 (Break link to original part). The other 22 members of the
enum (surfaces 0x2, axes 0x4, planes 0x8, sketches 0x20/0x40, material, properties, ...) are never set, which is "bodies only: no planes, axes or
sketches transferred". Source of the values: the documented swInsertPartOptions_e list (24 members, listed in full in the mock's `ENUMS`), read
from a public text copy of the swconst help page (the member names and values agree with two public macros that pass 1 for ImportSolids);
help.solidworks.com itself did not answer a plain fetch and the swconst assembly was not at hand, so the values were not read from the interop.
A published derived-part macro (CodeStack) calls `InsertPart3(path, swInsertPartImportSolids, activeConfigName)`, which is the shape used here. That the member exists on a SolidWorks 2018 type library was not checked.

Choices:
- **FileName** is the run's own saved P01a.sldprt in the output folder (the same file the assembly recipes place), so W05 needs P01a built first;
  `design_dependencies` lists it, which makes a run in parts build P01a first and a missing P01a a `not_scripted` row that names it.
- **ConfigName** is the active configuration of the new part. It is made from the same template as P01a, so it names P01a's configuration too
  ("Default" in the English template); a localized template gives both the same localized name.
- **Location.** InsertPart3 has no location argument: the part lands on its own origin, which is the recipe's "at the origin, no move". An
  offset or rotation would need the Insert Part panel's Locate Part group and is refused in preflight (`insert_part: only the origin`).
- **Why break the link for c, not a second source part.** The break link is one more bit of the same Options value on the same source part, so
  W05b and W05c differ only by that bit: the saved geometry and the feature tree are the same and the only difference in the file is whether the
  inserted part keeps a reference to P01a.sldprt. A second source (P02a, a ring with a hole) would change the geometry and put the 6 x 6 cut
  where there is no material, so the pair would not isolate one thing. InsertPart3 supports the flag cleanly; no second call is needed.
- **The cut** is the ordinary route: a sketch on the top face of the inserted body (found by the geometric face selector like any face) and
  FeatureCut4 with end condition Through All, direction down (the cut direction rule of 2026.12.07.1).

Recording mock: `InsertPart3` checks that Solid bodies is on, that the file is a saved .sldprt that exists, that the configuration name is the
document's active one and that nothing was inserted before; `app.insert_part_rejects` makes it answer Nothing (the builder then fails the row with
"InsertPart3 returned no feature", the call inputs and the selection summary). Signature: `IPartDoc.InsertPart3` = `SIS`.

Not checked on a real SolidWorks: that InsertPart3 with the config name returns a feature on every release from 2018, that Break link leaves a
file without an external reference, and the face and volume counts of the answer key (6000 and 6 faces; 5640 and 10 faces: the block less a
6 x 6 x 10 pocket through it, which adds the four walls of the hole).

## W06: sketch visibility

Both routes select the named earlier sketch and call IModelDoc2.BlankSketch() with no arguments or return value, then clear selection. The recording mock requires one sketch and marks it hidden. We do not read visibility back through an unconfirmed API. Not yet checked on a real SolidWorks.


## P17a–P17f thread adapter prerequisites (2026-12-14)

We retain these recipes as unscripted until we can establish the SolidWorks
selection and standard-table contracts. The repository has no existing
`IThreadFeatureData` or `InsertCosmeticThread` adapter or signature record.
The other applications establish recipe intent, but their calls do not establish
SolidWorks signatures or selection marks.

| Recipe | Requested native feature | Standard and designation |
| --- | --- | --- |
| P17a | Cosmetic Thread | ANSI Unified Screw Threads, 1/4-20 UNC, 2A |
| P17b | Thread, modeled | ISO Metric profile, M6x1, 6g |
| P17c | Cosmetic Thread, internal | ISO Metric profile, M6x1, 6H |
| P17d | Thread, modeled | ANSI Unified Screw Threads, #10-32 UNF, 2A |
| P17e | Cosmetic Thread | ANSI Unified Screw Threads, #10-32 UNF, 2A |
| P17f | Cosmetic Thread, partial length | ANSI Unified Screw Threads, 1/4-20 UNC, 2A |

Before implementing these adapters we need the following public API contracts:

* For `IFeatureManager.CreateDefinition` / `CreateFeature`: the Thread feature
  identifier, `IThreadFeatureData` initialization and required properties,
  selection types and marks, end condition, handedness, and profile/size lookup.
* For `IFeatureManager.InsertCosmeticThread`: the exact signature, return type,
  selection types and marks, standard-table support, and full-length versus
  partial-length behavior. A designation in callout text alone does not
  establish that the requested standard-table entry was selected.
* For both routes: the installed SolidWorks table names corresponding to the
  recipe's ANSI and ISO profile names, including the numbered inch size. An
  unavailable entry must report the exact table and size attempted.
* For P17f: a standalone `thread_len` parameter that drives the native feature's
  length, including a read-back after changing 8 mm to 6 mm and restoring 8 mm.
  Passing the initial numeric length alone does not fulfill this recipe.

The implementation must gate these recipes at revision 30, guard every new
API call and property access, and record the confirmed signatures in the mock.
Mock acceptance cannot establish an otherwise unconfirmed vendor contract.
No thread API signature, enum value, selection mark, or table alias is asserted
by this audit entry.
