# SolidWorks assembly API routes for recipes A11+ (prep, no builder code changed)

Scope: the VBA macro (late binding) and the Python twin that `builders/gen/emit_solidworks.py` emits, SolidWorks
2018 floor, 2021 to 2026 targets (field build 34.4.0 = 2026). Companion to `builders/solidworks-api-audit.md`.

## 0. How this was checked, and what "verified" means here

* **Verified** = the member or enum value was read from the interop assemblies with
  `Dump.dll` (reflection dump) on both `SolidWorks.Interop.sldworks` / `swconst` **25.5.0 (SolidWorks 2017)** and
  **32.1.0 (2024)**. Names, parameter order, parameter types, return types and enum values below are verified unless
  marked otherwise. "2017+" means present in both interops (so the 2018 floor holds). "2024 only" means absent from
  the 2017 interop; the real first release is somewhere between 2018 and 2024 and cannot be pinned down without a
  2018 to 2023 interop (only these two are on disk).
* **Behaviour** (what a call does, which selection marks it wants, what a limit argument means) is NOT in the
  interop. Those statements come from the builder's own field runs (cited) or from the API Help as remembered, and
  carry a confidence word. Nothing was run against a real SolidWorks. Anything marked "probe" needs a field run.
* The interop has **no** `IFeatureManager.CreateMate`, `InsertMirrorComponents*`, `InsertLinearComponentPattern`,
  `ISliderMateFeatureData`, `ICylindricalMateFeatureData`, `IPlanarMateFeatureData`, `IBallMateFeatureData`,
  `IPathMateFeatureData` or `SetSolving`. The brief guessed some of these; the real routes are in sections 2 to 8.
  Mate-feature-data routes live on **`IAssemblyDoc.CreateMateData` / `CreateMate`**, flexible solving is the
  **`IComponent2.Solving` property**.
* Signature letters for `builders/mock/solidworks_signatures.py`: B bool, I long, D double, S string, O object,
  A double array, L ByRef long. Python-twin helpers already in the generator: `api_interface(doc, 'AssemblyDoc')`,
  `VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)` for ByRef long, `double_array`, `select(doc, entity, append, mark)`.

## 1. What the builder already does (reuse, do not reinvent)

| Need | Generator code | Notes learned in the field |
|---|---|---|
| Insert a part | `assembly()` (Python, ~line 3566) / `InsertComponent` (VBA, ~line 5486): `OpenDoc6(path, 1, 1, ...)` then `ActivateDoc3(assembly, False, swRebuildActiveDoc)` then `IAssemblyDoc.AddComponent5(path, 0, "", False, "", 0, 0, 0)` then `component.Transform2 = CreateTransform(placement)` | The part must be open silently first. Placement is set by a Transform2 put (16 doubles: 9 rotation, 3 translation in metres, scale, 3 pad), `placement()` ~line 1490. |
| Fix / float | `component_state` -> `Select4(False, None, False)` + `FixComponent` / `UnfixComponent` | `Ground` helper in VBA. |
| Mates | `add_mate` (~3496) / `CreateMate` (VBA ~5580) around `AddMate5`; `mate_arguments()` (~1499) | Success is `swAddMateError_NoError = 1`, not 0 (round 3: A02 to A05 "failed" on a successful call). Selections use mark 1 (`select(doc, entity, append, 1)`), entities are mapped with `IComponent2.GetCorrespondingEntity` from the component's own model (`component_entity`, `component_face`). Face points are in the component's frame. |
| Insert mate | `add_mate`, two passes: concentric (`swMateCONCENTRIC`) then coincident/distance | Distance part of A05b returned `swAddMateError_ErrorUknown` (0) with Distance = Upper = Lower = 0.002. Mitigation `distance-mate-no-limits` retries once with the two limits 0; probes `edge-distance-align1/2`, `face-distance-align1/2`, `face-distance-flip` (`MATE_CANDIDATES`, ~line 313) test edge vs face selections and Align 1 vs 2. The repo does not record which candidate won. Treat limit arguments on a distance mate as unproven. |
| Tangent | `add_tangent_mate` (~3348), `tangent_arguments`, `tangent_side` | Which of Aligned/Anti-aligned is "outside" is measured, not assumed (`GetBox` centre vs cylinder radius; retry with the other alignment after `EditUndo2(1)`). `IComponent2.GetBox` is **padded ~0.44 mm** per side in 34.4.0. |
| Pattern | `FeatureManager.FeatureLinearPattern3(n1, sp1, n2, sp2, False, False, '', '', False, False)` after `Select4(False, data(Mark=1))` on the seed component and `axis.Select2(True, 2)` (direction 1) / `4` (direction 2) on world axes | Only linear, only a single-part seed so far; the result is the pattern feature, instances are not enumerated. |
| Configuration + suppress | `configuration` (~3389), `suppress_in_active_configuration` (~3604): `ConfigurationManager.AddConfiguration(name, '', '', 0, '', '')`, `ShowConfiguration2` (guarded by `activate_configuration`), `GetComponentByName(Name2)` again after the switch, `SetSuppression2(0)` must return `swSuppressionChangeOk = 2`, `EditRebuild3` once if not | A component object fetched before the configuration switch is stale (round 7). `ShowConfiguration2` returns False when the configuration is already active (round 8). A save + `OpenDoc6` read-back (`check_saved_states`) uses `GetComponents(True)` keyed by `Name2` and `IsSuppressed()`. |
| Display state | `display_state`: `IConfiguration.CreateDisplayState` / `ApplyDisplayState`, `component.Visible = 0` then `SetVisibility(0, swSpecifyDisplayState=3, [name])` fallback | `swComponentVisible = 1`, `swComponentHidden = 0`. |
| Colour | `target.MaterialPropertyValues = double_array((r, g, b, .3, .8, .3, .3, 0, 0))` | Only red/green/blue. |

Cross-cutting pitfalls to carry into every new assembly op: (a) always `ClearSelection2(True)` before a selection
sequence; (b) read `Select4` result **and** the selection count (round 3: Select4 returns False but selects);
(c) re-fetch component objects after any configuration switch or rebuild; (d) never test the sign of an enum
return as boolean (`SetSuppression2` and `AddMate5` have non-zero success values); (e) `GetBox` is padded, never use it
for an exact expected bounding box (section 11).

## 2. Mates: the two routes

### 2.1 `IAssemblyDoc.AddMate5` (2017+, the route in use)

```
Function AddMate5(MateTypeFromEnum As Long, AlignFromEnum As Long, Flip As Boolean,
                  Distance As Double, DistanceAbsUpperLimit As Double, DistanceAbsLowerLimit As Double,
                  GearRatioNumerator As Double, GearRatioDenominator As Double,
                  Angle As Double, AngleAbsUpperLimit As Double, AngleAbsLowerLimit As Double,
                  ForPositioningOnly As Boolean, LockRotation As Boolean, WidthMateOption As Long,
                  ByRef ErrorStatus As Long) As Mate2
```

Verified in both interops (older siblings `AddMate`, `AddMate2`, `AddMate3`, `AddMate4` also exist; do not use them).
Lengths in metres, angles in radians. Selections come from the current selection set (two entities, mark 1 in the
builder's calls; field-proven for coincident, distance on faces, angle, concentric, tangent).

`swMateType_e` (identical 2017 and 2024): COINCIDENT 0, CONCENTRIC 1, PERPENDICULAR 2, PARALLEL 3, TANGENT 4,
DISTANCE 5, ANGLE 6, UNKNOWN 7, SYMMETRIC 8, CAMFOLLOWER 9, GEAR 10, WIDTH 11, LOCKTOSKETCH 12, RACKPINION 13,
MAXMATES 14, PATH 15, LOCK 16, SCREW 17, LINEARCOUPLER 18, UNIVERSALJOINT 19, COORDINATE 20, SLOT 21, HINGE 22,
SLIDER 23, PROFILECENTER 24, MAGNETIC 25.

`swMateAlign_e`: ALIGNED 0, ANTI_ALIGNED 1, CLOSEST 2 (`swAlignNONE 0`, `swAlignSAME 1`, `swAlignAGAINST 2` are
aliases for other APIs; do not use them here). `swMateWidthOptions_e` (the last argument before ErrorStatus):
Centered 0, Free 1, Dimension 2, Percent 3. `swAddMateError_e`: ErrorUknown 0 (sic), NoError 1, IncorrectMateType 2,
IncorrectAlignment 3, IncorrectSelections 4, OverDefinedAssembly 5, IncorrectGearRatios 6.

Confidence: high that the call works for types 0 to 6 on faces/edges/planes (field). **Low** that `AddMate5` accepts the
advanced types 19, 21, 22, 23 (the interop gives no behaviour text; I recall the Help steering advanced mates to
`CreateMate`). Probe before relying on it; use 2.2 when present.

### 2.2 `IAssemblyDoc.CreateMateData` / `CreateMate` (2024 only in the interops on disk; absent in 2017)

```
Function CreateMateData(Type As Long) As Object      ' Type = swMateType_e; returns the matching IxxxMateFeatureData
Function CreateMate(MateData As Object) As Object    ' returns the new mate (a feature; read the IMate2 with GetSpecificFeature2)
```

Both are on **IAssemblyDoc**, not on IFeatureManager. The interop has no `IFeatureManager.CreateMate`. Version:
absent in 2017; the API Help (as the brief says) puts them at 2019. Treat as "2019+, unverified for 2018": the
generator must feature-detect (call inside `On Error Resume Next`, test `IsObject`) and fall back to `AddMate5`.

Feature-data interfaces (all 2024 only, all verified; every one has `EntitiesToMate As Object` (array of
entities mapped as for AddMate5), `MateAlignment As Long` where listed, `ErrorStatus`/`TypeName` from `IMateFeatureData`,
and `AccessSelections` / `ReleaseSelectionAccess`):

| swMateType_e (value) | Interface | Settable members |
|---|---|---|
| COINCIDENT 0 | ICoincidentMateFeatureData | EntitiesToMate, MateAlignment, PickPoints |
| CONCENTRIC 1 | IConcentricMateFeatureData | EntitiesToMate, MateAlignment, LockRotation, PickPoints |
| PERPENDICULAR 2 | IPerpendicularMateFeatureData | EntitiesToMate, PickPoints (no alignment) |
| PARALLEL 3 | IParallelMateFeatureData | EntitiesToMate, MateAlignment, PickPoints |
| TANGENT 4 | ITangentMateFeatureData | EntitiesToMate, MateAlignment, PickPoints |
| DISTANCE 5 | IDistanceMateFeatureData | EntitiesToMate, Distance, MaximumDistance, MinimumDistance, FlipDimension, MateAlignment, IsAdvancedMate |
| ANGLE 6 | IAngleMateFeatureData | EntitiesToMate, Angle, MaximumAngle, MinimumAngle, FlipDimension, MateAlignment, ReferenceEntity, IsAdvancedMate |
| LOCK 16 | ILockMateFeatureData | EntitiesToMate |
| SLOT 21 | ISlotMateFeatureData | EntitiesToMate, MateAlignment, Constraint, Distance, Percent, FlipDirection |
| HINGE 22 | IHingeMateFeatureData | EntitiesToMate, MateAlignment, Angle, AngleSelection, MinVal, MaxVal |
| UNIVERSALJOINT 19 | IUniversalJointMateFeatureData | EntitiesToMate, DefineJointPoint, JointPoint |
| WIDTH 11 | IWidthMateFeatureData | (EntitiesToMate and width members, not needed here) |
| SYMMETRIC 8 | ISymmetricMateFeatureData | |
| GEAR 10 / RACKPINION 13 / SCREW 17 / LINEARCOUPLER 18 / PROFILECENTER 24 / CAMFOLLOWER 9 | IGearMateFeatureData, IRackPinionMateFeatureData, IScrewMateFeatureData, ILinearCouplerMateFeatureData, IProfileCenterMateFeatureData, ICamFollowerMateFeatureData | mechanical mates, out of scope |
| (none) SLIDER 23, PATH 15, MAGNETIC 25, COORDINATE 20 | no feature-data interface in either interop | cannot be made through CreateMate by this interop; see 3.4 |

`IMateControllerFeatureData` (swFmMateController 127) exists in 2024 only: mate controller, out of scope.
New feature names in `swFeatureNameID_e` (2024 only): swFmMatePerpendicular 89, MateLock 90, MateSlot 92,
MatePlanarAngleDim 93, MateHinge 94, MateGearDim 96, MateScrew 97, MateUniversalJoint 98, MateSymmetric 99,
MateWidth 100, MateProfileCenter 101, MateLinearCoupler 102. Older: MateCoincident 53, Concentric 54,
DistanceDim 55, Parallel 56, Tangent 57 (2017+).

Recipe for a CreateMate call (VBA):

```
Set md = AssemblyDocument(doc).CreateMateData(22)          ' swMateHINGE
md.EntitiesToMate = Array(cylFaceA, cylFaceB, planeA, planeB)   ' order and count per mate: probe
md.MateAlignment = 0
md.AngleSelection = True: md.MinVal = -0.5236: md.MaxVal = 0.5236   ' radians
Set mate = AssemblyDocument(doc).CreateMate(md)
If md.ErrorStatus <> 1 Then Err.Raise ...   ' IMateFeatureData.ErrorStatus is a swAddMateError_e (expected; probe)
```

Confidence: medium for the type-to-interface mapping (verified), **low** for which entities go in `EntitiesToMate`
in which order for hinge/slot/universal (not in the interop). In Python late binding the `EntitiesToMate` array of COM
objects needs `VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_DISPATCH, (a, b, ...))`; there is no existing helper for an
object array (only `double_array`). Add one.

Mate-data pitfalls to expect (from the AddMate5 history): ErrorStatus values, selections with the wrong mark, a mate
solved against stale component objects. Keep the same retry/diagnostic style (`record_mitigation`).

## 3. Per joint type

For each: route (primary, fallback), values, read-back, expected DOF contribution, mock growth. `Pl` = planar face
or reference plane, `Cyl` = cylindrical face or circular edge. Entities always come from
`component_entity` (GetCorrespondingEntity).

### 3.1 Coincident / mate, flush, parallel, perpendicular
* AddMate5: coincident `(0, align, False, 0,0,0, 1,1, 0,0,0, False, False, 0)`; "mate" = ANTI_ALIGNED (face normals oppose), "flush" = ALIGNED (builder A02/A03: `align = 0 if flush else 1`). Parallel 3 and perpendicular 2 with the same shape. CreateMate: ICoincident/IParallel/IPerpendicularMateFeatureData. 2017+ (AddMate5), CreateMate 2024 only. Confidence: high (A02, A03 field-proven; parallel/perpendicular untested).
* Read-back: `IMate2.Type` and `IMate2.Alignment` (2017+), via `IFeature.GetSpecificFeature2`.
* Mock: nothing new for a call-recording mock; to assert placements the mock needs a tiny solver (see section 12).

### 3.2 Distance and angle, with limits (min/max)
* AddMate5 distance: `(5, align, flip, d, upper, lower, 1,1, 0,0,0, False, False, 0)`; limit mate = `upper > lower` around `d`
  (`lower <= d <= upper`; metres). Angle: `(6, align, flip, 0,0,0, 1,1, a, aUpper, aLower, False, False, 0)` radians.
  Align CLOSEST (2) for angle, as A04. Same arguments exist on `EditMate3` / `EditMate4` (2017+) to change a mate later.
* CreateMate: `IDistanceMateFeatureData.Distance / MaximumDistance / MinimumDistance / FlipDimension / IsAdvancedMate`,
  `IAngleMateFeatureData.Angle / MaximumAngle / MinimumAngle / FlipDimension / ReferenceEntity / IsAdvancedMate`.
  `IsAdvancedMate` is, by name, "limit distance/angle" mode: probe. `ReferenceEntity` is the angle reference (axis/face);
  without it the angle direction is SolidWorks' choice.
* Newer helper (2024 only): `AddDistanceMate(AlignFromEnum, Flip, Distance, DistanceAbsUpperLimit, DistanceAbsLowerLimit, FirstArcCondition, SecondArcCondition, ByRef ErrorStatus) As Mate2`
  (+ `EditDistanceMate`); the arc conditions apply to cylinder/cone/sphere selections (`IMate2.DistanceFirstArcCondition`
  / `DistanceSecondArcCondition`, 2024 only). Use only if A05b-type edge/cylinder distances keep failing.
* **Known risk**: the field A05b distance mate (edge to edge, in an insert pair) returned error 0 with
  Distance = Upper = Lower. Whether `upper = lower = d` is the right "not a limit mate" encoding is unproven; the
  existing retry passes 0/0. For a limit mate, first call it with the real `upper > lower`; on error 0 retry once
  with 0/0 only if the recipe has no limits (a limit mate cannot be retried that way). Face-to-face distance (A-style
  planes) is the safe path; edge distance probes are in `MATE_CANDIDATES`.
* Read-back: `IMate2.MaximumVariation` and `IMate2.MinimumVariation` (2017+; the limit values), the driving value from
  `IMate2.DisplayDimension2` -> `IDisplayDimension.GetDimension2(0)` -> `IDimension.SystemValue` (metres or radians,
  confidence medium), and the placement itself from the transforms (section 10).
* DOF: a limit mate does not remove DOF in the solver sense; it bounds the travel. `GetRemainingDOFs` will probably
  report the same freedom as the mate without limits (probe). The recipe's expected DOF should list limit-bounded
  freedoms separately.
* Mock: AddMate5 already records all 14 arguments; add: accept `upper != lower`, store limits on the returned mate,
  expose `MaximumVariation`/`MinimumVariation`.

### 3.3 Concentric / insert
* AddMate5 `(1, align(2 closest in builder), False, 0,0,0, 1,1, 0,0,0, False, LockRotation, 0)`; builder's insert = concentric
  pass + coincident/distance pass (`add_mate`). CreateMate: IConcentricMateFeatureData (`LockRotation`).
  2024 only helpers: `AddConcentricMateWithTolerance(AlignFromEnum, ConcentricPositionType, ConcentricToleranceCheck, ConcentricToleranceValue, ByRef ErrorStatus)`, `IMate2.SetConcentricAlignmentType` / `GetConcentricAlignmentType`,
  `swMatesDefaultMisalignment_e` (AlignFirstConcentricMate 0, AlignSecondConcentricMate 1, Symmetric 2; 2024 only).
* Confidence: high for AddMate5 concentric (A05a field-proven).
* Cylindrical joint = concentric alone (translate and rotate along the axis; `LockRotation = False`).

### 3.4 Hinge, slider/slot, cylindrical, planar, ball, universal
SolidWorks has no mates named Cylindrical, Planar, Ball or Slider (the interop confirms: no interfaces, only the
unreachable enum values SLIDER 23, PATH 15). Build them from standard mates, which is also how the other CAD systems
in this repo model them:

| Joint | Route | Remaining DOF (analytic) |
|---|---|---|
| Revolute / hinge | Standard: concentric (cyl, cyl) + coincident (planes), both AddMate5. Advanced: `CreateMate(swMateHINGE 22)` with `AngleSelection/MinVal/MaxVal` for limits (2024 only; low confidence on entity order). A rotational limit can also be a concentric+coincident pair plus a limit ANGLE mate between two planes (AddMate5, works on 2017+). | 1 (rotation) |
| Slider / prismatic | Two coincident plane mates (non-parallel planes) or a coincident + parallel/lock pair; with limits: add a limit DISTANCE mate along the axis. `CreateMate(swMateSLOT 21)` is a pin in a slot (`Constraint`, `Distance`, `Percent`), not a general slider. | 1 (translation) |
| Cylindrical | Concentric only (cylinder faces, `LockRotation=False`) | 2 |
| Planar | Coincident plane to plane | 3 (2 translations + 1 rotation) |
| Ball | Coincident point to point (vertices or sphere centres), or concentric between two spherical faces (SolidWorks treats sphere/sphere concentric as a point mate; probe) | 3 (rotations) |
| Universal | `CreateMate(swMateUNIVERSALJOINT 19)` (`EntitiesToMate`, `DefineJointPoint`, `JointPoint`); no AddMate5 fallback that is equivalent. | 4 (3 translations locked; 2 rotations remain relative) -- verify with GetRemainingDOFs |
| Rigid | Lock `CreateMate(16)`; or 3 independent coincident mates; or `FixComponent` | 0 |

Confidence: standard-mate compositions high (concentric + coincident is the standard hinge, A05a-style);
hinge/slot/universal via CreateMate low until probed; "ball by sphere concentric" low.
* Mock: the mock must grow `CreateMateData` returning per-type feature-data objects, and an entity-count check.

### 3.5 Tangent (already done)
`add_tangent_mate`, A06a/b. Pattern for any new alignment-sensitive mate: perform, measure from transforms, undo with
`EditUndo2(1)` and redo with the other alignment once (`record_mitigation`).

## 4. Nested subassemblies (2 and 3 levels)

Two routes. Prefer (A), it reuses the existing insert path and gives deterministic files.

**(A) Subassembly from saved files** (2017+):
1. `app.NewDocument(<asm template>, 0, 0, 0)` for the sub, add parts with `AddComponent5`, mate, save with
   `SaveAs4`/`Extension.SaveAs` (2017+, `IModelDoc2.SaveAs4(Name, Version, Options, ByRef Errors, ByRef Warnings)`), keep it open.
2. In the parent: open the `.sldasm` silently like a part, `ActivateDoc3` back, then
   `AddComponent5(path_to_sldasm, 0, "", False, "", x, y, z)` exactly as for a part (same signature
   `S I S B S D D D`). Repeat for a third level (the middle assembly must be saved before the top inserts it).
3. Children appear as `Sub-1/Part-1` in `Name2`. Access: `IComponent2.GetChildren()` (array of IComponent2, 2017+),
   `IAssemblyDoc.GetComponents(False)` (all levels; the builder uses `True` = top level only),
   `IComponent2.GetParent()`, `IComponent2.IsRoot()`. `GetComponentByName("Sub-1/Part-1")` for a nested name is
   **unverified**; fall back to walking `GetChildren`.
4. Rigid vs flexible: a subassembly is rigid by default (`IComponent2.Solving = swComponentRigidSolving 0`). See section 5.

**(B) In-place new subassembly**: `IAssemblyDoc.InsertNewVirtualAssembly(ByRef InsertedComponent As Component2) As Long`
(2017+; virtual, saved inside the parent; `SaveVirtualComponent(path)` / `MakeVirtual2` / `IModelDocExtension.IsVirtualComponent3`
are the conversions, all 2017+) and `IAssemblyDoc.InsertNewAssembly(FileName As String) As Long` (2017+, returns
`swInsertNewAssemblyErrorCode_e`: ErrorUknown 0, NoError 1, FilePathEmpty 2, FileAlreadyExists 3, FolderDoesNotExist 4,
ExtensionNotSldAsm 5). It makes an empty subassembly; adding parts into it needs `EditAssembly`/`EditPart2` context
switching (`IAssemblyDoc.EditAssembly()`, `EditPart2(Silent, AllowReadOnly, ByRef Information)`, both 2017+) and the
active-edit-target rules (`GetEditTargetComponent`). Fragile; the Python twin also needs
`VARIANT(VT_BYREF | VT_DISPATCH, None)` for the ByRef component. Use only if a recipe is about "new subassembly in context".
Return code semantics of `InsertNewVirtualAssembly` are not in the interop: probe.

Other 2017+ helpers: `MakeAssemblyFromSelectedComponents(FileName) As Boolean` (select components, save as a new
assembly, the components become a subassembly: a cheap way to get a subassembly from already-mated parts).
`ReorganizeComponents(Source, Target)` moves components between levels (2017+).

Read-back per instance: `Transform2` is relative to the immediate parent assembly (confidence medium),
`GetTotalTransform(True)` is relative to the top-level assembly (2017+). See section 10.
Mock growth: nested documents, `Name2` with a path, `GetChildren/GetParent/GetComponents(False)`, `AddComponent5` for `.sldasm`
(currently `AddComponent5` creates one `Component` from `app.opened[name]`), a `GetTotalTransform` that multiplies parent
transforms.

## 5. Flexible subassembly

* `IComponent2.Solving As Long` (property get/put, 2017+). `swComponentSolvingOption_e`: RigidSolving 0,
  FlexibleSolving 1 (2017+). There is no `SetSolving` method. VBA: `component.Solving = 1` (Python twin:
  `component.Solving = 1`). Field-unproven; treat as medium-high and check read-back `component.Solving = 1`.
* Alternative: `IAssemblyDoc.CompConfigProperties5(Suppression, Solving, Visibility, UseNamedRefConfig, RefConfigName,
  ExcludeFromBOM, IsEnvelope) As Boolean` on the **selected** components (2017+; earlier `CompConfigProperties3/4` exist
  too). `Suppression` is `swComponentSuppressionState_e`, `Solving` the option above. `CompConfigProperties6` (2024 only)
  adds `SaveAssemblyAsPartOption`.
* A flexible subassembly's children can move relative to each other when mated to the parent. For a deterministic
  expected placement, the recipe must leave the subassembly internally under-defined by exactly the freedom the outer
  mate takes up (e.g. a sub with two parts joined only by a hinge, outer mate fixing one of them). Rebuild
  (`EditRebuild3`) after changing `Solving`. Confidence medium; probe the solve order and the transforms.
* Pattern / mirror interplay: `FeatureLinearPattern5(..., SyncSubAssemblies)` and `MirrorComponents3(..., SyncFlexibleSubAssemblies)`
  (both 2017+ interop) keep patterned/mirrored flexible subassemblies in sync; `ILocalLinearPatternFeatureData.SynchronizeFlexibleComponents`
  and `IMirrorComponentFeatureData.SyncFlexibleSubAssemblies` are the data-route equivalents (2024 only).
* DOF note: a flexible subassembly's own internal DOF are reported by its children's `GetRemainingDOFs`, so the
  top-level count must walk children (section 9).
* Mock: `Solving` property on Component; a flag that the transform of children changes after a mate solve.

## 6. Mirror component

* `IAssemblyDoc.MirrorComponents3` (2017+; `MirrorComponents`, `MirrorComponents2` also in 2017):
```
Function MirrorComponents3(MirrorPlane As Object, ComponentsToInstance As Object, ComponentOrientations As Object,
        OrientAboutCenterOfMass As Boolean, ComponentsToMirror As Object, CreateDerivedConfigurations As Boolean,
        MirroredComponentFilenames As Object, NameModifierType As Long, NameModifier As String,
        MirroredComponentFileLocation As String, ImportOptions As Long, BreakLinks As Boolean,
        PreserveZAxis As Boolean, SyncFlexibleSubAssemblies As Boolean) As Object
```
  `MirrorPlane`: a reference plane or planar face (IFeature/IFace2 from `component_face` or a plane `Select`ed entity).
  `ComponentsToInstance`: array of IComponent2 that are re-instanced (same file, new placement: same-hand parts).
  `ComponentsToMirror`: array of IComponent2 that become opposite-hand copies (new files named by `MirroredComponentFilenames`,
  string array, one per mirrored component, written to `MirroredComponentFileLocation`).
  `ComponentOrientations`: array of orientation ints; the 2017 enum is `swMirrorComponentOrientation_e` (RotatePlaneY 0,
  None 1, RotatePlaneXY 2, RotatePlaneX 3); `swMirrorComponentOrientation2_e` (MirroredX_MirroredY 0 ... four values) is
  **2024 only**, so a recipe that needs the finer set cannot run on 2018. `NameModifierType` = `swMirrorComponentNameModifier_e`
  Prefix 0, Suffix 1, Custom 2 (2017+). `ImportOptions` = bit mask of `swMirrorPartOptions_e` (ImportSolids, ImportPlanes, ImportAxes, ... ; 2017+).
  Returns an `Object` (array of the new components; verify type and order).
* Data route: `IFeatureManager.CreateDefinition(swFmMirrorComponent = 116)` -> `IMirrorComponentFeatureData`
  (MirrorPlane, ComponentOrientationsAlignToComponentOrigin, ComponentsToInstanceAlignToComponentOrigin, MirrorType,
  NameModifier, NameModifierType, MirroredComponentFilenames, OppositeHandComponents, BreakLinksToOriginalPart, PreserveZAxis,
  SyncFlexibleSubAssemblies, MirrorTransferOptions ...) then `CreateFeature`. 2024 only (enum and interface). The interop has
  `swMirrorComponentMirrorType_e` (CenterOfBoundingBox 0, CenterOfMass 1, ComponentOrigin 2; 2024 only). Medium-low. There is
  **no** `IFeatureManager.InsertMirrorComponents*` (the brief's guess); `InsertMirrorFeature(2)` is the part-level mirror.
* Read-back: `IComponent2.IsMirrored()` (2017+) says opposite-hand; `Transform2` of the instance; the mirrored file path from
  `GetPathName()`. A same-hand instanced copy has a pure rotation (SolidWorks stores no reflection in a component
  transform; opposite-hand uses a new file, so the expected placement of the mirrored part is the mirror of the geometry,
  not a transform with determinant -1).
* Pitfalls: the call writes new part files (builder run folder must allow it; list them in the run outputs); the arrays
  are arrays of COM objects (`VT_ARRAY | VT_DISPATCH`) and a string array; returns Nothing on a bad plane.
  Selection state does not matter (all parameters explicit).
* Mock: `MirrorComponents3` creating N Components with `IsMirrored` and a new part doc per mirrored component;
  signature entry `OOOBOBOISSIBB B` style (verify letters when written).

## 7. Pattern of a subassembly (component pattern)

* Route used today, valid for a subassembly seed: select the seed component (`Select4(False, data(Mark=1), False)`) and the
  direction axis(es), then `IFeatureManager.FeatureLinearPattern3/5` (see section 1). `FeatureLinearPattern5` (2017+) adds
  `HasOffset1/2, CtrlByNum1/2, FromCentroid1/2, RevOffset1/2, Offset1/2, D2PatternSeedOnly, SyncSubAssemblies`:
```
FeatureLinearPattern5(Num1 As Long, Spacing1 As Double, Num2 As Long, Spacing2 As Double, FlipDir1 As Boolean, FlipDir2 As Boolean,
  DName1 As String, DName2 As String, GeometryPattern As Boolean, VaryInstance As Boolean, HasOffset1 As Boolean, HasOffset2 As Boolean,
  CtrlByNum1 As Boolean, CtrlByNum2 As Boolean, FromCentroid1 As Boolean, FromCentroid2 As Boolean, RevOffset1 As Boolean,
  RevOffset2 As Boolean, Offset1 As Double, Offset2 As Double, D2PatternSeedOnly As Boolean, SyncSubAssemblies As Boolean) As Feature
```
  Circular: `FeatureCircularPattern5(Number, Spacing, FlipDirection, DName, GeometryPattern, EqualSpacing, VaryInstance,
  SyncSubAssemblies, BDir2, BSymmetric, Number2, Spacing2, DName2, EqualSpacing2)` (2017+); `FeatureCircularPattern4` is
  what the part patterns use. Spacing is metres (linear) / radians (circular). Marks: components mark 1, linear direction 1 axis
  mark 2, direction 2 mark 4 (builder, field-proven for a part seed). **Circular component pattern marks are unverified** (the
  part-level builder puts the axis at mark 1 and the seed feature at mark 4; for components the Help I recall uses the
  axis at mark 2 and the components at mark 1): probe.
* A pattern of a subassembly yields new instances of the **same subassembly file** (`Sub-2`, `Sub-3`, ...), each with its
  full child tree. No new files.
* Data route: `IFeatureManager.CreateDefinition(swFmLocalLPattern = 108)` or `swFmLocalCirPattern = 109` (2024 only) ->
  `ILocalLinearPatternFeatureData` (D1Axis, D1Spacing, D1TotalInstances, D2*, SeedComponentArray, SkippedItemArray,
  SynchronizeFlexibleComponents, AlignToSeed, ...) then `CreateFeature`. Not needed: the Select + FeatureLinearPattern route
  is available on 2017. `ILocalLinearPatternFeatureData` exists in 2017 but only with `AccessSelections`/`ReleaseSelectionAccess`;
  its readable members are 2024 only.
* Read-back of instances: `GetComponents(True)` (new `Name2`s), `IComponent2.IsPatternInstance()` (2017+),
  `IAssemblyDoc.DissolveComponentPattern()` (2017+, turns instances into plain components), 2024 only
  `ILocalLinearPatternFeatureData.GetTransform(Instance) As MathTransform` and `GetSeedComponentCount`. The feature type name
  for a component pattern (`IFeature.GetTypeName2`) is unverified (likely `LocalLPattern`/`LocalCirPattern`).
* Mock: `FeatureLinearPattern3` must add Component instances (copy of the seed, `Name2` `X-2`...), honouring a subassembly
  seed (copy the child tree), `IsPatternInstance`.

## 8. Part used twice with different placements, suppressed component, external/linked part

**Part used twice**: `AddComponent5` the same file twice (second call yields `P-2`); builder's `assembly()` keys components
by the recipe's `name`, the instance names `P01a-1`, `P01a-2` come from `Name2`. Placement via `Transform2` put
(`placement()`), or `AddComponent5(..., x, y, z)`; rotation needs `IMathUtility.CreateTransformRotateAxis(Point, Vector, Angle)`
(2017+) multiplied with the translation, or write the 16 array doubles directly. Different configurations of one part:
`AddComponent5(path, swAddComponentConfigOptions_CurrentSelectedConfig 0, "", False, "ConfigName", x, y, z)` (options 0 = use
`ExistingConfigName`; 1 `NewConfigWithAllReferenceModels`, 2 `NewConfigWithAsmStructure`). Confidence high (A01-style
insertion works; the second instance of the same file is the same call).

**Suppressed component**: `IComponent2.SetSuppression2(State)` returns `swSuppressionError_e` (BadComponent 0, BadState 1,
**ChangeOk 2**, ChangeFailed 3), state `swComponentSuppressed 0`, `Lightweight 1`, `FullyResolved 2`, `Resolved 3`,
`FullyLightweight 4` (2017+; `InternalIdMismatch 5` 2024 only). Read: `IComponent2.IsSuppressed()` (2017+),
`GetSuppression()` (2017+), `GetSuppression2()` (2024 only). Field lessons: the return is 2 on success; re-fetch the component
after a configuration switch; `EditRebuild3` once on failure. Per-configuration without switching:
`IAssemblyDoc.SetComponentState(SuppressionState As Long, CompArr As Object, ConfigOption As Long, WhichConfig As String,
SaveClosedDocs As Boolean) As Boolean` (2017+; `swInConfigurationOpts_e`: ThisConfiguration 1, AllConfiguration 2,
SpecifyConfiguration 3 with `WhichConfig`) - an untried alternative that avoids the stale-object problem; confidence medium.
A suppressed component has no geometry: `GetBox` returns Nothing and a Transform2 read is unreliable. For "expected
per-instance placements with one suppressed", read the transform **before** suppressing and keep it as the recipe's
expected value, or record only the unsuppressed instances. Suppressing a subassembly suppresses its children.
Mock: exists (`SetSuppression2`, `IsSuppressed`, config state); add `GetBox` returning None when suppressed and a
`SetComponentState`.

**External / linked part** - three different things; pick the one the recipe means:
1. *External file component* (the normal case): `AddComponent5` of a saved `.sldprt`. Confirm with
   `IComponent2.GetPathName()` (2017+) and `IComponent2.IsVirtual` (property, false).
2. *Virtual (internal) component*: `InsertNewVirtualPart(FaceOrPlaneToSelect, ByRef InsertedComponent) As Long`,
   `InsertNewVirtualAssembly` (2017+), `IComponent2.MakeVirtual2(AlsoChildVirtual)` / `SaveVirtualComponent(path)` convert
   either way. `IsVirtual` true. Return-code meaning unverified.
3. *In-context / external-reference part* (geometry driven by the assembly): `IAssemblyDoc.InsertNewPart2(FilePathIn,
   Face_or_Plane_to_select) As Long` (2017+) creates the part in context, then `EditPart2` and a sketch converting assembly
   edges (`ISketchManager.SketchUseEdge3`). Read-back: `IComponent2.ListExternalFileReferencesCount()` and
   `ListExternalFileReferences2(...)` (status per reference), `UpdateExternalFileReferences(ConfigOption, ConfigName,
   UpdateStatus)`, `ReplaceReference(FileName)`; all 2017+. Fragile (dialogs, rebuild order); low confidence; probe first.

## 9. Degrees of freedom

There IS an API; it is geometric, not a count.

* **`IComponent2.GetRemainingDOFs`** (2017+, verified identical in both interops):
```
Function GetRemainingDOFs(ByRef Rpoint1_status As Long, ByRef Rpoint1 As MathPoint,
                          ByRef Rdirection1_status As Long, ByRef Rdirection1 As MathVector,
                          ByRef Rpoint2_status As Long, ByRef Rpoint2 As MathPoint,
                          ByRef Rdirection2_status As Long, ByRef Rdirection2 As MathVector,
                          ByRef Tdirection1_status As Long, ByRef Tdirection1 As MathVector,
                          ByRef Tdirection2_status As Long, ByRef Tdirection2 As MathVector) As Long
```
  The return is `swRemainingDofs_e`: Restricted 0, Unrestricted 1, Unavailable 2, Failed 3, RootComponent 4. Each
  `*_status` is `swDofStatus_e`: Unused 0, Static 1, StaticNormal 2, Free 3, FreeNormal 4, Instantaneous 5, InstantaneousNormal 6.
  It describes the freedoms as up to two rotation axes (a point + a direction each) and up to two translation
  directions, which is how "Move with Triad" presents them. It is the nearest thing to a DOF number SolidWorks offers
  and is what the Triad/Move Component UI uses (that is the "Move with Triad" answer: the triad shows these
  freedoms; there is no API to drive the triad itself except `ITriadManipulator`, which is a UI manipulator).
  **How to turn the tuple into a number is not documented.** My reading: 0 translational and 0 rotational Free = 0 DOF
  (fully defined, return Restricted); each Tdirection with status Free = +1 translation along that direction; each Rdirection
  with status Free = +1 rotation about that axis through Rpoint; Static / Unused = locked / not applicable; Instantaneous
  = freedom that exists only at this configuration (e.g. a coupled motion). The return `Unrestricted` (1) with every
  status Free is the free-body 6 DOF. Treat the decoding as **inferred**; calibrate it against analytic joints
  with a probe recipe: one component with one mate of each type, writing the raw tuple to the run log, then freeze
  the decoding rules in the generator from those logs.
  Python twin: all 12 are ByRef: statuses `VARIANT(VT_BYREF | VT_I4, 0)`, points/vectors `VARIANT(VT_BYREF | VT_DISPATCH, None)`.
  VBA: `Dim s1 As Long, p1 As Object ...`.
* **`IComponent2.GetConstrainedStatus() As Long`** (2017+): `swConstrainedStatus_e` UnknownConstraint 1, UnderConstrained 2,
  FullyConstrained 3, OverConstrained 4, NoSolution 5, InvalidSolution 6 (and AutosolveOff 7). A coarse yes/no: fully defined vs
  not. Use it as the cheap assertion and `GetRemainingDOFs` for the shape.
* **Mate-level**: `IMate2` has no status member in either interop (no `IMate2.Status`); the failure is reported at creation
  by the `ErrorStatus` (`swAddMateError_OverDefinedAssembly` 5) or afterwards by the feature's error code
  (`IFeature.GetErrorCode2`, `swFeatureErrorMateOverdefined`, 2017+). `IModelDoc2.GetBox`-style assembly-level DOF totals do not
  exist.
* **Perturbation fallback** (honest "inferred" route): `IComponent2.SetTransformAndSolve2(MathTransform) As Boolean`
  (2017+; `SetTransformAndSolve3(Xform, ThisConfiguration)` 2024 only) asks the solver to move the component to a
  transform and solve its mates. Try 6 unit moves (3 translations of e.g. 5 mm, 3 rotations of e.g. 5 degrees about
  the component's origin), read `GetTotalTransform(True)` after each, undo (set the old transform back), and count the
  independent motions that were accepted. This gives a real DOF count ignoring limits, and with limits it reports the
  bounded freedoms as free (set a larger step to see them clipped). Slow and mutates the model; do it on a scratch copy
  or restore, and do not do it in the saved recipe file.
* Practical rule for the recipe's expected DOF: derive it analytically from the joint table in 3.4 (it is a property of the
  recipe), assert `GetConstrainedStatus` (fully vs under), and report `GetRemainingDOFs` as the measured value.
  A recipe that cannot be read back by `GetRemainingDOFs` should say "measured: not available" rather than invent a count.

## 10. Reading back per-instance transforms

* `IComponent2.Transform2` (property get returns `MathTransform`; put sets it) and `GetTotalTransform(IncludePresentationXform As
  Boolean) As MathTransform` (2017+). Read `MathTransform.ArrayData` (16 doubles: [0..8] rotation 3x3, [9..11] translation in
  metres, [12] scale; same layout the builder writes in `placement()` and documents in the audit). `GetData2(...)` gives the
  three axes + origin + scale objects (2017+).
  `GetSpecificTransform(IgnoreExplode)` (2017+) is the unexploded transform.
* Rules: top-level component -> `Transform2` is the placement in the assembly. Nested child -> `Transform2` is relative to its
  parent subassembly; use `GetTotalTransform(True)` for assembly space. A rigid subassembly's children keep their relative
  transform; expected-value logic must compose them, not just read.
* Presentation transform (exploded views) differs: `IncludePresentationXform = False` for the model position.
* Compare transforms with tolerances (position 1e-6 m, rotation 1e-6); `SetTransformAndSolve` and rebuild round to ~1e-9.
* Read after `EditRebuild3` (the transform of a solved mate is stable only after the solve), and never from a suppressed
  component. For a configuration-specific transform, activate the configuration first and re-fetch the component.
* Expected-number caveat: an under-defined mate result (e.g. an angle mate leaves a rotation free) has solver-dependent
  placement: ground one component and use enough mates, or only record the constrained quantities.
* Mock: `Transform2` get already exists via the setter store; add `GetTotalTransform` (compose with parents) and
  `ArrayData` as a tuple of 16.

## 11. Assembled bounding box

* `IAssemblyDoc.GetBox(Options As Long) As Object` (2017+): array of 6 doubles `xmin, ymin, zmin, xmax, ymax, zmax` in
  metres; `Options` is `swBoundingBoxOptions_e` bit mask (IncludeRefPlanes 1, IncludeSketches 2; 0 for none). Also
  `IComponent2.GetBox(IncludeRefPlanes, IncludeSketches)` (2017+) which the builder already calls.
* **Pitfall (field, 34.4.0)**: `IComponent2.GetBox` is padded by ~0.44 mm on every side; the assembly-level box is expected to
  be padded the same way (unverified, probe once with a known cube). Do not compare it to an exact expected box with a tight
  tolerance; either subtract the measured pad or compute the tight box.
* Tight box (inferred, recommended for expected numbers): for each leaf component `GetBodies3`/`GetBodies2(swSolidBody 0)`
  (2017+) returns bodies in assembly space (confidence medium), then `IBody2.GetBodyBox()` (2017+, 6 doubles, probably
  tight) or `IBody2.GetExtremePoint(X, Y, Z, ByRef Outx, ByRef Outy, ByRef Outz)` (2017+) along the six axis directions, and
  union the results. Alternative that avoids the assembly-space question: `IPartDoc.GetPartBox(NoConversion)` (2017+) of the
  part plus the component's `GetTotalTransform` applied to the 8 corners (loose for rotated parts).
* Suppressed or hidden components: `GetBox` ignores suppressed; `IAssemblyDoc.GetBox` includes hidden parts? unverified.
  State in the recipe which one the expected box includes.
* Mock: `IAssemblyDoc.GetBox` over the Components' boxes; today `Component.box` is a fixed pin box and `place_tangent` pads
  by 0.44 mm, so the mock already models the pad.

## 12. Version matrix (verified from the interops; behaviour not)

| Member | 2017 (25.5.0) | 2024 (32.1.0) |
|---|---|---|
| IAssemblyDoc: AddMate5, AddComponent5, GetComponents, GetComponentByName, GetBox, InsertNewVirtualAssembly, InsertNewAssembly, MakeAssemblyFromSelectedComponents, MirrorComponents3, CompConfigProperties5, SetComponentState, DissolveComponentPattern | yes | yes |
| IAssemblyDoc: CreateMateData, CreateMate, AddDistanceMate, AddConcentricMateWithTolerance, EditConcentricMate/EditDistanceMate, CompConfigProperties6, InsertImportedComponent, IsSupportedMatesAvailable | no | yes |
| All `I*MateFeatureData` interfaces, IMateControllerFeatureData, IMirrorComponentFeatureData | no | yes |
| IComponent2: Solving, Transform2, GetTotalTransform, GetBox, SetSuppression2, GetSuppression, IsSuppressed, GetConstrainedStatus, GetRemainingDOFs, SetTransformAndSolve2, GetChildren, GetParent, IsPatternInstance, IsMirrored, ListExternalFileReferences2, MakeVirtual2, SaveVirtualComponent | yes | yes |
| IComponent2: GetSuppression2, SetTransformAndSolve3, GetType, GetConfigurationNames, Set/GetVisibilityInAsmDisplayStates | no | yes |
| IMate2: Type, Alignment, MaximumVariation, MinimumVariation, Flipped, DisplayDimension2, GetMateEntityCount, MateEntity | yes | yes |
| IMate2: DistanceFirst/SecondArcCondition, SetConcentricAlignmentType, ForceMisalignment, LockMagneticMate | no | yes |
| IFeatureManager: FeatureLinearPattern3/4/5, FeatureCircularPattern3/4/5, CreateDefinition, CreateFeature | yes | yes |
| swFeatureNameID_e values 87 and up (MateHinge 94, MateSlot 92, LocalLPattern 108, MirrorComponent 116, MateController 127 ...) | no | yes |
| swMirrorComponentOrientation2_e, swMirrorComponentMirrorType_e, swMatesDefaultMisalignment_e, swInsertAssyOptions_e | no | yes |
| swMateType_e / swMateAlign_e / swAddMateError_e / swConstrainedStatus_e / swRemainingDofs_e / swDofStatus_e / swComponentSolvingOption_e / swSuppressionError_e | identical | identical |

Coverage of 2021 to 2026: the interop tells only 2017 and 2024. 2025 and 2026 add members, never remove them (a COM
interface freezes), and the builder's 2026 field run (34.4.0) already uses AddMate5/AddComponent5/SetSuppression2/GetBox.
Anything marked "2024 only" is likely available in 2021 to 2023 partially: the Help puts CreateMate in 2019; the
specific advanced-mate interfaces appeared between 2019 and 2022 (the Help, not the interop, would say which). The generator
must therefore **feature-detect each 2024-only route and fall back**, and the recipe must list which route ran.

## 13. How the mock must grow, per item

The mock (`builders/mock/solidworks_com.py`) is a call recorder plus a few behavioural stand-ins (`place_tangent`, config
state, suppression); signatures live in `builders/mock/solidworks_signatures.py` and tests check every call against them.
Per item, additions in the same style (each as a switchable defect flag so a test can force the failure path):

| Item | Mock additions |
|---|---|
| Common | A tiny placement solver for plane/axis mates (coincident, distance, angle, concentric) that writes `Component.transform` so expected placements and the bbox can be asserted; `Component.transform` default identity; `ArrayData` as 16 doubles; assembly `GetBox`; `GetTotalTransform`; per-type signature rows for every new method (`CreateMateData 'I'`, `CreateMate 'O'`, `GetRemainingDOFs 'LOLOLOLOLOLO'`-style ByRef row, `Solving ('', 'I')`, etc.). |
| Coincident/flush/parallel/perp | Alignment effect in the solver; `IMate2.Type/Alignment` readable via `GetSpecificFeature2`. |
| Distance/angle with limits | Store upper/lower on the returned mate; `MaximumVariation/MinimumVariation`; flag `limit_mate_error` mirroring `distance_mate_limits_error` for upper != lower; `DisplayDimension2` stub. |
| Concentric/insert | Already recorded; add `LockRotation`. |
| Hinge/slot/universal/CreateMate | `CreateMateData(type)` returning typed feature-data stubs (per the table in 2.2) that accept the listed properties, `CreateMate(md)` returning a mate and setting `ErrorStatus`; a flag `createmate_absent` (raises AttributeError, models 2018) to exercise the AddMate5 fallback. |
| Slider/cylindrical/planar/ball | Composition only: mock needs nothing new beyond the solver and DOF stub. |
| Nested subassemblies | `Component` gets `children`, `parent`, `Name2` with path, `GetChildren`, `GetParent`, `IsRoot`; `AddComponent5` for `.sldasm` builds the child tree from an opened assembly doc; `GetComponents(False)` flattening; `InsertNewVirtualAssembly(ByRef)`; `GetTotalTransform` composes parents. |
| Flexible | `Solving` property get/put; flag making children move after a mate when flexible. |
| Mirror | `MirrorComponents3` creating instanced/mirrored `Component`s (+ `IsMirrored`) and registering new part docs (so the saved-file read-back finds them); reject a non-plane `MirrorPlane`. |
| Pattern of a subassembly | `FeatureLinearPattern3/5` and `FeatureCircularPattern4/5` actually add instance Components (copies of the seed, subassembly children copied), `IsPatternInstance`, `DissolveComponentPattern`. Today it returns only a Feature. |
| Part twice | `AddComponent5` instance naming `X-1`, `X-2` (mock names every instance `name-1`; fix to count). |
| Suppressed | `GetBox` returns None if suppressed; `SetComponentState` / `GetSuppression` / `GetSuppression2`. |
| External/linked | `IsVirtual`, `GetPathName`, `ListExternalFileReferencesCount/2`, `InsertNewPart2`, `EditPart2`, `SaveVirtualComponent`. |
| DOF | `GetRemainingDOFs` returning a configurable 12-tuple, `GetConstrainedStatus`; `SetTransformAndSolve2` returning True/False with a flag. |

## 14. Open risks (ranked)

1. **Advanced-mate entity lists** (hinge, slot, universal): the order and count in `EntitiesToMate` and whether `AddMate5` can
   make them are undocumented in the interop. Probe recipes first; keep the concentric+coincident composition as the fallback.
2. **DOF decoding**: `GetRemainingDOFs` returns geometry, not a count. The decoding in section 9 is inferred; calibrate on
   one probe run before any recipe publishes a DOF number. Limit mates probably do not change the reported freedoms.
3. **Limit-mate encoding in AddMate5** (Upper/Lower for a limit vs a plain mate) is the same argument pair that failed A05b;
   unresolved in the repo. Probe a face-to-face limit distance before an edge one.
4. **CreateMate availability before 2024**: absent in the 2017 interop; the first release is unknown (Help: 2019). Every use needs
   feature detection and a fallback, and the recipe must say which route ran.
5. **Nested names**: `GetComponentByName("Sub-1/Part-1")` and `Transform2` parent-relativity are unverified; walking
   `GetChildren` is the safe path.
6. **Padded GetBox** for assembly boxes; use body boxes for exact expected values.
7. **Mirror writes files and the 2017 orientation enum is smaller than 2024's**; a recipe needing the 2024 orientations cannot
   target 2018.
8. **Flexible solve order**: expected placements for an under-defined flexible subassembly can be solver-dependent.
9. **Component pattern marks for circular patterns** and the pattern feature's type name are unverified.
10. **Stale component objects** after config switch / rebuild / pattern creation: re-fetch by `Name2` (already a builder mitigation).

## 15. Suggested first probe run (cheap, answers risks 1 to 5 in one field pass)

One probe design that, in one SolidWorks session, logs: (a) for each of coincident, distance(limit), angle(limit), concentric,
hinge(CreateMate and fallback), slot, universal on two blocks: the call result, `ErrorStatus`, `IMate2.Type`, `Max/MinVariation`,
`GetConstrainedStatus` and the raw `GetRemainingDOFs` tuple; (b) a 2-level and 3-level nest from saved files with `Name2`,
`Transform2`, `GetTotalTransform`, `GetComponentByName` of a nested name; (c) a subassembly pattern 3x1 with instance names and
transforms; (d) `MirrorComponents3` of one instanced and one mirrored part; (e) `Solving = 1` read-back and one child move;
(f) `IAssemblyDoc.GetBox` vs the sum of body boxes of a 10 mm cube at the origin (pad). Use the existing probe-candidate
mechanism (`probe_candidates`, `probe_entry`) so each is a named result in `results.json`.

## 16. What the builder does with this (round 19: A11 to A19 and A25; nothing here has run on a real SolidWorks yet)

Spec vocabulary (`builders/spec/schema.md`): `insert` with `turn` (world axes), `subassembly` (built and saved first, inserted with
`insert.assembly`), `joint`, named `constraint` + `mate`/`suppressed`. The SolidWorks emitter lowers a `joint` to mates at generation
time (`_lower_joint`), so the answer is in `DESIGNS` and the mock topology sees the selectors.

| Step | Route | Status |
|---|---|---|
| Placement with turns | `Transform2` put of a 16-number array (row-vector: array row i is the world image of local axis i; the nine numbers are R transposed). | Convention taken from `matrix_point`; a transposed read-back is named in the report. |
| Subassembly | `NewDocument` (assembly template), `AddComponent5` + `FixComponent`, `Extension.SaveAs`, `CloseDoc`, `ActivateDoc3(top)`, then `OpenDoc6(.sldasm, swDocASSEMBLY)` + `AddComponent5` in the top. | As a part (section 4 route A). |
| Instance paths | Local name kept per label and file (`trees`), then `IComponent2.GetChildren` and the last `/` segment of `Name2`. | `GetComponentByName` of a nested name is not used. |
| Read-back | `GetTotalTransform(True).ArrayData`, t 0.01 mm, R 1e-4; verdict in the log (`placement check`) and `results.json` (`placements`, file names only). A fail keeps the saved files and zips them but the row is `failed` (`placement check: fail (N of M): ...`), not `ok`. | Suppressed instances are not read. |
| Coincident / distance / limit angle | `AddMate5`; a limit mate carries Upper > Lower around the value (3.2); if refused (error 0) NO mate is made for that motion (a plain distance or angle mate would drive it and lock it): it stays free at the saved pose, the row says `limits ... not stored` and `degraded` (`limit-mate-plain`: `primary_failed` without `fallback_ok`); a plain distance has `Dist=Upper=Lower` then limits 0 (`distance-mate-no-limits`). A made limit mate is read back (`GetSpecificFeature2` of the newest MateGroup mate, `IMate2.MinimumVariation` / `MaximumVariation`) onto the row, or the row says `limits not read back`. After a mate the moving component's pose is read (`GetTotalTransform`: translation and turn) against the answer key's pose (or the pose it was inserted at): every mate counts while it was inserted at its pose, only the last mate of the composition otherwise. A pose that is off is undone (`EditUndo2(1)`) and the mate made once more with Flip toggled (distance, angle) or the other alignment (coincident of two faces) (`mate-flip-retry`); off again, the recipe fails. | Limit encoding, Flip direction and the angle sign are unproven. |
| Origin points and default planes | `SelectByID2("Point1@<Origin>@<Instance>@<Assembly>", "EXTSKETCHPOINT", ...)` and `"<Plane name>@<Instance>@<Assembly>", "PLANE"`; names found by position (Front, Top, Right) and feature type (`RefPlane`, `OriginProfileFeature`) because they are localised; second try without the assembly part (`reference-select-without-assembly-name`). The selection count must grow by one. | Unproven. |
| Motions | rigid: bottom/top anti-aligned + the x and y faces (a Distance where the pose shifts one); slider: that + a Distance limit between the x faces; revolute: origin point on origin point + bottom faces flush + Angle limit between the two Right planes (the booklet says Front planes and Concentric: the block is a box with no axis, and turning about Z does not change the angle between two Front planes); cylindrical: block origin on the ring's Right and Top planes + a Distance limit between the bottom faces; planar: bottom/top + two point-to-plane Distance limits + an Angle limit; ball: origin on origin + (cone) an Angle limit between the two Front planes, 0 .. cone. | Unproven. |
| Named mate suppression | `MateGroup` feature, last `GetFirstSubFeature`/`GetNextSubFeature`, then `IFeature.SetSuppression2(swSuppressFeature = 0, swThisConfiguration = 1, Empty)` and `IsSuppressed2` read-back. | Unproven. |

## 17. What the builder does with this (round 19b: A20 to A24 and A26; nothing here has run on a real SolidWorks yet)

Spec vocabulary (`builders/spec/schema.md`): `mirror`, `pattern` (`dir1` / `circular`), `component` + `make_virtual`, `source_edit` + `update_references`,
`part_configuration`, `insert.config`, `insert.external`, `component` + `flexible`, `move` (`{component: "pair2/pin", by: [x, y, z]}`). A recipe that edits a part
(A23c, A26) works on a copy named `<design id>-<part>` made by the emitter at generation time (`_name_part_files`); the run's own `P01a.sldprt`, which other
recipes use, is opened and saved under the other name and never written.

| Step | Route | Status and fallback (counted by `record_mitigation`, switchable in the mock) |
|---|---|---|
| Flexible instance (A24) | `IComponent2.Solving = swComponentFlexibleSolving (1)`, read back, `EditRebuild3`. | Put not sticking: select the component, `IAssemblyDoc.CompConfigProperties5(swComponentFullyResolved, 1, swComponentVisible, False, "", False, False)` (`flexible-compconfig`; mock `solving_put_ignored`, `compconfig_ignored`). |
| Drag a part inside the flexible instance | `IComponent2.SetTransformAndSolve2(transform)` of the child (its `Transform2` moved by the shift), then `GetTotalTransform` read back (the part must be `by` mm from where it was). The doc marks `SetTransformAndSolve2` as the solver route (section 9); what space the transform is in is unverified, so the shift is built from the child's own `Transform2`. | Child did not move: the same transform put on `Transform2` + `EditRebuild3` (`flexible-move-transform2`; mock `set_transform_ignored`); neither: the recipe fails naming where the pin stayed. |
| Mirror (A20 a, b) | A reference plane at the offset (`InsertRefPlane(8, d, ...)` from the Right or Top plane), then `IAssemblyDoc.MirrorComponents3(plane, [component], [orientation], True, [], False, [], Suffix, "", folder, 1, False, False, False)`. The component orientation enum (RotatePlaneY 0, None 1, RotatePlaneXY 2, RotatePlaneX 3) says nothing of world axes, so after each call the part's rounded corner is found from the new component's own geometry (the first cylindrical face of its solid body, `IFace2.GetSurface` -> `ISurface.CylinderParams`: the fillet's axis, carried by `GetTotalTransform`) and must land on the mirror image of the original's; if not, `EditUndo2(1)` and the next orientation (X plane: 0, 3, 2, 1; Y plane: 3, 0, 2, 1). `OrientAboutCenterOfMass` is True, so a half turn keeps the part's height. | `mirror-orientation-next` (mock `mirror_orientation_shift`); refused empty arrays: Nothing for them (`mirror-empty-array-nothing`; mock `mirror_returns_nothing_for_empty_arrays`); no new component in the result: the components not there before are used. The `ImportOptions` value 1 (solid bodies) is a guess. The overall box (union of `GetBox`, padded 0.44 mm, tolerance 0.6 mm) is compared with expect.json because a and b do not score t and R. |
| Mirror (A20 c) | The same call with `[]` to instance and `[component]` to mirror, the file name `P04a-mirrored.sldprt` and `NameModifierType` Custom (2). The new part gets the same geometry test as an instance (its fillet axis against the mirror image of the original's; an unmirrored copy fails; mock `mirror_part_unmirrored`). The `probes` of expect.json are not used: no point-in-solid classification of a body is documented for the 2018 floor (`IBody2` has `GetExtremePoint` and `GetClosestPointOn` only), and the fillet's axis tells the same. | File not on disk afterwards: saved from the new component's document (`mirror-part-saved`; mock `mirror_part_not_saved`), then the geometry is read again. Read back: path stem, R and t (scored). |
| Linear component pattern (A21) | Select the subassembly (mark 1) and the axis (mark 2, a reference axis made from a 3D sketch line) and `FeatureLinearPattern3`; the instances are the components not there before (`GetComponents(True)`), ordered by the number at the end of `Name2`; the seed is `#1`, so the answer key's `pair#2/block` is the child `block` of the second one. | Each instance is read back against the answer key's placement; mirrored or swapped instances are undone and the pattern made again with the first direction reversed (`FeatureLinearPattern3` Dir1 flip / `FeatureCircularPattern5` FlipDirection / the axis made the other way for the data route; `pattern-direction-reversed`; mock `pattern_reversed`); wrong again fails. Nothing returned: `CreateDefinition(swFmLocalLPattern 108)` (`ILocalLinearPatternFeatureData`: `SeedComponentArray`, `D1Axis`, `D1Spacing`, `D1TotalInstances`) and `CreateFeature` (`pattern-feature-data`; mock `pattern_returns_nothing`, `pattern_data_nothing`). Marks are field-proven only for a part seed. |
| Circular component pattern (A22) | The same with `FeatureCircularPattern5(count, 2*pi, False, "", False, True (equal spacing), False, False, ...)` about the world Z axis, components at mark 1 and the axis at mark 2. Whether the instances turn with the pattern is the default of a component pattern (unverified); the read-back compares R of every instance. | Nothing returned: the other marks (axis 1, components 4) (`circular-pattern-marks`; mock `pattern_wants_swapped_marks`); then the recipe fails naming the plans. The data route is not tried for a circular pattern. |
| Linked parts (A23 a) | Every placed part is a file link: `GetPathName` is read back (a part file) and `IsVirtual` must be False; the log says so. | - |
| Make Virtual (A23 b) | `IComponent2.MakeVirtual2(False)` on the pin; the virtual component is found again as the one component whose `IsVirtual` is True (its name changes). | Nothing virtual: select it and `IComponent2.MakeVirtual` (`make-virtual-selected`; mock `make_virtual2_ignored`, `make_virtual_ignored`). Make Virtual keeps the copy inside the assembly; no part file is written. |
| Edit the source part (A23 c) | The block's file is a copy of P01a (`A23c-P01a.sldprt`, made by opening P01a silently and `SaveAs` under the new name). The copy's extrusion depth (the first display dimension of the first `Extrusion` feature, which must read 10 mm first) is set to 12 mm (`IDimension.SystemValue`), the part rebuilt, the assembly activated and `ForceRebuild3(False)`. The part is saved by the builder after the rebuild (`SaveAs`, then `GetSaveFlag` must be False: the assembly's SaveAs does not write a changed referenced part, and a part closed unsaved loses the change) and, once the assembly is saved and closed, the part is closed, opened from its file and its depth read back (`saved-file check`). The block's `GetBox` top must be 12 mm (box padded 0.44 mm, tolerance 1 mm), or the recipe fails. | - |
| Part configuration (A26) | A copy of P01a (`A26a-P01a.sldprt`), `AddConfiguration("Tall")`, `IDimension.SetSystemValue3(0.012, swSetValue_InSpecificConfigurations 3, ["Tall"])`; both depths are read back with each configuration shown; saved with the recipe's configuration active (`Default` means the part's own default configuration, whatever it is called), then read back from the saved file like A23c's. The block is placed with `AddComponent5(path, 0, "", False, "Tall", ...)` and `IComponent2.ReferencedConfiguration` is read back; the part is shown in that configuration before its faces are picked for the pin mate. | Depths wrong: activate Tall and `SetSystemValue3(..., swSetValue_InThisConfiguration 1, Nothing)` (`config-dimension-this-configuration`; mock `specific_configuration_ignored`); the configuration argument ignored: `ReferencedConfiguration = "Tall"` (`component-configuration-put`; mock `add_component_ignores_config`, `referenced_configuration_put_ignored`). The value 3 of `swSetValueInConfiguration_e` is from the API Help, not from the interop. |

Read-back of the answer key's state keys (`config`, `external`, `flexible`, `mirrored_part`) is in `Builder.state_problems` and the macro's `CheckState`; the mirror's box check is
`box_problems` / `CheckBox`. A free motion is not read back (section 9); `test_solidworks_round19b_asm.py` derives the free motions of A14 to A19 from the mates the emitter
makes and compares them with expect.json's `free` (a Distance mate between two planar faces, also a limit one, keeps the faces parallel; a limit Angle mate holds nothing).

## 18. Field run 2026.11.24.3 (the first real run: SolidWorks 2026, 152 recipes; builder 2026.11.24.4 answers it)

What the real run showed, and what the builder does now. The numbers are from its log and `results.json`.

| Fact | Evidence | What the builder does now |
|---|---|---|
| The zip was not written, with exit code 0. | All 152 recipes ran, the `finish` line was logged, no `.zip` existed. `Compress-Archive` through `WScript.Shell.Run` returned 0. | The exit code is not trusted. After the call the zip must exist and be more than 22 bytes (an empty zip is 22). If not: `app.CloseAllDocuments True` and a second `Compress-Archive` with `try { ... -ErrorAction Stop } catch { $_ \| Out-File <folder>-zip-error.txt; exit 1 }` (`zip-verify-retry`); then a zip written in the macro with `Shell.Application` (`zip-shell-application`: an empty zip file made from `"PK" & Chr(5) & Chr(6) & String(18, 0)`, `Namespace(zip).CopyHere` of the folder, waits until the folder's items are inside and the zip stops growing, 120 s at most). An old zip or error file of the same name is deleted first and before every attempt; a Compress-Archive attempt counts only if its exit code is 0, the zip exists with more than 22 bytes and no error file was written; the in-process zip counts only if every item arrived and the file stopped growing (a timeout is a failure); the twin deletes a partial zip when a write fails part way. The two zip mitigations are logged in a `mitigations:` line of the zip step (the recipes' lines are written earlier). If all of it fails the macro does not raise: the finish text says to right-click the folder, Send to > Compressed (zipped) folder, and gives the folder path. `LastZip` is saved only when the zip exists. The Python twin writes its `finish` line after the zip, as the macro does, so that line is not inside the zipped log. The Python twin checks the same way and falls back to a stored (uncompressed) zip. |
| `IMate2.MinimumVariation` / `MaximumVariation` are relative to the mate's own value. | Asked `-20..20` mm with the distance 20: read `-40..0`. `0..40` with 40: `-40..0`. `-45..90` deg with the angle 30: `-75..60`. `0..45` with 45: `-45..0`. `0..40` with 35: `-35..5`. Every mate at pose 0 read back exactly. | The value passed to `AddMate5` is added back before comparing (read = stored + pose). The note says `stored (read back relative to the pose 20 mm)`. A real difference is still `degraded`. The pose is the value passed to `AddMate5`; it is not read from the mate's driving dimension. |
| A distance limit mate with a negative value is refused. | A18c: `AddMate5` with distance -0.02 gave error 0 and no mate; +0.02 is accepted; negative lower limits are accepted. | The mate is made with `abs(value)`, `Flip` toggled, and the limits `[min, max]` as `[-max, -min]` (`limit-mate-negative-flip`); the read-back is compared in that same frame and reported in the recipe's own. |
| `MirrorComponents3` answered an empty array and made nothing. | A20 a, b, c: `MirrorComponents3 (empty arrays, orientation 0) returned a result`, then `made no new component`. | A form counts only if it yields a component (an object in the answer, or a new top-level component after `EditRebuild3`). Otherwise the answer is logged (type, UBound, objects, GetTypeName2 of the last feature) and the next form is tried: 0 empty arrays; 1 `Nothing` for the unused arrays (`mirror-empty-array-nothing`); 2 `Empty` (`mirror-empty-variant`); 3 the plane selected, ImportOptions 0, not about the center of mass, typed empty arrays in the macro (`mirror-plane-selected`); 4 the plane as the `IRefPlane` from `GetSpecificFeature2` (`mirror-refplane-object`). The form that worked is where the next orientation try starts. Form 0 in the macro is VBA's `Array()`, the Variant empty array the field run used; form 3 there is the typed empty arrays; the twin passes typed empty arrays in both, so it cannot tell them apart by the arrays. A `False` from `EditRebuild3` (what SolidWorks answers when nothing needed rebuilding) is noted, not a failure, in the mirror and the saved-part read-back. The array helpers already build typed arrays (Object, Long, String), so no Variant-array form was added. |
| After a drag in a flexible instance, `GetTotalTransform` read the pin's local position. | A24: pair2 at (50,0,0), the pin's `Transform2` +6 mm in X given to `SetTransformAndSolve2` (returned True); `GetTotalTransform` then (0,0,10), after the `Transform2` put and a rebuild also (0,0,10); wanted (56,0,10), before (50,0,10). | The box (`IComponent2.GetBox(False, False)`, centre) is read beside `GetTotalTransform` and decides "moved". Ladder: `SetTransformAndSolve2` with the world transform (`flexible-move-world-transform`), with the local one, then `Transform2` + `EditRebuild3` (`flexible-move-transform2`); the component is found again before every read. Only for a part a `move` dragged: its `GetTotalTransform` t0 and box centre b0 are kept before the move; at the placement check, if `GetTotalTransform` disagrees in X or Y by more than 0.01 mm with t0 + (box centre now - b0), X/Y are judged by that value (Z and R stay the transform's), logged as `placement <path>: GetTotalTransform misreports a flexible child; X/Y judged by the box centre` and counted as `placement-flexible-box`. Every other part is judged by the transform as before; the box is compared by its change, never by where its centre is, so an asymmetric part is not misjudged. The move itself is also judged by that change. |
| Both configurations read the same depth. | A26: after `AddConfiguration("Tall")` and `SetSystemValue3(0.012, 3, ["Tall"])`, `SystemValue` read 0.012 in both (each activated and rebuilt); the this-configuration fallback read the same. | Every `SetSystemValue3` return value is logged. Each configuration's depth is read three ways and logged together: the geometry (`IPartDoc.GetBodies2` + `IBody2.GetBodyBox`, else `GetPartBox`), `IDimension.GetSystemValue3(3, [name])` and `SystemValue`; the geometry decides. Routes, each checked by geometry: specific; this configuration (`config-dimension-this-configuration`); a fresh handle (the extrusion's display dimension fetched again) after activating Tall (`config-dimension-fresh-handle`); and when a write left Tall right but changed Default too, the original depth set back for Default with a fresh handle. The saved-part read-back uses the geometry too. The depth is taken as the Z extent of the body; before the new configuration is made it is checked once that this equals the extrusion's own depth in the original configuration (the recipe fails with a clear message if not). |

The mock changed to behave like this (so the earlier code fails against it): pose-relative `MateInfo`, a refused negative limit distance, a `MirrorComponents3` that answers an empty array unless called in the form `app.mirror_only_form`, a child of a flexible instance that takes a world transform and a `GetTotalTransform` that can misreport, stale dimension handles that read the last written value, and a body box that follows the active configuration. Nothing here has run on a real SolidWorks yet; the next run shows which rung each recipe needed (`mitigations:` of each recipe).

## 19. Field run 2026.11.24.4 on SolidWorks 2021 (revision 29; builder 2026.11.24.6 answers it)

110 recipes ok, 31 failed, 11 not scripted. The base flange now builds on 2021 (`IBaseFlangeFeatureData.Initialize` raises Err 438, so the members are set directly).

| Fact | Evidence | What the builder does now |
|---|---|---|
| K-factor stays 0.5. | S01a/b, S02h, S06a-d, S07a-c, S13a-d: `sheet k_factor 0.5, expected 0.44`; `ModifyDefinition` on the Sheet-Metal feature with `BendAllowanceType` and `KFactor` set returned and nothing was logged. | Logged and read-back ladder: allowance on the base flange data, the allowance object via `SetCustomBendAllowance`, the base flange feature's definition. |
| `CreateFeature` for an edge flange answers Nothing. | S02a-g, S02j, S04a/b/f/g: `OffsetDistance(m)=0.02 BendAngle=1.5708 OffsetDimType=1 PositionType=1 relief=0,1,0,0 edges=1`. | Setup logged, second data try in the API Help example's order, then `IFeatureManager.InsertSheetMetalEdgeFlange2(FlangeEdges, SketchFeats, BooleanOptions, FlangeAngle, FlangeRadius, BendPosition, FlangeOffsetDist, ReliefType, FlangeReliefRatio, FlangeReliefWidth, FlangeReliefDepth, FlangeSharpType, CustomBendAllowance)`; BooleanOptions is the `swInsertEdgeFlangeOptions_e` bitmask (UseDefaultRadius 0x1, UseReliefRatio 0x40, UseDefaultRelief 0x80). |
| A20 ended in a `Name2` read. | `A20a: Name2 Err 9 Subscript out of range`, `mitigations: none`, no other line. | `Name2` reads and component arrays are guarded and logged. |
| A24 dragged a handle that moved nothing. | Every try: Transform2 (0,0,10), GetTotalTransform (0,0,10), box centre (0,0,20), wanted (56,0,10); the instance is at (50,0,0). | The pin is found through the top assembly, read before the move, and moved on the route that reads right. |


## 20. Field run 2026.11.24.6 on SolidWorks 2023 (revision 31; builder 2026.11.25.1 answers it)

142 recipes ok, 6 failed (A05a, A20a, A20b, A20c, A24a, A24b); A24 is the only one that read right and still failed. Evidence is from the run's `FixtureBuilder.log` and `results.json`; no file names or people.

| Fact | Evidence | What the builder does now |
|---|---|---|
| A handle of a part found through the top assembly has a WORLD `Transform2`. | A24 pair2 at X=50, the pin at (0,0,10) in the subassembly. Every route found the pin before the move reading `GetTotalTransform (50,0,10)`, `Transform2 (50,0,10)`, box centre (50,0,20): correct. The check said it should read (100,0,10) and called each handle wrong (the instance transform carried onto the handle's own `Transform2`). | The expected pose is the instance's world transform carried onto the pose the part has in its own subassembly document (the pose it was inserted at; `Builder.trees` keeps it, the macro's `poses` has it per file and label). The handle's `Transform2` is used only where no inserted pose is known. |
| `SetTransformAndSolve2` and a `Transform2` put move nothing, with True answers. | A24a, b: `SetTransformAndSolve2` with the world transform returned True, with the local transform True, `Transform2` put and `EditRebuild3` too; a part found again read (50,0,10). Only the kept handle then read (0,0,10) and box (0,0,20): it had gone stale. | New first rung `flexible-move-drag-operator`: `IAssemblyDoc.GetDragOperator`, `AddComponent(part, False)`, `CollisionDetectionEnabled = False` (inside an error guard: that page could not be read), `DragMode` 0 (minimum move), `TransformType` 0 (translation), `BeginDrag`, `Drag(translation transform)`, `EndDrag`. Values are those of the API Help pages for `IDragOperator.TransformType` (0 translation, 1 axial rotation, 2 general) and `DragMode` (0 minimum move, 1 maximum move, 2 relaxation, 3 no propagation) and of its Drag example (help.solidworks.com 2019 to 2023; the 2023 pages are not served to a script, so the older pages were read). After every rung "moved" is judged from a part found again through the top assembly (the component tree), and the starting pose and box are read from it too; the kept handle is logged only (`kept handle of ... after ...`). |
| A20 ended in a `Name2` step with Err 9, again, and logged no mirror line. | `A20a: Name2 Err 9 Subscript out of range`, `mitigations: none`, Erl is the caller (585) because the inner procedures have no handler, and many procedures set the label `Name2`. The same in a, b and c. | Every step label carries its procedure (`A20a: ComponentNames Name2`). The statements between the last `Name2` label and the first log line are the first of `MirrorCall`: `ReDim emptyObjects(0 To -1)` and two more, which raise Err 9 in VBA; they are gone (`TypedEmpty`). Every array element the path reads goes through `ItemAt`, corner, orientation, transform and `CylinderParams` arrays are length-checked, and the log says where the mirror is before the first call and "calling" before each form. This is the best fit to the evidence, not an observed fact: it could not be run. |
| `AddMate5` error 5 for an edge Coincident mate with Align 1. | A05a: Type 0, Align 1, edge point (2.5,0,10) mm, direction 0,1,0, the same call works on 2026. `swAddMateError_e` 5 is OverDefinedAssembly in the interop list above; here it is the answer for an alignment the solver cannot take. | On error 3, 4 or 5 of a coincident mate (Type 0): Align Closest (2), then Aligned (0) (`swMateAlign_e`), both entities selected again each time (`RememberPick` / `ReplayPicks`), each answer logged (`mate-align-retry: AddMate5 with Align N answered error E`), counted as `mate-align-retry`. The mate must then still pass the pose check the mate flow already has. |

The mock models these (so the builder as it was fails them): `child_transform2_world`, `flexible_solve_ignored`, `drag_operator_available` (and `_ignored`, `_collision`), `mirror_empty_variant_one_based`, `edge_coincident_align1_error`. The default mock has no drag operator, so the earlier tests still run the earlier rungs. Tests: `builders/tests/test_solidworks_round22.py`.

## 21. Field run 2026.11.25.1 on SolidWorks 2026 (a volunteer; builder 2026.11.25.2 answers it)

143 recipes ok, 5 failed (A20a, A20b, A20c, A24a, A24b). Evidence is from the run's `FixtureBuilder.log`; no file names or people.

| Fact | Evidence | What the builder does now |
|---|---|---|
| A20: in an assembly a reference plane from `InsertRefPlane` goes ABOVE the Mates folder, so the newest feature after it is the `MateGroup`. A reference axis from a 3D sketch line (`InsertAxis2`, A21c's pattern direction) goes below the folder and is the newest feature. | A20a, b, c: `MirrorComponents3 ... returned an array (UBound -1, 0 object(s)); no new component; last feature MateGroup`; form 4 `the plane feature gave no IRefPlane`. A21c built and placed correctly in the same run. | The plane is the newest feature OF TYPE `RefPlane` (`newest_of_type`, `NewestOfType`); the axis stays the newest feature. `reference plane N mm from YZ: RefPlaneN (RefPlane)` is logged. The mock keeps a new plane above the Mates folder and a new axis below it. |
| A24: before the move the pin read right: `GetTotalTransform (50,0,10)`, `Transform2 (50,0,10)`, box centre (50,0,20). | `locate pair2/pin: ... found the part before the move`. | Unchanged: where the pin must be is the instance's position carried onto the pose it has in its subassembly. |
| A24: `IDragOperator.AddComponent` answered False for the pin found through the top assembly (fresh from the top instance's `GetChildren`, or from the component tree); `BeginDrag` True, `Drag` False. | `IDragOperator: AddComponent returned False, CollisionDetectionEnabled = False, BeginDrag returned True, Drag returned False, EndDrag called`: nothing moved. | The pin is selected by its full component path (`IModelDocExtension.SelectByID2(name, "COMPONENT", ...)`, the forms `Name2@Title`, `pin-1@pair2-1@Title` and `pin-1@Title/pair2-1`) and `ISelectionMgr.GetSelectedObjectsComponent4(1, -1)` gives the component handed to `AddComponent`; what each form answered is logged (`drag handle of ...`). The handle used before stays as the fallback in the same rung. Not known from the field: whether the selected handle is accepted. |
| A24: `SetTransformAndSolve2` with the world transform answered True, and afterwards EVERY handle of the pin read the pose it has in its own subassembly. | Fresh from the top instance, from the component tree: `Transform2 (0,0,10)`, `GetTotalTransform (0,0,10)`, box centre (0,0,20); wanted (56,0,10). `GetComponentByName` with the path form found no part (`0 children of A24-pair-2 are named P16a-1`). Rungs 2 and 3 (local `SetTransformAndSolve2`, `Transform2` put and rebuild): the same (0,0,10). | New rung `flexible-move-temporary-mate`, before the `SetTransformAndSolve2` rungs: a reference axis through the wanted place (3D sketch construction line along the pin's axis, `InsertAxis2`), `IAssemblyDoc.AddMate5` Concentric (`swMateCONCENTRIC` 1, Align Closest 2, then Aligned 0 and Anti-aligned 1 if it answers an error) between the pin's cylindrical face (`ISurface.IsCylinder`, `CylinderParams`) mapped with `IComponent2.GetCorrespondingEntity` on the top-context handle and the axis, read through a part found again (must be (56,0,10) within 0.01 mm), then the mate, the axis and the sketch are deleted (`IFeature.Select2` + `IModelDocExtension.DeleteSelection2`), `EditRebuild3`, and read again: the pin must still be there (it is free in X and Y). A pin that goes back fails the recipe with both readings. The MateGroup's mates and the tree's features are compared before and after on EVERY path (mate did not move the pin, error, success): anything left over stops the recipe with what is left, never falls through to the next rung. The new mate is found by comparing the MateGroup before and after, not as the newest; the axis must be a RefAxis that was not in the tree before `InsertAxis2`; a 3D sketch left open by an error is closed (`Insert3DSketch`) before the clean-up. If the drag operator never ran (no operator), the mate rung selects the pin by path itself (`GetSelectedObjectsComponent4`) and logs which handle the face was mapped through. `SetTransformAndSolve2` never moved the pin on 2021, 2023 or 2026 (on 2026 it reset it), so the rung is before it. Not known from the field: that the Concentric mate moves a child of a flexible instance, and that the pin stays when it is deleted. |

The mock models these (so the builder as it was fails them): `drag_operator_refuses_non_selected`, `flexible_stas2_resets_child`, and for the mate `mate_delete_snaps_back` (the unknown deletion outcome), `component_select_by_path_fails` (the unknown selection outcome). With `concentric_mate_moves_flexible_child` (off by default, so the tests of the earlier ladders still reach their later rungs) a top-level Concentric mate between a child face of a flexible instance and a top-level axis moves the child across the axis (keeping its mate to the block); deleting the mate leaves it where it was solved. Tests: `builders/tests/test_solidworks_round23.py`. New API names: `ISelectionMgr.GetSelectedObjectsComponent4`; the rest (`IAssemblyDoc.AddMate5`, `IModelDocExtension.SelectByID2`, `IModelDocExtension.DeleteSelection2`, `IFeature.Select2`, `IModelDoc2.InsertAxis2`, `ISketchManager.Insert3DSketch` / `CreateLine`, `IComponent2.GetCorrespondingEntity` / `GetModelDoc2`, `ISurface.IsCylinder` / `CylinderParams`) were already used.

## 22. Field run 2026.11.25.3 on SolidWorks 2023 (revision 31.5.0; builder 2026.11.26.2 answers it)

A20a passed (orientation 0, about X = 20). A20b (about Y = 40) gave the IDENTICAL corner for all four orientations (3, 0, 2, 1), (-8.0274, 93.0417, 0) against (8, 67, 10), each try being `EditUndo2` then `MirrorComponents3` again with VBA `Array()` for the unused arrays, `LongArray1(orientation)` for `ComponentOrientations` and `OrientAboutCenterOfMass` True. So the orientation argument did not reach SolidWorks in that form. The error row also read `A20b: PrivacyScrub Replace (line 971)`.

What the research found (the Help pages render with JavaScript and were not readable; search excerpts, a third-party wrapper's member list and the 2023 to 2025 example titles were; confidence low to medium):

| Question | Finding | Source |
|---|---|---|
| Orientation of an instanced component in `MirrorComponents3` | `ComponentOrientations` is the third argument, parallel to `ComponentsToInstance`, with `OrientAboutCenterOfMass` the fourth; the Help's own examples (2023 VB.NET, 2025 C#) pass `orientAboutCoM` as a Boolean. Element type not stated in any excerpt read (Long, Integer or Variant). | help.solidworks.com 2023 "Mirror Components Example (VB.NET)", 2025 "(C#)" (search excerpts) |
| Another route | `IFeature.GetDefinition` of the `MirrorCompFeat` gives `IMirrorComponentFeatureData`, with `ComponentOrientationsAlignToComponentOrigin` and `ComponentOrientationsAlignToSelection` (Object get/put), `ComponentsToInstanceAlignToComponentOrigin`, `MirrorType`, `PreserveZAxis`, `AccessSelections(TopDoc, Component)` and `ReleaseSelectionAccess`. The 2024 "Mirror Components II" example sets orientation arrays of `swMirrorComponentOrientation2_e` and a center-of-mass mirror type through it. | help.solidworks.com 2024 "Mirror Components II Example" (VBA, VB.NET, C#; excerpts); rimptec.com JACOB wrapper listing of IMirrorComponentFeatureData (names only) |
| The meaning of the orientations and of the center of mass | A half turn about one of the part's own axes, or none; the center-of-mass option decides whether the mirrored position is measured from the center of mass or the bounding box. | javelin-tech.com "SolidWorks Mirror Components Orientation Options" (2014, dated) |
| Does 2023 need the definition route | Not found either way; the property pages (`PropagateFromOriginalPart`, 2020) show the data object has existed since 2020. | help.solidworks.com 2023 IMirrorComponentFeatureData members (search excerpt) |

What the builder does now. After the orientation loop fails (the loop stays first: A20a passes with it), three rungs, each logged and judged by the same corner check, stopping at the first that puts the corner right: `mirror-orientation-int-array` (the orientation as an Integer array, then as a Variant array), `mirror-orientation-definition` (the made `MirrorCompFeat`, `GetDefinition`, `AccessSelections`, `ComponentOrientationsAlignToComponentOrigin` set to the orientation, `ModifyDefinition`, `ReleaseSelectionAccess`, the component found again; each orientation in the recipe's order) and `mirror-orientation-center-of-mass-off` (`OrientAboutCenterOfMass` False). Before the first try and after each failed one (made or not) the assembly is restored by diff against a snapshot of the top-level components and the feature tree (`EditUndo2` repeated, at most 4; a successful `ModifyDefinition` adds an undo entry of its own, so one undo is not enough); if it cannot be, `the mirror rung <name> left <what> in the assembly` ends the recipe. An error in the tree walk, `GetDefinition`, the set or `ModifyDefinition` is that rung's reason and the ladder goes on. If none works the error lists every try. The values passed through the definition are the same 0 to 3 as the call's; whether `swMirrorComponentOrientation2_e` numbers the same way is not confirmed. Mock: `mirror_orientation_works_with` ('none', 'int_array', 'variant_array', 'definition', 'center_of_mass_off') with `mirror_ignored_orientation`; the mirror makes a `MirrorCompFeat` whose definition is `IMirrorComponentFeatureData`.

The step in a row: the privacy scrub, the sweep and the log writers no longer set the step label (they ran just before the raise and replaced it).

