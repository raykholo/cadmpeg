# API coverage (draft SW-M)

Every step of the macro, the SolidWorks API member that does it, the page it was read on, and the state. "scripted / partly / by hand only" is about what the macro does today.

## What was searched for the SOLIDWORKS CAM API, and what was found

Result: **nothing**. No SOLIDWORKS CAM API reference exists on SolidWorks' public API help, so no CAM member is confirmed and none is written in the macro.

- Index of SolidWorks API help guides read from `https://help.solidworks.com/<year>/english/api/help_list.htm?id=2` for 2021, 2022, 2023, 2024, 2025, 2026 and 2027 (the page lists every API guide in its embedded data): the guides are SOLIDWORKS API, Electrical, PDM, FeatureWorks, Costing, Document Manager, Inspection, Routing, Simulation, Sustainability, Toolbox, Utilities, Visualize, eDrawings, DraftSight. There is no CAM guide in any year.
- `https://help.solidworks.com/2025/english/api/swcamapi/Welcome.htm`, the same under 2024, and `.../api/camworksapi/Welcome.htm` for 2025: they render only the generic "Welcome to the SOLIDWORKS Web Help" shell with no CAM content.
- Web searches for "SOLIDWORKS CAM API", `CWApp`, `CWPartDoc`, `CWMillSetup`, `swcamapi` on help.solidworks.com returned only the general SOLIDWORKS API pages. The interface names the brief gives (CWApp, CWPartDoc, CWMillSetup, CWOperation) could not be confirmed from SolidWorks documentation, so they are not used.
- Not tried (needs a SOLIDWORKS CAM install): the downloadable API help that may ship with the product. That is where the missing names would come from.

## How the macro handles the gap

`FixtureBuilder-CAM.bas` has a single CAM entry point, `CamTry`. It looks the step up in `cam-members.ini` (in the output parent folder, `C:\Users\Public\Documents\FixtureBuilder\cam-members.ini`), one `Cnn=Member.Path` per line, with the path walked from the add-in object (`CAM_PROGID`). A leading `=` makes the last member a property set. With no line, the step is logged, written to the row as `by_hand`, and BY-HAND.md covers it. With a line that raises, the recipe fails with the step named and the run goes on. Argument order per step is in the macro (the `Array(...)` in `RunCam`). Read-back lines `R1`, `R2`, `R3` are plain property reads. Someone who has read SolidWorks' own CAM API help fills the file; the macro needs no change.

## SolidWorks API steps (read on the 2025 API help; the 2026 pages use the same paths)

| Step | What | Member | Documentation page | State | Risk |
|---|---|---|---|---|---|
| H01 | Look for the CAM add-in object (only when CAM_PROGID is known) | ISldWorks.GetAddInObject | https://help.solidworks.com/2025/english/api/sldworksapi/SOLIDWORKS.Interop.sldworks~SOLIDWORKS.Interop.sldworks.ISldWorks~GetAddInObject.html | scripted (needs the add-in ProgID, which is unverified) | medium: no documented ProgID for SOLIDWORKS CAM; the macro asks the person instead when empty |
| H02 | Offer to load an add-in (not used: only documented in the page below) | ISldWorks.LoadAddIn | https://help.solidworks.com/2025/english/api/sldworksapi/SOLIDWORKS.Interop.sldworks~SOLIDWORKS.Interop.sldworks.ISldWorks~LoadAddIn.html | not used | low |
| H03 | Revision number for the manifest | ISldWorks.RevisionNumber | https://help.solidworks.com/2025/english/api/sldworksapi/SOLIDWORKS.Interop.sldworks~SOLIDWORKS.Interop.sldworks.ISldWorks~RevisionNumber.html | scripted | low |
| H04 | Default part template | ISldWorks.GetUserPreferenceStringValue (index 8, taken from the existing FixtureBuilder.bas; the swconst page does not list the number) | https://help.solidworks.com/2025/english/api/sldworksapi/SOLIDWORKS.Interop.sldworks~SOLIDWORKS.Interop.sldworks.ISldWorks~GetUserPreferenceStringValue.html | scripted | low |
| H05 | New part | ISldWorks.NewDocument | https://help.solidworks.com/2025/english/api/sldworksapi/SOLIDWORKS.Interop.sldworks~SOLIDWORKS.Interop.sldworks.ISldWorks~NewDocument.html | scripted | low |
| H06 | Close the part | ISldWorks.CloseDoc | https://help.solidworks.com/2025/english/api/sldworksapi/SOLIDWORKS.Interop.sldworks~SOLIDWORKS.Interop.sldworks.ISldWorks~CloseDoc.html | scripted | low |
| H07 | Find the Front plane (first RefPlane) | IModelDoc2.FirstFeature, IFeature.GetTypeName2, IFeature.GetNextFeature, IFeature.Select2 | https://help.solidworks.com/2025/english/api/sldworksapi/SOLIDWORKS.Interop.sldworks~SOLIDWORKS.Interop.sldworks.IModelDoc2~FirstFeature.html | scripted | low: assumes the template lists Front first |
| H08 | Sketch | ISketchManager.InsertSketch, CreateCenterRectangle, CreateLine, CreateArc, CreateCircleByRadius | https://help.solidworks.com/2025/english/api/sldworksapi/SOLIDWORKS.Interop.sldworks~SOLIDWORKS.Interop.sldworks.ISketchManager~CreateArc.html | scripted | low |
| H09 | Base block 60 x 40 x 15 or 20 | IFeatureManager.FeatureExtrusion3 | https://help.solidworks.com/2025/english/api/sldworksapi/SOLIDWORKS.Interop.sldworks~SOLIDWORKS.Interop.sldworks.IFeatureManager~FeatureExtrusion3.html | scripted | low |
| H10 | Pocket (R5 corners, 5 deep) and holes through all | IFeatureManager.FeatureCut4; end conditions swEndConditions_e (Blind 0, ThroughAll 1) | https://help.solidworks.com/2025/english/api/sldworksapi/SOLIDWORKS.Interop.sldworks~SOLIDWORKS.Interop.sldworks.IFeatureManager~FeatureCut4.html | scripted | low |
| H11 | Select a face by ray | IModelDocExtension.SelectByRay; swSelFACES = 2 (swSelectType_e) | https://help.solidworks.com/2025/english/api/sldworksapi/SOLIDWORKS.Interop.sldworks~SOLIDWORKS.Interop.sldworks.IModelDocExtension~SelectByRay.html | scripted | medium: ray hit depends on the sketch plane flip |
| H12 | Select the four top edges by point | IModelDocExtension.SelectByID2 | https://help.solidworks.com/2025/english/api/sldworksapi/SOLIDWORKS.Interop.sldworks~SOLIDWORKS.Interop.sldworks.IModelDocExtension~SelectByID2.html | scripted | medium: point tolerance |
| H13 | R10 dome fillet | IFeatureManager.FeatureFillet3 (options UniformRadius 2 or Propagate 1; swFeatureFilletOptions_e) | https://help.solidworks.com/2025/english/api/sldworksapi/SOLIDWORKS.Interop.sldworks~SOLIDWORKS.Interop.sldworks.IFeatureManager~FeatureFillet3.html | scripted | medium: the existing macro had trouble with this call for variable fillets; a uniform one is the simple case |
| H14 | M12 chamfer 1 x 45 | IFeatureManager.InsertFeatureChamfer (swChamferAngleDistance 1) | https://help.solidworks.com/2025/english/api/sldworksapi/SOLIDWORKS.Interop.sldworks~SOLIDWORKS.Interop.sldworks.IFeatureManager~InsertFeatureChamfer.html | scripted | medium |
| H15 | M13 Hole Wizard holes | IFeatureManager.HoleWizard5 (swWzdHole 2, swStandardISO 8, swStandardISODrillSizes 143; size string "6.0" not confirmed) | https://help.solidworks.com/2025/english/api/sldworksapi/SOLIDWORKS.Interop.sldworks~SOLIDWORKS.Interop.sldworks.IFeatureManager~HoleWizard5.html | scripted with fallback to plain holes | high: the size string and the 27-argument call; falls back and logs |
| H16 | Volume and bounding box check | IModelDocExtension.CreateMassProperty, IMassProperty.Volume, IPartDoc.GetPartBox | https://help.solidworks.com/2025/english/api/sldworksapi/SOLIDWORKS.Interop.sldworks~SOLIDWORKS.Interop.sldworks.IModelDocExtension~CreateMassProperty.html | scripted | low: page says the box is approximate, 0.05 mm slack used |
| H17 | Save the part and the STEP | IModelDocExtension.SaveAs | https://help.solidworks.com/2025/english/api/sldworksapi/SOLIDWORKS.Interop.sldworks~SOLIDWORKS.Interop.sldworks.IModelDocExtension~SaveAs.html | scripted | low |

Enumeration pages read: swEndConditions_e, swSelectType_e, swChamferType_e, swFeatureFilletOptions_e, swWzdGeneralHoleTypes_e, swWzdHoleStandards_e, swWzdHoleStandardFastenerTypes_e, swConstrainedCornerAction_e, swSaveAsOptions_e, each at `https://help.solidworks.com/2025/english/api/swconst/SOLIDWORKS.Interop.swconst~SOLIDWORKS.Interop.swconst.<name>.html`.

## SOLIDWORKS CAM steps (no documentation page found, so none is confirmed)

| Step | What | Member | Documentation page | State | Risk |
|---|---|---|---|---|---|
| C02 | Get the CAM part document (the CAM data of the open part) | none confirmed | none found (see search log above) | by hand (member not confirmed) | high: unverified |
| C03 | Set the machine to a mill (metric) | none confirmed | none found (see search log above) | by hand | high: unverified |
| C04 | Stock: bounding box, offsets side 2, top 1 or 2, bottom 0 | none confirmed | none found (see search log above) | by hand | high: unverified |
| C05 | New mill setup, named Setup1 / Setup2 | none confirmed | none found (see search log above) | by hand | high: unverified |
| C06 | Setup origin point and tool-approach direction (Setup2 flipped to -Z) | none confirmed | none found (see search log above) | by hand | high: unverified |
| C07 | Add a tool (number, type, diameter, flutes or tip angle) to the tool library | none confirmed | none found (see search log above) | by hand | high: unverified |
| C08 | Choose the post processor (Fanuc, Haas) | none confirmed | none found (see search log above) | by hand | high: unverified |
| C09 | Recognize / extract machinable features (2.5-axis features and holes) | none confirmed | none found (see search log above) | by hand | high: unverified |
| C10 | Add an operation (face, pocket, contour, drill, chamfer) with a tool | none confirmed | none found (see search log above) | by hand | high: unverified |
| C11 | Set spindle rpm and feed | none confirmed | none found (see search log above) | by hand | high: unverified |
| C12 | Generate toolpaths | none confirmed | none found (see search log above) | by hand | high: unverified |
| C13 | Export the tool library | none confirmed | none found (see search log above) | by hand | high: unverified |
| C14 | Post process to an NC file (optional) | none confirmed | none found (see search log above) | by hand | high: unverified |
| C15 | Contour tabs (M05b) | none confirmed | none found (see search log above) | by hand | high: unverified |
| C16 | Drill cycle: deep drilling - full retract, peck 3 (M06b) | none confirmed | none found (see search log above) | by hand | high: unverified |
| R1-R3 | Read back stock, setups, operations for the manifest | none confirmed | none found (see search log above) | row says "unavailable" | high: unverified |

State per recipe (all CAM steps unverified, so the table is about intent):

- scripted once members are mapped: SW-M01a..f, SW-M02a, b, SW-M04a, b, SW-M05a, SW-M06a, b, SW-M10a, SW-M11a, b, SW-M12a, SW-M13a.
- partly by design: SW-M05b (tabs), SW-M07a, b (dome and setup built, 3D operation has no equivalent).
- not scripted, no equivalent named by the recipe: SW-M03a, b (2D Adaptive), SW-M08a, b (Parallel), SW-M09a, b (Scallop). Nearest SOLIDWORKS CAM operations (Area Clearance for adaptive, a finishing strategy for the others) are left to the owner; the recipe does not call them out.
- with no members mapped, every recipe that has CAM steps is `partly`: part, STEP and manifest are made, the CAM is by hand.

## Product-menu steps used in BY-HAND.md

The button names in BY-HAND.md come from the SOLIDWORKS CAM user interface (Tools > SOLIDWORKS CAM), not from API pages, and may be worded slightly differently in 2026.
