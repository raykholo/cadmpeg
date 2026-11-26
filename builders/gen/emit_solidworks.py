"""Original SolidWorks 2018 COM emitters. No CAD dependency at generation time.

The executable front ends deliberately reject operations whose complete intent
cannot be represented by this adapter. A rejected design is never partly saved.
"""
import copy
import json
import math
import pathlib
import sys
try:
    from . import version_guard
except ImportError:
    import version_guard

# swUserPreferenceStringValue_e, documented in the public template-locations example.
# https://help.solidworks.com/2011/english/api/sldworksapi/Get_Locations_and_Names_of_Document_Templates_Example_VB.htm
SW_CONSTANTS = {
    # Independent swConst.bas: Planet-Source-Code/bubba-1947-solidworks-viewer-plotter__1-28361.
    # swInputDimValOnCreate = 10 (user's listing line 132); swShowErrorsEveryRebuild = 77.
    'swInputDimValOnCreate': 10, 'swShowErrorsEveryRebuild': 77,
    # https://help.solidworks.com/2023/english/api/swconst/SolidWorks.Interop.swconst~SolidWorks.Interop.swconst.swRebuildOnActivation_e.html
    'swRebuildActiveDoc': 2,
    # Values cross-checked against SolidWorks.Interop.swconst 32.1.0 enum metadata:
    # https://www.nuget.org/packages/SolidWorks.Interop.swconst/32.1.0
    # Behavior: https://help.solidworks.com/2024/english/api/swconst/so_messages.htm
    # Response: https://help.solidworks.com/2023/english/api/swconst/SolidWorks.Interop.swconst~SolidWorks.Interop.swconst.swStopContinuePrompt_e.html
    'swWarnSaveUpdateErrors': 329, 'swRebuildErrorAction': 306, 'swContinueResponse_Stop': 1,
    'swDefaultTemplatePart': 8, 'swDefaultTemplateAssembly': 9,
    'swDefaultTemplateDrawing': 10, 'swFileLocationsDocumentTemplates': 6,
    # Round 4 (sheet metal). Enum values read from the SolidWorks.Interop.swconst
    # 25.5.0 (SolidWorks 2017) and 32.1.0 (2024) assemblies' metadata; identical in both.
    # Names and meanings: https://help.solidworks.com/2024/english/api/swconst/ (enum pages).
    'swSolidBody': 0, 'swFmEdgeFlange': 37, 'swBendAllowanceKFactor': 2,
    'swSheetMetalReliefRectangular': 1, 'swSheetMetalReliefObround': 3, 'swReliefTearTypeRip': 1,
    # Round 23: swSheetMetalReliefTypes_e Tear 2 (the relief type of the Help's "Insert Sheet Metal Base Flange" example call).
    'swSheetMetalReliefTear': 2,
    'swFlangePositionTypeMaterialInside': 1, 'swFlangePositionTypeMaterialOutside': 2,
    'swFlangeDimTypeOuterVirtualSharp': 1, 'swFlangeDimTypeInnerVirtualSharp': 2,
    'swFlangeOffsetBlind': 1, 'swHemTypeOpen': 0, 'swHemTypeClosed': 1,
    # Round 8 (field, 34.4.0): both were read as 1 from the documentation and are 0 in the interop. 1 is swHemPositionTypeOutside
    # and swBreakCornerTypeChamfer, which built outside hems (S04a/b/g folded the wrong way, S04f +500 mm3) and chamfered
    # corners (S07a-c: triangles of r*r/2 instead of the quarter-circle spandrel). swconst 25.5.0 and 32.1.0:
    # swHemPositionTypes_e Inside 0 Outside 1; swBreakCornerTypes_e Fillet 0 Chamfer 1.
    'swHemPositionTypeInside': 0, 'swBreakCornerTypeFillet': 0,
    # swCornerReliefError_e (both interops): None 0, InvalidFaces 1, InvalidBody 2, InvalidCornerType 3, InvalidReliefType 4,
    # IndexNotAvailable 5, GenericFailure 6.
    'swCornerReliefError_InvalidBody': 2,
    # Round 8: swMateType_e Distance 5; swAddMateError_e ErrorUknown 0 (sic, as spelled in the interop).
    'swMateDISTANCE': 5, 'swAddMateError_ErrorUknown': 0,
    'swSuppressionChangeOk': 2, 'swThisConfiguration': 1, 'swAddMateError_NoError': 1,
    # Round 5. Values read from the SolidWorks.Interop.swconst 32.1.0 enum metadata.
    # swFeatureNameID_e: swFmFillet 1, swFmBaseFlange 34, swFmCornerRelief 120 (2022+);
    # swFeatureFilletType_e VariableRadius 1; swCornerReliefBendType_e TwoBend 0;
    # swCornerReliefType_e Circular 0, Square 1, Tear 3; swEndConditions_e Blind 0.
    'swFmFillet': 1, 'swFmBaseFlange': 34, 'swFmCornerRelief': 120,
    # Round 15: swFeatureNameID_e swFmVarFillet 23 (swconst 32.1.0; CreateDefinition of it is IVariableFilletFeatureData2).
    'swFmVarFillet': 23,
    # Round 13: swFeatureNameID_e swFmSweep 17 (swconst 32.1.0), for IFeatureManager.CreateDefinition of a sweep.
    'swFmSweep': 17,
    'swFeatureFilletType_VariableRadius': 1, 'swCornerReliefBendType_TwoBend': 0,
    'swCornerCircularRelief': 0, 'swCornerSquareRelief': 1, 'swCornerTearRelief': 3,
    'swEndCondBlind': 0, 'swChamferAngleDistance': 1,
    # Round 6. Values read from the swconst 25.5.0 (SolidWorks 2017) and 32.1.0 (2024) interop
    # assemblies (identical): swMateType_e Tangent 4; swMateAlign_e Aligned 0, AntiAligned 1;
    # swComponentVisibilityState_e Hidden 0, Visible 1; swDisplayStateOpts_e SpecifyDisplayState 3;
    # swDocumentTypes_e Assembly 2; swOpenDocOptions_e Silent 1.
    'swMateTANGENT': 4, 'swMateAlignALIGNED': 0, 'swMateAlignANTI_ALIGNED': 1,
    # Round 19 (A11 and up). swconst 25.5.0 and 32.1.0 (identical): swMateType_e Coincident 0, Angle 6; swMateAlign_e Closest 2;
    # swFeatureSuppressionAction_e SuppressFeature 0; swDocumentTypes_e Assembly 2 is swDocASSEMBLY above.
    'swMateCOINCIDENT': 0, 'swMateANGLE': 6, 'swMateAlignCLOSEST': 2, 'swSuppressFeature': 0,
    # Round 23: swMateType_e Concentric 1 (the temporary mate of A24).
    'swMateCONCENTRIC': 1,
    'swComponentHidden': 0, 'swComponentVisible': 1, 'swSpecifyDisplayState': 3,
    'swDocASSEMBLY': 2, 'swOpenDocOptions_Silent': 1,
    # Round 7. swconst 25.5.0 (2017) and 32.1.0 (2024), identical: swDocumentTypes_e Part 1;
    # swViewEntityType_e Edge 1; swUserPreferenceIntegerValue_e swDxfVersion 0 (the DXF export
    # version); swDxfFormat_e R2000 3 (R2018 = 8 exists only in 2024, so R2000, which the recipe allows).
    'swDocPART': 1, 'swViewEntityType_Edge': 1, 'swDxfVersion': 0, 'swDxfFormat_R2000': 3,
    # Round 9 (helix and spiral, W01). swconst 32.1.0 (SolidWorks 2024): swHelixDefinedBy_e PitchAndRevolution 0,
    # HeightAndRevolution 1, HeightAndPitch 2, Spiral 3; swRefPlaneReferenceConstraints_e Parallel 1, Perpendicular 2,
    # Coincident 4, Distance 8, Angle 16, Tangent 32.
    'swHelixDefinedBy_PitchAndRevolution': 0, 'swHelixDefinedBy_HeightAndRevolution': 1,
    'swHelixDefinedBy_HeightAndPitch': 2, 'swHelixDefinedBy_Spiral': 3,
    # Round 11: swVariablePitchHelixRegionParameter_e (swconst 32.1.0) Revolution 0, Pitch 1, Height 2, Diameter 3.
    'swVariablePitchHelixRegionParameter_Revolution': 0, 'swVariablePitchHelixRegionParameter_Pitch': 1,
    'swVariablePitchHelixRegionParameter_Height': 2, 'swVariablePitchHelixRegionParameter_Diameter': 3,
    'swRefPlaneReferenceConstraint_Perpendicular': 2, 'swRefPlaneReferenceConstraint_Coincident': 4,
    # Round 10: swRefPlaneReferenceConstraints_e OptionOriginOnCurve 512 (swconst 32.1.0).
    'swRefPlaneReferenceConstraint_OptionOriginOnCurve': 512,
    # Round 19b (A20 to A26). swComponentSolvingOption_e Rigid 0, Flexible 1 (swconst 25.5.0 and 32.1.0); swComponentSuppressionState_e
    # FullyResolved 2; swComponentVisibilityState_e Visible is above. swSetValueInConfiguration_e (IDimension.SetSystemValue3's
    # WhichConfigurations): UseCurrentSetting 0, ThisConfiguration 1, AllConfigurations 2, SpecificConfigurations 3 (API Help;
    # not read from the interop, which the checks here could not dump). swMirrorComponentNameModifier_e Prefix 0, Suffix 1, Custom 2
    # (API doc 6). swFeatureNameID_e LocalLPattern 108, LocalCirPattern 109 (2024 interop only; the data route is the fallback).
    'swComponentRigidSolving': 0, 'swComponentFlexibleSolving': 1, 'swComponentFullyResolved': 2,
    'swSetValue_InThisConfiguration': 1, 'swSetValue_InSpecificConfigurations': 3,
    'swMirrorNameSuffix': 1, 'swMirrorNameCustom': 2, 'swFmLocalLPattern': 108, 'swFmLocalCirPattern': 109,
    # Round 22: IDragOperator.TransformType (0 translation only, 1 axial rotation only, 2 general) and IDragOperator.DragMode (0 minimum move, 1 maximum
    # move, 2 relaxation, 3 no propagation): the values of the API Help pages of IDragOperator.TransformType / DragMode and of its Drag example
    # (help.solidworks.com, 2019 to 2023). The drag moves a part in translation only, by the least displacement of the others.
    'swDragTransformTranslation': 0, 'swDragModeMinimumMove': 0,
}

SUPPORTED_OPS = frozenset({"sketch", "extrude", "revolve", "fillet", "chamfer", "shell", "loft", "sweep", "hole", "fillet_variable", "pattern_rect", "pattern_circ", "app_specific", "assembly", "sheetmetal", "drawing"})


def _kind(op):
    for key in ("kind", "type", "op"):
        if op.get(key) in SUPPORTED_OPS | {"hole", "fillet_variable", "pattern_rect", "pattern_circ", "thread", "sheetmetal", "assembly", "drawing", "app_specific"}:
            return op[key]
    return next((k for k in op if k in SUPPORTED_OPS), "unknown")


# expect.json keys the builder checks itself; the rest ('manual', 'hints',
# 'differs_from', 'flat', 'revisions') are for a person comparing files.
CHECKED_EXPECT_KEYS = ('volume', 'bbox', 'size', 'solidworks_sheet')


def _checked_expect(expect):
    checked = {k: v for k, v in (expect or {}).items() if k in CHECKED_EXPECT_KEYS and v is not None}
    # 'solidworks_size': SolidWorks' own start position turns the part (W01f/W01g), so it replaces 'size' here.
    if (expect or {}).get('solidworks_size') is not None:
        checked['size'] = expect['solidworks_size']
    # 'solidworks_volume': SolidWorks' kernel answer, proven deterministic, where it differs from the analytic one (W01a-e,
    # see 'solidworks_why'); it replaces 'volume' at the same relative tolerance.
    if (expect or {}).get('solidworks_volume') is not None:
        checked['volume'] = expect['solidworks_volume']
    return checked


# A11 and up (booklet v1.80): the answer key is read at generation time and embedded in each design as `placements`; the
# generated macro and twin never read expect.json. 'instances' are the leaf part occurrences in the TOP assembly's frame (mm).
EXPECT_JSON = pathlib.Path(__file__).resolve().parents[2] / 'expect.json'
_ASSEMBLY_KEY = {}
# P01a and P01b are boxes standing on their origin (center of the bottom face): half width x, half width y, height (mm).
BOX_PARTS = {'P01a': (10.0, 15.0, 10.0), 'P01b': (10.0, 15.0, 12.0)}
# A20: P04a's rounded corner (mm, in the part's own frame; the part stands 10 high), which a mirrored instance must carry to the mirror image
# of that point, and the order in which the MirrorComponents3 component orientations (swMirrorComponentOrientation_e: RotatePlaneY 0, None 1,
# RotatePlaneXY 2, RotatePlaneX 3) are tried for a mirror plane with that normal: a half turn about the plane's own axis in the plane.
MIRROR_CORNER = {'P04a': (10.0, 15.0, 5.0)}
MIRROR_ORIENTATIONS = {'X': (0, 3, 2, 1), 'Y': (3, 0, 2, 1), 'Z': (2, 0, 3, 1)}


def assembly_key(design_id):
    """expect.json assemblies[design_id] reduced to what the placement read-back compares, or None."""
    if not _ASSEMBLY_KEY:
        try:
            _ASSEMBLY_KEY.update(json.loads(EXPECT_JSON.read_text(encoding='utf-8')).get('assemblies', {}))
        except OSError:
            _ASSEMBLY_KEY['-'] = None
    entry = _ASSEMBLY_KEY.get(design_id)
    if not entry:
        return None
    instances = [{k: v for k, v in item.items() if k in ('path', 'part', 't', 'R', 'grounded', 'suppressed', 'R_scored', 'config', 'external',
                                                           'flexible', 'mirrored_part')}
                 for item in entry['instances']]
    key = dict(instances=instances, score_R=entry.get('score_R', True), score_t=entry.get('score_t', True))
    if entry.get('mirror_plane'):
        # A mirror twin is scored on its box (and probes) only where a/b do not score t and R: the union of the components' boxes is read.
        key['bbox'] = entry['bbox']
    return key


def _turn_rows(turns):
    """3x3 rotation, world = R * local, of turns about the world axes applied in order (the same math as the runtime's turn_matrix)."""
    result = [[1.0, 0.0, 0.0], [0.0, 1.0, 0.0], [0.0, 0.0, 1.0]]
    for turn in turns or ():
        angle = math.radians(turn['deg'])
        c, s = math.cos(angle), math.sin(angle)
        i = 'XYZ'.index(turn['axis'])
        j, k = (i + 1) % 3, (i + 2) % 3
        step = [[1.0 if a == b else 0.0 for b in range(3)] for a in range(3)]
        step[j][j], step[j][k], step[k][j], step[k][k] = c, -s, s, c
        result = [[sum(step[a][m] * result[m][b] for m in range(3)) for b in range(3)] for a in range(3)]
    return [[0.0 if abs(v) < 1e-12 else round(v, 12) for v in row] for row in result]


def _box_face(part, insertion, world_normal):
    """The face of a box part (P01a, P01b) that points along a world axis once the part is placed (a turn about Z, X or Y by
    multiples of 90 degrees keeps it axis aligned): a face selector in the part's own coordinates."""
    hx, hy, height = BOX_PARTS[part]
    rows = _turn_rows(insertion.get('turn'))
    sign = -1 if world_normal.startswith('-') else 1
    world = [sign if c == world_normal[-1] else 0 for c in 'XYZ']
    local = [sum(rows[i][j] * world[i] for i in range(3)) for j in range(3)]   # R^T * world
    index = max(range(3), key=lambda j: abs(local[j]))
    if abs(abs(local[index]) - 1.0) > 1e-6:
        raise ValueError('the %s face along %s is not axis aligned in a part turned %s' % (part, world_normal, insertion.get('turn')))
    direction = 1 if local[index] > 0 else -1
    if index == 2:
        point = [0.0, 0.0, height if direction > 0 else 0.0]
    else:
        point = [0.0, 0.0, height / 2]
        point[index] = direction * (hx, hy)[index]
    return {'face': {'contains': point, 'normal': ('+' if direction > 0 else '-') + 'XYZ'[index]}}


def _lower_joint(joint, before):
    """The mates that give one joint (a motion the booklet asks for) in SolidWorks: it has no slider, cylindrical, planar or ball
    mate, so each motion is standard Coincident / Distance / Angle mates, the travel limits being Max / Min on the Distance and
    Angle mates (booklet tool row for A14 to A19). Returns constraint ops (kind assembly)."""
    inserts = {o['insert'].get('name', o['insert'].get('recipe') or o['insert'].get('assembly')): o['insert']
               for o in before if o['kind'] == 'assembly' and 'insert' in o}
    fixed, moving = joint['fixed'], joint['moving']
    fi, mi = inserts[fixed], inserts[moving]
    kind, limits, pose = joint['kind'], joint.get('limits') or {}, joint.get('pose') or {}
    def face(label, insertion, normal):
        return dict(_box_face(insertion['recipe'], insertion, normal), component=label)
    def bottom(label, insertion):
        # A ring (P02a) or pin (P16a) has its bottom face on its origin; a box too (a planar face centered on the origin).
        return {'face': {'contains': [25, 0, 0] if insertion['recipe'] == 'P02a' else [0, 0, 0], 'normal': '-Z'}, 'component': label}
    def top(label, insertion):
        return face(label, insertion, '+Z')
    def origin(label=None):
        return {'origin': True, 'component': label} if label else {'origin': True}
    def plane(name, label=None):
        return {'plane': name, 'component': label} if label else {'plane': name}
    def constraint(type_, a, b, **fields):
        return {'kind': 'assembly', 'constraint': dict(type=type_, a=a, b=b, moving=moving, joint=kind, **fields)}
    def offset(axis_index):
        return mi['at'][axis_index] - fi['at'][axis_index]
    ops = []
    if kind == 'rigid':
        # Three planar mates: bottom to top, then the x faces and the y faces (a Distance where the pose shifts them).
        ops.append(constraint('coincident', bottom(moving, mi), top(fixed, fi), align='anti'))
        for axis_index, normal in ((0, '+X'), (1, '+Y')):
            a, b = face(fixed, fi, normal), face(moving, mi, normal)
            shift = offset(axis_index)
            ops.append(constraint('distance', a, b, value=shift, align='aligned') if shift else constraint('coincident', a, b, align='aligned'))
    elif kind == 'slider':
        low, high = limits['travel_mm']
        ops.append(constraint('coincident', bottom(moving, mi), top(fixed, fi), align='anti'))
        ops.append(constraint('coincident', face(fixed, fi, '+Y'), face(moving, mi, '+Y'), align='aligned'))
        ops.append(constraint('distance', face(fixed, fi, '+X'), face(moving, mi, '+X'), value=pose['travel_mm'], min=low, max=high, align='aligned'))
    elif kind == 'revolute':
        low, high = limits['rotation_deg']
        ops.append(constraint('coincident', origin(moving), origin(fixed), align='closest'))
        ops.append(constraint('coincident', bottom(moving, mi), bottom(fixed, fi), align='aligned'))
        ops.append(constraint('limit_angle', plane('Right', moving), plane('Right', fixed), value=pose['angle_deg'], min=low, max=high))
    elif kind == 'cylindrical':
        low, high = limits['travel_mm']
        # The block has no cylinder to be concentric with: its origin is held on the ring's Z axis (on its Right and Top planes) and
        # the Distance between the two bottom faces keeps it square and carries the travel limits.
        ops.append(constraint('coincident', origin(moving), plane('Right', fixed), align='closest'))
        ops.append(constraint('coincident', origin(moving), plane('Top', fixed), align='closest'))
        ops.append(constraint('distance', bottom(moving, mi), bottom(fixed, fi), value=pose['travel_mm'], min=low, max=high, align='aligned'))
    elif kind == 'planar':
        ops.append(constraint('coincident', bottom(moving, mi), top(fixed, fi), align='anti'))
        for key, name in (('u_mm', 'Right'), ('v_mm', 'Top')):
            low, high = limits[key]
            ops.append(constraint('distance', plane(name, fixed), origin(moving), value=pose[key], min=low, max=high, align='closest'))
        low, high = limits['rotation_deg']
        ops.append(constraint('limit_angle', plane('Right', moving), plane('Right', fixed), value=pose['angle_deg'], min=low, max=high))
    elif kind == 'ball':
        ops.append(constraint('coincident', origin(moving), origin(), align='closest'))
        cone = limits.get('cone_half_angle_deg')
        if cone is not None:
            tilt = next(v for k, v in pose.items() if k.startswith('tilt_about'))
            ops.append(constraint('limit_angle', plane('Front', moving), plane('Front'), value=tilt, min=0, max=cone))
    else:
        raise ValueError('unknown joint kind ' + str(kind))
    for number, op in enumerate(ops, 1):
        op['constraint']['name'] = '%s-%s-%d' % (moving, kind, number)
    return ops


def _normalise_ops(ops):
    """Add `kind` to every op (nested ones in a subassembly too) and replace joints by the mates that make them."""
    result = []
    for op in ops:
        if 'joint' in op:
            result += _lower_joint(op['joint'], result)
            continue
        op = dict(op, kind=_kind(op))
        if 'subassembly' in op:
            op['subassembly'] = dict(op['subassembly'], ops=_normalise_ops(op['subassembly']['ops']))
        result.append(op)
    return result


def _name_part_files(design_id, ops):
    """A23c (edit the source part) and A26 (a part with configurations) change a part file. They work on a copy of it, named
    <design id>-<part> and saved beside the top file, never on the run's own P01a.sldprt that other recipes use: the copy's file
    name goes on every insert of that part, and A23c gets a `copy_part` op first that makes the copy."""
    ops = list(ops)
    for op in list(ops):
        for key in ('source_edit', 'part_configuration'):
            if op['kind'] == 'assembly' and key in op:
                recipe = op[key]['recipe']
                file = design_id + '-' + recipe
                op[key] = dict(op[key], file=file, original=BOX_PARTS[recipe][2])
                if key == 'source_edit':
                    op[key]['height'] = BOX_PARTS[op[key]['becomes']][2]
                    ops.insert(0, {'type': 'assembly', 'kind': 'assembly', 'copy_part': {'recipe': recipe, 'file': file}})
                for other in ops:
                    if 'insert' in other and other['insert'].get('recipe') == recipe:
                        other['insert'] = dict(other['insert'], file=file)
    for op in ops:
        if op['kind'] == 'assembly' and 'mirror' in op:
            recipe = next((o['insert'].get('recipe') for o in ops if 'insert' in o and o['insert'].get('name') == op['mirror']['component']), None)
            if recipe in MIRROR_CORNER:
                op['mirror'] = dict(op['mirror'], corner=list(MIRROR_CORNER[recipe]),
                                    orientations=list(MIRROR_ORIENTATIONS[op['mirror']['plane']['normal']]))
    return ops


def _designs(spec):
    try:
        from .core import iter_recipes
    except ImportError:
        try:
            from core import iter_recipes
        except ImportError:
            iter_recipes = None
    if iter_recipes is not None:
        designs = []
        for d in iter_recipes(spec):
            design = dict(id=d['id'], scripted=d['scripted'], why_not=d.get('why_not', ''),
                          expect=_checked_expect(d.get('expect')), ops=_name_part_files(d['id'], _normalise_ops(d['ops'])))
            if assembly_key(d['id']):
                design['placements'] = assembly_key(d['id'])
            designs.append(design)
        return designs
    recipes = spec if isinstance(spec, list) else spec.get("recipes", [])
    if isinstance(recipes, dict):
        recipes = list(recipes.values())
    by_id = {r["id"]: r for r in recipes}
    cache = {}

    def expand(recipe_id, name, active=()):
        identity = recipe_id + name
        if identity in active:
            raise ValueError("cyclic recipe inheritance")
        if identity in cache:
            return copy.deepcopy(cache[identity])
        recipe = by_id[recipe_id]
        variant = recipe.get("variants", {"": {"ops": recipe.get("ops", [])}})[name]
        if variant.get("from"):
            ops = expand(recipe_id, variant["from"], active + (identity,))
        else:
            base = variant.get("base", recipe.get("base"))
            ops = []
            if base:
                parent_id = next(r for r in by_id if base.startswith(r) and base[len(r):] in by_id[r]["variants"])
                ops = expand(parent_id, base[len(parent_id):], active + (identity,))
        for edit in variant.get("edit", []):
            index = edit.get("index", edit.get("op_index", edit.get("target", edit.get("name"))))
            if isinstance(index, str):
                index = next(i for i, o in enumerate(ops) if o.get("name", o.get("id")) == index)
            if edit.get("delete"):
                del ops[index]
            elif "replace" in edit:
                ops[index] = copy.deepcopy(edit["replace"])
            else:
                changes = edit.get("set", edit.get("params", edit.get("changes", {})))
                if "field" in edit:
                    changes = {edit["field"]: edit["value"]}
                ops[index].update(copy.deepcopy(changes))
        ops.extend(copy.deepcopy(variant.get("ops", [])))
        cache[identity] = copy.deepcopy(ops)
        return ops

    result = []
    for recipe in recipes:
        for name in recipe.get("variants", {"": {}}):
            normalized = []
            for op in expand(recipe["id"], name):
                kind = _kind(op)
                normalized.append(dict(op.get(kind, op), kind=kind))
            result.append({"id": recipe["id"] + name, "ops": normalized,
                           "expect": _checked_expect(recipe.get("expect", {}).get(name)),
                           "scripted": recipe.get("scripted", True), "why_not": recipe.get("why_not", "")})
    return result


# The builder version is <date>.<n> (Ray, 2026-11-21); the rule lives in version_guard.py, shared by
# every builder. The date is the real build date, or the last
# published date when that is later (2026.11.22.1 and .2 were published a day early on 2026-11-21, and
# versions never go backwards). On the last published date the counter continues from it; on a later
# date it restarts at 1. `python3 builders/gen/emit_solidworks.py --next-version` prints the next one.
# When a version is published, set LAST_PUBLISHED to it.
BUILDER_VERSION = '2026.11.25.3'
LAST_PUBLISHED = '2026.11.25.3'


def next_version(last_published=None, today=None):
    """version_guard.next_version for this builder's LAST_PUBLISHED."""
    return version_guard.next_version(last_published or LAST_PUBLISHED, today)


def check_version_date(version=None, today=None, last_published=None):
    """version_guard.check_version_date for this builder's BUILDER_VERSION and LAST_PUBLISHED."""
    return version_guard.check_version_date(version or BUILDER_VERSION, last_published or LAST_PUBLISHED, today)


PY_RUNTIME = r'''
import json
import math
import os
import pathlib
import re
import sys
import time
import zipfile

MM = 0.001
TOL = 1e-7  # contract's 1e-4 mm, in SolidWorks' meters
SUPPORTED = set(SUPPORTED_NAMES)
step = 'setup'
current_identity = 'setup'
LAST_ZIP = []
LAST_FINISH = []
LAST_FOLDER = []
BUILDER_VERSION = '@@BUILDER_VERSION@@'
sw_major = 26
# Round 23: IBaseFlangeFeatureData.Initialize, GetCustomBendAllowance and the D1/D2 end conditions are in the Help from SOLIDWORKS 2022 FCS (revision
# 30). On an older revision (the field's 29.5.1 is SolidWorks 2021) the base flange data has the earlier members (KFactor, OverrideKFactor, ...).
BASEFLANGE_INITIALIZE_FROM = 30
api_inputs = ''
call_inputs = ''
mitigations = {}
# Round 8: set when the variable fillet's last route died at AccessSelections (kept for the rest of the run, not per recipe).
variable_fillet_dead = ''

# Probe mode (round 9): for the recipes whose SolidWorks 2026 behavior is not known yet, every candidate approach is built in its
# own fresh document and judged by the expect check; the first that passes is saved, the others are tried only to record their outcome.
# probe_candidate is the approach the feature functions use right now; '' outside a candidate recipe (the first approach).
probe_candidate = ''
PROBE_MAX_CANDIDATES = 6
PROBE_SECONDS = 120
HEM_CANDIDATES = ['reverse-false', 'reverse-true', 'edge-other-face-reverse-false', 'edge-other-face-reverse-true']
# Round 10 (field, 34.4.0 / SolidWorks 2026, S03a-f/S05a): every round 9 candidate built the multi-edge flange 22 mm tall instead of 20, i.e.
# 2 mm (the sheet thickness) too tall, while the single-edge flange S02a with the same settings is 20. The candidates now vary the flange length
# reference: the length (profile sketch height and IEdgeFlangeFeatureData.OffsetDistance) less the thickness, the profile only, the offset
# only, and the old length as the control. The corner read-back is the collected corner objects (GetCornerAtIndex returns
# swCornerReliefError_IndexNotAvailable = 5 there) and checks only the one slot dimension the relief type keeps.
CORNER_CANDIDATES = ['length-less-thickness', 'profile-less-thickness', 'offset-less-thickness', 'unchanged-length']
# Round 10 (W01): the plane normal to a helix at its start, and the variable-pitch helix. The helix start is read from the curve itself
# (it is NOT assumed to be the recipe's (10, 0, 0): SolidWorks 2026 started the helix at (0, 0, 10) on the Top plane).
# Round 11 (field, builder .8, SolidWorks 2026): SelectByID2 of a VERTEX at the curve start picked the helix END vertex (same x and z, the
# view ray hits the far one first), so the plane went through (0, 20, 10); and the sweep of W01b/W01f followed only part of the curve (half a
# turn of four; half a turn short on the spiral). Candidates: the start vertex taken from the curve's first edge (IEdge.GetStartVertex),
# with the path selected as the feature (as before), by name, or as every edge segment; the vertex picked by coordinates (old route); the
# END vertex of the last edge; and the helix alone with OriginOnCurve. A plane through the curve END is accepted (a whole number of turns
# has the same tangent there): the profile circle goes where the plane really is. The 3D sketch point candidate made no plane in any run.
# Round 13 (field r1232, builder 2026.11.23.2, SolidWorks 2026): the plane was right in every run (0 rad off the tangent, the start at the sketch
# origin), yet the sweep was short: W01a/d/e 681-683 mm3 of 792 (bbox max Y 18.48-18.61 of 21.0), W01b 98 mm3 (half a turn of four), W01c a 4.9 mm3
# stub at the helix END. Those numbers are what a Ø2 circle at a crossing of the profile plane with the helix gives: a plane through the start
# cuts the helix at every half turn (nine times for four turns, y = 0, 2.5 ... 20 at x ~ 0.08 y), and the Pierce relation between the circle center and
# the helix lets the sketch solver move the center to one of the other crossings (a circle at y = 17.5 sweeps back to the start: 3.5 turns, bbox
# max Y 17.5 + 0.997 = 18.5; the W01c stub is x -1.66..0.18 at y 19-21, the last 1.6 mm before the end). So the first candidates leave the Pierce
# relation out (the plane transform already put the center on the start), then the sweep is made by other routes. origin-on-curve made no plane
# in rounds 10, 11 and 12 (every recipe) and is no longer probed. A candidate is a base plus modifiers joined by '+': no-pierce, featuredata
# (IFeatureManager.CreateDefinition(swFmSweep) + CreateFeature), circular-profile (InsertProtrusionSwept4 with a circular profile on the path alone),
# path-segments, path-by-name.
PLANE_CANDIDATES = ['edge-start-vertex+no-pierce', 'edge-end-vertex+no-pierce', 'edge-start-vertex+no-pierce+featuredata',
                    'edge-start-vertex+no-pierce+circular-profile', 'edge-start-vertex+no-pierce+path-segments',
                    'edge-start-vertex+no-pierce+path-by-name', 'edge-start-vertex', 'curve-start-vertex', 'edge-end-vertex']
PLANE_PROBE_MAX = 20
PLANE_BASES = ('edge-start-vertex', 'edge-end-vertex', 'curve-start-vertex', 'origin-on-curve', '3d-sketch-point')
PLANE_MODIFIERS = ('no-pierce', 'featuredata', 'circular-profile', 'path-segments', 'path-by-name')


def plane_probe(name):
    """(is a plane candidate, base, modifiers) of a probe candidate name: the base before the first plus sign, the modifiers after it."""
    base, _, rest = str(name).partition('+')
    return name in PLANE_CANDIDATES, base, frozenset(rest.split('+')) if rest else frozenset()


# Round 11/12: the two InsertVariablePitchHelix sequences (the first made no feature on SolidWorks 2026; the second is kept as a control).
# Round 13 (field r1232, SolidWorks 2026): both round 11/12 sequences returned True from every call and EndVariablePitchHelix made no feature (the
# newest feature stayed the circle sketch). Those two are dropped (twice the same result). The new candidates vary what the old ones never did:
# the first region given as an ordinary segment without FirstPitchAndDiameter; FirstPitchAndDiameter before InsertVariablePitchHelix; and Helixdef
# HeightAndRevolution with the sketch picked by name and a rebuild before End. Each records every call's return and the selection before End.
VARIABLE_HELIX_CANDIDATES = ['segments-only-height-pitch', 'first-pitch-before-insert', 'height-revolution-rebuild']
# modify-definition-revolution / -height (a constant helix edited with IFeature.ModifyDefinition) were removed: ModifyDefinition crashed
# SolidWorks 2026 for the variable fillet (field run r119), and no candidate may risk that call again.
# Round 11 (P04d/e): every variable-fillet route of the rounds 3-8 ended at ISimpleFilletFeatureData2.AccessSelections ("the object invoked has
# disconnected from its client") on SolidWorks 2026. The first candidate is that old route sequence (the control); the others avoid it:
# FeatureFillet3 without the UniformRadius flag, the newer IFeatureManager.FeatureFillet, a constant fillet edited into a variable one
# (IFeature.GetDefinition / ModifyDefinition, with and without AccessSelections), and feature data built without AccessSelections.
# Round 13 (field r1232): the four round 11 candidates all failed twice (the edge alone selected with mark 1 gives no feature in FeatureFillet3 or
# FeatureFillet; the feature data counts one item, not two end vertices; AccessSelections disconnects). The variable-radius radii array is one radius
# per VERTEX of the filleted edge, so the new candidates select the edge AND its two end vertices before the call: FeatureFillet3 with the vertices at
# mark 1, the newer FeatureFillet the same way, FeatureFillet3 with the vertices at mark 0, and the old IModelDoc2.FeatureFillet3 with the vertices at
# mark 1. None calls ModifyDefinition, AccessSelections or CreateFeature. 'legacy-routes' (the rounds 3-8 routes, which end in AccessSelections) is
# only the fallback of a run without probing.
# Round 14 (field r1233, SolidWorks 2026): the round 13 candidates all failed too (edge plus both end vertices at mark 1 or 0, FeatureFillet3 /
# FeatureFillet / IModelDoc2.FeatureFillet3 with options 193 gave no feature; the feature data held one EDGE item, not vertex items). Documented
# facts used here (FeatureFillet3 help, swFeatureFilletOptions_e from the interop): the variable fillet needs Ftyp 1 and the VarRadiusType option
# bit 4 (never set outside the straight transition so far: the calls ran with 193 = Propagate|AttachEdges|KeepFeatures); UniformRadius 2 must be
# clear; edges are selected at mark 1 and the CONTROL POINT references of PointRadiusArray at mark 256; the constant fillets pass R1 and Nothing
# arrays and work with 195. The new candidates: (1) the edge alone, options with bit 4, R2 = R1; (2) the edge alone with real one-element
# placeholder arrays (Array(0)) instead of Nothing, the shape of a macro recording; (3) the edge at mark 1 and its end vertices as control point
# references at mark 256 with PointRadiusArray = the two radii; (4) CreateDefinition + Initialize(VariableRadius) + Edges, SetRadius on the two
# end VERTICES (ISimpleFilletFeatureData2.SetRadius takes any item), then IFeatureManager.CreateFeature (never tried; not ModifyDefinition, not
# AccessSelections). Every call is guarded and every return is in the probe note.
# Round 15 (field r1234, SolidWorks 2026): the round 14 candidates failed too (the VarRadiusType bit, placeholder arrays, end vertices as control points at
# mark 256, and CreateDefinition(swFmFillet) -> ISimpleFilletFeatureData2 -> SetRadius(vertex) -> CreateFeature, which read back radii 0/0 and then
# disconnected). What the round 15 research found (the help.solidworks.com pages are script-rendered and refuse plain fetches, so this comes from search
# excerpts of the help and from the interop metadata of 32.1.0): (a) the variable-radius interface is IVariableFilletFeatureData2, whose items are
# VERTICES (SetRadius(Vertex), GetRadius2, control points by index) and which has NO Edges setter; it comes from CreateDefinition(swFmVarFillet = 23),
# never tried; ISimpleFilletFeatureData2 (swFmFillet) only has Initialize(VariableRadius) as an afterthought and its one item was an EDGE. (b) The help
# example "Create Curvature Continuous Variable Fillet Feature" calls FeatureFillet3(options, 0.00254, 0.0000001, 0, 1, 0, 0, (radiiArray2),
# (dist2Array2), (conicRhosArray2), (setBackArray2), (pointArray2), (pointDist2Array2), (pointRhoArray2)): R2 is a tiny non-zero value and every array is
# real and parenthesized (passed by value). (c) FeatureFillet3 help: edges at mark 1; the CONTROL POINT references along the edge at mark 256, one per
# radius of PointRadiusArray (not the end vertices; the default control points are at 25/50/75 percent of the edge). (d) The 2012 help example
# "Create Variable-Radius with Control Points Fillet Example" uses the older IFeatureManager.FeatureFillet(Options, R1, Ftyp, OverflowType, Radii,
# SetBackDistances, PointRadiusArray) with control points on the edge ("you must calculate the control points on the selected edge"). The candidates:
# (1) FeatureFillet3 as in (b) on the edge alone; (2) FeatureFillet3 with the edge at mark 1 plus ONE control point (a SelectByID2 on the edge at its
# midpoint, mark 256) and PointRadiusArray = the mid radius; (3) the older FeatureFillet with the same selection; (4) CreateDefinition(swFmVarFillet)
# with the edge selected at mark 1 and the two end vertices given their radii with IVariableFilletFeatureData2.SetRadius, then CreateFeature. No
# ModifyDefinition or AccessSelections; every call is guarded and every return is in the probe note.
VARIABLE_FILLET_CANDIDATES = ['fillet3-help-sized-arrays', 'fillet3-edge-plus-control-point', 'featurefillet-edge-plus-control-point',
                              'createfeature-varfillet-data']
# Field run r119 (builder .9, SolidWorks 2026): constant-then-modify and constant-then-modify-access (a constant fillet edited into a variable one
# with IFeature.ModifyDefinition) died with "the object invoked has disconnected from its clients" and then crashed SolidWorks. Removed.
MATE_CANDIDATES = ['edge-distance-align1', 'edge-distance-align2', 'face-distance-align1', 'face-distance-align2', 'face-distance-flip']


def probe_entry(name, ok, error='', note=''):
    """One results.json probes entry, inside the portal's limits: name 60, error 300 characters (note 300 too)."""
    entry = dict(name=str(name)[:60], ok=bool(ok), error=str(error)[:300])
    if note:
        entry['note'] = str(note)[:300]
    return entry


def probe_candidates(design):
    """Names of the candidate approaches of this recipe, in the order they are tried; [] for an ordinary recipe."""
    for op in design['ops']:
        if op['kind'] == 'app_specific' and op.get('op') == 'helix_spiral' and op['params'].get('defined_by') == 'variable_pitch':
            return VARIABLE_HELIX_CANDIDATES[:PROBE_MAX_CANDIDATES]
        if op['kind'] == 'app_specific' and op.get('op') == 'plane_normal_to_curve':
            return PLANE_CANDIDATES[:PLANE_PROBE_MAX]
        if op['kind'] == 'fillet_variable':
            return VARIABLE_FILLET_CANDIDATES[:PROBE_MAX_CANDIDATES]
        if op['kind'] == 'sheetmetal' and op.get('action') == 'hem':
            return HEM_CANDIDATES[:PROBE_MAX_CANDIDATES]
        if op['kind'] == 'sheetmetal' and op.get('action') == 'flange' and len(op.get('app', {}).get('edges', ())) > 1:
            return CORNER_CANDIDATES[:PROBE_MAX_CANDIDATES]
        constraint = op.get('constraint') or {}
        if (op['kind'] == 'assembly' and constraint.get('type') == 'insert' and constraint.get('offset', 0)
                and 'edge' in constraint['a'] and 'edge' in constraint['b']):
            return MATE_CANDIDATES[:PROBE_MAX_CANDIDATES]
    return []


def multi_edge_lengths(candidate, height, thickness):
    """(profile sketch height, OffsetDistance) of a several-edge flange for a probe candidate; same unit as the arguments."""
    name = candidate or CORNER_CANDIDATES[0]
    return (height - thickness if name in ('length-less-thickness', 'profile-less-thickness') else height,
            height - thickness if name in ('length-less-thickness', 'offset-less-thickness') else height)


# Round 10 (field, 34.4.0, collected-corners-readback): a corner object keeps only the one slot dimension its relief type uses; the other stays 0.
# Round relief: SlotWidth; square: SlotLength; tear: none.
CORNER_SIZE_MEMBER = {0: 'SlotWidth', 1: 'SlotLength'}


def record_mitigation(name, primary_failed=False, always=False):
    # Mitigations log on every revision: SolidWorks 2023 (revision 31, cvl
    # 2026-11-24) hit the same failures they were written for on 2026.
    counts = mitigations.setdefault(name, dict(count=0))
    counts['count'] += 1
    if primary_failed:
        counts['primary_failed'] = counts.get('primary_failed', 0) + 1
        counts.setdefault('fallback_ok', 0)


def mitigation_text():
    entries = []
    for name, counts in mitigations.items():
        entry = name + '=' + str(counts['count'])
        for key in ('primary_failed', 'fallback_ok'):
            if key in counts:
                entry += ',' + key.replace('_', '-') + '=' + str(counts[key])
        entries.append(entry)
    return 'mitigations: ' + (' '.join(entries) or 'none')


def log_mitigations(folder):
    entry = dict(time=time.strftime('%Y-%m-%dT%H:%M:%S%z'), builder=BUILDER_VERSION,
                 recipe=current_identity, step='recipe complete', Erl=0,
                 **{'Err.Number': 0, 'Err.Description': mitigation_text()})
    with (folder / 'FixtureBuilder.log').open('a', encoding='utf-8') as stream:
        stream.write(dump_json(entry) + '\n')


def set_step(label, procedure=''):
    global step
    step = current_identity + ': ' + (procedure + ' ' if procedure else '') + label
    geometric_call = label.startswith(('Create', 'Select', 'MultiSelect', 'InsertSketch', 'Insert3DSketch', 'InsertSheetMetal', 'AddEdges', 'SketchUseEdge')) or label in ('ActiveSketch', 'MultiplyTransform')
    if api_inputs and geometric_call:
        step += ' inputs(mm)=' + api_inputs
    if call_inputs and geometric_call:
        step += ' call(m)=' + call_inputs


def create_entity(sm, method, *args):
    global call_inputs, step
    call_inputs = repr(args)
    set_step(method, 'create_entity')
    previous = sm.AddToDB
    try:
        sm.AddToDB = True
        record_mitigation('addtodb-always')
        call_inputs += ' AddToDB=True previous=' + str(previous)
        set_step(method, 'create_entity')
        return getattr(sm, method)(*args)
    finally:
        # Do not let restoration replace the failing CAD call's diagnostic.
        saved_step = step
        sm.AddToDB = previous
        step = saved_step


class KFactorFailed(Exception):
    """Round 23, kfactor-continue-diagnostic: the K-factor could not be set, the recipe was carried on to the end (nothing saved); the text starts with
    the K-factor error and ends with what the later features did."""


def diagnostic_error(exc):
    if isinstance(exc, KFactorFailed):
        return safe_error(exc)
    return step + ': ' + safe_error(exc)


class NotScripted(Exception):
    pass


class TemplateError(RuntimeError):
    pass


def resolve_template(app, kind):
    override, preference, filename = {
        'part': (TEMPLATE_PART, swDefaultTemplatePart, 'part.prtdot'),
        'assembly': (TEMPLATE_ASSEMBLY, swDefaultTemplateAssembly, 'assem.asmdot'),
        'drawing': (TEMPLATE_DRAWING, swDefaultTemplateDrawing, 'drawing.drwdot'),
    }[kind]
    tried = []

    def existing(path):
        tried.append(str(path))
        return pathlib.Path(path).is_file()

    if override:
        if existing(override):
            return override
    default = app.GetUserPreferenceStringValue(preference)
    if default and existing(default):
        return default
    folders = [p.strip() for p in app.GetUserPreferenceStringValue(swFileLocationsDocumentTemplates).split(';') if p.strip()]
    install = pathlib.Path(app.GetExecutablePath())
    if install.suffix.lower() == '.exe':
        install = install.parent
    language = install / 'lang' / app.GetCurrentLanguage()
    folders += [language, language / 'Tutorial']
    for folder in folders:
        folder = pathlib.Path(folder)
        canonical = folder / filename
        if existing(canonical):
            return str(canonical)
        pattern = '*' + pathlib.Path(filename).suffix
        tried.append(str(folder / pattern))
        for path in sorted(folder.glob(pattern)):
            if path != canonical and existing(path):
                return str(path)
    raise TemplateError(kind.capitalize() + ' template unavailable. Paths tried: ' + '; '.join(tried))


def xyz(p):
    return tuple(float(x) * MM for x in (list(p) + [0, 0, 0])[:3])


def check(value, message):
    if value is None or value is False:
        raise RuntimeError(message)
    return value


def axis(value):
    sign = -1 if value.startswith('-') else 1
    return tuple(sign if c == value[-1] else 0 for c in 'XYZ')


def opposite_axis(value):
    """'X' -> '-X', '-X' -> 'X': the same world axis the other way."""
    return value[1:] if value.startswith('-') else '-' + value


def plane_parameters(plane):
    if isinstance(plane, str):
        return plane, 0
    if 'base' in plane:
        return plane['base'], plane.get('offset', 0)
    normal = plane.get('normal')
    if normal not in ('X', 'Y', 'Z'):
        raise NotScripted('only axis-aligned reference planes are implemented')
    origin = plane.get('origin', [0, 0, 0])
    return {'X':'YZ', 'Y':'XZ', 'Z':'XY'}[normal], origin['XYZ'.index(normal)]


# Sketch (x, y) of a model point on a default plane or a plane offset from it:
# XY = Front (sketch x=X, y=Y), XZ = Top (x=X, y=-Z), YZ = Right (x=-Z, y=Y).
# Sketch z is 0: recipe points lie on their sketch plane.
PLANE_MAP = {'XY': ((0, 1), (1, 1)), 'XZ': ((0, 1), (2, -1)), 'YZ': ((2, -1), (1, 1))}


def plane_map(plane, model):
    return tuple(model[index] * sign + 0.0 for index, sign in PLANE_MAP[plane]) + (0.0,)


def matrix_usable(m):
    """IMathTransform.ArrayData: rotation 0-8, translation 9-11, scale 12."""
    if m is None or len(m) < 13 or not all(math.isfinite(v) for v in m[:13]):
        return False
    rows = [m[0:3], m[3:6], m[6:9]]
    for i in range(3):
        for j in range(3):
            dot = sum(a*b for a, b in zip(rows[i], rows[j]))
            if abs(dot - (1 if i == j else 0)) > 1e-6:
                return False
    return abs(m[12]) > 1e-9


def matrix_point(m, p):
    """Row-vector convention: local = (p x R) * scale + translation."""
    return tuple((p[0]*m[j] + p[1]*m[3+j] + p[2]*m[6+j]) * m[12] + m[9+j] for j in range(3))


def matrix_inverse_point(m, local):
    """Round 13: the model point of a sketch point, the inverse of matrix_point (the rotation is orthonormal)."""
    shifted = [(local[j] - m[9+j]) / m[12] for j in range(3)]
    return tuple(sum(shifted[j] * m[3*i+j] for j in range(3)) for i in range(3))


def mm_list(values):
    """Compact millimeters for a probe note: 5 significant digits, no negative zero."""
    return ','.join('%.5g' % (0.0 if abs(v) < 1e-9 else v) for v in values)


def unit_list(values):
    return ','.join('%.4g' % (0.0 if abs(v) < 1e-9 else v) for v in values)


def arc_middle(ent):
    if 'through' in ent:
        return ent['through']
    if not all(k in ent for k in ('a', 'b', 'c', 'r')):
        raise NotScripted('arc needs endpoints and through-point or centre/radius')
    a, b, c = ent['a'], ent['b'], ent['c']
    u = [a[i]-c[i] for i in range(3)]
    v = [b[i]-c[i] for i in range(3)]
    mid = [u[i]+v[i] for i in range(3)]
    length = math.sqrt(sum(x*x for x in mid))
    if length < TOL:
        raise NotScripted('semicircular arc requires a through-point')
    return [c[i]+mid[i]*ent['r']/length for i in range(3)]


HELIX_DEFINED = {'pitch_revolution': swHelixDefinedBy_PitchAndRevolution, 'height_revolution': swHelixDefinedBy_HeightAndRevolution,
                 'height_pitch': swHelixDefinedBy_HeightAndPitch}
HELIX_KEYS = {'name', 'sketch', 'kind', 'defined_by', 'pitch', 'revolutions', 'height', 'start_angle', 'direction', 'reverse', 'axis',
              'taper', 'taper_angle', 'regions'}


def helix_plan(p):
    """Everything InsertHelix or the variable-pitch calls need (meters, radians), and what the definition must read back as.

    The recipe's numbers are millimeters, degrees and revolutions. Anything this adapter cannot build faithfully is NotScripted."""
    unknown = sorted(set(p) - HELIX_KEYS)
    if unknown:
        raise NotScripted('helix_spiral: unsupported parameter ' + ', '.join(unknown))
    kind, defined = p.get('kind'), p.get('defined_by')
    if kind not in ('helix', 'spiral'):
        raise NotScripted('helix_spiral: kind must be helix or spiral, got ' + repr(kind))
    if p.get('direction') not in ('clockwise', 'counterclockwise'):
        raise NotScripted('helix_spiral: direction must be clockwise or counterclockwise, got ' + repr(p.get('direction')))
    number = lambda key: float(p[key]) if isinstance(p.get(key), (int, float)) and not isinstance(p.get(key), bool) else None
    plan = dict(kind=kind, reverse=bool(p.get('reverse', False)), clockwise=p['direction'] == 'clockwise',
                start=math.radians(number('start_angle') or 0.0), tapered=False, outward=False, taper=0.0,
                height=0.0, pitch=0.0, revolutions=0.0, regions=[], expect={})
    if kind == 'spiral':
        if defined != 'pitch_revolution' or p.get('taper_angle') is not None or p.get('taper') is not None:
            raise NotScripted('helix_spiral: a spiral is defined by pitch and revolution, without taper')
        if not (number('pitch') or 0) > 0 or not (number('revolutions') or 0) > 0:
            raise NotScripted('helix_spiral: a spiral needs a positive pitch and revolutions')
        plan.update(defined=swHelixDefinedBy_Spiral, pitch=number('pitch')*MM, revolutions=number('revolutions'))
        plan['expect'] = dict(Pitch=plan['pitch'], Revolution=plan['revolutions'])
        return plan
    if defined == 'variable_pitch':
        regions = p.get('regions')
        if p.get('taper_angle') is not None or p.get('taper') is not None:
            raise NotScripted('helix_spiral: a variable-pitch helix with taper is not implemented')
        if not isinstance(regions, list) or len(regions) < 2 or any(
                not isinstance(r, dict) or any(not isinstance(r.get(k), (int, float)) or isinstance(r.get(k), bool) for k in ('revolutions', 'pitch', 'diameter'))
                for r in regions):
            raise NotScripted('helix_spiral: variable pitch needs at least two regions with revolutions, pitch and diameter')
        revolutions = [float(r['revolutions']) for r in regions]
        if number('revolutions') not in (None, revolutions[-1]):
            raise NotScripted('helix_spiral: variable pitch revolutions must equal the last region revolutions')
        if revolutions[0] != 0 or any(b <= a for a, b in zip(revolutions, revolutions[1:])) \
                or any(float(r['pitch']) <= 0 or float(r['diameter']) <= 0 for r in regions):
            raise NotScripted('helix_spiral: variable-pitch regions must start at revolutions 0, rise, and have positive pitch and diameter')
        # Defined by pitch and revolution: each later region's "Height" argument carries its revolutions.
        plan.update(defined=swHelixDefinedBy_PitchAndRevolution, revolutions=revolutions[-1],
                    regions=[(float(r['revolutions']), float(r['pitch'])*MM, float(r['diameter'])*MM) for r in regions])
        return plan
    if defined not in HELIX_DEFINED:
        raise NotScripted('helix_spiral: defined_by ' + repr(defined) + ' is not implemented')
    height, pitch, revolutions = number('height'), number('pitch'), number('revolutions')
    if defined == 'pitch_revolution':
        needed = pitch, revolutions
    elif defined == 'height_revolution':
        needed = height, revolutions
    else:
        needed = height, pitch
    if any(v is None or v <= 0 for v in needed):
        raise NotScripted('helix_spiral: ' + defined + ' needs positive ' + ' and '.join(
            {'pitch_revolution': ('pitch', 'revolutions'), 'height_revolution': ('height', 'revolutions'), 'height_pitch': ('height', 'pitch')}[defined]))
    if defined == 'pitch_revolution':
        height = pitch*revolutions
    elif defined == 'height_revolution':
        pitch = height/revolutions
    else:
        revolutions = height/pitch
    plan.update(defined=HELIX_DEFINED[defined], height=height*MM, pitch=pitch*MM, revolutions=revolutions)
    plan['expect'] = dict(Height=plan['height'], Pitch=plan['pitch'], Revolution=revolutions)
    if p.get('taper_angle') is not None or p.get('taper') is not None:
        angle = number('taper_angle')
        if p.get('taper') not in ('outward', 'inward') or angle is None or not 0 < angle < 90:
            raise NotScripted('helix_spiral: taper needs taper outward or inward and a taper_angle between 0 and 90 degrees')
        plan.update(tapered=True, outward=p['taper'] == 'outward', taper=math.radians(angle))
    return plan


def api_interface(obj, name):
    """Query the documented COM interface using the installed type library's IID."""
    import pythoncom
    from win32com.client import dynamic
    library, _ = obj._oleobj_.GetTypeInfo().GetContainingTypeLib()
    # Some libraries name the dispatch interface IPartDoc; others use PartDoc.
    for candidate in ('I' + name, name):
        for index in range(library.GetTypeInfoCount()):
            if library.GetDocumentation(index)[0] != candidate:
                continue
            attributes = library.GetTypeInfo(index).GetTypeAttr()
            if attributes.typekind == 4:  # TKIND_DISPATCH: an Automation interface, not a coclass CLSID
                return dynamic.Dispatch(obj._oleobj_.QueryInterface(attributes[0], pythoncom.IID_IDispatch))
    raise RuntimeError('SolidWorks interface unavailable: ' + name)


def cylinder_radial(entity, point):
    """The unit radial direction of a cylindrical face at a point on it, or None for any other face.

    ISurface.IsCylinder / ISurface.CylinderParams (origin xyz, axis xyz, radius). A cylinder's
    IFace2.Normal is not a single vector, so a cylindrical selector is matched by this instead."""
    surface = entity.GetSurface()
    if surface is None or not surface.IsCylinder():
        return None
    params = surface.CylinderParams
    if not params or len(params) < 7:
        return None
    origin, direction = params[0:3], params[3:6]
    length = math.sqrt(sum(c*c for c in direction))
    if length == 0:
        return None
    unit = [c/length for c in direction]
    offset = [p - o for p, o in zip(point, origin)]
    along = sum(a*b for a, b in zip(offset, unit))
    radial = [o - along*u for o, u in zip(offset, unit)]
    size = math.sqrt(sum(c*c for c in radial))
    return [c/size for c in radial] if size > 1e-9 else None


def resolve(doc, selector, cylindrical=False):
    """Search actual body topology; names, selection IDs and traversal order are irrelevant.

    cylindrical=True (a tangent mate's cylinder) matches cylindrical faces only, by the radial
    direction at the point, and ignores the sense of the face: ABS(dot) = 1."""
    hits = []
    part = api_interface(doc, 'PartDoc')
    for body in part.GetBodies2(0, False) or ():
        if 'face' in selector and cylindrical:
            query = selector['face']
            point = xyz(query['contains'])
            desired = axis(query['normal'])
            for entity in body.GetFaces() or ():
                close = entity.GetClosestPointOn(*point)
                if not close or math.dist(close[:3], point) > TOL:
                    continue
                radial = cylinder_radial(entity, point)
                if radial and abs(sum(a*b for a, b in zip(radial, desired))) >= 1 - 1e-6:
                    hits.append(entity)
        elif 'face' in selector:
            query = selector['face']
            point = xyz(query['contains'])
            desired = axis(query['normal'])
            for entity in body.GetFaces() or ():
                close = entity.GetClosestPointOn(*point)
                normal = entity.Normal
                if close and normal and math.dist(close[:3], point) <= TOL and math.dist(normal, desired) <= 1e-6:
                    hits.append(entity)
        elif 'edge' in selector:
            query = selector['edge']
            point = xyz(query['through'])
            desired = query.get('tangent') or axis(query['dir'])
            for entity in body.GetEdges() or ():
                close = entity.GetClosestPointOn(*point)
                if not close or math.dist(close[:3], point) > TOL:
                    continue
                curve = entity.GetCurve()
                tangent = curve.Evaluate2(close[3], 1)[3:6]
                length = math.sqrt(sum(t*t for t in tangent))
                if length and abs(sum(a*b for a, b in zip(tangent, desired)) / length) >= 1 - 1e-6:
                    hits.append(entity)
        elif 'vertex' in selector:
            point = xyz(selector['vertex'])
            seen = set()
            for edge in body.GetEdges() or ():
                for entity in (edge.GetStartVertex(), edge.GetEndVertex()):
                    if entity is not None and tuple(entity.GetPoint()) not in seen:
                        seen.add(tuple(entity.GetPoint()))
                        if math.dist(entity.GetPoint(), point) <= TOL:
                            hits.append(entity)
    if len(hits) != 1:
        raise RuntimeError('geometric selector matched %d entities%s' % (len(hits), ' (cylindrical faces only)' if cylindrical else ''))
    return hits[0]


def select(doc, entity, append=False, mark=0, topology=True, view=None):
    global call_inputs
    if topology:
        entity = api_interface(entity, 'Entity')
    data = doc.SelectionManager.CreateSelectData()
    data.Mark = mark
    if view is not None:
        # An edge of a drawing view is selected in that view (ISelectData.View).
        data.View = view
    modern = topology
    # The count before Select4 is the baseline for every later check: round 3
    # measured it after a Select4 that returned False but had selected anyway.
    before = doc.SelectionManager.GetSelectedObjectCount2(-1) if modern else 0
    try:
        selected = entity.Select4(append, data)
    except Exception:
        if not modern:
            raise
        selected = False
    after_select4 = before
    if not selected and modern:
        after_select4 = doc.SelectionManager.GetSelectedObjectCount2(-1)
        call_inputs += ' select4=False selected-before=%d after-select4=%d' % (before, after_select4)
        if select4_grew(append, before, after_select4):
            # Round 3 (revision 34.4.0): Select4 returned False but the entity was
            # selected; a MultiSelect2 fallback then selected it a second time.
            record_mitigation('select4-false-but-selected', primary_failed=True)
            mitigations['select4-false-but-selected']['fallback_ok'] += 1
            selected = True
    if not selected and modern:
        import pythoncom
        from win32com.client import VARIANT
        record_mitigation('select4->multiselect2', primary_failed=True)
        selected = doc.Extension.MultiSelect2(VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_DISPATCH, (entity,)), append, data) == 1
        if not selected and append:
            selected = append_count_confirms(doc, before, after_select4)
        if selected:
            mitigations['select4->multiselect2']['fallback_ok'] += 1
    check(selected, 'entity selection failed: append=%s mark=%s' % (append, mark))


def select4_grew(append, before, after):
    """Did a Select4 that returned False select the entity anyway?

    Appending: the selection grew by exactly one. Replacing: only from an empty
    selection to exactly one; otherwise the count cannot tell, so fall back."""
    return after == before + 1 if append else (before == 0 and after == 1)


def append_count_confirms(doc, before, after_select4=None):
    """An appending MultiSelect2 may report the whole selection count, not 1.

    Field evidence (revision 34.4.0): the first entity (append=False) returned 1,
    every appended second entity failed the "== 1" test. Accept it when the
    selection grew by exactly the one entity since before Select4."""
    global call_inputs
    record_mitigation('multiselect2-append-count', primary_failed=True)
    after = doc.SelectionManager.GetSelectedObjectCount2(-1)
    call_inputs += ' selected-before=%d after-select4=%s after=%d' % (before, '-' if after_select4 is None else after_select4, after)
    set_step('MultiSelect2', 'append_count_confirms')
    if after != before + 1:
        return False
    mitigations['multiselect2-append-count']['fallback_ok'] += 1
    return True


def selection_summary(doc):
    """What the feature call saw, for a feature API that returns nothing."""
    global step
    saved = step
    manager = doc.SelectionManager
    summary = ' (selected=%d mark0=%d mark1=%d)' % tuple(manager.GetSelectedObjectCount2(m) for m in (-1, 0, 1))
    step = saved
    return summary


def selection_detail(doc):
    """Every selected object as a type letter and its mark (E edge, V vertex, S sketch, R ref curve, ? other), for the probe notes."""
    letters = {1: 'E', 3: 'V', 9: 'S', 23: 'R', 22: 'F', 2: 'A'}
    try:
        manager = doc.SelectionManager
        count = manager.GetSelectedObjectCount2(-1)
        shown = []
        for i in range(1, min(count, 6) + 1):
            shown.append('%s%d' % (letters.get(manager.GetSelectedObjectType3(i, -1), '?'), manager.GetSelectedObjectMark(i)))
        return 'sel=%d:%s' % (count, ','.join(shown))
    except Exception as exc:
        return 'sel=?%s' % type(exc).__name__


def vertex_text(vertex):
    """A vertex as (x,y,z) in millimeters, for probe notes."""
    try:
        return '(%s)mm' % ','.join('%.1f' % (float(v) * 1000.0) for v in vertex.GetPoint()[:3])
    except Exception as exc:
        return '?' + type(exc).__name__


def item_kind(item):
    """V when the object has a point (a vertex), E when it has a curve (an edge), else ?."""
    for method, letter in (('GetPoint', 'V'), ('GetCurve', 'E')):
        try:
            getattr(item, method)()
            return letter
        except Exception:
            pass
    return '?'


def newest_feature(doc):
    """The newest feature. A sheet-metal part keeps Flat-Pattern last in the
    tree and inserts new features above it, so skip it."""
    feature = doc.FeatureByPositionReverse(0)
    if feature is not None and feature.GetTypeName2() == 'FlatPattern':
        feature = doc.FeatureByPositionReverse(1)
    return feature


def newest_of_type(doc, wanted):
    """The last feature of this type in the tree. In an assembly the Mates folder (MateGroup) is always last, so the newest
    feature is never a plane just inserted (field 2026.11.25.1, A20: the mirror was handed the Mates folder as its plane)."""
    feature, found = doc.FirstFeature(), None
    while feature is not None:
        if feature.GetTypeName2() == wanted:
            found = feature
        feature = feature.GetNextFeature()
    return found


def find_feature(doc, wanted):
    feature = doc.FirstFeature()
    while feature is not None:
        if feature.GetTypeName2() == wanted:
            return feature
        feature = feature.GetNextFeature()
    return None


def solid_bodies(doc):
    bodies = list(api_interface(doc, 'PartDoc').GetBodies2(swSolidBody, False) or ())
    if not bodies:
        raise RuntimeError('no solid body to check')
    return bodies


LAST_VOLUME = {}


def accurate_volume(doc):
    """mm3, or 0.0 when the route gave nothing. Round 15: IModelDocExtension.CreateMassProperty2() -> IMassProperty2 with AccuracyLevel
    set to the maximum (swMassPropertyAccuracyLevel_Higher = 2; Lower 0, Medium 1) and UseSystemUnits True (Volume in m3). Never fatal.
    https://help.solidworks.com/2025/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IMassProperty2.html"""
    try:
        properties = doc.Extension.CreateMassProperty2()
        if properties is None:
            return 0.0
        properties.UseSystemUnits = True
        properties.AccuracyLevel = 2
        try:
            properties.IncludeHiddenBodiesOrComponents = True  # the body sum counts hidden solid bodies too
        except Exception:
            pass
        properties.Recalculate()
        volume = float(properties.Volume) * 1e9
        return volume if volume > 0 else 0.0
    except Exception as exc:
        LAST_VOLUME['failure'] = safe_error(exc)
        return 0.0


def measured_volume(doc):
    """mm3. The most accurate route first: IMassProperty2 at the highest accuracy level; failing that, IBody2.GetMassProperties
    (index 3 is the volume, m3, of a solid body) summed over the solid bodies. The route and both values go to LAST_VOLUME."""
    body_sum = sum(float(body.GetMassProperties(1.0)[3]) for body in solid_bodies(doc)) * 1e9
    LAST_VOLUME.clear()
    accurate = accurate_volume(doc)
    route = 'IMassProperty2.AccuracyLevel=2' if accurate > 0 else 'body-sum'
    LAST_VOLUME.update(route=route, value=accurate if accurate > 0 else body_sum, body_sum=body_sum)
    return LAST_VOLUME['value']


def volume_log_text():
    """The run-log line of the last volume measurement."""
    if not LAST_VOLUME:
        return None
    text = 'volume route=%s value=%.6f body-sum=%.6f' % (LAST_VOLUME['route'], LAST_VOLUME['value'], LAST_VOLUME['body_sum'])
    return text + (' (accurate route failed: %s)' % LAST_VOLUME['failure'] if LAST_VOLUME.get('failure') else '')


def measured_center(doc):
    """mm. Volume-weighted center of mass (x, y, z) of all solid bodies: IBody2.GetMassProperties indexes 0-2 are the center (m), 3 the volume."""
    total, weighted = 0.0, [0.0, 0.0, 0.0]
    for body in solid_bodies(doc):
        properties = body.GetMassProperties(1.0)
        volume = float(properties[3])
        total += volume
        for i in range(3):
            weighted[i] += float(properties[i]) * volume
    if total <= 0:
        raise RuntimeError('no volume to take a center of mass of')
    return tuple(w / total * 1000 for w in weighted)


def hem_side_verdict(axis_index, hem_sign, flange_outer, thickness, volume_before, volume_after, com_before, com_after):
    """(ok, text). Which side of the flange the hem's material lies on, from the center of mass before and after.

    The whole body's center moves the same way for either side (the hem is far from the body's centre, so its material pulls the
    centre toward the flange whichever way it folds). The added material's own centroid, (V1*C1 - V0*C0) / (V1 - V0), is compared with
    the flange's mid-plane along the flange normal instead: a hem folded toward +axis lies above it, toward -axis below it."""
    added = volume_after - volume_before
    label = 'XYZ'[axis_index]
    numbers = 'COM (%.4f, %.4f, %.4f) -> (%.4f, %.4f, %.4f) mm, added volume %.4f mm3' % (com_before + com_after + (added,))
    if added < 1e-3:
        return False, 'the hem added no material (%s)' % numbers
    centroid = (volume_after * com_after[axis_index] - volume_before * com_before[axis_index]) / added
    middle = flange_outer - thickness / 2
    delta = centroid - middle
    text = '%s; added material centroid %s=%.4f vs flange mid-plane %.4f (%+.4f), recipe side %s' % (
        numbers, label, centroid, middle, delta, '+' if hem_sign > 0 else '-')
    return delta * hem_sign > 1e-3, text


def measured_extreme(doc, axis_index, sign):
    """mm. The bodies' exact extreme along +/- a world axis (IBody2.GetExtremePoint)."""
    import pythoncom
    from win32com.client import VARIANT
    best = None
    for body in solid_bodies(doc):
        direction = [0.0, 0.0, 0.0]
        direction[axis_index] = float(sign)
        out = [VARIANT(pythoncom.VT_BYREF | pythoncom.VT_R8, 0.0) for _ in range(3)]
        if not body.GetExtremePoint(*direction, *out):
            raise RuntimeError('GetExtremePoint found no point along %s%s' % ('+' if sign > 0 else '-', 'XYZ'[axis_index]))
        value = float(out[axis_index].value) * 1000
        if best is None or value*sign > best*sign:
            best = value
    return best


def sheet_metal_data(doc):
    feature = check(find_feature(doc, 'SheetMetal'), 'no Sheet-Metal feature in the part')
    return check(feature.GetDefinition(), 'Sheet-Metal feature data unavailable')


def flange_bend_override(doc):
    """(radius mm or None, K-factor or None) of the first Edge-Flange that has its own bend radius / bend allowance
    (UseDefaultBendRadius / UseDefaultBendAllowance False), read from the built part; the portal reads the flange's values
    the same way, so the check does too (S02j). (None, None) when every flange uses the Sheet-Metal defaults."""
    feature = find_feature(doc, 'EdgeFlange')
    data = None if feature is None else feature.GetDefinition()
    if data is None:
        return None, None
    radius = None if data.UseDefaultBendRadius else float(data.BendRadius) * 1000
    allowance = None if data.UseDefaultBendAllowance else data.GetCustomBendAllowance()
    return radius, allowance


def verify_expect(doc, expect):
    """Fail the recipe unless the built part matches expect.json; return what was measured."""
    failures, report = [], []
    if 'volume' in expect:
        measured, expected = measured_volume(doc), float(expect['volume'])
        tolerance = max(0.05, 1e-4*abs(expected))
        report.append('volume=%.4f' % measured)
        if abs(measured - expected) > tolerance:
            failures.append('volume %.4f mm3, expected %.2f (tolerance %.3g)' % (measured, expected, tolerance))
    if 'bbox' in expect:
        for side, sign in ((0, -1), (1, 1)):
            for axis_index in range(3):
                expected = expect['bbox'][side][axis_index]
                if expected is None:
                    continue
                measured = measured_extreme(doc, axis_index, sign)
                label = ('min ' if sign < 0 else 'max ') + 'XYZ'[axis_index]
                report.append('%s=%.4f' % (label.replace(' ', ''), measured))
                if abs(measured - expected) > 0.01:
                    failures.append('bbox %s %.4f mm, expected %g' % (label, measured, expected))
    if 'size' in expect:
        for axis_index, expected in enumerate(expect['size']):
            if expected is None:
                continue
            measured = measured_extreme(doc, axis_index, 1) - measured_extreme(doc, axis_index, -1)
            report.append('size%s=%.4f' % ('XYZ'[axis_index], measured))
            if abs(measured - expected) > 0.01:
                failures.append('size %s %.4f mm, expected %g' % ('XYZ'[axis_index], measured, expected))
    if 'solidworks_sheet' in expect:
        data = sheet_metal_data(doc)
        for key, expected in sorted(expect['solidworks_sheet'].items()):
            if key == 'thickness':
                measured = float(data.Thickness) * 1000
            elif key == 'bend_radius':
                flange_radius, _ = flange_bend_override(doc)
                measured = float(data.BendRadius) * 1000 if flange_radius is None else flange_radius
            elif key == 'k_factor':
                _, flange_allowance = flange_bend_override(doc)
                allowance = flange_allowance or check(data.GetCustomBendAllowance(), 'Sheet-Metal bend allowance unavailable')
                if allowance.Type != swBendAllowanceKFactor:
                    failures.append('bend allowance type %s, expected K-factor (%d)' % (allowance.Type, swBendAllowanceKFactor))
                measured = float(allowance.KFactor)
            else:
                continue
            report.append('%s=%.6g' % (key, measured))
            if abs(measured - expected) > 1e-4:
                failures.append('sheet %s %.6g, expected %g' % (key, measured, expected))
    if failures:
        raise RuntimeError('result differs from expect.json: ' + '; '.join(failures))
    return ' '.join(report)


# Round 21: the ways a dragged part of a flexible subassembly is found in the top assembly (SolidWorksFixtureBuilder.find_children, FindChild).
CHILD_ROUTES = ('GetChildren of the instance from the build', 'GetChildren of the top-level instance found again by name',
                'GetComponentByName with the path form', "the top assembly's component tree")


def log_line(folder, label, text):
    entry = dict(time=time.strftime('%Y-%m-%dT%H:%M:%S%z'), builder=BUILDER_VERSION, recipe=current_identity,
                 step=label, Erl=0, **{'Err.Number': 0, 'Err.Description': scrub_text(text)})
    with (folder / 'FixtureBuilder.log').open('a', encoding='utf-8') as stream:
        stream.write(dump_json(entry) + '\n')


def finish_message(rows, zip_path, zip_made=True, folder=None):
    """The outcome and the next step, in plain words. If the zip could not be made, the person is told to zip the folder by hand."""
    def count(status):
        return sum(1 for row in rows if row['status'] == status)
    earlier = count('skipped_built')
    counts = ('%d recipe%s: %d built, %d failed, %d not scripted%s (details in FixtureBuilder.log).'
              % (len(rows), '' if len(rows) == 1 else 's', count('ok'), count('failed'), count('not_scripted'),
                 ', %d already built in an earlier run' % earlier if earlier else ''))
    counts += emptied_line()
    if sweep_failed:
        return counts + '\nThe zip was not made because the output folder could not be checked; nothing was sent.'
    if zip_made:
        return counts + '\nNext: send this zip to Dutchy in a Discord direct message:\n' + str(zip_path)
    return (counts + '\nThe zip could not be made (the reason is in FixtureBuilder.log and %s-zip-error.txt).\n'
            'Next: right-click this folder, choose Send to > Compressed (zipped) folder, and send that zip to Dutchy in a Discord direct message:\n%s'
            % (folder, folder))


def emptied_line():
    """'' unless the sweep had to empty or delete a text file it could not clean: then the volunteer is told the zip is incomplete."""
    if not emptied_files:
        return ''
    return '\n%d file(s) could not be cleaned and were emptied: %s' % (len(emptied_files), ', '.join(emptied_files))


def zip_ready(archive):
    """The zip exists and holds something (an empty zip is 22 bytes)."""
    try:
        return pathlib.Path(archive).is_file() and pathlib.Path(archive).stat().st_size > 22
    except OSError:
        return False


def make_zip(app, folder, results, archive):
    """The run's zip, checked by looking for the file. An old zip or error file of the same name (a manual Send to, an earlier run) is deleted first and
    before every attempt, so it never counts and is never shown; an attempt that fails part way deletes its partial zip. A second try after closing
    every document (zip-verify-retry, its error text kept in <folder>-zip-error.txt), then a stored (uncompressed) zip (zip-shell-application, the
    macro's Shell.Application route). Counted in a `mitigations:` line of its own (the recipes' lines are written before the zip). Never raises."""
    # Only this run's successful files; stale or failed partial files never enter the zip.
    names = list(dict.fromkeys(['results.json'] + [n for r in results for n in r['files']]))
    if (folder / 'FixtureBuilder.log').exists():
        names.append('FixtureBuilder.log')
    error_file = folder.parent / (folder.name + '-zip-error.txt')
    counts = {}

    def count(name, primary_failed=False, ok=False):
        entry = counts.setdefault(name, dict(count=0, primary_failed=0, fallback_ok=0))
        entry['count'] += 0 if ok else 1
        entry['primary_failed'] += 1 if primary_failed else 0
        entry['fallback_ok'] += 1 if ok else 0

    def remove_old():
        for old in (archive, error_file):
            try:
                pathlib.Path(old).unlink()
            except OSError:
                pass

    def attempt(method):
        remove_old()
        try:
            with zipfile.ZipFile(archive, 'w', method) as bundle:
                for name in names:
                    bundle.write(folder / name, folder.name + '/' + name)
        except Exception as exc:
            try:
                pathlib.Path(archive).unlink()          # a partial zip (results.json first) is not a zip
            except OSError:
                pass
            try:
                error_file.write_text(safe_error(exc), encoding='ascii', errors='replace')
            except Exception:
                pass
            return False
        return zip_ready(archive)

    def error_head():
        try:
            return scrub_text(' '.join(error_file.read_text(encoding='ascii', errors='replace').split()))[:300] or 'no error text'
        except Exception:
            return 'no error text'

    def finish(made):
        if counts:
            log_line(folder, 'zip', 'mitigations: ' + ' '.join('%s=%d,primary-failed=%d,fallback-ok=%d' % (n, c['count'], c['primary_failed'], c['fallback_ok'])
                                                                 for n, c in counts.items()))
        return made

    remove_old()
    if attempt(zipfile.ZIP_DEFLATED):
        return True
    log_line(folder, 'zip', 'zip: no zip was written; ' + error_head())
    count('zip-verify-retry', primary_failed=True)
    try:
        app.CloseAllDocuments(True)
    except Exception:
        pass
    if attempt(zipfile.ZIP_DEFLATED):
        count('zip-verify-retry', ok=True)
        log_line(folder, 'zip', 'zip-verify-retry: the second attempt wrote the zip')
        return finish(True)
    log_line(folder, 'zip', 'zip-verify-retry: still no zip; ' + error_head())
    count('zip-shell-application', primary_failed=True)
    if attempt(zipfile.ZIP_STORED):
        count('zip-shell-application', ok=True)
        log_line(folder, 'zip', 'zip-shell-application: the stored zip was written')
        return finish(True)
    log_line(folder, 'zip', 'zip-shell-application: no zip either; the folder is complete, the person zips it by hand')
    return finish(False)


def unattended():
    """No person is watching: FIXTURE_UNATTENDED=1, or output that is not a console."""
    if os.environ.get('FIXTURE_UNATTENDED', '').strip() == '1':
        return True
    try:
        return not sys.stdout.isatty()
    except Exception:
        return True


def reveal_file(path):
    """Select the file in Explorer. Never raises, never waits."""
    try:
        import subprocess
        subprocess.Popen(['explorer', '/select,' + str(path)])
    except Exception:
        pass


def operation(op):
    return op.get('operation', op.get('op_type', op.get('boolean', op.get('op', 'new'))))


# D10a to D19a are the companion drawings: FixtureDrawings.bas (the optional drawings package) makes them from the parts of a builder run.
# The builder lists them as not scripted with this reason and never tries them.
DRAWINGS_PACKAGE_IDS = frozenset('D%da' % n for n in range(10, 20))
DRAWINGS_PACKAGE_REASON = 'made by the drawings package (FixtureDrawings.bas)'


def preflight(design):
    if design.get('id') in DRAWINGS_PACKAGE_IDS:
        raise NotScripted(DRAWINGS_PACKAGE_REASON)
    if not design['scripted']:
        raise NotScripted(design['why_not'] or 'recipe marked not scripted')
    for position, op in enumerate(design['ops']):
        kind = op['kind']
        if kind == 'sheetmetal':
            sheetmetal_preflight(op, design['ops'][:position])
        if kind == 'drawing':
            drawing_preflight(op, design)
        if kind not in SUPPORTED:
            reason = {'thread': 'thread: thread-profile library and cosmetic thread callout adapter are not implemented',
                      'assembly': 'assembly: component document loading, scoped topology and mate solver adapter are not implemented'}
            raise NotScripted(reason.get(kind, kind + ': SolidWorks 2018 adapter is not implemented'))
        def inspect(value):
            if isinstance(value, dict):
                if ('edge' in value or 'face' in value) and ('body' in value or ('component' in value and kind != 'assembly')):
                    raise NotScripted('scoped geometric selectors are not implemented')
                if 'edge' in value and 'tangent' in value['edge'] and kind != 'assembly':
                    raise NotScripted('nonaxial edge tangent selectors are not implemented')
                for item in value.values():
                    inspect(item)
            elif isinstance(value, list):
                for item in value:
                    inspect(item)
        inspect(op)
        if kind == 'assembly':
            if 'subassembly' in op:
                sub = op['subassembly']
                if not re.fullmatch(r'[A-Za-z0-9_-]+', str(sub.get('file', ''))) or not sub.get('ops'):
                    raise NotScripted('assembly subassembly: needs a plain file name and its own ops')
                for inner in sub['ops']:
                    if inner.get('kind') != 'assembly' or not any(k in inner for k in ('insert', 'subassembly', 'component', 'constraint')):
                        raise NotScripted('assembly subassembly: only component inserts, grounding and mates are implemented inside one')
                    if 'subassembly' in inner:
                        raise NotScripted('assembly subassembly: a subassembly is built by its own top-level op, not inside another')
                    preflight(dict(design, ops=[inner]))
            elif 'insert' in op:
                insertion = op['insert']
                if 'recipe' not in insertion and 'assembly' not in insertion:
                    raise NotScripted('assembly insert: only packaged recipe components are implemented')
                # external says every placed part is a file link (true of SolidWorks): the read-back confirms it. config names the
                # configuration the component references (A26).
                if insertion.get('config') is not None and not re.fullmatch(r'[A-Za-z0-9 _-]+', str(insertion['config'])):
                    raise NotScripted('assembly insert: a configuration name is letters, digits, space, _ and -')
                position = insertion.get('at', 'default')
                if isinstance(position, str) and position not in ('default', 'off_to_side_default'):
                    raise NotScripted('assembly insert: unsupported component placement')
                if any(t.get('axis') not in ('X', 'Y', 'Z') or not isinstance(t.get('deg'), (int, float)) for t in insertion.get('turn', [])):
                    raise NotScripted('assembly insert: a turn needs a world axis X, Y or Z and an angle in degrees')
            elif 'mate' in op and 'suppressed' in op:
                pass
            elif 'mirror' in op:
                mirror = op['mirror']
                if mirror.get('mode', 'instance') not in ('instance', 'new_part') or mirror.get('plane', {}).get('normal') not in ('X', 'Y', 'Z') \
                        or not isinstance(mirror['plane'].get('offset'), (int, float)):
                    raise NotScripted('assembly mirror: the plane is a world axis normal and an offset, the mode instance or new_part')
                if 'corner' not in mirror:
                    raise NotScripted('assembly mirror: only the part P04a has a rounded corner to check the mirror by')
                if mirror.get('mode') == 'new_part' and not re.fullmatch(r'[A-Za-z0-9_-]+', str(mirror.get('part', ''))):
                    raise NotScripted('assembly mirror: a new mirrored part needs a plain file name')
            elif 'make_virtual' in op:
                if not op['make_virtual'] or 'component' not in op:
                    raise NotScripted('assembly make_virtual: names the component to make virtual')
            elif 'copy_part' in op or 'part_configuration' in op:
                p = op.get('copy_part') or op['part_configuration']
                if not re.fullmatch(r'[A-Za-z0-9_-]+', str(p.get('file', ''))) or p.get('recipe') not in ('P01a', 'P01b'):
                    raise NotScripted('assembly part copy: only the box parts P01a and P01b have a depth to edit')
                if 'part_configuration' in op and not all(isinstance(p.get(k), (int, float)) for k in ('height', 'original')):
                    raise NotScripted('assembly part_configuration: needs the configuration height and the part\'s own depth')
            elif 'source_edit' in op:
                if not all(isinstance(op['source_edit'].get(k), (int, float)) for k in ('height', 'original')) or not op.get('update_references'):
                    raise NotScripted('assembly source_edit: the part becomes another box part and the references are updated')
            elif 'move' in op:
                if len(op['move'].get('by', ())) != 3 or '/' not in str(op['move'].get('component')):
                    raise NotScripted('assembly move: a part of a subassembly (path a/b) and a vector of three numbers')
            elif 'constraint' in op and op['constraint']['type'] in ('coincident', 'distance', 'limit_angle'):
                constraint = op['constraint']
                for key in ('a', 'b'):
                    selector = constraint[key]
                    if not any(k in selector for k in ('face', 'plane', 'origin')):
                        raise NotScripted('assembly ' + constraint['type'] + ': a selector is a face, a default plane or an origin point')
                if constraint['type'] == 'limit_angle' and not all(k in constraint for k in ('value', 'min', 'max')):
                    raise NotScripted('assembly limit_angle: needs value, min and max')
                if constraint['type'] == 'distance' and 'value' not in constraint:
                    raise NotScripted('assembly distance: needs a value')
            elif 'constraint' in op:
                if op['constraint']['type'] not in ('mate', 'flush', 'angle', 'insert', 'tangent'):
                    raise NotScripted('assembly constraint: type ' + str(op['constraint']['type']) + ' is not implemented')
                if any('component' not in op['constraint'][k] for k in ('a', 'b')):
                    raise NotScripted('assembly constraint: requires two component-scoped selectors')
                if op['constraint']['type'] == 'tangent':
                    constraint = op['constraint']
                    if constraint.get('solution', 'outside') not in ('outside', 'inside'):
                        raise NotScripted('assembly tangent: solution must be outside or inside, got ' + repr(constraint.get('solution')))
                    if any('face' not in constraint[k] for k in ('a', 'b')):
                        raise NotScripted('assembly tangent: both selectors must be faces (a cylindrical face and a planar face)')
                    if constraint['a']['component'] == constraint['b']['component']:
                        raise NotScripted('assembly tangent: the two faces must be on different components')
                    if not re.fullmatch(r'[+-]?[XYZ]', str(constraint['b']['face'].get('normal'))):
                        raise NotScripted('assembly tangent: the planar face (b) needs a world-axis normal')
            elif 'pattern' in op:
                pattern = op['pattern']
                if 'circular' in pattern:
                    circle = pattern['circular']
                    if circle.get('axis') not in ('X', 'Y', 'Z') or not isinstance(circle.get('count'), int) or circle['count'] < 2 \
                            or not isinstance(circle.get('angle'), (int, float)) or not circle.get('rotate', True):
                        raise NotScripted('assembly pattern: a circular component pattern needs a world axis, a count of 2 or more, an angle, and instances that turn with it')
                elif 'dir1' not in pattern or any(pattern[k].get('axis') not in ('X','Y','Z','-X','-Y','-Z') for k in ('dir1','dir2') if k in pattern):
                    raise NotScripted('assembly pattern: only rectangular world-axis patterns are implemented')
            elif not ('component' in op and any(k in op for k in ('grounded','visible','suppressed','flexible'))):
                raise NotScripted('assembly: unsupported component state action')
        if kind == 'app_specific':
            if op.get('app') == 'solidworks' and op.get('op') == 'parameter':
                params = op.get('params', {})
                if not re.fullmatch(r'[A-Za-z_][A-Za-z0-9_]*', str(params.get('name', ''))) \
                        or not isinstance(params.get('value'), (int, float)) or params.get('units', 'mm') != 'mm':
                    raise NotScripted('parameter: needs an identifier name, a numeric value and units mm (a global variable)')
            elif op.get('app') != 'solidworks' or op.get('op') not in ('sketch3d', 'work_plane', 'mirror', 'appearance', 'configuration', 'display_state',
                                                              'helix_spiral', 'plane_normal_to_curve'):
                raise NotScripted('app_specific ' + op.get('op', 'unknown') + ': native feature/state adapter is not implemented')
            if op['op'] in ('configuration', 'display_state'):
                state_preflight(op, design['ops'][:position])
            if op['op'] == 'appearance':
                if op['params'].get('color') not in ('red', 'green', 'blue'):
                    raise NotScripted('appearance: only explicit red, green and blue colors are implemented')
            if op['op'] == 'sketch3d':
                if any(e.get('type') not in ('line', 'point') for e in op['params']['entities']):
                    raise NotScripted('sketch3d: only line and point entities are implemented')
            if op['op'] in ('work_plane', 'mirror'):
                plane_parameters(op['params'].get('plane', 'XY'))
            if op['op'] in ('helix_spiral', 'plane_normal_to_curve'):
                helix_preflight(op, design['ops'][:position])
        if kind == 'hole':
            if not all(k in op for k in ('at', 'on_face', 'hole_type', 'dia')):
                raise NotScripted('hole: requires explicit positions, planar support face, type and diameter')
            if op['hole_type'] not in ('simple', 'counterbore', 'countersink'):
                raise NotScripted('hole: unsupported Hole Wizard subtype ' + op['hole_type'])
            if op.get('to_face') or not (op.get('through_all') or 'depth' in op):
                raise NotScripted('hole: only blind and through-all end conditions are implemented')
            if op.get('tip', 'flat') not in ('flat', 'angle'):
                raise NotScripted('hole: unsupported drill tip')
        if kind == 'fillet_variable':
            if not all(k in op for k in ('edge', 'r_start', 'r_end')):
                raise NotScripted('fillet_variable: requires an edge and two endpoint radii')
            if op.get('intermediate_points'):
                raise NotScripted('fillet_variable: intermediate control-point references are not implemented')
            if op.get('transition', 'default') not in ('default', 'smooth', 'straight'):
                raise NotScripted('fillet_variable: unsupported transition type')
        if kind in ('pattern_rect', 'pattern_circ'):
            if 'feature' not in op:
                raise NotScripted(kind + ': requires a named seed feature')
            directions = [op[k] for k in ('dir1', 'dir2') if k in op] if kind == 'pattern_rect' else [op]
            if not directions or any(d.get('axis') not in ('X', 'Y', 'Z', '-X', '-Y', '-Z') for d in directions):
                raise NotScripted(kind + ': only world-axis directions are implemented')
        driven = [key for key in op if key.endswith('_expression')]
        if driven:
            # Round 5: IEquationMgr. A rectangle sketch's width dimension and an extrude's depth.
            allowed = {'sketch': 'width_expression', 'extrude': 'distance_expression'}
            names = {o['params']['name'] for o in design['ops'][:position]
                     if o['kind'] == 'app_specific' and o.get('op') == 'parameter'}
            for key in driven:
                if allowed.get(kind) != key:
                    raise NotScripted(kind + ' ' + key + ': only width_expression on a rectangle sketch and '
                                      'distance_expression on an extrude are implemented (IEquationMgr)')
                expression_value(op[key], {n: 1.0 for n in names}, NotScripted)
            if kind == 'sketch' and (not op.get('dims', True) or not any(
                    e.get('type', e.get('kind', next(iter(e), ''))) in ('rect_center', 'rect_2pt') for e in op.get('entities', []))):
                raise NotScripted('sketch width_expression: needs a dimensioned rectangle (its width dimension is driven)')
            if kind == 'extrude' and op.get('extent', 'distance') != 'distance':
                raise NotScripted('extrude distance_expression: needs a blind distance')
        if kind in ('extrude', 'revolve') and operation(op) == 'intersect':
            raise NotScripted('intersection feature operation is not implemented')
        if kind == 'extrude' and op.get('direction') == 'two_sides':
            raise NotScripted('independent two-sided extrusion distances are not implemented')
        if kind == 'fillet' and 'groups' in op:
            raise NotScripted('multiple fillet radius groups are not implemented')
        if kind == 'sketch':
            plane_parameters(op.get('plane', 'XY'))
            if op.get('on_plane') or op.get('pierce'):
                helix_sketch_preflight(op, design['ops'][:position])
            for ent in op.get('entities', []):
                typ = ent.get('type', ent.get('kind', next(iter(ent), '')))
                if typ not in ('rect_center', 'rect_2pt', 'circle', 'line', 'point', 'arc'):
                    raise NotScripted('unsupported sketch entity: ' + typ)
                if typ == 'arc':
                    arc_middle(ent.get(typ, ent))
        if kind == 'extrude' and op.get('extent', 'distance') not in ('distance', 'through_all'):
            raise NotScripted('extrude to_face requires an end-condition reference adapter')
        if kind == 'chamfer' and op.get('ref_face'):
            # Round 5: the face the first distance runs along, for angle-distance chamfers on an
            # axis-aligned edge of an axis-aligned planar face that contains it.
            ref = op['ref_face'].get('face', {})
            if op.get('mode') != 'distance_angle':
                raise NotScripted('chamfer ref_face is only implemented for the distance_angle mode, not ' + str(op.get('mode')))
            if 'contains' not in ref or 'normal' not in ref or 'through' not in op['edge'].get('edge', {}):
                raise NotScripted('chamfer ref_face: needs a face {contains, normal} and an edge {through, dir}')
            face_normal, edge_direction = axis(ref['normal']), axis(op['edge']['edge']['dir'])
            offset = [a - b for a, b in zip(op['edge']['edge']['through'], ref['contains'])]
            if abs(sum(n*o for n, o in zip(face_normal, offset))) > 1e-9 or sum(n*d for n, d in zip(face_normal, edge_direction)) != 0:
                raise NotScripted('chamfer ref_face: the reference face does not contain the chamfer edge')
        if kind == 'revolve' and op.get('axis', 'Z') not in ('X', 'Y', 'Z'):
            raise NotScripted('revolve reference axis must be a world axis')
        if kind in ('extrude', 'revolve', 'sweep', 'loft'):
            refs = op.get('profiles', [op.get('profile', 'last'), op.get('path', 'last')])
            if any(isinstance(r, (dict, list)) for r in refs):
                raise NotScripted('explicit sketch-region references require a contour adapter')


def named_op(previous, name, op_name):
    """The earlier app_specific op of that kind with params.name == name, or None."""
    return next((o for o in previous if o['kind'] == 'app_specific' and o.get('op') == op_name
                 and o.get('params', {}).get('name') == name), None)


def helix_preflight(op, previous):
    """helix_spiral and plane_normal_to_curve: every reference is an earlier op and the geometry is one this adapter builds."""
    params = op.get('params', {})
    if not re.fullmatch(r'[A-Za-z_][A-Za-z0-9_]*', str(params.get('name', ''))):
        raise NotScripted(op['op'] + ': needs an identifier name')
    if op['op'] == 'helix_spiral':
        helix_plan(params)
        source = next((o for o in previous if o['kind'] == 'sketch' and o.get('name') == params.get('sketch')), None)
        if source is None:
            raise NotScripted('helix_spiral: the sketch ' + repr(params.get('sketch')) + ' is not an earlier sketch')
        base = plane_parameters(source.get('plane', 'XY'))[0] if not source.get('on_face') and not source.get('three_d') and not source.get('on_plane') else None
        circles = [e for e in source.get('entities', []) if e.get('type', e.get('kind', next(iter(e), ''))) == 'circle']
        if base is None or len(circles) != 1 or len(source.get('entities', [])) != 1:
            raise NotScripted('helix_spiral: the sketch must be one circle on a default plane')
        if params.get('axis') != 'XYZ'[PLANE_NORMAL[base]]:
            raise NotScripted('helix_spiral: the axis of a helix is the normal of its sketch plane (%s for %s), not %s'
                              % ('XYZ'[PLANE_NORMAL[base]], base, params.get('axis')))
        return
    if named_op(previous, params.get('curve'), 'helix_spiral') is None:
        raise NotScripted('plane_normal_to_curve: the curve ' + repr(params.get('curve')) + ' is not an earlier helix_spiral')
    start = params.get('start_point')
    if params.get('at') != 'start' or not isinstance(start, list) or len(start) != 3 \
            or any(not isinstance(v, (int, float)) or isinstance(v, bool) for v in start):
        raise NotScripted('plane_normal_to_curve: only at start with an explicit start_point [x, y, z] is implemented')


def helix_sketch_preflight(op, previous):
    """A circle sketched on the plane normal to a helix, optionally with a Pierce relation to that helix."""
    if op.get('on_plane') and (named_op(previous, op['on_plane'], 'plane_normal_to_curve') is None or op.get('on_face') or op.get('three_d')):
        raise NotScripted('sketch on_plane: ' + repr(op['on_plane']) + ' is not an earlier plane_normal_to_curve')
    if op.get('pierce') and (not op.get('on_plane') or named_op(previous, op['pierce'], 'helix_spiral') is None):
        raise NotScripted('sketch pierce: needs on_plane and an earlier helix_spiral')
    if op.get('on_plane') and any(e.get('type', e.get('kind', next(iter(e), ''))) != 'circle' for e in op.get('entities', [])):
        raise NotScripted('sketch on_plane: only circles are implemented')


SHEET_FLANGE_KEYS = {'edges', 'height', 'angle', 'direction', 'height_datum', 'bend_position', 'bend_radius',
                     'corner_relief', 'corner_relief_size', 'corner_gap', 'width_type', 'offset', 'width', 'from_corner',
                     'offset1', 'offset2', 'bend_relief', 'bend_relief_width', 'bend_relief_depth', 'k_factor'}
CORNER_RELIEF = {'round': swCornerCircularRelief, 'square': swCornerSquareRelief, 'tear': swCornerTearRelief}
SHEET_BASE_KEYS = {'thickness', 'bend_radius', 'k_factor', 'corner_relief', 'corner_relief_size', 'corner_gap',
                   'bend_relief', 'direction', 'profile'}
PLANE_NORMAL = {'XY': 2, 'XZ': 1, 'YZ': 0}


def signed_axis(value):
    """'+Z' -> (2, 1); '-Y' -> (1, -1)."""
    if not isinstance(value, str) or value.lstrip('+-') not in ('X', 'Y', 'Z'):
        raise NotScripted('sheetmetal: direction must be a world axis, got ' + repr(value))
    return 'XYZ'.index(value[-1]), (-1 if value.startswith('-') else 1)


def version_gate(design):
    """(minimum revision major, reason) when a design needs a newer SolidWorks than the
    2018 baseline, else None. The multi-edge corner relief feature data is 2022+ (major 30)."""
    for op in design['ops']:
        if op['kind'] == 'sheetmetal' and op.get('action') == 'flange' and len(op.get('app', {}).get('edges', ())) > 1:
            return 30, ('sheetmetal flange on several edges: the Corner Relief feature (ICornerReliefFeatureData) '
                        'needs SolidWorks 2022 (revision 30) or newer; this is revision ')
    return None


DRAWING_VIEWS = ({'type': 'base', 'orientation': 'show_L', 'scale': '1:1'},
                 {'type': 'projected', 'direction': 'vertical'}, {'type': 'projected', 'direction': 'beside'})
# Sheet layout, meters. The values do not affect any measurement; they only keep the views apart.
DRAWING_VIEW_POSITIONS = {'base': (0.08, 0.15), 'vertical': (0.08, 0.09), 'beside': (0.16, 0.15)}
DRAWING_TEXT_STEP = 0.012


def drawing_preflight(op, design):
    """D05a: the sheet, the three views, the four linear dimensions and the DXF, exactly as the recipe
    describes them; anything else is a precise NotScripted, never a drawing with fewer parts."""
    if len(design['ops']) != 1:
        raise NotScripted('drawing: the recipe must be a single drawing op, got %d ops' % len(design['ops']))
    model = next((d for d in DESIGNS if d['id'] == op.get('model')), None)
    if model is None or not model['scripted']:
        raise NotScripted('drawing: the model ' + repr(op.get('model')) + ' is not a scripted recipe of this builder')
    bbox = (model.get('expect') or {}).get('bbox')
    if not bbox or any(not isinstance(v, (int, float)) for row in bbox for v in row):
        raise NotScripted('drawing: ' + str(op['model']) + ' has no complete bounding box in its expect.json; the drawing views are '
                          'checked against it')
    if op.get('template') != 'default_metric' or op.get('title_block', 'default') != 'default':
        raise NotScripted('drawing: only the default drawing template and its default title block are implemented, got '
                          + repr(op.get('template')) + ' / ' + repr(op.get('title_block')))
    if list(op.get('views') or []) != list(DRAWING_VIEWS):
        raise NotScripted('drawing views: only a base view that shows the L at 1:1 with a vertical and a beside projected view are implemented, got '
                          + json.dumps(op.get('views'), sort_keys=True))
    dimensions = op.get('dimensions') or []
    if not op.get('dims') or not dimensions:
        raise NotScripted('drawing: the recipe asks for dimensions and lists none')
    for dimension in dimensions:
        between = dimension.get('between') or []
        if dimension.get('type') != 'linear' or not isinstance(dimension.get('value'), (int, float)) or dimension['value'] <= 0 \
                or len(between) != 2 or any(len(point) != 3 or not all(isinstance(v, (int, float)) for v in point) for point in between):
            raise NotScripted('drawing dimension: only linear dimensions with a positive value between two [x, y, z] points are implemented, got '
                              + json.dumps(dimension, sort_keys=True))
        for point in between:
            if any(not bbox[0][i] <= point[i] <= bbox[1][i] for i in range(3)):
                raise NotScripted('drawing dimension ' + str(dimension['value']) + ': the point ' + str(point) + ' is outside the model box ' + str(bbox))
    if (op.get('export') or {}).get('format') != 'DXF':
        raise NotScripted('drawing export: only DXF is implemented, got ' + repr((op.get('export') or {}).get('format')))


def base_flange_plane(previous):
    """Plane and offset (mm) of the sketch a base flange uses as its profile."""
    sketches = [o for o in previous if o['kind'] == 'sketch']
    if not sketches or sketches[-1].get('on_face') or sketches[-1].get('three_d'):
        raise NotScripted('sheetmetal base_flange: the profile must be the last sketch, on a principal or offset plane')
    return plane_parameters(sketches[-1].get('plane', 'XY'))


def sheetmetal_preflight(op, previous):
    action = op.get('action')
    p = op.get('app', {})
    if action == 'base_flange':
        extra = set(p) - SHEET_BASE_KEYS
        if extra:
            raise NotScripted('sheetmetal base_flange option mapping is not implemented: ' + ', '.join(sorted(extra)))
        if p.get('profile', 'last') != 'last' or p.get('bend_relief', 'default') != 'default':
            raise NotScripted('sheetmetal base_flange: only the last sketch and the default bend relief are implemented')
        plane, _ = base_flange_plane(previous)
        axis_index, _ = signed_axis(p.get('direction', '+Z'))
        if axis_index != PLANE_NORMAL[plane]:
            raise NotScripted('sheetmetal base_flange: thickness direction must be normal to the sketch plane')
        return
    if not any(o['kind'] == 'sheetmetal' and o.get('action') == 'base_flange' for o in previous):
        raise NotScripted('sheetmetal ' + str(action) + ': needs a preceding base flange')
    if action == 'flange':
        if 'bend_transition' in p:
            raise NotScripted('skipped in SolidWorks, no file needed (its Edge Flange has no Bend Transition; Tangent To Bend is a flange position, S02e): '
                              'sheetmetal flange bend transition: IEdgeFlangeFeatureData has no bend-transition member '
                              '(read from the interop: 26 members in sldworks 25.5.0 / SolidWorks 2017, 30 in 32.1.0 / 2024; '
                              'the four added in 2024 are AngleReference, LockAngle, PerpendicularToFace and NormalToFlangePlane, and '
                              'none is a bend transition; the others cover relief type, ratio, width and depth only); not mapped')
        extra = set(p) - SHEET_FLANGE_KEYS
        if extra:
            raise NotScripted('sheetmetal flange option mapping is not implemented: ' + ', '.join(sorted(extra)))
        if len(p['edges']) != 1:
            # Round 5: several edges with a two-bend Corner Relief feature (ICornerReliefFeatureData,
            # SolidWorks 2022+, gated on the revision at run time by version_gate).
            if p.get('width_type', 'full') != 'full':
                raise NotScripted('sheetmetal flange on several edges: part-width flanges with corner relief are not implemented')
            if p.get('corner_relief') not in CORNER_RELIEF:
                raise NotScripted('sheetmetal flange on several edges: corner relief shape ' + str(p.get('corner_relief')) + ' is not implemented')
            for key in ('corner_relief_size', 'corner_gap'):
                if not isinstance(p.get(key), (int, float)) or p[key] < 0:
                    raise NotScripted('sheetmetal flange on several edges: ' + key + ' must be a number, got ' + repr(p.get(key)))
        for key in ('bend_radius', 'k_factor'):
            if key in p and not (isinstance(p[key], (int, float)) and not isinstance(p[key], bool) and p[key] > 0):
                raise NotScripted('sheetmetal flange ' + key + ' must be a positive number, got ' + repr(p[key]))
        if 'k_factor' in p and p['k_factor'] >= 1:
            raise NotScripted('sheetmetal flange k_factor must be below 1, got ' + repr(p['k_factor']))
        if p.get('height_datum', 'default') not in ('default', 'alternative_default_record_option'):
            raise NotScripted('sheetmetal flange height datum ' + str(p.get('height_datum')))
        if p.get('bend_position', 'default') not in ('default', 'alternative_default_record_option'):
            raise NotScripted('sheetmetal flange bend position ' + str(p.get('bend_position')))
        if p.get('bend_relief', 'default') not in ('default', 'round', 'straight'):
            raise NotScripted('sheetmetal flange bend relief shape ' + str(p.get('bend_relief')))
        for key in ('bend_relief_width', 'bend_relief_depth'):
            if not (p.get(key, 'default') == 'default' or isinstance(p.get(key), (int, float))):
                raise NotScripted('sheetmetal flange ' + key + ' ' + str(p.get(key)))
        if p.get('width_type', 'full') not in ('full', 'width', 'offset'):
            raise NotScripted('sheetmetal flange width type ' + str(p.get('width_type')))
        if p.get('width_type') == 'width' and 'from_corner' not in p:
            raise NotScripted('sheetmetal flange width: needs the corner the offset is measured from')
        if not 0 < p['angle'] < 180:
            raise NotScripted('sheetmetal flange angle must be between 0 and 180 degrees')
        signed_axis(p.get('direction', '+Z'))
        return
    if action == 'hem':
        if p.get('hem_type') == 'double':
            # Booklet 1.64: SolidWorks has no Double hem type, so the recipe is skipped there.
            raise NotScripted('skipped in SolidWorks, no file needed (booklet 1.64: SolidWorks has no Double hem type)')
        if p.get('hem_type') != 'single':
            # Round 7: the route through the feature data that carries SolidWorks' own defaults was
            # read out of the interop and does not exist (see the audit, "Round 7", section 1).
            raise NotScripted('sheetmetal hem ' + str(p.get('hem_type')) + ': CreateDefinition has no hem to create '
                              '(swFeatureNameID_e has no hem member: its values end at swFmCrossBreak = 86 in swconst 25.5.0 / '
                              'SolidWorks 2017 and swFmMateController = 127 in 32.1.0 / 2024; swFmBaseFlange = 34 and '
                              'swFmEdgeFlange = 37 are there, none is a hem), so there is no way to get the PropertyManager '
                              'defaults the recipe leaves "as they come". IHemFeatureData exists in both but only as the data of '
                              'a hem that is already built (IFeature.GetDefinition). The one creation call, InsertSheetMetalHem2, '
                              'needs explicit length, gap, angle and radius; not guessed')
        if not all(isinstance(p.get(k), (int, float)) for k in ('gap', 'length')):
            raise NotScripted('sheetmetal hem: needs a numeric gap and length')
        if not any(o['kind'] == 'sheetmetal' and o.get('action') == 'flange' for o in previous):
            raise NotScripted('sheetmetal hem: needs a preceding flange')
        signed_axis(p.get('direction'))
        return
    if action == 'corner_round':
        if not p.get('corners') or not isinstance(p.get('r'), (int, float)):
            raise NotScripted('sheetmetal corner_round: needs corner points and a radius')
        return
    if action == 'flat_pattern':
        if p.get('save_state', 'folded') != 'folded':
            raise NotScripted('sheetmetal flat pattern saved unfolded: not implemented')
        return
    raise NotScripted('sheetmetal ' + str(action) + ': SolidWorks adapter is not implemented')


def flange_settings(p, sheet):
    """Edge-flange options from the recipe, in SolidWorks terms (mm, degrees).

    SolidWorks defaults: length to the outer virtual sharp, material inside,
    the sheet's bend radius and its relief (Rectangular, ratio 0.5). The
    'alternative' twins pick inner virtual sharp and material outside."""
    t = sheet['thickness']
    dim = 2 if p.get('height_datum', 'default') != 'default' else 1
    position = 2 if p.get('bend_position', 'default') != 'default' else 1
    radius = p['bend_radius'] if 'bend_radius' in p and p['bend_radius'] != sheet.get('bend_radius', 1) else 0
    # S02j: the flange's own K-factor (Custom Bend Allowance) when it differs from the Sheet-Metal feature's; 0 = the default.
    k_factor = p['k_factor'] if 'k_factor' in p and p['k_factor'] != sheet.get('k_factor', 0.44) else 0
    shape = p.get('bend_relief', 'default')
    width, depth = p.get('bend_relief_width', 'default'), p.get('bend_relief_depth', 'default')
    if shape == 'default' and width == 'default' and depth == 'default':
        relief = (0, 1, 0.0, 0.0)  # the sheet's default relief
    else:
        # SolidWorks relief shapes: Rectangular (default, "straight") or Obround ("round").
        relief_type = 3 if shape == 'round' else 1
        if width == 'default' and depth == 'default':
            relief = (1, relief_type, 0.0, 0.0)  # ratio 0.5, SolidWorks' default ratio
        else:
            # Volunteer SolidWorks 2023/2024 builds: with the ratio off, the width
            # and depth that come up are 0.5 x thickness (1.00 for 2 mm).
            relief = (2, relief_type, width if width != 'default' else 0.5*t, depth if depth != 'default' else 0.5*t)
    return dict(dim=dim, position=position, radius=radius, k_factor=k_factor, relief=relief)


def flange_span(p, a, b):
    """Model end points (mm) of a part-width flange on edge a-b, or None (full edge)."""
    kind = p.get('width_type', 'full')
    if kind == 'full':
        return None
    length = math.dist(a, b)
    if kind == 'width':
        corner = p['from_corner']
        if math.dist(corner, b) < 1e-6:
            a, b = b, a
        elif math.dist(corner, a) >= 1e-6:
            raise RuntimeError('flange width: from_corner %s is not an end of the flange edge' % corner)
        start, end = p['offset'], p['offset'] + p['width']
    else:
        # Offset 1 is measured from the end with the lower coordinate along the edge.
        axis_index = max(range(3), key=lambda i: abs(b[i]-a[i]))
        if b[axis_index] < a[axis_index]:
            a, b = b, a
        start, end = p['offset1'], length - p['offset2']
    if not 0 <= start < end <= length + 1e-9:
        raise RuntimeError('flange width: span %.6g..%.6g mm is outside the %.6g mm edge' % (start, end, length))
    unit = [(b[i]-a[i])/length for i in range(3)]
    return [a[i]+unit[i]*start for i in range(3)], [a[i]+unit[i]*end for i in range(3)]


def profile_offset(m, pa, pb, height, axis_index, sign):
    """In-sketch offset of the flange's far side from its base line pa-pb.

    m is the profile sketch's model-to-sketch IMathTransform.ArrayData. A sketch
    vector (u, v) is model vector u*column0 + v*column1 of the rotation; choose
    the perpendicular of pa-pb that points along the requested model axis."""
    du, dv = pb[0]-pa[0], pb[1]-pa[1]
    length = math.hypot(du, dv)
    if length < 1e-9:
        raise RuntimeError('edge flange base line has zero length in the profile sketch')
    nu, nv = -dv/length, du/length
    component = nu*m[3*axis_index] + nv*m[3*axis_index+1]
    if component*sign < 0:
        nu, nv, component = -nu, -nv, -component
    if component*sign < 1e-6:
        raise RuntimeError('edge flange profile plane has no component along the requested direction')
    return nu*height, nv*height


def turn_matrix(turns):
    """The 3x3 rotation R (world = R * local) of turns about the WORLD axes, applied in order, counter-clockwise seen from the
    positive end (booklet "Placement language for A11 and up")."""
    result = [[1.0, 0.0, 0.0], [0.0, 1.0, 0.0], [0.0, 0.0, 1.0]]
    for turn in turns or ():
        angle = math.radians(turn['deg'])
        c, s = math.cos(angle), math.sin(angle)
        i = 'XYZ'.index(turn['axis'])
        j, k = (i + 1) % 3, (i + 2) % 3
        step = [[1.0 if a == b else 0.0 for b in range(3)] for a in range(3)]
        step[j][j], step[j][k], step[k][j], step[k][k] = c, -s, s, c
        result = [[sum(step[a][m] * result[m][b] for m in range(3)) for b in range(3)] for a in range(3)]
    return [[0.0 if abs(v) < 1e-12 else round(v, 12) for v in row] for row in result]


def placement(value, turn=None):
    # The booklet leaves free placement to the operator; use a reproducible offset.
    if value == 'off_to_side_default':
        value = [100, 0, 0]
    elif value == 'default':
        value = [0, 0, 0]
    if not turn:
        return (1, 0, 0, 0, 1, 0, 0, 0, 1, *xyz(value), 1, 0, 0, 0)
    # IMathTransform.ArrayData is row-vector (matrix_point): array row i is the world image of the local axis i, so the nine
    # numbers are R transposed, row by row.
    rotation = turn_matrix(turn)
    return (*[rotation[j][i] for i in range(3) for j in range(3)], *xyz(value), 1, 0, 0, 0)


def file_leaf(path):
    """The file name of a path (either separator): results.json and the log never carry a folder or a user name."""
    return re.split(r'[\\/]', str(path))[-1]


def pose_of(values):
    """(translation in mm, rotation R with world = R * local) of an IMathTransform.ArrayData."""
    values = [float(v) for v in values]
    check(len(values) >= 13, 'the component transform has no rotation and translation')
    return [v * 1000.0 for v in values[9:12]], [[values[3*j + i] for j in range(3)] for i in range(3)]


def mate_arguments(constraint, concentric=False):
    typ = constraint['type']
    offset = constraint.get('offset', 0)*MM
    kind = 1 if concentric else (6 if typ == 'angle' else (5 if offset else 0))
    align = 0 if typ == 'flush' else 1
    if concentric or typ == 'angle':
        align = 2  # closest
    angle = math.radians(constraint.get('angle', 0))
    return (kind, align, False, offset, offset, offset, 1, 1, angle, angle, angle, False, False, 0)


SIDE_TOL = 5e-5  # meters: how far from the plane a tangent component's box may start (outside) or end (inside)


def tangent_arguments(align):
    # IAssemblyDoc.AddMate5 for a tangent mate: no offset, no angle, no gear ratio, centered width.
    return (swMateTANGENT, align, False, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 0.0, 0.0, False, False, 0)


MATE_ALIGN = {'aligned': 0, 'anti': 1, 'closest': 2}


def limit_mate_frame(c):
    """The frame a limit mate is asked and read back in (mm for a distance, degrees for an angle).

    IMate2.MinimumVariation / MaximumVariation are relative to the mate's own value, not absolute (field 2026.11.24.3: -20..20 mm asked with
    the distance 20 came back -40..0). `pose` is the value passed to AddMate5, so read-back = stored + pose. AddMate5 refused a distance limit
    mate whose value is negative (A18c: -0.02 error 0, +0.02 accepted, negative lower limits accepted): then |value| is passed with Flip
    toggled and the limits [min, max] become [-max, -min] (limit-mate-negative-flip); the read-back is compared in that same frame."""
    value, low, high = float(c['value']), float(c['min']), float(c['max'])
    if c['type'] == 'distance' and value < 0:
        return dict(pose=-value, low=-high, high=-low, negative=True)
    return dict(pose=value, low=low, high=high, negative=False)


def new_mate_plans(c, flip=False, align=None):
    """[(label, AddMate5 arguments)] for a coincident, distance or limit_angle constraint, in the order they are tried.

    AddMate5 (Type, Align, Flip, Distance, DistUpper, DistLower, GearNum, GearDen, Angle, AngleUpper, AngleLower, ForPositioning,
    LockRotation, WidthType); metres and radians. A limit mate carries Upper > Lower around the value (documented encoding, API
    doc 3.2); it is unproven (the A05b distance mate with Upper = Lower = value came back as error 0). A limit mate has ONE plan:
    a plain distance or angle mate would drive the motion the limit only bounds and lock it, so when SolidWorks refuses the limits
    no mate is made for that motion and it stays free at the saved pose (the limits are reported as not stored). `align` overrides
    the constraint's alignment (the retry of a coincident mate with the other one)."""
    align = MATE_ALIGN[c.get('align', 'anti')] if align is None else align
    plain = (1.0, 1.0, 0.0, 0.0, 0.0, False, False, 0)
    if c['type'] == 'coincident':
        return [('coincident', (swMateCOINCIDENT, align, flip, 0.0, 0.0, 0.0) + plain)]
    if c['type'] == 'distance':
        d = float(c['value']) * MM
        if 'min' in c:
            frame = limit_mate_frame(c)
            d, low, high = frame['pose'] * MM, frame['low'] * MM, frame['high'] * MM
            flip = flip != frame['negative']
            return [('limits %.6g..%.6g%s' % (low, high, ', |value| with Flip toggled (negative value)' if frame['negative'] else ''),
                     (swMateDISTANCE, align, flip, d, high, low) + plain)]
        return [('Dist=Upper=Lower', (swMateDISTANCE, align, flip, d, d, d) + plain),
                ('limits 0', (swMateDISTANCE, align, flip, d, 0.0, 0.0) + plain)]
    angle, low, high = (math.radians(float(c[k])) for k in ('value', 'min', 'max'))
    return [('limits %.6g..%.6g' % (low, high), (swMateANGLE, swMateAlignCLOSEST, flip, 0.0, 0.0, 0.0, 1.0, 1.0, angle, high, low, False, False, 0))]


# Round 20 (field 2026.11.24.3, A20 a/b/c): MirrorComponents3 with empty arrays answered an EMPTY array and made no component. The ladder of
# call forms, (what is passed, mitigation of the form); form 0 is the first try. The macro has the same five, in the same order.
MIRROR_FORMS = (
    ('empty arrays', None),
    ('Nothing for the unused arrays', 'mirror-empty-array-nothing'),
    ('Empty for the unused arrays', 'mirror-empty-variant'),
    ('empty arrays, the plane selected, ImportOptions 0, not about the center of mass', 'mirror-plane-selected'),
    ('the plane as the IRefPlane object', 'mirror-refplane-object'),
)


def mate_limit_text(c):
    unit = 'deg' if c['type'] == 'limit_angle' else 'mm'
    return '%.6g..%.6g %s' % (float(c['min']), float(c['max']), unit)


def mate_retry_plan(c):
    """The one other way to ask for a mate that may have come out wrong: Flip toggled for a distance or angle mate, the other alignment for a
    coincident mate of two faces (anti / aligned); None where there is no other way (origin to origin, closest)."""
    if c['type'] in ('distance', 'limit_angle'):
        return dict(flip=True, suffix=', flip')
    if c['type'] == 'coincident' and c.get('align', 'anti') in ('anti', 'aligned'):
        return dict(align=MATE_ALIGN['aligned' if c.get('align', 'anti') == 'anti' else 'anti'], suffix=', other alignment')
    return None


def tangent_plane(constraint):
    """(unit normal, plane point in meters, wants outside) from the planar face (selector b) of a tangent constraint."""
    face = constraint['b']['face']
    return axis(face['normal']), xyz(face['contains']), constraint.get('solution', 'outside') == 'outside'


def tangent_side(box, normal, point, outside, radius):
    """Is a component with this IComponent2.GetBox (xmin, ymin, zmin, xmax, ymax, zmax; meters) on the wanted side?

    Round 7 (field, revision 34.4.0): GetBox is padded by about 0.44 mm, so the box edge never touches the
    plane. A cylinder tangent to the plane has its axis one radius from it, so the side is judged by the box
    CENTRE along the plane normal: +radius is outside, -radius is inside (SIDE_TOL, 0.05 mm). Returns (ok, text)."""
    index = next(i for i in range(3) if normal[i])
    sign = normal[index]
    a, b = (sign*(float(box[index + 3*k]) - point[index]) for k in (0, 1))
    low, high = min(a, b), max(a, b)
    centre = (low + high) / 2
    if outside:
        ok = abs(centre - radius) <= SIDE_TOL
    else:
        ok = abs(centre + radius) <= SIDE_TOL
    text = ('component box along the plane normal %s%s is %.4f..%.4f mm from the plane, center %.4f mm, '
            'cylinder radius %.4f mm (wanted %s: center at %s%.4f mm +/- %.2f mm)') % (
        '+' if sign > 0 else '-', 'XYZ'[index], low*1000, high*1000, round(centre*1000, 4) + 0.0, radius*1000,
        'outside' if outside else 'inside', '+' if outside else '-', radius*1000, SIDE_TOL*1000)
    return ok, text


def cylinder_radius(entity):
    """Radius (meters) of a cylindrical face: IFace2.GetSurface -> ISurface.CylinderParams (origin xyz, axis xyz, radius)."""
    surface = check(entity.GetSurface(), 'the cylindrical face has no surface')
    params = check(surface.CylinderParams, 'the cylindrical face surface has no CylinderParams')
    return float(params[6])


def state_preflight(op, previous):
    """Preflight of a SolidWorks configuration / display state op against the components inserted before it."""
    params = op.get('params', {})
    kind = op['op']
    key, default = ('suppress', 'master') if kind == 'configuration' else ('hide', 'Default')
    names = [i['insert'].get('name', i['insert']['recipe']) for i in previous if i['kind'] == 'assembly' and 'insert' in i]
    name = params.get('name')
    if not isinstance(name, str) or not name.strip() or re.search(r'[\\/:*?"<>|;,]', name):
        raise NotScripted(kind + ': needs a plain non-empty name without path or list characters, got ' + repr(name))
    targets = params.get(key)
    if not isinstance(targets, list) or not targets or any(t not in names for t in targets):
        raise NotScripted('%s: %s must name components inserted earlier in the recipe (%s), got %r'
                          % (kind, key, ', '.join(names) or 'none inserted', targets))
    if params.get('active', default) not in (default, name):
        raise NotScripted('%s: active must be %r or the new name %r, got %r' % (kind, default, name, params.get('active')))


def hole_arguments(op):
    # ISO M5 is only a database seed. All geometric values are explicitly overridden.
    typ = op['hole_type']
    values = [-1.0] * 12
    tip = math.radians(op.get('tip_angle', 118) if op.get('tip', 'flat') == 'angle' else 180)
    if typ == 'simple':
        generic, fastener = 2, 144  # ISO screw clearance
        values[:6] = [0, tip, 0, 0, 0, 0]
    elif typ == 'counterbore':
        generic, fastener = 0, 139  # ISO socket head cap
        values[:11] = [op['cb_dia']*MM, op['cb_depth']*MM, 0, 0, tip, 0, 0, 0, 0, 0, 0]
    else:
        generic, fastener = 1, 140  # ISO socket countersunk flat head
        values[:9] = [op['cs_dia']*MM, math.radians(op['cs_angle']), 0, 0, tip, 0, 0, -1, 0]
    return (generic, 8, fastener, 'M5', 1 if op.get('through_all') else 0,
            op['dia']*MM, op.get('depth', 0)*MM, -1, *values, '', False,
            False, True, False, False, False)


def chamfer_arguments(op):
    mode = op.get('mode', 'distance')
    options = 4 | (1 if op.get('flip') else 0)
    if mode == 'two_distances':
        # Revision 34.4.0 returned no feature for the legacy layout (distances
        # only in VertexChamDist1/2, Width=0) while distance-angle chamfers
        # built. The API Help names Width and OtherDist as the two distances
        # of swChamferDistanceDistance; fill both slot pairs on every revision.
        return (options, 2, op['d1']*MM, 0, op['d2']*MM, op['d1']*MM, op['d2']*MM, 0)
    return (options, 1, op['d1']*MM, math.radians(op.get('angle', 45)), 0, 0, 0, 0)


def expression_value(expression, parameters, error=RuntimeError):
    """Evaluate a driving expression (+ - * / parentheses, numbers, parameter names) in mm."""
    if not re.fullmatch(r'[A-Za-z0-9_+\-*/(). ]+', expression):
        raise error('driving expression ' + repr(expression) + ' uses characters other than names, numbers and + - * / ( )')
    unknown = [n for n in re.findall(r'[A-Za-z_][A-Za-z0-9_]*', expression) if n not in parameters]
    if unknown:
        raise error('driving expression ' + repr(expression) + ' uses undefined parameter ' + unknown[0])
    try:
        value = eval(re.sub(r'[A-Za-z_][A-Za-z0-9_]*', lambda m: repr(float(parameters[m.group(0)])), expression), {'__builtins__': {}}, {})
    except Exception as exc:
        raise error('driving expression ' + repr(expression) + ' cannot be evaluated: ' + type(exc).__name__)
    return float(value)


def equation_text(target, expression):
    return '"%s" = %s' % (target, re.sub(r'[A-Za-z_][A-Za-z0-9_]*', lambda m: '"%s"' % m.group(0), expression))


def double_array(values):
    import pythoncom
    from win32com.client import VARIANT
    return VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, tuple(values))


def object_array(items):
    # An array of COM objects (components, features): the VT_ARRAY | VT_DISPATCH the assembly API takes.
    import pythoncom
    from win32com.client import VARIANT
    return VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_DISPATCH, tuple(items))


def string_array(items):
    import pythoncom
    from win32com.client import VARIANT
    return VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_BSTR, tuple(items))


def int_array(items):
    import pythoncom
    from win32com.client import VARIANT
    return VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_I4, tuple(items))


def endpoint_radii(edge, op):
    vertices = [edge.GetStartVertex(), edge.GetEndVertex()]
    if any(v is None for v in vertices):
        raise RuntimeError('variable fillet requires two edge vertices')
    parameters = [op['r_start'], op['r_end']]
    radii = []
    for vertex in vertices:
        matches = [p for p in parameters if math.dist(vertex.GetPoint(), xyz(p['at'])) <= TOL]
        if len(matches) != 1:
            raise RuntimeError('variable fillet radius position must match one edge endpoint')
        radii.append(matches[0]['r']*MM)
    if math.dist(vertices[0].GetPoint(), vertices[1].GetPoint()) <= TOL:
        raise RuntimeError('variable fillet needs distinct endpoints')
    return double_array(radii)


def drawing_axis(matrix):
    """The model axis a drawing view looks along (0, 1, 2), from IView.ModelToViewTransform.ArrayData.

    Row-vector convention (as every transform here): view = (model x R) * scale + t, so the view's z
    axis is column 2 of R. Round 8 (field, 34.4.0): the view projected beside the Top view has the rows
    (0,0,1), (-1,0,0), (0,-1,0), so its z column names X and its z row names Y; the old "column and row
    must agree" test failed a perfectly good Right view. The rotation must be a signed axis permutation
    (every row and every column holds exactly one +-1 and zeros, within 1e-9); anything else (a tilted or
    oblique view) fails. The convention is confirmed by the same field data: the view's origin offset
    (0.16, 0.15, 0) m is the model box centre run through the rows as row vectors, at the sheet position
    the view was placed at."""
    if not matrix_usable(matrix):
        raise RuntimeError('the drawing view transform is not a rotation: ' + repr(tuple(matrix)))
    rotation = tuple(float(v) for v in matrix[0:9])
    for line in (rotation[0:3], rotation[3:6], rotation[6:9],
                 rotation[0::3], rotation[1::3], rotation[2::3]):
        ones = [v for v in line if abs(abs(v) - 1) <= 1e-9]
        zeros = [v for v in line if abs(v) <= 1e-9]
        if len(ones) != 1 or len(zeros) != 2:
            raise RuntimeError('the drawing view is not an axis-aligned view: its rotation is not a signed axis permutation: %s' % (rotation,))
    return next(i for i in range(3) if abs(rotation[3 * i + 2]) > 0.5)


def view_to_model(matrix, point):
    """Undo IView.ModelToViewTransform for a point (row-vector convention, orthonormal rotation)."""
    v = [(point[j] - matrix[9 + j]) / matrix[12] for j in range(3)]
    return tuple(sum(v[j] * matrix[3 * i + j] for j in range(3)) for i in range(3))


def flat(point, drop):
    return tuple(point[i] for i in range(3) if i != drop)


def near(a, b, tol=1e-6):
    return all(abs(x - y) <= tol for x, y in zip(a, b))


def drawing_edges(view, bbox):
    """The visible line and circle edges of a drawing view, in model meters, flattened along the
    view's axis. Entity coordinates are taken as model coordinates; when they do not all lie inside
    the model's box they are tried as view coordinates (undoing the view transform), and when that
    fails too the recipe fails naming both. Returns (records, drop axis, space name)."""
    name = view.GetName2()
    matrix = tuple(float(v) for v in view.ModelToViewTransform.ArrayData)
    drop = drawing_axis(matrix)
    raw = view.GetVisibleEntities2(None, swViewEntityType_Edge)
    entities = list(raw or ())
    if not entities:
        raise RuntimeError('%s: GetVisibleEntities2 returned no edges' % name)
    found = []
    for entity in entities:
        curve = entity.GetCurve()
        if curve is None:
            continue
        if curve.IsLine():
            found.append(dict(kind='line', entity=entity, points=[tuple(entity.GetStartVertex().GetPoint()),
                                                                     tuple(entity.GetEndVertex().GetPoint())]))
        elif curve.IsCircle():
            # ICurve.CircleParams (SolidWorks API help, "ICurve::CircleParams"): center x, y, z, axis x, y, z, radius.
            parameters = tuple(curve.CircleParams)
            found.append(dict(kind='circle', entity=entity, points=[tuple(parameters[0:3])], radius=parameters[6], axis=tuple(parameters[3:6]), raw=parameters))
    if not found:
        raise RuntimeError('%s: none of its %d visible edges is a line or a circle' % (name, len(entities)))
    low, high = ([c * MM for c in row] for row in bbox)
    def inside(point):
        return all(low[i] - 1e-6 <= point[i] <= high[i] + 1e-6 for i in range(3))
    for space, convert in (('model', lambda p: p), ('view', lambda p: view_to_model(matrix, p))):
        if all(inside(convert(p)) for record in found for p in record['points']):
            break
    else:
        sample = found[0]['points'][0]
        raise RuntimeError('%s: the visible edge points lie outside the model box %s mm as model coordinates and as view coordinates '
                           '(first point %s, transform %s)' % (name, bbox, sample, matrix))
    for record in found:
        record['flat'] = [flat(convert(p), drop) for p in record['points']]
        if record['kind'] == 'circle':
            # The circle's axis in model space (a view-space axis is only rotated, never scaled or moved), and whether the view looks straight down it:
            # then the circle shows as a circle; otherwise (edge-on) it shows as a straight line through its center, 2 x radius long. An axis that is
            # zero or not a unit vector, or that is neither along the view's axis nor across it, is unknown (face_on None): never taken for either.
            axis = record['axis']
            if space == 'view':
                axis = tuple(sum(axis[j] * matrix[3 * i + j] for j in range(3)) for i in range(3))
            size = math.sqrt(sum(c * c for c in axis))
            if abs(size - 1) > 1e-6:
                record['face_on'] = None
            elif abs(abs(axis[drop]) - 1) <= 1e-6:
                record['face_on'] = True
            elif abs(axis[drop]) <= 1e-6:
                record['face_on'] = False
            else:
                record['face_on'] = None
            record['flat_axis'] = flat(axis, drop)
    return found, drop, space


def dimension_plan(records, first, second):
    """The one or two edges whose selection makes SolidWorks measure the distance between two points
    (flattened, metres): a line whose two ends are the points (its length), else two references, each a
    circle centred on its point or a line through it that is perpendicular to the measuring direction.
    None when the view cannot show it. This is the plan D05a has always made, and it is tried first.

    Only when it finds nothing, two more forms are tried (their records are copies marked with `rung`, the mitigation name; the axis of a
    circle, ICurve.CircleParams[3:6], decides: a zero or non-unit axis is unknown and no circle is taken for either):
    a circle seen face-on whose diameter the points are the ends of (selected alone, IModelDoc2.AddDimension2 adds a diameter dimension),
    and circles seen edge-on, each the straight line through its centre 2 x radius long, as references (SolidWorks dimensions two circle
    edges between their centres, which is the distance between the lines they show)."""
    delta = (second[0] - first[0], second[1] - first[1])
    length = math.hypot(*delta)
    if length < 1e-9:
        raise RuntimeError('the two dimension points coincide in the view: %s' % (first,))
    unit = (delta[0] / length, delta[1] / length)
    lines = [r for r in records if r['kind'] == 'line']
    for record in lines:
        a, b = record['flat']
        if (near(a, first) and near(b, second)) or (near(a, second) and near(b, first)):
            return [record]

    def line_reference(point):
        for record in lines:
            a, b = record['flat']
            run = (b[0] - a[0], b[1] - a[1])
            size = math.hypot(*run)
            if size < 1e-9 or abs(run[0] * unit[0] + run[1] * unit[1]) > 1e-6 * size:
                continue
            along = ((point[0] - a[0]) * run[0] + (point[1] - a[1]) * run[1]) / (size * size)
            off = abs((point[0] - a[0]) * run[1] - (point[1] - a[1]) * run[0]) / size
            if -1e-9 <= along <= 1 + 1e-9 and off <= 1e-6:
                return record
        return None

    def reference(point):
        for record in records:
            if record['kind'] == 'circle' and near(record['flat'][0], point):
                return record
        return line_reference(point)

    one, two = reference(first), reference(second)
    if one is not None and two is not None and one is not two:
        return [one, two]
    for record in records:
        if record['kind'] == 'circle' and record.get('face_on') is True and abs(2 * record['radius'] - length) <= 1e-6 \
                and near(record['flat'][0], ((first[0] + second[0]) / 2, (first[1] + second[1]) / 2)):
            return [dict(record, rung='drawing-dimension-circle-diameter')]

    def rim_reference(point):
        for record in records:
            if record['kind'] == 'circle' and record.get('face_on') is False:
                centre, axis = record['flat'][0], record['flat_axis']
                run = (point[0] - centre[0], point[1] - centre[1])
                # The line it shows runs along (-axis y, axis x); it is perpendicular to the measuring direction when that is the axis's own.
                if abs(-axis[1] * unit[0] + axis[0] * unit[1]) <= 1e-6 and abs(run[0] * axis[0] + run[1] * axis[1]) <= 1e-6 \
                        and abs(-run[0] * axis[1] + run[1] * axis[0]) <= record['radius'] + 1e-9:
                    return dict(record, rung='drawing-dimension-edge-on-circles')
        return None

    one, two = rim_reference(first), rim_reference(second)
    if one is None and two is None:
        return None
    one = one or reference(first)
    two = two or reference(second)
    return [one, two] if one is not None and two is not None and one['entity'] is not two['entity'] else None


def drawing_dimension_values(drawing):
    """Every display dimension in the drawing, read from the drawing itself: (view name, millimeters)."""
    found = []
    view = drawing.GetFirstView()
    while view is not None:
        display = view.GetFirstDisplayDimension5()
        while display is not None:
            found.append((view.GetName2(), float(display.GetDimension2(0).SystemValue) / MM))
            display = display.GetNext3()
        view = view.GetNextView()
    return found


def part_geometry_depth(model):
    """The depth of a part from its own geometry (meters): the z extent of its first solid body, IPartDoc.GetBodies2 + IBody2.GetBodyBox
    (x low, y low, z low, x high, y high, z high); if no body gives a box, IPartDoc.GetPartBox(True). The arbiter of a configuration's depth
    (field 2026.11.24.3: a dimension handle read the last value written in every configuration)."""
    box, reason = None, ''
    try:
        bodies = api_interface(model, 'PartDoc').GetBodies2(swSolidBody, True) or ()
        for body in bodies:
            box = body.GetBodyBox()
            break
    except Exception as exc:
        reason = diagnostic_error(exc)
    if box is None:
        try:
            box = api_interface(model, 'PartDoc').GetPartBox(True)
        except Exception as exc:
            raise RuntimeError('the part has no box to read its depth from (GetBodyBox: %s; GetPartBox: %s)' % (reason or 'no body', diagnostic_error(exc)))
    return float(box[5]) - float(box[2])


def activate_configuration(model, name, what):
    """IModelDoc2.ShowConfiguration2 with the active configuration checked first.

    Round 8 (field, 34.4.0, A08a/A08b): ShowConfiguration2 returned False for the configuration that was already active
    (the new configuration right after AddConfiguration, and the one a reopened file starts in), though switching to
    another configuration returned True each time. So an already-active configuration is not asked for again, and a
    False return counts only when the active configuration is not the wanted one afterwards."""
    manager = model.ConfigurationManager
    if str(manager.ActiveConfiguration.Name) == name:
        record_mitigation('showconfiguration-already-active', always=True)
        return
    shown = model.ShowConfiguration2(name)
    now = str(manager.ActiveConfiguration.Name)
    if now == name:
        if not shown:
            record_mitigation('showconfiguration-false-but-active', primary_failed=True, always=True)
            mitigations['showconfiguration-false-but-active']['fallback_ok'] += 1
        return
    raise RuntimeError('cannot activate %s %r: ShowConfiguration2 returned %s and the active configuration is %r' % (what, name, bool(shown), now))


def expected_poses(design):
    """{label: (translation mm, rotation R or None)} of the top-level components in the answer key: R only where the key scores it."""
    key = design.get('placements') or {}
    poses = {}
    for item in key.get('instances', ()):
        if '/' in item['path'] or '#' in item['path'] or item.get('suppressed'):
            continue
        scored = key.get('score_R', True) and item.get('R_scored', True)
        poses[item['path']] = ([float(v) for v in item['t']] if key.get('score_t', True) else None, [[float(v) for v in row] for row in item['R']] if scored else None)
    return {label: pose for label, pose in poses.items() if pose[0] is not None}


def final_mates(ops):
    """The names of the last constraint of each moving component: the pose is judged after it where the component was not inserted at its pose."""
    last = {}
    for op in ops:
        if op['kind'] == 'assembly' and 'constraint' in op and op['constraint'].get('moving'):
            last[op['constraint']['moving']] = op['constraint']['name']
    return set(last.values())


class Builder:
    def __init__(self, app, doc, folder=None):
        self.app, self.doc = app, doc
        self.folder = folder
        self.loaded = []
        self.components = {}
        self.refs = {}
        self.last = None
        self.index = 0
        self.three_d = False
        self.sketch_plane = ''
        self.matrix_logged = False
        self.profile_plane = None
        self.sheet = None
        self.k_failure = None
        self.flange_axis = None
        self.probe_note = ''
        self.parameters = {}
        self.driven = []
        self.width_dimension = None
        self.state_checks = []
        self.drawing_interface = None
        self.curves = set()
        self.helix_start = self.helix_tangent = self.helix_end = self.helix_end_tangent = None
        self.diag = {}
        self.circle_radius = 0.0
        # Round 19 (A11 and up): the pose each component was inserted at (the ArrayData it was given), the subassembly file of a
        # component that is one, the local instance names of every subassembly built (trees[file] = {label: (Name2, file or None, the pose it was inserted at)}),
        # the sub files written beside the top file, named mates, and the read-back report.
        self.poses, self.files, self.trees, self.extra_files = {}, {}, {}, []
        self.mate_features, self.wanted_mates = {}, set()
        self.placement_report = ''
        # Round 19b: component pattern instances (label -> [seed, #2, ...]), the configuration each placed part references, the part file
        # each insert was made from, and the recipe each part came from.
        self.patterns, self.config_of, self.part_files, self.recipe_of = {}, {}, {}, {}
        # Round 19c: the pose each top-level component must have (the answer key's, {label: (t mm, R or None)}; where there is none, the pose it
        # was inserted at), what each limit mate stored (limit_notes) and whether one could not be stored (limit_degraded).
        self.expected, self.limit_notes, self.limit_degraded, self.final_mates = {}, [], False, set()
        # Round 20: the form of MirrorComponents3 that made a component last (the next call starts there).
        self.mirror_form = 0
        # Round 20: the parts a `move` dragged: path -> (GetTotalTransform t0 mm, box center b0 mm) from before the move.
        self.moved = {}
        # Round 21: the route (CHILD_ROUTES) by which a dragged part was found in the top assembly: path -> route number (0 where none was chosen).
        self.child_routes = {}

    def reference(self, name):
        return self.last if name in (None, 'last') else self.refs[name]

    def dimension(self, segment, value, position):
        self.doc.ClearSelection2(True)
        check(segment.Select4(False, None), 'dimension segment selection failed')
        dim = check(self.doc.AddDimension2(*position), 'dimension creation failed')
        dimension = check(dim.GetDimension2(0), 'dimension value unavailable')
        dimension.SystemValue = value
        return dimension

    def add_equation(self, text):
        manager = check(self.doc.GetEquationMgr(), 'GetEquationMgr returned nothing')
        index = manager.Add2(manager.GetCount(), text, True)
        if index < 0:
            raise RuntimeError('IEquationMgr.Add2 rejected the equation ' + text)
        return index

    def drive(self, dimension, expression, label):
        """Link a dimension to a global-variable expression and remember what it must evaluate to."""
        text = equation_text(check(dimension.FullName, 'dimension name unavailable'), expression)
        self.add_equation(text)
        self.driven.append((dimension, expression_value(expression, self.parameters)*MM, label + ': ' + text))

    def verify_equations(self):
        """After the rebuild every driven dimension must hold the expression's value."""
        for dimension, expected, label in self.driven:
            measured = float(dimension.SystemValue)
            if abs(measured - expected) > 1e-9:
                raise RuntimeError('equation did not drive its dimension: %s; dimension is %.9g m, expected %.9g m' % (label, measured, expected))

    def point(self, point):
        if self.three_d:
            return xyz(point)
        transform = self.doc.SketchManager.ActiveSketch.ModelToSketchTransform
        utility = self.app.GetMathUtility()
        math_point = check(utility.CreatePoint(double_array(xyz(point))), 'math point creation failed')
        transformed = check(math_point.MultiplyTransform(transform), 'math point transform failed')
        # Revision 34.4.0 and 31.5.0 (cvl, SolidWorks 2023) both returned (0,0,0)
        # for transformed points off the XY plane: recover on every revision.
        record_mitigation('arraydata-copy-always')
        values = tuple(float(v) for v in transformed.ArrayData)[:3]
        model = xyz(point)
        if values == (0.0, 0.0, 0.0) and any(model):
            return self.recover_point(model, transform)
        return self.checked_point(model, values, transform)

    def checked_point(self, model, values, transform):
        """Round 3 on revision 34.4.0: P09's sketch on the +Y end face built its boss
        centred at z = 0 instead of z = 5 with no zero detected, so a partly wrong
        transformed point gets past the all-zero test. The matrix path was right for
        all 28 recovered points: cross-check every point and trust the matrix."""
        try:
            matrix = tuple(float(v) for v in transform.ArrayData)
        except Exception:
            return values
        if not matrix_usable(matrix):
            return values
        local = matrix_point(matrix, model)
        # All three coordinates: cvl's revision 31.5.0 W01f center was off the profile plane (sketch z -7.9e-4 m).
        if math.dist(local[:3], values[:3]) <= 1e-9:
            return values
        record_mitigation('localpoint-arraydata-mismatch')
        fmt = lambda vs: ','.join('%.9g' % v for v in vs)
        self.note('localpoint-arraydata-mismatch model(m)=%s plane=%s arraydata=%s matrix-result=%s matrix=%s'
                  % (fmt(model), self.sketch_plane, fmt(values), fmt(local), fmt(matrix)))
        return local

    def recover_point(self, model, transform):
        """Revision 34.4.0 returned (0,0,0) for every transformed sketch point.

        A non-zero model point that maps to exactly zero is only genuine at the
        sketch origin. Otherwise use the transform's own matrix, then the exact
        default-plane mapping; never draw a face sketch at its origin."""
        planar = self.sketch_plane in PLANE_MAP
        mapped = plane_map(self.sketch_plane, model) if planar else None
        if planar and math.hypot(mapped[0], mapped[1]) <= 1e-12:
            return mapped
        record_mitigation('localpoint-zero-detected')
        matrix = None
        try:
            matrix = tuple(float(v) for v in transform.ArrayData)
        except Exception:
            matrix = None
        note = 'model(m)=%s plane=%s' % (','.join('%.9g' % v for v in model), self.sketch_plane)
        if not self.matrix_logged:
            note += ' matrix=' + (','.join('%.9g' % v for v in matrix) if matrix else 'unavailable')
            self.matrix_logged = True
        local = matrix_point(matrix, model) if matrix_usable(matrix) else None
        if local is not None and planar and math.dist(local[:2], mapped[:2]) > 1e-9:
            record_mitigation('localpoint-matrix-mismatch')
            note += ' matrix-result=%s planemap=%s' % (','.join('%.9g' % v for v in local), ','.join('%.9g' % v for v in mapped))
            local = None
        if local is not None:
            record_mitigation('localpoint-matrix')
            self.note('localpoint-matrix ' + note)
            return local
        if planar:
            record_mitigation('localpoint-planemap')
            self.note('localpoint-planemap ' + note)
            return mapped
        self.note('localpoint-refused ' + note)
        raise RuntimeError('sketch on a model face: SolidWorks returned (0,0,0) sketch coordinates for model point '
                           + ','.join('%.9g' % v for v in model) + ' m and its ModelToSketchTransform matrix is unusable;'
                           ' refusing to draw at the sketch origin')

    def note(self, text):
        if self.folder is not None:
            entry = dict(time=time.strftime('%Y-%m-%dT%H:%M:%S%z'), builder=BUILDER_VERSION,
                         recipe=current_identity, step='LocalPoint', Erl=0,
                         **{'Err.Number': 0, 'Err.Description': text})
            with (self.folder / 'FixtureBuilder.log').open('a', encoding='utf-8') as stream:
                stream.write(dump_json(entry) + '\n')

    def log(self, label, text):
        if self.folder is not None:
            log_line(self.folder, label, text)

    def select_feature(self, feature, append, mark, label, by_name_type=None):
        """Select a tree feature and CONFIRM it by the selection count, not by Select2's return value.

        Round 9: Select2 may return False yet select (as Select4 does on SolidWorks 2026), or select nothing; the
        fallback selects the feature by name and type (for a helix, REFERENCECURVES) with SelectByID2."""
        doc = self.doc
        manager = doc.SelectionManager
        before = manager.GetSelectedObjectCount2(-1) if append else 0
        selected = feature.Select2(append, mark)
        after = manager.GetSelectedObjectCount2(-1)
        if selected or after == before + 1:
            if not selected:
                record_mitigation('feature-select2-false-but-selected', primary_failed=True, always=True)
                mitigations['feature-select2-false-but-selected']['fallback_ok'] += 1
            return
        if by_name_type:
            record_mitigation('feature-select-by-name', primary_failed=True, always=True)
            doc.Extension.SelectByID2(feature.Name, by_name_type, 0.0, 0.0, 0.0, append, mark, None, 0)
            if manager.GetSelectedObjectCount2(-1) == before + 1:
                mitigations['feature-select-by-name']['fallback_ok'] += 1
                return
        raise RuntimeError(label + ' selection failed' + selection_summary(doc))

    def select_start_point(self, point):
        """Select the point at a model position (the helix start) as the second selection, confirmed by the count."""
        doc = self.doc
        manager = doc.SelectionManager
        tried = []
        for index, kind in enumerate(('VERTEX', 'POINT', 'EXTSKETCHPOINT')):
            before = manager.GetSelectedObjectCount2(-1)
            returned = doc.Extension.SelectByID2('', kind, float(point[0]), float(point[1]), float(point[2]), True, 1, None, 0)
            grew = manager.GetSelectedObjectCount2(-1) - before
            tried.append('%s returned %s, selected %d' % (kind, bool(returned), grew))
            if grew == 1:
                if index:
                    record_mitigation('start-point-select-type', primary_failed=True, always=True)
                    mitigations['start-point-select-type']['fallback_ok'] += 1
                return kind
        raise RuntimeError('the helix start point could not be selected at (%s) mm (%s)%s'
                           % (', '.join('%.6g' % (v/MM) for v in point), '; '.join(tried), selection_summary(doc)))

    def new_feature_after(self, before_name, api, wanted, candidate=None, detail=''):
        """The feature an API call just created, or an explicit failure when it created none of the wanted kind."""
        feature = candidate if candidate is not None else newest_feature(self.doc)
        kind = str(feature.GetTypeName2()) if feature is not None else 'nothing'
        name = '' if feature is None else feature.Name
        shown = repr(name)
        if feature is None or name == before_name or not re.search(wanted, kind, re.I):
            set_step(api, 'new_feature_after')
            raise RuntimeError('%s created no %s feature (the newest feature is %s %s)%s%s'
                               % (api, wanted.replace('|', ' or '), kind, shown, detail, selection_summary(self.doc)))
        return feature

    def feature_name(self):
        feature = newest_feature(self.doc)
        return '' if feature is None else feature.Name

    def helix_readback(self, feature, plan, label):
        """Log the definition SolidWorks shows for the helix (Height, Pitch, Revolution ...), then fail if it differs."""
        data = feature.GetDefinition()
        if data is None:
            self.log('helix read-back', label + ': the helix definition is unavailable (IFeature.GetDefinition returned nothing)')
            return
        values = {}
        for member in ('DefinedBy', 'Height', 'Pitch', 'Revolution', 'StartingAngle', 'ReverseDirection', 'Clockwise', 'Taper',
                       'TaperAngle', 'TaperOutward', 'VariablePitch'):
            try:
                values[member] = getattr(data, member)
            except Exception:
                values[member] = None
        count = 'n/a'
        if plan['regions']:
            try:
                count = str(int(data.PitchCount))
            except Exception:
                count = 'unreadable'
        number = lambda key, scale=1.0: 'unreadable' if values[key] is None else '%.9g' % (float(values[key])*scale)
        text = ('%s: DefinedBy=%s Height=%s mm Pitch=%s mm Revolution=%s StartingAngle=%s deg Clockwise=%s ReverseDirection=%s Taper=%s '
                'TaperAngle=%s deg TaperOutward=%s VariablePitch=%s PitchCount=%s'
                % (label, values['DefinedBy'], number('Height', 1000), number('Pitch', 1000), number('Revolution'),
                   number('StartingAngle', 180/math.pi), values['Clockwise'], values['ReverseDirection'], values['Taper'],
                   number('TaperAngle', 180/math.pi), values['TaperOutward'], values['VariablePitch'], count))
        self.log('helix read-back', text)
        problems = []
        for member, wanted in sorted(plan['expect'].items()):
            if values[member] is not None and abs(float(values[member]) - wanted) > (1e-6 if member == 'Revolution' else 1e-9):
                problems.append('%s %.9g, expected %.9g' % (member, float(values[member]) * (1 if member == 'Revolution' else 1000), wanted * (1 if member == 'Revolution' else 1000)))
        if plan['regions'] and values['VariablePitch'] is not None and not values['VariablePitch']:
            problems.append('VariablePitch False, expected a variable-pitch helix')
        if plan['regions'] and count.isdigit() and int(count) != len(plan['regions']):
            problems.append('PitchCount %s, expected %d regions' % (count, len(plan['regions'])))
        if problems:
            raise RuntimeError('the %s SolidWorks built differs from the recipe: %s (%s)' % (label, '; '.join(problems), text))

    def helix_spiral(self, p):
        """IModelDoc2.InsertHelix (constant pitch, taper, spiral) or the IFeatureManager variable-pitch sequence."""
        doc, fm = self.doc, self.doc.FeatureManager
        plan = helix_plan(p)
        label = '%s %s' % (p['kind'], p['name'])
        doc.ClearSelection2(True)
        self.select_feature(check(self.refs.get(p['sketch']), 'helix sketch ' + p['sketch'] + ' was not built'), False, 0, 'helix sketch')
        before_name = self.feature_name()
        if plan['regions']:
            regions = plan['regions']
            # Round 13: the Round 10-12 sequences (FirstPitchAndDiameter after Insert, one segment per later region, HeightAndPitch or
            # PitchAndRevolution) returned True from every call and End made no feature. The candidates differ in the order of the calls, the first
            # region and the Helixdef; every call's return and the selection before End go into the probe note.
            candidate = probe_candidate if probe_candidate in VARIABLE_HELIX_CANDIDATES else VARIABLE_HELIX_CANDIDATES[0]
            defined = swHelixDefinedBy_HeightAndRevolution if candidate == 'height-revolution-rebuild' else swHelixDefinedBy_HeightAndPitch
            if candidate == 'height-revolution-rebuild':
                doc.ClearSelection2(True)
                name = check(self.refs.get(p['sketch']), 'helix sketch ' + p['sketch'] + ' was not built').Name
                doc.Extension.SelectByID2(name, 'SKETCH', 0.0, 0.0, 0.0, False, 0, None, 0)
                if doc.SelectionManager.GetSelectedObjectCount2(-1) != 1:
                    raise RuntimeError('the helix sketch %r could not be selected by name' % name + selection_summary(doc))
            heights, total = [0.0], 0.0
            for (r0, p0, _d0), (r1, p1, _d1) in zip(regions, regions[1:]):
                total += (p0 + p1) / 2 * (r1 - r0)
                heights.append(total)
            self.probe_note = ''
            self.probe_add('%s: Helixdef %d' % (candidate, defined))
            returns = []
            if candidate == 'first-pitch-before-insert':
                returns.append('F=' + self.helix_call('AddVariablePitchHelixFirstPitchAndDiameter', lambda: fm.AddVariablePitchHelixFirstPitchAndDiameter(regions[0][1], regions[0][2])))
            returns.append('I=' + self.helix_call('InsertVariablePitchHelix', lambda: fm.InsertVariablePitchHelix(plan['reverse'], plan['clockwise'], defined, plan['start'])))
            if candidate == 'segments-only-height-pitch':
                # The first region as an ordinary segment at height 0.
                returns.append('S0=' + self.helix_call('AddVariablePitchHelixSegment', lambda: fm.AddVariablePitchHelixSegment(0.0, regions[0][2], regions[0][1])))
            elif candidate != 'first-pitch-before-insert':
                returns.append('F=' + self.helix_call('AddVariablePitchHelixFirstPitchAndDiameter', lambda: fm.AddVariablePitchHelixFirstPitchAndDiameter(regions[0][1], regions[0][2])))
            for index, (revolutions, pitch, diameter) in enumerate(regions[1:], 1):
                returns.append('S%d=%s' % (index, self.helix_call('AddVariablePitchHelixSegment', lambda: fm.AddVariablePitchHelixSegment(heights[index], diameter, pitch))))
            self.probe_add(' '.join(returns))
            if candidate == 'height-revolution-rebuild':
                self.probe_add('rebuild=' + str(doc.ForceRebuild3(True)))
            self.probe_add(self.helix_state(doc, before_name))
            candidate_feature = fm.EndVariablePitchHelix()
            self.probe_add('End=' + ('feature' if candidate_feature is not None else 'none'))
            feature = self.new_feature_after(before_name, 'EndVariablePitchHelix', 'helix|spiral', candidate_feature)
        else:
            doc.InsertHelix(plan['reverse'], plan['clockwise'], plan['tapered'], plan['outward'], plan['defined'], plan['height'],
                            plan['pitch'], plan['revolutions'], plan['taper'], plan['start'])
            feature = self.new_feature_after(before_name, 'InsertHelix', 'helix|spiral')
        self.helix_readback(feature, plan, label)
        self.curves.add(p['name'])
        self.refs[p['name']] = feature
        return feature

    def probe_add(self, text):
        """Append to the probe note (kept even when the candidate fails)."""
        self.probe_note = (self.probe_note + '; ' if self.probe_note else '') + text

    def helix_call(self, name, call):
        """One variable-pitch API call that can never be fatal: its return as T / F / '-' (nothing), or the exception class."""
        try:
            returned = call()
        except Exception as exc:
            return 'ERR(%s)' % type(exc).__name__
        self.false_call(name, returned)
        return '-' if returned is None else ('T' if returned else 'F')

    def helix_state(self, doc, before_name):
        """Selection and sketch state just before EndVariablePitchHelix: what is selected (type letter + mark), whether a sketch is open."""
        try:
            editing = 'no' if doc.SketchManager.ActiveSketch is None else 'yes'
        except Exception:
            editing = '?'
        return '%s edit=%s newest=%s' % (selection_detail(doc), editing, self.feature_name())

    def false_call(self, name, returned):
        """A Boolean API call that returned False: note it and go on; the created feature and its read-back decide."""
        if returned is False:
            record_mitigation('variable-helix-call-returned-false', always=True)
            self.log('helix', name + ' returned False; continuing, the helix feature and its read-back decide')

    def curve_start(self, feature):
        """The start point and unit tangent (meters) of a helix or spiral, evaluated on the curve SolidWorks built: the feature's
        IReferenceCurve, its first edge's ICurve at the start parameter (ICurve.GetEndParams, ICurve.Evaluate2 with one derivative)."""
        reference = check(feature.GetSpecificFeature2(), 'the helix feature has no reference curve (GetSpecificFeature2 returned nothing)')
        edge = check(reference.GetFirstSegment(), 'the helix has no first segment (IReferenceCurve.GetFirstSegment returned nothing)')
        curve = check(edge.GetCurve(), 'the helix edge has no curve (IEdge.GetCurve returned nothing)')
        ends = curve.GetEndParams(None, None, None, None)
        start_parameter = float(ends[1]) if isinstance(ends, (tuple, list)) and len(ends) >= 3 else 0.0
        values = tuple(float(v) for v in check(curve.Evaluate2(start_parameter, 1), 'ICurve.Evaluate2 returned nothing'))
        if len(values) < 6:
            raise RuntimeError('ICurve.Evaluate2 returned %d values at the start parameter, expected the point and its first derivative' % len(values))
        length = math.sqrt(sum(v*v for v in values[3:6]))
        if length < 1e-12:
            raise RuntimeError('the helix has no tangent at its start parameter')
        return values[:3], tuple(v/length for v in values[3:6])

    def curve_segments(self, feature):
        """The edges of a helix or spiral in order (IReferenceCurve.GetFirstSegment, then GetNextSegment up to GetSegmentCount)."""
        reference = check(feature.GetSpecificFeature2(), 'the helix feature has no reference curve (GetSpecificFeature2 returned nothing)')
        edges = [check(reference.GetFirstSegment(), 'the helix has no first segment (IReferenceCurve.GetFirstSegment returned nothing)')]
        try:
            count = int(reference.GetSegmentCount())
        except Exception:
            count = 1
        for _ in range(count - 1):
            edge = reference.GetNextSegment()
            if edge is None:
                break
            edges.append(edge)
        return edges

    def curve_end(self, feature):
        """The end point and unit tangent (meters) of the last segment of a helix or spiral, at its end parameter."""
        curve = check(self.curve_segments(feature)[-1].GetCurve(), 'the helix edge has no curve (IEdge.GetCurve returned nothing)')
        ends = curve.GetEndParams(None, None, None, None)
        end_parameter = float(ends[2]) if isinstance(ends, (tuple, list)) and len(ends) >= 3 else 1.0
        values = tuple(float(v) for v in check(curve.Evaluate2(end_parameter, 1), 'ICurve.Evaluate2 returned nothing at the end parameter'))
        length = math.sqrt(sum(v*v for v in values[3:6]))
        if len(values) < 6 or length < 1e-12:
            raise RuntimeError('the helix has no usable tangent at its end parameter')
        return values[:3], tuple(v/length for v in values[3:6])

    def select_edge_vertex(self, feature, end):
        """The start vertex of the first edge (end False) or the end vertex of the last edge (end True) of the curve, selected by object
        (IVertex.Select4, mark 1): no view ray, so it cannot pick the other end of a helix that stands over its start."""
        doc = self.doc
        edges = self.curve_segments(feature)
        edge = edges[-1] if end else edges[0]
        vertex = check(edge.GetEndVertex() if end else edge.GetStartVertex(), 'the helix edge has no %s vertex' % ('end' if end else 'start'))
        data = doc.SelectionManager.CreateSelectData()
        data.Mark = 1
        before = doc.SelectionManager.GetSelectedObjectCount2(-1)
        vertex.Select4(True, data)
        if doc.SelectionManager.GetSelectedObjectCount2(-1) != before + 1:
            raise RuntimeError('the %s vertex of the helix could not be selected' % ('end' if end else 'start') + selection_summary(doc))
        return '%s vertex of the curve edge selected by object' % ('end' if end else 'start')

    def curve_length(self, feature):
        """Round 13 diagnostic (never fatal): the number of edges of the helix and their ICurve lengths (GetLength3 over the end parameters), mm."""
        try:
            edges = self.curve_segments(feature)
            total = 0.0
            for edge in edges:
                curve = check(edge.GetCurve(), 'the helix edge has no curve')
                ends = curve.GetEndParams(None, None, None, None)
                low, high = (float(ends[1]), float(ends[2])) if isinstance(ends, (tuple, list)) and len(ends) >= 3 else (0.0, 1.0)
                total += float(curve.GetLength3(low, high))
            self.diag['edges'], self.diag['length'] = len(edges), total / MM
        except Exception as exc:
            self.log('helix length', 'unavailable (%s)' % safe_error(exc))

    def circle_centre(self, segment):
        """Round 13 diagnostic (never fatal): where the circle center is after the Pierce relation (or without it): the sketch coordinates
        (ISketchPoint.X/Y/Z, m) and the model point behind them (mm), read through the sketch's own transform."""
        try:
            point = check(segment.GetCenterPoint2(), 'the circle center point is unavailable')
            local = (float(point.X), float(point.Y), float(point.Z))
            matrix = tuple(float(v) for v in self.doc.SketchManager.ActiveSketch.ModelToSketchTransform.ArrayData)
            model = tuple(v * 1000 for v in matrix_inverse_point(matrix, local)) if matrix_usable(matrix) else None
            self.diag['centre'] = model
            self.log('circle center', 'sketch (m) = %s; model (mm) = %s' % (unit_list(local), mm_list(model) if model else 'unknown'))
        except Exception as exc:
            self.log('circle center', 'unavailable (%s)' % safe_error(exc))

    def end_faces(self):
        """Round 13 diagnostic (never fatal): the center of the bounding box of every planar face of the swept body (mm): the two end caps of a
        tube. IFace2.GetBox is the box of the face, so a flat disc has its centre there."""
        try:
            centres = []
            for body in solid_bodies(self.doc):
                for face in body.GetFaces() or ():
                    if face.GetSurface().IsPlane():
                        box = tuple(float(v) for v in face.GetBox())
                        centres.append(tuple((box[i] + box[i+3]) / 2 * 1000 for i in range(3)))
            self.diag['faces'] = centres
            self.log('end faces', '%d planar face(s) at (mm) %s' % (len(centres), '; '.join(mm_list(c) for c in centres)))
        except Exception as exc:
            self.log('end faces', 'unavailable (%s)' % safe_error(exc))

    def diagnostics_note(self):
        """The probe note, at most 300 characters: helix length and edges, curve start/end with tangents, the profile plane (origin, normal, angle
        to the start tangent), the circle centre and the planar face centres of the sweep (all mm, tangents and normals unit)."""
        d, parts = self.diag, []
        if 'length' in d:
            parts.append('L=%.5g n=%d' % (d['length'], d['edges']))
        if self.helix_start is not None and 'start' in d:
            parts.append('S=%s t=%s' % (mm_list([v/MM for v in d['start']]), unit_list(d['start_tangent'])))
        if 'end' in d:
            parts.append('E=%s t=%s' % (mm_list([v/MM for v in d['end']]), unit_list(d['end_tangent'])))
        if 'plane' in d:
            origin, normal, degrees = d['plane']
            parts.append('P=%s n=%s a=%.3g' % (mm_list([v/MM for v in origin]), unit_list(normal), degrees))
        if d.get('centre'):
            parts.append('C=' + mm_list(d['centre']))
        if 'faces' in d:
            parts.append('F=' + ';'.join(mm_list(c) for c in d['faces'][:3]))
        parts.append('pierce=' + d.get('pierce', 'n/a'))
        return ' '.join(parts)[:300]

    def plane_normal_to_curve(self, p):
        """A reference plane perpendicular to the curve at its START, read from the curve (the recipe's start_point is only the
        expectation: when SolidWorks starts the helix elsewhere, the plane and the profile circle follow SolidWorks)."""
        doc = self.doc
        curve = check(self.refs.get(p['curve']), 'curve ' + p['curve'] + ' was not built')
        expected = xyz(p['start_point'])
        start, tangent = self.curve_start(curve)
        self.helix_start, self.helix_tangent = start, tangent
        self.diag = dict(start=start, start_tangent=tangent)
        try:
            self.helix_end, self.helix_end_tangent = self.curve_end(curve)
            self.diag.update(end=self.helix_end, end_tangent=self.helix_end_tangent)
        except Exception as exc:
            self.helix_end = self.helix_end_tangent = None
            self.log('helix end', 'the curve end is unavailable (%s)' % safe_error(exc))
        self.curve_length(curve)
        if 'length' in self.diag:
            self.log('helix length', '%d edge(s), ICurve length %.6g mm' % (self.diag['edges'], self.diag['length']))
        fmt = lambda values: ', '.join('%.9g' % (v/MM) for v in values)
        self.log('helix start', 'curve start (mm) = %s; tangent = %s; the recipe expected %s%s' % (
            fmt(start), ', '.join('%.6g' % v for v in tangent), fmt(expected),
            '' if math.dist(start, expected) <= 1e-6 else '; SolidWorks starts the curve elsewhere, the plane and the profile circle use its start'))
        is_probe, base, modifiers = plane_probe(probe_candidate)
        candidate = base if is_probe else 'curve-start-vertex'
        doc.ClearSelection2(True)
        self.select_feature(curve, False, 0, 'helix (curve for the plane)', 'REFERENCECURVES')
        first = swRefPlaneReferenceConstraint_Perpendicular
        second = swRefPlaneReferenceConstraint_Coincident
        if candidate == 'origin-on-curve':
            # The curve alone: OriginOnCurve | Perpendicular puts the plane normal to the curve at its start.
            first, second = swRefPlaneReferenceConstraint_Perpendicular | swRefPlaneReferenceConstraint_OptionOriginOnCurve, 0
            how = 'the helix only, constraint %d' % first
        elif candidate == '3d-sketch-point':
            how = self.select_sketch_point(start)
        elif candidate in ('edge-start-vertex', 'edge-end-vertex'):
            how = self.select_edge_vertex(curve, candidate == 'edge-end-vertex')
        else:
            how = 'start point selected as %s' % self.select_start_point(start)
        self.log('plane', '%s: %s' % (candidate, how))
        if is_probe:
            self.probe_note = self.diagnostics_note()
        summary = selection_summary(doc)
        before_name = self.feature_name()
        doc.FeatureManager.InsertRefPlane(first, 0.0, second, 0.0, 0, 0.0)
        feature = self.new_feature_after(before_name, 'InsertRefPlane', 'RefPlane', None, ' (perpendicular to the helix, coincident with its start; before the call)' + summary)
        self.refs[p['name']] = feature
        return feature

    def select_sweep_path(self, curve):
        """The helix as the sweep path (mark 4): the feature (as before), by name (SelectByID2 REFERENCECURVES), or every edge segment.
        Round 11: the sweep of W01b followed half a turn of four, W01f half a turn short; the mode is the part of the probe candidate after '+'."""
        doc = self.doc
        modifiers = plane_probe(probe_candidate)[2] if plane_probe(probe_candidate)[0] else frozenset()
        mode = 'path-by-name' if 'path-by-name' in modifiers else 'path-segments' if 'path-segments' in modifiers else ''
        before = doc.SelectionManager.GetSelectedObjectCount2(-1)
        if mode == 'path-by-name':
            doc.Extension.SelectByID2(curve.Name, 'REFERENCECURVES', 0.0, 0.0, 0.0, True, 4, None, 0)
            if doc.SelectionManager.GetSelectedObjectCount2(-1) != before + 1:
                raise RuntimeError('the sweep path %r could not be selected by name' % curve.Name + selection_summary(doc))
            self.log('sweep path', 'the helix selected by name')
        elif mode == 'path-segments':
            edges = self.curve_segments(curve)
            for edge in edges:
                data = doc.SelectionManager.CreateSelectData()
                data.Mark = 4
                edge.Select4(True, data)
            if doc.SelectionManager.GetSelectedObjectCount2(-1) != before + len(edges):
                raise RuntimeError('the %d edge segments of the sweep path could not all be selected' % len(edges) + selection_summary(doc))
            self.log('sweep path', '%d edge segment(s) of the helix selected' % len(edges))
        else:
            self.select_feature(curve, True, 4, 'sweep path', 'REFERENCECURVES')

    def select_sketch_point(self, point):
        """A 3D sketch point at the helix start, selected as the plane's second reference."""
        doc, sm = self.doc, self.doc.SketchManager
        sm.Insert3DSketch(True)
        check(create_entity(sm, 'CreatePoint', *point), 'sketch point creation failed')
        sm.Insert3DSketch(True)
        sketch = check(newest_feature(doc), 'the 3D sketch of the start point was not created')
        before = doc.SelectionManager.GetSelectedObjectCount2(-1)
        doc.Extension.SelectByID2('Point1@' + sketch.Name, 'EXTSKETCHPOINT', float(point[0]), float(point[1]), float(point[2]), True, 1, None, 0)
        if doc.SelectionManager.GetSelectedObjectCount2(-1) != before + 1:
            raise RuntimeError('the 3D sketch point of %s could not be selected' % sketch.Name + selection_summary(doc))
        return 'start point selected as EXTSKETCHPOINT on the 3D sketch ' + sketch.Name

    def verify_profile_plane(self):
        """The sketch plane must contain the helix start and be perpendicular to the helix there (1e-6 m, 1e-4 rad), by the sketch's
        own ModelToSketchTransform: the sketch z of the start is 0 and the sketch normal (column 3 of the rotation) is the tangent."""
        if self.helix_start is None:
            return
        matrix = tuple(float(v) for v in self.doc.SketchManager.ActiveSketch.ModelToSketchTransform.ArrayData)
        if not matrix_usable(matrix):
            raise RuntimeError('the profile plane transform is unusable, so the plane could not be checked against the helix start')
        local = matrix_point(matrix, self.helix_start)
        normal = (matrix[2], matrix[5], matrix[8])
        angle = math.acos(min(1.0, abs(sum(a*b for a, b in zip(normal, self.helix_tangent)))))
        self.log('profile plane', 'helix start in the sketch (m) = %.9g, %.9g, %.9g; the plane normal is %.3g rad off the helix tangent' % (local + (angle,)))
        self.diag['plane'] = (matrix_inverse_point(matrix, (0.0, 0.0, 0.0)), normal, math.degrees(angle))
        if plane_probe(probe_candidate)[0]:
            self.probe_note = self.diagnostics_note()
        if abs(local[2]) > 1e-6 and self.helix_end is not None:
            # Round 11 (field, W01a/c/d/e/g): the plane went through the curve END (SolidWorks picked the far vertex). A whole number of turns
            # has the same tangent there, so the plane is still a valid profile plane: put the circle where the plane is, and sweep from there.
            far = matrix_point(matrix, self.helix_end)
            far_angle = math.acos(min(1.0, abs(sum(a*b for a, b in zip(normal, self.helix_end_tangent)))))
            self.log('profile plane', 'helix END in the sketch (m) = %.9g, %.9g, %.9g; the plane normal is %.3g rad off the tangent there' % (far + (far_angle,)))
            if abs(far[2]) <= 1e-6:
                record_mitigation('profile-plane-through-curve-end', primary_failed=True, always=True)
                mitigations['profile-plane-through-curve-end']['fallback_ok'] += 1
                self.helix_start, self.helix_tangent, local, angle = self.helix_end, self.helix_end_tangent, far, far_angle
                self.log('profile plane', 'the plane passes through the curve END, so the profile circle goes there')
        if abs(local[2]) > 1e-6:
            raise RuntimeError('the profile plane does not contain the helix start: its sketch z is %.9g m at the helix start' % local[2])
        if angle > 1e-4:
            raise RuntimeError('the profile plane is not perpendicular to the helix: its normal is %.3g rad off the helix tangent at the start' % angle)

    def profile_centre(self, c):
        """The circle center in the tilted profile plane: it must lie in that plane (sketch z = 0); log where it is."""
        self.log('profile circle', 'center in the profile plane sketch (m) = %.9g, %.9g, %.9g' % tuple(c[:3]))
        if abs(c[2]) > 1e-6:
            raise RuntimeError('the profile plane does not contain the helix start: its sketch z is %.9g m at the circle center' % c[2])
        return (c[0], c[1], 0.0)

    def pierce(self, segment, curve):
        """Add a Pierce relation between the circle center and the helix. The center is already placed at the helix start by
        the plane transform, so a relation that cannot be added is logged and skipped, never fatal."""
        doc = self.doc
        try:
            doc.ClearSelection2(True)
            centre = check(segment.GetCenterPoint2(), 'the circle center point is unavailable')
            data = doc.SelectionManager.CreateSelectData()
            data.Mark = 0
            centre.Select4(False, data)
            curve.Select2(True, 0)
            held = doc.SelectionManager.GetSelectedObjectCount2(-1)
            if held != 2:
                raise RuntimeError('the selection holds %d entities, expected the center and the helix' % held)
            doc.SketchAddConstraints('sgATPIERCE')
            self.log('pierce', 'Pierce relation added between the circle center and the helix')
        except Exception as exc:
            record_mitigation('pierce-relation-skipped', primary_failed=True, always=True)
            mitigations['pierce-relation-skipped']['fallback_ok'] += 1
            self.log('pierce', 'Pierce relation not added (%s); the center stays where the plane transform put it, on the helix start' % safe_error(exc))
        finally:
            doc.ClearSelection2(True)

    def sketch(self, op):
        doc = self.doc
        self.three_d = op.get('three_d', False)
        doc.ClearSelection2(True)
        self.sketch_plane = ''
        self.profile_plane = None
        if op.get('three_d'):
            doc.SketchManager.Insert3DSketch(True)
        elif op.get('on_plane'):
            # Round 9: the plane normal to a helix, which is tilted off every principal plane.
            self.sketch_plane = 'on_plane'
            self.select_feature(check(self.refs.get(op['on_plane']), 'profile plane ' + op['on_plane'] + ' was not built'),
                                False, 0, 'profile plane')
        elif op.get('on_face'):
            self.sketch_plane = 'face'
            select(doc, resolve(doc, op['on_face']))
        else:
            # The first three RefPlane features are the document's principal planes,
            # independent of translated display names: XY, XZ, YZ.
            planes = []
            feature = doc.FirstFeature()
            while feature is not None:
                if feature.GetTypeName2() == 'RefPlane':
                    planes.append(feature)
                feature = feature.GetNextFeature()
            plane_name, offset = plane_parameters(op.get('plane', 'XY'))
            self.sketch_plane = plane_name
            self.profile_plane = (plane_name, offset)
            plane = planes[{'XY': 0, 'XZ': 1, 'YZ': 2}[plane_name]]
            check(plane.Select2(False, 0), 'plane selection failed')
            if offset:
                check(doc.FeatureManager.InsertRefPlane(8, offset*MM, 0, 0, 0, 0), 'reference plane creation failed')
                doc.ClearSelection2(True)
                check(newest_feature(doc).Select2(False, 0), 'offset plane selection failed')
        sm = doc.SketchManager
        if not op.get('three_d'):
            sm.InsertSketch(True)
        active = check(sm.ActiveSketch, 'sketch creation failed')
        for ent in op.get('entities', []):
            kind = ent.get('type', ent.get('kind', next(iter(ent))))
            ent = ent.get(kind, ent)
            if kind in ('rect_center', 'rect_2pt'):
                if kind == 'rect_center':
                    c = self.point(ent['c']); w = ent['w']*MM; h = ent['h']*MM
                    p, q = (c[0]-w/2, c[1]-h/2, 0), (c[0]+w/2, c[1]+h/2, 0)
                else:
                    p, q = self.point(ent['p1']), self.point(ent['p2'])
                segments = check(create_entity(sm, 'CreateCornerRectangle', *p, *q), 'rectangle creation failed')
                if op.get('dims', True):
                    width = self.dimension(segments[0], abs(q[0]-p[0]), (q[0], p[1]-0.005, 0))
                    self.dimension(segments[1], abs(q[1]-p[1]), (q[0]+0.005, q[1], 0))
                    if self.width_dimension is None:
                        self.width_dimension = width
            elif kind == 'circle':
                if op.get('on_plane'):
                    self.verify_profile_plane()  # first: it may move the profile point from the curve start to the curve end
                on_plane = bool(op.get('on_plane')) and self.helix_start is not None
                c = self.point([v/MM for v in self.helix_start] if on_plane else ent['c']); r = ent['r']*MM
                if op.get('on_plane'):
                    c = self.profile_centre(c)
                segment = check(create_entity(sm, 'CreateCircleByRadius', *c, r), 'circle creation failed')
                if op.get('dims', True):
                    # AddDimension2 creates the circle's diameter dimension.
                    self.dimension(segment, 2*r, (c[0]+r, c[1]+r, c[2]))
                if op.get('pierce'):
                    if 'no-pierce' in plane_probe(probe_candidate)[2]:
                        # Round 13: the Pierce relation lets the solver move the center to another crossing of the plane with the helix.
                        self.diag['pierce'] = 'off'
                        self.log('pierce', 'Pierce relation left out (candidate %s): the center stays on the plane origin, the helix start' % probe_candidate)
                    else:
                        self.diag['pierce'] = 'on'
                        self.pierce(segment, check(self.refs.get(op['pierce']), 'pierce curve ' + op['pierce'] + ' was not built'))
                    self.circle_centre(segment)
                    self.circle_radius = r
                    if plane_probe(probe_candidate)[0]:
                        self.probe_note = self.diagnostics_note()
            elif kind == 'line':
                p, q = self.point(ent['a']), self.point(ent['b'])
                segment = check(create_entity(sm, 'CreateLine', *p, *q), 'line creation failed')
                segment.ConstructionGeometry = ent.get('construction', False)
                if op.get('dims', True):
                    self.dimension(segment, math.dist(p, q), q)
            elif kind == 'point':
                p = self.point(ent['p'])
                check(create_entity(sm, 'CreatePoint', *p), 'point creation failed')
            elif kind == 'arc':
                a, b, middle = self.point(ent['a']), self.point(ent['b']), self.point(arc_middle(ent))
                segment = check(create_entity(sm, 'Create3PointArc', *a, *b, *middle), 'arc creation failed')
                if op.get('dims', True) and 'r' in ent:
                    self.dimension(segment, ent['r']*MM, middle)
        doc.ClearSelection2(True)
        if op.get('three_d'):
            sm.Insert3DSketch(True)
        else:
            sm.InsertSketch(True)
        if op.get('width_expression'):
            self.drive(check(self.width_dimension, 'sketch has no width dimension to drive'), op['width_expression'], 'sketch width')
        self.width_dimension = None
        return check(newest_feature(doc), 'closed sketch feature missing')

    def variable_fillet_documented(self, edge, radii, op):
        """Round 3 (revision 34.4.0): the call above returned no feature with the
        edge at mark 1 (P04d/e). Retry in the shape of the API Help's variable
        radius FeatureFillet3 example: options Propagate|UniformRadius|
        AttachEdges|KeepFeatures (195) and 0, not Empty, for unused arrays."""
        global call_inputs
        doc = self.doc
        record_mitigation('fillet3-variable-doc-example', primary_failed=True, always=True)
        call_inputs = 'first call: options=%d arrays=Empty%s' % (1 | 32 | (4 if op.get('transition') == 'straight' else 0), selection_summary(doc))
        if doc.SelectionManager.GetSelectedObjectCount2(1) != 1:
            doc.ClearSelection2(True)
            select(doc, edge, False, 1)
        options = 195 | (4 if op.get('transition') == 'straight' else 0)
        feature = doc.FeatureManager.FeatureFillet3(options, 0, 0, 0, 1, 0, 0, radii, 0, 0, 0, 0, 0, 0)
        if feature is not None:
            mitigations['fillet3-variable-doc-example']['fallback_ok'] += 1
        return feature

    def chamfer_reference_face(self, op):
        """Angle-distance chamfer whose first distance must run along ref_face (flip=True: along the
        other face). Which face the distance lands on is not stated in the InsertFeatureChamfer
        Help, so it is measured: the reference face's closest point to the old edge is d1 away when
        the distance runs along it and d1*tan(angle) away otherwise. A wrong side is deleted and
        rebuilt with the Flip option toggled once; anything else fails."""
        global call_inputs
        doc, fm = self.doc, self.doc.FeatureManager
        d1, angle = op['d1']*MM, math.radians(op.get('angle', 45))
        want_flipped = bool(op.get('flip'))
        along, across = d1, d1*math.tan(angle)
        wanted = across if want_flipped else along
        point = xyz(op['edge']['edge']['through'])
        flip_bit = want_flipped
        for attempt in range(2):
            doc.ClearSelection2(True)
            select(doc, resolve(doc, op['edge']))
            args = chamfer_arguments(dict(op, flip=flip_bit))
            call_inputs = 'InsertFeatureChamfer%s ref_face=%s flip option=%s' % (args, op['ref_face']['face'], flip_bit)
            feature = check(fm.InsertFeatureChamfer(*args), 'InsertFeatureChamfer returned no feature: ' + call_inputs + selection_summary(doc))
            ref = resolve(doc, op['ref_face'])
            measured = math.dist(tuple(float(v) for v in ref.GetClosestPointOn(*point)[:3]), point)
            if abs(measured - wanted) <= 1e-6 or abs(along - across) <= 1e-9:
                break
            other = along if want_flipped else across
            if attempt or abs(measured - other) > 1e-6:
                raise RuntimeError('chamfer: the reference face is %.6g m from the chamfered edge, expected %.6g m (distance on %s face) '
                                   'or %.6g m (distance on the other face) (%s)' % (measured, wanted, 'the other' if want_flipped else 'the reference', other, call_inputs))
            record_mitigation('chamfer-ref-face-flip-retry', primary_failed=True, always=True)
            doc.ClearSelection2(True)
            check(feature.Select2(False, 0), 'wrong-side chamfer selection failed')
            check(doc.Extension.DeleteSelection2(0), 'DeleteSelection2 could not remove the chamfer built on the wrong face')
            flip_bit = not flip_bit
        if attempt:
            mitigations['chamfer-ref-face-flip-retry']['fallback_ok'] += 1
        return feature

    def variable_fillet_featuredata(self, edge, radii, op):
        """Round 5: both FeatureFillet3 shapes returned nothing on revision 34.4.0
        (P04d/e). The feature-data route: CreateDefinition(swFmFillet) gives an
        ISimpleFilletFeatureData2; Initialize(swFeatureFilletType_VariableRadius),
        the edge, then one SetRadius per end-vertex fillet item. The mapping from
        item to vertex is checked, never assumed: an item that is not a vertex at
        an edge end fails with its count/type in the message."""
        global call_inputs
        import pythoncom
        from win32com.client import VARIANT
        doc, fm = self.doc, self.doc.FeatureManager
        record_mitigation('fillet-variable-featuredata', primary_failed=True, always=True)
        values = tuple(float(v) for v in radii.value)
        call_inputs += '; doc-example retry (options 195, arrays 0) also returned no feature; featuredata: Type=VariableRadius edge radii(m) start,end=%s' % (values,)
        if op.get('transition') == 'straight':
            raise RuntimeError('variable fillet feature data has no transition-type member (ISimpleFilletFeatureData2); '
                               'the straight transition cannot be set on this route (' + call_inputs + ')')
        doc.ClearSelection2(True)
        data = check(fm.CreateDefinition(swFmFillet), 'CreateDefinition(swFmFillet) returned nothing: ' + call_inputs)
        check(data.Initialize(swFeatureFilletType_VariableRadius), 'ISimpleFilletFeatureData2.Initialize(VariableRadius) returned False: ' + call_inputs)
        data.Edges = VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_DISPATCH, (edge,))
        count = data.FilletItemsCount
        accessed = False
        if count != 2:
            # Round 7 (field, 34.4.0): FilletItemsCount was -1 right after Edges. The fillet items belong to the
            # selections of the feature data, so ISimpleFilletFeatureData2.AccessSelections is called and the
            # edge set again before the count is read.
            record_mitigation('fillet-variable-access-selections', primary_failed=True, always=True)
            first_count = count
            call_inputs += '; FilletItemsCount=%s right after Edges' % (count,)
            global variable_fillet_dead
            try:
                accessed = bool(data.AccessSelections(doc, None))
            except Exception as exc:
                # Round 8 (field, 34.4.0, P04d/e): "Automation error: the object invoked has disconnected from its clients".
                # The feature data object is gone after it, no member can read the fillet items of new data without it, and
                # the other two routes returned no feature: nothing is left to try, so the recipe fails here, with that reason.
                variable_fillet_dead = ('ISimpleFilletFeatureData2.AccessSelections failed with "%s" after FilletItemsCount was %s right after Edges, '
                                        'FeatureFillet3 returned no feature in both shapes, and the feature data has no other way to reach its '
                                        'fillet items (%s)' % (' '.join(safe_error(exc).split()), first_count, call_inputs))
                raise RuntimeError('variable fillet cannot be built on this SolidWorks revision: ' + variable_fillet_dead)
            call_inputs += '; AccessSelections returned %s' % (accessed,)
            data.Edges = VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_DISPATCH, (edge,))
            count = data.FilletItemsCount
            if count != 2:
                if accessed:
                    data.ReleaseSelectionAccess()
                raise RuntimeError('variable fillet feature data reports %s fillet items for one edge (%s before AccessSelections); two end-vertex items expected (%s)' % (count, first_count, call_inputs))
            mitigations['fillet-variable-access-selections']['fallback_ok'] += 1
        ends = [(edge.GetStartVertex(), values[0]), (edge.GetEndVertex(), values[1])]
        assigned = set()
        for index in range(count):
            item = check(data.GetFilletItemAtIndex(index), 'GetFilletItemAtIndex(%d) returned nothing' % index)
            try:
                point = tuple(float(v) for v in item.GetPoint()[:3])
            except Exception as exc:
                raise RuntimeError('fillet item %d is not a vertex (GetPoint failed: %s); cannot assign its radius (%s)' % (index, type(exc).__name__, call_inputs))
            match = [i for i, (vertex, _) in enumerate(ends) if math.dist(point, tuple(float(v) for v in vertex.GetPoint()[:3])) <= TOL]
            if len(match) != 1 or match[0] in assigned:
                raise RuntimeError('fillet item %d at %s matches no unassigned edge end (%s)' % (index, point, call_inputs))
            assigned.add(match[0])
            data.SetRadius(item, ends[match[0]][1])
        if accessed:
            data.ReleaseSelectionAccess()
        feature = fm.CreateFeature(data)
        if feature is not None:
            mitigations['fillet-variable-featuredata']['fallback_ok'] += 1
        else:
            call_inputs += '; CreateFeature(ISimpleFilletFeatureData2) returned no feature'
        return feature

    def variable_fillet_candidate(self, name, edge, radii, op):
        """Round 15 probe candidates for P04d/e (see VARIABLE_FILLET_CANDIDATES): FeatureFillet3 with the help example's array shapes, FeatureFillet3 and
        FeatureFillet with one control point on the edge at mark 256, and CreateDefinition(swFmVarFillet) with CreateFeature. Nothing edits existing
        feature data or reads fillet selections. Every call is guarded and every return is noted."""
        global call_inputs
        import pythoncom
        from win32com.client import VARIANT
        doc, fm = self.doc, self.doc.FeatureManager
        values = tuple(float(v) for v in radii.value)
        # Options: Propagate 1, VarRadiusType 4, AttachEdges 64, KeepFeatures 128. UniformRadius (2) stays clear.
        options = 1 | 4 | 64 | 128
        call_inputs = 'candidate=%s radii(m) start,end=%s options=%d' % (name, values, options)
        self.probe_note = ''
        vertices = (edge.GetStartVertex(), edge.GetEndVertex())
        self.probe_add('%s v0=%s v1=%s' % (name, vertex_text(vertices[0]), vertex_text(vertices[1])))
        before = self.feature_name()
        doc.ClearSelection2(True)
        select(doc, edge, False, 1)
        if name == 'createfeature-varfillet-data':
            return self.variable_fillet_varfilletdata(vertices, values, before)

        def doubles(*numbers):
            return VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, tuple(float(n) for n in numbers))

        middle = (values[0] + values[1]) / 2.0
        if name != 'fillet3-help-sized-arrays':
            points = [[float(v) for v in vertex.GetPoint()[:3]] for vertex in vertices]
            mid = [(points[0][i] + points[1][i]) / 2.0 for i in range(3)]
            try:
                chosen = doc.Extension.SelectByID2('', 'EDGE', mid[0], mid[1], mid[2], True, 256, None, 0)
            except Exception as exc:
                chosen = type(exc).__name__
            self.probe_add('cp=%s' % chosen)
        self.probe_add('before call ' + selection_detail(doc))
        if name == 'fillet3-help-sized-arrays':
            returned = fm.FeatureFillet3(options, values[0], 0.0000001, 0, 1, 0, 0, radii, doubles(0, 0), doubles(0, 0), doubles(0, 0), None, None, None)
        elif name == 'fillet3-edge-plus-control-point':
            returned = fm.FeatureFillet3(options, values[0], 0.0000001, 0, 1, 0, 0, radii, doubles(0, 0), doubles(0, 0), None,
                                         doubles(middle), doubles(0), doubles(0))
        elif name == 'featurefillet-edge-plus-control-point':
            returned = fm.FeatureFillet(options, values[0], 1, 0, radii, None, doubles(middle))
        else:
            raise RuntimeError('unknown variable fillet candidate ' + name)
        return self.fillet_probe_result(returned, before)

    def fillet_probe_result(self, returned, before):
        """The feature of a fillet call: its return, else the newest feature when that is a new fillet; the return is noted."""
        doc = self.doc
        feature = returned if hasattr(returned, 'GetTypeName2') else None
        self.probe_add('ret=%s' % ('feature' if feature is not None else 'none' if returned is None else returned))
        if feature is None:
            # A call that returns nothing may still have made the feature: the newest one decides.
            newest = newest_feature(doc)
            if newest is not None and newest.Name != before and 'fillet' in newest.GetTypeName2().lower():
                self.probe_add('newest=' + newest.Name)
                feature = newest
        return feature

    def variable_fillet_varfilletdata(self, vertices, values, before):
        """Candidate 4: CreateDefinition(swFmVarFillet) is IVariableFilletFeatureData2 (no Edges setter: the edge is the selection, mark 1), SetRadius
        on the two END VERTICES, then IFeatureManager.CreateFeature. Never fatal."""
        fm = self.doc.FeatureManager
        steps = []

        def step(label, call):
            try:
                value = call()
                steps.append('%s=%s' % (label, 'ok' if value is None else 'T' if value is True else 'F' if value is False else value))
            except Exception as exc:
                steps.append('%s=ERR(%s)' % (label, type(exc).__name__))

        data = None
        try:
            data = fm.CreateDefinition(swFmVarFillet)
        except Exception as exc:
            steps.append('def=ERR(%s)' % type(exc).__name__)
        if data is None:
            self.probe_add(' '.join(steps) or 'def=none')
            return None
        step('ne', lambda: data.FilletEdgeCount)
        step('dr', lambda: setattr(data, 'DefaultRadius', values[0]))
        step('r0', lambda: data.SetRadius(vertices[0], values[0]))
        step('r1', lambda: data.SetRadius(vertices[1], values[1]))
        step('rb', lambda: '%g/%g' % (data.GetRadius(vertices[0]) * 1000, data.GetRadius(vertices[1]) * 1000))
        self.probe_add(' '.join(steps))
        returned = None
        try:
            returned = fm.CreateFeature(data)
        except Exception as exc:
            self.probe_add('cf=ERR(%s)' % type(exc).__name__)
            return None
        return self.fillet_probe_result(returned, before)

    def fillet_data_counts(self, edge):
        """FilletItemsCount of throw-away variable-fillet feature data after each step (the data is never used to build anything)."""
        import pythoncom
        from win32com.client import VARIANT
        steps = []
        try:
            data = self.doc.FeatureManager.CreateDefinition(swFmFillet)
            steps.append('init=%s' % (data.Initialize(swFeatureFilletType_VariableRadius),))
            steps.append('n0=%s' % (data.FilletItemsCount,))
            data.IsMultipleRadius = True
            steps.append('n1=%s' % (data.FilletItemsCount,))
            data.Edges = VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_DISPATCH, (edge,))
            steps.append('n2=%s' % (data.FilletItemsCount,))
            item = data.GetFilletItemAtIndex(0)
            steps.append('item0=' + ('none' if item is None else item_kind(item)))
        except Exception as exc:
            steps.append('ERR(%s)' % type(exc).__name__)
        return 'items ' + ' '.join(steps)

    def profile_note(self, profile):
        """What is selected as the base flange profile, for the log: the feature's type and name, and the sketch's segment count when readable."""
        global step
        saved = step  # a log note must not change which call the next error is attributed to
        try:
            try:
                text = 'profile feature type=%s name=%s' % (profile.GetTypeName2(), profile.Name)
            except Exception as exc:
                return ' [profile feature unreadable: %s]' % exc
            try:
                text += ' segments=%d' % len(profile.GetSpecificFeature2().GetSketchSegments())
            except Exception:
                text += ' segments=unreadable'
            return ' [' + text + ']'
        finally:
            step = saved

    def note_attempt(self, failures, text):
        """One failed base flange attempt: kept for the final error and written to the log at once (revision 29 lost them in a 438)."""
        failures.append(text)
        if self.folder is not None:
            log_line(self.folder, 'base flange attempt failed', text)

    def k_note(self, text):
        """One K-factor step, written to the log at once (revision 29 lost the result of the Sheet-Metal ModifyDefinition: nothing was logged)."""
        if self.folder is not None:
            log_line(self.folder, 'k-factor', text)

    def read_sheet_k(self, k):
        """(True when the Sheet-Metal feature now holds the K-factor k, what was read): ISheetMetalFeatureData.GetCustomBendAllowance().Type and
        .KFactor straight from IFeature.GetDefinition."""
        try:
            data = check(sheet_metal_data(self.doc), 'Sheet-Metal feature data unavailable')
            allowance = check(data.GetCustomBendAllowance(), 'GetCustomBendAllowance returned nothing')
            kind, value = allowance.Type, float(allowance.KFactor)
        except Exception as exc:
            return False, 'unreadable (%s: %s)' % (type(exc).__name__, exc)
        return kind == swBendAllowanceKFactor and abs(value - k) <= 1e-6, 'Type=%s KFactor=%.6g' % (kind, value)

    def guarded(self, tried, label, call):
        """call() under its own error guard: what it returned or raised goes into `tried` and the log; the answer is (ok, value)."""
        try:
            value = call()
        except Exception as exc:
            text = '%s raised %s: %s' % (label, type(exc).__name__, exc)
            tried.append(text)
            self.k_note(text)
            return False, None
        self.k_note('%s returned %s' % (label, value))
        return True, value

    def modify_sheet_k(self, tried, label, k, use_allowance_object):
        """One try on the Sheet-Metal feature: IFeature.GetDefinition, AccessSelections, the K-factor (the members, or the allowance object
        from GetCustomBendAllowance put back with SetCustomBendAllowance), ModifyDefinition, ReleaseSelectionAccess; every return is logged and
        the K-factor is read back at once."""
        sheet = check(find_feature(self.doc, 'SheetMetal'), 'no Sheet-Metal feature')
        data = check(sheet.GetDefinition(), 'Sheet-Metal feature data unavailable')
        accessed = check(data.AccessSelections(self.doc, None), 'ISheetMetalFeatureData.AccessSelections failed')
        self.k_note('%s: AccessSelections returned %s' % (label, accessed))
        try:
            if use_allowance_object:
                allowance = check(data.GetCustomBendAllowance(), 'GetCustomBendAllowance returned nothing')
                allowance.Type = swBendAllowanceKFactor
                allowance.KFactor = k
                self.k_note('%s: allowance object set to Type=%s KFactor=%.6g' % (label, allowance.Type, float(allowance.KFactor)))
                data.SetCustomBendAllowance(allowance)
            else:
                data.BendAllowanceType = swBendAllowanceKFactor
                data.KFactor = k
            modified = sheet.ModifyDefinition(data, self.doc, None)
        finally:
            data.ReleaseSelectionAccess()
        self.k_note('%s: ModifyDefinition returned %s' % (label, modified))
        ok, text = self.read_sheet_k(k)
        self.k_note('%s: read back %s' % (label, text))
        tried.append('%s: ModifyDefinition returned %s, read back %s' % (label, modified, text))
        return ok

    def modify_flange_k(self, tried, label, k):
        """The base flange feature's own definition (IFeature.GetDefinition of the SMBaseFlange feature; on SolidWorks 2021 it may hold the
        allowance): the allowance put on it, IFeature.ModifyDefinition, the K-factor read back from the Sheet-Metal feature."""
        flange = check(find_feature(self.doc, 'SMBaseFlange'), 'no base flange feature')
        data = check(flange.GetDefinition(), 'base flange feature data unavailable')
        accessed = check(data.AccessSelections(self.doc, None), 'IBaseFlangeFeatureData.AccessSelections failed')
        self.k_note('%s: AccessSelections returned %s' % (label, accessed))
        try:
            allowance = check(self.doc.FeatureManager.CreateCustomBendAllowance(), 'CreateCustomBendAllowance returned nothing')
            allowance.Type = swBendAllowanceKFactor
            allowance.KFactor = k
            put_ok, _ = self.guarded(tried, label + ': SetCustomBendAllowance', lambda: data.SetCustomBendAllowance(allowance))
            modified = flange.ModifyDefinition(data, self.doc, None)
        finally:
            data.ReleaseSelectionAccess()
        self.k_note('%s: ModifyDefinition returned %s' % (label, modified))
        ok, text = self.read_sheet_k(k)
        self.k_note('%s: read back %s' % (label, text))
        tried.append('%s: SetCustomBendAllowance %s, ModifyDefinition returned %s, read back %s' % (label, 'accepted' if put_ok else 'refused', modified, text))
        return ok

    def gauge_state(self, data):
        """The gauge table and the sheet-metal parameters in force on the Sheet-Metal feature, read through their own guards and logged: (UseGaugeTable
        or None when it could not be read). ISheetMetalFeatureData.GetUseGaugeTable(ByRef, ByRef) is a method pair (Help), not a property."""
        import pythoncom
        from win32com.client import VARIANT
        use = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_BOOL, False)
        name = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_BSTR, '')
        parts, gauge = [], None
        try:
            answer = data.GetUseGaugeTable(use, name)
            gauge = bool(use.value)
            parts.append('UseGaugeTable=%s GaugeTableFile=%s (GetUseGaugeTable returned %s)' % (gauge, name.value or 'none', answer))
        except Exception as exc:
            parts.append('GetUseGaugeTable raised %s: %s' % (type(exc).__name__, exc))
        for member in ('UseMaterialSheetMetalParameters', 'BendRadius', 'Thickness'):
            try:
                parts.append('%s=%s' % (member, getattr(data, member)))
            except Exception as exc:
                parts.append('%s raised %s: %s' % (member, type(exc).__name__, exc))
        self.k_note('Sheet-Metal feature state: ' + ' '.join(parts))
        return gauge

    def modify_sheet_gauge_off(self, tried, label, k):
        """Round 23 (sheetmetal-kfactor-gauge-off): a gauge table, or the material's sheet-metal parameters, in force on the Sheet-Metal feature would
        keep the K-factor the table gives (0.5 read back on SolidWorks 2021 after every ModifyDefinition). The state is read and logged, then in ONE
        ModifyDefinition: SetUseGaugeTable(False), UseMaterialSheetMetalParameters False and the K-factor allowance object put back (the Help's
        ISheetMetalFeatureData.GetCustomBendAllowance / SetCustomBendAllowance; the KFactor and BendAllowanceType members are obsolete)."""
        sheet = check(find_feature(self.doc, 'SheetMetal'), 'no Sheet-Metal feature')
        data = check(sheet.GetDefinition(), 'Sheet-Metal feature data unavailable')
        accessed = check(data.AccessSelections(self.doc, None), 'ISheetMetalFeatureData.AccessSelections failed')
        self.k_note('%s: AccessSelections returned %s' % (label, accessed))
        try:
            self.gauge_state(data)
            self.guarded(tried, label + ': SetUseGaugeTable(False)', lambda: data.SetUseGaugeTable(False, ''))
            self.guarded(tried, label + ': UseMaterialSheetMetalParameters=False', lambda: setattr(data, 'UseMaterialSheetMetalParameters', False))
            allowance = check(data.GetCustomBendAllowance(), 'GetCustomBendAllowance returned nothing')
            allowance.Type = swBendAllowanceKFactor
            allowance.KFactor = k
            self.k_note('%s: allowance object set to Type=%s KFactor=%.6g' % (label, allowance.Type, float(allowance.KFactor)))
            data.SetCustomBendAllowance(allowance)
            modified = sheet.ModifyDefinition(data, self.doc, None)
        finally:
            data.ReleaseSelectionAccess()
        self.k_note('%s: ModifyDefinition returned %s' % (label, modified))
        ok, text = self.read_sheet_k(k)
        self.k_note('%s: read back %s' % (label, text))
        tried.append('%s: ModifyDefinition returned %s, read back %s' % (label, modified, text))
        return ok

    def modify_flange_members(self, tried, label, k):
        """Round 23 (baseflange-kfactor-members-modify): the base flange's own K-factor members of the releases before 2022 (IBaseFlangeFeatureData
        OverrideKFactor and KFactor, with its UseGaugeTable off), set on the built flange and put back with IFeature.ModifyDefinition."""
        flange = check(find_feature(self.doc, 'SMBaseFlange'), 'no base flange feature')
        data = check(flange.GetDefinition(), 'base flange feature data unavailable')
        accessed = check(data.AccessSelections(self.doc, None), 'IBaseFlangeFeatureData.AccessSelections failed')
        self.k_note('%s: AccessSelections returned %s' % (label, accessed))
        try:
            put = [self.guarded(tried, label + ': UseGaugeTable=False', lambda: setattr(data, 'UseGaugeTable', False))[0],
                   self.guarded(tried, label + ': OverrideKFactor=True', lambda: setattr(data, 'OverrideKFactor', True))[0],
                   self.guarded(tried, label + ': KFactor=%.6g' % k, lambda: setattr(data, 'KFactor', k))[0]]
            modified = flange.ModifyDefinition(data, self.doc, None)
        finally:
            data.ReleaseSelectionAccess()
        self.k_note('%s: ModifyDefinition returned %s' % (label, modified))
        ok, text = self.read_sheet_k(k)
        self.k_note('%s: read back %s' % (label, text))
        tried.append('%s: members %s, ModifyDefinition returned %s, read back %s' % (label, 'accepted' if all(put) else 'refused', modified, text))
        return ok

    def set_sheet_k_factor(self, k, what):
        """The base flange was built without a K-factor of its own (no allowance object passed, or no Initialize on SolidWorks 2021), so the
        Sheet-Metal feature holds the default 0.5. Revision 29 (field 2026.11.24.4): ModifyDefinition with BendAllowanceType and KFactor set on
        the Sheet-Metal feature data returned and changed nothing, and nothing was logged. Each try is logged with its returns and is read back
        straight away: (0) those two members, (b) the ICustomBendAllowance from GetCustomBendAllowance set and put back with
        SetCustomBendAllowance (sheetmetal-kfactor-allowance-object), (c) the base flange feature's own definition
        (baseflange-kfactor-modify). When all fail the error says which were tried and what each read back."""
        ok, text = self.read_sheet_k(k)
        self.k_note('%s: the Sheet-Metal feature reads %s, wanted K-factor %.6g' % (what, text, k))
        if ok:
            return
        tried = []
        steps = (('members of the Sheet-Metal data', None, lambda label: self.modify_sheet_k(tried, label, k, False)),
                 ('sheetmetal-kfactor-allowance-object', 'sheetmetal-kfactor-allowance-object', lambda label: self.modify_sheet_k(tried, label, k, True)),
                 ('baseflange-kfactor-modify', 'baseflange-kfactor-modify', lambda label: self.modify_flange_k(tried, label, k)))
        if sw_major < BASEFLANGE_INITIALIZE_FROM:
            # Round 23: the two steps for a revision before 30 (a revision of 30 or more runs the steps it ran before).
            steps += (('sheetmetal-kfactor-gauge-off', 'sheetmetal-kfactor-gauge-off', lambda label: self.modify_sheet_gauge_off(tried, label, k)),
                      ('baseflange-kfactor-members-modify', 'baseflange-kfactor-members-modify', lambda label: self.modify_flange_members(tried, label, k)))
        for label, mitigation, run in steps:
            if mitigation:
                record_mitigation(mitigation, primary_failed=True, always=True)
            try:
                done = run(label)
            except Exception as exc:
                tried.append('%s raised %s: %s' % (label, type(exc).__name__, exc))
                self.k_note(tried[-1])
                done = False
            if done:
                if mitigation:
                    mitigations[mitigation]['fallback_ok'] += 1
                if mitigation == 'sheetmetal-kfactor-gauge-off':
                    self.k_note('sheetmetal-kfactor-gauge-off: the K-factor %.6g took with the gauge table off and UseMaterialSheetMetalParameters False; the part is saved with the gauge table off' % k)
                return
        # Round 23, kfactor-continue-diagnostic: the recipe is carried on so that one field run reports the next problem too (edge flanges, hems).
        # The part is never saved and the row stays failed: run_quiet raises KFactorFailed with this text first and the later outcome after it.
        record_mitigation('kfactor-continue-diagnostic', primary_failed=True, always=True)
        self.k_failure = 'the K-factor %.6g did not take on the Sheet-Metal feature after the %s: %s (%s)' % (k, what, '; '.join(tried), call_inputs)
        self.k_note('kfactor-continue-diagnostic: ' + self.k_failure + '; the recipe goes on to its later features and is not saved')

    def base_flange_feature(self, profile, t, r, k, reverse, member='ReverseThickness'):
        """InsertSheetMetalBaseFlange2 returned no feature for every sheet-metal
        recipe on revision 34.4.0 (round 4) and on revision 29 (SolidWorks 2021,
        field 2026.11.24.3, where IBaseFlangeFeatureData also has no Initialize).
        Four attempts, each failure kept AND logged as it happens: the corrected
        call, the API Help example's argument shape, the IBaseFlangeFeatureData
        route (CreateDefinition(swFmBaseFlange); without Initialize if that
        raises), and the corrected call again with the profile sketch selected
        by SelectByID2 instead of IFeature.Select2. InsertSheetMetalBaseFlange
        (the older, non-2 method; round 23: its sixteen arguments are the first
        sixteen of the 2 method, from the Help) is tried on revisions before 30
        only, after the corrected call and the two verified forms."""
        global call_inputs
        doc, fm = self.doc, self.doc.FeatureManager
        failures = []
        self.base_route = None
        base = 'Thickness(m)=%g ThickenDir=%s Radius(m)=%g KFactor=%g' % (t, reverse, r, k)

        def prepare(with_allowance=True, by_id=False):
            allowance = None
            if with_allowance:
                allowance = check(fm.CreateCustomBendAllowance(), 'CreateCustomBendAllowance returned nothing')
                allowance.Type = swBendAllowanceKFactor
                allowance.KFactor = k
            doc.ClearSelection2(True)
            if by_id:
                check(doc.Extension.SelectByID2(profile.Name, 'SKETCH', 0.0, 0.0, 0.0, False, 0, None, 0),
                      'base flange profile selection by SelectByID2 failed')
            else:
                check(profile.Select2(False, 0), 'base flange profile selection failed')
            return allowance

        # Attempt 1. Round 5 corrections to the 19 arguments: ExtrudeDist2 0 and
        # DirToUse 1 (one direction), the sheet-metal default relief, and
        # Merge True / UseFeatScope False / UseAutoSelect False, because the base
        # flange is the first body and there is nothing to scope or auto-select.
        allowance = prepare()
        call_inputs = base + ' first call: EndCondition1=Blind DirToUse=1 UseDefaultRelief=True UseFeatScope=False UseAutoSelect=False'
        feature = fm.InsertSheetMetalBaseFlange2(t, reverse, r, 0.01, 0.0, False, swEndCondBlind, swEndCondBlind, 1, allowance,
            True, swSheetMetalReliefRectangular, t*0.5, t*0.5, 0.5, True, True, False, False)
        if feature is not None:
            self.base_route = 'insert'
            return feature
        self.note_attempt(failures, 'InsertSheetMetalBaseFlange2 (corrected call) returned no feature: ' + call_inputs + selection_summary(doc) + self.profile_note(profile))
        ways = 4
        if sw_major < BASEFLANGE_INITIALIZE_FROM:
            # Round 23. SolidWorks 2021 (revision 29): the corrected call and the doc-example shape both returned Nothing. Every call of this method
            # that is known to build (the Help's "Insert Sheet Metal Base Flange" example, 2016 and later, and calls verified in the wild) has the
            # opposite flags: UseDefaultRelief False with explicit relief values (type Tear, 0.0001 and 0.0001, ratio 0.5), Merge False,
            # UseFeatScope True and UseAutoSelect True, DirToUse 1, ExtrudeDist1 0.02 and ExtrudeDist2 0.01. The Help example passes a real
            # ICustomBendAllowance as PCBA, so a K-factor allowance goes in first (baseflange-insert-verified-form); then PCBA Nothing, the K-factor
            # set on the Sheet-Metal feature afterwards (baseflange-insert-verified-form-no-allowance).
            for name, with_allowance in (('baseflange-insert-verified-form', True), ('baseflange-insert-verified-form-no-allowance', False)):
                record_mitigation(name, primary_failed=True, always=True)
                call_inputs = (base + ' verified form: ExtrudeDist1=0.01 ExtrudeDist2=0 DirToUse=1 PCBA=%s UseDefaultRelief=False ReliefType=Tear '
                               'ReliefWidth=0.0001 ReliefDepth=0.0001 ReliefRatio=0.5 UseReliefRatio=True Merge=False UseFeatScope=True UseAutoSelect=True'
                               % ('K-factor allowance' if with_allowance else 'Nothing'))
                try:
                    allowance = prepare(with_allowance)
                    feature = fm.InsertSheetMetalBaseFlange2(t, reverse, r, 0.01, 0.0, False, swEndCondBlind, swEndCondBlind, 1, allowance,
                        False, swSheetMetalReliefTear, 0.0001, 0.0001, 0.5, True, False, True, True)
                except Exception as exc:
                    # A new rung must never end the ladder: the feature-data route below built the flange on 2021.
                    self.note_attempt(failures, 'InsertSheetMetalBaseFlange2 (%s) raised %s: %s (%s)' % (name, type(exc).__name__, exc, call_inputs) + self.profile_note(profile))
                    continue
                if feature is not None:
                    mitigations[name]['fallback_ok'] += 1
                    self.set_sheet_k_factor(k, name + ' base flange')  # reads the K-factor back; the K-factor rungs run only when it is wrong
                    self.base_route = 'insert'
                    return feature
                self.note_attempt(failures, 'InsertSheetMetalBaseFlange2 (%s) returned no feature: ' % name + call_inputs + selection_summary(doc) + self.profile_note(profile))
            # The older method: the first sixteen arguments of the 2 method. A public record of the SolidWorks API (CADapter, solidworks/docs/SHEET_METAL.md)
            # says the 19-argument call did nothing there and this 16-argument one built the flange.
            ways = 7
            record_mitigation('baseflange-insert-v1', primary_failed=True, always=True)
            call_inputs = (base + ' older method InsertSheetMetalBaseFlange (16 arguments), verified form: ExtrudeDist1=0.01 ExtrudeDist2=0 DirToUse=1 '
                           'PCBA=K-factor allowance UseDefaultRelief=False ReliefType=Tear ReliefWidth=0.0001 ReliefDepth=0.0001 ReliefRatio=0.5 UseReliefRatio=True')
            try:
                allowance = prepare()
                feature = fm.InsertSheetMetalBaseFlange(t, reverse, r, 0.01, 0.0, False, swEndCondBlind, swEndCondBlind, 1, allowance,
                    False, swSheetMetalReliefTear, 0.0001, 0.0001, 0.5, True)
            except Exception as exc:
                # Never run on real SolidWorks: a type mismatch, an argument count or a missing member must not end the ladder.
                self.note_attempt(failures, 'InsertSheetMetalBaseFlange (baseflange-insert-v1) raised %s: %s (%s)' % (type(exc).__name__, exc, call_inputs) + self.profile_note(profile))
                feature = None
            if feature is not None:
                mitigations['baseflange-insert-v1']['fallback_ok'] += 1
                self.set_sheet_k_factor(k, 'baseflange-insert-v1 base flange')
                self.base_route = 'insert'
                return feature
            if not failures[-1].startswith('InsertSheetMetalBaseFlange (baseflange-insert-v1) raised'):
                self.note_attempt(failures, 'InsertSheetMetalBaseFlange (baseflange-insert-v1) returned no feature: ' + call_inputs + selection_summary(doc) + self.profile_note(profile))
        # Attempt 2: the API Help "Create Sheet Metal Base Flange" example's shape
        # (default bend allowance, default relief, ratio 0.5, DirToUse 0). The
        # help pages were not retrievable while this was written (script-rendered);
        # the shape is reconstructed from the example, so it is low confidence.
        record_mitigation('baseflange-doc-example', primary_failed=True, always=True)
        prepare(False)
        call_inputs = base + ' doc-example shape: PCBA=Nothing DirToUse=0 UseDefaultRelief=True'
        feature = fm.InsertSheetMetalBaseFlange2(t, reverse, r, 0.01, 0.0, False, swEndCondBlind, swEndCondBlind, 0, None,
            True, swSheetMetalReliefRectangular, 0.0, 0.0, 0.5, False, True, False, False)
        if feature is not None:
            mitigations['baseflange-doc-example']['fallback_ok'] += 1
            # No allowance object was passed: set the K-factor on the Sheet-Metal feature.
            self.set_sheet_k_factor(k, 'doc-example base flange')
            self.base_route = 'insert'
            return feature
        self.note_attempt(failures, 'InsertSheetMetalBaseFlange2 (doc-example shape) returned no feature: ' + call_inputs + selection_summary(doc) + self.profile_note(profile))
        # Attempt 3: the feature-data route that InsertSheetMetalBaseFlange2 is
        # documented as superseded by. SolidWorks 2021 has no Initialize on it (Err 438):
        # then the members are set directly and the K-factor goes on the Sheet-Metal feature afterwards.
        record_mitigation('baseflange-featuredata', primary_failed=True, always=True)
        feature, no_initialize, on_data_ok = None, False, False
        try:
            allowance = prepare()
            call_inputs = base + ' feature data: Initialize(UseMaterial=False, OverrideAllowance=True, relief Rectangular ratio 0.5) UseGaugeTable=False'
            data = check(fm.CreateDefinition(swFmBaseFlange), 'CreateDefinition(swFmBaseFlange) returned nothing')
            try:
                data.Initialize(False, True, allowance, False, swSheetMetalReliefRectangular, True, 0.5, 0.0, 0.0)
            except Exception as exc:
                no_initialize = True
                record_mitigation('baseflange-featuredata-no-initialize', primary_failed=True, always=True)
                self.note_attempt(failures, 'IBaseFlangeFeatureData.Initialize raised %s: %s' % (type(exc).__name__, exc))
                call_inputs = base + ' feature data without Initialize: members set directly, default relief, K-factor set on the Sheet-Metal feature after CreateFeature'
            data.Thickness = t
            # Round 7 (field, 34.4.0): ReverseThickness set before CreateFeature had no effect on the built side.
            # It is set after Initialize and Thickness; the member that is set is named by the caller
            # (ReverseThickness first, then ReverseDirection), and the value read back is kept.
            if member == 'ReverseDirection':
                data.ReverseThickness = False
                data.ReverseDirection = reverse
            else:
                data.ReverseThickness = reverse
            data.BendRadius = r
            data.UseGaugeTable = False
            if no_initialize:
                # Rung (a), baseflange-kfactor-on-data: without Initialize the allowance has no way in, so it is put on the data itself if the
                # object has a custom bend allowance member (each call under its own guard; both answers are logged).
                record_mitigation('baseflange-kfactor-on-data', primary_failed=True, always=True)
                on_data = []
                on_data_ok, _ = self.guarded(on_data, 'IBaseFlangeFeatureData.SetCustomBendAllowance', lambda: data.SetCustomBendAllowance(allowance))
                self.guarded(on_data, 'IBaseFlangeFeatureData.GetCustomBendAllowance',
                             lambda: (lambda a: 'nothing' if a is None else 'Type=%s KFactor=%.6g' % (a.Type, float(a.KFactor)))(data.GetCustomBendAllowance()))
                # Round 23: before 2022 the K-factor is a member of the base flange data itself (Help, 2017 member list: OverrideKFactor, KFactor);
                # SetCustomBendAllowance is not in its member list at all (Err 438 is the Help's answer, not a binding fault).
                if sw_major < BASEFLANGE_INITIALIZE_FROM:
                    override_ok, _ = self.guarded(on_data, 'IBaseFlangeFeatureData.OverrideKFactor', lambda: setattr(data, 'OverrideKFactor', True))
                    factor_ok, _ = self.guarded(on_data, 'IBaseFlangeFeatureData.KFactor', lambda: setattr(data, 'KFactor', k))
                    on_data_ok = on_data_ok or (override_ok and factor_ok)
            call_inputs += ' %s=%s (read back: ReverseThickness=%s ReverseDirection=%s)' % (member, reverse, data.ReverseThickness, data.ReverseDirection)
            feature = fm.CreateFeature(data)
        except Exception as exc:
            self.note_attempt(failures, 'IBaseFlangeFeatureData route failed with %s: %s (%s)' % (type(exc).__name__, exc, call_inputs) + selection_summary(doc) + self.profile_note(profile))
        if feature is not None:
            mitigations['baseflange-featuredata']['fallback_ok'] += 1
            if no_initialize:
                if self.read_sheet_k(k)[0]:
                    if abs(k - 0.5) <= 1e-9:
                        # The default is 0.5: the read-back proves nothing about the allowance put on the data.
                        self.k_note('base flange built without Initialize: the K-factor %.6g reads right but is unverified (k equals the default 0.5)' % k)
                    elif on_data_ok:
                        mitigations['baseflange-kfactor-on-data']['fallback_ok'] += 1
                        self.k_note('base flange built without Initialize: the K-factor %.6g was taken from the allowance put on the feature data' % k)
                    else:
                        self.k_note('base flange built without Initialize: the K-factor %.6g reads right although SetCustomBendAllowance on the data did not return' % k)
                else:
                    self.set_sheet_k_factor(k, 'base flange built without Initialize')
                mitigations['baseflange-featuredata-no-initialize']['fallback_ok'] += 1
            self.base_route = 'featuredata'
            return feature
        if not failures[-1].startswith('IBaseFlangeFeatureData route failed'):
            self.note_attempt(failures, 'CreateFeature(IBaseFlangeFeatureData) returned no feature: ' + call_inputs + selection_summary(doc) + self.profile_note(profile))
        # Attempt 4 (SolidWorks 2021): the profile sketch selected by name with SelectByID2
        # instead of IFeature.Select2, then the corrected call once more.
        record_mitigation('baseflange-selectbyid', primary_failed=True, always=True)
        try:
            allowance = prepare(True, True)
            call_inputs = base + ' SelectByID2 selection: corrected call'
            feature = fm.InsertSheetMetalBaseFlange2(t, reverse, r, 0.01, 0.0, False, swEndCondBlind, swEndCondBlind, 1, allowance,
                True, swSheetMetalReliefRectangular, t*0.5, t*0.5, 0.5, True, True, False, False)
        except Exception as exc:
            feature = None
            self.note_attempt(failures, 'SelectByID2 route failed with %s: %s (%s)' % (type(exc).__name__, exc, call_inputs) + self.profile_note(profile))
        if feature is not None:
            mitigations['baseflange-selectbyid']['fallback_ok'] += 1
            self.base_route = 'insert'
            return feature
        if not failures[-1].startswith('SelectByID2 route failed'):
            self.note_attempt(failures, 'InsertSheetMetalBaseFlange2 (profile selected with SelectByID2) returned no feature: ' + call_inputs + selection_summary(doc) + self.profile_note(profile))
        raise RuntimeError('base flange failed %s ways: ' % {4: 'four', 7: 'seven'}[ways] + '; '.join(failures))

    def flip_built_base_flange(self, member, tried):
        """Toggle ReverseThickness or ReverseDirection on the built base flange: IFeature.GetDefinition,
        IBaseFlangeFeatureData.AccessSelections, the member, IFeature.ModifyDefinition."""
        doc = self.doc
        flange = check(find_feature(doc, 'SMBaseFlange'), 'no base-flange feature to modify')
        data = check(flange.GetDefinition(), 'base flange feature data unavailable')
        check(data.AccessSelections(doc, None), 'IBaseFlangeFeatureData.AccessSelections failed')
        try:
            before = getattr(data, member)
            setattr(data, member, not before)
            modified = flange.ModifyDefinition(data, doc, None)
        finally:
            data.ReleaseSelectionAccess()
        tried.append('%s %s -> %s, ModifyDefinition returned %s' % (member, before, not before, modified))
        check(modified, 'ModifyDefinition could not toggle %s on the base flange (%s)' % (member, '; '.join(tried)))

    def base_flange(self, p):
        global call_inputs
        doc, fm = self.doc, self.doc.FeatureManager
        plane, offset = check(self.profile_plane, 'base flange profile plane unknown')
        axis_index, sign = signed_axis(p.get('direction', '+Z'))
        t, r, k = p['thickness']*MM, p.get('bend_radius', 1)*MM, p.get('k_factor', 0.44)
        profile = self.reference('last')
        want_near, want_far = offset, offset + sign*p['thickness']

        def judge():
            near, far = measured_extreme(doc, axis_index, -sign), measured_extreme(doc, axis_index, sign)
            if abs(near - want_near) <= 1e-3 and abs(far - want_far) <= 1e-3:
                return 'ok', near, far
            if abs(far - offset) <= 1e-3 and abs(near - (offset - sign*p['thickness'])) <= 1e-3:
                return 'wrong', near, far
            return 'other', near, far

        def refuse(near, far):
            raise RuntimeError('base flange thickness is not on the %s side of its sketch: extent %.4f..%.4f mm, '
                               'sketch plane at %.4f mm, thickness %.4g mm (%s)' % (p.get('direction', '+Z'),
                               min(near, far), max(near, far), offset, p['thickness'], call_inputs))

        def undo():
            doc.EditUndo2(1)
            if find_feature(doc, 'SheetMetal') is not None:
                raise RuntimeError('EditUndo2 did not remove the base flange built on the wrong side (%s)' % call_inputs)

        # Step 0: the recipe's side (ThickenDir / ReverseThickness False).
        feature = self.base_flange_feature(profile, t, r, k, False)
        verdict, near, far = judge()
        if verdict == 'other':
            refuse(near, far)
        if verdict == 'wrong':
            # Step 1: undo and rebuild with the reverse flag (ThickenDir / ReverseThickness True).
            record_mitigation('baseflange-thicken-reverse', primary_failed=True, always=True)
            undo()
            feature = self.base_flange_feature(profile, t, r, k, True)
            verdict, near, far = judge()
            if verdict == 'ok':
                mitigations['baseflange-thicken-reverse']['fallback_ok'] += 1
            elif verdict == 'other' or (self.base_route != 'featuredata' and sw_major >= BASEFLANGE_INITIALIZE_FROM):
                refuse(near, far)
            else:
                if self.base_route == 'featuredata':
                    # Round 7 field defect: on the feature-data route the flag set before CreateFeature had no effect.
                    # Step 2: the other reverse member, IBaseFlangeFeatureData.ReverseDirection.
                    record_mitigation('baseflange-reverse-direction', primary_failed=True, always=True)
                    undo()
                    feature = self.base_flange_feature(profile, t, r, k, True, 'ReverseDirection')
                    verdict, near, far = judge()
                    if verdict == 'ok':
                        mitigations['baseflange-reverse-direction']['fallback_ok'] += 1
                    elif verdict == 'other':
                        refuse(near, far)
                # Round 23, revisions before 30 only (a revision of 30 or more refuses as before): the insert route has no ReverseDirection step (it
                # is a feature-data member), but a flange built by the insert call is an IBaseFlangeFeatureData too (a public API record: ThickenDir
                # changes nothing for a closed profile; ReverseDirection through ModifyDefinition moves the plate), so it goes straight to step 3.
                if verdict == 'wrong':
                    # Step 3: build it as the recipe says, then flip the BUILT feature: GetDefinition,
                    # AccessSelections, toggle the reverse member, ModifyDefinition, measure again.
                    record_mitigation('baseflange-modify-reverse', primary_failed=True, always=True)
                    undo()
                    feature = self.base_flange_feature(profile, t, r, k, False)
                    verdict, near, far = judge()
                    tried = []
                    for member in ('ReverseThickness', 'ReverseDirection'):
                        if verdict == 'ok':
                            break
                        if verdict == 'other':
                            refuse(near, far)
                        self.flip_built_base_flange(member, tried)
                        verdict, near, far = judge()
                        tried.append('%s -> extent %.4f..%.4f mm' % (member, min(near, far), max(near, far)))
                        if verdict == 'wrong' and member == 'ReverseThickness':
                            self.flip_built_base_flange(member, tried)  # put it back before the other member
                            verdict, near, far = judge()
                    if verdict != 'ok':
                        raise RuntimeError('base flange thickness stays on the wrong side of its sketch after the reverse flag before '
                                           'CreateFeature, ReverseDirection and a ModifyDefinition toggle of each (%s; %s)' % (call_inputs, '; '.join(tried)))
                    mitigations['baseflange-modify-reverse']['fallback_ok'] += 1
        self.sheet = dict(p, normal=axis_index)
        if self.folder is not None:
            log_line(self.folder, 'option', 'base flange: corner_relief and corner_gap have no Sheet-Metal setting in '
                     'SolidWorks; they belong to Corner Relief features and a flat base flange has no corners')
        return feature

    def flange_profile(self, p, edge, a, b, span, angle, height, axis_index, sign):
        """One edge's profile sketch (the API Help edge-flange example); returns the sketch."""
        global call_inputs
        doc, sm = self.doc, self.doc.SketchManager
        call_inputs = 'DAngle(rad)=%g FlipDir=False edge(mm)=%s..%s' % (angle, a, b)
        sketch_feature = check(doc.InsertSketchForEdgeFlange(edge, angle, False), 'InsertSketchForEdgeFlange returned no sketch: ' + call_inputs)
        doc.ClearSelection2(True)
        check(sketch_feature.Select2(False, 0), 'edge flange sketch selection failed')
        doc.EditSketch()
        profile = check(sm.ActiveSketch, 'edge flange profile sketch is not active')
        matrix = tuple(float(v) for v in profile.ModelToSketchTransform.ArrayData)
        if not matrix_usable(matrix):
            raise RuntimeError('edge flange profile sketch: ModelToSketchTransform matrix unusable: ' + ','.join('%.9g' % v for v in matrix))
        if span is None:
            # The API Help's edge-flange example: convert the flange edge into the
            # profile sketch, then draw the other three sides from its end points.
            select(doc, edge)
            check(sm.SketchUseEdge3(False, False), 'SketchUseEdge3 did not convert the flange edge')
            segments = check(profile.GetSketchSegments(), 'converted flange edge missing from the profile sketch')
            # GetSketchSegments returns ISketchSegment; the end points are ISketchLine members.
            line = api_interface(segments[0], 'SketchLine')
            points = [line.GetStartPoint2(), line.GetEndPoint2()]
            pa, pb = ((float(q.X), float(q.Y)) for q in points)
        else:
            pa, pb = (matrix_point(matrix, xyz(q))[:2] for q in span)
        du, dv = profile_offset(matrix, pa, pb, height, axis_index, sign)
        loop = [pa, (pa[0]+du, pa[1]+dv), (pb[0]+du, pb[1]+dv), pb] + ([pa] if span else [])
        for q0, q1 in zip(loop, loop[1:]):
            check(create_entity(sm, 'CreateLine', q0[0], q0[1], 0.0, q1[0], q1[1], 0.0), 'edge flange profile line failed')
        doc.ClearSelection2(True)
        sm.InsertSketch(True)
        return profile

    def edge_flange(self, p):
        global call_inputs
        doc = self.doc
        many = len(p['edges']) > 1
        if many and sw_major < 30:
            raise NotScripted('sheetmetal flange on several edges: the Corner Relief feature (ICornerReliefFeatureData) '
                              'needs SolidWorks 2022 (revision 30) or newer; this is revision ' + str(sw_major))
        edges = [resolve(doc, query) for query in p['edges']]
        settings = flange_settings(p, self.sheet)
        axis_index, sign = signed_axis(p.get('direction', '+Z'))
        angle, height = math.radians(p['angle']), p['height']*MM
        profile_height, offset_height = height, height
        flange_reference = ''
        if many:
            flange_reference = probe_candidate or CORNER_CANDIDATES[0]
            profile_height, offset_height = multi_edge_lengths(flange_reference, height, self.sheet['thickness']*MM)
        profiles, ends = [], []
        for edge in edges:
            a, b = (tuple(float(v)*1000 for v in vertex.GetPoint()[:3]) for vertex in (edge.GetStartVertex(), edge.GetEndVertex()))
            span = flange_span(p, a, b)
            ends.append(span)
            profiles.append(self.flange_profile(p, edge, a, b, span, angle, profile_height, axis_index, sign))
        call_inputs = ('OffsetDistance(m)=%g BendAngle(rad)=%g OffsetDimType=%d PositionType=%d radius(mm)=%s k_factor=%s relief=%s span=%s edges=%d%s'
                       % (offset_height, angle, settings['dim'], settings['position'], settings['radius'] or 'default',
                          settings['k_factor'] or 'default', settings['relief'],
                          ends[0] or 'full', len(edges), (' GapDistance(m)=%g profile(m)=%g flange=%s' % (p['corner_gap']*MM, profile_height, flange_reference)) if many else ''))
        feature = self.edge_flange_feature(p, edges, profiles, angle, offset_height, settings, many)
        if feature.GetTypeName2() != 'EdgeFlange':
            raise RuntimeError('CreateFeature(edge flange) returned a %s feature' % feature.GetTypeName2())
        if settings['radius'] or settings['k_factor']:
            self.flange_bend_readback(feature, settings)
        if self.folder is not None and (settings['dim'] != 1 or settings['position'] != 1):
            log_line(self.folder, 'option', 'flange option chosen: length measured to the %s, position %s'
                     % ('inner virtual sharp' if settings['dim'] == 2 else 'outer virtual sharp',
                        'material outside' if settings['position'] == 2 else 'material inside'))
        self.flange_axis = (axis_index, sign)
        if many:
            self.corner_relief(p, feature)
        return feature

    def edge_note(self, text):
        """One edge-flange step, written to the log at once (revision 29: CreateFeature answered Nothing and the data setup was not in the log)."""
        if self.folder is not None:
            log_line(self.folder, 'edge flange', text)

    def edge_flange_data(self, edges, profiles, angle, offset_height, settings, many, p, example_order):
        """IEdgeFlangeFeatureData for the edge flange: CreateDefinition, AddEdges and the members, each put under its own guard whose failure
        (an Err 438, a refusal) is logged and returned in `notes`, and its answer read back. There is no Initialize on this interface: the members
        are set directly. example_order puts them in the order of the API Help "Create Edge Flange" example (the radius first, the flange's own
        allowance fetched from the data with GetCustomBendAllowance); the other order is the builder's first one."""
        import pythoncom
        from win32com.client import VARIANT
        fm = self.doc.FeatureManager
        data = check(fm.CreateDefinition(swFmEdgeFlange), 'CreateDefinition(swFmEdgeFlange) returned nothing')
        notes = []
        dispatch = pythoncom.VT_ARRAY | pythoncom.VT_DISPATCH
        errors = data.AddEdges(VARIANT(dispatch, tuple(edges)), VARIANT(dispatch, tuple(profiles)))
        self.edge_note('IEdgeFlangeFeatureData.AddEdges returned %s for %d edge(s)' % (errors, len(edges)))
        if errors != 0:
            raise RuntimeError('IEdgeFlangeFeatureData.AddEdges returned swEdgeFlangeError_e %s' % errors)

        def put(name, value):
            try:
                setattr(data, name, value)
            except Exception as exc:
                notes.append('IEdgeFlangeFeatureData.%s raised %s: %s' % (name, type(exc).__name__, exc))
                self.edge_note(notes[-1])

        def allowance_steps():
            put('UseDefaultBendAllowance', not settings['k_factor'])
            if settings['k_factor']:
                # S02j: the flange's own K-factor. ICustomBendAllowance and SetCustomBendAllowance are in the 25.5.0 interop (SolidWorks 2017+).
                try:
                    if example_order:
                        allowance = check(data.GetCustomBendAllowance(), 'IEdgeFlangeFeatureData.GetCustomBendAllowance returned nothing')
                    else:
                        allowance = check(fm.CreateCustomBendAllowance(), 'CreateCustomBendAllowance returned nothing')
                    allowance.Type = swBendAllowanceKFactor
                    allowance.KFactor = settings['k_factor']
                    data.SetCustomBendAllowance(allowance)
                except Exception as exc:
                    notes.append('the flange allowance raised %s: %s' % (type(exc).__name__, exc))
                    self.edge_note(notes[-1])

        def radius_steps():
            put('UseDefaultBendRadius', not settings['radius'])
            if settings['radius']:
                put('BendRadius', settings['radius']*MM)

        def size_steps():
            put('BendAngle', angle)
            put('OffsetType', swFlangeOffsetBlind)
            put('OffsetDistance', offset_height)
            put('OffsetDimType', settings['dim'])
            put('PositionType', settings['position'])
            put('UsePositionOffset', False)

        def relief_steps():
            mode, relief_type, width, depth = settings['relief']
            put('UseDefaultBendRelief', mode == 0)
            if mode:
                put('AutoReliefType', relief_type)
                put('UseReliefRatio', mode == 1)
                if mode == 1:
                    put('ReliefRatio', 0.5)
                else:
                    put('ReliefWidth', width*MM)
                    put('ReliefDepth', depth*MM)

        if example_order:
            radius_steps()
            if many:
                put('GapDistance', p['corner_gap']*MM)  # IEdgeFlangeFeatureData.GapDistance: the gap between adjacent flanges at their corner.
            size_steps()
            allowance_steps()
            relief_steps()
        else:
            size_steps()
            allowance_steps()
            radius_steps()
            relief_steps()
            if many:
                put('GapDistance', p['corner_gap']*MM)
        return data, notes

    def edge_flange_feature(self, p, edges, profiles, angle, offset_height, settings, many):
        """CreateFeature(edge flange). Revision 29 (SolidWorks 2021, field 2026.11.24.4): CreateFeature answered Nothing for every edge flange
        and the data setup was not in the log. Now every member put is guarded and logged, and the flange is tried three ways, each failure
        logged as it happens: the data as built, the data again with the members set directly in the API Help example's order after a rebuild
        (edgeflange-featuredata-no-initialize: IEdgeFlangeFeatureData has no Initialize), and the older IFeatureManager.InsertSheetMetalEdgeFlange2
        (edgeflange-legacy-insert; its argument list is from SolidWorks API Help, help.solidworks.com, "InsertSheetMetalEdgeFlange2 Method
        (IFeatureManager)", obsolete since it was superseded by CreateDefinition and CreateFeature, available since SolidWorks 2007)."""
        global call_inputs
        import pythoncom
        from win32com.client import VARIANT
        doc, fm = self.doc, self.doc.FeatureManager
        inputs, failures = call_inputs, []

        def refused(label, notes):
            text = '%s returned no feature: %s%s%s' % (label, inputs, ' (%s)' % '; '.join(notes) if notes else '', selection_summary(doc))
            failures.append(text)
            self.edge_note('attempt failed: ' + text)

        data, notes = self.edge_flange_data(edges, profiles, angle, offset_height, settings, many, p, False)
        doc.ClearSelection2(True)
        feature = fm.CreateFeature(data)
        if feature is not None:
            return feature
        refused('CreateFeature(edge flange)', notes)
        record_mitigation('edgeflange-featuredata-no-initialize', primary_failed=True, always=True)
        rebuilt = doc.EditRebuild3()
        self.edge_note('EditRebuild3 returned %s before the second try' % rebuilt)
        data, notes = self.edge_flange_data(edges, profiles, angle, offset_height, settings, many, p, True)
        doc.ClearSelection2(True)
        feature = fm.CreateFeature(data)
        if feature is not None:
            mitigations['edgeflange-featuredata-no-initialize']['fallback_ok'] += 1
            return feature
        refused('CreateFeature(edge flange, members set directly in the API Help example order)', notes)
        record_mitigation('edgeflange-legacy-insert', primary_failed=True, always=True)
        if many:
            failures.append('InsertSheetMetalEdgeFlange2 not tried: it has no corner gap or corner relief for several edges')
            self.edge_note('attempt skipped: ' + failures[-1])
        else:
            mode, relief_type, width, depth = settings['relief']
            # swInsertEdgeFlangeOptions_e is a bitmask: UseDefaultRadius 0x1, UseReliefRatio 0x40, UseDefaultRelief 0x80.
            options = (0x1 if not settings['radius'] else 0) | (0x80 if mode == 0 else 0) | (0x40 if mode == 1 else 0)
            allowance = None
            if settings['k_factor']:
                allowance = check(fm.CreateCustomBendAllowance(), 'CreateCustomBendAllowance returned nothing')
                allowance.Type = swBendAllowanceKFactor
                allowance.KFactor = settings['k_factor']
            dispatch = pythoncom.VT_ARRAY | pythoncom.VT_DISPATCH
            doc.ClearSelection2(True)
            inputs += ' InsertSheetMetalEdgeFlange2 options=%d radius(m)=%g ratio=0.5 width(m)=%g depth(m)=%g' % (options, settings['radius']*MM, width*MM, depth*MM)
            feature = fm.InsertSheetMetalEdgeFlange2(VARIANT(dispatch, tuple(edges)), VARIANT(dispatch, tuple(profiles)), options, angle, settings['radius']*MM,
                                                     settings['position'], offset_height, relief_type, 0.5, width*MM, depth*MM, settings['dim'], allowance)
            if feature is not None:
                mitigations['edgeflange-legacy-insert']['fallback_ok'] += 1
                return feature
            refused('InsertSheetMetalEdgeFlange2', [])
        call_inputs = inputs
        raise RuntimeError('CreateFeature(edge flange) returned no feature: ' + inputs + '; ' + '; '.join(failures))

    def flange_bend_readback(self, feature, settings):
        """S02j: IFeature.GetDefinition on the built flange; its own bend radius and K-factor must have stuck."""
        data = check(feature.GetDefinition(), 'edge flange feature data unavailable for the bend read-back')
        text, failures = [], []
        use_radius, radius = bool(data.UseDefaultBendRadius), float(data.BendRadius)*1000
        text.append('UseDefaultBendRadius=%s BendRadius=%.6g mm' % (use_radius, radius))
        if settings['radius'] and (use_radius or abs(radius - settings['radius']) > 1e-4):
            failures.append('bend radius %.6g mm (default %s), wanted %.6g' % (radius, use_radius, settings['radius']))
        use_allowance = bool(data.UseDefaultBendAllowance)
        allowance = data.GetCustomBendAllowance()
        k_value = None if allowance is None else float(allowance.KFactor)
        text.append('UseDefaultBendAllowance=%s allowance type=%s KFactor=%s' % (
            use_allowance, None if allowance is None else allowance.Type, 'unavailable' if k_value is None else '%.6g' % k_value))
        if settings['k_factor'] and (use_allowance or allowance is None or allowance.Type != swBendAllowanceKFactor
                                      or abs(k_value - settings['k_factor']) > 1e-6):
            failures.append('K-factor %s (default %s), wanted %.6g' % (k_value, use_allowance, settings['k_factor']))
        text = 'edge flange bend read-back: ' + '; '.join(text)
        if self.folder is not None:
            log_line(self.folder, 'option', text)
        if failures:
            raise RuntimeError('the flange kept ' + ' and '.join(failures) + ': ' + text)

    def corner_relief(self, p, flange):
        """Two-bend Corner Relief feature (ICornerReliefFeatureData, SolidWorks 2022+) on
        the corners the multi-edge flange created. The relief type is mapped exactly;
        the size goes to ISMCornerReliefData.SlotLength/SlotWidth (see the audit: what
        SolidWorks does with those two members for each relief type is not documented),
        and is read back from the feature data so a size that did not stick fails."""
        global call_inputs
        import pythoncom
        from win32com.client import VARIANT
        doc, fm = self.doc, self.doc.FeatureManager
        relief_type = CORNER_RELIEF[p['corner_relief']]
        size = p['corner_relief_size']*MM
        call_inputs = 'Initialize(TwoBend) CollectAllCorners(ReliefType=%d) size(m)=%g relief=%s' % (relief_type, size, p['corner_relief'])
        doc.ClearSelection2(True)
        data = check(fm.CreateDefinition(swFmCornerRelief), 'CreateDefinition(swFmCornerRelief) returned nothing')
        check(data.Initialize(swCornerReliefBendType_TwoBend), 'ICornerReliefFeatureData.Initialize(TwoBend) returned False: ' + call_inputs)
        corners = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_VARIANT, None)
        error = data.CollectAllCorners(relief_type, corners)
        if error == swCornerReliefError_InvalidBody:
            # Round 8 (field, 34.4.0, S03a-f/S05a): swCornerReliefError_e 2 is InvalidBody. The feature data has no body to
            # look for corners in until ICornerReliefFeatureData.SetBodyScope names the sheet-metal body; scope it to the
            # part's one solid body and collect again, then once more after Initialize again if it is still InvalidBody.
            record_mitigation('corner-relief-body-scope', primary_failed=True, always=True)
            bodies = list(api_interface(doc, 'PartDoc').GetBodies2(swSolidBody, False) or ())
            call_inputs += '; CollectAllCorners returned swCornerReliefError_e 2 (InvalidBody); solid bodies in the part: %d' % len(bodies)
            if len(bodies) != 1:
                raise RuntimeError('ICornerReliefFeatureData.CollectAllCorners returned swCornerReliefError_e 2 (InvalidBody) and the part has %d solid '
                                   'bodies, so there is no one body to pass to SetBodyScope: %s' % (len(bodies), call_inputs))
            scope_before = data.GetBodyScope()
            scope_error = data.SetBodyScope(bodies[0])
            call_inputs += '; GetBodyScope before=%s; SetBodyScope(the solid body) returned %s' % ('Nothing' if scope_before is None else 'a body', scope_error)
            if scope_error != 0:
                raise RuntimeError('ICornerReliefFeatureData.SetBodyScope returned swCornerReliefError_e %s: %s' % (scope_error, call_inputs))
            corners = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_VARIANT, None)
            error = data.CollectAllCorners(relief_type, corners)
            if error == swCornerReliefError_InvalidBody:
                call_inputs += '; CollectAllCorners after SetBodyScope returned 2 again, Initialize(TwoBend) once more'
                check(data.Initialize(swCornerReliefBendType_TwoBend), 'ICornerReliefFeatureData.Initialize(TwoBend) returned False after SetBodyScope: ' + call_inputs)
                corners = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_VARIANT, None)
                error = data.CollectAllCorners(relief_type, corners)
            if error == 0:
                mitigations['corner-relief-body-scope']['fallback_ok'] += 1
        if error != 0:
            raise RuntimeError('ICornerReliefFeatureData.CollectAllCorners returned swCornerReliefError_e %s: %s' % (error, call_inputs))
        found = tuple(corners.value or ())
        if not found:
            raise RuntimeError('ICornerReliefFeatureData.CollectAllCorners found no corners after the multi-edge flange: ' + call_inputs)
        member = CORNER_SIZE_MEMBER.get(relief_type)
        for corner in found:
            if member:
                corner.RatioToThickness = False
                setattr(corner, member, size)
        # Round 10: the read-back is the size on the collected corner objects, and only the dimension the relief type keeps
        # (field, 34.4.0: round SlotLength=0 SlotWidth=size, square SlotLength=size SlotWidth=0, tear no size).
        for index, corner in enumerate(found):
            if member and abs(float(getattr(corner, member)) - size) > 1e-9:
                raise RuntimeError('corner %d kept %s=%g, not the requested %g m: %s' % (index, member, float(getattr(corner, member)), size, call_inputs))
        feature = check(fm.CreateFeature(data), 'CreateFeature(corner relief) returned no feature: ' + call_inputs)
        if self.folder is not None:
            log_line(self.folder, 'option', 'corner relief %s: type mapped to swCornerReliefType_e %d; corner_relief_size %g mm set as '
                     '%s of each corner (%s); corner_gap %g mm set as IEdgeFlangeFeatureData.GapDistance'
                     % (p['corner_relief'], relief_type, p['corner_relief_size'], member or 'nothing',
                        'tear relief has no size' if relief_type == swCornerTearRelief else 'the one slot dimension this relief type keeps',
                        p['corner_gap']))
        return feature

    def hem(self, p):
        global call_inputs
        doc, fm = self.doc, self.doc.FeatureManager
        query = p['edge']['edge']
        point = list(query['through'])
        if p['edge'].get('feature') == 'flange_free_edge':
            # The flange's free edge is at its far end, whatever height datum
            # the recipe's coordinates assumed: use the measured flange top.
            axis_index, sign = check(self.flange_axis, 'hem: no flange to hem')
            top = measured_extreme(doc, axis_index, sign)
            if abs(point[axis_index] - top) > 1e-6:
                record_mitigation('hem-edge-at-flange-top', always=True)
                if self.folder is not None:
                    log_line(self.folder, 'option', 'hem edge: recipe point %s, flange free edge at %s=%.4f mm' % (point, 'XYZ'[axis_index], top))
                point[axis_index] = top
        hem_axis, hem_sign = signed_axis(p['direction'])
        before = measured_extreme(doc, hem_axis, 1)
        volume_before, com_before = measured_volume(doc), measured_center(doc)
        hem_type = swHemTypeOpen if p['gap'] > 0 else swHemTypeClosed
        # Round 9 probe candidates: Reverse False / True, each on the edge the recipe names or on the edge at the other face of the
        # flange top (one sheet thickness away along the hem axis). The first approach is also the one used outside probe mode.
        candidate = probe_candidate or HEM_CANDIDATES[0]
        reverse = candidate.endswith('reverse-true')
        if candidate.startswith('edge-other-face'):
            thickness = float(self.sheet['thickness'])
            top = measured_extreme(doc, hem_axis, 1)
            point[hem_axis] = point[hem_axis] - thickness if abs(point[hem_axis] - top) < 1e-6 else point[hem_axis] + thickness
        edge = resolve(doc, {'edge': {'through': point, 'dir': query['dir']}})
        doc.ClearSelection2(True)
        select(doc, edge, False, 0)
        call_inputs = 'Type=%d Position=Inside(%d) Reverse=%s DLength(m)=%g DGap(m)=%g edge(mm)=%s candidate=%s' % (
            hem_type, swHemPositionTypeInside, reverse, p['length']*MM, p['gap']*MM, point, candidate)
        feature = fm.InsertSheetMetalHem2(hem_type, swHemPositionTypeInside, reverse, p['length']*MM, p['gap']*MM,
            0.0, 0.0, 0.0, None, True, swSheetMetalReliefRectangular, swReliefTearTypeRip, True, 0.5, 0.0, 0.0)
        check(feature, 'InsertSheetMetalHem2 returned no feature: ' + call_inputs)
        if feature.GetTypeName2() != 'Hem':
            raise RuntimeError('InsertSheetMetalHem2 returned a %s feature' % feature.GetTypeName2())
        # Round 10 (field, SolidWorks 2026, S04a/S04f): the hem-axis + extreme rose by thickness plus gap for every candidate, and S04a
        # (-Y) and S04f (+Y) saved the same bbox, volume and center of mass, so that extreme cannot tell the sides apart and is only
        # information. The verdict is the added material's centroid against the flange mid-plane (hem_side_verdict).
        after = measured_extreme(doc, hem_axis, 1)
        volume_after, com_after = measured_volume(doc), measured_center(doc)
        ok, detail = hem_side_verdict(hem_axis, hem_sign, before, float(self.sheet['thickness']), volume_before, volume_after, com_before, com_after)
        note = '%s+ extreme %.4f -> %.4f mm, recipe direction %s; %s' % ('XYZ'[hem_axis], before, after, p['direction'], detail)
        if self.folder is not None:
            log_line(self.folder, 'option', 'hem side: ' + note + '; ' + call_inputs)
        if not ok:
            raise RuntimeError('hem folded to the wrong side of the flange (%s): %s' % (note, call_inputs))
        self.probe_note = note
        return feature

    def drawing_view(self, drawing, path, orientation, label, source=None):
        """Create the base view (a model view by name) or a projected view of `source`, check its scale."""
        global call_inputs
        doc = self.doc
        x, y = DRAWING_VIEW_POSITIONS[label]
        doc.ClearSelection2(True)
        if source is None:
            call_inputs = 'model=%s view=%s at(m)=%g,%g,0' % (pathlib.Path(path).name, orientation, x, y)
            view = drawing.CreateDrawViewFromModelView3(path, orientation, x, y, 0.0)
        else:
            call_inputs = 'projected from %s at(m)=%g,%g,0' % (source.GetName2(), x, y)
            check(doc.Extension.SelectByID2(source.GetName2(), 'DRAWINGVIEW', 0.0, 0.0, 0.0, False, 0, None, 0),
                  'the base view could not be selected to project from: ' + call_inputs)
            view = drawing.CreateUnfoldedViewAt3(x, y, 0.0, False)
        check(view, 'the %s view was not created: %s' % (label, call_inputs))
        doc.ClearSelection2(True)
        if abs(float(view.ScaleDecimal) - 1.0) > 1e-9:
            # The sheet scale was set to 1:1 first; a view that still is not 1:1 is given the scale itself.
            record_mitigation('drawing-view-scale-explicit', primary_failed=True, always=True)
            view.UseSheetScale = 0
            view.ScaleDecimal = 1.0
            if abs(float(view.ScaleDecimal) - 1.0) > 1e-9:
                raise RuntimeError('the %s view scale is %g, not 1:1, after setting it: %s' % (label, float(view.ScaleDecimal), call_inputs))
            mitigations['drawing-view-scale-explicit']['fallback_ok'] += 1
        return view

    def drawing_dimension(self, view, plan, position, expected, label):
        """Select the planned edges in the view, add the dimension and read its value back."""
        global call_inputs
        doc = self.doc
        call_inputs = '%s view=%s edges=%s text(m)=%g,%g expected(mm)=%g' % (
            label, view.GetName2(), [r['kind'] for r in plan], position[0], position[1], expected)
        check(self.drawing_interface.ActivateView(view.GetName2()), 'ActivateView failed: ' + call_inputs)
        doc.ClearSelection2(True)
        for index, record in enumerate(plan):
            try:
                select(doc, record['entity'], index > 0, 0, True, view)
            except RuntimeError as exc:
                record_mitigation('drawing-select-entity-via-view', primary_failed=True, always=True)
                check(view.SelectEntity(record['entity'], index > 0), 'IView.SelectEntity failed after: %s: %s' % (exc, call_inputs))
                mitigations['drawing-select-entity-via-view']['fallback_ok'] += 1
        selected = doc.SelectionManager.GetSelectedObjectCount2(-1)
        if selected != len(plan):
            raise RuntimeError('%d edges are selected, not %d: %s' % (selected, len(plan), call_inputs))
        display = check(doc.AddDimension2(position[0], position[1], 0.0), 'AddDimension2 returned no dimension: ' + call_inputs)
        measured = float(check(display.GetDimension2(0), 'the new dimension has no value object: ' + call_inputs).SystemValue) / MM
        if abs(measured - expected) > 1e-6:
            raise RuntimeError('the drawing dimension measured %.6f mm, not %g mm: %s' % (measured, expected, call_inputs))
        doc.ClearSelection2(True)
        return measured

    def drawing(self, op):
        """D05a: sheet at 1:1 from the default drawing template, a base view of the model, two projected views,
        every linear dimension on the view edges that its model points project to, then a read-back of every
        dimension in the drawing against the recipe's values."""
        global call_inputs
        doc = self.doc
        drawing = self.drawing_interface = api_interface(doc, 'DrawingDoc')
        model = next(d for d in DESIGNS if d['id'] == op['model'])
        bbox = model['expect']['bbox']
        path = str(self.folder / (op['model'] + '.sldprt'))
        sheet = check(drawing.GetCurrentSheet(), 'the new drawing has no current sheet')
        call_inputs = 'Numerator=1 Denominator=1'
        check(sheet.SetScale(1.0, 1.0, False, False), 'ISheet.SetScale(1, 1) failed: ' + call_inputs)
        base = self.drawing_view(drawing, path, '*Top', 'base')
        vertical = self.drawing_view(drawing, path, '', 'vertical', base)
        beside = self.drawing_view(drawing, path, '', 'beside', base)
        views = (('base', base), ('vertical', vertical), ('beside', beside))
        axes = {label: drawing_axis(tuple(float(v) for v in view.ModelToViewTransform.ArrayData)) for label, view in views}
        if axes['base'] != 1 or axes['vertical'] != 2:
            raise RuntimeError('the views look along the wrong axes (base %s, vertical %s; the L is seen along Y and the hole along Z)'
                               % tuple('XYZ'[axes[k]] for k in ('base', 'vertical')))
        if self.folder is not None:
            log_line(self.folder, 'option', 'drawing: sheet scale 1:1, views %s' % ', '.join(
                '%s %s looks along %s' % (label, view.GetName2(), 'XYZ'[axes[label]]) for label, view in views))
        cache = {}
        for index, dimension in enumerate(op['dimensions']):
            first, second = (tuple(c * MM for c in point) for point in dimension['between'])
            chosen = None
            for label, view in views:
                if label not in cache:
                    cache[label] = drawing_edges(view, bbox)
                records, drop, space = cache[label]
                plan = dimension_plan(records, flat(first, drop), flat(second, drop))
                if plan:
                    chosen = (label, view, plan, space)
                    break
            if chosen is None:
                raise RuntimeError('no view shows the edges for the %g dimension between %s and %s' % (
                    dimension['value'], dimension['between'][0], dimension['between'][1]))
            label, view, plan, space = chosen
            outline = view.GetOutline()
            position = (max(outline[0], outline[2]) + DRAWING_TEXT_STEP * (index + 1), max(outline[1], outline[3]) + DRAWING_TEXT_STEP * (index + 1))
            measured = self.drawing_dimension(view, plan, position, float(dimension['value']), 'dimension %d' % (index + 1))
            if self.folder is not None:
                log_line(self.folder, 'option', 'drawing dimension %g: %s view %s, %s, entity coordinates were %s coordinates, measured %.6f mm'
                         % (dimension['value'], label, view.GetName2(), ' + '.join(r['kind'] for r in plan), space, measured))
        found = drawing_dimension_values(drawing)
        want = sorted(round(float(d['value']), 4) for d in op['dimensions'])
        got = sorted(round(value, 4) for _, value in found)
        if got != want:
            raise RuntimeError('the drawing holds the dimensions %s mm, not the recipe\'s %s mm' % (got, want))
        if self.folder is not None:
            log_line(self.folder, 'option', 'drawing read-back: %s' % ', '.join('%s %g mm' % pair for pair in found))
        return doc

    def export_drawing(self, path):
        """Save a copy of the sheet as DXF (R2000, which the recipe allows) and check the file."""
        global step
        app = self.app
        previous = app.GetUserPreferenceIntegerValue(swDxfVersion)
        try:
            check(app.SetUserPreferenceIntegerValue(swDxfVersion, swDxfFormat_R2000), 'cannot set the DXF version')
            if app.GetUserPreferenceIntegerValue(swDxfVersion) != swDxfFormat_R2000:
                raise RuntimeError('the DXF version did not stay at R2000 (%d)' % swDxfFormat_R2000)
            save(self.doc, path)
        finally:
            # Do not let restoring the setting replace the failing call's diagnostic.
            failing_step = step
            app.SetUserPreferenceIntegerValue(swDxfVersion, previous)
            step = failing_step
        set_step('DXF file check')
        if not path.is_file() or path.stat().st_size == 0:
            raise RuntimeError('the DXF export wrote no data to ' + path.name)
        if self.folder is not None:
            log_line(self.folder, 'option', 'drawing DXF: %s, %d bytes, DXF version R2000 (3), previous setting %d restored; scale and '
                     'text options left at the user defaults (the interop does not say what their values mean)' % (path.name, path.stat().st_size, previous))

    def sheetmetal(self, op):
        global call_inputs
        p, action = op.get('app', {}), op['action']
        doc = self.doc
        if action == 'base_flange':
            return self.base_flange(p)
        if action == 'flange':
            return self.edge_flange(p)
        if action == 'hem':
            return self.hem(p)
        if action == 'corner_round':
            doc.ClearSelection2(True)
            thickness_axis = 'XYZ'[self.sheet['normal']]
            for i, corner in enumerate(p['corners']):
                select(doc, resolve(doc, {'edge': {'through': corner, 'dir': thickness_axis}}), i > 0, 0)
            call_inputs = 'Type=Fillet Distance(m)=%g corners(mm)=%s' % (p['r']*MM, p['corners'])
            doc.InsertSheetMetalBreakCorner(swBreakCornerTypeFillet, p['r']*MM)
            feature = newest_feature(doc)
            if feature is None or feature.GetTypeName2() != 'BreakCorner':
                raise RuntimeError('InsertSheetMetalBreakCorner created no BreakCorner feature (%s)' % call_inputs)
            return feature
        # flat_pattern, saved folded: SolidWorks keeps a Flat-Pattern feature in
        # every sheet-metal part, suppressed while the part is folded.
        feature = check(find_feature(doc, 'FlatPattern'), 'no Flat-Pattern feature in the sheet-metal part')
        states = feature.IsSuppressed2(swThisConfiguration, None)
        if not states or not all(states):
            raise RuntimeError('the flat pattern is unfolded; the recipe saves the folded part')
        return feature

    def world_axis(self, direction):
        doc = self.doc
        doc.ClearSelection2(True)
        sm = doc.SketchManager
        sm.Insert3DSketch(True)
        segment = check(sm.CreateLine(0, 0, 0, *[v*0.01 for v in axis(direction)]), 'axis line failed')
        segment.ConstructionGeometry = True
        sm.Insert3DSketch(True)
        doc.ClearSelection2(True)
        select(doc, segment, topology=False)
        check(doc.InsertAxis2(True), 'reference axis creation failed')
        return check(newest_feature(doc), 'reference axis missing')

    def reference_plane(self, value):
        plane, offset = plane_parameters(value)
        planes = []
        feature = self.doc.FirstFeature()
        while feature is not None:
            if feature.GetTypeName2() == 'RefPlane':
                planes.append(feature)
            feature = feature.GetNextFeature()
        feature = planes[{'XY': 0, 'XZ': 1, 'YZ': 2}[plane]]
        self.doc.ClearSelection2(True)
        check(feature.Select2(False, 0), 'plane selection failed')
        if offset:
            check(self.doc.FeatureManager.InsertRefPlane(8, offset*MM, 0, 0, 0, 0), 'reference plane creation failed')
            feature = check(newest_of_type(self.doc, 'RefPlane'), 'reference plane feature missing')
            if self.folder is not None:
                log_line(self.folder, 'option', 'reference plane %g mm from %s: %s (%s)' % (offset, plane, feature.Name, feature.GetTypeName2()))
        return feature

    def component_entity(self, query, cylindrical=False):
        component = self.components[query['component']]
        model = check(component.GetModelDoc2(), 'component model is not loaded')
        if query['component'] in self.config_of:
            # The part's own geometry is that of its active configuration: show the one this component references first.
            activate_configuration(model, self.config_of[query['component']], 'the part configuration')
        entity = resolve(model, {k:v for k,v in query.items() if k != 'component'}, cylindrical)
        return check(component.GetCorrespondingEntity(entity), 'component entity mapping failed')

    def component_face(self, query):
        """The planar face, bounded by the circular edge `query`, whose normal is parallel to the circle's axis, mapped into the assembly."""
        component = self.components[query['component']]
        model = check(component.GetModelDoc2(), 'component model is not loaded')
        edge = resolve(model, {k: v for k, v in query.items() if k != 'component'})
        direction = tuple(float(v) for v in edge.GetCurve().CircleParams[3:6])
        length = math.sqrt(sum(v*v for v in direction))
        for face in edge.GetTwoAdjacentFaces2() or ():
            normal = face.Normal
            size = math.sqrt(sum(v*v for v in normal))
            if face.GetSurface().IsPlane() and length and size and abs(sum(a*b for a, b in zip(direction, normal))) / (length*size) >= 1 - 1e-6:
                return check(component.GetCorrespondingEntity(face), 'component face mapping failed')
        raise RuntimeError('no planar face with a normal along the circle axis %s is bounded by the edge %s' % (direction, json.dumps(query, sort_keys=True)))

    def add_tangent_mate(self, constraint):
        """A tangent mate between a cylinder (a) and a plane (b) on the recipe's side.

        AddMate5 with swMateTANGENT; the alignment that puts a cylinder outside a plane is
        anti-aligned (the two face normals oppose), inside is aligned. SolidWorks decides the
        side, so the component's GetBox is measured after the mate and, when it is on the
        other side, the mate is undone and made again with the other alignment, once."""
        import pythoncom
        from win32com.client import VARIANT
        assembly = api_interface(self.doc, 'AssemblyDoc')
        normal, point, outside = tangent_plane(constraint)
        moving = self.components[constraint['a']['component']]
        first = swMateAlignANTI_ALIGNED if outside else swMateAlignALIGNED
        tried = []
        radius = cylinder_radius(self.component_entity(constraint['a'], True))
        for attempt, align in enumerate((first, swMateAlignANTI_ALIGNED + swMateAlignALIGNED - first)):
            self.doc.ClearSelection2(True)
            select(self.doc, self.component_entity(constraint['a'], True), False, 1)
            select(self.doc, self.component_entity(constraint['b']), True, 1)
            errors = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
            feature = assembly.AddMate5(*tangent_arguments(align), errors)
            if errors.value != swAddMateError_NoError:
                raise RuntimeError('SolidWorks AddMate5 error %s (tangent mate, alignment %d, %s on %s, solution %s)' % (
                    errors.value, align, constraint['a']['component'], constraint['b']['component'], constraint.get('solution', 'outside')))
            check(feature, 'mate API returned no mate')
            box = check(moving.GetBox(False, False), 'component box unavailable after the tangent mate')
            ok, text = tangent_side(box, normal, point, outside, radius)
            tried.append('alignment %d: %s' % (align, text))
            if ok:
                if attempt:
                    mitigations['tangent-other-alignment']['fallback_ok'] += 1
                if self.folder is not None:
                    log_line(self.folder, 'option', 'tangent mate side check: ' + '; '.join(tried))
                return feature
            if attempt == 0:
                record_mitigation('tangent-other-alignment', primary_failed=True, always=True)
                self.doc.EditUndo2(1)
        raise RuntimeError('tangent mate of %s to %s is on the wrong side with both alignments, solution %s; %s' % (
            constraint['a']['component'], constraint['b']['component'], constraint.get('solution', 'outside'), '; '.join(tried)))

    def configuration(self, p):
        """A second configuration with some components suppressed (AddConfiguration; SetSuppression2 in it)."""
        doc = self.doc
        manager = check(doc.ConfigurationManager, 'configuration manager unavailable')
        existing = [str(n) for n in (doc.GetConfigurationNames() or ())]
        master = str(check(manager.ActiveConfiguration, 'no active configuration').Name)
        if p['name'] in existing:
            raise RuntimeError('configuration %r already exists (existing: %s)' % (p['name'], ', '.join(existing)))
        # Options 0: no alternate name, BOM, suppress-by-default or hide-by-default flags.
        check(manager.AddConfiguration(p['name'], '', '', 0, '', ''),
              'AddConfiguration returned no configuration: name=%r existing=%s' % (p['name'], ', '.join(existing)))
        active = str(manager.ActiveConfiguration.Name)
        if active != p['name']:
            record_mitigation('configuration-activate-after-add', primary_failed=True, always=True)
            activate_configuration(doc, p['name'], 'the new configuration')
            mitigations['configuration-activate-after-add']['fallback_ok'] += 1
        instances = {}
        for label, component in self.components.items():
            instances[label] = str(component.Name2)
        for target in p['suppress']:
            self.suppress_in_active_configuration(target, p['name'])
        wanted = master if p.get('active', 'master') == 'master' else p['name']
        activate_configuration(doc, wanted, 'configuration (configurations: %s)' % ', '.join(existing + [p['name']]))
        if str(manager.ActiveConfiguration.Name) != wanted:
            raise RuntimeError('active configuration is %r, expected %r' % (manager.ActiveConfiguration.Name, wanted))
        self.state_checks.append(dict(kind='configuration', master=master, name=p['name'], targets=list(p['suppress']),
                                      active=wanted, components=instances))
        return self.last or doc

    def display_state(self, p):
        """A display state (IConfiguration.CreateDisplayState) with some components hidden in it."""
        doc = self.doc
        manager = check(doc.ConfigurationManager, 'configuration manager unavailable')
        config = check(manager.ActiveConfiguration, 'no active configuration')
        existing = [str(n) for n in (config.GetDisplayStates() or ())]
        if len(existing) != 1:
            raise RuntimeError('expected the one default display state in the new assembly, found %d: %s' % (len(existing), ', '.join(existing)))
        default = existing[0]
        if p['name'] in existing:
            raise RuntimeError('display state %r already exists (existing: %s)' % (p['name'], ', '.join(existing)))
        check(config.CreateDisplayState(p['name']), 'CreateDisplayState(%r) failed (existing: %s)' % (p['name'], ', '.join(existing)))
        check(config.ApplyDisplayState(p['name']), 'ApplyDisplayState(%r) failed' % p['name'])
        for target in p['hide']:
            component = self.components[target]
            component.Visible = swComponentHidden
            if component.Visible != swComponentHidden:
                # The property put was ignored: name the display state explicitly.
                record_mitigation('displaystate-setvisibility', primary_failed=True, always=True)
                component.SetVisibility(swComponentHidden, swSpecifyDisplayState, (p['name'],))
                if component.Visible != swComponentHidden:
                    raise RuntimeError('component %s is still visible in display state %r after Visible = 0 and SetVisibility(0, 3, [name])'
                                       % (target, p['name']))
                mitigations['displaystate-setvisibility']['fallback_ok'] += 1
        instances = {label: str(component.Name2) for label, component in self.components.items()}
        wanted = default if p.get('active', 'Default') == 'Default' else p['name']
        check(config.ApplyDisplayState(wanted), 'ApplyDisplayState(%r) failed' % wanted)
        self.state_checks.append(dict(kind='display_state', default=default, name=p['name'], targets=list(p['hide']),
                                      active=wanted, components=instances))
        return self.last or doc

    def saved_components(self, model):
        assembly = api_interface(model, 'AssemblyDoc')
        return {str(c.Name2): c for c in (assembly.GetComponents(True) or ())}

    def read_back_configuration(self, model, entry):
        names = sorted(str(n) for n in (model.GetConfigurationNames() or ()))
        if names != sorted([entry['master'], entry['name']]):
            raise RuntimeError('saved file has configurations %s, expected %s' % (names, sorted([entry['master'], entry['name']])))
        manager = model.ConfigurationManager
        active = str(manager.ActiveConfiguration.Name)
        if active != entry['active']:
            raise RuntimeError('saved file has configuration %r active, expected %r' % (active, entry['active']))
        for config in names:
            activate_configuration(model, config, 'saved configuration')
            parts = self.saved_components(model)
            for label, instance in entry['components'].items():
                component = check(parts.get(instance), 'saved component %s (%s) not found in configuration %r' % (label, instance, config))
                expected = config == entry['name'] and label in entry['targets']
                if bool(component.IsSuppressed()) != expected:
                    raise RuntimeError('saved configuration %r: component %s suppressed=%s, expected %s' % (config, label, not expected, expected))
        activate_configuration(model, active, 'saved configuration (reactivating)')
        return 'configurations=%s active=%s suppressed-in-%s=%s' % ('/'.join(names), active, entry['name'], '/'.join(entry['targets']))

    def read_back_display_state(self, model, entry):
        config = check(model.ConfigurationManager.ActiveConfiguration, 'saved file has no active configuration')
        names = sorted(str(n) for n in (config.GetDisplayStates() or ()))
        wanted = sorted([entry['default'], entry['name']])
        if names != wanted:
            raise RuntimeError('saved file has display states %s, expected %s' % (names, wanted))
        def visible(state):
            parts = self.saved_components(model)
            for label, instance in entry['components'].items():
                component = check(parts.get(instance), 'saved component %s (%s) not found' % (label, instance))
                expected = swComponentVisible if not (state == entry['name'] and label in entry['targets']) else swComponentHidden
                if component.Visible != expected:
                    raise RuntimeError('saved display state %r: component %s visible=%s, expected %s' % (state, label, component.Visible, expected))
        # As opened, the active display state is the one that was saved.
        visible(entry['active'])
        for state in names:
            check(config.ApplyDisplayState(state), 'cannot apply saved display state %r' % state)
            visible(state)
        return 'display states=%s hidden-in-%s=%s saved-active=%s' % ('/'.join(names), entry['name'], '/'.join(entry['targets']), entry['active'])

    def check_saved_states(self, path):
        """Reopen the saved assembly and read its configurations / display states back. Returns what was read."""
        import pythoncom
        from win32com.client import VARIANT
        report = [self.read_back_part(entry) for entry in self.state_checks if entry['kind'] == 'part']
        if any(entry['kind'] != 'part' for entry in self.state_checks):
            errors = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
            warnings = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
            model = self.app.OpenDoc6(str(path), swDocASSEMBLY, swOpenDocOptions_Silent, '', errors, warnings)
            if errors.value:
                raise RuntimeError('SolidWorks OpenDoc6 error %s reopening the saved assembly to read its states back' % errors.value)
            model = check(model, 'the saved assembly could not be reopened to read its states back')
            try:
                for entry in self.state_checks:
                    if entry['kind'] != 'part':
                        report.append(self.read_back_configuration(model, entry) if entry['kind'] == 'configuration'
                                      else self.read_back_display_state(model, entry))
            finally:
                self.app.CloseDoc(model.GetTitle())
        return 'saved file read back: ' + '; '.join(report)

    def add_mate(self, constraint):
        import pythoncom
        from win32com.client import VARIANT
        if constraint['type'] == 'tangent':
            return self.add_tangent_mate(constraint)
        assembly = api_interface(self.doc, 'AssemblyDoc')
        # An insert constraint is concentric plus a coincident/distance mate.
        feature = None
        for concentric in ([True, False] if constraint['type'] == 'insert' else [False]):
            self.doc.ClearSelection2(True)
            arguments = mate_arguments(constraint, concentric)
            # Round 9 probe candidates (A05b, field 34.4.0: the edge-to-edge distance mate returned error 0): the distance part of an
            # insert mate with an offset, between the edges or between the planar faces the edges bound, Align 1 or 2, Flip.
            candidate = probe_candidate if (probe_candidate in MATE_CANDIDATES and not concentric and arguments[0] == swMateDISTANCE) else ''
            if candidate:
                arguments = (arguments[0], 2 if 'align2' in candidate else 1, candidate.endswith('flip')) + arguments[3:]
            entities = []
            for i, key in enumerate(('a', 'b')):
                entity = self.component_face(constraint[key]) if candidate.startswith('face') else self.component_entity(constraint[key])
                entities.append(entity)
                select(self.doc, entity, i > 0, 1)
            errors = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
            feature = assembly.AddMate5(*arguments, errors)
            retried = ''
            if errors.value == swAddMateError_ErrorUknown and arguments[0] == swMateDISTANCE:
                # Round 8 (field, 34.4.0, A05b): a distance mate with DistUpper = DistLower = the distance came back as
                # swAddMateError_ErrorUknown (0). Those two arguments are the limits of a limit-distance mate; for a plain
                # distance mate they are 0. Once more with the limits 0, the same selections, alignment and flip.
                record_mitigation('distance-mate-no-limits', primary_failed=True, always=True)
                kept = self.doc.SelectionManager.GetSelectedObjectCount2(-1)
                if kept != 2:
                    raise RuntimeError('SolidWorks AddMate5 error 0 (distance mate) and the failed call left %d objects selected, not 2; no retry '
                                       'with limits 0: arguments %s' % (kept, ', '.join(repr(v) for v in arguments)))
                first_arguments = arguments
                arguments = arguments[:4] + (0.0, 0.0) + arguments[6:]
                errors = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
                feature = assembly.AddMate5(*arguments, errors)
                retried = '; the same call with DistUpper = DistLower = 0 was tried after error 0 for %s' % (', '.join(repr(v) for v in first_arguments),)
                if errors.value == swAddMateError_NoError:
                    mitigations['distance-mate-no-limits']['fallback_ok'] += 1
            if arguments[0] == swMateCOINCIDENT and errors.value in (3, 4, 5):
                # Round 22 (field 2026.11.24.6, SolidWorks 2023, A05a): AddMate5 answered error 5 for an edge Coincident mate with Align 1 (the same call works on
                # 2026). The other alignments are asked in turn, Closest (2) then Aligned (0), each with both entities selected again; every answer is logged.
                first_alignment, tries = arguments[1], 0
                for align in (swMateAlignCLOSEST, swMateAlignALIGNED):
                    if align == first_alignment:
                        continue
                    if not tries:
                        record_mitigation('mate-align-retry', primary_failed=True, always=True)
                    tries += 1
                    self.doc.ClearSelection2(True)
                    for i, entity in enumerate(entities):
                        select(self.doc, entity, i > 0, 1)
                    errors = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
                    feature = assembly.AddMate5(arguments[0], align, *arguments[2:], errors)
                    self.note_option('mate-align-retry: AddMate5 with Align %d answered error %s' % (align, errors.value))
                    retried += '; Align %d answered error %s' % (align, errors.value)
                    if errors.value == swAddMateError_NoError:
                        mitigations['mate-align-retry']['fallback_ok'] += 1
                        break
            # swAddMateError_e: swAddMateError_NoError = 1 is success (0 is ErrorUnknown).
            if errors.value != swAddMateError_NoError:
                raise RuntimeError('SolidWorks AddMate5 error %s (%s mate, concentric=%s; arguments (Type, Align, Flip, Dist, DistUpper, DistLower, '
                                   'GearNum, GearDen, Angle, AngleUpper, AngleLower, ForPositioning, LockRotation, WidthType) = %s; a=%s; b=%s%s%s)' % (
                    errors.value, constraint['type'], concentric, ', '.join(repr(v) for v in arguments),
                    json.dumps(constraint['a'], sort_keys=True), json.dumps(constraint['b'], sort_keys=True), selection_summary(self.doc), retried))
            check(feature, 'mate API returned no mate')
        if constraint.get('name') in self.wanted_mates:
            self.mate_features[constraint['name']] = self.newest_mate()
        return feature

    def assembly(self, op):
        doc = self.doc
        assembly = api_interface(doc, 'AssemblyDoc')
        if 'subassembly' in op:
            return self.subassembly(op['subassembly'])
        if 'insert' in op:
            import pythoncom
            from win32com.client import VARIANT
            insertion = op['insert']
            file = insertion.get('assembly') or insertion.get('file') or insertion['recipe']
            name = insertion.get('name', file)
            config = insertion.get('config') or ''
            path = self.folder / (file + ('.sldasm' if 'assembly' in insertion else '.sldprt'))
            errors = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
            warnings = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
            model = self.app.OpenDoc6(str(path), swDocASSEMBLY if 'assembly' in insertion else swDocPART, 1, '', errors, warnings)
            if errors.value:
                raise RuntimeError('SolidWorks component OpenDoc6 error %s' % errors.value)
            model = check(model, 'component document unavailable')
            self.loaded.append(model.GetTitle())
            errors.value = 0
            check(self.app.ActivateDoc3(doc.GetTitle(), False, swRebuildActiveDoc, errors), 'assembly activation failed')
            if errors.value:
                raise RuntimeError('SolidWorks ActivateDoc3 error %s' % errors.value)
            component = check(assembly.AddComponent5(str(path), 0, '', False, config, 0, 0, 0), 'component insertion failed')
            pose = placement(insertion.get('at','default'), insertion.get('turn'))
            transform = self.app.GetMathUtility().CreateTransform(double_array(pose))
            component.Transform2 = check(transform, 'component transform creation failed')
            self.components[name] = component
            self.poses[name] = pose
            if 'assembly' in insertion:
                self.files[name] = file
            else:
                self.part_files[name], self.recipe_of[name] = file, insertion.get('recipe')
            if config:
                self.reference_configuration(name, config)
            if insertion.get('external'):
                self.note_option('%s is placed from its own file %s.sldprt, a linked (external) reference, not an embedded copy' % (name, file))
            self.component_state(component, {'grounded': insertion.get('grounded', False)})
            return component
        if 'constraint' in op:
            if op['constraint']['type'] in ('coincident', 'distance', 'limit_angle'):
                return self.add_assembly_mate(op['constraint'])
            return self.add_mate(op['constraint'])
        if 'mate' in op:
            return self.suppress_mate(op['mate'], op['suppressed'])
        if 'pattern' in op:
            return self.component_pattern(op['pattern'])
        if 'copy_part' in op:
            return self.copy_part(op['copy_part'])
        if 'part_configuration' in op:
            return self.part_configuration(op['part_configuration'])
        if 'source_edit' in op:
            return self.source_edit(op['source_edit'])
        if 'mirror' in op:
            return self.mirror(op['mirror'])
        if 'move' in op:
            return self.move_component(op['move'])
        if 'make_virtual' in op:
            return self.make_virtual(op['component'])
        component = self.components[op['component']]
        self.component_state(component, op)
        return component

    def subassembly(self, p):
        """Build one subassembly file first (its parts placed and grounded as the recipe says), save it under the recipe's name beside
        the top file, close it, and come back to the top document. The top then inserts it like a part."""
        import pythoncom
        from win32com.client import VARIANT
        file = p['file']
        top = self.doc
        sub_doc = check(self.app.NewDocument(resolve_template(self.app, 'assembly'), 0, 0.0, 0.0),
                        'Template could not be opened for the subassembly ' + file)
        sub_doc.ShowFeatureErrorDialog = False
        inner = Builder(self.app, sub_doc, self.folder)
        inner.trees, inner.extra_files = self.trees, self.extra_files
        try:
            for item in p['ops']:
                inner.apply(item)
            check(sub_doc.EditRebuild3(), 'subassembly rebuild failed')
            privacy(sub_doc)
            save(sub_doc, self.folder / (file + '.sldasm'))
            # Everything the top needs is read while the document is open: a component of a closed document is gone.
            # Round 22: and the pose each was inserted at in this document (ArrayData, meters): a part's pose in its subassembly document.
            tree = {label: (str(c.Name2), inner.files.get(label), inner.poses.get(label)) for label, c in inner.components.items()}
        finally:
            for title in [sub_doc.GetTitle()] + inner.loaded:
                self.app.CloseDoc(title)
        self.trees[file] = tree
        if file + '.sldasm' not in self.extra_files:
            self.extra_files.append(file + '.sldasm')
        errors = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
        check(self.app.ActivateDoc3(top.GetTitle(), False, swRebuildActiveDoc, errors), 'assembly activation failed')
        if errors.value:
            raise RuntimeError('SolidWorks ActivateDoc3 error %s' % errors.value)
        return top

    def reference_names(self, model):
        """(the three default plane names, the origin's name) of a part or assembly document: found by position and type, because
        the names are localised (Front, Top, Right order)."""
        planes, origin = [], 'Origin'
        feature = model.FirstFeature()
        while feature is not None:
            kind = feature.GetTypeName2()
            if kind == 'RefPlane' and len(planes) < 3:
                planes.append(str(feature.Name))
            elif kind == 'OriginProfileFeature':
                origin = str(feature.Name)
            feature = feature.GetNextFeature()
        check(len(planes) == 3, 'the document has %d default reference planes, not 3' % len(planes))
        return planes, origin

    def select_reference(self, selector, append):
        """Select a component's origin point or default plane (or the assembly's own) by name, in the assembly's context:
        Name@Instance@Assembly with SelectByID2. The selection count must grow by one (the return value alone is not trusted)."""
        component = self.components[selector['component']] if 'component' in selector else None
        model = check(component.GetModelDoc2(), 'component model is not loaded') if component is not None else self.doc
        planes, origin = self.reference_names(model)
        if 'plane' in selector:
            name, kind = planes[{'Front': 0, 'Top': 1, 'Right': 2}[selector['plane']]], 'PLANE'
        else:
            name, kind = 'Point1@' + origin, 'EXTSKETCHPOINT'
        names = [name]
        if component is not None:
            title = re.sub(r'\.sldasm$', '', str(self.doc.GetTitle()), flags=re.I)
            names = [name + '@' + str(component.Name2) + '@' + title, name + '@' + str(component.Name2)]
        before = self.doc.SelectionManager.GetSelectedObjectCount2(-1)
        for number, full in enumerate(names):
            returned = self.doc.Extension.SelectByID2(full, kind, 0.0, 0.0, 0.0, append, 1, None, 0)
            after = self.doc.SelectionManager.GetSelectedObjectCount2(-1)
            if after == before + 1:
                if number:
                    record_mitigation('reference-select-without-assembly-name', primary_failed=True, always=True)
                    mitigations['reference-select-without-assembly-name']['fallback_ok'] += 1
                return
        raise RuntimeError('selecting %s (%s) in the assembly did not select it: SelectByID2 returned %s, %d selected before and %d after (names tried: %s)'
                           % (kind, json.dumps(selector, sort_keys=True), returned, before, after, ', '.join(names)))

    def newest_mate(self):
        """The newest mate feature: the last sub-feature of the assembly's MateGroup."""
        group = None
        feature = self.doc.FirstFeature()
        while feature is not None:
            if feature.GetTypeName2() == 'MateGroup':
                group = feature
            feature = feature.GetNextFeature()
        check(group, 'the assembly has no MateGroup feature')
        newest, item = None, group.GetFirstSubFeature()
        while item is not None:
            newest, item = item, item.GetNextSubFeature()
        return check(newest, 'the MateGroup has no mate')

    def suppress_mate(self, name, suppressed):
        """Suppress (or resolve) one named mate in this configuration: IFeature.SetSuppression2(swSuppressFeature, swThisConfiguration)."""
        feature = check(self.mate_features.get(name), 'no mate named %r was made before this step' % name)
        if not suppressed:
            raise NotScripted('assembly mate: only suppressing a mate is implemented')
        check(feature.SetSuppression2(swSuppressFeature, swThisConfiguration, None), 'suppressing mate %r failed' % name)
        states = feature.IsSuppressed2(swThisConfiguration, None)
        if not states or not all(states):
            raise RuntimeError('mate %r is not suppressed after SetSuppression2 (IsSuppressed2 returned %r)' % (name, states))
        return feature

    def wanted_pose(self, label):
        """(translation mm, rotation R or None) a top-level component must have: the answer key's where the run knows it (self.expected;
        R only where the key scores it), else the pose it was inserted at. None when the component was not placed by this builder."""
        if label in self.expected:
            return self.expected[label]
        if label in self.poses:
            t, rotation = pose_of(self.poses[label])
            return t, rotation
        return None

    def pose_deviation(self, label):
        """(mm, rotation units) of a placed component from the pose it must have (rotation 0 where it is not compared), or None."""
        wanted = self.wanted_pose(label)
        if wanted is None or label not in self.components:
            return None
        t, rotation = pose_of(self.components[label].GetTotalTransform(True).ArrayData)
        moved = max(abs(a - b) for a, b in zip(t, wanted[0]))
        turned = 0.0 if wanted[1] is None else max(abs(rotation[i][j] - wanted[1][i][j]) for i in range(3) for j in range(3))
        return moved, turned

    def pose_wrong(self, label, final):
        """Is the component off its pose, where this mate is the one to say so? Every mate counts while the component was inserted at its pose
        (the mates must not move it); a component inserted elsewhere is only judged after the last mate of its composition."""
        deviation = self.pose_deviation(label)
        if deviation is None:
            return False
        inserted = label in self.poses and self.wanted_pose(label) is not None
        if inserted and label in self.expected:
            t, rotation = pose_of(self.poses[label])
            wanted = self.expected[label]
            inserted = max(abs(a - b) for a, b in zip(t, wanted[0])) <= 0.01 and (
                wanted[1] is None or max(abs(rotation[i][j] - wanted[1][i][j]) for i in range(3) for j in range(3)) <= 1e-4)
        if not (final or inserted):
            return False
        return deviation[0] > 0.01 or deviation[1] > 1e-4

    def pose_text(self, label):
        wanted = self.wanted_pose(label)
        t, rotation = pose_of(self.components[label].GetTotalTransform(True).ArrayData)
        return 'at (%s) mm turned (%s), wanted (%s)%s' % (mm_list(t), mm_list([v for r in rotation for v in r]), mm_list(wanted[0]),
                                                           '' if wanted[1] is None else ' turned (%s)' % mm_list([v for r in wanted[1] for v in r]))

    def mate_once(self, c, number, label, arguments):
        """One AddMate5 attempt: the selection is made again, the call, its inputs and its error code are logged. Returns the mate or None."""
        import pythoncom
        from win32com.client import VARIANT
        assembly = api_interface(self.doc, 'AssemblyDoc')
        self.doc.ClearSelection2(True)
        for i, key in enumerate(('a', 'b')):
            if 'face' in c[key] or 'edge' in c[key]:
                select(self.doc, self.component_entity(c[key]), i > 0, 1)
            else:
                self.select_reference(c[key], i > 0)
        count = self.doc.SelectionManager.GetSelectedObjectCount2(-1)
        if count != 2:
            raise RuntimeError('mate %s: %d objects selected, not 2 %s' % (c['name'], count, selection_summary(self.doc)))
        errors = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
        feature = assembly.AddMate5(*arguments, errors)
        if self.folder is not None:
            log_line(self.folder, 'option', 'mate %s plan %d (%s): AddMate5%s -> error %s, %s' % (
                c['name'], number, label, tuple(round(v, 9) if isinstance(v, float) else v for v in arguments), errors.value,
                'a mate' if feature is not None else 'no mate'))
        return feature if errors.value == swAddMateError_NoError else None

    def make_mate(self, c, flip=False, align=None, suffix=''):
        """One mate of a coincident, distance or limit angle constraint, by its plans in order. Returns the mate, or None for a LIMIT mate that
        SolidWorks refused: no other mate is made for it (a plain distance or angle mate would lock the motion), the limits are reported as not
        stored. Any other refusal raises."""
        plans = new_mate_plans(c, flip, align)
        limit = c['type'] == 'limit_angle' or 'min' in c
        fallback = 'limit-mate-plain' if limit else 'distance-mate-no-limits'
        if limit and limit_mate_frame(c)['negative']:
            record_mitigation('limit-mate-negative-flip')
        for number, (label, arguments) in enumerate(plans):
            feature = self.mate_once(c, number, label + suffix, arguments)
            if feature is not None:
                if number:
                    mitigations[fallback]['fallback_ok'] += 1
                return feature
            if number + 1 < len(plans) or limit:
                record_mitigation(fallback, primary_failed=True, always=True)
        if limit:
            self.limit_degraded = True
            self.limit_notes.append('%s: limits %s not stored, the motion is left free at the saved pose (no limit)' % (c['name'], mate_limit_text(c)))
            self.note_option('mate %s: SolidWorks refused the limits; no plain mate is made (it would lock the motion): limits not stored' % c['name'])
            return None
        raise RuntimeError('SolidWorks AddMate5 refused every plan of mate %s (%s): a=%s; b=%s' % (
            c['name'], '; '.join(label for label, _ in plans), json.dumps(c['a'], sort_keys=True), json.dumps(c['b'], sort_keys=True)))

    def read_back_limits(self, c):
        """The limits SolidWorks stored for the mate just made: IMate2.MinimumVariation / MaximumVariation of the newest mate (via
        IFeature.GetSpecificFeature2), in metres or radians. Said on the row; "limits not read back" where the API gives none."""
        low, high = None, None
        try:
            info = self.newest_mate().GetSpecificFeature2()
            if info is not None:
                low, high = float(info.MinimumVariation), float(info.MaximumVariation)
        except Exception as exc:
            self.note_option('mate %s: IMate2 read-back failed (%s)' % (c['name'], diagnostic_error(exc)))
        angular = c['type'] == 'limit_angle'
        unit = math.degrees if angular else (lambda v: v / MM)
        if low is None:
            self.limit_notes.append('%s: limits %s requested, limits not read back' % (c['name'], mate_limit_text(c)))
            return
        # The values read are relative to the mate's own value (the one passed to AddMate5): add it back, in the frame the mate was asked in.
        frame = limit_mate_frame(c)
        got_low, got_high = unit(low) + frame['pose'], unit(high) + frame['pose']
        mine, theirs = (-got_high, -got_low) if frame['negative'] else (got_low, got_high)
        stored = '%.6g..%.6g %s' % (mine, theirs, 'deg' if angular else 'mm')
        pose = '%.6g %s' % (float(c['value']), 'deg' if angular else 'mm')
        if frame['negative']:
            pose += ', passed as %.6g mm with Flip toggled' % frame['pose']
        if abs(got_low - frame['low']) > 1e-6 or abs(got_high - frame['high']) > 1e-6:
            self.limit_degraded = True
            self.limit_notes.append('%s: limits %s requested but %s stored (read back relative to the pose %s)' % (c['name'], mate_limit_text(c), stored, pose))
            return
        self.limit_notes.append('%s: limits %s stored (read back relative to the pose %s)' % (c['name'], stored, pose))

    def add_assembly_mate(self, c):
        """A coincident, distance (with or without limits) or angle limit mate between faces, origin points and default planes.

        The documented limit encoding is tried first; if AddMate5 refuses it (error 0, API doc risk 3) NO mate is made for that motion (a plain
        mate would drive and lock it): it stays free at the saved pose and the row says "limits not stored" (limit-mate-plain, degraded).
        After the mate the component's pose is read (translation and turn): while it was inserted at its pose every mate must keep it, and a
        component inserted elsewhere is judged after the last mate of its composition. A wrong pose undoes the mate and makes it once more with
        the other Flip or alignment (mate-flip-retry); a wrong pose again undoes that and fails the recipe."""
        feature = self.make_mate(c)
        moving = c.get('moving')
        limit = c['type'] == 'limit_angle' or 'min' in c
        final = c.get('name') in self.final_mates
        if feature is not None and moving in self.components and self.pose_wrong(moving, final):
            first = self.pose_text(moving)
            retry = mate_retry_plan(c)
            record_mitigation('mate-flip-retry', primary_failed=True, always=True)
            self.doc.EditUndo2(1)
            if retry is None:
                raise RuntimeError('mate %s left %s %s; there is no other alignment to try' % (c['name'], moving, first))
            feature = self.make_mate(c, **retry)
            if feature is None:
                raise RuntimeError('mate %s left %s %s; the other way of asking was refused' % (c['name'], moving, first))
            if self.pose_wrong(moving, final):
                second = self.pose_text(moving)
                self.doc.EditUndo2(1)
                raise RuntimeError('mate %s puts %s off its pose with both alignments: first %s; then %s' % (c['name'], moving, first, second))
            mitigations['mate-flip-retry']['fallback_ok'] += 1
        if feature is not None and limit:
            self.read_back_limits(c)
        if feature is not None and c.get('name') in self.wanted_mates:
            self.mate_features[c['name']] = self.newest_mate()
        return feature if feature is not None else (self.last or self.doc)

    def find_children(self, component, local, route):
        """The components named `local` among the children of `component`, found by one of CHILD_ROUTES: 0 IComponent2.GetChildren of the instance
        the build kept, 1 GetChildren of the top-level instance found again in the top assembly by name, 2 IAssemblyDoc.GetComponentByName with the
        path form ("pair2-1/pin-1"), 3 the top assembly's component tree (GetComponents(False)). SolidWorks 2021 (field 2026.11.24.4): the handles of
        route 0 read the subassembly document's own LOCAL transform and box, so moving them moved nothing in the top assembly."""
        assembly = api_interface(self.doc, 'AssemblyDoc')
        name = str(component.Name2)
        if route == 0:
            pool = component.GetChildren() or ()
        elif route == 1:
            top = assembly.GetComponentByName(name)
            pool = () if top is None else (top.GetChildren() or ())
        elif route == 2:
            found = assembly.GetComponentByName(name + '/' + local)
            return [] if found is None else [found]
        else:
            return [c for c in (assembly.GetComponents(False) or ()) if self.name2_of(c) == (True, name + '/' + local)]
        return [c for c in pool if str(c.Name2).rsplit('/', 1)[-1] == local]

    def locate(self, path, route=None):
        """The component an answer-key path ('mid/pair/block', or 'pair#2/block' for the second instance of a component pattern) names: the
        top-level label, then each subassembly's local instance name found among the children (the names of nested components are
        not looked up by GetComponentByName). `route` is how the children are found (find_children): by default the route a dragged part was
        found by (child_routes), else 0."""
        labels = path.split('/')
        first, _, number = labels[0].partition('#')
        if route is None:
            route = self.child_routes.get(path, 0)
        if number:
            instances = self.patterns.get(first)
            if not instances or not 1 <= int(number) <= len(instances):
                raise RuntimeError('component %r has no pattern instance %s' % (first, number))
            component = instances[int(number) - 1]
        else:
            component = check(self.components.get(first), 'no component %r in the assembly' % first)
        file = self.files.get(first)
        for label in labels[1:]:
            entry = check(self.trees.get(file, {}).get(label), 'subassembly %r has no component %r' % (file, label))
            local, child_file = entry[0], entry[1]
            matches = self.find_children(component, local, route)
            if len(matches) != 1:
                raise RuntimeError('%d children of %s are named %s' % (len(matches), component.Name2, local))
            component, file = matches[0], child_file
        return component

    def settle_route(self, path):
        """For the placement check: a leaf of a FLEXIBLE subassembly is read through the first route (find_children) whose handle reads where the top
        assembly has the part (child_check), as the drag found it; every other leaf keeps route 0."""
        top = self.components.get(path.split('/')[0])
        if '/' not in path or path in self.child_routes or top is None or int(top.Solving) != swComponentFlexibleSolving:
            return
        for route in range(len(CHILD_ROUTES)):
            try:
                if self.child_check(path, self.locate(path, route), route)[0]:
                    self.child_routes[path] = route
                    if route:
                        self.note_option('locate %s: %s reads where the top assembly has the part' % (path, CHILD_ROUTES[route]))
                    return
            except Exception:
                continue

    def note_flexible_child(self, path, total):
        """Only for a part a `move` dragged: its GetTotalTransform t0 and box center b0 were recorded before the move. If GetTotalTransform now
        disagrees in X or Y by more than 0.01 mm with t0 + (box centre now - b0) (the field: it read the local position after a drag), X/Y are
        judged by that (the box moved by the same as the part; no assumption that the part is symmetric about its origin), Z stays the transform's
        (placement-flexible-box). Returns the translation to judge (mm); unchanged for any other part or where the box is unavailable."""
        if path not in self.moved:
            return total
        t0, b0 = self.moved[path]
        try:
            centre = self.box_centre(self.locate(path))
        except Exception:
            return total
        if centre is None:
            return total
        expected = [t0[i] + centre[i] - b0[i] for i in range(3)]
        self.note_option('placement %s (moved part): GetTotalTransform (%s) mm, box center (%s) mm, before the move (%s) and (%s), so the part is at (%s)' % (
            path, mm_list(total), mm_list(centre), mm_list(t0), mm_list(b0), mm_list(expected)))
        if max(abs(expected[0] - total[0]), abs(expected[1] - total[1])) > 0.01:
            record_mitigation('placement-flexible-box')
            self.note_option('placement %s: GetTotalTransform misreports a flexible child; X/Y judged by the box center' % path)
            return [expected[0], expected[1], total[2]]
        return total

    def state_problems(self, item):
        """What expect.json says of the instance beyond its pose: config (the configuration the component references), external (a file link
        or a virtual copy), flexible (the solving option of the subassembly instance it is in) and mirrored_part (it is the new part file)."""
        problems = []
        top = self.components.get(item['path'].split('/')[0].split('#')[0])
        if top is None:
            return problems
        direct = '/' not in item['path']
        if 'config' in item and direct and str(top.ReferencedConfiguration) != item['config']:
            problems.append('%s: references configuration %r, expected %r' % (item['path'], str(top.ReferencedConfiguration), item['config']))
        if 'external' in item and direct:
            virtual = bool(top.IsVirtual)
            if virtual == bool(item['external']):
                problems.append('%s: %s, expected %s' % (item['path'], 'a virtual copy' if virtual else 'a link to its own file', 'a link' if item['external'] else 'a virtual copy'))
            elif item['external'] and not str(top.GetPathName()).lower().endswith('.sldprt'):
                problems.append('%s: file %s is not a part file' % (item['path'], file_leaf(top.GetPathName())))
        if 'flexible' in item and (int(top.Solving) == swComponentFlexibleSolving) != bool(item['flexible']):
            problems.append('%s: its subassembly is %s, expected %s' % (item['path'], 'flexible' if int(top.Solving) == swComponentFlexibleSolving else 'rigid',
                                                                       'flexible' if item['flexible'] else 'rigid'))
        if item.get('mirrored_part') and direct and pathlib.PureWindowsPath(str(top.GetPathName())).stem != item['part']:
            problems.append('%s: made from %s, expected the new part %s' % (item['path'], file_leaf(top.GetPathName()), item['part']))
        return problems

    def box_problems(self, expected):
        """The union of the top-level components' boxes against expect.json's bbox (A20, where t and R are not scored). IComponent2.GetBox is
        padded by about 0.44 mm on every side, so the tolerance is 0.6 mm."""
        boxes = [check(c.GetBox(False, False), 'component box unavailable') for c in self.components.values() if not c.IsSuppressed()]
        got = [min(b[i] for b in boxes) * 1000.0 for i in range(3)] + [max(b[i + 3] for b in boxes) * 1000.0 for i in range(3)]
        want = list(expected['bbox'][0]) + list(expected['bbox'][1])
        if max(abs(a - b) for a, b in zip(got, want)) > 0.6:
            return ['bbox (%s) mm, expected (%s) (box padded about 0.44 mm)' % (mm_list(got), mm_list(want))]
        return []

    def check_placements(self, expected):
        """Read every leaf instance's world transform (IComponent2.GetTotalTransform) and compare it with expect.json's answer
        (t 0.01 mm, R 1e-4; 'R_scored' false skips R of that instance, score_R / score_t false skip them all; suppressed instances are
        not read), then the state keys of the instance (state_problems) and, where the answer has one to check, the bbox. The verdict goes to
        the log and to the row; it never fails the recipe, so a field run still saves its files."""
        problems, checked, skipped = [], 0, 0
        # A component object fetched before the rebuild may be stale: fetch every top-level one again by its instance name.
        assembly = api_interface(self.doc, 'AssemblyDoc')
        for label, component in list(self.components.items()):
            fresh = assembly.GetComponentByName(str(component.Name2))
            if fresh is not None:
                self.components[label] = fresh
        for label, instances in self.patterns.items():
            for index, component in enumerate(instances):
                fresh = assembly.GetComponentByName(str(component.Name2))
                if fresh is not None:
                    instances[index] = fresh
        for item in expected['instances']:
            if item.get('suppressed'):
                skipped += 1
                continue
            try:
                self.settle_route(item['path'])
                t, rotation = pose_of(self.locate(item['path']).GetTotalTransform(True).ArrayData)
            except Exception as exc:
                problems.append('%s: cannot read it (%s)' % (item['path'], diagnostic_error(exc)))
                continue
            checked += 1
            t = self.note_flexible_child(item['path'], t)
            if expected.get('score_t', True) and max(abs(a - b) for a, b in zip(t, item['t'])) > 0.01:
                problems.append('%s: t = (%s) mm, expected (%s)' % (item['path'], mm_list(t), mm_list(item['t'])))
            if expected.get('score_R', True) and item.get('R_scored', True):
                same = lambda m: max(abs(m[i][j] - item['R'][i][j]) for i in range(3) for j in range(3)) <= 1e-4
                if not same(rotation):
                    flipped = [[rotation[j][i] for j in range(3)] for i in range(3)]
                    problems.append('%s: R = %s, expected %s%s' % (item['path'], mm_list([v for r in rotation for v in r]),
                                    mm_list([v for r in item['R'] for v in r]), ' (it matches when read the other way round)' if same(flipped) else ''))
            try:
                problems += self.state_problems(item)
            except Exception as exc:
                problems.append('%s: cannot read its state (%s)' % (item['path'], diagnostic_error(exc)))
        if expected.get('bbox'):
            try:
                problems += self.box_problems(expected)
            except Exception as exc:
                problems.append('bbox: cannot read it (%s)' % diagnostic_error(exc))
        # N problems of the M instances read; the same text and counts as the macro's FinishPlacements. File names only, no folders or users.
        self.placement_report = safe_error('pass (%d instances read back, %d suppressed not read)' % (checked, skipped) if not problems
                                           else 'fail (%d of %d): %s' % (len(problems), checked, '; '.join(problems)))
        if self.folder is not None:
            log_line(self.folder, 'placement check', self.placement_report)
        return self.placement_report

    # ---- Round 19b (A20 to A26): mirror, component patterns, flexible, virtual and linked parts, part copies, configurations ----

    def rebuild_noted(self, model, what):
        """EditRebuild3 where False is normal (SolidWorks answers False when nothing needed rebuilding): noted, never a failure."""
        if not model.EditRebuild3():
            self.note_option('EditRebuild3 returned False after %s (nothing needed rebuilding); carrying on' % what)

    def note_option(self, text):
        if self.folder is not None:
            log_line(self.folder, 'option', text)

    def reference_configuration(self, label, config):
        """The configuration of a placed part: AddComponent5 was given its name; IComponent2.ReferencedConfiguration says which one the
        component really references. If SolidWorks ignored the argument, the property is put (component-configuration-put)."""
        component = self.components[label]
        got = str(component.ReferencedConfiguration)
        if got != config:
            record_mitigation('component-configuration-put', primary_failed=True, always=True)
            component.ReferencedConfiguration = config
            got = str(component.ReferencedConfiguration)
            if got != config:
                raise RuntimeError('component %s references configuration %r after AddComponent5(..., %r) and after ReferencedConfiguration = %r'
                                   % (label, got, config, config))
            mitigations['component-configuration-put']['fallback_ok'] += 1
        self.config_of[label] = config
        self.note_option('component %s references configuration %r' % (label, got))

    def set_solving(self, component, flexible):
        """Flexible or rigid solving of a subassembly instance: IComponent2.Solving (there is no SetSolving method). If the put does not
        stick, the same is asked of the selected component through IAssemblyDoc.CompConfigProperties5 (flexible-compconfig)."""
        wanted = swComponentFlexibleSolving if flexible else swComponentRigidSolving
        component.Solving = wanted
        got = int(component.Solving)
        if got != wanted:
            record_mitigation('flexible-compconfig', primary_failed=True, always=True)
            self.doc.ClearSelection2(True)
            check(component.Select4(False, None, False), 'component selection failed')
            api_interface(self.doc, 'AssemblyDoc').CompConfigProperties5(swComponentFullyResolved, wanted, swComponentVisible, False, '', False, False)
            got = int(component.Solving)
            if got != wanted:
                raise RuntimeError('component %s: Solving is %d after Solving = %d and after CompConfigProperties5 (swComponentSolvingOption_e: 0 rigid, 1 flexible)'
                                   % (component.Name2, got, wanted))
            mitigations['flexible-compconfig']['fallback_ok'] += 1
        check(self.doc.EditRebuild3(), 'rebuild after changing the solving option failed')
        self.note_option('component %s solves as %s (Solving = %d)' % (component.Name2, 'flexible' if flexible else 'rigid', got))

    @staticmethod
    def box_centre(component):
        """The center of IComponent2.GetBox(False, False) (the box in the top assembly, meters) in mm, or None where it cannot be read. A pin
        modelled as a cylinder about its axis has its axis at the centre X and Y; the box is padded the same on every side."""
        try:
            box = [float(v) for v in component.GetBox(False, False)]
            return [(box[i] + box[i + 3]) / 2.0 * 1000.0 for i in range(3)]
        except Exception:
            return None

    def inserted_poses(self, path):
        """The pose (ArrayData, meters) each part on `path` below the top-level instance was inserted at in its own subassembly document, or None
        where one is not known."""
        labels = path.split('/')
        file, poses = self.files.get(labels[0].partition('#')[0]), []
        for label in labels[1:]:
            entry = self.trees.get(file, {}).get(label)
            if entry is None or len(entry) < 3 or entry[2] is None:
                return None
            poses.append(entry[2])
            file = entry[1]
        return poses

    def child_check(self, path, child, route=0):
        """(True when `child` is the part as the top assembly has it, the text for the log, its GetTotalTransform and where its instance puts it, mm). Read BEFORE the part is moved: its GetTotalTransform
        must be its instance's world transform carried onto its own Transform2 (the instance of A24 is at X=50 mm, so the pin reads X=50); that alone
        judges the handle, whatever the part's shape (a handle that is the subassembly document's own reads X=0). The box centre is logged as evidence
        only: it sits over the origin for a part symmetric about it, not for one whose origin is at a corner. every handle on the path is found by `route`."""
        total = pose_of(child.GetTotalTransform(True).ArrayData)[0]
        local = pose_of(child.Transform2.ArrayData)[0]
        # Where the top assembly puts the part: the top-level instance's world transform (a top assembly component, right whatever the route),
        # carried down the path by the pose each part has in its own subassembly document (the pose it was inserted at). Round 22 (field
        # 2026.11.24.6, SolidWorks 2023): the Transform2 of a handle found through the top assembly already reads the WORLD pose (50,0,10, not the
        # local 0,0,10), so carrying the instance onto it counted the instance twice (100,0,10) and every handle was called wrong. Only where
        # no inserted pose is known is the Transform2 of the handle used, as before.
        labels = path.split('/')
        expected, rotation = pose_of(self.locate(labels[0]).GetTotalTransform(True).ArrayData)
        inserted = self.inserted_poses(path)
        for depth in range(2, len(labels) + 1):
            if inserted is not None:
                step_t, step_r = pose_of(inserted[depth - 2])
            else:
                step = child if depth == len(labels) else self.locate('/'.join(labels[:depth]), route)
                step_t, step_r = pose_of(step.Transform2.ArrayData)
            expected = [expected[i] + sum(rotation[i][j] * step_t[j] for j in range(3)) for i in range(3)]
            rotation = [[sum(rotation[i][m] * step_r[m][j] for m in range(3)) for j in range(3)] for i in range(3)]
        box = self.box_centre(child)
        pose_ok = max(abs(a - b) for a, b in zip(total, expected)) <= 0.05
        verdict = 'it is the part in the top assembly' if pose_ok else "the wrong handle: it reads the subassembly document's own coordinates"
        return pose_ok, 'GetTotalTransform (%s) mm, Transform2 (%s) mm, box center (%s) mm, carried by its instance it should read (%s) mm: %s' % (
            mm_list(total), mm_list(local), 'unreadable' if box is None else mm_list(box), mm_list(expected), verdict), total, expected

    def move_component(self, p):
        """Drag a part of a flexible subassembly in the top assembly (A24). The part is found through the top assembly by the routes of
        find_children in turn (SolidWorks 2021, field 2026.11.24.4: the pin handle taken from the subassembly's own tree read the local transform and
        box, so every try moved nothing in the top assembly); each handle is read BEFORE the move (child_check, logged with the route) and the first
        one that reads where the top assembly has the part is moved by the ladder of drag_component. A handle of an instance that stands at the origin
        cannot be told from the part by that reading (local and world agree), so when a ladder fails the next route is read again: where the part
        stands is where it stood (the earlier try moved nothing: it is dragged on that route) or at the wanted place (the earlier try moved it), and
        anywhere else the state is unknown and the recipe fails. A route other than the first is flexible-child-from-top-instance. Where no route reads
        right, the ladder runs on the first handle that was found all the same, and the error carries what each route found."""
        path, by = p['component'], p['by']
        found, notes, origin, failure = [], [], None, None
        for route in range(len(CHILD_ROUTES)):
            try:
                child = self.locate(path, route)
                ok, text, total, expected = self.child_check(path, child, route)
            except Exception as exc:
                text = 'found no part (%s)' % diagnostic_error(exc)
                self.note_option('locate %s: %s %s' % (path, CHILD_ROUTES[route], text))
                notes.append('%s: %s' % (CHILD_ROUTES[route], text))
                continue
            self.note_option('locate %s: %s found the part before the move: %s' % (path, CHILD_ROUTES[route], text))
            notes.append('%s: %s' % (CHILD_ROUTES[route], text))
            found.append(route)
            if origin is None:
                origin = expected
            if not ok:
                continue
            if failure is not None:
                # An earlier ladder failed: where does the part stand now?
                if max(abs(a - b - v) for a, b, v in zip(total, origin, by)) <= 0.01:
                    self.child_routes[path] = route
                    self.note_option('locate %s: %s reads the part at the wanted place: the earlier try had moved it' % (path, CHILD_ROUTES[route]))
                    return self.locate(path)
                if max(abs(a - b) for a, b in zip(total, origin)) > 0.01:
                    break
            try:
                return self.drag_on_route(p, route, notes)
            except RuntimeError as exc:
                failure = failure or exc
        if failure is not None:
            raise failure
        if not found:
            raise RuntimeError('no route finds the part %s in the top assembly: %s' % (path, ' | '.join(notes)))
        return self.drag_on_route(p, found[0], notes)

    def drag_on_route(self, p, route, notes):
        """The ladder of drag_component on the part the route found; flexible-child-from-top-instance when the route is not the first."""
        if route:
            record_mitigation('flexible-child-from-top-instance', primary_failed=True, always=True)
        try:
            component = self.drag_component(p, route)
        except RuntimeError as exc:
            self.child_routes.pop(p['component'], None)
            raise RuntimeError('%s [%s: %s]' % (exc, 'handles read before the move', ' | '.join(notes))) if len(notes) > 1 else exc
        if route:
            mitigations['flexible-child-from-top-instance']['fallback_ok'] += 1
        return component

    def drag_component(self, p, route):
        """Drag a part of a flexible subassembly in the top assembly (A24). Where the part ends up is read from IComponent2.GetBox, which the
        field run showed to be the truth when GetTotalTransform disagrees (2026.11.24.3: SetTransformAndSolve2 returned True, GetTotalTransform read
        the pin's unmoved LOCAL position). The ladder: 0 the assembly's drag operator (IAssemblyDoc.GetDragOperator: AddComponent, BeginDrag, Drag with a
        translation, EndDrag; flexible-move-drag-operator; round 22, field 2026.11.24.6 on SolidWorks 2023, where SetTransformAndSolve2 answered True
        for every handle and moved nothing), 1 SetTransformAndSolve2 with the WORLD transform (GetTotalTransform moved by `by`,
        flexible-move-world-transform), 2 SetTransformAndSolve2 with the child's local transform (Transform2 moved by `by`), 3 Transform2 put and
        the assembly rebuilt (2 and 3 are flexible-move-transform2). After EVERY rung "moved" is judged from a part found again through the top
        assembly (fresh_child), never from the handle kept from before the move (it goes stale: the field read (0,0,10) on it); Transform2,
        GetTotalTransform and the box centre are logged after every try. The move is by `by` in the top assembly's axes (A24: the subassembly is
        not turned)."""
        path, by = p['component'], p['by']
        self.child_routes[path] = route
        child = self.locate(path)
        # Round 22: the starting pose and box are those of the part found through the top assembly (fresh_child), not of the handle the moves are made on.
        start = self.fresh_child(path)
        before = pose_of(start.GetTotalTransform(True).ArrayData)[0]
        box_before = self.box_centre(start)
        if box_before is not None:
            self.moved[path] = (before, box_before)
        wanted = [b + v for b, v in zip(before, by)]
        def moved_by(values):
            transform = [float(v) for v in values]
            for i in range(3):
                transform[9 + i] += by[i] * MM
            return check(self.app.GetMathUtility().CreateTransform(double_array(transform)), 'component transform creation failed')
        world = moved_by(start.GetTotalTransform(True).ArrayData)
        local = moved_by(child.Transform2.ArrayData)
        def read(label):
            fresh = self.fresh_child(path)
            total = pose_of(fresh.GetTotalTransform(True).ArrayData)[0]
            box = self.box_centre(fresh)
            by_total = max(abs(a - b) for a, b in zip(total, wanted)) <= 0.01
            by_box = None if box is None or box_before is None else max(abs(c - b0 - v) for c, b0, v in zip(box, box_before, by)) <= 0.01
            verdict = 'the box is unreadable' if by_box is None else ('the box says moved' if by_box else 'the box says not moved')
            if by_box is not None and by_box != by_total:
                verdict += ', GetTotalTransform disagrees'
            self.note_option('move %s by %s mm, %s: Transform2 (%s), GetTotalTransform (%s), box center (%s), wanted (%s); %s' % (
                path, by, label, mm_list([float(v) * 1000.0 for v in fresh.Transform2.ArrayData[9:12]]), mm_list(total),
                mm_list(box) if box is not None else 'unreadable', mm_list(wanted), verdict))
            try:
                # The handle the move was made on (kept from before it): what it reads now, for the next field run to compare with the one found again.
                kept_box = self.box_centre(child)
                self.note_option('kept handle of %s after %s: Transform2 (%s), GetTotalTransform (%s), box center (%s)' % (
                    path, label, mm_list([float(v) * 1000.0 for v in child.Transform2.ArrayData[9:12]]),
                    mm_list(pose_of(child.GetTotalTransform(True).ArrayData)[0]), 'unreadable' if kept_box is None else mm_list(kept_box)))
            except Exception as exc:
                self.note_option('kept handle of %s after %s: unreadable (%s)' % (path, label, diagnostic_error(exc)))
            return total, (by_total if by_box is None else by_box)
        record_mitigation('flexible-move-drag-operator')
        dragged = self.drag_operator_move(start, moved_by([1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0]))
        now, ok = read(dragged)
        if ok:
            return self.locate(path)
        # Round 23 (field 2026.11.25.1, SolidWorks 2026): SetTransformAndSolve2 answered True and put the pin at its subassembly-local pose (0,0,10) for
        # every handle, so before it the pin is moved by a TEMPORARY Concentric mate to a reference axis through the wanted place, deleted afterwards.
        ok, mated = self.move_by_temporary_mate(path, start, wanted, read)
        if ok:
            return self.locate(path)
        dragged += '; ' + mated
        record_mitigation('flexible-move-world-transform')
        solved_world = child.SetTransformAndSolve2(world)
        now, ok = read('SetTransformAndSolve2 with the world transform returned %s' % solved_world)
        if ok:
            return self.locate(path)
        record_mitigation('flexible-move-transform2', primary_failed=True, always=True)
        solved_local = self.locate(path).SetTransformAndSolve2(local)
        now, ok = read('SetTransformAndSolve2 with the local transform returned %s' % solved_local)
        if not ok:
            self.locate(path).Transform2 = local
            check(self.doc.EditRebuild3(), 'rebuild after moving the component failed')
            now, ok = read('Transform2 put and the assembly rebuilt')
            if not ok:
                raise RuntimeError('the part %s did not move by %s mm: %s; SetTransformAndSolve2 returned %s with the world transform and %s with the local transform, '
                                   'it stayed at (%s) and after Transform2 it is at (%s), wanted (%s); is its subassembly flexible?' % (
                                       path, by, dragged, solved_world, solved_local, mm_list(before), mm_list(now), mm_list(wanted)))
        mitigations['flexible-move-transform2']['fallback_ok'] += 1
        return self.locate(path)

    def fresh_child(self, path):
        """The part found again through the top assembly (the component tree, route 3; else by the route it was found by): what a move is judged from.
        A handle kept from before the move goes stale (field 2026.11.24.6: it read the old pose after the part had moved)."""
        try:
            return self.locate(path, 3) if '/' in path else self.locate(path)
        except Exception:
            return self.locate(path)

    def drag_operator_move(self, child, translation):
        """The first rung of a drag (flexible-move-drag-operator): IAssemblyDoc.GetDragOperator, AddComponent(part, False), collision detection off,
        DragMode minimum move, TransformType translation, BeginDrag, Drag(translation) and EndDrag, on the part found through the top assembly (`start`: a handle the route found can be the subassembly document's own, which the operator would not move). The text says what every call answered (it goes
        into the log and the error); a failure of any call is not raised, the next rung is tried."""
        steps, began, operator = [], False, None
        self.top_handle, self.top_handle_tried = None, False
        try:
            operator = api_interface(self.doc, 'AssemblyDoc').GetDragOperator()
            if operator is None:
                return 'GetDragOperator returned Nothing'
            # Round 23 (field 2026.11.25.1, SolidWorks 2026: AddComponent answered False for the handle found through the top assembly's component tree, the
            # operator did nothing): the part is selected by its full path and the operator is given the component ISelectionMgr.GetSelectedObjectsComponent4
            # answers, the part as the top assembly sees it; the handle used before is the fallback when that one is refused or there is none.
            selected, selection_note = self.selected_component(child)
            self.note_option('drag handle of %s: %s' % (child.Name2, selection_note))
            self.top_handle, self.top_handle_tried = selected, True
            answers = []
            for label, handle in (('selected handle', selected), ('current handle', child)):
                if handle is None:
                    continue
                answers.append((label, operator.AddComponent(handle, False)))
                if answers[-1][1]:
                    break
            if len(answers) == 1:
                steps.append('AddComponent returned %s' % answers[0][1])
            else:
                steps.append('AddComponent returned ' + ' and '.join('%s (%s)' % (a, l) for l, a in answers))
            try:
                operator.CollisionDetectionEnabled = False
                steps.append('CollisionDetectionEnabled = False')
            except Exception as exc:
                steps.append('CollisionDetectionEnabled raised (%s)' % diagnostic_error(exc))
            operator.DragMode = swDragModeMinimumMove
            operator.TransformType = swDragTransformTranslation
            began = operator.BeginDrag()
            steps.append('BeginDrag returned %s' % began)
            if began:
                steps.append('Drag returned %s' % operator.Drag(translation))
        except Exception as exc:
            steps.append('raised (%s)' % diagnostic_error(exc))
        if began:
            try:
                operator.EndDrag()
                steps.append('EndDrag called')
            except Exception as exc:
                steps.append('EndDrag raised (%s)' % diagnostic_error(exc))
        return 'IDragOperator: ' + ', '.join(steps)

    def selected_component(self, component):
        """The part as the top assembly sees it: it is selected by its full component path with IModelDocExtension.SelectByID2 (the forms
        Name2@Title, the @ chain pin-1@pair2-1@Title and pin-1@Title/pair2-1, in turn) and ISelectionMgr.GetSelectedObjectsComponent4(1, -1) answers
        the component. Returns (handle or None, what happened)."""
        doc = self.doc
        title = re.sub(r'\.sldasm$', '', str(doc.GetTitle()), flags=re.I)
        parts = str(component.Name2).split('/')
        forms = [str(component.Name2) + '@' + title, '@'.join(reversed(parts)) + '@' + title]
        if len(parts) > 1:
            forms.append(parts[-1] + '@' + title + '/' + '/'.join(parts[:-1]))
        tried = []
        for full in forms:
            try:
                doc.ClearSelection2(True)
                returned = doc.Extension.SelectByID2(full, 'COMPONENT', 0.0, 0.0, 0.0, False, 0, None, 0)
                count = doc.SelectionManager.GetSelectedObjectCount2(-1)
                handle = doc.SelectionManager.GetSelectedObjectsComponent4(1, -1) if count else None
            except Exception as exc:
                tried.append('%s raised (%s)' % (full, diagnostic_error(exc)))
                continue
            tried.append('%s: SelectByID2 returned %s, %d selected, GetSelectedObjectsComponent4 gave %s' % (full, returned, count, 'a component' if handle is not None else 'nothing'))
            if handle is not None:
                doc.ClearSelection2(True)
                return handle, 'selected as ' + tried[-1]
        doc.ClearSelection2(True)
        return None, 'no selection gave a component (' + ' | '.join(tried) + ')'

    def feature_names(self):
        names, feature = set(), self.doc.FirstFeature()
        while feature is not None:
            names.add(str(feature.Name))
            feature = feature.GetNextFeature()
        return names

    def mate_items(self):
        """The sub-features of the MateGroup (the assembly's mates), in order."""
        group, feature = None, self.doc.FirstFeature()
        while feature is not None:
            if feature.GetTypeName2() == 'MateGroup':
                group = feature
            feature = feature.GetNextFeature()
        items, item = [], group.GetFirstSubFeature() if group is not None else None
        while item is not None:
            items.append(item)
            item = item.GetNextSubFeature()
        return items

    def mate_count(self):
        return len(self.mate_items())

    def axis_through(self, origin, direction):
        """A reference axis through the point `origin` (meters) along `direction`: a construction line of a 3D sketch and IModelDoc2.InsertAxis2, as
        world_axis makes the axes through the origin. The axis must be NEW (a RefAxis that was not in the tree before InsertAxis2); the 3D sketch is
        tracked in self.sketch3d_open so an error between its two Insert3DSketch calls can close it. Returns the axis feature."""
        doc = self.doc
        axes_before = set()
        feature = doc.FirstFeature()
        while feature is not None:
            if feature.GetTypeName2() == 'RefAxis':
                axes_before.add(str(feature.Name))
            feature = feature.GetNextFeature()
        doc.ClearSelection2(True)
        sm = doc.SketchManager
        sm.Insert3DSketch(True)
        self.sketch3d_open = True
        segment = check(sm.CreateLine(origin[0], origin[1], origin[2], *[o + v * 0.01 for o, v in zip(origin, direction)]), 'axis line failed')
        segment.ConstructionGeometry = True
        sm.Insert3DSketch(True)
        self.sketch3d_open = False
        doc.ClearSelection2(True)
        select(doc, segment, topology=False)
        check(doc.InsertAxis2(True), 'reference axis creation failed')
        axis_feature = newest_of_type(doc, 'RefAxis')
        if axis_feature is None or str(axis_feature.Name) in axes_before:
            raise RuntimeError('InsertAxis2 made no axis (no RefAxis feature that was not in the tree before; %d older axes)' % len(axes_before))
        return axis_feature

    def delete_features(self, features):
        """Delete features one at a time (IFeature.Select2 and IModelDocExtension.DeleteSelection2), in the order given. Returns the failures."""
        failures = []
        for label, feature in features:
            self.doc.ClearSelection2(True)
            try:
                selected = feature.Select2(False, 0)
                deleted = self.doc.Extension.DeleteSelection2(0)
            except Exception as exc:
                failures.append('%s: raised (%s)' % (label, diagnostic_error(exc)))
                continue
            if not deleted:
                failures.append('%s: Select2 returned %s, DeleteSelection2 returned %s' % (label, selected, deleted))
        self.doc.ClearSelection2(True)
        return failures

    def clean_up_temporary(self, names_before, mate_names_before):
        """Closes a 3D sketch left open, then deletes what the temporary-mate rung made: the mates that were not in the MateGroup before, the new reference
        axes, the new sketches (every feature that was not in the tree before, except the Mates folder). Safe to call again. Returns the failures."""
        failures = []
        if getattr(self, 'sketch3d_open', False):
            try:
                self.doc.SketchManager.Insert3DSketch(True)
            except Exception as exc:
                failures.append('closing the 3D sketch raised (%s)' % diagnostic_error(exc))
            self.sketch3d_open = False
        fresh_mates = [('mate ' + str(m.Name), m) for m in self.mate_items() if str(m.Name) not in mate_names_before]
        failures += self.delete_features(fresh_mates)
        fresh, feature = [], self.doc.FirstFeature()
        while feature is not None:
            if str(feature.Name) not in names_before and feature.GetTypeName2() != 'MateGroup':
                fresh.append(feature)
            feature = feature.GetNextFeature()
        failures += self.delete_features([('axis ' + str(f.Name), f) for f in fresh if f.GetTypeName2() == 'RefAxis'])
        failures += self.delete_features([('sketch ' + str(f.Name), f) for f in fresh if f.GetTypeName2() != 'RefAxis'])
        return failures

    def temporary_leftovers(self, names_before, mate_names_before):
        """What the rung left in the assembly: the mates and top-level features that were not there before it, as text ('' for nothing)."""
        mates = [str(m.Name) for m in self.mate_items() if str(m.Name) not in mate_names_before]
        gone = sorted(n for n in mate_names_before if n not in {str(m.Name) for m in self.mate_items()})
        features = sorted(n for n in self.feature_names() if n not in names_before)
        parts = []
        if mates:
            parts.append('mates ' + ', '.join(mates))
        if gone:
            parts.append('mates missing ' + ', '.join(gone))
        if features:
            parts.append('features ' + ', '.join(features))
        return '; '.join(parts)

    def move_by_temporary_mate(self, path, start, wanted, read):
        """A24 flexible-move-temporary-mate: the part is moved by a Concentric mate (IAssemblyDoc.AddMate5, swMateCONCENTRIC) between its cylindrical face,
        taken in the top assembly's context (the selected handle of the drag operator's rung, else one selected here, else `start`;
        IComponent2.GetCorrespondingEntity), and a reference axis through the wanted place along the cylinder's axis. Read through a part found again
        (`read`); the mate, the axis and the 3D sketch are then deleted, the assembly is rebuilt and the part must STILL be at the wanted place (it is free
        in X and Y). The MateGroup's mates and the tree's features are recorded before and compared after EVERY path: whatever the rung left behind stops the
        recipe (a later rung must never run on, or the assembly be saved with, a stray mate, axis or sketch). Returns (moved, text): not moved leaves the part
        where it was and the next rung is tried; a part that goes back when the mate is deleted raises. On 2021, 2023 and 2026 SetTransformAndSolve2 never
        moved the pin (on 2026 it reset it to its subassembly-local pose), so this rung is before it."""
        import pythoncom
        from win32com.client import VARIANT
        record_mitigation('flexible-move-temporary-mate', primary_failed=True, always=True)
        doc, assembly = self.doc, api_interface(self.doc, 'AssemblyDoc')
        names_before = self.feature_names()
        mate_names_before = {str(m.Name) for m in self.mate_items()}
        mates_before, steps, problem, moved, text = len(mate_names_before), [], None, False, ''
        now = now_after = None
        ok_after = False
        mates_during = mates_before
        self.sketch3d_open = False
        try:
            component, kind = getattr(self, 'top_handle', None), 'the selected handle of the drag operator'
            if component is None:
                if not getattr(self, 'top_handle_tried', False):
                    component, note = self.selected_component(start)
                    self.note_option('temporary mate handle of %s: %s' % (start.Name2, note))
                    kind = 'the handle selected for the mate'
                if component is None:
                    component, kind = start, 'the handle found by the route (no selected handle)'
            self.note_option('temporary mate: the face is mapped through %s' % kind)
            model = check(component.GetModelDoc2(), 'component model is not loaded')
            face = None
            for body in api_interface(model, 'PartDoc').GetBodies2(0, False) or ():
                for candidate in body.GetFaces() or ():
                    surface = candidate.GetSurface()
                    if surface is not None and surface.IsCylinder():
                        face = candidate
                        break
                if face is not None:
                    break
            check(face, 'the part has no cylindrical face')
            params = [float(v) for v in face.GetSurface().CylinderParams]
            total = [float(v) for v in component.GetTotalTransform(True).ArrayData]
            world = lambda p: [sum(p[k] * total[3 * k + j] for k in range(3)) + total[9 + j] for j in range(3)]
            heading = [sum(params[3 + k] * total[3 * k + j] for k in range(3)) for j in range(3)]
            size = math.sqrt(sum(v * v for v in heading))
            heading = [v / size for v in heading]
            there = [a + b * MM for a, b in zip(world(params[0:3]), [w - b for w, b in zip(wanted, pose_of(total)[0])])]
            steps.append('axis through (%s) mm along (%s)' % (mm_list([v * 1000.0 for v in there]), mm_list(heading)))
            axis_feature = self.axis_through(there, heading)
            entity = check(component.GetCorrespondingEntity(face), 'the cylindrical face has no counterpart in the top assembly')
            errors, feature, tried, arguments = None, None, [], mate_arguments({'type': 'concentric'}, True)
            for align in (swMateAlignCLOSEST, swMateAlignALIGNED, swMateAlignANTI_ALIGNED):
                doc.ClearSelection2(True)
                select(doc, entity, False, 1)
                check(axis_feature.Select2(True, 1), 'the reference axis could not be selected')
                errors = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
                feature = assembly.AddMate5(arguments[0], align, *arguments[2:], errors)
                tried.append('Align %d answered error %s' % (align, errors.value))
                if errors.value == swAddMateError_NoError and feature is not None:
                    break
            steps.append('AddMate5 Concentric: ' + ', '.join(tried))
            check(errors.value == swAddMateError_NoError and feature is not None, 'AddMate5 Concentric made no mate (%s)' % ', '.join(tried))
            mates_during = self.mate_count()
            now, ok = read('temporary Concentric mate to the axis (%s; mates %d -> %d)' % ('; '.join(steps), mates_before, mates_during))
            if not ok:
                text = 'the temporary Concentric mate left the part at (%s)' % mm_list(now)
            else:
                moved = True
                problem_delete = self.clean_up_temporary(names_before, mate_names_before)
                doc.EditRebuild3()
                now_after, ok_after = read('temporary mate, axis and 3D sketch deleted and the assembly rebuilt')
                if problem_delete:
                    steps.append('deleting: ' + ' | '.join(problem_delete))
        except Exception as exc:
            problem = diagnostic_error(exc)
        try:
            failures = self.clean_up_temporary(names_before, mate_names_before)
        except Exception as exc:
            failures = ['clean-up raised (%s)' % diagnostic_error(exc)]
        left = self.temporary_leftovers(names_before, mate_names_before)
        if left:
            raise RuntimeError('the temporary Concentric mate rung for %s left %s in the assembly (%s%s); the recipe stops here, no later rung runs on it'
                               % (path, left, 'clean-up: ' + ' | '.join(failures) if failures else 'nothing reported failing', '; the rung failed with: ' + problem if problem else ''))
        if problem:
            return False, 'temporary Concentric mate: %s' % problem
        if not moved:
            return False, text
        if not ok_after:
            raise RuntimeError('the part %s went back when the temporary Concentric mate was deleted: it read (%s) mm with the mate and (%s) mm after the mate, its axis and its 3D sketch were '
                               'deleted and the assembly rebuilt, wanted (%s) mm; the mate is not kept (the mate count would differ from the answer key)' % (path, mm_list(now), mm_list(now_after), mm_list(wanted)))
        mitigations['flexible-move-temporary-mate']['fallback_ok'] += 1
        return True, 'temporary Concentric mate moved the part'

    def make_virtual(self, label):
        """Make Virtual on a placed part (A23b): IComponent2.MakeVirtual2; if no component is virtual afterwards, the component is selected and
        IComponent2.MakeVirtual is called (make-virtual-selected). The virtual component has a new name, so it is found again by IsVirtual."""
        assembly = api_interface(self.doc, 'AssemblyDoc')
        component = self.components[label]
        def virtual():
            found = [c for c in (assembly.GetComponents(True) or ()) if c.IsVirtual]
            return found[0] if len(found) == 1 else None
        component.MakeVirtual2(False)
        fresh = virtual()
        if fresh is None:
            record_mitigation('make-virtual-selected', primary_failed=True, always=True)
            self.doc.ClearSelection2(True)
            check(component.Select4(False, None, False), 'component selection failed')
            component.MakeVirtual()
            fresh = check(virtual(), 'no component is virtual after MakeVirtual2(False) and after MakeVirtual of the selected component %s' % component.Name2)
            mitigations['make-virtual-selected']['fallback_ok'] += 1
        self.components[label] = fresh
        self.note_option('component %s is virtual now (name %s)' % (label, fresh.Name2))
        return fresh

    def depth_dimension(self, model, wanted):
        """The depth dimension of the first extrusion of a box part (its first display dimension), which must hold the part's own height."""
        feature = model.FirstFeature()
        while feature is not None:
            if feature.GetTypeName2() == 'Extrusion':
                display = check(feature.GetFirstDisplayDimension(), 'the extrusion has no dimension to edit')
                dimension = check(display.GetDimension2(0), 'extrusion depth dimension unavailable')
                if wanted is not None and abs(float(dimension.SystemValue) - wanted) > 1e-6:
                    raise RuntimeError('the first dimension of the extrusion is %.6g m, not the depth %.6g m' % (float(dimension.SystemValue), wanted))
                return dimension
            feature = feature.GetNextFeature()
        raise RuntimeError('the part has no Extrusion feature to edit')

    def copy_part_file(self, recipe, file):
        """Open the run's own part file silently and save it under another name beside it. The document is the copy from then on; the
        original file on disk is not written. Returns the open copy."""
        import pythoncom
        from win32com.client import VARIANT
        errors = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
        warnings = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
        model = self.app.OpenDoc6(str(self.folder / (recipe + '.sldprt')), swDocPART, swOpenDocOptions_Silent, '', errors, warnings)
        if errors.value:
            raise RuntimeError('SolidWorks OpenDoc6 error %s opening %s to copy it' % (errors.value, recipe))
        model = check(model, 'the part to copy could not be opened')
        privacy(model)
        save(model, self.folder / (file + '.sldprt'))
        if file + '.sldprt' not in self.extra_files:
            self.extra_files.append(file + '.sldprt')
        return model

    def copy_part(self, p):
        """A23c: the block's file is a copy of P01a made for this recipe (the run's P01a.sldprt is shared with other recipes)."""
        model = self.copy_part_file(p['recipe'], p['file'])
        self.app.CloseDoc(model.GetTitle())
        self.note_option('%s.sldprt is a copy of %s.sldprt; the original file is not touched' % (p['file'], p['recipe']))
        return self.doc

    def part_readback(self, model, file, configs, depths, active):
        """What the saved part file must say when it is read again from disk (check_saved_states): its configurations, the active one, and the
        depth of the extrusion in each configuration (metres)."""
        self.state_checks.append(dict(kind='part', file=file, title=str(model.GetTitle()), configs=list(configs), depths=dict(depths), active=active))

    def read_back_part(self, entry):
        """Close the part (it is not referenced any more: the assembly is closed), open the file that was saved and read the depths back."""
        import pythoncom
        from win32com.client import VARIANT
        # The part is open under the file's name (the assembly was given it by OpenDoc6) and under the title it had when it was saved.
        self.app.CloseDoc(entry['title'])
        self.app.CloseDoc(entry['file'] + '.sldprt')
        errors = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
        warnings = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
        model = self.app.OpenDoc6(str(self.folder / (entry['file'] + '.sldprt')), swDocPART, swOpenDocOptions_Silent, '', errors, warnings)
        if errors.value:
            raise RuntimeError('SolidWorks OpenDoc6 error %s reopening %s.sldprt to read it back' % (errors.value, entry['file']))
        model = check(model, 'the saved part %s.sldprt could not be reopened to read it back' % entry['file'])
        try:
            names = sorted(str(n) for n in (model.GetConfigurationNames() or ()))
            if names != sorted(entry['configs']):
                raise RuntimeError('saved part %s.sldprt has configurations %s, expected %s' % (entry['file'], names, sorted(entry['configs'])))
            if str(model.ConfigurationManager.ActiveConfiguration.Name) != entry['active']:
                raise RuntimeError('saved part %s.sldprt has configuration %r active, expected %r' % (
                    entry['file'], str(model.ConfigurationManager.ActiveConfiguration.Name), entry['active']))
            report = []
            for name, wanted in entry['depths'].items():
                activate_configuration(model, name, 'the saved part configuration')
                self.rebuild_noted(model, 'activating the saved part configuration')
                got = part_geometry_depth(model)          # the geometry, not a dimension handle (round 20)
                if abs(got - wanted) > 1e-6:
                    raise RuntimeError('saved part %s.sldprt: the depth in configuration %r reads %.6g m, expected %.6g m (the change was not saved)' % (
                        entry['file'], name, got, wanted))
                report.append('%s=%.6g m' % (name, got))
            activate_configuration(model, entry['active'], 'the saved part configuration (reactivating)')
            return 'part %s.sldprt read back from the file: depth %s' % (entry['file'], ', '.join(report))
        finally:
            self.app.CloseDoc(model.GetTitle())

    def configuration_depths(self, model, dimension, names):
        """{configuration: depth (m)} by the part's GEOMETRY (the arbiter: the z extent of its solid body, IPartDoc.GetBodies2 + IBody2.GetBodyBox,
        else IPartDoc.GetPartBox) after activating each configuration and a rebuild. The dimension is read two more ways and logged beside it:
        IDimension.GetSystemValue3(3, [name]) and IDimension.SystemValue (field 2026.11.24.3: a dimension handle read the last value written in
        both configurations)."""
        values = {}
        for name in names:
            activate_configuration(model, name, 'the part configuration')
            self.rebuild_noted(model, 'activating configuration %s' % name)
            geometry = part_geometry_depth(model)
            texts = ['geometry %.6g m' % geometry]
            for label, read in (('GetSystemValue3', lambda: float(dimension.GetSystemValue3(swSetValue_InSpecificConfigurations, string_array([name]))[0])),
                                ('SystemValue', lambda: float(dimension.SystemValue))):
                try:
                    got = read()
                    texts.append('%s %.6g m%s' % (label, got, '' if abs(got - geometry) <= 1e-6 else ' (disagrees with the geometry)'))
                except Exception as exc:
                    texts.append('%s unreadable (%s)' % (label, diagnostic_error(exc)))
            self.note_option('configuration %s depth: %s' % (name, ', '.join(texts)))
            values[name] = geometry
        return values

    def set_depth(self, dimension, value, which, name=None):
        """IDimension.SetSystemValue3, its swSetValueReturnStatus_e logged."""
        if which == swSetValue_InSpecificConfigurations:
            status = dimension.SetSystemValue3(value, which, string_array([name]))
            self.note_option('SetSystemValue3(%.6g, InSpecificConfigurations, [%s]) returned %s' % (value, name, status))
        else:
            status = dimension.SetSystemValue3(value, which, None)
            self.note_option('SetSystemValue3(%.6g, InThisConfiguration) returned %s' % (value, status))
        return status

    def part_configuration(self, p):
        """A26: a copy of P01a with a second configuration whose extrusion depth is p['height'] mm. Every write is checked by the part's GEOMETRY
        (configuration_depths), not by the dimension handle. The routes, in order: 1 IDimension.SetSystemValue3 for the one configuration; 2 the
        configuration activated and SetSystemValue3 for this configuration (config-dimension-this-configuration); 3 the configuration activated, the
        dimension fetched again (a fresh handle) and SetSystemValue3 for this configuration (config-dimension-fresh-handle). When a route left the
        new depth right but changed the original configuration too, the original depth is set back for its own configuration with a fresh handle
        in it (also config-dimension-fresh-handle). Saved with p['active'] active."""
        model = self.copy_part_file(p['recipe'], p['file'])
        original = p['original'] * MM
        height = p['height'] * MM
        dimension = self.depth_dimension(model, original)
        manager = check(model.ConfigurationManager, 'configuration manager unavailable')
        default = str(check(manager.ActiveConfiguration, 'no active configuration').Name)
        name = p['name']
        # The depth is the Z extent of the body: checked once in the original configuration, so a wrong axis assumption is an error, not a silent one.
        geometry = part_geometry_depth(model)
        if abs(geometry - original) > 1e-6:
            raise RuntimeError('the part geometry is %.6g m along Z in configuration %r but its extrusion depth is %.6g m: the depth is not the Z extent of its box' % (
                geometry, default, original))
        check(manager.AddConfiguration(name, '', '', 0, '', ''), 'AddConfiguration returned no configuration: name=%r' % name)
        self.set_depth(dimension, height, swSetValue_InSpecificConfigurations, name)
        values = self.configuration_depths(model, dimension, [name, default])
        right = lambda v: abs(v[name] - height) <= 1e-6 and abs(v[default] - original) <= 1e-6
        entered, used = [], None

        def enter(mitigation):
            if mitigation not in entered:
                entered.append(mitigation)
                record_mitigation(mitigation, primary_failed=True, always=True)

        def settled(values):
            """The new depth is right and the original is not: set the original back with a fresh handle in its own configuration."""
            nonlocal used
            if abs(values[name] - height) <= 1e-6 and abs(values[default] - original) > 1e-6:
                enter('config-dimension-fresh-handle')
                activate_configuration(model, default, 'the original configuration')
                self.set_depth(self.depth_dimension(model, None), original, swSetValue_InSpecificConfigurations, default)
                used = 'config-dimension-fresh-handle'
                values = self.configuration_depths(model, dimension, [name, default])
            return values
        if not right(values):
            values = settled(values)
        for route in ('config-dimension-this-configuration', 'config-dimension-fresh-handle'):
            if right(values):
                break
            enter(route)
            activate_configuration(model, name, 'the new configuration')
            handle = dimension if route == 'config-dimension-this-configuration' else self.depth_dimension(model, None)
            self.set_depth(handle, height, swSetValue_InThisConfiguration)
            used = route
            values = settled(self.configuration_depths(model, dimension, [name, default]))
        if not right(values):
            raise RuntimeError('configuration depths read back %s m (by the geometry), wanted %r %.6g and %r %.6g, after SetSystemValue3 for the specific configuration, '
                               'for this configuration, with a fresh handle, and the original set back' % (values, name, height, default, original))
        if used:
            mitigations[used]['fallback_ok'] += 1
        active = p.get('active', 'Default')
        activate_configuration(model, default if active == 'Default' else active, 'the part configuration')
        self.note_option('%s.sldprt: configurations %s depth %.6g m, %s depth %.6g m' % (p['file'], default, values[default], name, values[name]))
        privacy(model)
        save(model, self.folder / (p['file'] + '.sldprt'))
        check(not model.GetSaveFlag(), '%s.sldprt still has unsaved changes after SaveAs' % p['file'])
        self.part_readback(model, p['file'], [default, name], values, default if active == 'Default' else active)
        self.app.CloseDoc(model.GetTitle())
        return self.doc

    def source_edit(self, p):
        """A23c: change the source part to p['height'] mm high (the extrusion depth of the recipe's copy of P01a), rebuild it, go back to the
        assembly, rebuild that (the reference is updated) and read the block's top back from its box (padded about 0.44 mm)."""
        import pythoncom
        from win32com.client import VARIANT
        label = next(l for l, f in self.part_files.items() if f == p['file'])
        component = self.components[label]
        model = check(component.GetModelDoc2(), 'component model is not loaded')
        errors = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
        check(self.app.ActivateDoc3(model.GetTitle(), False, swRebuildActiveDoc, errors), 'part activation failed')
        dimension = self.depth_dimension(model, p['original'] * MM)
        dimension.SystemValue = p['height'] * MM
        check(model.EditRebuild3(), 'part rebuild failed')
        # The assembly's SaveAs does not write a changed part it references, and a part closed unsaved loses the change: save the part itself,
        # here, before the assembly is saved, and read the file back at the end (check_saved_states).
        privacy(model)
        save(model, self.folder / (p['file'] + '.sldprt'))
        check(not model.GetSaveFlag(), '%s.sldprt still has unsaved changes after SaveAs' % p['file'])
        configuration = str(model.ConfigurationManager.ActiveConfiguration.Name)
        self.part_readback(model, p['file'], [configuration], {configuration: p['height'] * MM}, configuration)
        errors = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
        check(self.app.ActivateDoc3(self.doc.GetTitle(), False, swRebuildActiveDoc, errors), 'assembly activation failed')
        check(self.doc.ForceRebuild3(False), 'assembly rebuild failed')
        top = check(self.components[label].GetBox(False, False), 'component box unavailable after the update')[5] * 1000.0
        self.note_option('source %s.sldprt edited to %s mm high; the block in the assembly now reaches z = %.3f mm (box padded about 0.44)' % (p['file'], p['height'], top))
        if abs(top - p['height']) > 1.0:
            raise RuntimeError('the block is not %s mm high after the reference update: its box top is at z = %.3f mm' % (p['height'], top))
        return component

    def fillet_centre(self, component):
        """The rounded corner's fillet axis (the axis point, in meters, and its direction) of the part the component is, in the top assembly: the
        first cylindrical face of the part document's solid body (IFace2.GetSurface -> ISurface.CylinderParams: origin xyz, axis xyz, radius),
        carried by the component's world transform. Read from the part itself, so a part that was copied unmirrored shows it."""
        model = check(component.GetModelDoc2(), 'the mirrored part document is not loaded')
        bodies = api_interface(model, 'PartDoc').GetBodies2(swSolidBody, True) or ()
        for body in bodies:
            for face in body.GetFaces() or ():
                surface = check(face.GetSurface(), 'a face of the part has no surface')
                if surface.IsCylinder():
                    values = [float(v) for v in surface.CylinderParams]
                    total = [float(v) for v in component.GetTotalTransform(True).ArrayData]
                    point = matrix_point(total, values[0:3])
                    direction = [sum(values[3 + i] * total[3 * i + j] for i in range(3)) for j in range(3)]
                    return point, direction, values[6]
        raise RuntimeError('the part %s has no cylindrical face to find its rounded corner by' % component.Name2)

    def mirror_geometry_problem(self, created, source, normal, offset):
        """'' when the rounded corner of the new component lies at the mirror image (about the plane normal = offset) of the source's, else what
        was found. The fillet's axis is compared except along itself; 0.5 mm."""
        axis_index = 'XYZ'.index(normal)
        before, direction, _ = self.fillet_centre(source)
        after, _, _ = self.fillet_centre(created)
        wanted = list(before)
        wanted[axis_index] = 2 * offset * MM - before[axis_index]
        size = math.sqrt(sum(v * v for v in direction))
        unit = [v / size for v in direction]
        gap = [a - b for a, b in zip(after, wanted)]
        along = sum(g * u for g, u in zip(gap, unit))
        across = [g - along * u for g, u in zip(gap, unit)]
        if max(abs(v) for v in across) > 0.0005:
            return 'the rounded corner of %s is at (%s) mm, the mirror image of the original is at (%s)' % (
                created.Name2, mm_list([v * 1000 for v in after]), mm_list([v * 1000 for v in wanted]))
        return ''

    def mirror_plane(self, plane):
        return self.reference_plane({'base': {'X': 'YZ', 'Y': 'XZ', 'Z': 'XY'}[plane['normal']], 'offset': plane['offset']})

    def last_feature_type(self):
        """GetTypeName2 of the last feature of the FeatureManager tree ('none' for an empty tree, 'unreadable' if the walk fails)."""
        try:
            feature, last = self.doc.FirstFeature(), None
            for _ in range(5000):
                if feature is None:
                    break
                last, feature = feature, feature.GetNextFeature()
            return 'none' if last is None else str(last.GetTypeName2())
        except Exception:
            return 'unreadable'

    @staticmethod
    def name2_of(item):
        """(True, the instance name) of a component, or (False, the reason) when Name2 cannot be read. SolidWorks 2021 (field 2026.11.24.4): a Name2
        read ended a mirror recipe with Err 9 "Subscript out of range" and nothing in the log said which component it was. (hasattr would not do:
        it only swallows AttributeError, and a COM handle that raises raises something else.)"""
        if item is None:
            return False, 'nothing'
        try:
            return True, str(item.Name2)
        except Exception as exc:
            return False, 'unreadable (%s: %s)' % (type(exc).__name__, exc)

    def component_names(self, assembly):
        """({instance name: component} of the top-level components whose Name2 reads, the reasons of those that do not). An empty answer (None, Empty
        or an empty array) is an empty assembly, not an error."""
        names, unreadable = {}, []
        for item in (assembly.GetComponents(True) or ()):
            ok, text = self.name2_of(item)
            if ok:
                names[text] = item
            else:
                unreadable.append(text)
        if unreadable:
            self.note_option('%d top-level component handle(s) have no readable Name2: %s' % (len(unreadable), unreadable[0]))
        return names, unreadable

    def mirror_result_text(self, result):
        """What MirrorComponents3 answered: nothing, an object, or an array (its length and how many of the items are objects whose Name2 reads)."""
        if result is None:
            return 'nothing'
        if isinstance(result, (tuple, list)):
            return 'an array of %d item(s), %d object(s)' % (len(result), sum(1 for r in result if self.name2_of(r)[0]))
        return 'an object' if self.name2_of(result)[0] else 'a %s' % type(result).__name__

    def mirror_call(self, assembly, plane, p, source, path, orientation, before):
        """MirrorComponents3, in the forms of MIRROR_FORMS in turn, starting from the one that worked last. A form succeeds only if it yields a
        component: an object in its answer, or a new top-level component after a rebuild (field 2026.11.24.3: forms 0 and 1 answered an EMPTY
        array and made nothing, which was taken for success). Nothing is undone between forms. Returns the new component."""
        import pythoncom
        # Form 0 in the macro is VBA's Array(), a Variant empty array: what the field run passed. Form 3 there is the typed empty arrays. The twin
        # passes typed empty arrays in both, so it cannot tell form 0 and form 3 apart by the arrays (only by the selection and ImportOptions).
        new_part = p.get('mode') == 'new_part'
        start, summaries = self.mirror_form, []
        for form in range(start, len(MIRROR_FORMS)):
            text, name = MIRROR_FORMS[form]
            if form > start:
                record_mitigation(name, primary_failed=True, always=True)

            def unused(kind):
                if form == 1:
                    return None
                if form == 2:
                    return pythoncom.Empty
                return {'object': object_array, 'int': int_array, 'string': string_array}[kind](())
            instance = unused('object') if new_part else object_array([source])
            mirrored = object_array([source]) if new_part else unused('object')
            names = string_array([str(path)]) if new_part else unused('string')
            orientations = unused('int') if new_part else int_array([orientation])
            about_center, import_options = (False, 0) if form == 3 else (True, 1)
            self.note_option('MirrorComponents3 form %d (%s, orientation %s): calling' % (form, text, orientation))
            self.doc.ClearSelection2(True)
            if form == 3:
                plane.Select2(False, 0)
            argument = plane
            if form == 4:
                argument = plane.GetSpecificFeature2()
                if argument is None:
                    self.note_option('MirrorComponents3 form %d (%s): the plane feature gave no IRefPlane' % (form, text))
                    summaries.append('form %d: no IRefPlane' % form)
                    continue
            result = assembly.MirrorComponents3(argument, instance, orientations, about_center, mirrored, False, names,
                                                swMirrorNameCustom if new_part else swMirrorNameSuffix, '', str(self.folder), import_options, False, False, False)
            made = None
            for item in (list(result) if isinstance(result, (tuple, list)) else [result]):
                readable, reason = self.name2_of(item)
                if readable:
                    made = item
                    break
                if item is not None:
                    self.note_option('MirrorComponents3 answered an item whose Name2 cannot be read: ' + reason)
            if made is None:
                self.rebuild_noted(self.doc, 'MirrorComponents3')
                now, _ = self.component_names(assembly)
                made = next((c for name, c in now.items() if name not in before), None)
            summary = 'returned %s; %s; last feature %s' % (self.mirror_result_text(result), 'made %s' % self.name2_of(made)[1] if made is not None else 'no new component',
                                                            self.last_feature_type())
            self.note_option('MirrorComponents3 form %d (%s, orientation %s) %s' % (form, text, orientation, summary))
            summaries.append('form %d %s' % (form, summary))
            if made is not None:
                if form > start:
                    mitigations[name]['fallback_ok'] += 1
                self.mirror_form = form
                return made
        raise RuntimeError('MirrorComponents3 made no component in %s (orientation %s): %s' % (
            'any of its forms' if start == 0 else 'the forms from %d on' % start, orientation, '; '.join(summaries)))

    def mirror(self, p):
        """A20: Mirror Components. IAssemblyDoc.MirrorComponents3 about a reference plane at the recipe's offset, once as a same-file
        instance (a/b) and once as a new part file saved beside the top file (c). For an instance the component orientation (an enum
        whose axes depend on the plane) is tried in turn until the part's rounded corner lands on the mirrored corner (mirror-orientation-next);
        a call that makes no component (an empty answer is not one) is made again in the next form of MIRROR_FORMS (mirror-empty-array-nothing,
        mirror-empty-variant, mirror-plane-selected, mirror-refplane-object); a mirrored part file that is not on disk is saved from its document
        (mirror-part-saved)."""
        assembly = api_interface(self.doc, 'AssemblyDoc')
        source = self.components[p['component']]
        normal, offset = p['plane']['normal'], float(p['plane']['offset'])
        plane = check(self.mirror_plane(p['plane']), 'the mirror plane was not made')
        new_part = p.get('mode') == 'new_part'
        path = self.folder / (p['part'] + '.sldprt') if new_part else None
        corner = p['corner']
        axis_index = 'XYZ'.index(normal)
        wanted = list(corner)
        wanted[axis_index] = 2 * offset - corner[axis_index]
        before, _ = self.component_names(assembly)
        tries = [1] if new_part else list(p['orientations'])
        # Round 22: where the recipe is before the first MirrorComponents3 call is in the log (field 2026.11.24.6: nothing was, so the Err 9 had no place).
        self.note_option('mirror %s: %s about %s = %s mm, %d top-level component(s) before, %d orientation(s) to try' % (
            p['name'], p['component'], normal, mm_list([offset]), len(before), len(tries)))
        created, problem = None, ''
        for number, orientation in enumerate(tries):
            if number:
                record_mitigation('mirror-orientation-next', primary_failed=True, always=True)
                self.doc.EditUndo2(1)
            created = self.mirror_call(assembly, plane, p, source, path, orientation, before)
            # The same test for an instance and for a new part: where the part's rounded corner (the fillet's axis, read from the part's own
            # geometry) lands against the mirror image of the original's.
            problem = self.mirror_geometry_problem(created, source, normal, offset)
            world = pose_of(created.GetTotalTransform(True).ArrayData)
            point = [sum(world[1][r][c] * corner[c] for c in range(3)) + world[0][r] for r in range(3)]
            if not new_part:
                self.note_option('mirror orientation %s puts the rounded corner at (%s) mm%s' % (
                    orientation, mm_list(point), '' if max(abs(a - b) for a, b in zip(point, wanted)) <= 0.5 else ', wanted (%s)' % mm_list(wanted)))
            if not problem:
                if number:
                    mitigations['mirror-orientation-next']['fallback_ok'] += 1
                self.note_option('%s: the rounded corner (the fillet axis read from its own geometry) is at the mirror image of the original' % (
                    'new part ' + path.name if new_part else 'mirror orientation %s' % orientation))
                break
            self.note_option('%s: %s' % ('new part ' + path.name if new_part else 'mirror orientation %s' % orientation, problem))
        else:
            raise RuntimeError('%s the rounded corner at its mirror image about %s = %s mm (%s): %s' % (
                'the new mirrored part %s does not have' % path.name if new_part else 'no component orientation of MirrorComponents3 puts',
                normal, offset, 'orientation tried: 1' if new_part else 'orientations tried: %s' % tries, problem))
        if new_part and not path.is_file():
            record_mitigation('mirror-part-saved', primary_failed=True, always=True)
            saved_model = check(created.GetModelDoc2(), 'the mirrored part document is not loaded')
            privacy(saved_model)
            save(saved_model, path)
            mitigations['mirror-part-saved']['fallback_ok'] += 1
            # The file was written from the document, so the geometry is read again from the document that was saved.
            problem = self.mirror_geometry_problem(created, source, normal, offset)
            if problem:
                raise RuntimeError('after saving the mirrored part %s: %s' % (path.name, problem))
        if new_part and path.name not in self.extra_files:
            self.extra_files.append(path.name)
        self.components[p['name']] = created
        self.rebuild_noted(self.doc, 'the mirror')
        self.note_option('%s is %s (%s)' % (p['name'], created.Name2, 'new part ' + path.name if new_part else 'an instance of ' + str(source.Name2)))
        return created

    def pattern_expected(self, seed, pattern):
        """[(t mm, R)] of instances #2, #3, ... of a component pattern, from the seed's world pose: shifted along the axis by spacing for a linear
        pattern (dir1 first, then dir2), turned about the world axis through the origin by step = angle / count for a circular one."""
        t0, r0 = pose_of(seed.GetTotalTransform(True).ArrayData)
        expected = []
        if 'circular' in pattern:
            circle = pattern['circular']
            direction = axis(circle['axis'])
            step = float(circle['angle']) / circle['count']
            for k in range(1, circle['count']):
                rotation = turn_matrix([{'axis': circle['axis'].lstrip('-'), 'deg': (-1 if circle['axis'].startswith('-') else 1) * step * k}])
                t = [sum(rotation[i][j] * t0[j] for j in range(3)) for i in range(3)]
                expected.append((t, [[sum(rotation[i][m] * r0[m][j] for m in range(3)) for j in range(3)] for i in range(3)]))
            return expected
        a, b = pattern['dir1'], pattern.get('dir2', {'axis': 'Y', 'count': 1, 'spacing': 0})
        for j in range(b['count']):
            for i in range(a['count']):
                if (i, j) != (0, 0):
                    shift = [axis(a['axis'])[c] * i * a['spacing'] + axis(b['axis'])[c] * j * b['spacing'] for c in range(3)]
                    expected.append(([t0[c] + shift[c] for c in range(3)], r0))
        return expected

    def pattern_problem(self, seed, fresh, pattern):
        """'' when instance #k is where the pattern puts it (translation 0.01 mm, rotation 1e-4), else what is wrong: the instances come out
        mirrored (the other direction) or swapped (the other way round)."""
        problems = []
        for number, (component, (t, rotation)) in enumerate(zip(fresh, self.pattern_expected(seed, pattern)), 2):
            got_t, got_r = pose_of(component.GetTotalTransform(True).ArrayData)
            if max(abs(a - b) for a, b in zip(got_t, t)) > 0.01 or max(abs(got_r[i][j] - rotation[i][j]) for i in range(3) for j in range(3)) > 1e-4:
                problems.append('instance #%d (%s) is at (%s) mm, expected (%s)' % (number, component.Name2, mm_list(got_t), mm_list(t)))
        return '; '.join(problems)

    def component_pattern(self, pattern):
        """A21 and A22: a linear or circular component pattern of one component (a part or a whole subassembly). Plans, in order:
        FeatureLinearPattern3 (linear) / FeatureCircularPattern5 with the components at mark 1 and the axis at mark 2, then the axis at mark 1
        and the components at mark 4 (circular-pattern-marks), then for the linear one the pattern feature data of the 2024 interop
        (pattern-feature-data). The instances are found as the components that were not there before (GetComponents(True)); the seed is #1.
        Where each instance ends up is read back; instances that are mirrored or swapped (the pattern went the other way) are undone and the
        pattern is made once more with the direction reversed (pattern-direction-reversed); wrong again fails the recipe."""
        doc, assembly = self.doc, api_interface(self.doc, 'AssemblyDoc')
        label = pattern['component']
        seed = self.components[label]
        before = set(self.component_names(assembly)[0])
        circular = 'circular' in pattern
        if circular:
            circle = pattern['circular']
            total = circle['count']
            plans = [('components mark 1, axis mark 2', (1, 2)), ('axis mark 1, components mark 4', (4, 1))]
        else:
            a, b = pattern['dir1'], pattern.get('dir2', {'count': 1, 'spacing': 0})
            total = a['count'] * b['count']
            plans = [('FeatureLinearPattern3', (1, 2)), ('pattern feature data', None)]
        outcomes = []
        for reverse in (False, True):
            # The axes are made once (the same reference axes serve the retry); the reversal is the call's flip argument.
            if not outcomes:
                axes = [self.world_axis(circle['axis'])] if circular else [self.world_axis(d['axis']) for d in [pattern[k] for k in ('dir1', 'dir2') if k in pattern]]
            feature = None
            for number, (text, marks) in enumerate(plans):
                if number:
                    record_mitigation('circular-pattern-marks' if circular else 'pattern-feature-data', primary_failed=True, always=True)
                doc.ClearSelection2(True)
                if marks is None:
                    feature = self.pattern_from_feature_data(seed, axes, pattern, reverse)
                else:
                    data = doc.SelectionManager.CreateSelectData()
                    data.Mark = marks[0]
                    check(seed.Select4(False, data, False), 'component pattern selection failed')
                    for i, axis_feature in enumerate(axes):
                        check(axis_feature.Select2(True, marks[1] if circular else (2 if i == 0 else 4)), 'component pattern axis selection failed')
                    if circular:
                        feature = doc.FeatureManager.FeatureCircularPattern5(circle['count'], math.radians(circle['angle']), reverse, '', False, True, False, False,
                                                                              False, False, 1, 0.0, '', False)
                    else:
                        feature = doc.FeatureManager.FeatureLinearPattern3(a['count'], a['spacing'] * MM, b['count'], b['spacing'] * MM,
                                                                            reverse, False, '', '', False, False)
                self.note_option('component pattern of %s (%s%s) returned %s' % (label, text, ', reversed' if reverse else '', 'a feature' if feature is not None else 'nothing'))
                if feature is not None:
                    if number:
                        mitigations['circular-pattern-marks' if circular else 'pattern-feature-data']['fallback_ok'] += 1
                    break
            check(feature, 'every plan of the component pattern of %s returned nothing (%s)' % (label, '; '.join(t for t, _ in plans)))
            now, _ = self.component_names(assembly)
            fresh = sorted((n for name, n in now.items() if name not in before), key=lambda n: int(str(n.Name2).rsplit('-', 1)[-1]))
            if len(fresh) != total - 1:
                raise RuntimeError('the component pattern of %s made %d new components (%s), wanted %d' % (label, len(fresh), ', '.join(str(c.Name2) for c in fresh), total - 1))
            problem = self.pattern_problem(seed, fresh, pattern)
            outcomes.append(problem)
            if not problem:
                if reverse:
                    mitigations['pattern-direction-reversed']['fallback_ok'] += 1
                break
            self.note_option('component pattern of %s%s: %s' % (label, ' (reversed)' if reverse else '', problem))
            doc.EditUndo2(1)
            if not reverse:
                record_mitigation('pattern-direction-reversed', primary_failed=True, always=True)
        else:
            raise RuntimeError('the component pattern of %s puts its instances in the wrong places in both directions: %s; reversed: %s' % (label, outcomes[0], outcomes[1]))
        self.patterns[label] = [seed] + fresh
        self.note_option('component pattern instances of %s: %s' % (label, ', '.join(str(c.Name2) for c in [seed] + fresh)))
        return feature

    def pattern_from_feature_data(self, seed, axes, pattern, reverse=False):
        """The 2024 interop's ILocalLinearPatternFeatureData (CreateDefinition(swFmLocalLPattern) then CreateFeature). Reversed: the axis made
        the other way round (the data has no flip member this builder has checked)."""
        if 'circular' in pattern:
            return None
        if reverse:
            axes = [self.world_axis(opposite_axis(pattern['dir1']['axis']))]
        fm = self.doc.FeatureManager
        definition = check(fm.CreateDefinition(swFmLocalLPattern), 'CreateDefinition(swFmLocalLPattern) returned nothing')
        a = pattern['dir1']
        definition.SeedComponentArray = object_array([seed])
        definition.D1Axis = axes[0]
        definition.D1Spacing = a['spacing'] * MM
        definition.D1TotalInstances = a['count']
        return fm.CreateFeature(definition)

    def suppress_in_active_configuration(self, label, config):
        """Suppress a component in the now-active new configuration.

        Round 7 (field, revision 34.4.0): SetSuppression2(0) on the component object fetched before the
        configuration switch did not return swSuppressionChangeOk. The component is fetched again
        (IAssemblyDoc.GetComponentByName by its instance name) after the switch; if that still fails the
        document is rebuilt (EditRebuild3) and the component fetched and suppressed once more. Every
        return value is kept."""
        doc = self.doc
        assembly = api_interface(doc, 'AssemblyDoc')
        instance = str(self.components[label].Name2)
        statuses = []
        for attempt in range(2):
            if attempt:
                record_mitigation('configuration-suppress-rebuild', primary_failed=True, always=True)
                rebuilt = doc.EditRebuild3()
                statuses.append('EditRebuild3 returned %s' % rebuilt)
            doc.ClearSelection2(True)
            component = check(assembly.GetComponentByName(instance),
                              'GetComponentByName(%r) returned nothing in configuration %r' % (instance, config))
            self.components[label] = component
            status = component.SetSuppression2(0)
            statuses.append('SetSuppression2(0) on %s in configuration %r returned %s' % (instance, config, status))
            if status == swSuppressionChangeOk:
                if attempt:
                    mitigations['configuration-suppress-rebuild']['fallback_ok'] += 1
                if self.folder is not None:
                    log_line(self.folder, 'option', 'configuration suppression: ' + '; '.join(statuses))
                return
        raise RuntimeError('component suppression failed: ' + '; '.join(statuses) + ' (swSuppressionError_e: 0 bad component, '
                           '1 bad state, 2 ok, 3 change failed)')

    def component_state(self, component, state):
        self.doc.ClearSelection2(True)
        if 'grounded' in state:
            assembly = api_interface(self.doc, 'AssemblyDoc')
            check(component.Select4(False, None, False), 'component selection failed')
            if state['grounded']:
                assembly.FixComponent()
            else:
                assembly.UnfixComponent()
        if 'flexible' in state:
            self.set_solving(component, bool(state['flexible']))
        if 'visible' in state:
            component.Visible = 1 if state['visible'] else 0
        if 'suppressed' in state:
            # swComponentSuppressed=0, swComponentFullyResolved=2. The return is a
            # swSuppressionError_e whose success value is swSuppressionChangeOk=2
            # (0 is swSuppressionBadComponent); round 3 treated 2 as a failure.
            status = component.SetSuppression2(0 if state['suppressed'] else 2)
            if status != swSuppressionChangeOk:
                raise RuntimeError('component suppression failed: SetSuppression2(%d) returned %s (swSuppressionError_e: '
                                   '0 bad component, 1 bad state, 3 change failed)' % (0 if state['suppressed'] else 2, status))

    def apply(self, op):
        global api_inputs, call_inputs
        api_inputs = json.dumps(op, sort_keys=True)
        call_inputs = ''
        doc, fm = self.doc, self.doc.FeatureManager
        kind = op['kind']
        if kind == 'assembly':
            feature = self.assembly(op)
        elif kind == 'drawing':
            feature = self.drawing(op)
        elif kind == 'sketch':
            feature = self.sketch(op)
        else:
            doc.ClearSelection2(True)
            if kind in ('extrude', 'revolve'):
                profile = self.reference(op.get('profile', 'last'))
                check(profile.Select2(False, 0), 'profile selection failed')
            if kind == 'extrude':
                depth = float(op.get('distance', 1))*MM
                end = 1 if op.get('extent') == 'through_all' else (6 if op.get('direction') == 'sym' else 0)
                reverse = op.get('direction') == '-'
                if operation(op) == 'cut':
                    feature = fm.FeatureCut4(True, False, reverse, end, 0, depth, depth,
                        False, False, False, False, 0.0, 0.0, False, False, False, False,
                        False, True, True, True, True, False, 0, 0.0, False, False)
                else:
                    feature = fm.FeatureExtrusion3(True, False, reverse, end, 0, depth, depth,
                        False, False, False, False, 0.0, 0.0, False, False, False, False,
                        operation(op) != 'new', True, True, 0, 0.0, False)
            elif kind == 'revolve':
                # A separate reference axis avoids reopening the profile sketch and
                # relying on a sketch-segment dispatch surviving sketch closure.
                revolution_axis = self.world_axis(op.get('axis', 'Z'))
                doc.ClearSelection2(True)
                check(profile.Select2(False, 0), 'revolve profile selection failed')
                check(revolution_axis.Select2(True, 16), 'revolve axis selection failed')
                feature = fm.FeatureRevolve2(True, True, False, operation(op) == 'cut', False,
                    False, 0, 0, math.radians(op.get('angle', 360)), 0.0, False, False,
                    0.0, 0.0, 0, 0.0, 0.0, operation(op) != 'new', True, True)
            elif kind == 'hole':
                face = resolve(doc, op['on_face'])
                normal = axis(op['on_face']['face']['normal'])
                points = op['at'] if isinstance(op['at'][0], (list, tuple)) else [op['at']]
                for i, point in enumerate(points):
                    p = xyz(point)
                    if math.dist(face.GetClosestPointOn(*p)[:3], p) > TOL:
                        raise RuntimeError('hole position is not on selected support face')
                    origin = [p[j] + normal[j]*1e-6 for j in range(3)]
                    check(doc.Extension.SelectByRay(*origin, *[-v for v in normal], TOL, 2, i > 0, 0, 0), 'hole position selection failed')
                feature = fm.HoleWizard5(*hole_arguments(op))
            elif kind in ('pattern_rect', 'pattern_circ'):
                seed = self.reference(op['feature'])
                directions = [op[k] for k in ('dir1', 'dir2') if k in op] if kind == 'pattern_rect' else [op]
                axes = [self.world_axis(d['axis']) for d in directions]
                doc.ClearSelection2(True)
                for i, a in enumerate(axes):
                    check(a.Select2(i > 0, i+1), 'pattern axis selection failed')
                check(seed.Select2(True, 4), 'pattern seed selection failed')
                if kind == 'pattern_rect':
                    a = op['dir1']; b = op.get('dir2', {'count': 1, 'spacing': 0})
                    feature = fm.FeatureLinearPattern3(a['count'], a['spacing']*MM, b['count'], b['spacing']*MM,
                        False, False, '', '', False, False)
                else:
                    feature = fm.FeatureCircularPattern4(op['count'], math.radians(op.get('angle', 360)),
                        False, '', False, True, False)
            elif kind == 'fillet_variable':
                edge = resolve(doc, op['edge'])
                radii = endpoint_radii(edge, op)
                if probe_candidate in VARIABLE_FILLET_CANDIDATES:
                    feature = self.variable_fillet_candidate(probe_candidate, edge, radii, op)
                else:
                    if variable_fillet_dead:
                        raise RuntimeError('variable fillet cannot be built on this SolidWorks revision (the routes were tried for the first variable fillet '
                                           'of this run and are not repeated): ' + variable_fillet_dead)
                    select(doc, edge, False, 1)
                    options = 1 | 32 | (4 if op.get('transition') == 'straight' else 0)
                    feature = fm.FeatureFillet3(options, 0, 0, 0, 1, 0, 0, radii, None, None, None, None, None, None)
                    if feature is None:
                        feature = self.variable_fillet_documented(edge, radii, op)
                    if feature is None:
                        feature = self.variable_fillet_featuredata(edge, radii, op)
            elif kind == 'app_specific':
                params = op['params']
                if op['op'] == 'parameter':
                    # A global variable: IEquationMgr.Add2 of '"name" = <value>mm'.
                    self.add_equation('"%s" = %smm' % (params['name'], repr(float(params['value']))))
                    self.parameters[params['name']] = float(params['value'])
                    feature = self.last or doc
                elif op['op'] == 'sketch3d':
                    feature = self.sketch(dict(params, three_d=True))
                    # Container names are references used by subsequent features.
                    self.refs[params['name']] = feature
                elif op['op'] == 'helix_spiral':
                    feature = self.helix_spiral(params)
                elif op['op'] == 'plane_normal_to_curve':
                    feature = self.plane_normal_to_curve(params)
                elif op['op'] == 'configuration':
                    feature = self.configuration(params)
                elif op['op'] == 'display_state':
                    feature = self.display_state(params)
                elif op['op'] == 'work_plane':
                    feature = self.reference_plane(dict(base=params['plane'], offset=params.get('offset', 0)))
                elif op['op'] == 'appearance':
                    target = params.get('target', 'part')
                    if target == 'part':
                        target = api_interface(doc, 'PartDoc')
                    elif 'component' in target:
                        target = self.components[target['component']]
                    else:
                        target = resolve(doc, target)
                    rgb = {'red':(1,0,0), 'green':(0,1,0), 'blue':(0,0,1)}[params['color']]
                    target.MaterialPropertyValues = double_array((*rgb, .3, .8, .3, .3, 0, 0))
                    doc.GraphicsRedraw2()
                    feature = self.last or doc
                elif op['op'] == 'mirror':
                    plane = self.reference_plane(params['plane'])
                    doc.ClearSelection2(True)
                    check(plane.Select2(False, 2), 'mirror plane selection failed')
                    for name in params['features']:
                        check(self.reference(name).Select2(True, 1), 'mirror seed selection failed')
                    feature = fm.InsertMirrorFeature(False, False, False, False)
            elif kind == 'fillet':
                for i, edge in enumerate(op['edges']):
                    select(doc, resolve(doc, edge), i > 0, 1)
                feature = fm.FeatureFillet3(195, op['r']*MM, 0, 0, 0, 0, 0, None, None, None, None, None, None, None)
            elif kind == 'sheetmetal':
                feature = self.sheetmetal(op)
            elif kind == 'chamfer' and op.get('ref_face'):
                feature = self.chamfer_reference_face(op)
            elif kind == 'chamfer':
                select(doc, resolve(doc, op['edge']))
                if op.get('mode') == 'two_distances':
                    record_mitigation('chamfer-dd-both-slots')
                feature = fm.InsertFeatureChamfer(*chamfer_arguments(op))
            elif kind == 'shell':
                for i, face in enumerate(op.get('remove_faces', [])):
                    select(doc, resolve(doc, face), i > 0, 1)
                doc.InsertFeatureShell(op['thickness']*MM, op.get('direction') == 'outside')
                feature = newest_feature(doc)
                if feature is None or feature.GetTypeName2() != 'Shell':
                    raise RuntimeError('shell API created no shell feature')
            elif kind == 'loft':
                for i, name in enumerate(op['profiles']):
                    check(self.reference(name).Select2(i > 0, 1), 'loft profile selection failed')
                feature = fm.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1,
                    True, True, False, 0, 0, 0, True, True, True, 0)
            elif kind == 'sweep':
                curve_path = op['path'] in self.curves
                is_probe, _base, modifiers = plane_probe(probe_candidate)
                modifiers = modifiers if (is_probe and curve_path) else frozenset()
                if 'circular-profile' not in modifiers:
                    check(self.reference(op['profile']).Select2(False, 1), 'sweep profile selection failed')
                if curve_path:
                    # Round 9: a helix path is a reference curve; confirm it by the selection count (REFERENCECURVES by name).
                    self.select_sweep_path(self.reference(op['path']))
                else:
                    check(self.reference(op['path']).Select2(True, 4), 'sweep path selection failed')
                if 'circular-profile' in modifiers:
                    # Round 13: the tube without a profile sketch or plane: InsertProtrusionSwept4 with CircularProfile True on the path alone.
                    diameter = check(2 * self.circle_radius or None, 'the profile circle radius is unknown')
                    feature = fm.InsertProtrusionSwept4(False, False, 0, False, False, 0, 0, False, 0.0, 0.0, 0, 0, True, True, True, 0.0, True,
                                                        True, diameter, 0)
                elif 'featuredata' in modifiers:
                    # Round 13: the feature-data route, CreateDefinition(swFmSweep) with the profile (mark 1) and the path (mark 4) selected.
                    data = check(fm.CreateDefinition(swFmSweep), 'CreateDefinition(swFmSweep) returned nothing')
                    data.TwistControlType = 0
                    data.Merge = True
                    data.FeatureScope = True
                    data.AutoSelect = True
                    data.MergeSmoothFaces = True
                    feature = fm.CreateFeature(data)
                else:
                    # Documented legacy signature, supported by SolidWorks 2018+.
                    feature = fm.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0,
                        False, 0.0, 0.0, 0, 0, True, True, True, 0.0, True)
                if curve_path and feature is not None and is_probe:
                    self.end_faces()
                    self.probe_note = self.diagnostics_note()
            else:
                raise NotScripted(kind)
            if feature is None and kind == 'fillet_variable':
                # Both the original and the documented-shape call returned nothing.
                raise RuntimeError(kind + ' API returned no feature' + selection_summary(doc) + '; ' + call_inputs)
            if feature is None and kind in ('fillet', 'chamfer'):
                raise RuntimeError(kind + ' API returned no feature' + selection_summary(doc))
        check(feature, kind + ' API returned no feature')
        if kind == 'extrude' and op.get('distance_expression'):
            display = check(feature.GetFirstDisplayDimension(), 'the extrude has no depth dimension to drive')
            self.drive(check(display.GetDimension2(0), 'depth dimension unavailable'), op['distance_expression'], 'extrude depth')
        self.last = feature
        self.refs[op.get('name', op.get('id', str(self.index)))] = feature
        self.index += 1
        doc.ClearSelection2(True)
        return feature


def property_manager(doc, config):
    # CustomPropertyManager is an indexed PROPERTYGET, not a METHOD.
    from win32com.client import Dispatch
    extension = doc.Extension
    dispatch = extension._oleobj_.GetIDsOfNames('CustomPropertyManager')
    return Dispatch(extension._oleobj_.Invoke(dispatch, 0, 2, True, config))


def privacy(doc):
    # swSummInfoField_e: title=0, subject=1, author=2, keywords=3, comment=4, savedby=5. The neutral name "Fixture Builder" goes into author
    # and (when SolidWorks lets it be written) saved-by; keywords and comment are blank. SolidWorks stamps the saving user again at SaveAs
    # (summary_readback after the save logs what it left). Indexed COM property puts are not Python item assignments on late binding.
    for field, value in ((2, NEUTRAL_VALUE), (3, ''), (4, '')):
        doc._oleobj_.Invoke(doc._oleobj_.GetIDsOfNames('SummaryInfo'), 0, 4, 0, field, value)
    try:
        doc._oleobj_.Invoke(doc._oleobj_.GetIDsOfNames('SummaryInfo'), 0, 4, 0, 5, NEUTRAL_VALUE)
    except Exception:
        pass            # saved-by is documented as read-only in the SolidWorks API examples; a refusal is not an error
    for config in [''] + list(doc.GetConfigurationNames() or ()):
        manager = property_manager(doc, config)
        for name in ('Author', 'Company', 'DrawnBy', 'CheckedBy'):
            # Delete then add ensures an inherited/resolved value is not retained.
            manager.Delete2(name)
            if manager.Add3(name, 30, '', 2) != 0:
                raise RuntimeError('custom property blanking failed: ' + name)


def save(doc, path):
    # Late-bound pywin32 needs explicit by-reference long output arguments.
    import pythoncom
    from win32com.client import VARIANT
    errors = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
    warnings = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
    success = doc.Extension.SaveAs(str(path), 0, 1, None, errors, warnings)
    if errors.value:
        raise RuntimeError('SolidWorks SaveAs error %s' % errors.value)
    check(success, 'SaveAs returned false')
    export_guard(path)
    summary_readback(doc)


def export_guard(path):
    """Right after SolidWorks writes a DXF or a PDF the builder made: a DXF is text and is scrubbed like one; a PDF is scanned for the names
    (never rewritten). A PDF with a name in it, or either file that cannot be read, is deleted and the row fails. The .sld* files are
    compressed and are not scanned (the stamp in them is documented); a STEP file has its own guard."""
    path = pathlib.Path(path)
    suffix = path.suffix.lower()
    if suffix not in ('.dxf', '.pdf') or not path.is_file():
        return
    problem = ''
    try:
        if suffix == '.dxf':
            text, encoding = sweep_read(path)
            cleaned = scrub_text(text)
            if cleaned != text:
                sweep_write(path, cleaned, encoding)
        elif sweep_scan(path):
            problem = 'carried a personal name'
    except SweepTooLarge:
        problem = TOO_LARGE
    except Exception:
        problem = 'could not be checked'
    if problem:
        if not sweep_try(sweep_delete, path):
            sweep_try(sweep_truncate, path)
        raise RuntimeError('privacy: %s %s' % (suffix[1:], problem))


def safe_error(exc):
    # Template diagnostics intentionally include the paths the operator must fix.
    if isinstance(exc, TemplateError):
        return scrub_text(str(exc))
    # Other COM errors can contain unrelated personal paths.
    # The privacy scrub runs FIRST: it knows where a personal path ends (a folder name can hold spaces: "Jane Smith\\OneDrive - Acme"), the generic
    # strip below only stops at a space.
    text = scrub_text(str(exc))
    # A drive path (to the end of the line or a quote, over the scrub's <user> and <path> marks too), a UNC path, or a "/" that begins a word ("mid/pair/block", an
    # instance path in a placement report, is not one).
    text = re.sub(r'[A-Za-z]:[\\/][^"\'\r\n]*', '<path>', text)
    text = re.sub(r'\\\\[^\s\"\']+', '<path>', text)
    text = re.sub(r'(^|[\s\"\'(\[=,;:])/[^\s\"\']+', r'\1<path>', text)
    return scrub_text(text)


def write_results(folder, results):
    # Replace only after the complete new JSON has been written.
    pending = folder / 'results.json.tmp'
    pending.write_text(dump_json(results, indent=2), encoding='utf-8')
    pending.replace(folder / 'results.json')


def log_error(folder, exc):
    number = getattr(exc, 'hresult', getattr(exc, 'errno', 0)) or 0
    frames = []
    trace = exc.__traceback__
    while trace is not None:
        frames.append(trace.tb_lineno)
        trace = trace.tb_next
    entry = dict(time=time.strftime('%Y-%m-%dT%H:%M:%S%z'), builder=BUILDER_VERSION, recipe=current_identity,
                 step=step, Erl=frames[-1] if frames else 0,
                 **{'Err.Number': number, 'Err.Description': scrub_text(safe_error(exc))})
    with (folder / 'FixtureBuilder.log').open('a', encoding='utf-8') as stream:
        stream.write(dump_json(entry) + '\n')


def release_documents(app, folder, row, results, doc, old_feature_errors, early, builder):
    """Close, unsaved, every document a recipe attempt left open; a close that fails turns the row into a failure."""
    def failed(exc):
        log_error(folder, exc)
        row.update(status='failed', error=diagnostic_error(exc), files=[])
        write_results(folder, results)
    if doc is not None:
        try:
            try:
                if old_feature_errors is not None:
                    doc.ShowFeatureErrorDialog = old_feature_errors
            finally:
                app.CloseDoc(doc.GetTitle())
        except Exception as exc:
            failed(exc)
    for title in list(early) + list(builder.loaded if builder is not None else ()):
        try:
            app.CloseDoc(title)
        except Exception as exc:
            failed(exc)


class UserCancelled(RuntimeError):
    """Cancel at the up-front notice: nothing is built."""


notices = []


class PersonalPathError(RuntimeError):
    """The output folder or a template would put a personal path inside every assembly and drawing; nothing is built."""


USERS_EXEMPT = ('public', 'default', 'all users', 'shared')      # exactly these folders under Users; 'Public.x' is not one of them
COMMON_NAMES = ('admin', 'user', 'users', 'owner', 'public', 'default', 'test', 'cad', 'work', 'data', 'home', 'the', 'and', 'pro', 'dev', 'lab', 'app',
                'sys', 'doc', 'docs', 'temp', 'office', 'pc', 'laptop', 'desktop')
NEUTRAL_VALUE = 'Fixture Builder'
USER_NAME_NOTICE = ('SolidWorks writes your Windows user name into each file it saves. These files stay private unless you choose CC0; '
                    'to avoid this, run SolidWorks under a neutral Windows account.')


def environment_value(name):
    """The one place the twin reads the environment (the VBA reads it with WScript.Shell); tests replace it. MYDOCUMENTS is the (possibly
    redirected) Documents folder, which has no environment variable."""
    value = os.environ.get(name, '').strip()
    if name == 'MYDOCUMENTS' and not value and sys.platform == 'win32':
        try:
            import ctypes
            buffer = ctypes.create_unicode_buffer(1024)
            ctypes.windll.shell32.SHGetFolderPathW(None, 5, None, 0, buffer)
            value = buffer.value.strip()
        except Exception:
            value = ''
    return value


def _backslashes(text):
    return str(text).strip().replace('/', '\\').lower().rstrip('\\')


def name_inside_components(user):
    """A word-matched name: 3 or more characters and not a common word. It is matched wherever the characters on both sides are not ASCII
    letters or digits (the start of the text, a tab, a quote, a length byte, "-", "_" ...); any other name (and a shorter one) only as a whole
    path segment. This holds for the user name, the profile folder's own name and the computer, domain and logon-server names."""
    return len(user) >= 3 and user not in COMMON_NAMES


_NOT_ALNUM_BEFORE = r'(?<![A-Za-z0-9])'
_NOT_ALNUM_AFTER = r'(?![A-Za-z0-9])'


def word_in(text, needle):
    return re.search(_NOT_ALNUM_BEFORE + re.escape(needle) + _NOT_ALNUM_AFTER, text, flags=re.IGNORECASE) is not None


def segment_matches(part, needle):
    """A path segment is the needle, or (a word-matched needle) holds it with no letter or digit next to it."""
    return bool(needle) and (part == needle or (name_inside_components(needle) and word_in(part, needle)))


def leaf_of(normal):
    return normal.rsplit('\\', 1)[-1]


def identity_names():
    """The Windows user name and the profile folder's own name (jsmith.ACME is often not the user name)."""
    return [n for n in (environment_value('USERNAME'), leaf_of(_backslashes(environment_value('USERPROFILE')))) if n]


def identity_machines():
    return [m for m in (environment_value('COMPUTERNAME'), environment_value('USERDOMAIN'), environment_value('LOGONSERVER').replace('\\', '')) if m]


def identity_roots():
    return [environment_value(n) for n in ('OneDrive', 'OneDriveCommercial', 'OneDriveConsumer', 'MYDOCUMENTS') if environment_value(n)]


def default_output_root():
    public = environment_value('PUBLIC').replace('/', '\\').rstrip('\\')
    return public + '\\Documents\\FixtureBuilder' if public else 'C:\\FixtureBuilder'


def personal_path_refusal(what, why):
    return ('The ' + what + ' was refused because ' + why + '. '
            "SolidWorks stores this path inside every assembly and drawing it saves, so the files you send would show it. "
            'Choose a neutral one instead, for example ' + default_output_root() + ' for the output folder. Nothing was built.')


def under_root(p, root):
    return bool(root) and (p == root or p.startswith(root + '\\'))


def personal_why(path, identity=True):
    """Why a path is personal, or ''. Same rules and order as PersonalWhy in the VBA. With identity False (the default output root, the one folder
    the builder names itself) only the UNC and the Users\\<name> rules apply: a user called Documents, Public or FixtureBuilder is not locked out
    of the folder the builder chose."""
    p = _backslashes(path)
    profile = _backslashes(environment_value('USERPROFILE'))
    parts = p.split('\\')
    if not identity:
        return personal_why_folder(p, parts) or personal_why_drive(path)
    if under_root(p, profile):
        return 'it is inside your user profile folder'
    if any(under_root(p, _backslashes(root)) for root in identity_roots() if root != environment_value('USERPROFILE')):
        return 'it is inside your OneDrive or redirected Documents folder'
    for name in (environment_value('USERNAME').lower(), leaf_of(profile)):
        if name and any(segment_matches(part, name) for part in parts):
            return 'a folder in its path contains your Windows user name'
    for machine in identity_machines():
        machine = machine.lower()
        if any(segment_matches(part, machine) for part in parts):
            return 'a folder in its path is named after this computer, its domain or its logon server'
    if any('onedrive' in part for part in parts):
        return 'a folder in its path is a OneDrive folder'
    return personal_why_folder(p, parts) or personal_why_drive(path)


def personal_why_folder(p, parts):
    """The folder rules that name nobody: a UNC share, a Users\\<name> folder that is not Public."""
    if p.startswith('\\\\'):
        return 'it is on a network share (a \\\\server\\share path)'
    if any(part == 'users' and following and following not in USERS_EXEMPT for part, following in zip(parts, parts[1:])):
        return 'it is inside the personal folder of a Windows user (a Users\\<name> folder)'
    return ''


def drive_path_required():
    """The twin runs on Windows, where every folder is a drive path; the tests on another system force this on to check the rule."""
    return os.name == 'nt'


def personal_why_drive(path):
    """The last rule, for every folder: it must be a full path with a drive letter. "FixtureOut", "..\\x" and "%USERPROFILE%\\x" (which is not
    expanded) resolve against SolidWorks' own current folder, which may be under the profile."""
    if drive_path_required() and not re.match(r'[A-Za-z]:[\\/]', str(path).strip()):
        return 'the folder must be a full path starting with a drive letter'
    return ''


def personal_path_reason(path):
    """'' when the output folder is neutral, else the refusal text (which never repeats the folder). The default root is checked by the folder
    rules only (see personal_why)."""
    why = personal_why(path, _backslashes(path) != _backslashes(default_output_root()))
    return personal_path_refusal('output folder', why) if why else ''


def personal_template_reason(kind, path):
    why = personal_why(path)
    if not why:
        return ''
    return ('The ' + kind + ' template SolidWorks would use was refused because ' + why + '. '
            'A SolidWorks drawing stores the path of its sheet format and template, so the files you send would show it. '
            'In SolidWorks, under Tools > Options > Default Templates, choose a ' + kind + ' template in a neutral folder '
            '(for example the SolidWorks install folder or C:\\ProgramData). Nothing was built.')


_TAIL_END = r'(?=[.,;)]*(?:["\'\r\n<>|]|$))'
_USERS_HEAD = (r'(?i)([\\/]Users[\\/]+)(?!(?:public|default|all users|shared)(?:[\\/"\'\r\n<>|]|$))'
               r'[^\\/"\'\r\n<>|:*?]+?')
_TAIL = r'(?:[^"\'\r\n<>|\\]|\\\\|\\(?!["\']))*'      # to the end of the line or a quote; a backslash-escaped quote (JSON) ends it too
_SEP = r'(?:\\\\|[\\/](?!["\']))+'      # a run of separators; a backslash that escapes a quote (JSON) is not one, a doubled one is a pair
_USERS_TAIL = re.compile(_USERS_HEAD + '(' + _SEP + ')' + _TAIL)
_USERS_FOLDER = re.compile(_USERS_HEAD + _TAIL_END)
_UNC_SHARE = re.compile(r'(^|[^\\/\w:])(?:\\\\|//){1,2}[^\\/\s"\'<>|:*?]+' + _SEP + _TAIL)


def root_pattern(root):
    """A folder path as a pattern that also matches its doubled-backslash (JSON) and forward-slash forms."""
    return re.escape(root).replace('\\\\', r'[\\/]+')


def scrub_needle(result, needle, replacement):
    if name_inside_components(needle.lower()):
        return re.sub(r'(?i)(^|[^A-Za-z0-9])' + re.escape(needle) + r'(?=[^A-Za-z0-9]|$)', r'\1' + replacement, result)
    return re.sub(r'(?i)([\\/])' + re.escape(needle) + r'(?=[.,;)]*(?:[\\/\s"\'<>|:*?]|$))', r'\1' + replacement, result)


def scrub_text(text):
    """Same as PrivacyScrub in the VBA. In order: after a \\Users\\<x> head (Public, Default, All Users and Shared exactly are exempt) everything
    to the end of the line, a quote or one of < > | becomes <user>\\<path> (spaces and parentheses included); so do the profile, OneDrive and
    Documents folders; the Windows user name and the profile folder's own name become <user> (longest first), the computer, domain and
    logon-server names <host>, each as a word (3+ characters, not a common word: no letter or digit next to it) or else as a whole folder
    name; a \\\\server\\share head and everything after it on the line becomes <share>."""
    result = str(text)
    result = _USERS_TAIL.sub(r'\1<user>\2<path>', result)
    result = _USERS_FOLDER.sub(r'\1<user>', result)
    for root in identity_roots() + ([environment_value('USERPROFILE')] if environment_value('USERPROFILE') else []):
        pattern = root_pattern(root)
        result = re.sub(pattern + '(' + _SEP + ')' + _TAIL, r'<user>\1<path>', result, flags=re.IGNORECASE)
        result = re.sub(pattern, '<user>', result, flags=re.IGNORECASE)
    for user in sorted(identity_names(), key=len, reverse=True):          # the longer first: jsmith.ACME before jsmith
        result = scrub_needle(result, user, '<user>')
    for machine in identity_machines():
        result = scrub_needle(result, machine, '<host>')
    return _UNC_SHARE.sub(r'\1<share>', result)


def scrub_value(value):
    """Every string in a value (dict, list or text) through scrub_text: scrubbed BEFORE it is JSON, never after (the scrub then cannot eat a
    JSON escape and leave a file that does not parse)."""
    if isinstance(value, str):
        return scrub_text(value)
    if isinstance(value, dict):
        return {key: scrub_value(item) for key, item in value.items()}
    if isinstance(value, (list, tuple)):
        return [scrub_value(item) for item in value]
    return value


def dump_json(value, **options):
    """JSON text with every string scrubbed first, and non-ASCII kept as it is (a non-Latin user name stays matchable by the sweep)."""
    return json.dumps(scrub_value(value), ensure_ascii=False, **options)


def scrubbed_traceback(exc):
    import traceback
    return scrub_text(''.join(traceback.format_exception(type(exc), exc, exc.__traceback__)))


TEXT_SUFFIXES = ('.log', '.json', '.txt', '.csv', '.tsv', '.xml', '.html', '.htm', '.md', '.ini', '.cfg', '.yaml', '.yml', '.dxf')   # a DXF is text
BUILDER_SUFFIXES = ('.sldprt', '.sldasm', '.slddrw', '.step', '.pdf', '.dxf', '.zip')
TEMPORARY_SUFFIXES = ('.tmp', '.temp', '.partial')


SWEEP_CAP = 4 * 1024 * 1024


class SweepTooLarge(ValueError):
    """A file over the 4 MB cap: it cannot be checked, which is not the same as a name being in it."""


TOO_LARGE = 'too large to check (over 4 MB)'
sweep_failed = []                # a folder the sweep could not list: nothing is zipped
ansi_skipped = []                # names with characters the ANSI codepage cannot hold: only their UTF-8 and UTF-16 forms are searched


def ansi_codepage():
    return 'mbcs' if sys.platform == 'win32' else 'cp1252'


def sweep_decode(data):
    """(text, encoding) from a file's bytes: UTF-16 or UTF-8 with a byte-order mark, UTF-8 without one, else the ANSI codepage (the VBA log
    is written in it). A file over the cap, NUL bytes without a UTF-16 mark, or a decode error raises: the sweep counts that as a hit."""
    if len(data) > SWEEP_CAP:
        raise SweepTooLarge('over the sweep size cap')
    if data[:2] == b'\xff\xfe':
        return data[2:].decode('utf-16-le'), 'utf-16-le-bom'
    if data[:2] == b'\xfe\xff':
        return data[2:].decode('utf-16-be'), 'utf-16-be-bom'
    if data[:3] == b'\xef\xbb\xbf':
        return data[3:].decode('utf-8'), 'utf-8-bom'
    if b'\x00' in data:
        raise ValueError('NUL bytes without a UTF-16 byte-order mark')
    try:
        return data.decode('utf-8'), 'utf-8'
    except UnicodeDecodeError:
        return data.decode(ansi_codepage()), 'ansi'


def sweep_encode(text, encoding):
    """The text back in the encoding it was read in."""
    return {'utf-16-le-bom': lambda: b'\xff\xfe' + text.encode('utf-16-le'), 'utf-16-be-bom': lambda: b'\xfe\xff' + text.encode('utf-16-be'),
            'utf-8-bom': lambda: b'\xef\xbb\xbf' + text.encode('utf-8'), 'utf-8': lambda: text.encode('utf-8'),
            'ansi': lambda: text.encode(ansi_codepage())}[encoding]()


def sweep_read(path):
    return sweep_decode(pathlib.Path(path).read_bytes())


def sweep_write(path, text, encoding):
    pathlib.Path(path).write_bytes(sweep_encode(text, encoding))


def sweep_truncate(path):
    pathlib.Path(path).write_bytes(b'')


def sweep_delete(path):
    pathlib.Path(path).unlink()


def sweep_try(action, *args, tries=3):
    """True when the action worked within a few tries."""
    for _ in range(tries):
        try:
            action(*args)
            return True
        except Exception:
            continue
    return False


def needle_words():
    return [w for w in identity_names() + identity_machines() if w]


def needle_patterns(word):
    """Byte patterns for a needle in UTF-8, UTF-16-LE and the ANSI codepage. A word-matched needle (3+ characters, not a common word) needs no
    ASCII letter or digit next to it; any other needs a path separator on both sides."""
    patterns = []
    # The word as written, lower-cased and upper-cased (a non-Latin name in another case; re.IGNORECASE on bytes folds ASCII only). The length
    # and common-word rule is applied to the decoded name, never to its encoded bytes.
    decoded_word = name_inside_components(word.lower())
    for form, encoding in ((f, e) for f in dict.fromkeys((word, word.lower(), word.upper())) for e in ('utf-8', 'utf-16-le', ansi_codepage())):
        try:
            raw = form.encode(encoding)
        except (UnicodeEncodeError, LookupError):
            if encoding == ansi_codepage() and word not in ansi_skipped:
                ansi_skipped.append(word)        # the codepage cannot hold it: privacy_sweep says so, UTF-8 and UTF-16 still search
            continue
        wide = encoding == 'utf-16-le'
        if decoded_word:
            before = rb'(?<![A-Za-z0-9]\x00)' if wide else rb'(?<![A-Za-z0-9])'
            after = rb'(?![A-Za-z0-9]\x00)' if wide else rb'(?![A-Za-z0-9])'
        else:
            separator = rb'(?:\\\x00|/\x00)' if wide else rb'[\\/]'
            before, after = separator, b'(?=' + separator + b')'
        patterns.append(re.compile(before + re.escape(raw) + after, re.IGNORECASE))
    return patterns


def sweep_scan(path):
    """True when a needle is in the file's bytes (UTF-8, UTF-16-LE or ANSI). A file over the cap or one that cannot be read raises."""
    data = pathlib.Path(path).read_bytes()
    if len(data) > SWEEP_CAP:
        raise SweepTooLarge('over the sweep size cap')
    return any(pattern.search(data) for word in needle_words() for pattern in needle_patterns(word))


def sweep_file(path, expected=None):
    """Scrub one file. Returns the note to log (a file that had to be truncated or removed), else ''. Never raises. A text-like file is
    scrubbed in its own encoding; a file that is not text and is not one of the builder's own outputs (named in results.json, or, when no
    list is given, with a builder extension) is scanned for the needles in its bytes and deleted on a hit, a cap or an error."""
    name = pathlib.Path(path).name
    suffix = pathlib.Path(path).suffix.lower()
    try:
        if name.startswith('~$') or suffix in TEMPORARY_SUFFIXES:
            if sweep_try(sweep_delete, path) or not pathlib.Path(path).exists():
                return ''
            if sweep_try(sweep_truncate, path):
                return 'privacy sweep: %s truncated (could not be removed)' % name
            return 'privacy sweep: %s could not be removed' % name
        if suffix not in TEXT_SUFFIXES:
            # The builder's own file, by name without regard to case (SolidWorks writes .SLDPRT where the row says .sldprt). A PDF of its own is
            # still scanned (never rewritten); the .sld* files are compressed and are not.
            own = name.lower() in {n.lower() for n in expected} if expected is not None else suffix in BUILDER_SUFFIXES
            if own and suffix != '.pdf':
                return ''
            try:
                hit = sweep_scan(path)
                why = 'stray file, name found'
            except SweepTooLarge:
                hit, why = True, 'stray file, ' + TOO_LARGE
            except Exception:
                hit, why = True, 'stray file, unreadable'
            if not hit:
                return ''
            if sweep_try(sweep_delete, path):
                return 'privacy sweep: %s removed (%s)' % (name, why)
            if sweep_try(sweep_truncate, path):
                return 'privacy sweep: %s truncated (%s)' % (name, why)
            return 'privacy sweep: %s could not be cleaned or removed' % name
        reasons = []
        def clean():
            try:
                text, encoding = sweep_read(path)
            except SweepTooLarge:
                reasons.append(TOO_LARGE)
                raise
            cleaned = scrub_text(text)
            if cleaned != text:
                sweep_write(path, cleaned, encoding)
        if sweep_try(clean):
            return ''
        reason = TOO_LARGE if reasons else 'unreadable'
        emptied_files.append(name)           # the zip will not hold what this file held: the finish message says so
        if sweep_try(sweep_truncate, path):
            return 'privacy sweep: %s truncated (%s)' % (name, reason)
        if sweep_try(sweep_delete, path):
            return 'privacy sweep: %s removed (%s)' % (name, reason)
        return 'privacy sweep: %s could not be cleaned or removed' % name
    except Exception:
        return 'privacy sweep: %s could not be cleaned or removed' % name


run_folder = []
swept = []
run_results = []
emptied_files = []


def sweep_expected(results):
    """The files the builder itself made in this run: results.json, the log, and every file a row lists."""
    return {'results.json', 'FixtureBuilder.log'} | {name for row in results for name in row.get('files', [])}


def final_sweep():
    """On every exit of a run (done, an error, a crash part way): the output folder is swept once. The sweep before the zip counts as that
    once; a run that stopped before it is swept here, so a crash leaves no unswept text file. Never raises."""
    try:
        if run_folder and not swept:
            swept.append(True)
            for note in privacy_sweep(run_folder[0], sweep_expected(run_results[0]) if run_results else None):
                log_line(run_folder[0], 'summary', note)
    except Exception:
        pass


def privacy_sweep(folder, expected=None):
    """Before the zip: EVERY file in the output folder, listed or not. Text files are scrubbed; a file that cannot be read or written is
    truncated, then removed; lock files and temporary files are deleted. Always finishes the list. Returns the notes."""
    notes = []
    failures = []
    try:
        paths = sweep_list(folder, failures)
    except Exception as exc:
        paths = []
        failures.append(exc)
    for failure in failures:
        # ANY error listing a folder: noted, the rest is still swept, and no zip is made (fail closed).
        sweep_failed.append(True)
        notes.append('privacy sweep: could not list ' + scrub_text(pathlib.Path(str(getattr(failure, 'filename', None) or folder)).name))
    for path in paths:
        note = sweep_file(path, expected)
        if note:
            notes.append(note)
    if ansi_skipped:
        notes.append('privacy sweep: ansi form not applicable (a name has characters the ANSI codepage cannot hold); UTF-8 and UTF-16 searched')
        ansi_skipped.clear()
    return notes


def sweep_list(folder, failures):
    """Every file under the folder. A folder that cannot be listed (access denied, a path too long) goes into failures; the rest is listed."""
    found = []
    for root, _, names in os.walk(folder, onerror=failures.append):
        found.extend(pathlib.Path(root) / name for name in names)
    if not pathlib.Path(folder).is_dir():
        failures.append(FileNotFoundError(2, 'not a folder', str(folder)))
    return sorted(found)


def ask_ok_cancel(text):
    """The up-front notice: OK or Cancel. No window for an unattended run (FIXTURE_UNATTENDED=1 or no console)."""
    if unattended():
        return None
    import ctypes
    return ctypes.windll.user32.MessageBoxW(0, text, 'SolidWorks fixtures', 0x41) == 1


def confirm_user_name_notice():
    """Once per run. Returns (go, note): note says whether it was shown and the answer; Cancel means nothing is built."""
    answer = ask_ok_cancel(USER_NAME_NOTICE)
    if answer is None:
        return True, 'user name notice: not shown (unattended run)'
    return bool(answer), 'user name notice: shown, answer ' + ('OK' if answer else 'Cancel')


def check_templates(app):
    """A template under a personal path is refused before anything is built (a drawing keeps its template path)."""
    for kind in ('part', 'assembly', 'drawing'):
        try:
            path = resolve_template(app, kind)
        except Exception:
            continue                # a template that cannot be found is reported by the recipe that needs it, as before
        reason = personal_template_reason(kind, path)
        if reason:
            raise PersonalPathError(reason)


STEP_ENTITY = re.compile(r'FILE_NAME\s*\((.*?)\)\s*;', re.S)
STEP_STRING = re.compile(r"'((?:[^']|'')*)'")
STEP_CAP = 50 * 1024 * 1024


def step_args(body):
    """The top-level arguments of a STEP entity (commas inside quotes or parentheses do not split)."""
    args, current, depth, quoted, i = [], [], 0, False, 0
    while i < len(body):
        ch = body[i]
        if quoted:
            current.append(ch)
            if ch == "'":
                if body[i + 1:i + 2] == "'":
                    current.append("'")
                    i += 1
                else:
                    quoted = False
        elif ch == "'":
            quoted = True
            current.append(ch)
        elif ch == ',' and depth == 0:
            args.append(''.join(current))
            current = []
        else:
            depth += (ch == '(') - (ch == ')')
            current.append(ch)
        i += 1
    args.append(''.join(current))
    return args


def step_header_problem(args):
    """True when FILE_NAME is not a bare name or the author or organization field holds anything but nothing or the neutral name."""
    if len(args) < 4:
        return True
    name = STEP_STRING.search(args[0])
    if name is None or '\\' in name.group(1) or '/' in name.group(1):
        return True
    return any(value not in ('', NEUTRAL_VALUE) for field in (args[2], args[3]) for value in STEP_STRING.findall(field))


def step_header_guard(path):
    """After every STEP export: the first 4 KB must hold FILE_NAME as a bare file name with an empty (or neutral) author and organization.
    Otherwise those fields are rewritten in the file (the bytes are kept as they are: latin-1 maps one byte to one character). Returns True
    when it rewrote the header; raises when it cannot read or rewrite it, so the row fails."""
    data = pathlib.Path(path).read_bytes()
    if len(data) > STEP_CAP:
        raise RuntimeError('step header: the file is too large to check')
    text = data.decode('latin-1')
    found = STEP_ENTITY.search(text[:4096])
    if found is None:
        raise RuntimeError('step header: no FILE_NAME in the first 4 KB')
    args = step_args(found.group(1))
    if not step_header_problem(args):
        return False
    first = STEP_STRING.search(args[0]).group(1) if STEP_STRING.search(args[0]) else ''
    args[0] = "'" + re.split(r'[\\/]', first)[-1] + "'"
    for index in (2, 3):
        if len(args) > index and any(v not in ('', NEUTRAL_VALUE) for v in STEP_STRING.findall(args[index])):
            args[index] = "('')"
    rebuilt = 'FILE_NAME(' + ','.join(args) + ');'
    fixed = text[:found.start()] + rebuilt + text[found.end():]
    pathlib.Path(path).write_bytes(fixed.encode('latin-1'))
    again = STEP_ENTITY.search(pathlib.Path(path).read_bytes().decode('latin-1')[:4096])
    if again is None or step_header_problem(step_args(again.group(1))):
        raise RuntimeError('step header: the rewrite did not take')
    return True


SUMMARY_FIELDS = ((2, 'author'), (3, 'keywords'), (4, 'comment'), (5, 'savedby'))
READBACK_RANK = {'blank': 1, NEUTRAL_VALUE: 2, 'set by SolidWorks (redacted)': 3}
readback_state = {}


def summary_readback(doc):
    """After a save: each summary field is ours (Fixture Builder), blank, or written by SolidWorks. Never a value that is not ours."""
    for field, label in SUMMARY_FIELDS:
        try:
            value = doc._oleobj_.Invoke(doc._oleobj_.GetIDsOfNames('SummaryInfo'), 0, 2, 1, field)
        except Exception:
            continue
        status = 'blank' if not str(value or '').strip() else NEUTRAL_VALUE if str(value) == NEUTRAL_VALUE else 'set by SolidWorks (redacted)'
        if READBACK_RANK[status] > READBACK_RANK.get(readback_state.get(label), 0):
            readback_state[label] = status


def readback_text():
    if not readback_state:
        return 'summary info read-back: no file was saved'
    return 'summary info read-back after save: ' + ' '.join('%s=%s' % (label, readback_state.get(label, 'not read')) for _, label in SUMMARY_FIELDS)


def run(app, output=None, run_mode='left', previous=None):
    # An empty output is the default root; the folder is checked before a preference is touched or anything is built.
    run_folder.clear()
    swept.clear()
    run_results.clear()
    emptied_files.clear()
    sweep_failed.clear()
    ansi_skipped.clear()
    output = output or default_output_root()
    reason = personal_path_reason(output)
    if reason:
        raise PersonalPathError(reason)
    go, notice_note = confirm_user_name_notice()
    if not go:
        raise UserCancelled('Canceled at the user name notice; nothing was built.')
    readback_state.clear()
    notices[:] = [notice_note]
    old_input = app.GetUserPreferenceToggle(swInputDimValOnCreate)
    try:
        app.SetUserPreferenceToggle(swInputDimValOnCreate, False)
        old_rebuild = app.GetUserPreferenceToggle(swShowErrorsEveryRebuild)
        try:
            app.SetUserPreferenceToggle(swShowErrorsEveryRebuild, False)
            old_warn = app.GetUserPreferenceToggle(swWarnSaveUpdateErrors)
            try:
                app.SetUserPreferenceToggle(swWarnSaveUpdateErrors, False)
                old_action = app.GetUserPreferenceIntegerValue(swRebuildErrorAction)
                try:
                    check(app.SetUserPreferenceIntegerValue(swRebuildErrorAction, swContinueResponse_Stop), 'cannot disable rebuild prompt')
                    try:
                        return run_quiet(app, output, run_mode, previous)
                    finally:
                        final_sweep()
                finally:
                    app.SetUserPreferenceIntegerValue(swRebuildErrorAction, old_action)
            finally:
                app.SetUserPreferenceToggle(swWarnSaveUpdateErrors, old_warn)
        finally:
            app.SetUserPreferenceToggle(swShowErrorsEveryRebuild, old_rebuild)
    finally:
        app.SetUserPreferenceToggle(swInputDimValOnCreate, old_input)


def new_output_folder(parent):
    # Never delete or reuse a folder: take the first free name, -2, -3, ...
    base = 'FixtureBuilder-SolidWorks-' + BUILDER_VERSION
    parent = pathlib.Path(parent)
    parent.mkdir(parents=True, exist_ok=True)
    number = 1
    while True:
        folder = parent / (base if number == 1 else '%s-%d' % (base, number))
        try:
            folder.mkdir(exist_ok=False)
            return folder
        except FileExistsError:
            number += 1


def log_setup(folder, revision):
    entry = dict(time=time.strftime('%Y-%m-%dT%H:%M:%S%z'), builder=BUILDER_VERSION, recipe='setup',
                 step='setup', Erl=0, **{'Err.Number': 0, 'Err.Description':
                 'SolidWorks revision %s; output folder %s; personal-path check: passed' % (revision, folder)})
    with (folder / 'FixtureBuilder.log').open('a', encoding='utf-8') as stream:
        stream.write(dump_json(entry) + '\n')


OUTPUT_PREFIX = 'FixtureBuilder-SolidWorks-'


def load_built(parent, exclude, version, build, previous=None):
    # {recipe id: folder name} for rows that were ok on this exact SolidWorks version and build.
    # previous (a list of results.json paths) replaces the scan of sibling output folders; used by tests.
    if previous is None:
        previous = sorted(p / 'results.json' for p in pathlib.Path(parent).iterdir()
                          if p.is_dir() and p.name.startswith(OUTPUT_PREFIX) and p.name != exclude)
    built = {}
    for path in previous:
        try:
            rows = json.loads(pathlib.Path(path).read_text(encoding='utf-8-sig'))
        except (OSError, ValueError):
            continue
        for row in rows if isinstance(rows, list) else []:
            if (isinstance(row, dict) and row.get('status') == 'ok' and row.get('build') == build
                    and row.get('version') == version and row.get('id')):
                built[row['id']] = pathlib.Path(path).parent.name
    return built


MARKER = 'inprogress.txt'
CRASHED = 'crashed.txt'


class SkippedCrashed(Exception):
    pass


def process_died():
    # True inside a finally block while something that is not an Exception (a simulated SolidWorks crash, Ctrl-C) leaves the run:
    # a real crash runs no cleanup at all, so the marker and the log stay exactly as they were.
    error = sys.exc_info()[1]
    return error is not None and not isinstance(error, Exception)


def crash_marker_write(folder, recipe, candidate, label, version, build):
    # One line "recipe<TAB>candidate<TAB>step<TAB>version<TAB>build", written and closed (flushed to disk) before the risky work.
    with (pathlib.Path(folder) / MARKER).open('w', encoding='utf-8') as stream:
        stream.write('\t'.join((recipe, candidate or '-', label, version, build)) + '\n')
        stream.flush()
        os.fsync(stream.fileno())


def crash_marker_clear(folder):
    try:
        (pathlib.Path(folder) / MARKER).unlink()
    except FileNotFoundError:
        pass


def scan_crashes(parent, exclude, version, build):
    # {(recipe, candidate): folder name} of attempts that crashed SolidWorks: a leftover inprogress.txt in a sibling output folder
    # (renamed to crashed.txt, so it is counted once) and the crashed.txt files of older runs. A unit recorded on another SolidWorks
    # version or build is reported but not applied. Also returns the log lines.
    crashed, notes = {}, []
    for folder in sorted(p for p in pathlib.Path(parent).iterdir() if p.is_dir() and p.name.startswith(OUTPUT_PREFIX) and p.name != exclude):
        fresh = folder / MARKER
        known = folder / CRASHED
        try:
            if fresh.is_file():
                text = fresh.read_text(encoding='utf-8-sig')
                fresh.replace(known)
                new = True
            elif known.is_file():
                text = known.read_text(encoding='utf-8-sig')
                new = False
            else:
                continue
        except OSError:
            continue
        for line in text.splitlines():
            fields = line.rstrip('\r').split('\t')
            if len(fields) < 2 or not fields[0]:
                continue
            recorded_version = fields[3] if len(fields) > 3 else ''
            recorded_build = fields[4] if len(fields) > 4 else ''
            same = (not recorded_version or recorded_version == version) and (not recorded_build or recorded_build == build)
            text = '%s %s (in %s)' % (fields[0], fields[1], folder.name)
            notes.append(('previous run crashed during ' if new else 'known crash (crashed.txt): ') + text
                         + ('' if same else '; recorded on SolidWorks %s build %s, not this one, so not skipped' % (recorded_version, recorded_build)))
            if same:
                crashed.setdefault((fields[0], fields[1]), folder.name)
    return crashed, notes


def design_dependencies(design, assemblies_only=False):
    # Parts that a scripted assembly or drawing opens from the current output folder.
    if not design.get('scripted', True):
        return []
    found = []
    def walk(ops):
        for op in ops:
            if op['kind'] == 'drawing' and not assemblies_only:
                found.append(op['model'])
            if op['kind'] == 'assembly' and 'insert' in op and 'recipe' in op['insert']:
                found.append(op['insert']['recipe'])
            for key in ('copy_part', 'part_configuration'):
                if op['kind'] == 'assembly' and key in op:
                    found.append(op[key]['recipe'])
            if op['kind'] == 'assembly' and 'subassembly' in op:
                walk(op['subassembly']['ops'])
    walk(design['ops'])
    return found


def resolve_skips(designs, built):
    # A skipped part that a recipe which runs needs is rebuilt in this run (its row is an ordinary ok row).
    skip = {d['id']: built[d['id']] for d in designs if d['id'] in built}
    rebuilt = []
    changed = True
    while changed:
        changed = False
        for design in designs:
            if design['id'] in skip:
                continue
            for dependency in design_dependencies(design):
                if dependency in skip:
                    del skip[dependency]
                    rebuilt.append(dependency)
                    changed = True
    return skip, rebuilt


def run_quiet(app, output, run_mode='left', previous=None):
    global current_identity, sw_major, api_inputs, call_inputs, mitigations, probe_candidate
    api_inputs = call_inputs = ''
    revision = str(app.RevisionNumber())
    parts = revision.split('.')
    major = int(parts[0])
    sw_major = major
    version = str(major + 1992)
    build = '-'.join(re.sub(r'[^0-9A-Za-z_-]', '_', p) for p in parts[1:]) or '0'
    check_templates(app)
    folder = new_output_folder(output)
    run_folder[:] = [folder]
    swept.clear()
    log_setup(folder, revision)
    log_line(folder, 'setup', 'template path: neutral')
    for note in notices:
        log_line(folder, 'setup', note)
    results = []
    run_results[:] = [results]
    write_results(folder, results)
    # Crash guard: an attempt that crashed SolidWorks in an earlier run left inprogress.txt; it is skipped from here on.
    current_identity = 'setup'
    crashed, crash_notes = scan_crashes(folder.parent, folder.name, version, build)
    for note in crash_notes:
        log_line(folder, 'crash guard', note)
    skip = {}
    if run_mode == 'left':
        built = load_built(folder.parent, folder.name, version, build, previous)
        skip, rebuilt = resolve_skips(DESIGNS, built)
        if not built:
            log_line(folder, 'run mode', 'run mode: left (no previous results found; building everything)')
        else:
            log_line(folder, 'run mode', 'run mode: left (%d skipped as already built on %s)' % (len(skip), build))
        for dependency in rebuilt:
            log_line(folder, 'run mode', dependency + ' was built before but is rebuilt: a recipe in this run needs it')
    else:
        log_line(folder, 'run mode', 'run mode: full')
    old_step = app.GetUserPreferenceIntegerValue(78)  # swStepAP
    try:
        check(app.SetUserPreferenceIntegerValue(78, 214), 'cannot set STEP AP214')
        for design in DESIGNS:
            if design['id'] in skip:
                current_identity = design['id']
                results.append(dict(id=design['id'], status='skipped_built', error='', built_in=skip[design['id']], files=[],
                                    app='SolidWorks', version=version, build=build, seconds=0, mitigations={}))
                write_results(folder, results)
                log_line(folder, 'skipped', 'built in ' + skip[design['id']])
                continue
            api_inputs = call_inputs = ''
            mitigations = {}
            current_identity = design['id']
            set_step('preflight')
            start = time.perf_counter()
            row = dict(id=design['id'], status='failed', error='', files=[], app='SolidWorks',
                       version=version, build=build, seconds=0, mitigations=mitigations)
            doc = None
            builder = None
            old_feature_errors = None
            early = []
            try:
                if major < 26:
                    raise NotScripted('needs SolidWorks 2018+')
                preflight(design)
                gate = version_gate(design)
                if gate and major < gate[0]:
                    raise NotScripted(gate[1] + str(major))
                is_assembly = any(o['kind'] == 'assembly' for o in design['ops'])
                drawing_op = next((o for o in design['ops'] if o['kind'] == 'drawing'), None)
                is_drawing = drawing_op is not None
                for dependency in design_dependencies(design, True):
                    if not any(r['id'] == dependency and r['status'] == 'ok' for r in results):
                        raise NotScripted('assembly insert: component ' + dependency + ' was not built successfully')
                if is_drawing and not any(r['id'] == drawing_op['model'] and r['status'] == 'ok' for r in results):
                    raise NotScripted('drawing: the model ' + drawing_op['model'] + ' was not built successfully')
                template = resolve_template(app, 'drawing' if is_drawing else 'assembly' if is_assembly else 'part')
                if is_drawing:
                    # The model is opened first, so the new drawing is the active document afterwards.
                    set_step('model open')
                    import pythoncom
                    from win32com.client import VARIANT
                    errors = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
                    warnings = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
                    model = app.OpenDoc6(str(folder / (drawing_op['model'] + '.sldprt')), swDocPART, swOpenDocOptions_Silent, '', errors, warnings)
                    if errors.value:
                        raise RuntimeError('SolidWorks OpenDoc6 error %s opening the drawing model' % errors.value)
                    early.append(check(model, 'the drawing model could not be opened').GetTitle())
                # Round 9 probe mode: a recipe with candidate approaches is built once per candidate, each in a fresh document that is
                # closed unsaved; the first candidate that passes the checks is saved, the rest only record their outcome.
                names = probe_candidates(design)
                probing = bool(names)
                if not probing and (design['id'], '-') in crashed:
                    raise SkippedCrashed('crashed SolidWorks in %s; skipped' % crashed[(design['id'], '-')])
                if probing:
                    row['probes'], row['probe_kept'] = [], None
                outcomes = row.get('probes')
                full_errors = []
                for number, candidate in enumerate(names or [''], 1):
                    if probing and row['probe_kept'] is not None and time.perf_counter() - start > PROBE_SECONDS:
                        reason = 'skipped: the recipe had already used %d s (limit %d s for probes after the first success)' % (time.perf_counter() - start, PROBE_SECONDS)
                        outcomes.append(probe_entry(candidate, False, reason))
                        log_line(folder, 'probe', 'probe %s candidate %d %s: %s' % (design['id'], number, candidate, reason))
                        continue
                    if probing and (design['id'], candidate) in crashed:
                        reason = 'crashed SolidWorks in %s (skipped)' % crashed[(design['id'], candidate)]
                        outcomes.append(probe_entry(candidate, False, reason))
                        full_errors.append('%s: %s' % (candidate, reason))
                        log_line(folder, 'probe', 'probe %s candidate %d %s: %s' % (design['id'], number, candidate, reason))
                        continue
                    probe_candidate = candidate
                    builder = None
                    if probing and number > 1:
                        # The mitigation counters of a recipe are the kept candidate's (or the last one's when none passes).
                        mitigations.clear()
                    try:
                        # Crash guard: marker on disk first, then the log line; both gone again when the attempt ends.
                        crash_marker_write(folder, design['id'], candidate, 'attempt', version, build)
                        log_line(folder, 'start', 'start %s candidate %s' % (design['id'], candidate or '-'))
                        doc = app.NewDocument(template, 0, 0.0, 0.0)
                        if doc is None:
                            raise TemplateError('Template could not be opened. Paths tried: ' + template)
                        if is_drawing:
                            log_line(folder, 'option', 'drawing template: ' + pathlib.Path(template).name)
                        # https://help.solidworks.com/2022/English/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IModelDoc2~ShowFeatureErrorDialog.html
                        old_feature_errors = doc.ShowFeatureErrorDialog
                        doc.ShowFeatureErrorDialog = False
                        builder = Builder(app, doc, folder)
                        builder.wanted_mates = {o['mate'] for o in design['ops'] if o['kind'] == 'assembly' and 'mate' in o}
                        builder.expected, builder.final_mates = expected_poses(design), final_mates(design['ops'])
                        for op in design['ops']:
                            try:
                                builder.apply(op)
                            except Exception as exc:
                                # The K-factor failure comes first even when the later outcome is NotScripted (a several-edge flange before 2022).
                                if builder.k_failure is None:
                                    raise
                                # Round 23, kfactor-continue-diagnostic: the K-factor error first, then what the later feature did.
                                log_error(folder, exc)
                                raise KFactorFailed(builder.k_failure + '; ' + diagnostic_error(exc))
                        try:
                            if not is_drawing:
                                check(doc.EditRebuild3(), 'rebuild failed')
                        except Exception as exc:
                            if builder.k_failure is None:
                                raise
                            raise KFactorFailed(builder.k_failure + '; ' + diagnostic_error(exc))
                        if builder.k_failure is not None:
                            raise KFactorFailed(builder.k_failure + '; the later features then built without error; nothing was saved')
                        builder.verify_equations()
                        if design.get('placements'):
                            set_step('placement check')
                            builder.check_placements(design['placements'])
                        if not is_assembly and not is_drawing and design.get('expect'):
                            set_step('expect check')
                            try:
                                report = verify_expect(doc, design['expect'])
                            finally:
                                if volume_log_text():
                                    log_line(folder, 'volume', volume_log_text())
                            log_line(folder, 'expect check', report)
                        if not probing or row['probe_kept'] is None:
                            native = design['id'] + ('.slddrw' if is_drawing else '.sldasm' if is_assembly else '.sldprt')
                            step_file = design['id'] + ('.dxf' if is_drawing else '.step')
                            privacy(doc)
                            save(doc, folder / native)
                            if is_drawing:
                                set_step('dxf export')
                                builder.export_drawing(folder / step_file)
                            else:
                                privacy(doc)
                                save(doc, folder / step_file)
                                set_step('step header')
                                if step_header_guard(folder / step_file):
                                    log_line(folder, 'step header', 'step header: rewritten')
                            if builder.state_checks:
                                # Close the assembly, reopen the saved file and read its states back.
                                set_step('saved-file check')
                                closing, doc = doc, None
                                app.CloseDoc(closing.GetTitle())
                                log_line(folder, 'saved-file check', builder.check_saved_states(folder / native))
                            row.update(status='ok', files=[native, step_file] + builder.extra_files)
                            if builder.placement_report:
                                row['placements'] = safe_error(builder.placement_report)
                                if builder.placement_report.startswith('fail'):
                                    # The files are right to keep (they are saved and zipped), the result is not "ok": the answer key says
                                    # a part is somewhere else. "failed" with the placement text as its error; the portal sees the files.
                                    row.update(status='failed', error='placement check: ' + safe_error(builder.placement_report))
                            if builder.limit_notes:
                                row['limits'] = safe_error('; '.join(builder.limit_notes))
                            if builder.limit_degraded:
                                row['degraded'] = True
                            if probing:
                                row['probe_kept'] = candidate[:60]
                                kept_mitigations = json.loads(json.dumps(mitigations))
                        if probing:
                            outcomes.append(probe_entry(candidate, True, '', builder.probe_note))
                            log_line(folder, 'probe', 'probe %s candidate %d %s: ok' % (design['id'], number, candidate))
                    except NotScripted:
                        raise
                    except Exception as exc:
                        if not probing:
                            raise
                        log_error(folder, exc)
                        outcomes.append(probe_entry(candidate, False, diagnostic_error(exc), builder.probe_note if builder is not None else ''))
                        full_errors.append('%s: %s' % (candidate, diagnostic_error(exc)))
                        log_line(folder, 'probe', 'probe %s candidate %d %s: failed %s' % (design['id'], number, candidate, diagnostic_error(exc)))
                        for extension in ('.sldprt', '.sldasm', '.slddrw', '.dxf', '.step'):
                            if row['probe_kept'] is None:
                                (folder / (design['id'] + extension)).unlink(missing_ok=True)
                    finally:
                        if not process_died():
                            crash_marker_clear(folder)
                            probe_candidate = ''
                            if probing:
                                # The next candidate starts in a fresh document; nothing of this one is saved from here on.
                                release_documents(app, folder, row, results, doc, old_feature_errors, [], builder)
                                doc = builder = old_feature_errors = None
                if probing and row['probe_kept'] is not None:
                    mitigations.clear()
                    mitigations.update(kept_mitigations)
                if probing and row['probe_kept'] is None:
                    raise RuntimeError('every candidate failed: ' + ' | '.join(full_errors))
            except NotScripted as exc:
                row.update(status='not_scripted', error=safe_error(exc))
            except SkippedCrashed as exc:
                log_line(folder, 'crash guard', 'skipped %s: %s' % (design['id'], exc))
                row.update(status='failed', error=str(exc))
            except Exception as exc:
                log_error(folder, exc)
                row.update(status='failed', error=diagnostic_error(exc))
            finally:
                if not process_died():
                    row['seconds'] = round(time.perf_counter() - start, 4)
                    results.append(row)
                    write_results(folder, results)
                    release_documents(app, folder, row, results, doc, old_feature_errors, early, builder)
                    if row['status'] != 'ok' and not row.get('files'):
                        for extension in ('.sldprt', '.sldasm', '.slddrw', '.dxf', '.step'):
                            try:
                                (folder / (design['id'] + extension)).unlink(missing_ok=True)
                            except Exception as exc:
                                log_error(folder, exc)
                                row.update(status='failed', error=diagnostic_error(exc), files=[])
                                write_results(folder, results)
                    row['seconds'] = round(time.perf_counter() - start, 4)
                    write_results(folder, results)
                    log_mitigations(folder)
        counts = {}
        for r in results:
            counts[r['status']] = counts.get(r['status'], 0) + 1
        current_identity = 'setup'
        log_line(folder, 'summary', 'summary: ' + ' '.join('%s=%d' % (k, counts.get(k, 0)) for k in ('ok', 'failed', 'not_scripted', 'skipped_built')))
        degraded = [r['id'] for r in results if r.get('degraded')]
        if degraded:
            log_line(folder, 'summary', 'degraded (limits not stored, the motion is free): %d recipe%s: %s' % (len(degraded), '' if len(degraded) == 1 else 's', ' '.join(degraded)))
        checked = [r['placements'] for r in results if r.get('placements')]
        if checked:
            log_line(folder, 'summary', 'placement checks (A11 and up, read back from SolidWorks): pass=%d fail=%d' % (
                sum(p.startswith('pass') for p in checked), sum(p.startswith('fail') for p in checked)))
        log_line(folder, 'summary', readback_text())
        log_line(folder, 'summary', 'SolidWorks stamps the saving user in each file: not removable by the API')
        swept[:] = [True]
        for note in privacy_sweep(folder, sweep_expected(results)):
            log_line(folder, 'summary', note)
        archive = folder.parent / (folder.name + '.zip')
        zip_made = False if sweep_failed else make_zip(app, folder, results, archive)       # a folder that could not be checked is never zipped
        zip_error = folder.parent / (folder.name + '-zip-error.txt')
        if zip_error.exists():
            sweep_file(zip_error)
        # The VBA builder records this path in the registry (SaveSetting LastZip) for the launcher; nothing to do in Python.
        LAST_ZIP[:] = [archive] if zip_made else []
        LAST_FOLDER[:] = [folder]
        LAST_FINISH[:] = [finish_message(results, archive, zip_made, folder)]
        log_line(folder, 'summary', LAST_FINISH[0])
    except Exception as exc:
        swept.clear()            # an error after the sweep (in the zip step): the folder is swept again on the way out
        log_error(folder, exc)
        raise
    finally:
        app.SetUserPreferenceIntegerValue(78, old_step)
    return results


if __name__ == '__main__':
    import win32com.client
    application = win32com.client.Dispatch('SldWorks.Application')
    application.Visible = True
    try:
        outcome = run(application, sys.argv[1] if len(sys.argv) > 1 else None)
    except Exception as exc:
        print(scrubbed_traceback(exc), file=sys.stderr)       # a volunteer may screenshot this: no user name in it
        raise SystemExit(1)
    if LAST_FINISH:
        print(LAST_FINISH[0])
        if not unattended():
            reveal_file(LAST_ZIP[0] if LAST_ZIP else LAST_FOLDER[0])
'''


VB_RUNTIME = r'''Attribute VB_Name = "FixtureBuilder"
Option Explicit
' SolidWorks 2018+. Tools > Macro > New, import this .bas, run main.
' Fixture Builder version @@BUILDER_VERSION@@ (sheet metal, expect.json checks, round 5).
Private Const BUILDER_VERSION As String = "@@BUILDER_VERSION@@"
' The neutral value written into the summary fields SolidWorks lets a macro set (author, saved-by) before each save.
Private Const NEUTRAL_VALUE As String = "Fixture Builder"
' Requires Windows PowerShell for zip.
' Full template paths; empty means automatic discovery.
Private Const TEMPLATE_PART As String = ""
Private Const TEMPLATE_ASSEMBLY As String = ""
Private Const TEMPLATE_DRAWING As String = ""
' Output parent folder; empty uses Public\Documents\FixtureBuilder (C:\Users\Public\Documents\FixtureBuilder), a folder without a user name in it
' (created if missing). A folder inside a user profile or a OneDrive folder is refused: see PersonalPathReason. No prompts during a run.
Private Const OUTPUT_FOLDER As String = ""
' Meters: how far from the plane a tangent component's box may start (outside) or end (inside).
Private Const SIDE_TOL As Double = 0.00005
' Seconds a recipe may have used for a probe (a candidate after the first success) to still start.
Private Const PROBE_SECONDS As Long = 120
' Round 23: IBaseFlangeFeatureData.Initialize, GetCustomBendAllowance and the D1/D2 end conditions are in the Help from SOLIDWORKS 2022 FCS (revision 30).
Private Const BASEFLANGE_INITIALIZE_FROM As Long = 30
SW_CONSTANT_DECLARATIONS
Private app As Object
Private doc As Object
Private rbStatus(2 To 5) As String
Private sweepEncoding As String
Private sweepListFailed As Boolean
Private sweepAnsiSkipped As Boolean
Private sweepEmptied As String
Private sweepEmptiedCount As Long
Private refs As Object
Private lastFeature As Object
Private root As String
Private currentFolder As String
Private components As Object
Private baseRoute As String
Private kFailure As String
Private stateChecks As Collection
Private loadedDocs As Collection
Private poses As Object
Private fileOfLabel As Object
Private localNames As Object
Private mateFeatures As Object
Private configOfLabel As Object
Private partFiles As Object
Private patternInstances As Object
Private subStack As Collection
Private currentScope As String
Private extraFiles As String
Private placementProblems As String
Private placementChecked As Long
Private placementSkipped As Long
Private placementReport As String
Private placementProblemCount As Long
Private limitNotes As String
Private limitDegraded As Boolean
Private mirrorFormStart As Long
Private movedParts As Object
Private childRoutes As Object
Private topHandle As Object
Private topHandleTried As Boolean
Private sketch3dOpen As Boolean
Private keepFiles As Boolean
Private step As String
Private currentIdentity As String
Private resultRows As String
Private swMajor As Long
Private apiInputs As String
Private callInputs As String
Private entityModeSaved As Boolean
Private oldAddToDB As Boolean
Private mitigations As Object
Private variableFilletDead As String
Private primaryFailures As Object
Private fallbackSuccesses As Object
Private sketchPlane As String
Private matrixLogged As Boolean
Private checkFailures As String
Private checkReport As String
Private volumeRoute As String
Private volumeValue As Double
Private volumeBodySum As Double
Private volumeFailure As String
Private lastDimension As Object
Private widthDimension As Object
Private drivenDimensions(15) As Object
Private drivenExpected(15) As Double
Private drivenLabels(15) As String
Private drivenCount As Long
Private flangeEdges(7) As Object
Private flangeSketches(7) As Object
Private skipBuilt As Object
Private runBuild As String
' Crash guard: "recipe|candidate" -> folder name of the attempts that crashed SolidWorks in earlier runs, and this run's version.
Private crashedUnits As Object
Private runVersion As String
Private pickView As Object
' Round 22: the entities of the current selection (up to four), so a coincident mate refused with an alignment error can be made again with the same entities
' selected again (mate-align-retry). pickCount is -1 once the selection holds something that cannot be selected again (a reference by name).
Private pickEntities(3) As Object
Private pickAppends(3) As Boolean
Private pickMarks(3) As Long
Private pickCount As Long
Private replayingPicks As Boolean
Private drawingInterface As Object
Private dimensionValue As Object
' Round 9 probe mode: the candidate approach the feature functions use now ("" outside a candidate recipe, which means the first one),
' the results.json "probes" array and "probe_kept" value of the recipe in progress, the note a candidate left, the files and the
' ShowFeatureErrorDialog state of the attempt in progress.
Private probeCandidate As String
' Round 10 (W01): the start point and unit tangent (meters) of the helix SolidWorks built, read from the curve itself.
Private helixStartKnown As Boolean
Private helixStart(2) As Double
Private helixTangent(2) As Double
Private helixEndKnown As Boolean
Private helixEnd(2) As Double
Private helixEndTangent(2) As Double
' Round 13 (W01): the diagnostics of the probe note: helix length and edges, the curve start and end, the profile plane, the circle center, the
' planar faces of the sweep, and whether the Pierce relation was added.
Private diagLengthKnown As Boolean
Private diagLength As Double
Private diagEdges As Long
Private diagStartText As String
Private diagEndText As String
Private diagPlaneText As String
Private diagCentreText As String
Private diagFacesText As String
Private diagPierceText As String
Private profileCircleRadius As Double
Private probesJson As String
Private probeKept As String
Private probeNote As String
Private attemptFiles As String
Private attemptOldErrors As Boolean
Private attemptErrorsSaved As Boolean

Public Sub main()
    Dim revision As String, pieces As Variant, version As String, build As String
    Dim target As String, folder As String, i As Long, attempt As Long
    Dim oldStep As Long, fs As Object, preferenceSet As Boolean
    Dim oldInput As Boolean, inputSaved As Boolean, oldRebuild As Boolean, rebuildSaved As Boolean
    Dim oldWarn As Boolean, warnSaved As Boolean, oldAction As Long, actionSaved As Boolean
    Dim finalMessage As String, fatalDescription As String, fatalStep As String
    Dim fatalNumber As Long, fatalLine As Long
    Dim finishText As String, launched As Boolean, zipMade As Boolean
    Dim noticeNote As String, sweepNotes As String, zipError As String, swept As Boolean
    On Error GoTo Fatal
    currentIdentity = "setup"
    ' First of all, before a preference is touched or a folder made: an output folder that carries a personal path is refused.
    target = OUTPUT_FOLDER
    If Len(target) = 0 Then target = DefaultOutputRoot()
    finalMessage = PersonalPathReason(target)
    If Len(finalMessage) > 0 Then GoTo Cleanup
    Set app = Application.SldWorks
    ' The launcher sets LaunchedBy first and shows the finish text itself, so the builder stays quiet then.
    launched = (GetSetting("DutchmanFixtures", "SolidWorksBuilder", "LaunchedBy", "") = "launcher")
    ' A template under a personal path is refused before anything is built (a drawing keeps the path of its template).
    finalMessage = TemplateRefusal()
    If Len(finalMessage) > 0 Then GoTo Cleanup
    ' The up-front notice, once per run (the launcher shows it itself): Cancel builds nothing.
    noticeNote = NoticeStep(launched)
    If Len(noticeNote) = 0 Then
        finalMessage = "Canceled at the user name notice. Nothing was built."
        GoTo Cleanup
    End If
    For i = 2 To 5
        rbStatus(i) = ""
    Next i
    sweepEmptied = ""
    sweepEmptiedCount = 0
    sweepListFailed = False
    sweepAnsiSkipped = False
    ' Ask once (a launcher macro normally sets RunMode first); the answer is remembered.
    If Len(GetSetting("DutchmanFixtures", "SolidWorksBuilder", "RunMode", "")) = 0 Then
        If MsgBox("Build only the recipes that haven't built yet on this SolidWorks version? (No = build everything)", vbYesNo + vbQuestion + vbDefaultButton1) = vbYes Then
            SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "RunMode", "left"
        Else
            SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "RunMode", "full"
        End If
    End If
    oldInput = app.GetUserPreferenceToggle(swInputDimValOnCreate)
    inputSaved = True
    app.SetUserPreferenceToggle swInputDimValOnCreate, False
    oldRebuild = app.GetUserPreferenceToggle(swShowErrorsEveryRebuild)
    rebuildSaved = True
    app.SetUserPreferenceToggle swShowErrorsEveryRebuild, False
    oldWarn = app.GetUserPreferenceToggle(swWarnSaveUpdateErrors)
    warnSaved = True
    app.SetUserPreferenceToggle swWarnSaveUpdateErrors, False
    oldAction = app.GetUserPreferenceIntegerValue(swRebuildErrorAction)
    actionSaved = True
    If Not app.SetUserPreferenceIntegerValue(swRebuildErrorAction, swContinueResponse_Stop) Then Err.Raise 5, , "Cannot disable rebuild prompt"
    revision = app.RevisionNumber()
    pieces = Split(revision, ".")
    swMajor = CLng(pieces(0))
    version = CStr(CLng(pieces(0)) + 1992)
    build = "0"
    If UBound(pieces) > 0 Then
        build = pieces(1)
        For i = 2 To UBound(pieces)
            build = build & "-" & pieces(i)
        Next i
    End If
    Set fs = CreateObject("Scripting.FileSystemObject")
    ' SolidWorks' working directory is often its install folder, which is not writable; the default root is made when missing.
    EnsureFolder fs, target
    ' Always a NEW folder: FixtureBuilder-SolidWorks-<version>, then -2, -3 ... Never deleted or reused.
    root = "FixtureBuilder-SolidWorks-" & BUILDER_VERSION
    folder = fs.BuildPath(target, root)
    attempt = 1
    Do While fs.FolderExists(folder) Or fs.FileExists(folder & ".zip")
        attempt = attempt + 1
        root = "FixtureBuilder-SolidWorks-" & BUILDER_VERSION & "-" & CStr(attempt)
        folder = fs.BuildPath(target, root)
    Loop
    fs.CreateFolder folder
    oldStep = app.GetUserPreferenceIntegerValue(78)
    preferenceSet = True
    If Not app.SetUserPreferenceIntegerValue(78, 214) Then Err.Raise 5, , "Cannot set AP214"
    resultRows = ""
    WriteUtf8 fs.BuildPath(folder, "results.json"), "[]"
    AppendLog folder, "setup", "Fixture Builder " & BUILDER_VERSION, 0, 0, "SolidWorks revision " & revision & "; output folder " & folder & "; personal-path check: passed"
    AppendLog folder, "setup", "template path", 0, 0, "template path: neutral"
    AppendLog folder, "setup", "user name notice", 0, 0, noticeNote
    Set skipBuilt = CreateObject("Scripting.Dictionary")
    runBuild = build
    runVersion = version
    ScanCrashes target, root, folder, version, build
    If GetSetting("DutchmanFixtures", "SolidWorksBuilder", "RunMode", "left") = "full" Then
        AppendLog folder, "setup", "run mode", 0, 0, "run mode: full"
    Else
        FindBuilt target, root, version, build
        ResolveSkips folder
    End If
    For i = 0 To DESIGN_COUNT - 1
        If skipBuilt.Exists(DesignId(i)) Then
            RecordSkipped DesignId(i), CStr(skipBuilt(DesignId(i))), folder, version, build
        Else
            RunDesign i, folder, version, build, CLng(pieces(0))
        End If
    Next i
    AppendLog folder, "setup", "summary", 0, 0, "summary: ok=" & CStr(CountStatus("ok")) & " failed=" & CStr(CountStatus("failed")) & _
        " not_scripted=" & CStr(CountStatus("not_scripted")) & " skipped_built=" & CStr(CountStatus("skipped_built"))
    AppendLog folder, "setup", "summary info", 0, 0, ReadbackText()
    AppendLog folder, "setup", "summary info", 0, 0, "SolidWorks stamps the saving user in each file: not removable by the API"
    ' Before the zip: every file in the output folder, listed or not, is scrubbed (see PrivacySweep).
    swept = True
    sweepNotes = PrivacySweep(folder)
    If Len(sweepNotes) > 0 Then AppendLog folder, "setup", "privacy sweep", 0, 0, sweepNotes
    zipMade = False
    If Not sweepListFailed Then zipMade = MakeZip(folder)        ' a folder that could not be checked is never zipped
    zipError = folder & "-zip-error.txt"
    If fs.FileExists(zipError) Then SweepFile fs, zipError, sweepNotes
    If zipMade Then SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "LastZip", folder & ".zip"
    finishText = FinishMessage(CountStatus("ok") + CountStatus("failed") + CountStatus("not_scripted") + CountStatus("skipped_built"), _
        CountStatus("ok"), CountStatus("failed"), CountStatus("not_scripted"), CountStatus("skipped_built"), folder & ".zip", zipMade, folder)
    AppendLog folder, "setup", "finish", 0, 0, finishText
    SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "LastFinish", finishText
    GoTo Cleanup
Fatal:
    fatalLine = Erl: fatalNumber = Err.Number: fatalDescription = Err.Description: fatalStep = step
    finalMessage = fatalStep & " (line " & CStr(fatalLine) & "): " & fatalDescription
    On Error Resume Next
    swept = False        ' an error after the sweep (in the zip step) is swept again on the way out
    If Len(folder) > 0 Then AppendLog folder, currentIdentity, fatalStep, fatalLine, fatalNumber, fatalDescription
    Resume Cleanup
Cleanup:
    On Error Resume Next
    Err.Clear
    ' Every way out of main passes here (done, the error handler, an early exit): the folder is swept once, so an error part way leaves
    ' no unswept text file. The sweep before the zip counts as that once.
    If Len(folder) > 0 And Not swept Then
        swept = True
        sweepNotes = PrivacySweep(folder)
        If Len(sweepNotes) > 0 Then AppendLog folder, "setup", "privacy sweep", 0, 0, sweepNotes
    End If
    Err.Clear
    If preferenceSet Then app.SetUserPreferenceIntegerValue 78, oldStep
    If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
    Err.Clear
    If actionSaved Then app.SetUserPreferenceIntegerValue swRebuildErrorAction, oldAction
    If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
    Err.Clear
    If warnSaved Then app.SetUserPreferenceToggle swWarnSaveUpdateErrors, oldWarn
    If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
    Err.Clear
    If rebuildSaved Then app.SetUserPreferenceToggle swShowErrorsEveryRebuild, oldRebuild
    If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
    Err.Clear
    If inputSaved Then app.SetUserPreferenceToggle swInputDimValOnCreate, oldInput
    If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
    SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "LaunchedBy", ""
    Err.Clear
    ' FIXTURE_UNATTENDED=1: no Explorer window and no message box, only the log line written above.
    If Len(finalMessage) > 0 Then
        If Not IsUnattended() Then MsgBox PrivacyScrub(finalMessage)
    ElseIf Len(finishText) > 0 And Not launched And Not IsUnattended() Then
        ' A person is at the screen: show the zip in Explorer (never waits, errors ignored), then the message.
        If zipMade Then
            CreateObject("WScript.Shell").Run "explorer.exe /select,""" & folder & ".zip""", 1, False
        Else
            CreateObject("WScript.Shell").Run "explorer.exe """ & folder & """", 1, False
        End If
        Err.Clear
        MsgBox PrivacyScrub(finishText), vbInformation, "SolidWorks fixtures"
    End If
End Sub

Private Function IsUnattended() As Boolean
    IsUnattended = (Trim$(Environ$("FIXTURE_UNATTENDED")) = "1")
End Function

Private Sub EnsureFolder(ByVal fs As Object, ByVal path As String)
    Dim parent As String
    If fs.FolderExists(path) Then Exit Sub
    parent = fs.GetParentFolderName(path)
    If Len(parent) > 0 Then EnsureFolder fs, parent
    fs.CreateFolder path
End Sub

PERSONAL_PATH_FUNCTIONS

Private Function EmptiedLine() As String
    ' "" unless the sweep had to empty or delete a text file it could not clean: then the volunteer is told the zip is incomplete.
    If sweepEmptiedCount > 0 Then EmptiedLine = vbLf & CStr(sweepEmptiedCount) & " file(s) could not be cleaned and were emptied: " & sweepEmptied
End Function

Private Function FinishMessage(ByVal total As Long, ByVal built As Long, ByVal failed As Long, ByVal notScripted As Long, ByVal alreadyBuilt As Long, ByVal zipPath As String, ByVal zipMade As Boolean, ByVal folder As String) As String
    Dim noun As String, earlier As String, counts As String
    noun = "recipes"
    If total = 1 Then noun = "recipe"
    If alreadyBuilt > 0 Then earlier = ", " & CStr(alreadyBuilt) & " already built in an earlier run"
    counts = CStr(total) & " " & noun & ": " & CStr(built) & " built, " & CStr(failed) & " failed, " & CStr(notScripted) & _
        " not scripted" & earlier & " (details in FixtureBuilder.log)." & EmptiedLine()
    If sweepListFailed Then
        FinishMessage = counts & vbLf & "The zip was not made because the output folder could not be checked; nothing was sent."
    ElseIf zipMade Then
        FinishMessage = counts & vbLf & "Next: send this zip to Dutchy in a Discord direct message:" & vbLf & zipPath
    Else
        FinishMessage = counts & vbLf & "The zip could not be made (the reason is in FixtureBuilder.log and " & folder & "-zip-error.txt)." & vbLf & _
            "Next: right-click this folder, choose Send to > Compressed (zipped) folder, and send that zip to Dutchy in a Discord direct message:" & vbLf & folder
    End If
End Function

Private Function ZipReady(ByVal zipPath As String) As Boolean
    ' The zip exists and holds something (an empty zip is 22 bytes).
    Dim fs As Object
    On Error Resume Next
    Set fs = CreateObject("Scripting.FileSystemObject")
    ZipReady = fs.FileExists(zipPath)
    If ZipReady Then ZipReady = (fs.GetFile(zipPath).Size > 22)
    If Err.Number <> 0 Then ZipReady = False
    Err.Clear
End Function

Private Function ZipErrorHead(ByVal errorFile As String) As String
    ' The first 300 characters of the PowerShell error file, one line, or "no error text".
    Dim fs As Object, stream As Object, text As String
    On Error Resume Next
    Set fs = CreateObject("Scripting.FileSystemObject")
    If fs.FileExists(errorFile) Then
        Set stream = fs.OpenTextFile(errorFile, 1)
        text = stream.ReadAll
        stream.Close
    End If
    text = Trim$(Replace(Replace(text, vbCr, " "), vbLf, " "))
    If Len(text) > 300 Then text = Left$(text, 300)
    If Len(text) = 0 Then text = "no error text"
    ZipErrorHead = PrivacyScrub(text)
    Err.Clear
End Function

Private Sub ZipRemoveOld(ByVal folder As String)
    ' An old zip or error file of the same name (a manual Send to, an earlier run) never counts and is never shown.
    Dim fs As Object
    On Error Resume Next
    Set fs = CreateObject("Scripting.FileSystemObject")
    If fs.FileExists(folder & ".zip") Then fs.DeleteFile folder & ".zip", True
    If fs.FileExists(folder & "-zip-error.txt") Then fs.DeleteFile folder & "-zip-error.txt", True
    Err.Clear
End Sub

Private Function ZipPowerShell(ByVal folder As String, ByVal errorFile As String) As Boolean
    ' Compress-Archive; a failure is written to errorFile (ASCII) and exits 1. True only if the exit code is 0, the zip exists and holds something,
    ' and no error file was written. The old zip and error file are deleted first.
    Dim command As String, quotedFolder As String, quotedZip As String, quotedError As String, code As Long, fs As Object
    ZipRemoveOld folder
    quotedFolder = Replace(folder, "'", "''")
    quotedZip = Replace(folder & ".zip", "'", "''")
    quotedError = Replace(errorFile, "'", "''")
    command = "powershell.exe -NoProfile -NonInteractive -Command " & Chr$(34) & _
        "try { Compress-Archive -LiteralPath '" & quotedFolder & "' -DestinationPath '" & quotedZip & "' -Force -ErrorAction Stop } " & _
        "catch { $_ | Out-File -LiteralPath '" & quotedError & "' -Encoding ASCII; exit 1 }" & Chr$(34)
    code = CreateObject("WScript.Shell").Run(command, 0, True)
    Set fs = CreateObject("Scripting.FileSystemObject")
    ZipPowerShell = (code = 0) And ZipReady(folder & ".zip") And Not fs.FileExists(errorFile)
End Function

Private Function ZipWithShell(ByVal folder As String) As Boolean
    ' In-process zip: an empty zip file, then Shell.Application copies the folder into it. The copy is asynchronous: wait until the
    ' folder's items are all inside, the zip stops growing, or about 120 seconds pass.
    Dim fs As Object, stream As Object, shellObject As Object, zipSpace As Object, parentSpace As Object, innerSpace As Object
    Dim zipPath As String, wanted As Long, started As Date, size As Double, lastSize As Double, steady As Long, pause As Double, complete As Boolean
    On Error GoTo Failed
    zipPath = folder & ".zip"
    Set fs = CreateObject("Scripting.FileSystemObject")
    ZipRemoveOld folder
    Set stream = fs.CreateTextFile(zipPath, True)
    stream.Write "PK" & Chr(5) & Chr(6) & String(18, 0)
    stream.Close
    Set shellObject = CreateObject("Shell.Application")
    Set parentSpace = shellObject.Namespace(CVar(fs.GetParentFolderName(folder)))
    wanted = shellObject.Namespace(CVar(folder)).Items.Count
    Set zipSpace = shellObject.Namespace(CVar(zipPath))
    zipSpace.CopyHere parentSpace.ParseName(fs.GetFileName(folder))
    started = Now
    lastSize = -1
    Do While DateDiff("s", started, Now) < 120
        pause = Timer + 0.25
        Do While Timer >= pause - 0.25 And Timer < pause
            DoEvents
        Loop
        size = 0
        If fs.FileExists(zipPath) Then size = fs.GetFile(zipPath).Size
        If zipSpace.Items.Count >= 1 Then
            Set innerSpace = zipSpace.Items.Item(0).GetFolder
            If Not innerSpace Is Nothing Then
                If innerSpace.Items.Count >= wanted And size > 22 Then
                    If size = lastSize Then steady = steady + 1 Else steady = 0
                    If steady >= 8 Then
                        complete = True
                        Exit Do
                    End If
                End If
            End If
        End If
        lastSize = size
    Loop
    ' Only if every item arrived and the zip stopped growing; a timeout part way is not a zip.
    ZipWithShell = complete And ZipReady(zipPath)
    Exit Function
Failed:
    ZipWithShell = False
End Function

Private Function ZipMitigationLine() As String
    ' A `mitigations:` line of the zip step alone (the recipes' lines are written before the zip).
    Dim name As Variant, text As String
    For Each name In Array("zip-verify-retry", "zip-shell-application")
        If mitigations.Exists(CStr(name)) Then
            If Len(text) > 0 Then text = text & " "
            text = text & CStr(name) & "=" & CStr(mitigations(name)) & ",primary-failed=" & CStr(primaryFailures(name)) & ",fallback-ok=" & CStr(fallbackSuccesses(name))
        End If
    Next name
    ZipMitigationLine = "mitigations: " & text
End Function

Private Function MakeZip(ByVal folder As String) As Boolean
    ' folder & ".zip" for the run. Compress-Archive is checked by looking for the file and the error file, not by its exit code alone (field
    ' 2026.11.24.3: exit code 0 and no zip). An old zip or error file is deleted first and before every attempt. Then: all documents closed and a
    ' second Compress-Archive with its error text kept (zip-verify-retry), then a zip written in-process (zip-shell-application). Never raises: the
    ' finish message tells the person what to do by hand. The mitigations are logged in a line of their own.
    Dim zipPath As String, errorFile As String
    zipPath = folder & ".zip"
    errorFile = folder & "-zip-error.txt"
    On Error Resume Next
    ZipRemoveOld folder
    If ZipPowerShell(folder, errorFile) Then MakeZip = True: Exit Function
    Err.Clear
    AppendLog folder, "setup", "zip", 0, 0, "zip: no zip was written; " & ZipErrorHead(errorFile)
    RecordMitigation "zip-verify-retry", True, True
    app.CloseAllDocuments True
    Err.Clear
    If ZipPowerShell(folder, errorFile) Then
        fallbackSuccesses("zip-verify-retry") = fallbackSuccesses("zip-verify-retry") + 1
        AppendLog folder, "setup", "zip", 0, 0, "zip-verify-retry: the second Compress-Archive wrote the zip"
        AppendLog folder, "setup", "zip", 0, 0, ZipMitigationLine()
        MakeZip = True: Exit Function
    End If
    Err.Clear
    AppendLog folder, "setup", "zip", 0, 0, "zip-verify-retry: still no zip; " & ZipErrorHead(errorFile)
    RecordMitigation "zip-shell-application", True, True
    If ZipWithShell(folder) Then
        fallbackSuccesses("zip-shell-application") = fallbackSuccesses("zip-shell-application") + 1
        AppendLog folder, "setup", "zip", 0, 0, "zip-shell-application: Shell.Application wrote the zip"
        MakeZip = True
    Else
        Err.Clear
        AppendLog folder, "setup", "zip", 0, 0, "zip-shell-application: no zip either; the folder is complete, the person zips it by hand"
    End If
    AppendLog folder, "setup", "zip", 0, 0, ZipMitigationLine()
End Function

Private Sub RunDesign(ByVal index As Long, ByVal folder As String, ByVal version As String, ByVal build As String, ByVal major As Long)
    Dim identity As String, status As String, message As String, files As String
    Dim started As Double, elapsed As Double
    Dim fs As Object, title As Variant
    Dim resultRow As String, priorRows As String
    Dim failureLine As Long, failureNumber As Long, failureDescription As String, failureStep As String
    On Error GoTo Failed
    Set doc = Nothing
    Set loadedDocs = Nothing
    probesJson = "": probeKept = "": probeCandidate = "": probeNote = "": attemptFiles = "[]"
    attemptErrorsSaved = False
    started = Timer
    identity = DesignId(index)
    currentIdentity = identity
    Set mitigations = CreateObject("Scripting.Dictionary")
    Set primaryFailures = CreateObject("Scripting.Dictionary")
    Set fallbackSuccesses = CreateObject("Scripting.Dictionary")
    matrixLogged = False
    drivenCount = 0
    Set widthDimension = Nothing
    apiInputs = "": callInputs = "": kFailure = ""
    step = identity & ": preflight"
    status = "failed"
    files = "[]"
    keepFiles = False
    currentFolder = folder
    message = Unsupported(index)
    If Len(message) = 0 Then message = MissingDependency(index, folder)
    If Len(message) = 0 Then message = VersionGate(index, major)
    If major < 26 Then message = "needs SolidWorks 2018+"
    If Len(message) > 0 Then
        status = "not_scripted"
        GoTo Finished
    End If
    If CandidateCount(index) = 0 And crashedUnits.Exists(identity & "|-") Then
        message = "crashed SolidWorks in " & CStr(crashedUnits(identity & "|-")) & "; skipped"
        AppendLog folder, identity, "crash guard", 0, 0, "skipped " & identity & ": " & message
        status = "failed"
    ElseIf CandidateCount(index) = 0 Then
        AttemptDesign index, folder, True
        ClearMarker folder
        status = "ok"
        files = attemptFiles
        If Left$(placementReport, 4) = "fail" Then
            ' The files are saved and stay in the zip; the result is not "ok": the answer key says a part is somewhere else.
            status = "failed"
            message = "placement check: " & placementReport
            keepFiles = True
        End If
    Else
        RunProbes index, folder, started, status, message, files
    End If
    GoTo Finished
Failed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = step
    ClearMarker folder
    AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
    message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
    If Len(kFailure) > 0 Then message = kFailure & "; " & message
    status = "failed"
    files = "[]"
    keepFiles = False
    Resume Finished
Finished:
    On Error GoTo ReportFailed
    priorRows = resultRows
    If Len(priorRows) > 0 Then priorRows = priorRows & ","
    GoSub PersistRow
    On Error GoTo CleanupFailed
    EndEntity
    If status <> "ok" And Not keepFiles Then
        Set fs = CreateObject("Scripting.FileSystemObject")
        If fs.FileExists(fs.BuildPath(folder, identity & ".sldprt")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".sldprt")
        If fs.FileExists(fs.BuildPath(folder, identity & ".sldasm")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".sldasm")
        If fs.FileExists(fs.BuildPath(folder, identity & ".slddrw")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".slddrw")
        If fs.FileExists(fs.BuildPath(folder, identity & ".dxf")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".dxf")
        If fs.FileExists(fs.BuildPath(folder, identity & ".step")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".step")
    End If
    If Not doc Is Nothing Then
        If attemptErrorsSaved Then doc.ShowFeatureErrorDialog = attemptOldErrors
        app.CloseDoc doc.GetTitle()
    End If
    Set doc = Nothing
    If Not loadedDocs Is Nothing Then
        For Each title In loadedDocs
            app.CloseDoc CStr(title)
        Next title
    End If
    Set loadedDocs = Nothing
    On Error GoTo ReportFailed
    GoSub PersistRow
    AppendLog folder, currentIdentity, "recipe complete: " & status, 0, 0, MitigationText()
    Exit Sub
CleanupFailed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = step
    AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
    message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
    status = "failed"
    files = "[]"
    keepFiles = False
    GoSub PersistRow
    Resume Next
ReportFailed:
    ' Propagate reporting failures to main's final visible error, never swallow them.
    Err.Raise Err.Number, "RunDesign reporting", Err.Description
PersistRow:
    elapsed = Timer - started
    If elapsed < 0 Then elapsed = elapsed + 86400#
    resultRow = "{""id"":" & Quote(identity) & ",""status"":" & Quote(status) & _
        ",""error"":" & Quote(CleanError(message)) & ",""files"":" & files & _
        ",""app"":""SolidWorks"",""version"":" & Quote(version) & _
        ",""build"":" & Quote(build) & ",""mitigations"":" & MitigationJson() & ",""seconds"":" & Replace(Format$(elapsed, "0.0000"), ",", ".")
    If (status = "ok" Or keepFiles) And Len(placementReport) > 0 Then resultRow = resultRow & ",""placements"":" & Quote(CleanError(placementReport))
    If (status = "ok" Or keepFiles) And Len(limitNotes) > 0 Then resultRow = resultRow & ",""limits"":" & Quote(CleanError(limitNotes))
    If (status = "ok" Or keepFiles) And limitDegraded Then resultRow = resultRow & ",""degraded"":true"
    If CandidateCount(index) > 0 And status <> "not_scripted" Then
        resultRow = resultRow & ",""probes"":[" & probesJson & "],""probe_kept"":" & IIf(Len(probeKept) > 0, Quote(probeKept), "null")
    End If
    resultRow = resultRow & "}"
    resultRows = priorRows & resultRow
    WriteUtf8 folder & "\results.json", "[" & resultRows & "]"
    Return
End Sub

Private Function ReadUtf8(ByVal path As String) As String
    Dim stream As Object
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2
    stream.Charset = "utf-8"
    stream.Open
    stream.LoadFromFile path
    ReadUtf8 = stream.ReadText
    stream.Close
End Function

Private Function JsonRowValue(ByVal row As String, ByVal key As String) As String
    ' The string value of a top-level key of one results.json row (rows are written by this builder).
    Dim i As Long, depth As Long, c As String, token As String, j As Long, isKey As Boolean
    i = 1
    Do While i <= Len(row)
        c = Mid$(row, i, 1)
        If c = "{" Then
            depth = depth + 1
        ElseIf c = "}" Then
            depth = depth - 1
        ElseIf c = Chr$(34) Then
            token = ""
            i = i + 1
            Do While i <= Len(row)
                c = Mid$(row, i, 1)
                If c = "\" Then
                    i = i + 1
                    token = token & Mid$(row, i, 1)
                ElseIf c = Chr$(34) Then
                    Exit Do
                Else
                    token = token & c
                End If
                i = i + 1
            Loop
            j = i + 1
            Do While j <= Len(row) And Mid$(row, j, 1) = " "
                j = j + 1
            Loop
            isKey = (depth = 1 And Mid$(row, j, 1) = ":")
            If isKey And token = key Then
                j = j + 1
                Do While j <= Len(row) And Mid$(row, j, 1) = " "
                    j = j + 1
                Loop
                If Mid$(row, j, 1) = Chr$(34) Then
                    j = j + 1
                    Do While j <= Len(row)
                        c = Mid$(row, j, 1)
                        If c = "\" Then
                            j = j + 1
                            JsonRowValue = JsonRowValue & Mid$(row, j, 1)
                        ElseIf c = Chr$(34) Then
                            Exit Do
                        Else
                            JsonRowValue = JsonRowValue & c
                        End If
                        j = j + 1
                    Loop
                End If
                Exit Function
            End If
        End If
        i = i + 1
    Loop
End Function

Private Sub FindBuilt(ByVal parent As String, ByVal ownName As String, ByVal version As String, ByVal build As String)
    ' Recipes that were ok on this exact SolidWorks version and build in a sibling output folder.
    Dim fs As Object, sub1 As Object, text As String, i As Long, depth As Long, start As Long
    Dim inString As Boolean, c As String, row As String, identity As String
    Set fs = CreateObject("Scripting.FileSystemObject")
    On Error Resume Next
    For Each sub1 In fs.GetFolder(parent).SubFolders
        If InStr(1, sub1.Name, "FixtureBuilder-SolidWorks-", vbTextCompare) = 1 And sub1.Name <> ownName Then
            If fs.FileExists(fs.BuildPath(sub1.Path, "results.json")) Then
                text = ""
                text = ReadUtf8(fs.BuildPath(sub1.Path, "results.json"))
                depth = 0: inString = False
                For i = 1 To Len(text)
                    c = Mid$(text, i, 1)
                    If inString Then
                        If c = "\" Then
                            i = i + 1
                        ElseIf c = Chr$(34) Then
                            inString = False
                        End If
                    ElseIf c = Chr$(34) Then
                        inString = True
                    ElseIf c = "{" Then
                        depth = depth + 1
                        If depth = 1 Then start = i
                    ElseIf c = "}" Then
                        depth = depth - 1
                        If depth = 0 Then
                            row = Mid$(text, start, i - start + 1)
                            identity = JsonRowValue(row, "id")
                            If Len(identity) > 0 And JsonRowValue(row, "status") = "ok" And JsonRowValue(row, "build") = build And JsonRowValue(row, "version") = version Then skipBuilt(identity) = sub1.Name
                        End If
                    End If
                Next i
            End If
        End If
    Next sub1
    On Error GoTo 0
End Sub

Private Sub BeginUnit(ByVal folder As String, ByVal identity As String, ByVal candidate As String)
    ' Crash guard: the marker (recipe, candidate or "-", step label, SolidWorks version, build) is written and closed before the risky
    ' work, then the log line; ClearMarker removes it when the attempt ends, trapped failure or not. A crash leaves it behind.
    Dim channel As Integer, shown As String
    shown = IIf(Len(candidate) > 0, candidate, "-")
    channel = FreeFile
    Open folder & "\inprogress.txt" For Output As #channel
    Print #channel, identity & vbTab & shown & vbTab & "attempt" & vbTab & runVersion & vbTab & runBuild
    Close #channel
    AppendLog folder, identity, "start", 0, 0, "start " & identity & " candidate " & shown
End Sub

Private Sub ClearMarker(ByVal folder As String)
    Dim fs As Object
    On Error Resume Next
    Set fs = CreateObject("Scripting.FileSystemObject")
    If fs.FileExists(folder & "\inprogress.txt") Then fs.DeleteFile folder & "\inprogress.txt", True
    Err.Clear
End Sub

Private Sub ScanCrashes(ByVal parent As String, ByVal ownName As String, ByVal folder As String, ByVal version As String, ByVal build As String)
    ' Crash guard: an inprogress.txt left in a sibling output folder means that attempt crashed SolidWorks. It is renamed to crashed.txt
    ' (counted once) and, with the crashed.txt files of older runs, its recipe|candidate is skipped in this run, unless it was recorded on
    ' another SolidWorks version or build.
    Dim fs As Object, sub1 As Object, markerPath As String, knownPath As String, channel As Integer, textLine As String, fresh As Boolean
    Dim fields As Variant, sameBuild As Boolean, unitText As String, found As Boolean, lead As String
    Set crashedUnits = CreateObject("Scripting.Dictionary")
    Set fs = CreateObject("Scripting.FileSystemObject")
    On Error Resume Next
    For Each sub1 In fs.GetFolder(parent).SubFolders
        If InStr(1, sub1.Name, "FixtureBuilder-SolidWorks-", vbTextCompare) = 1 And sub1.Name <> ownName Then
            markerPath = fs.BuildPath(sub1.Path, "inprogress.txt")
            knownPath = fs.BuildPath(sub1.Path, "crashed.txt")
            found = False
            If fs.FileExists(markerPath) Then
                If fs.FileExists(knownPath) Then fs.DeleteFile knownPath, True
                fs.MoveFile markerPath, knownPath
                fresh = True: found = True
            ElseIf fs.FileExists(knownPath) Then
                fresh = False: found = True
            End If
            If found Then
                lead = IIf(fresh, "previous run crashed during ", "known crash (crashed.txt): ")
                channel = FreeFile
                Open knownPath For Input As #channel
                Do While Not EOF(channel)
                    Line Input #channel, textLine
                    fields = Split(textLine, vbTab)
                    If UBound(fields) >= 1 Then
                        sameBuild = True
                        If UBound(fields) >= 3 Then
                            If Len(fields(3)) > 0 And fields(3) <> version Then sameBuild = False
                        End If
                        If UBound(fields) >= 4 Then
                            If Len(fields(4)) > 0 And fields(4) <> build Then sameBuild = False
                        End If
                        unitText = fields(0) & " " & fields(1) & " (in " & sub1.Name & ")"
                        If sameBuild Then
                            If Not crashedUnits.Exists(fields(0) & "|" & fields(1)) Then crashedUnits.Add fields(0) & "|" & fields(1), sub1.Name
                            AppendLog folder, "setup", "crash guard", 0, 0, lead & unitText
                        Else
                            AppendLog folder, "setup", "crash guard", 0, 0, lead & unitText & "; recorded on another SolidWorks version or build, not skipped"
                        End If
                    End If
                Loop
                Close #channel
            End If
        End If
    Next sub1
    Err.Clear
End Sub

Private Sub ResolveSkips(ByVal folder As String)
    ' A skipped part that a recipe which runs needs is rebuilt in this run (its row is an ordinary ok row).
    Dim i As Long, k As Long, changed As Boolean, parts As Variant, found As Long, rebuilt As String, dependency As String
    For i = 0 To DESIGN_COUNT - 1
        If skipBuilt.Exists(DesignId(i)) Then found = found + 1
    Next i
    If found = 0 Then
        AppendLog folder, "setup", "run mode", 0, 0, "run mode: left (no previous results found; building everything)"
        Exit Sub
    End If
    Do
        changed = False
        For i = 0 To DESIGN_COUNT - 1
            If Not skipBuilt.Exists(DesignId(i)) And Len(DependencyIds(i)) > 0 Then
                parts = Split(DependencyIds(i), ",")
                For k = 0 To UBound(parts)
                    dependency = CStr(parts(k))
                    If skipBuilt.Exists(dependency) Then
                        skipBuilt.Remove dependency
                        rebuilt = rebuilt & " " & dependency
                        found = found - 1
                        changed = True
                    End If
                Next k
            End If
        Next i
    Loop While changed
    AppendLog folder, "setup", "run mode", 0, 0, "run mode: left (" & CStr(found) & " skipped as already built on " & BuildLabel() & ")"
    If Len(rebuilt) > 0 Then AppendLog folder, "setup", "run mode", 0, 0, "rebuilt because a recipe in this run needs them:" & rebuilt
End Sub

Private Function BuildLabel() As String
    BuildLabel = runBuild
End Function

Private Sub RecordSkipped(ByVal identity As String, ByVal builtIn As String, ByVal folder As String, ByVal version As String, ByVal build As String)
    Dim row As String
    currentIdentity = identity
    row = "{""id"":" & Quote(identity) & ",""status"":""skipped_built"",""error"":"""",""built_in"":" & Quote(builtIn) & _
        ",""files"":[],""app"":""SolidWorks"",""version"":" & Quote(version) & ",""build"":" & Quote(build) & ",""mitigations"":{},""seconds"":0}"
    If Len(resultRows) > 0 Then resultRows = resultRows & ","
    resultRows = resultRows & row
    WriteUtf8 folder & "\results.json", "[" & resultRows & "]"
    AppendLog folder, identity, "skipped", 0, 0, "built in " & builtIn
End Sub

Private Function CountStatus(ByVal status As String) As Long
    Dim needle As String
    needle = """status"":" & Quote(status) & ",""error"""
    CountStatus = (Len(resultRows) - Len(Replace(resultRows, needle, ""))) \ Len(needle)
End Function

Private Sub AttemptDesign(ByVal index As Long, ByVal folder As String, ByVal saveResult As Boolean)
    ' One build of one recipe in its own new document: the recipe's operations, rebuild, equation and expect checks, and, when
    ' saveResult, the native and STEP/DXF files. Errors propagate to the caller. A probe that is not kept passes saveResult False.
    Dim identity As String, fs As Object, template As String, model As Object, modelErrors As Long, modelWarnings As Long
    Dim native As String, stepFile As String
    identity = currentIdentity
    BeginUnit folder, identity, probeCandidate
    matrixLogged = False
    drivenCount = 0
    Set widthDimension = Nothing
    probeNote = ""
    Set refs = CreateObject("Scripting.Dictionary")
    Set components = CreateObject("Scripting.Dictionary")
    Set stateChecks = New Collection
    Set loadedDocs = New Collection
    ResetAssemblyState
    Set lastFeature = Nothing
    If IsDrawing(index) Then
        template = ResolveTemplate("drawing")
        ' The model is opened first, so the new drawing is the active document afterwards.
        step = identity & ": model open"
        Set model = app.OpenDoc6(folder & "\" & DrawingModel(index) & ".sldprt", swDocPART, swOpenDocOptions_Silent, "", modelErrors, modelWarnings)
        If modelErrors <> 0 Then Err.Raise 5, , "SolidWorks OpenDoc6 error " & CStr(modelErrors) & " opening the drawing model"
        Require model, "The drawing model could not be opened"
        loadedDocs.Add model.GetTitle()
    Else
        template = ResolveTemplate(IIf(IsAssembly(index), "assembly", "part"))
    End If
    Set doc = app.NewDocument(template, 0, 0#, 0#)
    If doc Is Nothing Then Err.Raise 5, , "Template could not be opened. Paths tried: " & template
    If IsDrawing(index) Then AppendLog folder, currentIdentity, "option", 0, 0, "drawing template: " & CreateObject("Scripting.FileSystemObject").GetFileName(template)
    attemptOldErrors = doc.ShowFeatureErrorDialog
    attemptErrorsSaved = True
    doc.ShowFeatureErrorDialog = False
    kFailure = ""
    BuildDesign index
    If Not IsDrawing(index) Then
        If Not doc.EditRebuild3() Then Err.Raise 5, , "Rebuild failed"
    End If
    ' Round 23, kfactor-continue-diagnostic: the K-factor could not be set, the recipe was carried on to here and builds without a further error.
    ' Nothing is saved; the error starts with the K-factor failure (the handlers put it in front).
    If Len(kFailure) > 0 Then Err.Raise 5, , "the later features then built without error; nothing was saved"
    VerifyEquations
    If IsAssembly(index) Then PlacementChecks index
    If Not IsAssembly(index) And Not IsDrawing(index) Then VerifyDesign index
    Set fs = CreateObject("Scripting.FileSystemObject")
    native = identity & IIf(IsDrawing(index), ".slddrw", IIf(IsAssembly(index), ".sldasm", ".sldprt"))
    stepFile = identity & IIf(IsDrawing(index), ".dxf", ".step")
    attemptFiles = "[]"
    If Not saveResult Then Exit Sub
    BlankProperties
    SaveFile fs.BuildPath(folder, native)
    If IsDrawing(index) Then
        step = identity & ": dxf export"
        ExportDrawing fs.BuildPath(folder, stepFile)
    Else
        BlankProperties
        SaveFile fs.BuildPath(folder, stepFile)
        step = identity & ": step header"
        If StepHeaderGuard(fs.BuildPath(folder, stepFile)) Then AppendLog folder, identity, "step header", 0, 0, "step header: rewritten"
    End If
    If stateChecks.Count > 0 Then
        ' Close the assembly, reopen the saved file and read its states back.
        step = identity & ": saved-file check"
        app.CloseDoc doc.GetTitle()
        Set doc = Nothing
        AppendLog folder, currentIdentity, "saved-file check", 0, 0, CheckSavedStates(fs.BuildPath(folder, native))
    End If
    attemptFiles = "[" & Quote(native) & "," & Quote(stepFile) & extraFiles & "]"
End Sub

Private Function TryAttempt(ByVal index As Long, ByVal folder As String, ByVal saveResult As Boolean) As String
    ' AttemptDesign with the error trapped: "" on success, else the step, line and description of the failure.
    Dim failureLine As Long, failureNumber As Long, failureDescription As String, failureStep As String
    On Error GoTo Failed
    helixStartKnown = False
    helixEndKnown = False
    AttemptDesign index, folder, saveResult
    Exit Function
Failed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = step
    AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
    TryAttempt = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
    If Len(kFailure) > 0 Then TryAttempt = kFailure & "; " & TryAttempt
End Function

Private Sub ReleaseAttempt(ByVal folder As String)
    ' Close, unsaved, what one probe left open, so that the next candidate starts in a fresh document.
    Dim title As Variant
    On Error GoTo Failed
    If doc Is Nothing Then entityModeSaved = False
    EndEntity
    If Not doc Is Nothing Then
        If attemptErrorsSaved Then doc.ShowFeatureErrorDialog = attemptOldErrors
        app.CloseDoc doc.GetTitle()
    End If
    Set doc = Nothing
    attemptErrorsSaved = False
    If Not loadedDocs Is Nothing Then
        For Each title In loadedDocs
            app.CloseDoc CStr(title)
        Next title
    End If
    Set loadedDocs = Nothing
    Exit Sub
Failed:
    AppendLog folder, currentIdentity, "release documents", Erl, Err.Number, Err.Description
    Set doc = Nothing
    Set loadedDocs = Nothing
    attemptErrorsSaved = False
End Sub

Private Sub DeleteResultFiles(ByVal folder As String, ByVal identity As String)
    Dim fs As Object, extension As Variant
    Set fs = CreateObject("Scripting.FileSystemObject")
    For Each extension In Array(".sldprt", ".sldasm", ".slddrw", ".dxf", ".step")
        If fs.FileExists(fs.BuildPath(folder, identity & CStr(extension))) Then fs.DeleteFile fs.BuildPath(folder, identity & CStr(extension))
    Next extension
End Sub

Private Function ProbeEntry(ByVal itemLabel As String, ByVal passed As Boolean, ByVal errorText As String, ByVal noteText As String) As String
    ' One results.json probes entry inside the portal's limits: name 60, error 300 characters (note 300 too).
    ProbeEntry = "{""name"":" & Quote(Left$(itemLabel, 60)) & ",""ok"":" & IIf(passed, "true", "false") & ",""error"":" & Quote(Left$(CleanError(errorText), 300))
    If Len(noteText) > 0 Then ProbeEntry = ProbeEntry & ",""note"":" & Quote(Left$(CleanError(noteText), 300))
    ProbeEntry = ProbeEntry & "}"
End Function

Private Sub RunProbes(ByVal index As Long, ByVal folder As String, ByVal started As Double, ByRef status As String, ByRef message As String, ByRef files As String)
    ' Probe mode: each candidate approach of the recipe is built in its own fresh document. The first that passes is saved (its files are
    ' the recipe's); the others are built only to record whether they pass. After the first success no probe starts once the recipe has
    ' used PROBE_SECONDS. probesJson / probeKept go into the recipe's results.json row.
    Dim count As Long, k As Long, name As String, failure As String, kept As Boolean, elapsed As Double, entry As String, summary As String
    Dim keptMitigations As Object, keptPrimary As Object, keptFallback As Object
    count = CandidateCount(index)
    probesJson = ""
    probeKept = ""
    status = "failed"
    For k = 1 To count
        name = CandidateName(index, k)
        elapsed = Timer - started
        If elapsed < 0 Then elapsed = elapsed + 86400#
        If kept And elapsed > PROBE_SECONDS Then
            failure = "skipped: the recipe had already used " & CStr(CLng(elapsed)) & " s (limit " & CStr(PROBE_SECONDS) & " s for probes after the first success)"
            entry = ProbeEntry(name, False, failure, "")
            AppendLog folder, currentIdentity, "probe", 0, 0, "probe " & currentIdentity & " candidate " & CStr(k) & " " & name & ": " & failure
        ElseIf crashedUnits.Exists(currentIdentity & "|" & name) Then
            failure = "crashed SolidWorks in " & CStr(crashedUnits(currentIdentity & "|" & name)) & " (skipped)"
            entry = ProbeEntry(name, False, failure, "")
            AppendLog folder, currentIdentity, "probe", 0, 0, "probe " & currentIdentity & " candidate " & CStr(k) & " " & name & ": " & failure
            If Len(summary) > 0 Then summary = summary & " | "
            summary = summary & name & ": " & failure
        Else
            probeCandidate = name
            If k > 1 Then
                ' The mitigation counters of a recipe are the kept candidate's (or the last one's when none passes).
                Set mitigations = CreateObject("Scripting.Dictionary")
                Set primaryFailures = CreateObject("Scripting.Dictionary")
                Set fallbackSuccesses = CreateObject("Scripting.Dictionary")
            End If
            failure = TryAttempt(index, folder, Not kept)
            ReleaseAttempt folder
            ClearMarker folder
            probeCandidate = ""
            If Len(failure) = 0 Then
                entry = ProbeEntry(name, True, "", probeNote)
                AppendLog folder, currentIdentity, "probe", 0, 0, "probe " & currentIdentity & " candidate " & CStr(k) & " " & name & ": ok"
                If Not kept Then
                    kept = True
                    probeKept = Left$(name, 60)
                    files = attemptFiles
                    Set keptMitigations = mitigations
                    Set keptPrimary = primaryFailures
                    Set keptFallback = fallbackSuccesses
                End If
            Else
                entry = ProbeEntry(name, False, failure, probeNote)
                AppendLog folder, currentIdentity, "probe", 0, 0, "probe " & currentIdentity & " candidate " & CStr(k) & " " & name & ": failed " & failure
                If Len(summary) > 0 Then summary = summary & " | "
                summary = summary & name & ": " & failure
                If Not kept Then DeleteResultFiles folder, currentIdentity
            End If
        End If
        If k <= 20 Then
            If Len(probesJson) > 0 Then probesJson = probesJson & ","
            probesJson = probesJson & entry
        End If
    Next k
    If kept Then
        status = "ok"
        Set mitigations = keptMitigations
        Set primaryFailures = keptPrimary
        Set fallbackSuccesses = keptFallback
    Else
        message = "Every candidate failed: " & summary
    End If
End Sub

Private Sub ReportCleanupError(ByVal folder As String, ByRef finalMessage As String)
    Dim number As Long, lineNumber As Long, description As String, failedStep As String
    lineNumber = Erl: number = Err.Number: description = Err.Description: failedStep = step
    finalMessage = failedStep & " (line " & CStr(lineNumber) & "): " & description
    If Len(folder) > 0 Then AppendLog folder, currentIdentity, failedStep, lineNumber, number, description
End Sub

Private Function TryTopologySelect(ByVal topology As SldWorks.Entity, ByVal append As Boolean, ByVal data As Object) As Boolean
    ' Only the original call is trapped; fallback errors retain their own diagnostics.
    On Error GoTo Failed
    TryTopologySelect = topology.Select4(append, data)
    Exit Function
Failed:
    TryTopologySelect = False
End Function

Private Sub RecordMitigation(ByVal name As String, Optional ByVal primaryFailed As Boolean = False, Optional ByVal always As Boolean = False)
    ' Mitigations log on every revision (SolidWorks 2023 hit the 2026 failures too).
    If Not mitigations.Exists(name) Then mitigations.Add name, 0
    mitigations(name) = mitigations(name) + 1
    If primaryFailed Then
        If Not primaryFailures.Exists(name) Then primaryFailures.Add name, 0
        If Not fallbackSuccesses.Exists(name) Then fallbackSuccesses.Add name, 0
        primaryFailures(name) = primaryFailures(name) + 1
    End If
End Sub

Private Function MitigationText() As String
    Dim name As Variant, entries As String
    For Each name In mitigations.Keys
        If Len(entries) > 0 Then entries = entries & " "
        entries = entries & CStr(name) & "=" & CStr(mitigations(name))
        If primaryFailures.Exists(name) Then
            entries = entries & ",primary-failed=" & CStr(primaryFailures(name)) & ",fallback-ok=" & CStr(fallbackSuccesses(name))
        End If
    Next name
    If Len(entries) = 0 Then entries = "none"
    MitigationText = "mitigations: " & entries
End Function

Private Function MitigationJson() As String
    Dim name As Variant, entries As String, counts As String
    For Each name In mitigations.Keys
        If Len(entries) > 0 Then entries = entries & ","
        counts = "{""count"":" & CStr(mitigations(name))
        If primaryFailures.Exists(name) Then
            counts = counts & ",""primary_failed"":" & CStr(primaryFailures(name)) & ",""fallback_ok"":" & CStr(fallbackSuccesses(name))
        End If
        entries = entries & Quote(CStr(name)) & ":" & counts & "}"
    Next name
    MitigationJson = "{" & entries & "}"
End Function

Private Sub AppendLog(ByVal folder As String, ByVal identity As String, ByVal failedStep As String, ByVal lineNumber As Long, ByVal errorNumber As Long, ByVal description As String)
    Dim channel As Integer
    channel = FreeFile
    Open folder & "\FixtureBuilder.log" For Append As #channel
    Print #channel, Format$(Now, "yyyy-mm-dd hh:nn:ss") & " builder=" & BUILDER_VERSION & " recipe=" & PrivacyScrub(identity) & _
        " step=" & PrivacyScrub(failedStep) & " Erl=" & CStr(lineNumber) & " Err.Number=" & CStr(errorNumber) & _
        " Err.Description=" & Replace(Replace(CleanError(description), vbCr, "\r"), vbLf, "\n")
    Close #channel
End Sub

Private Function TryTemplate(ByVal path As String, ByRef tried As String) As String
    Dim fs As Object
    Set fs = CreateObject("Scripting.FileSystemObject")
    If Len(tried) > 0 Then tried = tried & "; "
    tried = tried & path
    If fs.FileExists(path) Then TryTemplate = path
End Function

Private Function ResolveTemplate(ByVal kind As String) As String
    Dim override As String, preference As Long, filename As String, extension As String
    Dim tried As String, candidate As String, defaultTemplate As String, folders As String
    Dim fs As Object, install As String, language As String, folder As Variant, match As String
    Set fs = CreateObject("Scripting.FileSystemObject")
    Select Case kind
        Case "part"
            override = TEMPLATE_PART: preference = swDefaultTemplatePart: filename = "part.prtdot"
        Case "assembly"
            override = TEMPLATE_ASSEMBLY: preference = swDefaultTemplateAssembly: filename = "assem.asmdot"
        Case "drawing"
            override = TEMPLATE_DRAWING: preference = swDefaultTemplateDrawing: filename = "drawing.drwdot"
    End Select
    If Len(override) > 0 Then
        candidate = TryTemplate(override, tried)
        If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    defaultTemplate = app.GetUserPreferenceStringValue(preference)
    If Len(defaultTemplate) > 0 Then
        candidate = TryTemplate(defaultTemplate, tried)
        If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    folders = app.GetUserPreferenceStringValue(swFileLocationsDocumentTemplates)
    install = app.GetExecutablePath()
    If LCase$(fs.GetExtensionName(install)) = "exe" Then install = fs.GetParentFolderName(install)
    language = fs.BuildPath(fs.BuildPath(install, "lang"), app.GetCurrentLanguage())
    folders = folders & ";" & language & ";" & fs.BuildPath(language, "Tutorial")
    extension = fs.GetExtensionName(filename)
    For Each folder In Split(folders, ";")
        folder = Trim$(CStr(folder))
        If Len(folder) > 0 Then
            candidate = TryTemplate(fs.BuildPath(folder, filename), tried)
            If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
            match = fs.BuildPath(folder, "*." & extension)
            If Len(tried) > 0 Then tried = tried & "; "
            tried = tried & match
            If fs.FolderExists(folder) Then
                match = Dir$(match)
                Do While Len(match) > 0
                    candidate = TryTemplate(fs.BuildPath(folder, match), tried)
                    If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
                    match = Dir$()
                Loop
            End If
        End If
    Next folder
    Err.Raise 5, , kind & " template unavailable. Paths tried: " & tried
End Function

Private Sub Require(ByVal value As Object, ByVal message As String)
    If value Is Nothing Then Err.Raise 5, , message
End Sub

Private Sub SaveFile(ByVal path As String)
    Dim errors As Long, warnings As Long, success As Boolean
    success = doc.Extension.SaveAs(path, 0, 1, Nothing, errors, warnings)
    If Not success Or errors <> 0 Then Err.Raise 5, , "SolidWorks SaveAs error " & CStr(errors)
    ExportGuard path
    RecordReadback
End Sub


Private Sub ExportGuard(ByVal path As String)
    ' Right after SolidWorks writes a DXF or a PDF the builder made: a DXF is text and is scrubbed like one; a PDF is scanned for the names (not
    ' rewritten). A PDF with a name in it, a file over 4 MB (too large to check) or one that cannot be read is deleted and the row fails. The
    ' .sld* files are compressed and are not scanned (the stamp in them is documented); a STEP file has its own guard.
    Dim fs As Object, ext As String, text As String, cleaned As String, problem As String
    Set fs = CreateObject("Scripting.FileSystemObject")
    ext = LCase$(fs.GetExtensionName(path))
    If ext <> "dxf" And ext <> "pdf" Then Exit Sub
    If Not fs.FileExists(path) Then Exit Sub
    On Error Resume Next
    If ext = "dxf" Then
        text = SweepRead(path)
        If Err.Number = 0 Then
            cleaned = PrivacyScrub(text)
            If cleaned <> text Then SweepWrite path, cleaned
        End If
    ElseIf StrayHasNeedle(path) Then
        problem = "carried a personal name"
    End If
    If Err.Number <> 0 Then
        problem = "could not be checked"
        If InStr(Err.Description, "size cap") > 0 Then problem = "too large to check (over 4 MB)"
    End If
    Err.Clear
    On Error GoTo 0
    If Len(problem) > 0 Then
        If Not SweepDelete(fs, path) Then SweepTruncate fs, path
        Err.Raise 5, , "privacy: " & ext & " " & problem
    End If
End Sub

Private Function SummaryStatus(ByVal field As Long) As String
    ' Ours (Fixture Builder), blank, or written by SolidWorks. Never a value that is not ours.
    Dim value As String, result As String
    On Error Resume Next
    value = CStr(doc.SummaryInfo(field))
    If Err.Number <> 0 Then
        Err.Clear
        result = "not read"
    ElseIf Len(Trim$(value)) = 0 Then
        result = "blank"
    ElseIf value = NEUTRAL_VALUE Then
        result = NEUTRAL_VALUE
    Else
        result = "set by SolidWorks (redacted)"
    End If
    SummaryStatus = result
End Function

Private Function StatusRank(ByVal status As String) As Long
    Dim rank As Long
    Select Case status
        Case "blank": rank = 1
        Case NEUTRAL_VALUE: rank = 2
        Case "set by SolidWorks (redacted)": rank = 3
        Case Else: rank = 0
    End Select
    StatusRank = rank
End Function

Private Sub RecordReadback()
    Dim field As Long, status As String
    For field = 2 To 5
        status = SummaryStatus(field)
        If StatusRank(status) > StatusRank(rbStatus(field)) Then rbStatus(field) = status
    Next field
End Sub

Private Function ReadbackText() As String
    Dim field As Long, labels As Variant, text As String, status As String
    labels = Array("author", "keywords", "comment", "savedby")
    For field = 2 To 5
        status = rbStatus(field)
        If Len(status) = 0 Then status = "not read"
        text = text & " " & CStr(labels(field - 2)) & "=" & status
    Next field
    ReadbackText = "summary info read-back after save:" & text
End Function

Private Function TemplateRefusal() As String
    Dim kind As Variant, path As String, result As String
    For Each kind In Array("part", "assembly", "drawing")
        If Len(result) = 0 Then
            path = ""
            On Error Resume Next
            path = ResolveTemplate(CStr(kind))
            Err.Clear
            On Error GoTo 0
            If Len(path) > 0 Then result = PersonalTemplateReason(CStr(kind), path)
        End If
    Next kind
    TemplateRefusal = result
End Function

Private Function NoticeStep(ByVal launched As Boolean) As String
    ' "" means Cancel: nothing is built. Otherwise the line for the log: whether the notice was shown, and the answer.
    Dim note As String
    If launched Then
        note = "user name notice: shown by the launcher, answer " & GetSetting("DutchmanFixtures", "SolidWorksBuilder", "NoticeAnswer", "OK")
    ElseIf IsUnattended() Then
        note = "user name notice: not shown (unattended run)"
    ElseIf MsgBox(UserNameNotice(), vbOKCancel + vbInformation, "SolidWorks fixtures") = vbOK Then
        note = "user name notice: shown, answer OK"
    End If
    NoticeStep = note
End Function

Private Function SweepText(ByVal path As String, ByVal charset As String) As String
    Dim stream As Object, text As String
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2
    stream.Charset = charset
    stream.Open
    stream.LoadFromFile path
    text = stream.ReadText
    stream.Close
    SweepText = text
End Function

Private Function SweepReencodes(ByVal text As String, ByRef bytes As Variant) As Boolean
    ' True when the text, encoded as UTF-8, is byte for byte the file: the file really was UTF-8.
    Dim stream As Object, again As Variant, i As Long, same As Boolean
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2
    stream.Charset = "utf-8"
    stream.Open
    stream.WriteText text
    stream.Position = 0
    stream.Type = 1
    stream.Position = 3
    again = stream.Read
    stream.Close
    same = (UBound(again) = UBound(bytes))
    If same Then
        For i = 0 To UBound(bytes)
            If again(i) <> bytes(i) Then same = False: Exit For
        Next i
    End If
    SweepReencodes = same
End Function

Private Function SweepRead(ByVal path As String) As String
    ' The file as text, in the encoding it was written in (left in sweepEncoding): UTF-16 or UTF-8 with a byte-order mark, UTF-8 without
    ' one, else the ANSI codepage the builder's own log is written in. A file over 4 MB, NUL bytes without a UTF-16 mark, or any decode
    ' error raises: the caller counts that as a hit (truncate or delete), never as clean.
    Dim stream As Object, bytes As Variant, size As Long, text As String, i As Long, channel As Integer
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 1
    stream.Open
    stream.LoadFromFile path
    size = stream.Size
    If size > 4194304 Then Err.Raise 5, , "over the sweep size cap"
    If size = 0 Then
        stream.Close
        sweepEncoding = "utf-8"
        SweepRead = ""
        Exit Function
    End If
    bytes = stream.Read
    stream.Close
    If size >= 2 And bytes(0) = 255 And bytes(1) = 254 Then
        sweepEncoding = "utf-16-le-bom"
        SweepRead = SweepText(path, "unicode")
        Exit Function
    End If
    If size >= 2 And bytes(0) = 254 And bytes(1) = 255 Then
        sweepEncoding = "utf-16-be-bom"
        SweepRead = SweepText(path, "unicodeFFFE")
        Exit Function
    End If
    If size >= 3 Then
        If bytes(0) = 239 And bytes(1) = 187 And bytes(2) = 191 Then
            sweepEncoding = "utf-8-bom"
            SweepRead = SweepText(path, "utf-8")
            Exit Function
        End If
    End If
    For i = 0 To UBound(bytes)
        If bytes(i) = 0 Then Err.Raise 5, , "NUL bytes without a UTF-16 byte-order mark"
    Next i
    text = SweepText(path, "utf-8")
    If SweepReencodes(text, bytes) Then
        sweepEncoding = "utf-8"
        SweepRead = text
        Exit Function
    End If
    sweepEncoding = "ansi"
    channel = FreeFile
    Open path For Binary Access Read As #channel
    text = Space$(LOF(channel))
    Get #channel, , text
    Close #channel
    SweepRead = text
End Function

Private Sub SweepWrite(ByVal path As String, ByVal text As String)
    ' Back in the encoding SweepRead found (never a different one).
    Dim stream As Object, channel As Integer, fs As Object
    Select Case sweepEncoding
        Case "utf-8"
            WriteUtf8 path, text
        Case "utf-8-bom", "utf-16-le-bom", "utf-16-be-bom"
            Set stream = CreateObject("ADODB.Stream")
            stream.Type = 2
            If sweepEncoding = "utf-16-le-bom" Then
                stream.Charset = "unicode"
            ElseIf sweepEncoding = "utf-16-be-bom" Then
                stream.Charset = "unicodeFFFE"
            Else
                stream.Charset = "utf-8"
            End If
            stream.Open
            stream.WriteText text
            stream.SaveToFile path, 2
            stream.Close
        Case Else
            Set fs = CreateObject("Scripting.FileSystemObject")
            If fs.FileExists(path) Then fs.DeleteFile path, True
            channel = FreeFile
            Open path For Binary Access Write As #channel
            Put #channel, , text
            Close #channel
    End Select
End Sub

Private Function StepStrings(ByVal text As String) As Object
    Dim regex As Object
    Set regex = CreateObject("VBScript.RegExp")
    regex.Global = True
    regex.Pattern = "'((?:[^']|'')*)'"
    Set StepStrings = regex.Execute(text)
End Function

Private Function StepArgs(ByVal body As String) As Variant
    ' The top-level arguments of a STEP entity (a comma inside quotes or parentheses does not split), as an array.
    Dim i As Long, ch As String, depth As Long, quoted As Boolean, current As String, joined As String
    i = 1
    Do While i <= Len(body)
        ch = Mid$(body, i, 1)
        If quoted Then
            current = current & ch
            If ch = "'" Then
                If Mid$(body, i + 1, 1) = "'" Then
                    current = current & "'"
                    i = i + 1
                Else
                    quoted = False
                End If
            End If
        ElseIf ch = "'" Then
            quoted = True
            current = current & ch
        ElseIf ch = "," And depth = 0 Then
            joined = joined & current & Chr$(1)
            current = ""
        Else
            If ch = "(" Then depth = depth + 1
            If ch = ")" Then depth = depth - 1
            current = current & ch
        End If
        i = i + 1
    Loop
    StepArgs = Split(joined & current, Chr$(1))
End Function

Private Function StepFieldBad(ByVal field As String) As Boolean
    ' True when an author or organization field holds anything but nothing or the neutral name.
    Dim found As Object, i As Long, bad As Boolean
    Set found = StepStrings(field)
    For i = 0 To found.Count - 1
        If Len(found(i).SubMatches(0)) > 0 And found(i).SubMatches(0) <> NEUTRAL_VALUE Then bad = True
    Next i
    StepFieldBad = bad
End Function

Private Function StepHeaderProblem(ByRef args As Variant) As Boolean
    Dim name As Object, problem As Boolean
    If UBound(args) < 3 Then
        problem = True
    Else
        Set name = StepStrings(CStr(args(0)))
        If name.Count = 0 Then
            problem = True
        ElseIf InStr(name(0).SubMatches(0), "\") > 0 Or InStr(name(0).SubMatches(0), "/") > 0 Then
            problem = True
        ElseIf StepFieldBad(CStr(args(2))) Or StepFieldBad(CStr(args(3))) Then
            problem = True
        End If
    End If
    StepHeaderProblem = problem
End Function

Private Function ReadLatin1(ByVal path As String, ByVal cap As Long) As String
    ' Latin-1 maps one byte to one character: the text is the file's bytes (searched, or rewritten byte for byte). Over the cap raises.
    Dim stream As Object, text As String
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2
    stream.Charset = "iso-8859-1"
    stream.Open
    stream.LoadFromFile path
    If stream.Size > cap Then Err.Raise 5, , "over the size cap"
    text = stream.ReadText
    stream.Close
    ReadLatin1 = text
End Function

Private Function StepReadLatin1(ByVal path As String) As String
    StepReadLatin1 = ReadLatin1(path, 50000000)
End Function

Private Function StepHeaderGuard(ByVal path As String) As Boolean
    ' After every STEP export: in the first 4 KB FILE_NAME must be a bare file name and the author and organization empty (or neutral).
    ' Otherwise those fields are rewritten in the file. True when it rewrote; raises when it cannot read or rewrite, so the row fails.
    Dim text As String, regex As Object, found As Object, args As Variant, first As Object, bare As String, i As Long, rebuilt As String
    Dim stream As Object, entity As String, again As Variant
    text = StepReadLatin1(path)
    Set regex = CreateObject("VBScript.RegExp")
    regex.Pattern = "FILE_NAME\s*\(([\s\S]*?)\)\s*;"
    Set found = regex.Execute(Left$(text, 4096))
    If found.Count = 0 Then Err.Raise 5, , "step header: no FILE_NAME in the first 4 KB"
    entity = found(0).Value
    args = StepArgs(found(0).SubMatches(0))
    If Not StepHeaderProblem(args) Then Exit Function
    Set first = StepStrings(CStr(args(0)))
    If first.Count > 0 Then bare = first(0).SubMatches(0)
    If InStrRev(bare, "\") > 0 Then bare = Mid$(bare, InStrRev(bare, "\") + 1)
    If InStrRev(bare, "/") > 0 Then bare = Mid$(bare, InStrRev(bare, "/") + 1)
    args(0) = "'" & bare & "'"
    For i = 2 To 3
        If UBound(args) >= i Then
            If StepFieldBad(CStr(args(i))) Then args(i) = "('')"
        End If
    Next i
    rebuilt = "FILE_NAME(" & Join(args, ",") & ");"
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2
    stream.Charset = "iso-8859-1"
    stream.Open
    stream.WriteText Replace(text, entity, rebuilt, 1, 1)
    stream.SaveToFile path, 2
    stream.Close
    text = StepReadLatin1(path)
    Set found = regex.Execute(Left$(text, 4096))
    If found.Count = 0 Then Err.Raise 5, , "step header: the rewrite did not take"
    again = StepArgs(found(0).SubMatches(0))
    If StepHeaderProblem(again) Then Err.Raise 5, , "step header: the rewrite did not take"
    StepHeaderGuard = True
End Function

Private Function BytesAsLatin1(ByVal text As String, ByVal charset As String) As String
    ' The text encoded in the charset (utf-8 or unicode = UTF-16-LE), one character per byte; any byte-order mark dropped.
    Dim stream As Object, bytes As Variant, i As Long, skip As Long, result As String
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2
    stream.Charset = charset
    stream.Open
    stream.WriteText text
    stream.Position = 0
    stream.Type = 1
    If charset = "utf-8" Then skip = 3
    If charset = "unicode" Then skip = 2
    stream.Position = skip
    If stream.Size > skip Then
        bytes = stream.Read
        For i = 0 To UBound(bytes)
            result = result & ChrW(bytes(i))
        Next i
    End If
    stream.Close
    BytesAsLatin1 = result
End Function

Private Function AnsiAsLatin1(ByVal text As String) As String
    ' The single-byte ANSI form (empty when a character does not fit in one byte).
    Dim i As Long, result As String, ok As Boolean
    ok = True
    For i = 1 To Len(text)
        If AscW(Mid$(text, i, 1)) < 0 Or AscW(Mid$(text, i, 1)) > 255 Then ok = False
    Next i
    If ok Then
        For i = 1 To Len(text)
            result = result & ChrW(Asc(Mid$(text, i, 1)) And 255)
        Next i
    End If
    AnsiAsLatin1 = result
End Function

Private Function AsciiLower(ByVal text As String) As String
    ' Only A-Z become a-z (LCase$ on the bytes of a file would also change the bytes C0 to DE, which are parts of other characters).
    Dim code As Long
    For code = 65 To 90
        text = Replace(text, Chr$(code), Chr$(code + 32), 1, -1, vbBinaryCompare)
    Next code
    AsciiLower = text
End Function

Private Function NeedleInBytes(ByVal data As String, ByVal needle As String, ByVal wide As Boolean, ByVal word As Boolean) As Boolean
    ' The needle's bytes (one character each) in the file's bytes (the data and the needle with A-Z folded): a word-matched needle (word, decided
    ' on the DECODED name, never on its encoded bytes) with no ASCII letter or digit next to it, any other with a path separator on both sides.
    ' A UTF-16 character is two bytes, so "next to" is two bytes there.
    Dim pos As Long, unit As Long, before As String, after As String, found As Boolean
    unit = 1
    If wide Then unit = 2
    If Len(needle) > 0 Then
        pos = InStr(1, data, needle, vbBinaryCompare)
        Do While pos > 0 And Not found
            before = ""
            after = ""
            If pos > unit Then before = Mid$(data, pos - unit, 1)
            If pos + Len(needle) <= Len(data) Then after = Mid$(data, pos + Len(needle), 1)
            If word Then
                If (Len(before) = 0 Or Not IsAsciiAlnum(before)) And (Len(after) = 0 Or Not IsAsciiAlnum(after)) Then found = True
            Else
                If (before = "\" Or before = "/") And (after = "\" Or after = "/") Then found = True
            End If
            pos = InStr(pos + 1, data, needle, vbBinaryCompare)
        Loop
    End If
    NeedleInBytes = found
End Function

Private Function StrayHasNeedle(ByVal path As String) As Boolean
    ' True when a needle (the user name, the profile folder's name, the computer, domain or logon-server name) is in the file's bytes as
    ' UTF-8, UTF-16-LE or ANSI. A file over 4 MB or one that cannot be read raises.
    ' Each name is tried as written, lower-cased and upper-cased (Unicode-aware), so a Cyrillic name in another case is found too.
    Dim data As String, words(0 To 4) As String, k As Long, hit As Boolean, word As String, forms(0 To 2) As String, f As Long, isWord As Boolean
    data = AsciiLower(ReadLatin1(path, 4194304))
    words(0) = EnvText("USERNAME")
    words(1) = LeafOf(Replace(EnvText("USERPROFILE"), "/", "\"))
    words(2) = EnvText("COMPUTERNAME")
    words(3) = EnvText("USERDOMAIN")
    words(4) = Replace(EnvText("LOGONSERVER"), "\", "")
    For k = 0 To 4
        word = words(k)
        If Len(word) > 0 Then
            isWord = NameInsideComponents(LCase$(word))
            forms(0) = word
            forms(1) = LCase$(word)
            forms(2) = UCase$(word)
            For f = 0 To 2
                If NeedleInBytes(data, AsciiLower(BytesAsLatin1(forms(f), "utf-8")), False, isWord) Then hit = True
                If NeedleInBytes(data, AsciiLower(BytesAsLatin1(forms(f), "unicode")), True, isWord) Then hit = True
                If Len(AnsiAsLatin1(forms(f))) > 0 Then
                    If NeedleInBytes(data, AsciiLower(AnsiAsLatin1(forms(f))), False, isWord) Then hit = True
                Else
                    sweepAnsiSkipped = True        ' the codepage cannot hold it: never read as "matches nothing" in silence (PrivacySweep notes it)
                End If
            Next f
        End If
    Next k
    StrayHasNeedle = hit
End Function

Private Function SweepDelete(ByVal fs As Object, ByVal path As String) As Boolean
    Dim attempt As Long, done As Boolean
    For attempt = 1 To 3
        If Not done Then
            On Error Resume Next
            Err.Clear
            If fs.FileExists(path) Then fs.DeleteFile path, True
            done = (Err.Number = 0 And Not fs.FileExists(path))
            Err.Clear
            On Error GoTo 0
        End If
    Next attempt
    SweepDelete = done
End Function

Private Function SweepTruncate(ByVal fs As Object, ByVal path As String) As Boolean
    Dim attempt As Long, done As Boolean
    For attempt = 1 To 3
        If Not done Then
            On Error Resume Next
            Err.Clear
            fs.CreateTextFile(path, True).Close
            done = (Err.Number = 0)
            Err.Clear
            On Error GoTo 0
        End If
    Next attempt
    SweepTruncate = done
End Function

Private Sub SweepNote(ByRef notes As String, ByVal note As String)
    If Len(notes) > 0 Then notes = notes & " | "
    notes = notes & note
End Sub

Private Sub SweepStray(ByVal fs As Object, ByVal path As String, ByVal fileName As String, ByVal ext As String, ByRef notes As String)
    ' A file that is not text and not one the builder made (named in results.json, or the log): its bytes are searched for the needles and
    ' it is deleted on a hit, a cap or an error.
    Dim hit As Boolean, why As String
    ' Case-insensitive: SolidWorks writes .SLDPRT where the row says .sldprt, and that is still the builder's own file. Its own PDF is still
    ' scanned (never rewritten); the .sld* files are compressed and are not.
    If InStr(1, resultRows, Chr$(34) & fileName & Chr$(34), vbTextCompare) > 0 And ext <> "pdf" Then Exit Sub
    If InStr("|sldprt|sldasm|slddrw|step|dxf|zip|", "|" & ext & "|") > 0 And Len(resultRows) = 0 Then Exit Sub
    why = "stray file, name found"
    On Error Resume Next
    hit = StrayHasNeedle(path)
    If Err.Number <> 0 Then
        hit = True
        why = "stray file, unreadable"
        If InStr(Err.Description, "size cap") > 0 Then why = "stray file, too large to check (over 4 MB)"
    End If
    Err.Clear
    On Error GoTo 0
    If Not hit Then Exit Sub
    If SweepDelete(fs, path) Then
        SweepNote notes, "privacy sweep: " & fileName & " removed (" & why & ")"
    ElseIf SweepTruncate(fs, path) Then
        SweepNote notes, "privacy sweep: " & fileName & " truncated (" & why & ")"
    Else
        SweepNote notes, "privacy sweep: " & fileName & " could not be cleaned or removed"
    End If
End Sub

Private Sub SweepFile(ByVal fs As Object, ByVal path As String, ByRef notes As String)
    ' Scrub one file. A text file that cannot be read or written (a lock, no permission) is retried, then truncated to zero bytes, then
    ' deleted; the note says which. Lock files (~$*) and temporary files are deleted. Never raises, so the whole list is always finished.
    Dim fileName As String, ext As String, text As String, cleaned As String, attempt As Long, done As Boolean, reason As String, capped As Boolean
    fileName = fs.GetFileName(path)
    ext = LCase$(fs.GetExtensionName(path))
    If Left$(fileName, 2) = "~$" Or ext = "tmp" Or ext = "temp" Or ext = "partial" Then
        If Not SweepDelete(fs, path) Then
            If SweepTruncate(fs, path) Then
                SweepNote notes, "privacy sweep: " & fileName & " truncated (could not be removed)"
            Else
                SweepNote notes, "privacy sweep: " & fileName & " could not be removed"
            End If
        End If
        Exit Sub
    End If
    If InStr("|log|json|txt|csv|tsv|xml|html|htm|md|ini|cfg|yaml|yml|dxf|", "|" & ext & "|") = 0 Then
        SweepStray fs, path, fileName, ext, notes
        Exit Sub
    End If
    For attempt = 1 To 3
        If Not done Then
            On Error Resume Next
            Err.Clear
            text = SweepRead(path)
            If Err.Number = 0 Then
                cleaned = PrivacyScrub(text)
                If cleaned <> text Then SweepWrite path, cleaned
            End If
            done = (Err.Number = 0)
            If InStr(Err.Description, "over the sweep size cap") > 0 Then capped = True
            Err.Clear
            On Error GoTo 0
        End If
    Next attempt
    If done Then Exit Sub
    reason = "unreadable"
    If capped Then reason = "too large to check (over 4 MB)"
    sweepEmptiedCount = sweepEmptiedCount + 1
    If Len(sweepEmptied) > 0 Then sweepEmptied = sweepEmptied & ", "
    sweepEmptied = sweepEmptied & fileName
    If SweepTruncate(fs, path) Then
        SweepNote notes, "privacy sweep: " & fileName & " truncated (" & reason & ")"
    ElseIf SweepDelete(fs, path) Then
        SweepNote notes, "privacy sweep: " & fileName & " removed (" & reason & ")"
    Else
        SweepNote notes, "privacy sweep: " & fileName & " could not be cleaned or removed"
    End If
End Sub

Private Sub SweepListFailure(ByVal dirPath As String, ByRef notes As String)
    ' Any error listing a folder (access denied, a path too long): noted with the scrubbed folder name, and no zip is made (fail closed).
    sweepListFailed = True
    SweepNote notes, "privacy sweep: could not list " & PrivacyScrub(Mid$(dirPath, InStrRev(dirPath, "\") + 1))
    Err.Clear
End Sub

Private Sub SweepFolder(ByVal fs As Object, ByVal dirPath As String, ByRef notes As String)
    Dim item As Object, list As String, entries As Variant, i As Long, here As Object, children As Object
    On Error Resume Next
    Err.Clear
    Set here = fs.GetFolder(dirPath)
    If Err.Number = 0 Then Set children = here.Files
    If Err.Number = 0 Then
        For Each item In children
            list = list & item.Path & vbLf
        Next item
    End If
    If Err.Number <> 0 Then SweepListFailure dirPath, notes
    entries = Split(list, vbLf)
    For i = 0 To UBound(entries)
        If Len(entries(i)) > 0 Then SweepFile fs, CStr(entries(i)), notes
    Next i
    list = ""
    If Not here Is Nothing Then Set children = here.SubFolders
    If Err.Number = 0 And Not here Is Nothing Then
        For Each item In children
            list = list & item.Path & vbLf
        Next item
    End If
    If Err.Number <> 0 Then SweepListFailure dirPath, notes
    entries = Split(list, vbLf)
    For i = 0 To UBound(entries)
        If Len(entries(i)) > 0 Then SweepFolder fs, CStr(entries(i)), notes
    Next i
End Sub

Private Function PrivacySweep(ByVal folder As String) As String
    ' Before the zip: EVERY file in the output folder, listed in results.json or not. Returns the notes (files truncated or removed).
    Dim fs As Object, notes As String
    Set fs = CreateObject("Scripting.FileSystemObject")
    SweepFolder fs, folder, notes
    If Not fs.FolderExists(folder) Then SweepListFailure folder, notes
    If sweepAnsiSkipped Then
        SweepNote notes, "privacy sweep: ansi form not applicable (a name has characters the ANSI codepage cannot hold); UTF-8 and UTF-16 searched"
        sweepAnsiSkipped = False
    End If
    PrivacySweep = notes
End Function

Private Sub BlankProperties()
    Dim configs As Variant, config As Variant, manager As Object, name As Variant
    ' swSummInfoField_e: author 2, keywords 3, comment 4, saved-by 5. The neutral name goes into author and (if SolidWorks lets a macro
    ' write it) saved-by; keywords and comment are blank. SolidWorks stamps the saving user again at SaveAs: see RecordReadback.
    doc.SummaryInfo(2) = NEUTRAL_VALUE
    doc.SummaryInfo(3) = ""
    doc.SummaryInfo(4) = ""
    On Error Resume Next
    doc.SummaryInfo(5) = NEUTRAL_VALUE
    Err.Clear
    On Error GoTo 0
    Set manager = doc.Extension.CustomPropertyManager("")
    For Each name In Array("Author", "Company", "DrawnBy", "CheckedBy")
        manager.Delete2 CStr(name)
        If manager.Add3(CStr(name), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
    Next name
    configs = doc.GetConfigurationNames()
    If Not IsEmpty(configs) Then
        For Each config In configs
            Set manager = doc.Extension.CustomPropertyManager(CStr(config))
            For Each name In Array("Author", "Company", "DrawnBy", "CheckedBy")
                manager.Delete2 CStr(name)
                If manager.Add3(CStr(name), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
            Next name
        Next config
    End If
End Sub

Private Function Quote(ByVal text As String) As String
    Dim code As Long
    text = Replace(text, "\", "\\")
    text = Replace(text, Chr$(34), "\" & Chr$(34))
    text = Replace(text, vbCr, "\r")
    text = Replace(text, vbLf, "\n")
    text = Replace(text, vbTab, "\t")
    For code = 0 To 31
        text = Replace(text, Chr$(code), "\u" & Right$("0000" & Hex$(code), 4))
    Next code
    Quote = Chr$(34) & text & Chr$(34)
End Function

Private Function CleanError(ByVal text As String) As String
    Dim regex As Object
    If InStr(text, "Paths tried: ") > 0 Then CleanError = PrivacyScrub(text): Exit Function
    Set regex = CreateObject("VBScript.RegExp")
    regex.Global = True
    ' A drive path, a UNC path, or a "/" that begins a word ("mid/pair/block", an instance path in a placement report, is not one).
    ' The privacy scrub runs FIRST (it knows where a personal path ends, spaces and all); the generic strip then takes a drive path to the end of
    ' the line or a quote, like the privacy tail.
    text = PrivacyScrub(text)
    regex.Pattern = "[A-Za-z]:[\\/][^""'\r\n]*"
    text = regex.Replace(text, "<path>")
    regex.Pattern = "\\\\[^\s""']+"
    text = regex.Replace(text, "<path>")
    regex.Pattern = "(^|[\s""'(\[=,;:])/[^\s""']+"
    CleanError = PrivacyScrub(regex.Replace(text, "$1<path>"))
End Function

Private Sub WriteUtf8(ByVal path As String, ByVal text As String)
    Dim stream As Object, binary As Object
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2
    stream.Charset = "utf-8"
    stream.Open
    stream.WriteText text
    stream.Position = 0
    stream.Type = 1
    stream.Position = 3
    Set binary = CreateObject("ADODB.Stream")
    binary.Type = 1
    binary.Open
    stream.CopyTo binary
    binary.SaveToFile path, 2
    binary.Close
    stream.Close
End Sub

Private Function Ref(ByVal name As String) As Object
    If name = "last" Then
        Set Ref = lastFeature
    Else
        Set Ref = refs(name)
    End If
End Function

Private Sub Remember(ByVal name As String, ByVal feature As Object)
    Require feature, "Feature API returned no feature"
    Set lastFeature = feature
    Set refs(name) = feature
    doc.ClearSelection2 True
End Sub

Private Function PartDocument(ByVal model As Object) As SldWorks.PartDoc
    Set PartDocument = model
End Function

Private Function AssemblyDocument(ByVal model As Object) As SldWorks.AssemblyDoc
    Set AssemblyDocument = model
End Function

Private Sub Pick(ByVal entity As Object, ByVal append As Boolean, ByVal mark As Long)
    Dim data As Object, topology As SldWorks.Entity, sketchSegment As SldWorks.SketchSegment
    Dim selected As Boolean, before As Long, afterSelect As Long
    If Not replayingPicks Then RememberPick entity, append, mark
    callInputs = callInputs & " append=" & CStr(append) & " mark=" & CStr(mark)
    Set data = doc.SelectionManager.CreateSelectData()
    data.Mark = mark
    ' An edge of a drawing view is selected in that view (ISelectData.View).
    If Not pickView Is Nothing Then Set data.View = pickView
    If TypeOf entity Is SldWorks.SketchSegment Then
        Set sketchSegment = entity
        If Not sketchSegment.Select4(append, data) Then Err.Raise 5, , "Sketch segment selection failed"
    Else
        Set topology = entity
        ' Baseline BEFORE Select4: round 3 measured it after a Select4 that
        ' returned False yet selected, and the fallback then selected twice.
        before = doc.SelectionManager.GetSelectedObjectCount2(-1)
        selected = TryTopologySelect(topology, append, data)
        afterSelect = before
        If Not selected Then
            afterSelect = doc.SelectionManager.GetSelectedObjectCount2(-1)
            callInputs = callInputs & " select4=False selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect)
            If Select4Grew(append, before, afterSelect) Then
                RecordMitigation "select4-false-but-selected", True
                fallbackSuccesses("select4-false-but-selected") = fallbackSuccesses("select4-false-but-selected") + 1
                selected = True
            End If
        End If
        If Not selected Then
            RecordMitigation "select4->multiselect2", True
            If doc.Extension.MultiSelect2(Array(entity), append, data) <> 1 Then
                If Not AppendCountConfirms(append, before, afterSelect) Then Err.Raise 5, , "Entity selection failed (Select4 and MultiSelect2)"
            End If
            fallbackSuccesses("select4->multiselect2") = fallbackSuccesses("select4->multiselect2") + 1
        End If
    End If
End Sub

Private Sub RememberPick(ByVal entity As Object, ByVal append As Boolean, ByVal mark As Long)
    ' Keep what Pick selected, for ReplayPicks. A selection that is not appended to starts a new list; more than four entities cannot be kept.
    If Not append Then pickCount = 0
    If pickCount < 0 Then Exit Sub
    If pickCount > 3 Then
        pickCount = -1
        Exit Sub
    End If
    Set pickEntities(pickCount) = entity
    pickAppends(pickCount) = append
    pickMarks(pickCount) = mark
    pickCount = pickCount + 1
End Sub

Private Function ReplayPicks() As Boolean
    ' Select the entities of the last selection again (the failed AddMate5 may have changed the selection). False, logged, where that is not possible.
    Dim i As Long, saved As String, reason As String
    If pickCount < 2 Then Exit Function
    saved = callInputs
    On Error GoTo Failed
    doc.ClearSelection2 True
    replayingPicks = True
    For i = 0 To pickCount - 1
        Pick pickEntities(i), pickAppends(i), pickMarks(i)
    Next i
    replayingPicks = False
    callInputs = saved
    ReplayPicks = True
    Exit Function
Failed:
    reason = Err.Description
    Err.Clear
    replayingPicks = False
    callInputs = saved
    NoteOption "mate-align-retry: selecting the " & CStr(pickCount) & " entities again failed: " & reason
End Function

Private Function Select4Grew(ByVal append As Boolean, ByVal before As Long, ByVal after As Long) As Boolean
    ' Did a Select4 that returned False select anyway? Appending: grew by one.
    ' Replacing: only from an empty selection to one; otherwise fall back.
    If append Then
        Select4Grew = (after = before + 1)
    Else
        Select4Grew = (before = 0 And after = 1)
    End If
End Function

Private Function AppendCountConfirms(ByVal append As Boolean, ByVal before As Long, ByVal afterSelect As Long) As Boolean
    ' Revision 34.4.0: an appended MultiSelect2 never returned 1 while the
    ' first, non-appended entity did. Accept it if the selection grew by one
    ' since before Select4.
    Dim after As Long
    If Not append Then Exit Function
    RecordMitigation "multiselect2-append-count", True
    after = doc.SelectionManager.GetSelectedObjectCount2(-1)
    callInputs = callInputs & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
    step = step & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
    If after <> before + 1 Then Exit Function
    fallbackSuccesses("multiselect2-append-count") = fallbackSuccesses("multiselect2-append-count") + 1
    AppendCountConfirms = True
End Function

Private Function SelectionSummary() As String
    ' What a feature call saw when it returned no feature.
    Dim allMarks As Long, mark0 As Long, mark1 As Long
    allMarks = doc.SelectionManager.GetSelectedObjectCount2(-1)
    mark0 = doc.SelectionManager.GetSelectedObjectCount2(0)
    mark1 = doc.SelectionManager.GetSelectedObjectCount2(1)
    SelectionSummary = " (selected=" & CStr(allMarks) & " mark0=" & CStr(mark0) & " mark1=" & CStr(mark1) & ")"
End Function

Private Function Geom(ByVal kind As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim bodies As Variant, body As Variant, entities As Variant, entity As Variant
    Dim close As Variant, normal As Variant, tangent As Variant, curve As Object
    Dim count As Long, distance As Double, length As Double, matches As Boolean
    callInputs = kind & " point(m)=" & NumberList(Array(x, y, z)) & " direction=" & NumberList(Array(nx, ny, nz))
    bodies = PartDocument(doc).GetBodies2(0, False)
    If Not IsEmpty(bodies) Then
        For Each body In bodies
            If kind = "face" Then
                entities = body.GetFaces()
            Else
                entities = body.GetEdges()
            End If
            If Not IsEmpty(entities) Then
                For Each entity In entities
                    close = entity.GetClosestPointOn(x, y, z)
                    distance = (close(0) - x) ^ 2 + (close(1) - y) ^ 2 + (close(2) - z) ^ 2
                    matches = False
                    If distance <= 0.0000001 ^ 2 Then
                        If kind = "face" Then
                            normal = entity.Normal
                            If Not IsEmpty(normal) Then matches = (normal(0) - nx) ^ 2 + (normal(1) - ny) ^ 2 + (normal(2) - nz) ^ 2 <= 0.000001 ^ 2
                        Else
                            Set curve = entity.GetCurve()
                            tangent = curve.Evaluate2(close(3), 1)
                            length = Sqr(tangent(3) ^ 2 + tangent(4) ^ 2 + tangent(5) ^ 2)
                            If length > 0 Then matches = Abs((tangent(3) * nx + tangent(4) * ny + tangent(5) * nz) / length) >= 0.999999
                        End If
                    End If
                    If matches Then
                        count = count + 1
                        Set Geom = entity
                    End If
                Next entity
            End If
        Next body
    End If
    If count <> 1 Then Err.Raise 5, , "Geometric selector matched " & CStr(count) & " entities"
End Function

Private Sub StartSketch(ByVal plane As String, ByVal face As Object, ByVal offset As Double)
    Dim feature As Object, count As Long, wanted As Long, referencePlane As Object
    doc.ClearSelection2 True
    If Not face Is Nothing Then
        sketchPlane = "face"
        Pick face, False, 0
    Else
        sketchPlane = plane
        wanted = InStr(1, "XY XZ YZ", plane, vbBinaryCompare) \ 3
        Set feature = doc.FirstFeature()
        Do While Not feature Is Nothing
            If feature.GetTypeName2() = "RefPlane" Then
                If count = wanted Then Exit Do
                count = count + 1
            End If
            Set feature = feature.GetNextFeature()
        Loop
        Require feature, "Principal plane not found"
        If Not feature.Select2(False, 0) Then Err.Raise 5, , "Plane selection failed"
        If offset <> 0 Then
            Set referencePlane = doc.FeatureManager.InsertRefPlane(8, offset, 0, 0, 0, 0)
            Require referencePlane, "Reference plane creation failed"
            doc.ClearSelection2 True
            Set feature = NewestFeature()
            If Not feature.Select2(False, 0) Then Err.Raise 5, , "Offset plane selection failed"
        End If
    End If
    doc.SketchManager.InsertSketch True
    Require doc.SketchManager.ActiveSketch, "Sketch not active after InsertSketch"
End Sub

Private Function InsertComponent(ByVal recipe As String, ByVal name As String, ByVal transform As Variant, ByVal grounded As Boolean, Optional ByVal config As String = "") As Object
    ' recipe is the part's file name (a copy made for the recipe, A23c and A26, has its own); config the configuration it references.
    Set InsertComponent = InsertFile(recipe, ".sldprt", name, transform, grounded, config)
    partFiles(name) = recipe
    If Len(config) > 0 Then ReferenceConfiguration name, config
End Function

Private Function InsertSubassembly(ByVal file As String, ByVal name As String, ByVal transform As Variant, ByVal grounded As Boolean) As Object
    ' A subassembly saved earlier in this run (BeginSubassembly .. EndSubassembly) goes in like a part, from its own .sldasm file.
    Set InsertSubassembly = InsertFile(file, ".sldasm", name, transform, grounded)
    fileOfLabel(currentScope & "|" & name) = file
End Function

Private Function InsertFile(ByVal recipe As String, ByVal extension As String, ByVal name As String, ByVal transform As Variant, ByVal grounded As Boolean, Optional ByVal config As String = "") As Object
    Dim path As String, model As Object, active As Object, component As Object, errors As Long, warnings As Long, documentType As Long
    path = currentFolder & "\" & recipe & extension
    documentType = swDocPART
    If extension = ".sldasm" Then documentType = swDocASSEMBLY
    Set model = app.OpenDoc6(path, documentType, 1, "", errors, warnings)
    If errors <> 0 Then Err.Raise 5, , "SolidWorks component OpenDoc6 error " & CStr(errors)
    Require model, "Component unavailable"
    loadedDocs.Add model.GetTitle()
    Set active = app.ActivateDoc3(doc.GetTitle(), False, swRebuildActiveDoc, errors)
    Require active, "Assembly activation failed"
    If errors <> 0 Then Err.Raise 5, , "SolidWorks ActivateDoc3 error " & CStr(errors)
    Set component = AssemblyDocument(doc).AddComponent5(path, 0, "", False, config, 0#, 0#, 0#)
    Require component, "Component insertion failed"
    Set component.Transform2 = app.GetMathUtility().CreateTransform(DoubleValues(transform))
    Set components(name) = component
    poses(currentScope & "|" & name) = transform
    Ground component, grounded
    Set InsertFile = component
End Function

Private Sub Ground(ByVal component As Object, ByVal grounded As Boolean)
    doc.ClearSelection2 True
    If Not component.Select4(False, Nothing, False) Then Err.Raise 5, , "Component selection failed"
    If grounded Then
        AssemblyDocument(doc).FixComponent
    Else
        AssemblyDocument(doc).UnfixComponent
    End If
End Sub

Private Sub ResetAssemblyState()
    ' Round 19 (A11 and up): what one assembly recipe remembers about its components, subassembly files, mates and read-back.
    Set poses = CreateObject("Scripting.Dictionary")
    Set fileOfLabel = CreateObject("Scripting.Dictionary")
    Set localNames = CreateObject("Scripting.Dictionary")
    Set mateFeatures = CreateObject("Scripting.Dictionary")
    Set configOfLabel = CreateObject("Scripting.Dictionary")
    Set partFiles = CreateObject("Scripting.Dictionary")
    Set patternInstances = CreateObject("Scripting.Dictionary")
    Set subStack = New Collection
    currentScope = ""
    extraFiles = ""
    placementProblems = ""
    placementChecked = 0
    placementSkipped = 0
    placementReport = ""
    placementProblemCount = 0
    limitNotes = ""
    limitDegraded = False
    mirrorFormStart = 0
    Set movedParts = CreateObject("Scripting.Dictionary")
    Set childRoutes = CreateObject("Scripting.Dictionary")
End Sub

Private Sub RebuildNoted(ByVal target As Object, ByVal what As String)
    ' EditRebuild3 where False is normal (SolidWorks answers False when nothing needed rebuilding): noted, never a failure.
    If Not target.EditRebuild3() Then NoteOption "EditRebuild3 returned False after " & what & " (nothing needed rebuilding); carrying on"
End Sub

Private Sub NoteOption(ByVal text As String)
    AppendLog currentFolder, currentIdentity, "option", 0, 0, text
End Sub

Private Function ObjectArray1(ByVal item As Object) As Variant
    Dim values(0) As Object
    Set values(0) = item
    ObjectArray1 = values
End Function

Private Function LongArray1(ByVal item As Long) As Variant
    Dim values(0) As Long
    values(0) = item
    LongArray1 = values
End Function

Private Function StringArray1(ByVal item As String) As Variant
    Dim values(0) As String
    values(0) = item
    StringArray1 = values
End Function

Private Function FileStem(ByVal path As String) As String
    Dim position As Long
    position = InStrRev(path, "\")
    If InStrRev(path, "/") > position Then position = InStrRev(path, "/")
    path = Mid$(path, position + 1)
    If InStrRev(path, ".") > 0 Then path = Left$(path, InStrRev(path, ".") - 1)
    FileStem = path
End Function

Private Sub SaveModel(ByVal model As Object, ByVal path As String, ByVal blank As Boolean)
    ' Save a part document (a copy made for this recipe) with the same blanking and SaveAs as every other file.
    Dim assemblyDoc As Object, message As String
    Set assemblyDoc = doc
    On Error GoTo Failed
    Set doc = model
    If blank Then BlankProperties
    SaveFile path
    Set doc = assemblyDoc
    Exit Sub
Failed:
    message = "(line " & CStr(Erl) & "): " & Err.Description
    Set doc = assemblyDoc
    Err.Raise 5, , message
End Sub

Private Sub ReferenceConfiguration(ByVal label As String, ByVal config As String)
    ' The configuration of a placed part: AddComponent5 was given its name; IComponent2.ReferencedConfiguration says which one the component
    ' really references. If SolidWorks ignored the argument, the property is put (component-configuration-put).
    Dim component As Object, got As String
    Set component = components(label)
    got = CStr(component.ReferencedConfiguration)
    If got <> config Then
        RecordMitigation "component-configuration-put", True, True
        component.ReferencedConfiguration = config
        got = CStr(component.ReferencedConfiguration)
        If got <> config Then Err.Raise 5, , "Component " & label & " references configuration " & got & " after AddComponent5 and after ReferencedConfiguration = " & config
        fallbackSuccesses("component-configuration-put") = fallbackSuccesses("component-configuration-put") + 1
    End If
    configOfLabel(label) = config
    NoteOption "component " & label & " references configuration " & got
End Sub

Private Sub SetSolving(ByVal component As Object, ByVal flexible As Boolean)
    ' Flexible or rigid solving of a subassembly instance: IComponent2.Solving. If the put does not stick, the same is asked of the
    ' selected component through IAssemblyDoc.CompConfigProperties5 (flexible-compconfig).
    Dim wanted As Long, got As Long
    wanted = swComponentRigidSolving
    If flexible Then wanted = swComponentFlexibleSolving
    component.Solving = wanted
    got = CLng(component.Solving)
    If got <> wanted Then
        RecordMitigation "flexible-compconfig", True, True
        doc.ClearSelection2 True
        If Not component.Select4(False, Nothing, False) Then Err.Raise 5, , "Component selection failed"
        AssemblyDocument(doc).CompConfigProperties5 swComponentFullyResolved, wanted, swComponentVisible, False, "", False, False
        got = CLng(component.Solving)
        If got <> wanted Then Err.Raise 5, , "Component " & CStr(component.Name2) & ": Solving is " & CStr(got) & " after Solving = " & CStr(wanted) & " and after CompConfigProperties5 (0 rigid, 1 flexible)"
        fallbackSuccesses("flexible-compconfig") = fallbackSuccesses("flexible-compconfig") + 1
    End If
    If Not doc.EditRebuild3() Then Err.Raise 5, , "Rebuild after changing the solving option failed"
    NoteOption "component " & CStr(component.Name2) & " solves as " & IIf(flexible, "flexible", "rigid") & " (Solving = " & CStr(got) & ")"
End Sub

Private Function WorldPosition(ByVal path As String) As Variant
    ' The component's origin in the top assembly, mm.
    Dim component As Object, values As Variant
    Set component = LocateComponent(path)
    values = component.GetTotalTransform(True).ArrayData
    WorldPosition = Array(CDbl(values(9)) * 1000#, CDbl(values(10)) * 1000#, CDbl(values(11)) * 1000#)
End Function

Private Function SamePoint(ByVal a As Variant, ByVal b As Variant, ByVal tolerance As Double) As Boolean
    Dim i As Long
    SamePoint = True
    For i = 0 To 2
        If Abs(CDbl(a(i)) - CDbl(b(i))) > tolerance Then SamePoint = False
    Next i
End Function

Private Function BoxCentre(ByVal component As Object) As Variant
    ' The center of IComponent2.GetBox(False, False) (the box in the top assembly, meters), mm; Empty where it cannot be read.
    Dim box As Variant
    BoxCentre = Empty
    On Error Resume Next
    box = component.GetBox(False, False)
    If Err.Number = 0 Then
        If IsArray(box) Then BoxCentre = Array((CDbl(box(0)) + CDbl(box(3))) / 2# * 1000#, (CDbl(box(1)) + CDbl(box(4))) / 2# * 1000#, (CDbl(box(2)) + CDbl(box(5))) / 2# * 1000#)
    End If
    If Err.Number <> 0 Then BoxCentre = Empty
    Err.Clear
End Function

Private Function MovedTransform(ByVal original As Variant, ByVal shiftX As Double, ByVal shiftY As Double, ByVal shiftZ As Double) As Object
    ' A transform of the 16 numbers of `original` with its translation moved by the shift (mm).
    Dim values(15) As Double, i As Long, made As Object
    For i = 0 To 15
        values(i) = CDbl(original(i))
    Next i
    values(9) = values(9) + shiftX * 0.001
    values(10) = values(10) + shiftY * 0.001
    values(11) = values(11) + shiftZ * 0.001
    Set made = app.GetMathUtility().CreateTransform(values)
    Require made, "Component transform creation failed"
    Set MovedTransform = made
End Function

Private Function MoveRead(ByVal path As String, ByVal label As String, ByVal shiftText As String, ByVal wanted As Variant, ByVal boxBefore As Variant, ByVal shiftX As Double, ByVal shiftY As Double, ByVal shiftZ As Double, ByVal kept As Object, ByRef total As Variant) As Boolean
    ' Where the part is now, read from the component found again: Transform2, GetTotalTransform and the box center are logged; the box is the
    ' arbiter of "moved" when it can be read (the field run: GetTotalTransform read the unmoved local position after a drag).
    Dim fresh As Object, localValues As Variant, freshValues As Variant, centre As Variant, byTotal As Boolean, byBox As Boolean, haveBox As Boolean, text As String, boxText As String
    Set fresh = FreshChild(path)
    localValues = fresh.Transform2.ArrayData
    freshValues = fresh.GetTotalTransform(True).ArrayData
    total = Array(CDbl(freshValues(9)) * 1000#, CDbl(freshValues(10)) * 1000#, CDbl(freshValues(11)) * 1000#)
    byTotal = SamePoint(total, wanted, 0.01)
    centre = BoxCentre(fresh)
    boxText = "unreadable"
    If IsArray(centre) And IsArray(boxBefore) Then
        haveBox = True
        byBox = SamePoint(Array(CDbl(centre(0)) - CDbl(boxBefore(0)), CDbl(centre(1)) - CDbl(boxBefore(1)), CDbl(centre(2)) - CDbl(boxBefore(2))), Array(shiftX, shiftY, shiftZ), 0.01)
        boxText = NoteList(centre)
    End If
    If haveBox Then
        text = IIf(byBox, "the box says moved", "the box says not moved")
        If byBox <> byTotal Then text = text & ", GetTotalTransform disagrees"
    Else
        text = "the box is unreadable"
    End If
    NoteOption "move " & path & " by " & shiftText & " mm, " & label & ": Transform2 (" & NoteList(Array(CDbl(localValues(9)) * 1000#, CDbl(localValues(10)) * 1000#, CDbl(localValues(11)) * 1000#)) & "), GetTotalTransform (" & NoteList(total) & "), box center (" & boxText & "), wanted (" & NoteList(wanted) & "); " & text
    ' The handle the move was made on (kept from before it): what it reads now, for the next field run to compare with the one found again.
    NoteOption KeptReading(path, label, kept)
    MoveRead = IIf(haveBox, byBox, byTotal)
End Function

Private Function KeptReading(ByVal path As String, ByVal label As String, ByVal kept As Object) As String
    Dim localValues As Variant, totalValues As Variant, centre As Variant, boxText As String
    On Error GoTo Failed
    localValues = kept.Transform2.ArrayData
    totalValues = kept.GetTotalTransform(True).ArrayData
    centre = BoxCentre(kept)
    boxText = "unreadable"
    If IsArray(centre) Then boxText = NoteList(centre)
    KeptReading = "kept handle of " & path & " after " & label & ": Transform2 (" & NoteList(Array(CDbl(localValues(9)) * 1000#, CDbl(localValues(10)) * 1000#, CDbl(localValues(11)) * 1000#)) & "), GetTotalTransform (" & NoteList(Array(CDbl(totalValues(9)) * 1000#, CDbl(totalValues(10)) * 1000#, CDbl(totalValues(11)) * 1000#)) & "), box center (" & boxText & ")"
    Exit Function
Failed:
    KeptReading = "kept handle of " & path & " after " & label & ": unreadable (Err " & CStr(Err.Number) & " " & Err.Description & ")"
    Err.Clear
End Function

Private Function ChildCheck(ByVal path As String, ByVal child As Object, ByVal route As Long, ByRef text As String, ByRef totalOut As Variant, ByRef expectedOut As Variant) As Boolean
    ' True when `child` is the part as the top assembly has it, text for the log, its GetTotalTransform and where its instance puts it (mm). Read BEFORE the part is moved: its GetTotalTransform must be its instance's
    ' world transform carried onto the pose the part has in its own subassembly document (the pose it was inserted at; the instance of A24 is at X=50 mm, so the pin reads X=50).
    ' Round 22 (field 2026.11.24.6, SolidWorks 2023): the Transform2 of a handle found through the top assembly already reads the WORLD pose (50,0,10, not the
    ' local 0,0,10), so carrying the instance onto it counted the instance twice (100,0,10) and every handle was called wrong; the inserted pose is used
    ' (Transform2 of the handle only where none is known). The box center is NOT required to sit over the origin (a part whose origin is at a corner): it is logged as evidence only.
    Dim totalValues As Variant, localValues As Variant, parentValues As Variant, centre As Variant, expected(2) As Double, total(2) As Double
    Dim i As Long, j As Long, k As Long, depth As Long, poseOk As Boolean, worst As Double, boxText As String, parentPath As String, file As String, topLabel As String, key As String
    Dim useInserted As Boolean, scanFile As String
    Dim labels As Variant, stepComponent As Object, stepValues As Variant, rotation(8) As Double, turned(8) As Double, moved(2) As Double
    totalValues = child.GetTotalTransform(True).ArrayData
    localValues = child.Transform2.ArrayData
    ' Where the top assembly puts the part: the top-level instance's world transform carried down the path by the pose each part has in its subassembly.
    labels = Split(path, "/")
    parentValues = LocateComponent(CStr(labels(0))).GetTotalTransform(True).ArrayData
    topLabel = CStr(labels(0))
    If InStr(topLabel, "#") > 0 Then topLabel = Left$(topLabel, InStr(topLabel, "#") - 1)
    If fileOfLabel.Exists("|" & topLabel) Then file = fileOfLabel("|" & topLabel)
    For i = 0 To 2
        expected(i) = CDbl(parentValues(9 + i)) * 1000#
        For j = 0 To 2
            rotation(3 * i + j) = CDbl(parentValues(3 * j + i))
        Next j
    Next i
    ' All or nothing, as the twin: the inserted poses are used only when every level of the path has one (and a subassembly file); otherwise the Transform2 of the
    ' handle of every level is, as before round 22.
    useInserted = True
    scanFile = file
    For depth = 2 To UBound(labels) + 1
        key = scanFile & "|" & CStr(labels(depth - 1))
        If Len(scanFile) = 0 Then
            useInserted = False
        ElseIf Not poses.Exists(key) Then
            useInserted = False
        End If
        If fileOfLabel.Exists(key) Then scanFile = fileOfLabel(key) Else scanFile = ""
    Next depth
    For depth = 2 To UBound(labels) + 1
        key = file & "|" & CStr(labels(depth - 1))
        If useInserted Then
            stepValues = poses(key)
        Else
            If depth = UBound(labels) + 1 Then
                Set stepComponent = child
            Else
                parentPath = labels(0)
                For i = 1 To depth - 1
                    parentPath = parentPath & "/" & labels(i)
                Next i
                Set stepComponent = LocateComponent(parentPath, route)
            End If
            stepValues = stepComponent.Transform2.ArrayData
        End If
        If fileOfLabel.Exists(key) Then file = fileOfLabel(key) Else file = ""
        For i = 0 To 2
            moved(i) = expected(i)
            For j = 0 To 2
                moved(i) = moved(i) + rotation(3 * i + j) * CDbl(stepValues(9 + j)) * 1000#
            Next j
        Next i
        For i = 0 To 2
            expected(i) = moved(i)
            For j = 0 To 2
                turned(3 * i + j) = 0#
                For k = 0 To 2
                    turned(3 * i + j) = turned(3 * i + j) + rotation(3 * i + k) * CDbl(stepValues(3 * j + k))
                Next k
            Next j
        Next i
        For i = 0 To 8
            rotation(i) = turned(i)
        Next i
    Next depth
    For i = 0 To 2
        total(i) = CDbl(totalValues(9 + i)) * 1000#
        If Abs(total(i) - expected(i)) > worst Then worst = Abs(total(i) - expected(i))
    Next i
    poseOk = (worst <= 0.05)
    centre = BoxCentre(child)
    boxText = "unreadable"
    If IsArray(centre) Then boxText = NoteList(centre)
    ChildCheck = poseOk
    totalOut = Array(total(0), total(1), total(2))
    expectedOut = Array(expected(0), expected(1), expected(2))
    text = "GetTotalTransform (" & NoteList(total) & ") mm, Transform2 (" & NoteList(Array(CDbl(localValues(9)) * 1000#, CDbl(localValues(10)) * 1000#, CDbl(localValues(11)) * 1000#)) & ") mm, box center (" & boxText & ") mm, carried by its instance it should read (" & NoteList(expected) & ") mm: " & IIf(poseOk, "it is the part in the top assembly", "the wrong handle: it reads the subassembly document's own coordinates")
End Function

Private Function RouteHandle(ByVal path As String, ByVal route As Long, ByRef ok As Boolean, ByRef text As String, ByRef totalOut As Variant, ByRef expectedOut As Variant) As Boolean
    ' True when the route found a part; ok and text say whether it reads right (ChildCheck), or why nothing was found.
    Dim child As Object
    On Error GoTo Failed
    Set child = LocateComponent(path, route)
    ok = ChildCheck(path, child, route, text, totalOut, expectedOut)
    RouteHandle = True
    Exit Function
Failed:
    text = "found no part (Err " & CStr(Err.Number) & " " & Err.Description & ")"
    Err.Clear
    RouteHandle = False
End Function

Private Sub SettleRoute(ByVal path As String)
    ' For the placement check: a leaf of a FLEXIBLE subassembly is read through the first route (FindChild) whose handle reads where the top assembly has
    ' the part (ChildCheck), as the drag found it; every other leaf keeps route 0.
    Dim route As Long, ok As Boolean, text As String, totalOut As Variant, expectedOut As Variant, topLabel As String
    If InStr(path, "/") = 0 Then Exit Sub
    If childRoutes.Exists(path) Then Exit Sub
    topLabel = Left$(path, InStr(path, "/") - 1)
    If Not components.Exists(topLabel) Then Exit Sub
    If CLng(components(topLabel).Solving) <> swComponentFlexibleSolving Then Exit Sub
    For route = 0 To 3
        If RouteHandle(path, route, ok, text, totalOut, expectedOut) Then
            If ok Then
                childRoutes(path) = route
                If route > 0 Then NoteOption "locate " & path & ": " & RouteText(route) & " reads where the top assembly has the part"
                Exit Sub
            End If
        End If
    Next route
End Sub

Private Sub MoveComponent(ByVal path As String, ByVal shiftX As Double, ByVal shiftY As Double, ByVal shiftZ As Double)
    ' Drag a part of a flexible subassembly in the top assembly (A24). The part is found through the top assembly by the routes of FindChild in turn
    ' (SolidWorks 2021, field 2026.11.24.4: the pin handle taken from the subassembly's own tree read the local transform and box, so every try moved
    ' nothing in the top assembly); each handle is read BEFORE the move (ChildCheck, logged with the route) and the first one that reads where the top
    ' assembly has the part is moved by the ladder of DragComponent. A handle of an instance that stands at the origin cannot be told from the part by
    ' that reading (local and world agree), so when a ladder fails the next route is read again: where the part stands is where it stood (the earlier try
    ' moved nothing: it is dragged on that route) or at the wanted place (the earlier try moved it), and anywhere else the state is unknown and the recipe
    ' fails. A route other than the first is flexible-child-from-top-instance. Where no route reads right, the ladder runs on the first handle that was
    ' found all the same, and the error carries what each route found.
    Dim route As Long, ok As Boolean, text As String, notes As String, firstFound As Long, i As Long, totalNow As Variant, expectedNow As Variant
    Dim origin As Variant, haveOrigin As Boolean, failed As Boolean, failureText As String, shifts As Variant, movedAway As Double, unmoved As Double
    shifts = Array(shiftX, shiftY, shiftZ)
    firstFound = -1
    For route = 0 To 3
        If RouteHandle(path, route, ok, text, totalNow, expectedNow) Then
            NoteOption "locate " & path & ": " & RouteText(route) & " found the part before the move: " & text
            If firstFound < 0 Then firstFound = route
            If Not haveOrigin Then
                origin = expectedNow
                haveOrigin = True
            End If
            If Len(notes) > 0 Then notes = notes & " | "
            notes = notes & RouteText(route) & ": " & text
            If ok Then
                If failed Then
                    ' An earlier ladder failed: where does the part stand now?
                    movedAway = 0
                    unmoved = 0
                    For i = 0 To 2
                        If Abs(CDbl(totalNow(i)) - CDbl(origin(i)) - CDbl(shifts(i))) > movedAway Then movedAway = Abs(CDbl(totalNow(i)) - CDbl(origin(i)) - CDbl(shifts(i)))
                        If Abs(CDbl(totalNow(i)) - CDbl(origin(i))) > unmoved Then unmoved = Abs(CDbl(totalNow(i)) - CDbl(origin(i)))
                    Next i
                    If movedAway <= 0.01 Then
                        childRoutes(path) = route
                        NoteOption "locate " & path & ": " & RouteText(route) & " reads the part at the wanted place: the earlier try had moved it"
                        Exit Sub
                    End If
                    If unmoved > 0.01 Then Exit For
                End If
                On Error Resume Next
                DragOnRoute path, route, shiftX, shiftY, shiftZ, notes
                If Err.Number = 0 Then
                    On Error GoTo 0
                    Exit Sub
                End If
                If Not failed Then failureText = Err.Description
                failed = True
                Err.Clear
                On Error GoTo 0
            End If
        Else
            NoteOption "locate " & path & ": " & RouteText(route) & " " & text
            If Len(notes) > 0 Then notes = notes & " | "
            notes = notes & RouteText(route) & ": " & text
        End If
    Next route
    If failed Then Err.Raise 5, , failureText
    If firstFound < 0 Then Err.Raise 5, , "No route finds the part " & path & " in the top assembly: " & notes
    DragOnRoute path, firstFound, shiftX, shiftY, shiftZ, notes
End Sub

Private Sub DragOnRoute(ByVal path As String, ByVal route As Long, ByVal shiftX As Double, ByVal shiftY As Double, ByVal shiftZ As Double, ByVal notes As String)
    ' The ladder of DragComponent on the part the route found; flexible-child-from-top-instance when the route is not the first.
    Dim errorText As String
    If route > 0 Then RecordMitigation "flexible-child-from-top-instance", True, True
    childRoutes(path) = route
    On Error GoTo Failed
    DragComponent path, shiftX, shiftY, shiftZ
    On Error GoTo 0
    If route > 0 Then fallbackSuccesses("flexible-child-from-top-instance") = fallbackSuccesses("flexible-child-from-top-instance") + 1
    Exit Sub
Failed:
    errorText = Err.Description
    Err.Clear
    If childRoutes.Exists(path) Then childRoutes.Remove path
    If InStr(notes, " | ") > 0 Then errorText = errorText & " [handles read before the move: " & notes & "]"
    Err.Raise 5, , errorText
End Sub

Private Sub DragComponent(ByVal path As String, ByVal shiftX As Double, ByVal shiftY As Double, ByVal shiftZ As Double)
    ' The ladder of one drag, on the handle the route in childRoutes finds (A24). Where it ends up is read from IComponent2.GetBox, the truth when GetTotalTransform
    ' disagrees (field 2026.11.24.3). The ladder: 1 SetTransformAndSolve2 with the WORLD transform (GetTotalTransform moved by the shift,
    ' flexible-move-world-transform), 2 SetTransformAndSolve2 with the child's local transform (Transform2 moved by the shift), 3 Transform2 put and the
    ' assembly rebuilt (2 and 3 are flexible-move-transform2). Round 22 (field 2026.11.24.6, SolidWorks 2023: SetTransformAndSolve2 answered True for every
    ' handle and moved nothing): rung 0 is the assembly's drag operator (DragOperatorMove, flexible-move-drag-operator). After EVERY rung "moved" is judged from a
    ' part found again through the top assembly (FreshChild), never from the handle kept from before the move (it goes stale).
    Dim component As Object, kept As Object, before As Variant, current As Variant, wanted As Variant, boxBefore As Variant, worldTransform As Object, localTransform As Object
    Dim solvedWorld As Boolean, solvedLocal As Boolean, shiftText As String, dragText As String, start As Object, startValues As Variant, mateText As String
    Set component = LocateComponent(path)
    Set kept = component
    ' Round 22: the starting pose and box are those of the part found through the top assembly (FreshChild), not of the handle the moves are made on.
    Set start = FreshChild(path)
    startValues = start.GetTotalTransform(True).ArrayData
    before = Array(CDbl(startValues(9)) * 1000#, CDbl(startValues(10)) * 1000#, CDbl(startValues(11)) * 1000#)
    boxBefore = BoxCentre(start)
    If IsArray(boxBefore) Then movedParts(path) = Array(before, boxBefore)
    wanted = Array(CDbl(before(0)) + shiftX, CDbl(before(1)) + shiftY, CDbl(before(2)) + shiftZ)
    shiftText = "[" & NoteNumber(shiftX) & ", " & NoteNumber(shiftY) & ", " & NoteNumber(shiftZ) & "]"
    Set worldTransform = MovedTransform(startValues, shiftX, shiftY, shiftZ)
    Set localTransform = MovedTransform(component.Transform2.ArrayData, shiftX, shiftY, shiftZ)
    RecordMitigation "flexible-move-drag-operator"
    dragText = DragOperatorMove(start, shiftX, shiftY, shiftZ)
    If MoveRead(path, dragText, shiftText, wanted, boxBefore, shiftX, shiftY, shiftZ, kept, current) Then Exit Sub
    ' Round 23 (field 2026.11.25.1, SolidWorks 2026): SetTransformAndSolve2 answered True and put the pin at its subassembly-local pose (0,0,10) for every handle,
    ' so before it the pin is moved by a TEMPORARY Concentric mate to a reference axis through the wanted place, deleted afterwards (TemporaryMateMove).
    If TemporaryMateMove(path, start, shiftText, wanted, boxBefore, shiftX, shiftY, shiftZ, kept, mateText) Then Exit Sub
    dragText = dragText & "; " & mateText
    RecordMitigation "flexible-move-world-transform"
    solvedWorld = component.SetTransformAndSolve2(worldTransform)
    If MoveRead(path, "SetTransformAndSolve2 with the world transform returned " & CStr(solvedWorld), shiftText, wanted, boxBefore, shiftX, shiftY, shiftZ, kept, current) Then Exit Sub
    RecordMitigation "flexible-move-transform2", True, True
    Set component = LocateComponent(path)
    solvedLocal = component.SetTransformAndSolve2(localTransform)
    If Not MoveRead(path, "SetTransformAndSolve2 with the local transform returned " & CStr(solvedLocal), shiftText, wanted, boxBefore, shiftX, shiftY, shiftZ, kept, current) Then
        Set component = LocateComponent(path)
        Set component.Transform2 = localTransform
        If Not doc.EditRebuild3() Then Err.Raise 5, , "Rebuild after moving the component failed"
        If Not MoveRead(path, "Transform2 put and the assembly rebuilt", shiftText, wanted, boxBefore, shiftX, shiftY, shiftZ, kept, current) Then
            Err.Raise 5, , "The part " & path & " did not move by " & shiftText & " mm: " & dragText & "; SetTransformAndSolve2 returned " & CStr(solvedWorld) & " with the world transform and " & CStr(solvedLocal) & " with the local transform, it stayed at (" & NoteList(before) & ") and after Transform2 it is at (" & NoteList(current) & "), wanted (" & NoteList(wanted) & "); is its subassembly flexible?"
        End If
    End If
    fallbackSuccesses("flexible-move-transform2") = fallbackSuccesses("flexible-move-transform2") + 1
End Sub

Private Function FreshChild(ByVal path As String) As Object
    ' The part found again through the top assembly (the component tree, route 3; else by the route it was found by): what a move is judged from. A handle
    ' kept from before the move goes stale (field 2026.11.24.6: it read the old pose after the part had moved).
    Dim found As Object
    If InStr(path, "/") > 0 Then
        On Error Resume Next
        Set found = LocateComponent(path, 3)
        If Err.Number <> 0 Then Set found = Nothing
        Err.Clear
        On Error GoTo 0
    End If
    If found Is Nothing Then Set found = LocateComponent(path)
    Set FreshChild = found
End Function

Private Function DragOperatorMove(ByVal component As Object, ByVal shiftX As Double, ByVal shiftY As Double, ByVal shiftZ As Double) As String
    ' The first rung of a drag (flexible-move-drag-operator): IAssemblyDoc.GetDragOperator, AddComponent(part, False), collision detection off, DragMode minimum move,
    ' TransformType translation, BeginDrag, Drag(translation) and EndDrag, on the part found through the top assembly (a handle the route found can be the subassembly document's own, which the operator would not move). The text says what every call answered (it goes into the log
    ' and the error); a failure of any call is not raised, the next rung is tried.
    Dim dragOperator As Object, translation As Object, steps As String, began As Boolean, answer As Boolean, second As Boolean, selected As Object, selectionNote As String
    Set topHandle = Nothing
    topHandleTried = False
    On Error GoTo Failed
    Set dragOperator = AssemblyDocument(doc).GetDragOperator()
    If dragOperator Is Nothing Then
        DragOperatorMove = "GetDragOperator returned Nothing"
        Exit Function
    End If
    ' Round 23 (field 2026.11.25.1, SolidWorks 2026: AddComponent answered False for the handle found through the top assembly's component tree, the operator did
    ' nothing): the part is selected by its full path and the operator is given the component ISelectionMgr.GetSelectedObjectsComponent4 answers, the part as the
    ' top assembly sees it; the handle used before is the fallback when that one is refused or there is none.
    Set selected = SelectedComponent(component, selectionNote)
    NoteOption "drag handle of " & CStr(component.Name2) & ": " & selectionNote
    Set topHandle = selected
    topHandleTried = True
    If selected Is Nothing Then
        answer = dragOperator.AddComponent(component, False)
        steps = "AddComponent returned " & CStr(answer)
    Else
        answer = dragOperator.AddComponent(selected, False)
        steps = "AddComponent returned " & CStr(answer)
        If Not answer Then
            second = dragOperator.AddComponent(component, False)
            steps = "AddComponent returned " & CStr(answer) & " (selected handle) and " & CStr(second) & " (current handle)"
        End If
    End If
    On Error Resume Next
    dragOperator.CollisionDetectionEnabled = False
    If Err.Number <> 0 Then
        steps = steps & ", CollisionDetectionEnabled raised (Err " & CStr(Err.Number) & " " & Err.Description & ")"
    Else
        steps = steps & ", CollisionDetectionEnabled = False"
    End If
    Err.Clear
    On Error GoTo Failed
    dragOperator.DragMode = swDragModeMinimumMove
    dragOperator.TransformType = swDragTransformTranslation
    Set translation = MovedTransform(Array(1#, 0#, 0#, 0#, 1#, 0#, 0#, 0#, 1#, 0#, 0#, 0#, 1#, 0#, 0#, 0#), shiftX, shiftY, shiftZ)
    began = dragOperator.BeginDrag()
    steps = steps & ", BeginDrag returned " & CStr(began)
    If began Then
        answer = dragOperator.Drag(translation)
        steps = steps & ", Drag returned " & CStr(answer)
        dragOperator.EndDrag
        steps = steps & ", EndDrag called"
    End If
    DragOperatorMove = "IDragOperator: " & steps
    Exit Function
Failed:
    steps = steps & ", raised (Err " & CStr(Err.Number) & " " & Err.Description & ")"
    Err.Clear
    If began Then
        On Error Resume Next
        dragOperator.EndDrag
        Err.Clear
        On Error GoTo 0
    End If
    DragOperatorMove = "IDragOperator: " & steps
End Function

Private Function SelectedComponent(ByVal component As Object, ByRef note As String) As Object
    ' The part as the top assembly sees it: it is selected by its full component path with IModelDocExtension.SelectByID2 (the forms Name2@Title, the @ chain
    ' pin-1@pair2-1@Title and pin-1@Title/pair2-1, in turn) and ISelectionMgr.GetSelectedObjectsComponent4(1, -1) answers the component.
    Dim title As String, nameText As String, parts As Variant, forms(2) As String, reversed As String, rest As String, tried As String
    Dim i As Long, j As Long, last As Long, selectedCount As Long, returned As Boolean, handle As Object
    title = CStr(doc.GetTitle())
    If LCase$(Right$(title, 7)) = ".sldasm" Then title = Left$(title, Len(title) - 7)
    nameText = CStr(component.Name2)
    parts = Split(nameText, "/")
    forms(0) = nameText & "@" & title
    For j = UBound(parts) To 0 Step -1
        If Len(reversed) > 0 Then reversed = reversed & "@"
        reversed = reversed & CStr(parts(j))
    Next j
    forms(1) = reversed & "@" & title
    last = 1
    If UBound(parts) > 0 Then
        rest = CStr(parts(0))
        For j = 1 To UBound(parts) - 1
            rest = rest & "/" & CStr(parts(j))
        Next j
        forms(2) = CStr(parts(UBound(parts))) & "@" & title & "/" & rest
        last = 2
    End If
    For i = 0 To last
        Set handle = Nothing
        selectedCount = 0
        returned = False
        On Error Resume Next
        doc.ClearSelection2 True
        returned = doc.Extension.SelectByID2(forms(i), "COMPONENT", 0#, 0#, 0#, False, 0, Nothing, 0)
        selectedCount = doc.SelectionManager.GetSelectedObjectCount2(-1)
        If selectedCount > 0 Then Set handle = doc.SelectionManager.GetSelectedObjectsComponent4(1, -1)
        If Err.Number <> 0 Then
            If Len(tried) > 0 Then tried = tried & " | "
            tried = tried & forms(i) & " raised (Err " & CStr(Err.Number) & " " & Err.Description & ")"
            Err.Clear
            Set handle = Nothing
        Else
            If Len(tried) > 0 Then tried = tried & " | "
            tried = tried & forms(i) & ": SelectByID2 returned " & CStr(returned) & ", " & CStr(selectedCount) & " selected, GetSelectedObjectsComponent4 gave " & IIf(handle Is Nothing, "nothing", "a component")
        End If
        On Error GoTo 0
        If Not handle Is Nothing Then
            doc.ClearSelection2 True
            Set SelectedComponent = handle
            note = "selected as " & forms(i) & ": SelectByID2 returned " & CStr(returned) & ", " & CStr(selectedCount) & " selected, GetSelectedObjectsComponent4 gave a component"
            Exit Function
        End If
    Next i
    doc.ClearSelection2 True
    note = "no selection gave a component (" & tried & ")"
End Function

Private Function FeatureNames() As Object
    Dim names As Object, feature As Object
    Set names = CreateObject("Scripting.Dictionary")
    Set feature = doc.FirstFeature()
    Do While Not feature Is Nothing
        names(CStr(feature.Name)) = True
        Set feature = feature.GetNextFeature()
    Loop
    Set FeatureNames = names
End Function

Private Function MateNames() As Object
    ' The names of the MateGroup's sub-features (the assembly's mates).
    Dim names As Object, group As Object, feature As Object
    Set names = CreateObject("Scripting.Dictionary")
    Set feature = doc.FirstFeature()
    Do While Not feature Is Nothing
        If feature.GetTypeName2() = "MateGroup" Then Set group = feature
        Set feature = feature.GetNextFeature()
    Loop
    If Not group Is Nothing Then
        Set feature = group.GetFirstSubFeature()
        Do While Not feature Is Nothing
            names(CStr(feature.Name)) = True
            Set feature = feature.GetNextSubFeature()
        Loop
    End If
    Set MateNames = names
End Function

Private Function MateCount() As Long
    MateCount = MateNames().Count
End Function

Private Function AxisThrough(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal dx As Double, ByVal dy As Double, ByVal dz As Double) As Object
    ' A reference axis through the point (meters) along (dx, dy, dz): a construction line of a 3D sketch and IModelDoc2.InsertAxis2, as WorldAxis makes the axes through
    ' the origin. The axis must be NEW (a RefAxis that was not in the tree before InsertAxis2); sketch3dOpen tells CleanUpTemporary that an error left the 3D sketch open.
    Dim segment As Object, axesBefore As Object, feature As Object, made As Object
    Set axesBefore = CreateObject("Scripting.Dictionary")
    Set feature = doc.FirstFeature()
    Do While Not feature Is Nothing
        If feature.GetTypeName2() = "RefAxis" Then axesBefore(CStr(feature.Name)) = True
        Set feature = feature.GetNextFeature()
    Loop
    doc.ClearSelection2 True
    doc.SketchManager.Insert3DSketch True
    sketch3dOpen = True
    Set segment = doc.SketchManager.CreateLine(x, y, z, x + dx * 0.01, y + dy * 0.01, z + dz * 0.01)
    Require segment, "Axis line failed"
    segment.ConstructionGeometry = True
    doc.SketchManager.Insert3DSketch True
    sketch3dOpen = False
    doc.ClearSelection2 True
    Pick segment, False, 0
    If Not doc.InsertAxis2(True) Then Err.Raise 5, , "Reference axis failed"
    Set made = NewestOfType("RefAxis")
    If made Is Nothing Then Err.Raise 5, , "InsertAxis2 made no axis (no RefAxis feature in the tree; " & CStr(axesBefore.Count) & " older axes)"
    If axesBefore.Exists(CStr(made.Name)) Then Err.Raise 5, , "InsertAxis2 made no axis (the newest RefAxis, " & CStr(made.Name) & ", was in the tree before; " & CStr(axesBefore.Count) & " older axes)"
    Set AxisThrough = made
End Function

Private Function DeleteFeatureNow(ByVal feature As Object) As String
    ' IFeature.Select2 and IModelDocExtension.DeleteSelection2 of one feature; the text of what failed, empty when it was deleted.
    Dim selected As Boolean, deleted As Boolean
    doc.ClearSelection2 True
    On Error Resume Next
    selected = feature.Select2(False, 0)
    deleted = doc.Extension.DeleteSelection2(0)
    If Err.Number <> 0 Then
        DeleteFeatureNow = CStr(feature.Name) & ": raised (Err " & CStr(Err.Number) & " " & Err.Description & ")"
        Err.Clear
    ElseIf Not deleted Then
        DeleteFeatureNow = CStr(feature.Name) & ": Select2 returned " & CStr(selected) & ", DeleteSelection2 returned " & CStr(deleted)
    End If
    On Error GoTo 0
    doc.ClearSelection2 True
End Function

Private Function CleanUpTemporary(ByVal namesBefore As Object, ByVal mateNamesBefore As Object) As String
    ' Closes a 3D sketch left open, then deletes what the temporary-mate rung made: the mates that were not in the MateGroup before, the new reference axes and the
    ' new sketches (every feature that was not in the tree before, except the Mates folder). Safe to call again. The failures, "" for none.
    Dim feature As Object, group As Object, fresh As Collection, item As Variant, text As String, one As String
    Set fresh = New Collection
    If sketch3dOpen Then
        On Error Resume Next
        doc.SketchManager.Insert3DSketch True
        If Err.Number <> 0 Then text = "closing the 3D sketch raised (Err " & CStr(Err.Number) & " " & Err.Description & ")"
        Err.Clear
        On Error GoTo 0
        sketch3dOpen = False
    End If
    Set feature = doc.FirstFeature()
    Do While Not feature Is Nothing
        If feature.GetTypeName2() = "MateGroup" Then Set group = feature
        Set feature = feature.GetNextFeature()
    Loop
    If Not group Is Nothing Then
        Set feature = group.GetFirstSubFeature()
        Do While Not feature Is Nothing
            If Not mateNamesBefore.Exists(CStr(feature.Name)) Then fresh.Add feature
            Set feature = feature.GetNextSubFeature()
        Loop
        For Each item In fresh
            one = DeleteFeatureNow(item)
            If Len(one) > 0 Then text = text & IIf(Len(text) > 0, " | ", "") & "mate " & one
        Next item
    End If
    Set fresh = New Collection
    Set feature = doc.FirstFeature()
    Do While Not feature Is Nothing
        If Not namesBefore.Exists(CStr(feature.Name)) And feature.GetTypeName2() <> "MateGroup" Then fresh.Add feature
        Set feature = feature.GetNextFeature()
    Loop
    For Each item In fresh
        If item.GetTypeName2() = "RefAxis" Then
            one = DeleteFeatureNow(item)
            If Len(one) > 0 Then text = text & IIf(Len(text) > 0, " | ", "") & "axis " & one
        End If
    Next item
    For Each item In fresh
        If item.GetTypeName2() <> "RefAxis" Then
            one = DeleteFeatureNow(item)
            If Len(one) > 0 Then text = text & IIf(Len(text) > 0, " | ", "") & "sketch " & one
        End If
    Next item
    CleanUpTemporary = text
End Function

Private Function TemporaryLeftovers(ByVal namesBefore As Object, ByVal mateNamesBefore As Object) As String
    ' What the rung left in the assembly: the mates and top-level features that were not there before it ("" for nothing).
    Dim nowMates As Object, nowFeatures As Object, key As Variant, text As String
    Set nowMates = MateNames()
    Set nowFeatures = FeatureNames()
    For Each key In nowMates.Keys
        If Not mateNamesBefore.Exists(CStr(key)) Then text = text & IIf(Len(text) > 0, "; ", "") & "mate " & CStr(key)
    Next key
    For Each key In mateNamesBefore.Keys
        If Not nowMates.Exists(CStr(key)) Then text = text & IIf(Len(text) > 0, "; ", "") & "mate missing " & CStr(key)
    Next key
    For Each key In nowFeatures.Keys
        If Not namesBefore.Exists(CStr(key)) Then text = text & IIf(Len(text) > 0, "; ", "") & "feature " & CStr(key)
    Next key
    TemporaryLeftovers = text
End Function

Private Function TemporaryMateMove(ByVal path As String, ByVal start As Object, ByVal shiftText As String, ByVal wanted As Variant, ByVal boxBefore As Variant, ByVal shiftX As Double, ByVal shiftY As Double, ByVal shiftZ As Double, ByVal kept As Object, ByRef text As String) As Boolean
    ' A24 flexible-move-temporary-mate: the part is moved by a Concentric mate (IAssemblyDoc.AddMate5, swMateCONCENTRIC) between its cylindrical face, taken in the top
    ' assembly's context (the selected handle of the drag operator's rung, else one selected here, else start; IComponent2.GetCorrespondingEntity), and a reference axis
    ' through the wanted place along the cylinder's axis. Read through a part found again (MoveRead); the mate, the axis and the 3D sketch are then deleted, the assembly is
    ' rebuilt and the part must STILL be at the wanted place (it is free in X and Y). The MateGroup's mates and the tree's features are recorded before and compared after
    ' EVERY path: whatever the rung left behind stops the recipe (a later rung must never run on, or the assembly be saved with, a stray mate, axis or sketch). True when the
    ' part moved; False leaves the part where it was and the next rung is tried; a part that goes back when the mate is deleted raises. On 2021, 2023 and 2026
    ' SetTransformAndSolve2 never moved the pin (on 2026 it reset it to its subassembly-local pose), so this rung is before it.
    Dim component As Object, model As Object, bodies As Variant, body As Variant, faces As Variant, candidate As Variant, face As Object, surface As Object
    Dim params As Variant, totalValues As Variant, heading(2) As Double, there(2) As Double, size As Double, j As Long, k As Long
    Dim axisFeature As Object, entity As Object, mate As Object, errors As Long, tried As String, aligns As Variant, alignNow As Long, handleKind As String, selectionNote As String
    Dim namesBefore As Object, mateNamesBefore As Object, matesBefore As Long, matesDuring As Long, nowValues As Variant, afterValues As Variant, failures As String, problem As String
    Dim moved As Boolean, movedAfter As Boolean, steps As String, leftOver As String, deleteProblems As String
    RecordMitigation "flexible-move-temporary-mate", True, True
    Set namesBefore = FeatureNames()
    Set mateNamesBefore = MateNames()
    matesBefore = mateNamesBefore.Count
    matesDuring = matesBefore
    sketch3dOpen = False
    On Error GoTo Failed
    If Not topHandle Is Nothing Then
        Set component = topHandle
        handleKind = "the selected handle of the drag operator"
    Else
        If Not topHandleTried Then
            Set component = SelectedComponent(start, selectionNote)
            NoteOption "temporary mate handle of " & CStr(start.Name2) & ": " & selectionNote
            handleKind = "the handle selected for the mate"
        End If
        If component Is Nothing Then
            Set component = start
            handleKind = "the handle found by the route (no selected handle)"
        End If
    End If
    NoteOption "temporary mate: the face is mapped through " & handleKind
    Set model = component.GetModelDoc2()
    Require model, "Component model is not loaded"
    bodies = PartDocument(model).GetBodies2(0, False)
    If Not IsEmpty(bodies) Then
        For Each body In bodies
            faces = body.GetFaces()
            If Not IsEmpty(faces) And face Is Nothing Then
                For Each candidate In faces
                    If face Is Nothing Then
                        Set surface = candidate.GetSurface()
                        If Not surface Is Nothing Then
                            If surface.IsCylinder() Then Set face = candidate
                        End If
                    End If
                Next candidate
            End If
        Next body
    End If
    Require face, "The part has no cylindrical face"
    params = face.GetSurface().CylinderParams
    totalValues = component.GetTotalTransform(True).ArrayData
    For j = 0 To 2
        heading(j) = 0#
        there(j) = CDbl(totalValues(9 + j))
        For k = 0 To 2
            heading(j) = heading(j) + CDbl(params(3 + k)) * CDbl(totalValues(3 * k + j))
            there(j) = there(j) + CDbl(params(k)) * CDbl(totalValues(3 * k + j))
        Next k
    Next j
    size = Sqr(heading(0) ^ 2 + heading(1) ^ 2 + heading(2) ^ 2)
    For j = 0 To 2
        heading(j) = heading(j) / size
        ' The axis target as the Python twin has it: the cylinder's axis point in the world plus (wanted - the pose the part has now), mm to meters.
        there(j) = there(j) + (CDbl(wanted(j)) - CDbl(totalValues(9 + j)) * 1000#) * 0.001
    Next j
    steps = "axis through (" & NoteList(Array(there(0) * 1000#, there(1) * 1000#, there(2) * 1000#)) & ") mm along (" & NoteList(Array(heading(0), heading(1), heading(2))) & ")"
    Set axisFeature = AxisThrough(there(0), there(1), there(2), heading(0), heading(1), heading(2))
    Set entity = component.GetCorrespondingEntity(face)
    Require entity, "The cylindrical face has no counterpart in the top assembly"
    aligns = Array(swMateAlignCLOSEST, swMateAlignALIGNED, swMateAlignANTI_ALIGNED)
    For j = 0 To 2
        alignNow = CLng(aligns(j))
        doc.ClearSelection2 True
        Pick entity, False, 1
        SelectFeature axisFeature, True, 1, "Temporary axis", "AXIS"
        errors = 0
        Set mate = AssemblyDocument(doc).AddMate5(swMateCONCENTRIC, alignNow, False, 0#, 0#, 0#, 1#, 1#, 0#, 0#, 0#, False, False, 0, errors)
        tried = tried & IIf(Len(tried) > 0, ", ", "") & "Align " & CStr(alignNow) & " answered error " & CStr(errors)
        If errors = swAddMateError_NoError And Not mate Is Nothing Then Exit For
    Next j
    steps = steps & "; AddMate5 Concentric: " & tried
    If errors <> swAddMateError_NoError Or mate Is Nothing Then Err.Raise 5, , "AddMate5 Concentric made no mate (" & tried & ")"
    matesDuring = MateCount()
    moved = MoveRead(path, "temporary Concentric mate to the axis (" & steps & "; mates " & CStr(matesBefore) & " -> " & CStr(matesDuring) & ")", shiftText, wanted, boxBefore, shiftX, shiftY, shiftZ, kept, nowValues)
    If Not moved Then
        text = "the temporary Concentric mate left the part at (" & NoteList(nowValues) & ")"
    Else
        deleteProblems = CleanUpTemporary(namesBefore, mateNamesBefore)
        doc.EditRebuild3
        movedAfter = MoveRead(path, "temporary mate, axis and 3D sketch deleted and the assembly rebuilt", shiftText, wanted, boxBefore, shiftX, shiftY, shiftZ, kept, afterValues)
    End If
    GoTo Finished
Failed:
    problem = "(line " & CStr(Erl) & ") " & Err.Description
    Err.Clear
Finished:
    On Error Resume Next
    failures = CleanUpTemporary(namesBefore, mateNamesBefore)
    If Err.Number <> 0 Then failures = failures & " clean-up raised (Err " & CStr(Err.Number) & " " & Err.Description & ")"
    Err.Clear
    On Error GoTo 0
    leftOver = TemporaryLeftovers(namesBefore, mateNamesBefore)
    If Len(leftOver) > 0 Then
        Err.Raise 5, , "The temporary Concentric mate rung for " & path & " left " & leftOver & " in the assembly (" & IIf(Len(failures & deleteProblems) > 0, "clean-up: " & deleteProblems & " " & failures, "nothing reported failing") & IIf(Len(problem) > 0, "; the rung failed with: " & problem, "") & "); the recipe stops here, no later rung runs on it"
    End If
    If Len(problem) > 0 Then
        text = "temporary Concentric mate: " & problem
        Exit Function
    End If
    If Not moved Then Exit Function
    If Not movedAfter Then
        Err.Raise 5, , "The part " & path & " went back when the temporary Concentric mate was deleted: it read (" & NoteList(nowValues) & ") mm with the mate and (" & NoteList(afterValues) & ") mm after the mate, its axis and its 3D sketch were deleted and the assembly rebuilt, wanted (" & NoteList(wanted) & ") mm; the mate is not kept (the mate count would differ from the answer key)"
    End If
    fallbackSuccesses("flexible-move-temporary-mate") = fallbackSuccesses("flexible-move-temporary-mate") + 1
    text = "temporary Concentric mate moved the part"
    TemporaryMateMove = True
End Function

Private Function VirtualComponent() As Object
    ' The one virtual top-level component, or Nothing.
    Dim all As Variant, item As Variant, found As Long
    all = AssemblyDocument(doc).GetComponents(True)
    If IsArray(all) Then
        For Each item In all
            If item.IsVirtual Then
                found = found + 1
                Set VirtualComponent = item
            End If
        Next item
    End If
    If found <> 1 Then Set VirtualComponent = Nothing
End Function

Private Function MakeVirtualComponent(ByVal label As String) As Object
    ' Make Virtual on a placed part (A23b): IComponent2.MakeVirtual2; if no component is virtual afterwards, the component is selected and
    ' IComponent2.MakeVirtual is called (make-virtual-selected). The virtual component has a new name, so it is found again by IsVirtual.
    Dim component As Object, fresh As Object
    Set component = components(label)
    component.MakeVirtual2 False
    Set fresh = VirtualComponent()
    If fresh Is Nothing Then
        RecordMitigation "make-virtual-selected", True, True
        doc.ClearSelection2 True
        If Not component.Select4(False, Nothing, False) Then Err.Raise 5, , "Component selection failed"
        component.MakeVirtual
        Set fresh = VirtualComponent()
        If fresh Is Nothing Then Err.Raise 5, , "No component is virtual after MakeVirtual2(False) and after MakeVirtual of the selected component " & CStr(component.Name2)
        fallbackSuccesses("make-virtual-selected") = fallbackSuccesses("make-virtual-selected") + 1
    End If
    Set components(label) = fresh
    NoteOption "component " & label & " is virtual now (name " & CStr(fresh.Name2) & ")"
    Set MakeVirtualComponent = fresh
End Function

Private Function DepthDimension(ByVal model As Object, ByVal wanted As Double) As Object
    ' The depth dimension of the first extrusion of a box part (its first display dimension), which must hold the part's own height.
    Dim feature As Object, display As Object
    Set feature = model.FirstFeature()
    Do While Not feature Is Nothing
        If feature.GetTypeName2() = "Extrusion" Then
            Set display = feature.GetFirstDisplayDimension()
            Require display, "The extrusion has no dimension to edit"
            Set DepthDimension = display.GetDimension2(0)
            Require DepthDimension, "Extrusion depth dimension unavailable"
            If wanted >= 0# Then
                If Abs(CDbl(DepthDimension.SystemValue) - wanted) > 0.000001 Then Err.Raise 5, , "The first dimension of the extrusion is " & CStr(DepthDimension.SystemValue) & " m, not the depth " & CStr(wanted) & " m"
            End If
            Exit Function
        End If
        Set feature = feature.GetNextFeature()
    Loop
    Err.Raise 5, , "The part has no Extrusion feature to edit"
End Function

Private Function CopyPartFile(ByVal recipe As String, ByVal file As String) As Object
    ' Open the run's own part file silently and save it under another name beside it. The document is the copy from then on; the original
    ' file on disk is not written. Returns the open copy.
    Dim model As Object, errors As Long, warnings As Long
    Set model = app.OpenDoc6(currentFolder & "\" & recipe & ".sldprt", swDocPART, swOpenDocOptions_Silent, "", errors, warnings)
    If errors <> 0 Then Err.Raise 5, , "SolidWorks OpenDoc6 error " & CStr(errors) & " opening " & recipe & " to copy it"
    Require model, "The part to copy could not be opened"
    SaveModel model, currentFolder & "\" & file & ".sldprt", True
    If InStr(extraFiles, Quote(file & ".sldprt")) = 0 Then extraFiles = extraFiles & "," & Quote(file & ".sldprt")
    Set CopyPartFile = model
End Function

Private Sub CopyPart(ByVal recipe As String, ByVal file As String)
    ' A23c: the block's file is a copy of P01a made for this recipe (the run's P01a.sldprt is shared with other recipes).
    Dim model As Object
    Set model = CopyPartFile(recipe, file)
    app.CloseDoc model.GetTitle()
    NoteOption file & ".sldprt is a copy of " & recipe & ".sldprt; the original file is not touched"
End Sub

Private Function PartDepthGeometry(ByVal model As Object) As Double
    ' The depth of a part from its own geometry, the arbiter of a configuration's depth (field 2026.11.24.3: a dimension handle read the last value
    ' written in every configuration): the z extent of its first solid body (IPartDoc.GetBodies2 + IBody2.GetBodyBox: x low, y low, z low, x high,
    ' y high, z high, meters), else IPartDoc.GetPartBox.
    Dim bodies As Variant, body As Object, box As Variant, found As Boolean
    On Error Resume Next
    bodies = PartDocument(model).GetBodies2(swSolidBody, True)
    If Err.Number = 0 Then
        If IsArray(bodies) Then
            Set body = bodies(0)
            box = body.GetBodyBox()
            If Err.Number = 0 Then found = IsArray(box)
        End If
    End If
    Err.Clear
    If Not found Then
        box = PartDocument(model).GetPartBox(True)
        If Err.Number = 0 Then found = IsArray(box)
    End If
    On Error GoTo 0
    If Not found Then Err.Raise 5, , "The part has no box to read its depth from (GetBodyBox and GetPartBox gave none)"
    PartDepthGeometry = CDbl(box(5)) - CDbl(box(2))
End Function

Private Function ConfigurationDepth(ByVal model As Object, ByVal lastDimension As Object, ByVal configName As String) As Double
    ' The depth of the configuration by the part's GEOMETRY (the arbiter), after activating it and a rebuild; IDimension.GetSystemValue3 and
    ' IDimension.SystemValue are read too and logged beside it.
    Dim geometry As Double, text As String, got As Double, values As Variant
    ActivateConfiguration model, configName, "the part configuration"
    RebuildNoted model, "activating configuration " & configName
    geometry = PartDepthGeometry(model)
    text = "geometry " & NoteNumber(geometry) & " m"
    On Error Resume Next
    values = lastDimension.GetSystemValue3(swSetValue_InSpecificConfigurations, StringArray1(configName))
    If Err.Number = 0 And IsArray(values) Then
        got = CDbl(values(0))
        text = text & ", GetSystemValue3 " & NoteNumber(got) & " m" & IIf(Abs(got - geometry) <= 0.000001, "", " (disagrees with the geometry)")
    Else
        text = text & ", GetSystemValue3 unreadable (" & Err.Description & ")"
    End If
    Err.Clear
    got = CDbl(lastDimension.SystemValue)
    If Err.Number = 0 Then
        text = text & ", SystemValue " & NoteNumber(got) & " m" & IIf(Abs(got - geometry) <= 0.000001, "", " (disagrees with the geometry)")
    Else
        text = text & ", SystemValue unreadable (" & Err.Description & ")"
    End If
    Err.Clear
    On Error GoTo 0
    NoteOption "configuration " & configName & " depth: " & text
    ConfigurationDepth = geometry
End Function

Private Sub SetDepth(ByVal lastDimension As Object, ByVal depth As Double, ByVal which As Long, ByVal configName As String)
    ' IDimension.SetSystemValue3 with its return value (swSetValueReturnStatus_e) logged.
    Dim status As Long
    If which = swSetValue_InSpecificConfigurations Then
        status = lastDimension.SetSystemValue3(depth, which, StringArray1(configName))
        NoteOption "SetSystemValue3(" & NoteNumber(depth) & ", InSpecificConfigurations, [" & configName & "]) returned " & CStr(status)
    Else
        status = lastDimension.SetSystemValue3(depth, which, Nothing)
        NoteOption "SetSystemValue3(" & NoteNumber(depth) & ", InThisConfiguration) returned " & CStr(status)
    End If
End Sub

Private Sub PartConfiguration(ByVal recipe As String, ByVal file As String, ByVal configName As String, ByVal originalMm As Double, ByVal heightMm As Double, ByVal activeName As String)
    ' A26: a copy of the part with a second configuration whose extrusion depth is heightMm. Every write is checked by the part's GEOMETRY
    ' (ConfigurationDepth), not by the dimension handle. Routes: 1 IDimension.SetSystemValue3 for the one configuration; 2 the configuration activated and
    ' SetSystemValue3 for this configuration (config-dimension-this-configuration); 3 the configuration activated, the dimension fetched again (a fresh
    ' handle) and SetSystemValue3 for this configuration (config-dimension-fresh-handle). When a route left the new depth right but changed the original
    ' configuration too, the original depth is set back for its own configuration with a fresh handle in it (also config-dimension-fresh-handle).
    Dim model As Object, lastDimension As Object, configManager As Object, defaultName As String, original As Double, height As Double
    Dim tallDepth As Double, defaultDepth As Double, addedConfig As Object, route As Long, enteredThis As Boolean, enteredFresh As Boolean, usedName As String
    Set model = CopyPartFile(recipe, file)
    original = originalMm * 0.001
    height = heightMm * 0.001
    Set lastDimension = DepthDimension(model, original)
    Set configManager = model.ConfigurationManager
    Require configManager, "Configuration configManager unavailable"
    defaultName = CStr(configManager.ActiveConfiguration.Name)
    ' The depth is the Z extent of the body: checked once in the original configuration, so a wrong axis assumption is an error, not a silent one.
    If Abs(PartDepthGeometry(model) - original) > 0.000001 Then Err.Raise 5, , "The part geometry is " & CStr(PartDepthGeometry(model)) & " m along Z in configuration " & defaultName & " but its extrusion depth is " & CStr(original) & " m: the depth is not the Z extent of its box"
    Set addedConfig = configManager.AddConfiguration(configName, "", "", 0, "", "")
    Require addedConfig, "AddConfiguration returned no configuration: name=" & configName
    SetDepth lastDimension, height, swSetValue_InSpecificConfigurations, configName
    tallDepth = ConfigurationDepth(model, lastDimension, configName)
    defaultDepth = ConfigurationDepth(model, lastDimension, defaultName)
    For route = 0 To 2
        If Abs(tallDepth - height) <= 0.000001 And Abs(defaultDepth - original) > 0.000001 Then
            ' The new depth is right and the original is not: set the original back in its own configuration with a fresh handle.
            If Not enteredFresh Then RecordMitigation "config-dimension-fresh-handle", True, True
            enteredFresh = True
            ActivateConfiguration model, defaultName, "the original configuration"
            SetDepth DepthDimension(model, -1#), original, swSetValue_InSpecificConfigurations, defaultName
            usedName = "config-dimension-fresh-handle"
            tallDepth = ConfigurationDepth(model, lastDimension, configName)
            defaultDepth = ConfigurationDepth(model, lastDimension, defaultName)
        End If
        If Abs(tallDepth - height) <= 0.000001 And Abs(defaultDepth - original) <= 0.000001 Then Exit For
        If route = 2 Then Err.Raise 5, , "Configuration depths read back " & configName & " " & CStr(tallDepth) & " m and " & defaultName & " " & CStr(defaultDepth) & " m (by the geometry), wanted " & CStr(height) & " and " & CStr(original) & ", after SetSystemValue3 for the specific configuration, for this configuration, with a fresh handle, and the original set back"
        If route = 0 Then
            If Not enteredThis Then RecordMitigation "config-dimension-this-configuration", True, True
            enteredThis = True
            ActivateConfiguration model, configName, "the new configuration"
            SetDepth lastDimension, height, swSetValue_InThisConfiguration, ""
            usedName = "config-dimension-this-configuration"
        Else
            If Not enteredFresh Then RecordMitigation "config-dimension-fresh-handle", True, True
            enteredFresh = True
            ActivateConfiguration model, configName, "the new configuration"
            SetDepth DepthDimension(model, -1#), height, swSetValue_InThisConfiguration, ""
            usedName = "config-dimension-fresh-handle"
        End If
        tallDepth = ConfigurationDepth(model, lastDimension, configName)
        defaultDepth = ConfigurationDepth(model, lastDimension, defaultName)
    Next route
    If Len(usedName) > 0 Then fallbackSuccesses(usedName) = fallbackSuccesses(usedName) + 1
    ActivateConfiguration model, IIf(activeName = "Default", defaultName, activeName), "the part configuration"
    NoteOption file & ".sldprt: configurations " & defaultName & " depth " & CStr(defaultDepth) & " m, " & configName & " depth " & CStr(tallDepth) & " m"
    SaveModel model, currentFolder & "\" & file & ".sldprt", True
    If model.GetSaveFlag() Then Err.Raise 5, , file & ".sldprt still has unsaved changes after SaveAs"
    AddPartReadBack model, file, Array(defaultName, configName), Array(defaultDepth, tallDepth), IIf(activeName = "Default", defaultName, activeName)
    app.CloseDoc model.GetTitle()
End Sub

Private Sub AddPartReadBack(ByVal model As Object, ByVal file As String, ByVal configNames As Variant, ByVal depthValues As Variant, ByVal activeName As String)
    ' What the saved part file must say when it is read again from disk (CheckSavedStates): its configurations, the active one, and the depth of the
    ' extrusion in each configuration (meters; configNames and depthValues run together).
    Dim entry As Object
    Set entry = CreateObject("Scripting.Dictionary")
    entry("kind") = "part"
    entry("file") = file
    entry("title") = CStr(model.GetTitle())
    entry("configs") = configNames
    entry("depths") = depthValues
    entry("active") = activeName
    stateChecks.Add entry
End Sub

Private Function ReadBackPart(ByVal entry As Object) As String
    ' Close the part (it is not referenced any more: the assembly is closed), open the file that was saved and read the depths back.
    Dim model As Object, errors As Long, warnings As Long, existing As Variant, item As Variant, configs As Variant, depths As Variant
    Dim names As String, found As Long, count As Long, i As Long, got As Double, report As String, message As String, listed As Boolean
    app.CloseDoc CStr(entry("title"))
    app.CloseDoc CStr(entry("file")) & ".sldprt"
    Set model = app.OpenDoc6(currentFolder & "\" & CStr(entry("file")) & ".sldprt", swDocPART, swOpenDocOptions_Silent, "", errors, warnings)
    If errors <> 0 Then Err.Raise 5, , "SolidWorks OpenDoc6 error " & CStr(errors) & " reopening " & CStr(entry("file")) & ".sldprt to read it back"
    Require model, "The saved part " & CStr(entry("file")) & ".sldprt could not be reopened to read it back"
    On Error GoTo Failed
    configs = entry("configs")
    depths = entry("depths")
    existing = model.GetConfigurationNames()
    For Each item In existing
        If Len(names) > 0 Then names = names & ", "
        names = names & CStr(item)
        count = count + 1
        listed = False
        For i = 0 To UBound(configs)
            If CStr(configs(i)) = CStr(item) Then listed = True
        Next i
        If listed Then found = found + 1
    Next item
    If count <> UBound(configs) + 1 Or found <> count Then Err.Raise 5, , "Saved part " & CStr(entry("file")) & ".sldprt has configurations " & names & ", expected " & Join(configs, ", ")
    If CStr(model.ConfigurationManager.ActiveConfiguration.Name) <> CStr(entry("active")) Then Err.Raise 5, , "Saved part " & CStr(entry("file")) & ".sldprt has configuration " & CStr(model.ConfigurationManager.ActiveConfiguration.Name) & " active, expected " & CStr(entry("active"))
    For i = 0 To UBound(configs)
        ActivateConfiguration model, CStr(configs(i)), "the saved part configuration"
        RebuildNoted model, "activating the saved part configuration"
        got = PartDepthGeometry(model)
        If Abs(got - CDbl(depths(i))) > 0.000001 Then Err.Raise 5, , "Saved part " & CStr(entry("file")) & ".sldprt: the depth in configuration " & CStr(configs(i)) & " reads " & CStr(got) & " m, expected " & CStr(depths(i)) & " m (the change was not saved)"
        If Len(report) > 0 Then report = report & ", "
        report = report & CStr(configs(i)) & "=" & CStr(got) & " m"
    Next i
    ActivateConfiguration model, CStr(entry("active")), "the saved part configuration (reactivating)"
    app.CloseDoc model.GetTitle()
    ReadBackPart = "part " & CStr(entry("file")) & ".sldprt read back from the file: depth " & report
    Exit Function
Failed:
    message = "(line " & CStr(Erl) & "): " & Err.Description
    app.CloseDoc model.GetTitle()
    Err.Raise 5, , message
End Function

Private Sub SourceEdit(ByVal recipe As String, ByVal file As String, ByVal originalMm As Double, ByVal heightMm As Double)
    ' A23c: change the source part to heightMm high (the extrusion depth of the recipe's copy), rebuild it, go back to the assembly,
    ' rebuild that (the reference is updated) and read the block's top back from its box (padded about 0.44 mm).
    Dim keyName As Variant, label As String, component As Object, model As Object, lastDimension As Object, active As Object, errors As Long, box As Variant, topMm As Double
    For Each keyName In partFiles.Keys
        If partFiles(keyName) = file Then label = CStr(keyName)
    Next keyName
    If Len(label) = 0 Then Err.Raise 5, , "No component was placed from " & file
    Set component = components(label)
    Set model = component.GetModelDoc2()
    Require model, "Component model is not loaded"
    Set active = app.ActivateDoc3(model.GetTitle(), False, swRebuildActiveDoc, errors)
    Require active, "Part activation failed"
    Set lastDimension = DepthDimension(model, originalMm * 0.001)
    lastDimension.SystemValue = heightMm * 0.001
    If Not model.EditRebuild3() Then Err.Raise 5, , "Part rebuild failed"
    ' The assembly's SaveAs does not write a changed part it references, and a part closed unsaved loses the change: save the part itself, here, before
    ' the assembly is saved, and read the file back at the end (CheckSavedStates).
    SaveModel model, currentFolder & "\" & file & ".sldprt", True
    If model.GetSaveFlag() Then Err.Raise 5, , file & ".sldprt still has unsaved changes after SaveAs"
    AddPartReadBack model, file, Array(CStr(model.ConfigurationManager.ActiveConfiguration.Name)), Array(heightMm * 0.001), CStr(model.ConfigurationManager.ActiveConfiguration.Name)
    Set active = app.ActivateDoc3(doc.GetTitle(), False, swRebuildActiveDoc, errors)
    Require active, "Assembly activation failed"
    If Not doc.ForceRebuild3(False) Then Err.Raise 5, , "Assembly rebuild failed"
    Set component = components(label)
    box = component.GetBox(False, False)
    If Not IsArray(box) Then Err.Raise 5, , "Component box unavailable after the update"
    topMm = CDbl(box(5)) * 1000#
    NoteOption "source " & file & ".sldprt edited to " & CStr(heightMm) & " mm high; the block in the assembly now reaches z = " & CStr(topMm) & " mm (box padded about 0.44)"
    If Abs(topMm - heightMm) > 1# Then Err.Raise 5, , "The block is not " & CStr(heightMm) & " mm high after the reference update: its box top is at z = " & CStr(topMm) & " mm"
End Sub

Private Function ReferencePlaneAt(ByVal baseName As String, ByVal offset As Double) As Object
    ' A reference plane parallel to a default plane (XY Front, XZ Top, YZ Right) at an offset (meters): the mirror plane.
    Dim feature As Object, count As Long, wanted As Long, made As Object
    wanted = InStr(1, "XY XZ YZ", baseName, vbBinaryCompare) \ 3
    doc.ClearSelection2 True
    Set feature = doc.FirstFeature()
    Do While Not feature Is Nothing
        If feature.GetTypeName2() = "RefPlane" Then
            If count = wanted Then Exit Do
            count = count + 1
        End If
        Set feature = feature.GetNextFeature()
    Loop
    Require feature, "Principal plane not found"
    If Not feature.Select2(False, 0) Then Err.Raise 5, , "Plane selection failed"
    If offset <> 0 Then
        Set made = doc.FeatureManager.InsertRefPlane(8, offset, 0, 0, 0, 0)
        Require made, "Reference plane creation failed"
        ' Not NewestFeature: an assembly keeps its Mates folder (MateGroup) last, so the newest feature is never this plane
        ' (field 2026.11.25.1, A20: the mirror was handed the Mates folder).
        Set feature = NewestOfType("RefPlane")
        Require feature, "Reference plane feature missing"
        NoteOption "reference plane " & NoteList(Array(offset * 1000#)) & " mm from " & baseName & ": " & feature.Name & " (" & feature.GetTypeName2() & ")"
    End If
    Set ReferencePlaneAt = feature
End Function

Private Function ArrayItems(ByVal value As Variant, ByRef lower As Long, ByRef upper As Long) As Boolean
    ' True when value is an allocated, non-empty array; lower and upper are its bounds (any base: a COM array can be 1-based). An unallocated or empty
    ' array (what SolidWorks answers for "none") makes UBound raise Err 9 "Subscript out of range" and answers False here.
    On Error Resume Next
    lower = 0
    upper = -1
    If IsArray(value) Then
        lower = LBound(value)
        upper = UBound(value)
        If Err.Number <> 0 Then
            lower = 0
            upper = -1
        End If
    End If
    ArrayItems = (upper >= lower)
    Err.Clear
    On Error GoTo 0
End Function

Private Function ItemAt(ByVal list As Variant, ByVal index As Long, ByRef entry As Object, ByRef reason As String) As Boolean
    ' list(index) as an object, read inside a guard: an element that cannot be indexed or is not an object (Empty, Nothing, a number) answers False with the
    ' reason, instead of ending the recipe with Err 9 "Subscript out of range" (SolidWorks 2023, field 2026.11.24.6: an A20 ended so, with nothing in the log).
    On Error Resume Next
    Set entry = Nothing
    Set entry = list(index)
    If Err.Number <> 0 Then
        reason = "item " & CStr(index) & " cannot be read (Err " & CStr(Err.Number) & " " & Err.Description & ")"
        ItemAt = False
    ElseIf entry Is Nothing Then
        reason = "item " & CStr(index) & " is Nothing"
        ItemAt = False
    Else
        ItemAt = True
    End If
    Err.Clear
    On Error GoTo 0
End Function

Private Function TypedEmpty(ByVal kind As Long) As Variant
    ' A zero-length array of one element type (0 Object, 1 Long, else String) for the "typed empty arrays" form of MirrorComponents3. Never made with
    ' ReDim x(0 To -1): that raises Err 9 "Subscript out of range" in VBA (A20 of the field run 2026.11.24.6 ended there, before any log line). An unallocated
    ' typed array is passed as it is (an unset array, as C# passes null); strings come from Split(""), which is documented to give an empty array. Where
    ' even that raises, VBA's Array() is used and the log says so.
    Dim emptyObjects() As Object, emptyLongs() As Long
    On Error Resume Next
    Select Case kind
        Case 0: TypedEmpty = emptyObjects
        Case 1: TypedEmpty = emptyLongs
        Case Else: TypedEmpty = Split("")
    End Select
    If Err.Number <> 0 Then
        NoteOption "an empty array of kind " & CStr(kind) & " could not be made (Err " & CStr(Err.Number) & " " & Err.Description & "); Array() is used"
        Err.Clear
        TypedEmpty = Array()
    End If
    On Error GoTo 0
End Function

Private Function ReadName2(ByVal item As Variant, ByRef nameText As String) As Boolean
    ' The instance name of a component; False, with the reason in nameText, when it cannot be read (SolidWorks 2021, field 2026.11.24.4: a Name2 read
    ' ended a mirror recipe with Err 9 "Subscript out of range" and nothing in the log said which component it was).
    On Error Resume Next
    nameText = CStr(item.Name2)
    If Err.Number <> 0 Then
        nameText = "unreadable (Err " & CStr(Err.Number) & " " & Err.Description & ")"
        ReadName2 = False
    Else
        ReadName2 = True
    End If
    Err.Clear
    On Error GoTo 0
End Function

Private Function ComponentNames() As Object
    ' The instance names of the top-level components. An empty or 1-based answer, or a handle whose Name2 cannot be read, does not stop it: the
    ' unreadable ones are counted and logged.
    Dim names As Object, all As Variant, i As Long, lower As Long, upper As Long, nameText As String, unreadable As Long, reason As String, entry As Object
    Set names = CreateObject("Scripting.Dictionary")
    all = AssemblyDocument(doc).GetComponents(True)
    If ArrayItems(all, lower, upper) Then
        For i = lower To upper
            If Not ItemAt(all, i, entry, nameText) Then
                unreadable = unreadable + 1
                reason = nameText
            ElseIf ReadName2(entry, nameText) Then
                names(nameText) = True
            Else
                unreadable = unreadable + 1
                reason = nameText
            End If
        Next i
    End If
    If unreadable > 0 Then NoteOption CStr(unreadable) & " top-level component handle(s) have no readable Name2: " & reason
    Set ComponentNames = names
End Function

Private Function NewComponents(ByVal before As Object) As Variant
    ' The top-level components that were not there before, ordered by the number at the end of their instance name. Handles whose Name2 cannot be read
    ' are skipped (and logged); an empty answer gives an empty array.
    Dim all As Variant, item As Object, found() As Object, count As Long, i As Long, j As Long, holder As Object
    Dim lower As Long, upper As Long, nameText As String, unreadable As Long, reason As String
    all = AssemblyDocument(doc).GetComponents(True)
    If ArrayItems(all, lower, upper) Then
        For i = lower To upper
            If Not ItemAt(all, i, item, nameText) Then
                unreadable = unreadable + 1
                reason = nameText
            ElseIf ReadName2(item, nameText) Then
                If Not before.Exists(nameText) Then
                    ReDim Preserve found(count)
                    Set found(count) = item
                    count = count + 1
                End If
            Else
                unreadable = unreadable + 1
                reason = nameText
            End If
        Next i
    End If
    If unreadable > 0 Then NoteOption CStr(unreadable) & " top-level component handle(s) have no readable Name2: " & reason
    If count = 0 Then
        NewComponents = Array()
        Exit Function
    End If
    For i = 0 To count - 2
        For j = 0 To count - 2 - i
            If InstanceSuffix(found(j)) > InstanceSuffix(found(j + 1)) Then
                Set holder = found(j)
                Set found(j) = found(j + 1)
                Set found(j + 1) = holder
            End If
        Next j
    Next i
    NewComponents = found
End Function

Private Function InstanceSuffix(ByVal component As Object) As Long
    Dim text As String
    If Not ReadName2(component, text) Then Exit Function
    text = Mid$(text, InStrRev(text, "-") + 1)
    If IsNumeric(text) Then InstanceSuffix = CLng(text)
End Function

Private Function FilletAxis(ByVal component As Object, ByRef direction As Variant) As Variant
    ' The rounded corner's fillet axis of the part the component is, in the top assembly (meters): the first cylindrical face of the part document's solid
    ' body (IFace2.GetSurface -> ISurface.CylinderParams: origin xyz, axis xyz, radius), carried by the component's world transform. Read from the part
    ' itself, so a part that was copied unmirrored shows it. The direction is returned in `direction`.
    Dim model As Object, bodies As Variant, body As Variant, faces As Variant, face As Variant, surface As Object, params As Variant, total As Variant, j As Long
    Dim point(2) As Double, axisDirection(2) As Double, paramLower As Long, paramUpper As Long, totalLower As Long, totalUpper As Long
    Set model = component.GetModelDoc2()
    Require model, "The mirrored part document is not loaded"
    bodies = PartDocument(model).GetBodies2(swSolidBody, True)
    If IsArray(bodies) Then
        For Each body In bodies
            faces = body.GetFaces()
            If IsArray(faces) Then
                For Each face In faces
                    Set surface = face.GetSurface()
                    Require surface, "A face of the part has no surface"
                    If surface.IsCylinder() Then
                        params = surface.CylinderParams
                        If Not ArrayItems(params, paramLower, paramUpper) Then Err.Raise 5, , "CylinderParams of a face of " & CStr(component.Name2) & " answered no array"
                        If paramUpper - paramLower < 5 Then Err.Raise 5, , "CylinderParams of a face of " & CStr(component.Name2) & " answered " & CStr(paramUpper - paramLower + 1) & " numbers, not 7"
                        total = component.GetTotalTransform(True).ArrayData
                        If Not ArrayItems(total, totalLower, totalUpper) Then Err.Raise 5, , "GetTotalTransform of " & CStr(component.Name2) & " answered no array"
                        If totalUpper - totalLower < 12 Then Err.Raise 5, , "GetTotalTransform of " & CStr(component.Name2) & " answered " & CStr(totalUpper - totalLower + 1) & " numbers, not 16"
                        For j = 0 To 2
                            point(j) = (CDbl(params(paramLower)) * CDbl(total(totalLower + j)) + CDbl(params(paramLower + 1)) * CDbl(total(totalLower + 3 + j)) + CDbl(params(paramLower + 2)) * CDbl(total(totalLower + 6 + j))) * CDbl(total(totalLower + 12)) + CDbl(total(totalLower + 9 + j))
                            axisDirection(j) = CDbl(params(paramLower + 3)) * CDbl(total(totalLower + j)) + CDbl(params(paramLower + 4)) * CDbl(total(totalLower + 3 + j)) + CDbl(params(paramLower + 5)) * CDbl(total(totalLower + 6 + j))
                        Next j
                        direction = Array(axisDirection(0), axisDirection(1), axisDirection(2))
                        FilletAxis = Array(point(0), point(1), point(2))
                        Exit Function
                    End If
                Next face
            End If
        Next body
    End If
    Err.Raise 5, , "The part " & CStr(component.Name2) & " has no cylindrical face to find its rounded corner by"
End Function

Private Function MirrorGeometryProblem(ByVal newComponent As Object, ByVal originalComponent As Object, ByVal axisIndex As Long, ByVal offset As Double) As String
    ' "" when the rounded corner of the new component lies at the mirror image (about the plane at offset, meters, along axisIndex) of the original's, else
    ' what was found. The fillet's axis is compared except along itself; 0.5 mm.
    Dim before As Variant, after As Variant, direction As Variant, other As Variant, wanted(2) As Double, size As Double, along As Double, worst As Double, i As Long
    Dim gap(2) As Double
    before = FilletAxis(originalComponent, direction)
    after = FilletAxis(newComponent, other)
    For i = 0 To 2
        wanted(i) = CDbl(before(i))
    Next i
    wanted(axisIndex) = 2# * offset - CDbl(before(axisIndex))
    size = Sqr(CDbl(direction(0)) ^ 2 + CDbl(direction(1)) ^ 2 + CDbl(direction(2)) ^ 2)
    For i = 0 To 2
        gap(i) = CDbl(after(i)) - wanted(i)
        along = along + gap(i) * CDbl(direction(i)) / size
    Next i
    For i = 0 To 2
        If Abs(gap(i) - along * CDbl(direction(i)) / size) > worst Then worst = Abs(gap(i) - along * CDbl(direction(i)) / size)
    Next i
    If worst > 0.0005 Then MirrorGeometryProblem = "the rounded corner of " & CStr(newComponent.Name2) & " is at (" & NoteList(Array(CDbl(after(0)) * 1000#, CDbl(after(1)) * 1000#, CDbl(after(2)) * 1000#)) & ") mm, the mirror image of the original is at (" & NoteList(Array(wanted(0) * 1000#, wanted(1) * 1000#, wanted(2) * 1000#)) & ")"
End Function

Private Function MirrorFormText(ByVal form As Long) As String
    Select Case form
        Case 0: MirrorFormText = "empty arrays"
        Case 1: MirrorFormText = "Nothing for the unused arrays"
        Case 2: MirrorFormText = "Empty for the unused arrays"
        Case 3: MirrorFormText = "empty arrays, the plane selected, ImportOptions 0, not about the center of mass"
        Case Else: MirrorFormText = "the plane as the IRefPlane object"
    End Select
End Function

Private Function MirrorFormName(ByVal form As Long) As String
    Select Case form
        Case 1: MirrorFormName = "mirror-empty-array-nothing"
        Case 2: MirrorFormName = "mirror-empty-variant"
        Case 3: MirrorFormName = "mirror-plane-selected"
        Case Else: MirrorFormName = "mirror-refplane-object"
    End Select
End Function

Private Function LastFeatureType() As String
    ' GetTypeName2 of the last feature of the FeatureManager tree.
    Dim feature As Object, lastOne As Object, guard As Long
    On Error Resume Next
    Set feature = doc.FirstFeature()
    Do While Not feature Is Nothing And guard < 5000
        Set lastOne = feature
        Set feature = Nothing
        Set feature = lastOne.GetNextFeature()
        If Err.Number <> 0 Then Exit Do
        guard = guard + 1
    Loop
    If lastOne Is Nothing Then
        LastFeatureType = "none"
    Else
        LastFeatureType = CStr(lastOne.GetTypeName2())
    End If
    If Err.Number <> 0 Then LastFeatureType = "unreadable"
    Err.Clear
End Function

Private Function MirrorResultText(ByVal result As Variant) As String
    ' What MirrorComponents3 answered: its type, its bounds and how many of the items are objects with a readable Name2.
    Dim lower As Long, upper As Long, objects As Long, i As Long, nameText As String, entry As Object
    If IsArray(result) Then
        If Not ArrayItems(result, lower, upper) Then
            MirrorResultText = "an array (UBound -1, 0 object(s))"
        Else
            For i = lower To upper
                If ItemAt(result, i, entry, nameText) Then
                    If ReadName2(entry, nameText) Then objects = objects + 1
                End If
            Next i
            MirrorResultText = "an array (LBound " & CStr(lower) & ", UBound " & CStr(upper) & ", " & CStr(objects) & " object(s))"
        End If
    ElseIf IsObject(result) Then
        If result Is Nothing Then MirrorResultText = "nothing" Else MirrorResultText = "an object"
    Else
        MirrorResultText = "a " & TypeName(result)
    End If
End Function

Private Function MirrorMade(ByVal result As Variant, ByVal before As Object) As Object
    ' The component a MirrorComponents3 answer yields: an object in it whose Name2 reads (the array may be empty, Empty, or 1-based), else a top-level
    ' component that is new after a rebuild.
    Dim fresh As Variant, found As Object, i As Long, lower As Long, upper As Long, nameText As String, entry As Object
    If IsArray(result) Then
        If ArrayItems(result, lower, upper) Then
            For i = lower To upper
                If found Is Nothing Then
                    If ItemAt(result, i, entry, nameText) Then
                        If ReadName2(entry, nameText) Then
                            Set found = entry
                        Else
                            NoteOption "MirrorComponents3 answered an item whose Name2 cannot be read: " & nameText
                        End If
                    End If
                End If
            Next i
        End If
    ElseIf IsObject(result) Then
        Set found = result
        If found Is Nothing Then
            ' nothing was answered
        ElseIf Not ReadName2(found, nameText) Then
            NoteOption "MirrorComponents3 answered an object whose Name2 cannot be read: " & nameText
            Set found = Nothing
        End If
    End If
    If found Is Nothing Then
        RebuildNoted doc, "MirrorComponents3"
        fresh = NewComponents(before)
        If ArrayItems(fresh, lower, upper) Then
            If ItemAt(fresh, lower, entry, nameText) Then Set found = entry
        End If
    End If
    Set MirrorMade = found
End Function

Private Function MirrorCall(ByVal plane As Object, ByVal sourceComponent As Object, ByVal newPart As Boolean, ByVal path As String, ByVal orientation As Long, ByVal before As Object) As Object
    ' MirrorComponents3 in the five forms in turn (MirrorFormText), starting from the one that made a component last. A form succeeds only if it
    ' yields a component: an object in its answer, or a new top-level component after a rebuild (field 2026.11.24.3: forms 0 and 1 answered an
    ' EMPTY array and made nothing, which was taken for success). Nothing is undone between forms.
    Dim form As Long, startForm As Long, instance As Variant, mirrored As Variant, names As Variant, orientations As Variant, result As Variant
    Dim planeArgument As Object, madeComponent As Object, aboutCenter As Boolean, importOptions As Long, summary As String, summaries As String, madeName As String
    Dim emptyObjects As Variant, emptyLongs As Variant, emptyStrings As Variant
    ' No ReDim x(0 To -1) here: it raises Err 9 "Subscript out of range" in VBA (see TypedEmpty).
    emptyObjects = TypedEmpty(0)
    emptyLongs = TypedEmpty(1)
    emptyStrings = TypedEmpty(2)
    startForm = mirrorFormStart
    For form = startForm To 4
        If form > startForm Then RecordMitigation MirrorFormName(form), True, True
        Select Case form
            Case 1
                Set instance = Nothing
                Set mirrored = Nothing
                Set names = Nothing
                Set orientations = Nothing
            Case 2
                instance = Empty
                mirrored = Empty
                names = Empty
                orientations = Empty
            Case 3
                instance = emptyObjects
                mirrored = emptyObjects
                names = emptyStrings
                orientations = emptyLongs
            Case Else
                ' Form 0 is VBA's Array(), a Variant empty array: what the field run passed. Form 3 above is the typed empty arrays.
                instance = Array()
                mirrored = Array()
                names = Array()
                orientations = Array()
        End Select
        If newPart Then
            mirrored = ObjectArray1(sourceComponent)
            names = StringArray1(path)
        Else
            instance = ObjectArray1(sourceComponent)
            orientations = LongArray1(orientation)
        End If
        aboutCenter = (form <> 3)
        importOptions = 1
        If form = 3 Then importOptions = 0
        NoteOption "MirrorComponents3 form " & CStr(form) & " (" & MirrorFormText(form) & ", orientation " & CStr(orientation) & "): calling"
        doc.ClearSelection2 True
        If form = 3 Then plane.Select2 False, 0
        Set planeArgument = plane
        If form = 4 Then
            On Error Resume Next
            Set planeArgument = Nothing
            Set planeArgument = plane.GetSpecificFeature2()
            Err.Clear
            On Error GoTo 0
        End If
        If planeArgument Is Nothing Then
            NoteOption "MirrorComponents3 form " & CStr(form) & " (" & MirrorFormText(form) & "): the plane feature gave no IRefPlane"
            summaries = summaries & "; form " & CStr(form) & ": no IRefPlane"
        Else
            result = AssemblyDocument(doc).MirrorComponents3(planeArgument, instance, orientations, aboutCenter, mirrored, False, names, IIf(newPart, swMirrorNameCustom, swMirrorNameSuffix), "", currentFolder, importOptions, False, False, False)
            Set madeComponent = MirrorMade(result, before)
            If madeComponent Is Nothing Then
                summary = "no new component"
            Else
                ReadName2 madeComponent, madeName
                summary = "made " & madeName
            End If
            summary = "returned " & MirrorResultText(result) & "; " & summary & "; last feature " & LastFeatureType()
            NoteOption "MirrorComponents3 form " & CStr(form) & " (" & MirrorFormText(form) & ", orientation " & CStr(orientation) & ") " & summary
            summaries = summaries & "; form " & CStr(form) & " " & summary
            If Not madeComponent Is Nothing Then
                If form > startForm Then fallbackSuccesses(MirrorFormName(form)) = fallbackSuccesses(MirrorFormName(form)) + 1
                mirrorFormStart = form
                Set MirrorCall = madeComponent
                Exit Function
            End If
        End If
    Next form
    Err.Raise 5, , "MirrorComponents3 made no component in " & IIf(startForm = 0, "any of its forms", "the forms from " & CStr(startForm) & " on") & " (orientation " & CStr(orientation) & ")" & Mid$(summaries, 2)
End Function

Private Sub MirrorComponent(ByVal sourceLabel As String, ByVal newLabel As String, ByVal normal As String, ByVal offset As Double, ByVal newPart As Boolean, ByVal partFile As String, ByVal corner As Variant, ByVal orientationList As Variant)
    ' A20: Mirror Components. IAssemblyDoc.MirrorComponents3 about a reference plane at the recipe's offset (meters), once as a same-file instance
    ' (a/b) and once as a new part file saved beside the top file (c). For an instance the component orientation (an enum whose axes depend on
    ' the plane) is tried in turn until the part's rounded corner lands on the mirrored corner (mirror-orientation-next); an empty array argument
    ' that makes no component (an empty answer is not one) is made again in the next form of MirrorCall (mirror-empty-array-nothing, mirror-empty-variant,
    ' mirror-plane-selected, mirror-refplane-object); a mirrored part file that is not on disk is saved from its document (mirror-part-saved).
    Dim sourceComponent As Object, plane As Object, before As Object, number As Long, madeComponent As Object
    Dim values As Variant, point(2) As Double, wanted(2) As Double, axisIndex As Long, r As Long, c As Long, worst As Double, path As String, problem As String
    Dim cornerLower As Long, cornerUpper As Long, orientLower As Long, orientUpper As Long, orientCount As Long, valueLower As Long, valueUpper As Long
    If Not ArrayItems(corner, cornerLower, cornerUpper) Then Err.Raise 5, , "Mirror " & newLabel & ": the recipe's corner point is empty"
    If cornerUpper - cornerLower < 2 Then Err.Raise 5, , "Mirror " & newLabel & ": the recipe's corner point has " & CStr(cornerUpper - cornerLower + 1) & " number(s), not 3"
    If Not ArrayItems(orientationList, orientLower, orientUpper) Then Err.Raise 5, , "Mirror " & newLabel & ": the recipe has no component orientation to try"
    orientCount = orientUpper - orientLower + 1
    If Not components.Exists(sourceLabel) Then Err.Raise 5, , "Mirror " & newLabel & ": the source component " & sourceLabel & " was not placed"
    Set sourceComponent = components(sourceLabel)
    axisIndex = InStr(1, "XYZ", normal, vbBinaryCompare) - 1
    Set plane = ReferencePlaneAt(IIf(normal = "X", "YZ", IIf(normal = "Y", "XZ", "XY")), offset)
    Require plane, "The mirror plane was not made"
    path = currentFolder & "\" & partFile & ".sldprt"
    For c = 0 To 2
        wanted(c) = CDbl(corner(cornerLower + c))
    Next c
    wanted(axisIndex) = 2# * offset * 1000# - CDbl(corner(cornerLower + axisIndex))
    Set before = ComponentNames()
    NoteOption "mirror " & newLabel & ": " & sourceLabel & " about " & normal & " = " & NoteList(Array(offset * 1000#)) & " mm, " & CStr(before.Count) & " top-level component(s) before, " & CStr(orientCount) & " orientation(s) to try"
    For number = 0 To orientCount - 1
        If number > 0 Then
            RecordMitigation "mirror-orientation-next", True, True
            doc.EditUndo2 1
        End If
        Set madeComponent = MirrorCall(plane, sourceComponent, newPart, path, CLng(orientationList(orientLower + number)), before)
        ' The same test for an instance and for a new part: where the part's rounded corner (the fillet's axis, read from the part's own geometry)
        ' lands against the mirror image of the original's.
        problem = MirrorGeometryProblem(madeComponent, sourceComponent, axisIndex, offset)
        values = madeComponent.GetTotalTransform(True).ArrayData
        If Not ArrayItems(values, valueLower, valueUpper) Then Err.Raise 5, , "GetTotalTransform of the mirrored component answered no array"
        If valueUpper - valueLower < 12 Then Err.Raise 5, , "GetTotalTransform of the mirrored component answered " & CStr(valueUpper - valueLower + 1) & " numbers, not 16"
        For r = 0 To 2
            point(r) = CDbl(values(valueLower + 9 + r)) * 1000#
            For c = 0 To 2
                point(r) = point(r) + CDbl(values(valueLower + 3 * c + r)) * CDbl(corner(cornerLower + c))
            Next c
        Next r
        If Not newPart Then
            worst = 0
            For r = 0 To 2
                If Abs(point(r) - wanted(r)) > worst Then worst = Abs(point(r) - wanted(r))
            Next r
            NoteOption "mirror orientation " & CStr(orientationList(orientLower + number)) & " puts the rounded corner at (" & NoteList(point) & ") mm" & IIf(worst <= 0.5, "", ", wanted (" & NoteList(wanted) & ")")
        End If
        If Len(problem) = 0 Then
            If number > 0 Then fallbackSuccesses("mirror-orientation-next") = fallbackSuccesses("mirror-orientation-next") + 1
            NoteOption IIf(newPart, "new part " & partFile & ".sldprt", "mirror orientation " & CStr(orientationList(orientLower + number))) & ": the rounded corner (the fillet axis read from its own geometry) is at the mirror image of the original"
            Exit For
        End If
        NoteOption IIf(newPart, "new part " & partFile & ".sldprt", "mirror orientation " & CStr(orientationList(orientLower + number))) & ": " & problem
        If newPart Or number = orientCount - 1 Then Err.Raise 5, , IIf(newPart, "The new mirrored part " & partFile & ".sldprt does not have", "No component orientation of MirrorComponents3 puts") & " the rounded corner at its mirror image about " & normal & " = " & NoteNumber(offset * 1000#) & " mm: " & problem
    Next number
    If newPart Then
        If Len(Dir$(path)) = 0 Then
            RecordMitigation "mirror-part-saved", True, True
            SaveModel madeComponent.GetModelDoc2(), path, True
            fallbackSuccesses("mirror-part-saved") = fallbackSuccesses("mirror-part-saved") + 1
            ' The file was written from the document, so the geometry is read again from the document that was saved.
            problem = MirrorGeometryProblem(madeComponent, sourceComponent, axisIndex, offset)
            If Len(problem) > 0 Then Err.Raise 5, , "After saving the mirrored part " & partFile & ".sldprt: " & problem
        End If
        If InStr(extraFiles, Quote(partFile & ".sldprt")) = 0 Then extraFiles = extraFiles & "," & Quote(partFile & ".sldprt")
    End If
    Set components(newLabel) = madeComponent
    RebuildNoted doc, "the mirror"
    NoteOption newLabel & " is " & CStr(madeComponent.Name2) & IIf(newPart, " (new part " & partFile & ".sldprt)", " (an instance of " & CStr(sourceComponent.Name2) & ")")
End Sub

Private Function PatternFromFeatureData(ByVal seed As Object, ByVal axis As Object, ByVal count As Long, ByVal spacing As Double) As Object
    ' The 2024 interop's ILocalLinearPatternFeatureData (CreateDefinition(swFmLocalLPattern) then CreateFeature).
    Dim definition As Object
    Set definition = doc.FeatureManager.CreateDefinition(swFmLocalLPattern)
    Require definition, "CreateDefinition(swFmLocalLPattern) returned nothing"
    definition.SeedComponentArray = ObjectArray1(seed)
    Set definition.D1Axis = axis
    definition.D1Spacing = spacing
    definition.D1TotalInstances = count
    Set PatternFromFeatureData = doc.FeatureManager.CreateFeature(definition)
End Function

Private Function RotationAbout(ByVal axisVector As Variant, ByVal angle As Double) As Variant
    ' The 3x3 turn (row by row) about a world axis through the origin (Rodrigues); the axis is a unit vector.
    Dim c As Double, sn As Double, k As Double, ux As Double, uy As Double, uz As Double
    ux = CDbl(axisVector(0))
    uy = CDbl(axisVector(1))
    uz = CDbl(axisVector(2))
    c = Cos(angle)
    sn = Sin(angle)
    k = 1# - c
    RotationAbout = Array(c + ux * ux * k, ux * uy * k - uz * sn, ux * uz * k + uy * sn, _
                          uy * ux * k + uz * sn, c + uy * uy * k, uy * uz * k - ux * sn, _
                          uz * ux * k - uy * sn, uz * uy * k + ux * sn, c + uz * uz * k)
End Function

Private Function InstanceProblem(ByVal component As Object, ByVal number As Long, ByVal wantedT As Variant, ByVal wantedR As Variant) As String
    ' "" when pattern instance #number is at the wanted pose (translation 0.01 mm, rotation 1e-4; wantedT in meters, wantedR row by row), else what was found.
    Dim values As Variant, i As Long, j As Long, moved As Double, turned As Double
    values = component.GetTotalTransform(True).ArrayData
    For i = 0 To 2
        If Abs(CDbl(values(9 + i)) - CDbl(wantedT(i))) > moved Then moved = Abs(CDbl(values(9 + i)) - CDbl(wantedT(i)))
        For j = 0 To 2
            If Abs(CDbl(values(3 * j + i)) - CDbl(wantedR(3 * i + j))) > turned Then turned = Abs(CDbl(values(3 * j + i)) - CDbl(wantedR(3 * i + j)))
        Next j
    Next i
    If moved > 0.00001 Or turned > 0.0001 Then
        InstanceProblem = "instance #" & CStr(number) & " (" & CStr(component.Name2) & ") is at (" & NoteList(Array(CDbl(values(9)) * 1000#, CDbl(values(10)) * 1000#, CDbl(values(11)) * 1000#)) & ") mm, expected (" & NoteList(Array(CDbl(wantedT(0)) * 1000#, CDbl(wantedT(1)) * 1000#, CDbl(wantedT(2)) * 1000#)) & ")"
    End If
End Function

Private Function PatternProblem(ByVal seed As Object, ByVal fresh As Variant, ByVal circular As Boolean, ByVal direction1 As Variant, ByVal count1 As Long, ByVal spacing1 As Double, ByVal direction2 As Variant, ByVal count2 As Long, ByVal spacing2 As Double) As String
    ' "" when instance #k is where the pattern puts it, else what is wrong (the instances come out mirrored, the other direction, or swapped). The seed's world pose
    ' is carried by a shift along the axis (linear: dir1 first, then dir2) or a turn of angle / count about the world axis through the origin (circular).
    Dim values As Variant, r0(8) As Double, t0(2) As Double, i As Long, j As Long, m As Long, k As Long, number As Long, text As String, one As String
    Dim wantedT(2) As Double, wantedR(8) As Double, turn As Variant
    values = seed.GetTotalTransform(True).ArrayData
    For i = 0 To 2
        t0(i) = CDbl(values(9 + i))
        For j = 0 To 2
            r0(3 * i + j) = CDbl(values(3 * j + i))
        Next j
    Next i
    number = 1
    If circular Then
        For k = 1 To count1 - 1
            number = number + 1
            If number - 2 > UBound(fresh) Then Exit For
            turn = RotationAbout(direction1, k * spacing1 / count1)
            For i = 0 To 2
                wantedT(i) = CDbl(turn(3 * i)) * t0(0) + CDbl(turn(3 * i + 1)) * t0(1) + CDbl(turn(3 * i + 2)) * t0(2)
                For j = 0 To 2
                    wantedR(3 * i + j) = CDbl(turn(3 * i)) * r0(j) + CDbl(turn(3 * i + 1)) * r0(3 + j) + CDbl(turn(3 * i + 2)) * r0(6 + j)
                Next j
            Next i
            one = InstanceProblem(fresh(number - 2), number, wantedT, wantedR)
            If Len(one) > 0 Then text = text & IIf(Len(text) > 0, "; ", "") & one
        Next k
    Else
        For j = 0 To count2 - 1
            For m = 0 To count1 - 1
                If j <> 0 Or m <> 0 Then
                    number = number + 1
                    If number - 2 > UBound(fresh) Then Exit For
                    For i = 0 To 2
                        wantedT(i) = t0(i) + CDbl(direction1(i)) * m * spacing1 + CDbl(direction2(i)) * j * spacing2
                    Next i
                    one = InstanceProblem(fresh(number - 2), number, wantedT, r0)
                    If Len(one) > 0 Then text = text & IIf(Len(text) > 0, "; ", "") & one
                End If
            Next m
        Next j
    End If
    PatternProblem = text
End Function

Private Function ComponentPattern(ByVal label As String, ByVal circular As Boolean, ByVal direction1 As Variant, ByVal count1 As Long, ByVal spacing1 As Double, ByVal direction2 As Variant, ByVal count2 As Long, ByVal spacing2 As Double) As Object
    ' A21 and A22: a linear or circular component pattern of one component (a part or a whole subassembly). Plans, in order:
    ' FeatureLinearPattern3 (linear) / FeatureCircularPattern5 with the components at mark 1 and the axis at mark 2, then the axis at mark 1 and
    ' the components at mark 4 (circular-pattern-marks), then for the linear one the pattern feature data of the 2024 interop
    ' (pattern-feature-data). The instances are the components that were not there before; the seed is #1. For a circular pattern spacing1 is
    ' the whole angle (radians) and count1 the number of instances. Where each instance ends up is read back; instances that are mirrored or
    ' swapped (the pattern went the other way) are undone and the pattern is made once more with the direction reversed (pattern-direction-reversed);
    ' wrong again fails the recipe.
    Dim seed As Object, axis1 As Object, axis2 As Object, reversedAxis As Object, data As Object, feature As Object, before As Object, plan As Long, fresh As Variant
    Dim marks As Variant, total As Long, text As String, fallback As String, reverse As Long, problem As String, firstProblem As String
    Set seed = components(label)
    Set before = ComponentNames()
    Set axis1 = WorldAxis(CDbl(direction1(0)), CDbl(direction1(1)), CDbl(direction1(2)))
    If count2 > 1 Then Set axis2 = WorldAxis(CDbl(direction2(0)), CDbl(direction2(1)), CDbl(direction2(2)))
    total = count1 * count2
    fallback = IIf(circular, "circular-pattern-marks", "pattern-feature-data")
    For reverse = 0 To 1
        For plan = 0 To 1
            If plan > 0 Then RecordMitigation fallback, True, True
            doc.ClearSelection2 True
            Set feature = Nothing
            If plan = 1 And Not circular Then
                text = "pattern feature data"
                If reverse = 1 Then
                    ' The data has no flip member this builder has checked: the axis is made the other way round.
                    Set reversedAxis = WorldAxis(-CDbl(direction1(0)), -CDbl(direction1(1)), -CDbl(direction1(2)))
                    Set feature = PatternFromFeatureData(seed, reversedAxis, count1, spacing1)
                Else
                    Set feature = PatternFromFeatureData(seed, axis1, count1, spacing1)
                End If
            Else
                If circular Then
                    If plan = 0 Then marks = Array(1, 2) Else marks = Array(4, 1)
                    text = IIf(plan = 0, "components mark 1, axis mark 2", "axis mark 1, components mark 4")
                Else
                    marks = Array(1, 2)
                    text = "FeatureLinearPattern3"
                End If
                Set data = doc.SelectionManager.CreateSelectData()
                data.Mark = CLng(marks(0))
                If Not seed.Select4(False, data, False) Then Err.Raise 5, , "Component pattern selection failed"
                If Not axis1.Select2(True, CLng(marks(1))) Then Err.Raise 5, , "Component pattern axis selection failed"
                If count2 > 1 Then
                    If Not axis2.Select2(True, 4) Then Err.Raise 5, , "Component pattern axis selection failed"
                End If
                If circular Then
                    Set feature = doc.FeatureManager.FeatureCircularPattern5(count1, spacing1, (reverse = 1), "", False, True, False, False, False, False, 1, 0#, "", False)
                Else
                    Set feature = doc.FeatureManager.FeatureLinearPattern3(count1, spacing1, count2, spacing2, (reverse = 1), False, "", "", False, False)
                End If
            End If
            NoteOption "component pattern of " & label & " (" & text & IIf(reverse = 1, ", reversed", "") & ") returned " & IIf(feature Is Nothing, "nothing", "a feature")
            If Not feature Is Nothing Then
                If plan > 0 Then fallbackSuccesses(fallback) = fallbackSuccesses(fallback) + 1
                Exit For
            End If
            If circular And plan = 1 Then Exit For
        Next plan
        Require feature, "Every plan of the component pattern of " & label & " returned nothing"
        fresh = NewComponents(before)
        If UBound(fresh) + 1 <> total - 1 Then Err.Raise 5, , "The component pattern of " & label & " made " & CStr(UBound(fresh) + 1) & " new components, wanted " & CStr(total - 1)
        problem = PatternProblem(seed, fresh, circular, direction1, count1, spacing1, direction2, count2, spacing2)
        If Len(problem) = 0 Then
            If reverse = 1 Then fallbackSuccesses("pattern-direction-reversed") = fallbackSuccesses("pattern-direction-reversed") + 1
            Exit For
        End If
        NoteOption "component pattern of " & label & IIf(reverse = 1, " (reversed)", "") & ": " & problem
        doc.EditUndo2 1
        If reverse = 0 Then
            firstProblem = problem
            RecordMitigation "pattern-direction-reversed", True, True
        Else
            Err.Raise 5, , "The component pattern of " & label & " puts its instances in the wrong places in both directions: " & firstProblem & "; reversed: " & problem
        End If
    Next reverse
    patternInstances(label) = fresh
    NoteOption "component pattern of " & label & " made " & CStr(total - 1) & " new instances"
    Set ComponentPattern = feature
End Function

Private Sub CheckState(ByVal path As String, ByVal config As Variant, ByVal external As Variant, ByVal flexible As Variant, ByVal mirroredPart As Variant)
    ' What expect.json says of an instance beyond its pose: config (the configuration the component references), external (a file link or a
    ' virtual copy), flexible (the solving option of the subassembly instance it is in) and mirroredPart (it is the new part file).
    Dim topLabel As String, component As Object, direct As Boolean, text As String, virtual As Boolean, solving As Long, stem As String
    topLabel = path
    If InStr(topLabel, "/") > 0 Then topLabel = Left$(topLabel, InStr(topLabel, "/") - 1)
    If InStr(topLabel, "#") > 0 Then topLabel = Left$(topLabel, InStr(topLabel, "#") - 1)
    If Not components.Exists(topLabel) Then Exit Sub
    direct = (InStr(path, "/") = 0)
    Set component = components(topLabel)
    On Error Resume Next
    If direct And Not IsEmpty(config) Then
        If CStr(component.ReferencedConfiguration) <> CStr(config) Then text = text & path & ": references configuration " & CStr(component.ReferencedConfiguration) & ", expected " & CStr(config) & "; "
    End If
    If direct And Not IsEmpty(external) Then
        virtual = component.IsVirtual
        If virtual = CBool(external) Then
            text = text & path & ": " & IIf(virtual, "a virtual copy", "a link to its own file") & ", expected " & IIf(CBool(external), "a link", "a virtual copy") & "; "
        ElseIf CBool(external) Then
            If LCase$(Right$(CStr(component.GetPathName()), 7)) <> ".sldprt" Then text = text & path & ": file " & FileLeaf(CStr(component.GetPathName())) & " is not a part file; "
        End If
    End If
    If Not IsEmpty(flexible) Then
        solving = CLng(component.Solving)
        If (solving = swComponentFlexibleSolving) <> CBool(flexible) Then text = text & path & ": its subassembly is " & IIf(solving = swComponentFlexibleSolving, "flexible", "rigid") & ", expected " & IIf(CBool(flexible), "flexible", "rigid") & "; "
    End If
    If direct And Not IsEmpty(mirroredPart) Then
        stem = FileStem(CStr(component.GetPathName()))
        If stem <> CStr(mirroredPart) Then text = text & path & ": made from " & FileLeaf(CStr(component.GetPathName())) & ", expected the new part " & CStr(mirroredPart) & "; "
    End If
    If Err.Number <> 0 Then text = text & path & ": cannot read its state (" & Err.Description & "); "
    On Error GoTo 0
    If Len(text) > 0 Then
        ' Each problem of the instance counts once (the text holds "; " between them).
        Do While Len(text) > 0
            If InStr(text, "; ") > 0 Then
                AddPlacementProblem Left$(text, InStr(text, "; ") - 1)
                text = Mid$(text, InStr(text, "; ") + 2)
            Else
                AddPlacementProblem text
                text = ""
            End If
        Loop
    End If
End Sub

Private Sub CheckBox(ByVal wanted As Variant)
    ' The union of the top-level components' boxes against expect.json's bbox (mm) (A20, where t and R are not scored). IComponent2.GetBox is
    ' padded by about 0.44 mm on every side, so the tolerance is 0.6 mm.
    Dim keyName As Variant, box As Variant, got(5) As Double, i As Long, first As Boolean, worst As Double, component As Object, reason As String
    first = True
    On Error Resume Next
    For Each keyName In components.Keys
        Set component = components(keyName)
        If Not component.IsSuppressed() Then
            box = component.GetBox(False, False)
            If IsArray(box) Then
                For i = 0 To 2
                    If first Or CDbl(box(i)) * 1000# < got(i) Then got(i) = CDbl(box(i)) * 1000#
                    If first Or CDbl(box(i + 3)) * 1000# > got(i + 3) Then got(i + 3) = CDbl(box(i + 3)) * 1000#
                Next i
                first = False
            Else
                reason = "component box unavailable"
            End If
        End If
    Next keyName
    If Err.Number <> 0 Then reason = Err.Description
    On Error GoTo 0
    If Len(reason) > 0 Or first Then
        AddPlacementProblem "bbox: cannot read it (" & reason & ")"
        Exit Sub
    End If
    For i = 0 To 5
        If Abs(got(i) - CDbl(wanted(i))) > worst Then worst = Abs(got(i) - CDbl(wanted(i)))
    Next i
    If worst > 0.6 Then AddPlacementProblem "bbox (" & NoteList(got) & ") mm, expected (" & NoteList(wanted) & ") (box padded about 0.44 mm)"
End Sub

Private Sub BeginSubassembly(ByVal file As String)
    ' The subassembly is built first, in a document of its own; the top assembly's state is put aside until EndSubassembly.
    subStack.Add Array(doc, components, loadedDocs, currentScope)
    Set components = CreateObject("Scripting.Dictionary")
    Set loadedDocs = New Collection
    currentScope = file
    Set doc = app.NewDocument(ResolveTemplate("assembly"), 0, 0#, 0#)
    If doc Is Nothing Then Err.Raise 5, , "Template could not be opened for the subassembly " & file
    doc.ShowFeatureErrorDialog = False
End Sub

Private Sub EndSubassembly(ByVal file As String)
    ' Save the subassembly under its recipe name beside the top file, close it, and activate the top assembly again.
    Dim saved As Variant, name As Variant, title As Variant, errors As Long, active As Object
    If Not doc.EditRebuild3() Then Err.Raise 5, , "Subassembly rebuild failed"
    For Each name In components.Keys
        localNames(file & "|" & CStr(name)) = CStr(components(name).Name2)
    Next name
    BlankProperties
    SaveFile currentFolder & "\" & file & ".sldasm"
    app.CloseDoc doc.GetTitle()
    For Each title In loadedDocs
        app.CloseDoc CStr(title)
    Next title
    saved = subStack(subStack.Count)
    subStack.Remove subStack.Count
    Set doc = saved(0)
    Set components = saved(1)
    Set loadedDocs = saved(2)
    currentScope = CStr(saved(3))
    If InStr(extraFiles, Quote(file & ".sldasm")) = 0 Then extraFiles = extraFiles & "," & Quote(file & ".sldasm")
    Set active = app.ActivateDoc3(doc.GetTitle(), False, swRebuildActiveDoc, errors)
    Require active, "Assembly activation failed"
    If errors <> 0 Then Err.Raise 5, , "SolidWorks ActivateDoc3 error " & CStr(errors)
End Sub

Private Sub PickReference(ByVal componentName As String, ByVal which As String, ByVal append As Boolean)
    ' A component's origin point or default plane (Front, Top, Right), or the assembly's own when componentName is empty: SelectByID2 of
    ' Name@Instance@Assembly. The names are localized, so the planes and the origin are found by position and type. The selection count
    ' must grow by one; the return value alone is not trusted.
    Dim model As Object, component As Object, feature As Object, planes(2) As String, origin As String, count As Long
    Dim baseName As String, kind As String, title As String, fullName As String, returned As Boolean
    Dim before As Long, after As Long, attempts As Long, i As Long
    pickCount = -1
    If Len(componentName) > 0 Then
        Set component = components(componentName)
        Set model = component.GetModelDoc2()
        Require model, "Component model is not loaded"
    Else
        Set model = doc
    End If
    origin = "Origin"
    Set feature = model.FirstFeature()
    Do While Not feature Is Nothing
        If feature.GetTypeName2() = "RefPlane" And count < 3 Then
            planes(count) = CStr(feature.Name)
            count = count + 1
        ElseIf feature.GetTypeName2() = "OriginProfileFeature" Then
            origin = CStr(feature.Name)
        End If
        Set feature = feature.GetNextFeature()
    Loop
    If count <> 3 Then Err.Raise 5, , "The document has " & CStr(count) & " default reference planes, not 3"
    If which = "Origin" Then
        baseName = "Point1@" & origin
        kind = "EXTSKETCHPOINT"
    Else
        baseName = planes(IIf(which = "Front", 0, IIf(which = "Top", 1, 2)))
        kind = "PLANE"
    End If
    title = doc.GetTitle()
    If LCase$(Right$(title, 7)) = ".sldasm" Then title = Left$(title, Len(title) - 7)
    attempts = 1
    If Len(componentName) > 0 Then attempts = 2
    before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    For i = 0 To attempts - 1
        If Len(componentName) = 0 Then
            fullName = baseName
        ElseIf i = 0 Then
            fullName = baseName & "@" & component.Name2 & "@" & title
        Else
            fullName = baseName & "@" & component.Name2
        End If
        returned = doc.Extension.SelectByID2(fullName, kind, 0#, 0#, 0#, append, 1, Nothing, 0)
        after = doc.SelectionManager.GetSelectedObjectCount2(-1)
        If after = before + 1 Then
            If i > 0 Then
                RecordMitigation "reference-select-without-assembly-name", True, True
                fallbackSuccesses("reference-select-without-assembly-name") = fallbackSuccesses("reference-select-without-assembly-name") + 1
            End If
            Exit Sub
        End If
    Next i
    Err.Raise 5, , "Selecting " & kind & " " & which & " of " & componentName & " in the assembly did not select it: SelectByID2 returned " & CStr(returned) & ", " & CStr(before) & " selected before and " & CStr(after) & " after (last name tried: " & fullName & ")"
End Sub

Private Function TryMate(ByVal mateName As String, ByVal number As Long, ByVal planLabel As String, ByVal kind As Long, ByVal alignment As Long, ByVal flip As Boolean, ByVal distance As Double, ByVal upper As Double, ByVal lower As Double, ByVal numerator As Double, ByVal denominator As Double, ByVal angle As Double, ByVal angleUpper As Double, ByVal angleLower As Double, ByVal positioning As Boolean, ByVal lockRotation As Boolean, ByVal width As Long) As Object
    ' One AddMate5 attempt of a coincident, distance or angle limit mate: its inputs and its error code go to the log. Nothing when refused.
    Dim errors As Long, made As Object, selected As Long
    selected = doc.SelectionManager.GetSelectedObjectCount2(-1)
    If selected <> 2 Then Err.Raise 5, , "Mate " & mateName & ": " & CStr(selected) & " objects selected, not 2" & SelectionSummary()
    Set made = AssemblyDocument(doc).AddMate5(kind, alignment, flip, distance, upper, lower, numerator, denominator, angle, angleUpper, angleLower, positioning, lockRotation, width, errors)
    AppendLog currentFolder, currentIdentity, "option", 0, 0, "mate " & mateName & " plan " & CStr(number) & " (" & planLabel & "): AddMate5" & NumberList(Array(kind, alignment, IIf(flip, 1, 0), distance, upper, lower, angle, angleUpper, angleLower)) & " -> error " & CStr(errors) & ", " & IIf(made Is Nothing, "no mate", "a mate")
    If errors = swAddMateError_NoError Then Set TryMate = made
End Function

Private Function MateOffPose(ByVal label As String, ByVal wantedT As Variant, ByVal wantedR As Variant, ByVal isFinal As Boolean, ByRef description As String) As Boolean
    ' Is the component off the pose it must have, where this mate is the one to say so? The pose is the answer key's (wantedT in mm, wantedR the nine
    ' numbers row by row, or Empty where it is not scored); with no answer key it is the pose the component was inserted at. Every mate counts while
    ' the component was inserted at its pose (the mates must not move it); a component inserted elsewhere is judged after the last mate of its composition.
    Dim inserted As Variant, values As Variant, key As String, i As Long, j As Long, moved As Double, turned As Double, drift As Double, spin As Double
    Dim t(2) As Double, r(8) As Double, current(2) As Double, haveR As Boolean, strict As Boolean
    key = currentScope & "|" & label
    If Not poses.Exists(key) Then Exit Function
    If Not components.Exists(label) Then Exit Function
    inserted = poses(key)
    If IsEmpty(wantedT) Then
        For i = 0 To 2
            t(i) = CDbl(inserted(9 + i)) * 1000#
            For j = 0 To 2
                r(3 * i + j) = CDbl(inserted(3 * j + i))
            Next j
        Next i
        haveR = True
        strict = True
    Else
        For i = 0 To 2
            t(i) = CDbl(wantedT(i))
        Next i
        haveR = Not IsEmpty(wantedR)
        If haveR Then
            For i = 0 To 8
                r(i) = CDbl(wantedR(i))
            Next i
        End If
        For i = 0 To 2
            If Abs(CDbl(inserted(9 + i)) * 1000# - t(i)) > drift Then drift = Abs(CDbl(inserted(9 + i)) * 1000# - t(i))
            If haveR Then
                For j = 0 To 2
                    If Abs(CDbl(inserted(3 * j + i)) - r(3 * i + j)) > spin Then spin = Abs(CDbl(inserted(3 * j + i)) - r(3 * i + j))
                Next j
            End If
        Next i
        strict = (drift <= 0.01 And spin <= 0.0001)
    End If
    If Not (isFinal Or strict) Then Exit Function
    values = components(label).GetTotalTransform(True).ArrayData
    For i = 0 To 2
        current(i) = CDbl(values(9 + i)) * 1000#
        If Abs(current(i) - t(i)) > moved Then moved = Abs(current(i) - t(i))
        If haveR Then
            For j = 0 To 2
                If Abs(CDbl(values(3 * j + i)) - r(3 * i + j)) > turned Then turned = Abs(CDbl(values(3 * j + i)) - r(3 * i + j))
            Next j
        End If
    Next i
    description = "at (" & NoteList(current) & ") mm, wanted (" & NoteList(t) & ")"
    If haveR Then description = description & ", the turn differs by " & NoteNumber(turned)
    MateOffPose = (moved > 0.01 Or turned > 0.0001)
End Function

Private Function NewestMate() As Object
    ' The newest mate feature is the last sub-feature of the assembly's MateGroup.
    Dim group As Object, feature As Object, newest As Object
    Set feature = doc.FirstFeature()
    Do While Not feature Is Nothing
        If feature.GetTypeName2() = "MateGroup" Then Set group = feature
        Set feature = feature.GetNextFeature()
    Loop
    Require group, "The assembly has no MateGroup feature"
    Set feature = group.GetFirstSubFeature()
    Do While Not feature Is Nothing
        Set newest = feature
        Set feature = feature.GetNextSubFeature()
    Loop
    Require newest, "The MateGroup has no mate"
    Set NewestMate = newest
End Function

Private Sub RememberMate(ByVal mateName As String)
    Set mateFeatures(mateName) = NewestMate()
End Sub

Private Sub AddLimitNote(ByVal text As String)
    If Len(limitNotes) > 0 Then limitNotes = limitNotes & "; "
    limitNotes = limitNotes & text
End Sub

Private Sub LimitNotStored(ByVal mateName As String, ByVal limitText As String)
    ' SolidWorks refused the limits. No plain mate is made (it would drive and lock the motion): the motion stays free at the saved pose and the
    ' row says the limits are not stored.
    limitDegraded = True
    AddLimitNote mateName & ": limits " & limitText & " not stored, the motion is left free at the saved pose (no limit)"
    NoteOption "mate " & mateName & ": SolidWorks refused the limits; no plain mate is made (it would lock the motion): limits not stored"
End Sub

Private Sub ReadBackLimits(ByVal mateName As String, ByVal angular As Boolean, ByVal wantedLow As Double, ByVal wantedHigh As Double, ByVal limitText As String, ByVal poseValue As Double, ByVal flipped As Boolean, ByVal poseText As String)
    ' The limits SolidWorks stored for the mate just made: IMate2.MinimumVariation / MaximumVariation of the newest mate (via IFeature.GetSpecificFeature2),
    ' in meters or radians, RELATIVE to the mate's own value (field 2026.11.24.3): poseValue (mm or degrees, the value passed to AddMate5) is added back.
    ' wantedLow / wantedHigh are in the frame the mate was asked in (flipped: a negative distance passed as |value| with Flip toggled, limits [-max, -min]).
    Dim info As Object, low As Double, high As Double, haveLimits As Boolean, storedText As String, unitName As String, shownLow As Double, shownHigh As Double
    On Error Resume Next
    Set info = NewestMate().GetSpecificFeature2()
    If Err.Number = 0 Then
        If Not info Is Nothing Then
            low = CDbl(info.MinimumVariation)
            high = CDbl(info.MaximumVariation)
            If Err.Number = 0 Then haveLimits = True
        End If
    End If
    If Err.Number <> 0 Then NoteOption "mate " & mateName & ": IMate2 read-back failed (" & Err.Description & ")"
    On Error GoTo 0
    If Not haveLimits Then
        AddLimitNote mateName & ": limits " & limitText & " requested, limits not read back"
        Exit Sub
    End If
    unitName = "mm"
    If angular Then
        low = low * 180# / 3.14159265358979
        high = high * 180# / 3.14159265358979
        unitName = "deg"
    Else
        low = low * 1000#
        high = high * 1000#
    End If
    low = low + poseValue
    high = high + poseValue
    shownLow = low
    shownHigh = high
    If flipped Then
        shownLow = -high
        shownHigh = -low
    End If
    storedText = NoteNumber(shownLow) & ".." & NoteNumber(shownHigh) & " " & unitName
    If Abs(low - wantedLow) > 0.000001 Or Abs(high - wantedHigh) > 0.000001 Then
        limitDegraded = True
        AddLimitNote mateName & ": limits " & limitText & " requested but " & storedText & " stored (read back relative to the pose " & poseText & ")"
        Exit Sub
    End If
    AddLimitNote mateName & ": limits " & storedText & " stored (read back relative to the pose " & poseText & ")"
End Sub

Private Sub SuppressMate(ByVal mateName As String)
    Dim feature As Object, states As Variant
    If Not mateFeatures.Exists(mateName) Then Err.Raise 5, , "No mate named " & mateName & " was made before this step"
    Set feature = mateFeatures(mateName)
    If Not feature.SetSuppression2(swSuppressFeature, swThisConfiguration, Empty) Then Err.Raise 5, , "Suppressing mate " & mateName & " failed"
    states = feature.IsSuppressed2(swThisConfiguration, Empty)
    If Not IsArray(states) Then Err.Raise 5, , "Mate " & mateName & ": IsSuppressed2 returned no array after SetSuppression2"
    If Not states(LBound(states)) Then Err.Raise 5, , "Mate " & mateName & " is not suppressed after SetSuppression2"
End Sub

Private Function RouteText(ByVal route As Long) As String
    ' The ways a dragged part of a flexible subassembly is found in the top assembly (FindChild).
    Select Case route
        Case 0
            RouteText = "GetChildren of the instance from the build"
        Case 1
            RouteText = "GetChildren of the top-level instance found again by name"
        Case 2
            RouteText = "GetComponentByName with the path form"
        Case Else
            RouteText = "the top assembly's component tree"
    End Select
End Function

Private Function FindChild(ByVal component As Object, ByVal localName As String, ByVal route As Long, ByRef matches As Long) As Object
    ' The child of `component` named localName, found by a route: 0 IComponent2.GetChildren of the instance the build kept, 1 GetChildren of the top-level
    ' instance found again in the top assembly by name, 2 IAssemblyDoc.GetComponentByName with the path form ("pair2-1/pin-1"), 3 the top assembly's
    ' component tree (GetComponents(False)). SolidWorks 2021 (field 2026.11.24.4): the handles of route 0 read the subassembly document's own LOCAL
    ' transform and box, so moving them moved nothing in the top assembly. matches is how many children carry the name.
    Dim children As Variant, child As Variant, suffix As String, found As Object, topInstance As Object, parentName As String
    Dim i As Long, lower As Long, upper As Long, nameText As String
    matches = 0
    parentName = CStr(component.Name2)
    If route = 2 Then
        Set found = AssemblyDocument(doc).GetComponentByName(parentName & "/" & localName)
        If Not found Is Nothing Then matches = 1
        Set FindChild = found
        Exit Function
    End If
    If route = 0 Then
        children = component.GetChildren()
    ElseIf route = 1 Then
        Set topInstance = AssemblyDocument(doc).GetComponentByName(parentName)
        If Not topInstance Is Nothing Then children = topInstance.GetChildren()
    Else
        children = AssemblyDocument(doc).GetComponents(False)
    End If
    If ArrayItems(children, lower, upper) Then
        For i = lower To upper
            Set child = children(i)
            If ReadName2(child, nameText) Then
                If route = 3 Then
                    If nameText = parentName & "/" & localName Then
                        matches = matches + 1
                        Set found = child
                    End If
                Else
                    suffix = nameText
                    If InStrRev(suffix, "/") > 0 Then suffix = Mid$(suffix, InStrRev(suffix, "/") + 1)
                    If suffix = localName Then
                        matches = matches + 1
                        Set found = child
                    End If
                End If
            End If
        Next i
    End If
    Set FindChild = found
End Function

Private Function LocateComponent(ByVal path As String, Optional ByVal route As Long = -1) As Object
    ' The component an answer-key path ("mid/pair/block") names: the top-level label, then each subassembly's localName instance name found among
    ' its children by a route (FindChild): by default the route a dragged part was found by (childRoutes), else 0.
    Dim labels As Variant, i As Long, component As Object, file As String, localName As String
    Dim matches As Long, found As Object, topLabel As String, instanceNumber As Long, instances As Variant
    If route < 0 Then
        route = 0
        If childRoutes.Exists(path) Then route = childRoutes(path)
    End If
    labels = Split(path, "/")
    topLabel = CStr(labels(0))
    instanceNumber = 1
    If InStr(topLabel, "#") > 0 Then
        ' pair#2 is the second instance of a component pattern (the seed is #1)
        instanceNumber = CLng(Mid$(topLabel, InStr(topLabel, "#") + 1))
        topLabel = Left$(topLabel, InStr(topLabel, "#") - 1)
    End If
    If Not components.Exists(topLabel) Then Err.Raise 5, , "No component " & topLabel & " in the assembly"
    Set component = components(topLabel)
    If instanceNumber > 1 Then
        If Not patternInstances.Exists(topLabel) Then Err.Raise 5, , "Component " & topLabel & " has no pattern instance " & CStr(instanceNumber)
        instances = patternInstances(topLabel)
        If instanceNumber - 2 > UBound(instances) Then Err.Raise 5, , "Component " & topLabel & " has no pattern instance " & CStr(instanceNumber)
        Set component = instances(instanceNumber - 2)
    End If
    If fileOfLabel.Exists("|" & topLabel) Then file = fileOfLabel("|" & topLabel)
    For i = 1 To UBound(labels)
        If Not localNames.Exists(file & "|" & CStr(labels(i))) Then Err.Raise 5, , "Subassembly " & file & " has no component " & CStr(labels(i))
        localName = localNames(file & "|" & CStr(labels(i)))
        Set found = FindChild(component, localName, route, matches)
        If matches <> 1 Then Err.Raise 5, , CStr(matches) & " children of " & CStr(component.Name2) & " are named " & localName
        Set component = found
        If fileOfLabel.Exists(file & "|" & CStr(labels(i))) Then file = fileOfLabel(file & "|" & CStr(labels(i))) Else file = ""
    Next i
    Set LocateComponent = component
End Function

Private Sub NoteFlexibleChild(ByVal path As String, ByVal component As Object, ByRef position As Variant)
    ' Only for a part a `move` dragged (MoveComponent kept its GetTotalTransform t0 and box center b0). If GetTotalTransform now disagrees in X or Y by
    ' more than 0.01 mm with t0 + (box center now - b0), X/Y are judged by that, Z stays (placement-flexible-box). position is in mm.
    Dim saved As Variant, t0 As Variant, b0 As Variant, centre As Variant, expected As Variant
    If Not movedParts.Exists(path) Then Exit Sub
    saved = movedParts(path)
    t0 = saved(0)
    b0 = saved(1)
    On Error Resume Next
    centre = BoxCentre(component)
    If Err.Number <> 0 Then Exit Sub
    If Not IsArray(centre) Then Exit Sub
    expected = Array(CDbl(t0(0)) + CDbl(centre(0)) - CDbl(b0(0)), CDbl(t0(1)) + CDbl(centre(1)) - CDbl(b0(1)), CDbl(t0(2)) + CDbl(centre(2)) - CDbl(b0(2)))
    NoteOption "placement " & path & " (moved part): GetTotalTransform (" & NoteList(position) & ") mm, box center (" & NoteList(centre) & ") mm, before the move (" & NoteList(t0) & ") and (" & NoteList(b0) & "), so the part is at (" & NoteList(expected) & ")"
    If Abs(CDbl(expected(0)) - CDbl(position(0))) > 0.01 Or Abs(CDbl(expected(1)) - CDbl(position(1))) > 0.01 Then
        RecordMitigation "placement-flexible-box"
        NoteOption "placement " & path & ": GetTotalTransform misreports a flexible child; X/Y judged by the box center"
        position = Array(CDbl(expected(0)), CDbl(expected(1)), CDbl(position(2)))
    End If
    Err.Clear
End Sub

Private Sub CheckPlacement(ByVal path As String, ByVal t As Variant, ByVal rotation As Variant, ByVal scoreT As Boolean, ByVal scoreR As Boolean)
    ' Round 19: the world transform of one leaf instance against expect.json (t 0.01 mm, R 1e-4). ArrayData is row-vector: array row i is
    ' the world image of local axis i, so R(i, j) = values(3 * j + i). A mismatch is a problem for the report, never an error.
    Dim component As Object, values As Variant, position As Variant, i As Long, j As Long, worst As Double, worstSame As Double, worstFlipped As Double, reason As String
    On Error Resume Next
    SettleRoute path
    Err.Clear
    Set component = LocateComponent(path)
    If Err.Number = 0 Then values = component.GetTotalTransform(True).ArrayData
    If Err.Number <> 0 Then reason = Err.Description
    On Error GoTo 0
    If Len(reason) > 0 Or component Is Nothing Then
        AddPlacementProblem path & ": cannot read it (" & reason & ")"
        Exit Sub
    End If
    placementChecked = placementChecked + 1
    position = Array(CDbl(values(9)) * 1000#, CDbl(values(10)) * 1000#, CDbl(values(11)) * 1000#)
    NoteFlexibleChild path, component, position
    If scoreT Then
        For i = 0 To 2
            If Abs(CDbl(position(i)) - CDbl(t(i))) > worst Then worst = Abs(CDbl(position(i)) - CDbl(t(i)))
        Next i
        If worst > 0.01 Then AddPlacementProblem path & ": t = (" & NoteList(position) & ") mm, expected (" & NoteList(t) & ")"
    End If
    If scoreR Then
        For i = 0 To 2
            For j = 0 To 2
                If Abs(CDbl(values(3 * j + i)) - CDbl(rotation(3 * i + j))) > worstSame Then worstSame = Abs(CDbl(values(3 * j + i)) - CDbl(rotation(3 * i + j)))
                If Abs(CDbl(values(3 * i + j)) - CDbl(rotation(3 * i + j))) > worstFlipped Then worstFlipped = Abs(CDbl(values(3 * i + j)) - CDbl(rotation(3 * i + j)))
            Next j
        Next i
        If worstSame > 0.0001 Then AddPlacementProblem path & ": R differs from expect.json by " & NoteNumber(worstSame) & IIf(worstFlipped <= 0.0001, " (it matches when read the other way round)", "")
    End If
End Sub

Private Sub RefreshComponents()
    ' A component object fetched before the rebuild may be stale: fetch every top-level one again by its instance name.
    Dim keys As Variant, key As Variant, fresh As Object
    Dim instances As Variant, i As Long
    keys = components.Keys
    For Each key In keys
        Set fresh = AssemblyDocument(doc).GetComponentByName(CStr(components(key).Name2))
        If Not fresh Is Nothing Then Set components(key) = fresh
    Next key
    keys = patternInstances.Keys
    For Each key In keys
        instances = patternInstances(key)
        For i = 0 To UBound(instances)
            Set fresh = AssemblyDocument(doc).GetComponentByName(CStr(instances(i).Name2))
            If Not fresh Is Nothing Then Set instances(i) = fresh
        Next i
        patternInstances(key) = instances
    Next key
End Sub

Private Sub AddPlacementProblem(ByVal text As String)
    ' One problem, counted as one (a text may hold "; ", so the count is not read from the text).
    If Len(placementProblems) > 0 Then placementProblems = placementProblems & "; "
    placementProblems = placementProblems & text
    placementProblemCount = placementProblemCount + 1
End Sub

Private Sub FinishPlacements()
    ' N problems of the M instances read: the same text and counts as the Python twin. File names only, no folders or users.
    If placementChecked + placementSkipped = 0 And placementProblemCount = 0 Then Exit Sub
    If placementProblemCount = 0 Then
        placementReport = "pass (" & CStr(placementChecked) & " instances read back, " & CStr(placementSkipped) & " suppressed not read)"
    Else
        placementReport = "fail (" & CStr(placementProblemCount) & " of " & CStr(placementChecked) & "): " & placementProblems
    End If
    placementReport = CleanError(placementReport)
    AppendLog currentFolder, currentIdentity, "placement check", 0, 0, placementReport
End Sub

Private Function FileLeaf(ByVal path As String) As String
    ' The file name of a path (either separator).
    Dim position As Long
    position = InStrRev(path, "\")
    If InStrRev(path, "/") > position Then position = InStrRev(path, "/")
    FileLeaf = Mid$(path, position + 1)
End Function

Private Function ComponentGeom(ByVal componentName As String, ByVal kind As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim assemblyDoc As Object, component As Object, entity As Object, message As String
    Set assemblyDoc = doc
    On Error GoTo Failed
    Set component = components(componentName)
    Set doc = component.GetModelDoc2()
    Require doc, "Component model is not loaded"
    ' The part's own geometry is that of its active configuration: show the one this component references first.
    If configOfLabel.Exists(componentName) Then ActivateConfiguration doc, CStr(configOfLabel(componentName)), "the part configuration"
    Set entity = Geom(kind, x, y, z, nx, ny, nz)
    Set doc = assemblyDoc
    Set ComponentGeom = component.GetCorrespondingEntity(entity)
    Require ComponentGeom, "Component entity mapping failed"
    Exit Function
Failed:
    message = "(line " & CStr(Erl) & "): " & Err.Description
    Set doc = assemblyDoc
    Err.Raise 5, , message
End Function

Private Function ProbeMateEntity(ByVal componentName As String, ByVal kind As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    ' Round 9 probe candidates for the distance part of an insert mate: the edge itself (candidates edge-*), or the planar face bounded by
    ' the circular edge whose normal is along the circleData's axis (candidates face-*), mapped into the assembly.
    Dim assemblyDoc As Object, component As Object, edge As Object, faces As Variant, face As Object, circleData As Variant, normal As Variant
    Dim i As Long, dotValue As Double, circleLength As Double, normalLength As Double, message As String
    If Left$(probeCandidate, 4) <> "face" Then
        Set ProbeMateEntity = ComponentGeom(componentName, kind, x, y, z, nx, ny, nz)
        Exit Function
    End If
    Set assemblyDoc = doc
    On Error GoTo Failed
    Set component = components(componentName)
    Set doc = component.GetModelDoc2()
    Require doc, "Component model is not loaded"
    Set edge = Geom(kind, x, y, z, nx, ny, nz)
    Set doc = assemblyDoc
    circleData = edge.GetCurve().CircleParams
    faces = edge.GetTwoAdjacentFaces2()
    circleLength = Sqr(circleData(3) * circleData(3) + circleData(4) * circleData(4) + circleData(5) * circleData(5))
    For i = LBound(faces) To UBound(faces)
        Set face = faces(i)
        normal = face.Normal
        normalLength = Sqr(normal(0) * normal(0) + normal(1) * normal(1) + normal(2) * normal(2))
        If face.GetSurface().IsPlane() And circleLength > 0 And normalLength > 0 Then
            dotValue = Abs(circleData(3) * normal(0) + circleData(4) * normal(1) + circleData(5) * normal(2)) / (circleLength * normalLength)
            If dotValue >= 0.999999 Then
                Set ProbeMateEntity = component.GetCorrespondingEntity(face)
                Exit For
            End If
        End If
    Next i
    If ProbeMateEntity Is Nothing Then Err.Raise 5, , "No planar face with a normal along the circleData axis is bounded by the edge at " & NumberList(Array(x, y, z)) & " m of " & componentName
    Exit Function
Failed:
    message = "(line " & CStr(Erl) & "): " & Err.Description
    Set doc = assemblyDoc
    Err.Raise 5, , message
End Function

Private Function ProbeMateAlign() As Long
    ' swMateAlign_e Aligned 0, AntiAligned 1, Closest 2: the candidate names Align 1 or Align 2; outside probe mode Align 1.
    ProbeMateAlign = IIf(InStr(probeCandidate, "align2") > 0, 2, 1)
End Function

Private Function ProbeMateFlip() As Boolean
    ProbeMateFlip = (Right$(probeCandidate, 4) = "flip")
End Function

Private Function CreateMate(ByVal kind As Long, ByVal alignment As Long, ByVal flip As Boolean, ByVal distance As Double, ByVal upper As Double, ByVal lower As Double, ByVal numerator As Double, ByVal denominator As Double, ByVal angle As Double, ByVal angleUpper As Double, ByVal angleLower As Double, ByVal positioning As Boolean, ByVal lockRotation As Boolean, ByVal width As Long) As Object
    Dim errors As Long, kept As Long, retried As String, alignOrder As Variant, alignNow As Long, retryNumber As Long, i As Long
    Set CreateMate = AssemblyDocument(doc).AddMate5(kind, alignment, flip, distance, upper, lower, numerator, denominator, angle, angleUpper, angleLower, positioning, lockRotation, width, errors)
    If errors = swAddMateError_ErrorUknown And kind = swMateDISTANCE Then
        ' Round 8 (field, 34.4.0, A05b): a distance mate with DistUpper = DistLower = the distance came back as
        ' swAddMateError_ErrorUknown (0). Those two arguments are the limits of a limit-distance mate; for a plain
        ' distance mate they are 0. Once more with the limits 0, the same selections, alignment and flip.
        RecordMitigation "distance-mate-no-limits", True, True
        kept = doc.SelectionManager.GetSelectedObjectCount2(-1)
        If kept <> 2 Then Err.Raise 5, , "SolidWorks AddMate5 error 0 (distance mate) and the failed call left " & CStr(kept) & " objects selected, not 2; no retry with limits 0: arguments " & NumberList(Array(kind, alignment, IIf(flip, 1, 0), distance, upper, lower))
        retried = "; the same call with DistUpper = DistLower = 0 was tried after error 0 for " & NumberList(Array(kind, alignment, IIf(flip, 1, 0), distance, upper, lower))
        upper = 0#
        lower = 0#
        Set CreateMate = AssemblyDocument(doc).AddMate5(kind, alignment, flip, distance, upper, lower, numerator, denominator, angle, angleUpper, angleLower, positioning, lockRotation, width, errors)
        If errors = swAddMateError_NoError Then fallbackSuccesses("distance-mate-no-limits") = fallbackSuccesses("distance-mate-no-limits") + 1
    End If
    If kind = swMateCOINCIDENT And (errors = 3 Or errors = 4 Or errors = 5) Then
        ' Round 22 (field 2026.11.24.6, SolidWorks 2023, A05a): AddMate5 answered error 5 for an edge Coincident mate with Align 1 (the same call works on 2026).
        ' The other alignments are asked in turn, Closest (2) then Aligned (0), each with the same entities selected again; every answer is logged (mate-align-retry).
        alignOrder = Array(swMateAlignCLOSEST, swMateAlignALIGNED)
        For i = 0 To 1
            alignNow = CLng(alignOrder(i))
            If alignNow <> alignment Then
                If retryNumber = 0 Then RecordMitigation "mate-align-retry", True, True
                retryNumber = retryNumber + 1
                If Not ReplayPicks() Then Exit For
                Set CreateMate = AssemblyDocument(doc).AddMate5(kind, alignNow, flip, distance, upper, lower, numerator, denominator, angle, angleUpper, angleLower, positioning, lockRotation, width, errors)
                NoteOption "mate-align-retry: AddMate5 with Align " & CStr(alignNow) & " answered error " & CStr(errors)
                retried = retried & "; Align " & CStr(alignNow) & " answered error " & CStr(errors)
                If errors = swAddMateError_NoError Then
                    fallbackSuccesses("mate-align-retry") = fallbackSuccesses("mate-align-retry") + 1
                    Exit For
                End If
            End If
        Next i
    End If
    ' swAddMateError_e: swAddMateError_NoError = 1 is success (0 is ErrorUnknown); round 4 failed every mate on 1.
    If errors <> swAddMateError_NoError Then Err.Raise 5, , "SolidWorks AddMate5 error " & CStr(errors) & " (arguments (Type, Align, Flip, Dist, DistUpper, DistLower, GearNum, GearDen, Angle, AngleUpper, AngleLower, ForPositioning, LockRotation, WidthType) = " & NumberList(Array(kind, alignment, IIf(flip, 1, 0), distance, upper, lower, numerator, denominator, angle, angleUpper, angleLower, IIf(positioning, 1, 0), IIf(lockRotation, 1, 0), width)) & "; " & callInputs & SelectionSummary() & retried & ")"
    Require CreateMate, "Mate API returned no mate"
End Function

Private Function CylinderFace(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    ' A cylinder's IFace2.Normal is not one vector: match by the radial direction at the point
    ' (ISurface.CylinderParams: origin xyz, axis xyz, radius), ignoring the sense of the face.
    Dim bodies As Variant, body As Variant, entities As Variant, entity As Variant
    Dim close As Variant, params As Variant, surface As Object, count As Long
    Dim length As Double, along As Double, ax As Double, ay As Double, az As Double
    Dim rx As Double, ry As Double, rz As Double, size As Double
    callInputs = "cylindrical face point(m)=" & NumberList(Array(x, y, z)) & " direction=" & NumberList(Array(nx, ny, nz))
    bodies = PartDocument(doc).GetBodies2(0, False)
    If Not IsEmpty(bodies) Then
        For Each body In bodies
            entities = body.GetFaces()
            If Not IsEmpty(entities) Then
                For Each entity In entities
                    close = entity.GetClosestPointOn(x, y, z)
                    If (close(0) - x) ^ 2 + (close(1) - y) ^ 2 + (close(2) - z) ^ 2 <= 0.0000001 ^ 2 Then
                        Set surface = entity.GetSurface()
                        If Not surface Is Nothing Then
                            If surface.IsCylinder() Then
                                params = surface.CylinderParams
                                length = Sqr(params(3) ^ 2 + params(4) ^ 2 + params(5) ^ 2)
                                If length > 0 Then
                                    ax = params(3) / length: ay = params(4) / length: az = params(5) / length
                                    along = (x - params(0)) * ax + (y - params(1)) * ay + (z - params(2)) * az
                                    rx = x - params(0) - along * ax: ry = y - params(1) - along * ay: rz = z - params(2) - along * az
                                    size = Sqr(rx ^ 2 + ry ^ 2 + rz ^ 2)
                                    If size > 0.000000001 Then
                                        If Abs((rx * nx + ry * ny + rz * nz) / size) >= 0.999999 Then
                                            count = count + 1
                                            Set CylinderFace = entity
                                        End If
                                    End If
                                End If
                            End If
                        End If
                    End If
                Next entity
            End If
        Next body
    End If
    If count <> 1 Then Err.Raise 5, , "Geometric selector matched " & CStr(count) & " entities (cylindrical faces only)"
End Function

Private Function ComponentCylinderGeom(ByVal componentName As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim assemblyDoc As Object, component As Object, entity As Object, message As String
    Set assemblyDoc = doc
    On Error GoTo Failed
    Set component = components(componentName)
    Set doc = component.GetModelDoc2()
    Require doc, "Component model is not loaded"
    Set entity = CylinderFace(x, y, z, nx, ny, nz)
    Set doc = assemblyDoc
    Set ComponentCylinderGeom = component.GetCorrespondingEntity(entity)
    Require ComponentCylinderGeom, "Component entity mapping failed"
    Exit Function
Failed:
    message = "(line " & CStr(Erl) & "): " & Err.Description
    Set doc = assemblyDoc
    Err.Raise 5, , message
End Function

Private Function TangentSide(ByVal component As Object, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double, ByVal px As Double, ByVal py As Double, ByVal pz As Double, ByVal wantOutside As Boolean, ByVal radius As Double, ByRef sideOk As Boolean) As String
    ' Round 7: IComponent2.GetBox (assembly coordinates, meters) is padded by about 0.44 mm, so the side is
    ' judged by the box CENTER along the plane normal: +radius is outside, -radius is inside (SIDE_TOL).
    Dim box As Variant, index As Long, sign As Double, plane As Double
    Dim a As Double, b As Double, low As Double, high As Double, centre As Double
    box = component.GetBox(False, False)
    If Not IsArray(box) Then Err.Raise 5, , "Component box unavailable after the tangent mate"
    If nx <> 0 Then
        index = 0: sign = nx: plane = px
    ElseIf ny <> 0 Then
        index = 1: sign = ny: plane = py
    Else
        index = 2: sign = nz: plane = pz
    End If
    a = sign * (box(index) - plane)
    b = sign * (box(index + 3) - plane)
    low = a: high = b
    If b < a Then
        low = b: high = a
    End If
    centre = (low + high) / 2
    If wantOutside Then
        sideOk = Abs(centre - radius) <= SIDE_TOL
    Else
        sideOk = Abs(centre + radius) <= SIDE_TOL
    End If
    TangentSide = "component box along the plane normal is " & Replace(Format$(low * 1000, "0.0000"), ",", ".") & ".." & Replace(Format$(high * 1000, "0.0000"), ",", ".") & " mm from the plane, center " & Replace(Format$(centre * 1000, "0.0000"), ",", ".") & " mm, cylinder radius " & Replace(Format$(radius * 1000, "0.0000"), ",", ".") & " mm (wanted " & IIf(wantOutside, "outside: center at +radius", "inside: center at -radius") & ")"
End Function

Private Function CylinderRadius(ByVal entity As Object) As Double
    ' IFace2.GetSurface -> ISurface.CylinderParams: origin xyz, axis xyz, radius (meters).
    Dim surface As Object, params As Variant
    Set surface = entity.GetSurface()
    Require surface, "The cylindrical face has no surface"
    params = surface.CylinderParams
    If Not IsArray(params) Then Err.Raise 5, , "The cylindrical face surface has no CylinderParams"
    CylinderRadius = CDbl(params(6))
End Function

Private Function ArrayHas(ByVal values As Variant, ByVal wanted As String) As Boolean
    Dim item As Variant
    For Each item In values
        If CStr(item) = wanted Then ArrayHas = True
    Next item
End Function

Private Function ComponentInstances() As Object
    Dim map As Object, key As Variant, component As Object
    Set map = CreateObject("Scripting.Dictionary")
    For Each key In components.Keys
        Set component = components(key)
        map(CStr(key)) = CStr(component.Name2)
    Next key
    Set ComponentInstances = map
End Function

Private Sub ActivateConfiguration(ByVal model As Object, ByVal configName As String, ByVal what As String)
    ' ShowConfiguration2 with the active configuration checked first. Round 8 (field, 34.4.0, A08a/A08b): it returned
    ' False for the configuration that was already active (the new one right after AddConfiguration, and the one a
    ' reopened file starts in), though switching to another configuration returned True each time. So an
    ' already-active configuration is not asked for again, and a False return counts only when the active
    ' configuration is not the wanted one afterwards.
    Dim shown As Boolean, nowActive As String
    If model.ConfigurationManager.ActiveConfiguration.Name = configName Then
        RecordMitigation "showconfiguration-already-active", False, True
        Exit Sub
    End If
    shown = model.ShowConfiguration2(configName)
    nowActive = model.ConfigurationManager.ActiveConfiguration.Name
    If nowActive = configName Then
        If Not shown Then
            RecordMitigation "showconfiguration-false-but-active", True, True
            fallbackSuccesses("showconfiguration-false-but-active") = fallbackSuccesses("showconfiguration-false-but-active") + 1
        End If
        Exit Sub
    End If
    Err.Raise 5, , "Cannot activate " & what & " " & configName & ": ShowConfiguration2 returned " & CStr(shown) & " and the active configuration is " & nowActive
End Sub

Private Sub AddConfigurationState(ByVal configName As String, ByVal targets As Variant, ByVal requestedActive As String)
    ' A second configuration with some components suppressed in it.
    Dim configManager As Object, config As Object, existing As Variant, item As Variant, names As String
    Dim master As String, wanted As String, entry As Object, component As Object
    Dim instance As String, statuses As String, attempt As Long, status As Long
    Set configManager = doc.ConfigurationManager
    Require configManager, "Configuration manager unavailable"
    existing = doc.GetConfigurationNames()
    If Not IsEmpty(existing) Then
        For Each item In existing
            If Len(names) > 0 Then names = names & ", "
            names = names & CStr(item)
            If CStr(item) = configName Then Err.Raise 5, , "Configuration " & configName & " already exists (existing: " & names & ")"
        Next item
    End If
    Set config = configManager.ActiveConfiguration
    Require config, "No active configuration"
    master = config.Name
    ' Options 0: no alternate name, BOM, suppress-by-default or hide-by-default flags.
    Set config = configManager.AddConfiguration(configName, "", "", 0, "", "")
    Require config, "AddConfiguration returned no configuration: name=" & configName & " existing=" & names
    Set config = configManager.ActiveConfiguration
    If config.Name <> configName Then
        RecordMitigation "configuration-activate-after-add", True, True
        ActivateConfiguration doc, configName, "the new configuration"
        fallbackSuccesses("configuration-activate-after-add") = fallbackSuccesses("configuration-activate-after-add") + 1
    End If
    For Each item In targets
        ' Round 7: fetch the component again in the now-active configuration (the object from before the
        ' switch can be stale); if SetSuppression2 still fails, rebuild once and try again.
        instance = CStr(components(CStr(item)).Name2)
        statuses = ""
        For attempt = 0 To 1
            If attempt = 1 Then
                RecordMitigation "configuration-suppress-rebuild", True, True
                statuses = statuses & "EditRebuild3 returned " & CStr(doc.EditRebuild3()) & "; "
            End If
            doc.ClearSelection2 True
            Set component = AssemblyDocument(doc).GetComponentByName(instance)
            Require component, "GetComponentByName(" & instance & ") returned nothing in configuration " & configName
            Set components(CStr(item)) = component
            status = component.SetSuppression2(0)
            statuses = statuses & "SetSuppression2(0) on " & instance & " in configuration " & configName & " returned " & CStr(status) & "; "
            If status = swSuppressionChangeOk Then
                If attempt = 1 Then fallbackSuccesses("configuration-suppress-rebuild") = fallbackSuccesses("configuration-suppress-rebuild") + 1
                AppendLog currentFolder, currentIdentity, "option", 0, 0, "configuration suppression: " & statuses
                Exit For
            End If
        Next attempt
        If status <> swSuppressionChangeOk Then Err.Raise 5, , "Component suppression failed: " & statuses & "(swSuppressionError_e: 0 bad component, 1 bad state, 2 ok, 3 change failed)"
    Next item
    wanted = master
    If requestedActive <> "master" Then wanted = configName
    ActivateConfiguration doc, wanted, "configuration (configurations: " & names & ", " & configName & ")"
    Set config = configManager.ActiveConfiguration
    If config.Name <> wanted Then Err.Raise 5, , "Active configuration is " & config.Name & ", expected " & wanted
    Set entry = CreateObject("Scripting.Dictionary")
    entry("kind") = "configuration"
    entry("master") = master
    entry("name") = configName
    entry("active") = wanted
    entry("targets") = targets
    Set entry("components") = ComponentInstances()
    stateChecks.Add entry
End Sub

Private Sub AddDisplayStateState(ByVal stateName As String, ByVal targets As Variant, ByVal requestedActive As String)
    ' A display state (IConfiguration.CreateDisplayState) with some components hidden in it.
    Dim configManager As Object, config As Object, states As Variant, item As Variant, names As String
    Dim defaultState As String, wanted As String, entry As Object, component As Object, count As Long
    Set configManager = doc.ConfigurationManager
    Require configManager, "Configuration manager unavailable"
    Set config = configManager.ActiveConfiguration
    Require config, "No active configuration"
    states = config.GetDisplayStates()
    If Not IsEmpty(states) Then
        For Each item In states
            If Len(names) > 0 Then names = names & ", "
            names = names & CStr(item)
            defaultState = CStr(item)
            count = count + 1
        Next item
    End If
    If count <> 1 Then Err.Raise 5, , "Expected the one default display state in the new assembly, found " & CStr(count) & ": " & names
    If defaultState = stateName Then Err.Raise 5, , "Display state " & stateName & " already exists (existing: " & names & ")"
    If Not config.CreateDisplayState(stateName) Then Err.Raise 5, , "CreateDisplayState(" & stateName & ") failed (existing: " & names & ")"
    If Not config.ApplyDisplayState(stateName) Then Err.Raise 5, , "ApplyDisplayState(" & stateName & ") failed"
    For Each item In targets
        Set component = components(CStr(item))
        component.Visible = swComponentHidden
        If component.Visible <> swComponentHidden Then
            ' The property put was ignored: name the display state explicitly.
            RecordMitigation "displaystate-setvisibility", True, True
            component.SetVisibility swComponentHidden, swSpecifyDisplayState, Array(stateName)
            If component.Visible <> swComponentHidden Then Err.Raise 5, , "Component " & CStr(item) & " is still visible in display state " & stateName & " after Visible = 0 and SetVisibility(0, 3, [name])"
            fallbackSuccesses("displaystate-setvisibility") = fallbackSuccesses("displaystate-setvisibility") + 1
        End If
    Next item
    wanted = defaultState
    If requestedActive <> "Default" Then wanted = stateName
    If Not config.ApplyDisplayState(wanted) Then Err.Raise 5, , "ApplyDisplayState(" & wanted & ") failed"
    Set entry = CreateObject("Scripting.Dictionary")
    entry("kind") = "display_state"
    entry("default") = defaultState
    entry("name") = stateName
    entry("active") = wanted
    entry("targets") = targets
    Set entry("components") = ComponentInstances()
    stateChecks.Add entry
End Sub

Private Function SavedComponents(ByVal model As Object) As Object
    Dim parts As Object, everyComponent As Variant, item As Variant, component As Object
    Set parts = CreateObject("Scripting.Dictionary")
    everyComponent = AssemblyDocument(model).GetComponents(True)
    If Not IsEmpty(everyComponent) Then
        For Each item In everyComponent
            Set component = item
            Set parts(CStr(component.Name2)) = component
        Next item
    End If
    Set SavedComponents = parts
End Function

Private Function ReadBackConfiguration(ByVal model As Object, ByVal entry As Object) As String
    Dim existing As Variant, item As Variant, label As Variant, names As String, count As Long, found As Long
    Dim configManager As Object, config As Object, active As String, parts As Object, component As Object
    Dim instanceMap As Object, expected As Boolean
    existing = model.GetConfigurationNames()
    For Each item In existing
        If Len(names) > 0 Then names = names & ", "
        names = names & CStr(item)
        count = count + 1
        If CStr(item) = CStr(entry("master")) Or CStr(item) = CStr(entry("name")) Then found = found + 1
    Next item
    If count <> 2 Or found <> 2 Then Err.Raise 5, , "Saved file has configurations " & names & ", expected " & CStr(entry("master")) & " and " & CStr(entry("name"))
    Set configManager = model.ConfigurationManager
    Set config = configManager.ActiveConfiguration
    active = config.Name
    If active <> CStr(entry("active")) Then Err.Raise 5, , "Saved file has configuration " & active & " active, expected " & CStr(entry("active"))
    Set instanceMap = entry("components")
    For Each item In existing
        ActivateConfiguration model, CStr(item), "saved configuration"
        Set parts = SavedComponents(model)
        For Each label In instanceMap.Keys
            If Not parts.Exists(CStr(instanceMap(label))) Then Err.Raise 5, , "Saved component " & CStr(label) & " (" & CStr(instanceMap(label)) & ") not found in configuration " & CStr(item)
            Set component = parts(CStr(instanceMap(label)))
            expected = (CStr(item) = CStr(entry("name"))) And ArrayHas(entry("targets"), CStr(label))
            If CBool(component.IsSuppressed()) <> expected Then Err.Raise 5, , "Saved configuration " & CStr(item) & ": component " & CStr(label) & " suppressed=" & CStr(Not expected) & ", expected " & CStr(expected)
        Next label
    Next item
    ActivateConfiguration model, active, "saved configuration (reactivating)"
    ReadBackConfiguration = "configurations=" & names & " active=" & active & " suppressed-in-" & CStr(entry("name")) & "=" & Join(entry("targets"), "/")
End Function

Private Sub CheckVisibility(ByVal model As Object, ByVal entry As Object, ByVal state As String)
    Dim parts As Object, label As Variant, component As Object, instanceMap As Object, expected As Long
    Set parts = SavedComponents(model)
    Set instanceMap = entry("components")
    For Each label In instanceMap.Keys
        If Not parts.Exists(CStr(instanceMap(label))) Then Err.Raise 5, , "Saved component " & CStr(label) & " (" & CStr(instanceMap(label)) & ") not found"
        Set component = parts(CStr(instanceMap(label)))
        expected = swComponentVisible
        If state = CStr(entry("name")) And ArrayHas(entry("targets"), CStr(label)) Then expected = swComponentHidden
        If component.Visible <> expected Then Err.Raise 5, , "Saved display state " & state & ": component " & CStr(label) & " visible=" & CStr(component.Visible) & ", expected " & CStr(expected)
    Next label
End Sub

Private Function ReadBackDisplayState(ByVal model As Object, ByVal entry As Object) As String
    Dim configManager As Object, config As Object, states As Variant, item As Variant
    Dim names As String, count As Long, found As Long
    Set configManager = model.ConfigurationManager
    Set config = configManager.ActiveConfiguration
    states = config.GetDisplayStates()
    For Each item In states
        If Len(names) > 0 Then names = names & ", "
        names = names & CStr(item)
        count = count + 1
        If CStr(item) = CStr(entry("default")) Or CStr(item) = CStr(entry("name")) Then found = found + 1
    Next item
    If count <> 2 Or found <> 2 Then Err.Raise 5, , "Saved file has display states " & names & ", expected " & CStr(entry("default")) & " and " & CStr(entry("name"))
    ' As opened, the active display state is the one that was saved.
    CheckVisibility model, entry, CStr(entry("active"))
    For Each item In states
        If Not config.ApplyDisplayState(CStr(item)) Then Err.Raise 5, , "Cannot apply saved display state " & CStr(item)
        CheckVisibility model, entry, CStr(item)
    Next item
    ReadBackDisplayState = "display states=" & names & " hidden-in-" & CStr(entry("name")) & "=" & Join(entry("targets"), "/") & " saved-active=" & CStr(entry("active"))
End Function

Private Function CheckSavedStates(ByVal path As String) As String
    ' Reopen the saved assembly and read its configurations / display states back.
    Dim model As Object, errors As Long, warnings As Long, entry As Variant, report As String, message As String, others As Boolean
    For Each entry In stateChecks
        If CStr(entry("kind")) = "part" Then
            If Len(report) > 0 Then report = report & "; "
            report = report & ReadBackPart(entry)
        Else
            others = True
        End If
    Next entry
    If Not others Then
        CheckSavedStates = "saved file read back: " & report
        Exit Function
    End If
    Set model = app.OpenDoc6(path, swDocASSEMBLY, swOpenDocOptions_Silent, "", errors, warnings)
    If errors <> 0 Then Err.Raise 5, , "SolidWorks OpenDoc6 error " & CStr(errors) & " reopening the saved assembly to read its states back"
    Require model, "The saved assembly could not be reopened to read its states back"
    On Error GoTo Failed
    For Each entry In stateChecks
        If CStr(entry("kind")) <> "part" Then
            If Len(report) > 0 Then report = report & "; "
            If CStr(entry("kind")) = "configuration" Then
                report = report & ReadBackConfiguration(model, entry)
            Else
                report = report & ReadBackDisplayState(model, entry)
            End If
        End If
    Next entry
    app.CloseDoc model.GetTitle()
    CheckSavedStates = "saved file read back: " & report
    Exit Function
Failed:
    message = "(line " & CStr(Erl) & "): " & Err.Description
    app.CloseDoc model.GetTitle()
    Err.Raise 5, , message
End Function

Private Function ReferencePlane(ByVal plane As String, ByVal offset As Double) As Object
    Dim feature As Object, count As Long, wanted As Long
    wanted = InStr(1, "XY XZ YZ", plane, vbBinaryCompare) \ 3
    Set feature = doc.FirstFeature()
    Do While Not feature Is Nothing
        If feature.GetTypeName2() = "RefPlane" Then
            If count = wanted Then Exit Do
            count = count + 1
        End If
        Set feature = feature.GetNextFeature()
    Loop
    Require feature, "Principal plane missing"
    doc.ClearSelection2 True
    If Not feature.Select2(False, 0) Then Err.Raise 5, , "Plane selection failed"
    If offset <> 0 Then
        Set feature = doc.FeatureManager.InsertRefPlane(8, offset, 0, 0, 0, 0)
        Require feature, "Reference plane failed"
        ' Not NewestFeature: an assembly keeps its Mates folder last (field 2026.11.25.1, A20), as in ReferencePlaneAt and the Python reference_plane.
        Set feature = NewestOfType("RefPlane")
    End If
    Require feature, "Reference plane failed"
    Set ReferencePlane = feature
End Function

Private Function WorldAxis(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Object
    Dim segment As Object
    doc.ClearSelection2 True
    doc.SketchManager.Insert3DSketch True
    Set segment = doc.SketchManager.CreateLine(0#, 0#, 0#, x * 0.01, y * 0.01, z * 0.01)
    Require segment, "Axis line failed"
    segment.ConstructionGeometry = True
    doc.SketchManager.Insert3DSketch True
    doc.ClearSelection2 True
    Pick segment, False, 0
    If Not doc.InsertAxis2(True) Then Err.Raise 5, , "Reference axis failed"
    Set WorldAxis = NewestFeature()
    Require WorldAxis, "Reference axis missing"
End Function

Private Function EndpointRadii(ByVal edge As Object, ByVal startPoint As Variant, ByVal startRadius As Double, ByVal endPoint As Variant, ByVal endRadius As Double) As Variant
    Dim vertices As Variant, vertex As Object, point As Variant, radii(1) As Double, i As Long
    Set vertex = edge.GetStartVertex()
    Require vertex, "Variable fillet start vertex missing"
    point = vertex.GetPoint()
    vertices = Array(edge.GetStartVertex(), edge.GetEndVertex())
    For i = 0 To 1
        Set vertex = vertices(i)
        Require vertex, "Variable fillet endpoint missing"
        point = vertex.GetPoint()
        If PointDistance(point, startPoint) <= 0.0000001 Then
            radii(i) = startRadius
        ElseIf PointDistance(point, endPoint) <= 0.0000001 Then
            radii(i) = endRadius
        Else
            Err.Raise 5, , "Variable fillet radius position must match an edge endpoint"
        End If
    Next i
    If PointDistance(startPoint, endPoint) <= 0.0000001 Then Err.Raise 5, , "Variable fillet needs distinct endpoints"
    EndpointRadii = radii
End Function

Private Function PointDistance(ByVal a As Variant, ByVal b As Variant) As Double
    PointDistance = Sqr((a(0)-b(0))^2 + (a(1)-b(1))^2 + (a(2)-b(2))^2)
End Function

Private Sub HolePosition(ByVal face As Object, ByVal point As Variant, ByVal normal As Variant, ByVal append As Boolean)
    Dim close As Variant
    close = face.GetClosestPointOn(point(0), point(1), point(2))
    If PointDistance(close, point) > 0.0000001 Then Err.Raise 5, , "Hole position is not on support face"
    If Not doc.Extension.SelectByRay(point(0)+normal(0)*0.000001, point(1)+normal(1)*0.000001, point(2)+normal(2)*0.000001, -normal(0), -normal(1), -normal(2), 0.0000001, 2, append, 0, 0) Then Err.Raise 5, , "Hole position selection failed"
End Sub

Private Function DoubleValues(ByVal values As Variant) As Variant
    Dim result() As Double, i As Long
    ReDim result(LBound(values) To UBound(values))
    For i = LBound(values) To UBound(values)
        result(i) = CDbl(values(i))
    Next i
    DoubleValues = result
End Function

Private Function LocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    Dim point As Object, coordinates(2) As Double, values As Variant, sketchTransform As Object
    coordinates(0) = x: coordinates(1) = y: coordinates(2) = z
    Set point = app.GetMathUtility().CreatePoint(coordinates)
    Require point, "Math point creation failed"
    Set sketchTransform = doc.SketchManager.ActiveSketch.ModelToSketchTransform
    Set point = point.MultiplyTransform(sketchTransform)
    Require point, "Math point transform failed"
    ' Revisions 34.4.0 and 31.5.0 (SolidWorks 2023) both returned (0,0,0) off the XY plane.
    ' Own the coordinates before another COM math call; do not retain its array.
    values = point.ArrayData
    RecordMitigation "arraydata-copy-always"
    If CDbl(values(0)) = 0# And CDbl(values(1)) = 0# And CDbl(values(2)) = 0# And (x <> 0# Or y <> 0# Or z <> 0#) Then
        LocalPoint = RecoverLocalPoint(x, y, z, sketchTransform)
    Else
        LocalPoint = CheckedLocalPoint(x, y, z, values, sketchTransform)
    End If
End Function

Private Function CheckedLocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal values As Variant, ByVal sketchTransform As Object) As Variant
    ' Round 3 on revision 34.4.0: P09's sketch on the +Y end face built its boss
    ' centered at z = 0 instead of z = 5 (STEP bbox z from -2.5) with no zero
    ' detected, so a partly wrong transformed point gets past the all-zero test.
    ' The matrix path was right for all 28 recovered points, so cross-check
    ' every point against it and trust the matrix when they disagree.
    Dim matrix As Variant, localValues As Variant
    CheckedLocalPoint = Array(CDbl(values(0)), CDbl(values(1)), CDbl(values(2)))
    matrix = TransformValues(sketchTransform)
    If Not MatrixUsable(matrix) Then Exit Function
    localValues = MatrixPoint(matrix, x, y, z)
    ' All three coordinates: cvl's revision 31.5.0 W01f center was off the profile plane (sketch z -7.9e-4 m).
    If Sqr((localValues(0) - CDbl(values(0))) ^ 2 + (localValues(1) - CDbl(values(1))) ^ 2 + (localValues(2) - CDbl(values(2))) ^ 2) <= 0.000000001 Then Exit Function
    RecordMitigation "localpoint-arraydata-mismatch"
    AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-arraydata-mismatch model(m)=" & NumberList(Array(x, y, z)) & _
        " plane=" & sketchPlane & " arraydata=" & NumberList(Array(CDbl(values(0)), CDbl(values(1)), CDbl(values(2)))) & _
        " matrix-result=" & NumberList(localValues) & " matrix=" & NumberList(matrix)
    CheckedLocalPoint = localValues
End Function

Private Function RecoverLocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal sketchTransform As Object) As Variant
    ' Revision 34.4.0 returned (0,0,0) for every transformed sketch point. A
    ' non-zero model point maps to exactly zero only at the sketch origin.
    ' Otherwise use the transform's own matrix, then the exact default-plane
    ' mapping; never draw a face sketch at its origin.
    Dim mapped As Variant, matrix As Variant, localValues As Variant, planar As Boolean, note As String
    planar = (sketchPlane = "XY" Or sketchPlane = "XZ" Or sketchPlane = "YZ")
    If planar Then
        mapped = PlaneMap(x, y, z)
        If Abs(mapped(0)) <= 0.000000000001 And Abs(mapped(1)) <= 0.000000000001 Then
            RecoverLocalPoint = mapped
            Exit Function
        End If
    End If
    RecordMitigation "localpoint-zero-detected"
    note = "model(m)=" & NumberList(Array(x, y, z)) & " plane=" & sketchPlane
    If Not sketchTransform Is Nothing Then matrix = TransformValues(sketchTransform)
    If Not matrixLogged Then
        If IsArray(matrix) Then
            note = note & " matrix=" & NumberList(matrix)
        Else
            note = note & " matrix=unavailable"
        End If
        matrixLogged = True
    End If
    If MatrixUsable(matrix) Then
        localValues = MatrixPoint(matrix, x, y, z)
        If planar Then
            If Sqr((localValues(0) - mapped(0)) ^ 2 + (localValues(1) - mapped(1)) ^ 2) > 0.000000001 Then
                RecordMitigation "localpoint-matrix-mismatch"
                note = note & " matrix-result=" & NumberList(localValues) & " planemap=" & NumberList(mapped)
                localValues = Empty
            End If
        End If
        If IsArray(localValues) Then
            RecordMitigation "localpoint-matrix"
            AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-matrix " & note
            RecoverLocalPoint = localValues
            Exit Function
        End If
    End If
    If planar Then
        RecordMitigation "localpoint-planemap"
        AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-planemap " & note
        RecoverLocalPoint = mapped
        Exit Function
    End If
    AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-refused " & note
    Err.Raise 5, , "Sketch on a model face: SolidWorks returned (0,0,0) sketch coordinates for model point " & _
        NumberList(Array(x, y, z)) & " m and its ModelToSketchTransform matrix is unusable; refusing to draw at the sketch origin"
End Function

Private Function TransformValues(ByVal sketchTransform As Object) As Variant
    ' A failing getter is the same evidence as an unusable matrix.
    On Error GoTo Failed
    TransformValues = sketchTransform.ArrayData
    Exit Function
Failed:
    TransformValues = Empty
End Function

Private Function PlaneMap(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' Sketch (x, y) on a default plane or a plane offset from it: XY = Front
    ' (x=X, y=Y), XZ = Top (x=X, y=-Z), YZ = Right (x=-Z, y=Y). Sketch z is 0.
    Select Case sketchPlane
        Case "XY": PlaneMap = Array(x, y, 0#)
        Case "XZ": PlaneMap = Array(x, -z, 0#)
        Case "YZ": PlaneMap = Array(-z, y, 0#)
    End Select
End Function

Private Function MatrixUsable(ByVal matrix As Variant) As Boolean
    ' IMathTransform.ArrayData: rotation 0-8, translation 9-11, scale 12.
    Dim i As Long, j As Long, k As Long, first As Long, dot As Double, expected As Double
    If Not IsArray(matrix) Then Exit Function
    first = LBound(matrix)
    If UBound(matrix) - first < 12 Then Exit Function
    For i = 0 To 12
        If Not IsNumeric(matrix(first + i)) Then Exit Function
    Next i
    For i = 0 To 2
        For j = 0 To 2
            dot = 0#
            For k = 0 To 2
                dot = dot + CDbl(matrix(first + 3 * i + k)) * CDbl(matrix(first + 3 * j + k))
            Next k
            expected = 0#
            If i = j Then expected = 1#
            If Abs(dot - expected) > 0.000001 Then Exit Function
        Next j
    Next i
    MatrixUsable = Abs(CDbl(matrix(first + 12))) > 0.000000001
End Function

Private Function MatrixPoint(ByVal matrix As Variant, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' Row-vector convention: local = (p x R) * scale + translation.
    Dim first As Long, scaleFactor As Double, result(2) As Double, j As Long
    first = LBound(matrix)
    scaleFactor = CDbl(matrix(first + 12))
    For j = 0 To 2
        result(j) = (x * CDbl(matrix(first + j)) + y * CDbl(matrix(first + 3 + j)) + z * CDbl(matrix(first + 6 + j))) * scaleFactor + CDbl(matrix(first + 9 + j))
    Next j
    MatrixPoint = Array(result(0), result(1), result(2))
End Function

Private Function NumberList(ByVal values As Variant) As String
    Dim i As Long, text As String
    For i = LBound(values) To UBound(values)
        If i > LBound(values) Then text = text & ","
        text = text & Replace(CStr(values(i)), ",", ".")
    Next i
    NumberList = text
End Function

Private Sub BeginEntity()
    oldAddToDB = doc.SketchManager.AddToDB
    entityModeSaved = True
    doc.SketchManager.AddToDB = True
    RecordMitigation "addtodb-always"
    callInputs = callInputs & " AddToDB=True previous=" & CStr(oldAddToDB)
End Sub

Private Sub EndEntity()
    If Not entityModeSaved Then Exit Sub
    doc.SketchManager.AddToDB = oldAddToDB
    entityModeSaved = False
End Sub

Private Sub Dimension(ByVal segment As Object, ByVal size As Double, ByVal x As Double, ByVal y As Double, ByVal z As Double)
    Dim display As Object, value As Object
    doc.ClearSelection2 True
    If Not segment.Select4(False, Nothing) Then Err.Raise 5, , "Dimension selection failed"
    Set display = doc.AddDimension2(x, y, z)
    Require display, "Dimension creation failed"
    Set value = display.GetDimension2(0)
    Require value, "Dimension value unavailable"
    value.SystemValue = size
    Set lastDimension = value
End Sub

Private Sub AddEquation(ByVal text As String)
    ' IEquationMgr.Add2(Index, Equation, Solve) -> index, -1 on failure.
    Dim equations As Object, index As Long
    Set equations = doc.GetEquationMgr()
    Require equations, "GetEquationMgr returned nothing"
    index = equations.Add2(equations.GetCount(), text, True)
    If index < 0 Then Err.Raise 5, , "IEquationMgr.Add2 rejected the equation " & text
End Sub

Private Sub DriveDimension(ByVal target As Object, ByVal rightSide As String, ByVal expected As Double, ByVal label As String)
    ' Link a dimension to a global-variable expression; VerifyEquations checks it after the rebuild.
    Dim text As String
    Require target, "Nothing to drive for " & label
    text = """" & target.FullName & """ = " & rightSide
    AddEquation text
    If drivenCount > 15 Then Err.Raise 5, , "Too many driven dimensions"
    Set drivenDimensions(drivenCount) = target
    drivenExpected(drivenCount) = expected
    drivenLabels(drivenCount) = label & ": " & text
    drivenCount = drivenCount + 1
End Sub

Private Sub VerifyEquations()
    Dim i As Long, measured As Double
    For i = 0 To drivenCount - 1
        measured = drivenDimensions(i).SystemValue
        If Abs(measured - drivenExpected(i)) > 0.000000001 Then Err.Raise 5, , "Equation did not drive its dimension: " & drivenLabels(i) & "; dimension is " & NumberList(Array(measured)) & " m, expected " & NumberList(Array(drivenExpected(i))) & " m"
    Next i
End Sub

Private Function NewestFeature() As Object
    ' A sheet-metal part keeps Flat-Pattern last and inserts features above it.
    Dim feature As Object
    Set feature = doc.FeatureByPositionReverse(0)
    If Not feature Is Nothing Then
        If feature.GetTypeName2() = "FlatPattern" Then Set feature = doc.FeatureByPositionReverse(1)
    End If
    Set NewestFeature = feature
End Function

Private Function NewestOfType(ByVal wanted As String) As Object
    ' The last feature of this type in the tree (see ReferencePlaneAt).
    Dim feature As Object
    Set feature = doc.FirstFeature()
    Do While Not feature Is Nothing
        If feature.GetTypeName2() = wanted Then Set NewestOfType = feature
        Set feature = feature.GetNextFeature()
    Loop
End Function

Private Function FindFeature(ByVal wanted As String) As Object
    Dim feature As Object
    Set feature = doc.FirstFeature()
    Do While Not feature Is Nothing
        If feature.GetTypeName2() = wanted Then
            Set FindFeature = feature
            Exit Function
        End If
        Set feature = feature.GetNextFeature()
    Loop
End Function

Private Function SolidBodies() As Variant
    SolidBodies = PartDocument(doc).GetBodies2(swSolidBody, False)
    If IsEmpty(SolidBodies) Then Err.Raise 5, , "No solid body to check"
End Function

Private Function AccurateVolume(ByRef failure As String) As Double
    ' Round 15, mm3 or 0 when the route gave nothing, never fatal. IModelDocExtension.CreateMassProperty2() -> IMassProperty2 with
    ' AccuracyLevel at the maximum (swMassPropertyAccuracyLevel_Higher = 2; Lower 0, Medium 1) and UseSystemUnits True (Volume in m3).
    Dim massProperty As Object, value As Double
    On Error Resume Next
    Set massProperty = doc.Extension.CreateMassProperty2()
    If massProperty Is Nothing Or Err.Number <> 0 Then GoTo Finish
    massProperty.UseSystemUnits = True
    If Err.Number <> 0 Then GoTo Finish
    massProperty.AccuracyLevel = 2
    If Err.Number <> 0 Then GoTo Finish
    massProperty.IncludeHiddenBodiesOrComponents = True
    Err.Clear
    massProperty.Recalculate
    If Err.Number <> 0 Then GoTo Finish
    value = CDbl(massProperty.Volume) * 1000000000#
    If Err.Number <> 0 Then GoTo Finish
    If value > 0 Then AccurateVolume = value
Finish:
    If Err.Number <> 0 Then failure = CleanError(Err.Description)
    Err.Clear
End Function

Private Function MeasuredVolume() As Double
    ' mm3. The most accurate route first (AccurateVolume); failing that IBody2.GetMassProperties: index 3 is a solid body's volume (m3).
    Dim bodies As Variant, body As Variant, properties As Variant, total As Double, accurate As Double, failure As String
    bodies = SolidBodies()
    For Each body In bodies
        properties = body.GetMassProperties(1#)
        total = total + CDbl(properties(LBound(properties) + 3))
    Next body
    volumeBodySum = total * 1000000000#
    accurate = AccurateVolume(failure)
    volumeFailure = failure
    If accurate > 0 Then
        volumeRoute = "IMassProperty2.AccuracyLevel=2"
        MeasuredVolume = accurate
    Else
        volumeRoute = "body-sum"
        MeasuredVolume = volumeBodySum
    End If
    volumeValue = MeasuredVolume
End Function

Private Function MeasuredCenter() As Variant
    ' mm, Array(x, y, z). Volume-weighted center of mass of all solid bodies: IBody2.GetMassProperties indexes 0-2 are the center (m), 3 the volume.
    Dim bodies As Variant, body As Variant, properties As Variant, total As Double, weighted(2) As Double, i As Long
    bodies = SolidBodies()
    For Each body In bodies
        properties = body.GetMassProperties(1#)
        total = total + CDbl(properties(LBound(properties) + 3))
        For i = 0 To 2
            weighted(i) = weighted(i) + CDbl(properties(LBound(properties) + i)) * CDbl(properties(LBound(properties) + 3))
        Next i
    Next body
    If total <= 0 Then Err.Raise 5, , "No volume to take a center of mass of"
    MeasuredCenter = Array(weighted(0) / total * 1000#, weighted(1) / total * 1000#, weighted(2) / total * 1000#)
End Function

Private Function MeasuredExtreme(ByVal axisIndex As Long, ByVal side As Long) As Double
    ' mm. Exact extreme of all solid bodies along +/- a world axis.
    Dim bodies As Variant, body As Variant, direction(2) As Double
    Dim ox As Double, oy As Double, oz As Double, value As Double, first As Boolean
    direction(axisIndex) = side
    bodies = SolidBodies()
    first = True
    For Each body In bodies
        If Not body.GetExtremePoint(direction(0), direction(1), direction(2), ox, oy, oz) Then Err.Raise 5, , "GetExtremePoint found no point along axis " & CStr(axisIndex) & " side " & CStr(side)
        Select Case axisIndex
            Case 0: value = ox * 1000#
            Case 1: value = oy * 1000#
            Case Else: value = oz * 1000#
        End Select
        If first Or value * side > MeasuredExtreme * side Then MeasuredExtreme = value
        first = False
    Next body
End Function

Private Sub ExpectVolume(ByVal expected As Double)
    Dim measured As Double, tolerance As Double
    measured = MeasuredVolume()
    tolerance = 0.0001 * Abs(expected)
    If tolerance < 0.05 Then tolerance = 0.05
    AppendLog currentFolder, currentIdentity, "volume", 0, 0, "volume route=" & volumeRoute & " value=" & NumberList(Array(volumeValue)) & " body-sum=" & NumberList(Array(volumeBodySum)) & IIf(Len(volumeFailure) > 0, " (accurate route failed: " & volumeFailure & ")", "")
    checkReport = checkReport & " volume=" & NumberList(Array(measured))
    If Abs(measured - expected) > tolerance Then checkFailures = checkFailures & "; volume " & NumberList(Array(measured)) & " mm3, expected " & NumberList(Array(expected)) & " (tolerance " & NumberList(Array(tolerance)) & ")"
End Sub

Private Sub ExpectBound(ByVal axisIndex As Long, ByVal side As Long, ByVal expected As Double)
    Dim measured As Double, label As String
    measured = MeasuredExtreme(axisIndex, side)
    label = IIf(side < 0, "min ", "max ") & Mid$("XYZ", axisIndex + 1, 1)
    checkReport = checkReport & " " & Replace(label, " ", "") & "=" & NumberList(Array(measured))
    If Abs(measured - expected) > 0.01 Then checkFailures = checkFailures & "; bbox " & label & " " & NumberList(Array(measured)) & " mm, expected " & NumberList(Array(expected))
End Sub

Private Sub ExpectSize(ByVal axisIndex As Long, ByVal expected As Double)
    Dim measured As Double
    measured = MeasuredExtreme(axisIndex, 1) - MeasuredExtreme(axisIndex, -1)
    checkReport = checkReport & " size" & Mid$("XYZ", axisIndex + 1, 1) & "=" & NumberList(Array(measured))
    If Abs(measured - expected) > 0.01 Then checkFailures = checkFailures & "; size " & Mid$("XYZ", axisIndex + 1, 1) & " " & NumberList(Array(measured)) & " mm, expected " & NumberList(Array(expected))
End Sub

Private Sub ExpectSheet(ByVal key As String, ByVal expected As Double)
    Dim feature As Object, sheetData As Object, allowance As Object, measured As Double
    Dim flangeFeature As Object, flangeData As Object
    Set feature = FindFeature("SheetMetal")
    Require feature, "No Sheet-Metal feature in the part"
    Set sheetData = feature.GetDefinition()
    Require sheetData, "Sheet-Metal feature data unavailable"
    ' S02j: an Edge-Flange with its own bend radius / bend allowance is what the portal reads, so it is what is checked.
    Set flangeFeature = FindFeature("EdgeFlange")
    If Not flangeFeature Is Nothing Then Set flangeData = flangeFeature.GetDefinition()
    Select Case key
        Case "thickness": measured = sheetData.Thickness * 1000#
        Case "bend_radius"
            measured = sheetData.BendRadius * 1000#
            If Not flangeData Is Nothing Then
                If Not flangeData.UseDefaultBendRadius Then measured = flangeData.BendRadius * 1000#
            End If
        Case Else
            Set allowance = sheetData.GetCustomBendAllowance()
            If Not flangeData Is Nothing Then
                If Not flangeData.UseDefaultBendAllowance Then Set allowance = flangeData.GetCustomBendAllowance()
            End If
            Require allowance, "Sheet-Metal bend allowance unavailable"
            If allowance.Type <> swBendAllowanceKFactor Then checkFailures = checkFailures & "; bend allowance type " & CStr(allowance.Type) & ", expected K-factor (" & CStr(swBendAllowanceKFactor) & ")"
            measured = allowance.KFactor
    End Select
    checkReport = checkReport & " " & key & "=" & NumberList(Array(measured))
    If Abs(measured - expected) > 0.0001 Then checkFailures = checkFailures & "; sheet " & key & " " & NumberList(Array(measured)) & ", expected " & NumberList(Array(expected))
End Sub

Private Sub FinishChecks()
    If Len(checkFailures) > 0 Then Err.Raise 5, , "Result differs from expect.json:" & Mid$(checkFailures, 2)
    If Len(checkReport) > 0 Then AppendLog currentFolder, currentIdentity, "expect check", 0, 0, Trim$(checkReport)
End Sub

Private Function PrepareBaseFlange(ByVal profileFeature As Object, ByVal kFactor As Double, ByVal withAllowance As Boolean, Optional ByVal byId As Boolean = False) As Object
    ' Fresh K-factor allowance (or Nothing) and the profile sketch selected at mark 0: with IFeature.Select2, or (byId, SolidWorks 2021) by name
    ' with SelectByID2.
    Dim allowance As Object
    If withAllowance Then
        Set allowance = doc.FeatureManager.CreateCustomBendAllowance()
        Require allowance, "CreateCustomBendAllowance returned nothing"
        allowance.Type = swBendAllowanceKFactor
        allowance.KFactor = kFactor
    End If
    doc.ClearSelection2 True
    If byId Then
        If Not doc.Extension.SelectByID2(profileFeature.Name, "SKETCH", 0#, 0#, 0#, False, 0, Nothing, 0) Then Err.Raise 5, , "Base flange profile selection by SelectByID2 failed"
    Else
        If Not profileFeature.Select2(False, 0) Then Err.Raise 5, , "Base flange profile selection failed"
    End If
    Set PrepareBaseFlange = allowance
End Function

Private Function ProfileNote(ByVal profileFeature As Object) As String
    ' What is selected as the base flange profile, for the log: the feature's type and name, and the sketch's segment count when readable.
    Dim text As String, profileSketch As Object, segments As Variant
    On Error Resume Next
    text = " [profile feature type=" & profileFeature.GetTypeName2() & " name=" & profileFeature.Name
    If Err.Number <> 0 Then
        text = " [profile feature unreadable: " & Err.Description
        Err.Clear
    End If
    Set profileSketch = profileFeature.GetSpecificFeature2()
    segments = profileSketch.GetSketchSegments()
    If Err.Number = 0 And IsArray(segments) Then
        text = text & " segments=" & CStr(UBound(segments) + 1)
    Else
        text = text & " segments=unreadable"
    End If
    Err.Clear
    On Error GoTo 0
    ProfileNote = text & "]"
End Function

Private Sub NoteBaseFlangeAttempt(ByRef failures As String, ByVal text As String)
    ' One failed base flange attempt: kept for the final error and written to the log at once (revision 29 lost them in an Err 438).
    If Len(failures) > 0 Then failures = failures & "; "
    failures = failures & text
    AppendLog currentFolder, currentIdentity, "base flange attempt failed", 0, 0, text
End Sub

Private Sub KNote(ByVal text As String)
    ' One K-factor step, written to the log at once (revision 29 lost the result of the Sheet-Metal ModifyDefinition: nothing was logged).
    AppendLog currentFolder, currentIdentity, "k-factor", 0, 0, text
End Sub

Private Function ReadSheetK(ByVal kFactor As Double, ByRef text As String) As Boolean
    ' True when the Sheet-Metal feature holds the K-factor: ISheetMetalFeatureData.GetCustomBendAllowance().Type and .KFactor straight from IFeature.GetDefinition.
    Dim sheet As Object, sheetData As Object, allowance As Object
    On Error Resume Next
    Set sheet = FindFeature("SheetMetal")
    Set sheetData = sheet.GetDefinition()
    Set allowance = sheetData.GetCustomBendAllowance()
    If Err.Number <> 0 Or allowance Is Nothing Then
        text = "unreadable (Err " & CStr(Err.Number) & " " & Err.Description & ")"
        ReadSheetK = False
    Else
        text = "Type=" & CStr(allowance.Type) & " KFactor=" & NumberList(Array(allowance.KFactor))
        ReadSheetK = (allowance.Type = swBendAllowanceKFactor And Abs(allowance.KFactor - kFactor) <= 0.000001)
    End If
    Err.Clear
    On Error GoTo 0
End Function

Private Sub NoteK(ByRef tried As String, ByVal text As String)
    If Len(tried) > 0 Then tried = tried & "; "
    tried = tried & text
End Sub

Private Function ModifySheetK(ByRef tried As String, ByVal label As String, ByVal kFactor As Double, ByVal viaAllowance As Boolean) As Boolean
    ' One try on the Sheet-Metal feature: GetDefinition, AccessSelections, the K-factor (the two members, or the allowance object from
    ' GetCustomBendAllowance put back with SetCustomBendAllowance), ModifyDefinition, ReleaseSelectionAccess. Every return is logged and the K-factor is read back at once.
    Dim sheet As Object, sheetData As Object, allowance As Object, modified As Boolean, accessed As Boolean, text As String
    On Error GoTo Failed
    Set sheet = FindFeature("SheetMetal")
    Require sheet, "No Sheet-Metal feature"
    Set sheetData = sheet.GetDefinition()
    Require sheetData, "Sheet-Metal feature data unavailable"
    accessed = sheetData.AccessSelections(doc, Nothing)
    KNote label & ": AccessSelections returned " & CStr(accessed)
    If Not accessed Then Err.Raise 5, , "ISheetMetalFeatureData.AccessSelections failed"
    If viaAllowance Then
        Set allowance = sheetData.GetCustomBendAllowance()
        Require allowance, "GetCustomBendAllowance returned nothing"
        allowance.Type = swBendAllowanceKFactor
        allowance.KFactor = kFactor
        KNote label & ": allowance object set to Type=" & CStr(allowance.Type) & " KFactor=" & NumberList(Array(allowance.KFactor))
        sheetData.SetCustomBendAllowance allowance
    Else
        sheetData.BendAllowanceType = swBendAllowanceKFactor
        sheetData.KFactor = kFactor
    End If
    modified = sheet.ModifyDefinition(sheetData, doc, Nothing)
    sheetData.ReleaseSelectionAccess
    KNote label & ": ModifyDefinition returned " & CStr(modified)
    ModifySheetK = ReadSheetK(kFactor, text)
    KNote label & ": read back " & text
    NoteK tried, label & ": ModifyDefinition returned " & CStr(modified) & ", read back " & text
    Exit Function
Failed:
    text = label & " raised Err " & CStr(Err.Number) & " " & Err.Description
    Err.Clear
    On Error Resume Next
    sheetData.ReleaseSelectionAccess
    Err.Clear
    On Error GoTo 0
    NoteK tried, text
    KNote text
    ModifySheetK = False
End Function

Private Function ModifyFlangeK(ByRef tried As String, ByVal label As String, ByVal kFactor As Double) As Boolean
    ' The base flange feature's own definition (IFeature.GetDefinition of the SMBaseFlange feature; on SolidWorks 2021 it may hold the allowance):
    ' the allowance put on it, IFeature.ModifyDefinition, the K-factor read back from the Sheet-Metal feature.
    Dim flange As Object, baseFlangeData As Object, allowance As Object, modified As Boolean, accessed As Boolean, text As String, putText As String
    On Error GoTo Failed
    Set flange = FindFeature("SMBaseFlange")
    Require flange, "No base flange feature"
    Set baseFlangeData = flange.GetDefinition()
    Require baseFlangeData, "Base flange feature data unavailable"
    accessed = baseFlangeData.AccessSelections(doc, Nothing)
    KNote label & ": AccessSelections returned " & CStr(accessed)
    If Not accessed Then Err.Raise 5, , "IBaseFlangeFeatureData.AccessSelections failed"
    Set allowance = doc.FeatureManager.CreateCustomBendAllowance()
    Require allowance, "CreateCustomBendAllowance returned nothing"
    allowance.Type = swBendAllowanceKFactor
    allowance.KFactor = kFactor
    On Error Resume Next
    baseFlangeData.SetCustomBendAllowance allowance
    If Err.Number <> 0 Then
        putText = "refused (Err " & CStr(Err.Number) & " " & Err.Description & ")"
    Else
        putText = "accepted"
    End If
    Err.Clear
    On Error GoTo Failed
    KNote label & ": SetCustomBendAllowance " & putText
    modified = flange.ModifyDefinition(baseFlangeData, doc, Nothing)
    baseFlangeData.ReleaseSelectionAccess
    KNote label & ": ModifyDefinition returned " & CStr(modified)
    ModifyFlangeK = ReadSheetK(kFactor, text)
    KNote label & ": read back " & text
    NoteK tried, label & ": SetCustomBendAllowance " & putText & ", ModifyDefinition returned " & CStr(modified) & ", read back " & text
    Exit Function
Failed:
    text = label & " raised Err " & CStr(Err.Number) & " " & Err.Description
    Err.Clear
    On Error Resume Next
    baseFlangeData.ReleaseSelectionAccess
    Err.Clear
    On Error GoTo 0
    NoteK tried, text
    KNote text
    ModifyFlangeK = False
End Function

Private Function GaugeState(ByVal sheetData As Object) As String
    ' Round 23: the gauge table and the sheet-metal parameters in force on the Sheet-Metal feature, each read under its own guard and logged.
    ' ISheetMetalFeatureData.GetUseGaugeTable(ByRef UseGaugeTable, ByRef GaugeTableFile) is a method pair (Help), not a property.
    Dim useGauge As Boolean, gaugeFile As String, answer As Long, text As String, memberValue As Variant
    On Error Resume Next
    answer = sheetData.GetUseGaugeTable(useGauge, gaugeFile)
    If Err.Number <> 0 Then
        text = "GetUseGaugeTable raised Err " & CStr(Err.Number) & " " & Err.Description
    Else
        text = "UseGaugeTable=" & CStr(useGauge) & " GaugeTableFile=" & IIf(Len(gaugeFile) = 0, "none", gaugeFile) & " (GetUseGaugeTable returned " & CStr(answer) & ")"
    End If
    Err.Clear
    memberValue = sheetData.UseMaterialSheetMetalParameters
    If Err.Number <> 0 Then
        text = text & " UseMaterialSheetMetalParameters raised Err " & CStr(Err.Number) & " " & Err.Description
    Else
        text = text & " UseMaterialSheetMetalParameters=" & CStr(memberValue)
    End If
    Err.Clear
    memberValue = sheetData.BendRadius
    If Err.Number <> 0 Then
        text = text & " BendRadius raised Err " & CStr(Err.Number) & " " & Err.Description
    Else
        text = text & " BendRadius=" & NumberList(Array(memberValue))
    End If
    Err.Clear
    memberValue = sheetData.Thickness
    If Err.Number <> 0 Then
        text = text & " Thickness raised Err " & CStr(Err.Number) & " " & Err.Description
    Else
        text = text & " Thickness=" & NumberList(Array(memberValue))
    End If
    Err.Clear
    On Error GoTo 0
    GaugeState = text
End Function

Private Function ModifySheetGaugeOff(ByRef tried As String, ByVal label As String, ByVal kFactor As Double) As Boolean
    ' Round 23 (sheetmetal-kfactor-gauge-off): a gauge table, or the material's sheet-metal parameters, in force on the Sheet-Metal feature would keep the
    ' K-factor the table gives (0.5 read back on SolidWorks 2021 after every ModifyDefinition). The state is read and logged, then in ONE ModifyDefinition:
    ' SetUseGaugeTable(False), UseMaterialSheetMetalParameters False and the K-factor allowance object put back (the Help's
    ' ISheetMetalFeatureData.GetCustomBendAllowance / SetCustomBendAllowance; the KFactor and BendAllowanceType members are obsolete).
    Dim sheet As Object, sheetData As Object, allowance As Object, modified As Boolean, accessed As Boolean, text As String, answer As Long
    On Error GoTo Failed
    Set sheet = FindFeature("SheetMetal")
    Require sheet, "No Sheet-Metal feature"
    Set sheetData = sheet.GetDefinition()
    Require sheetData, "Sheet-Metal feature data unavailable"
    accessed = sheetData.AccessSelections(doc, Nothing)
    KNote label & ": AccessSelections returned " & CStr(accessed)
    If Not accessed Then Err.Raise 5, , "ISheetMetalFeatureData.AccessSelections failed"
    KNote "Sheet-Metal feature state: " & GaugeState(sheetData)
    On Error Resume Next
    answer = sheetData.SetUseGaugeTable(False, "")
    If Err.Number <> 0 Then
        text = label & ": SetUseGaugeTable(False) raised Err " & CStr(Err.Number) & " " & Err.Description
        NoteK tried, text
    Else
        text = label & ": SetUseGaugeTable(False) returned " & CStr(answer)
    End If
    KNote text
    Err.Clear
    sheetData.UseMaterialSheetMetalParameters = False
    If Err.Number <> 0 Then
        text = label & ": UseMaterialSheetMetalParameters=False raised Err " & CStr(Err.Number) & " " & Err.Description
        NoteK tried, text
    Else
        text = label & ": UseMaterialSheetMetalParameters=False returned"
    End If
    KNote text
    Err.Clear
    On Error GoTo Failed
    Set allowance = sheetData.GetCustomBendAllowance()
    Require allowance, "GetCustomBendAllowance returned nothing"
    allowance.Type = swBendAllowanceKFactor
    allowance.KFactor = kFactor
    KNote label & ": allowance object set to Type=" & CStr(allowance.Type) & " KFactor=" & NumberList(Array(allowance.KFactor))
    sheetData.SetCustomBendAllowance allowance
    modified = sheet.ModifyDefinition(sheetData, doc, Nothing)
    sheetData.ReleaseSelectionAccess
    KNote label & ": ModifyDefinition returned " & CStr(modified)
    ModifySheetGaugeOff = ReadSheetK(kFactor, text)
    KNote label & ": read back " & text
    NoteK tried, label & ": ModifyDefinition returned " & CStr(modified) & ", read back " & text
    Exit Function
Failed:
    text = label & " raised Err " & CStr(Err.Number) & " " & Err.Description
    Err.Clear
    On Error Resume Next
    sheetData.ReleaseSelectionAccess
    Err.Clear
    On Error GoTo 0
    NoteK tried, text
    KNote text
    ModifySheetGaugeOff = False
End Function

Private Function ModifyFlangeMembers(ByRef tried As String, ByVal label As String, ByVal kFactor As Double) As Boolean
    ' Round 23 (baseflange-kfactor-members-modify): the base flange's own K-factor members of the releases before 2022 (IBaseFlangeFeatureData
    ' OverrideKFactor and KFactor, with its UseGaugeTable off), set on the built flange and put back with IFeature.ModifyDefinition.
    Dim flange As Object, baseFlangeData As Object, modified As Boolean, accessed As Boolean, text As String, putText As String
    On Error GoTo Failed
    Set flange = FindFeature("SMBaseFlange")
    Require flange, "No base flange feature"
    Set baseFlangeData = flange.GetDefinition()
    Require baseFlangeData, "Base flange feature data unavailable"
    accessed = baseFlangeData.AccessSelections(doc, Nothing)
    KNote label & ": AccessSelections returned " & CStr(accessed)
    If Not accessed Then Err.Raise 5, , "IBaseFlangeFeatureData.AccessSelections failed"
    On Error Resume Next
    baseFlangeData.UseGaugeTable = False
    If Err.Number <> 0 Then putText = putText & " UseGaugeTable refused (Err " & CStr(Err.Number) & " " & Err.Description & ")"
    Err.Clear
    baseFlangeData.OverrideKFactor = True
    If Err.Number <> 0 Then putText = putText & " OverrideKFactor refused (Err " & CStr(Err.Number) & " " & Err.Description & ")"
    Err.Clear
    baseFlangeData.KFactor = kFactor
    If Err.Number <> 0 Then putText = putText & " KFactor refused (Err " & CStr(Err.Number) & " " & Err.Description & ")"
    Err.Clear
    On Error GoTo Failed
    If Len(putText) = 0 Then putText = "accepted"
    KNote label & ": members " & Trim$(putText)
    modified = flange.ModifyDefinition(baseFlangeData, doc, Nothing)
    baseFlangeData.ReleaseSelectionAccess
    KNote label & ": ModifyDefinition returned " & CStr(modified)
    ModifyFlangeMembers = ReadSheetK(kFactor, text)
    KNote label & ": read back " & text
    NoteK tried, label & ": members " & Trim$(putText) & ", ModifyDefinition returned " & CStr(modified) & ", read back " & text
    Exit Function
Failed:
    text = label & " raised Err " & CStr(Err.Number) & " " & Err.Description
    Err.Clear
    On Error Resume Next
    baseFlangeData.ReleaseSelectionAccess
    Err.Clear
    On Error GoTo 0
    NoteK tried, text
    KNote text
    ModifyFlangeMembers = False
End Function

Private Sub SetSheetKFactor(ByVal kFactor As Double, ByVal what As String)
    ' The base flange was built without a K-factor of its own (no allowance object passed, or no Initialize on SolidWorks 2021), so the Sheet-Metal
    ' feature holds the default 0.5. Revision 29 (field 2026.11.24.4): ModifyDefinition with BendAllowanceType and KFactor set on the Sheet-Metal
    ' feature data returned and changed nothing, and nothing was logged. Each try is logged with its returns and read back straight away: (0) those
    ' two members, (b) the ICustomBendAllowance from GetCustomBendAllowance set and put back with SetCustomBendAllowance
    ' (sheetmetal-kfactor-allowance-object), (c) the base flange feature's own definition (baseflange-kfactor-modify). When all fail the error says
    ' which were tried and what each read back.
    Dim tried As String, text As String
    If ReadSheetK(kFactor, text) Then
        KNote what & ": the Sheet-Metal feature reads " & text & ", wanted K-factor " & NumberList(Array(kFactor))
        Exit Sub
    End If
    KNote what & ": the Sheet-Metal feature reads " & text & ", wanted K-factor " & NumberList(Array(kFactor))
    If ModifySheetK(tried, "members of the Sheet-Metal data", kFactor, False) Then Exit Sub
    RecordMitigation "sheetmetal-kfactor-allowance-object", True, True
    If ModifySheetK(tried, "sheetmetal-kfactor-allowance-object", kFactor, True) Then
        fallbackSuccesses("sheetmetal-kfactor-allowance-object") = fallbackSuccesses("sheetmetal-kfactor-allowance-object") + 1
        Exit Sub
    End If
    RecordMitigation "baseflange-kfactor-modify", True, True
    If ModifyFlangeK(tried, "baseflange-kfactor-modify", kFactor) Then
        fallbackSuccesses("baseflange-kfactor-modify") = fallbackSuccesses("baseflange-kfactor-modify") + 1
        Exit Sub
    End If
    ' Round 23: the two steps for a revision before 30 (a revision of 30 or more runs the steps it ran before).
    If swMajor < BASEFLANGE_INITIALIZE_FROM Then
        RecordMitigation "sheetmetal-kfactor-gauge-off", True, True
        If ModifySheetGaugeOff(tried, "sheetmetal-kfactor-gauge-off", kFactor) Then
            fallbackSuccesses("sheetmetal-kfactor-gauge-off") = fallbackSuccesses("sheetmetal-kfactor-gauge-off") + 1
            KNote "sheetmetal-kfactor-gauge-off: the K-factor " & NumberList(Array(kFactor)) & " took with the gauge table off and UseMaterialSheetMetalParameters False; the part is saved with the gauge table off"
            Exit Sub
        End If
        RecordMitigation "baseflange-kfactor-members-modify", True, True
        If ModifyFlangeMembers(tried, "baseflange-kfactor-members-modify", kFactor) Then
            fallbackSuccesses("baseflange-kfactor-members-modify") = fallbackSuccesses("baseflange-kfactor-members-modify") + 1
            Exit Sub
        End If
    End If
    ' Round 23, kfactor-continue-diagnostic: the recipe is carried on so that one field run reports the next problem too (edge flanges, hems). The part
    ' is never saved and the row stays failed: AttemptDesign raises after the later features, and the handlers put this text in front of that outcome.
    RecordMitigation "kfactor-continue-diagnostic", True, True
    kFailure = "the K-factor " & NumberList(Array(kFactor)) & " did not take on the Sheet-Metal feature after the " & what & ": " & tried & " (" & callInputs & ")"
    KNote "kfactor-continue-diagnostic: " & kFailure & "; the recipe goes on to its later features and is not saved"
End Sub

Private Function KFactorOnData(ByVal baseData As Object, ByVal allowance As Object, ByVal kFactor As Double) As Boolean
    ' Rung (a), baseflange-kfactor-on-data: without Initialize the allowance has no way in, so it is put on the feature data itself if the object has a
    ' custom bend allowance member (each call under its own guard; both answers are logged).
    Dim readBack As Object, overrideOk As Boolean
    On Error Resume Next
    baseData.SetCustomBendAllowance allowance
    If Err.Number <> 0 Then
        KNote "IBaseFlangeFeatureData.SetCustomBendAllowance raised Err " & CStr(Err.Number) & " " & Err.Description
    Else
        KNote "IBaseFlangeFeatureData.SetCustomBendAllowance returned"
        KFactorOnData = True
    End If
    Err.Clear
    Set readBack = baseData.GetCustomBendAllowance()
    If Err.Number <> 0 Then
        KNote "IBaseFlangeFeatureData.GetCustomBendAllowance raised Err " & CStr(Err.Number) & " " & Err.Description
    ElseIf readBack Is Nothing Then
        KNote "IBaseFlangeFeatureData.GetCustomBendAllowance returned nothing"
    Else
        KNote "IBaseFlangeFeatureData.GetCustomBendAllowance returned Type=" & CStr(readBack.Type) & " KFactor=" & NumberList(Array(readBack.KFactor))
    End If
    Err.Clear
    ' Round 23: before 2022 the K-factor is a member of the base flange data itself (Help, 2017 member list: OverrideKFactor, KFactor);
    ' SetCustomBendAllowance is not in its member list at all (Err 438 is the Help's answer, not a binding fault).
    If swMajor < BASEFLANGE_INITIALIZE_FROM Then
        baseData.OverrideKFactor = True
        If Err.Number <> 0 Then
            KNote "IBaseFlangeFeatureData.OverrideKFactor raised Err " & CStr(Err.Number) & " " & Err.Description
            overrideOk = False
        Else
            KNote "IBaseFlangeFeatureData.OverrideKFactor returned"
            overrideOk = True
        End If
        Err.Clear
        baseData.KFactor = kFactor
        If Err.Number <> 0 Then
            KNote "IBaseFlangeFeatureData.KFactor raised Err " & CStr(Err.Number) & " " & Err.Description
        Else
            KNote "IBaseFlangeFeatureData.KFactor returned"
            If overrideOk Then KFactorOnData = True
        End If
    End If
    Err.Clear
    On Error GoTo 0
End Function

Private Function BaseFlangeByData(ByVal profileFeature As Object, ByVal thickness As Double, ByVal radius As Double, ByVal kFactor As Double, ByVal reverseSide As Boolean, ByVal reverseMember As String, ByVal baseInputs As String, ByRef failures As String, ByRef noInitialize As Boolean, ByRef onDataOk As Boolean) As Object
    ' Attempt 3: IBaseFlangeFeatureData. SolidWorks 2021 has no Initialize on it (Err 438): then the members are set directly and the caller
    ' sets the K-factor on the Sheet-Metal feature afterwards. Any error is logged and kept, and the answer is Nothing.
    Dim allowance As Object, baseData As Object, initError As String, errText As String
    On Error GoTo Failed
    Set allowance = PrepareBaseFlange(profileFeature, kFactor, True)
    callInputs = baseInputs & " feature data: Initialize(UseMaterial=False, OverrideAllowance=True, relief Rectangular ratio 0.5) UseGaugeTable=False"
    Set baseData = doc.FeatureManager.CreateDefinition(swFmBaseFlange)
    Require baseData, "CreateDefinition(swFmBaseFlange) returned nothing"
    On Error Resume Next
    baseData.Initialize False, True, allowance, False, swSheetMetalReliefRectangular, True, 0.5, 0#, 0#
    If Err.Number <> 0 Then
        initError = "Err " & CStr(Err.Number) & " " & Err.Description
        Err.Clear
    End If
    On Error GoTo Failed
    If Len(initError) > 0 Then
        noInitialize = True
        RecordMitigation "baseflange-featuredata-no-initialize", True, True
        NoteBaseFlangeAttempt failures, "IBaseFlangeFeatureData.Initialize raised " & initError
        callInputs = baseInputs & " feature data without Initialize: members set directly, default relief, K-factor set on the Sheet-Metal feature after CreateFeature"
    End If
    baseData.Thickness = thickness
    ' Round 7 (field, 34.4.0): ReverseThickness set before CreateFeature had no effect on the built side. The
    ' member named by the caller (ReverseThickness first, then ReverseDirection) is set after Initialize and Thickness.
    If reverseMember = "ReverseDirection" Then
        baseData.ReverseThickness = False
        baseData.ReverseDirection = reverseSide
    Else
        baseData.ReverseThickness = reverseSide
    End If
    baseData.BendRadius = radius
    baseData.UseGaugeTable = False
    If noInitialize Then
        RecordMitigation "baseflange-kfactor-on-data", True, True
        onDataOk = KFactorOnData(baseData, allowance, kFactor)
    End If
    callInputs = callInputs & " " & reverseMember & "=" & CStr(reverseSide) & " (read back: ReverseThickness=" & CStr(baseData.ReverseThickness) & " ReverseDirection=" & CStr(baseData.ReverseDirection) & ")"
    Set BaseFlangeByData = doc.FeatureManager.CreateFeature(baseData)
    If BaseFlangeByData Is Nothing Then NoteBaseFlangeAttempt failures, "CreateFeature(IBaseFlangeFeatureData) returned no feature: " & callInputs & SelectionSummary() & ProfileNote(profileFeature)
    Exit Function
Failed:
    errText = "Err " & CStr(Err.Number) & " " & Err.Description
    Err.Clear
    NoteBaseFlangeAttempt failures, "IBaseFlangeFeatureData route failed with " & errText & " (" & callInputs & ")" & ProfileNote(profileFeature)
    Set BaseFlangeByData = Nothing
End Function

Private Function BaseFlangeVerifiedForm(ByVal profileFeature As Object, ByVal thickness As Double, ByVal radius As Double, ByVal kFactor As Double, ByVal reverseSide As Boolean, ByVal baseInputs As String, ByRef failures As String, ByVal withAllowance As Boolean) As Object
    ' Round 23 (SolidWorks 2021): the form of the Help example and of the calls verified in the wild; see BaseFlangeFeature. The K-factor is read back at
    ' once and the K-factor rungs run only when it is wrong. An error in the call is noted and the ladder goes on (the feature-data route built the flange).
    Dim allowance As Object, rungName As String, errText As String, feature As Object
    rungName = IIf(withAllowance, "baseflange-insert-verified-form", "baseflange-insert-verified-form-no-allowance")
    RecordMitigation rungName, True, True
    callInputs = baseInputs & " verified form: ExtrudeDist1=0.01 ExtrudeDist2=0 DirToUse=1 PCBA=" & IIf(withAllowance, "K-factor allowance", "Nothing") & " UseDefaultRelief=False ReliefType=Tear ReliefWidth=0.0001 ReliefDepth=0.0001 ReliefRatio=0.5 UseReliefRatio=True Merge=False UseFeatScope=True UseAutoSelect=True"
    On Error GoTo Failed
    Set allowance = PrepareBaseFlange(profileFeature, kFactor, withAllowance)
    If withAllowance Then
        Set feature = doc.FeatureManager.InsertSheetMetalBaseFlange2(thickness, reverseSide, radius, 0.01, 0#, False, swEndCondBlind, swEndCondBlind, 1, allowance, False, swSheetMetalReliefTear, 0.0001, 0.0001, 0.5, True, False, True, True)
    Else
        Set feature = doc.FeatureManager.InsertSheetMetalBaseFlange2(thickness, reverseSide, radius, 0.01, 0#, False, swEndCondBlind, swEndCondBlind, 1, Nothing, False, swSheetMetalReliefTear, 0.0001, 0.0001, 0.5, True, False, True, True)
    End If
    On Error GoTo 0
    If feature Is Nothing Then
        NoteBaseFlangeAttempt failures, "InsertSheetMetalBaseFlange2 (" & rungName & ") returned no feature: " & callInputs & SelectionSummary() & ProfileNote(profileFeature)
    Else
        fallbackSuccesses(rungName) = fallbackSuccesses(rungName) + 1
        Set BaseFlangeVerifiedForm = feature
        SetSheetKFactor kFactor, rungName & " base flange"
    End If
    Exit Function
Failed:
    errText = "Err " & CStr(Err.Number) & " " & Err.Description
    Err.Clear
    On Error GoTo 0
    NoteBaseFlangeAttempt failures, "InsertSheetMetalBaseFlange2 (" & rungName & ") raised " & errText & " (" & callInputs & ")" & ProfileNote(profileFeature)
    Set BaseFlangeVerifiedForm = Nothing
End Function

Private Function BaseFlangeOlderMethod(ByVal profileFeature As Object, ByVal thickness As Double, ByVal radius As Double, ByVal kFactor As Double, ByVal reverseSide As Boolean, ByVal baseInputs As String, ByRef failures As String) As Object
    ' Round 23 (SolidWorks 2021): the older InsertSheetMetalBaseFlange, the first sixteen arguments of the 2 method. A public record of the SolidWorks API
    ' (CADapter, solidworks/docs/SHEET_METAL.md) says the 19-argument call did nothing there and this 16-argument one built the flange. It has never run
    ' on real SolidWorks here: an error in the call is noted and the ladder goes on.
    Dim allowance As Object, errText As String, feature As Object
    RecordMitigation "baseflange-insert-v1", True, True
    callInputs = baseInputs & " older method InsertSheetMetalBaseFlange (16 arguments), verified form: ExtrudeDist1=0.01 ExtrudeDist2=0 DirToUse=1 PCBA=K-factor allowance UseDefaultRelief=False ReliefType=Tear ReliefWidth=0.0001 ReliefDepth=0.0001 ReliefRatio=0.5 UseReliefRatio=True"
    On Error GoTo Failed
    Set allowance = PrepareBaseFlange(profileFeature, kFactor, True)
    Set feature = doc.FeatureManager.InsertSheetMetalBaseFlange(thickness, reverseSide, radius, 0.01, 0#, False, swEndCondBlind, swEndCondBlind, 1, allowance, False, swSheetMetalReliefTear, 0.0001, 0.0001, 0.5, True)
    On Error GoTo 0
    If feature Is Nothing Then
        NoteBaseFlangeAttempt failures, "InsertSheetMetalBaseFlange (baseflange-insert-v1) returned no feature: " & callInputs & SelectionSummary() & ProfileNote(profileFeature)
    Else
        fallbackSuccesses("baseflange-insert-v1") = fallbackSuccesses("baseflange-insert-v1") + 1
        Set BaseFlangeOlderMethod = feature
        SetSheetKFactor kFactor, "baseflange-insert-v1 base flange"
    End If
    Exit Function
Failed:
    errText = "Err " & CStr(Err.Number) & " " & Err.Description
    Err.Clear
    On Error GoTo 0
    NoteBaseFlangeAttempt failures, "InsertSheetMetalBaseFlange (baseflange-insert-v1) raised " & errText & " (" & callInputs & ")" & ProfileNote(profileFeature)
    Set BaseFlangeOlderMethod = Nothing
End Function

Private Function BaseFlangeBySelectId(ByVal profileFeature As Object, ByVal thickness As Double, ByVal radius As Double, ByVal kFactor As Double, ByVal reverseSide As Boolean, ByVal baseInputs As String, ByRef failures As String) As Object
    ' Attempt 4 (SolidWorks 2021): the profile sketch selected by name with SelectByID2 instead of IFeature.Select2, then the corrected call once more.
    Dim allowance As Object, errText As String
    On Error GoTo Failed
    Set allowance = PrepareBaseFlange(profileFeature, kFactor, True, True)
    callInputs = baseInputs & " SelectByID2 selection: corrected call"
    Set BaseFlangeBySelectId = doc.FeatureManager.InsertSheetMetalBaseFlange2(thickness, reverseSide, radius, 0.01, 0#, False, swEndCondBlind, swEndCondBlind, 1, allowance, True, swSheetMetalReliefRectangular, thickness * 0.5, thickness * 0.5, 0.5, True, True, False, False)
    If BaseFlangeBySelectId Is Nothing Then NoteBaseFlangeAttempt failures, "InsertSheetMetalBaseFlange2 (profile selected with SelectByID2) returned no feature: " & callInputs & SelectionSummary() & ProfileNote(profileFeature)
    Exit Function
Failed:
    errText = "Err " & CStr(Err.Number) & " " & Err.Description
    Err.Clear
    NoteBaseFlangeAttempt failures, "SelectByID2 route failed with " & errText & " (" & callInputs & ")" & ProfileNote(profileFeature)
    Set BaseFlangeBySelectId = Nothing
End Function

Private Function BaseFlangeFeature(ByVal profileFeature As Object, ByVal thickness As Double, ByVal radius As Double, ByVal kFactor As Double, ByVal reverseSide As Boolean, ByVal reverseMember As String) As Object
    ' Round 5. InsertSheetMetalBaseFlange2 returned no feature for every sheet-metal recipe on revision 34.4.0 (round 4), and on revision 29
    ' (SolidWorks 2021, field 2026.11.24.3, where IBaseFlangeFeatureData also has no Initialize: Err 438). Four attempts, each failure kept and
    ' logged as it happens: the corrected call, the API Help example's argument shape, the IBaseFlangeFeatureData route
    ' (CreateDefinition(swFmBaseFlange), without Initialize if that raises), and the corrected call with the profile selected by SelectByID2.
    ' InsertSheetMetalBaseFlange (the older, non-2 method; round 23: its sixteen arguments are the first sixteen of the 2 method, from the Help) is tried
    ' on revisions before 30 only.
    Dim allowance As Object, feature As Object, failures As String, baseInputs As String, noInitialize As Boolean, onDataOk As Boolean, kText As String, ways As String
    baseRoute = ""
    baseInputs = "Thickness(m)=" & NumberList(Array(thickness)) & " ThickenDir=" & CStr(reverseSide) & " Radius(m)=" & NumberList(Array(radius)) & " KFactor=" & NumberList(Array(kFactor))
    Set allowance = PrepareBaseFlange(profileFeature, kFactor, True)
    callInputs = baseInputs & " first call: EndCondition1=Blind DirToUse=1 UseDefaultRelief=True UseFeatScope=False UseAutoSelect=False"
    Set feature = doc.FeatureManager.InsertSheetMetalBaseFlange2(thickness, reverseSide, radius, 0.01, 0#, False, swEndCondBlind, swEndCondBlind, 1, allowance, True, swSheetMetalReliefRectangular, thickness * 0.5, thickness * 0.5, 0.5, True, True, False, False)
    If Not feature Is Nothing Then
        baseRoute = "insert"
        Set BaseFlangeFeature = feature
        Exit Function
    End If
    NoteBaseFlangeAttempt failures, "InsertSheetMetalBaseFlange2 (corrected call) returned no feature: " & callInputs & SelectionSummary() & ProfileNote(profileFeature)
    ways = "four"
    If swMajor < BASEFLANGE_INITIALIZE_FROM Then
        ways = "seven"
        ' Round 23. SolidWorks 2021 (revision 29): the corrected call and the doc-example shape both returned Nothing. Every call of this method that is
        ' known to build (the Help's "Insert Sheet Metal Base Flange" example, 2016 and later, and calls verified in the wild) has the opposite flags:
        ' UseDefaultRelief False with explicit relief values (type Tear, 0.0001 and 0.0001, ratio 0.5), Merge False, UseFeatScope True and UseAutoSelect
        ' True, DirToUse 1, ExtrudeDist1 0.02 and ExtrudeDist2 0.01. The Help example passes a real ICustomBendAllowance as PCBA, so a K-factor allowance
        ' goes in first (baseflange-insert-verified-form); then PCBA Nothing, the K-factor set on the Sheet-Metal feature afterwards
        ' (baseflange-insert-verified-form-no-allowance).
        Set feature = BaseFlangeVerifiedForm(profileFeature, thickness, radius, kFactor, reverseSide, baseInputs, failures, True)
        If feature Is Nothing Then Set feature = BaseFlangeVerifiedForm(profileFeature, thickness, radius, kFactor, reverseSide, baseInputs, failures, False)
        If feature Is Nothing Then Set feature = BaseFlangeOlderMethod(profileFeature, thickness, radius, kFactor, reverseSide, baseInputs, failures)
        If Not feature Is Nothing Then
            baseRoute = "insert"
            Set BaseFlangeFeature = feature
            Exit Function
        End If
    End If
    ' Attempt 2: the API Help "Create Sheet Metal Base Flange" example's shape
    ' (default bend allowance, default relief, ratio 0.5, DirToUse 0). The Help
    ' pages were script-rendered and not retrievable; this shape is reconstructed.
    RecordMitigation "baseflange-doc-example", True, True
    PrepareBaseFlange profileFeature, kFactor, False
    callInputs = baseInputs & " doc-example shape: PCBA=Nothing DirToUse=0 UseDefaultRelief=True"
    Set feature = doc.FeatureManager.InsertSheetMetalBaseFlange2(thickness, reverseSide, radius, 0.01, 0#, False, swEndCondBlind, swEndCondBlind, 0, Nothing, True, swSheetMetalReliefRectangular, 0#, 0#, 0.5, False, True, False, False)
    If Not feature Is Nothing Then
        fallbackSuccesses("baseflange-doc-example") = fallbackSuccesses("baseflange-doc-example") + 1
        SetSheetKFactor kFactor, "doc-example base flange"
        baseRoute = "insert"
        Set BaseFlangeFeature = feature
        Exit Function
    End If
    NoteBaseFlangeAttempt failures, "InsertSheetMetalBaseFlange2 (doc-example shape) returned no feature: " & callInputs & SelectionSummary() & ProfileNote(profileFeature)
    ' Attempt 3: the feature-data route InsertSheetMetalBaseFlange2 is superseded by.
    RecordMitigation "baseflange-featuredata", True, True
    Set feature = BaseFlangeByData(profileFeature, thickness, radius, kFactor, reverseSide, reverseMember, baseInputs, failures, noInitialize, onDataOk)
    If Not feature Is Nothing Then
        fallbackSuccesses("baseflange-featuredata") = fallbackSuccesses("baseflange-featuredata") + 1
        If noInitialize Then
            If ReadSheetK(kFactor, kText) Then
                If Abs(kFactor - 0.5) <= 0.000000001 Then
                    ' The default is 0.5: the read-back proves nothing about the allowance put on the data.
                    KNote "base flange built without Initialize: the K-factor " & NumberList(Array(kFactor)) & " reads right but is unverified (k equals the default 0.5)"
                ElseIf onDataOk Then
                    fallbackSuccesses("baseflange-kfactor-on-data") = fallbackSuccesses("baseflange-kfactor-on-data") + 1
                    KNote "base flange built without Initialize: the K-factor " & NumberList(Array(kFactor)) & " was taken from the allowance put on the feature data"
                Else
                    KNote "base flange built without Initialize: the K-factor " & NumberList(Array(kFactor)) & " reads right although SetCustomBendAllowance on the data did not return"
                End If
            Else
                SetSheetKFactor kFactor, "base flange built without Initialize"
            End If
            fallbackSuccesses("baseflange-featuredata-no-initialize") = fallbackSuccesses("baseflange-featuredata-no-initialize") + 1
        End If
        baseRoute = "featuredata"
        Set BaseFlangeFeature = feature
        Exit Function
    End If
    ' Attempt 4: the profile sketch selected with SelectByID2.
    RecordMitigation "baseflange-selectbyid", True, True
    Set feature = BaseFlangeBySelectId(profileFeature, thickness, radius, kFactor, reverseSide, baseInputs, failures)
    If Not feature Is Nothing Then
        fallbackSuccesses("baseflange-selectbyid") = fallbackSuccesses("baseflange-selectbyid") + 1
        baseRoute = "insert"
        Set BaseFlangeFeature = feature
        Exit Function
    End If
    Err.Raise 5, , "Base flange failed " & ways & " ways: " & failures
End Function

Private Sub FlipBuiltBaseFlange(ByVal member As String, ByRef tried As String)
    ' IFeature.GetDefinition -> IBaseFlangeFeatureData.AccessSelections, toggle the member, IFeature.ModifyDefinition.
    Dim flange As Object, baseFlangeData As Object, before As Boolean, modified As Boolean
    Set flange = FindFeature("SMBaseFlange")
    Require flange, "No base-flange feature to modify"
    Set baseFlangeData = flange.GetDefinition()
    Require baseFlangeData, "Base flange feature data unavailable"
    If Not baseFlangeData.AccessSelections(doc, Nothing) Then Err.Raise 5, , "IBaseFlangeFeatureData.AccessSelections failed"
    If member = "ReverseDirection" Then
        before = baseFlangeData.ReverseDirection
        baseFlangeData.ReverseDirection = Not before
    Else
        before = baseFlangeData.ReverseThickness
        baseFlangeData.ReverseThickness = Not before
    End If
    modified = flange.ModifyDefinition(baseFlangeData, doc, Nothing)
    baseFlangeData.ReleaseSelectionAccess
    tried = tried & member & " " & CStr(before) & " -> " & CStr(Not before) & ", ModifyDefinition returned " & CStr(modified) & "; "
    If Not modified Then Err.Raise 5, , "ModifyDefinition could not toggle " & member & " on the base flange (" & tried & ")"
End Sub

Private Function BaseFlangeSide(ByVal axisIndex As Long, ByVal side As Long, ByVal origin As Double, ByVal depth As Double, ByRef near As Double, ByRef far As Double) As String
    ' "ok", "wrong" (the thickness is on the other side of the sketch) or "other", with the measured extent in mm.
    near = MeasuredExtreme(axisIndex, -side)
    far = MeasuredExtreme(axisIndex, side)
    If Abs(near - origin) <= 0.001 And Abs(far - (origin + side * depth)) <= 0.001 Then
        BaseFlangeSide = "ok"
    ElseIf Abs(far - origin) <= 0.001 And Abs(near - (origin - side * depth)) <= 0.001 Then
        BaseFlangeSide = "wrong"
    Else
        BaseFlangeSide = "other"
    End If
End Function

Private Sub BaseFlangeRefuse(ByVal near As Double, ByVal far As Double, ByVal origin As Double)
    Err.Raise 5, , "Base flange thickness is not on the requested side of its sketch: extent " & NumberList(Array(near, far)) & " mm, sketch plane at " & NumberList(Array(origin)) & " mm (" & callInputs & ")"
End Sub

Private Sub BaseFlangeUndo()
    doc.EditUndo2 1
    If Not FindFeature("SheetMetal") Is Nothing Then Err.Raise 5, , "EditUndo2 did not remove the base flange built on the wrong side (" & callInputs & ")"
End Sub

Private Function BaseFlange(ByVal thickness As Double, ByVal radius As Double, ByVal kFactor As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal planeOffset As Double) As Object
    ' thickness, radius and planeOffset in meters. Thickness must lie on the requested side of the sketch plane;
    ' a wrong side is undone and rebuilt: ThickenDir reversed, then (feature-data route) ReverseDirection, then
    ' the built feature is flipped with ModifyDefinition. Never accepts the wrong side.
    Dim profileFeature As Object, feature As Object, tried As String, member As Variant
    Dim near As Double, far As Double, origin As Double, depth As Double, verdict As String
    Set profileFeature = lastFeature
    Require profileFeature, "Base flange profileFeature sketch missing"
    origin = planeOffset * 1000#
    depth = thickness * 1000#
    ' Step 0: the recipe's side.
    Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, False, "ReverseThickness")
    verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
    If verdict = "other" Then BaseFlangeRefuse near, far, origin
    If verdict = "wrong" Then
        ' Step 1: undo and rebuild with the reverse flag.
        RecordMitigation "baseflange-thicken-reverse", True, True
        BaseFlangeUndo
        Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, True, "ReverseThickness")
        verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
        If verdict = "ok" Then
            fallbackSuccesses("baseflange-thicken-reverse") = fallbackSuccesses("baseflange-thicken-reverse") + 1
        ElseIf verdict = "other" Or (baseRoute <> "featuredata" And swMajor >= BASEFLANGE_INITIALIZE_FROM) Then
            BaseFlangeRefuse near, far, origin
        Else
            If baseRoute = "featuredata" Then
                ' Step 2: the other reverse member, IBaseFlangeFeatureData.ReverseDirection.
                RecordMitigation "baseflange-reverse-direction", True, True
                BaseFlangeUndo
                Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, True, "ReverseDirection")
                verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
                If verdict = "ok" Then
                    fallbackSuccesses("baseflange-reverse-direction") = fallbackSuccesses("baseflange-reverse-direction") + 1
                ElseIf verdict = "other" Then
                    BaseFlangeRefuse near, far, origin
                End If
            End If
            ' Round 23, revisions before 30 only (a revision of 30 or more refuses as before): the insert route has no ReverseDirection step (it is
            ' a feature-data member), but a flange built by the insert call is an IBaseFlangeFeatureData too, so it goes straight to step 3.
            If verdict = "wrong" Then
                ' Step 3: build it as the recipe says, then flip the BUILT feature with ModifyDefinition.
                RecordMitigation "baseflange-modify-reverse", True, True
                BaseFlangeUndo
                Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, False, "ReverseThickness")
                verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
                For Each member In Array("ReverseThickness", "ReverseDirection")
                    If verdict = "ok" Then Exit For
                    If verdict = "other" Then BaseFlangeRefuse near, far, origin
                    FlipBuiltBaseFlange CStr(member), tried
                    verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
                    tried = tried & CStr(member) & " -> extent " & NumberList(Array(near, far)) & " mm; "
                    If verdict = "wrong" And CStr(member) = "ReverseThickness" Then
                        FlipBuiltBaseFlange CStr(member), tried
                        verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
                    End If
                Next member
                If verdict <> "ok" Then Err.Raise 5, , "Base flange thickness stays on the wrong side of its sketch after the reverse flag before CreateFeature, ReverseDirection and a ModifyDefinition toggle of each (" & callInputs & "; " & tried & ")"
                fallbackSuccesses("baseflange-modify-reverse") = fallbackSuccesses("baseflange-modify-reverse") + 1
            End If
        End If
    End If
    AppendLog currentFolder, currentIdentity, "option", 0, 0, "base flange: corner_relief and corner_gap have no Sheet-Metal setting in SolidWorks; they belong to Corner Relief features and a flat base flange has no corners"
    Set BaseFlange = feature
End Function

Private Function FlangeProfile(ByVal edge As Object, ByVal angle As Double, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal spanStart As Variant, ByVal spanEnd As Variant) As Object
    ' Lengths in meters, angle in radians. spanStart/spanEnd are model points of
    ' a part-width flange, or Empty for the whole edge.
    Dim sketchFeature As Object, profileSketch As Object, matrix As Variant, segments As Variant, profileLine As SldWorks.SketchLine
    Dim startPoint As Object, endPoint As Object, pa As Variant, pb As Variant, offsets As Variant
    Dim corners(4, 1) As Double, count As Long, i As Long, segment As Object
    callInputs = "DAngle(rad)=" & NumberList(Array(angle)) & " FlipDir=False"
    Set sketchFeature = doc.InsertSketchForEdgeFlange(edge, angle, False)
    Require sketchFeature, "InsertSketchForEdgeFlange returned no sketch: " & callInputs
    doc.ClearSelection2 True
    If Not sketchFeature.Select2(False, 0) Then Err.Raise 5, , "Edge flange sketch selection failed"
    doc.EditSketch
    Set profileSketch = doc.SketchManager.ActiveSketch
    Require profileSketch, "Edge flange profileSketch sketch is not active"
    matrix = TransformValues(profileSketch.ModelToSketchTransform)
    If Not MatrixUsable(matrix) Then Err.Raise 5, , "Edge flange profileSketch sketch: ModelToSketchTransform matrix unusable"
    If IsArray(spanStart) Then
        pa = MatrixPoint(matrix, spanStart(0), spanStart(1), spanStart(2))
        pb = MatrixPoint(matrix, spanEnd(0), spanEnd(1), spanEnd(2))
        count = 5
    Else
        ' The API Help's edge-flange example: convert the edge, then draw the other sides.
        doc.ClearSelection2 True
        Pick edge, False, 0
        If Not doc.SketchManager.SketchUseEdge3(False, False) Then Err.Raise 5, , "SketchUseEdge3 did not convert the flange edge"
        segments = profileSketch.GetSketchSegments()
        If Not IsArray(segments) Then Err.Raise 5, , "Converted flange edge missing from the profileSketch sketch"
        Set profileLine = segments(LBound(segments))
        Set startPoint = profileLine.GetStartPoint2()
        Set endPoint = profileLine.GetEndPoint2()
        Require startPoint, "Converted flange edge has no start point"
        Require endPoint, "Converted flange edge has no end point"
        pa = Array(startPoint.X, startPoint.Y, 0#)
        pb = Array(endPoint.X, endPoint.Y, 0#)
        count = 4
    End If
    offsets = ProfileOffset(matrix, pa, pb, height, axisIndex, side)
    corners(0, 0) = pa(0): corners(0, 1) = pa(1)
    corners(1, 0) = pa(0) + offsets(0): corners(1, 1) = pa(1) + offsets(1)
    corners(2, 0) = pb(0) + offsets(0): corners(2, 1) = pb(1) + offsets(1)
    corners(3, 0) = pb(0): corners(3, 1) = pb(1)
    corners(4, 0) = pa(0): corners(4, 1) = pa(1)
    For i = 0 To count - 2
        callInputs = "coordinates(m)=" & NumberList(Array(corners(i, 0), corners(i, 1), corners(i + 1, 0), corners(i + 1, 1)))
        BeginEntity
        Set segment = doc.SketchManager.CreateLine(corners(i, 0), corners(i, 1), 0#, corners(i + 1, 0), corners(i + 1, 1), 0#)
        EndEntity
        Require segment, "Edge flange profileSketch line failed"
    Next i
    doc.ClearSelection2 True
    doc.SketchManager.InsertSketch True
    Set FlangeProfile = profileSketch
End Function

Private Function EdgeFlange(ByVal edge As Object, ByVal angle As Double, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal spanStart As Variant, ByVal spanEnd As Variant, ByVal dimType As Long, ByVal positionType As Long, ByVal radius As Double, ByVal reliefMode As Long, ByVal reliefType As Long, ByVal reliefWidth As Double, ByVal reliefDepth As Double, ByVal kFactor As Double) As Object
    Set flangeEdges(0) = edge
    Set flangeSketches(0) = FlangeProfile(edge, angle, height, axisIndex, side, spanStart, spanEnd)
    Set EdgeFlange = FlangeFeature(1, angle, height, dimType, positionType, radius, reliefMode, reliefType, reliefWidth, reliefDepth, -1#, kFactor)
End Function

Private Sub EdgeNote(ByVal text As String)
    ' One edge-flange step, written to the log at once (revision 29: CreateFeature answered Nothing and the data setup was not in the log).
    AppendLog currentFolder, currentIdentity, "edge flange", 0, 0, text
End Sub

Private Sub FlangeNoteErr(ByRef notes As String, ByVal what As String)
    ' A member put that raised (an Err 438, a refusal): kept in notes and logged; the error is cleared and the setup carries on.
    If Err.Number <> 0 Then
        If Len(notes) > 0 Then notes = notes & "; "
        notes = notes & what & " raised Err " & CStr(Err.Number) & " " & Err.Description
        EdgeNote what & " raised Err " & CStr(Err.Number) & " " & Err.Description
        Err.Clear
    End If
End Sub

Private Sub FlangeRadiusSteps(ByVal flangeData As Object, ByVal radius As Double, ByRef notes As String)
    On Error Resume Next
    flangeData.UseDefaultBendRadius = (radius <= 0#)
    FlangeNoteErr notes, "IEdgeFlangeFeatureData.UseDefaultBendRadius"
    If radius > 0# Then
        flangeData.BendRadius = radius
        FlangeNoteErr notes, "IEdgeFlangeFeatureData.BendRadius"
    End If
End Sub

Private Sub FlangeSizeSteps(ByVal flangeData As Object, ByVal angle As Double, ByVal height As Double, ByVal dimType As Long, ByVal positionType As Long, ByRef notes As String)
    On Error Resume Next
    flangeData.BendAngle = angle
    FlangeNoteErr notes, "IEdgeFlangeFeatureData.BendAngle"
    flangeData.OffsetType = swFlangeOffsetBlind
    FlangeNoteErr notes, "IEdgeFlangeFeatureData.OffsetType"
    flangeData.OffsetDistance = height
    FlangeNoteErr notes, "IEdgeFlangeFeatureData.OffsetDistance"
    flangeData.OffsetDimType = dimType
    FlangeNoteErr notes, "IEdgeFlangeFeatureData.OffsetDimType"
    flangeData.PositionType = positionType
    FlangeNoteErr notes, "IEdgeFlangeFeatureData.PositionType"
    flangeData.UsePositionOffset = False
    FlangeNoteErr notes, "IEdgeFlangeFeatureData.UsePositionOffset"
End Sub

Private Sub FlangeAllowanceSteps(ByVal flangeData As Object, ByVal kFactor As Double, ByVal exampleOrder As Boolean, ByRef notes As String)
    ' S02j: the flange's own K-factor (ICustomBendAllowance, SetCustomBendAllowance: both in the 25.5.0 interop, SolidWorks 2017+). The example order
    ' fetches the allowance from the data with GetCustomBendAllowance, the first order makes it with CreateCustomBendAllowance.
    Dim flangeAllowance As Object
    On Error Resume Next
    flangeData.UseDefaultBendAllowance = (kFactor <= 0#)
    FlangeNoteErr notes, "IEdgeFlangeFeatureData.UseDefaultBendAllowance"
    If kFactor > 0# Then
        If exampleOrder Then
            Set flangeAllowance = flangeData.GetCustomBendAllowance()
        Else
            Set flangeAllowance = doc.FeatureManager.CreateCustomBendAllowance()
        End If
        If Err.Number = 0 And flangeAllowance Is Nothing Then Err.Raise 5, , "no allowance object"
        If Err.Number = 0 Then
            flangeAllowance.Type = swBendAllowanceKFactor
            flangeAllowance.KFactor = kFactor
            flangeData.SetCustomBendAllowance flangeAllowance
        End If
        FlangeNoteErr notes, "the flange allowance"
    End If
End Sub

Private Sub FlangeReliefSteps(ByVal flangeData As Object, ByVal reliefMode As Long, ByVal reliefType As Long, ByVal reliefWidth As Double, ByVal reliefDepth As Double, ByRef notes As String)
    On Error Resume Next
    flangeData.UseDefaultBendRelief = (reliefMode = 0)
    FlangeNoteErr notes, "IEdgeFlangeFeatureData.UseDefaultBendRelief"
    If reliefMode <> 0 Then
        flangeData.AutoReliefType = reliefType
        FlangeNoteErr notes, "IEdgeFlangeFeatureData.AutoReliefType"
        flangeData.UseReliefRatio = (reliefMode = 1)
        FlangeNoteErr notes, "IEdgeFlangeFeatureData.UseReliefRatio"
        If reliefMode = 1 Then
            flangeData.ReliefRatio = 0.5
            FlangeNoteErr notes, "IEdgeFlangeFeatureData.ReliefRatio"
        Else
            flangeData.ReliefWidth = reliefWidth
            FlangeNoteErr notes, "IEdgeFlangeFeatureData.ReliefWidth"
            flangeData.ReliefDepth = reliefDepth
            FlangeNoteErr notes, "IEdgeFlangeFeatureData.ReliefDepth"
        End If
    End If
End Sub

Private Sub FlangeGapStep(ByVal flangeData As Object, ByVal cornerGap As Double, ByRef notes As String)
    On Error Resume Next
    If cornerGap >= 0# Then flangeData.GapDistance = cornerGap
    FlangeNoteErr notes, "IEdgeFlangeFeatureData.GapDistance"
End Sub

Private Function BuildFlangeData(ByVal count As Long, ByVal angle As Double, ByVal height As Double, ByVal dimType As Long, ByVal positionType As Long, ByVal radius As Double, ByVal reliefMode As Long, ByVal reliefType As Long, ByVal reliefWidth As Double, ByVal reliefDepth As Double, ByVal cornerGap As Double, ByVal kFactor As Double, ByVal exampleOrder As Boolean, ByRef notes As String) As Object
    ' IEdgeFlangeFeatureData for the edge flange: CreateDefinition, AddEdges and the members, each put under its own guard whose failure is logged and
    ' returned in notes, and its answer read back. There is no Initialize on this interface: the members are set directly. exampleOrder puts them in the
    ' order of the API Help "Create Edge Flange" example (the radius first, the flange's own allowance fetched from the data with
    ' GetCustomBendAllowance); the other order is the builder's first one. count edges are in flangeEdges/flangeSketches (typed Object arrays: the API
    ' wants dispatch arrays). cornerGap >= 0 sets IEdgeFlangeFeatureData.GapDistance (several edges).
    Dim edges() As Object, sketches() As Object, edgeList As Variant, sketchList As Variant, i As Long
    Dim result As Long, flangeData As Object
    notes = ""
    ReDim edges(count - 1)
    ReDim sketches(count - 1)
    For i = 0 To count - 1
        Set edges(i) = flangeEdges(i)
        Set sketches(i) = flangeSketches(i)
    Next i
    Set flangeData = doc.FeatureManager.CreateDefinition(swFmEdgeFlange)
    Require flangeData, "CreateDefinition(swFmEdgeFlange) returned nothing"
    edgeList = edges
    sketchList = sketches
    result = flangeData.AddEdges(edgeList, sketchList)
    EdgeNote "IEdgeFlangeFeatureData.AddEdges returned " & CStr(result) & " for " & CStr(count) & " edge(s)"
    If result <> 0 Then Err.Raise 5, , "IEdgeFlangeFeatureData.AddEdges returned swEdgeFlangeError_e " & CStr(result)
    If exampleOrder Then
        FlangeRadiusSteps flangeData, radius, notes
        FlangeGapStep flangeData, cornerGap, notes
        FlangeSizeSteps flangeData, angle, height, dimType, positionType, notes
        FlangeAllowanceSteps flangeData, kFactor, True, notes
        FlangeReliefSteps flangeData, reliefMode, reliefType, reliefWidth, reliefDepth, notes
    Else
        FlangeSizeSteps flangeData, angle, height, dimType, positionType, notes
        FlangeAllowanceSteps flangeData, kFactor, False, notes
        FlangeRadiusSteps flangeData, radius, notes
        FlangeReliefSteps flangeData, reliefMode, reliefType, reliefWidth, reliefDepth, notes
        FlangeGapStep flangeData, cornerGap, notes
    End If
    Set BuildFlangeData = flangeData
End Function

Private Sub FlangeRefused(ByRef failures As String, ByVal label As String, ByVal inputs As String, ByVal notes As String)
    ' One failed edge flange attempt: kept for the final error and written to the log at once.
    Dim text As String
    text = label & " returned no feature: " & inputs & IIf(Len(notes) > 0, " (" & notes & ")", "") & SelectionSummary()
    If Len(failures) > 0 Then failures = failures & "; "
    failures = failures & text
    EdgeNote "attempt failed: " & text
End Sub

Private Function FlangeFeature(ByVal count As Long, ByVal angle As Double, ByVal height As Double, ByVal dimType As Long, ByVal positionType As Long, ByVal radius As Double, ByVal reliefMode As Long, ByVal reliefType As Long, ByVal reliefWidth As Double, ByVal reliefDepth As Double, ByVal cornerGap As Double, ByVal kFactor As Double) As Object
    ' count edges in flangeEdges/flangeSketches (typed Object arrays: the API wants
    ' dispatch arrays). cornerGap >= 0 sets IEdgeFlangeFeatureData.GapDistance (several edges). Revision 29 (SolidWorks 2021, field 2026.11.24.4):
    ' CreateFeature answered Nothing for every edge flange and the data setup was not in the log. Now every member put is guarded and logged, and the
    ' flange is tried three ways, each failure logged as it happens: the data as built, the data again with the members set directly in the API Help
    ' example's order after a rebuild (edgeflange-featuredata-no-initialize: IEdgeFlangeFeatureData has no Initialize), and the older
    ' IFeatureManager.InsertSheetMetalEdgeFlange2 (edgeflange-legacy-insert; its argument list is from SolidWorks API Help, help.solidworks.com,
    ' "InsertSheetMetalEdgeFlange2 Method (IFeatureManager)", obsolete since it was superseded by CreateDefinition and CreateFeature, available since 2007).
    Dim feature As Object, flangeData As Object, notes As String, failures As String, inputs As String, options As Long, flangeAllowance As Object
    Dim edges() As Object, sketches() As Object, edgeList As Variant, sketchList As Variant, i As Long
    inputs = "OffsetDistance(m)=" & NumberList(Array(height)) & " BendAngle(rad)=" & NumberList(Array(angle)) & " OffsetDimType=" & CStr(dimType) & " PositionType=" & CStr(positionType) & " radius(m)=" & NumberList(Array(radius)) & " k_factor=" & NumberList(Array(kFactor)) & " relief=" & NumberList(Array(reliefMode, reliefType, reliefWidth, reliefDepth)) & " edges=" & CStr(count) & IIf(cornerGap >= 0#, " GapDistance(m)=" & NumberList(Array(cornerGap)) & " flange=" & probeCandidate, "")
    callInputs = inputs
    Set flangeData = BuildFlangeData(count, angle, height, dimType, positionType, radius, reliefMode, reliefType, reliefWidth, reliefDepth, cornerGap, kFactor, False, notes)
    doc.ClearSelection2 True
    Set feature = doc.FeatureManager.CreateFeature(flangeData)
    If feature Is Nothing Then
        FlangeRefused failures, "CreateFeature(edge flange)", inputs, notes
        RecordMitigation "edgeflange-featuredata-no-initialize", True, True
        EdgeNote "EditRebuild3 returned " & CStr(doc.EditRebuild3()) & " before the second try"
        Set flangeData = BuildFlangeData(count, angle, height, dimType, positionType, radius, reliefMode, reliefType, reliefWidth, reliefDepth, cornerGap, kFactor, True, notes)
        doc.ClearSelection2 True
        Set feature = doc.FeatureManager.CreateFeature(flangeData)
        If feature Is Nothing Then
            FlangeRefused failures, "CreateFeature(edge flange, members set directly in the API Help example order)", inputs, notes
            RecordMitigation "edgeflange-legacy-insert", True, True
            If count > 1 Then
                failures = failures & "; InsertSheetMetalEdgeFlange2 not tried: it has no corner gap or corner relief for several edges"
                EdgeNote "attempt skipped: InsertSheetMetalEdgeFlange2 not tried: it has no corner gap or corner relief for several edges"
            Else
                ' swInsertEdgeFlangeOptions_e is a bitmask: UseDefaultRadius 0x1, UseReliefRatio 0x40, UseDefaultRelief 0x80.
                If radius <= 0# Then options = options + 1
                If reliefMode = 0 Then options = options + 128
                If reliefMode = 1 Then options = options + 64
                If kFactor > 0# Then
                    Set flangeAllowance = doc.FeatureManager.CreateCustomBendAllowance()
                    Require flangeAllowance, "CreateCustomBendAllowance returned nothing"
                    flangeAllowance.Type = swBendAllowanceKFactor
                    flangeAllowance.KFactor = kFactor
                End If
                ReDim edges(count - 1)
                ReDim sketches(count - 1)
                For i = 0 To count - 1
                    Set edges(i) = flangeEdges(i)
                    Set sketches(i) = flangeSketches(i)
                Next i
                edgeList = edges
                sketchList = sketches
                doc.ClearSelection2 True
                inputs = inputs & " InsertSheetMetalEdgeFlange2 options=" & CStr(options) & " radius(m)=" & NumberList(Array(radius)) & " ratio=0.5 width(m)=" & NumberList(Array(reliefWidth)) & " depth(m)=" & NumberList(Array(reliefDepth))
                Set feature = doc.FeatureManager.InsertSheetMetalEdgeFlange2((edgeList), (sketchList), options, angle, radius, positionType, height, reliefType, 0.5, reliefWidth, reliefDepth, dimType, flangeAllowance)
                If feature Is Nothing Then
                    FlangeRefused failures, "InsertSheetMetalEdgeFlange2", inputs, ""
                Else
                    fallbackSuccesses("edgeflange-legacy-insert") = fallbackSuccesses("edgeflange-legacy-insert") + 1
                End If
            End If
        Else
            fallbackSuccesses("edgeflange-featuredata-no-initialize") = fallbackSuccesses("edgeflange-featuredata-no-initialize") + 1
        End If
    End If
    If feature Is Nothing Then
        callInputs = inputs
        Err.Raise 5, , "CreateFeature(edge flange) returned no feature: " & inputs & "; " & failures
    End If
    If feature.GetTypeName2() <> "EdgeFlange" Then Err.Raise 5, , "CreateFeature(edge flange) returned a " & feature.GetTypeName2() & " feature"
    If radius > 0# Or kFactor > 0# Then FlangeBendReadBack feature, radius, kFactor
    If dimType <> swFlangeDimTypeOuterVirtualSharp Or positionType <> swFlangePositionTypeMaterialInside Then
        AppendLog currentFolder, currentIdentity, "option", 0, 0, "flange option chosen: length to the " & IIf(dimType = swFlangeDimTypeInnerVirtualSharp, "inner", "outer") & " virtual sharp, position material " & IIf(positionType = swFlangePositionTypeMaterialOutside, "outside", "inside")
    End If
    Set FlangeFeature = feature
End Function

Private Sub FlangeBendReadBack(ByVal feature As Object, ByVal radius As Double, ByVal kFactor As Double)
    ' S02j: IFeature.GetDefinition on the built flange; its own bend radius and K-factor must have stuck.
    Dim readData As Object, readAllowance As Object, readText As String, readFailures As String, readK As Double
    Set readData = feature.GetDefinition()
    Require readData, "Edge flange feature data unavailable for the bend read-back"
    readText = "edge flange bend read-back: UseDefaultBendRadius=" & CStr(readData.UseDefaultBendRadius) & " BendRadius(mm)=" & NumberList(Array(readData.BendRadius * 1000#))
    If radius > 0# Then
        If readData.UseDefaultBendRadius Or Abs(readData.BendRadius - radius) > 0.0000001 Then readFailures = readFailures & " bend radius " & NumberList(Array(readData.BendRadius * 1000#)) & " mm (default " & CStr(readData.UseDefaultBendRadius) & "), wanted " & NumberList(Array(radius * 1000#))
    End If
    Set readAllowance = readData.GetCustomBendAllowance()
    readText = readText & "; UseDefaultBendAllowance=" & CStr(readData.UseDefaultBendAllowance)
    If readAllowance Is Nothing Then
        readText = readText & " allowance=unavailable"
    Else
        readK = readAllowance.KFactor
        readText = readText & " allowance type=" & CStr(readAllowance.Type) & " KFactor=" & NumberList(Array(readK))
    End If
    If kFactor > 0# Then
        If readData.UseDefaultBendAllowance Or readAllowance Is Nothing Then
            readFailures = readFailures & " K-factor from the default allowance, wanted " & NumberList(Array(kFactor))
        ElseIf readAllowance.Type <> swBendAllowanceKFactor Or Abs(readK - kFactor) > 0.000001 Then
            readFailures = readFailures & " K-factor " & NumberList(Array(readK)) & " type " & CStr(readAllowance.Type) & ", wanted " & NumberList(Array(kFactor))
        End If
    End If
    AppendLog currentFolder, currentIdentity, "option", 0, 0, readText
    If Len(readFailures) > 0 Then Err.Raise 5, , "The flange kept" & readFailures & ": " & readText
End Sub

Private Sub CheckCornerSize(ByVal cornerItem As Object, ByVal index As Long, ByVal reliefType As Long, ByVal sizeValue As Double)
    ' Round 10 (field, 34.4.0): a corner keeps only the one slot dimension its relief type uses (round SlotWidth, square SlotLength, tear none).
    Dim kept As Double, memberName As String
    If reliefType = swCornerCircularRelief Then
        memberName = "SlotWidth"
        kept = cornerItem.SlotWidth
    ElseIf reliefType = swCornerSquareRelief Then
        memberName = "SlotLength"
        kept = cornerItem.SlotLength
    Else
        Exit Sub
    End If
    If Abs(kept - sizeValue) > 0.000000001 Then Err.Raise 5, , "Corner " & CStr(index) & " kept " & memberName & "=" & NumberList(Array(kept)) & ", not the requested " & NumberList(Array(sizeValue)) & " m: " & callInputs
End Sub

Private Function MultiEdgeLength(ByVal height As Double, ByVal thickness As Double, ByVal forOffset As Boolean) As Double
    ' Round 10: the several-edge flange came out one thickness too tall (22 mm for 20). The probe candidates vary which of the profile sketch
    ' height and IEdgeFlangeFeatureData.OffsetDistance is reduced by the sheet thickness.
    Dim lengthMode As String
    lengthMode = probeCandidate
    If Len(lengthMode) = 0 Then lengthMode = "length-less-thickness"
    MultiEdgeLength = height
    If lengthMode = "length-less-thickness" Then MultiEdgeLength = height - thickness
    If lengthMode = "profile-less-thickness" And Not forOffset Then MultiEdgeLength = height - thickness
    If lengthMode = "offset-less-thickness" And forOffset Then MultiEdgeLength = height - thickness
End Function

Private Function CornerReliefFeature(ByVal reliefType As Long, ByVal sizeValue As Double, ByVal reliefName As String, ByVal gapValue As Double) As Object
    ' Two-bend Corner Relief feature (ICornerReliefFeatureData, SolidWorks 2022+) on
    ' the corners the multi-edge flange created. The type is mapped exactly; the size
    ' goes to ISMCornerReliefData.SlotLength/SlotWidth (their meaning per relief type
    ' is undocumented) and is read back so a size that did not stick fails.
    Dim cornerData As Object, corners As Variant, cornerItem As Object, reliefError As Long, index As Long
    Dim bodyList As Variant, scopeBefore As Object, scopeError As Long
    callInputs = "Initialize(TwoBend) CollectAllCorners(ReliefType=" & CStr(reliefType) & ") size(m)=" & NumberList(Array(sizeValue)) & " relief=" & reliefName
    doc.ClearSelection2 True
    Set cornerData = doc.FeatureManager.CreateDefinition(swFmCornerRelief)
    If cornerData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmCornerRelief) returned nothing"
    If Not cornerData.Initialize(swCornerReliefBendType_TwoBend) Then Err.Raise 5, , "ICornerReliefFeatureData.Initialize(TwoBend) returned False: " & callInputs
    reliefError = cornerData.CollectAllCorners(reliefType, corners)
    If reliefError = swCornerReliefError_InvalidBody Then
        ' Round 8 (field, 34.4.0, S03a-f/S05a): swCornerReliefError_e 2 is InvalidBody. The feature data has no body to
        ' look for corners in until SetBodyScope names the sheet-metal body; scope it to the part's one solid body and
        ' collect again, then once more after Initialize again if it is still InvalidBody.
        RecordMitigation "corner-relief-body-scope", True, True
        bodyList = SolidBodies()
        callInputs = callInputs & "; CollectAllCorners returned swCornerReliefError_e 2 (InvalidBody); solid bodies in the part: " & CStr(UBound(bodyList) - LBound(bodyList) + 1)
        If UBound(bodyList) <> LBound(bodyList) Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners returned swCornerReliefError_e 2 (InvalidBody) and the part has " & CStr(UBound(bodyList) - LBound(bodyList) + 1) & " solid bodies, so there is no one body to pass to SetBodyScope: " & callInputs
        Set scopeBefore = cornerData.GetBodyScope()
        scopeError = cornerData.SetBodyScope(bodyList(LBound(bodyList)))
        callInputs = callInputs & "; GetBodyScope before=" & IIf(scopeBefore Is Nothing, "Nothing", "a body") & "; SetBodyScope(the solid body) returned " & CStr(scopeError)
        If scopeError <> 0 Then Err.Raise 5, , "ICornerReliefFeatureData.SetBodyScope returned swCornerReliefError_e " & CStr(scopeError) & ": " & callInputs
        corners = Empty
        reliefError = cornerData.CollectAllCorners(reliefType, corners)
        If reliefError = swCornerReliefError_InvalidBody Then
            callInputs = callInputs & "; CollectAllCorners after SetBodyScope returned 2 again, Initialize(TwoBend) once more"
            If Not cornerData.Initialize(swCornerReliefBendType_TwoBend) Then Err.Raise 5, , "ICornerReliefFeatureData.Initialize(TwoBend) returned False after SetBodyScope: " & callInputs
            corners = Empty
            reliefError = cornerData.CollectAllCorners(reliefType, corners)
        End If
        If reliefError = 0 Then fallbackSuccesses("corner-relief-body-scope") = fallbackSuccesses("corner-relief-body-scope") + 1
    End If
    If reliefError <> 0 Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners returned swCornerReliefError_e " & CStr(reliefError) & ": " & callInputs
    If Not IsArray(corners) Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners found no corners after the multi-edge flange: " & callInputs
    For index = LBound(corners) To UBound(corners)
        Set cornerItem = corners(index)
        If reliefType <> swCornerTearRelief Then
            cornerItem.RatioToThickness = False
            If reliefType = swCornerCircularRelief Then cornerItem.SlotWidth = sizeValue
            If reliefType = swCornerSquareRelief Then cornerItem.SlotLength = sizeValue
        End If
    Next index
    ' Round 10: the read-back is the size on the collected corner objects (GetCornerAtIndex returns swCornerReliefError_IndexNotAvailable there),
    ' and only the one dimension the relief type keeps.
    For index = LBound(corners) To UBound(corners)
        Set cornerItem = corners(index)
        CheckCornerSize cornerItem, index - LBound(corners), reliefType, sizeValue
    Next index
    Set CornerReliefFeature = doc.FeatureManager.CreateFeature(cornerData)
    If CornerReliefFeature Is Nothing Then Err.Raise 5, , "CreateFeature(corner relief) returned no feature: " & callInputs
    AppendLog currentFolder, currentIdentity, "option", 0, 0, "corner relief " & reliefName & ": type mapped to swCornerReliefType_e " & CStr(reliefType) & "; corner_relief_size set as " & IIf(reliefType = swCornerCircularRelief, "SlotWidth", IIf(reliefType = swCornerSquareRelief, "SlotLength", "nothing")) & " of each corner (" & IIf(reliefType = swCornerTearRelief, "tear relief has no size", "the one slot dimension this relief type keeps") & "); corner_gap set as IEdgeFlangeFeatureData.GapDistance"
End Function

Private Function FlangeSpan(ByVal edge As Object, ByVal kind As String, ByVal corner As Variant, ByVal firstValue As Double, ByVal secondValue As Double) As Variant
    ' Model end points (m) of a part-width flange. "width": firstValue from the
    ' given corner, secondValue wide. "offset": firstValue from the end with the
    ' lower coordinate along the edge, secondValue from the other end.
    Dim a As Variant, b As Variant, swap As Variant, length As Double, unit(2) As Double
    Dim startAt As Double, endAt As Double, i As Long, k As Long, startPoint(2) As Double, endPoint(2) As Double
    a = edge.GetStartVertex().GetPoint()
    b = edge.GetEndVertex().GetPoint()
    length = PointDistance(a, b)
    If kind = "width" Then
        If PointDistance(corner, b) < 0.000000001 Then
            swap = a: a = b: b = swap
        ElseIf PointDistance(corner, a) >= 0.000000001 Then
            Err.Raise 5, , "Flange width: from_corner is not an end of the flange edge"
        End If
        startAt = firstValue: endAt = firstValue + secondValue
    Else
        k = 0
        For i = 1 To 2
            If Abs(b(i) - a(i)) > Abs(b(k) - a(k)) Then k = i
        Next i
        If b(k) < a(k) Then
            swap = a: a = b: b = swap
        End If
        startAt = firstValue: endAt = length - secondValue
    End If
    If startAt < 0 Or endAt <= startAt Or endAt > length + 0.000000001 Then Err.Raise 5, , "Flange width: span " & NumberList(Array(startAt, endAt)) & " m is outside the " & NumberList(Array(length)) & " m edge"
    For i = 0 To 2
        unit(i) = (b(i) - a(i)) / length
        startPoint(i) = a(i) + unit(i) * startAt
        endPoint(i) = a(i) + unit(i) * endAt
    Next i
    FlangeSpan = Array(Array(startPoint(0), startPoint(1), startPoint(2)), Array(endPoint(0), endPoint(1), endPoint(2)))
End Function

Private Function ProfileOffset(ByVal matrix As Variant, ByVal pa As Variant, ByVal pb As Variant, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long) As Variant
    ' A sketch vector (u, v) is the model vector u * column 0 + v * column 1 of
    ' the transform's rotation; take the perpendicular of pa-pb along the axis.
    Dim first As Long, du As Double, dv As Double, length As Double, nu As Double, nv As Double, component As Double
    first = LBound(matrix)
    du = pb(0) - pa(0): dv = pb(1) - pa(1)
    length = Sqr(du * du + dv * dv)
    If length < 0.000000001 Then Err.Raise 5, , "Edge flange base line has zero length in the profile sketch"
    nu = -dv / length: nv = du / length
    component = nu * CDbl(matrix(first + 3 * axisIndex)) + nv * CDbl(matrix(first + 3 * axisIndex + 1))
    If component * side < 0 Then
        nu = -nu: nv = -nv: component = -component
    End If
    If component * side < 0.000001 Then Err.Raise 5, , "Edge flange profile plane has no component along the requested direction"
    ProfileOffset = Array(nu * height, nv * height)
End Function

Private Function HemFeature(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal dx As Double, ByVal dy As Double, ByVal dz As Double, ByVal hemType As Long, ByVal length As Double, ByVal gap As Double, ByVal hemAxis As Long, ByVal hemSide As Long, ByVal thickness As Double) As Object
    ' Point, lengths and thickness in meters. Round 9 probe candidates: Reverse False / True, each on the edge the recipe names or on the
    ' edge at the other face of the flange top (one sheet thickness away along the hem axis). The first one is also the one used outside
    ' probe mode. The + extreme along the hem axis rises by thickness plus gap on either side (field, S04a/b/g: 60 -> 63 for both Reverse
    ' values) and is information only. Round 10: the verdict is the added material's centroid (from the center of mass and volume before
    ' and after) against the flange mid-plane, which is one half sheet thickness below the + extreme.
    Dim feature As Object, reverseSide As Boolean, before As Double, after As Double, candidate As String, target(2) As Double, noteText As String
    Dim comBefore As Variant, comAfter As Variant, volumeBefore As Double, volumeAfter As Double, added As Double, centroid As Double, middle As Double, delta As Double
    candidate = probeCandidate
    If Len(candidate) = 0 Then candidate = "reverse-false"
    reverseSide = (Right$(candidate, 12) = "reverse-true")
    before = MeasuredExtreme(hemAxis, 1)
    volumeBefore = MeasuredVolume(): comBefore = MeasuredCenter()
    target(0) = x: target(1) = y: target(2) = z
    If Left$(candidate, 15) = "edge-other-face" Then
        If Abs(target(hemAxis) - before / 1000#) < 0.000000001 Then target(hemAxis) = target(hemAxis) - thickness Else target(hemAxis) = target(hemAxis) + thickness
    End If
    doc.ClearSelection2 True
    Pick Geom("edge", target(0), target(1), target(2), dx, dy, dz), False, 0
    callInputs = "Type=" & CStr(hemType) & " Position=Inside(" & CStr(swHemPositionTypeInside) & ") Reverse=" & CStr(reverseSide) & " DLength(m)=" & NumberList(Array(length)) & " DGap(m)=" & NumberList(Array(gap)) & " edge(m)=" & NumberList(Array(target(0), target(1), target(2))) & " candidate=" & candidate
    Set feature = doc.FeatureManager.InsertSheetMetalHem2(hemType, swHemPositionTypeInside, reverseSide, length, gap, 0#, 0#, 0#, Nothing, True, swSheetMetalReliefRectangular, swReliefTearTypeRip, True, 0.5, 0#, 0#)
    If feature Is Nothing Then Err.Raise 5, , "InsertSheetMetalHem2 returned no feature: " & callInputs
    If feature.GetTypeName2() <> "Hem" Then Err.Raise 5, , "InsertSheetMetalHem2 returned a " & feature.GetTypeName2() & " feature"
    after = MeasuredExtreme(hemAxis, 1)
    volumeAfter = MeasuredVolume(): comAfter = MeasuredCenter()
    added = volumeAfter - volumeBefore
    noteText = Mid$("XYZ", hemAxis + 1, 1) & "+ extreme " & Replace(Format$(before, "0.0000"), ",", ".") & " -> " & Replace(Format$(after, "0.0000"), ",", ".") & " mm, recipe side " & IIf(hemSide > 0, "+", "-") & "; COM " & NumberList(Array(comBefore(0), comBefore(1), comBefore(2))) & " -> " & NumberList(Array(comAfter(0), comAfter(1), comAfter(2))) & " mm, added volume " & NumberList(Array(added)) & " mm3"
    If added < 0.001 Then
        AppendLog currentFolder, currentIdentity, "option", 0, 0, "hem side: " & noteText & "; " & callInputs
        Err.Raise 5, , "The hem added no material (" & noteText & "): " & callInputs
    End If
    centroid = (volumeAfter * comAfter(hemAxis) - volumeBefore * comBefore(hemAxis)) / added
    middle = before - thickness * 1000# / 2#
    delta = centroid - middle
    noteText = noteText & "; added material centroid " & Mid$("XYZ", hemAxis + 1, 1) & "=" & Replace(Format$(centroid, "0.0000"), ",", ".") & " vs flange mid-plane " & Replace(Format$(middle, "0.0000"), ",", ".")
    AppendLog currentFolder, currentIdentity, "option", 0, 0, "hem side: " & noteText & "; " & callInputs
    If delta * hemSide <= 0.001 Then Err.Raise 5, , "Hem folded to the wrong side of the flange (" & noteText & "): " & callInputs
    probeNote = noteText
    Set HemFeature = feature
End Function

Private Function FlangeTop(ByVal recipeValue As Double, ByVal axisIndex As Long, ByVal side As Long) As Double
    ' meters. The flange's free edge is at its measured far end.
    FlangeTop = MeasuredExtreme(axisIndex, side) / 1000#
    If Abs(FlangeTop - recipeValue) > 0.000000001 Then
        RecordMitigation "hem-edge-at-flange-top", False, True
        AppendLog currentFolder, currentIdentity, "option", 0, 0, "hem edge: recipe coordinate " & NumberList(Array(recipeValue)) & " m, flange free edge at " & NumberList(Array(FlangeTop)) & " m"
    End If
End Function

Private Function DrawingDocument(ByVal model As Object) As SldWorks.DrawingDoc
    Set DrawingDocument = model
End Function

Private Function ViewDrop(ByVal view As Object) As Long
    ' The model axis a drawing view looks along: the z column of its model-to-view rotation (row-vector
    ' convention). Round 8 (field, 34.4.0): the view beside the Top view has the rows (0,0,1), (-1,0,0),
    ' (0,-1,0), so its z column names X and its z row Y; the rotation only has to be a signed axis
    ' permutation (one +-1 and two zeros in every row and column, within 1e-9). A tilted view fails.
    Dim matrix As Variant, i As Long, j As Long, first As Long, ones As Long, zeros As Long, value As Double
    matrix = view.ModelToViewTransform.ArrayData
    If Not MatrixUsable(matrix) Then Err.Raise 5, , "The drawing view transform is not a rotation"
    first = LBound(matrix)
    For i = 0 To 5
        ones = 0
        zeros = 0
        For j = 0 To 2
            If i < 3 Then
                value = CDbl(matrix(first + 3 * i + j))
            Else
                value = CDbl(matrix(first + 3 * j + (i - 3)))
            End If
            If Abs(Abs(value) - 1#) <= 0.000000001 Then ones = ones + 1
            If Abs(value) <= 0.000000001 Then zeros = zeros + 1
        Next j
        If ones <> 1 Or zeros <> 2 Then Err.Raise 5, , "The drawing view is not an axis-aligned view: its rotation is not a signed axis permutation: " & NumberList(matrix)
    Next i
    For i = 0 To 2
        If Abs(CDbl(matrix(first + 3 * i + 2))) > 0.5 Then ViewDrop = i
    Next i
End Function

Private Function ViewToModel(ByVal matrix As Variant, ByVal point As Variant) As Variant
    ' Undo IView.ModelToViewTransform: view = (model x R) * scale + t, R orthonormal.
    Dim first As Long, i As Long, j As Long, v(2) As Double, result(2) As Double
    first = LBound(matrix)
    For j = 0 To 2
        v(j) = (CDbl(point(j)) - CDbl(matrix(first + 9 + j))) / CDbl(matrix(first + 12))
    Next j
    For i = 0 To 2
        For j = 0 To 2
            result(i) = result(i) + v(j) * CDbl(matrix(first + 3 * i + j))
        Next j
    Next i
    ViewToModel = Array(result(0), result(1), result(2))
End Function

Private Function RotateToModel(ByVal matrix As Variant, ByVal axis As Variant) As Variant
    ' A direction from view space to model space: the rotation of ViewToModel only, no scale and no translation.
    Dim first As Long, i As Long, j As Long, result(2) As Double
    first = LBound(matrix)
    For i = 0 To 2
        For j = 0 To 2
            result(i) = result(i) + CDbl(axis(j)) * CDbl(matrix(first + 3 * i + j))
        Next j
    Next i
    RotateToModel = Array(result(0), result(1), result(2))
End Function

Private Function FlatPoint(ByVal point As Variant, ByVal drop As Long) As Variant
    Select Case drop
        Case 0: FlatPoint = Array(CDbl(point(1)), CDbl(point(2)))
        Case 1: FlatPoint = Array(CDbl(point(0)), CDbl(point(2)))
        Case Else: FlatPoint = Array(CDbl(point(0)), CDbl(point(1)))
    End Select
End Function

Private Function NearFlat(ByVal a As Variant, ByVal b As Variant) As Boolean
    NearFlat = Abs(CDbl(a(0)) - CDbl(b(0))) <= 0.000001 And Abs(CDbl(a(1)) - CDbl(b(1))) <= 0.000001
End Function

Private Function InsideBox(ByVal point As Variant, ByVal low As Variant, ByVal high As Variant) As Boolean
    Dim i As Long
    For i = 0 To 2
        If CDbl(point(i)) < CDbl(low(i)) - 0.000001 Or CDbl(point(i)) > CDbl(high(i)) + 0.000001 Then Exit Function
    Next i
    InsideBox = True
End Function

Private Function RecordPoint(ByVal record As Object, ByVal key As String, ByVal convert As Long, ByVal matrix As Variant) As Variant
    ' A record's stored point as model meters: as reported (convert = 0) or with the view transform undone (1).
    Dim stored As Variant
    stored = record(key)
    If convert = 0 Then
        RecordPoint = Array(CDbl(stored(0)), CDbl(stored(1)), CDbl(stored(2)))
    Else
        RecordPoint = ViewToModel(matrix, stored)
    End If
End Function

Private Function DrawingEdges(ByVal view As Object, ByVal low As Variant, ByVal high As Variant, ByRef drop As Long, ByRef spaceName As String) As Collection
    ' The view's visible line and circle edges, flattened along its axis, in model meters. Entity
    ' coordinates are taken as model coordinates; if they do not all lie inside the model's box they
    ' are tried as view coordinates, and if that fails too the recipe fails.
    Dim matrix As Variant, raw As Variant, entity As Variant, curve As Object, found As Collection, record As Object
    Dim parameters As Variant, convert As Long, ok As Boolean, chosen As Long, viewName As String, axis As Variant, size As Double
    viewName = view.GetName2()
    matrix = view.ModelToViewTransform.ArrayData
    drop = ViewDrop(view)
    raw = view.GetVisibleEntities2(Nothing, swViewEntityType_Edge)
    If Not IsArray(raw) Then Err.Raise 5, , viewName & ": GetVisibleEntities2 returned no edges"
    Set found = New Collection
    For Each entity In raw
        Set curve = entity.GetCurve()
        If Not curve Is Nothing Then
            If curve.IsLine() Then
                Set record = CreateObject("Scripting.Dictionary")
                record("kind") = "line"
                Set record("entity") = entity
                record("p0") = entity.GetStartVertex().GetPoint()
                record("p1") = entity.GetEndVertex().GetPoint()
                found.Add record
            ElseIf curve.IsCircle() Then
                parameters = curve.CircleParams
                Set record = CreateObject("Scripting.Dictionary")
                record("kind") = "circle"
                Set record("entity") = entity
                record("p0") = Array(CDbl(parameters(0)), CDbl(parameters(1)), CDbl(parameters(2)))
                ' ICurve.CircleParams: center x, y, z, axis x, y, z, radius.
                record("axis") = Array(CDbl(parameters(3)), CDbl(parameters(4)), CDbl(parameters(5)))
                record("radius") = CDbl(parameters(6))
                record("raw") = Array(CDbl(parameters(0)), CDbl(parameters(1)), CDbl(parameters(2)), CDbl(parameters(3)), CDbl(parameters(4)), CDbl(parameters(5)), CDbl(parameters(6)))
                found.Add record
            End If
        End If
    Next entity
    If found.Count = 0 Then Err.Raise 5, , viewName & ": none of its visible edges is a line or a circle"
    chosen = -1
    For convert = 0 To 1
        ok = True
        For Each record In found
            If Not InsideBox(RecordPoint(record, "p0", convert, matrix), low, high) Then ok = False
            If record("kind") = "line" Then
                If Not InsideBox(RecordPoint(record, "p1", convert, matrix), low, high) Then ok = False
            End If
        Next record
        If ok Then
            chosen = convert
            Exit For
        End If
    Next convert
    If chosen < 0 Then Err.Raise 5, , viewName & ": the visible edge points lie outside the model box as model coordinates and as view coordinates (transform " & NumberList(matrix) & ")"
    spaceName = IIf(chosen = 0, "model", "view")
    For Each record In found
        record("a") = FlatPoint(RecordPoint(record, "p0", chosen, matrix), drop)
        If record("kind") = "line" Then record("b") = FlatPoint(RecordPoint(record, "p1", chosen, matrix), drop)
        If record("kind") = "circle" Then
            ' The circle's axis in model space (a view-space axis is only rotated), and whether the view looks straight down it: then it shows as a
            ' circle; otherwise (edge-on) as a straight line through its center, 2 x radius long.
            axis = record("axis")
            If chosen = 1 Then axis = RotateToModel(matrix, axis)
            ' faceOn: 1 the view looks down the axis, 0 the axis lies across the view, -1 unknown (a zero or non-unit axis, or one at an angle).
            size = Sqr(CDbl(axis(0)) * CDbl(axis(0)) + CDbl(axis(1)) * CDbl(axis(1)) + CDbl(axis(2)) * CDbl(axis(2)))
            If Abs(size - 1#) > 0.000001 Then
                record("faceOn") = -1
            ElseIf Abs(Abs(CDbl(axis(drop))) - 1#) <= 0.000001 Then
                record("faceOn") = 1
            ElseIf Abs(CDbl(axis(drop))) <= 0.000001 Then
                record("faceOn") = 0
            Else
                record("faceOn") = -1
            End If
            record("flatAxis") = FlatPoint(axis, drop)
        End If
    Next record
    Set DrawingEdges = found
End Function

Private Function PlanSingle(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant) As Object
    ' A line whose two ends are the two points: selecting it alone dimensions its length.
    Dim record As Object
    For Each record In records
        If record("kind") = "line" Then
            If (NearFlat(record("a"), first) And NearFlat(record("b"), second)) Or (NearFlat(record("a"), second) And NearFlat(record("b"), first)) Then
                Set PlanSingle = record
                Exit Function
            End If
        End If
    Next record
End Function

Private Function CloneRecord(ByVal record As Object, ByVal rung As String) As Object
    ' A copy of an edge record marked with the mitigation name of the plan form that uses it (the cached record itself stays unmarked).
    Dim copy As Object, key As Variant
    Set copy = CreateObject("Scripting.Dictionary")
    For Each key In record.Keys
        If IsObject(record(key)) Then
            Set copy(key) = record(key)
        Else
            copy(key) = record(key)
        End If
    Next key
    copy("rung") = rung
    Set CloneRecord = copy
End Function

Private Function PlanDiameter(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant, ByVal length As Double) As Object
    ' A circle seen face-on whose diameter the two points are the ends of: selecting it alone makes IModelDoc2.AddDimension2 add a diameter dimension.
    Dim record As Object, centre As Variant
    For Each record In records
        If record("kind") = "circle" Then
            If record("faceOn") = 1 Then
                centre = record("a")
                If Abs(2# * CDbl(record("radius")) - length) <= 0.000001 And Abs(CDbl(centre(0)) - (first(0) + second(0)) / 2#) <= 0.000001 _
                   And Abs(CDbl(centre(1)) - (first(1) + second(1)) / 2#) <= 0.000001 Then
                    Set PlanDiameter = CloneRecord(record, "drawing-dimension-circle-diameter")
                    Exit Function
                End If
            End If
        End If
    Next record
End Function

Private Function PlanLine(ByVal records As Collection, ByVal point As Variant, ByVal ux As Double, ByVal uy As Double) As Object
    ' A line through the point that is perpendicular to the measuring direction.
    Dim record As Object, a As Variant, b As Variant, runX As Double, runY As Double, size As Double, along As Double, off As Double
    For Each record In records
        If record("kind") = "line" Then
            a = record("a")
            b = record("b")
            runX = b(0) - a(0)
            runY = b(1) - a(1)
            size = Sqr(runX * runX + runY * runY)
            If size > 0.000000001 Then
                If Abs(runX * ux + runY * uy) <= 0.000001 * size Then
                    along = ((point(0) - a(0)) * runX + (point(1) - a(1)) * runY) / (size * size)
                    off = Abs((point(0) - a(0)) * runY - (point(1) - a(1)) * runX) / size
                    If along >= -0.000000001 And along <= 1.000000001 And off <= 0.000001 Then
                        Set PlanLine = record
                        Exit Function
                    End If
                End If
            End If
        End If
    Next record
End Function

Private Function PlanReference(ByVal records As Collection, ByVal point As Variant, ByVal ux As Double, ByVal uy As Double) As Object
    ' A circle centered on the point, else a line through it that is perpendicular to the measuring direction (D05a's own choice, tried first).
    Dim record As Object
    For Each record In records
        If record("kind") = "circle" Then
            If NearFlat(record("a"), point) Then
                Set PlanReference = record
                Exit Function
            End If
        End If
    Next record
    Set PlanReference = PlanLine(records, point, ux, uy)
End Function

Private Function PlanRim(ByVal records As Collection, ByVal point As Variant, ByVal ux As Double, ByVal uy As Double) As Object
    ' A circle seen edge-on (its axis known to lie across the view) is the straight line through its center, 2 x radius long, perpendicular to its axis: it
    ' is a reference when the point is on that line and the measuring direction is the axis's own.
    Dim record As Object, axisFlat As Variant, centre As Variant, runX As Double, runY As Double
    For Each record In records
        If record("kind") = "circle" Then
            If record("faceOn") = 0 Then
                centre = record("a")
                axisFlat = record("flatAxis")
                runX = point(0) - centre(0)
                runY = point(1) - centre(1)
                If Abs(-axisFlat(1) * ux + axisFlat(0) * uy) <= 0.000001 And Abs(runX * axisFlat(0) + runY * axisFlat(1)) <= 0.000001 _
                   And Abs(-runX * axisFlat(1) + runY * axisFlat(0)) <= CDbl(record("radius")) + 0.000000001 Then
                    Set PlanRim = CloneRecord(record, "drawing-dimension-edge-on-circles")
                    Exit Function
                End If
            End If
        End If
    Next record
End Function

Private Function DimensionPlan(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant) As Collection
    ' The one or two edges whose selection makes SolidWorks measure the distance between two flattened points, or Nothing when the view cannot show
    ' it. D05a's own plan (a line, or two references) is tried first; the diameter and edge-on forms only when it finds nothing.
    Dim lineRecord As Object, one As Object, two As Object, dx As Double, dy As Double, length As Double
    dx = second(0) - first(0)
    dy = second(1) - first(1)
    length = Sqr(dx * dx + dy * dy)
    If length < 0.000000001 Then Err.Raise 5, , "The two dimension points coincide in the view"
    Set lineRecord = PlanSingle(records, first, second)
    If Not lineRecord Is Nothing Then
        Set DimensionPlan = New Collection
        DimensionPlan.Add lineRecord
        Exit Function
    End If
    Set one = PlanReference(records, first, dx / length, dy / length)
    Set two = PlanReference(records, second, dx / length, dy / length)
    If Not one Is Nothing And Not two Is Nothing Then
        If Not one Is two Then
            Set DimensionPlan = New Collection
            DimensionPlan.Add one
            DimensionPlan.Add two
            Exit Function
        End If
    End If
    Set lineRecord = PlanDiameter(records, first, second, length)
    If Not lineRecord Is Nothing Then
        Set DimensionPlan = New Collection
        DimensionPlan.Add lineRecord
        Exit Function
    End If
    Set one = PlanRim(records, first, dx / length, dy / length)
    Set two = PlanRim(records, second, dx / length, dy / length)
    If one Is Nothing And two Is Nothing Then Exit Function
    If one Is Nothing Then Set one = PlanReference(records, first, dx / length, dy / length)
    If two Is Nothing Then Set two = PlanReference(records, second, dx / length, dy / length)
    If one Is Nothing Or two Is Nothing Then Exit Function
    If one("entity") Is two("entity") Then Exit Function
    Set DimensionPlan = New Collection
    DimensionPlan.Add one
    DimensionPlan.Add two
End Function

Private Function TryPick(ByVal entity As Object, ByVal append As Boolean) As Boolean
    On Error GoTo Failed
    Pick entity, append, 0
    TryPick = True
    Exit Function
Failed:
    TryPick = False
End Function

Private Function DrawingView(ByVal path As String, ByVal orientation As String, ByVal label As String, ByVal x As Double, ByVal y As Double, ByVal source As Object) As Object
    ' The base view (a model view by name) or a projected view of `source`, at scale 1:1.
    Dim created As Object
    doc.ClearSelection2 True
    If source Is Nothing Then
        callInputs = "view=" & orientation & " at(m)=" & NumberList(Array(x, y))
        Set created = drawingInterface.CreateDrawViewFromModelView3(path, orientation, x, y, 0#)
    Else
        callInputs = "projected from " & source.GetName2() & " at(m)=" & NumberList(Array(x, y))
        If Not doc.Extension.SelectByID2(source.GetName2(), "DRAWINGVIEW", 0#, 0#, 0#, False, 0, Nothing, 0) Then Err.Raise 5, , "The base view could not be selected to project from: " & callInputs
        Set created = drawingInterface.CreateUnfoldedViewAt3(x, y, 0#, False)
    End If
    Require created, "The " & label & " view was not created: " & callInputs
    doc.ClearSelection2 True
    If Abs(created.ScaleDecimal - 1#) > 0.000000001 Then
        RecordMitigation "drawing-view-scale-explicit", True, True
        created.UseSheetScale = 0
        created.ScaleDecimal = 1#
        If Abs(created.ScaleDecimal - 1#) > 0.000000001 Then Err.Raise 5, , "The " & label & " view scale is " & NumberList(Array(created.ScaleDecimal)) & ", not 1:1, after setting it: " & callInputs
        fallbackSuccesses("drawing-view-scale-explicit") = fallbackSuccesses("drawing-view-scale-explicit") + 1
    End If
    Set DrawingView = created
End Function

Private Function AddDrawingDimension(ByVal view As Object, ByVal plan As Collection, ByVal textX As Double, ByVal textY As Double, ByVal expectedMm As Double, ByVal label As String) As Double
    ' Select the planned edges in the view, add the dimension, and read its value back.
    Dim record As Object, i As Long, selected As Long, display As Object, measured As Double, kinds As String
    For Each record In plan
        If Len(kinds) > 0 Then kinds = kinds & "+"
        kinds = kinds & CStr(record("kind"))
    Next record
    callInputs = label & " view=" & view.GetName2() & " edges=" & kinds & " text(m)=" & NumberList(Array(textX, textY)) & " expected(mm)=" & NumberList(Array(expectedMm))
    If Not drawingInterface.ActivateView(view.GetName2()) Then Err.Raise 5, , "ActivateView failed: " & callInputs
    doc.ClearSelection2 True
    Set pickView = view
    i = 0
    For Each record In plan
        If Not TryPick(record("entity"), i > 0) Then
            RecordMitigation "drawing-select-entity-via-view", True, True
            If Not view.SelectEntity(record("entity"), i > 0) Then Err.Raise 5, , "IView.SelectEntity failed after the Select4 selection failed: " & callInputs
            fallbackSuccesses("drawing-select-entity-via-view") = fallbackSuccesses("drawing-select-entity-via-view") + 1
        End If
        i = i + 1
    Next record
    Set pickView = Nothing
    selected = doc.SelectionManager.GetSelectedObjectCount2(-1)
    If selected <> plan.Count Then Err.Raise 5, , CStr(selected) & " edges are selected, not " & CStr(plan.Count) & ": " & callInputs
    Set display = doc.AddDimension2(textX, textY, 0#)
    Require display, "AddDimension2 returned no dimension: " & callInputs
    Set dimensionValue = display.GetDimension2(0)
    Require dimensionValue, "The new dimension has no value object: " & callInputs
    measured = dimensionValue.SystemValue / 0.001
    If Abs(measured - expectedMm) > 0.000001 Then Err.Raise 5, , "The drawing dimension measured " & NumberList(Array(measured)) & " mm, not " & NumberList(Array(expectedMm)) & " mm: " & callInputs
    doc.ClearSelection2 True
    AddDrawingDimension = measured
End Function

Private Function DrawingReadBack(ByVal expected As Variant) As String
    ' Every display dimension in the drawing, read from the drawing, must be exactly the recipe's values.
    Dim seen As Object, view As Object, display As Object, key As String, listing As String, i As Long
    Set seen = CreateObject("Scripting.Dictionary")
    Set view = drawingInterface.GetFirstView()
    Do While Not view Is Nothing
        Set display = view.GetFirstDisplayDimension5()
        Do While Not display Is Nothing
            key = CStr(Round(display.GetDimension2(0).SystemValue * 1000#, 4))
            If Len(listing) > 0 Then listing = listing & ", "
            listing = listing & view.GetName2() & " " & key & " mm"
            If seen.Exists(key) Then
                seen(key) = seen(key) + 1
            Else
                seen.Add key, 1
            End If
            Set display = display.GetNext3()
        Loop
        Set view = view.GetNextView()
    Loop
    For i = LBound(expected) To UBound(expected)
        key = CStr(Round(CDbl(expected(i)), 4))
        If Not seen.Exists(key) Then Err.Raise 5, , "The drawing is missing the dimension " & key & " mm; it holds: " & listing
        If seen(key) = 1 Then
            seen.Remove key
        Else
            seen(key) = seen(key) - 1
        End If
    Next i
    If seen.Count > 0 Then Err.Raise 5, , "The drawing holds more dimensions than the recipe's: " & listing
    DrawingReadBack = listing
End Function

Private Sub BuildDrawing(ByVal modelId As String, ByVal low As Variant, ByVal high As Variant, ByVal dims As Variant, ByVal layout As Variant)
    ' D05a: sheet 1:1, base view, two projected views, each linear dimension on the view edges its model
    ' points project to, then a read-back of every dimension in the drawing. layout: the three view
    ' positions (x, y pairs) and the dimension text step, meters.
    Dim sheetObject As Object, views(2) As Object, labels As Variant, axes(2) As Long, k As Long, index As Long
    Dim cacheRecords(2) As Collection, cacheDrop(2) As Long, cacheSpace(2) As String, cacheDone(2) As Boolean
    Dim dimensionItem As Variant, plan As Collection, chosenView As Long, activeView As Object, outline As Variant
    Dim expected() As Double, measured As Double, text As String, viewText As String
    Set drawingInterface = DrawingDocument(doc)
    Set sheetObject = drawingInterface.GetCurrentSheet()
    Require sheetObject, "The new drawing has no current sheet"
    callInputs = "Numerator=1 Denominator=1"
    If Not sheetObject.SetScale(1#, 1#, False, False) Then Err.Raise 5, , "ISheet.SetScale(1, 1) failed: " & callInputs
    labels = Array("base", "vertical", "beside")
    Set views(0) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "*Top", "base", layout(0), layout(1), Nothing)
    Set views(1) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "", "vertical", layout(2), layout(3), views(0))
    Set views(2) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "", "beside", layout(4), layout(5), views(0))
    For k = 0 To 2
        Set activeView = views(k)
        axes(k) = ViewDrop(activeView)
        If Len(viewText) > 0 Then viewText = viewText & ", "
        viewText = viewText & labels(k) & " " & activeView.GetName2() & " looks along " & Mid$("XYZ", axes(k) + 1, 1)
    Next k
    If axes(0) <> 1 Or axes(1) <> 2 Then Err.Raise 5, , "The views look along the wrong axes (" & viewText & "; the L is seen along Y and the hole along Z)"
    AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: sheet scale 1:1, views " & viewText
    ReDim expected(UBound(dims))
    For index = 0 To UBound(dims)
        dimensionItem = dims(index)
        expected(index) = CDbl(dimensionItem(0))
        chosenView = -1
        For k = 0 To 2
            If Not cacheDone(k) Then
                Set activeView = views(k)
                Set cacheRecords(k) = DrawingEdges(activeView, low, high, cacheDrop(k), cacheSpace(k))
                cacheDone(k) = True
            End If
            Set plan = DimensionPlan(cacheRecords(k), FlatPoint(dimensionItem(1), cacheDrop(k)), FlatPoint(dimensionItem(2), cacheDrop(k)))
            If Not plan Is Nothing Then
                chosenView = k
                Exit For
            End If
        Next k
        If chosenView < 0 Then Err.Raise 5, , "No view shows the edges for the " & NumberList(Array(dimensionItem(0))) & " dimension between " & NumberList(dimensionItem(1)) & " and " & NumberList(dimensionItem(2)) & " (m)"
        Set activeView = views(chosenView)
        outline = activeView.GetOutline()
        measured = AddDrawingDimension(activeView, plan, IIf(outline(0) > outline(2), outline(0), outline(2)) + layout(6) * (index + 1), IIf(outline(1) > outline(3), outline(1), outline(3)) + layout(6) * (index + 1), CDbl(dimensionItem(0)), "dimension " & CStr(index + 1))
        text = ""
        For k = 0 To plan.Count - 1
            If k > 0 Then text = text & " + "
            text = text & plan(k + 1)("kind")
        Next k
        AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing dimension " & NumberList(Array(dimensionItem(0))) & ": " & labels(chosenView) & " view " & activeView.GetName2() & ", " & text & ", entity coordinates were " & cacheSpace(chosenView) & " coordinates, measured " & Replace(Format$(measured, "0.000000"), ",", ".") & " mm"
    Next index
    AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing read-back: " & DrawingReadBack(expected)
End Sub

Private Sub ExportDrawing(ByVal path As String)
    ' A copy of the sheet as DXF (R2000, which the recipe allows); the file must exist and hold data.
    Dim previous As Long, fs As Object, failureNumber As Long, failure As String, failingStep As String
    previous = app.GetUserPreferenceIntegerValue(swDxfVersion)
    If Not app.SetUserPreferenceIntegerValue(swDxfVersion, swDxfFormat_R2000) Then Err.Raise 5, , "Cannot set the DXF version"
    On Error Resume Next
    If app.GetUserPreferenceIntegerValue(swDxfVersion) <> swDxfFormat_R2000 Then Err.Raise 5, , "The DXF version did not stay at R2000"
    If Err.Number = 0 Then SaveFile path
    failureNumber = Err.Number
    failure = Err.Description
    failingStep = step
    Err.Clear
    app.SetUserPreferenceIntegerValue swDxfVersion, previous
    step = failingStep
    On Error GoTo 0
    If failureNumber <> 0 Then Err.Raise failureNumber, , failure
    step = currentIdentity & ": DXF file check"
    Set fs = CreateObject("Scripting.FileSystemObject")
    If Not fs.FileExists(path) Then Err.Raise 5, , "The DXF export wrote no file"
    If fs.GetFile(path).Size = 0 Then Err.Raise 5, , "The DXF export wrote an empty file"
    AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing DXF: " & fs.GetFileName(path) & ", " & CStr(fs.GetFile(path).Size) & " bytes, DXF version R2000 (3), previous setting " & CStr(previous) & " restored; scale and text options left at the user defaults (the interop does not say what their values mean)"
End Sub

Private Function BreakCornerFeature(ByVal radius As Double) As Object
    doc.InsertSheetMetalBreakCorner swBreakCornerTypeFillet, radius
    Set BreakCornerFeature = NewestFeature()
    Require BreakCornerFeature, "InsertSheetMetalBreakCorner created no feature"
    If BreakCornerFeature.GetTypeName2() <> "BreakCorner" Then Err.Raise 5, , "InsertSheetMetalBreakCorner created no BreakCorner feature (newest: " & BreakCornerFeature.GetTypeName2() & ", radius(m)=" & NumberList(Array(radius)) & ")"
End Function

Private Function FoldedFlatPattern() As Object
    ' Every SolidWorks sheet-metal part has a Flat-Pattern feature, suppressed while folded.
    Dim states As Variant
    Set FoldedFlatPattern = FindFeature("FlatPattern")
    Require FoldedFlatPattern, "No Flat-Pattern feature in the sheet-metal part"
    states = FoldedFlatPattern.IsSuppressed2(swThisConfiguration, Empty)
    If Not IsArray(states) Then Err.Raise 5, , "Flat-Pattern suppression state unavailable"
    If Not CBool(states(LBound(states))) Then Err.Raise 5, , "The flat pattern is unfolded; the recipe saves the folded part"
End Function

Private Function ChamferByReferenceFace(ByVal ex As Double, ByVal ey As Double, ByVal ez As Double, ByVal edx As Double, ByVal edy As Double, ByVal edz As Double, ByVal fx As Double, ByVal fy As Double, ByVal fz As Double, ByVal fnx As Double, ByVal fny As Double, ByVal fnz As Double, ByVal distance As Double, ByVal angle As Double, ByVal wantFlipped As Boolean) As Object
    ' Round 5. Angle-distance chamfer whose first distance runs along the reference
    ' face (wantFlipped: along the other face). Which face the distance lands on is
    ' not stated in the InsertFeatureChamfer Help, so it is measured: the reference
    ' face's closest point to the old edge is distance away when the distance runs
    ' along it and distance*tan(angle) away otherwise. A wrong side is deleted and
    ' rebuilt with the Flip option toggled once; anything else fails.
    Dim feature As Object, face As Object, close As Variant, attempt As Long, flipBit As Boolean
    Dim along As Double, across As Double, wanted As Double, other As Double, measured As Double
    along = distance: across = distance * Tan(angle)
    If wantFlipped Then
        wanted = across: other = along
    Else
        wanted = along: other = across
    End If
    flipBit = wantFlipped
    For attempt = 0 To 1
        doc.ClearSelection2 True
        Pick Geom("edge", ex, ey, ez, edx, edy, edz), False, 0
        callInputs = "InsertFeatureChamfer(" & CStr(IIf(flipBit, 5, 4)) & ", 1, " & NumberList(Array(distance, angle)) & ") ref face normal=" & NumberList(Array(fnx, fny, fnz)) & " flip option=" & CStr(flipBit)
        Set feature = doc.FeatureManager.InsertFeatureChamfer(IIf(flipBit, 5, 4), swChamferAngleDistance, distance, angle, 0#, 0#, 0#, 0#)
        If feature Is Nothing Then Err.Raise 5, , "InsertFeatureChamfer returned no feature: " & callInputs & SelectionSummary()
        Set face = Geom("face", fx, fy, fz, fnx, fny, fnz)
        close = face.GetClosestPointOn(ex, ey, ez)
        measured = Sqr((close(0) - ex) ^ 2 + (close(1) - ey) ^ 2 + (close(2) - ez) ^ 2)
        If Abs(measured - wanted) <= 0.000001 Or Abs(along - across) <= 0.000000001 Then Exit For
        If attempt = 1 Or Abs(measured - other) > 0.000001 Then Err.Raise 5, , "Chamfer: the reference face is " & NumberList(Array(measured)) & " m from the chamfered edge, expected " & NumberList(Array(wanted)) & " m (distance on " & IIf(wantFlipped, "the other", "the reference") & " face) or " & NumberList(Array(other)) & " m (distance on the other face) (" & callInputs & ")"
        RecordMitigation "chamfer-ref-face-flip-retry", True, True
        doc.ClearSelection2 True
        If Not feature.Select2(False, 0) Then Err.Raise 5, , "Wrong-side chamfer selection failed"
        If Not doc.Extension.DeleteSelection2(0) Then Err.Raise 5, , "DeleteSelection2 could not remove the chamfer built on the wrong face"
        flipBit = Not flipBit
    Next attempt
    If attempt > 0 Then fallbackSuccesses("chamfer-ref-face-flip-retry") = fallbackSuccesses("chamfer-ref-face-flip-retry") + 1
    Set ChamferByReferenceFace = feature
End Function

Private Function VariableFilletDocumented(ByVal edge As Object, ByVal radii As Variant, ByVal options As Long) As Object
    ' Round 3 (revision 34.4.0): FeatureFillet3 returned no feature with the edge
    ' at mark 1 (P04d/e). Retry in the API Help example's shape: options
    ' Propagate|UniformRadius|AttachEdges|KeepFeatures (195), 0 for unused arrays.
    RecordMitigation "fillet3-variable-doc-example", True, True
    callInputs = "first call: options=" & CStr(options) & " arrays=Empty" & SelectionSummary()
    If doc.SelectionManager.GetSelectedObjectCount2(1) <> 1 Then
        doc.ClearSelection2 True
        Pick edge, False, 1
    End If
    Set VariableFilletDocumented = doc.FeatureManager.FeatureFillet3(195 Or (options And 4), 0#, 0#, 0#, 1, 0, 0, radii, 0, 0, 0, 0, 0, 0)
    If Not VariableFilletDocumented Is Nothing Then fallbackSuccesses("fillet3-variable-doc-example") = fallbackSuccesses("fillet3-variable-doc-example") + 1
End Function

Private Function VariableFilletFeatureData(ByVal edge As Object, ByVal radii As Variant, ByVal options As Long) As Object
    ' Round 5: both FeatureFillet3 shapes returned nothing (P04d/e). Feature-data
    ' route: CreateDefinition(swFmFillet) -> ISimpleFilletFeatureData2, Initialize
    ' (swFeatureFilletType_VariableRadius), the edge, one SetRadius per end-vertex
    ' item. The item-to-vertex mapping is checked, never assumed.
    Dim filletData As Object, edgeArray(0) As Object, edgeList As Variant, count As Long, index As Long
    Dim filletItem As Object, point As Variant, ends(1) As Object, endRadius(1) As Double, matched As Long, k As Long
    Dim assigned(1) As Boolean, failure As String, firstCount As Long, accessed As Boolean, failureNumber As Long
    RecordMitigation "fillet-variable-featuredata", True, True
    endRadius(0) = radii(LBound(radii)): endRadius(1) = radii(LBound(radii) + 1)
    callInputs = callInputs & "; doc-example retry (options 195, arrays 0) also returned no feature; featuredata: Type=VariableRadius edge radii(m) start,end=" & NumberList(Array(endRadius(0), endRadius(1)))
    If (options And 4) <> 0 Then Err.Raise 5, , "Variable fillet feature data has no transition-type member (ISimpleFilletFeatureData2); the straight transition cannot be set on this route (" & callInputs & ")"
    doc.ClearSelection2 True
    Set filletData = doc.FeatureManager.CreateDefinition(swFmFillet)
    If filletData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmFillet) returned nothing: " & callInputs
    If Not filletData.Initialize(swFeatureFilletType_VariableRadius) Then Err.Raise 5, , "ISimpleFilletFeatureData2.Initialize(VariableRadius) returned False: " & callInputs
    Set edgeArray(0) = edge
    edgeList = edgeArray
    filletData.Edges = edgeList
    count = filletData.FilletItemsCount
    If count <> 2 Then
        ' Round 7 (field, 34.4.0): FilletItemsCount was -1 right after Edges. AccessSelections first, edge set again.
        RecordMitigation "fillet-variable-access-selections", True, True
        firstCount = count
        callInputs = callInputs & "; FilletItemsCount=" & CStr(count) & " right after Edges"
        On Error Resume Next
        accessed = filletData.AccessSelections(doc, Nothing)
        failureNumber = Err.Number
        failure = Err.Description
        Err.Clear
        On Error GoTo 0
        If failureNumber <> 0 Then
            ' Round 8 (field, 34.4.0, P04d/e): "Automation error: the object invoked has disconnected from its clients".
            ' The feature data object is gone after it, no member can read the fillet items of new data without it,
            ' and the other two routes returned no feature: nothing is left to try, so the recipe fails here, with that reason.
            variableFilletDead = "ISimpleFilletFeatureData2.AccessSelections failed with """ & Replace(Replace(failure, vbCr, " "), vbLf, " ") & """ after FilletItemsCount was " & CStr(firstCount) & " right after Edges, FeatureFillet3 returned no feature in both shapes, and the feature data has no other way to reach its fillet items (" & callInputs & ")"
            Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision: " & variableFilletDead
        End If
        callInputs = callInputs & "; AccessSelections returned " & CStr(accessed)
        filletData.Edges = edgeList
        count = filletData.FilletItemsCount
        If count <> 2 Then
            If accessed Then filletData.ReleaseSelectionAccess
            Err.Raise 5, , "Variable fillet feature data reports " & CStr(count) & " fillet items for one edge (" & CStr(firstCount) & " before AccessSelections); two end-vertex items expected (" & callInputs & ")"
        End If
        fallbackSuccesses("fillet-variable-access-selections") = fallbackSuccesses("fillet-variable-access-selections") + 1
    End If
    Set ends(0) = edge.GetStartVertex()
    Set ends(1) = edge.GetEndVertex()
    For index = 0 To count - 1
        Set filletItem = filletData.GetFilletItemAtIndex(index)
        If filletItem Is Nothing Then Err.Raise 5, , "GetFilletItemAtIndex(" & CStr(index) & ") returned nothing"
        On Error Resume Next
        point = filletItem.GetPoint()
        failure = Err.Description
        If Err.Number <> 0 Then point = Empty
        Err.Clear
        On Error GoTo 0
        If Not IsArray(point) Then Err.Raise 5, , "Fillet item " & CStr(index) & " is not a vertex (GetPoint failed: " & failure & "); cannot assign its radius (" & callInputs & ")"
        matched = -1
        For k = 0 To 1
            If PointDistance(point, ends(k).GetPoint()) <= 0.0000001 Then matched = k
        Next k
        If matched < 0 Then Err.Raise 5, , "Fillet item " & CStr(index) & " matches no edge end (" & callInputs & ")"
        If assigned(matched) Then Err.Raise 5, , "Fillet item " & CStr(index) & " repeats an edge end (" & callInputs & ")"
        assigned(matched) = True
        filletData.SetRadius filletItem, endRadius(matched)
    Next index
    If accessed Then filletData.ReleaseSelectionAccess
    Set VariableFilletFeatureData = doc.FeatureManager.CreateFeature(filletData)
    If VariableFilletFeatureData Is Nothing Then
        callInputs = callInputs & "; CreateFeature(ISimpleFilletFeatureData2) returned no feature"
    Else
        fallbackSuccesses("fillet-variable-featuredata") = fallbackSuccesses("fillet-variable-featuredata") + 1
    End If
End Function

Private Function IsFilletCandidate(ByVal name As String) As Boolean
    ' The probe candidates of the variable fillet (VARIABLE_FILLET_CANDIDATES of the Python twin).
    IsFilletCandidate = (name = "fillet3-help-sized-arrays" Or name = "fillet3-edge-plus-control-point" Or name = "featurefillet-edge-plus-control-point" Or name = "createfeature-varfillet-data")
End Function

Private Sub NoteAdd(ByVal text As String)
    ' Append to the probe note; a failed probe keeps it too.
    If Len(probeNote) > 0 Then probeNote = probeNote & "; "
    probeNote = probeNote & text
End Sub

Private Function SelectionDetail() As String
    ' Every selected object as a type letter and its mark (E edge, V vertex, S sketch, R ref curve, F feature, ? other); never fatal.
    Dim total As Long, i As Long, letter As String, shown As String
    On Error Resume Next
    total = doc.SelectionManager.GetSelectedObjectCount2(-1)
    If Err.Number <> 0 Then
        Err.Clear
        SelectionDetail = "sel=?"
        Exit Function
    End If
    For i = 1 To total
        If i > 6 Then Exit For
        Select Case doc.SelectionManager.GetSelectedObjectType3(i, -1)
            Case 1: letter = "E"
            Case 2: letter = "A"
            Case 3: letter = "V"
            Case 9: letter = "S"
            Case 22: letter = "F"
            Case 23: letter = "R"
            Case Else: letter = "?"
        End Select
        If Len(shown) > 0 Then shown = shown & ","
        shown = shown & letter & CStr(doc.SelectionManager.GetSelectedObjectMark(i))
    Next i
    Err.Clear
    SelectionDetail = "sel=" & CStr(total) & ":" & shown
End Function

Private Function VertexText(ByVal vertex As Object) As String
    ' A vertex as (x,y,z) in millimeters; never fatal.
    Dim point As Variant
    On Error Resume Next
    point = vertex.GetPoint()
    If Err.Number <> 0 Or Not IsArray(point) Then
        Err.Clear
        VertexText = "?"
        Exit Function
    End If
    VertexText = "(" & NumberList(Array(point(0) * 1000#, point(1) * 1000#, point(2) * 1000#)) & ")mm"
End Function

Private Function ItemKind(ByVal target As Object) As String
    ' V when the object has a point (a vertex), E when it has a curve (an edge), else ?; never fatal.
    Dim found As Variant
    ItemKind = "?"
    On Error Resume Next
    found = target.GetPoint()
    If Err.Number = 0 Then
        ItemKind = "V"
        Exit Function
    End If
    Err.Clear
    Set found = target.GetCurve()
    If Err.Number = 0 Then ItemKind = "E"
    Err.Clear
End Function

Private Function FilletDataCounts(ByVal edge As Object) As String
    ' FilletItemsCount of throw-away variable-fillet feature filletData after each step (never AccessSelections, never CreateFeature); never fatal.
    Dim filletData As Object, item As Object, edgeArray(0) As Object, edgeList As Variant, text As String
    On Error Resume Next
    Set filletData = doc.FeatureManager.CreateDefinition(swFmFillet)
    If Err.Number <> 0 Or filletData Is Nothing Then
        FilletDataCounts = "items ERR " & Left$(Err.Description, 60)
        Err.Clear
        Exit Function
    End If
    text = "init=" & YesNo(filletData.Initialize(swFeatureFilletType_VariableRadius))
    text = text & " n0=" & CStr(filletData.FilletItemsCount)
    filletData.IsMultipleRadius = True
    text = text & " n1=" & CStr(filletData.FilletItemsCount)
    Set edgeArray(0) = edge
    edgeList = edgeArray
    filletData.Edges = edgeList
    text = text & " n2=" & CStr(filletData.FilletItemsCount)
    Set item = filletData.GetFilletItemAtIndex(0)
    If item Is Nothing Then
        text = text & " item0=none"
    Else
        text = text & " item0=" & ItemKind(item)
    End If
    If Err.Number <> 0 Then text = text & " ERR " & Left$(Err.Description, 60)
    Err.Clear
    FilletDataCounts = "items " & text
End Function

Private Sub FilletStepNote(ByRef steps As String, ByVal label As String)
    ' Append "label=ok" or "label=ERR" to steps from the current error state, then clear it; never fatal.
    If Len(steps) > 0 Then steps = steps & " "
    If Err.Number <> 0 Then
        steps = steps & label & "=ERR"
    Else
        steps = steps & label & "=ok"
    End If
    Err.Clear
End Sub

Private Function FilletVarDataRoute(ByVal vertex0 As Object, ByVal vertex1 As Object, ByVal startRadius As Double, ByVal endRadius As Double) As Object
    ' Round 15 candidate createfeature-varfillet-data (the Python twin's variable_fillet_varfilletdata): CreateDefinition(swFmVarFillet) is
    ' IVariableFilletFeatureData2 (no Edges setter: the edge is the selection at mark 1), SetRadius on the two END VERTICES, then CreateFeature.
    ' Never ModifyDefinition, never AccessSelections; never fatal.
    Dim varFilletData As Object, steps As String, count As Long, created As Object
    Dim radius0 As Double, radius1 As Double
    On Error Resume Next
    Err.Clear
    Set varFilletData = doc.FeatureManager.CreateDefinition(swFmVarFillet)
    If Err.Number <> 0 Or varFilletData Is Nothing Then
        NoteAdd "def=none " & Left$(Err.Description, 40)
        Err.Clear
        Exit Function
    End If
    count = -9
    count = varFilletData.FilletEdgeCount
    steps = "ne=" & CStr(count)
    Err.Clear
    varFilletData.DefaultRadius = startRadius
    FilletStepNote steps, "dr"
    varFilletData.SetRadius vertex0, startRadius
    FilletStepNote steps, "r0"
    varFilletData.SetRadius vertex1, endRadius
    FilletStepNote steps, "r1"
    radius0 = varFilletData.GetRadius(vertex0) * 1000#
    radius1 = varFilletData.GetRadius(vertex1) * 1000#
    steps = steps & " rb=" & CStr(Round(radius0, 4)) & "/" & CStr(Round(radius1, 4))
    Err.Clear
    NoteAdd steps
    Set created = doc.FeatureManager.CreateFeature(varFilletData)
    If Err.Number <> 0 Then
        NoteAdd "cf=ERR " & Left$(Err.Description, 40)
        Err.Clear
        Exit Function
    End If
    Set FilletVarDataRoute = created
End Function

Private Function FilletControlPoint(ByVal vertex0 As Object, ByVal vertex1 As Object) As String
    ' Round 15: one control point reference on the selected edge, its midpoint, at mark 256 (FeatureFillet3 help). Returns True/False/ERR for the note; never fatal.
    Dim p0 As Variant, p1 As Variant, picked As Boolean
    On Error Resume Next
    p0 = vertex0.GetPoint()
    p1 = vertex1.GetPoint()
    picked = doc.Extension.SelectByID2("", "EDGE", (p0(0) + p1(0)) / 2#, (p0(1) + p1(1)) / 2#, (p0(2) + p1(2)) / 2#, True, 256, Nothing, 0)
    If Err.Number <> 0 Then
        FilletControlPoint = "ERR"
    Else
        FilletControlPoint = YesNo(picked)
    End If
    Err.Clear
End Function

Private Function VariableFilletCandidate(ByVal edge As Object, ByVal radii As Variant, ByVal straight As Long) As Object
    ' Round 15 probe candidates for P04d/e (the VARIABLE_FILLET_CANDIDATES of the Python twin): FeatureFillet3 with the help example's array shapes,
    ' FeatureFillet3 and FeatureFillet with one control point on the edge at mark 256, and CreateDefinition(swFmVarFillet) + CreateFeature.
    ' Nothing here edits existing feature data or reads fillet selections. Everything learned goes into the probe note, which a failure keeps.
    Dim feature As Object, newest As Object, vertices(1) As Object, options As Long
    Dim startRadius As Double, endRadius As Double, middle As Double, chosen As String, beforeName As String, returnText As String
    Dim pairZero(1) As Double, onePoint(0) As Double, oneZero(0) As Double, zeroPair As Variant, zeroOne As Variant, pointRadius As Variant
    chosen = probeCandidate
    startRadius = radii(LBound(radii)): endRadius = radii(LBound(radii) + 1)
    middle = (startRadius + endRadius) / 2#
    options = 1 Or 4 Or 64 Or 128
    callInputs = "candidate=" & chosen & " radii(m) start,end=" & NumberList(Array(startRadius, endRadius)) & " options=" & CStr(options)
    probeNote = ""
    Set vertices(0) = edge.GetStartVertex()
    Set vertices(1) = edge.GetEndVertex()
    NoteAdd chosen & " v0=" & VertexText(vertices(0)) & " v1=" & VertexText(vertices(1))
    beforeName = NewestName()
    returnText = "none"
    doc.ClearSelection2 True
    Pick edge, False, 1
    If chosen = "createfeature-varfillet-data" Then
        Set feature = FilletVarDataRoute(vertices(0), vertices(1), startRadius, endRadius)
    Else
        If chosen <> "fillet3-help-sized-arrays" Then NoteAdd "cp=" & FilletControlPoint(vertices(0), vertices(1))
        NoteAdd "before call " & SelectionDetail()
        pairZero(0) = 0#: pairZero(1) = 0#
        zeroPair = pairZero
        oneZero(0) = 0#
        zeroOne = oneZero
        onePoint(0) = middle
        pointRadius = onePoint
        Select Case chosen
            Case "fillet3-help-sized-arrays"
                Set feature = doc.FeatureManager.FeatureFillet3(options, startRadius, 0.0000001, 0#, 1, 0, 0, (radii), (zeroPair), (zeroPair), (zeroPair), Empty, Empty, Empty)
            Case "fillet3-edge-plus-control-point"
                Set feature = doc.FeatureManager.FeatureFillet3(options, startRadius, 0.0000001, 0#, 1, 0, 0, (radii), (zeroPair), (zeroPair), Empty, (pointRadius), (zeroOne), (zeroOne))
            Case "featurefillet-edge-plus-control-point"
                Set feature = doc.FeatureManager.FeatureFillet(options, startRadius, 1, 0, (radii), Empty, (pointRadius))
            Case Else
                Err.Raise 5, , "Unknown variable fillet candidate " & chosen
        End Select
    End If
    If Not feature Is Nothing Then returnText = "feature"
    NoteAdd "ret=" & returnText
    If feature Is Nothing Then
        ' A call that returns nothing may still have made the feature: the newest one decides.
        Set newest = NewestFeature()
        If Not newest Is Nothing Then
            If newest.Name <> beforeName And InStr(LCase$(newest.GetTypeName2()), "fillet") > 0 Then
                NoteAdd "newest=" & newest.Name
                Set feature = newest
            End If
        End If
    End If
    Set VariableFilletCandidate = feature
End Function

Private Function YesNo(ByVal value As Boolean) As String
    If value Then
        YesNo = "True"
    Else
        YesNo = "False"
    End If
End Function

Private Sub SelectFeature(ByVal target As Object, ByVal append As Boolean, ByVal mark As Long, ByVal label As String, ByVal byNameType As String)
    ' Round 9: confirm a tree feature's selection by the selection count, not by Select2's return value; the fallback
    ' selects it by name and type (a helix is REFERENCECURVES) with SelectByID2.
    Dim before As Long, after As Long, selected As Boolean
    If append Then before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    selected = target.Select2(append, mark)
    after = doc.SelectionManager.GetSelectedObjectCount2(-1)
    If selected Or after = before + 1 Then
        If Not selected Then
            RecordMitigation "feature-select2-false-but-selected", True, True
            fallbackSuccesses("feature-select2-false-but-selected") = fallbackSuccesses("feature-select2-false-but-selected") + 1
        End If
        Exit Sub
    End If
    If Len(byNameType) > 0 Then
        RecordMitigation "feature-select-by-name", True, True
        doc.Extension.SelectByID2 target.Name, byNameType, 0#, 0#, 0#, append, mark, Nothing, 0
        If doc.SelectionManager.GetSelectedObjectCount2(-1) = before + 1 Then
            fallbackSuccesses("feature-select-by-name") = fallbackSuccesses("feature-select-by-name") + 1
            Exit Sub
        End If
    End If
    Err.Raise 5, , label & " selection failed" & SelectionSummary()
End Sub

Private Function SelectStartPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double) As String
    ' The helix start as the second selection: SelectByID2 at its coordinates, by the first point type that selects.
    Dim kinds As Variant, i As Long, before As Long, grew As Long, returned As Boolean, tried As String
    kinds = Array("VERTEX", "POINT", "EXTSKETCHPOINT")
    For i = 0 To UBound(kinds)
        before = doc.SelectionManager.GetSelectedObjectCount2(-1)
        returned = doc.Extension.SelectByID2("", CStr(kinds(i)), x, y, z, True, 1, Nothing, 0)
        grew = doc.SelectionManager.GetSelectedObjectCount2(-1) - before
        tried = tried & CStr(kinds(i)) & " returned " & YesNo(returned) & ", selected " & CStr(grew) & "; "
        If grew = 1 Then
            If i > 0 Then
                RecordMitigation "start-point-select-type", True, True
                fallbackSuccesses("start-point-select-type") = fallbackSuccesses("start-point-select-type") + 1
            End If
            SelectStartPoint = CStr(kinds(i))
            Exit Function
        End If
    Next i
    Err.Raise 5, , "The helix start point could not be selected at (" & NumberList(Array(x * 1000#, y * 1000#, z * 1000#)) & ") mm (" & tried & ")" & SelectionSummary()
End Function

Private Function NewFeatureAfter(ByVal beforeName As String, ByVal apiName As String, ByVal wanted As String, ByVal candidate As Object, ByVal detail As String) As Object
    ' The feature an API call just created, or an explicit failure when it created none of the wanted kind.
    Dim made As Object, typeName As String, found As Boolean, piece As Variant, shown As String
    If candidate Is Nothing Then
        Set made = NewestFeature()
    Else
        Set made = candidate
    End If
    If made Is Nothing Then Err.Raise 5, , apiName & " created no " & wanted & " feature (the part has no features)"
    typeName = made.GetTypeName2()
    shown = made.Name
    For Each piece In Split(LCase$(wanted), "|")
        If InStr(1, LCase$(typeName), CStr(piece), vbBinaryCompare) > 0 Then found = True
    Next piece
    If shown = beforeName Or Not found Then
        step = currentIdentity & ": NewFeatureAfter " & apiName
        Err.Raise 5, , apiName & " created no " & Replace(wanted, "|", " or ") & " feature (the newest feature is " & typeName & " '" & shown & "')" & detail & SelectionSummary()
    End If
    Set NewFeatureAfter = made
End Function

Private Function NewestName() As String
    Dim made As Object
    Set made = NewestFeature()
    If Not made Is Nothing Then NewestName = made.Name
End Function

Private Sub NoteFalseCall(ByVal callName As String, ByVal returned As Boolean)
    If returned Then Exit Sub
    RecordMitigation "variable-helix-call-returned-false", False, True
    AppendLog currentFolder, currentIdentity, "helix", 0, 0, callName & " returned False; continuing, the helix feature and its read-back decide"
End Sub

Private Sub HelixReadBack(ByVal helix As Object, ByVal expected As Variant, ByVal label As String, ByVal wantVariable As Boolean, ByVal regionCount As Long)
    ' Log the definition SolidWorks shows (Height, Pitch, Revolution ...), then fail if it differs from the recipe.
    ' expected = Array(height m, pitch m, revolutions); -1 means not checked.
    Dim helixData As Object, text As String, problems As String, pitchCount As String, variableFlag As Boolean
    Set helixData = helix.GetDefinition()
    If helixData Is Nothing Then
        AppendLog currentFolder, currentIdentity, "helix read-back", 0, 0, label & ": the helix definition is unavailable (IFeature.GetDefinition returned nothing)"
        Exit Sub
    End If
    pitchCount = "n/a"
    If wantVariable Then
        pitchCount = "unreadable"
        On Error Resume Next
        pitchCount = CStr(helixData.PitchCount)
        If Err.Number <> 0 Then pitchCount = "unreadable"
        Err.Clear
        On Error GoTo 0
    End If
    variableFlag = helixData.VariablePitch
    text = label & ": DefinedBy=" & CStr(helixData.DefinedBy) & " Height=" & NumberList(Array(helixData.Height * 1000#)) & " mm Pitch=" & NumberList(Array(helixData.Pitch * 1000#)) & _
        " mm Revolution=" & NumberList(Array(helixData.Revolution)) & " StartingAngle=" & NumberList(Array(helixData.StartingAngle * 180# / 3.14159265358979)) & _
        " deg Clockwise=" & YesNo(helixData.Clockwise) & " ReverseDirection=" & YesNo(helixData.ReverseDirection) & " Taper=" & YesNo(helixData.Taper) & _
        " TaperAngle=" & NumberList(Array(helixData.TaperAngle * 180# / 3.14159265358979)) & " deg TaperOutward=" & YesNo(helixData.TaperOutward) & _
        " VariablePitch=" & YesNo(variableFlag) & " PitchCount=" & pitchCount
    AppendLog currentFolder, currentIdentity, "helix read-back", 0, 0, text
    If expected(0) >= 0# Then
        If Abs(helixData.Height - expected(0)) > 0.000000001 Then problems = problems & "; Height " & NumberList(Array(helixData.Height * 1000#)) & ", expected " & NumberList(Array(expected(0) * 1000#))
    End If
    If expected(1) >= 0# Then
        If Abs(helixData.Pitch - expected(1)) > 0.000000001 Then problems = problems & "; Pitch " & NumberList(Array(helixData.Pitch * 1000#)) & ", expected " & NumberList(Array(expected(1) * 1000#))
    End If
    If expected(2) >= 0# Then
        If Abs(helixData.Revolution - expected(2)) > 0.000001 Then problems = problems & "; Revolution " & NumberList(Array(helixData.Revolution)) & ", expected " & NumberList(Array(expected(2)))
    End If
    If wantVariable And Not variableFlag Then problems = problems & "; VariablePitch False, expected a variable-pitch helix"
    If wantVariable And IsNumeric(pitchCount) Then
        If CLng(pitchCount) <> regionCount Then problems = problems & "; PitchCount " & pitchCount & ", expected " & CStr(regionCount) & " regions"
    End If
    If Len(problems) > 0 Then Err.Raise 5, , "The " & label & " SolidWorks built differs from the recipe:" & Mid$(problems, 2) & " (" & text & ")"
End Sub

Private Function BuildHelix(ByVal sketchFeature As Object, ByVal defined As Long, ByVal reverse As Boolean, ByVal clockwise As Boolean, ByVal tapered As Boolean, ByVal outward As Boolean, ByVal height As Double, ByVal pitch As Double, ByVal revolutions As Double, ByVal taper As Double, ByVal startAngle As Double, ByVal expected As Variant, ByVal label As String) As Object
    ' IModelDoc2.InsertHelix (a Sub; meters and radians) with the circle sketch selected; then find the new feature.
    Dim beforeName As String, made As Object
    doc.ClearSelection2 True
    SelectFeature sketchFeature, False, 0, "Helix sketch", ""
    beforeName = NewestName()
    doc.InsertHelix reverse, clockwise, tapered, outward, defined, height, pitch, revolutions, taper, startAngle
    Set made = NewFeatureAfter(beforeName, "InsertHelix", "helix|spiral", Nothing, "")
    HelixReadBack made, expected, label, False, 0
    Set BuildHelix = made
End Function

Private Function BuildVariableHelix(ByVal sketchFeature As Object, ByVal reverse As Boolean, ByVal clockwise As Boolean, ByVal startAngle As Double, ByVal regions As Variant, ByVal label As String) As Object
    ' regions = Array(revolutions, pitch, diameter, ...) per region, meters. Round 13 candidates (see VARIABLE_HELIX_CANDIDATES): the first region as a
    ' plain segment, FirstPitchAndDiameter before Insert, and Helixdef HeightAndRevolution with the sketch picked by name and a rebuild before End.
    ' Every call is guarded (never fatal) and its return goes into the probe note, with the selection state before End.
    Dim beforeName As String, candidate As Object, made As Object, i As Long, chosen As String, defined As Long
    Dim total As Double, returns As String, editing As String
    chosen = probeCandidate
    If Not IsVariableCandidate(chosen) Then chosen = "segments-only-height-pitch"
    If chosen = "height-revolution-rebuild" Then defined = swHelixDefinedBy_HeightAndRevolution Else defined = swHelixDefinedBy_HeightAndPitch
    doc.ClearSelection2 True
    If chosen = "height-revolution-rebuild" Then
        doc.Extension.SelectByID2 sketchFeature.Name, "SKETCH", 0#, 0#, 0#, False, 0, Nothing, 0
        If doc.SelectionManager.GetSelectedObjectCount2(-1) <> 1 Then Err.Raise 5, , "The helix sketch """ & sketchFeature.Name & """ could not be selected by name" & SelectionSummary()
    Else
        SelectFeature sketchFeature, False, 0, "Helix sketch", ""
    End If
    beforeName = NewestName()
    probeNote = ""
    NoteAdd chosen & ": Helixdef " & CStr(defined)
    If chosen = "first-pitch-before-insert" Then returns = "F=" & HelixFirstCall(regions(1), regions(2))
    If Len(returns) > 0 Then returns = returns & " "
    returns = returns & "I=" & HelixInsertCall(reverse, clockwise, defined, startAngle)
    If chosen = "segments-only-height-pitch" Then
        ' The first region as an ordinary segment at height 0.
        returns = returns & " S0=" & HelixSegmentCall(0#, regions(2), regions(1))
    ElseIf chosen <> "first-pitch-before-insert" Then
        returns = returns & " F=" & HelixFirstCall(regions(1), regions(2))
    End If
    For i = 1 To (UBound(regions) + 1) \ 3 - 1
        total = total + (regions(3 * (i - 1) + 1) + regions(3 * i + 1)) / 2# * (regions(3 * i) - regions(3 * (i - 1)))
        returns = returns & " S" & CStr(i) & "=" & HelixSegmentCall(total, regions(3 * i + 2), regions(3 * i + 1))
    Next i
    NoteAdd returns
    If chosen = "height-revolution-rebuild" Then NoteAdd "rebuild=" & HelixRebuildCall()
    editing = "?"
    On Error Resume Next
    If doc.SketchManager.ActiveSketch Is Nothing Then editing = "no" Else editing = "yes"
    Err.Clear
    On Error GoTo 0
    NoteAdd SelectionDetail() & " edit=" & editing & " newest=" & NewestName()
    Set candidate = doc.FeatureManager.EndVariablePitchHelix()
    NoteAdd "End=" & IIf(candidate Is Nothing, "none", "feature")
    Set made = NewFeatureAfter(beforeName, "EndVariablePitchHelix", "helix|spiral", candidate, "")
    HelixReadBack made, Array(-1#, -1#, -1#), label, True, (UBound(regions) + 1) \ 3
    Set BuildVariableHelix = made
End Function

Private Function HelixReturnText(ByVal callName As String, ByVal returned As Variant, ByVal failed As Boolean) As String
    ' T / F / - (nothing) for a Boolean API return, ERR for a call that raised; a False return is noted like the old sequence did.
    If failed Then
        HelixReturnText = "ERR"
    ElseIf IsEmpty(returned) Then
        HelixReturnText = "-"
    ElseIf CBool(returned) Then
        HelixReturnText = "T"
    Else
        HelixReturnText = "F"
        NoteFalseCall callName, False
    End If
End Function

Private Function HelixInsertCall(ByVal reverse As Boolean, ByVal clockwise As Boolean, ByVal defined As Long, ByVal startAngle As Double) As String
    Dim returned As Variant, failed As Boolean
    On Error Resume Next
    returned = doc.FeatureManager.InsertVariablePitchHelix(reverse, clockwise, defined, startAngle)
    failed = (Err.Number <> 0)
    Err.Clear
    On Error GoTo 0
    HelixInsertCall = HelixReturnText("InsertVariablePitchHelix", returned, failed)
End Function

Private Function HelixFirstCall(ByVal pitch As Double, ByVal diameter As Double) As String
    Dim returned As Variant, failed As Boolean
    On Error Resume Next
    returned = doc.FeatureManager.AddVariablePitchHelixFirstPitchAndDiameter(pitch, diameter)
    failed = (Err.Number <> 0)
    Err.Clear
    On Error GoTo 0
    HelixFirstCall = HelixReturnText("AddVariablePitchHelixFirstPitchAndDiameter", returned, failed)
End Function

Private Function HelixSegmentCall(ByVal height As Double, ByVal diameter As Double, ByVal pitch As Double) As String
    Dim returned As Variant, failed As Boolean
    On Error Resume Next
    returned = doc.FeatureManager.AddVariablePitchHelixSegment(height, diameter, pitch)
    failed = (Err.Number <> 0)
    Err.Clear
    On Error GoTo 0
    HelixSegmentCall = HelixReturnText("AddVariablePitchHelixSegment", returned, failed)
End Function

Private Function HelixRebuildCall() As String
    Dim returned As Variant, failed As Boolean
    On Error Resume Next
    returned = doc.ForceRebuild3(True)
    failed = (Err.Number <> 0)
    Err.Clear
    On Error GoTo 0
    HelixRebuildCall = HelixReturnText("ForceRebuild3", returned, failed)
End Function

Private Function IsVariableCandidate(ByVal name As String) As Boolean
    ' The probe candidates of the variable-pitch helix (the plane candidates share a recipe with it, W01h).
    IsVariableCandidate = (name = "segments-only-height-pitch" Or name = "first-pitch-before-insert" Or name = "height-revolution-rebuild")
End Function

Private Sub CurveStart(ByVal curveFeature As Object)
    ' The start point and unit tangent (meters) of a helix or spiral, evaluated on the curve SolidWorks built: the feature's
    ' IReferenceCurve, its first edge's ICurve at the start parameter (ICurve.GetEndParams, ICurve.Evaluate2 with one derivative).
    Dim reference As Object, firstEdge As Object, curveObject As Object, startParameter As Double, endParameter As Double
    Dim closedFlag As Boolean, periodicFlag As Boolean, values As Variant, length As Double, i As Long, first As Long
    Set reference = curveFeature.GetSpecificFeature2()
    Require reference, "The helix feature has no reference curve (GetSpecificFeature2 returned nothing)"
    Set firstEdge = reference.GetFirstSegment()
    Require firstEdge, "The helix has no first segment (IReferenceCurve.GetFirstSegment returned nothing)"
    Set curveObject = firstEdge.GetCurve()
    Require curveObject, "The helix edge has no curve (IEdge.GetCurve returned nothing)"
    curveObject.GetEndParams startParameter, endParameter, closedFlag, periodicFlag
    values = curveObject.Evaluate2(startParameter, 1)
    If Not IsArray(values) Then Err.Raise 5, , "ICurve.Evaluate2 returned nothing"
    first = LBound(values)
    If UBound(values) - first < 5 Then Err.Raise 5, , "ICurve.Evaluate2 returned " & CStr(UBound(values) - first + 1) & " values at the start parameter, expected the point and its first derivative"
    For i = 0 To 2
        helixStart(i) = CDbl(values(first + i))
        helixTangent(i) = CDbl(values(first + 3 + i))
    Next i
    length = Sqr(helixTangent(0) ^ 2 + helixTangent(1) ^ 2 + helixTangent(2) ^ 2)
    If length < 0.000000000001 Then Err.Raise 5, , "The helix has no tangent at its start parameter"
    For i = 0 To 2
        helixTangent(i) = helixTangent(i) / length
    Next i
    helixStartKnown = True
End Sub

Private Function CurveEdge(ByVal curveFeature As Object, ByVal wantLast As Boolean) As Object
    ' The first edge of a helix or spiral, or its last (IReferenceCurve.GetFirstSegment, then GetNextSegment up to GetSegmentCount).
    Dim reference As Object, edge As Object, count As Long, i As Long
    Set reference = curveFeature.GetSpecificFeature2()
    Require reference, "The helix feature has no reference curve (GetSpecificFeature2 returned nothing)"
    Set edge = reference.GetFirstSegment()
    Require edge, "The helix has no first segment (IReferenceCurve.GetFirstSegment returned nothing)"
    If wantLast Then
        count = reference.GetSegmentCount()
        For i = 2 To count
            Set edge = reference.GetNextSegment()
            Require edge, "The helix has no segment " & CStr(i) & " (IReferenceCurve.GetNextSegment returned nothing)"
        Next i
    End If
    Set CurveEdge = edge
End Function

Private Sub CurveEnd(ByVal curveFeature As Object)
    ' The end point and unit tangent (meters) of the last segment of a helix or spiral, at its end parameter. Not fatal when unavailable.
    Dim lastEdge As Object, curveObject As Object, startParameter As Double, endParameter As Double, closedFlag As Boolean, periodicFlag As Boolean
    Dim values As Variant, length As Double, i As Long, first As Long
    helixEndKnown = False
    On Error GoTo Unavailable
    Set lastEdge = CurveEdge(curveFeature, True)
    Set curveObject = lastEdge.GetCurve()
    Require curveObject, "The helix edge has no curve (IEdge.GetCurve returned nothing)"
    curveObject.GetEndParams startParameter, endParameter, closedFlag, periodicFlag
    values = curveObject.Evaluate2(endParameter, 1)
    If Not IsArray(values) Then Err.Raise 5, , "ICurve.Evaluate2 returned nothing at the end parameter"
    first = LBound(values)
    If UBound(values) - first < 5 Then Err.Raise 5, , "ICurve.Evaluate2 returned too few values at the end parameter"
    For i = 0 To 2
        helixEnd(i) = CDbl(values(first + i))
        helixEndTangent(i) = CDbl(values(first + 3 + i))
    Next i
    length = Sqr(helixEndTangent(0) ^ 2 + helixEndTangent(1) ^ 2 + helixEndTangent(2) ^ 2)
    If length < 0.000000000001 Then Err.Raise 5, , "The helix has no usable tangent at its end parameter"
    For i = 0 To 2
        helixEndTangent(i) = helixEndTangent(i) / length
    Next i
    helixEndKnown = True
    Exit Sub
Unavailable:
    helixEndKnown = False
    AppendLog currentFolder, currentIdentity, "helix end", 0, 0, "the curve end is unavailable (" & Err.Description & ")"
End Sub

Private Function SelectEdgeVertex(ByVal curveFeature As Object, ByVal wantEnd As Boolean) As String
    ' The start vertex of the first edge, or the end vertex of the last edge, selected by object (IVertex.Select4, mark 1): no view ray,
    ' so it cannot pick the other end of a helix that stands over its start.
    Dim edge As Object, vertex As Object, selectData As Object, before As Long
    Set edge = CurveEdge(curveFeature, wantEnd)
    If wantEnd Then
        Set vertex = edge.GetEndVertex()
    Else
        Set vertex = edge.GetStartVertex()
    End If
    Require vertex, "The helix edge has no vertex at that end"
    Set selectData = doc.SelectionManager.CreateSelectData()
    selectData.Mark = 1
    before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    vertex.Select4 True, selectData
    If doc.SelectionManager.GetSelectedObjectCount2(-1) <> before + 1 Then Err.Raise 5, , "The vertex of the helix could not be selected" & SelectionSummary()
    If wantEnd Then
        SelectEdgeVertex = "end vertex of the curve edge selected by object"
    Else
        SelectEdgeVertex = "start vertex of the curve edge selected by object"
    End If
End Function

Private Sub SelectSweepPath(ByVal curveFeature As Object)
    ' The helix as the sweep path (mark 4): the feature (as before), by name (SelectByID2 REFERENCECURVES), or every edge segment. Round 11:
    ' the sweep of W01b followed half a turn of four; the mode is the part of the probe candidate after the plus sign.
    Dim mode As String, before As Long, reference As Object, edge As Object, selectData As Object, count As Long, i As Long
    If PlaneHas("path-by-name") Then
        mode = "path-by-name"
    ElseIf PlaneHas("path-segments") Then
        mode = "path-segments"
    End If
    before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    If mode = "path-by-name" Then
        doc.Extension.SelectByID2 curveFeature.Name, "REFERENCECURVES", 0#, 0#, 0#, True, 4, Nothing, 0
        If doc.SelectionManager.GetSelectedObjectCount2(-1) <> before + 1 Then Err.Raise 5, , "The sweep path " & curveFeature.Name & " could not be selected by name" & SelectionSummary()
        AppendLog currentFolder, currentIdentity, "sweep path", 0, 0, "the helix selected by name"
    ElseIf mode = "path-segments" Then
        Set reference = curveFeature.GetSpecificFeature2()
        Require reference, "The helix feature has no reference curve (GetSpecificFeature2 returned nothing)"
        count = reference.GetSegmentCount()
        If count < 1 Then count = 1
        Set edge = reference.GetFirstSegment()
        For i = 1 To count
            Require edge, "The helix has no segment " & CStr(i)
            Set selectData = doc.SelectionManager.CreateSelectData()
            selectData.Mark = 4
            edge.Select4 True, selectData
            If i < count Then Set edge = reference.GetNextSegment()
        Next i
        If doc.SelectionManager.GetSelectedObjectCount2(-1) <> before + count Then Err.Raise 5, , "The " & CStr(count) & " edge segments of the sweep path could not all be selected" & SelectionSummary()
        AppendLog currentFolder, currentIdentity, "sweep path", 0, 0, CStr(count) & " edge segment(s) of the helix selected"
    Else
        SelectFeature curveFeature, True, 4, "Sweep path", "REFERENCECURVES"
    End If
End Sub

Private Function SweepAlongHelix(ByVal profileFeature As Object, ByVal curveFeature As Object) As Object
    ' Round 13 (W01): the tube along a helix by the probe candidate's route: InsertProtrusionSwept3 (the profile at mark 1, the path at mark 4), the same
    ' through IFeatureManager.CreateDefinition(swFmSweep) and CreateFeature (featuredata), or InsertProtrusionSwept4 with a circular profile on the path
    ' alone (circular-profile). Then the diagnostics of the swept body go into the probe note.
    Dim made As Object, sweepData As Object
    If Not PlaneHas("circular-profile") Then
        If Not profileFeature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
    End If
    SelectSweepPath curveFeature
    If PlaneHas("circular-profile") Then
        If profileCircleRadius <= 0# Then Err.Raise 5, , "The profile circle radius is unknown"
        Set made = doc.FeatureManager.InsertProtrusionSwept4(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True, True, profileCircleRadius * 2#, 0)
    ElseIf PlaneHas("featuredata") Then
        Set sweepData = doc.FeatureManager.CreateDefinition(swFmSweep)
        Require sweepData, "CreateDefinition(swFmSweep) returned nothing"
        sweepData.TwistControlType = 0
        sweepData.Merge = True
        sweepData.FeatureScope = True
        sweepData.AutoSelect = True
        sweepData.MergeSmoothFaces = True
        Set made = doc.FeatureManager.CreateFeature(sweepData)
    Else
        Set made = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
    End If
    If IsPlaneCandidate(probeCandidate) And Not made Is Nothing Then
        DiagEndFaces
        NoteProbe
    End If
    Set SweepAlongHelix = made
End Function

Private Function IsPlaneCandidate(ByVal name As String) As Boolean
    ' Round 13: a plane candidate is a base (edge-start-vertex, edge-end-vertex, curve-start-vertex) with modifiers after plus signs.
    Dim baseName As String
    baseName = name
    If InStr(name, "+") > 0 Then baseName = Left$(name, InStr(name, "+") - 1)
    IsPlaneCandidate = (baseName = "edge-start-vertex" Or baseName = "edge-end-vertex" Or baseName = "curve-start-vertex")
End Function

Private Function PlaneBase() As String
    ' The base of the plane candidate in progress: the part before the first plus sign ("" outside a plane candidate).
    PlaneBase = ""
    If Not IsPlaneCandidate(probeCandidate) Then Exit Function
    PlaneBase = probeCandidate
    If InStr(probeCandidate, "+") > 0 Then PlaneBase = Left$(probeCandidate, InStr(probeCandidate, "+") - 1)
End Function

Private Function PlaneHas(ByVal modifier As String) As Boolean
    ' True when the plane candidate in progress carries the modifier (no-pierce, featuredata, circular-profile, path-segments, path-by-name).
    PlaneHas = False
    If IsPlaneCandidate(probeCandidate) Then PlaneHas = (InStr("+" & probeCandidate & "+", "+" & modifier & "+") > 0)
End Function

Private Function NoteNumber(ByVal value As Double) As String
    ' A number for the probe note: four decimals at most, a point as the decimal separator.
    NoteNumber = Replace(CStr(Round(value, 4)), ",", ".")
End Function

Private Function NoteList(ByVal values As Variant) As String
    Dim i As Long, text As String
    For i = LBound(values) To UBound(values)
        If i > LBound(values) Then text = text & ","
        text = text & NoteNumber(CDbl(values(i)))
    Next i
    NoteList = text
End Function

Private Function MatrixInversePoint(ByVal matrix As Variant, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' The model point of a sketch point (the inverse of MatrixPoint; the rotation is orthonormal).
    Dim first As Long, scaleFactor As Double, shifted(2) As Double, result(2) As Double, i As Long, j As Long
    first = LBound(matrix)
    scaleFactor = CDbl(matrix(first + 12))
    shifted(0) = (x - CDbl(matrix(first + 9))) / scaleFactor
    shifted(1) = (y - CDbl(matrix(first + 10))) / scaleFactor
    shifted(2) = (z - CDbl(matrix(first + 11))) / scaleFactor
    For i = 0 To 2
        For j = 0 To 2
            result(i) = result(i) + shifted(j) * CDbl(matrix(first + 3 * i + j))
        Next j
    Next i
    MatrixInversePoint = Array(result(0), result(1), result(2))
End Function

Private Sub DiagReset()
    diagLengthKnown = False
    diagLength = 0#
    diagEdges = 0
    diagStartText = "": diagEndText = "": diagPlaneText = "": diagCentreText = "": diagFacesText = "": diagPierceText = "n/a"
    profileCircleRadius = 0#
End Sub

Private Function DiagnosticsNote() As String
    ' The probe note of a plane candidate, at most 300 characters (ProbeEntry cuts it): helix length and edge count, the curve start and end
    ' with unit tangents, the profile plane (origin, normal, angle to the start tangent in degrees), the circle center, the planar face
    ' centers of the sweep (mm), and the Pierce state.
    Dim text As String
    If diagLengthKnown Then text = "L=" & NoteNumber(diagLength) & " n=" & CStr(diagEdges)
    If Len(diagStartText) > 0 Then text = text & " S=" & diagStartText
    If Len(diagEndText) > 0 Then text = text & " E=" & diagEndText
    If Len(diagPlaneText) > 0 Then text = text & " P=" & diagPlaneText
    If Len(diagCentreText) > 0 Then text = text & " C=" & diagCentreText
    If Len(diagFacesText) > 0 Then text = text & " F=" & diagFacesText
    text = text & " pierce=" & diagPierceText
    DiagnosticsNote = Left$(Trim$(text), 300)
End Function

Private Sub DiagCurveLength(ByVal curveFeature As Object)
    ' Round 13 diagnostic, never fatal: the edge count of the helix and the sum of ICurve.GetLength3 over each edge's end parameters (mm).
    Dim reference As Object, edge As Object, curve As Object, lowParameter As Double, highParameter As Double
    Dim closedFlag As Boolean, periodicFlag As Boolean, total As Double, edgeCount As Long, i As Long
    diagLengthKnown = False
    On Error Resume Next
    Set reference = curveFeature.GetSpecificFeature2()
    If reference Is Nothing Or Err.Number <> 0 Then GoTo Finish
    edgeCount = reference.GetSegmentCount()
    Set edge = reference.GetFirstSegment()
    For i = 1 To edgeCount
        If edge Is Nothing Or Err.Number <> 0 Then GoTo Finish
        Set curve = edge.GetCurve()
        If curve Is Nothing Or Err.Number <> 0 Then GoTo Finish
        curve.GetEndParams lowParameter, highParameter, closedFlag, periodicFlag
        total = total + curve.GetLength3(lowParameter, highParameter)
        If Err.Number <> 0 Then GoTo Finish
        If i < edgeCount Then Set edge = reference.GetNextSegment()
    Next i
    diagLength = total * 1000#
    diagEdges = edgeCount
    diagLengthKnown = True
    AppendLog currentFolder, currentIdentity, "helix length", 0, 0, CStr(diagEdges) & " edge(s), ICurve length " & NoteNumber(diagLength) & " mm"
Finish:
    Err.Clear
End Sub

Private Sub DiagCircleCentre(ByVal circleSegment As Object)
    ' Round 13 diagnostic, never fatal: where the circle center is after the Pierce relation (or without it): sketch coordinates (m) and the
    ' model point behind them (mm), through the sketch's own transform.
    Dim centrePoint As Object, matrix As Variant, model As Variant, sx As Double, sy As Double, sz As Double
    diagCentreText = ""
    On Error Resume Next
    Set centrePoint = circleSegment.GetCenterPoint2()
    If centrePoint Is Nothing Or Err.Number <> 0 Then GoTo Finish
    sx = centrePoint.X
    sy = centrePoint.Y
    sz = centrePoint.Z
    If Err.Number <> 0 Then GoTo Finish
    matrix = TransformValues(doc.SketchManager.ActiveSketch.ModelToSketchTransform)
    If Err.Number <> 0 Then GoTo Finish
    If Not MatrixUsable(matrix) Then GoTo Finish
    model = MatrixInversePoint(matrix, sx, sy, sz)
    diagCentreText = NoteList(Array(CDbl(model(0)) * 1000#, CDbl(model(1)) * 1000#, CDbl(model(2)) * 1000#))
    AppendLog currentFolder, currentIdentity, "circle center", 0, 0, "sketch (m) = " & NoteList(Array(sx, sy, sz)) & "; model (mm) = " & diagCentreText
Finish:
    Err.Clear
End Sub

Private Sub DiagEndFaces()
    ' Round 13 diagnostic, never fatal: the center of the bounding box of every planar face of the swept body (mm), the two end caps of a tube.
    Dim bodies As Variant, body As Object, faces As Variant, face As Object, box As Variant, text As String, count As Long, i As Long, j As Long, first As Long
    diagFacesText = ""
    On Error Resume Next
    bodies = PartDocument(doc).GetBodies2(swSolidBody, False)
    If Err.Number <> 0 Or Not IsArray(bodies) Then GoTo Finish
    For i = LBound(bodies) To UBound(bodies)
        Set body = bodies(i)
        faces = body.GetFaces()
        If Err.Number <> 0 Or Not IsArray(faces) Then GoTo Finish
        For j = LBound(faces) To UBound(faces)
            Set face = faces(j)
            If face.GetSurface().IsPlane() Then
                box = face.GetBox()
                If Err.Number = 0 And IsArray(box) Then
                    first = LBound(box)
                    count = count + 1
                    If count <= 3 Then
                        If Len(text) > 0 Then text = text & ";"
                        text = text & NoteList(Array((CDbl(box(first)) + CDbl(box(first + 3))) * 500#, (CDbl(box(first + 1)) + CDbl(box(first + 4))) * 500#, (CDbl(box(first + 2)) + CDbl(box(first + 5))) * 500#))
                    End If
                End If
                Err.Clear
            End If
            Err.Clear
        Next j
    Next i
    diagFacesText = text
    AppendLog currentFolder, currentIdentity, "end faces", 0, 0, CStr(count) & " planar face(s) at (mm) " & text
Finish:
    Err.Clear
End Sub

Private Sub NoteProbe()
    ' Keep the probe note of a plane candidate current: the build may fail later (the expect.json check), and the note then still tells where things were.
    If IsPlaneCandidate(probeCandidate) Then probeNote = DiagnosticsNote()
End Sub

Private Function SelectSketchPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double) As String
    ' A 3D sketch point at the helix start, selected as the plane's second reference.
    Dim sketchFeature As Object, before As Long, madePoint As Object
    doc.SketchManager.Insert3DSketch True
    callInputs = "coordinates(m)=" & NumberList(Array(x, y, z))
    BeginEntity
    Set madePoint = doc.SketchManager.CreatePoint(x, y, z)
    EndEntity
    Require madePoint, "Sketch point creation failed"
    doc.SketchManager.Insert3DSketch True
    Set sketchFeature = NewestFeature()
    Require sketchFeature, "The 3D sketch of the start point was not created"
    before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    doc.Extension.SelectByID2 "Point1@" & sketchFeature.Name, "EXTSKETCHPOINT", x, y, z, True, 1, Nothing, 0
    If doc.SelectionManager.GetSelectedObjectCount2(-1) <> before + 1 Then Err.Raise 5, , "The 3D sketch point of " & sketchFeature.Name & " could not be selected" & SelectionSummary()
    SelectSketchPoint = "start point selected as EXTSKETCHPOINT on the 3D sketch " & sketchFeature.Name
End Function

Private Function PlaneNormalToCurve(ByVal curveFeature As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Object
    ' A reference plane perpendicular to the curve at its START, read from the curve (the recipe's point is only the expectation: when
    ' SolidWorks starts the helix elsewhere, the plane and the profile circle follow SolidWorks). Round 10 candidates: the start point
    ' selected at the curve's evaluated start, the helix alone with OriginOnCurve, a 3D sketch point at the start.
    Dim beforeName As String, made As Object, summary As String, chosen As String, first As Long, second As Long, how As String, note As String
    DiagReset
    CurveStart curveFeature
    diagStartText = NoteList(Array(helixStart(0) * 1000#, helixStart(1) * 1000#, helixStart(2) * 1000#)) & " t=" & NoteList(Array(helixTangent(0), helixTangent(1), helixTangent(2)))
    note = ""
    If Sqr((helixStart(0) - x) ^ 2 + (helixStart(1) - y) ^ 2 + (helixStart(2) - z) ^ 2) > 0.000001 Then note = "; SolidWorks starts the curve elsewhere, the plane and the profile circle use its start"
    AppendLog currentFolder, currentIdentity, "helix start", 0, 0, "curve start (mm) = " & NumberList(Array(helixStart(0) * 1000#, helixStart(1) * 1000#, helixStart(2) * 1000#)) & _
        "; tangent = " & NumberList(Array(helixTangent(0), helixTangent(1), helixTangent(2))) & "; the recipe expected " & NumberList(Array(x * 1000#, y * 1000#, z * 1000#)) & note
    CurveEnd curveFeature
    If helixEndKnown Then diagEndText = NoteList(Array(helixEnd(0) * 1000#, helixEnd(1) * 1000#, helixEnd(2) * 1000#)) & " t=" & NoteList(Array(helixEndTangent(0), helixEndTangent(1), helixEndTangent(2)))
    DiagCurveLength curveFeature
    chosen = PlaneBase()
    If chosen <> "origin-on-curve" And chosen <> "3d-sketch-point" And chosen <> "curve-start-vertex" And chosen <> "edge-end-vertex" And chosen <> "edge-start-vertex" Then chosen = "curve-start-vertex"
    doc.ClearSelection2 True
    SelectFeature curveFeature, False, 0, "Helix (curve for the plane)", "REFERENCECURVES"
    first = swRefPlaneReferenceConstraint_Perpendicular
    second = swRefPlaneReferenceConstraint_Coincident
    If chosen = "origin-on-curve" Then
        first = swRefPlaneReferenceConstraint_Perpendicular Or swRefPlaneReferenceConstraint_OptionOriginOnCurve
        second = 0
        how = "the helix only, constraint " & CStr(first)
    ElseIf chosen = "3d-sketch-point" Then
        how = SelectSketchPoint(helixStart(0), helixStart(1), helixStart(2))
    ElseIf chosen = "edge-start-vertex" Or chosen = "edge-end-vertex" Then
        how = SelectEdgeVertex(curveFeature, (chosen = "edge-end-vertex"))
    Else
        how = "start point selected as " & SelectStartPoint(helixStart(0), helixStart(1), helixStart(2))
    End If
    AppendLog currentFolder, currentIdentity, "plane", 0, 0, chosen & ": " & how
    NoteProbe
    summary = SelectionSummary()
    beforeName = NewestName()
    Set made = doc.FeatureManager.InsertRefPlane(first, 0#, second, 0#, 0, 0#)
    Set made = NewFeatureAfter(beforeName, "InsertRefPlane", "RefPlane", Nothing, " (perpendicular to the helix, coincident with its start; before the call)" & summary)
    Set PlaneNormalToCurve = made
End Function

Private Function ProfileStartLocal(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' The circle center of a profile on the plane normal to a helix: the helix start SolidWorks built, not the recipe's expected point.
    If helixStartKnown Then
        ProfileStartLocal = LocalPoint(helixStart(0), helixStart(1), helixStart(2))
    Else
        ProfileStartLocal = LocalPoint(x, y, z)
    End If
End Function

Private Sub VerifyProfilePlane()
    ' The sketch plane must contain the helix start and be perpendicular to the helix there (1e-6 m, 1e-4 rad), by the sketch's own
    ' ModelToSketchTransform: the sketch z of the start is 0 and the sketch normal (column 3 of the rotation) is the helix tangent.
    Dim matrix As Variant, localValues As Variant, first As Long, dotValue As Double, angle As Double, farValues As Variant, farAngle As Double, i As Long, originValues As Variant
    If Not helixStartKnown Then Exit Sub
    matrix = TransformValues(doc.SketchManager.ActiveSketch.ModelToSketchTransform)
    If Not MatrixUsable(matrix) Then Err.Raise 5, , "The profile plane transform is unusable, so the plane could not be checked against the helix start"
    localValues = MatrixPoint(matrix, helixStart(0), helixStart(1), helixStart(2))
    first = LBound(matrix)
    dotValue = Abs(CDbl(matrix(first + 2)) * helixTangent(0) + CDbl(matrix(first + 5)) * helixTangent(1) + CDbl(matrix(first + 8)) * helixTangent(2))
    If dotValue > 1# Then dotValue = 1#
    If dotValue < 0.000000000001 Then
        angle = 1.5707963267949
    Else
        angle = Atn(Sqr(1# - dotValue * dotValue) / dotValue)
    End If
    AppendLog currentFolder, currentIdentity, "profile plane", 0, 0, "helix start in the sketch (m) = " & NumberList(Array(CDbl(localValues(0)), CDbl(localValues(1)), CDbl(localValues(2)))) & _
        "; the plane normal is " & NumberList(Array(angle)) & " rad off the helix tangent"
    originValues = MatrixInversePoint(matrix, 0#, 0#, 0#)
    diagPlaneText = NoteList(Array(CDbl(originValues(0)) * 1000#, CDbl(originValues(1)) * 1000#, CDbl(originValues(2)) * 1000#)) & " n=" & NoteList(Array(CDbl(matrix(first + 2)), CDbl(matrix(first + 5)), CDbl(matrix(first + 8)))) & " a=" & NoteNumber(angle * 57.2957795130823)
    NoteProbe
    If Abs(CDbl(localValues(2))) > 0.000001 And helixEndKnown Then
        ' Round 11 (field, W01a/c/d/e/g): the plane went through the curve END (SolidWorks picked the far vertex). A whole number of turns has the
        ' same tangent there, so the plane is still a valid profile plane: put the circle where the plane is, and sweep from there.
        farValues = MatrixPoint(matrix, helixEnd(0), helixEnd(1), helixEnd(2))
        dotValue = Abs(CDbl(matrix(first + 2)) * helixEndTangent(0) + CDbl(matrix(first + 5)) * helixEndTangent(1) + CDbl(matrix(first + 8)) * helixEndTangent(2))
        If dotValue > 1# Then dotValue = 1#
        If dotValue < 0.000000000001 Then
            farAngle = 1.5707963267949
        Else
            farAngle = Atn(Sqr(1# - dotValue * dotValue) / dotValue)
        End If
        AppendLog currentFolder, currentIdentity, "profile plane", 0, 0, "helix END in the sketch (m) = " & NumberList(Array(CDbl(farValues(0)), CDbl(farValues(1)), CDbl(farValues(2)))) & _
            "; the plane normal is " & NumberList(Array(farAngle)) & " rad off the tangent there"
        If Abs(CDbl(farValues(2))) <= 0.000001 Then
            RecordMitigation "profile-plane-through-curve-end", True, True
            fallbackSuccesses("profile-plane-through-curve-end") = fallbackSuccesses("profile-plane-through-curve-end") + 1
            For i = 0 To 2
                helixStart(i) = helixEnd(i)
                helixTangent(i) = helixEndTangent(i)
            Next i
            localValues = farValues
            angle = farAngle
            AppendLog currentFolder, currentIdentity, "profile plane", 0, 0, "the plane passes through the curve END, so the profile circle goes there"
        End If
    End If
    If Abs(CDbl(localValues(2))) > 0.000001 Then Err.Raise 5, , "The profile plane does not contain the helix start: its sketch z is " & NumberList(Array(CDbl(localValues(2)))) & " m at the helix start"
    If angle > 0.0001 Then Err.Raise 5, , "The profile plane is not perpendicular to the helix: its normal is " & NumberList(Array(angle)) & " rad off the helix tangent at the start"
End Sub

Private Sub StartSketchOnFeature(ByVal planeFeature As Object)
    ' A sketch on a plane that is not a principal plane (the plane normal to a helix).
    doc.ClearSelection2 True
    sketchPlane = "on_plane"
    Require planeFeature, "Profile plane was not built"
    SelectFeature planeFeature, False, 0, "Profile plane", ""
    doc.SketchManager.InsertSketch True
    Require doc.SketchManager.ActiveSketch, "Sketch not active after InsertSketch"
End Sub

Private Sub ProfileCentre(ByRef p As Variant)
    ' The circle center in the tilted profile plane must lie in that plane (sketch z = 0); log where it is.
    AppendLog currentFolder, currentIdentity, "profile circle", 0, 0, "center in the profile plane sketch (m) = " & NumberList(Array(CDbl(p(0)), CDbl(p(1)), CDbl(p(2))))
    If Abs(CDbl(p(2))) > 0.000001 Then Err.Raise 5, , "The profile plane does not contain the helix start: its sketch z is " & NumberList(Array(CDbl(p(2)))) & " m at the circle center"
    p(2) = 0#
End Sub

Private Sub PierceCircle(ByVal circleSegment As Object, ByVal curveFeature As Object)
    ' A Pierce relation between the circle center and the helix. The center is already at the helix start (plane
    ' transform), so a relation that cannot be added is logged and skipped, never fatal.
    Dim centrePoint As Object, selectData As Object, held As Long, reason As String
    If PlaneHas("no-pierce") Then
        ' Round 13: the Pierce relation lets the solver move the center to another crossing of the plane with the helix.
        diagPierceText = "off"
        AppendLog currentFolder, currentIdentity, "pierce", 0, 0, "Pierce relation left out (candidate " & probeCandidate & "): the center stays on the plane origin, the helix start"
        Exit Sub
    End If
    diagPierceText = "on"
    On Error GoTo Skipped
    doc.ClearSelection2 True
    Set centrePoint = circleSegment.GetCenterPoint2()
    If centrePoint Is Nothing Then Err.Raise 5, , "The circle center point is unavailable"
    Set selectData = doc.SelectionManager.CreateSelectData()
    selectData.Mark = 0
    centrePoint.Select4 False, selectData
    curveFeature.Select2 True, 0
    held = doc.SelectionManager.GetSelectedObjectCount2(-1)
    If held <> 2 Then Err.Raise 5, , "The selection holds " & CStr(held) & " entities, expected the center and the helix"
    doc.SketchAddConstraints "sgATPIERCE"
    AppendLog currentFolder, currentIdentity, "pierce", 0, 0, "Pierce relation added between the circle center and the helix"
    On Error Resume Next
    doc.ClearSelection2 True
    Exit Sub
Skipped:
    reason = Err.Description
    On Error Resume Next
    RecordMitigation "pierce-relation-skipped", True, True
    fallbackSuccesses("pierce-relation-skipped") = fallbackSuccesses("pierce-relation-skipped") + 1
    AppendLog currentFolder, currentIdentity, "pierce", 0, 0, "Pierce relation not added (" & reason & "); the center stays where the plane transform put it, on the helix start"
    doc.ClearSelection2 True
End Sub
'''


def _vb(value):
    if isinstance(value, bool):
        return 'True' if value else 'False'
    if isinstance(value, str):
        return '"' + value.replace('"', '""').replace('\n', ' ') + '"'
    if isinstance(value, int):
        return str(value)
    return repr(value) + '#' if isinstance(value, float) else 'Nothing'


def _vb_geom(selector, cylinder=False):
    kind = next(k for k in ('face','edge') if k in selector)
    query = selector[kind]
    p = query['contains' if kind == 'face' else 'through']
    if 'tangent' in query:
        n = query['tangent']
    else:
        direction = query['normal' if kind == 'face' else 'dir']
        n = [(-1 if direction.startswith('-') else 1) if a == direction[-1] else 0 for a in 'XYZ']
    args = [kind] + [x*.001 for x in p] + n
    if 'component' in selector and cylinder:
        return 'ComponentCylinderGeom(' + ', '.join(map(_vb, [selector['component']] + args[1:])) + ')'
    if 'component' in selector:
        return 'ComponentGeom(' + ', '.join(map(_vb, [selector['component']] + args)) + ')'
    return 'Geom(' + ', '.join(map(_vb, args)) + ')'


def _vb_sheetmetal(op, previous, helpers):
    p, action = op.get('app', {}), op['action']
    mm = .001
    if action == 'base_flange':
        plane, offset = helpers['base_flange_plane'](previous)
        axis_index, sign = helpers['signed_axis'](p.get('direction', '+Z'))
        args = [p['thickness']*mm, p.get('bend_radius', 1)*mm, float(p.get('k_factor', 0.44)), axis_index, sign, offset*mm]
        return ['    Set feature = BaseFlange(' + ', '.join(map(_vb, args)) + ')']
    base = next(o for o in reversed(previous) if o['kind'] == 'sheetmetal' and o.get('action') == 'base_flange')
    thickness = base['app']['thickness']
    if action == 'flange':
        settings = helpers['flange_settings'](p, base['app'])
        axis_index, sign = helpers['signed_axis'](p.get('direction', '+Z'))
        if len(p['edges']) > 1:
            # Round 5: several edges; one profile sketch each, one feature, then the Corner Relief feature.
            mode, relief_type, width, depth = settings['relief']
            lines = ['    If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)']
            for i, edge in enumerate(p['edges']):
                lines += ['    Set segment = ' + _vb_geom(edge),
                          '    Set flangeEdges(%d) = segment' % i,
                          '    Set flangeSketches(%d) = FlangeProfile(segment, %s, MultiEdgeLength(%s, %s, False), %d, %d, Empty, Empty)'
                          % (i, _vb(math.radians(p['angle'])), _vb(p['height']*mm), _vb(thickness*mm), axis_index, sign)]
            args = [len(p['edges']), math.radians(p['angle'])]
            rest = [settings['dim'], settings['position'], settings['radius']*mm, mode, relief_type, width*mm, depth*mm, p['corner_gap']*mm, settings['k_factor']]
            lines.append('    Set feature = FlangeFeature(' + ', '.join(map(_vb, args)) + ', MultiEdgeLength(' + _vb(p['height']*mm) + ', '
                         + _vb(thickness*mm) + ', True), ' + ', '.join(map(_vb, rest)) + ')')
            lines.append('    Set feature = CornerReliefFeature(%d, %s, %s, %s)' % (
                helpers['CORNER_RELIEF'][p['corner_relief']], _vb(p['corner_relief_size']*mm), _vb(p['corner_relief']), _vb(p['corner_gap']*mm)))
            return lines
        lines = ['    Set segment = ' + _vb_geom(p['edges'][0])]
        kind = p.get('width_type', 'full')
        if kind == 'width':
            lines.append('    span = FlangeSpan(segment, "width", Array(' + ', '.join(_vb(v*mm) for v in p['from_corner']) + '), '
                         + _vb(p['offset']*mm) + ', ' + _vb(p['width']*mm) + ')')
        elif kind == 'offset':
            lines.append('    span = FlangeSpan(segment, "offset", Empty, ' + _vb(p['offset1']*mm) + ', ' + _vb(p['offset2']*mm) + ')')
        mode, relief_type, width, depth = settings['relief']
        args = ([math.radians(p['angle']), p['height']*mm, axis_index, sign], [settings['dim'], settings['position'],
                settings['radius']*mm, mode, relief_type, width*mm, depth*mm, settings['k_factor']])
        spans = 'span(0), span(1)' if kind != 'full' else 'Empty, Empty'
        lines.append('    Set feature = EdgeFlange(segment, ' + ', '.join(map(_vb, args[0])) + ', ' + spans + ', '
                     + ', '.join(map(_vb, args[1])) + ')')
        return lines
    if action == 'hem':
        flange = next(o for o in reversed(previous) if o['kind'] == 'sheetmetal' and o.get('action') == 'flange')
        flange_axis, flange_sign = helpers['signed_axis'](flange['app'].get('direction', '+Z'))
        hem_axis, hem_sign = helpers['signed_axis'](p['direction'])
        query = p['edge']['edge']
        direction = helpers['axis'](query['dir'])
        lines = ['    p = Array(' + ', '.join(_vb(v*mm) for v in query['through']) + ')']
        if p['edge'].get('feature') == 'flange_free_edge':
            lines.append('    p(%d) = FlangeTop(p(%d), %d, %d)' % (flange_axis, flange_axis, flange_axis, flange_sign))
        args = list(direction) + [0 if p['gap'] > 0 else 1, p['length']*mm, p['gap']*mm, hem_axis, hem_sign, base['app']['thickness']*mm]
        lines.append('    Set feature = HemFeature(p(0), p(1), p(2), ' + ', '.join(map(_vb, args)) + ')')
        return lines
    if action == 'corner_round':
        axis_index, _ = helpers['signed_axis'](base['app'].get('direction', '+Z'))
        lines = ['    doc.ClearSelection2 True']
        for i, corner in enumerate(p['corners']):
            lines.append('    Pick ' + _vb_geom({'edge': {'through': corner, 'dir': 'XYZ'[axis_index]}}) + ', ' + _vb(i > 0) + ', 0')
        lines.append('    Set feature = BreakCornerFeature(' + _vb(p['r']*mm) + ')')
        return lines
    return ['    Set feature = FoldedFlatPattern()']


def equation_rhs(expression):
    import re
    return re.sub(r'[A-Za-z_][A-Za-z0-9_]*', lambda m: '"%s"' % m.group(0), expression)


def _vb_ops(ops, helpers):
    lines = []
    wanted_mates = {o['mate'] for o in ops if o['kind'] == 'assembly' and 'mate' in o}
    parameters = {}
    curves = set()
    for index, op in enumerate(ops):
        kind = op['kind']
        if kind == 'app_specific' and op['op'] == 'sketch3d':
            op = dict(op['params'], kind='sketch', three_d=True)
            kind = 'sketch'
        lines.append('    apiInputs = ' + _vb('op=%d inputs(mm)=%s' % (index, json.dumps(op, sort_keys=True))))
        lines.append('    callInputs = ""')
        lines.append('    doc.ClearSelection2 True')
        if kind == 'sketch':
            plane, offset = helpers['plane_parameters'](op.get('plane', 'XY'))
            if op.get('three_d'):
                lines.append('    doc.SketchManager.Insert3DSketch True')
            elif op.get('on_plane'):
                lines.append('    StartSketchOnFeature Ref(' + _vb(op['on_plane']) + ')')
            else:
                lines.append('    StartSketch ' + _vb(plane) + ', ' + (_vb_geom(op['on_face']) if op.get('on_face') else 'Nothing') + ', ' + _vb(offset*.001))
            for ent in op.get('entities', []):
                typ = ent.get('type', ent.get('kind', next(iter(ent))))
                ent = ent.get(typ, ent)
                def local(key, var):
                    p = (list(ent[key]) + [0, 0, 0])[:3]
                    lines.append('    ' + var + ' = ' + ('Array(' if op.get('three_d') else 'LocalPoint(') + ', '.join(_vb(x*.001) for x in p) + ')')
                if typ.startswith('rect'):
                    if typ == 'rect_center':
                        local('c', 'p')
                        w, h = ent['w']*.001, ent['h']*.001
                        lines += ['    q = p', '    p(0) = p(0) - ' + _vb(w/2), '    p(1) = p(1) - ' + _vb(h/2),
                                  '    q(0) = q(0) + ' + _vb(w/2), '    q(1) = q(1) + ' + _vb(h/2)]
                    else:
                        local('p1', 'p'); local('p2', 'q')
                    lines.append('    segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))')
                    if op.get('dims', True):
                        lines += ['    Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#']
                        if op.get('width_expression') and 'widthKept' not in op:
                            lines.append('    Set widthDimension = lastDimension')
                            op = dict(op, widthKept=True)
                        lines.append('    Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#')
                elif typ == 'circle':
                    local('c', 'p')
                    if op.get('on_plane'):
                        # Round 11: verify first: it may move the profile point from the curve start to the curve end.
                        lines[-1:] = ['    VerifyProfilePlane', lines[-1].replace('= LocalPoint(', '= ProfileStartLocal('), '    ProfileCentre p']
                    lines.append('    Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), ' + _vb(ent['r']*.001) + ')')
                    if op.get('dims', True):
                        lines.append('    Dimension segment, ' + _vb(ent['r']*.002) + ', p(0) + 0.01, p(1) + 0.01, p(2)')
                    if op.get('pierce'):
                        lines.append('    PierceCircle segment, Ref(' + _vb(op['pierce']) + ')')
                        lines.append('    profileCircleRadius = ' + _vb(ent['r']*.001))
                        lines.append('    DiagCircleCentre segment')
                        lines.append('    NoteProbe')
                elif typ == 'line':
                    local('a', 'p'); local('b', 'q')
                    lines.append('    Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))')
                    lines.append('    segment.ConstructionGeometry = ' + _vb(ent.get('construction', False)))
                    if op.get('dims', True):
                        lines.append('    Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)')
                elif typ == 'point':
                    local('p', 'p')
                    lines.append('    Set segment = doc.SketchManager.CreatePoint(p(0), p(1), p(2))')
                elif typ == 'arc':
                    local('a','p'); local('b','q')
                    middle = helpers['arc_middle'](ent)
                    lines.append('    middle = LocalPoint(' + ', '.join(_vb(x*.001) for x in middle) + ')')
                    lines.append('    Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))')
                    if op.get('dims',True) and 'r' in ent:
                        lines.append('    Dimension segment, ' + _vb(ent['r']*.001) + ', middle(0), middle(1), middle(2)')
            lines += ['    doc.ClearSelection2 True', '    doc.SketchManager.' + ('Insert3DSketch' if op.get('three_d') else 'InsertSketch') + ' True', '    Set feature = NewestFeature()']
            if op.get('width_expression'):
                lines += ['    DriveDimension widthDimension, ' + _vb(equation_rhs(op['width_expression'])) + ', '
                          + _vb(helpers['expression_value'](op['width_expression'], parameters)*.001) + ', "sketch width"',
                          '    Set widthDimension = Nothing']
        elif kind == 'extrude':
            lines.append('    Set feature = Ref(' + _vb(op.get('profile', 'last')) + ')')
            lines.append('    If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"')
            depth = op.get('distance', 1)*.001
            end = 1 if op.get('extent') == 'through_all' else (6 if op.get('direction') == 'sym' else 0)
            prefix = 'True, False, ' + _vb(op.get('direction') == '-') + ', ' + str(end) + ', 0, ' + _vb(depth) + ', ' + _vb(depth)
            common = ', False, False, False, False, 0#, 0#, False, False, False, False, '
            boolean = op.get('operation', op.get('op_type', op.get('op', 'new')))
            if boolean == 'cut':
                call = 'FeatureCut4(' + prefix + common + 'False, True, True, True, True, False, 0, 0#, False, False)'
            else:
                call = 'FeatureExtrusion3(' + prefix + common + _vb(boolean != 'new') + ', True, True, 0, 0#, False)'
            lines.append('    Set feature = doc.FeatureManager.' + call)
            if op.get('distance_expression'):
                lines += ['    Require feature, "Extrude API returned no feature"',
                          '    Set display = feature.GetFirstDisplayDimension()',
                          '    Require display, "The extrude has no depth dimension to drive"',
                          '    DriveDimension display.GetDimension2(0), ' + _vb(equation_rhs(op['distance_expression'])) + ', '
                          + _vb(helpers['expression_value'](op['distance_expression'], parameters)*.001) + ', "extrude depth"']
        elif kind == 'drawing':
            model = next(d for d in helpers['DESIGNS'] if d['id'] == op['model'])
            low, high = ([c*.001 for c in row] for row in model['expect']['bbox'])
            dims = ', '.join('Array(%s, Array(%s), Array(%s))' % (_vb(float(d['value'])), ', '.join(_vb(c*.001) for c in d['between'][0]),
                                                                   ', '.join(_vb(c*.001) for c in d['between'][1])) for d in op['dimensions'])
            layout = [c for label in ('base', 'vertical', 'beside') for c in helpers['DRAWING_VIEW_POSITIONS'][label]] + [helpers['DRAWING_TEXT_STEP']]
            lines.append('    BuildDrawing %s, Array(%s), Array(%s), Array(%s), Array(%s)' % (
                _vb(op['model']), ', '.join(map(_vb, low)), ', '.join(map(_vb, high)), dims, ', '.join(map(_vb, layout))))
            lines.append('    Set feature = doc')
        elif kind == 'assembly':
            if 'subassembly' in op:
                sub = op['subassembly']
                lines.append('    BeginSubassembly ' + _vb(sub['file']))
                lines.append(_vb_ops(sub['ops'], dict(helpers, CURRENT_PLACEMENTS=None)))
                lines += ['    EndSubassembly ' + _vb(sub['file']), '    Set feature = doc']
            elif 'insert' in op:
                insertion = op['insert']
                file = insertion.get('assembly') or insertion.get('file') or insertion['recipe']
                name = insertion.get('name', file)
                values = helpers['placement'](insertion.get('at','default'), insertion.get('turn'))
                lines.append('    transform = Array(' + ', '.join(map(_vb, values)) + ')')
                lines.append('    Set feature = ' + ('InsertSubassembly(' if 'assembly' in insertion else 'InsertComponent(') + _vb(file) + ', ' + _vb(name) + ', transform, ' + _vb(insertion.get('grounded', False))
                             + (', ' + _vb(insertion['config']) if insertion.get('config') and 'assembly' not in insertion else '') + ')')
                if insertion.get('external'):
                    lines.append('    NoteOption ' + _vb('%s is placed from its own file %s.sldprt, a linked (external) reference, not an embedded copy' % (name, file)))
            elif 'mate' in op and 'suppressed' in op:
                lines += ['    SuppressMate ' + _vb(op['mate']), '    Set feature = mateFeatures(' + _vb(op['mate']) + ')']
            elif 'copy_part' in op:
                lines += ['    CopyPart ' + _vb(op['copy_part']['recipe']) + ', ' + _vb(op['copy_part']['file']), '    Set feature = doc']
            elif 'part_configuration' in op:
                q = op['part_configuration']
                lines += ['    PartConfiguration ' + ', '.join([_vb(q['recipe']), _vb(q['file']), _vb(q['name']), _vb(float(q['original'])), _vb(float(q['height'])), _vb(q.get('active', 'Default'))]),
                          '    Set feature = doc']
            elif 'source_edit' in op:
                q = op['source_edit']
                lines += ['    SourceEdit ' + ', '.join([_vb(q['recipe']), _vb(q['file']), _vb(float(q['original'])), _vb(float(q['height']))]), '    Set feature = doc']
            elif 'mirror' in op:
                q = op['mirror']
                lines += ['    MirrorComponent ' + ', '.join([_vb(q['component']), _vb(q['name']), _vb(q['plane']['normal']), _vb(float(q['plane']['offset']) * .001),
                                                              _vb(q.get('mode') == 'new_part'), _vb(q.get('part', '')),
                                                              'Array(' + ', '.join(_vb(float(v)) for v in q['corner']) + ')', 'Array(' + ', '.join(str(v) for v in q['orientations']) + ')']),
                          '    Set feature = components(' + _vb(q['name']) + ')']
            elif 'move' in op:
                q = op['move']
                lines += ['    MoveComponent ' + ', '.join([_vb(q['component'])] + [_vb(float(v)) for v in q['by']]), '    Set feature = doc']
            elif 'make_virtual' in op:
                lines.append('    Set feature = MakeVirtualComponent(' + _vb(op['component']) + ')')
            elif 'constraint' in op and op['constraint']['type'] in ('coincident', 'distance', 'limit_angle'):
                constraint = op['constraint']
                def pick(indent):
                    picked = [indent + 'doc.ClearSelection2 True']
                    for i, key in enumerate(('a', 'b')):
                        selector = constraint[key]
                        if 'face' in selector:
                            picked.append(indent + 'Pick ' + _vb_geom(selector) + ', ' + _vb(i > 0) + ', 1')
                        else:
                            picked.append(indent + 'PickReference ' + _vb(selector.get('component', '')) + ', ' + _vb(selector.get('plane', 'Origin')) + ', ' + _vb(i > 0))
                    return picked
                def attempt(indent, plans, number, suffix):
                    label, arguments = plans[number]
                    return [indent + 'Set feature = TryMate(' + ', '.join([_vb(constraint['name']), str(number), _vb(label + suffix)] + [_vb(a) for a in arguments]) + ')']
                def make(indent, plans, suffix, fallback, limit):
                    """The plans of one way of asking, in order; a refused limit mate makes nothing else."""
                    made = pick(indent) + attempt(indent, plans, 0, suffix)
                    for number in range(1, len(plans)):
                        made += [indent + 'If feature Is Nothing Then', indent + '    RecordMitigation ' + _vb(fallback) + ', True, True'] + pick(indent + '    ') + attempt(indent + '    ', plans, number, suffix)
                        made += [indent + '    If Not feature Is Nothing Then fallbackSuccesses(' + _vb(fallback) + ') = fallbackSuccesses(' + _vb(fallback) + ') + 1', indent + 'End If']
                    return made
                plans = helpers['new_mate_plans'](constraint)
                limit = constraint['type'] == 'limit_angle' or 'min' in constraint
                fallback = 'limit-mate-plain' if limit else 'distance-mate-no-limits'
                moving = constraint.get('moving')
                key = helpers.get('CURRENT_PLACEMENTS')
                expected = helpers['expected_poses']({'placements': key}) if key else {}
                final = constraint['name'] in helpers['final_mates'](ops)
                retry = helpers['mate_retry_plan'](constraint)
                lines.append('    callInputs = ' + _vb('mate ' + constraint['name'] + ' ' + constraint['type'] + ' a=' + json.dumps(constraint['a'], sort_keys=True) + ' b=' + json.dumps(constraint['b'], sort_keys=True)))
                if limit and helpers['limit_mate_frame'](constraint)['negative']:
                    lines.append('    RecordMitigation ' + _vb('limit-mate-negative-flip'))
                lines += make('    ', plans, '', fallback, limit)
                if limit:
                    # No plain mate: it would drive and lock the motion. The limits are reported as not stored.
                    lines += ['    If feature Is Nothing Then', '        RecordMitigation ' + _vb('limit-mate-plain') + ', True, True',
                              '        LimitNotStored ' + _vb(constraint['name']) + ', ' + _vb(helpers['mate_limit_text'](constraint)), '    End If']
                else:
                    lines.append('    Require feature, ' + _vb('SolidWorks AddMate5 refused every plan of mate ' + constraint['name'] + ' (see the option lines of the log)'))
                if moving:
                    wanted_t = 'Array(' + ', '.join(_vb(float(v)) for v in expected[moving][0]) + ')' if moving in expected else 'Empty'
                    wanted_r = 'Array(' + ', '.join(_vb(float(v)) for row in expected[moving][1] for v in row) + ')' if moving in expected and expected[moving][1] else 'Empty'
                    off = 'MateOffPose(' + ', '.join([_vb(moving), wanted_t, wanted_r, _vb(final)]) + ', %s)'
                    lines += ['    If Not feature Is Nothing Then', '        If ' + off % 'mateFirst' + ' Then',
                              '            RecordMitigation "mate-flip-retry", True, True', '            doc.EditUndo2 1']
                    if retry is None:
                        lines.append('            Err.Raise 5, , ' + _vb('Mate %s left %s ' % (constraint['name'], moving)) + ' & mateFirst & ' + _vb('; there is no other alignment to try'))
                    else:
                        again = helpers['new_mate_plans'](constraint, **{k: v for k, v in retry.items() if k != 'suffix'})
                        if limit and helpers['limit_mate_frame'](constraint)['negative']:
                            lines.append('            RecordMitigation ' + _vb('limit-mate-negative-flip'))
                        lines += make('            ', again, retry['suffix'], fallback, limit)
                        lines += ['            If feature Is Nothing Then Err.Raise 5, , ' + _vb('Mate %s left %s ' % (constraint['name'], moving)) + ' & mateFirst & ' + _vb('; the other way of asking was refused'),
                                  '            If ' + off % 'mateSecond' + ' Then',
                                  '                doc.EditUndo2 1',
                                  '                Err.Raise 5, , ' + _vb('Mate %s puts %s off its pose with both alignments: first ' % (constraint['name'], moving)) + ' & mateFirst & "; then " & mateSecond',
                                  '            End If',
                                  '            fallbackSuccesses("mate-flip-retry") = fallbackSuccesses("mate-flip-retry") + 1']
                    lines += ['        End If', '    End If']
                if limit:
                    frame = helpers['limit_mate_frame'](constraint)
                    angular = constraint['type'] == 'limit_angle'
                    pose_text = '%.6g %s' % (float(constraint['value']), 'deg' if angular else 'mm')
                    if frame['negative']:
                        pose_text += ', passed as %.6g mm with Flip toggled' % frame['pose']
                    lines.append('    If Not feature Is Nothing Then ReadBackLimits ' + ', '.join([_vb(constraint['name']), _vb(angular), _vb(frame['low']), _vb(frame['high']),
                                                                                                    _vb(helpers['mate_limit_text'](constraint)), _vb(frame['pose']), _vb(frame['negative']), _vb(pose_text)]))
                if constraint['name'] in wanted_mates:
                    lines.append('    If Not feature Is Nothing Then RememberMate ' + _vb(constraint['name']))
                lines.append('    If feature Is Nothing Then Set feature = doc')
            elif 'constraint' in op and op['constraint']['type'] == 'tangent':
                constraint = op['constraint']
                normal, point, outside = helpers['tangent_plane'](constraint)
                first = helpers['swMateAlignANTI_ALIGNED'] if outside else helpers['swMateAlignALIGNED']
                moving, fixed = constraint['a']['component'], constraint['b']['component']
                wording = 'Tangent mate of %s to %s is on the wrong side with both alignments, solution %s; ' % (moving, fixed, constraint.get('solution', 'outside'))
                lines += ['    tangentRadius = CylinderRadius(' + _vb_geom(constraint['a'], True) + ')', '    tangentTry = 0', '    tangentAlign = ' + str(first), '    tangentLog = ""', '    Do',
                          '        doc.ClearSelection2 True',
                          '        Pick ' + _vb_geom(constraint['a'], True) + ', False, 1',
                          '        Pick ' + _vb_geom(constraint['b']) + ', True, 1',
                          '        Set feature = CreateMate(' + ', '.join(['swMateTANGENT', 'tangentAlign'] + [_vb(v) for v in helpers['tangent_arguments'](0)[2:]]) + ')',
                          '        tangentText = TangentSide(components(' + _vb(moving) + '), ' + ', '.join(map(_vb, list(normal) + list(point))) + ', ' + _vb(outside) + ', tangentRadius, tangentOk)',
                          '        tangentLog = tangentLog & "alignment " & CStr(tangentAlign) & ": " & tangentText & "; "',
                          '        If tangentOk Then Exit Do',
                          '        If tangentTry > 0 Then Err.Raise 5, , ' + _vb(wording) + ' & tangentLog',
                          '        RecordMitigation "tangent-other-alignment", True, True',
                          '        doc.EditUndo2 1',
                          '        tangentAlign = 1 - tangentAlign',
                          '        tangentTry = tangentTry + 1', '    Loop',
                          '    If tangentTry > 0 Then fallbackSuccesses("tangent-other-alignment") = fallbackSuccesses("tangent-other-alignment") + 1',
                          '    AppendLog currentFolder, currentIdentity, "option", 0, 0, "tangent mate side check: " & tangentLog']
            elif 'constraint' in op:
                constraint = op['constraint']
                for concentric in ([True, False] if constraint['type'] == 'insert' else [False]):
                    lines.append('    callInputs = ' + _vb('mate ' + constraint['type'] + ('' if not concentric else ' concentric') + ' a=' + json.dumps(constraint['a'], sort_keys=True) + ' b=' + json.dumps(constraint['b'], sort_keys=True)))
                    lines.append('    doc.ClearSelection2 True')
                    # Round 9 probe candidates: the distance part of an insert mate with an offset between two edges is built from the
                    # edges or from the planar faces they bound, Align 1 or 2, Flip, as the candidate says.
                    probed = (not concentric and constraint['type'] == 'insert' and constraint.get('offset', 0)
                              and 'edge' in constraint['a'] and 'edge' in constraint['b'])
                    for i, key in enumerate(('a','b')):
                        if probed:
                            lines.append('    Pick ProbeMateEntity(' + _vb_geom(constraint[key]).replace('ComponentGeom(', '', 1) + ', ' + _vb(i > 0) + ', 1')
                        else:
                            lines.append('    Pick ' + _vb_geom(constraint[key]) + ', ' + _vb(i > 0) + ', 1')
                    mate_args = [_vb(a) for a in helpers['mate_arguments'](constraint, concentric)]
                    if probed:
                        mate_args[1], mate_args[2] = 'ProbeMateAlign()', 'ProbeMateFlip()'
                    lines.append('    Set feature = CreateMate(' + ', '.join(mate_args) + ')')
                if constraint.get('name') in wanted_mates:
                    lines.append('    RememberMate ' + _vb(constraint['name']))
            elif 'pattern' in op:
                pattern = op['pattern']
                if 'circular' in pattern:
                    c = pattern['circular']
                    vector = 'Array(' + ', '.join(map(_vb, helpers['axis'](c['axis']))) + ')'
                    lines.append('    Set feature = ComponentPattern(' + ', '.join([_vb(pattern['component']), 'True', vector, str(c['count']), _vb(math.radians(float(c['angle']))), vector, '1', '0.0#']) + ')')
                else:
                    a, b = pattern['dir1'], pattern.get('dir2', {'axis': 'Y', 'count': 1, 'spacing': 0})
                    lines.append('    Set feature = ComponentPattern(' + ', '.join([_vb(pattern['component']), 'False',
                                 'Array(' + ', '.join(map(_vb, helpers['axis'](a['axis']))) + ')', str(a['count']), _vb(a['spacing'] * .001),
                                 'Array(' + ', '.join(map(_vb, helpers['axis'](b['axis']))) + ')', str(b['count']), _vb(b['spacing'] * .001)]) + ')')
            else:
                lines.append('    Set feature = components(' + _vb(op['component']) + ')')
                if 'grounded' in op:
                    lines.append('    Ground feature, ' + _vb(op['grounded']))
                if 'flexible' in op:
                    lines.append('    SetSolving feature, ' + _vb(op['flexible']))
                if 'visible' in op:
                    lines.append('    feature.Visible = ' + str(1 if op['visible'] else 0))
                if 'suppressed' in op:
                    # swSuppressionError_e: success is swSuppressionChangeOk = 2, not 0.
                    lines.append('    If feature.SetSuppression2(' + str(0 if op['suppressed'] else 2) + ') <> swSuppressionChangeOk Then Err.Raise 5, , "Component suppression failed: SetSuppression2 did not return swSuppressionChangeOk (2)"')
        elif kind == 'hole':
            lines.append('    Set support = ' + _vb_geom(op['on_face']))
            points = op['at'] if isinstance(op['at'][0], (list, tuple)) else [op['at']]
            normal = helpers['axis'](op['on_face']['face']['normal'])
            for i, point in enumerate(points):
                lines.append('    HolePosition support, Array(' + ', '.join(_vb(x*.001) for x in point) + '), Array(' + ', '.join(map(_vb,normal)) + '), ' + _vb(i > 0))
            lines.append('    Set feature = doc.FeatureManager.HoleWizard5(' + ', '.join(map(_vb, helpers['hole_arguments'](op))) + ')')
        elif kind in ('pattern_rect', 'pattern_circ'):
            directions = [op[k] for k in ('dir1', 'dir2') if k in op] if kind == 'pattern_rect' else [op]
            for i, direction in enumerate(directions):
                lines.append('    Set axis' + str(i+1) + ' = WorldAxis(' + ', '.join(map(_vb, helpers['axis'](direction['axis']))) + ')')
            lines.append('    doc.ClearSelection2 True')
            for i in range(len(directions)):
                lines.append('    If Not axis%d.Select2(%s, %d) Then Err.Raise 5, , "Pattern axis selection failed"' % (i+1, _vb(i > 0), i+1))
            lines += ['    Set feature = Ref(' + _vb(op['feature']) + ')', '    If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"']
            if kind == 'pattern_rect':
                a = op['dir1']; b = op.get('dir2', {'count': 1, 'spacing': 0})
                args = [a['count'], a['spacing']*.001, b['count'], b['spacing']*.001, False, False, '', '', False, False]
                method = 'FeatureLinearPattern3'
            else:
                args = [op['count'], math.radians(op.get('angle',360)), False, '', False, True, False]
                method = 'FeatureCircularPattern4'
            lines.append('    Set feature = doc.FeatureManager.' + method + '(' + ', '.join(map(_vb,args)) + ')')
        elif kind == 'fillet_variable':
            lines.append('    Set segment = ' + _vb_geom(op['edge']))
            start, end = op['r_start'], op['r_end']
            arrays = ['Array(' + ', '.join(_vb(x*.001) for x in p['at']) + ')' for p in (start,end)]
            lines.append('    radii = EndpointRadii(segment, ' + arrays[0] + ', ' + _vb(start['r']*.001) + ', ' + arrays[1] + ', ' + _vb(end['r']*.001) + ')')
            options = 1 | 32 | (4 if op.get('transition') == 'straight' else 0)
            lines.append('    If Not IsFilletCandidate(probeCandidate) Then')
            lines.append('        If Len(variableFilletDead) > 0 Then Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision (the routes were tried for the first variable fillet of this run and are not repeated): " & variableFilletDead')
            lines.append('        Pick segment, False, 1')
            lines.append('        Set feature = doc.FeatureManager.FeatureFillet3(' + str(options) + ', 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)')
            lines.append('        If feature Is Nothing Then Set feature = VariableFilletDocumented(segment, radii, ' + str(options) + ')')
            lines.append('        If feature Is Nothing Then Set feature = VariableFilletFeatureData(segment, radii, ' + str(options) + ')')
            lines.append('    Else')
            lines.append('        Set feature = VariableFilletCandidate(segment, radii, ' + str(4 if op.get('transition') == 'straight' else 0) + ')')
            lines.append('    End If')
        elif kind == 'app_specific' and op['op'] in ('configuration', 'display_state'):
            params = op['params']
            if op['op'] == 'configuration':
                lines.append('    AddConfigurationState ' + _vb(params['name']) + ', Array(' + ', '.join(_vb(t) for t in params['suppress']) + '), ' + _vb(params.get('active', 'master')))
            else:
                lines.append('    AddDisplayStateState ' + _vb(params['name']) + ', Array(' + ', '.join(_vb(t) for t in params['hide']) + '), ' + _vb(params.get('active', 'Default')))
            lines.append('    Set feature = lastFeature')
        elif kind == 'app_specific' and op['op'] == 'parameter':
            params = op['params']
            parameters[params['name']] = float(params['value'])
            lines += ['    AddEquation ' + _vb('"%s" = %smm' % (params['name'], repr(float(params['value'])))),
                      '    Set feature = doc.FirstFeature()']
        elif kind == 'app_specific' and op['op'] == 'appearance':
            params = op['params']; target = params.get('target','part')
            expression = 'PartDocument(doc)' if target == 'part' else ('components(' + _vb(target['component']) + ')' if 'component' in target else _vb_geom(target))
            rgb = {'red':(1,0,0), 'green':(0,1,0), 'blue':(0,0,1)}[params['color']]
            lines += ['    Set support = ' + expression,
                      '    support.MaterialPropertyValues = DoubleValues(Array(' + ', '.join(map(_vb, (*rgb,.3,.8,.3,.3,0,0))) + '))',
                      '    doc.GraphicsRedraw2', '    Set feature = lastFeature']
        elif kind == 'app_specific' and op['op'] == 'helix_spiral':
            params = op['params']
            plan = helpers['helix_plan'](params)
            label = _vb('%s %s' % (params['kind'], params['name']))
            if plan['regions']:
                flat = [v for region in plan['regions'] for v in (region[0], region[1], region[2])]
                lines.append('    Set feature = BuildVariableHelix(Ref(' + _vb(params['sketch']) + '), ' + ', '.join(map(_vb, [plan['reverse'], plan['clockwise'], plan['start']]))
                             + ', Array(' + ', '.join(_vb(float(v)) for v in flat) + '), ' + label + ')')
            else:
                expected = [plan['expect'].get(k, -1.0) for k in ('Height', 'Pitch', 'Revolution')]
                arguments = [plan['defined'], plan['reverse'], plan['clockwise'], plan['tapered'], plan['outward'], plan['height'], plan['pitch'],
                             plan['revolutions'], plan['taper'], plan['start']]
                lines.append('    Set feature = BuildHelix(Ref(' + _vb(params['sketch']) + '), ' + ', '.join(_vb(a if isinstance(a, (bool, int)) else float(a)) for a in arguments)
                             + ', Array(' + ', '.join(_vb(float(v)) for v in expected) + '), ' + label + ')')
            curves.add(params['name'])
        elif kind == 'app_specific' and op['op'] == 'plane_normal_to_curve':
            params = op['params']
            lines.append('    Set feature = PlaneNormalToCurve(Ref(' + _vb(params['curve']) + '), ' + ', '.join(_vb(float(v)*.001) for v in params['start_point']) + ')')
        elif kind == 'app_specific':
            params = op['params']
            value = dict(base=params['plane'], offset=params.get('offset',0)) if op['op'] == 'work_plane' else params['plane']
            plane, offset = helpers['plane_parameters'](value)
            lines.append('    Set feature = ReferencePlane(' + _vb(plane) + ', ' + _vb(offset*.001) + ')')
            if op['op'] == 'mirror':
                lines += ['    doc.ClearSelection2 True', '    If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"']
                for name in params['features']:
                    lines += ['    Set feature = Ref(' + _vb(name) + ')', '    If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"']
                lines.append('    Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)')
        elif kind == 'sheetmetal':
            lines += _vb_sheetmetal(op, ops[:index], helpers)
        elif kind == 'fillet':
            for i, edge in enumerate(op['edges']):
                lines.append('    Pick ' + _vb_geom(edge) + ', ' + _vb(i > 0) + ', 1')
            lines.append('    Set feature = doc.FeatureManager.FeatureFillet3(195, ' + _vb(op['r']*.001) + ', 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)')
        elif kind == 'chamfer' and op.get('ref_face'):
            query, ref = op['edge']['edge'], op['ref_face']['face']
            args = [x*.001 for x in query['through']] + list(helpers['axis'](query['dir'])) + [x*.001 for x in ref['contains']] \
                + list(helpers['axis'](ref['normal'])) + [op['d1']*.001, math.radians(op.get('angle', 45)), bool(op.get('flip'))]
            lines.append('    Set feature = ChamferByReferenceFace(' + ', '.join(map(_vb, args)) + ')')
        elif kind == 'chamfer':
            lines.append('    Pick ' + _vb_geom(op['edge']) + ', False, 0')
            args = helpers['chamfer_arguments'](op)
            if op.get('mode') == 'two_distances':
                lines.append('    RecordMitigation "chamfer-dd-both-slots"')
            lines.append('    Set feature = doc.FeatureManager.InsertFeatureChamfer(' + ', '.join(map(_vb,args)) + ')')
        elif kind == 'shell':
            for i, face in enumerate(op.get('remove_faces', [])):
                lines.append('    Pick ' + _vb_geom(face) + ', ' + _vb(i > 0) + ', 1')
            lines += ['    doc.InsertFeatureShell ' + _vb(op['thickness']*.001) + ', ' + _vb(op.get('direction') == 'outside'),
                      '    Set feature = NewestFeature()',
                      '    Require feature, "Shell API created no feature"',
                      '    If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"']
        elif kind == 'loft':
            for i, name in enumerate(op['profiles']):
                lines += ['    Set feature = Ref(' + _vb(name) + ')', '    If Not feature.Select2(' + _vb(i > 0) + ', 1) Then Err.Raise 5, , "Loft selection failed"']
            lines.append('    Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)')
        elif kind == 'sweep':
            if op['path'] in curves:
                # Round 9: a helix path is a reference curve; the selection is confirmed by its count (REFERENCECURVES by name).
                # Round 13: the route (legacy call, feature data or circular profile) follows the probe candidate.
                lines.append('    Set feature = SweepAlongHelix(Ref(' + _vb(op['profile']) + '), Ref(' + _vb(op['path']) + '))')
            else:
                for key, mark in [('profile', 1), ('path', 4)]:
                    lines += ['    Set feature = Ref(' + _vb(op[key]) + ')', '    If Not feature.Select2(' + _vb(mark == 4) + ', ' + str(mark) + ') Then Err.Raise 5, , "Sweep selection failed"']
                lines.append('    Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)')
        elif kind == 'revolve':
            a = helpers['axis'](op.get('axis', 'Z'))
            lines += ['    Set feature = Ref(' + _vb(op.get('profile','last')) + ')',
                      '    Set axis1 = WorldAxis(' + ', '.join(map(_vb, a)) + ')',
                      '    doc.ClearSelection2 True',
                      '    If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"',
                      '    If Not axis1.Select2(True, 16) Then Err.Raise 5, , "Revolve axis selection failed"']
            boolean = op.get('operation',op.get('op_type',op.get('op','new')))
            lines.append('    Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, ' + _vb(boolean == 'cut') + ', False, False, 0, 0, ' + _vb(op.get('angle',360)*3.141592653589793/180) + ', 0#, False, False, 0#, 0#, 0, 0#, 0#, ' + _vb(boolean != 'new') + ', True, True)')
        if kind == 'fillet_variable':
            lines.append('    If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary() & "; " & callInputs')
        elif kind in ('fillet', 'chamfer'):
            lines.append('    If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()')
        if kind == 'app_specific' and op['op'] in ('helix_spiral', 'plane_normal_to_curve'):
            lines.append('    Remember ' + _vb(op['params']['name']) + ', feature')
        else:
            lines.append('    Remember ' + _vb(op.get('name',op.get('id',str(index)))) + ', feature')
    guarded = []
    for line in lines:
        if '= doc.SketchManager.Create' in line:
            arguments = line.split('(', 1)[1].rsplit(')', 1)[0].split(', ')
            guarded.append('    callInputs = "coordinates(m)=" & NumberList(Array(' + ', '.join(arguments) + '))')
            guarded.append('    BeginEntity')
        guarded.append(line)
        if '= doc.SketchManager.Create' in line:
            guarded.append('    EndEntity')
        if 'Set segment = doc.SketchManager.Create' in line:
            guarded.append('    Require segment, "Sketch entity creation failed"')
        if 'segments = doc.SketchManager.Create' in line:
            guarded.append('    If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"')
    return '\n'.join(guarded)



# VBA keywords and statements that the generated macro must never use as a variable,
# parameter or procedure name ("Dim close" is a compile error in the VBA editor).
VBA_RESERVED = frozenset(w.lower() for w in """AddressOf And Any AppActivate As Beep Boolean ByRef Byte ByVal
Access Append Binary Call Case CBool CByte CCur CDate CDbl CDec ChDir ChDrive CInt CLng CLngLng CLngPtr Close Const CSng CStr
Currency CVar CVErr Date Debug Decimal Declare DefBool DefByte DefCur DefDate DefDbl DefDec DefInt DefLng
DefLngLng DefLngPtr DefObj DefSng DefStr DefVar Dim Do Double Each Else ElseIf Empty End EndIf Enum Eqv Erase
Error Event Exit False FileCopy For Friend Function Get Global GoSub GoTo If Imp Implements In Input Integer Is
Kill LBound Len Let Lib Like Line Load Lock Long LongLong LongPtr Loop LSet Me Mid MkDir Mod Name New Next Not
Nothing Null On Open Option Optional Or Output ParamArray Preserve Print Private Property Public Put RaiseEvent
Random Randomize ReDim Rem Reset Resume Return RmDir RSet Scale Seek Select SendKeys Set SetAttr Shell Single Spc Static
Step Stop String Sub Tab Then Time To True Type TypeOf UBound Unload Until Variant Wend While Width With
WithEvents Write Xor""".split())
# Lower-case generated names that collide with VBA words, and their safe spellings.
VBA_RENAMES = {'append': 'appendSelection', 'binary': 'binaryStream', 'close': 'closeFlag', 'name': 'itemName', 'step': 'stepLabel', 'width': 'widthValue',
               'shell': 'shellApp'}


def _vba_code_parts(text):
    """Yield (is_code, chunk) for one VBA line: string literals and comments are not code."""
    out, i, code = [], 0, ''
    while i < len(text):
        ch = text[i]
        if ch == '"':
            j = i + 1
            while j < len(text):
                if text[j] == '"' and text[j + 1:j + 2] == '"':
                    j += 2
                    continue
                if text[j] == '"':
                    break
                j += 1
            out.append((True, code)); code = ''
            out.append((False, text[i:j + 1])); i = j + 1
            continue
        if ch == "'":
            out.append((True, code)); out.append((False, text[i:])); return out
        code += ch; i += 1
    out.append((True, code))
    return out


def rename_vba_reserved(vb):
    """Rename generated lower-case identifiers that are VBA words; members (.Name) and strings stay."""
    import re
    pattern = re.compile(r'(?<![.\w])(' + '|'.join(VBA_RENAMES) + r')\b')
    lines = []
    for line in vb.split('\n'):
        lines.append(''.join(pattern.sub(lambda m: VBA_RENAMES[m.group(1)], chunk) if is_code else chunk
                             for is_code, chunk in _vba_code_parts(line)))
    return '\n'.join(lines)


def vba_reserved_identifiers(vb):
    """Every declared variable, parameter, loop variable or procedure name that is a VBA word."""
    import re
    code = '\n'.join(''.join(c for is_code, c in _vba_code_parts(line) if is_code) for line in vb.split('\n'))
    found = set()
    decl = re.compile(r'(?im)^\s*(?:\d+\s+)?(?:Dim|Private|Public|Static|Const|ReDim)\s+'
                      r'(?!Sub\b|Function\b|Const\b|Declare\b|Enum\b|Type\b|Property\b)(.*)$')
    for m in decl.finditer(code):
        for part in m.group(1).split(','):
            n = re.match(r'\s*(?:Preserve\s+)?(\w+)', part)
            if n and n.group(1).lower() in VBA_RESERVED:
                found.add(n.group(1))
    for m in re.finditer(r'(?im)\b(?:Sub|Function|Property\s+(?:Get|Let|Set))\s+(\w+)\s*\(([^)]*)\)', code):
        if m.group(1).lower() in VBA_RESERVED:
            found.add(m.group(1))
        for p in m.group(2).split(','):
            n = re.match(r'\s*(?:Optional\s+)?(?:ByVal\s+|ByRef\s+)?(?:ParamArray\s+)?(\w+)', p)
            if n and n.group(1).lower() in VBA_RESERVED:
                found.add(n.group(1))
    for m in re.finditer(r'(?im)^\s*(?:\d+\s+)?(?:Set\s+)?(\w+)\s*=', code):
        if m.group(1).lower() in VBA_RESERVED and m.group(1).lower() not in ('set', 'let'):
            found.add(m.group(1))
    # Loop variables only: `For i =` / `For Each x In` (not `Open ... For Append As #1`).
    for m in re.finditer(r'(?im)\bFor\s+(?:Each\s+(\w+)\s+In\b|(\w+)\s*=)', code):
        variable = m.group(1) or m.group(2)
        if variable.lower() in VBA_RESERVED:
            found.add(variable)
    return sorted(found)

def _vb_checks(expect):
    """VBA expect.json checks; mirrors verify_expect in the Python front end."""
    checks = []
    if 'volume' in expect:
        checks.append('ExpectVolume ' + _vb(float(expect['volume'])))
    if 'bbox' in expect:
        for side, sign in ((0, -1), (1, 1)):
            for axis_index in range(3):
                value = expect['bbox'][side][axis_index]
                if value is not None:
                    checks.append('ExpectBound %d, %d, %s' % (axis_index, sign, _vb(float(value))))
    if 'size' in expect:
        for axis_index, value in enumerate(expect['size']):
            if value is not None:
                checks.append('ExpectSize %d, %s' % (axis_index, _vb(float(value))))
    for key, value in sorted(expect.get('solidworks_sheet', {}).items()):
        if key in ('thickness', 'bend_radius', 'k_factor'):
            checks.append('ExpectSheet %s, %s' % (_vb(key), _vb(float(value))))
    return checks

def min_versions(spec):
    """{design id: SolidWorks release year} for the designs version_gate refuses on an older SolidWorks
    (the revision major is the year minus 1992: 30 is 2022)."""
    scope = {'SUPPORTED_NAMES': sorted(SUPPORTED_OPS), '__name__': 'solidworks_gates', **SW_CONSTANTS}
    exec(PY_RUNTIME.replace('@@BUILDER_VERSION@@', BUILDER_VERSION), scope)
    return {d['id']: 1992 + gate[0] for d in _designs(spec) for gate in [scope['version_gate'](d)] if gate}


def emit(spec):
    """Return generated artifact text only; the shared CLI owns writing dist."""
    designs = _designs(spec)
    scope = {'SUPPORTED_NAMES': sorted(SUPPORTED_OPS), 'DESIGNS': designs, '__name__': 'solidworks_preflight', **SW_CONSTANTS}
    try:
        from .solidworks_diagnostics import instrument_python, instrument_vba
    except ImportError:
        from solidworks_diagnostics import instrument_python, instrument_vba
    try:
        from .solidworks_privacy import PERSONAL_PATH_VBA
    except ImportError:
        from solidworks_privacy import PERSONAL_PATH_VBA
    check_version_date()
    python_runtime = instrument_python(PY_RUNTIME.replace('@@BUILDER_VERSION@@', BUILDER_VERSION))
    exec(python_runtime, scope)
    reasons = []
    bodies = []
    for i, design in enumerate(designs):
        try:
            scope['preflight'](design)
            scope['CURRENT_PLACEMENTS'] = design.get('placements')
            body = _vb_ops(design['ops'], scope)
            reason = ''
        except scope['NotScripted'] as exc:
            reason, body = str(exc), ''
            design['scripted'], design['why_not'] = False, reason
        except (KeyError, TypeError, ValueError) as exc:
            # An unrepresentable selector is explicit in BOTH generated front ends.
            reason, body = 'unsupported operation parameters: ' + str(exc), ''
            design['scripted'], design['why_not'] = False, reason
        reasons.append('        Case %d: Unsupported = %s' % (i, _vb(reason)))
        bodies.append('        Case %d: Build%d' % (i, i))
    ids = '\n'.join('        Case %d: DesignId = %s' % (i,_vb(d['id'])) for i,d in enumerate(designs))
    vb = VB_RUNTIME.replace('@@BUILDER_VERSION@@', BUILDER_VERSION).replace('DESIGN_COUNT', str(len(designs)))
    vb = vb.replace('PERSONAL_PATH_FUNCTIONS', PERSONAL_PATH_VBA)
    vb = vb.replace('SW_CONSTANT_DECLARATIONS', '\n'.join('Private Const %s As Long = %d' % pair for pair in SW_CONSTANTS.items()))
    vb += '\nPrivate Function DesignId(ByVal index As Long) As String\n    Select Case index\n' + ids + '\n    End Select\nEnd Function\n'
    vb += '\nPrivate Function Unsupported(ByVal index As Long) As String\n    Select Case index\n' + '\n'.join(reasons) + '\n    End Select\nEnd Function\n'
    gates = []
    for i, design in enumerate(designs):
        gate = scope['version_gate'](design) if design['scripted'] else None
        if gate:
            gates.append('        Case %d: If major < %d Then VersionGate = %s & CStr(major)' % (i, gate[0], _vb(gate[1])))
    vb += '\nPrivate Function VersionGate(ByVal index As Long, ByVal major As Long) As String\n    Select Case index\n' + '\n'.join(gates) + ('\n' if gates else '') + '    End Select\nEnd Function\n'
    vb += '\nPrivate Sub BuildDesign(ByVal index As Long)\n    Select Case index\n' + '\n'.join(bodies) + '\n    End Select\nEnd Sub\n'
    vb += '\nPrivate Sub VerifyDesign(ByVal index As Long)\n    checkFailures = ""\n    checkReport = ""\n    Select Case index\n'
    for i, design in enumerate(designs):
        checks = _vb_checks(design.get('expect') or {})
        if checks and design['scripted'] and not any(o['kind'] == 'assembly' for o in design['ops']):
            vb += '        Case %d\n' % i + ''.join('            ' + c + '\n' for c in checks)
    vb += '    End Select\n    FinishChecks\nEnd Sub\n'
    names_by_design = [scope['probe_candidates'](d) if d['scripted'] else [] for d in designs]
    vb += '\nPrivate Function CandidateCount(ByVal index As Long) As Long\n    Select Case index\n'
    for i, names in enumerate(names_by_design):
        if names:
            vb += '        Case %d: CandidateCount = %d\n' % (i, len(names))
    vb += '    End Select\nEnd Function\n'
    vb += '\nPrivate Function CandidateName(ByVal index As Long, ByVal number As Long) As String\n    Select Case index\n'
    for i, names in enumerate(names_by_design):
        for k, name in enumerate(names, 1):
            vb += '        Case %d\n            If number = %d Then CandidateName = %s\n' % (i, k, _vb(name)) if k == 1 else '            If number = %d Then CandidateName = %s\n' % (k, _vb(name))
    vb += '    End Select\nEnd Function\n'
    vb += '\nPrivate Sub PlacementChecks(ByVal index As Long)\n    placementProblems = "": placementProblemCount = 0: placementChecked = 0: placementSkipped = 0\n    Select Case index\n'
    for i, design in enumerate(designs):
        if design['scripted'] and design.get('placements'):
            key = design['placements']
            vb += '        Case %d\n            RefreshComponents\n' % i
            for item in key['instances']:
                if item.get('suppressed'):
                    vb += '            placementSkipped = placementSkipped + 1\n'
                    continue
                vb += '            CheckPlacement %s, Array(%s), Array(%s), %s, %s\n' % (
                    _vb(item['path']), ', '.join(_vb(float(v)) for v in item['t']), ', '.join(_vb(float(v)) for row in item['R'] for v in row),
                    _vb(bool(key['score_t'])), _vb(bool(key['score_R'] and item.get('R_scored', True))))
                if any(k in item for k in ('config', 'external', 'flexible', 'mirrored_part')):
                    vb += '            CheckState %s, %s, %s, %s, %s\n' % (_vb(item['path']), _vb(item['config']) if 'config' in item else 'Empty',
                        _vb(item['external']) if 'external' in item else 'Empty', _vb(item['flexible']) if 'flexible' in item else 'Empty',
                        _vb(item['part']) if item.get('mirrored_part') else 'Empty')
            if key.get('bbox'):
                vb += '            CheckBox Array(%s)\n' % ', '.join(_vb(float(v)) for row in key['bbox'] for v in row)
    vb += '    End Select\n    FinishPlacements\nEnd Sub\n'
    vb += '\nPrivate Function IsAssembly(ByVal index As Long) As Boolean\n    Select Case index\n'
    for i, design in enumerate(designs):
        vb += '        Case %d: IsAssembly = %s\n' % (i, _vb(any(o['kind'] == 'assembly' for o in design['ops'])))
    vb += '    End Select\nEnd Function\n'
    vb += '\nPrivate Function IsDrawing(ByVal index As Long) As Boolean\n    IsDrawing = Len(DrawingModel(index)) > 0\nEnd Function\n'
    vb += '\nPrivate Function DrawingModel(ByVal index As Long) As String\n    Select Case index\n'
    for i, design in enumerate(designs):
        model = next((o['model'] for o in design['ops'] if o['kind'] == 'drawing'), '') if design['scripted'] else ''
        if model:
            vb += '        Case %d: DrawingModel = %s\n' % (i, _vb(model))
    vb += '    End Select\nEnd Function\n'
    vb += '\nPrivate Function MissingDependency(ByVal index As Long, ByVal folder As String) As String\n    Select Case index\n'
    for i, design in enumerate(designs):
        vb += '        Case %d\n' % i
        for op in design['ops']:
            if op['kind'] == 'drawing' and design['scripted']:
                vb += '            If Len(Dir$(folder & "\\" & %s)) = 0 Then MissingDependency = %s\n' % (_vb(op['model']+'.sldprt'), _vb('drawing: the model '+op['model']+' was not built successfully'))
        for dependency in (scope['design_dependencies'](design, True) if design['scripted'] else []):
            vb += '            If Len(Dir$(folder & "\\" & %s)) = 0 Then MissingDependency = %s\n' % (_vb(dependency+'.sldprt'), _vb('assembly insert: component '+dependency+' was not built successfully'))
    vb += '    End Select\nEnd Function\n'
    vb += '\nPrivate Function DependencyIds(ByVal index As Long) As String\n    Select Case index\n'
    for i, design in enumerate(designs):
        ids_needed = scope['design_dependencies'](design) if design['scripted'] else []
        if ids_needed:
            vb += '        Case %d: DependencyIds = %s\n' % (i, _vb(','.join(ids_needed)))
    vb += '    End Select\nEnd Function\n'
    for i, design in enumerate(designs):
        scope['CURRENT_PLACEMENTS'] = design.get('placements')
        body = '' if reasons[i] != '        Case %d: Unsupported = ""' % i else _vb_ops(design['ops'], scope)
        vb += '\nPrivate Sub Build%d()\n' % i
        # Emit only used declarations, keeping the structural lint meaningful.
        declarations = {'data':'Object', 'feature':'Object', 'active':'Object', 'segment':'Object', 'segments':'Variant', 'p':'Variant', 'q':'Variant', 'middle':'Variant', 'support':'Object', 'radii':'Variant', 'axis1':'Object', 'axis2':'Object', 'transform':'Variant', 'span':'Variant', 'display':'Object', 'tangentTry':'Long', 'tangentAlign':'Long', 'tangentLog':'String', 'tangentText':'String', 'tangentOk':'Boolean', 'tangentRadius':'Double', 'mateFirst':'String', 'mateSecond':'String'}
        import re
        # A name inside a string literal (the logged recipe parameters) is not a use.
        code = re.sub(r'"(?:[^"]|"")*"', '""', body)
        for name, typ in declarations.items():
            if re.search(r'\b' + name + r'\b', code, re.I):
                vb += '    Dim ' + name + ' As ' + typ + '\n'
        vb += body + '\nEnd Sub\n'
    py = '# Generated from the shared SolidWorks recipe spec. Python 3 + pywin32.\n'
    py += '# Full template paths; empty means automatic discovery.\nTEMPLATE_PART = ""\nTEMPLATE_ASSEMBLY = ""\nTEMPLATE_DRAWING = ""\n\n'
    py += ''.join('%s = %d\n' % pair for pair in SW_CONSTANTS.items())
    py += 'SUPPORTED_NAMES = ' + repr(sorted(SUPPORTED_OPS)) + '\n'
    py += 'DESIGNS = ' + repr(designs) + '\n' + python_runtime
    vb = rename_vba_reserved(instrument_vba(vb))
    clashes = vba_reserved_identifiers(vb)
    if clashes:
        raise ValueError('generated VBA uses reserved words as identifiers: ' + ', '.join(clashes))
    return {'builders/dist/solidworks/build_solidworks.py': py,
            'builders/dist/solidworks/FixtureBuilder.bas': vb}


if __name__ == '__main__' and sys.argv[1:] == ['--next-version']:
    print(next_version())
