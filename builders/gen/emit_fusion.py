"""Generate self-contained LOCAL Fusion queue and Scripts-and-Add-Ins runners.

Geometry ported from the project's verified build_parts.py, without its cloud,
identity, or workstation dependencies. No Autodesk samples are incorporated.
"""
import copy
import json
import math
import re
from pathlib import Path
try:
    from . import core, version_guard
except ImportError:
    # Loaded by path (tests, the generator): the sibling modules are in this file's own folder.
    import sys
    if str(Path(__file__).resolve().parent) not in sys.path:
        sys.path.insert(0, str(Path(__file__).resolve().parent))
    import core, version_guard

# The builder version is <date>.<n> (our rule, 2026-11-21); the rule lives in version_guard.py. The date is
# the real build date, or the last published date when that is later, never in the future. On the last
# published date the counter continues from it; on a later date it restarts at 1.
# When a version is published, set LAST_PUBLISHED to it.
HANDOFF = Path(__file__).with_name('handoff_runtime.py')   # hand-off, parts, budget and preflight block, shared with the other Python builders
PRIVACY = Path(__file__).with_name('privacy_runtime.py')   # the privacy block, embedded verbatim (shared with the FreeCAD builder)
BUILDER_VERSION = '2026.12.14.1'
LAST_PUBLISHED = '2026.11.27.1'

SUPPORTED_OPS = frozenset({"sketch", "extrude", "revolve", "hole", "fillet",
                           "fillet_variable", "chamfer", "pattern_rect", "pattern_circ", "shell",
                           "thread", "assembly", "app_specific"})


# The recipes every program shares (families P, S, A, X, E and the shared part of D) come from the Inventor
# spec, which is the full common list; the Fusion spec only holds the Fusion-only families (F, M, D). Which of
# them Fusion can make is decided HERE, not by the program lists in the booklet, so the builder does not wait
# for the booklet to name Fusion. None means "Fusion makes it"; a string is the plain reason Fusion does not.
# A key is a recipe id (every twin) or one design id (P05e); a design key wins. Every common recipe must have
# a row (test_fusion_common checks it), so a new recipe in the spec forces a decision.
COMMON_SOURCE = 'inventor'
COMMON_FAMILIES = 'PSAXED'
COMMON_ACTIONS = frozenset({'parameter', 'mirror', 'sketch3d', 'appearance', 'work_plane', 'split', 'coil',
                            'interpolation_spline_sketch'})
# Sheet-metal mappings use the API types already exercised by this runtime.
# The bend transition is a setting of corner closures only: an edge flange has none.
BEND_TRANSITION = ("Fusion's edge flange has no bend-transition setting: EdgeFlangeInput has no such property "
               "(BendTransitionTypes belongs only to CornerClosureFeatureInput)")
# API reference entry points: https://help.autodesk.com/cloudhelp/ENU/Fusion-360-API/files/
# FlangeFeatures_createContourFlangeInput.htm, MirrorFeatures_createInput.htm,
# ThroughAllExtentDefinition_create.htm. Do not infer additional sheet-metal members.
SHEET_BLOCKERS = {
    'S09': "We have no verified public FlangeFeatures.createContourFlangeInput member for attaching a contour to an existing edge with edge extents and preserving a failed feature; the known call creates a new contour flange from profiles and a distance",
    'S10': "We have no verified public Features member for joining two existing sheet faces by a bend selected by two edges; an edge flange does not implement this recipe",
    'S11': "We have no verified public Features member for a selective Unfold and Refold of the flange bend about a stationary face; Component.createFlatPattern creates a separate flat pattern instead",
    'S12': "We have no verified public Features member for Unfold and Refold around a cut through the flattened bend; Component.createFlatPattern cannot refold an edited flat pattern into the source body",
}
DRAWINGS = ("Fusion's public API cannot create drawing documents or views, and a drawing is made from a design saved "
            "to the cloud, which this builder never does")
COMMON = {
    # P: every part recipe. Fusion makes all of them with its own features.
    **dict.fromkeys('P%02d' % n for n in range(1, 18)),
    'P18': None,
    'P19': None,
    'P20': None, 'P33': None,
    # X: extra features. The coil has no create call (CoilFeatures only lists and reads); it is built as a sweep of
    # the profile along a helix wire, which gives the same solid. The flat spiral has no helix wire.
    **dict.fromkeys('X%02d' % n for n in range(1, 16)),
    'X10f': ("Fusion has no flat spiral: CoilFeatures only lists and reads coils (it has no create call), and the "
             "helix wire the other coils are swept along cannot be flat"),
    # E: extents, bodies and splits. A trim split is Split Body plus removing the other half; a surface tool is a
    # surface extrude of the sketched line.
    'E01': None, 'E02': None, 'E03': None,
    # S: sheet metal.
    # A: assemblies. Fusion has joints, not assembly constraints: a mate or flush becomes a planar joint (the
    # faces touch or lie flush and still slide), an insert becomes a revolute joint about the shared axis.
    'A01': None, 'A07': None, 'A10': None,
    'A27': None,
    'A27a': 'The local Fusion archive exporter creates .f3d files; this emitter has no verified .f3z export path for a nested assembly archive.',
    'A02': None, 'A03': None, 'A05': None,
    'A04': ("Fusion has no angle constraint between two faces: a joint's angle turns one part about the joint axis, "
            "which does not set the angle between the planes of two faces"),
    'A06': ("Fusion has no tangent constraint between a cylinder and a plane: its joints cannot hold a cylindrical "
            "face against a planar face, and the API has no tangent relationship"),
    'A08': ("Fusion's configurations are the nearest to model states, but creating one is refused on this account "
            "(Design.createConfiguredDesign: 'Cannot create configuration top table as the user is restricted')"),
    'A09': ("Fusion has no view representations; its configurations could hide the part, but creating one is "
            "refused on this account (Design.createConfiguredDesign: 'Cannot create configuration top table as the "
            "user is restricted')"),
    # A11 to A26 (assembly v2). Placements, nested subassemblies, joints with limits, mirror, patterns and suppression
    # are probed on Fusion 2706.1.17 (FUSION-PROBES.md); the rest is a decision, with the reason on the card.
    **dict.fromkeys('A%d' % n for n in range(11, 23)),
    'A19c': ("Fusion's ball joint has no cone limit (BallJointMotion has per-axis limits only, so a box limit cannot hold a "
             "45 degree cone), and it accepts only the (pitch Z, yaw X) pairing from a point anchor, so it cannot tilt the pin "
             "45 degrees about Y"),
    'A23': ("A linked part needs Insert into Current Design from a cloud DataFile, and this builder account is a Personal-use "
            "license at its editable-file limit (10 of 10), so a cloud upload is refused or unprovable; not tested"),
    'A24': ("Fusion has no flexible subassembly: every component moves as its own body, so a subassembly cannot be made "
            "flexible and then have one of its parts moved inside one instance only"),
    'A25': None,
    'A26': ("Fusion's configurations are refused on this account (Design.createConfiguredDesign: 'Cannot create "
            "configuration top table as the user is restricted')"),
    # D: the shared parts and drawings.
    'D04': None, 'D05': DRAWINGS, 'D06': None, 'D07': DRAWINGS,
    # D10 and D19 are in Fusion's own spec; D11 to D18 are the drawing companions of the P and D recipes (the drawing is not made).
    **{'D%d' % n: DRAWINGS for n in range(11, 19)},
}
COMMON.update({'S%02d' % n: None for n in (1, 2, 3, 4, 5, 6, 7, 13)})
COMMON.update(SHEET_BLOCKERS)
COMMON.update({'S08': None, 'S14': None, 'S15': None})
COMMON['S02i'] = BEND_TRANSITION
# P21-P32 and S16-S17 isolate one Inventor feature setting each for the Inventor exporter; the booklet marks them
# Inventor only, so Fusion volunteers are not asked for them.
COMMON.update({rid: 'Inventor-only isolation recipe: the booklet asks only Inventor volunteers for it.'
               for rid in ['P%02d' % n for n in range(21, 33)] + ['S16', 'S17']})
COMMON['S03f'] = ("Measured on Fusion 2706.1.17: a full-width round bend relief on two meeting flanges leaves the part "
                  "identical to the same flanges with the default relief (S03f and S03a both 17300.05 mm3); Fusion cuts a "
                  "bend relief only at the free end of a bend, and the corner has its own relief")
# Fusion's own Appearance Library names for the plain colors the recipes ask for. Looked up by exact name at run time.
APPEARANCES = {'red': 'Paint - Enamel Glossy (Red)', 'blue': 'Paint - Enamel Glossy (Blue)',
               'green': 'Paint - Enamel Glossy (Green)'}


def common_rows(spec, common=True):
    """Common recipes from the shared spec, with this builder's capability decision applied."""
    if not (common and isinstance(spec, dict) and spec.get('schema_version') and spec.get('app') == 'fusion'):
        return []
    own = {r['id'] for r in spec['recipes']}
    shared = core.load_spec(COMMON_SOURCE)
    rows = [copy.deepcopy(r) for r in shared['recipes'] if r['id'][0] in COMMON_FAMILIES and r['id'] not in own]
    for recipe in rows:
        if recipe['id'] == 'P04':
            for key in ('f', 'g', 'h'):
                recipe['variants'][key].pop('scripted', None)
                recipe['variants'][key].pop('why_not', None)
                recipe['variants'][key]['notes'] = 'TimelineObject.isSuppressed: not yet checked on a real Fusion run'
        if recipe['id'] == 'P17':
            for variant in recipe['variants'].values():
                variant.pop('scripted', None)
                variant.pop('why_not', None)
                settings = variant['ops'][-1]['spec']
                settings['profile'] = settings.pop('family')
                settings['size'] = {'1/4-20 UNC': 0.25, '#10-32 UNF': 0.190}.get(settings['designation'], 6)
                settings['hand'] = 'right' if settings.pop('right_handed') else 'left'
                settings.pop('start_edge')
    return rows


MIRROR_POINTS = ('c', 'p', 'p1', 'p2', 'a', 'b', 'through', 'contains', 'at', 'pick', 'tangent')
MIRROR_AXES = {'YZ': 0, 'XZ': 1}


def mirror_ops(value, axis):
    """The same part recipe with every coordinate reflected across the world plane that is normal to `axis` (0 = X,
    1 = Y), for a mirror made as a new part: points and vectors negate that component, a "+X" style normal flips."""
    if isinstance(value, list):
        return [mirror_ops(item, axis) for item in value]
    if not isinstance(value, dict):
        return value
    result = {}
    for key, item in value.items():
        if key in MIRROR_POINTS and isinstance(item, list) and len(item) == 3 and all(isinstance(v, (int, float)) for v in item):
            item = [-v if i == axis else v for i, v in enumerate(item)]
        elif key == 'normal' and isinstance(item, str) and item[-1:] == 'XYZ'[axis] and item[:1] in '+-':
            item = ('-' if item[0] == '+' else '+') + item[1:]
        else:
            item = mirror_ops(item, axis)
        result[key] = item
    return result


def embed_parts(ops, ops_of):
    """A placed part carries its own recipe (it is built as a component the first time it is placed); a new mirrored
    part carries the source recipe reflected across its plane. Subassembly ops are walked too."""
    for op in ops:
        if op.get('type') != 'assembly':
            continue
        place = op.get('place')
        if isinstance(place, dict) and 'part' in place and place['part'] in ops_of:
            place['ops'] = copy.deepcopy(ops_of[place['part']])
        mirror = op.get('mirror')
        if isinstance(mirror, dict) and mirror.get('part_name') == 'P04a-mirrored':
            source = next((o['place'] for o in ops if o.get('place', {}).get('name') == mirror['component']), None)
            base = mirror['plane']['base']
            if source and source.get('part') in ops_of and base in MIRROR_AXES:
                mirror['ops'] = mirror_ops(copy.deepcopy(ops_of[source['part']]), MIRROR_AXES[base])
        if isinstance(op.get('subassembly'), dict):
            embed_parts(op['subassembly']['ops'], ops_of)


def design_ids(spec):
    """Every design id this builder reports for the spec (its own and the common ones), in order."""
    return [row["id"] for row in _rows(spec)]


def _rows(spec, common=True):
    recipes = spec.get('recipes', spec) if isinstance(spec, dict) else spec
    extra = common_rows(spec, common)
    rows = _recipes({'recipes': list(recipes) + extra}) if extra else _recipes(spec)
    ids = {r['id'] for r in extra}
    ops_of = {row['id']: row['ops'] for row in rows}
    for row in rows:
        recipe_id = row['id'][:-1]
        if recipe_id not in ids:
            continue
        # An inserted part becomes a component built from that part's own recipe, placed at the origin (the
        # recipes' "off to the side" default placement is the origin too: the ring's own geometry is off to the side).
        embed_parts(row['ops'], ops_of)
        for op in row['ops']:
            if op.get('type') == 'extrude' and op.get('direction') == 'sym' and 'symmetric_measure' not in op:
                # The shared spec's symmetric distance is the whole distance (E01b: 10 gives z = -5 to 5, volume
                # 6000); Fusion's default measures each side, which made the block 20 thick (12000).
                op['symmetric_measure'] = 'whole'
            insert = op.get('insert') if op.get('type') == 'assembly' else None
            if (insert and {'recipe', 'at'} <= set(insert) <= {'recipe', 'at', 'grounded', 'name'}
                    and insert['recipe'] in ops_of and insert['at'] in ([0, 0, 0], 'off_to_side_default', 'default')):
                # A part inserted without a name is called by its design id, which is how a constraint names it.
                op.pop('insert')
                op['component'] = dict(name=insert.get('name', insert['recipe']), ops=copy.deepcopy(ops_of[insert['recipe']]),
                                       grounded=insert.get('grounded', False))
        if recipe_id == 'S14':
            # The shared mirror names its preceding flange implicitly.
            for op in row['ops']:
                if op.get('type') == 'sheetmetal' and op.get('action') == 'flange':
                    op['name'] = 'flange'
        reason = COMMON.get(row['id'], COMMON.get(recipe_id))
        if recipe_id not in COMMON and row['id'] not in COMMON:
            reason = 'Not yet assessed for Fusion'
        if reason:
            row.update(scripted=False, why_not=reason, ops=[])
    for row in rows:
        if not row.get('scripted', True):
            row['ops'] = []  # a recipe Fusion does not make carries no ops, only its reason
    return rows


def _recipes(spec):
    """Accept the structured spec; core-resolved lists are also accepted."""
    recipes = spec.get("recipes", spec) if isinstance(spec, dict) else spec
    if isinstance(recipes, dict):
        recipes = list(recipes.values())
    by_id = {r["id"]: r for r in recipes}
    resolved = {}

    def variant(recipe, suffix):
        key = recipe["id"] + suffix
        if key in resolved:
            if resolved[key] is None:
                raise ValueError("Cyclic Fusion recipe inheritance: " + key)
            return copy.deepcopy(resolved[key])
        resolved[key] = None
        v = recipe["variants"][suffix]
        ops = []
        parent = v.get("from") or v.get("base", recipe.get("base"))
        if parent:
            parent_id = recipe["id"] if parent in recipe["variants"] else parent[:-1]
            parent_suffix = parent if parent in recipe["variants"] else parent[-1]
            ops = variant(by_id[parent_id], parent_suffix)["ops"]
        for edit in v.get("edit", []):
            index = edit.get("index", edit.get("name", edit.get("op_index", edit.get("op"))))
            if isinstance(index, str):
                index = next(i for i, op in enumerate(ops) if op.get("name") == index)
            changes = edit.get("set", edit.get("changes", edit.get("params", {})))
            if edit.get("delete"):
                del ops[index]
            elif edit.get("suppress"):
                ops[index]["suppressed_in_tree"] = True    # booklet 1.90: stays in the tree (core.py does the same)
            elif "replace" in edit:
                ops[index] = copy.deepcopy(edit["replace"])
            else:
                ops[index].update(copy.deepcopy(changes))
        ops += copy.deepcopy(v.get("ops", []))
        result = dict(id=key, ops=ops, scripted=v.get("scripted", recipe.get("scripted", True)),
                      why_not=v.get("why_not", recipe.get("why_not", "")))
        if v.get("notes"):
            result["notes"] = v["notes"]
        resolved[key] = result
        return copy.deepcopy(result)

    rows = []
    for r in recipes:
        if "variants" in r:
            rows.extend(variant(r, suffix) for suffix in r["variants"])
        else:
            rows.append(copy.deepcopy(r))
    return rows


def _refusal(ops):
    """The NotScripted message the generated runtime would raise for these ops, or None."""
    scope = {'json': json, 'math': math, 're': re, 'COMMON_SOURCE': COMMON_SOURCE,
             'COMMON_ACTIONS': tuple(sorted(COMMON_ACTIONS)), 'APPEARANCES': APPEARANCES}
    exec(CAM_RUNTIME + RUNTIME_FOOTER.split("\ndef clean_step", 1)[0], scope)
    try:
        scope['translate'](copy.deepcopy(ops))
    except scope['NotScripted'] as exc:
        return str(exc)
    return None


def emit(spec, common=True):
    version_guard.check_version_date(BUILDER_VERSION, LAST_PUBLISHED)
    rows = _rows(spec, common)
    # These newly enabled appearance twins must preserve their specified solid.
    for row in rows:
        if row['id'] in ('F11a', 'F11b', 'F64a', 'F64b', 'F64c', 'F66b', 'F66c', 'F68b', 'F68c'):
            source = core.load_spec('fusion')
            source = next(r for r in source['recipes'] if r['id'] == row['id'][:-1])
            row['readback'] = copy.deepcopy(source['expect'][row['id'][-1]])   # only these rows check their solid after building
    for row in rows:
        if row['id'] in ('F66b', 'F66c'):
            row['readback']['bodies'] = [
                {'volume': 1600, 'bbox': [[-10,-10,12],[10,10,16]]},
                {'volume': 960, 'bbox': [[-4,-5,0],[4,5,12]]}]
        if row['id'].startswith(('F52', 'F53', 'F54', 'F55', 'F58', 'F59')):
            row['notes'] = ['not yet checked on a real Fusion run']
    # A recipe the target emitter refuses is never scripted, whatever the spec default says.
    for row in rows:
        if row.get("scripted", True):
            refusal = _refusal(row["ops"])
            if refusal:
                row["scripted"] = False
                row["why_not"] = refusal
    if len({row["id"] for row in rows}) != len(rows):
        raise ValueError("Duplicate Fusion recipe ID")
    for row in rows:
        if not re.fullmatch(r"[A-Za-z][A-Za-z0-9_-]*", row["id"]):
            raise ValueError("Unsafe Fusion recipe ID")
    data = "RECIPES = json.loads(" + repr(json.dumps(rows, sort_keys=True)) + ")\n"
    shared = ("COMMON_SOURCE = %r\nCOMMON_ACTIONS = %r\nAPPEARANCES = %r\n"
              % (COMMON_SOURCE, tuple(sorted(COMMON_ACTIONS)), APPEARANCES))
    common = (RUNTIME_HEADER + data + shared + GEOMETRY + CAM_RUNTIME + RUNTIME_FOOTER + '\n\n' + PRIVACY.read_text(encoding='utf-8') + '\n\n' + HANDOFF.read_text(encoding='utf-8')).replace('@@BUILDER_VERSION@@', BUILDER_VERSION)
    manifest = json.dumps({"autodeskProduct": "Fusion", "type": "script",
                           "id": "a71935ba-8ac8-42db-9d58-9510a9a53436", "author": "",
                           "description": {"": "Build local fixture archives and STEP files"},
                           "version": "1.0.0", "runOnStartup": False,
                           "supportedOS": "mac|windows", "editEnabled": True}, indent=2) + "\n"
    return {
        "builders/dist/fusion/FixtureBuilder/FixtureBuilder.manifest": manifest,
        "builders/dist/fusion/fixture_job.py": "SCRIPT_NAME = 'fixture_job'\n" + common +
            "\nif __name__ == 'job':\n    main(app, adsk)\n",
        "builders/dist/fusion/FixtureBuilder/FixtureBuilder.py": "SCRIPT_NAME = 'FixtureBuilder'\n" + common +
            "\ndef run(context):\n    import adsk.core\n    import adsk.fusion\n"
            "    globals()['SHOW_RESULT_DIALOG'] = True\n"
            "    main(adsk.core.Application.get(), adsk)\n",
    }


RUNTIME_HEADER = r'''# Generated by builders/gen/emit_fusion.py; LOCAL only.
# Queue: copy fixture_job.py into ~/CAMFixtures/queue/ while the add-in runs.
# Standalone: Utilities > Scripts and Add-Ins > +, select FixtureBuilder, Run.
# Output defaults to C:\Users\Public\FixtureOut on Windows and ~/FixtureBuilder/out on Mac; set FIXTURE_OUTPUT in queue globals
# to select a different output parent (refused when its path has your user name or OneDrive). Every run writes to a NEW folder named
# <script name>-Fusion-<builder version> (then -2, -3, ...) inside that parent; an existing
# folder is never reused, cleared or overwritten.
# To build only some recipes: in the queue, set RECIPE_FILTER = ['F01a', ...] in the job's globals; in
# Scripts and Add-Ins, put the ids in a text file named recipes.txt beside this script (one line, or one
# per line; commas or spaces between ids; # starts a comment). No filter and no recipes.txt: every recipe.
# Run in parts: write a part number (1, 2, ...) in part.txt beside this script, or set RUN_PART below. Each part has its own
# folder and zip; a part is about 20 recipes. Each recipe has a 120 s time budget, checked between steps.
# The finished zip is also copied to the Desktop (as the operating system resolves it) and shown; the box ends with
# "Attach this file in the DM:" and its full path.
# The zip holds FixtureBuilder.log (builder version and one line per recipe, no paths or names).
import json
import math
import os
import shutil
import re
import sys
import time
import zipfile
from pathlib import Path

BUILDER_VERSION = '@@BUILDER_VERSION@@'
# Run in parts: 'all' runs every recipe in one go. Put a part number here (or in part.txt beside this script, or
# FIXTURE_PART) to run only that part: about 20 recipes, its own folder and zip, "part k of N" in results.json.
RUN_PART = 'all'

'''

GEOMETRY = r'''
# Assembly recipes A11 and up. world = R*local + t, t in mm; Fusion's own units are cm and radians.
ASM = {'parts': {}, 'subs': {}}
ASM_IDENTITY = [[1.0, 0.0, 0.0], [0.0, 1.0, 0.0], [0.0, 0.0, 1.0]]
ASM_AXES = {'X': (1.0, 0.0, 0.0), 'Y': (0.0, 1.0, 0.0), 'Z': (0.0, 0.0, 1.0)}


def asm_matmul(a, b):
    return [[sum(a[i][k]*b[k][j] for k in range(3)) for j in range(3)] for i in range(3)]


def asm_apply(r, v):
    return [sum(r[i][k]*v[k] for k in range(3)) for i in range(3)]


def asm_transpose(r):
    return [[r[j][i] for j in range(3)] for i in range(3)]


def asm_rotation(turns):
    """The turns in the order given, each counter-clockwise about a world axis through the origin."""
    result = ASM_IDENTITY
    for axis, degrees in turns:
        a = math.radians(degrees)
        c, s = math.cos(a), math.sin(a)
        r = {'X': [[1, 0, 0], [0, c, -s], [0, s, c]], 'Y': [[c, 0, s], [0, 1, 0], [-s, 0, c]],
             'Z': [[c, -s, 0], [s, c, 0], [0, 0, 1]]}[axis]
        result = asm_matmul(r, result)
    return result


def asm_matrix(core, r, t):
    m = core.Matrix3D.create()
    for i in range(3):
        for j in range(3):
            m.setCell(i, j, r[i][j])
        m.setCell(i, 3, t[i]/10)
    return m


def asm_read(occurrence):
    m = occurrence.transform2
    return [[m.getCell(i, j) for j in range(3)] for i in range(3)], [m.getCell(i, 3)*10 for i in range(3)]


def asm_ungroup_copies(copies, observations):
    """Pattern copies come back grounded to their parent (inherited from the source), but a pattern copy is a free
    instance. Ungrounding the copy occurrence ungrounds every leaf in it. If Fusion refuses, say so instead of failing."""
    kept = 0
    observations['pattern_copies_grounded'] = []
    for copy in copies:
        try:
            copy.isGroundToParent = False
            still = bool(copy.isGroundToParent)
        except Exception:
            still = True
        observations['pattern_copies_grounded'].append(still)
        if still:
            kept += 1
    if kept:
        observations['pattern_grounded_note'] = ('Fusion keeps pattern copies grounded to their parent (%d of %d stayed '
                                                 'grounded), so the grounded flags of the copies differ from the booklet' % (kept, len(copies)))
    return kept


def asm_same(r1, t1, r2, t2):
    return (all(abs(r1[i][j]-r2[i][j]) < 1e-4 for i in range(3) for j in range(3))
            and all(abs(t1[i]-t2[i]) < 1e-3 for i in range(3)))


def asm_text(r, t):
    return 't=%s R=%s' % ([round(v, 4) for v in t], [[round(v, 4) for v in row] for row in r])


def asm_local(world, occurrence):
    r, t = asm_read(occurrence)
    return asm_apply(asm_transpose(r), [world[i]-t[i] for i in range(3)])


def asm_expected_pose(motion, r0, t0):
    """Where the moving part ends up: the joint point stays put for a turn, moves along its axis for a slide."""
    kind, pose = motion['kind'], motion.get('pose') or {}
    offset = motion.get('offset') or [0, 0, 0]
    at = [motion['at'][i]+offset[i] for i in range(3)]
    axis = motion['axis']
    local = asm_apply(asm_transpose(r0), [at[i]-t0[i] for i in range(3)])   # the joint point in the part's own frame
    r, shift = r0, [0.0, 0.0, 0.0]
    if kind in ('revolute', 'cylindrical'):
        r = asm_matmul(asm_rotation([(axis, pose.get('angle_deg', 0))]), r0)
    if kind in ('slider', 'cylindrical'):
        shift = [pose.get('travel_mm', 0)*v for v in ASM_AXES[axis]]
    if kind == 'planar':
        r = asm_matmul(asm_rotation([(axis, pose.get('angle_deg', 0))]), r0)
        shift = [pose.get('u_mm', 0), pose.get('v_mm', 0), 0.0]
    if kind == 'ball' and pose.get('tilt_deg'):
        r = asm_matmul(asm_rotation([(pose['tilt_axis'], pose['tilt_deg'])]), r0)
    moved = asm_apply(r, local)
    return r, [at[i]+shift[i]-moved[i] for i in range(3)]


def set_dim_expression(dim, expression):
    """Drive a sketch dimension. In a direct (no history) design a dimension has no model parameter (verified on our Fusion:
    parameter is None), and the geometry is already drawn at its size, so the dimension stays and only the expression is skipped."""
    parameter = dim.parameter
    if parameter is None:
        return False
    parameter.expression = expression
    return True


def set_design_type(design, mode, fusion):
    target = (fusion.DesignTypes.DirectDesignType if mode == 'direct'
              else fusion.DesignTypes.ParametricDesignType)
    design.designType = target
    if design.designType != target:
        raise RuntimeError('Design history mode did not take: ' + mode)


def move_timeline_marker(design, settings, named):
    # Timeline.markerPosition counts items before the marker; TimelineObject.index is zero-based.
    timeline = design.timeline
    position = (named[settings['before']].timelineObject.index
                if 'before' in settings else timeline.count)
    timeline.markerPosition = position
    if timeline.markerPosition != position:
        raise RuntimeError('Timeline marker did not take the requested position')
    return position


def build(design, recipe, adsk, component=None):
    core, fusion = adsk.core, adsk.fusion
    root = component or design.rootComponent
    if component is None:
        ASM['parts'].clear()
        ASM['subs'].clear()
    design.designType = fusion.DesignTypes.ParametricDesignType
    design.unitsManager.distanceDisplayUnits = fusion.DistanceUnits.MillimeterDistanceUnits
    V = lambda n: core.ValueInput.createByString(str(n) + ' mm')
    P = lambda xyz: core.Point3D.create(*(v / 10 for v in xyz))
    def collection(items):
        col = core.ObjectCollection.create()
        for item in items:
            col.add(item)
        return col
    def selected_profiles(ref):
        if ref == 'last':
            sketch = sketches[-1]
            profiles = list(sketch.profiles)
            if id(sketch) not in projecting:
                # Measured on Fusion 2706.1.17 (X14a): a sketch made on a model face also holds the face's own
                # outline as reference curves, so the face minus the drawn shape is a second profile and
                # "every profile" extruded the whole face. That profile has a loop made only of reference curves;
                # a drawn shape that merely touches the outline (F32 wings) has a loop of mixed curves and stays.
                profiles = [p for p in profiles
                            if not any(all(curve.sketchEntity.isReference for curve in loop.profileCurves)
                                       for loop in p.profileLoops)]
            else:
                # A sketch that projects an edge on purpose (X04a/b: three lines closed by the block's top edge)
                # also holds the face outline, so the face minus the drawn region is one more profile that shares
                # the drawn lines; "every profile" extruded the whole face (built 9000 against 6500). The region
                # the recipe names is bounded only by drawn curves and the edges it projected; the rest of the
                # face has other outline curves in its loop.
                own = projected.get(id(sketch), set())
                def ours(curve):
                    entity = curve.sketchEntity
                    return not entity.isReference or entity.entityToken in own
                region = [p for p in profiles if all(ours(c) for loop in p.profileLoops for c in loop.profileCurves)]
                if not region:
                    # The projection did not come back as the same curve: take the smallest region.
                    region = [min(profiles, key=lambda p: p.areaProperties().area)] if profiles else []
                profiles = region
            if not profiles:
                raise RuntimeError('Extrude sketch has no closed profile')
            return collection(profiles)
        picks = ref if isinstance(ref, list) else [ref]
        sketch = named[picks[0]['sketch']] if picks[0].get('sketch') else sketches[-1]
        # ProfileCurve.geometry is clipped at intersections, unlike sketchEntity.
        # Test every stroked segment independently: no curve ordering assumption.
        boundaries = []
        for profile in sketch.profiles:
            loops = []
            for loop in profile.profileLoops:
                segments = []
                for curve in loop.profileCurves:
                    evaluator = curve.geometry.evaluator
                    ok, low, high = evaluator.getParameterExtents()
                    if not ok:
                        raise RuntimeError('Profile boundary parameter evaluation failed')
                    ok, points = evaluator.getStrokes(low, high, 1e-7)
                    if not ok or len(points) < 2:
                        raise RuntimeError('Profile boundary stroke evaluation failed')
                    segments.extend(zip(points, points[1:]))
                loops.append(segments)
            boundaries.append((profile, loops))
        selected = []
        for pick in picks:
            point = sketch.modelToSketchSpace(P(pick['pick']))
            if abs(point.z) > 1e-5:
                raise RuntimeError('Profile pick lies off the sketch plane')
            matches = []
            for profile, loops in boundaries:
                inside = False
                for segments in loops:
                    for a, b in segments:
                        dx, dy = b.x-a.x, b.y-a.y
                        length2 = dx*dx+dy*dy
                        t = 0 if not length2 else max(0, min(1, ((point.x-a.x)*dx+(point.y-a.y)*dy)/length2))
                        if math.hypot(point.x-a.x-t*dx, point.y-a.y-t*dy) <= 1.01e-5:
                            raise RuntimeError('Profile pick lies on a region boundary')
                        if (a.y > point.y) != (b.y > point.y) and point.x < a.x+(point.y-a.y)*dx/dy:
                            inside = not inside
                if inside:
                    matches.append(profile)
            if len(matches) != 1:
                raise RuntimeError('Profile region selection was not unique')
            if matches[0] not in selected:
                selected.append(matches[0])
        return collection(selected)
    def edge_at(selector):
        # Straight-edge geometric selector: project the supplied point onto each
        # segment, check its direction, then demand exactly one match.
        wanted = selector['edge']
        point = P(wanted['through'])
        axis = 'XYZ'.index(wanted['dir'])
        found = []
        for body in root.bRepBodies:
            for edge in body.edges:
                if not edge.startVertex or not edge.endVertex:
                    continue
                a, b = edge.startVertex.geometry, edge.endVertex.geometry
                av, bv, pv = ([getattr(v, k) for k in 'xyz'] for v in (a, b, point))
                delta = [bv[i] - av[i] for i in range(3)]
                if abs(delta[axis]) < 1e-8 or any(abs(delta[i]) > 1e-5 for i in range(3) if i != axis):
                    continue
                t = (pv[axis] - av[axis]) / delta[axis]
                if -1e-8 <= t <= 1+1e-8 and all(abs(av[i]+t*delta[i]-pv[i]) <= 1e-5 for i in range(3)):
                    # End vertices alone cannot distinguish a curved edge.
                    if edge.geometry.curveType == core.Curve3DTypes.Line3DCurveType:
                        found.append(edge)
        if len(found) != 1:
            raise RuntimeError('Coordinate edge selection was not unique (%d straight edges parallel to %s pass through %s)'
                               % (len(found), wanted['dir'], [round(v * 10, 3) for v in (point.x, point.y, point.z)]))
        return found[0]
    def vertex_at(selector):
        point = P(selector['point'])
        body = root.bRepBodies.item(selector['body'])
        found = [v for v in body.vertices
                 if sum((getattr(v.geometry, k)-getattr(point, k))**2 for k in 'xyz') <= 1e-12]
        if len(found) != 1:
            raise RuntimeError('Vertex selection was not unique (%d matches)' % len(found))
        return found[0]
    def face_at(selector):
        wanted = selector['face']
        point = P(wanted['contains'])
        axis = 'XYZ'.index(wanted['normal'][-1])
        sign = -1 if wanted['normal'][0] == '-' else 1
        found = []
        owner = None
        target = root
        if selector.get('component'):
            scope = selector['component']
            if scope in occurrences:
                matches = [occurrences[scope]]
            else:
                matches = [o for o in design.rootComponent.occurrences
                           if o.name == scope or o.component.name == scope
                           or o.component.name + ':1' == scope]
            if len(matches) != 1:
                raise RuntimeError('Start component selection was not unique')
            owner = matches[0]
            target = owner.component
            # The recipe's point and normal are world values; the faces are read in the component's own frame.
            rotation, shift = asm_read(owner)
            local = asm_local([v*10 for v in (point.x, point.y, point.z)], owner)
            point = P(local)
            wanted_normal = asm_apply(asm_transpose(rotation), [sign if i == axis else 0 for i in range(3)])
            axis = max(range(3), key=lambda i: abs(wanted_normal[i]))
            sign = 1 if wanted_normal[axis] > 0 else -1
        for body in target.bRepBodies:
            for face in body.faces:
                evaluator = face.evaluator
                ok, uv = evaluator.getParameterAtPoint(point)
                if not ok or not evaluator.isParameterOnFace(uv):
                    continue
                ok, actual = evaluator.getPointAtParameter(uv)
                normal_ok, normal = evaluator.getNormalAtPoint(point)
                if (ok and normal_ok and actual.distanceTo(point) <= 1e-5
                        and getattr(normal, 'xyz'[axis])*sign > .99999):
                    found.append(face)
        if len(found) != 1:
            raise RuntimeError('Coordinate face selection was not unique')
        return found[0].createForAssemblyContext(owner) if owner else found[0]
    def world_offset(base, offset):
        # A recipe offset is along the world axis of the base plane; Fusion offsets along the plane's own
        # normal, which for the XZ plane points the other way. Read the normal rather than assume it.
        if isinstance(base, str) and base in ('XY', 'XZ', 'YZ'):
            normal = plane_at(base).geometry.normal
            along = getattr(normal, 'xyz'[{'XY': 2, 'XZ': 1, 'YZ': 0}[base]])
            return offset if along > 0 else -offset
        return offset
    def plane_at(plane):
        if isinstance(plane, str):
            return {'XY':root.xYConstructionPlane, 'XZ':root.xZConstructionPlane,
                    'YZ':root.yZConstructionPlane}[plane]
        if 'face' in plane:
            return face_at(plane)
        key = json.dumps(plane, sort_keys=True)
        if key not in planes:
            inp = root.constructionPlanes.createInput()
            if not inp.setByOffset(plane_at(plane['base']), V(world_offset(plane['base'], plane['offset']))):
                raise RuntimeError('Offset plane input failed')
            planes[key] = root.constructionPlanes.add(inp)
        return planes[key]
    def face_holds(face, point):
        evaluator = face.evaluator
        ok, uv = evaluator.getParameterAtPoint(point)
        if not ok or not evaluator.isParameterOnFace(uv):
            return False
        ok, actual = evaluator.getPointAtParameter(uv)
        return bool(ok) and actual.distanceTo(point) <= 1e-5
    def circle_edge_at(selector, owner):
        # A circular edge given by a point on it and the tangent there, on one inserted component.
        wanted = selector['edge']
        point = P(wanted['through'])
        found = []
        for body in owner.component.bRepBodies:
            for edge in body.edges:
                if edge.geometry.curveType != core.Curve3DTypes.Circle3DCurveType:
                    continue
                evaluator = edge.evaluator
                ok, parameter = evaluator.getParameterAtPoint(point)
                if not ok:
                    continue
                ok, actual = evaluator.getPointAtParameter(parameter)
                if not ok or actual.distanceTo(point) > 1e-5:
                    continue
                ok, tangent = evaluator.getTangent(parameter)
                if not ok:
                    continue
                tangent.normalize()
                if abs(abs(sum(a*b for a, b in zip((tangent.x, tangent.y, tangent.z), wanted['tangent'])))-1) < 1e-5:
                    found.append(edge)
        if len(found) != 1:
            raise RuntimeError('Circular edge selection was not unique (%d match)' % len(found))
        return found[0].createForAssemblyContext(owner)
    def one_profile(sketch):
        if sketch.profiles.count != 1:
            raise RuntimeError('Loft and sweep need a sketch with exactly one closed profile')
        return sketch.profiles.item(0)
    def operation(spec):
        return {'new':fusion.FeatureOperations.NewBodyFeatureOperation,
                'join':fusion.FeatureOperations.JoinFeatureOperation,
                'cut':fusion.FeatureOperations.CutFeatureOperation,
                'intersect':fusion.FeatureOperations.IntersectFeatureOperation}[spec.get('op', 'new')]
    def axis_at(axis):
        if isinstance(axis, str):
            return {'X':root.xConstructionAxis, 'Y':root.yConstructionAxis,
                    'Z':root.zConstructionAxis}[axis]
        wanted = axis['line']
        matches = [line for line in sketches[-1].sketchCurves.sketchLines
                   if all(sketches[-1].sketchToModelSpace(getattr(line, end).geometry).distanceTo(P(p)) < 1e-5
                          for end, p in zip(('startSketchPoint', 'endSketchPoint'), wanted))]
        if len(matches) != 1:
            raise RuntimeError('Revolve sketch axis selection was not unique')
        return matches[0]
    def anchor(at, owner):
        # A dimensioned sketch point is a native, persistent joint anchor.
        target = owner.component if owner else root
        support = target.xYConstructionPlane
        if at[2]:
            plane_input = target.constructionPlanes.createInput()
            plane_input.setByOffset(support, V(at[2]))
            support = target.constructionPlanes.add(plane_input)
        sketch = target.sketches.add(support)
        point = sketch.sketchPoints.add(sketch.modelToSketchSpace(P(at)))
        position = point.geometry
        orient = fusion.DimensionOrientations
        if abs(position.x) < 1e-9 and abs(position.y) < 1e-9:
            sketch.geometricConstraints.addCoincident(point, sketch.originPoint)
        else:
            for key, direction, aligned in (
                    ('x',orient.HorizontalDimensionOrientation,'addVerticalPoints'),
                    ('y',orient.VerticalDimensionOrientation,'addHorizontalPoints')):
                if abs(getattr(position,key)) < 1e-9:
                    getattr(sketch.geometricConstraints,aligned)(sketch.originPoint,point)
                else:
                    dim = sketch.sketchDimensions.addDistanceDimension(sketch.originPoint,point,direction,
                                                                       core.Point3D.create(-2,-2,0))
                    set_dim_expression(dim, str(abs(getattr(position,key))*10)+' mm')
        if owner:
            point = point.createForAssemblyContext(owner)
        return fusion.JointGeometry.createByPoint(point)
    planes, named, occurrences = {}, {}, {}
    component_features = {}   # inserted component -> the features its recipe named
    placements = {}           # placed name -> (R, t) it was placed with, world = R*local + t (mm)
    turns_of = {}             # placed name -> the turns it was placed with
    sub_names = set()         # placed names that are subassemblies
    def place_component(name, key, content, at, turns, grounded, is_sub):
        # The first placement of a part (or subassembly) makes its component; every later one is another instance of
        # the SAME component (addExistingComponent), so two blocks are one part twice, not two copies.
        rotation = asm_rotation(turns)
        rotated = any(turn[1] % 360 for turn in turns)
        component_here = ASM['parts'].get(key)
        if component_here is None:
            # The component is made at its position (a transform set on an empty component does not stick) and turned
            # once it has content.
            occurrence = root.occurrences.addNewComponent(asm_matrix(core, ASM_IDENTITY, at))
            component_here = occurrence.component
            component_here.name = name
            ASM['parts'][key] = component_here
            if is_sub:
                if content is None:
                    raise RuntimeError('Subassembly was not defined before it was placed: ' + key)
                build(design, content, adsk, component_here)
            else:
                component_features[name] = build(design, content, adsk, component_here).get('named', {})
            if rotated:
                occurrence.transform2 = asm_matrix(core, rotation, at)
        else:
            occurrence = root.occurrences.addExistingComponent(component_here, asm_matrix(core, rotation, at))
        # A new instance comes back grounded (it inherits the source's state): always say which, never rely on it.
        occurrence.isGroundToParent = bool(grounded)
        got_r, got_t = asm_read(occurrence)
        if not asm_same(got_r, got_t, rotation, at):
            raise RuntimeError('%s was placed at %s but Fusion holds %s' % (name, asm_text(rotation, at), asm_text(got_r, got_t)))
        if bool(occurrence.isGroundToParent) != bool(grounded):
            raise RuntimeError('%s did not take isGroundToParent = %s' % (name, bool(grounded)))
        occurrences[name] = occurrence
        placements[name] = (rotation, list(at))
        turns_of[name] = [list(turn) for turn in turns]
        if is_sub:
            sub_names.add(name)
        return occurrence
    sheet_rule = [None]   # the design's sheet-metal rule once a sheet-metal feature has made it
    last_joint = None
    records, sketches = [], []
    # Points the recipe placed, per sketch. A sketch on a face also holds the face's projected
    # corners, so a hole must never be placed at every point of the sketch.
    placed_points = {}
    projecting = set()   # id() of sketches that project model edges on purpose
    projected = {}       # id() of such a sketch -> entityTokens of the curves its projections made
    for spec in recipe['features']:
        budget_step('feature ' + str(spec['type']))
        kind = spec['type']
        observations = {}
        if kind == 'Component':
            occurrence = root.occurrences.addNewComponent(core.Matrix3D.create())
            obj = occurrence.component
            settings = spec['component']
            obj.name = settings['name']
            note = clear_description(obj)
            if note:
                observations['description'] = note
            if hasattr(occurrence,'isGroundToParent'):
                occurrence.isGroundToParent = settings.get('grounded',False)
            else:
                occurrence.isGrounded = settings.get('grounded', False)
            occurrence.isLightBulbOn = settings.get('visible', True)
            occurrences[settings['name']] = occurrence
            component_features[settings['name']] = build(design, spec['recipe'], adsk, obj).get('named', {})
            observations['component'] = settings['name']
        elif kind == 'ComponentState' and spec.get('body'):
            # A body of an inserted component is hidden through its proxy in the occurrence's context.
            occurrence = occurrences[spec['component']]
            made = component_features[spec['component']][spec['body']]
            proxy = made.bodies.item(0).createForAssemblyContext(occurrence)
            proxy.isLightBulbOn = spec['visible']
            if proxy.isLightBulbOn != spec['visible']:
                raise RuntimeError('The body did not take its visibility')
            obj = occurrence
            observations['body_visible'] = bool(proxy.isLightBulbOn)
        elif kind == 'ComponentState':
            obj = occurrences[spec['component']]
            if 'grounded' in spec:
                if hasattr(obj,'isGroundToParent'):
                    obj.isGroundToParent = spec['grounded']
                    if bool(obj.isGroundToParent) != bool(spec['grounded']):
                        raise RuntimeError('The component did not take isGroundToParent = %s' % bool(spec['grounded']))
                else:
                    obj.isGrounded = spec['grounded']
            if 'visible' in spec:
                obj.isLightBulbOn = spec['visible']
            if 'suppressed' in spec:
                if not design.setSuppressed([obj], bool(spec['suppressed'])):
                    raise RuntimeError('Suppressing the component failed')
                if obj.timelineObject.isSuppressed != bool(spec['suppressed']):
                    raise RuntimeError('The component did not take the suppressed state')
                observations['suppressed'] = bool(obj.timelineObject.isSuppressed)
        elif kind == 'DesignType':
            set_design_type(design, spec['params']['mode'], fusion)
            records.append({'type':kind, 'recipe':spec, 'observations':{'design_type':spec['params']['mode']}})
            continue
        elif kind == 'TimelineMarker':
            position = move_timeline_marker(design, spec['params'], named)
            records.append({'type':kind, 'recipe':spec, 'observations':{'marker_position':position}})
            continue
        elif kind == 'ActivateRoot':
            design.activateRootComponent()
            obj = root
        elif kind == 'Parameter':
            settings = spec['params']
            obj = design.userParameters.add(settings['name'],
                core.ValueInput.createByString(str(settings['value'])+' '+settings['units']), settings['units'], '')
        elif kind == 'ConstructionPlane':
            settings = spec['params']
            inp = root.constructionPlanes.createInput()
            method = settings['method']
            if method == 'offset':
                ok = inp.setByOffset(plane_at(settings['base']), V(world_offset(settings['base'], settings['offset'])))
            elif method == 'angle':
                ok = inp.setByAngle(edge_at(settings['edge']),
                    core.ValueInput.createByString(str(settings['angle'])+' deg'),
                    face_at({'face':{'contains':settings['edge']['edge']['through'],'normal':'+Z'}}))
            elif method == 'midplane':
                ok = inp.setByTwoPlanes(*[face_at(f) for f in settings['faces']])
            elif method == 'tangent':
                ok = inp.setByTangent(face_at(settings['face']),
                    core.ValueInput.createByString(str(settings['angle'])+' deg'), plane_at(settings['reference']))
            else:
                path = root.features.createPath(edge_at(settings['edge']))
                ok = inp.setByDistanceOnPath(path, core.ValueInput.createByReal(settings['distance']))
            if not ok:
                raise RuntimeError('Construction plane input failed')
            obj = root.constructionPlanes.add(inp)
            if method == 'offset' and isinstance(settings['base'], str):
                planes[json.dumps(dict(base=settings['base'],offset=settings['offset']),sort_keys=True)] = obj
        elif kind == 'Constraint':
            # Fusion has joints, not constraints: a mate or flush is a planar joint (the faces stay on each other and
            # still slide and turn), an insert is a revolute joint about the shared axis.
            settings = spec['constraint']
            def joint_geometry(side):
                pick = settings[side]
                if 'face' in pick:
                    return fusion.JointGeometry.createByPlanarFace(
                        face_at({'face': pick['face'], 'component': pick['component']}), None,
                        fusion.JointKeyPointTypes.CenterKeyPoint)
                return fusion.JointGeometry.createByCurve(circle_edge_at(pick, occurrences[pick['component']]),
                                                          fusion.JointKeyPointTypes.CenterKeyPoint)
            inp = root.joints.createInput(joint_geometry('a'), joint_geometry('b'))
            if settings['type'] == 'insert':
                inp.setAsRevoluteJointMotion(fusion.JointDirections.ZAxisJointDirection)
            else:
                inp.setAsPlanarJointMotion(fusion.JointDirections.ZAxisJointDirection)
            # Measured on 2706.1.17: unflipped, a joint turns the moving part so the two face normals point the
            # same way (the ring ends upside down inside the block); a mate and an insert want them opposed, a
            # flush wants them the same.
            inp.isFlipped = settings['type'] != 'flush'
            # The offset is measured away from the fixed part's face; a flipped revolute joint counts it the other way.
            inp.offset = V(-settings.get('offset', 0) if settings['type'] == 'insert' else settings.get('offset', 0))
            obj = root.joints.add(inp)
            boxes = [body.preciseBoundingBox for body in occurrences[settings['a']['component']].bRepBodies]
            low = [min(getattr(box.minPoint, k) for box in boxes)*10 for k in 'xyz']
            high = [max(getattr(box.maxPoint, k) for box in boxes)*10 for k in 'xyz']
            observations['joint'] = dict(type=str(obj.jointMotion.jointType), flipped=bool(inp.isFlipped),
                                         moved_bbox=[[round(v, 6) for v in low], [round(v, 6) for v in high]])
        elif kind == 'SubDef':
            ASM['subs'][spec['sub_name']] = spec['recipe']
            obj = root
        elif kind == 'Place':
            settings = spec['place']
            sub = settings.get('sub')
            obj = place_component(settings['name'], ('sub:' if sub else 'part:') + (sub or settings['part']),
                                  ASM['subs'].get(sub) if sub else spec['recipe'], settings['at'],
                                  settings.get('turn', []), settings.get('grounded', False), bool(sub))
            observations['placed'] = dict(name=settings['name'], at=settings['at'], turn=settings.get('turn', []),
                                          grounded=bool(settings.get('grounded', False)))
        elif kind == 'Motion':
            settings = spec['motion']
            moving, fixed = occurrences[settings['moving']], occurrences[settings['fixed']]
            r0, t0 = placements[settings['moving']]
            motion = settings['kind']
            axis = settings['axis']
            joint_point = [settings['at'][i]+(settings.get('offset') or [0, 0, 0])[i] for i in range(3)]
            direction = lambda name: getattr(fusion.JointDirections, name+'AxisJointDirection')
            pose, limits = settings.get('pose') or {}, settings.get('limits') or {}
            def read_back(motion_object, label, wanted):
                got = getattr(motion_object, label)
                if abs(got-wanted) > 1e-6:
                    raise RuntimeError('Fusion kept %s = %s instead of %s (a value outside its limits is rejected without an error)'
                                       % (label, got, wanted))
            def set_limit(motion_object, label, window, scale):
                if window is None:
                    return
                held = getattr(motion_object, label)
                held.isMinimumValueEnabled = True
                held.isMaximumValueEnabled = True
                held.minimumValue = window[0]*scale
                held.maximumValue = window[1]*scale
                if not (held.isMinimumValueEnabled and held.isMaximumValueEnabled):
                    raise RuntimeError('Fusion did not enable the limits of ' + label)
                read_back(held, 'minimumValue', window[0]*scale)
                read_back(held, 'maximumValue', window[1]*scale)
            def set_value(motion_object, label, value, scale):
                setattr(motion_object, label, value*scale)
                read_back(motion_object, label, value*scale)
            def make_joint(angle):
                inp = root.joints.createInput(anchor(asm_local(joint_point, moving), moving),
                                              anchor(asm_local(joint_point, fixed), fixed))
                if motion == 'rigid':
                    inp.setAsRigidJointMotion()
                elif motion in ('revolute', 'slider', 'cylindrical'):
                    getattr(inp, {'revolute': 'setAsRevoluteJointMotion', 'slider': 'setAsSliderJointMotion',
                                  'cylindrical': 'setAsCylindricalJointMotion'}[motion])(direction(axis))
                elif motion == 'planar':
                    inp.setAsPlanarJointMotion(direction(axis))
                else:
                    # The only pairing Fusion accepts from a point anchor: pitch turns about Z, yaw about X.
                    inp.setAsBallJointMotion(direction('Z'), direction('X'))
                inp.offset = V(0)
                inp.angle = core.ValueInput.createByString(str(angle)+' deg')
                return root.joints.add(inp)
            def drive(joint):
                held = joint.jointMotion
                rad, cm = math.pi/180, .1
                if motion == 'revolute':
                    set_limit(held, 'rotationLimits', limits.get('rotation_deg'), rad)
                    set_value(held, 'rotationValue', pose.get('angle_deg', 0), rad)
                elif motion == 'slider':
                    set_limit(held, 'slideLimits', limits.get('travel_mm'), cm)
                    set_value(held, 'slideValue', pose.get('travel_mm', 0), cm)
                elif motion == 'cylindrical':
                    set_limit(held, 'slideLimits', limits.get('travel_mm'), cm)
                    set_limit(held, 'rotationLimits', limits.get('rotation_deg'), rad)
                    set_value(held, 'slideValue', pose.get('travel_mm', 0), cm)
                    set_value(held, 'rotationValue', pose.get('angle_deg', 0), rad)
                elif motion == 'planar':
                    set_limit(held, 'primarySlideLimits', limits.get('u_mm'), cm)
                    set_limit(held, 'secondarySlideLimits', limits.get('v_mm'), cm)
                    set_limit(held, 'rotationLimits', limits.get('rotation_deg'), rad)
                    set_value(held, 'primarySlideValue', pose.get('u_mm', 0), cm)
                    set_value(held, 'secondarySlideValue', pose.get('v_mm', 0), cm)
                    set_value(held, 'rotationValue', pose.get('angle_deg', 0), rad)
                elif motion == 'ball':
                    if pose.get('tilt_deg') and pose.get('tilt_axis') != 'X':
                        raise RuntimeError('Fusion ball joint tilts only about X')
                    set_value(held, 'yawValue', pose.get('tilt_deg', 0), rad)
            want_r, want_t = asm_expected_pose(settings, r0, t0)
            # A rigid joint lines the two joint frames up and then turns by its angle: a part placed turned about Z is
            # turned back first, so the first try gives the angle the placement had; if Fusion keeps the placement's
            # turn instead, the second try gives no angle.
            turn_total = sum(d for a, d in turns_of[settings['moving']] if a == 'Z')
            angles = [turn_total, 0] if motion == 'rigid' and turn_total % 360 else [0]
            for attempt, angle in enumerate(angles):
                obj = make_joint(angle)
                drive(obj)
                got_r, got_t = asm_read(moving)
                if asm_same(got_r, got_t, want_r, want_t):
                    break
                if attempt+1 < len(angles):
                    obj.deleteMe()
                    moving.transform2 = asm_matrix(core, r0, t0)
                    continue
                raise RuntimeError('After the %s joint %s is at %s but the recipe wants %s'
                                   % (motion, settings['moving'], asm_text(got_r, got_t), asm_text(want_r, want_t)))
            observations['motion'] = dict(kind=motion, angle=angles[attempt], pose=pose, limits=limits,
                                          placed=[[round(v, 4) for v in got_t]])
            last_joint = obj
        elif kind == 'ConstraintState':
            obj = named[spec['constraint_name']]
            obj.isSuppressed = bool(spec['suppressed'])
            if bool(obj.isSuppressed) != bool(spec['suppressed']):
                raise RuntimeError('The joint did not take isSuppressed = %s' % bool(spec['suppressed']))
            observations['constraint_suppressed'] = bool(obj.isSuppressed)
        elif kind == 'ComponentMirror':
            settings = spec['mirror']
            source = occurrences[settings['component']]
            if spec.get('recipe') is not None:
                # A new mirrored part: the source recipe reflected across the plane, placed unturned where the mirror image is.
                obj = place_component(settings['part_name'], 'part:'+settings['part_name'], spec['recipe'], settings['at'], [], False, False)
                occurrences[settings['name']] = obj
                observations['mirror'] = dict(new_part=settings['part_name'], at=settings['at'])
            else:
                axis_index = {'YZ': 0, 'XZ': 1, 'XY': 2}[settings['plane']['base']]
                plane_value = settings['plane']['offset']
                def world_box(entity):
                    lows, highs = [], []
                    for body in entity.bRepBodies:
                        box = body.preciseBoundingBox
                        lows.append([getattr(box.minPoint, k)*10 for k in 'xyz'])
                        highs.append([getattr(box.maxPoint, k)*10 for k in 'xyz'])
                    return [min(v[i] for v in lows) for i in range(3)], [max(v[i] for v in highs) for i in range(3)]
                known = {o.entityToken for o in root.occurrences}
                features = root.features.mirrorFeatures
                inp = features.createInput(collection([source]), plane_at(settings['plane']))
                obj = features.add(inp)
                made = [o for o in root.occurrences if o.entityToken not in known]
                if len(made) != 1:
                    raise RuntimeError('The mirror made %d new occurrences instead of one' % len(made))
                made[0].component.name = settings['name']
                made[0].isGroundToParent = False
                occurrences[settings['name']] = made[0]
                low, high = world_box(source)
                new_low, new_high = world_box(made[0])
                want_low, want_high = list(low), list(high)
                want_low[axis_index], want_high[axis_index] = 2*plane_value-high[axis_index], 2*plane_value-low[axis_index]
                if any(abs(a-b) > 1e-2 for a, b in zip(new_low+new_high, want_low+want_high)):
                    raise RuntimeError('The mirror is at %s but the plane gives %s' % ([new_low, new_high], [want_low, want_high]))
                observations['mirror'] = dict(plane=settings['plane'], bbox=[[round(v, 4) for v in new_low], [round(v, 4) for v in new_high]])
        elif kind == 'ComponentCircularPattern':
            settings = spec['pattern']['circular']
            source = occurrences[spec['pattern']['component']]
            r0, t0 = asm_read(source)
            known = {o.entityToken for o in root.occurrences}
            features = root.features.circularPatternFeatures
            inp = features.createInput(collection([source]), axis_at(settings['axis']))
            inp.quantity = core.ValueInput.createByString(str(settings['count']))
            inp.totalAngle = core.ValueInput.createByString(str(settings['total_deg'])+' deg')
            inp.isSymmetric = False
            obj = features.add(inp)
            made = [o for o in root.occurrences if o.entityToken not in known]
            step = settings['total_deg']/settings['count']
            wanted = []
            for k in range(1, settings['count']):
                turn = asm_rotation([(settings['axis'], step*k)])
                wanted.append((asm_matmul(turn, r0), asm_apply(turn, t0)))
            if len(made) != len(wanted):
                raise RuntimeError('The pattern made %d new occurrences instead of %d' % (len(made), len(wanted)))
            left = [asm_read(o) for o in made]
            for want_r, want_t in wanted:
                match = next((i for i, (got_r, got_t) in enumerate(left) if asm_same(got_r, got_t, want_r, want_t)), None)
                if match is None:
                    raise RuntimeError('No pattern instance at %s; the instances are %s'
                                       % (asm_text(want_r, want_t), [asm_text(*pair) for pair in left]))
                del left[match]
            asm_ungroup_copies(made, observations)
            observations['pattern'] = dict(count=settings['count'], step_deg=step)
        elif kind == 'Coil':
            # CoilFeatures has no create call, so the coil is the circle swept along a helix wire.
            settings = spec['params']
            sketch = sketches[-1]
            if sketch.sketchCurves.sketchCircles.count != 1 or sketch.profiles.count != 1:
                raise RuntimeError('A coil needs a sketch with exactly one circle')
            circle = sketch.sketchCurves.sketchCircles.item(0)
            start = sketch.sketchToModelSpace(circle.centerSketchPoint.geometry)
            if isinstance(settings['axis'], str):
                origin = core.Point3D.create(0, 0, 0)
                heading = core.Vector3D.create(*[1.0 if c == settings['axis'] else 0.0 for c in 'XYZ'])
            else:
                a, b = settings['axis']['line']
                origin = P(a)
                heading = core.Vector3D.create(*[(q-p)/10 for p, q in zip(a, b)])
            if settings['direction'] == '-':
                heading = core.Vector3D.create(-heading.x, -heading.y, -heading.z)
            heading.normalize()
            size = settings['size_type']
            pitch = settings['height']/settings['revolutions'] if size == 'revolution_height' else settings['pitch']
            turns = settings['height']/settings['pitch'] if size == 'pitch_height' else settings['revolutions']
            def turning(wire):
                # +1 when the helix turns counter-clockwise seen from the tip of its axis (right-handed), else -1.
                evaluator = wire.edges.item(0).evaluator
                ok, low, high = evaluator.getParameterExtents()
                ok, quarter = evaluator.getPointAtParameter(low+(high-low)/(4*turns))
                first = [getattr(start, k)-getattr(origin, k) for k in 'xyz']
                second = [getattr(quarter, k)-getattr(origin, k) for k in 'xyz']
                cross = [first[1]*second[2]-first[2]*second[1], first[2]*second[0]-first[0]*second[2],
                         first[0]*second[1]-first[1]*second[0]]
                return 1 if sum(c*getattr(heading, k) for c, k in zip(cross, 'xyz')) > 0 else -1
            manager = fusion.TemporaryBRepManager.get()
            wanted = 1 if settings['rotation'] == 'default' else -1
            wire = manager.createHelixWire(origin, heading, start, pitch/10, turns, 0)
            if not wire:
                raise RuntimeError('Helix wire creation failed')
            if turning(wire) != wanted:
                # createHelixWire only makes right-handed helices (a negative pitch runs it the other way along
                # the axis, still right-handed). Reflect it in the plane of its axis and start point: that keeps
                # the start and the axis and turns the helix the other way.
                first = [getattr(start, k)-getattr(origin, k) for k in 'xyz']
                axis_v = [heading.x, heading.y, heading.z]
                normal = [axis_v[1]*first[2]-axis_v[2]*first[1], axis_v[2]*first[0]-axis_v[0]*first[2],
                          axis_v[0]*first[1]-axis_v[1]*first[0]]
                length = math.sqrt(sum(c*c for c in normal))
                if length < 1e-9:
                    raise RuntimeError('The coil start lies on its axis')
                normal = [c/length for c in normal]
                mirror = core.Matrix3D.create()
                about = [getattr(origin, k) for k in 'xyz']
                for i in range(3):
                    for j in range(3):
                        mirror.setCell(i, j, (1 if i == j else 0)-2*normal[i]*normal[j])
                    mirror.setCell(i, 3, 2*normal[i]*sum(normal[k]*about[k] for k in range(3)))
                if not manager.transform(wire, mirror) or turning(wire) != wanted:
                    raise RuntimeError('Could not make the helix turn the requested way')
            base = root.features.baseFeatures.add()
            base.startEdit()
            wire_body = root.bRepBodies.add(wire, base)
            base.finishEdit()
            wire_body.isLightBulbOn = False
            sweeps = root.features.sweepFeatures
            inp = sweeps.createInput(sketch.profiles.item(0), root.features.createPath(wire_body.edges.item(0)),
                                     fusion.FeatureOperations.NewBodyFeatureOperation)
            obj = sweeps.add(inp)
            swept = obj.bodies.item(0)
            box = swept.preciseBoundingBox
            observations['coil'] = dict(
                pitch=pitch, turns=turns, right_handed=turning(wire) == 1,
                volume=round(swept.getPhysicalProperties(fusion.CalculationAccuracy.VeryHighCalculationAccuracy).volume*1000, 3),
                bbox=[[round(v*10, 4) for v in (p.x, p.y, p.z)] for p in (box.minPoint, box.maxPoint)])
        elif kind == 'Joint':
            settings = spec['params']
            a,b = settings['a'],settings['b']
            inp = root.joints.createInput(anchor(a['at'],occurrences[a['component']]),
                                          anchor(b['at'],occurrences[b['component']]))
            direction = lambda axis: getattr(fusion.JointDirections, axis+'AxisJointDirection')
            motion = settings['type']
            if motion == 'rigid':
                inp.setAsRigidJointMotion()
            elif motion in ('revolute','slider','cylindrical'):
                method = {'revolute':'setAsRevoluteJointMotion','slider':'setAsSliderJointMotion',
                          'cylindrical':'setAsCylindricalJointMotion'}[motion]
                getattr(inp,method)(direction(settings['axis']))
            elif motion == 'pin_slot':
                inp.setAsPinSlotJointMotion(direction(settings['axis']), direction(settings['slide_axis']))
            elif motion == 'planar':
                inp.setAsPlanarJointMotion(direction(settings['normal']))
            else:
                inp.setAsBallJointMotion(direction(settings['pitch_axis']), direction(settings['yaw_axis']))
            inp.offset = V(settings.get('offset_z',0))
            inp.angle = core.ValueInput.createByString(str(settings.get('angle',0))+' deg')
            obj = root.joints.add(inp)
            for key, property_name, scale in (('rotation_limits','rotationLimits',math.pi/180),
                                                ('slide_limits','slideLimits',.1)):
                if key not in settings:
                    continue
                limits = getattr(obj.jointMotion,property_name)
                requested = settings[key]
                for name, enabled, value in (('min','isMinimumValueEnabled','minimumValue'),
                                               ('max','isMaximumValueEnabled','maximumValue'),
                                               ('rest','isRestValueEnabled','restValue')):
                    setattr(limits,enabled,requested.get(name+'_enabled',name in requested))
                    if name in requested:
                        setattr(limits,value,requested[name]*scale)
            last_joint = obj
        elif kind == 'DriveJoint':
            settings = spec['params']
            obj = last_joint
            if 'angle' in settings:
                obj.jointMotion.rotationValue = math.radians(settings['angle'])
            else:
                obj.jointMotion.slideValue = settings['distance']/10
        elif kind == 'JointOrigin':
            settings = spec['params']
            geometry = (fusion.JointGeometry.createByPoint(named[settings['point_ref']].sketchPoints.item(0))
                        if settings.get('point_ref') else anchor(settings['at'],None))
            inp = root.jointOrigins.createInput(geometry)
            inp.angle = core.ValueInput.createByString(str(settings.get('angle',0))+' deg')
            inp.offsetZ = V(settings.get('offset_z',0))
            obj = root.jointOrigins.add(inp)
        elif kind == 'Sketch':
            plane = spec['plane']
            support = plane_at(plane)
            obj = root.sketches.add(support)
            def sketch_point(xyz):
                point = obj.modelToSketchSpace(P(xyz))
                if abs(point.z) > 1e-5:
                    raise RuntimeError('Sketch entity lies off its support plane')
                return point
            located = {}
            def locate(point, position):
                key = (round(position.x,9),round(position.y,9))
                if key in located:
                    if point != located[key]:
                        obj.geometricConstraints.addCoincident(point,located[key])
                    return
                located[key] = point
                orient = fusion.DimensionOrientations
                if abs(position.x) < 1e-9 and abs(position.y) < 1e-9:
                    obj.geometricConstraints.addCoincident(point, obj.originPoint)
                    return
                made = []
                try:
                    for coordinate, direction, aligned in (
                            ('x', orient.HorizontalDimensionOrientation, 'addVerticalPoints'),
                            ('y', orient.VerticalDimensionOrientation, 'addHorizontalPoints')):
                        value = getattr(position, coordinate)
                        if abs(value) < 1e-9:
                            made.append(getattr(obj.geometricConstraints, aligned)(obj.originPoint, point))
                        else:
                            dim = obj.sketchDimensions.addDistanceDimension(obj.originPoint, point, direction,
                                                                           core.Point3D.create(-4, -4, 0))
                            made.append(dim)
                            set_dim_expression(dim, str(abs(value)*10) + ' mm')
                except RuntimeError as error:
                    # Measured on a real Fusion install (F35, four hole points on a face sketch): Fusion refuses
                    # a second origin dimension for a point that shares a coordinate with an already dimensioned
                    # point (VCS_SKETCH_OVER_CONSTRAINTS) though nothing else fixes it. Remove that point's
                    # dimensions and fix the point at its exact position; the sketch is then fully constrained.
                    if 'VCS_SKETCH_OVER_CONSTRAINTS' not in str(error):
                        raise
                    for item in made:
                        item.deleteMe()
                    point.isFixed = True
            for selector in spec.get('project', []):
                # Project a model edge into the sketch: the projected curve is part of the sketch geometry.
                projecting.add(id(obj))
                made_curves = obj.project(edge_at(selector))
                if not made_curves.count:
                    raise RuntimeError('Edge projection made no sketch curve')
                projected.setdefault(id(obj), set()).update(made_curves.item(i).entityToken
                                                             for i in range(made_curves.count))
            for entity in spec['entities']:
                if entity['type'] == 'rectangle':
                    corners = [sketch_point(v) for v in entity['corners']]
                    lines = obj.sketchCurves.sketchLines.addTwoPointRectangle(*corners)
                    # This Fusion's two-point rectangle adds no geometric constraints (verified on our Fusion test PC): add H/V.
                    for i in (0, 2):
                        obj.geometricConstraints.addHorizontal(lines.item(i))
                    for i in (1, 3):
                        obj.geometricConstraints.addVertical(lines.item(i))
                    dims = obj.sketchDimensions
                    orient = fusion.DimensionOrientations
                    # Rectangle tool provides coincident corners and H/V constraints.
                    # Four driving dimensions: width, height and signed quadrant of corner.
                    a, b = lines.item(0).startSketchPoint, lines.item(0).endSketchPoint
                    d = dims.addDistanceDimension(a, b, orient.HorizontalDimensionOrientation,
                                                  core.Point3D.create(0, -2, 0))
                    set_dim_expression(d, spec.get('width_expression', str(abs(corners[1].x-corners[0].x)*10) + ' mm'))
                    a, b = lines.item(1).startSketchPoint, lines.item(1).endSketchPoint
                    d = dims.addDistanceDimension(a, b, orient.VerticalDimensionOrientation,
                                                  core.Point3D.create(4, 0, 0))
                    set_dim_expression(d, str(abs(corners[1].y-corners[0].y)*10) + ' mm')
                    a = lines.item(0).startSketchPoint
                    corner_at_origin = abs(corners[0].x) < 1e-9 and abs(corners[0].y) < 1e-9
                    if corner_at_origin:
                        obj.geometricConstraints.addCoincident(a, obj.originPoint)
                    for axis, orientation in [('x', orient.HorizontalDimensionOrientation),
                                              ('y', orient.VerticalDimensionOrientation)]:
                        offset = getattr(corners[0], axis)
                        if corner_at_origin:
                            continue
                        if abs(offset) < 1e-9:
                            if axis == 'x':
                                obj.geometricConstraints.addVerticalPoints(obj.originPoint, a)
                            else:
                                obj.geometricConstraints.addHorizontalPoints(obj.originPoint, a)
                        else:
                            d = dims.addDistanceDimension(obj.originPoint, a, orientation,
                                                          core.Point3D.create(-4, -4, 0))
                            set_dim_expression(d, str(abs(offset)*10) + ' mm')
                elif entity['type'] == 'circle':
                    center = sketch_point(entity['c'])
                    circle = obj.sketchCurves.sketchCircles.addByCenterRadius(center, entity['r']/10)
                    locate(circle.centerSketchPoint, center)
                    dim = obj.sketchDimensions.addDiameterDimension(circle, core.Point3D.create(2, 2, 0))
                    set_dim_expression(dim, str(entity['r']*2) + ' mm')
                elif entity['type'] == 'line':
                    a, b = [sketch_point(entity[key]) for key in ('a', 'b')]
                    line = obj.sketchCurves.sketchLines.addByTwoPoints(a, b)
                    line.isConstruction = entity.get('construction', False)
                    locate(line.startSketchPoint, a)
                    locate(line.endSketchPoint, b)
                elif entity['type'] == 'spline':
                    spline = obj.sketchCurves.sketchFittedSplines.add(
                        collection([sketch_point(v) for v in entity['points']]))
                    if entity['closed']:
                        spline.isClosed = True
                    for index, value in enumerate(entity['points']):
                        locate(spline.fitPoints.item(index), sketch_point(value))
                elif entity['type'] == 'arc_three':
                    a, through, b = [sketch_point(entity[key]) for key in ('a', 'through', 'b')]
                    arc = obj.sketchCurves.sketchArcs.addByThreePoints(a, through, b)
                    # Fusion stores every arc counter-clockwise: for a clockwise a-through-b the arc's start point
                    # is b (measured: X06b, the D shape drawn the other way round, failed "failed to create offset:
                    # VCS_SKETCH_SOLVING_FAILED" when the start was forced onto a). Pair each end by position.
                    first, second = arc.startSketchPoint, arc.endSketchPoint
                    if first.geometry.distanceTo(a) > first.geometry.distanceTo(b):
                        first, second = second, first
                    locate(first, a)
                    locate(second, b)
                    dim = obj.sketchDimensions.addRadialDimension(arc, core.Point3D.create(through.x/2, through.y/2, 0))
                    set_dim_expression(dim, str(entity['r']) + ' mm')
                elif entity['type'] == 'arc_center':
                    centre, a, b = [sketch_point(entity[key]) for key in ('c', 'a', 'b')]
                    # Fusion arcs run counter-clockwise from start to end; keep the minor arc between a and b.
                    cross = (a.x-centre.x)*(b.y-centre.y)-(a.y-centre.y)*(b.x-centre.x)
                    if abs(cross) < 1e-9:
                        raise RuntimeError('Arc ends are opposite each other; the arc is ambiguous')
                    start, end = (a, b) if cross > 0 else (b, a)
                    arc = obj.sketchCurves.sketchArcs.addByCenterStartEnd(centre, start, end)
                    # Both ends sit on dimensioned points of the neighboring curves (or get their own origin
                    # dimensions); the radius is the one remaining freedom.
                    locate(arc.startSketchPoint, start)
                    locate(arc.endSketchPoint, end)
                    dim = obj.sketchDimensions.addRadialDimension(arc, core.Point3D.create(centre.x+1, centre.y+1, 0))
                    set_dim_expression(dim, str(entity['r']) + ' mm')
                elif entity['type'] == 'arc':
                    a, through, b = [sketch_point(entity[key]) for key in ('a', 'through', 'b')]
                    arc = obj.sketchCurves.sketchArcs.addByThreePoints(a, through, b)
                    # Three driving point positions define the arc; use native fix only
                    # when dimensions were not requested by the recipe.
                    obj.geometricConstraints.addFixed(arc)
                else:
                    position = sketch_point(entity['model_point'])
                    point = obj.sketchPoints.add(position)
                    locate(point, position)
                    placed_points.setdefault(id(obj), []).append(point)
            for corner in spec.get('fillets', []):
                # Sketch fillet: find the two lines that meet at the corner and round it.
                where = sketch_point(corner['at'])
                meeting = []
                for line in obj.sketchCurves.sketchLines:
                    for end, other in (('startSketchPoint', 'endSketchPoint'), ('endSketchPoint', 'startSketchPoint')):
                        if getattr(line, end).geometry.distanceTo(where) < 1e-6:
                            meeting.append((line, getattr(line, other).geometry))
                if len(meeting) != 2:
                    raise RuntimeError('Sketch fillet corner does not join exactly two lines')
                near = lambda far: core.Point3D.create(where.x+(far.x-where.x)*.1/max(where.distanceTo(far), 1e-9),
                                                       where.y+(far.y-where.y)*.1/max(where.distanceTo(far), 1e-9), 0)
                arc = obj.sketchCurves.sketchArcs.addFillet(meeting[0][0], near(meeting[0][1]),
                                                            meeting[1][0], near(meeting[1][1]), corner['r']/10)
                dim = obj.sketchDimensions.addRadialDimension(arc, core.Point3D.create(where.x, where.y, 0))
                set_dim_expression(dim, str(corner['r']) + ' mm')
            if 'text' in spec:
                text = spec['text']
                text_input = obj.sketchTexts.createInput2(text['value'], text['height']/10)
                center = sketch_point(text['center'])
                text_input.setAsMultiLine(core.Point3D.create(center.x-text['height']/10, center.y-text['height']/10, 0),
                    core.Point3D.create(center.x+text['height']/10, center.y+text['height']/10, 0),
                    core.HorizontalAlignments.CenterHorizontalAlignment, core.VerticalAlignments.MiddleVerticalAlignment, 0)
                obj.sketchTexts.add(text_input)
            if not obj.isFullyConstrained and 'text' not in spec:
                raise RuntimeError('Sketch is not fully constrained')
            sketches.append(obj)
        elif kind == 'Sketch3D':
            # A sketch whose lines leave the sketch plane: Fusion sketches take 3D points for lines.
            obj = root.sketches.add(root.xYConstructionPlane)
            lines = obj.sketchCurves.sketchLines
            previous = None
            for entity in spec['entities']:
                end = P(entity['b'])
                previous = lines.addByTwoPoints(previous.endSketchPoint if previous else P(entity['a']), end)
            sketches.append(obj)
        elif kind == 'Loft':
            lofts = root.features.loftFeatures
            inp = lofts.createInput(operation(spec))
            for name in spec['profiles']:
                inp.loftSections.add(one_profile(named[name]))
            inp.isSolid = True
            obj = lofts.add(inp)
        elif kind == 'Sweep':
            sweeps = root.features.sweepFeatures
            # Measured on Fusion 2706.1.17 (P10a/b): one curve with chaining swept only that first line (volume
            # 377 against 826): chaining follows tangent-connected edges, which this sketch's arc is not for
            # Fusion. Name every curve of the path sketch, end to end, as the path.
            path_curves = named[spec['path']].sketchCurves
            path = root.features.createPath(collection([path_curves.item(i) for i in range(path_curves.count)]), True)
            inp = sweeps.createInput(one_profile(named[spec['profile']]), path, operation(spec))
            obj = sweeps.add(inp)
        elif kind == 'Mirror':
            mirrors = root.features.mirrorFeatures
            inp = mirrors.createInput(collection([named[n] for n in spec['features']]), plane_at(spec['plane']))
            obj = mirrors.add(inp)
        elif kind == 'Split':
            solids = [body for body in root.bRepBodies if body.isSolid]
            if len(solids) != 1:
                raise RuntimeError('Split needs exactly one solid body')
            if spec['method'] in ('solid', 'trim'):
                splits = root.features.splitBodyFeatures
                surface = named[spec['tool']].bodies.item(0) if isinstance(spec['tool'], str) else None
                inp = splits.createInput(solids[0], surface or plane_at(spec['tool']), True)
            else:
                splits = root.features.splitFaceFeatures
                tool = named[spec['tool']] if isinstance(spec['tool'], str) else plane_at(spec['tool'])
                inp = splits.createInput(collection([face_at(f) for f in spec['faces']]), tool, True)
            obj = splits.add(inp)
            if isinstance(spec['tool'], str) and spec['method'] != 'face':
                # The surface did its work; an open sheet left in the design would also stop the body measuring.
                root.features.removeFeatures.add(surface)
            if spec['method'] == 'trim':
                # Fusion's Split Body keeps both halves; the half on the removed side is then removed.
                halves = [body for body in root.bRepBodies if body.isSolid]
                if len(halves) != 2:
                    raise RuntimeError('The split did not make two bodies')
                sign = 1 if spec['remove'] == '+X' else -1
                centre = lambda body: (body.preciseBoundingBox.minPoint.x+body.preciseBoundingBox.maxPoint.x)/2
                obj = root.features.removeFeatures.add(max(halves, key=lambda body: sign*centre(body)))
        elif kind == 'ComponentPattern':
            pattern = spec['pattern']
            features = root.features.rectangularPatternFeatures
            d1, d2 = pattern['dir1'], pattern.get('dir2')
            spacing = lambda d: V(-d['spacing'] if d.get('flip') else d['spacing'])
            known = {o.entityToken for o in root.occurrences}
            inp = features.createInput(collection([occurrences[pattern['component']]]), axis_at(d1['axis']),
                core.ValueInput.createByReal(d1['count']), spacing(d1),
                fusion.PatternDistanceType.SpacingPatternDistanceType)
            if d2 and d2['count'] > 1:
                inp.directionTwoEntity = axis_at(d2['axis'])
                inp.quantityTwo = core.ValueInput.createByReal(d2['count'])
                inp.distanceTwo = spacing(d2)
            else:
                # Left unset, Fusion gives an occurrence pattern a second direction of 3 at distance 0 (three copies on
                # top of each other at every place: seen on Fusion 2706.1.17); one in direction two is what the recipe means.
                inp.quantityTwo = core.ValueInput.createByReal(1)
            obj = features.add(inp)
            copies = [o for o in root.occurrences if o.entityToken not in known]
            asm_ungroup_copies(copies, observations)
            if pattern['component'] in sub_names:
                # A pattern of a subassembly: every instance is read back where the pattern should have put it.
                r0, t0 = asm_read(occurrences[pattern['component']])
                made = [asm_read(o) for o in root.occurrences if o.entityToken not in known]
                wanted = []
                for i in range(d1['count']):
                    for j in range(d2['count'] if d2 else 1):
                        if i or j:
                            shift = [0.0, 0.0, 0.0]
                            for d, n in ((d1, i), (d2, j)):
                                if d:
                                    shift['XYZ'.index(d['axis'])] += n*d['spacing']*(-1 if d.get('flip') else 1)
                            wanted.append([t0[k]+shift[k] for k in range(3)])
                if len(made) != len(wanted):
                    raise RuntimeError('The pattern made %d new occurrences instead of %d' % (len(made), len(wanted)))
                for want_t in wanted:
                    match = next((i for i, (got_r, got_t) in enumerate(made) if asm_same(got_r, got_t, r0, want_t)), None)
                    if match is None:
                        raise RuntimeError('No pattern instance at %s; the instances are %s' % (want_t, [asm_text(*pair) for pair in made]))
                    del made[match]
        elif kind in ('BodyMaterial', 'BodyName'):
            if root.bRepBodies.count != 1:
                raise RuntimeError('Body attribute needs exactly one body')
            body = root.bRepBodies.item(0)
            obj = body
            if kind == 'BodyName':
                body.name = spec['value']
                if body.name != spec['value']:
                    raise RuntimeError('Body name did not hold')
            else:
                # BRepBody.material and MaterialLibrary.materials are public Fusion API properties.
                material = None
                for library in core.Application.get().materialLibraries:
                    material = library.materials.itemByName(spec['material'])
                    if material:
                        break
                if not material:
                    raise RuntimeError('Physical material not found in Fusion libraries: ' + spec['material'])
                body.material = material
                if body.material.id != material.id:
                    raise RuntimeError('Body physical material did not hold')
        elif kind == 'Appearance':
            library = None
            for candidate in core.Application.get().materialLibraries:
                if 'Appearance' in candidate.name:
                    if candidate.appearances.itemByName(spec['appearance']):
                        library = candidate
                        break
            if not library:
                raise RuntimeError('Appearance not found in the Fusion libraries: ' + spec['appearance'])
            obj = design.appearances.addByCopy(library.appearances.itemByName(spec['appearance']), spec['appearance'])
            if spec['target'] == 'part':
                for body in root.bRepBodies:
                    body.appearance = obj
                    if body.appearance is None or body.appearance.name != obj.name:
                        raise RuntimeError('Body appearance read-back failed')
            elif 'component' in spec['target']:
                occurrences[spec['target']['component']].appearance = obj
            else:
                target_face = face_at(spec['target'])
                target_face.appearance = obj
                if target_face.appearance is None or target_face.appearance.name != obj.name:
                    raise RuntimeError('Face appearance read-back failed')
        elif kind == 'Extrude':
            if spec.get('surface') or spec.get('open_profile'):
                lines = [c for c in sketches[-1].sketchCurves if not c.isConstruction]
                if len(lines) != 1:
                    raise RuntimeError('A surface extrude needs a sketch with exactly one curve')
                inp = root.features.extrudeFeatures.createInput(root.createOpenProfile(lines[0], False), operation(spec))
                inp.isSolid = not spec.get('surface', False)
            else:
                inp = root.features.extrudeFeatures.createInput(selected_profiles(spec.get('profile', 'last')), operation(spec))
            start = spec.get('start', 'profile')
            if start == 'offset':
                inp.startExtent = fusion.OffsetStartDefinition.create(V(spec.get('start_offset', 0)))
            elif start == 'from_object':
                inp.startExtent = fusion.FromEntityStartDefinition.create(face_at(spec['start_face']), V(spec.get('start_offset', 0)))
            if start != 'profile' and not inp.startExtent:
                raise RuntimeError('Extrude start input failed')
            heading = spec['direction']
            if 'axis' in spec:
                # The recipe's direction is along the world axis it names. Fusion's positive direction is the
                # sketch normal, so read which way that points and turn the direction round if it opposes the axis.
                x, y = sketches[-1].xDirection, sketches[-1].yDirection
                normal = [x.y*y.z-x.z*y.y, x.z*y.x-x.x*y.z, x.x*y.y-x.y*y.x]
                along = normal['XYZ'.index(spec['axis'])]
                if abs(abs(along)-1) > 1e-6:
                    raise RuntimeError('Extrude axis is not the sketch normal')
                if along < 0:
                    heading = '-' if heading == '+' else '+'
            if spec['extent'] == 'between':
                inp.startExtent = fusion.FromEntityStartDefinition.create(plane_at(spec['from_plane']), V(0))
                if not inp.startExtent:
                    raise RuntimeError('Extrude start plane failed')
            direction = (fusion.ExtentDirections.NegativeExtentDirection if heading == '-'
                         else fusion.ExtentDirections.PositiveExtentDirection)
            extent = (fusion.ThroughAllExtentDefinition.create() if spec['extent'] == 'through_all'
                      else fusion.ToEntityExtentDefinition.create(
                          vertex_at(spec['to_vertex']) if 'to_vertex' in spec else root.bRepBodies.item(spec['to_body']) if 'to_body' in spec else face_at(spec['to_face']) if 'to_face' in spec else plane_at(spec['to_plane']), False)
                      if spec['extent'] in ('to_face', 'to_vertex', 'to_body', 'between') else fusion.DistanceExtentDefinition.create(core.ValueInput.createByString(spec['distance_expression'])
                           if 'distance_expression' in spec else V(spec['distance'])))
            taper = core.ValueInput.createByString(str(spec.get('taper', 0))+' deg')
            if spec['direction'] == 'sym':
                ok = inp.setSymmetricExtent(V(spec['distance']), spec.get('symmetric_measure') == 'whole', taper)
            elif spec['direction'] == 'two_sides':
                second = (fusion.ThroughAllExtentDefinition.create() if spec.get('extent2', 'distance') == 'through_all'
                          else fusion.DistanceExtentDefinition.create(V(spec['distance2'])))
                taper2 = core.ValueInput.createByString(str(spec.get('taper2', spec.get('taper', 0)))+' deg')
                ok = inp.setTwoSidesExtent(extent, second, taper, taper2)
            else:
                ok = inp.setOneSideExtent(extent, direction, taper)
            if not ok:
                raise RuntimeError('Extrude extent input failed')
            # Side1 is left of the directed curve viewed from the sketch normal;
            # for +X on XY this is +Y. A CCW circle therefore has Side1 inward.
            if spec.get('thin'):
                if not inp.setThinExtrude(getattr(fusion.ThinExtrudeWallLocation, {'center': 'Center', 'inside': 'Side1', 'outside': 'Side2'}[spec['wall_location']]), V(spec['thickness'])):
                    raise RuntimeError('Thin extrude input failed')
            if spec.get('body_scope'):
                bodies = [root.bRepBodies.item(i) for i in range(root.bRepBodies.count)]
                if len(bodies) != 2:
                    raise RuntimeError('Scoped cut requires exactly two bodies')
                inp.participantBodies = bodies if spec['body_scope'] == 'all' else [b for b in bodies if b.boundingBox.minPoint.x > 0]
                if spec['body_scope'] == 'second' and len(inp.participantBodies) != 1:
                    raise RuntimeError('Scoped cut requires one positive-X body')
            try:
                if 'participant_bodies' in spec:
                    inp.participantBodies = []
                obj = root.features.extrudeFeatures.add(inp)
            except Exception as exc:
                if spec.get('participant_bodies') == [] and spec.get('op') == 'join':
                    raise NotScripted('Join with empty participantBodies refused: ' + str(exc) +
                                      '; follow the booklet manual steps and record this refusal') from exc
                raise
        elif kind == 'RemoveBody':
            if spec['body'] >= root.bRepBodies.count:
                raise RuntimeError('Remove body index is out of range')
            obj = root.features.removeFeatures.add(root.bRepBodies.item(spec['body']))
        elif kind == 'MoveBody':
            bodies = root.bRepBodies
            if spec['body'] >= bodies.count:
                raise RuntimeError('Move body index is out of range')
            moves = root.features.moveFeatures
            inp = moves.createInput2(collection([bodies.item(spec['body'])]))
            transform = core.Matrix3D.create()
            if 'rotation' in spec:
                rotation = spec['rotation']
                if not transform.setToRotation(math.radians(rotation['angle']),
                                               core.Vector3D.create(*rotation['axis']), P(rotation['origin'])):
                    raise RuntimeError('Move body rotation failed')
            else:
                transform.translation = core.Vector3D.create(*[v/10 for v in spec['translation']])
            if not inp.defineAsFreeMove(transform):
                raise RuntimeError('Move body transform failed')
            obj = moves.add(inp)
        elif kind == 'Revolve':
            sketch = sketches[-1]
            ref = spec.get('profile', 'last')
            if ref == 'last':
                if sketch.profiles.count != 1:
                    raise NotScripted('Revolve last profile is ambiguous; explicit region selection is required')
                profile = sketch.profiles.item(0)
            else:
                matches = []
                for candidate in sketch.profiles:
                    props = candidate.areaProperties(fusion.CalculationAccuracy.HighCalculationAccuracy)
                    center = sketch.sketchToModelSpace(props.centroid)
                    # Fusion uses cm and cm²; the spec uses world mm and mm².
                    if (abs(props.area * 100 - ref['area']) <= 1e-4
                            and center.distanceTo(P(ref['centroid'])) <= 1e-5):
                        matches.append(candidate)
                if len(matches) != 1:
                    raise RuntimeError('Revolve area/centroid region selection was not unique')
                profile = matches[0]
            inp = root.features.revolveFeatures.createInput(profile,
                axis_at(spec['axis']), operation(spec))
            turn = spec['angle_degrees']/2 if spec['direction'] == 'sym' else spec['angle_degrees']
            angle = core.ValueInput.createByString(str(-turn if spec['direction'] == '-' else turn)+' deg')
            if spec['direction'] == 'two_sides':
                ok = inp.setTwoSideAngleExtent(angle, core.ValueInput.createByString(str(spec['angle2'])+' deg'))
            elif spec['extent'] == 'to_face':
                ok = inp.setOneSideToExtent(plane_at(spec['to_plane']), core.Vector3D.create(0, 1, 0))
            else:
                ok = inp.setAngleExtent(spec['direction'] == 'sym', angle)
            if not ok:
                raise RuntimeError('Revolve extent input failed')
            obj = root.features.revolveFeatures.add(inp)
        elif kind == 'Hole':
            holes = root.features.holeFeatures
            inp = (holes.createCountersinkInput(V(spec['diameter']), V(spec['countersink_diameter']),
                       core.ValueInput.createByString(str(spec['countersink_angle'])+' deg'))
                   if spec['hole_type'] == 'countersink' else holes.createCounterboreInput(V(spec['diameter']), V(spec['counterbore_diameter']),
                                                V(spec['counterbore_depth']))
                   if spec['hole_type'] == 'counterbore' else holes.createSimpleInput(V(spec['diameter'])))
            points = placed_points.get(id(sketches[-1]), [])
            if not points:
                raise RuntimeError('Hole sketch has no placed point')
            if not inp.setPositionBySketchPoints(collection(points)):
                raise RuntimeError('Hole placement failed')
            # Hole positive extent points into a face-supported sketch, per Fusion Hole API.
            if spec['extent'] == 'through_all':
                ok = inp.setAllExtent(fusion.ExtentDirections.PositiveExtentDirection)
            elif spec['extent'] == 'to_face':
                ok = inp.setOneSideToExtent(face_at(spec['to_face']), False)
            else:
                # A 180 degree tip is a flat bottom. API distance is the cylindrical
                # depth; retain the specified drill point angle on angled holes.
                inp.tipAngle = core.ValueInput.createByString(str(spec['tip_angle']) + ' deg')
                ok = inp.setDistanceExtent(V(spec['depth']))
            if not ok:
                raise RuntimeError('Hole extent failed')
            obj = holes.add(inp)
        elif kind == 'SheetFace':
            a = spec['params']
            flanges = root.features.flangeFeatures
            inp = flanges.createBaseFlangeInput([sketches[-1].profiles.item(0)])
            inp.orientation = getattr(fusion.FlangeOrientations,
                'SideOneFlangeOrientation' if a['material_side'] == 'side_one' else 'SideTwoFlangeOrientation')
            obj = flanges.add(inp)
            rule = root.activeSheetMetalRule
            rule.name = 'Fixture 2 mm'
            for key, member in (('thickness', 'thickness'), ('bend_radius', 'bendRadius'), ('gap', 'gap')):
                getattr(rule, member).expression = str(a[key]) + ' mm'
            body = obj.bodies.item(0)
            if root.bRepBodies.count != 1 or not body.isSolid or abs(body.volume*1000-4800)>0.01 or body.faces.count != 6:
                raise RuntimeError('Sheet-metal Face read-back failed')
        elif kind == 'AssemblyConstraintFeature':
            a = spec['params']
            axes = []
            for index, settings in enumerate(a['components']):
                matrix = core.Matrix3D.create()
                matrix.translation = core.Vector3D.create(0, 0, index)
                occ = root.occurrences.addNewComponent(matrix)
                occ.component.name = settings['name']
                occurrences[settings['name']] = occ
                build(design, translate([
                    dict(type='sketch', plane='XY', dims=True, entities=[dict(type='rect_center', c=[0,0,0], w=20, h=30)]),
                    dict(type='extrude', distance=10, op='new')]), adsk, occ.component)
                z = 1 if index == 0 else 0
                edges = []
                for edge in occ.component.bRepBodies.item(0).edges:
                    u, v = edge.startVertex.geometry, edge.endVertex.geometry
                    if (abs(u.x+1)<1e-6 and abs(v.x+1)<1e-6 and abs(u.z-z)<1e-6
                            and abs(v.z-z)<1e-6 and abs(u.y-v.y)>1):
                        edges.append(edge)
                if len(edges) != 1:
                    raise RuntimeError('Constraint axis edge selection failed')
                inp = occ.component.constructionAxes.createInput()
                inp.setByEdge(edges[0])
                axes.append(occ.component.constructionAxes.add(inp).createForAssemblyContext(occ))
            fixed, moving = occurrences['fixed'], occurrences['moving']
            fixed.isGrounded = True
            design.activateRootComponent()
            sets = root.assemblyConstraintSets
            inp = sets.createInput()
            definition = inp.assemblyConstraintDefinitions.addAlign(
                face_at(dict(component='moving', face=dict(contains=[0,0,10], normal='-Z'))),
                face_at(dict(component='fixed', face=dict(contains=[0,0,10], normal='+Z'))), V(0))
            definition.isFlipped = True
            obj = sets.add(inp)
            count = len(a['constraints'])
            for index in range(1, count):
                obj.timelineObject.rollTo(True)
                try:
                    e1, e2 = (axes[1], axes[0]) if index == 1 else (
                        moving.component.xZConstructionPlane.createForAssemblyContext(moving),
                        fixed.component.xZConstructionPlane.createForAssemblyContext(fixed))
                    definition = obj.assemblyConstraints.createAlignDefinition(e1, e2, V(0 if index == 1 else -5))
                    definition.isFlipped = False
                    obj.assemblyConstraints.add(definition)
                finally:
                    design.timeline.moveToEnd()
            rotation, translation = asm_read(moving)
            if (not asm_same(rotation, translation, [[1,0,0],[0,1,0],[0,0,1]], [0,5 if count == 3 else 0,10])
                    or obj.assemblyConstraints.count != count or sets.count != 1 or root.joints.count != 0):
                raise RuntimeError('Assembly Constraint read-back failed')
            bodies = [occ.bRepBodies.item(0) for occ in (fixed, moving)]
            if any(abs(b.volume*1000-6000)>0.01 or b.faces.count != 6 for b in bodies):
                raise RuntimeError('Assembly Constraint body read-back failed')
        elif kind in ('SheetBase', 'SheetContour'):
            # Measured on Fusion 2706.1.17: a new design has no sheet-metal rule. A copy of the library rule is
            # made in the design (the first copy raises InternalValidationError smDataRoot but is made), its
            # numbers are set, and it becomes the component's active rule before the first flange.
            rule_name = spec['rule'].get('name', 'Fixture rule')
            rules = design.designSheetMetalRules
            try:
                rules.addByCopy(design.librarySheetMetalRules.itemByName('Steel (mm)'), rule_name)
            except RuntimeError as error:
                if 'smDataRoot' not in str(error):
                    raise
            rule = rules.itemByName(rule_name)
            if rule is None:
                raise RuntimeError('The sheet-metal rule was not made')
            settings = spec['rule']
            rule.thickness.expression = str(settings['thickness']) + ' mm'
            rule.bendRadius.expression = str(settings['bend_radius']) + ' mm'
            if settings['k_factor'] is not None:
                rule.kFactor = settings['k_factor']
            if settings['gap'] is not None:
                rule.gap.expression = str(settings['gap']) + ' mm'
            if settings['corner_relief']:
                rule.twoBendReliefShape = getattr(fusion.CornerTwoBendReliefShapeTypes,
                                                  settings['corner_relief'].capitalize() + 'CornerTwoBendReliefShapeType')
                rule.twoBendReliefPlacement = fusion.CornerTwoBendReliefPlacementTypes.VertexCornerTwoBendReliefPlacementType
                if settings['corner_relief_size']:
                    rule.twoBendReliefSize.expression = str(settings['corner_relief_size']) + ' mm'
            root.activeSheetMetalRule = rule
            sheet_rule[0] = rule
            flanges = root.features.flangeFeatures
            if kind == 'SheetBase':
                profiles = selected_profiles(spec.get('profile', 'last'))
                obj = flanges.add(flanges.createBaseFlangeInput([profiles.item(i) for i in range(profiles.count)]))
            else:
                lines = sketches[-1].sketchCurves.sketchLines
                profile = root.createOpenProfile(collection([lines.item(i) for i in range(lines.count)]), True)
                obj = flanges.add(flanges.createContourFlangeInput([profile], V(spec['width'])))
        elif kind == 'SheetFlange':
            rule = sheet_rule[0]
            edit = spec['rule_edit']
            if 'gap' in edit:
                rule.gap.expression = str(edit['gap']) + ' mm'
            if 'relief_shape' in edit:
                rule.reliefShape = getattr(fusion.BendReliefShapes, edit['relief_shape'] + 'BendReliefShape')
            if 'two_bend_shape' in edit:
                rule.twoBendReliefShape = getattr(fusion.CornerTwoBendReliefShapeTypes,
                                                  edit['two_bend_shape'] + 'CornerTwoBendReliefShapeType')
            flanges = root.features.flangeFeatures
            inp = flanges.createEdgeFlangeInput([edge_at(selector) for selector in spec['edges']], V(spec['height']))
            inp.angle = core.ValueInput.createByString(str(spec['angle']) + ' deg')
            # The recipes' default is the outer face and the bend inside the edge (S02a: volume 15428.32, bbox up to
            # 20 high, no wider than the plate); Fusion's own default bend position puts the bend outside the edge.
            inp.heightDatumType = getattr(fusion.FlangeHeightDatumTypes, {
                'default': 'OuterFacesFlangeHeightDatumType', 'outer_faces': 'OuterFacesFlangeHeightDatumType',
                'alternative_default_record_option': 'InnerFacesFlangeHeightDatumType',
                'inner_faces': 'InnerFacesFlangeHeightDatumType',
                'tangent_to_side_faces': 'TangentToBendFlangeHeightDatumType'}[spec['datum']])
            inp.bendPositionType = (fusion.BendPositionTypes.InsideBendPositionType if spec['position'] in ('default', 'inside')
                                    else fusion.BendPositionTypes.TangentToSideBendPositionType if spec['position'] == 'adjacent_to_side_faces'
                                    else fusion.BendPositionTypes.OutsideBendPositionType)
            if spec['bend_radius'] is not None:
                if not inp.bendRadiusOverride.setOverride(V(spec['bend_radius'])):
                    raise RuntimeError('Flange bend radius override failed')
            width = spec['width']
            if width:
                # A part-width flange: offsets narrow each end of the edge (a negative offset narrows). Offset one is
                # at the edge's start vertex (measured on 2706.1.17, S02f/S02g).
                definitions = inp.edgeDefinitions
                whole = definitions.item(0).edge
                ends = [whole.startVertex.geometry.x * 10, whole.endVertex.geometry.x * 10]
                low, high = min(ends), max(ends)
                if width['type'] == 'width':
                    near_low = width['from_corner'][0] < (low + high) / 2
                    corner_cut, far_cut = width['offset'], (high - low) - width['offset'] - width['width']
                    cut_low, cut_high = (corner_cut, far_cut) if near_low else (far_cut, corner_cut)
                else:
                    cut_low, cut_high = width['offset1'], width['offset2']
                cut_one, cut_two = (cut_low, cut_high) if ends[0] < ends[1] else (cut_high, cut_low)
                definitions.item(0).deleteMe()
                if definitions.addTwoOffsetsEdge(whole, V(-cut_one), V(-cut_two)) is None:
                    raise RuntimeError('Part-width flange offsets failed')
            relief = spec['relief']
            if relief:
                shape = (rule.reliefShape if relief['shape'] is None
                         else getattr(fusion.BendReliefShapes, relief['shape'] + 'BendReliefShape'))
                size = lambda value, own: own.value * 10 if value == 'default' else value
                relief_width = size(relief['width'], rule.reliefWidth)
                relief_depth = size(relief['depth'], rule.reliefDepth)
                if shape == fusion.BendReliefShapes.RoundBendReliefShape and relief['depth'] == 'default':
                    # Measured (S06a): a round relief is refused when its depth is less than half its width.
                    relief_depth = max(relief_depth, relief_width / 2)
                if not inp.bendReliefOverride.setOverride(shape, V(relief_width), V(relief_depth),
                                                          V(rule.reliefRemnant.value * 10)):
                    raise RuntimeError('Flange bend relief override failed')
            corner = spec['corner']
            if corner:
                # Vertex placement: the round relief of size 4 is refused at the default placements (measured).
                if not inp.twoBendCornerOverride.setOverride(
                        getattr(fusion.CornerTwoBendReliefShapeTypes, corner['shape'] + 'CornerTwoBendReliefShapeType'),
                        V(corner['size'] if corner['size'] else rule.twoBendReliefSize.value * 10),
                        fusion.CornerTwoBendReliefPlacementTypes.VertexCornerTwoBendReliefPlacementType):
                    raise RuntimeError('Flange corner relief override failed')
            obj = flanges.add(inp)
            last_flange = obj
            observations['flange_width_range'] = [round(v * 10, 3) for v in (min(f.boundingBox.minPoint.x for f in obj.faces),
                                                                             max(f.boundingBox.maxPoint.x for f in obj.faces))]
        elif kind == 'SheetUnfold':
            inp = root.features.unfoldFeatures.createInput(face_at(spec['params']['stationary_face']))
            inp.isUnfoldAllBends = True
            obj = root.features.unfoldFeatures.add(inp)
            last_unfold = obj
        elif kind == 'SheetRefold':
            obj = root.features.refoldFeatures.add(root.features.refoldFeatures.createInput(last_unfold))
        elif kind == 'SheetCornerEdit':
            obj = last_flange
            obj.timelineObject.rollTo(True)
            settings = spec['params']
            shape = {'round': 'Round', 'square': 'Square', 'tear_or_nearest': 'Tear'}[settings['relief_shape']]
            if not obj.twoBendCornerOverride.setOverride(
                    getattr(fusion.CornerTwoBendReliefShapeTypes, shape + 'CornerTwoBendReliefShapeType'),
                    V(settings['relief_size']), fusion.CornerTwoBendReliefPlacementTypes.VertexCornerTwoBendReliefPlacementType):
                raise RuntimeError('Corner override failed')
            design.timeline.moveToEnd()
        elif kind == 'SheetHem':
            body = [b for b in root.bRepBodies if b.isSolid][0]
            top = max(max(item.startVertex.geometry.z, item.endVertex.geometry.z) for item in body.edges
                      if item.startVertex and item.endVertex)
            free = []
            for candidate in body.edges:
                a, b = candidate.startVertex.geometry, candidate.endVertex.geometry
                if (abs(a.z - top) < 1e-6 and abs(b.z - top) < 1e-6 and abs(a.y - b.y) < 1e-6 and abs(a.x - b.x) > 1e-6
                        and candidate.geometry.curveType == core.Curve3DTypes.Line3DCurveType):
                    free.append((a.y, candidate))
            if len(free) != 2:
                raise RuntimeError('The flange free edge was not found (%d top edges along X)' % len(free))
            # The inner top edge (lower y) folds toward -Y; the hem is flipped for +Y (measured on 2706.1.17).
            free_edge = min(free, key=lambda item: item[0])[1]
            flipped = spec['direction'] == '+Y'
            # TangentToSide is the one position the hem calls accept (Inside, Outside and StartEdge are refused or move the edge).
            position = fusion.BendPositionTypes.TangentToSideBendPositionType
            thickness = spec['thickness']
            hems = root.features.hemFeatures
            inp = hems.createHemFeatureInput()
            pick = lambda value, default: V(default if value == 'default' else value)
            # "As they come" has no Fusion default to read through the API, so a recipe that leaves a value out gets
            # these: single gap 1 length 8 (the S04a values); double gap = thickness, length 8, setback 0; teardrop
            # radius = thickness, length 8, gap 1; rolled radius = thickness, 180 degrees.
            if spec['hem'] == 'single' and spec['gap'] == 0:
                done = inp.setFlatHem(free_edge, pick(spec['length'], 8), flipped, position)
            elif spec['hem'] == 'single':
                done = inp.setOpenHem(free_edge, pick(spec['length'], 8), pick(spec['gap'], 1), flipped, position)
            elif spec['hem'] == 'double':
                done = inp.setDoubleHem(free_edge, pick(spec['gap'], thickness), pick(spec['length'], 8), V(0), flipped, position)
            elif spec['hem'] == 'teardrop':
                done = inp.setTeardropHem(free_edge, V(thickness), pick(spec['length'], 8), pick(spec['gap'], 1), flipped, position)
            else:
                done = inp.setRolledHem(free_edge, V(thickness), core.ValueInput.createByString('180 deg'), flipped, position)
            if not done:
                raise RuntimeError('Hem input failed')
            obj = hems.add(inp)
        elif kind == 'SheetCornerRound':
            # SheetMetalFilletFeatures is refused on this account ("restricted"); a plain fillet on the thickness
            # edge gives the same corner and the body stays sheet metal (measured: S07a 11996.14).
            fillets = root.features.filletFeatures
            inp = fillets.createInput()
            inp.addConstantRadiusEdgeSet(collection([edge_at(selector) for selector in spec['edges']]), V(spec['radius']), True)
            obj = fillets.add(inp)
        elif kind == 'SheetFlatPattern':
            body = [b for b in root.bRepBodies if b.isSolid][0]
            floor = body.preciseBoundingBox.minPoint.z
            bottoms = []
            for candidate in body.faces:
                if candidate.geometry.surfaceType != core.SurfaceTypes.PlaneSurfaceType:
                    continue
                ok, normal = candidate.evaluator.getNormalAtPoint(candidate.pointOnFace)
                if ok and normal.z < -.99999 and abs(candidate.boundingBox.maxPoint.z - floor) < 1e-6:
                    bottoms.append(candidate)
            if not bottoms:
                raise RuntimeError('The bottom face for the flat pattern was not found')
            obj = root.createFlatPattern(max(bottoms, key=lambda item: item.area))
            box = obj.flatBody.preciseBoundingBox
            observations['flat_size'] = [round((box.maxPoint.x - box.minPoint.x) * 10, 3),
                                         round((box.maxPoint.y - box.minPoint.y) * 10, 3)]
        elif kind == 'Fillet':
            inp = root.features.filletFeatures.createInput()
            if spec['fillet_type'] == 'constant':
                for group_spec in spec['groups']:
                    edges = [edge_at(e) for e in group_spec['edges']]
                    group = inp.edgeSetInputs.addConstantRadiusEdgeSet(collection(edges), V(group_spec['r']), True)
                    if spec.get('continuity') == 'G2':
                        group.continuity = fusion.SurfaceContinuityTypes.CurvatureSurfaceContinuityType
                    if spec.get('tangency_weight', 'default') != 'default':
                        group.tangencyWeight = core.ValueInput.createByReal(spec['tangency_weight'])
            else:
                edges = [edge_at(e) for e in spec['edges']]
                bottom, top = spec['radius_bottom'], spec['radius_top']
                ends = [edges[0].startVertex.geometry, edges[0].endVertex.geometry]
                start_bottom = ends[0].distanceTo(P(spec['radius_at'][0])) < 1e-5
                ordered = ends if start_bottom else ends[::-1]
                if any(ordered[i].distanceTo(P(spec['radius_at'][i])) > 1e-5 for i in (0, 1)):
                    raise RuntimeError('Variable fillet radius points do not match edge endpoints')
                group = inp.edgeSetInputs.addVariableRadiusEdgeSet(collection(edges),
                    V(bottom if start_bottom else top), V(top if start_bottom else bottom), True)
                # No setMidRadii call: retain Fusion's default end-to-end interpolation.
                observations.update(radius_bottom=bottom, radius_top=top,
                                    intermediate_radius_points=0,
                                    transition='Fusion API default (no interpolation control exposed)',
                                    continuity=int(group.continuity),
                                    tangency_weight=group.tangencyWeight.realValue)
            obj = root.features.filletFeatures.add(inp)
        elif kind == 'Chamfer':
            inp = root.features.chamferFeatures.createInput2()
            edges = collection([edge_at(e) for e in spec['edges']])
            if spec['chamfer_type'] == 'equal_distance':
                ok = inp.chamferEdgeSets.addEqualDistanceChamferEdgeSet(edges, V(spec['distance']), True)
            elif spec['chamfer_type'] == 'two_distances':
                ok = inp.chamferEdgeSets.addTwoDistancesChamferEdgeSet(edges,
                    V(spec['distance_one']), V(spec['distance_two']), spec['flip'], True)
            elif spec.get('ref_face'):
                obj = None
            else:
                ok = inp.chamferEdgeSets.addDistanceAndAngleChamferEdgeSet(edges,
                    V(spec['distance']), core.ValueInput.createByString(str(spec['angle_degrees'])+' deg'),
                    spec['flip'], True)
            if spec['chamfer_type'] == 'distance_angle' and spec.get('ref_face'):
                # Fusion's distance-and-angle chamfer has no face argument, only a flip. The recipe says which
                # face the distance runs along (the reference face, or the other face of the edge when flipped),
                # so build it, measure how far the chamfer pulled that face back from the edge, and flip once if
                # that is not the distance. A result that matches neither is an error, never accepted.
                edge = edge_at(spec['edges'][0])
                ref_point = P(spec['ref_face']['face']['contains'])
                holders = [f for f in edge.faces if face_holds(f, ref_point)]
                others = [f for f in edge.faces if not face_holds(f, ref_point)]
                if len(holders) != 1 or len(others) != 1:
                    raise RuntimeError('Chamfer reference face is not one of the two faces of the edge')
                target = others[0] if spec['flip'] else holders[0]
                axes = 'xyz'
                span = lambda f: (lambda box: [getattr(box.maxPoint, k)-getattr(box.minPoint, k) for k in axes])(f.boundingBox)
                before = span(target)
                inside = target.pointOnFace
                distance = spec['distance']/10
                for flip in (False, True):
                    ok = inp.chamferEdgeSets.addDistanceAndAngleChamferEdgeSet(edges, V(spec['distance']),
                        core.ValueInput.createByString(str(spec['angle_degrees'])+' deg'), flip, True)
                    if not ok:
                        raise RuntimeError('Chamfer edge set failed')
                    obj = root.features.chamferFeatures.add(inp)
                    after = [f for body in root.bRepBodies for f in body.faces if face_holds(f, inside)]
                    if len(after) != 1:
                        raise RuntimeError('Chamfer target face was not found afterwards')
                    shrink = max(a-b for a, b in zip(before, span(after[0])))
                    if abs(shrink-distance) <= 1e-5:
                        break
                    obj.deleteMe()
                    obj = None
                    inp = root.features.chamferFeatures.createInput2()
                    edges = collection([edge_at(e) for e in spec['edges']])
                    edge = edge_at(spec['edges'][0])
                    holders = [f for f in edge.faces if face_holds(f, ref_point)]
                    others = [f for f in edge.faces if not face_holds(f, ref_point)]
                    target = others[0] if spec['flip'] else holders[0]
                    before = span(target)
                    inside = target.pointOnFace
                if obj is None:
                    raise RuntimeError('Chamfer distance does not run along the requested face either way round')
            else:
                if not ok:
                    raise RuntimeError('Chamfer edge set failed')
                obj = root.features.chamferFeatures.add(inp)
        elif kind in ('Pattern_rect', 'Pattern_circ'):
            target = spec['feature']
            if target == 'body' and root.bRepBodies.count != 1:
                raise RuntimeError('Body pattern selection was not unique')
            entities = collection([root.bRepBodies.item(0) if target == 'body' else
                                   face_at(target) if isinstance(target, dict) else named[target]])
            if kind == 'Pattern_rect':
                features = root.features.rectangularPatternFeatures
                d1, d2 = spec['dir1'], spec.get('dir2')
                # flip: the pattern runs along the negative axis, which Fusion takes as a negative spacing.
                spacing = lambda d: V(-d['spacing'] if d.get('flip') else d['spacing'])
                inp = features.createInput(entities, axis_at(d1['axis']),
                    core.ValueInput.createByReal(d1['count']), spacing(d1),
                    fusion.PatternDistanceType.SpacingPatternDistanceType)
                if d2:
                    inp.directionTwoEntity = axis_at(d2['axis'])
                    inp.quantityTwo = core.ValueInput.createByReal(d2['count'])
                    inp.distanceTwo = spacing(d2)
            else:
                features = root.features.circularPatternFeatures
                inp = features.createInput(entities, axis_at(spec['axis']))
                inp.quantity = core.ValueInput.createByReal(spec['count'])
                inp.totalAngle = core.ValueInput.createByString(str(spec['angle'])+' deg')
                inp.isSymmetric = False
            obj = features.add(inp)
        elif kind == 'Shell':
            features = root.features.shellFeatures
            inp = features.createInput(collection([face_at(f) for f in spec['remove_faces']]), False)
            if spec.get('direction', 'inside') == 'outside':
                inp.outsideThickness = V(spec['thickness'])
            else:
                inp.insideThickness = V(spec['thickness'])
            obj = features.add(inp)
        elif kind == 'Thread':
            features = root.features.threadFeatures
            settings = spec['spec']
            face = face_at(spec['face'])
            if face.geometry.surfaceType != core.SurfaceTypes.CylinderSurfaceType:
                raise RuntimeError('Thread requires a cylindrical face')
            cylinder = face.geometry
            point = P(spec['face']['face']['contains'])
            delta = [getattr(point,k)-getattr(cylinder.origin,k) for k in 'xyz']
            direction = [getattr(cylinder.axis,k) for k in 'xyz']
            projection = sum(a*b for a,b in zip(delta,direction))
            radial = [a-projection*b for a,b in zip(delta,direction)]
            ok, normal = face.evaluator.getNormalAtPoint(point)
            if not ok:
                raise RuntimeError('Cannot determine thread face orientation')
            internal = sum(a*getattr(normal,k) for a,k in zip(radial,'xyz')) < 0
            if 'internal' in settings and settings['internal'] != internal:
                raise RuntimeError('Thread internal setting disagrees with cylindrical face orientation')
            if internal and settings.get('class') == '6g':
                raise NotScripted('Internal ISO thread specifies external class 6g; a valid internal class is required')
            if hasattr(fusion, 'ThreadInfo') and hasattr(fusion.ThreadInfo, 'create'):
                info = fusion.ThreadInfo.create(False, internal, settings['profile'], settings['designation'],
                                                settings['class'], settings.get('hand','right') == 'right')
            else:
                try:
                    info = features.createThreadInfo(internal, settings['profile'], settings['designation'], settings['class'])
                except RuntimeError:
                    raise NotScripted('Thread designation/class unavailable in installed Fusion thread library')
            if not info:
                raise NotScripted('Thread designation/class unavailable in installed Fusion thread library')
            inp = features.createInput(collection([face]), info)
            inp.isModeled = settings.get('modeled', False)
            if hasattr(info, 'isRightHanded'):
                info.isRightHanded = settings.get('hand','right') == 'right'
            else:
                inp.isRightHanded = settings.get('hand','right') == 'right'
            inp.isFullLength = settings.get('full_length', True)
            if not inp.isFullLength:
                inp.threadLength = (core.ValueInput.createByString(settings['length_expression'])
                                    if 'length_expression' in settings else V(settings['length']))
                inp.threadOffset = V(settings.get('offset', 0))
            obj = features.add(inp)
        else:
            raise RuntimeError('Unsupported recipe feature')
        # A sketch made while the design is direct has no history entry, and reading its healthState raises
        # "InternalValidationError : iDcSketch" (verified on our Fusion, F50b): only history objects have a health state.
        # The design type is checked first: hasattr() itself reads the property, and only AttributeError is swallowed.
        if (design.designType != fusion.DesignTypes.DirectDesignType and hasattr(obj, 'healthState')
                and obj.healthState != fusion.FeatureHealthStates.HealthyFeatureHealthState):
            raise RuntimeError('Feature is not healthy')
        if spec.get('suppressed_in_tree'):
            obj.timelineObject.isSuppressed = True
            if not obj.timelineObject.isSuppressed:
                raise RuntimeError('Feature suppression read-back failed')
            observations['suppressed_in_tree'] = True
        if spec.get('name'):
            named[spec['name']] = obj
        records.append({'type':kind, 'name':obj.name, 'recipe':spec, 'observations':observations})
    solids = [candidate for candidate in root.bRepBodies if candidate.isSolid]
    if not solids:
        if root.occurrences.count:
            return {'features':records, 'selectors':{'edge_at':edge_at, 'face_at':face_at}, 'named':named}
        raise RuntimeError('Expected at least one body')
    body = solids[0]
    props = body.getPhysicalProperties(fusion.CalculationAccuracy.VeryHighCalculationAccuracy)
    box = body.preciseBoundingBox
    return {'features':records, 'selectors':{'edge_at':edge_at, 'face_at':face_at}, 'named':named, 'volume':sum(b.getPhysicalProperties(fusion.CalculationAccuracy.VeryHighCalculationAccuracy).volume for b in solids)*1000,
            'bbox':[[fn(getattr(getattr(b.preciseBoundingBox, side), k) for b in solids)*10 for k in 'xyz'] for side, fn in (('minPoint', min), ('maxPoint', max))],
            'units':{'volume':'mm^3','bbox':'mm'}}

'''

CAM_RUNTIME = r'''
# ---- Fusion Manufacture (CAM), family M. Every call here was run on Fusion 2706.1.17; the tools are made
# ---- ONLY from the JSON below (Tool.createFromJson). No tool library, local or cloud, is read, imported or edited.
CAM_STRATEGIES = {'face': 'face', 'adaptive2d': 'adaptive2d', 'pocket2d': 'pocket2d', 'contour2d': 'contour2d',
                  'drill': 'drill', 'adaptive3d': 'adaptive', 'parallel': 'parallel', 'scallop': 'scallop'}
CAM_TOOL_KINDS = {'flat end mill', 'ball end mill', 'drill'}
# recipe key -> (Fusion parameter, kind). kind: mm, mmmin, rpm, deg
CAM_COMMON = {'spindle_speed': ('tool_spindleSpeed', 'rpm'), 'cutting_feedrate': ('tool_feedCutting', 'mmmin'),
              'plunge_feedrate': ('tool_feedPlunge', 'mmmin')}
CAM_PARAMS = {
    'face': {'stepover': ('stepover', 'mm')},
    'adaptive2d': {'optimal_load': ('optimalLoad', 'mm'), 'maximum_roughing_stepdown': ('maximumStepdown', 'mm')},
    'pocket2d': {'maximum_stepover': ('maximumStepover', 'mm'), 'maximum_roughing_stepdown': ('maximumStepdown', 'mm')},
    'contour2d': {'maximum_roughing_stepdown': ('maximumStepdown', 'mm')},
    'drill': {'break_through_depth': ('breakThroughDepth', 'mm'), 'pecking_depth': ('peckingDepth', 'mm')},
    'adaptive3d': {'optimal_load': ('optimalLoad', 'mm'), 'maximum_stepdown': ('maximumStepdown', 'mm')},
    'parallel': {'stepover': ('stepover', 'mm'), 'pass_direction': ('passAngle', 'deg')},
    'scallop': {'stepover': ('stepover', 'mm')},
}
CAM_FLAGS = {'multiple_depths': 'doMultipleDepths', 'stock_to_leave': 'useStockToLeave',
             'drill_tip_through_bottom': 'drillTipThroughBottom'}
CAM_STOCK = ('stockToLeave', 'verticalStockToLeave')
CAM_BOTTOM = {'selected_contours': "'from contour'", 'hole_bottom': "'from hole bottom'"}
CAM_CYCLES = {'drilling_rapid_out': "'drilling'", 'deep_drilling_full_retract': "'deep-drilling'"}
CAM_TAB_SHAPES = {'rectangular': "'rectangular'"}
CAM_TAB_POSITIONING = {'by_distance': "'distance'"}
CAM_OP_KEYS = {'setup', 'strategy', 'tool', 'geometry', 'bottom_height', 'tabs', 'cycle_type'}
CAM_GEOMETRY = {'face': set(), 'adaptive2d': {'pocket_floor'}, 'pocket2d': {'pocket_floor'},
                'contour2d': {'outer_bottom_edges'}, 'drill': {'hole_wall_centres', 'hole_diameter'},
                'adaptive3d': set(), 'parallel': set(), 'scallop': set()}
# Stock box points: the first word is the face of the stock box, then Fusion's own point name (corner 1 is the
# front-left, 2 the front-right, 3 the back-left, 4 the back-right).
CAM_ORIGINS = {'top_center': 'top center', 'top_front_left': 'top 1', 'top_front_right': 'top 2',
               'top_back_right': 'top 4', 'bottom_front_left': 'bottom 1', 'bottom_center': 'bottom center'}


def cam_number(text):
    m = re.match(r'\s*[-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?', str(text))
    return float(m.group()) if m else None


def cam_same(want, got):
    w, g = str(want).strip().strip("'"), str(got).strip().strip("'")
    if w.lower() in ('true', 'false'):
        return g.lower() == w.lower()
    a, b = cam_number(w), cam_number(g)
    if a is not None and b is not None:
        return abs(a - b) <= 1e-6 * max(1.0, abs(a))
    return w == g


def cam_format(value, kind):
    if kind == 'bool':
        return 'true' if value else 'false'
    if kind == 'choice':
        return value
    unit = {'mm': 'mm', 'mmmin': 'mmpm', 'rpm': 'rpm', 'deg': 'deg'}[kind]
    return '%g' % float(value) + unit


def cam_set(params, name, expression, record, label):
    parameter = params.itemByName(name)
    if parameter is None:
        raise RuntimeError(label + ': CAM parameter ' + name + ' does not exist')
    parameter.expression = expression
    back = parameter.expression
    # Paths hold the volunteer's account name; keep them out of results.json.
    shown = lambda text: '<path>' if ('/' in str(text) or '\\' in str(text)) else text
    record.append({'parameter': name, 'asked': shown(expression), 'read_back': shown(back)})
    if not cam_same(expression, back):
        raise RuntimeError(label + ': ' + name + ' reads back ' + str(back) + ', the recipe says ' + expression)


def cam_tool_json(tool):
    kind, d = tool['kind'], tool['diameter']
    geometry = {'DC': d, 'NOF': tool['flutes'], 'LCF': tool['flute_length'], 'OAL': tool['overall_length'],
                'SFDM': tool['shaft_diameter'], 'LB': tool['length_below_holder'], 'CSP': False, 'HAND': True}
    if 'shoulder_length' in tool:
        geometry['shoulder-length'] = tool['shoulder_length']
    if kind == 'drill':
        geometry['SIG'] = tool['tip_angle']
    if kind == 'ball end mill':
        geometry['RE'] = d / 2
    number = tool['number']
    return json.dumps({'type': kind, 'description': 'Fixture tool ' + str(number), 'unit': 'millimeters',
        'geometry': geometry,
        'post-process': {'number': number, 'diameter-offset': number, 'length-offset': number, 'live': True,
                         'break-control': False, 'manual-tool-change': False, 'turret': 0, 'comment': ''},
        'start-values': {'presets': [{'name': 'Fixture preset', 'n': 10000, 'v_c': 100, 'f_z': 0.05, 'v_f': 1000,
            'v_f_plunge': 300, 'v_f_leadIn': 300, 'v_f_leadOut': 300, 'v_f_transition': 1000, 'v_f_ramp': 300,
            'n_ramp': 10000, 'use-feed-per-revolution': False, 'use-stepdown': False, 'use-stepover': False,
            'tool-coolant': 'disabled', 'stepover': 0, 'stepdown': 0}]},
        'guid': '00000000-0000-4000-8000-%012d' % number})


def cam_wait(cam, operation, adsk, label, limit=180):
    future = cam.generateToolpath(operation)
    started = time.monotonic()
    while not future.isGenerationCompleted:
        if time.monotonic() - started > limit:
            raise RuntimeError(label + ': toolpath generation did not finish in ' + str(limit) + ' s')
        adsk.doEvents()
        time.sleep(0.2)
    if not operation.hasToolpath:
        raise RuntimeError(label + ': toolpath generation produced no toolpath: ' + str(operation.error or operation.warning))
    if operation.hasError:
        raise RuntimeError(label + ': toolpath generation failed: ' + str(operation.error))


def cam_hole_faces(body, centres, diameter, adsk):
    faces = []
    for x, y in centres:
        match = []
        for face in body.faces:
            if face.geometry.surfaceType != adsk.core.SurfaceTypes.CylinderSurfaceType:
                continue
            g = face.geometry
            if (abs(g.origin.x * 10 - x) < 1e-3 and abs(g.origin.y * 10 - y) < 1e-3
                    and abs(g.radius * 20 - diameter) < 1e-3):
                match.append(face)
        if not match:
            raise RuntimeError('No hole wall at (%s, %s) of diameter %s' % (x, y, diameter))
        faces.extend(match)
    return faces


CAM_UNSUPPORTED = {}
CAM_POSTS = {'fanuc': 'fanuc.cps', 'haas': 'haas.cps'}


def cam_feature(action, params, features, face, edge):
    """Validate one CAM op of the recipe vocabulary; refuse anything not run on Fusion."""
    def reject(message):
        raise NotScripted(message)
    def exactly(keys, allowed, label):
        extra = set(keys) - allowed
        if extra:
            reject('Unsupported ' + label + ' settings: ' + ', '.join(sorted(extra)))
    cams = [f for f in features if f['type'].startswith('Cam')]
    if action == 'cam_setup':
        exactly(params, {'name', 'operation_type', 'wcs', 'stock'}, 'setup')
        if params.get('operation_type') != 'milling':
            reject('Only Milling setups are scripted')
        stock = params.get('stock', {})
        if stock.get('mode') != 'relative_box' or set(stock) != {'mode', 'side', 'top', 'bottom'}:
            reject('Only a relative size box stock with side, top and bottom offsets is scripted')
        wcs = params.get('wcs', {})
        if (wcs.get('orientation') not in ('model', 'z_axis_from_face_flipped')
                or wcs.get('origin', {}).get('point') not in CAM_ORIGINS
                or len(wcs.get('expect_origin', [])) != 3):
            reject('WCS orientation or origin point is not scripted')
        if wcs['orientation'] != 'model':
            face(wcs['z_face'])
        if any(f['type'] == 'CamSetup' and f['params']['name'] == params['name'] for f in cams):
            reject('Duplicate setup name')
        return dict(type='CamSetup', params=params)
    if action == 'cam_tool_library':
        exactly(params, {'library', 'tools', 'export_tools_for'}, 'tool library')
        for tool in params['tools']:
            exactly(tool, {'number', 'kind', 'diameter', 'flutes', 'flute_length', 'shoulder_length',
                           'overall_length', 'shaft_diameter', 'length_below_holder', 'tip_angle'}, 'tool')
            if tool['kind'] not in CAM_TOOL_KINDS:
                reject('Tool kind is not scripted: ' + str(tool['kind']))
        if any(f['type'] == 'CamTools' for f in cams):
            reject('Only one tool library per design')
        return dict(type='CamTools', params=params)
    if action == 'cam_operation':
        strategy = params.get('strategy')
        if strategy not in CAM_STRATEGIES:
            reject('Operation strategy is not scripted: ' + str(strategy))
        allowed = CAM_OP_KEYS | set(CAM_COMMON) | set(CAM_PARAMS[strategy]) | set(CAM_FLAGS)
        for key in params:
            if key in CAM_UNSUPPORTED:
                reject(CAM_UNSUPPORTED[key])
        for key, value in params.items():
            if isinstance(value, dict) and (key, tuple(sorted(value))) in CAM_UNSUPPORTED:
                reject(CAM_UNSUPPORTED[(key, tuple(sorted(value)))])
        exactly(params, allowed, strategy)
        if not any(f['type'] == 'CamSetup' and f['params']['name'] == params['setup'] for f in cams):
            reject('An operation needs a preceding setup')
        libraries = [f for f in cams if f['type'] == 'CamTools']
        if not libraries or params['tool'] not in [t['number'] for t in libraries[0]['params']['tools']]:
            reject('An operation needs a tool from the recipe tool library')
        geometry = params.get('geometry', {})
        exactly(geometry, CAM_GEOMETRY[strategy], strategy + ' geometry')
        if 'pocket_floor' in geometry:
            face(geometry['pocket_floor'])
        for selector in geometry.get('outer_bottom_edges', []):
            edge(selector)
        return dict(type='CamOperation', params=params)
    exactly(params, {'setup', 'number', 'comment', 'post', 'units'}, 'NC program')
    if params.get('post') not in CAM_POSTS or params.get('units') != 'millimeters':
        reject('NC program post processor or units are not scripted')
    if not any(f['type'] == 'CamOperation' for f in cams):
        reject('An NC program needs operations to post')
    return dict(type='CamNc', params=params)


def neutral_nc_dir():
    """A work folder for the NC program that is not under the user's home folder (so it never holds the account name)."""
    base = os.environ.get('ProgramData') or 'C:\\ProgramData' if os.name == 'nt' else '/tmp'
    return Path(base) / 'FixtureBuilder-nc'


def build_cam(doc, design, cam_features, selectors, adsk, out, recipe_id):
    """Create the CAM product content for one recipe. Returns observations and extra files."""
    ui = adsk.core.Application.get().userInterface
    previous = ui.activeWorkspace.id
    observations, files = [], []
    try:
        ui.workspaces.itemById('CAMEnvironment').activate()
        adsk.doEvents()
        cam = adsk.cam.CAM.cast(doc.products.itemByProductType('CAMProductType'))
        if cam is None:
            raise RuntimeError('The CAM product is not available (Fusion Manufacture)')
        body = design.rootComponent.bRepBodies.item(0)
        tools, setups, operations = {}, {}, []
        for spec in cam_features:
            budget_step('manufacture ' + str(spec['type']))
            kind, p = spec['type'], spec['params']
            record = []
            if kind == 'CamSetup':
                label = p['name']
                inp = cam.setups.createInput(adsk.cam.OperationTypes.MillingOperation)
                inp.models = [body]
                inp.stockMode = adsk.cam.SetupStockModes.RelativeBoxStock
                setup = cam.setups.add(inp)
                setup.name = p['name']
                stock = p['stock']
                cam_set(setup.parameters, 'job_stockOffsetSides', cam_format(stock['side'], 'mm'), record, label)
                cam_set(setup.parameters, 'job_stockOffsetTop', cam_format(stock['top'], 'mm'), record, label)
                cam_set(setup.parameters, 'job_stockOffsetBottom', cam_format(stock['bottom'], 'mm'), record, label)
                wcs = p['wcs']
                if wcs['orientation'] == 'z_axis_from_face_flipped':
                    cam_set(setup.parameters, 'wcs_orientation_mode', "'axesZX'", record, label)
                    cam_set(setup.parameters, 'wcs_orientation_flipZ', 'true', record, label)
                    cam_set(setup.parameters, 'wcs_orientation_flipX', 'true', record, label)
                cam_set(setup.parameters, 'wcs_origin_mode', "'stockPoint'", record, label)
                cam_set(setup.parameters, 'wcs_origin_boxPoint', "'" + CAM_ORIGINS[wcs['origin']['point']] + "'", record, label)
                m = setup.workCoordinateSystem.asArray()
                # Fusion reports the WCS matrix in millimeters; the Z axis is the third column.
                origin = [m[3], m[7], m[11]]
                z_axis = [m[2], m[6], m[10]]
                record.append({'wcs_origin_mm': origin, 'wcs_z_axis': z_axis})
                if any(abs(a - b) > 1e-3 for a, b in zip(origin, wcs['expect_origin'])):
                    raise RuntimeError(label + ': the WCS origin is at ' + str([round(v, 4) for v in origin])
                                       + ', the recipe says ' + str(wcs['expect_origin']))
                wanted_z = -1 if wcs['orientation'] == 'z_axis_from_face_flipped' else 1
                if abs(z_axis[2] - wanted_z) > 1e-6:
                    raise RuntimeError(label + ': the WCS Z axis points ' + str([round(v, 4) for v in z_axis])
                                       + ', the recipe says Z ' + ('down' if wanted_z < 0 else 'up'))
                setups[p['name']] = setup
            elif kind == 'CamTools':
                label = 'tools'
                for tool in p['tools']:
                    made = adsk.cam.Tool.createFromJson(cam_tool_json(tool))
                    if made is None:
                        raise RuntimeError('Tool ' + str(tool['number']) + ' could not be made from its JSON')
                    tools[tool['number']] = made
                    record.append({'tool': tool['number'], 'kind': tool['kind'], 'diameter': tool['diameter']})
                if p.get('export_tools_for') == recipe_id:
                    # An empty in-memory library, filled with these tools only, written to a file; nothing is imported.
                    library = adsk.cam.ToolLibrary.createEmpty()
                    for number in sorted(tools):
                        library.add(tools[number])
                    (out / (recipe_id + '.tools')).write_text(library.toJson(), encoding='utf-8')
                    files.append(recipe_id + '.tools')
            elif kind == 'CamOperation':
                setup = setups[p['setup']]
                strategy = p['strategy']
                label = recipe_id + ' ' + strategy
                inp = setup.operations.createInput(CAM_STRATEGIES[strategy])
                inp.tool = tools[p['tool']]
                op = setup.operations.add(inp)
                params = op.parameters
                if op.strategy != CAM_STRATEGIES[strategy]:
                    raise RuntimeError(label + ': the operation strategy reads back ' + str(op.strategy))
                geometry = p.get('geometry', {})
                if 'pocket_floor' in geometry:
                    cs = params.itemByName('pockets').value
                    selections = cs.getCurveSelections()
                    selections.createNewPocketSelection().inputGeometry = [selectors['face_at'](geometry['pocket_floor'])]
                    cs.applyCurveSelections(selections)
                if 'outer_bottom_edges' in geometry:
                    cs = params.itemByName('contours').value
                    selections = cs.getCurveSelections()
                    selections.createNewChainSelection().inputGeometry = [selectors['edge_at'](e) for e in geometry['outer_bottom_edges']]
                    cs.applyCurveSelections(selections)
                if 'hole_wall_centres' in geometry:
                    cam_set(params, 'holeMode', "'selection-faces'", record, label)
                    params.itemByName('holeFaces').value.value = cam_hole_faces(
                        body, geometry['hole_wall_centres'], geometry['hole_diameter'], adsk)
                tool_number = params.itemByName('tool_number')
                if tool_number is None or int(cam_number(tool_number.expression)) != p['tool']:
                    raise RuntimeError(label + ': the operation uses tool ' + str(tool_number and tool_number.expression))
                tool_d = [t for t in cam_features if t['type'] == 'CamTools'][0]['params']['tools']
                for key, (name, unit) in CAM_COMMON.items():
                    if key in p:
                        cam_set(params, name, cam_format(p[key], unit), record, label)
                for key, (name, unit) in CAM_PARAMS[strategy].items():
                    if key in p:
                        cam_set(params, name, cam_format(p[key], unit), record, label)
                for key, name in CAM_FLAGS.items():
                    if key in p:
                        on = bool(p[key])
                        cam_set(params, name, cam_format(on, 'bool'), record, label)
                        if key == 'stock_to_leave' and on:
                            cam_set(params, CAM_STOCK[0], cam_format(p[key]['radial'], 'mm'), record, label)
                            cam_set(params, CAM_STOCK[1], cam_format(p[key]['axial'], 'mm'), record, label)
                if isinstance(p.get('bottom_height'), dict):
                    cam_set(params, 'bottomHeight_mode', CAM_BOTTOM[p['bottom_height']['reference']], record, label)
                    cam_set(params, 'bottomHeight_offset', cam_format(p['bottom_height']['offset'], 'mm'), record, label)
                elif 'bottom_height' in p:
                    cam_set(params, 'bottomHeight_mode', CAM_BOTTOM[p['bottom_height']], record, label)
                if 'cycle_type' in p:
                    cam_set(params, 'cycleType', CAM_CYCLES[p['cycle_type']], record, label)
                if 'tabs' in p:
                    tabs = p['tabs']
                    cam_set(params, 'group_tabs', cam_format(bool(tabs), 'bool'), record, label)
                    if tabs:
                        cam_set(params, 'tabShape', CAM_TAB_SHAPES[tabs['shape']], record, label)
                        cam_set(params, 'tabWidth', cam_format(tabs['width'], 'mm'), record, label)
                        cam_set(params, 'tabHeight', cam_format(tabs['height'], 'mm'), record, label)
                        cam_set(params, 'tabPositioning', CAM_TAB_POSITIONING[tabs['positioning']], record, label)
                        cam_set(params, 'tabDistance', cam_format(tabs['distance'], 'mm'), record, label)
                handled = {'setup', 'strategy', 'tool', 'geometry', 'bottom_height', 'tabs', 'cycle_type'} | set(CAM_COMMON) | set(CAM_PARAMS[strategy]) | set(CAM_FLAGS)
                if set(p) - handled:
                    raise RuntimeError(label + ': recipe settings were not applied: ' + ', '.join(sorted(set(p) - handled)))
                operations.append((op, label))
                cam_wait(cam, op, adsk, label)
                record.append({'strategy': op.strategy, 'has_toolpath': op.hasToolpath, 'valid': op.isToolpathValid})
            elif kind == 'CamNc':
                label = recipe_id + ' NC program'
                post_path = os.path.normpath(os.path.join(adsk.cam.CAMManager.get().postEnginePath, '..', 'Data', 'Posts',
                                                          CAM_POSTS[p['post']]))
                if not os.path.isfile(post_path):
                    raise RuntimeError(label + ': the post processor ' + CAM_POSTS[p['post']] + ' is not in the application folder')
                # The design is saved with the NC program, which stores the post and output folder paths as typed. Fusion's
                # install folder and the default NC Programs folder are both under the user's home (the account name),
                # so the program uses a copy of the post and a work folder in a neutral place instead (privacy at source).
                neutral = neutral_nc_dir()
                post_out = neutral / ('_post_' + recipe_id)
                post_out.mkdir(parents=True, exist_ok=True)
                try:
                    neutral_post = neutral / CAM_POSTS[p['post']]
                    shutil.copyfile(post_path, neutral_post)
                    post_path = str(neutral_post)
                    # The setup's own Post Process tab carries the same program name and comment.
                    cam_set(setups[p['setup']].parameters, 'job_programName', "'" + str(p['number']) + "'", record, label)
                    cam_set(setups[p['setup']].parameters, 'job_programComment', "'" + p['comment'] + "'", record, label)
                    nc_input = cam.ncPrograms.createInput()
                    cam_set(nc_input.parameters, 'nc_program_name', "'" + str(p['number']) + "'", record, label)
                    cam_set(nc_input.parameters, 'nc_program_comment', "'" + p['comment'] + "'", record, label)
                    cam_set(nc_input.parameters, 'nc_program_unit', "'Millimeters'", record, label)
                    # A quoted path in a parameter expression reads a backslash as an escape: on Windows C:\ProgramData\... became a post that
                    # does not exist ("3 : Configuration file not found") and an output folder nothing was written to. Forward slashes work
                    # on every system.
                    cam_set(nc_input.parameters, 'nc_program_post', "'" + Path(post_path).as_posix() + "'", record, label)
                    cam_set(nc_input.parameters, 'nc_program_output_folder', "'" + post_out.as_posix() + "'", record, label)
                    cam_set(nc_input.parameters, 'nc_program_openInEditor', 'false', record, label)
                    nc_input.operations = [op for op, _ in operations]
                    program = cam.ncPrograms.add(nc_input)
                    if not program.postProcess(adsk.cam.NCProgramPostProcessOptions.create()):
                        raise RuntimeError(label + ': posting failed')
                    posted = sorted(post_out.glob('*.nc'))
                    if len(posted) != 1 or posted[0].stat().st_size < 20:
                        raise RuntimeError(label + ': posting wrote no NC file')
                    target = recipe_id + '__' + p['post'] + '.nc'
                    shutil.move(str(posted[0]), str(out / target))   # the neutral folder may be on another filesystem (/tmp)
                    files.append(target)
                    record.append({'nc_file': target, 'bytes': (out / target).stat().st_size})
                finally:
                    for left in post_out.glob('*'):
                        left.unlink()
                    post_out.rmdir()
                    try:
                        (neutral / CAM_POSTS[p['post']]).unlink()
                        neutral.rmdir()
                    except OSError:
                        pass
            observations.append({'cam': kind, 'name': p.get('name') or p.get('strategy') or kind, 'read_back': record})
        for op, label in operations:
            if not op.isToolpathValid:
                raise RuntimeError(label + ': the toolpath is not valid after generation')
        return observations, files
    finally:
        try:
            ui.workspaces.itemById(previous).activate()
        except Exception:
            pass
'''

RUNTIME_FOOTER = r'''

class NotScripted(Exception):
    pass


F47_PARAMS = [{'existing_occurrences': True, 'components': [{'name': 'fixed', 'bounds': [[-10, -15, 0], [10, 15, 10]], 'at': [0, 0, 0], 'grounded': True}, {'name': 'moving', 'bounds': [[-10, -15, 0], [10, 15, 10]], 'at': [0, 0, 10], 'grounded': False}], 'constraints': [{'kind': 'plane_mate', 'fixed_plane': {'normal': 'Z', 'offset': 10}, 'moving_plane': {'normal': 'Z', 'offset': 0}, 'opposing_normals': True, 'distance': 0}]}, {'existing_occurrences': True, 'components': [{'name': 'fixed', 'bounds': [[-10, -15, 0], [10, 15, 10]], 'at': [0, 0, 0], 'grounded': True}, {'name': 'moving', 'bounds': [[-10, -15, 0], [10, 15, 10]], 'at': [0, 0, 10], 'grounded': False}], 'constraints': [{'kind': 'plane_mate', 'fixed_plane': {'normal': 'Z', 'offset': 10}, 'moving_plane': {'normal': 'Z', 'offset': 0}, 'opposing_normals': True, 'distance': 0}, {'kind': 'axis_align', 'direction': 'Y', 'fixed_axis_point': [-10, 0, 10], 'moving_axis_point': [-10, 0, 0], 'same_direction': True}]}, {'existing_occurrences': True, 'components': [{'name': 'fixed', 'bounds': [[-10, -15, 0], [10, 15, 10]], 'at': [0, 0, 0], 'grounded': True}, {'name': 'moving', 'bounds': [[-10, -15, 0], [10, 15, 10]], 'at': [0, 5, 10], 'grounded': False}], 'constraints': [{'kind': 'plane_mate', 'fixed_plane': {'normal': 'Z', 'offset': 10}, 'moving_plane': {'normal': 'Z', 'offset': 0}, 'opposing_normals': True, 'distance': 0}, {'kind': 'axis_align', 'direction': 'Y', 'fixed_axis_point': [-10, 0, 10], 'moving_axis_point': [-10, 0, 0], 'same_direction': True}, {'kind': 'offset_distance', 'plane': 'XZ', 'distance': 5, 'direction': '+Y'}]}]

def translate(ops):
    """Validate supported semantics before opening a document; never approximate."""
    features = []
    allowed = {
        'sketch': {'plane', 'on_face', 'entities', 'dims', 'width_expression', 'project', 'fillets', 'text'},
        'extrude': {'profile', 'distance', 'direction', 'op', 'extent', 'distance2', 'taper', 'taper2', 'extent2', 'participant_bodies',
                    'to_plane', 'symmetric_measure', 'distance_expression', 'start', 'start_face', 'start_offset', 'axis', 'to_face', 'to_vertex', 'to_body', 'from_plane', 'surface', 'body_scope', 'thin', 'thickness', 'wall_location', 'open_profile'},
        'revolve': {'profile', 'axis', 'angle', 'op', 'direction', 'extent', 'angle2', 'to_plane'},
        'hole': {'at', 'on_face', 'face', 'hole_type', 'dia', 'through_all', 'extent',
                 'cb_dia', 'cb_depth', 'cs_dia', 'cs_angle', 'depth', 'tip', 'tip_angle', 'to_face'},
        'fillet': {'edges', 'r', 'groups', 'continuity', 'tangency_weight'},
        'fillet_variable': {'edge', 'r_start', 'r_end', 'intermediate_points', 'transition'},
        'chamfer': {'edge', 'mode', 'd1', 'd2', 'angle', 'flip', 'ref_face'},
        'pattern_rect': {'feature', 'dir1', 'dir2', 'object_type'},
        'pattern_circ': {'feature', 'axis', 'count', 'angle', 'object_type'},
        'shell': {'remove_faces', 'thickness', 'direction'},
        'loft': {'profiles'},
        'sweep': {'profile', 'path'},
        'thread': {'face', 'spec'},
        'assembly': {'component', 'activate', 'grounded', 'visible', 'suppressed', 'body', 'pattern', 'constraint',
                     'place', 'subassembly', 'motion', 'mirror', 'suppress_constraint'},
        'app_specific': {'app', 'op', 'params'},
        'sheetmetal': {'action', 'app'},
    }
    def reject(message):
        raise NotScripted(message)
    def face(selector):
        if (not isinstance(selector, dict) or set(selector) != {'face'}
                or not isinstance(selector['face'], dict)
                or set(selector['face']) != {'contains', 'normal'}
                or selector['face']['normal'] not in ('+X', '-X', '+Y', '-Y', '+Z', '-Z')):
            reject('Face selection requires an unscoped point and axial local normal')
        return selector
    def plane(value):
        if isinstance(value, dict) and set(value) == {'normal', 'origin'}:
            # A plane given by its normal axis and a point: the base plane of that normal, offset along it.
            axis = value['normal']
            origin = value['origin']
            if axis not in ('X', 'Y', 'Z') or len(origin) != 3:
                reject('Plane normal must be a world axis with an XYZ origin')
            at = 'XYZ'.index(axis)
            if any(origin[i] for i in range(3) if i != at):
                reject('Plane origin must lie on the normal axis')
            base = {'X': 'YZ', 'Y': 'XZ', 'Z': 'XY'}[axis]
            if not origin[at]:
                return base
            if axis == 'Y':
                reject('Offset plane with a Y normal is not implemented (the XZ plane normal sign is not pinned)')
            return {'base': base, 'offset': origin[at]}
        if isinstance(value, str) and value in ('XY', 'XZ', 'YZ'):
            return value
        if isinstance(value, dict) and set(value) == {'base', 'offset'} and value['base'] in ('XY', 'XZ', 'YZ'):
            return value
        return face(value)
    def edge(value):
        if (not isinstance(value, dict) or set(value) != {'edge'}
                or set(value['edge']) != {'through', 'dir'} or value['edge']['dir'] not in ('X', 'Y', 'Z')):
            reject('Edge selection requires an unscoped axial straight edge; curved/scoped selectors are not implemented')
    def axis(value):
        if isinstance(value, str) and value in ('X', 'Y', 'Z'):
            return
        if not isinstance(value, dict) or set(value) != {'line'}:
            reject('Axis must be a world axis or an exact sketch line')
    names = set()
    support_of = {}     # sketch name -> its support, so an extrude can check its axis
    last_support = None
    component_bodies = {}   # inserted component -> the names its recipe gave to features (a body is shown or hidden by name)
    sheet = {}          # the sheet-metal rule the recipe made, so later features can read its thickness and radius
    def number(value, what):
        if isinstance(value, bool) or not isinstance(value, (int, float)) or value <= 0:
            reject('Sheet-metal ' + what + ' must be a positive number')
        return value
    def sheet_op(action, a):
        corner_shapes = {'round': 'Round', 'square': 'Square', 'tear': 'Tear'}
        if action == 'bend':
            reject('FoldFeatureInput.bendLines is verified, but the supplied references omit its collection add signature and angle/direction members')
        if action == 'corner':
            return dict(type='SheetCornerEdit', params=a)
        if action in ('unfold', 'refold'):
            if a.get('bends') != 'all':
                reject('Only all-bend unfold/refold is mapped')
            return dict(type='SheetUnfold' if action == 'unfold' else 'SheetRefold', params=a)
        if action == 'face' and ('k_factor' in a or 'rule_name' in a):
            if (set(a) - {'profile', 'thickness', 'bend_radius', 'gap', 'k_factor', 'rule_name', 'thickness_source', 'material_side'}
                    or last_support != 'XY' or a.get('thickness_source') != 'rule' or a.get('material_side') != 'side_one'):
                reject('Unsupported sheet-metal Face settings')
            k = a.get('k_factor')
            if not isinstance(k, (int, float)) or isinstance(k, bool) or not 0 < k < 1:
                reject('Sheet-metal K-factor must be between 0 and 1')
            rule = dict(thickness=number(a['thickness'], 'thickness'), bend_radius=number(a['bend_radius'], 'bend radius'),
                        gap=number(a['gap'], 'gap'), k_factor=k, corner_relief=None, corner_relief_size=None,
                        name=a.get('rule_name', 'Fixture rule'))
            sheet['rule'] = rule
            return dict(type='SheetBase', rule=rule, profile=a.get('profile', 'last'))
        if action == 'face':
            if (set(a) != {'profile', 'thickness', 'bend_radius', 'gap', 'thickness_source', 'material_side'}
                    or a['profile'] != 'last' or last_support != 'XY' or a['thickness_source'] != 'rule'
                    or a['material_side'] not in ('side_one', 'side_two')):
                reject('Unsupported sheet-metal Face settings')
            for key in ('thickness', 'bend_radius', 'gap'):
                number(a[key], key)
            return dict(type='SheetFace', params=a)
        if action == 'base_flange':
            if set(a) - {'thickness', 'bend_radius', 'k_factor', 'gap', 'corner_relief', 'corner_relief_size',
                         'corner_gap', 'bend_relief', 'direction', 'profile'}:
                reject('Sheet-metal base flange settings are not implemented: ' + ', '.join(sorted(set(a) - {'thickness'})))
            if a.get('direction') != '+Z' or a.get('profile') != 'last' or last_support != 'XY':
                reject('A base flange is made from the last sketch on the XY plane, the thickness going up (+Z)')
            if a.get('bend_relief', 'default') != 'default' or a.get('corner_relief', 'round') not in corner_shapes:
                reject('Sheet-metal base flange relief settings are not implemented')
            k = a.get('k_factor', 'default')
            if k != 'default' and not (isinstance(k, (int, float)) and 0 < k < 1):
                reject('Sheet-metal K-factor must be default or a number between 0 and 1')
            rule = dict(thickness=number(a['thickness'], 'thickness'), bend_radius=number(a['bend_radius'], 'bend radius'),
                        k_factor=None if k == 'default' else k, gap=a.get('gap', a.get('corner_gap')),
                        corner_relief=a.get('corner_relief'), corner_relief_size=a.get('corner_relief_size'))
            sheet['rule'] = rule
            return dict(type='SheetBase', rule=rule, profile=a.get('profile', 'last'))
        if action == 'contour_flange':
            # Shared S08 uses an axis and default material side rather than a direction.
            if a.get('axis') == 'Y' and a.get('thickness_side') == 'default':
                a = dict(a)
                del a['axis'], a['thickness_side']
                a['direction'] = '+Y'
            if set(a) - {'thickness', 'bend_radius', 'gap', 'k_factor', 'profile', 'width', 'direction', 'corner_relief', 'corner_relief_size',
                         'corner_gap', 'bend_relief'}:
                reject('Sheet-metal contour flange settings are not implemented')
            if a.get('profile') != 'last' or a.get('direction') != '+Y' or last_support != 'XZ':
                reject('A contour flange is made from the last sketch on the XZ plane, going +Y')
            k = a.get('k_factor', 'default')
            if k != 'default' and not (isinstance(k, (int, float)) and 0 < k < 1):
                reject('Sheet-metal K-factor must be default or a number between 0 and 1')
            if a.get('bend_relief', 'default') != 'default' or a.get('corner_relief', 'round') not in corner_shapes:
                reject('Contour flange relief settings are not implemented')
            rule = dict(thickness=number(a['thickness'], 'thickness'), bend_radius=number(a['bend_radius'], 'bend radius'),
                        k_factor=None if k == 'default' else k, gap=a.get('gap', a.get('corner_gap')),
                        corner_relief=a.get('corner_relief'), corner_relief_size=a.get('corner_relief_size'))
            sheet['rule'] = rule
            return dict(type='SheetContour', rule=rule, width=number(a['width'], 'contour flange width'))
        if 'rule' not in sheet:
            reject('Sheet-metal ' + str(action) + ' needs a sheet-metal base feature before it')
        rule = sheet['rule']
        if action == 'flange':
            allowed_keys = {'edges', 'edge', 'height', 'angle', 'direction', 'height_datum', 'bend_position',
                            'bend_relief', 'bend_relief_width', 'bend_relief_depth', 'width_type', 'from_corner',
                            'offset', 'width', 'offset1', 'offset2', 'bend_radius', 'corner_relief',
                            'corner_relief_size', 'corner_gap', 'bend_relief_shape', 'corner_relief_shape',
                            'bend_transition'}
            if set(a) - allowed_keys:
                reject('Sheet-metal flange settings are not implemented: ' + ', '.join(sorted(set(a) - allowed_keys)))
            if 'bend_transition' in a:
                reject("Fusion's edge flange has no bend-transition setting: EdgeFlangeInput has no such property")
            picks = a['edges'] if 'edges' in a else [a['edge']]
            if not picks or len(picks) > 2:
                reject('A flange takes one or two edges')
            for pick in picks:
                edge(pick)
            if a.get('direction') not in ('+Z', 'up'):
                reject('A flange rises +Z (up)')
            if a.get('height_datum', 'default') not in ('default', 'alternative_default_record_option', 'outer_faces', 'inner_faces', 'tangent_to_side_faces'):
                reject('Unknown flange height datum')
            if a.get('bend_position', 'default') not in ('default', 'alternative_default_record_option', 'inside', 'outside', 'adjacent_to_side_faces'):
                reject('Unverified BendPositionTypes member for adjacent_to_side_faces on EdgeFlangeInput.bendPositionType')
            angle = a.get('angle', 90)
            if not (isinstance(angle, (int, float)) and 0 < angle < 180):
                reject('Flange angle must be between 0 and 180 degrees')
            width = None
            if 'width_type' in a:
                if len(picks) != 1 or picks[0]['edge']['dir'] != 'X':
                    reject('A part-width flange is mapped on one edge along X')
                if a['width_type'] == 'width':
                    if set(a) & {'offset1', 'offset2'} or not {'offset', 'width', 'from_corner'} <= set(a):
                        reject('A part-width flange by width needs offset, width and from_corner')
                    width = dict(type='width', offset=a['offset'], width=a['width'], from_corner=a['from_corner'])
                elif a['width_type'] == 'offset':
                    if not {'offset1', 'offset2'} <= set(a):
                        reject('A part-width flange by offsets needs offset1 and offset2')
                    width = dict(type='offset', offset1=a['offset1'], offset2=a['offset2'])
                else:
                    reject('Unknown flange width type')
            relief = None
            relief_shapes = {'round': 'Round', 'straight': 'Straight', 'default': None}
            if any(k in a for k in ('bend_relief', 'bend_relief_width', 'bend_relief_depth')):
                shape = a.get('bend_relief', 'default')
                if shape not in relief_shapes:
                    reject('Unknown flange bend relief shape')
                for k in ('bend_relief_width', 'bend_relief_depth'):
                    if a.get(k, 'default') != 'default':
                        number(a[k], k.replace('_', ' '))
                relief = dict(shape=relief_shapes[shape], width=a.get('bend_relief_width', 'default'),
                              depth=a.get('bend_relief_depth', 'default'))
            if (len(picks) == 2 and a.get('bend_relief') == 'round' and a.get('bend_relief_width', 'default') == 'default'
                    and a.get('corner_relief') == 'round'):
                reject('Measured on Fusion 2706.1.17: a full-width round bend relief on two meeting flanges leaves the part '
                       'identical to the same flanges with the default relief (S03f and S03a both 17300.05 mm3)')
            corner = None
            if a.get('corner_relief') is not None:
                if len(picks) != 2 or a['corner_relief'] not in corner_shapes:
                    reject('A corner relief needs two flanges and a round, square or tear shape')
                corner = dict(shape=corner_shapes[a['corner_relief']], size=a.get('corner_relief_size'))
            rule_edit = {}
            # F08e to h edit "this design's rule": the shape names are the nearest Fusion has.
            near = {'square_or_nearest': 'Straight', 'tear_or_nearest': 'Tear'}
            if 'bend_relief_shape' in a:
                if a['bend_relief_shape'] not in near:
                    reject('Unknown bend relief shape')
                rule_edit['relief_shape'] = near[a['bend_relief_shape']]
            if 'corner_relief_shape' in a:
                if a['corner_relief_shape'] not in near:
                    reject('Unknown corner relief shape')
                rule_edit['two_bend_shape'] = {'square_or_nearest': 'Square', 'tear_or_nearest': 'Tear'}[a['corner_relief_shape']]
            if a.get('corner_gap') is not None:
                rule_edit['gap'] = number(a['corner_gap'], 'corner gap')
            return dict(type='SheetFlange', edges=picks, height=number(a['height'], 'flange height'), angle=angle,
                        datum=a.get('height_datum', 'default'), position=a.get('bend_position', 'default'),
                        width=width, relief=relief, corner=corner, rule_edit=rule_edit,
                        bend_radius=a.get('bend_radius') if a.get('bend_radius', rule['bend_radius']) != rule['bend_radius'] else None)
        if action == 'hem':
            if set(a) - {'edge', 'hem_type', 'direction', 'gap', 'length', 'values'}:
                reject('Sheet-metal hem settings are not implemented')
            free = a['edge']
            if isinstance(free, dict):
                if free.get('feature') != 'flange_free_edge':
                    reject('A hem is made on the free edge of the flange before it')
            elif free != 'flange_free_top_edge':
                reject('A hem is made on the free edge of the flange before it')
            if a.get('direction') not in ('-Y', '+Y'):
                reject('A hem folds toward -Y or +Y')
            kind_of = a.get('hem_type', 'single')
            if kind_of not in ('single', 'double', 'teardrop', 'rolled'):
                reject('Unknown hem type')
            for k in ('gap', 'length'):
                if a.get(k, 'default') != 'default' and not (k == 'gap' and a[k] == 0 and kind_of == 'single'):
                    number(a[k], 'hem ' + k)
            return dict(type='SheetHem', hem=kind_of, direction=a['direction'], gap=a.get('gap', 'default'),
                        length=a.get('length', 'default'), thickness=rule['thickness'])
        if action == 'cut':
            if a != {'profile': 'last', 'extent': 'through_all'}:
                reject('Only a through-all sheet cut from the last sketch is mapped')
            return dict(type='Extrude', profile='last', extent='through_all', direction='-', op='cut')
        if action == 'corner_round':
            if set(a) != {'corners', 'r'} or not a['corners'] or any(len(c) != 3 for c in a['corners']):
                reject('A corner round needs its corner points and a radius')
            return dict(type='SheetCornerRound', radius=number(a['r'], 'corner radius'),
                        edges=[dict(edge=dict(through=[c[0], c[1], rule['thickness'] / 2], dir='Z')) for c in a['corners']])
        if action == 'cut':
            if a != {'profile': 'last', 'extent': 'through_all'}:
                reject('Sheet-metal cut requires the last profile and through-all extent')
            return dict(type='Extrude', profile='last', extent='through_all', direction='-', op='cut')
        if action == 'flat_pattern':
            if a != {'save_state': 'folded'}:
                reject('Only a flat pattern saved folded is mapped')
            return dict(type='SheetFlatPattern')
        if action == 'export_flat_pattern':
            if a != {'format': 'DXF', 'options': 'default'}:
                reject('Only a flat pattern exported as DXF with the default options is mapped')
            return dict(type='SheetDxf')
        reject('Sheet-metal ' + str(action) + ' is not implemented')
    for op in ops:
        kind = op.get('type', op.get('op'))
        if kind not in allowed:
            if kind == 'drawing':
                reject('Fusion can make drawings only from a cloud-saved design: adsk.drawing DrawingManager.createDrawingInput takes the design DataFile, and an unsaved local design has none; the builder does not save to the cloud')
            if kind == 'app_specific':
                reject('Native Fusion ' + str(op.get('op')) + ' feature/history semantics are not implemented')
            reject('Fusion operation not implemented: ' + str(kind))
        extra = set(op) - allowed[kind] - {'type', 'name', 'suppressed_in_tree'}
        if extra:
            reject('Unsupported ' + kind + ' settings: ' + ', '.join(sorted(extra)))
        result = None
        if kind == 'sketch':
            support = plane(op.get('on_face', op.get('plane', 'XY')))
            basis = (support if isinstance(support,str) else support.get('base')
                     or {'X':'YZ','Y':'XZ','Z':'XY'}[support['face']['normal'][-1]])
            entities = []
            for entity in op['entities']:
                e = dict(entity)
                t = e['type']
                fields = {'rect_center':{'c','w','h'}, 'rect_2pt':{'p1','p2'},
                          'circle':{'c','r'}, 'point':{'p'}, 'line':{'a','b','construction'},
                          'arc':{'a','b','through','c','r'}}
                if t not in fields or set(e)-fields[t]-{'type'}:
                    reject('Sketch entity settings are not implemented: ' + t)
                def xyz(point):
                    if len(point) == 3:
                        return point
                    if not isinstance(support,str):
                        reject('Offset/face sketch entities require world XYZ coordinates')
                    if support == 'XZ':
                        return [point[0], 0, point[1]]
                    if support == 'YZ':
                        return [0, point[0], point[1]]
                    return [*point, 0]
                if t == 'rect_center':
                    c = xyz(e['c'])
                    i,j = (0,2) if basis == 'XZ' else (1,2) if basis == 'YZ' else (0,1)
                    low, high = c[:], c[:]
                    low[i] -= e['w']/2; high[i] += e['w']/2
                    low[j] -= e['h']/2; high[j] += e['h']/2
                    e = dict(type='rectangle', corners=[low, high])
                elif t == 'rect_2pt':
                    e = dict(type='rectangle', corners=[xyz(e['p1']), xyz(e['p2'])])
                elif t == 'point':
                    e = dict(type='point', model_point=xyz(e['p']))
                elif t == 'circle':
                    e['c'] = xyz(e['c'])
                elif t == 'arc' and 'c' in e:
                    if 'through' in e or 'r' not in e:
                        reject('A center arc needs a, b, c and r')
                    start, end, centre = xyz(e['a']), xyz(e['b']), xyz(e['c'])
                    e = dict(type='arc_center', a=start, b=end, c=centre, r=e['r'])
                elif t == 'arc' and op.get('dims', False):
                    # A dimensioned three-point arc: both ends are located like any point, and its radius (the
                    # circle through the three points) is the one remaining dimension.
                    if 'through' not in e:
                        reject('A three-point arc needs a, through and b')
                    p, q, w = xyz(e['a']), xyz(e['through']), xyz(e['b'])
                    side = lambda u, v: math.dist(u, v)
                    cross = [(q[1]-p[1])*(w[2]-p[2])-(q[2]-p[2])*(w[1]-p[1]),
                             (q[2]-p[2])*(w[0]-p[0])-(q[0]-p[0])*(w[2]-p[2]),
                             (q[0]-p[0])*(w[1]-p[1])-(q[1]-p[1])*(w[0]-p[0])]
                    area = math.sqrt(sum(c*c for c in cross))/2
                    if area < 1e-9:
                        reject('The three points of an arc are in line')
                    radius = side(p, q)*side(q, w)*side(w, p)/(4*area)
                    e = dict(type='arc_three', a=p, through=q, b=w, r=round(radius, 9))
                else:
                    for key in ('a','b','through'):
                        if key in e:
                            e[key] = xyz(e[key])
                entities.append(e)
            if 'text' in op:
                text = op['text']
                if set(text) != {'value', 'height', 'center'} or not text['value'] or text['height'] <= 0 or len(text['center']) != 3:
                    reject('Sketch text requires value, positive height and world XYZ center')
            if not entities and 'text' not in op:
                reject('Sketch has no supported entities')
            last_support = support
            if op.get('name'):
                support_of[op['name']] = support
            result = dict(type='Sketch', plane=support, entities=entities)
            if 'text' in op:
                result['text'] = dict(op['text'])
            for item in op.get('project', []):
                edge(item)
            if 'project' in op:
                result['project'] = op['project']
            for corner in op.get('fillets', []):
                if set(corner) != {'at', 'r'} or len(corner['at']) != 3 or corner['r'] <= 0:
                    reject('A sketch fillet needs a corner point and a radius')
            if 'fillets' in op:
                result['fillets'] = op['fillets']
            if 'width_expression' in op:
                result['width_expression'] = op['width_expression']
        elif kind == 'extrude':
            if op.get('open_profile') and not op.get('thin'):
                reject('An open solid profile requires thin extrude')
            if op.get('thin'):
                if op.get('wall_location') not in ('center', 'inside', 'outside') or op.get('thickness', 0) <= 0 or op.get('surface'):
                    reject('Thin extrude requires positive thickness and center wall location on a solid profile')
            elif 'thickness' in op or 'wall_location' in op:
                reject('Thickness and wall location require thin extrude')
            if op.get('profile', 'last') != 'last':
                picks = op['profile'] if isinstance(op['profile'], list) else [op['profile']]
                if (not picks or any(not isinstance(p, dict) or set(p)-{'pick','sketch','region'}
                        or not isinstance(p.get('pick'), list) or len(p['pick']) != 3 for p in picks)):
                    reject('Extrude profile regions require world XYZ pick points')
                if len({p.get('sketch') for p in picks}) != 1:
                    reject('Extrude profile regions must belong to one sketch')
                if picks[0].get('sketch') and picks[0]['sketch'] not in names:
                    reject('Extrude profile sketch reference is unknown')
            start = op.get('start', 'profile')
            if start not in ('profile', 'offset', 'from_object'):
                reject('Extrude start is not implemented')
            if start == 'from_object':
                selector = op.get('start_face')
                if not isinstance(selector, dict) or set(selector)-{'face','component'}:
                    reject('Extrude from-object start requires a face selector')
                if 'component' in selector and (not isinstance(selector['component'],str) or not selector['component']):
                    reject('Extrude start component requires a name')
                face({'face':selector.get('face')})
            elif 'start_face' in op or (start == 'profile' and 'start_offset' in op):
                reject('Extrude start settings require offset or from_object')
            if op.get('direction', '+') not in ('+', '-', 'sym', 'two_sides'):
                reject('Extrude direction is not implemented')
            if op.get('op', 'new') not in ('new', 'join', 'cut', 'intersect'):
                reject('Extrude operation is not implemented')
            extent = op.get('extent', 'distance')
            if extent not in ('distance', 'through_all', 'to_face', 'to_vertex', 'to_body', 'between'):
                reject('Extrude extent is not implemented')
            if extent == 'to_face' and 'to_plane' not in op and 'to_face' not in op:
                reject('Extrude to-face requires a supported target plane or face')
            if extent == 'to_face' and 'to_face' in op:
                selector = op['to_face']
                if not isinstance(selector, dict) or set(selector)-{'face', 'component'}:
                    reject('Extrude To Object requires a face and optional component name')
                if 'component' in selector and (not isinstance(selector['component'], str) or not selector['component']):
                    reject('Extrude To Object component requires a name')
                face({'face': selector.get('face')})
            if extent in ('to_vertex', 'to_body'):
                selector = op.get(extent)
                body = selector.get('body') if isinstance(selector, dict) else selector
                if type(body) is not int or body < 0:
                    reject('To Object requires a nonnegative body index')
                if extent == 'to_vertex' and (set(selector) != {'body', 'point'} or
                        not isinstance(selector['point'], list) or len(selector['point']) != 3 or
                        any(type(v) not in (int, float) or not math.isfinite(v) for v in selector['point'])):
                    reject('Vertex selector requires an XYZ point')
            if extent == 'between':
                if not ('from_plane' in op and 'to_plane' in op) or start != 'profile':
                    reject('Extrude between needs a from plane and a to plane')
                plane(op['from_plane'])
                if op.get('direction', '+') != '+':
                    reject('Extrude between runs from the first plane to the second')
            if extent != 'distance' and op.get('direction', '+') in ('sym','two_sides') and not (
                    op.get('direction') == 'two_sides' and extent == 'through_all' and op.get('extent2') == 'through_all'):
                reject('Two-sided or symmetric non-distance extrudes are not implemented')
            if 'participant_bodies' in op and op['participant_bodies'] != []:
                reject('Extrude participant_bodies currently supports only an explicit empty list')
            if 'extent2' in op and (op.get('direction') != 'two_sides' or op['extent2'] not in ('distance', 'through_all')):
                reject('Extrude extent2 requires two_sides and distance or through_all')
            if 'taper2' in op and op.get('direction') != 'two_sides':
                reject('Extrude taper2 requires two_sides')
            if op.get('symmetric_measure','each_side') not in ('each_side','whole'):
                reject('Extrude symmetric measurement must be whole or each_side')
            if op.get('direction','+') != 'two_sides' and op.get('distance2',0) != 0:
                reject('Extrude distance2 requires two_sides direction')
            if op.get('direction','+') in ('sym','two_sides') and 'distance_expression' in op:
                reject('Extrude expression is implemented for one-sided distance only')
            if op.get('surface') and (op.get('op', 'new') != 'new' or extent != 'distance'):
                reject('A surface extrude makes a new surface body by a distance')
            result = dict(op, type='Extrude', direction=op.get('direction','+'), extent=extent)
            if 'axis' in op:
                # The recipe names the world axis the extrude runs along. A sketch on a face extrudes along that
                # face's outward normal; say so only when the two agree, and turn the direction round when the
                # face looks the other way. Anything else would be a guess.
                axis = op['axis']
                support = last_support
                if axis not in ('X', 'Y', 'Z'):
                    reject('Extrude axis must be a world axis')
                if isinstance(support, dict) and 'face' in support:
                    normal = support['face']['normal']
                    flipped = normal[0] == '-'
                    plane_axis = normal[-1]
                elif support in ('XY', 'XZ', 'YZ') or (isinstance(support, dict) and 'base' in support):
                    flipped, plane_axis = False, {'XY': 'Z', 'XZ': 'Y', 'YZ': 'X'}[support.get('base') if isinstance(support, dict) else support]
                else:
                    reject('Extrude axis needs a sketch on a face or a base plane')
                if plane_axis != axis:
                    reject('Extrude axis ' + axis + ' is not along the sketch normal ' + plane_axis)
                if result['direction'] not in ('+', '-'):
                    reject('Extrude axis needs a one-sided direction')
                # Which way the sketch normal points in the world is read from the sketch when it runs.
            if 'to_plane' in op:
                result['to_plane'] = plane(op['to_plane'])
            if 'from_plane' in op:
                result['from_plane'] = plane(op['from_plane'])
        elif kind == 'revolve':
            axis(op.get('axis','Z'))
            ref = op.get('profile', 'last')
            if ref != 'last':
                if (not isinstance(ref, dict) or set(ref) != {'area', 'centroid'}
                        or not isinstance(ref['area'], (int, float)) or isinstance(ref['area'], bool)
                        or not math.isfinite(ref['area']) or ref['area'] <= 0
                        or not isinstance(ref['centroid'], list) or len(ref['centroid']) != 3
                        or any(isinstance(v, bool) or not isinstance(v, (int, float))
                               or not math.isfinite(v) for v in ref['centroid'])):
                    reject('Revolve region requires positive area and a world XYZ centroid')
            if op.get('op','new') not in ('new','join','cut','intersect'):
                reject('Revolve operation is not implemented')
            if op.get('direction','+') not in ('+','-','one_side','two_sides','sym'):
                reject('Revolve direction is not implemented')
            extent = op.get('extent','angle')
            if extent not in ('angle','full','to_face'):
                reject('Revolve extent is not implemented')
            result = dict(op, type='Revolve', axis=op.get('axis','Z'), angle_degrees=op.get('angle',360),
                          direction=op.get('direction','+'), extent=extent)
            if extent == 'to_face':
                if op.get('axis','Z') != 'Z' or op.get('to_plane') != 'YZ' or op.get('direction','+') not in ('+','one_side'):
                    reject('Revolve to-plane requires positive Z-axis revolution to YZ')
                result['to_plane'] = plane(op['to_plane'])
        elif kind == 'hole':
            support = op.get('on_face', op.get('face'))
            if not support:
                at = op.get('at', [0,0,10])
                if isinstance(at[0],list):
                    reject('Multi-point hole requires an explicit support face')
                support = {'face': {'contains': at, 'normal': '+Z'}}
            face(support)
            at = op['at']
            points = at if isinstance(at[0], list) else [at]
            extent = 'through_all' if op.get('through_all', False) else op.get('extent', 'distance')
            hole_type = op.get('hole_type','simple')
            if hole_type not in ('simple','counterbore','countersink'):
                reject('Hole type is not implemented')
            if extent == 'to_face':
                face(op['to_face'])
            elif extent == 'distance':
                if 'depth' not in op or op.get('tip','flat') not in ('flat','angle'):
                    reject('Blind hole requires depth and flat/angled tip')
            elif extent != 'through_all':
                reject('Hole extent is not implemented')
            # Preserve an existing point sketch as one multi-point hole feature.
            previous = features[-1] if features else {}
            if not (previous.get('type') == 'Sketch' and previous.get('plane') == support
                    and previous.get('entities') == [dict(type='point', model_point=p) for p in points]):
                features.append(dict(type='Sketch', plane=support,
                                     entities=[dict(type='point',model_point=p) for p in points]))
            result = dict(type='Hole', hole_type=hole_type, extent=extent, to_face=op.get('to_face'),
                          depth=op.get('depth'), tip_angle=180 if op.get('tip','flat') == 'flat'
                          else op.get('tip_angle',118), diameter=op['dia'],
                          counterbore_diameter=op.get('cb_dia'), counterbore_depth=op.get('cb_depth'),
                          countersink_diameter=op.get('cs_dia'), countersink_angle=op.get('cs_angle'))
        elif kind in ('fillet', 'fillet_variable'):
            groups = op.get('groups', [dict(edges=op.get('edges',[op.get('edge')]),r=op.get('r'))])
            edges = [e for group in groups for e in group['edges']]
            for value in edges:
                edge(value)
            if op.get('continuity','G1') not in ('G1','G2'):
                reject('Fillet continuity is not implemented')
            if kind == 'fillet_variable' and (op.get('intermediate_points',[]) or op.get('transition','default') != 'default'):
                reject('Variable fillet intermediate radii/custom transition are not implemented')
            result = dict(type='Fillet', fillet_type='constant' if kind == 'fillet' else 'variable',
                          groups=groups, edges=edges, radius_bottom=op.get('r_start',{}).get('r'),
                          radius_top=op.get('r_end',{}).get('r'), continuity=op.get('continuity','G1'),
                          tangency_weight=op.get('tangency_weight','default'),
                          radius_at=[op.get('r_start',{}).get('at'),op.get('r_end',{}).get('at')])
        elif kind == 'chamfer':
            edge(op['edge'])
            mode = op.get('mode','distance')
            if op.get('ref_face') not in (None,'default'):
                # Fusion has no reference-face argument; the run picks the face by measuring (see Chamfer).
                if mode != 'distance_angle':
                    reject('A chamfer reference face is only used with distance and angle')
                face(op['ref_face'])
            if mode not in ('distance','two_distances','distance_angle'):
                reject('Chamfer mode is not implemented')
            result = dict(type='Chamfer', edges=[op['edge']],
                          chamfer_type={'distance':'equal_distance','two_distances':'two_distances',
                                        'distance_angle':'distance_angle'}[mode],
                          distance=op['d1'], distance_one=op['d1'], distance_two=op.get('d2'),
                          angle_degrees=op.get('angle'),flip=op.get('flip',False),
                          ref_face=op.get('ref_face') if op.get('ref_face') != 'default' else None)
        elif kind in ('pattern_rect','pattern_circ'):
            target = op['feature']
            object_type = op.get('object_type','features')
            if isinstance(target, dict):
                face(target)
                if object_type != 'faces':
                    reject('Face pattern target requires object_type faces')
            elif target == 'body':
                if object_type != 'bodies':
                    reject('Body pattern target requires object_type bodies')
            elif target not in names or object_type != 'features':
                reject('Feature pattern requires a preceding named native feature')
            if kind == 'pattern_rect':
                for key in ('dir1','dir2'):
                    if key in op:
                        direction = op[key]
                        if set(direction)-{'flip'} != {'axis','count','spacing'} or direction['axis'] not in ('X','Y','Z'):
                            reject('Rectangular pattern requires axial count/spacing directions')
            else:
                if op['axis'] not in ('X','Y','Z'):
                    reject('Circular pattern requires a world axis')
            result = dict(op, type=kind.capitalize())
        elif kind == 'shell':
            for value in op['remove_faces']:
                face(value)
            if not op['remove_faces'] or op['thickness'] <= 0:
                reject('Shell requires removal faces and positive thickness')
            if op.get('direction', 'inside') not in ('inside', 'outside'):
                reject('Shell direction must be inside or outside')
            result = dict(op, type='Shell')
        elif kind == 'thread':
            face(op['face'])
            settings = op['spec']
            if set(settings)-{'profile','size','designation','hand','full_length','modeled','class','length','offset','internal','pitch','length_expression'}:
                reject('Thread settings are not implemented')
            if settings.get('hand','right') not in ('right','left'):
                reject('Thread hand is not implemented')
            result = dict(op, type='Thread')
        elif kind in ('loft', 'sweep'):
            wanted = op['profiles'] if kind == 'loft' else [op['profile'], op['path']]
            if kind == 'loft' and len(wanted) < 2:
                reject('A loft needs at least two profile sketches')
            if any(not isinstance(n, str) or n not in names for n in wanted):
                reject('Loft and sweep refer to earlier named sketches')
            result = dict(op, type=kind.capitalize())
        elif kind == 'assembly':
            component = op.get('component')
            if isinstance(component, dict):
                if set(component)-{'name','ops','grounded','visible'} or 'ops' not in component:
                    reject('Assembly insertion of linked/external designs requires cloud DataFiles and is not implemented locally')
                result = dict(type='Component', component=component,
                              recipe=translate(component['ops']))
                names.add(component['name'])
                component_bodies[component['name']] = {o['name'] for o in component['ops'] if isinstance(o, dict) and o.get('name')}
            elif 'place' in op:
                place = op['place']
                if (not isinstance(place, dict) or set(place) - {'part', 'sub', 'name', 'at', 'turn', 'grounded', 'ops', 'linked', 'copy_as', 'member', 'ipart'}
                        or ('part' in place) == ('sub' in place) or not isinstance(place.get('name'), str)
                        or not isinstance(place.get('at'), list) or len(place['at']) != 3):
                    reject('A placement needs a part or a subassembly, a name and a position')
                if place.get('linked') or place.get('copy_as') or place.get('ipart') or place.get('member'):
                    reject('A linked part needs a cloud DataFile' if place.get('linked') else 'Configurations are refused on this account')
                for turn in place.get('turn', []):
                    if not (isinstance(turn, list) and len(turn) == 2 and turn[0] in ('X', 'Y', 'Z') and isinstance(turn[1], (int, float))):
                        reject('A turn is an axis X, Y or Z and an angle in degrees')
                if 'part' in place and 'ops' not in place:
                    reject('Placed part has no recipe to build as a component: ' + str(place['part']))
                result = dict(type='Place', place={k: v for k, v in place.items() if k != 'ops'},
                              recipe=translate(place['ops']) if 'part' in place else None)
                names.add(place['name'])
            elif 'subassembly' in op:
                sub = op['subassembly']
                if set(sub) != {'name', 'ops'} or not isinstance(sub['name'], str):
                    reject('A subassembly needs a name and its placements')
                result = dict(type='SubDef', sub_name=sub['name'], recipe=translate(sub['ops']))
            elif 'motion' in op:
                motion = op['motion']
                kinds = ('rigid', 'revolute', 'slider', 'cylindrical', 'planar', 'ball')
                if (set(motion) - {'kind', 'moving', 'fixed', 'at', 'axis', 'limits', 'pose', 'offset'} or motion.get('kind') not in kinds
                        or motion.get('moving') not in names or motion.get('fixed') not in names
                        or motion.get('axis') not in ('X', 'Y', 'Z') or len(motion.get('at', [])) != 3):
                    reject('A joint motion needs a kind, two earlier placed parts, a point and a world axis')
                limit_keys = {'revolute': {'rotation_deg'}, 'slider': {'travel_mm'}, 'cylindrical': {'travel_mm', 'rotation_deg'},
                              'planar': {'u_mm', 'v_mm', 'rotation_deg'}, 'ball': set(), 'rigid': set()}[motion['kind']]
                if motion.get('limits') and 'cone_half_angle_deg' in motion['limits']:
                    reject("Fusion's ball joint has no cone limit")
                if set(motion.get('limits') or {}) - limit_keys:
                    reject('This joint motion has no limit ' + ', '.join(sorted(set(motion['limits']) - limit_keys)))
                if motion['kind'] == 'ball' and (motion.get('pose') or {}).get('tilt_axis', 'X') != 'X':
                    reject("Fusion's ball joint cannot tilt about Y from a point anchor")
                result = dict(type='Motion', motion=motion)
            elif 'mirror' in op:
                mirror = op['mirror']
                plane_value = mirror.get('plane') if isinstance(mirror, dict) else None
                if (not isinstance(mirror, dict) or mirror.get('component') not in names or not isinstance(mirror.get('name'), str)
                        or not (isinstance(plane_value, dict) and set(plane_value) == {'base', 'offset'} and plane_value['base'] in ('YZ', 'XZ'))):
                    reject('A component mirror needs an earlier placed component and an offset YZ or XZ plane')
                result = dict(type='ComponentMirror', mirror={k: v for k, v in mirror.items() if k != 'ops'},
                              recipe=translate(mirror['ops']) if 'ops' in mirror else None)
                names.add(mirror['name'])
            elif 'suppress_constraint' in op:
                if op['suppress_constraint'] not in names:
                    reject('A suppressed constraint names an earlier constraint')
                result = dict(type='ConstraintState', constraint_name=op['suppress_constraint'], suppressed=True)
            elif 'pattern' in op and 'circular' in op['pattern']:
                pattern = op['pattern']
                circular = pattern['circular']
                if (set(pattern) != {'component', 'circular'} or pattern['component'] not in names
                        or set(circular) != {'axis', 'count', 'total_deg', 'orient'} or circular['axis'] not in ('X', 'Y', 'Z')
                        or circular['orient'] != 'rotate' or not isinstance(circular['count'], int) or circular['count'] < 2):
                    reject('A circular component pattern needs an earlier component, a world axis, a count and orientation "rotate"')
                result = dict(type='ComponentCircularPattern', pattern=pattern)
            elif 'pattern' in op:
                pattern = op['pattern']
                if (set(pattern) - {'component', 'dir1', 'dir2'} or pattern.get('component') not in names
                        or 'dir1' not in pattern):
                    reject('A component pattern needs an earlier inserted component and a first direction')
                for key in ('dir1', 'dir2'):
                    if key in pattern and (set(pattern[key]) - {'flip'} != {'axis', 'count', 'spacing'}
                                           or pattern[key]['axis'] not in ('X', 'Y', 'Z')):
                        reject('A component pattern needs axial count/spacing directions')
                result = dict(type='ComponentPattern', pattern=pattern)
            elif op.get('activate') == 'root':
                result = dict(type='ActivateRoot')
            elif isinstance(component, str):
                if component not in names:
                    reject('A component state names an earlier inserted component')
                if op.get('body') and (op['body'] not in component_bodies.get(component, ()) or set(op) - {'type', 'component', 'body', 'visible'}):
                    reject('A body visibility names a feature of that component and only sets its visibility')
                result = dict(op, type='ComponentState')
            elif 'constraint' in op:
                constraint = op['constraint']
                kind_of = constraint.get('type') if isinstance(constraint, dict) else None
                if kind_of in ('angle', 'tangent'):
                    reject(COMMON['A04'] if kind_of == 'angle' else COMMON['A06'])
                if (kind_of not in ('mate', 'flush', 'insert') or set(constraint) - {'type', 'a', 'b', 'offset'}
                        or not isinstance(constraint.get('offset', 0), (int, float))):
                    reject('Assembly constraint is not implemented: ' + str(kind_of))
                want = 'edge' if kind_of == 'insert' else 'face'
                for side in ('a', 'b'):
                    pick = constraint[side]
                    if (set(pick) != {want, 'component'} or pick['component'] not in names
                            or not isinstance(pick[want], dict)):
                        reject('A constraint needs a ' + want + ' on an earlier inserted component')
                    if want == 'face':
                        face({'face': pick['face']})
                    elif set(pick['edge']) != {'through', 'tangent'}:
                        reject('A constraint edge is a circle given by a point on it and the tangent there')
                result = dict(type='Constraint', constraint=constraint)
            else:
                reject('Occurrence patterns and non-root activation are not implemented')
        elif kind == 'sheetmetal':
            if not isinstance(op.get('app'), dict) or not isinstance(op.get('action'), str):
                reject('A sheet-metal operation needs an action and its settings')
            result = sheet_op(op['action'], op['app'])
            if op['action'] == 'flange' and 'name' not in op:
                result['name'] = 'flange'
                names.add('flange')
        elif kind == 'app_specific':
            action, params = op['op'], op['params']
            # The shared recipes were written against Inventor; these actions mean the same in Fusion.
            if op.get('app') != 'fusion' and not (op.get('app') == COMMON_SOURCE and action in COMMON_ACTIONS):
                reject('App-specific operation is for another app')
            if action == 'design_type':
                if set(params) != {'mode'} or params['mode'] not in ('direct', 'parametric'):
                    reject('Design type needs mode direct or parametric')
                result = dict(type='DesignType', params=params)
            elif action == 'timeline_marker':
                if not ((set(params) == {'before'} and isinstance(params['before'], str)
                         and params['before'] in names)
                        or (set(params) == {'end'} and params['end'] is True)):
                    reject('Timeline marker needs an earlier named feature or end: true')
                result = dict(type='TimelineMarker', params=params)
            elif action == 'construction_plane':
                method = params.get('method')
                fields = {'offset':{'method','base','offset'}, 'angle':{'method','edge','angle'},
                          'midplane':{'method','faces'}, 'tangent':{'method','face','reference','angle'},
                          'along_path':{'method','edge','distance'}}
                if method not in fields or set(params)-fields[method]:
                    reject('Construction plane method/settings not implemented: ' + str(method))
                if method == 'offset':
                    plane(params['base'])
                elif method in ('angle','along_path'):
                    edge(params['edge'])
                    if method == 'angle' and params['edge']['edge']['dir'] not in ('X','Y'):
                        reject('Angled construction planes require an axial edge on a +Z face')
                elif method == 'midplane':
                    for f in params['faces']:
                        face(f)
                else:
                    face(params['face']); plane(params['reference'])
                result = dict(type='ConstructionPlane', params=params)
            elif action == 'joint':
                if (set(params)-{'type','a','b','axis','offset_z','angle','slide_axis','normal','pitch_axis','yaw_axis','rotation_limits','slide_limits'}
                        or params.get('type') not in ('rigid','revolute','slider','cylindrical','pin_slot','planar','ball') or params.get('axis') not in ('X','Y','Z')):
                    reject('Joint motion or axis is not implemented')
                for side in ('a','b'):
                    if set(params[side]) != {'component','at'}:
                        reject('Joint anchors require component and world coordinates')
                for key in ('rotation_limits','slide_limits'):
                    if key in params and set(params[key])-{'min','max','rest','min_enabled','max_enabled','rest_enabled'}:
                        reject('Joint limit settings are not implemented')
                result = dict(type='Joint',params=params)
            elif action == 'assembly_constraint_feature':
                # Only the verified F47 component geometry and row sequence are mapped.
                if params not in F47_PARAMS:
                    reject('Unsupported assembly Constraint settings')
                result = dict(type='AssemblyConstraintFeature', params=params)
            elif action == 'drive_joint':
                if (set(params)-{'distance','angle','capture_position'} or params.get('capture_position',False)
                        or ('distance' in params) == ('angle' in params)):
                    reject('Joint drive requires one angle/distance without captured position')
                if not any(f['type'] == 'Joint' for f in features):
                    reject('Joint drive requires a preceding joint')
                result = dict(type='DriveJoint',params=params)
            elif action == 'joint_origin':
                if set(params)-{'at','angle','offset_z','point_ref'}:
                    reject('Joint-origin between-face or custom orientation semantics are not implemented')
                result = dict(type='JointOrigin',params=params)
            elif action == 'remove_body':
                if (set(params) != {'body'} or type(params['body']) is not int or params['body'] < 0):
                    reject('Remove body requires a nonnegative body index')
                result = dict(type='RemoveBody', **params)
            elif action == 'move_body':
                if type(params.get('body')) is not int or params['body'] < 0:
                    reject('Body move requires a nonnegative body index')
                def vector(value):
                    return isinstance(value, list) and len(value) == 3 and all(type(v) in (int, float) and math.isfinite(v) for v in value)
                if set(params) == {'body', 'translation'}:
                    if not vector(params['translation']):
                        reject('Body move requires XYZ translation')
                elif set(params) == {'body', 'rotation'}:
                    r = params['rotation']
                    if (not isinstance(r, dict) or set(r) != {'angle', 'axis', 'origin'} or
                            type(r['angle']) not in (int, float) or not math.isfinite(r['angle']) or
                            not vector(r['axis']) or not any(r['axis']) or not vector(r['origin'])):
                        reject('Body rotation requires angle, nonzero axis and origin')
                else:
                    reject('Body move requires translation or rotation')
                result = dict(type='MoveBody', **params)
            elif action in ('primitive', 'align', 'base_feature', 'external_design', 'copy_component', 'combine', 'emboss'):
                reasons = {
                    'primitive': 'Fusion has no public primitive feature createInput/add API; TemporaryBRepManager.createBox/createCylinderOrCone creates transient geometry without primitive timeline history',
                    'align': 'Fusion has no public AlignFeatures.createInput/add API; MoveFeatures would record Move rather than Align history',
                    'base_feature': 'BaseFeatures.add is available, but the nested native primitive has no public primitive feature createInput/add API',
                    'external_design': 'Occurrences.addByInsert requires a cloud DataFile; this local builder does not upload or save the separate source design',
                    'copy_component': 'Occurrences.addNewComponentCopy is available, but cross-component body references in the nested recipe are not resolved by this builder',
                    'combine': 'CombineFeatures.createInput is available, but this builder does not resolve the named target and tool bodies across component contexts',
                    'emboss': 'EmbossFeatures.createInput is available, but its depth/effect input contract has not been verified against public API documentation; we cannot substitute an extrude for native Emboss history',
                }
                reject(reasons[action])
            elif action == 'parameter' and set(params) == {'name','value','units'}:
                result = dict(type='Parameter', params=params)
            elif action == 'mirror':
                if set(params) != {'features', 'plane'} or not params['features'] or any(
                        not isinstance(n, str) or n not in names for n in params['features']):
                    reject('Mirror needs earlier named features and a mirror plane')
                result = dict(type='Mirror', features=params['features'], plane=plane(params['plane']))
            elif action == 'sketch3d':
                if set(params) - {'name', 'entities', 'dims'} or not params.get('name'):
                    reject('3D sketch settings are not implemented')
                lines = params['entities']
                if not lines or any(e.get('type') != 'line' or set(e) - {'type', 'a', 'b'} or len(e['a']) != 3
                                    or len(e['b']) != 3 for e in lines):
                    reject('Only 3D sketch polylines of lines with XYZ ends are implemented')
                if any(lines[i]['b'] != lines[i+1]['a'] for i in range(len(lines)-1)):
                    reject('A 3D sketch polyline must be one connected chain')
                result = dict(type='Sketch3D', entities=lines, name=params['name'])
                names.add(params['name'])
            elif action == 'work_plane':
                if set(params) != {'plane', 'offset'} or params['plane'] not in ('XY', 'XZ', 'YZ'):
                    reject('A work plane is an offset from a base plane')
                result = dict(type='ConstructionPlane', params=dict(method='offset', base=params['plane'],
                                                                    offset=params['offset']))
            elif action == 'split':
                method = params.get('method')
                tool = params.get('tool')
                if method not in ('solid', 'face', 'trim'):
                    reject('Fusion splits a body or faces with a plane or a surface body')
                if isinstance(tool, str):
                    # A surface made earlier in the recipe (an extrude marked surface) is the tool.
                    if tool not in names:
                        reject('A split tool by name must be an earlier surface, and splits a body, not faces')
                else:
                    plane(tool)
                allowed_keys = {'method', 'tool', 'faces'} | ({'remove'} if method == 'trim' else set())
                if (set(params) - allowed_keys or ((method == 'face') != ('faces' in params))
                        or (method == 'trim' and params.get('remove') not in ('+X', '-X'))):
                    reject('Split settings are not implemented')
                for selected in params.get('faces', []):
                    face(selected)
                result = dict(type='Split', method=method, tool=tool if isinstance(tool, str) else plane(tool),
                              faces=params.get('faces', []), remove=params.get('remove'))
            elif action == 'coil':
                coil = dict(params)
                if op.get('app') == 'fusion' and 'section' in coil:
                    # F13 supplies its section directly rather than in a preceding sketch.
                    # Reuse the shared helix-wire sweep, including its handedness read-back.
                    fields = {'plane', 'center', 'axis', 'diameter', 'pitch', 'revolutions', 'angle',
                              'section', 'section_size', 'section_position', 'hand', 'rotation'}
                    if (set(coil) != fields or coil['plane'] != 'XY' or coil['center'] != [0, 0, 0]
                            or coil['axis'] != 'Z' or coil['angle'] != 0 or coil['section'] != 'circular'
                            or coil['section_position'] != 'on_center' or type(coil['rotation']) is not bool
                            or coil['hand'] != ('left' if coil['rotation'] else 'right')):
                        reject('Fusion coil requires a centered XY circular section with consistent hand and rotation')
                    for key in ('diameter', 'section_size', 'pitch', 'revolutions'):
                        number(coil[key], 'coil ' + key)
                    if coil['section_size'] >= min(coil['diameter'], coil['pitch']):
                        reject('Fusion coil section must be smaller than its diameter and pitch')
                    features.append(dict(type='Sketch', plane='XZ', entities=[dict(
                        type='circle', c=[coil['diameter']/2, 0, 0], r=coil['section_size']/2)]))
                    coil = dict(axis='Z', direction='+', pitch=coil['pitch'], revolutions=coil['revolutions'],
                                taper=0, size_type='pitch_revolution', ends='default',
                                rotation='opposite_default' if coil['rotation'] else 'default')
                if (set(coil) - {'axis', 'direction', 'pitch', 'revolutions', 'taper', 'size_type', 'rotation',
                                 'ends', 'height'}
                        or coil.get('direction') not in ('+', '-') or coil.get('taper') != 0
                        or coil.get('ends') != 'default' or coil.get('rotation') not in ('default', 'opposite_default')):
                    reject('Coil settings are not implemented')
                if coil.get('size_type') == 'spiral':
                    reject(COMMON['X10f'])
                if coil.get('size_type') not in ('pitch_revolution', 'revolution_height', 'pitch_height'):
                    reject('Coil size type is not implemented')
                need = {'pitch_revolution': {'pitch', 'revolutions'}, 'revolution_height': {'revolutions', 'height'},
                        'pitch_height': {'pitch', 'height'}}[coil['size_type']]
                if not need <= set(coil) or any(not isinstance(coil[k], (int, float)) or coil[k] <= 0 for k in need):
                    reject('Coil size needs positive numbers for ' + ', '.join(sorted(need)))
                axis(coil.get('axis'))
                if not isinstance(coil['axis'], str):
                    line = coil['axis']['line']
                    if len(line) != 2 or any(len(point) != 3 for point in line) or line[0] == line[1]:
                        reject('A coil axis line needs two different XYZ ends')
                result = dict(type='Coil', params=coil)
            elif action == 'interpolation_spline_sketch':
                if (set(params) != {'plane', 'points', 'closed', 'dims'} or not params['dims']
                        or any(len(point) != 3 for point in params['points']) or len(params['points']) < 3):
                    reject('A dimensioned fit-point spline needs a plane and XYZ points')
                support = plane(params['plane'])
                last_support = support
                result = dict(type='Sketch', plane=support,
                              entities=[dict(type='spline', points=params['points'], closed=bool(params['closed']))])
            elif action == 'body_attribute':
                if set(params) != {'kind', 'value'}:
                    reject('Body attribute needs kind and value')
                attribute, value = params['kind'], params['value']
                if attribute == 'appearance' and value in APPEARANCES:
                    result = dict(type='Appearance', target='part', appearance=APPEARANCES[value])
                elif attribute == 'material' and value == 'Steel':
                    result = dict(type='BodyMaterial', material=value)
                elif attribute == 'name' and isinstance(value, str) and value.strip():
                    result = dict(type='BodyName', value=value)
                else:
                    reject('Unsupported body attribute or value')
            elif action == 'appearance':
                color = params.get('color')
                target = params.get('target')
                if target == 'body':
                    target = 'part'
                if set(params) != {'target', 'color'} or color not in APPEARANCES:
                    reject('Appearance needs a target and a color with a known Fusion library appearance')
                if isinstance(target, dict) and set(target) == {'component'} and isinstance(target['component'], str):
                    pass
                elif target != 'part':
                    face(target)
                result = dict(type='Appearance', target=target, appearance=APPEARANCES[color])
            elif action in ('cam_setup', 'cam_tool_library', 'cam_operation', 'cam_nc_program'):
                result = cam_feature(action, params, features, face, edge)
            else:
                reject('Native Fusion ' + str(action) + ' feature/history semantics are not implemented')
        if op.get('name'):
            result['name'] = op['name']
            names.add(op['name'])
        if op.get('suppressed_in_tree'):
            if kind != 'fillet':
                reject('Suppression is implemented only for fillets')
            result['suppressed_in_tree'] = True
        features.append(result)
    if not features:
        reject('Recipe has no implemented operations')
    return {'features': [f for f in features if not f['type'].startswith('Cam') and f['type'] != 'SheetDxf'],
            'cam': [f for f in features if f['type'].startswith('Cam')],
            'dxf': any(f['type'] == 'SheetDxf' for f in features)}


def clean_step(path):
    # STEP exporter can insert the current account and workstation in FILE_NAME.
    text = path.read_text(encoding='utf-8')
    bare = re.sub(r"[^A-Za-z0-9._ -]", '_', path.name)    # the exporter writes the full output path here; keep only the file name
    span = privacy_step_entity(text, 'FILE_NAME')
    if not span:
        raise RuntimeError('STEP FILE_NAME header missing; privacy cleanup failed')
    text = text[:span[0]] + "FILE_NAME('%s','',('Fixture Builder'),('Fixture Builder'),'','','');" % bare + text[span[1]:]
    path.write_text(text, encoding='utf-8')


def new_output_folder(parent, base):
    # mkdir is atomic: the first name that does not exist yet is ours; nothing existing is touched.
    parent.mkdir(parents=True, exist_ok=True)
    for number in range(1, 100000):
        folder = parent / (base if number == 1 else base + '-' + str(number))
        try:
            folder.mkdir()
        except FileExistsError:
            continue
        return folder
    raise RuntimeError('No free output folder name under the output parent')


def recipes_txt_ids(script_file):
    # recipes.txt beside the script: the recipe ids to build, or None when there is no such file.
    if not script_file:
        return None
    path = Path(script_file).resolve().parent / 'recipes.txt'
    if not path.is_file():
        return None
    text = '\n'.join(line.split('#', 1)[0] for line in path.read_text(encoding='utf-8-sig').splitlines())
    ids = [part for part in re.split(r'[\s,;]+', text) if part]
    known = {r['id'].lower(): r['id'] for r in RECIPES}
    unknown = [part for part in ids if part.lower() not in known]
    if unknown:
        raise RuntimeError('recipes.txt names recipes this builder does not have: ' + ', '.join(unknown[:10])
                           + '. Fix or delete recipes.txt.')
    return [known[part.lower()] for part in ids] or None


def finish_message(results, zip_path):
    """The outcome and the next step, in plain words (shown to the person, logged by app.log)."""
    count = lambda status: sum(1 for r in results if r['status'] == status)
    total = len(results)
    shown, home = str(zip_path), str(Path.home())
    if shown.startswith(home + os.sep):
        shown = '~' + shown[len(home):]  # home-relative: the box never shows the account's folder name
    return ('%d recipe%s: %d built, %d failed, %d not scripted (details in FixtureBuilder.log).\n'
            'Next: send this zip to Dutchy in a Discord direct message:\n%s'
            % (total, '' if total == 1 else 's', count('ok'), count('failed'), count('not_scripted'), shown))


def unattended():
    """No person is watching: FIXTURE_UNATTENDED=1, or a queue job (only the add-in's Run sets SHOW_RESULT_DIALOG)."""
    return os.environ.get('FIXTURE_UNATTENDED', '').strip() == '1' or not globals().get('SHOW_RESULT_DIALOG')


def clear_description(obj):
    """Blank a component's description. Fusion refuses ("Description cannot be changed while offline") when it has no
    connection to the data service; the build then goes on and the note says so (a new local design has no description to blank).
    Any other failure is still an error. Returns a note or ''."""
    try:
        obj.description = ''
    except Exception as exc:
        if 'cannot be changed while offline' not in str(exc).lower():
            raise
        return 'description not cleared: Fusion is offline'
    return ''


def settle(adsk):
    """Keep Fusion's event loop running for a moment (a plain sleep is not enough: the asset load needs the events).
    The real adsk module has no SETTLE_SECONDS; the offline mock sets it to 0."""
    end = time.time() + getattr(adsk, 'SETTLE_SECONDS', 3)
    adsk.doEvents()
    while time.time() < end:
        adsk.doEvents()
        time.sleep(0.05)


def stop_once(app, exc):
    """Show one clear box (when a person is watching), then stop. The run never goes on to fail every recipe the same way."""
    if not unattended():
        try:
            app.userInterface.messageBox(str(exc))
        except Exception:
            pass
    raise exc


def preflight_checks(app, recipes):
    """What every recipe needs, checked once before recipe 1. A new Fusion design needs no template file (the add-in asks Fusion
    for an empty design), so there is no template to look for. Manufacture recipes need the Manufacture workspace."""
    def manufacture():
        if not any(r['id'].startswith('M') and r.get('scripted', True) for r in recipes):
            return ''
        try:
            found = app.userInterface.workspaces.itemById('CAMEnvironment')
        except Exception:
            found = None
        if found is None:
            return ('The Manufacture workspace is not available in this Fusion, and the M recipes need it. In the workspace '
                    'menu at the top left of Fusion, check that Manufacture is listed; if it is not, this Fusion has no '
                    'Manufacture access (it comes with a Fusion subscription or trial). Nothing was started. To build the '
                    'other recipes, list their ids in recipes.txt and run again.')
        return ''
    return [manufacture]


def run_main(app, adsk):
    wanted = globals().get('RECIPE_FILTER')
    if not wanted:
        wanted = recipes_txt_ids(globals().get('__file__'))
    recipes = [r for r in RECIPES if r['id'] in set(wanted)] if wanted else RECIPES
    if wanted and not recipes:
        raise RuntimeError('RECIPE_FILTER matches no recipe id in this job')
    try:
        request = ho_part_request(globals().get('__file__'), injected=globals().get('PART'), constant=RUN_PART)
        recipes, part_no, part_count = ho_select_part(recipes, request, ho_part_size(injected=globals().get('PART_SIZE')),
                                                      lambda r: r.get('scripted', True))
        ho_preflight(preflight_checks(app, recipes))
    except PreflightStop as exc:
        stop_once(app, exc)
    # app.version is the public Fusion build string (e.g. 2.0.20460).
    raw_version = str(app.version)
    version = re.sub(r'[^A-Za-z0-9._-]', '_', raw_version)
    build_number = version.split('.')[-1]
    folder_name = 'Fusion-' + version + '-' + build_number
    ident = privacy_identity()
    safe_default = privacy_default_parent(ident, Path.home() / 'FixtureBuilder' / 'out')
    parent = Path(globals().get('FIXTURE_OUTPUT') or safe_default)
    # A queue job on our own test machine may name exactly one output folder whose path has a user name, by setting
    # FIXTURE_OUTPUT_EXACT_OK to the same string as FIXTURE_OUTPUT. Only that folder; the check of every written file for the
    # user folder path still runs, so nothing that carries it is kept. Volunteers' runs never set it.
    exact_ok = globals().get('FIXTURE_OUTPUT_EXACT_OK')
    try:
        if not (exact_ok and globals().get('FIXTURE_OUTPUT') and str(exact_ok) == str(globals().get('FIXTURE_OUTPUT'))):
            privacy_check_output(parent, ident, safe_default)
    except RuntimeError as exc:
        if not unattended():
            try:
                app.userInterface.messageBox(str(exc))
            except Exception:
                pass
        raise
    try:
        parent.mkdir(parents=True, exist_ok=True)
        out = new_output_folder(parent, SCRIPT_NAME + '-Fusion-' + BUILDER_VERSION + ho_part_suffix(part_no, part_count))
    except OSError as exc:
        raise RuntimeError('Could not create the output folder (%s). Nothing was started. Unset FIXTURE_OUTPUT to use the safe '
                           'default, %s.' % (exc.strerror or exc.__class__.__name__, safe_default))
    try:
        ho_preflight([lambda: ho_output_probe(out, 'Unset FIXTURE_OUTPUT to use the safe default, %s.' % safe_default)])
    except PreflightStop as exc:
        stop_once(app, exc)
    results = []
    (out / 'results.json').write_text('[]\n', encoding='utf-8')
    log_path = out / 'run.log'
    log_path.write_text(str(out) + '\n', encoding='utf-8')  # first line: the full output folder; stays on this computer
    PRIVACY_RUN.update(out=out, results=results, ident=ident, finished=False)
    # FixtureBuilder.log goes in the zip: the portal reads the builder version from its builder= lines.
    # It never holds a path or a name (run.log does, so run.log is not zipped).
    public_log = out / 'FixtureBuilder.log'
    def public_line(recipe_id, text):
        with public_log.open('a', encoding='utf-8') as handle:
            handle.write(time.strftime('%Y-%m-%d %H:%M:%S') + ' builder=' + BUILDER_VERSION + ' recipe=' + recipe_id
                         + ' step=' + text + '\n')
    public_line('setup', 'Fixture Builder ' + BUILDER_VERSION + ' Fusion ' + version + ' build ' + build_number
                + (' recipes ' + ','.join(r['id'] for r in recipes) if wanted else ' all recipes')
                + (' ' + ho_part_label(part_no, part_count) if part_no else ''))
    for recipe in recipes:
        started = time.monotonic()
        budget_start()
        row = dict(id=recipe['id'], status='failed', error='', files=[], app='Fusion', builder=BUILDER_VERSION,
                   version=version, build=build_number, seconds=0, output_folder=out.name)
        doc = None
        try:
            if not recipe.get('scripted', True):
                raise NotScripted(recipe.get('why_not') or 'Marked not scripted by recipe spec')
            translated = translate(recipe['ops'])
            budget_step('translate')
            doc = app.documents.add(adsk.core.DocumentTypes.FusionDesignDocumentType)
            budget_step('new design')
            design = adsk.fusion.Design.cast(doc.products.itemByProductType('DesignProductType'))
            geometry = build(design, translated, adsk)
            if recipe.get('readback'):
                expected = recipe['readback']
                if abs(geometry['volume'] - expected['volume']) > 0.01:
                    raise RuntimeError('Expected volume read-back failed')
                if any(abs(a-b) > 0.01 for actual, wanted in zip(geometry['bbox'], expected['bbox'])
                       for a, b in zip(actual, wanted)):
                    raise RuntimeError('Expected bounding box read-back failed')
                if design.rootComponent.bRepBodies.count != expected.get('solids', 1):
                    raise RuntimeError('Expected body count read-back failed')
                for body, wanted in zip(design.rootComponent.bRepBodies, expected.get('bodies', [])):
                    if abs(body.volume*1000-wanted['volume']) > 0.01:
                        raise RuntimeError('Body volume read-back failed')
                    box = body.boundingBox
                    if any(abs(getattr(point,k)*10-value) > 0.01
                           for point, corner in zip((box.minPoint,box.maxPoint), wanted['bbox'])
                           for k,value in zip('xyz',corner)):
                        raise RuntimeError('Body bounding box read-back failed')
            budget_step('after the features')
            row['observations'] = list(recipe.get('notes', [])) + [f['observations'] for f in geometry['features'] if f['observations']]
            extra = []
            if translated['cam']:
                notes, extra = build_cam(doc, design, translated['cam'], geometry['selectors'], adsk, out, recipe['id'])
                row['observations'] += notes
            budget_step('after manufacture')
            try:
                design.rootComponent.name = recipe['id']
            except Exception:
                # Fusion refuses to rename the root component of some new designs
                # ("root component name cannot be changed"); the bodies still carry the id.
                pass
            # Unsaved LOCAL designs have no DataFile author/owner properties to blank.
            # Remove editable descriptions; do not access currentUser or the data service.
            note = clear_description(design.rootComponent)
            if note:
                row['observations'].append(note)
            for body in design.rootComponent.bRepBodies:
                if not any(f['type'] == 'BodyName' for f in translated['features']):
                    body.name = recipe['id']
            budget_step('before export')
            # Let Fusion finish loading the design's default material asset before it is written out. Exported right after
            # the design is made, the asset copy in the archive can carry the Fusion account's user id (about a third of
            # quick exports on the test machine; none in 92 exports that waited 1 to 3 s first).
            settle(adsk)
            manager = design.exportManager
            native = recipe['id'] + '.f3d'
            step = recipe['id'] + '.step'
            if not manager.execute(manager.createFusionArchiveExportOptions(str(out / native))):
                raise RuntimeError('Archive export failed')
            budget_step('after the .f3d export')
            if not manager.execute(manager.createSTEPExportOptions(str(out / step))):
                raise RuntimeError('STEP export failed')
            clean_step(out / step)
            budget_step('after the STEP export')
            if translated['dxf']:
                flat = design.rootComponent.flatPattern
                if flat is None:
                    raise RuntimeError('The flat pattern to export was not made')
                dxf = recipe['id'] + '.dxf'
                if not manager.execute(manager.createDXFFlatPatternExportOptions(str(out / dxf), flat)):
                    raise RuntimeError('DXF export failed')
                extra.append(dxf)
            row.update(status='ok', files=[native, step] + extra)
        except NotScripted as exc:
            row.update(status='not_scripted', error=str(exc))
        except BudgetExceeded as exc:
            budget_row(row, exc)
        except Exception as exc:
            row['error'] = str(exc)
        finally:
            budget_stop()
            if doc:
                try:
                    if not doc.close(False):
                        raise RuntimeError('Document close failed')
                except Exception as exc:
                    row.update(status='failed', error=str(exc), files=[])
            if row['status'] != 'ok':
                for suffix in ('.f3d', '.step', '.tools', '.dxf'):
                    (out / (recipe['id'] + suffix)).unlink(missing_ok=True)
            # Error strings can contain account names or absolute paths. Preserve the
            # exact SDK message only if it contains no local path/account identifiers.
            if row['error']:
                row['error'] = row['error'].replace(str(Path.home()), '<home>')
                row['error'] = row['error'].replace(str(parent), '<output>')
                row['error'] = re.sub(r"(?<![A-Za-z0-9])(?:[A-Za-z]:[\\/]|/)[^\s'\"<>]+",
                                      '<path>', row['error'])
            row['seconds'] = round(time.monotonic() - started, 3)
            ho_stamp_row(row, part_no, part_count)
            results.append(row)
            (out / 'results.json').write_text(json.dumps(results, indent=2) + '\n', encoding='utf-8')
            with log_path.open('a', encoding='utf-8') as log:
                log.write(row['id'] + ' ' + row['status'] + (': ' + row['error'] if row['error'] else '') + '\n')
            public_line(row['id'], row['status'] + (' ' + row['error'] if row['error'] else ''))
    privacy_finish(out, results, ident)
    for row in results:
        if row.get('error') == PRIVACY_REASON:
            public_line(row['id'], 'failed ' + PRIVACY_REASON)
            with log_path.open('a', encoding='utf-8') as log:
                log.write(row['id'] + ' failed: ' + PRIVACY_REASON + '\n')
    members = [p for p in sorted(out.iterdir()) if p.name != 'run.log']
    zip_path = out / (folder_name + ho_part_suffix(part_no, part_count) + '.zip')
    ho_write_zip(zip_path, members, folder_name)
    with log_path.open('a', encoding='utf-8') as log:
        log.write('Fixture Builder output folder: ' + str(out) + '\nZip to send: ' + str(zip_path) + '\n')
    if unattended():
        # A queue job or FIXTURE_UNATTENDED=1: nobody is watching, so the zip stays in the run folder, nothing is shown.
        message = finish_message(results, zip_path)
        try:
            app.log(message)
        except Exception:
            pass
        return results
    # A person is watching: copy only the checked zip to the Desktop as the system resolves it, show it, then the box.
    attach, note = ho_hand_off(zip_path)
    message = ho_finish_message(results, attach, part_no, part_count, note, 'FixtureBuilder.log')
    try:
        # Fusion's own text log keeps the file name only; the Desktop path (it has the account's folder name) is for the box
        app.log(ho_finish_message(results, attach.name, part_no, part_count, note, 'FixtureBuilder.log'))
    except Exception:
        pass
    try:
        app.userInterface.messageBox(message)
    except Exception:
        pass
    return results


def main(app, adsk):
    return privacy_guard(run_main, app, adsk)
'''
