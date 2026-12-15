"""NX Open Python journal. Each design is either built from NX Open calls the journal makes, or declined with a reason.

The classifier below and the runtime handlers in nx_runtime.py must agree: a design is scripted only when every operation
and every key of it is one the runtime acts on. Nothing is approximated (no cut-extrude standing in for a Hole)."""
import json
from pathlib import Path
try:
    from . import core, version_guard
except ImportError:
    import core, version_guard
BUILDER_VERSION = '2026.12.15.3'
LAST_PUBLISHED = '2026.11.28.1'
SUPPORTED_OPS = ('sketch', 'extrude', 'revolve', 'fillet', 'chamfer', 'shell', 'sweep', 'loft', 'hole', 'assembly')

OPS_NOT_EXPRESSIBLE = {
    'pattern_rect': 'Feature patterns need NXOpen.Features.PatternFeatureBuilder; its member names are not confirmed in public NX Open documentation.',
    'pattern_circ': 'Feature patterns need NXOpen.Features.PatternFeatureBuilder; its member names are not confirmed in public NX Open documentation.',
    'fillet_variable': 'NXOpen.Features.EdgeBlendBuilder.AddChainset is confirmed for constant radii only; variable-radius point member signatures are unconfirmed offline.',
    'thread': 'Thread features need NXOpen.Features.ThreadBuilder; its member names are not confirmed in public NX Open documentation.',
    'drawing': 'Drawings need the NX Drafting application builders; not covered by this journal.',
}
APP_SPECIFIC = {
    'mirror': 'Mirror feature builder members are not confirmed in public NX Open documentation.',
    'parameter': 'A user parameter that drives a sketch dimension needs sketch dimension builders, not confirmed in public NX Open documentation; the journal makes fixed sketches only.',
    'sketch3d': '3D sketches (curve-based paths in space) are not covered by this journal.',
    'model_state': 'Model states (suppressing a feature in a named state) need member names not confirmed in public NX Open documentation.',
    'view_representation': 'View representations (per-view component visibility) are not covered by this journal.',
    'appearance': 'Part and face colour overrides are display modifications (NXOpen.DisplayModification), whose use here is not confirmed in public NX Open documentation.',
}
ASSEMBLY_NOT_EXPRESSIBLE = {
    'constraint': 'Constraint limits, point mates and datum axis/plane constraints are not covered by the NX positioning journal.',
    'pattern': 'Component patterns need the component pattern builders, not confirmed in public NX Open documentation.',
    'mirror': 'Mirror assemblies need the mirror assembly wizard builders, not confirmed in public NX Open documentation.',
    'joint': 'Joints and motion need the Motion application, not covered by this journal.',
    'component': 'Grounding, visibility and suppression changes after placement need member names not confirmed in public NX Open documentation.',
    'other': 'Mirrored part files, breaking an external link and editing a source part are not covered by this journal.',
}


# Factory names supplied by the public SheetmetalManager API. A factory alone
# does not establish the feature's section, selection or measurement contract.
SHEETMETAL_FACTORIES = {
    'base_flange': 'CreateTabFeatureBuilder',
    'flange': 'CreateFlangeBuilder',
    'contour_flange': 'CreateContourFlangeBuilder',
    'hem': 'CreateHemFlangeBuilder',
    'bend': 'CreateBendBuilder',
    'flat_pattern': 'CreateFlatPatternBuilder',
}


def sheetmetal_reason(op):
    action = op.get('action', '')
    factory = SHEETMETAL_FACTORIES.get(action)
    if not factory:
        return 'Sheet metal action %s: no confirmed NXOpen.Features.SheetMetal builder mapping.' % action
    missing = {
        'base_flange': 'profile section, thickness direction and PartSheetmetal preference setters (thickness, bend radius, K-factor, corner relief and gap)',
        'flange': 'edge selection, height datum, bend position, direction and relief setters',
        'contour_flange': 'profile section, thickness direction and bend setters',
        'hem': 'edge selection, hem type, direction, gap and length setters',
        'bend': 'bend selection, direction and angle setters',
        'flat_pattern': 'stationary face selection and folded save-state control',
    }[action]
    return ('NXOpen.Features.SheetMetal via workPart.Features.SheetmetalManager.%s: '
            'unconfirmed public API contract for %s.' % (factory, missing))


def check_version_date(version=None, today=None):
    return version_guard.check_version_date(version or BUILDER_VERSION, LAST_PUBLISHED, today)


def _plane_ok(plane):
    if isinstance(plane, str):
        return plane in ('XY', 'XZ', 'YZ')
    return isinstance(plane, dict) and (plane.get('base') in ('XY', 'XZ', 'YZ') and 'offset' in plane
                                        or plane.get('normal') in ('X', 'Y', 'Z') and 'origin' in plane)


def core_normal(plane):
    if isinstance(plane, str):
        return {'XY': 'Z', 'XZ': 'Y', 'YZ': 'X'}[plane]
    return {'XY': 'Z', 'XZ': 'Y', 'YZ': 'X'}[plane['base']] if 'base' in plane else plane['normal']


def _op_reason(op, ctx):
    kind = op['type']
    if kind == 'sheetmetal':
        return sheetmetal_reason(op)
    if op.get('suppressed_in_tree') and kind not in ('fillet', 'chamfer'):
        return core.SUPPRESSED_REASON
    if kind in OPS_NOT_EXPRESSIBLE:
        return OPS_NOT_EXPRESSIBLE[kind]
    if kind == 'app_specific' and op.get('op') == 'parameter':
        params = op['params']
        if params.get('units') != 'mm' or not params.get('name', '').isidentifier() or not isinstance(params.get('value'), (int, float)):
            return APP_SPECIFIC['parameter']
        ctx.setdefault('parameters', set()).add(params['name'])
        return ''
    if kind == 'app_specific' and op.get('op') == 'appearance':
        params = op['params']
        if params.get('color') not in ('red', 'blue') or not (params.get('target') == 'part' or isinstance(params.get('target'), dict) and 'face' in params['target']):
            return APP_SPECIFIC['appearance']
        return ''
    if kind == 'app_specific' and op.get('op') == 'sketch3d':
        entities = op['params'].get('entities', [])
        if entities and all(e['type'] == 'line' and not e.get('construction') for e in entities):
            return ''
        return APP_SPECIFIC['sketch3d']
    if kind == 'app_specific':
        return APP_SPECIFIC.get(op.get('op'), 'This app-specific step is not covered by the NX journal.')
    if kind == 'sketch':
        if 'on_face' in op or not _plane_ok(op.get('plane')):
            return 'Sketches on a model face need face selection; only datum planes are made.'
        if any(e['type'] not in ('rect_center', 'rect_2pt', 'circle', 'line', 'arc') or e.get('construction') for e in op['entities']):
            return 'Sketch entity type not made by the journal.'
        if 'width_expression' in op and (op['width_expression'] not in ctx.get('parameters', set()) or op['plane'] != 'XY' or len(op['entities']) != 1 or op['entities'][0]['type'] != 'rect_center'):
            return 'Expression-driven sketch dimensions are not made (sketches are fixed).'
        plane = op['plane']
        ctx['normal'] = (core_normal(plane))
    elif kind == 'extrude':
        if ctx.get('normal') != 'Z' or op['op'] not in ('new', 'cut') or op['extent'] != 'distance' or op.get('direction') not in ('+', '-') \
                or ('distance_expression' in op and op['distance_expression'] not in {name + '/2' for name in ctx.get('parameters', set())}) or op.get('axis'):
            return 'Only new or cut distance extrudes along the Z sketch normal are made.'
    elif kind == 'revolve':
        if op['op'] not in ('new', 'cut') or op['axis'] != 'Z':
            return 'Only new or cut revolves about the world Z axis are made.'
    elif kind == 'fillet':
        if 'groups' in op or any(set(e) != {'edge'} for e in op['edges']):
            return 'Only one constant radius over straight selected edges is made.'
    elif kind == 'chamfer':
        if op['mode'] == 'two_distances':
            return 'Two-distance chamfer unavailable: unconfirmed NXOpen.Features.ChamferBuilder.ChamferOption.AsymmetricOffsets.'
        if op['mode'] not in ('distance', 'two_distances') or op.get('flip') or 'edges' in op:
            return ('Flipped, edge-set and distance-and-angle chamfers need chamfer builder members (flip, reference face) '
                    'not confirmed in public NX Open documentation.')
    elif kind == 'shell':
        if op.get('direction') != 'inside':
            return 'Only an inward shell is made.'
    elif kind == 'assembly':
        return _assembly_reason(op)
    return ''


def _assembly_reason(op):
    keys = set(op) - {'type'}
    if 'part_file' in keys and op['part_file'].get('mirror'):
        return 'NXOpen.Features.FeatureCollection.CreateMirrorBodyBuilder: plane, body selection and linked part setup signatures are unconfirmed offline.'
    if 'break_link' in keys:
        return 'NXOpen.Features.ExtractFaceBuilder.Associative: linked body creation and extract feature selection are unconfirmed offline.'
    if 'source_edit' in keys or 'part_file' in keys or 'step_check' in keys:
        return 'NXOpen.Features.FeatureCollection.CreateExtrudeBuilder: reopening and updating the source feature in an assembly are not implemented.'
    if 'insert' in keys:
        ins = op['insert']
        at = ins.get('at')
        if not ((isinstance(at, str) and at in ('off_to_side_default', 'default')) or (isinstance(at, list) and len(at) == 3)):
            return ASSEMBLY_NOT_EXPRESSIBLE['other']
        if set(ins) - {'recipe', 'at', 'name', 'grounded', 'rotate', 'R_scored'}:
            return ASSEMBLY_NOT_EXPRESSIBLE['other']
        return ''
    if 'subassembly' in keys:
        for inner in op['subassembly']['ops']:
            why = _assembly_reason(inner) if inner['type'] == 'assembly' else ASSEMBLY_NOT_EXPRESSIBLE['other']
            if why:
                return why
        return ''
    if 'constraint' in keys:
        c = op['constraint']
        if c['type'] in ('mate', 'flush', 'angle', 'insert', 'tangent', 'concentric', 'distance', 'parallel', 'perpendicular', 'fix') and not ('limit' in c or 'cone_limit' in c):
            return ''
        return ASSEMBLY_NOT_EXPRESSIBLE['constraint']
    for key in ('pattern', 'mirror', 'joint'):
        if key in keys:
            return ASSEMBLY_NOT_EXPRESSIBLE[key]
    if 'component' in keys and keys == {'component', 'visible'} and isinstance(op['visible'], bool):
        return ''
    if 'component' in keys:
        return ASSEMBLY_NOT_EXPRESSIBLE['component']
    return ASSEMBLY_NOT_EXPRESSIBLE['other']


def reason(design):
    """'' when the journal builds this design, else the one-line reason it declines."""
    ctx, found = {}, []
    for op in design['ops']:
        why = _op_reason(op, ctx)
        if why:
            found.append(why)
    if not design['ops']:
        return 'No operations.'
    # The most specific blocker first: a constraint is what stops A05 and A06, not their default placement.
    for key in ('constraint', 'pattern', 'mirror', 'joint', 'component'):
        if ASSEMBLY_NOT_EXPRESSIBLE[key] in found:
            return ASSEMBLY_NOT_EXPRESSIBLE[key]
    return found[0] if found else ''


def designs(spec):
    rows = []
    for d in core.iter_recipes(spec):
        row = dict(id=d['id'], ops=d['ops'], expect=d['expect'])
        why = reason(d)
        if why:
            row['not_scripted'] = why
        rows.append(row)
    return rows


def design_ids(spec):
    return [r['id'] for r in designs(spec)]


def emit(spec):
    check_version_date()
    root = Path(__file__).parent
    head = ('# Generated by emit_nx.py; edit the generator.\n'
            'import os, re, sys, json, time, shutil, zipfile, struct, math\nfrom pathlib import Path\n'
            'BUILDER_VERSION = %r\nDESIGNS = json.loads(%r)\n' %
            (BUILDER_VERSION, json.dumps(designs(spec))))
    return {'builders/dist/nx/FixtureBuilderNX.py': head + (root/'privacy_runtime.py').read_text() + '\n' + (root/'handoff_runtime.py').read_text() + '\n' + (root/'nx_runtime.py').read_text()}
