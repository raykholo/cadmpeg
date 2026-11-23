"""Alibre Design Fixture Builder: a PowerShell script that drives Alibre's own API engine in its own process."""
import json
from pathlib import Path
try:
    from .core import iter_recipes
except ImportError:
    from core import iter_recipes
try:
    from . import version_guard
except ImportError:
    import version_guard

# Builder version YYYY.MM.DD.N (builders/gen/version_guard.py, shared by every builder). It is part of every run
# folder name. When a version is published, set LAST_PUBLISHED to it.
BUILDER_VERSION = '2026.11.23.1'
LAST_PUBLISHED = '2026.11.22.1'
SCRIPT_NAME = 'build_alibre'
RUNTIME = Path(__file__).with_name('alibre_runtime.ps1')
MARKER = "\n$DESIGNS = '__DESIGNS__' | ConvertFrom-Json\n"


def next_version(last_published=None, today=None):
    return version_guard.next_version(last_published or LAST_PUBLISHED, today)


def check_version_date(version=None, today=None, last_published=None):
    return version_guard.check_version_date(version or BUILDER_VERSION, last_published or LAST_PUBLISHED, today)


# Why a design is not scripted. Every text names the API fact that stops it, so a reader can check it.
R_PATTERN = ('Alibre has linear and circular feature patterns in its user interface, but the AlibreX API (IADPartFeatures) has no '
             'call to create one: it lists extrude, revolve, sweep, loft, hole, fillet, chamfer, shell, draft, scale and offset-face '
             'features only, so a patterned hole would have to be drawn as separate holes, which is a different model tree')
R_MIRROR = 'IADPartFeatures has no mirror-feature call (the mirror feature class exists but is not creatable through the API)'
R_FILLET_VAR = 'IADPartFeatures has only AddConstantRadiusFilletFeature and AddVariableRadiusFilletFeature with arrays of radii by edge; the varying-radius fillet along one edge was not probed on a real install'
R_SM = ('Alibre has sheet-metal features in its API (CreateEmptyPartEx takes the sheet-metal flag; IADSMFlangeFeature, IADSMTabFeature, IADSMUnbendFeature ...) '
        'but none of their calls has been probed on a real install yet, so no sheet-metal recipe is scripted')
R_ASM = ('Alibre has assemblies in its API (CreateEmptyAssembly, IADAssemblyConstraints with mate, align, angle, tangent and fastener constraints) '
         'but their calls have not been probed on a real install yet, so no assembly recipe is scripted')
R_SHELL = ('Probed on Alibre Design 28.1.1: IADPartFeatures.AddShellFeature with a null multi-thickness collector fails with "Object no longer exists in server"; '
           'with the face also listed in the multi-thickness collector it creates a feature with VALUE_NEGATIVE or a wrong volume (3487.5 mm3 against 2098.5), so no working call for an inward shell with one thickness is confirmed')

SUPPORTED_OPS = frozenset(('sketch', 'extrude', 'revolve', 'hole', 'fillet', 'chamfer'))
SKETCH_ENTITIES = frozenset(('rect_center', 'rect_2pt', 'circle'))


def reason(design):
    """Why a design is outside what the runtime builds, or '' when it is inside."""
    sketched = False
    for op in design['ops']:
        t = op['type']
        if t == 'pattern_rect' or t == 'pattern_circ':
            return R_PATTERN
        if t == 'fillet_variable':
            return R_FILLET_VAR
        if t == 'app_specific':
            if op.get('op') == 'mirror':
                return R_MIRROR
            return 'the %s step has no scripted Alibre call yet (the API has parameters, colours and 3D sketches, not probed on a real install)' % op.get('op')
        if t == 'sheetmetal':
            return R_SM
        if t == 'assembly':
            return R_ASM
        if t == 'shell':
            return R_SHELL
        if t not in SUPPORTED_OPS:
            return '%s is not scripted for Alibre Design yet' % t
        if t == 'sketch':
            plane = op.get('plane')
            if 'on_face' in op:
                if any(e['type'] != 'circle' for e in op['entities']):
                    return 'only a circle is placed on a face by the Alibre builder'
            elif isinstance(plane, dict):
                if plane.get('base') != 'XY' or 'offset' not in plane:
                    return 'sketch plane %s is not scripted for Alibre Design' % json.dumps(plane)
            elif plane not in ('XY', 'XZ', 'YZ'):
                return 'sketch plane %s is not scripted for Alibre Design' % json.dumps(plane)
            for e in op['entities']:
                if e.get('construction') or e['type'] not in SKETCH_ENTITIES:
                    return 'sketch entity %s is not scripted for Alibre Design yet' % e['type']
            sketched = True
        if t == 'extrude':
            if op.get('profile') != 'last' or not sketched:
                return 'extrude profile %s is not scripted' % json.dumps(op.get('profile'))
            if op['extent'] != 'distance' or op['direction'] != '+' or op['op'] not in ('new', 'join') or 'distance_expression' in op:
                return 'extrude %s %s %s is not scripted for Alibre Design yet' % (op['extent'], op['direction'], op['op'])
            sketched = False
        if t == 'revolve':
            if op.get('profile') != 'last' or not sketched or op.get('axis') != 'Z' or op.get('op') != 'new':
                return 'revolve about %s is not scripted for Alibre Design yet' % json.dumps(op.get('axis'))
            sketched = False
        if t == 'hole':
            if op.get('hole_type') != 'simple' or not op.get('through_all'):
                return 'only a plain through-all hole is scripted for Alibre Design (counterbore holes need the counterbored-hole call, not probed)'
        if t == 'chamfer' and not (op['mode'] == 'distance' or (op['mode'] == 'two_distances' and not op.get('flip'))):
            return 'chamfer %s%s is not scripted for Alibre Design yet' % (op['mode'], ' flipped' if op.get('flip') else '')
    return ''


def designs(spec):
    rows = []
    for design in iter_recipes(spec):
        row = dict(id=design['id'], ops=design['ops'], expect=design.get('expect') or {})
        row['expect'] = {k: v for k, v in row['expect'].items() if k in ('volume', 'bbox', 'size')}
        why = reason(design) if design.get('scripted', True) else (design.get('why_not') or 'not scripted')
        if why:
            row['not_scripted'] = why
        rows.append(row)
    return rows


def design_ids(spec):
    return [d['id'] for d in designs(spec)]


def emit(spec):
    check_version_date()
    runtime = RUNTIME.read_text(encoding='utf-8').replace('\r\n', '\n')
    marker = "\n$Log = Join-Path $OutputFolder"
    if marker not in runtime:
        raise ValueError('alibre runtime lost its log marker')
    head = ('# Generated by builders/gen/emit_alibre.py from builders/spec/recipes/alibre.json. Do not edit.\n'
            "$BUILDER_VERSION = '%s'\n$SCRIPT_NAME = '%s'\n" % (BUILDER_VERSION, SCRIPT_NAME))
    data = "$DESIGNS = '%s' | ConvertFrom-Json\n" % json.dumps(designs(spec), separators=(',', ':'), sort_keys=True).replace("'", "''")
    # The designs go in right after the parameter block, ahead of the first use.
    first_nl = runtime.index('\n$ErrorActionPreference')
    body = runtime[:first_nl] + '\n' + head + data + runtime[first_nl:]
    return {'builders/dist/alibre/build_alibre.ps1': body}
