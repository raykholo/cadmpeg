"""Alibre Design Fixture Builder: an AlibreScript (IronPython) script that runs inside Alibre Design's own Script window and drives its API."""
import json
from pathlib import Path
try:
    from . import core
    from .core import iter_recipes
except ImportError:
    import core
    from core import iter_recipes
try:
    from . import version_guard
except ImportError:
    import version_guard

# Builder version YYYY.MM.DD.N (builders/gen/version_guard.py, shared by every builder). It is part of every run
# folder name. When a version is published, set LAST_PUBLISHED to it.
BUILDER_VERSION = '2026.12.11.1'
LAST_PUBLISHED = '2026.12.07.1'
SCRIPT_NAME = 'build_alibre'
RUNTIME = Path(__file__).with_name('alibre_runtime.py')
SCRIPT_FILE = SCRIPT_NAME + '.py'


def next_version(last_published=None, today=None):
    return version_guard.next_version(last_published or LAST_PUBLISHED, today)


def check_version_date(version=None, today=None, last_published=None):
    return version_guard.check_version_date(version or BUILDER_VERSION, last_published or LAST_PUBLISHED, today)


# Why a design is not scripted. Every text names the API fact that stops it, so a reader can check it.
R_PUBLIC_ONLY = (' AlibreScript 6.1 (the IronPython add-on shipped with Alibre Design 28.1.1, loaded in-process) adds no such call: its Part class has extrude, revolve, sweep, loft, fillet, chamfer, plane, point and axis calls only. The engine has the operation internally (com.alibre.design.ops), but neither public API reaches it, and the builder uses public calls only')
R_PATTERN = ('Alibre has linear and circular feature patterns in its user interface, but the AlibreX API (IADPartFeatures) has no '
             'call to create one: it lists extrude, revolve, sweep, loft, hole, fillet, chamfer, shell, draft, scale and offset-face '
             'features only, so a patterned hole would have to be drawn as separate holes, which is a different model tree.'
             + R_PUBLIC_ONLY)
R_MIRROR = 'IADPartFeatures has no mirror-feature call (the mirror feature class exists but is not creatable through the API).' + R_PUBLIC_ONLY
R_FACE_COLOR = ('IADFace.Color is read-only in the AlibreX API: only the whole part (IADPartSession.Color) and a whole feature (IADPartFeature.FaceColor) can be colored, '
                'so a color on one face of a feature cannot be set')
R_SM = ('Alibre Design 28.1.1 can create a sheet-metal part (CreateEmptyPartEx(name, true, ...), saved as .AD_SMP) but IADPartFeatures has no call that makes a base flange, '
        'edge flange, hem, corner relief or flat pattern (IADSMFlangeFeature, IADSMTabFeature and IADSMUnbendFeature only report their type), and AddExtrudedBoss in a sheet-metal '
        'part gives a plain AD_EXTRUSION_FEATURE (IsSheetMetalFeature false) with no thickness, bend radius or K-factor, so the recipe would not exercise sheet metal.' + R_PUBLIC_ONLY)
R_ASM_PATTERN = ('IADOccurrences has Add, AddEmptyPart and AddEmptyAssembly only, and IADAssemblySession has no component-pattern call, so a rectangular or circular component pattern cannot be created; AlibreScript 6.1\'s Assembly class has no pattern call either')
R_ASM_NO_EMBED = ('Alibre has no embedded copy to break the link to: every placed part is a reference to its own file (IADOccurrences.Add takes a file path) and a part made inside an assembly '
                  '(IADOccurrences.AddEmptyPart) is written as its own part file beside the assembly when it is saved (its DesignSession.FilePath becomes that file), so no component is ever local to the assembly')
R_ASM_FLEX = ('Alibre can set a subassembly instance flexible (IADOccurrence.IsFlexible reads back) but cannot move a mated child inside it: probed on Alibre Design 28.1.1, '
              'in a flexible instance whose child is Mated inside the subassembly, IADOccurrence.ApplyTransform, IADAssemblySession.ApplyConstrainedTransformations and '
              'ApplyTransformations(..., true) leave the child where it is, ApplyTransformations(..., false) throws "Not applicable for assembly with constrained or fixed occurrences", '
              'and a temporary constraint on the child in the top assembly is rejected by the solver (HasError), so the pin cannot be moved 6 mm in one instance only')

R_ASM_STATE = ('Alibre configurations exist (IADConfigurations.AddConfiguration, ActiveConfiguration), but suppression is not stored per configuration: probed on Alibre Design 28.1.1, '
               'IADOccurrence.IsSuppressed set in a second configuration still reads true after the first configuration is active again, with every IADConfiguration.Locks value (all 12 ADConfigurationLockType values, AD_SUPPRESS_NEW_COMPONENTS and AD_LOCK_COMPONENT_CONFIG among them) set on the second configuration or on both, so a model state with a component suppressed cannot be made')
R_SHELL = ('Probed on Alibre Design 28.1.1: IADPartFeatures.AddShellFeature makes an outward shell (outward flag set, the removed face in the first collector, another face with the same thickness in the multi-thickness collector: 2728.5 mm3, exactly an outward 1.5 mm shell open at the top), but every inward form fails in the engine: VALUE_NEGATIVE for a positive thickness, LOP_OFF_BAD_OFFSET for a negative one, and an empty multi-thickness list is refused (Array sizes not matching), so the inward shell of the recipe cannot be built')

SUPPORTED_OPS = frozenset(('sketch', 'extrude', 'revolve', 'hole', 'fillet', 'fillet_variable', 'chamfer', 'sweep', 'loft'))
SKETCH_ENTITIES = frozenset(('rect_center', 'rect_2pt', 'circle', 'line', 'arc'))
ASM_CONSTRAINTS = frozenset(('mate', 'flush', 'angle', 'insert', 'tangent', 'angle_limit', 'axis_align', 'axis_offset', 'point_mate'))
# Keys of an assembly step the runtime knows (builders/gen/alibre_runtime.ps1, AsmOps).
ASM_STEPS = frozenset(('insert', 'constraint', 'component', 'subassembly', 'part_file', 'suppress_constraint', 'drag', 'reopen', 'source_edit', 'step_check',
                       'pattern', 'break_link', 'configuration'))


def asm_ops(ops):
    """Every assembly step of an op list, the steps inside a subassembly definition included."""
    for op in ops:
        if op.get('type') != 'assembly':
            continue
        yield op
        if isinstance(op.get('subassembly'), dict):
            yield from asm_ops(op['subassembly'].get('ops', []))
COLORS = frozenset(('red', 'green', 'blue'))


def reason(design):
    """Why a design is outside what the runtime builds, or '' when it is inside."""
    if any(o['type'] == 'thread' for o in design['ops']):
        return 'No public standard-table Thread creation call is mapped in the AlibreX adapter; a helical cut would not preserve the requested feature.'
    sketched = False
    # A missing sheet-metal base blocks its later holes, patterns and mirrors too.
    # Report that prerequisite consistently for the entire sheet-metal group.
    if any(op['type'] == 'sheetmetal' for op in design['ops']):
        return R_SM
    for op in design['ops']:   # an API fact that stops the whole recipe is named before any limit of this builder
        if op['type'] == 'app_specific' and op.get('op') == 'mirror':
            return R_MIRROR
        if op['type'] in ('pattern_rect', 'pattern_circ'):
            return R_PATTERN
    drags = [op['drag'] for op in asm_ops(design['ops']) if 'drag' in op]
    if drags:
        return R_ASM_FLEX + '; this recipe requires ' + ', '.join(
            '%s/%s translated by %s mm relative to its saved subassembly pose'
            % (d['component'], d['child'], json.dumps(d['by'])) for d in drags)
    for op in asm_ops(design['ops']):
        if 'pattern' in op:
            return R_ASM_PATTERN
        if 'break_link' in op:
            return R_ASM_NO_EMBED
    for op in design['ops']:
        t = op['type']
        if t == 'pattern_rect' or t == 'pattern_circ':
            return R_PATTERN
        if t == 'app_specific':
            kind = op.get('op')
            p = op.get('params') or {}
            if kind == 'mirror':
                return R_MIRROR
            if kind == 'parameter':
                if p.get('units') != 'mm' or not isinstance(p.get('value'), (int, float)) or not p.get('name'):
                    return 'a user parameter %s is not scripted for Alibre Design (only a length in mm)' % json.dumps(p)
                continue
            if kind == 'model_state':
                return (R_ASM_STATE + '; this recipe requires %s suppressed only in %s, saved with %s active'
                        % (', '.join(p.get('suppress', [])), p.get('name'), p.get('active')))
            if kind == 'sketch3d':
                if any(e['type'] != 'line' for e in p.get('entities', [])):
                    return '3D sketch entity %s is not scripted for Alibre Design' % json.dumps(p['entities'])
                continue
            if kind == 'appearance':
                target = p.get('target')
                if isinstance(target, dict) and 'face' in target:
                    return R_FACE_COLOR
                if p.get('color') not in COLORS:
                    return 'the color %s is not one of red, green or blue, the three the builder defines' % json.dumps(p.get('color'))
                if target != 'part' and not (isinstance(target, dict) and 'component' in target):
                    return 'an appearance target %s is not scripted for Alibre Design' % json.dumps(target)
                continue
            return 'the %s step has no scripted Alibre call' % kind
        if t == 'sheetmetal':
            return R_SM
        if t == 'assembly':
            for sub in asm_ops([op]):
                if not (set(sub) & ASM_STEPS):
                    return 'the assembly step %s is not scripted for Alibre Design' % json.dumps(sorted(set(sub) - {'type'}))
                if 'constraint' in sub and sub['constraint']['type'] not in ASM_CONSTRAINTS:
                    return 'assembly constraint %s is not scripted for Alibre Design' % sub['constraint']['type']
            continue
        if t == 'shell':
            return R_SHELL
        if t not in SUPPORTED_OPS:
            return '%s is not scripted for Alibre Design yet' % t
        if t == 'sketch':
            plane = op.get('plane')
            if 'on_face' in op:
                if any(e['type'] not in ('circle', 'rect_2pt') for e in op['entities']):
                    return 'only a circle or a two-point rectangle is placed on a face by the Alibre builder'
                if not (isinstance(op['on_face'].get('face', {}).get('normal'), str) and op['on_face']['face']['normal'] in ('+X', '-X', '+Y', '-Y', '+Z', '-Z')):
                    return 'a sketch face is named by one of the six axis normals'
            elif isinstance(plane, dict):
                if 'normal' in plane:
                    if plane['normal'] not in ('X', 'Y', 'Z') or any(plane.get('origin', [0, 0, 0])):
                        return 'sketch plane %s is not scripted for Alibre Design' % json.dumps(plane)
                elif plane.get('base') != 'XY' or 'offset' not in plane:
                    return 'sketch plane %s is not scripted for Alibre Design' % json.dumps(plane)
            elif plane not in ('XY', 'XZ', 'YZ'):
                return 'sketch plane %s is not scripted for Alibre Design' % json.dumps(plane)
            for e in op['entities']:
                if e.get('construction') or e['type'] not in SKETCH_ENTITIES:
                    return 'sketch entity %s is not scripted for Alibre Design yet' % e['type']
            if 'width_expression' in op and (len(op['entities']) != 1 or op['entities'][0]['type'] not in ('rect_center', 'rect_2pt') or 'on_face' in op):
                return 'a width expression is scripted only on a sketch of one rectangle'
            sketched = True
        if t == 'extrude':
            if op.get('profile') != 'last' or not sketched:
                return 'extrude profile %s is not scripted' % json.dumps(op.get('profile'))
            if op['extent'] != 'distance' or op['direction'] not in ('+', '-') or op['op'] not in ('new', 'join', 'cut'):
                return 'extrude %s %s %s is not scripted for Alibre Design yet' % (op['extent'], op['direction'], op['op'])
            sketched = False
        if t == 'revolve':
            if op.get('profile') != 'last' or not sketched or op.get('axis') != 'Z' or op.get('op') != 'new':
                return 'revolve about %s is not scripted for Alibre Design yet' % json.dumps(op.get('axis'))
            sketched = False
        if t == 'hole':
            if op.get('hole_type') not in ('simple', 'counterbore') or not op.get('through_all'):
                return 'only a through-all simple or counterbore hole is scripted for Alibre Design'
        if t == 'fillet_variable':
            if op.get('intermediate_points') or op.get('transition') not in (None, 'default'):
                return 'a variable fillet with intermediate points or a transition is not scripted for Alibre Design'
        if t == 'chamfer':
            mode = op['mode']
            if mode == 'distance_angle':
                e = op['edge']['edge']
                if (op.get('ref_face') or {}).get('face', {}).get('normal') != '+Z' or e.get('dir') != 'X' or e['through'][1] <= 0:
                    return 'a distance-angle chamfer is scripted only for an X edge on the +Y side of a +Z reference face'
            elif mode not in ('distance', 'two_distances'):
                return 'chamfer %s is not scripted for Alibre Design yet' % mode
    return ''


def designs(spec):
    rows = []
    for design in iter_recipes(spec):
        row = dict(id=design['id'], ops=design['ops'], expect=design.get('expect') or {})
        row['expect'] = {k: v for k, v in row['expect'].items() if k in ('volume', 'bbox', 'size', 'selections', 'later_change', 'reversed', 'start_face', 'end_face')}
        why = reason(design) if design.get('scripted', True) else (design.get('why_not') or 'not scripted')
        if why:
            row['not_scripted'] = why
        rows.append(row)
    # A27b is the Pin helper consumed by A27a's subassembly, so it is built first.
    if {'A27a', 'A27b'} <= {r['id'] for r in rows}:
        helper = next(r for r in rows if r['id'] == 'A27b')
        rows.remove(helper)
        rows.insert(next(i for i, r in enumerate(rows) if r['id'] == 'A27a'), helper)
    return rows


# Constraint fixtures that belong to this builder only (builders/spec/recipes/alibre-mates.json): the booklet has no rows for them, so they are
# not in the booklet spec and not in the coverage tables; they are built after every booklet design, from the same part recipes.
MATES_SPEC = core.BUILDERS / 'spec' / 'recipes' / 'alibre-mates.json'


def mate_designs():
    return designs(core.load_spec(MATES_SPEC))


# Selection fixtures (builders/spec/recipes/alibre-selection.json), also builder-only and built after the constraint fixtures: parts whose features pick
# a face (a sketch on it) or an edge (a fillet), with each pick recorded by geometry in the recipe's expect data and measured back into results.json.
SELECTION_SPEC = core.BUILDERS / 'spec' / 'recipes' / 'alibre-selection.json'


def selection_designs():
    return designs(core.load_spec(SELECTION_SPEC))


def all_designs(spec):
    return designs(spec) + mate_designs() + selection_designs()


def design_ids(spec):
    return [d['id'] for d in designs(spec)]   # the booklet's rows only (coverage tables and the spec tests count these)


def emit(spec):
    check_version_date()
    runtime = RUNTIME.read_text(encoding='utf-8').replace('\r\n', '\n')
    marker = '\n# @@HEAD@@\n'
    if runtime.count(marker) != 1:
        raise ValueError('alibre runtime lost its head marker')
    designs = json.dumps(all_designs(spec), separators=(',', ':'), sort_keys=True)
    if "'''" in designs or designs.endswith('\\'):
        raise ValueError('the designs cannot be embedded in a raw string')
    head = ('\n# Generated by builders/gen/emit_alibre.py from builders/spec/recipes/alibre.json, alibre-mates.json and alibre-selection.json. Do not edit.\n'
            "BUILDER_VERSION = '%s'\nSCRIPT_NAME = '%s'\n"
            "DESIGNS = json.loads(r'''%s''')\n" % (BUILDER_VERSION, SCRIPT_NAME, designs))
    return {'builders/dist/alibre/' + SCRIPT_FILE: runtime.replace(marker, head)}
