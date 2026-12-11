"""Generate the FreeCAD Fixture Builder: one FreeCADCmd (headless) Python script.

FreeCAD has no recipe spec of its own. Designs come from the shared specs (Inventor: P, S, A, X, E and the
model/drawing recipes D04-D07; Fusion: D01-D09, drawings of F models) and the CAPABILITY table below decides
which of them this builder scripts. The booklet's program lists are NOT read; another lane maintains those.
Drawings (D) are TechDraw pages built from the model they show: the model recipes (D04a, D06a, Fusion F01a/F04a/F10a
and the D09 part) travel inside the drawing row so the drawing document holds its own model.
The runtime itself is builders/gen/freecad_runtime.py, a real Python file so it can be linted and tested.
"""
import json
import re
from pathlib import Path
try:
    from . import version_guard
except ImportError:
    import version_guard

BUILDER_VERSION = '2026.12.10.3'
LAST_PUBLISHED = '2026.11.26.1'
FAMILIES = 'PSAXEDN'
N_SPEC = Path(__file__).resolve().parents[1] / 'spec' / 'recipes' / 'freecad-n.json'
ASM_SPEC = Path(__file__).resolve().parents[1] / 'spec' / 'recipes' / 'freecad-asm.json'    # the assembly recipes A11 to A26
RUNTIME = Path(__file__).with_name('freecad_runtime.py')
PRIVACY = Path(__file__).with_name('privacy_runtime.py')   # the privacy block, embedded verbatim (shared with the Fusion builder)
HANDOFF = Path(__file__).with_name('handoff_runtime.py')   # hand-off, parts, budget and preflight block (shared with the Fusion and NX builders)

# Sheet metal (family S) is built through the free SheetMetal add-on (LGPL, github.com/shaise/FreeCAD_SheetMetal),
# called at run time only: nothing of it is copied here. The add-on is pinned to one commit.
SHEETMETAL_COMMIT = 'c505f5ea60f5e627bc3930ad846f7ba5a1edbb27'
SHEETMETAL_VERSION = '0.8.27'
SHEETMETAL_ACTIONS = frozenset(('base_flange', 'flange', 'hem', 'corner_round', 'cut', 'flat_pattern', 'unfold',
                                'refold', 'contour_flange'))
_FACE_BEND = ('the SheetMetal add-on has no feature that joins two separate faces with a bend (Inventor Face + Bend): its Bend '
              '(SheetMetalBend) only rounds the sharp edge of one existing sheet solid with an inner and an outer fillet, Junction cuts '
              'a gap, and Flange and Extend start from an edge of the same sheet, so a second sheet face 5 mm away cannot be bridged')
SHEETMETAL_GAPS = {'face': _FACE_BEND, 'bend': _FACE_BEND}

# Capability table. Operation types the runtime builds; anything else is not scripted with the reason.
SUPPORTED_OPS = frozenset(('sketch', 'extrude', 'revolve', 'hole', 'fillet', 'fillet_variable', 'chamfer',
                           'pattern_rect', 'pattern_circ', 'shell', 'loft', 'sweep', 'assembly', 'app_specific',
                           'sheetmetal'))
UNSUPPORTED_OPS = {
    'thread': 'No native standard-table Thread feature adapter is implemented; a helix or sweep would not preserve the requested thread construction.',
}
# app_specific operations: name -> None (built) or the reason it is not.
APP_OPS = {
    'body_attribute': 'Fusion body attribute assignments after Hole are not mapped to FreeCAD document properties',
    'design_type': 'FreeCAD has no Fusion direct-to-parametric design history switch that leaves a sketch without a timeline entry while recording its Extrude',
    'timeline_marker': 'FreeCAD has no Fusion capture-design-history timeline marker or at Current sketch insertion context; rebuilding the same solid would omit the requested history',
    'work_plane': None, 'parameter': None, 'sketch3d': None, 'interpolation_spline_sketch': None,
    'mirror': None, 'appearance': None, 'coil': None,
    'split': None,
    # the FreeCAD-specific N family (Sketcher constraint types, PartDesign containers, links): spec/recipes/freecad-n.json
    'n_sketch_pad': None, 'n_structure': None,
    'model_state': ('FreeCAD 1.1.4 has no model states: nothing stores a second named set of suppressed components next to the '
                    'master to switch between (App::SuppressibleExtension suppresses one object for the whole document, and '
                    'Assembly has no configuration or state list)'),
    'view_representation': ('FreeCAD 1.1.4 has no view representations: a link\'s Visibility is a single flag in the document, '
                            'and no feature stores a named set of visibility flags to activate (checked the Assembly, Part and '
                            'Spreadsheet modules)'),
}


# app_specific operations of a drawing recipe: the part the drawing shows, and its later edit (D09).
DRAWING_APP_OPS = frozenset(('external_design', 'edit_external_design'))
DRAWING_VIEW_TYPES = frozenset(('base', 'projected', 'section', 'detail', 'iso'))
DRAWING_DIM_TYPES = frozenset(('linear', 'aligned', 'diameter', 'radius', 'angle'))
# Drawing sheet features this builder cannot make, by recipe key, with the reason (filled from what FreeCADCmd does).
DRAWING_WHY = {}


def _drawing_why(op):
    """Reason a drawing operation is not scripted, or ''."""
    sheets = op.get('sheets') or [op]
    for sheet in sheets:
        for view in sheet.get('views') or []:
            if view.get('type') not in DRAWING_VIEW_TYPES:
                return 'drawing view type ' + str(view.get('type')) + ' is not made by this builder'
        for dim in sheet.get('dimensions') or []:
            if dim.get('type') not in DRAWING_DIM_TYPES:
                return 'drawing dimension type ' + str(dim.get('type')) + ' is not made by this builder'
    for key, reason in DRAWING_WHY.items():
        if op.get(key):
            return reason
    return ''


def _sheet_op_why(op, seen_unfold):
    """Reason one sheet metal operation cannot be built with the SheetMetal add-on, or ''."""
    action, a = op.get('action'), op.get('app', {})
    if action in SHEETMETAL_GAPS:
        return SHEETMETAL_GAPS[action]
    if action not in SHEETMETAL_ACTIONS:
        return 'sheet metal operation ' + str(action) + ' is not in the FreeCAD capability table'
    if action == 'flange':
        if a.get('bend_transition'):
            return ('the SheetMetal add-on has no bend transition option on a flange: its wall feature (SMBendWall) has no property for an arc or '
                    'straight line transition, so the option the recipe sets cannot be stored, and the flange alone is the S02a result')
    if action == 'flat_pattern' and a.get('save_state', 'folded') != 'folded':
        return 'the SheetMetal add-on cannot save a part in its flat state'
    return ''


def _suppressed_reason(ops):
    try:
        from . import core as _c
    except ImportError:
        import core as _c
    # P04f/P04g/P04h use PartDesign::Fillet.Suppressed; other feature types still refuse.
    return _c.suppressed_reason([op for op in ops if op.get('type') != 'fillet'])


def _design_why(design):
    """Reason this design is not scripted, or '' when it is."""
    if not design['scripted']:
        return design['why_not'] or 'marked not scripted in the recipe spec'
    if _suppressed_reason(design['ops']):
        return _suppressed_reason(design['ops'])
    seen_unfold = False
    for op in _walk(design['ops']):
        t = op.get('type')
        if op.get('body_scope'):
            return ('FreeCAD PartDesign has no Feature scope on a cut: a Pocket changes only its own Body, so a cut that chooses which '
                    'solids it touches cannot be stored; the booklet asks for this design only in Inventor, SolidWorks, Fusion, Solid Edge and Onshape')
        if t == 'sheetmetal':
            reason = _sheet_op_why(op, seen_unfold)
            if reason:
                return reason
            seen_unfold = seen_unfold or op.get('action') == 'unfold'
            if op.get('action') == 'refold':
                seen_unfold = False
        if t in UNSUPPORTED_OPS:
            return UNSUPPORTED_OPS[t]
        if t == 'drawing':
            reason = _drawing_why(op)
            if reason:
                return reason
            continue
        if t not in SUPPORTED_OPS and t is not None:
            return 'operation ' + str(t) + ' is not in the FreeCAD capability table'
        if t == 'app_specific' and op.get('op') in DRAWING_APP_OPS:
            continue
        if t == 'app_specific':
            reason = APP_OPS.get(op.get('op'), 'app specific operation ' + str(op.get('op')) + ' is not in the capability table')
            if reason:
                return reason
            target = op['params'].get('target') if op['op'] == 'appearance' else 'part'
            if target != 'part' and not (isinstance(target, dict) and 'face' in target) and design['id'][0] != 'A':
                return 'appearance target ' + str(target)
    return ''


def _walk(ops):
    for op in ops:
        yield op


def _designs(specs):
    try:
        from . import core
    except ImportError:
        import core
    seen = {}
    for app in ('inventor', 'fusion'):
        spec = specs.get(app) if isinstance(specs, dict) and 'recipes' not in specs else None
        if spec is None:
            continue
        for design in core.iter_recipes(spec):
            # A27 is scoped to the five native assembly programs listed in its booklet entry.
            if design['id'].startswith('A27'):
                continue
            if design['id'][0] in FAMILIES and design['id'] not in seen:
                if app in ('inventor', 'fusion'):
                    # The Inventor and Fusion specs' scripted flags and reasons describe their own APIs, not
                    # FreeCAD's: FreeCAD's verdict comes from the operations (see _design_why).
                    design['scripted'], design['why_not'] = True, ''
                seen[design['id']] = design
    for path in (N_SPEC, ASM_SPEC):
        for design in json.loads(path.read_text(encoding='utf-8'))['recipes']:
            seen[design['id']] = design
    return [seen[k] for k in sorted(seen, key=lambda i: (FAMILIES.index(i[0]), i))]


def _lookup(specs):
    try:
        from . import core
    except ImportError:
        import core
    found = {}
    for app in ('inventor', 'fusion'):
        spec = specs.get(app) if isinstance(specs, dict) and 'recipes' not in specs else None
        if spec is None:
            continue
        for design in core.iter_recipes(spec):
            found.setdefault(design['id'], design)
    return found


def _models(design, lookup):
    """{model name: {ops, expect}} for every part or assembly the drawing recipe shows."""
    models = {}
    for op in design['ops']:
        if op.get('type') == 'app_specific' and op.get('op') == 'external_design':
            models[op['params']['name']] = dict(ops=op['params']['ops'], expect={})
    for op in design['ops']:
        name = op.get('model') if op.get('type') == 'drawing' else None
        for view in op.get('views') or []:
            name = name or view.get('model')
            if view.get('model') and view['model'] not in models and view['model'] in lookup:
                models[view['model']] = _model_row(lookup[view['model']])
        if name and name not in models and name in lookup:
            models[name] = _model_row(lookup[name])
    return models


def _model_row(design):
    return dict(ops=design['ops'], expect={k: v for k, v in design.get('expect', {}).items() if k in ('volume', 'bbox')})


def capability(specs):
    """{design id: {'scripted': bool, 'why_not': str}} for every FreeCAD design."""
    return {d['id']: {'scripted': not _design_why(d), 'why_not': _design_why(d)} for d in _designs(specs)}


def emit(specs):
    version_guard.check_version_date(BUILDER_VERSION, LAST_PUBLISHED)
    rows = []
    lookup = _lookup(specs)
    for design in _designs(specs):
        why = _design_why(design)
        if not re.fullmatch(r'[A-Z][0-9]{2}[a-z]', design['id']):
            raise ValueError('Unsafe FreeCAD recipe ID')
        row = dict(id=design['id'], scripted=not why, why_not=why)
        if not why:
            kind = 'assembly' if design['id'][0] == 'A' else 'part'
            row.update(kind=kind, ops=design['ops'], expect={k: v for k, v in design.get('expect', {}).items() if k in ('volume', 'bbox', 'flat', 'volume_by')})
            if any(op.get('suppressed_in_tree') for op in design['ops']):
                row['notes'] = ['not yet checked on a real FreeCAD run']
            if design.get('asm_expect') is not None:
                row['asm_expect'] = design['asm_expect']
            if any(op.get('type') == 'drawing' for op in design['ops']):
                row.update(kind='drawing', models=_models(design, lookup), expect={})
        rows.append(row)
    source = RUNTIME.read_text(encoding='utf-8')
    data = 'RECIPES = json.loads(' + repr(json.dumps(rows, sort_keys=True)) + ')'
    source, n = re.subn(r"^RECIPES = json\.loads\('@@RECIPES@@'\)$", lambda m: data, source, count=1, flags=re.M)
    if n != 1:
        raise ValueError('runtime has no RECIPES placeholder')
    privacy = PRIVACY.read_text(encoding='utf-8')
    if '# @@PRIVACY@@' not in source:
        raise ValueError('runtime has no privacy placeholder')
    handoff = HANDOFF.read_text(encoding='utf-8')
    if '# @@HANDOFF@@' not in source:
        raise ValueError('runtime has no hand-off placeholder')
    source = source.replace('# @@PRIVACY@@\n# @@HANDOFF@@\n', privacy.rstrip('\n') + '\n' + handoff.rstrip('\n') + '\n', 1)
    source = source.replace('@@BUILDER_VERSION@@', BUILDER_VERSION)
    source = source.replace('@@SHEETMETAL_COMMIT@@', SHEETMETAL_COMMIT).replace('@@SHEETMETAL_VERSION@@', SHEETMETAL_VERSION)
    summary = capability(specs)
    return {
        'builders/dist/freecad/build_freecad.py': source,
        'builders/dist/freecad/capability.json': json.dumps(summary, indent=1, sort_keys=True) + '\n',
    }
