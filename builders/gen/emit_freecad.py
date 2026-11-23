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

BUILDER_VERSION = '2026.11.22.2'
LAST_PUBLISHED = '2026.11.22.1'
FAMILIES = 'PSAXED'
RUNTIME = Path(__file__).with_name('freecad_runtime.py')

SHEETMETAL_WHY = ('FreeCAD 1.1.4 has no sheet-metal workbench of its own and the SheetMetal add-on is not installed '
                  '(import SheetMetal fails on the build machines)')

# Capability table. Operation types the runtime builds; anything else is not scripted with the reason.
SUPPORTED_OPS = frozenset(('sketch', 'extrude', 'revolve', 'hole', 'fillet', 'fillet_variable', 'chamfer',
                           'pattern_rect', 'pattern_circ', 'shell', 'loft', 'sweep', 'assembly', 'app_specific'))
UNSUPPORTED_OPS = {
    'sheetmetal': SHEETMETAL_WHY,
}
# app_specific operations: name -> None (built) or the reason it is not.
APP_OPS = {
    'work_plane': None, 'parameter': None, 'sketch3d': None, 'interpolation_spline_sketch': None,
    'mirror': None, 'appearance': None, 'coil': None,
    'split': 'PartDesign has no Split Solid feature (no body split by a plane that keeps both bodies)',
    'model_state': 'FreeCAD assemblies have no model states',
    'view_representation': 'FreeCAD assemblies have no view representations',
}


# app_specific operations of a drawing recipe: the part the drawing shows, and its later edit (D09).
DRAWING_APP_OPS = frozenset(('external_design', 'edit_external_design'))
DRAWING_VIEW_TYPES = frozenset(('base', 'projected', 'section', 'detail'))
DRAWING_DIM_TYPES = frozenset(('linear', 'aligned', 'radius', 'angle'))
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


def _design_why(design):
    """Reason this design is not scripted, or '' when it is."""
    if not design['scripted']:
        return design['why_not'] or 'marked not scripted in the recipe spec'
    if design['id'][0] == 'S':
        return SHEETMETAL_WHY
    for op in _walk(design['ops']):
        t = op.get('type')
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
            if op['op'] == 'appearance' and op['params'].get('target') not in ('part',) and design['id'][0] != 'A':
                return 'appearance target ' + str(op['params'].get('target'))
        if t == 'assembly' and op.get('suppressed'):
            return 'FreeCAD assemblies cannot suppress a component'
        if t == 'extrude' and op.get('surface'):
            return 'surface bodies are not made by PartDesign Pad'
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
            if design['id'][0] in FAMILIES and design['id'] not in seen:
                if app == 'fusion':
                    # The Fusion spec's scripted flag and reason describe Fusion's API, not FreeCAD's.
                    design['scripted'], design['why_not'] = True, ''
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
            row.update(kind=kind, ops=design['ops'], expect={k: v for k, v in design.get('expect', {}).items() if k in ('volume', 'bbox')})
            if any(op.get('type') == 'drawing' for op in design['ops']):
                row.update(kind='drawing', models=_models(design, lookup), expect={})
        rows.append(row)
    source = RUNTIME.read_text(encoding='utf-8')
    data = 'RECIPES = json.loads(' + repr(json.dumps(rows, sort_keys=True)) + ')'
    source, n = re.subn(r"^RECIPES = json\.loads\('@@RECIPES@@'\)$", lambda m: data, source, count=1, flags=re.M)
    if n != 1:
        raise ValueError('runtime has no RECIPES placeholder')
    source = source.replace('@@BUILDER_VERSION@@', BUILDER_VERSION)
    summary = capability(specs)
    return {
        'builders/dist/freecad/build_freecad.py': source,
        'builders/dist/freecad/capability.json': json.dumps(summary, indent=1, sort_keys=True) + '\n',
    }
