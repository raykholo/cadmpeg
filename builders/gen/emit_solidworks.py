"""Original SolidWorks 2018 COM emitters. No CAD dependency at generation time.

The executable front ends deliberately reject operations whose complete intent
cannot be represented by this adapter. A rejected design is never partly saved.
"""
import copy
import json
import math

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
}

SUPPORTED_OPS = frozenset({"sketch", "extrude", "revolve", "fillet", "chamfer", "shell", "loft", "sweep", "hole", "fillet_variable", "pattern_rect", "pattern_circ", "app_specific", "assembly"})


def _kind(op):
    for key in ("kind", "type", "op"):
        if op.get(key) in SUPPORTED_OPS | {"hole", "fillet_variable", "pattern_rect", "pattern_circ", "thread", "sheetmetal", "assembly", "drawing", "app_specific"}:
            return op[key]
    return next((k for k in op if k in SUPPORTED_OPS), "unknown")


def _designs(spec):
    try:
        from .core import iter_recipes
    except ImportError:
        try:
            from core import iter_recipes
        except ImportError:
            iter_recipes = None
    if iter_recipes is not None:
        return [dict(id=d['id'], scripted=d['scripted'], why_not=d.get('why_not', ''),
                     ops=[dict(o, kind=_kind(o)) for o in d['ops']]) for d in iter_recipes(spec)]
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
                           "scripted": recipe.get("scripted", True), "why_not": recipe.get("why_not", "")})
    return result


PY_RUNTIME = r'''
import json
import math
import pathlib
import re
import sys
import time
import zipfile

MM = 0.001
TOL = 1e-7  # contract's 1e-4 mm, in SolidWorks' metres
SUPPORTED = set(SUPPORTED_NAMES)
step = 'setup'
current_identity = 'setup'
BUILDER_VERSION = '2026.11.21.3'
sw_major = 26
api_inputs = ''
call_inputs = ''
mitigations = {}


def record_mitigation(name, primary_failed=False):
    if sw_major < 34:
        return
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
        stream.write(json.dumps(entry) + '\n')


def set_step(label):
    global step
    step = current_identity + ': ' + label
    geometric_call = label.startswith(('Create', 'Select', 'MultiSelect', 'InsertSketch', 'Insert3DSketch')) or label in ('ActiveSketch', 'MultiplyTransform')
    if api_inputs and geometric_call:
        step += ' inputs(mm)=' + api_inputs
    if call_inputs and geometric_call:
        step += ' call(m)=' + call_inputs


def create_entity(sm, method, *args):
    global call_inputs, step
    call_inputs = repr(args)
    set_step(method)
    if sw_major < 34:
        return getattr(sm, method)(*args)
    previous = sm.AddToDB
    try:
        sm.AddToDB = True
        record_mitigation('addtodb-always')
        call_inputs += ' AddToDB=True previous=' + str(previous)
        set_step(method)
        return getattr(sm, method)(*args)
    finally:
        # Do not let restoration replace the failing CAD call's diagnostic.
        saved_step = step
        sm.AddToDB = previous
        step = saved_step


def diagnostic_error(exc):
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


def resolve(doc, selector):
    """Search actual body topology; names, selection IDs and traversal order are irrelevant."""
    hits = []
    part = api_interface(doc, 'PartDoc')
    for body in part.GetBodies2(0, False) or ():
        if 'face' in selector:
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
        raise RuntimeError('geometric selector matched %d entities' % len(hits))
    return hits[0]


def select(doc, entity, append=False, mark=0, topology=True):
    if topology:
        entity = api_interface(entity, 'Entity')
    data = doc.SelectionManager.CreateSelectData()
    data.Mark = mark
    try:
        selected = entity.Select4(append, data)
    except Exception:
        if not (topology and sw_major >= 34):
            raise
        selected = False
    if not selected and topology and sw_major >= 34:
        import pythoncom
        from win32com.client import VARIANT
        record_mitigation('select4->multiselect2', primary_failed=True)
        before = doc.SelectionManager.GetSelectedObjectCount2(-1) if append else 0
        selected = doc.Extension.MultiSelect2(VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_DISPATCH, (entity,)), append, data) == 1
        if not selected and append:
            selected = append_count_confirms(doc, before)
        if selected:
            mitigations['select4->multiselect2']['fallback_ok'] += 1
    check(selected, 'entity selection failed: append=%s mark=%s' % (append, mark))


def append_count_confirms(doc, before):
    """An appending MultiSelect2 may report the whole selection count, not 1.

    Field evidence (revision 34.4.0): the first entity (append=False) returned 1,
    every appended second entity failed the "== 1" test. Accept it when the
    selection grew by exactly the one entity."""
    global call_inputs
    record_mitigation('multiselect2-append-count', primary_failed=True)
    after = doc.SelectionManager.GetSelectedObjectCount2(-1)
    call_inputs += ' selected-before=%d after=%d' % (before, after)
    set_step('MultiSelect2')
    if after != before + 1:
        return False
    if sw_major >= 34:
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


def operation(op):
    return op.get('operation', op.get('op_type', op.get('boolean', op.get('op', 'new'))))


def preflight(design):
    if not design['scripted']:
        raise NotScripted(design['why_not'] or 'recipe marked not scripted')
    for op in design['ops']:
        kind = op['kind']
        if kind not in SUPPORTED:
            reason = {'thread': 'thread: thread-profile library and cosmetic thread callout adapter are not implemented',
                      'sheetmetal': 'sheetmetal ' + op.get('action', 'unknown') + ': bend, relief and corner-rule feature data are not implemented',
                      'assembly': 'assembly: component document loading, scoped topology and mate solver adapter are not implemented',
                      'drawing': 'drawing: sheet templates, projected views, model dimensions and DXF export adapter are not implemented'}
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
            if 'insert' in op:
                insertion = op['insert']
                if 'recipe' not in insertion:
                    raise NotScripted('assembly insert: only packaged recipe components are implemented')
                position = insertion.get('at', 'default')
                if isinstance(position, str) and position not in ('default', 'off_to_side_default'):
                    raise NotScripted('assembly insert: unsupported component placement')
            elif 'constraint' in op:
                if op['constraint']['type'] not in ('mate', 'flush', 'angle', 'insert'):
                    raise NotScripted('assembly constraint: tangent solution-side selection is not implemented')
                if any('component' not in op['constraint'][k] for k in ('a', 'b')):
                    raise NotScripted('assembly constraint: requires two component-scoped selectors')
            elif 'pattern' in op:
                pattern = op['pattern']
                if 'dir1' not in pattern or any(pattern[k].get('axis') not in ('X','Y','Z','-X','-Y','-Z') for k in ('dir1','dir2') if k in pattern):
                    raise NotScripted('assembly pattern: only rectangular world-axis patterns are implemented')
            elif not ('component' in op and any(k in op for k in ('grounded','visible','suppressed'))):
                raise NotScripted('assembly: unsupported component state action')
        if kind == 'app_specific':
            if op.get('app') != 'solidworks' or op.get('op') not in ('sketch3d', 'work_plane', 'mirror', 'appearance'):
                raise NotScripted('app_specific ' + op.get('op', 'unknown') + ': native feature/state adapter is not implemented')
            if op['op'] == 'appearance':
                if op['params'].get('color') not in ('red', 'green', 'blue'):
                    raise NotScripted('appearance: only explicit red, green and blue colors are implemented')
            if op['op'] == 'sketch3d':
                if any(e.get('type') not in ('line', 'point') for e in op['params']['entities']):
                    raise NotScripted('sketch3d: only line and point entities are implemented')
            if op['op'] in ('work_plane', 'mirror'):
                plane_parameters(op['params'].get('plane', 'XY'))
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
        if any(key.endswith('_expression') for key in op):
            raise NotScripted('driving parameter expressions are not implemented')
        if kind in ('extrude', 'revolve') and operation(op) == 'intersect':
            raise NotScripted('intersection feature operation is not implemented')
        if kind == 'extrude' and op.get('direction') == 'two_sides':
            raise NotScripted('independent two-sided extrusion distances are not implemented')
        if kind == 'fillet' and 'groups' in op:
            raise NotScripted('multiple fillet radius groups are not implemented')
        if kind == 'sketch':
            plane_parameters(op.get('plane', 'XY'))
            for ent in op.get('entities', []):
                typ = ent.get('type', ent.get('kind', next(iter(ent), '')))
                if typ not in ('rect_center', 'rect_2pt', 'circle', 'line', 'point', 'arc'):
                    raise NotScripted('unsupported sketch entity: ' + typ)
                if typ == 'arc':
                    arc_middle(ent.get(typ, ent))
        if kind == 'extrude' and op.get('extent', 'distance') not in ('distance', 'through_all'):
            raise NotScripted('extrude to_face requires an end-condition reference adapter')
        if kind == 'chamfer' and op.get('ref_face'):
            raise NotScripted('chamfer reference-face orientation is not implemented')
        if kind == 'revolve' and op.get('axis', 'Z') not in ('X', 'Y', 'Z'):
            raise NotScripted('revolve reference axis must be a world axis')
        if kind in ('extrude', 'revolve', 'sweep', 'loft'):
            refs = op.get('profiles', [op.get('profile', 'last'), op.get('path', 'last')])
            if any(isinstance(r, (dict, list)) for r in refs):
                raise NotScripted('explicit sketch-region references require a contour adapter')


def placement(value):
    # The booklet leaves free placement to the operator; use a reproducible offset.
    if value == 'off_to_side_default':
        value = [100, 0, 0]
    elif value == 'default':
        value = [0, 0, 0]
    return (1, 0, 0, 0, 1, 0, 0, 0, 1, *xyz(value), 1, 0, 0, 0)


def mate_arguments(constraint, concentric=False):
    typ = constraint['type']
    offset = constraint.get('offset', 0)*MM
    kind = 1 if concentric else (6 if typ == 'angle' else (5 if offset else 0))
    align = 0 if typ == 'flush' else 1
    if concentric or typ == 'angle':
        align = 2  # closest
    angle = math.radians(constraint.get('angle', 0))
    return (kind, align, False, offset, offset, offset, 1, 1, angle, angle, angle, False, False, 0)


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


def chamfer_arguments(op, major=26):
    mode = op.get('mode', 'distance')
    options = 4 | (1 if op.get('flip') else 0)
    if mode == 'two_distances':
        if major >= 34:
            # Revision 34.4.0 returned no feature for the legacy layout (distances
            # only in VertexChamDist1/2, Width=0) while distance-angle chamfers
            # built. The API Help names Width and OtherDist as the two distances
            # of swChamferDistanceDistance; fill both slot pairs.
            return (options, 2, op['d1']*MM, 0, op['d2']*MM, op['d1']*MM, op['d2']*MM, 0)
        return (options, 2, 0, 0, 0, op['d1']*MM, op['d2']*MM, 0)
    return (options, 1, op['d1']*MM, math.radians(op.get('angle', 45)), 0, 0, 0, 0)


def double_array(values):
    import pythoncom
    from win32com.client import VARIANT
    return VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, tuple(values))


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

    def reference(self, name):
        return self.last if name in (None, 'last') else self.refs[name]

    def dimension(self, segment, value, position):
        self.doc.ClearSelection2(True)
        check(segment.Select4(False, None), 'dimension segment selection failed')
        dim = check(self.doc.AddDimension2(*position), 'dimension creation failed')
        check(dim.GetDimension2(0), 'dimension value unavailable').SystemValue = value

    def point(self, point):
        if self.three_d:
            return xyz(point)
        transform = self.doc.SketchManager.ActiveSketch.ModelToSketchTransform
        utility = self.app.GetMathUtility()
        math_point = check(utility.CreatePoint(double_array(xyz(point))), 'math point creation failed')
        transformed = check(math_point.MultiplyTransform(transform), 'math point transform failed')
        values = transformed.ArrayData
        if sw_major >= 34:
            record_mitigation('arraydata-copy-always')
            values = tuple(float(v) for v in values)[:3]
            model = xyz(point)
            if values == (0.0, 0.0, 0.0) and any(model):
                return self.recover_point(model, transform)
        return tuple(values)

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
        if sw_major >= 34 and self.folder is not None:
            entry = dict(time=time.strftime('%Y-%m-%dT%H:%M:%S%z'), builder=BUILDER_VERSION,
                         recipe=current_identity, step='LocalPoint', Erl=0,
                         **{'Err.Number': 0, 'Err.Description': text})
            with (self.folder / 'FixtureBuilder.log').open('a', encoding='utf-8') as stream:
                stream.write(json.dumps(entry) + '\n')

    def sketch(self, op):
        doc = self.doc
        self.three_d = op.get('three_d', False)
        doc.ClearSelection2(True)
        self.sketch_plane = ''
        if op.get('three_d'):
            doc.SketchManager.Insert3DSketch(True)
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
            plane = planes[{'XY': 0, 'XZ': 1, 'YZ': 2}[plane_name]]
            check(plane.Select2(False, 0), 'plane selection failed')
            if offset:
                check(doc.FeatureManager.InsertRefPlane(8, offset*MM, 0, 0, 0, 0), 'reference plane creation failed')
                doc.ClearSelection2(True)
                check(doc.FeatureByPositionReverse(0).Select2(False, 0), 'offset plane selection failed')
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
                    self.dimension(segments[0], abs(q[0]-p[0]), (q[0], p[1]-0.005, 0))
                    self.dimension(segments[1], abs(q[1]-p[1]), (q[0]+0.005, q[1], 0))
            elif kind == 'circle':
                c = self.point(ent['c']); r = ent['r']*MM
                segment = check(create_entity(sm, 'CreateCircleByRadius', *c, r), 'circle creation failed')
                if op.get('dims', True):
                    # AddDimension2 creates the circle's diameter dimension.
                    self.dimension(segment, 2*r, (c[0]+r, c[1]+r, c[2]))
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
        return check(doc.FeatureByPositionReverse(0), 'closed sketch feature missing')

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
        return check(doc.FeatureByPositionReverse(0), 'reference axis missing')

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
            feature = check(self.doc.FeatureByPositionReverse(0), 'reference plane feature missing')
        return feature

    def component_entity(self, query):
        component = self.components[query['component']]
        model = check(component.GetModelDoc2(), 'component model is not loaded')
        entity = resolve(model, {k:v for k,v in query.items() if k != 'component'})
        return check(component.GetCorrespondingEntity(entity), 'component entity mapping failed')

    def add_mate(self, constraint):
        import pythoncom
        from win32com.client import VARIANT
        assembly = api_interface(self.doc, 'AssemblyDoc')
        # An insert constraint is concentric plus a coincident/distance mate.
        feature = None
        for concentric in ([True, False] if constraint['type'] == 'insert' else [False]):
            self.doc.ClearSelection2(True)
            for i, key in enumerate(('a', 'b')):
                select(self.doc, self.component_entity(constraint[key]), i > 0, 1)
            errors = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
            feature = assembly.AddMate5(*mate_arguments(constraint, concentric), errors)
            if errors.value:
                raise RuntimeError('SolidWorks AddMate5 error %s' % errors.value)
            check(feature, 'mate API returned no mate')
        return feature

    def assembly(self, op):
        doc = self.doc
        assembly = api_interface(doc, 'AssemblyDoc')
        if 'insert' in op:
            import pythoncom
            from win32com.client import VARIANT
            insertion = op['insert']
            name = insertion.get('name', insertion['recipe'])
            path = self.folder / (insertion['recipe'] + '.sldprt')
            errors = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
            warnings = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
            model = self.app.OpenDoc6(str(path), 1, 1, '', errors, warnings)
            if errors.value:
                raise RuntimeError('SolidWorks component OpenDoc6 error %s' % errors.value)
            model = check(model, 'component document unavailable')
            self.loaded.append(model.GetTitle())
            errors.value = 0
            check(self.app.ActivateDoc3(doc.GetTitle(), False, swRebuildActiveDoc, errors), 'assembly activation failed')
            if errors.value:
                raise RuntimeError('SolidWorks ActivateDoc3 error %s' % errors.value)
            component = check(assembly.AddComponent5(str(path), 0, '', False, '', 0, 0, 0), 'component insertion failed')
            transform = self.app.GetMathUtility().CreateTransform(double_array(placement(insertion.get('at','default'))))
            component.Transform2 = check(transform, 'component transform creation failed')
            self.components[name] = component
            self.component_state(component, {'grounded': insertion.get('grounded', False)})
            return component
        if 'constraint' in op:
            return self.add_mate(op['constraint'])
        if 'pattern' in op:
            pattern = op['pattern']
            directions = [pattern[k] for k in ('dir1','dir2') if k in pattern]
            axes = [self.world_axis(d['axis']) for d in directions]
            doc.ClearSelection2(True)
            component = self.components[pattern['component']]
            data = doc.SelectionManager.CreateSelectData()
            data.Mark = 1
            check(component.Select4(False, data, False), 'component pattern selection failed')
            for i, a in enumerate(axes):
                check(a.Select2(True, 2 if i == 0 else 4), 'component pattern axis selection failed')
            a = pattern['dir1']; b = pattern.get('dir2', {'count':1, 'spacing':0})
            return doc.FeatureManager.FeatureLinearPattern3(a['count'], a['spacing']*MM, b['count'], b['spacing']*MM,
                False, False, '', '', False, False)
        component = self.components[op['component']]
        self.component_state(component, op)
        return component

    def component_state(self, component, state):
        self.doc.ClearSelection2(True)
        if 'grounded' in state:
            assembly = api_interface(self.doc, 'AssemblyDoc')
            check(component.Select4(False, None, False), 'component selection failed')
            if state['grounded']:
                assembly.FixComponent()
            else:
                assembly.UnfixComponent()
        if 'visible' in state:
            component.Visible = 1 if state['visible'] else 0
        if 'suppressed' in state:
            # swComponentSuppressed=0, swComponentFullyResolved=2; return is an error code.
            if component.SetSuppression2(0 if state['suppressed'] else 2) != 0:
                raise RuntimeError('component suppression failed')

    def apply(self, op):
        global api_inputs, call_inputs
        api_inputs = json.dumps(op, sort_keys=True)
        call_inputs = ''
        doc, fm = self.doc, self.doc.FeatureManager
        kind = op['kind']
        if kind == 'assembly':
            feature = self.assembly(op)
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
                select(doc, edge, False, 1)
                options = 1 | 32 | (4 if op.get('transition') == 'straight' else 0)
                feature = fm.FeatureFillet3(options, 0, 0, 0, 1, 0, 0, radii, None, None, None, None, None, None)
            elif kind == 'app_specific':
                params = op['params']
                if op['op'] == 'sketch3d':
                    feature = self.sketch(dict(params, three_d=True))
                    # Container names are references used by subsequent features.
                    self.refs[params['name']] = feature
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
            elif kind == 'chamfer':
                select(doc, resolve(doc, op['edge']))
                if op.get('mode') == 'two_distances' and sw_major >= 34:
                    record_mitigation('chamfer-dd-both-slots')
                feature = fm.InsertFeatureChamfer(*chamfer_arguments(op, sw_major))
            elif kind == 'shell':
                for i, face in enumerate(op.get('remove_faces', [])):
                    select(doc, resolve(doc, face), i > 0, 1)
                doc.InsertFeatureShell(op['thickness']*MM, op.get('direction') == 'outside')
                feature = doc.FeatureByPositionReverse(0)
                if feature is None or feature.GetTypeName2() != 'Shell':
                    raise RuntimeError('shell API created no shell feature')
            elif kind == 'loft':
                for i, name in enumerate(op['profiles']):
                    check(self.reference(name).Select2(i > 0, 1), 'loft profile selection failed')
                feature = fm.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1,
                    True, True, False, 0, 0, 0, True, True, True, 0)
            elif kind == 'sweep':
                check(self.reference(op['profile']).Select2(False, 1), 'sweep profile selection failed')
                check(self.reference(op['path']).Select2(True, 4), 'sweep path selection failed')
                # Documented legacy signature, supported by SolidWorks 2018+.
                feature = fm.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0,
                    False, 0.0, 0.0, 0, 0, True, True, True, 0.0, True)
            else:
                raise NotScripted(kind)
            if feature is None and kind in ('fillet', 'fillet_variable', 'chamfer') and sw_major >= 34:
                raise RuntimeError(kind + ' API returned no feature' + selection_summary(doc))
        check(feature, kind + ' API returned no feature')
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
    # swSummInfoField_e: author=2, keywords=4, comment=5.
    # Indexed COM property puts are not Python item assignments on late binding.
    for field in (2, 4, 5):
        doc._oleobj_.Invoke(doc._oleobj_.GetIDsOfNames('SummaryInfo'), 0, 4, 0, field, '')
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


def safe_error(exc):
    # Template diagnostics intentionally include the paths the operator must fix.
    if isinstance(exc, TemplateError):
        return str(exc)
    # Other COM errors can contain unrelated personal paths.
    text = str(exc)
    text = re.sub(r'(?:[A-Za-z]:[\\/]|/)[^\s\"\']+', '<path>', text)
    return text


def write_results(folder, results):
    # Replace only after the complete new JSON has been written.
    pending = folder / 'results.json.tmp'
    pending.write_text(json.dumps(results, indent=2), encoding='utf-8')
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
                 **{'Err.Number': number, 'Err.Description': safe_error(exc)})
    with (folder / 'FixtureBuilder.log').open('a', encoding='utf-8') as stream:
        stream.write(json.dumps(entry) + '\n')


def run(app, output):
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
                    return run_quiet(app, output)
                finally:
                    app.SetUserPreferenceIntegerValue(swRebuildErrorAction, old_action)
            finally:
                app.SetUserPreferenceToggle(swWarnSaveUpdateErrors, old_warn)
        finally:
            app.SetUserPreferenceToggle(swShowErrorsEveryRebuild, old_rebuild)
    finally:
        app.SetUserPreferenceToggle(swInputDimValOnCreate, old_input)


def run_quiet(app, output):
    global current_identity, sw_major, api_inputs, call_inputs, mitigations
    api_inputs = call_inputs = ''
    revision = str(app.RevisionNumber())
    parts = revision.split('.')
    major = int(parts[0])
    sw_major = major
    version = str(major + 1992)
    build = '-'.join(re.sub(r'[^0-9A-Za-z_-]', '_', p) for p in parts[1:]) or '0'
    folder = pathlib.Path(output) / ('SolidWorks-%s-%s' % (version, build))
    folder.mkdir(parents=True, exist_ok=False)
    results = []
    write_results(folder, results)
    old_step = app.GetUserPreferenceIntegerValue(78)  # swStepAP
    try:
        check(app.SetUserPreferenceIntegerValue(78, 214), 'cannot set STEP AP214')
        for design in DESIGNS:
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
            try:
                if major < 26:
                    raise NotScripted('needs SolidWorks 2018+')
                preflight(design)
                is_assembly = any(o['kind'] == 'assembly' for o in design['ops'])
                for op in design['ops']:
                    if op['kind'] == 'assembly' and 'insert' in op:
                        dependency = op['insert']['recipe']
                        if not any(r['id'] == dependency and r['status'] == 'ok' for r in results):
                            raise NotScripted('assembly insert: component ' + dependency + ' was not built successfully')
                template = resolve_template(app, 'assembly' if is_assembly else 'part')
                doc = app.NewDocument(template, 0, 0.0, 0.0)
                if doc is None:
                    raise TemplateError('Template could not be opened. Paths tried: ' + template)
                # https://help.solidworks.com/2022/English/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IModelDoc2~ShowFeatureErrorDialog.html
                old_feature_errors = doc.ShowFeatureErrorDialog
                doc.ShowFeatureErrorDialog = False
                builder = Builder(app, doc, folder)
                for op in design['ops']:
                    builder.apply(op)
                check(doc.EditRebuild3(), 'rebuild failed')
                native = design['id'] + ('.sldasm' if is_assembly else '.sldprt')
                step_file = design['id'] + '.step'
                privacy(doc)
                save(doc, folder / native)
                privacy(doc)
                save(doc, folder / step_file)
                row.update(status='ok', files=[native, step_file])
            except NotScripted as exc:
                row.update(status='not_scripted', error=safe_error(exc))
            except Exception as exc:
                log_error(folder, exc)
                row.update(status='failed', error=diagnostic_error(exc))
            finally:
                row['seconds'] = round(time.perf_counter() - start, 4)
                results.append(row)
                write_results(folder, results)
                if doc is not None:
                    try:
                        try:
                            if old_feature_errors is not None:
                                doc.ShowFeatureErrorDialog = old_feature_errors
                        finally:
                            app.CloseDoc(doc.GetTitle())
                    except Exception as exc:
                        log_error(folder, exc)
                        row.update(status='failed', error=diagnostic_error(exc), files=[])
                        write_results(folder, results)
                if builder is not None:
                    for title in builder.loaded:
                        try:
                            app.CloseDoc(title)
                        except Exception as exc:
                            log_error(folder, exc)
                            row.update(status='failed', error=diagnostic_error(exc), files=[])
                            write_results(folder, results)
                if row['status'] != 'ok':
                    for extension in ('.sldprt', '.sldasm', '.step'):
                        try:
                            (folder / (design['id'] + extension)).unlink(missing_ok=True)
                        except Exception as exc:
                            log_error(folder, exc)
                            row.update(status='failed', error=diagnostic_error(exc), files=[])
                            write_results(folder, results)
                row['seconds'] = round(time.perf_counter() - start, 4)
                write_results(folder, results)
                log_mitigations(folder)
        archive = folder.with_suffix('.zip')
        with zipfile.ZipFile(archive, 'w', zipfile.ZIP_DEFLATED) as bundle:
            # Only this run's successful files; stale or failed partial files never enter the zip.
            names = ['results.json'] + [n for r in results for n in r['files']]
            if (folder / 'FixtureBuilder.log').exists():
                names.append('FixtureBuilder.log')
            for name in names:
                bundle.write(folder / name, folder.name + '/' + name)
    except Exception as exc:
        log_error(folder, exc)
        raise
    finally:
        app.SetUserPreferenceIntegerValue(78, old_step)
    return results


if __name__ == '__main__':
    import win32com.client
    application = win32com.client.Dispatch('SldWorks.Application')
    application.Visible = True
    run(application, sys.argv[1] if len(sys.argv) > 1 else '.')
'''


VB_RUNTIME = r'''Attribute VB_Name = "FixtureBuilder"
Option Explicit
' SolidWorks 2018+. Tools > Macro > New, import this .bas, run main.
' Fixture Builder version 2026.11.21.3 (SW 2026 compatibility).
Private Const BUILDER_VERSION As String = "2026.11.21.3"
' Requires Windows PowerShell for zip.
' Full template paths; empty means automatic discovery.
Private Const TEMPLATE_PART As String = ""
Private Const TEMPLATE_ASSEMBLY As String = ""
Private Const TEMPLATE_DRAWING As String = ""
' Output parent folder; empty uses Documents\\FixtureBuilder (created if missing). No prompts during a run.
Private Const OUTPUT_FOLDER As String = ""
SW_CONSTANT_DECLARATIONS
Private app As Object
Private doc As Object
Private refs As Object
Private lastFeature As Object
Private root As String
Private currentFolder As String
Private components As Object
Private loadedDocs As Collection
Private step As String
Private currentIdentity As String
Private resultRows As String
Private swMajor As Long
Private apiInputs As String
Private callInputs As String
Private entityModeSaved As Boolean
Private oldAddToDB As Boolean
Private mitigations As Object
Private primaryFailures As Object
Private fallbackSuccesses As Object
Private sketchPlane As String
Private matrixLogged As Boolean

Public Sub main()
    Dim revision As String, pieces As Variant, version As String, build As String
    Dim target As String, folder As String, i As Long
    Dim oldStep As Long, fs As Object, shell As Object, command As String, preferenceSet As Boolean
    Dim oldInput As Boolean, inputSaved As Boolean, oldRebuild As Boolean, rebuildSaved As Boolean
    Dim oldWarn As Boolean, warnSaved As Boolean, oldAction As Long, actionSaved As Boolean
    Dim finalMessage As String, fatalDescription As String, fatalStep As String
    Dim fatalNumber As Long, fatalLine As Long
    On Error GoTo Fatal
    currentIdentity = "setup"
    Set app = Application.SldWorks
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
    target = OUTPUT_FOLDER
    Set fs = CreateObject("Scripting.FileSystemObject")
    If Len(target) = 0 Then
        ' SolidWorks' working directory is often its install folder, which is not writable.
        target = fs.BuildPath(CreateObject("WScript.Shell").SpecialFolders("MyDocuments"), "FixtureBuilder")
        If Not fs.FolderExists(target) Then fs.CreateFolder target
    End If
    root = "SolidWorks-" & version & "-" & build
    folder = fs.BuildPath(target, root)
    ' Refuse reuse so failed partials or previous-run files cannot enter the zip.
    If fs.FolderExists(folder) Then Err.Raise 5, , "Output folder already exists"
    fs.CreateFolder folder
    oldStep = app.GetUserPreferenceIntegerValue(78)
    preferenceSet = True
    If Not app.SetUserPreferenceIntegerValue(78, 214) Then Err.Raise 5, , "Cannot set AP214"
    resultRows = ""
    WriteUtf8 fs.BuildPath(folder, "results.json"), "[]"
    AppendLog folder, "setup", "Fixture Builder " & BUILDER_VERSION, 0, 0, "SolidWorks revision " & revision
    For i = 0 To DESIGN_COUNT - 1
        RunDesign i, folder, version, build, CLng(pieces(0))
    Next i
    Set shell = CreateObject("WScript.Shell")
    command = "powershell.exe -NoProfile -NonInteractive -Command " & Chr$(34) & _
        "Compress-Archive -LiteralPath '" & Replace(folder, "'", "''") & _
        "' -DestinationPath '" & Replace(folder & ".zip", "'", "''") & "' -Force" & Chr$(34)
    If shell.Run(command, 0, True) <> 0 Then Err.Raise 5, , "Zip creation failed"
    finalMessage = "Created " & root & ".zip. See results.json and FixtureBuilder.log in " & folder
    GoTo Cleanup
Fatal:
    fatalLine = Erl: fatalNumber = Err.Number: fatalDescription = Err.Description: fatalStep = step
    finalMessage = fatalStep & " (line " & CStr(fatalLine) & "): " & fatalDescription
    On Error Resume Next
    If Len(folder) > 0 Then AppendLog folder, currentIdentity, fatalStep, fatalLine, fatalNumber, fatalDescription
    Resume Cleanup
Cleanup:
    On Error Resume Next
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
    If Len(finalMessage) > 0 Then MsgBox finalMessage
End Sub

Private Sub RunDesign(ByVal index As Long, ByVal folder As String, ByVal version As String, ByVal build As String, ByVal major As Long)
    Dim identity As String, status As String, message As String, files As String
    Dim started As Double, elapsed As Double, native As String, stepFile As String
    Dim fs As Object, title As Variant, template As String
    Dim oldFeatureErrors As Boolean, featureErrorsSaved As Boolean
    Dim resultRow As String, priorRows As String
    Dim failureLine As Long, failureNumber As Long, failureDescription As String, failureStep As String
    On Error GoTo Failed
    Set doc = Nothing
    Set loadedDocs = Nothing
    started = Timer
    identity = DesignId(index)
    currentIdentity = identity
    Set mitigations = CreateObject("Scripting.Dictionary")
    Set primaryFailures = CreateObject("Scripting.Dictionary")
    Set fallbackSuccesses = CreateObject("Scripting.Dictionary")
    matrixLogged = False
    apiInputs = "": callInputs = ""
    step = identity & ": preflight"
    status = "failed"
    files = "[]"
    currentFolder = folder
    message = Unsupported(index)
    If Len(message) = 0 Then message = MissingDependency(index, folder)
    If major < 26 Then message = "needs SolidWorks 2018+"
    If Len(message) > 0 Then
        status = "not_scripted"
        GoTo Finished
    End If
    Set refs = CreateObject("Scripting.Dictionary")
    Set components = CreateObject("Scripting.Dictionary")
    Set loadedDocs = New Collection
    Set lastFeature = Nothing
    template = ResolveTemplate(IIf(IsAssembly(index), "assembly", "part"))
    Set doc = app.NewDocument(template, 0, 0#, 0#)
    If doc Is Nothing Then Err.Raise 5, , "Template could not be opened. Paths tried: " & template
    oldFeatureErrors = doc.ShowFeatureErrorDialog
    featureErrorsSaved = True
    doc.ShowFeatureErrorDialog = False
    BuildDesign index
    If Not doc.EditRebuild3() Then Err.Raise 5, , "Rebuild failed"
    Set fs = CreateObject("Scripting.FileSystemObject")
    native = identity & IIf(IsAssembly(index), ".sldasm", ".sldprt")
    stepFile = identity & ".step"
    BlankProperties
    SaveFile fs.BuildPath(folder, native)
    BlankProperties
    SaveFile fs.BuildPath(folder, stepFile)
    status = "ok"
    files = "[" & Quote(native) & "," & Quote(stepFile) & "]"
    GoTo Finished
Failed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = step
    AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
    message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
    status = "failed"
    files = "[]"
    Resume Finished
Finished:
    On Error GoTo ReportFailed
    priorRows = resultRows
    If Len(priorRows) > 0 Then priorRows = priorRows & ","
    GoSub PersistRow
    On Error GoTo CleanupFailed
    EndEntity
    If status <> "ok" Then
        Set fs = CreateObject("Scripting.FileSystemObject")
        If fs.FileExists(fs.BuildPath(folder, identity & ".sldprt")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".sldprt")
        If fs.FileExists(fs.BuildPath(folder, identity & ".sldasm")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".sldasm")
        If fs.FileExists(fs.BuildPath(folder, identity & ".step")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".step")
    End If
    If Not doc Is Nothing Then
        If featureErrorsSaved Then doc.ShowFeatureErrorDialog = oldFeatureErrors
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
        ",""build"":" & Quote(build) & ",""mitigations"":" & MitigationJson() & ",""seconds"":" & Replace(Format$(elapsed, "0.0000"), ",", ".") & "}"
    resultRows = priorRows & resultRow
    WriteUtf8 folder & "\results.json", "[" & resultRows & "]"
    Return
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

Private Sub RecordMitigation(ByVal name As String, Optional ByVal primaryFailed As Boolean = False)
    If swMajor < 34 Then Exit Sub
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
    Print #channel, Format$(Now, "yyyy-mm-dd hh:nn:ss") & " builder=" & BUILDER_VERSION & " recipe=" & identity & _
        " step=" & failedStep & " Erl=" & CStr(lineNumber) & " Err.Number=" & CStr(errorNumber) & _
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
End Sub

Private Sub BlankProperties()
    Dim configs As Variant, config As Variant, manager As Object, name As Variant
    doc.SummaryInfo(2) = ""
    doc.SummaryInfo(4) = ""
    doc.SummaryInfo(5) = ""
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
    If InStr(text, "Paths tried: ") > 0 Then CleanError = text: Exit Function
    Set regex = CreateObject("VBScript.RegExp")
    regex.Global = True
    regex.Pattern = "([A-Za-z]:[\\/]|/)[^\s""']+"
    CleanError = regex.Replace(text, "<path>")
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
    Dim selected As Boolean, before As Long
    callInputs = callInputs & " append=" & CStr(append) & " mark=" & CStr(mark)
    Set data = doc.SelectionManager.CreateSelectData()
    data.Mark = mark
    If TypeOf entity Is SldWorks.SketchSegment Then
        Set sketchSegment = entity
        If Not sketchSegment.Select4(append, data) Then Err.Raise 5, , "Sketch segment selection failed"
    Else
        Set topology = entity
        If swMajor >= 34 Then
            selected = TryTopologySelect(topology, append, data)
        Else
            selected = topology.Select4(append, data)
        End If
        If Not selected Then
            If swMajor < 34 Then Err.Raise 5, , "Entity selection failed"
            RecordMitigation "select4->multiselect2", True
            before = 0
            If append Then before = doc.SelectionManager.GetSelectedObjectCount2(-1)
            If doc.Extension.MultiSelect2(Array(entity), append, data) <> 1 Then
                If Not AppendCountConfirms(append, before) Then Err.Raise 5, , "Entity selection failed (Select4 and MultiSelect2)"
            End If
            fallbackSuccesses("select4->multiselect2") = fallbackSuccesses("select4->multiselect2") + 1
        End If
    End If
End Sub

Private Function AppendCountConfirms(ByVal append As Boolean, ByVal before As Long) As Boolean
    ' Revision 34.4.0: an appended MultiSelect2 never returned 1 while the
    ' first, non-appended entity did. Accept it if the selection grew by one.
    Dim after As Long
    If Not append Then Exit Function
    RecordMitigation "multiselect2-append-count", True
    after = doc.SelectionManager.GetSelectedObjectCount2(-1)
    callInputs = callInputs & " selected-before=" & CStr(before) & " after=" & CStr(after)
    step = step & " selected-before=" & CStr(before) & " after=" & CStr(after)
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
    callInputs = kind & " point(m)=" & CStr(x) & "," & CStr(y) & "," & CStr(z) & " direction=" & CStr(nx) & "," & CStr(ny) & "," & CStr(nz)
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
            Set feature = doc.FeatureByPositionReverse(0)
            If Not feature.Select2(False, 0) Then Err.Raise 5, , "Offset plane selection failed"
        End If
    End If
    doc.SketchManager.InsertSketch True
    Require doc.SketchManager.ActiveSketch, "Sketch not active after InsertSketch"
End Sub

Private Function InsertComponent(ByVal recipe As String, ByVal name As String, ByVal transform As Variant, ByVal grounded As Boolean) As Object
    Dim path As String, model As Object, active As Object, component As Object, errors As Long, warnings As Long
    path = currentFolder & "\" & recipe & ".sldprt"
    Set model = app.OpenDoc6(path, 1, 1, "", errors, warnings)
    If errors <> 0 Then Err.Raise 5, , "SolidWorks component OpenDoc6 error " & CStr(errors)
    Require model, "Component unavailable"
    loadedDocs.Add model.GetTitle()
    Set active = app.ActivateDoc3(doc.GetTitle(), False, swRebuildActiveDoc, errors)
    Require active, "Assembly activation failed"
    If errors <> 0 Then Err.Raise 5, , "SolidWorks ActivateDoc3 error " & CStr(errors)
    Set component = AssemblyDocument(doc).AddComponent5(path, 0, "", False, "", 0#, 0#, 0#)
    Require component, "Component insertion failed"
    Set component.Transform2 = app.GetMathUtility().CreateTransform(DoubleValues(transform))
    Set components(name) = component
    Ground component, grounded
    Set InsertComponent = component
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

Private Function ComponentGeom(ByVal componentName As String, ByVal kind As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim assemblyDoc As Object, component As Object, entity As Object, message As String
    Set assemblyDoc = doc
    On Error GoTo Failed
    Set component = components(componentName)
    Set doc = component.GetModelDoc2()
    Require doc, "Component model is not loaded"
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

Private Function CreateMate(ByVal kind As Long, ByVal alignment As Long, ByVal flip As Boolean, ByVal distance As Double, ByVal upper As Double, ByVal lower As Double, ByVal numerator As Double, ByVal denominator As Double, ByVal angle As Double, ByVal angleUpper As Double, ByVal angleLower As Double, ByVal positioning As Boolean, ByVal lockRotation As Boolean, ByVal width As Long) As Object
    Dim errors As Long
    Set CreateMate = AssemblyDocument(doc).AddMate5(kind, alignment, flip, distance, upper, lower, numerator, denominator, angle, angleUpper, angleLower, positioning, lockRotation, width, errors)
    If errors <> 0 Then Err.Raise 5, , "SolidWorks AddMate5 error " & CStr(errors)
    Require CreateMate, "Mate API returned no mate"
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
        Set feature = doc.FeatureByPositionReverse(0)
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
    Set WorldAxis = doc.FeatureByPositionReverse(0)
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
    If swMajor >= 34 Then
        ' Own the coordinates before another COM math call; do not retain its array.
        values = point.ArrayData
        RecordMitigation "arraydata-copy-always"
        If CDbl(values(0)) = 0# And CDbl(values(1)) = 0# And CDbl(values(2)) = 0# And (x <> 0# Or y <> 0# Or z <> 0#) Then
            LocalPoint = RecoverLocalPoint(x, y, z, sketchTransform)
        Else
            LocalPoint = Array(CDbl(values(0)), CDbl(values(1)), CDbl(values(2)))
        End If
    Else
        LocalPoint = point.ArrayData
    End If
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
    If swMajor < 34 Then Exit Sub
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


def _vb_geom(selector):
    kind = next(k for k in ('face','edge') if k in selector)
    query = selector[kind]
    p = query['contains' if kind == 'face' else 'through']
    if 'tangent' in query:
        n = query['tangent']
    else:
        direction = query['normal' if kind == 'face' else 'dir']
        n = [(-1 if direction.startswith('-') else 1) if a == direction[-1] else 0 for a in 'XYZ']
    args = [kind] + [x*.001 for x in p] + n
    if 'component' in selector:
        return 'ComponentGeom(' + ', '.join(map(_vb, [selector['component']] + args)) + ')'
    return 'Geom(' + ', '.join(map(_vb, args)) + ')'


def _vb_ops(ops, helpers):
    lines = []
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
                        lines += ['    Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#',
                                  '    Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#']
                elif typ == 'circle':
                    local('c', 'p')
                    lines.append('    Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), ' + _vb(ent['r']*.001) + ')')
                    if op.get('dims', True):
                        lines.append('    Dimension segment, ' + _vb(ent['r']*.002) + ', p(0) + 0.01, p(1) + 0.01, p(2)')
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
            lines += ['    doc.ClearSelection2 True', '    doc.SketchManager.' + ('Insert3DSketch' if op.get('three_d') else 'InsertSketch') + ' True', '    Set feature = doc.FeatureByPositionReverse(0)']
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
        elif kind == 'assembly':
            if 'insert' in op:
                insertion = op['insert']
                name = insertion.get('name', insertion['recipe'])
                values = helpers['placement'](insertion.get('at','default'))
                lines.append('    transform = Array(' + ', '.join(map(_vb, values)) + ')')
                lines.append('    Set feature = InsertComponent(' + _vb(insertion['recipe']) + ', ' + _vb(name) + ', transform, ' + _vb(insertion.get('grounded', False)) + ')')
            elif 'constraint' in op:
                constraint = op['constraint']
                for concentric in ([True, False] if constraint['type'] == 'insert' else [False]):
                    lines.append('    doc.ClearSelection2 True')
                    for i, key in enumerate(('a','b')):
                        lines.append('    Pick ' + _vb_geom(constraint[key]) + ', ' + _vb(i > 0) + ', 1')
                    lines.append('    Set feature = CreateMate(' + ', '.join(map(_vb,helpers['mate_arguments'](constraint, concentric))) + ')')
            elif 'pattern' in op:
                pattern = op['pattern']
                directions = [pattern[k] for k in ('dir1','dir2') if k in pattern]
                for i, direction in enumerate(directions):
                    lines.append('    Set axis%d = WorldAxis(%s)' % (i+1, ', '.join(map(_vb,helpers['axis'](direction['axis'])))))
                lines += ['    doc.ClearSelection2 True', '    Set feature = components(' + _vb(pattern['component']) + ')', '    Set data = doc.SelectionManager.CreateSelectData()', '    data.Mark = 1', '    If Not feature.Select4(False, data, False) Then Err.Raise 5, , "Component pattern selection failed"']
                for i in range(len(directions)):
                    lines.append('    If Not axis%d.Select2(True, %d) Then Err.Raise 5, , "Component pattern axis selection failed"' % (i+1, 2 if i == 0 else 4))
                a = pattern['dir1']; b = pattern.get('dir2', {'count':1,'spacing':0})
                args = [a['count'],a['spacing']*.001,b['count'],b['spacing']*.001,False,False,'','',False,False]
                lines.append('    Set feature = doc.FeatureManager.FeatureLinearPattern3(' + ', '.join(map(_vb,args)) + ')')
            else:
                lines.append('    Set feature = components(' + _vb(op['component']) + ')')
                if 'grounded' in op:
                    lines.append('    Ground feature, ' + _vb(op['grounded']))
                if 'visible' in op:
                    lines.append('    feature.Visible = ' + str(1 if op['visible'] else 0))
                if 'suppressed' in op:
                    lines.append('    If feature.SetSuppression2(' + str(0 if op['suppressed'] else 2) + ') <> 0 Then Err.Raise 5, , "Component suppression failed"')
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
            lines.append('    Pick segment, False, 1')
            options = 1 | 32 | (4 if op.get('transition') == 'straight' else 0)
            lines.append('    Set feature = doc.FeatureManager.FeatureFillet3(' + str(options) + ', 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)')
        elif kind == 'app_specific' and op['op'] == 'appearance':
            params = op['params']; target = params.get('target','part')
            expression = 'PartDocument(doc)' if target == 'part' else ('components(' + _vb(target['component']) + ')' if 'component' in target else _vb_geom(target))
            rgb = {'red':(1,0,0), 'green':(0,1,0), 'blue':(0,0,1)}[params['color']]
            lines += ['    Set support = ' + expression,
                      '    support.MaterialPropertyValues = DoubleValues(Array(' + ', '.join(map(_vb, (*rgb,.3,.8,.3,.3,0,0))) + '))',
                      '    doc.GraphicsRedraw2', '    Set feature = lastFeature']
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
        elif kind == 'fillet':
            for i, edge in enumerate(op['edges']):
                lines.append('    Pick ' + _vb_geom(edge) + ', ' + _vb(i > 0) + ', 1')
            lines.append('    Set feature = doc.FeatureManager.FeatureFillet3(195, ' + _vb(op['r']*.001) + ', 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)')
        elif kind == 'chamfer':
            lines.append('    Pick ' + _vb_geom(op['edge']) + ', False, 0')
            args = helpers['chamfer_arguments'](op)
            legacy = '    Set feature = doc.FeatureManager.InsertFeatureChamfer(' + ', '.join(map(_vb,args)) + ')'
            if op.get('mode') == 'two_distances':
                current = helpers['chamfer_arguments'](op, 34)
                lines += ['    If swMajor >= 34 Then', '        RecordMitigation "chamfer-dd-both-slots"',
                          '        Set feature = doc.FeatureManager.InsertFeatureChamfer(' + ', '.join(map(_vb,current)) + ')',
                          '    Else', '    ' + legacy, '    End If']
            else:
                lines.append(legacy)
        elif kind == 'shell':
            for i, face in enumerate(op.get('remove_faces', [])):
                lines.append('    Pick ' + _vb_geom(face) + ', ' + _vb(i > 0) + ', 1')
            lines += ['    doc.InsertFeatureShell ' + _vb(op['thickness']*.001) + ', ' + _vb(op.get('direction') == 'outside'),
                      '    Set feature = doc.FeatureByPositionReverse(0)',
                      '    Require feature, "Shell API created no feature"',
                      '    If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"']
        elif kind == 'loft':
            for i, name in enumerate(op['profiles']):
                lines += ['    Set feature = Ref(' + _vb(name) + ')', '    If Not feature.Select2(' + _vb(i > 0) + ', 1) Then Err.Raise 5, , "Loft selection failed"']
            lines.append('    Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)')
        elif kind == 'sweep':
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
        if kind in ('fillet', 'fillet_variable', 'chamfer'):
            lines.append('    If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()')
        lines.append('    Remember ' + _vb(op.get('name',op.get('id',str(index)))) + ', feature')
    guarded = []
    for line in lines:
        if '= doc.SketchManager.Create' in line:
            arguments = line.split('(', 1)[1].rsplit(')', 1)[0].split(', ')
            guarded.append('    callInputs = "coordinates(m)=" & ' + ' & "," & '.join('CStr(' + a + ')' for a in arguments))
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

def emit(spec):
    """Return generated artifact text only; the shared CLI owns writing dist."""
    designs = _designs(spec)
    scope = {'SUPPORTED_NAMES': sorted(SUPPORTED_OPS), 'DESIGNS': designs, '__name__': 'solidworks_preflight', **SW_CONSTANTS}
    try:
        from .solidworks_diagnostics import instrument_python, instrument_vba
    except ImportError:
        from solidworks_diagnostics import instrument_python, instrument_vba
    python_runtime = instrument_python(PY_RUNTIME)
    exec(python_runtime, scope)
    reasons = []
    bodies = []
    for i, design in enumerate(designs):
        try:
            scope['preflight'](design)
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
    vb = VB_RUNTIME.replace('DESIGN_COUNT', str(len(designs)))
    vb = vb.replace('SW_CONSTANT_DECLARATIONS', '\n'.join('Private Const %s As Long = %d' % pair for pair in SW_CONSTANTS.items()))
    vb += '\nPrivate Function DesignId(ByVal index As Long) As String\n    Select Case index\n' + ids + '\n    End Select\nEnd Function\n'
    vb += '\nPrivate Function Unsupported(ByVal index As Long) As String\n    Select Case index\n' + '\n'.join(reasons) + '\n    End Select\nEnd Function\n'
    vb += '\nPrivate Sub BuildDesign(ByVal index As Long)\n    Select Case index\n' + '\n'.join(bodies) + '\n    End Select\nEnd Sub\n'
    vb += '\nPrivate Function IsAssembly(ByVal index As Long) As Boolean\n    Select Case index\n'
    for i, design in enumerate(designs):
        vb += '        Case %d: IsAssembly = %s\n' % (i, _vb(any(o['kind'] == 'assembly' for o in design['ops'])))
    vb += '    End Select\nEnd Function\n'
    vb += '\nPrivate Function MissingDependency(ByVal index As Long, ByVal folder As String) As String\n    Select Case index\n'
    for i, design in enumerate(designs):
        vb += '        Case %d\n' % i
        for op in design['ops']:
            if op['kind'] == 'assembly' and 'insert' in op and 'recipe' in op['insert']:
                dependency = op['insert']['recipe']
                vb += '            If Len(Dir$(folder & "\\" & %s)) = 0 Then MissingDependency = %s\n' % (_vb(dependency+'.sldprt'), _vb('assembly insert: component '+dependency+' was not built successfully'))
    vb += '    End Select\nEnd Function\n'
    for i, design in enumerate(designs):
        body = '' if reasons[i] != '        Case %d: Unsupported = ""' % i else _vb_ops(design['ops'], scope)
        vb += '\nPrivate Sub Build%d()\n' % i
        # Emit only used declarations, keeping the structural lint meaningful.
        declarations = {'data':'Object', 'feature':'Object', 'active':'Object', 'segment':'Object', 'segments':'Variant', 'p':'Variant', 'q':'Variant', 'middle':'Variant', 'support':'Object', 'radii':'Variant', 'axis1':'Object', 'axis2':'Object', 'transform':'Variant'}
        import re
        for name, typ in declarations.items():
            if re.search(r'\b' + name + r'\b', body, re.I):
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
