"""Solid Edge drawings (Draft documents): turn a drawing recipe into the plain data the emitted builder reads.

A drawing recipe shows a model: a Fusion model recipe (F01a, F04a, F10a), an Inventor-list model recipe (D04a, D06a) or a
part given inside the recipe (D09). The model is built first and saved beside the drawing, then the .dft is made on it.
Everything here is pure data; the Solid Edge calls are in solidedge_draft.vb, which is read into the emitted module.
"""
import copy

def _model_ops(name, lookup):
    if name not in lookup:
        raise ValueError('drawing model ' + name + ' is not defined by any spec')
    return lookup[name]['ops']


def parts_of(name, ops):
    """[(file stem, ops)] of the parts a model is made of (an assembly: one per component)."""
    if ops and ops[0].get('type') == 'assembly':
        return [(name + '-' + o['component']['name'], o['component']['ops']) for o in ops if o.get('type') == 'assembly']
    return [(name, ops)]


def normalize(design, lookup):
    """The drawing data of one design: models, sheets, title block, export and the later edit of D09."""
    models, sheets = {}, []
    export = edit = None
    update = False
    title_block = 'default'
    for o in design['ops']:
        kind = o['type']
        if kind == 'app_specific' and o['op'] == 'external_design':
            models[o['params']['name']] = copy.deepcopy(o['params']['ops'])
        elif kind == 'app_specific' and o['op'] == 'edit_external_design':
            edit = copy.deepcopy(o['params'])
        elif kind == 'drawing' and o.get('update'):
            update = True
        elif kind == 'drawing':
            if o.get('title_block') is not None:
                title_block = copy.deepcopy(o['title_block'])
            if o.get('export'):
                export = copy.deepcopy(o['export'])
            previous = sheets[-1] if sheets else None
            for s in (o.get('sheets') or [o]):
                number = s.get('sheet') if isinstance(s.get('sheet'), int) else len(sheets) + 1
                size = s.get('size') or (o['sheet'] if isinstance(o.get('sheet'), str) else previous['size'] if previous else 'A4')
                orientation = s.get('orientation') or (previous['orientation'] if previous else 'landscape')
                views = copy.deepcopy(s.get('views') or [])
                model = s.get('model') or o.get('model') or next((v['model'] for v in views if v.get('model')), previous['model'] if previous else None)
                sheet = dict(number=number, size=size, orientation=orientation, model=model, views=views,
                             dimensions=copy.deepcopy(s.get('dimensions') or []), note=copy.deepcopy(s.get('note')),
                             parts_list=copy.deepcopy(s.get('parts_list')), balloons=list(s.get('balloons') or []),
                             centerlines=copy.deepcopy(s.get('centerlines') or []))
                sheets.append(sheet)
                previous = sheet
    names = []
    for sheet in sheets:
        if sheet['model'] and sheet['model'] not in names:
            names.append(sheet['model'])
    built = []
    for name in names:
        ops = models.get(name) or _model_ops(name, lookup)
        stem = design['id'] + '-' + name if name in models else name
        bbox = None if name in models else (lookup[name].get('expect') or {}).get('bbox')
        model = dict(name=name, stem=stem, bbox=bbox, kind='assembly' if ops and ops[0].get('type') == 'assembly' else 'part', ops=ops,
                     file=stem + ('.asm' if ops and ops[0].get('type') == 'assembly' else '.par'), parts=[dict(id=i, ops=p) for i, p in parts_of(stem, ops)])
        if model['kind'] == 'assembly':
            model['components'] = components_of(model)
            if model['bbox'] is None:
                model['bbox'] = assembly_bbox(model)
        built.append(model)
    for sheet in sheets:
        # A section line is placed from the left edge of the base view when the model is not centered on x = 0 (the view origin is not known there).
        bbox = next((m['bbox'] for m in built if m['name'] == sheet['model']), None)
        kind = next((m['kind'] for m in built if m['name'] == sheet['model']), 'part')
        if bbox and kind == 'part' and any(v['type'] == 'section' for v in sheet['views']) and abs(bbox[0][0] + bbox[1][0]) > 1e-9:
            sheet['x_min'] = bbox[0][0]
        # A dimension between two points that are not an edge of the bounding box (a hole center, an inner wall) is placed by
        # position: the builder maps both points into each view and picks the circle or edge there. Measured on Solid Edge 2026
        # (our Solid Edge test PC, 2026-11-26): a view's 2D coordinates are the model's own, centered on its bounding box.
        for d in sheet['dimensions']:
            if bbox and 'between' in d and sheet['model'] != 'D04a' and not _on_bbox_edge(d['between'][0], d['between'][1], bbox):
                d['by_position'] = True
                d['centre'] = [(bbox[0][k] + bbox[1][k]) / 2 for k in range(3)]
    return dict(models=built, sheets=sheets, title_block=title_block, export=export, edit=edit, update=update)


def _extrusion_bbox(ops):
    """The box (mm) of a part that is one XY sketch (rectangles, circles) extruded straight up, else None."""
    if len(ops) != 2 or ops[0].get('type') != 'sketch' or ops[0].get('plane') != 'XY' or ops[1].get('type') != 'extrude':
        return None
    e = ops[1]
    if set(e) - {'type', 'profile', 'distance', 'direction', 'op', 'extent'} or e.get('profile') != 'last':
        return None
    if e.get('direction') != '+' or e.get('extent') != 'distance' or e.get('op') != 'new':
        return None
    lo, hi = [float('inf')] * 2, [float('-inf')] * 2
    for ent in ops[0]['entities']:
        if ent.get('construction'):
            return None
        if ent['type'] == 'rect_center':
            pts = [(ent['c'][0] - ent['w'] / 2, ent['c'][1] - ent['h'] / 2), (ent['c'][0] + ent['w'] / 2, ent['c'][1] + ent['h'] / 2)]
        elif ent['type'] == 'rect_2pt':
            pts = [tuple(ent['p1'][:2]), tuple(ent['p2'][:2])]
        elif ent['type'] == 'circle':
            pts = [(ent['c'][0] - ent['r'], ent['c'][1] - ent['r']), (ent['c'][0] + ent['r'], ent['c'][1] + ent['r'])]
        else:
            return None
        for x, y in pts:
            lo = [min(lo[0], x), min(lo[1], y)]; hi = [max(hi[0], x), max(hi[1], y)]
    return [[lo[0], lo[1], 0], [hi[0], hi[1], e['distance']]]


def assembly_bbox(model):
    """The box (mm) of an assembly whose components are all simple straight extrusions, placed without rotation, else None."""
    lo, hi = [float('inf')] * 3, [float('-inf')] * 3
    names = [c['name'] for c in model['components']]
    if len(names) != len(set(names)):
        return None
    joints = [o for o in model['ops'] if o.get('type') == 'app_specific' and o.get('op') == 'joint']
    # components_of reads one joint's 'at' points only: an offset, an angle or more joints would place parts it does not model
    if len(joints) > 1 or any((j.get('params') or {}).get(k) for j in joints for k in ('offset_z', 'angle')):
        return None
    places = {c['name']: c['at'] for c in model['components']}
    for o in model['ops']:
        if o.get('type') != 'assembly':
            continue
        c = o['component']
        box = _extrusion_bbox(c.get('ops') or [])
        if box is None or c['name'] not in places:
            return None
        at = places[c['name']]
        for k in range(3):
            lo[k] = min(lo[k], box[0][k] + at[k]); hi[k] = max(hi[k], box[1][k] + at[k])
    return [lo, hi] if lo[0] != float('inf') else None


def components_of(model):
    """The assembly components of a model: name, file stem, position (mm) and whether it is grounded."""
    out = []
    joint = {}
    for o in model['ops']:
        if o.get('type') == 'app_specific' and o.get('op') == 'joint':
            joint = o['params']
    for o in model['ops']:
        if o.get('type') == 'assembly':
            c = o['component']
            at = [0, 0, 0]
            for side in ('a', 'b'):
                end = joint.get(side) or {}
                if end.get('component') == c['name'] and not c.get('grounded'):
                    other = joint['b' if side == 'a' else 'a']
                    at = [other['at'][k] - end['at'][k] for k in range(3)]
            out.append(dict(name=c['name'], file=model['name'] + '-' + c['name'] + '.par', at=at, grounded=bool(c.get('grounded'))))
    return out


def _on_bbox_edge(p, q, bbox):
    """True when the segment p-q is an edge of the bounding box (both ends at its corners, differing along one axis)."""
    lo, hi = bbox
    corner = lambda pt: all(abs(pt[i] - lo[i]) < 1e-6 or abs(pt[i] - hi[i]) < 1e-6 for i in range(3))
    return corner(p) and corner(q) and sum(abs(p[i] - q[i]) > 1e-6 for i in range(3)) == 1


def dimension_why(spec, model_name, bbox):
    """'' when a dimension between two model points can be made: a bounding-box edge by length, other points by position; else the reason."""
    if spec.get('text_position', 'default') != 'default':
        return 'Text placement is unproven in Solid Edge: SetTextOffsets is accepted but GetTextOffsets reads 0,0 afterwards. BreakPosition and TrackDistance have reflected setters, but their left, right, above and radial text-placement semantics have not been measured; TextPosition is absent from the supplied signatures.'
    if 'between' not in spec or model_name == 'D04a':
        return ''
    p, q = spec['between']
    if not bbox:
        return ('the dimension ' + str(spec.get('value')) + ' between ' + str(p) + ' and ' + str(q) + ': no bounding box is known for an assembly, '
                'so this builder cannot tell whether the points are an edge of it, and it picks view edges by length only')
    # an edge of the bounding box is picked by length; any other pair of points by position (see normalize), along one axis only
    if sum(abs(p[i] - q[i]) > 1e-6 for i in range(3)) > 1:
        return ('the dimension ' + str(spec.get('value')) + ' between ' + str(p) + ' and ' + str(q) + ' runs along more than one axis: '
                'this builder places dimensions between points along one model axis only')
    return ''


def supported(sheet, models=()):
    """'' when the views, dimensions and extras of a sheet are ones this builder makes, else the reason."""
    for v in sheet['views']:
        for key, label in (('hidden_lines', 'hidden-line display'), ('tangent_edges', 'tangent-edge display'), ('hidden_edge', 'individual edge visibility')):
            if key in v:
                return ('Unmeasured ' + label + ': no grounded setter or save/reopen readback in the supplied signature inventory or drawing probes. '
                        'The display probe failed before creating its part view; this builder refuses to guess a display API.')
        if v['type'] not in ('base', 'projected', 'section', 'detail', 'iso'):
            return 'drawing view type ' + str(v['type']) + ' is not made by this builder'
    bbox = next((m.get('bbox') for m in models if m['name'] == sheet['model']), None)
    for d in sheet['dimensions']:
        if d['type'] not in ('linear', 'aligned', 'radius', 'diameter', 'angle'):
            return 'drawing dimension type ' + str(d['type']) + ' is not made by this builder'
        why = dimension_why(d, sheet['model'], bbox)
        if why:
            return why
    return ''
