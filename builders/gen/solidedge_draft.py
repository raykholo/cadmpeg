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
        model = dict(name=name, stem=stem, kind='assembly' if ops and ops[0].get('type') == 'assembly' else 'part', ops=ops,
                     file=stem + ('.asm' if ops and ops[0].get('type') == 'assembly' else '.par'), parts=[dict(id=i, ops=p) for i, p in parts_of(stem, ops)])
        if model['kind'] == 'assembly':
            model['components'] = components_of(model)
        built.append(model)
    return dict(models=built, sheets=sheets, title_block=title_block, export=export, edit=edit, update=update)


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


def supported(sheet):
    """'' when the views, dimensions and extras of a sheet are ones this builder makes, else the reason."""
    for v in sheet['views']:
        if v['type'] not in ('base', 'projected', 'section', 'detail'):
            return 'drawing view type ' + str(v['type']) + ' is not made by this builder'
    for d in sheet['dimensions']:
        if d['type'] not in ('linear', 'aligned', 'radius', 'angle'):
            return 'drawing dimension type ' + str(d['type']) + ' is not made by this builder'
    return ''
