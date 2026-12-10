"""Standard-library spec loading, validation, twin expansion and emitter coverage."""
from __future__ import annotations
import copy
import importlib.util
import json
from pathlib import Path

BUILDERS = Path(__file__).resolve().parents[1]
APPS = ('alibre', 'fusion', 'inventor', 'nx', 'onshape', 'solidedge', 'solidworks')
OP_TYPES = frozenset(('sketch extrude revolve hole fillet fillet_variable chamfer '
                     'pattern_rect pattern_circ shell loft sweep thread sheetmetal '
                     'assembly drawing app_specific').split())


def _check(value, schema, root, path='$'):
    """Validate the JSON Schema subset used by schema.json, without dependencies."""
    if '$ref' in schema:
        target = root
        for key in schema['$ref'].removeprefix('#/').split('/'):
            target = target[key]
        return _check(value, target, root, path)
    if 'oneOf' in schema:
        matches = 0
        for option in schema['oneOf']:
            try:
                _check(value, option, root, path)
                matches += 1
            except ValueError:
                pass
        if matches != 1:
            raise ValueError(f'{path}: expected exactly one schema alternative')
    kinds = {'object': dict, 'array': list, 'string': str, 'boolean': bool,
             'integer': int, 'number': (int, float), 'null': type(None)}
    if 'type' in schema:
        names = schema['type'] if isinstance(schema['type'], list) else [schema['type']]
        if not any(isinstance(value, kinds[n]) and not
                   (isinstance(value, bool) and n in ('integer', 'number')) for n in names):
            raise ValueError(f'{path}: expected {names}')
    if 'const' in schema and value != schema['const']:
        raise ValueError(f'{path}: expected {schema["const"]!r}')
    if 'enum' in schema and value not in schema['enum']:
        raise ValueError(f'{path}: invalid enum {value!r}')
    if isinstance(value, dict):
        for key in schema.get('required', []):
            if key not in value:
                raise ValueError(f'{path}: missing {key}')
        props = schema.get('properties', {})
        for key, item in value.items():
            if key in props:
                _check(item, props[key], root, path+'.'+key)
            elif schema.get('additionalProperties') is False:
                raise ValueError(f'{path}: unknown field {key}')
            elif isinstance(schema.get('additionalProperties'), dict):
                _check(item, schema['additionalProperties'], root, path+'.'+key)
        if len(value) < schema.get('minProperties', 0):
            raise ValueError(f'{path}: too few properties')
    if isinstance(value, list):
        if len(value) < schema.get('minItems', 0) or len(value) > schema.get('maxItems', float('inf')):
            raise ValueError(f'{path}: invalid array length')
        for i, item in enumerate(value):
            _check(item, schema.get('items', {}), root, f'{path}[{i}]')
    if isinstance(value, str):
        import re
        if len(value) < schema.get('minLength', 0) or ('pattern' in schema and not re.search(schema['pattern'], value)):
            raise ValueError(f'{path}: invalid string')
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        import math
        if not math.isfinite(value) or value < schema.get('minimum', -float('inf')):
            raise ValueError(f'{path}: invalid number')


def resolve_variant(spec, recipe_id, variant='a'):
    """Return a detached, expanded operation list, checking references and cycles."""
    by_id = {r['id']: r for r in spec['recipes']}
    cache = {}
    def expand(rid, letter, active=()):
        key = rid+letter
        if key in active:
            raise ValueError('cyclic recipe inheritance: '+key)
        if key in cache:
            return copy.deepcopy(cache[key])
        try:
            recipe = by_id[rid]
            v = recipe['variants'][letter]
        except KeyError as exc:
            raise ValueError('unknown design: '+key) from exc
        if v.get('from'):
            earlier = list(recipe['variants'])
            if v['from'] not in earlier or earlier.index(v['from']) >= earlier.index(letter):
                raise ValueError('twin must inherit an earlier variant: '+key)
            ops = expand(rid, v['from'], active+(key,))
        elif v.get('base', recipe.get('base')):
            base = v.get('base', recipe.get('base'))
            ops = expand(base[:-1], base[-1], active+(key,))
        else:
            ops = []
        for edit in v.get('edit', []):
            index = edit.get('index')
            if index is None:
                indices = [i for i, o in enumerate(ops) if o.get('name') == edit.get('name')]
                if len(indices) != 1:
                    raise ValueError('ambiguous or absent operation name: '+key)
                index = indices[0]
            if isinstance(index, bool) or not isinstance(index, int) or not 0 <= index < len(ops):
                raise ValueError('operation index out of range: '+key)
            if edit.get('delete'):
                del ops[index]
            elif edit.get('suppress'):
                ops[index]['suppressed_in_tree'] = True    # stays in the tree; an emitter that cannot suppress refuses the design
            elif 'replace' in edit:
                ops[index] = copy.deepcopy(edit['replace'])
            else:
                ops[index].update(copy.deepcopy(edit['set']))
        ops.extend(copy.deepcopy(v.get('ops', [])))
        cache[key] = ops
        return copy.deepcopy(ops)
    return expand(recipe_id, variant)


SUPPRESSED_REASON = 'suppressing a feature (left in the tree) is not in this builder yet'


def suppressed_reason(ops):
    """The refusal for a design with a suppressed operation (an edit {suppress: true}), or ''. A builder that decides from the
    operations must call this first: building the operation would make the feature it was told to suppress."""
    return SUPPRESSED_REASON if any(isinstance(o, dict) and o.get('suppressed_in_tree') for o in ops or []) else ''


def iter_recipes(spec):
    """Yield every design in booklet order, including unsupported designs."""
    for recipe in spec['recipes']:
        for letter, variant in recipe['variants'].items():
            result = copy.deepcopy(recipe)
            result.pop('variants')
            result.update(id=recipe['id']+letter, recipe_id=recipe['id'], variant=letter,
                          ops=resolve_variant(spec, recipe['id'], letter),
                          expect=copy.deepcopy(recipe.get('expect', {}).get(letter, {})),
                          scripted=variant.get('scripted', recipe['scripted']),
                          why_not=variant.get('why_not', recipe.get('why_not', '')))
            yield result


def _validate_ops(ops, schema, path):
    for i, operation in enumerate(ops):
        here = f'{path}.ops[{i}]'
        _check(operation, schema['$defs']['operation'], schema, here)
        kind = operation['type']
        required = []
        if kind == 'sketch':
            if not ('plane' in operation or 'on_face' in operation):
                raise ValueError(here+': sketch requires a plane or face')
        if kind == 'extrude' and operation['extent'] == 'distance':
            required = ['distance']
        if kind == 'hole':
            required = {'counterbore': ['cb_dia', 'cb_depth'],
                        'countersink': ['cs_dia', 'cs_angle']}.get(operation['hole_type'], [])
            if not operation.get('through_all') and 'depth' not in operation and 'to_face' not in operation:
                raise ValueError(here+': hole requires a depth or end face')
        if kind == 'fillet' and 'groups' not in operation:
            required = ['edges', 'r']
        if kind == 'chamfer':
            if not ('edge' in operation or 'edges' in operation):
                raise ValueError(here+': chamfer requires edges')
            required = {'two_distances': ['d2'], 'distance_angle': ['angle']}.get(operation['mode'], [])
        for key in required:
            if key not in operation:
                raise ValueError(here+': missing '+key)
        def nested(value):
            if isinstance(value, dict):
                for key, child in value.items():
                    if key == 'ops' and isinstance(child, list):
                        _validate_ops(child, schema, here)
                    else:
                        nested(child)
            elif isinstance(value, list):
                for child in value:
                    nested(child)
        nested(operation)


ANSWER_KEY_EXCEPTIONS = frozenset({('onshape', 'S02i')})


def validate_spec(spec):
    schema = json.loads((BUILDERS/'spec/schema.json').read_text())
    _check(spec, schema, schema)
    seen = set()
    for r in spec['recipes']:
        if r['id'] in seen:
            raise ValueError('duplicate recipe: '+r['id'])
        seen.add(r['id'])
        if r['app'] != spec['app']:
            raise ValueError('recipe app differs from document app')
        if not r['scripted'] and not r.get('why_not', '').strip():
            raise ValueError('not scripted recipe requires why_not')
        import re
        if list(r['variants'])[0] != 'a':
            raise ValueError('first variant must be a')
        if set(r['expect']) - set(r['variants']):
            raise ValueError('expectation for an absent twin')
        for letter, v in r['variants'].items():
            if not re.fullmatch('[a-z]', letter):
                raise ValueError('variant must be a lowercase letter')
            for edit in v.get('edit', []):
                if len(set(edit) & {'index', 'name'}) != 1:
                    raise ValueError('edit requires exactly one index or name')
                if len(set(edit) & {'set', 'replace', 'delete', 'suppress'}) != 1:
                    raise ValueError('edit requires exactly one action')
            if not v.get('scripted', True) and not v.get('why_not', r.get('why_not', '')).strip():
                raise ValueError('not scripted twin requires why_not')
            if 'answer_key' in v:
                # The one per-app answer-key exception (schema.md): Onshape S02i builds the default bend transition.
                if (spec['app'], r['id'] + letter) not in ANSWER_KEY_EXCEPTIONS:
                    raise ValueError('answer_key is allowed only on ' + ', '.join(
                        '%s %s' % pair for pair in sorted(ANSWER_KEY_EXCEPTIONS)))
                if v['answer_key']['geometry_of'] not in r['expect'] or v['answer_key']['geometry_of'] == letter:
                    raise ValueError('answer_key geometry_of names a twin without an answer key')
    for design in iter_recipes(spec):
        _validate_ops(design['ops'], schema, design['id'])
    return spec


def load_spec(app, spec_dir=None):
    path = Path(app)
    if str(app) in APPS:
        path = Path(spec_dir or BUILDERS/'spec/recipes')/(str(app)+'.json')
    return validate_spec(json.loads(path.read_text(encoding='utf-8')))


def load_specs(spec_dir=None):
    return {app: load_spec(app, spec_dir) for app in APPS}


def load_emitter(app):
    path = BUILDERS/'gen'/('emit_'+app+'.py')
    if not path.exists():
        return None
    module_spec = importlib.util.spec_from_file_location('builders.gen.emit_'+app, path)
    module = importlib.util.module_from_spec(module_spec)
    module_spec.loader.exec_module(module)
    return module


def operation_types(ops):
    """Include operations nested in components and app-specific containers."""
    found = set()
    def walk(value):
        if isinstance(value, dict):
            if value.get('type') in OP_TYPES:
                found.add(value['type'])
            for child in value.values():
                walk(child)
        elif isinstance(value, list):
            for child in value:
                walk(child)
    walk(ops)
    return found


def coverage_table(specs=None):
    try:
        from .coverage import coverage_table as render
    except ImportError:
        from coverage import coverage_table as render
    return render(specs or load_specs())


def capability_lists(specs, results):
    """{app: {design id: {scripted, why_not[, min_version][, visible_only]}}} from the same per-design results coverage.json counts.
    min_version is the application release year a scripted design needs, where its emitter knows one."""
    lists = {}
    for app, rows in results.items():
        emitter = load_emitter(app)
        gates = emitter.min_versions(specs[app]) if emitter is not None and hasattr(emitter, 'min_versions') else {}
        # visible_only: {design id: reason} of scripted designs that build only when the CAD window is visible (the idle
        # alarm skips them on machines that run hidden).
        visible = emitter.visible_only(specs[app]) if emitter is not None and hasattr(emitter, 'visible_only') else {}
        table = {}
        for did, row in sorted(rows.items()):
            ok = row['status'] == 'ok'
            entry = dict(scripted=ok, why_not='' if ok else ' '.join(str(row['error']).split()))
            if did in gates:
                entry['min_version'] = gates[did]
            if did in visible:
                entry.update(visible_only=True, why_not=visible[did])
            table[did] = entry
        # FreeCAD publishes declared API capabilities separately from execution coverage.
        if app != 'freecad':
            lists[app] = table
    return lists


def write_coverage(path=None, specs=None, json_path=None, capability_dir=None):
    try:
        from .coverage import all_results, coverage_table as render
    except ImportError:
        from coverage import all_results, coverage_table as render
    specs = specs or load_specs()
    results = all_results(specs)
    target = Path(path or BUILDERS/'COVERAGE.md')
    target.write_text(render(specs, results), encoding='utf-8')
    if json_path is not None:
        totals = {}
        for app, rows in results.items():
            scripted = sum(row['status'] == 'ok' for row in rows.values())
            totals[app] = dict(designs=len(rows), scripted=scripted, not_yet=len(rows)-scripted)
        json_target = Path(json_path)
        json_target.parent.mkdir(parents=True, exist_ok=True)
        json_target.write_text(json.dumps(totals, indent=2)+'\n', encoding='utf-8')
    if capability_dir is not None:
        for app, table in capability_lists(specs, results).items():
            target_dir = Path(capability_dir)/app
            target_dir.mkdir(parents=True, exist_ok=True)
            (target_dir/'capability.json').write_text(json.dumps(table, indent=1, sort_keys=True)+'\n', encoding='utf-8')
    return target
