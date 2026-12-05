"""Onshape Fixture Builder: a Python script that builds the recipes over the Onshape REST API."""
import copy
import functools
import importlib.util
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
# folder name (build_onshape-Onshape-<version>[-n]). When a version is published, set LAST_PUBLISHED to it.
BUILDER_VERSION = '2026.12.05.33'
LAST_PUBLISHED = '2026.11.27.2'
SCRIPT_NAME = 'build_onshape'

SUPPORTED_OPS = frozenset(('sketch', 'extrude', 'revolve', 'hole', 'fillet', 'chamfer', 'shell', 'loft', 'sweep', 'app_specific', 'assembly'))
EXPECT_JSON = Path(__file__).resolve().parents[2] / 'expect.json'
RUNTIME = Path(__file__).with_name('onshape_runtime.py')


@functools.lru_cache(maxsize=None)
def _runtime():
    """The runtime module: the generator and the generated script share one analysis of what is scripted."""
    spec = importlib.util.spec_from_file_location('onshape_runtime', RUNTIME)
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


def next_version(last_published=None, today=None):
    return version_guard.next_version(last_published or LAST_PUBLISHED, today)


def check_version_date(version=None, today=None, last_published=None):
    return version_guard.check_version_date(version or BUILDER_VERSION, last_published or LAST_PUBLISHED, today)


def reason(design):
    """Why a design is outside what the runtime builds, or '' when it is inside. An assembly design carries its `components`."""
    if any(o['type'] == 'thread' for o in design['ops']):
        return 'No native thread feature payload or standard-table lookup is documented in the REST adapter; custom FeatureScript is outside this recipe.'
    return _runtime().static_reason(design['ops'], design.get('components'))


@functools.lru_cache(maxsize=None)
def answer_keys():
    """The booklet's assembly answer key (expect.json `assemblies`, A11 and up) by design id."""
    return json.loads(EXPECT_JSON.read_text(encoding='utf-8')).get('assemblies', {})


def assembly_key(design_id):
    """expect.json assemblies[design_id] reduced to what the placement read-back compares, or None (A01 to A10 have none)."""
    entry = answer_keys().get(design_id)
    if not entry:
        return None
    keep = ('path', 'part', 't', 'R', 'grounded', 'suppressed', 'R_scored')
    key = {'instances': [{k: v for k, v in item.items() if k in keep} for item in entry['instances']]}
    for flag in ('score_R', 'score_t'):
        if flag in entry:
            key[flag] = entry[flag]
    return key


def component_ids(ops):
    """The part recipe ids an assembly design places (inside its subassemblies too)."""
    found = []

    def walk(value):
        if isinstance(value, dict):
            edit = value.get('source_edit')
            if isinstance(edit, dict) and edit.get('becomes') not in found:
                found.append(edit['becomes'])
            insert = value.get('insert')
            if isinstance(insert, dict) and insert.get('recipe') and insert['recipe'] not in found:
                found.append(insert['recipe'])
            for child in value.values():
                walk(child)
        elif isinstance(value, list):
            for child in value:
                walk(child)
    walk(ops)
    return found


def model_row(model):
    """The model a drawing shows, as the runtime builds it: {id, ops, expect}."""
    return dict(id=model['id'], ops=model['ops'], expect=model.get('expect') or {})


def without_keys(ops, keys):
    """The ops with the named keys removed from each op and its `app` options (the builder then makes its default)."""
    out = []
    for op in ops:
        op = {k: v for k, v in op.items() if k not in keys}
        if isinstance(op.get('app'), dict):
            op['app'] = {k: v for k, v in op['app'].items() if k not in keys}
        out.append(op)
    return out


def designs(spec):
    rows = []
    every = list(iter_recipes(spec))
    by_id = {design['id']: design for design in every}
    variants = {recipe['id']: recipe['variants'] for recipe in spec['recipes']}
    for design in every:
        row = dict(id=design['id'], ops=design['ops'], expect=design.get('expect') or {})
        key = variants[design['recipe_id']][design['variant']].get('answer_key')
        if key:
            # The one per-app answer-key exception (builders/spec/schema.md): the named options are not applied, the design is
            # held to its twin's answer key, and the key's note says what was not applied (results.json answer_key_note).
            row['ops'] = without_keys(design['ops'], key['not_applied'])
            twin = by_id[design['recipe_id'] + key['geometry_of']]
            row['expect'] = dict(copy.deepcopy(twin.get('expect') or {}), note=key['note'])
        ops = row['ops']
        if any(op.get('type') == 'assembly' for op in ops):
            # An assembly design is self-contained: it carries the part designs it places and its answer key.
            row['components'] = {c: dict(ops=by_id[c]['ops'], expect=by_id[c].get('expect') or {})
                                 for c in component_ids(ops) if c in by_id}
            if assembly_key(design['id']):
                row['assembly_key'] = assembly_key(design['id'])
        if any('part_configuration' in op for op in ops):
            row['part_configuration'] = _runtime().part_configuration(ops)
        if any(op.get('op') == 'model_state' for op in ops):
            row['model_state_configuration'] = _runtime().model_state_configuration(ops)
        why = reason(row) if design.get('scripted', True) else (design.get('why_not') or 'not scripted')
        if not why and len(ops) == 1 and ops[0]['type'] == 'drawing':
            # a drawing companion carries the model recipe it shows, taken from this spec
            model = by_id.get(ops[0]['model'])
            if model is None or not model.get('scripted', True) or reason(model):
                why = 'model %s not made by the Onshape builder' % ops[0]['model']
            else:
                row['model'] = model_row(model)
        if why:
            row['not_scripted'] = why
        rows.append(row)
    return rows


def emit(spec):
    check_version_date()
    header = ('#!/usr/bin/env python3\n'
              '# Generated by builders/gen/emit_onshape.py from builders/spec/recipes/onshape.json. Do not edit.\n'
              'BUILDER_VERSION = %r\nSCRIPT_NAME = %r\n' % (BUILDER_VERSION, SCRIPT_NAME))
    runtime = RUNTIME.read_text(encoding='utf-8')
    body = header + runtime
    marker = '\nAPI = "/api/v10"\n'
    if marker not in body:
        raise ValueError('onshape runtime lost its API marker')
    data = 'DESIGNS = json.loads(%r)\n' % json.dumps(designs(spec), separators=(',', ':'), sort_keys=True)
    body = body.replace(marker, marker + data, 1)
    return {'builders/dist/onshape/build_onshape.py': body}
