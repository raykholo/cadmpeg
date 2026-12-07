#!/usr/bin/env bash
set -euo pipefail
: "${SE_PRIVATE_DR:?SE_PRIVATE_DR must name the private store}"
export PYTHONDONTWRITEBYTECODE=1
python3 - <<'PY'
import csv
import io
import json
import os
from pathlib import Path
import struct
import subprocess
import tomllib

store = Path(os.environ['SE_PRIVATE_DR'])
out = Path('.lane/dr1103c-read')
out.mkdir(parents=True, exist_ok=True)
binary = str(Path('zread/bin/cadmpeg').resolve())
stems = ['base', 'base2', 'taper', 'taper-end10',
         'side1', 'side2', 'side4', 'side5',
         'side1-clear', 'side2-clear', 'side4-clear', 'side5-clear',
         'angle5', 'angle5-side1', 'angle5-side2',
         'endpitch8', 'endpitch10', 'ratio05', 'ratio15',
         'planes0', 'planes3', 'planes6']
pairs = ([('base', 'base2'), ('base', 'taper'), ('taper', 'taper-end10')]
         + [('taper', 'side' + s) for s in '1245']
         + [('base', 'side' + s + '-clear') for s in '1245']
         + [('base', 'angle5'), ('angle5', 'angle5-side1'), ('angle5', 'angle5-side2')]
         + [('base', v) for v in ['endpitch8', 'endpitch10', 'ratio05', 'ratio15']]
         + [('base', 'planes0'), ('planes0', 'planes3'), ('planes0', 'planes6')])

# Section 6.5 slots below the first field that the layout table records.
slot_names = {68: 'axis', 96: 'start_end', 128: 'profile', 156: 'extent_kind',
              184: 'height', 212: 'pitch', 240: 'revolution_count', 268: 'hand'}
with open('docs/layouts/solidedge.toml', 'rb') as layout:
    for record in tomllib.load(layout)['record']:
        if record.get('name') == 'helix_options':
            for field in record.get('field', []):
                slot_names[field['offset']] = field['name']
plane_slots = [o for o, n in slot_names.items() if n in ('first_limit', 'second_limit')]

class Table:
    def __init__(self, name, header):
        self.file = (out / (name + '.counts.tsv')).open('w')
        self.used = 0
        self.write(header)

    def write(self, row):
        buffer = io.StringIO()
        csv.writer(buffer, delimiter='\t', lineterminator='\n').writerow(row)
        line = buffer.getvalue()
        self.used += len(line.encode())
        if self.used > 900000:
            raise RuntimeError('table limit')
        self.file.write(line)
        self.file.flush()

status = Table('status', ['variant', 'operation', 'status'])
features = Table('features', ['variant', 'object_length', 'record_length'])
runs = Table('runs', ['control', 'variant', 'start', 'length', 'slot'])
masked = Table('masked', ['control', 'variant', 'differing_bytes', 'masked_bytes',
                          'length_delta'])
scalars = Table('scalars', ['control', 'variant', 'slot_offset', 'slot',
                            'object_differs', 'noise_differs', 'control_class',
                            'variant_class', 'control_length', 'variant_length'])
planes = Table('planes', ['control', 'variant', 'slot_offset', 'slot', 'start',
                          'length'])
notes = Table('notes', ['variant', 'inspect_status', 'notes', 'helix_notes'])

def u16(data, at):
    return struct.unpack_from('<H', data, at)[0]

def u32(data, at):
    return struct.unpack_from('<I', data, at)[0]

def extract(stem, path, member):
    try:
        result = subprocess.run([binary, 'inspect', 'extract', str(path), member],
                                capture_output=True, timeout=60)
        status.write([stem, 'extract', result.returncode])
        if result.returncode:
            raise ValueError('extract')
        return result.stdout
    except subprocess.TimeoutExpired:
        status.write([stem, 'extract', 124])
        raise ValueError('timeout')

def load(stem, path):
    data = extract(stem, path, 'PSMcluster0')
    space = extract(stem, path, 'PSMspacemap/0x00000000')
    table = extract(stem, path, 'PSMtypetable')
    assert space[:4] == b'sseg'
    declarations = []
    at = 20
    for _ in range(u16(table, 10)):
        size = u16(table, at + 28)
        declarations.append(table[at + 30:at + 30 + size].rstrip(b'\0'))
        extra = u16(table, at + 30 + size)
        at += 32 + size + extra
    assert table[at:at + 4] == b'ePyT'
    compact = [u16(table, at + 20 + 26 * i + 18)
               for i in range(u16(table, at + 10))]
    at = 12 + 2 * u16(space, 10)
    items = []
    for _ in range(u16(space, 4)):
        items.append((u32(space, at + 2), u32(space, at + 6),
                      u16(space, at + 10) >> 6, u16(space, at + 16)))
        at += 2 + u16(space, at)
    assert at == len(space)
    objects = {}
    for i, (start, ident, form, flags) in enumerate(items):
        end = items[i + 1][0] if i + 1 < len(items) else len(data)
        body = data[start:end]
        assert u16(body, 0) == 0x5151 and u32(body, 4) == ident
        declaration = form
        if not flags & 0x2000 and form < len(compact) and compact[form] != 0xffff:
            declaration = compact[form]
        objects[ident] = (declarations[declaration], body)
    found = []
    for cls, body in objects.values():
        if cls != b'CLSID_JMPart' or len(body) < 136:
            continue
        at = 136 + u32(body, 132)
        if at + 4 > len(body):
            continue
        end = at + 4 + u32(body, at)
        if body[at + 4:end] == b'JMHelixProtrusionFunction\0':
            found.append((len(body), body[end:]))
    assert len(found) == 1
    return found[0], objects

def class_name(cls):
    return ''.join(c if c.isprintable() else '?' for c in cls.decode('latin-1'))

def differing(a, b):
    return {i for i in range(max(len(a), len(b)))
            if i >= len(a) or i >= len(b) or a[i] != b[i]}

def run_list(offsets):
    result = []
    for i in sorted(offsets):
        if result and result[-1][1] == i:
            result[-1][1] = i + 1
        else:
            result.append([i, i + 1])
    return result

def slot_of(start, end):
    names = [slot_names[o] for o in sorted(slot_names) if o < end and start < o + 4]
    return '+'.join(names) if names else 'gap'

def target(model, slot):
    tail, objects = model
    if slot + 4 > len(tail):
        return None
    return objects.get(u32(tail, slot))

def helix_count(value):
    if isinstance(value, list):
        return sum('helix' in json.dumps(note).lower() for note in value)
    return -1

models = {}
for stem in stems:
    paths = [p for p in (store / 'native').glob('dr1103c-' + stem + '.*')
             if p.suffix.lower() == '.par']
    status.write([stem, 'save-count', len(paths)])
    if len(paths) != 1:
        continue
    try:
        result = subprocess.run([binary, 'inspect', '--json', str(paths[0])],
                                capture_output=True, timeout=300)
        code = result.returncode
        try:
            value = json.loads(result.stdout)['summary']['summary']['notes']
            count = len(value) if isinstance(value, list) else value
            notes.write([stem, code, count, helix_count(value)])
        except (ValueError, KeyError, TypeError):
            notes.write([stem, code, -1, -1])
    except subprocess.TimeoutExpired:
        notes.write([stem, 124, -1, -1])
    try:
        (object_length, tail), objects = load(stem, paths[0])
        models[stem] = (tail, objects)
        features.write([stem, object_length, len(tail)])
        status.write([stem, 'parse', 0])
    except (ValueError, AssertionError, IndexError, struct.error, KeyError):
        status.write([stem, 'parse', 2])

noise = None
noise_slots = set()
if 'base' in models and 'base2' in models:
    noise = differing(models['base'][0], models['base2'][0])
    for slot in slot_names:
        a, b = target(models['base'], slot), target(models['base2'], slot)
        if a is not None and b is not None and a[1][8:] != b[1][8:]:
            noise_slots.add(slot)
status.write(['base2', 'noise-mask', 0 if noise is not None else 125])

for control, variant in pairs:
    if control not in models or variant not in models or noise is None:
        status.write([variant, 'compare', 125])
        continue
    left, right = models[control][0], models[variant][0]
    changed = differing(left, right)
    kept = changed if (control, variant) == ('base', 'base2') else changed - noise
    masked.write([control, variant, len(changed), len(changed) - len(kept),
                  len(right) - len(left)])
    for start, end in run_list(kept):
        runs.write([control, variant, start, end - start, slot_of(start, end)])
    for slot in sorted(slot_names):
        a, b = target(models[control], slot), target(models[variant], slot)
        if a is None or b is None:
            scalars.write([control, variant, slot, slot_names[slot],
                           'none', int(slot in noise_slots),
                           '' if a is None else class_name(a[0]),
                           '' if b is None else class_name(b[0]),
                           -1 if a is None else len(a[1]),
                           -1 if b is None else len(b[1])])
            continue
        scalars.write([control, variant, slot, slot_names[slot],
                       'yes' if a[1][8:] != b[1][8:] else 'no',
                       int(slot in noise_slots), class_name(a[0]),
                       class_name(b[0]), len(a[1]), len(b[1])])
        if control == 'planes0' and slot in plane_slots:
            for start, end in run_list(differing(a[1][8:], b[1][8:])):
                planes.write([control, variant, slot, slot_names[slot],
                              start + 8, end - start])
    status.write([variant, 'compare', 0])
PY
