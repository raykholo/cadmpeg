#!/usr/bin/env bash
set -euo pipefail
: "${SE_PRIVATE_DR:?SE_PRIVATE_DR must name the private store}"
export PYTHONDONTWRITEBYTECODE=1
python3 - <<'PY'
import csv
import io
import os
from pathlib import Path
import struct
import subprocess

store = Path(os.environ['SE_PRIVATE_DR'])
out = Path('.lane/dr1103-read3')
out.mkdir(parents=True, exist_ok=True)
binary = str(Path('zread/bin/cadmpeg').resolve())
variants = ['base', 'base2', 'taper-base', 'side1', 'side2', 'endpitch8',
            'endpitch10', 'endpitch-clear', 'increment05', 'increment1',
            'increment-clear', 'angle30', 'angle60', 'angle-clear',
            'planes0', 'planes3', 'planes6']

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
spans = Table('objects', ['control', 'variant', 'slot_offset', 'start', 'end', 'length'])
slots = Table('slots', ['control', 'variant', 'slot_offset', 'control_length',
                        'variant_length', 'same_class', 'changed_bytes'])

def u16(data, at):
    return struct.unpack_from('<H', data, at)[0]

def u32(data, at):
    return struct.unpack_from('<I', data, at)[0]

def extract(index, path, member):
    try:
        result = subprocess.run([binary, 'inspect', 'extract', str(path), member],
                                capture_output=True, timeout=60)
        status.write([index, 'extract', result.returncode])
        if result.returncode:
            raise ValueError('extract')
        return result.stdout
    except subprocess.TimeoutExpired:
        status.write([index, 'extract', 124])
        raise ValueError('timeout')

type_ids = {}

def load(index, path):
    data = extract(index, path, 'PSMcluster0')
    space = extract(index, path, 'PSMspacemap/0x00000000')
    table = extract(index, path, 'PSMtypetable')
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
        type_ids[index, ident] = declaration
    features = []
    for cls, body in objects.values():
        if cls != b'CLSID_JMPart' or len(body) < 136:
            continue
        at = 136 + u32(body, 132)
        if at + 4 > len(body):
            continue
        end = at + 4 + u32(body, at)
        if body[at + 4:end] == b'JMHelixProtrusionFunction\0':
            features.append(body[end:])
    assert len(features) == 1
    return features[0], objects

targets = Table('targets', ['variant', 'slot_offset', 'type_id', 'length', 'reference_plane_count'])
links = Table('links', ['variant', 'slot_offset', 'field_offset', 'type_id', 'length', 'reference_plane_count'])
models = {}
for index in [0, 1, 14, 15, 16]:
    paths = [p for p in (store / 'native').glob('dr1103a-' + variants[index] + '.*')
             if p.suffix.lower() == '.par']
    status.write([index, 'save-count', len(paths)])
    if len(paths) != 1:
        continue
    try:
        tail, objects = load(index, paths[0])
        models[index] = (tail, objects)
        status.write([index, 'parse', 0])
        for slot in [296, 324]:
            ident = u32(tail, slot)
            if ident not in objects:
                continue
            cls, body = objects[ident]
            targets.write([index, slot, type_ids[index, ident], len(body),
                           int(cls == b'ReferencePlaneObject')])
            for at in range(8, len(body) - 3):
                ref = u32(body, at)
                if ref in objects:
                    links.write([index, slot, at, type_ids[index, ref],
                                 len(objects[ref][1]),
                                 int(objects[ref][0] == b'ReferencePlaneObject')])
    except (ValueError, AssertionError, IndexError, struct.error, KeyError):
        status.write([index, 'parse', 2])

for control, variant in [(0, 1), (14, 15), (14, 16)]:
    if control not in models or variant not in models:
        status.write([variant, 'compare', 125])
        continue
    left, objects_a = models[control]
    right, objects_b = models[variant]
    for slot in [296, 324]:
        a = objects_a.get(u32(left, slot))
        b = objects_b.get(u32(right, slot))
        if a is None or b is None:
            continue
        pairs = [(slot, a[1], b[1])]
        for at in range(8, min(len(a[1]), len(b[1])) - 3):
            ra = objects_a.get(u32(a[1], at))
            rb = objects_b.get(u32(b[1], at))
            if ra is not None and rb is not None and ra[0] == rb[0]:
                pairs.append((slot * 10000 + at, ra[1], rb[1]))
        for key, ba, bb in pairs:
            start = None
            for at in range(8, max(len(ba), len(bb)) + 1):
                different = at < max(len(ba), len(bb)) and ba[at:at+1] != bb[at:at+1]
                if different and start is None:
                    start = at
                if not different and start is not None:
                    spans.write([control, variant, key, start, at, at - start])
                    start = None
    status.write([variant, 'compare', 0])
PY
