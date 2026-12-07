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
out = Path('.lane/dr1103-read2')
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

models = {}
for index, suffix in enumerate(variants):
    paths = [p for p in (store / 'native').glob('dr1103a-' + suffix + '.*')
             if p.suffix.lower() == '.par']
    status.write([index, 'save-count', len(paths)])
    if len(paths) != 1:
        continue
    try:
        models[index] = load(index, paths[0])
        status.write([index, 'parse', 0])
    except (ValueError, AssertionError, IndexError, struct.error, KeyError):
        status.write([index, 'parse', 2])

# Compare the feature tail and each candidate reference target independently.
# The equality pair exposes changes caused by separate construction.
for control, variant in [(0, i) for i in [1, 2, 5, 6, 8, 9, 14]] + [(14, 15), (14, 16)]:
    if control not in models or variant not in models:
        status.write([variant, 'compare', 125])
        continue
    left, left_objects = models[control]
    right, right_objects = models[variant]
    targets = [(-1, left, right)]
    for offset in range(min(len(left), len(right)) - 3):
        a = left_objects.get(u32(left, offset))
        b = right_objects.get(u32(right, offset))
        if a is None or b is None:
            continue
        cls_a, body_a = a
        cls_b, body_b = b
        changed = sum(x != y for x, y in zip(body_a[8:], body_b[8:]))
        changed += abs(len(body_a) - len(body_b))
        slots.write([control, variant, offset, len(body_a), len(body_b),
                     int(cls_a == cls_b), changed])
        if changed:
            targets.append((offset, body_a[8:], body_b[8:]))
    for slot, a, b in targets:
        start = None
        for at in range(max(len(a), len(b)) + 1):
            different = at < max(len(a), len(b)) and a[at:at+1] != b[at:at+1]
            if different and start is None:
                start = at
            if not different and start is not None:
                adjustment = 0 if slot == -1 else 8
                spans.write([control, variant, slot, start + adjustment,
                             at + adjustment, at - start])
                start = None
    status.write([variant, 'compare', 0])
PY
