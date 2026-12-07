#!/usr/bin/env bash
set -euo pipefail
: "${SE_PRIVATE_DR:?SE_PRIVATE_DR must name the private store}"
python3 - <<'PY'
import csv
import io
import math
import os
from pathlib import Path
import re
import shutil
import struct
import subprocess
import tempfile

root = Path.cwd()
store = Path(os.environ['SE_PRIVATE_DR'])
out = root / '.lane/dr1103f'
out.mkdir(parents=True, exist_ok=True)
binary = root / 'zread/bin/cadmpeg'
PAIRS = [('c0', 'c1'), ('c0', 's0'), ('s0', 's1'), ('c0', 'e0'),
         ('e0', 'e1'), ('c0', 'a0'), ('a0', 'a1'), ('c0', 'd0'), ('d0', 'd1')]
SAVES = 'c0 c1 t0 t1 t2 s0 s1 e0 e1 a0 a1 d0 d1'.split()
CONTROLS = [0.04, math.tan(0.04), 0.011, 0.014, 0.004, 0.007,
            0.0005, 0.001, 0.3, 0.8, 0.035, 0.045, 0.0525]
HEADER = ['kind', 'record', 'class_left', 'class_right', 'offset',
          'tail_offset', 'u32_left', 'u32_right', 'f64_left', 'f64_right', 'detail']


def line(row):
    buf = io.StringIO()
    csv.writer(buf, delimiter='\t', lineterminator='\n').writerow(row)
    return buf.getvalue().encode('utf-8')


def table(name, tasks, status='complete'):
    # Reserve footer space before accepting each scan position.
    used = 0
    remaining = sum(n for n, _ in tasks)
    with (out / (name + '.counts.tsv')).open('wb') as sink:
        head = line(HEADER)
        sink.write(head)
        used += len(head)
        for count, rows in tasks:
            for row in rows:
                data = b'' if row is None else line(row)
                if used + len(data) > 890000:
                    sink.write(line(['completion', 'limit', '', '', '', '', '', '', '', '',
                                     'omitted_scan_positions=' + str(remaining)]))
                    return
                sink.write(data)
                used += len(data)
                remaining -= 1
        sink.write(line(['completion', status, '', '', '', '', '', '', '', '',
                         'omitted_scan_positions=0']))


def u16(b, p):
    return struct.unpack_from('<H', b, p)[0]


def u32(b, p):
    return struct.unpack_from('<I', b, p)[0]


def f64(b, p):
    return struct.unpack_from('<d', b, p)[0]


def view(b, p):
    return (u32(b, p) if p + 4 <= len(b) else '',
            repr(f64(b, p)) if p + 8 <= len(b) else '')


def load(path, scratch):
    def extract(member):
        result = subprocess.run([str(binary), 'inspect', 'extract', str(path), member],
                                stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=60)
        if result.returncode:
            raise ValueError('extract failed: ' + member)
        return result.stdout
    data = extract('PSMcluster0')
    space = extract('PSMspacemap/0x00000000')
    types = extract('PSMtypetable')
    if space[:4] != b'sseg':
        raise ValueError('space header')
    declarations = []
    at = 20
    for _ in range(u16(types, 10)):
        size = u16(types, at + 28)
        declarations.append(types[at + 30:at + 30 + size].rstrip(b'\0').decode('ascii'))
        at += 32 + size + u16(types, at + 30 + size)
    if types[at:at + 4] != b'ePyT':
        raise ValueError('type header')
    compact = [u16(types, at + 20 + 26 * i + 18) for i in range(u16(types, at + 10))]
    at = 12 + 2 * u16(space, 10)
    items = []
    for _ in range(u16(space, 4)):
        size = u16(space, at)
        if size < 16 or at + 2 + size > len(space):
            raise ValueError('space bounds')
        items.append((u32(space, at + 2), u32(space, at + 6),
                      u16(space, at + 10) >> 6, u16(space, at + 16)))
        at += 2 + size
    if at != len(space):
        raise ValueError('space end')
    objects = {}
    for i, (start, ident, form, flags) in enumerate(items):
        end = items[i + 1][0] if i + 1 < len(items) else len(data)
        if not 0 <= start < end <= len(data):
            raise ValueError('object bounds')
        body = data[start:end]
        if u16(body, 0) != 0x5151 or u32(body, 4) != ident or ident in objects:
            raise ValueError('object header')
        declaration = form
        if not flags & 0x2000 and form < len(compact) and compact[form] != 0xffff:
            declaration = compact[form]
        objects[ident] = (declarations[declaration], body)
    features = []
    for ident, (cls, body) in objects.items():
        if cls != 'CLSID_JMPart' or len(body) < 136:
            continue
        at = 136 + u32(body, 132)
        if at + 4 > len(body):
            continue
        end = at + 4 + u32(body, at)
        if body[at + 4:end] == b'JMHelixProtrusionFunction\0':
            features.append((ident, end))
    return objects, features


def records(model):
    objects, features = model
    for ordinal, (ident, end) in enumerate(features):
        cls, body = objects[ident]
        yield str(ordinal), cls, body, end
        # Follow the feature's declared reference slots before its cached geometry.
        slots = [68, 96, 128, 156, 184, 212, 240, 268, 296, 324,
                 352, 380, 408, 436, 464, 492, 520]
        for after in slots:
            at = end + after
            if at + 4 <= len(body):
                target = objects.get(u32(body, at))
                if target is not None:
                    yield str(ordinal) + '/slot:' + str(after), *target, 0


def save_rows(model):
    objects, features = model
    rows = []
    for ordinal, (ident, end) in enumerate(features):
        cls, body = objects[ident]
        rows.append(['feature', ordinal, cls, '', 0, -end, ident, '', '', '',
                     'length=' + str(len(body)) + ';name_end=' + str(end)])
        target_id = u32(body, end + 520) if end + 524 <= len(body) else None
        target = objects.get(target_id)
        rows.append(['slot520', ordinal, '' if target is None else target[0], '',
                     end + 520, 520, target_id, '',
                     repr(f64(target[1], 8)) if target and target[0] == 'Double Value Object'
                     and len(target[1]) >= 16 else '', '',
                     'unresolved' if target is None else 'length=' + str(len(target[1]))])
        for after in [352, 380, 408, 436, 464, 492, 520]:
            at = end + after
            if at + 4 > len(body):
                continue
            target_id = u32(body, at)
            target = objects.get(target_id)
            rows.append(['slot', ordinal, target[0] if target else '', '', at,
                         after, target_id, '',
                         repr(f64(target[1], 8)) if target and
                         target[0] == 'Double Value Object' and len(target[1]) >= 16
                         else '', '', 'unresolved' if target is None else
                         'length=' + str(len(target[1]))])
    if not features:
        rows.append(['feature_count', '', '', '', '', '', 0])
    yield len(rows), iter(rows)
    for key, cls, body, end in records(model):
        def scan(key=key, cls=cls, body=body, end=end):
            for at in range(len(body)):
                u, f = view(body, at)
                ref = objects.get(u) if at >= 8 and isinstance(u, int) else None
                hits = [repr(c) for c in CONTROLS if f != '' and
                        math.isclose(float(f), c, rel_tol=1e-9, abs_tol=0.0)]
                if not hits and not ref and at != 8:
                    yield None
                    continue
                yield ['field', key, cls, '', at, at - end, u, '', f, '',
                       'length=' + str(len(body)) + ';ref_candidate=' +
                       (ref[0] if ref else '') + ';controls=' + ','.join(hits)]
        yield len(body), scan()


def pair_tasks(left, right):
    a = {k: (c, b, e) for k, c, b, e in records(left)}
    b = {k: (c, d, e) for k, c, d, e in records(right)}
    for key in sorted(a.keys() | b.keys()):
        ac, ab, ae = a.get(key, ('', b'', 0))
        bc, bb, be = b.get(key, ('', b'', 0))
        def scan(key=key, ac=ac, ab=ab, ae=ae, bc=bc, bb=bb):
            at = 0
            size = max(len(ab), len(bb))
            while at < size:
                start = at
                if ab[at:at + 1] == bb[at:at + 1] and ac == bc:
                    at += 1
                    yield None
                    continue
                while at < size and (ab[at:at + 1] != bb[at:at + 1] or ac != bc):
                    at += 1
                au, af = view(ab, start)
                bu, bf = view(bb, start)
                yield ['difference', key, ac, bc, start, start - ae, au, bu, af, bf,
                       'lengths=' + str(len(ab)) + ',' + str(len(bb)) +
                       ';changed_bytes=' + str(at - start)]
                for _ in range(at - start - 1):
                    yield None
        yield max(len(ab), len(bb)), scan()


scratch = tempfile.mkdtemp(dir=root / '.lane')
try:
    models = {}
    for save in SAVES:
        paths = [p for p in (store / ('native/dr1103g' if save in ('d0', 'd1') else 'native/dr1103f')).glob('*')
                 if p.suffix.lower() == '.par' and
                 re.search(r'(^|[-_])' + save + r'($|[-_])', p.stem.lower())]
        try:
            if len(paths) != 1:
                raise ValueError('save count=' + str(len(paths)))
            models[save] = load(paths[0], scratch)
            table(save, list(save_rows(models[save])))
        except (ValueError, IndexError, struct.error, OSError, subprocess.TimeoutExpired) as error:
            table(save, [(1, iter([['error', save, '', '', '', '', '', '', '', '', str(error)]]))], 'error')
    for left, right in PAIRS:
        if left in models and right in models:
            table(left + '-' + right, list(pair_tasks(models[left], models[right])))
        else:
            table(left + '-' + right, [], 'missing_model')
finally:
    shutil.rmtree(scratch)
PY
