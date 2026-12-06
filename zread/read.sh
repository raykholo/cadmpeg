#!/usr/bin/env bash
set -euo pipefail
: "${SE_PRIVATE_DR:?SE_PRIVATE_DR must name the private store}"
export PYTHONDONTWRITEBYTECODE=1
python3 - <<'PY'
import collections
import json
import os
import re
import shutil
import struct
import subprocess
import tempfile
from pathlib import Path

store = Path(os.environ['SE_PRIVATE_DR'])
binary = Path(os.environ.get('CADMPEG', 'zread/bin/cadmpeg')).resolve()
assert binary.is_file(), 'CADMPEG must name a built cadmpeg executable'
out = Path('.lane/dr1053c3')
out.mkdir(parents=True, exist_ok=True)
scratch = Path(tempfile.mkdtemp(dir='/tmp'))
variants = ('boxsrc-a', 'boxsrc-b', 'scalebox2', 'scalebox3', 'scalebox2v2')
tables = {}

def row(name, *fields):
    f = tables[name]
    line = '\t'.join(map(str, fields)) + '\n'
    if f.tell() + len(line.encode('ascii')) > 1024 * 1024:
        raise RuntimeError('structural table limit')
    f.write(line)

def table(name, *header):
    tables[name] = (out / (name + '.counts.tsv')).open('w', encoding='ascii')
    row(name, *header)

def invoke(v, operation, args):
    p = subprocess.run([str(binary), *map(str, args)], stdout=subprocess.PIPE,
                       stderr=subprocess.DEVNULL, timeout=90, check=False)
    row('status', v, operation, p.returncode)
    if p.returncode:
        raise RuntimeError('CLI operation failed')
    return p.stdout

def u16(b, at):
    return struct.unpack_from('<H', b, at)[0]

def u32(b, at):
    return struct.unpack_from('<I', b, at)[0]

def runs(a, b):
    start = None
    for i in range(max(len(a), len(b)) + 1):
        changed = i < max(len(a), len(b)) and (i >= min(len(a), len(b)) or a[i] != b[i])
        if changed and start is None:
            start = i
        if not changed and start is not None:
            yield start, i - start
            start = None

def entries(value):
    if isinstance(value, dict):
        if 'entries' in value:
            return value['entries']
        for child in value.values():
            found = entries(child)
            if found is not None:
                return found
    return None

def objects(v, extract):
    types = extract('PSMtypetable')
    names = []
    at = 20
    for _ in range(u16(types, 10)):
        n = u16(types, at + 28)
        names.append(types[at+30:at+30+n].rstrip(b'\0').decode('ascii'))
        at += 30 + n
        at += 2 + u16(types, at)
    compact = [u16(types, at + 20 + 26*i + 18) for i in range(u16(types, at+10))]
    data = extract('PSMcluster0')
    sm = extract('PSMspacemap/0x00000000')
    at = 12 + 2*u16(sm, 10)
    items = []
    for _ in range(u16(sm, 4)):
        length = u16(sm, at)
        assert length >= 16
        items.append((u32(sm, at+2), u32(sm, at+6), u16(sm, at+10) >> 6, u16(sm, at+16)))
        at += 2 + length
    assert at == len(sm)
    assert all(a[0] < b[0] for a, b in zip(items, items[1:]))
    ordered = items
    result = {}
    for i, (offset, identity, form, flags) in enumerate(ordered):
        end = ordered[i+1][0] if i+1 < len(ordered) else len(data)
        body = data[offset:end]
        assert u16(body, 0) == 0x5151 and u16(body, 2) == form and u32(body, 4) == identity
        assert identity not in result
        index = form if flags & 0x2000 or form >= len(compact) or compact[form] == 65535 else compact[form]
        result[identity] = (form, names[index], body)
    return result

def is_primary(path):
    storage, separator, name = path.partition('/')
    name = name.upper()
    if not separator or storage.lower() != 'parasolid':
        return False
    if not name.startswith('STREAM') or not name.endswith('.P_B'):
        return False
    index = name[6:-4]
    return bool(index) and all('0' <= ch <= '9' for ch in index)


def bucket(name):
    lower = name.lower()
    for token in ('vertex', 'face', 'edge', 'topology'):
        if token in lower:
            return token
    return None


table('status', 'variant_id', 'operation', 'status_or_count')
table('selected', 'variant_id', 'type_id', 'class_name', 'record_count', 'byte_count')
table('factors', 'variant_id', 'factor', 'offset')
table('factor_counts', 'variant_id', 'factor', 'count')
table('references', 'variant_id', 'offset', 'class_bucket', 'class_name')
table('reference_counts', 'variant_id', 'class_bucket', 'object_count', 'match_count')
table('partitions', 'variant_id', 'stream_order', 'byte_count', 'payload_offset')
table('partition_counts', 'variant_id', 'primary_stream_count')
table('noise', 'type_id', 'class_name', 'record_order', 'offset', 'length')
table('diffs', 'base_variant_id', 'variant_id', 'type_id', 'offset', 'length',
      'noise_overlap_bytes', 'noise_run_start_matches')
saves = []
for v, stem in enumerate(variants):
    native = store / 'native' / ('dr1053c-' + stem + '.par')
    listing = entries(json.loads(invoke(v, 'container', ['inspect', 'container', native, '--json'])))
    assert listing is not None
    paths = [e['path'] for e in listing if e.get('kind') == 'stream']
    cache = {}
    def extract(member):
        if member not in cache:
            cache[member] = invoke(v, 'extract', ['inspect', 'extract', native, member])
        return cache[member]
    obs = objects(v, extract)
    selected = {}
    for form in (39, 41):
        records = [body for t, name, body in obs.values()
                   if t == form and name == 'CLSID_JMPart']
        assert len(records) == (1 if form == 39 or v >= 2 else 0)
        row('selected', v, form, 'CLSID_JMPart', len(records),
            len(records[0]) if records else 0)
        if records:
            selected[form] = records[0]
    primary = sorted(path for path in paths if is_primary(path))
    row('partition_counts', v, len(primary))
    for ordinal, member in enumerate(primary):
        data = extract(member)
        if data.startswith(b'PS'):
            offset = 0
        else:
            start = data.index(b'**END_OF_HEADER')
            offset = data.index(b'\n', start) + 1
            assert data[offset:offset+2] == b'PS'
        row('partitions', v, ordinal, len(data), offset)
    if 41 in selected:
        body = selected[41]
        for factor in (2.0, 3.0):
            offsets = [p for p in range(len(body)-7)
                       if struct.unpack_from('<d', body, p)[0] == factor]
            row('factor_counts', v, int(factor), len(offsets))
            for p in offsets:
                row('factors', v, int(factor), p)
        targets = {identity: (bucket(name), name)
                   for identity, (_, name, _) in obs.items()
                   if identity and bucket(name) is not None}
        matches = collections.Counter()
        for p in range(len(body)-3):
            target = targets.get(u32(body, p))
            if target is not None:
                category, name = target
                matches[category] += 1
                row('references', v, p, category, name)
        for category in ('topology', 'face', 'edge', 'vertex'):
            row('reference_counts', v, category,
                sum(b == category for b, _ in targets.values()), matches[category])
    saves.append((obs, selected))

noise_bytes = set()
noise_starts = collections.Counter()
keys = sorted({(t, n) for obs, _ in saves[:2] for t, n, _ in obs.values()})
for form, name in keys:
    aa = [b for t, n, b in saves[0][0].values() if (t, n) == (form, name)]
    bb = [b for t, n, b in saves[1][0].values() if (t, n) == (form, name)]
    for ordinal in range(max(len(aa), len(bb))):
        for offset, length in runs(aa[ordinal] if ordinal < len(aa) else b'',
                                   bb[ordinal] if ordinal < len(bb) else b''):
            row('noise', form, name, ordinal, offset, length)
            if name == 'CLSID_JMPart':
                noise_bytes.update(range(offset, offset+length))
                noise_starts[offset] += 1
for a, b in ((2, 3), (2, 4), (3, 4)):
    for offset, length in runs(saves[a][1][41], saves[b][1][41]):
        row('diffs', a, b, 41, offset, length,
            sum(p in noise_bytes for p in range(offset, offset+length)),
            noise_starts[offset])
for f in tables.values():
    f.close()
shutil.rmtree(scratch)
PY
