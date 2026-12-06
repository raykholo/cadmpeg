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
binary = Path('zread/bin/cadmpeg').resolve()
out = Path('.lane/dr1053c2')
out.mkdir(parents=True, exist_ok=True)
scratch = Path(tempfile.mkdtemp(dir='.lane/'))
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
    ordered = sorted(items)
    result = {}
    for i, (offset, identity, form, flags) in enumerate(ordered):
        end = ordered[i+1][0] if i+1 < len(ordered) else len(data)
        body = data[offset:end]
        assert u16(body, 0) == 0x5151 and u32(body, 4) == identity
        index = form if flags & 0x2000 or form >= len(compact) or compact[form] == 65535 else compact[form]
        result[identity] = (form, names[index], body)
    guid = bytes.fromhex('506df644d14dce11bf4e08003601c72a')
    navs = [b for _, _, b in result.values() if b[12:28] == guid]
    assert len(navs) == 1
    nav = navs[0]
    at = 28
    for _ in range(2):
        at += 4 + 4*u32(nav, at)
    at += 147
    n = u32(nav, at)
    assert nav[at+4:at+4+n] == b'JMFeatureNavigatorPartModified\0'
    at += 4 + n + 68 + 24
    count = u32(nav, at)
    ids = []
    for i in range(count):
        assert u32(nav, at+4+8*i) == 0
        ids.append(u32(nav, at+8+8*i))
    return result, [result[i] for i in ids[3:]]

table('status', 'variant_id', 'operation', 'exit_status')
table('features', 'variant_id', 'feature_order', 'type_id', 'class_name', 'count', 'scale_only')
table('classes', 'variant_id', 'type_id', 'class_name', 'count', 'scale_only')
table('partitions', 'variant_id', 'partition_stream_count', 'body_record_count')
table('topology', 'variant_id', 'record_order', 'u32_match', 'u32_match_count', 'unread_topology_record_count')
table('diffs', 'base_variant_id', 'variant_id', 'record_order', 'run_offset', 'run_length', 'factor_f64', 'small_u32_difference', 'noise_same_offset_count')
table('noise', 'class_name', 'record_order', 'run_offset', 'run_length')
saves = []
for v, stem in enumerate(variants):
    native = store / ('dr1053c-' + stem + '.par')
    listing = entries(json.loads(invoke(v, 'container', ['inspect', 'container', native, '--json'])))
    assert listing is not None
    paths = [e['path'] for e in listing if e.get('kind') == 'stream']
    cache = {}
    def extract(member):
        if member not in cache:
            cache[member] = invoke(v, 'extract', ['inspect', 'extract', native, member])
        return cache[member]
    obs, feats = objects(v, extract)
    dump = scratch / ('dump-' + str(v) + '.json')
    invoke(v, 'dump', ['dump', native, '-o', dump])
    summary = json.loads(invoke(v, 'inspect', ['inspect', native, '--json']))
    partitions = collections.defaultdict(list)
    for note in summary['summary']['notes']:
        m = re.fullmatch(r'structure partition (\S+) (\d+) (\d+) (\d+)', note)
        if m:
            partitions[m[1]].append(tuple(map(int, m.group(2, 3, 4))))
    row('partitions', v, len(partitions), sum(k == 12 for nodes in partitions.values() for k, _, _ in nodes))
    for member in partitions:
        extract(member)
    saves.append((obs, feats, partitions, cache))

base_classes = {name for obs, _, _, _ in saves[:2] for _, name, _ in obs.values()}
scale_classes = set.intersection(*[{name for _, name, _ in obs.values()} for obs, _, _, _ in saves[2:]]) - base_classes
for v, (obs, feats, _, _) in enumerate(saves):
    counts = collections.Counter((t, n) for t, n, _ in obs.values())
    for (t, n), count in sorted(counts.items()):
        row('classes', v, t, n, count, 'yes' if n in scale_classes else 'no')
    remaining = collections.Counter(n for _, n, _ in saves[0][1])
    for i, (t, n, _) in enumerate(feats):
        added = v >= 2 and remaining[n] == 0
        remaining[n] -= 1
        row('features', v, i, t, n, 1, 'yes' if added else 'no')

noise = collections.defaultdict(set)
for name in base_classes:
    aa = [b for _, n, b in saves[0][0].values() if n == name]
    bb = [b for _, n, b in saves[1][0].values() if n == name]
    for i in range(max(len(aa), len(bb))):
        for offset, length in runs(aa[i] if i < len(aa) else b'', bb[i] if i < len(bb) else b''):
            noise[name, i].add(offset)
            row('noise', name, i, offset, length)

source_ids = set()
unread = 0
for member, nodes in saves[0][2].items():
    data = saves[0][3][member]
    seen = set()
    unsupported = set()
    for kind, at, length in nodes:
        first = kind not in seen
        seen.add(kind)
        if 12 <= kind <= 19:
            p = at + 2
            if kind in unsupported:
                unread += 1
                continue
            if first:
                if data[p] != 255:
                    unsupported.add(kind)
                    unread += 1
                    continue
                p += 1
            source_ids.add(u32(data, p))
source_ids.discard(0)

base_features = collections.Counter(n for _, n, _ in saves[0][1])
scale_records = []
for v in range(2, 5):
    remaining = base_features.copy()
    added = []
    for t, name, body in saves[v][1]:
        if remaining[name]:
            remaining[name] -= 1
        else:
            added.append((name, body))
    assert added, 'no added feature record'
    scale_records.append(added)
    for i, (_, body) in enumerate(added):
        matches = sum(u32(body, p) in source_ids for p in range(len(body)-3))
        row('topology', v, i, 'yes' if matches else 'no', matches, unread)
for other in (3, 4):
    a, b = scale_records[0], scale_records[other-2]
    assert len(a) == len(b)
    for i, ((name, x), (other_name, y)) in enumerate(zip(a, b)):
        assert name == other_name
        path = scratch / 'record'
        path.write_bytes(x)
        invoke(other, 'struct', ['inspect', 'struct', path, '--layout', 'u16le:tag,u16le:form,u32le:id'])
        for offset, length in runs(x, y):
            starts = range(max(0, offset-7), min(offset+length, min(len(x), len(y))-7))
            factor = any(struct.unpack_from('<d', x, p)[0] == 2.0 and struct.unpack_from('<d', y, p)[0] == 3.0 for p in starts)
            starts = range(max(0, offset-3), min(offset+length, min(len(x), len(y))-3))
            small = any(1 <= abs(u32(x, p)-u32(y, p)) <= 16 for p in starts)
            row('diffs', 2, other, i, offset, length, 'yes' if factor else 'no', '1..16' if small else 'other', sum(offset in offsets for (cls, ordinal), offsets in noise.items() if cls == name))
for f in tables.values():
    f.close()
shutil.rmtree(scratch)
PY
