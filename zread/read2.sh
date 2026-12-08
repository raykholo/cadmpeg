#!/usr/bin/env bash
set -euo pipefail
: "${SE_PRIVATE_DR:?SE_PRIVATE_DR must name the private store}"
export PYTHONDONTWRITEBYTECODE=1
python3 - <<'PY'
import math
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
assert binary.is_file(), 'zread/bin/cadmpeg must exist'
out = Path('.lane/dr1053c5')
out.mkdir(parents=True, exist_ok=True)
scratch = Path(tempfile.mkdtemp(dir='/tmp'))
variants = ('boxsrc-a', 'boxsrc-b', 'scalebox2', 'scalebox3', 'scalebox2v2')
extra = json.loads(os.environ.get('SE_DR1053_EXTRA', '[]'))
assert isinstance(extra, list)
assert all(isinstance(s, str) and re.fullmatch(r'[a-zA-Z0-9_-]+', s) for s in extra)
variants += tuple(extra)
tables = {}

def row(name, *fields):
    f = tables[name]
    line = '\t'.join(map(str, fields)) + '\n'
    if f.tell() + len(line.encode('ascii')) >= 1024 * 1024:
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



table('slots', 'variant', 'source_class', 'source_length', 'slot_offset',
      'target_class', 'target_length', 'value_zero', 'value_one',
      'value_two', 'value_three', 'backlink_count')
table('numeric_pairs', 'base', 'variant', 'class', 'form', 'ordinal',
      'offset', 'repeat_match', 'control_class_present', 'control_overlap')
table('status', 'variant_id', 'operation', 'status')
table('inventory', 'variant_id', 'form', 'class', 'count')
table('diffs', 'base', 'variant', 'scope', 'form', 'ordinal', 'offset', 'length')
table('coverage', 'base', 'variant', 'scope', 'form', 'ordinal', 'base_length', 'length', 'changed_bytes')
table('candidates', 'base', 'variant', 'scope', 'form', 'ordinal', 'encoding', 'hypothesis', 'offset', 'repeat2_match', 'control_overlap')
table('candidate_counts', 'base', 'variant', 'scope', 'form', 'ordinal', 'encoding', 'hypothesis', 'count')
table('references', 'variant', 'depth', 'source_form', 'source_ordinal', 'offset', 'target_form', 'target_ordinal', 'self_match')
table('reference_counts', 'variant', 'depth', 'source_form', 'source_ordinal', 'count')
table('partitions', 'variant', 'ordinal', 'length', 'payload_offset')
saves = []
parts = []
for v, stem in enumerate(variants):
    native = store / 'native' / ('dr1053c-' + stem + '.par')
    listing = entries(json.loads(invoke(v, 'container', ['inspect', 'container', native, '--json'])))
    assert listing is not None
    cache = {}
    def extract(member):
        if member not in cache:
            cache[member] = invoke(v, 'extract', ['inspect', 'extract', native, member])
        return cache[member]
    obs = objects(v, extract)
    grouped = collections.defaultdict(list)
    locations = {}
    for identity, (form, name, data) in obs.items():
        ordinal = len(grouped[form, name])
        grouped[form, name].append(data)
        locations[identity] = (form, ordinal)
    for (form, name), records in sorted(grouped.items()):
        row('inventory', v, form, name, len(records))
    roots = [i for i, (f, n, _) in obs.items() if f == 41 and n == 'CLSID_JMPart']
    assert len(roots) == (1 if v >= 2 else 0)
    for identity in roots:
        data = obs[identity][2]
        for slot in (363, 383, 403, 423, 443):
            assert slot + 4 <= len(data)
            target = obs.get(u32(data, slot))
            assert target is not None
            tf, name, body = target
            assert name == 'Double Value Object' and len(body) >= 16
            value = struct.unpack_from('<d', body, 8)[0]
            assert math.isfinite(value)
            backlinks = sum(u32(body, p) == identity for p in range(8, len(body)-3))
            row('slots', v, obs[identity][1], len(data), slot, name, len(body),
                int(value == 0), int(value == 1), int(value == 2), int(value == 3), backlinks)
    frontier = roots
    seen = set(roots)
    for depth in (1, 2):
        following = []
        for identity in frontier:
            form, ordinal = locations[identity]
            data = obs[identity][2]
            count = 0
            for offset in range(8, len(data)-3):
                target = u32(data, offset)
                if target == 0 or target not in obs:
                    continue
                tf, to = locations[target]
                row('references', v, depth, form, ordinal, offset, tf, to, int(target == identity))
                count += 1
                if target not in seen:
                    seen.add(target)
                    following.append(target)
            row('reference_counts', v, depth, form, ordinal, count)
        frontier = following
    payloads = []
    for ordinal, member in enumerate(sorted(e['path'] for e in listing
            if e.get('kind') == 'stream' and is_primary(e['path']))):
        data = extract(member)
        offset = 0 if data.startswith(b'PS') else data.index(b'\n', data.index(b'**END_OF_HEADER')) + 1
        assert data[offset:offset+2] == b'PS'
        row('partitions', v, ordinal, len(data), offset)
        payloads.append(data[offset:])
    parts.append(payloads)
    saves.append(grouped)

def compare(a, b, scope, form, ordinal, aa, bb, repeat, noise):
    changed = list(runs(aa, bb))
    row('coverage', a, b, scope, form, ordinal, len(aa), len(bb), sum(n for _, n in changed))
    for offset, length in changed:
        row('diffs', a, b, scope, form, ordinal, offset, length)
    hypotheses = [('factor', 2., 3.), ('reciprocal', .5, 1/3),
                  ('percent', 200., 300.), ('percent_delta', 100., 200.)]
    for encoding in ('<f', '<d'):
        width = struct.calcsize(encoding)
        for hypothesis, x, y in hypotheses:
            patterns = struct.pack(encoding, x), struct.pack(encoding, y)
            count = 0
            for p in range(min(len(aa), len(bb))-width+1):
                if aa[p:p+width] == patterns[0] and bb[p:p+width] == patterns[1]:
                    count += 1
                    row('candidates', a, b, scope, form, ordinal, encoding[1:], hypothesis, p,
                        int(repeat[p:p+width] == aa[p:p+width]),
                        sum(q in noise for q in range(p, p+width)))
            row('candidate_counts', a, b, scope, form, ordinal, encoding[1:], hypothesis, count)
        count = 0
        for p in range(min(len(aa), len(bb))-width+1):
            if aa[p:p+width] == bb[p:p+width]:
                continue
            x = struct.unpack_from(encoding, aa, p)[0]
            y = struct.unpack_from(encoding, bb, p)[0]
            if (math.isfinite(x) and math.isfinite(y) and 1e-12 <= abs(x) <= 1e12
                    and math.isclose(y/x, 1.5, rel_tol=1e-6 if width == 4 else 1e-12)):
                count += 1
                row('candidates', a, b, scope, form, ordinal, encoding[1:], 'ratio_3_over_2', p,
                    int(repeat[p:p+width] == aa[p:p+width]),
                    sum(q in noise for q in range(p, p+width)))
        row('candidate_counts', a, b, scope, form, ordinal, encoding[1:], 'ratio_3_over_2', count)

keys = sorted(set().union(*(set(g) for g in saves)))
for key in keys:
    groups = [g.get(key, []) for g in saves]
    for ordinal in range(max(map(len, groups))):
        blobs = [g[ordinal] if ordinal < len(g) else b'' for g in groups]
        noise = {p for off, n in runs(blobs[0], blobs[1]) for p in range(off, off+n)}
        for a, b in ((0, 1), (2, 3), (2, 4), (3, 4)):
            if a == 2 and b == 3:
                compare(a, b, 'object', key[0], ordinal, blobs[a], blobs[b], blobs[4], noise)
            else:
                for offset, length in runs(blobs[a], blobs[b]):
                    row('diffs', a, b, 'object', key[0], ordinal, offset, length)
for key in keys:
    groups = [g.get(key, []) for g in saves[:5]]
    for ordinal in range(min(len(groups[2]), len(groups[3]), len(groups[4]))):
        aa, bb, repeat = (groups[v][ordinal] for v in (2, 3, 4))
        controls_present = ordinal < len(groups[0]) and ordinal < len(groups[1])
        noise = set()
        if controls_present:
            noise = {p for off, n in runs(groups[0][ordinal], groups[1][ordinal]) for p in range(off, off+n)}
        for p in range(8, min(len(aa), len(bb))-7):
            x, y = struct.unpack_from('<d', aa, p)[0], struct.unpack_from('<d', bb, p)[0]
            if math.isfinite(x) and math.isfinite(y) and 1e-12 <= abs(x) <= 1e12 and math.isclose(y/x, 1.5, rel_tol=1e-12):
                row('numeric_pairs', 2, 3, key[1], key[0], ordinal, p,
                    int(repeat[p:p+8] == aa[p:p+8]), int(controls_present),
                    sum(q in noise for q in range(p, p+8)))
for ordinal in range(max(map(len, parts))):
    blobs = [g[ordinal] if ordinal < len(g) else b'' for g in parts]
    noise = {p for off, n in runs(blobs[0], blobs[1]) for p in range(off, off+n)}
    compare(2, 3, 'partition_payload', -1, ordinal, blobs[2], blobs[3], blobs[4], noise)
    for a, b in ((0, 1), (2, 4), (3, 4)):
        for offset, length in runs(blobs[a], blobs[b]):
            row('diffs', a, b, 'partition_payload', -1, ordinal, offset, length)
for f in tables.values():
    f.close()
shutil.rmtree(scratch)
PY
