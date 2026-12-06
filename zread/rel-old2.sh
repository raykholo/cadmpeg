#!/usr/bin/env bash
set -eu
: "${BBQ_ZIP:?BBQ_ZIP is required}"
cd "$(dirname "$0")/.."
export PYTHONDONTWRITEBYTECODE=1
python3 - 2>/dev/null <<'PYTHON'
import collections
import json
import math
import os
from pathlib import Path
import re
import shutil
import struct
import subprocess
import tempfile
import tomllib

binary = 'zread/bin/cadmpeg'
out = Path('.lane/rel-old2')
out.mkdir(parents=True, exist_ok=True)
with open('docs/layouts/solidedge.toml', 'rb') as stream:
    layouts = {r['name']: r for r in tomllib.load(stream)['record']}
# Only class tokens already present in repository source can leave the probe.
allowed = set()
for path in Path('crates/cadmpeg-codec-solidedge/src').rglob('*.rs'):
    allowed.update(re.findall(r'"((?:CLSID_)?[A-Za-z0-9_]+|Constraints Collection Object|INGR Document Storage Object)"', path.read_text()))
allowed |= {c.removeprefix('CLSID_') for c in allowed}
def label(c):
    return c if c in allowed else 'other-class'
def relation(c):
    return c.endswith('Constraint')
def u16(b, p):
    return struct.unpack_from('<H', b, p)[0]


def u32(b, p):
    return struct.unpack_from('<I', b, p)[0]


def run_binary(args, timeout):
    return subprocess.run([binary] + args, stdout=subprocess.PIPE,
                          stderr=subprocess.DEVNULL, timeout=timeout, check=False)


def extract(path, member):
    result = run_binary(['inspect', 'extract', str(path), member], 60)
    if result.returncode:
        raise ValueError('extract')
    return result.stdout


def streams(path):
    result = run_binary(['inspect', 'container', str(path), '--json'], 60)
    if result.returncode:
        raise ValueError('container')
    document = json.loads(result.stdout)
    names = [e['path'] for e in document.get('entries', []) if e.get('kind') == 'stream']
    return {name: extract(path, name) for name in names}


def records(members):
    table = members['PSMtypetable']
    assert table[:4] == b'ePyT'
    n = u16(table, 10)
    assert n == u16(table, 14)
    names = []
    at = 20
    for index in range(n):
        assert u32(table, at + 16) == index
        length = u16(table, at + 28)
        names.append(table[at + 30:at + 30 + length].rstrip(b'\0').decode('ascii'))
        at += 32 + length + u16(table, at + 30 + length)
    assert table[at:at + 4] == b'ePyT'
    k = u16(table, at + 10)
    assert k == u16(table, at + 14)
    compact = [u16(table, at + 20 + 26 * i + 18) for i in range(k)]
    assert at + 20 + 26 * k == len(table)
    space = members['PSMspacemap/0x00000000']
    cluster = members['PSMcluster0']
    assert space[:4] == b'sseg'
    assert u32(cluster, 0) == 0x6c90f544
    count = u16(space, 4)
    assert u32(cluster, 4) == count
    at = 12 + 2 * u16(space, 10)
    items = []
    for _ in range(count):
        length = u16(space, at)
        assert length >= 16 and at + length + 2 <= len(space)
        items.append((u32(space, at + 2), u32(space, at + 6),
                      u16(space, at + 10) >> 6, u16(space, at + 16)))
        at += length + 2
    assert at == len(space)
    result = collections.defaultdict(list)
    for i, (start, ident, form, flags) in enumerate(items):
        end = items[i + 1][0] if i + 1 < count else len(cluster)
        assert 8 <= start <= end <= len(cluster)
        data = cluster[start:end]
        assert len(data) >= 8
        assert (u16(data, 0), u16(data, 2), u32(data, 4)) == (0x5151, form, ident)
        decl = form if flags & 0x2000 or form >= k or compact[form] == 0xffff else compact[form]
        result[names[decl]].append(data)
    return result


def write(name, header, rows):
    with (out / (name + '.counts.tsv')).open('w') as stream:
        stream.write(header + '\n')
        size = len(header) + 1
        for row in rows:
            line = '\t'.join(map(str, row)) + '\n'
            if size + len(line) >= 1000000:
                stream.write('truncated\n')
                break
            stream.write(line)
            size += len(line)

def offsets(b):
    return sorted(set(range(0, max(0, len(b)-3), 4)) | set(range(min(64, max(0, len(b)-3)))))

def classify(b, at, ids):
    value = u32(b, at)
    if value in ids:
        return 'reference', label(ids[value][0])
    if value < 4096:
        return 'small-int', value
    if at + 8 <= len(b):
        real = struct.unpack_from('<d', b, at)[0]
        if math.isfinite(real) and abs(real) < 1000:
            magnitude = abs(real)
            return 'f64-candidate', ('0' if magnitude == 0 else '<1e-3' if magnitude < .001 else '<1' if magnitude < 1 else '<1e3')
    return 'other', '-'

objects, lists, matches, status = [], [], [], []
scratch = Path(tempfile.mkdtemp(dir='/tmp'))
try:
    archive = Path(os.environ['BBQ_ZIP'])
    result = run_binary(['inspect', 'container', str(archive), '--json'], 60)
    if result.returncode:
        raise ValueError('archive')
    names = sorted(e['name'] for e in json.loads(result.stdout)['entries']
                   if e['name'].lower().endswith('.asm'))
    for fi, name in enumerate(names):
        try:
            path = scratch / (str(fi) + '.asm')
            path.write_bytes(extract(archive, name))
            groups = records({s: extract(path, s) for s in
                              ('PSMtypetable', 'PSMspacemap/0x00000000', 'PSMcluster0')})
            ids = {u32(b, 4): (c, b) for c, group in groups.items() for b in group}
            relations = {i for i, (c, b) in ids.items() if relation(c)}
            selected = set(relations)
            # Scan all candidate reference slots, including shifted pick slots.
            for ident in relations:
                b = ids[ident][1]
                for at in offsets(b):
                    target = u32(b, at)
                    if target in ids and target not in relations and at >= 8:
                        selected.add(target)
            for ordinal, ident in enumerate(sorted(selected)):
                c, b = ids[ident]
                for at in offsets(b):
                    objects.append((fi, ordinal, 'relation' if ident in relations else 'referenced',
                                    label(c), len(b), at, *classify(b, at, ids)))
                if ident not in relations or len(b) not in (52, 40, 32):
                    continue
                kind = 'assembly_planar' if 'Planar' in c else 'assembly_axial' if 'Axial' in c else None
                if kind is None:
                    continue
                fields = {f['name']: f['offset'] for f in layouts[kind]['field']}
                for field, base in fields.items():
                    if field not in ('operand_first', 'operand_second', 'pick_first', 'pick_second', 'flags'):
                        continue
                    for shift in range(-24, 25):
                        at = base + shift
                        if at < 8 or at + 4 > len(b):
                            continue
                        category, detail = classify(b, at, ids)
                        target = ids.get(u32(b, at), ('', b''))[0].removeprefix('CLSID_')
                        match = (target == 'JAsmReference' if field.startswith('operand') else
                                 target == 'JMembassy' if field.startswith('pick') else category == 'small-int')
                        matches.append((fi, ordinal, label(c), len(b), field, base, shift, at, category, detail, int(match)))
            collections_found = groups.get('Constraints Collection Object', [])
            for ci, b in enumerate(collections_found):
                count = u32(b, next(f['offset'] for f in layouts['constraints_collection']['field'] if f['name'] == 'count'))
                count_at = next(f['offset'] for f in layouts['constraints_collection']['field'] if f['name'] == 'count')
                payload = count_at + 4
                first = payload + (count + 7)//8
                room = max(0, len(b)-first)//5
                lists.append((fi, ci, 'summary', count, first, room, '-', '-', '-', '-'))
                seen = set()
                for entry in range(min(count, room)):
                    at = first + 5*entry
                    ident = u32(b, at)
                    target = ids.get(ident)
                    lists.append((fi, ci, 'entry', entry, at, b[at+4], int(target is not None), label(target[0]) if target else '-', int(ident in seen), int(b[at+4] == 0)))
                    if b[at+4] == 0:
                        seen.add(ident)
                for start in sorted({payload, first}):
                    for stride in (4, 5, 8, 9, 12):
                        slots = min(count, max(0, len(b)-start-4)//stride+1) if start+4 <= len(b) else 0
                        resolved = sum(u32(b, start+j*stride) in relations for j in range(slots))
                        lists.append((fi, ci, 'stride', stride, start, slots, resolved, '-', '-', '-'))
            status.append((fi, 'ok', len(relations), len(collections_found)))
        except (ValueError, AssertionError, IndexError, KeyError, struct.error, UnicodeError, subprocess.TimeoutExpired):
            status.append((fi, 'parse-error', '-', '-'))
finally:
    shutil.rmtree(scratch)
write('objects', 'file\tobject_ordinal\trole\tclass\tlength\toffset\tcategory\tdetail', objects)
write('list', 'file\tlist_ordinal\tkind\tentry_or_stride_or_count\toffset\tmark_or_room_or_slots\tresolves_or_relation_hits\tclass\tduplicate\taccepted_mark', lists)
write('matches', 'file\tobject_ordinal\tclass\tlength\tfield\tcurrent_offset\tshift\toffset\tcategory\tdetail\tmatch', matches)
write('status', 'file\tstatus\trelations\tlists', status)
PYTHON
