#!/usr/bin/env bash
set -euo pipefail
cd -- "$(dirname -- "${BASH_SOURCE[0]}")/.."
exec python3 - <<'PY'
import collections
import csv
import json
import math
import os
from pathlib import Path
import re
import shutil
import struct
import subprocess
import tempfile

OUT = Path('.lane/dft-d')
BIN = Path('zread/bin/cadmpeg').resolve()
ROLES = 'base sheet-a4 sheet-a2 sheet-ansi-b scale-2 scale-5 move proj-right proj-top proj-3 first-angle section detail note 2sheets rot repeat-a repeat-b'.split()
CLASSES = ('JSheet Object', 'JSheets Object', 'SheetView', 'CLSID_JSheetGroup',
           'CLSID_JBackgroundSheetWrapper', 'View Set Object')
PAIRS = [('base', role) for role in ('sheet-a4', 'sheet-a2', 'sheet-ansi-b', '2sheets')] + [('repeat-a', 'repeat-b')]
status = []


def step(role, name, action):
    try:
        result = action()
    except Exception as exc:
        status.append((role, name, 'failed', type(exc).__name__))
        return None
    status.append((role, name, 'OK', ''))
    return result


def run(*args):
    return subprocess.run([str(BIN), 'inspect', *map(str, args)],
                          check=True, stdout=subprocess.PIPE,
                          stderr=subprocess.PIPE, timeout=120).stdout


def u16(data, at):
    return struct.unpack_from('<H', data, at)[0]


def u32(data, at):
    return struct.unpack_from('<I', data, at)[0]


def require(condition):
    if not condition:
        raise ValueError()


# Fixed layouts: docs/layouts/solidedge.toml.
def section(data, at):
    require(at + 20 <= len(data) and data[at:at + 4] == b'ePyT')
    count = u16(data, at + 10)
    require(count == u16(data, at + 14))
    return count


def type_table(data):
    count = section(data, 0)
    at = 20
    names = []
    for index in range(count):
        require(at + 30 <= len(data) and u32(data, at + 16) == index)
        parent = u16(data, at + 22)
        require(u16(data, at + 20) == 1 and (parent == 65535 or parent < index))
        size = u16(data, at + 28)
        start = at + 30
        end = start + size
        require(size > 0 and end + 2 <= len(data) and data[end - 1] == 0)
        names.append(data[start:end - 1].decode('ascii'))
        at = end + 2 + u16(data, end)
        require(at <= len(data))
    count = section(data, at)
    at += 20
    require(at + count * 26 == len(data))
    return names, [u16(data, at + i * 26 + 18) for i in range(count)]


def space_map(data):
    require(len(data) >= 12 and data[:4] == b'sseg')
    count = u16(data, 4)
    at = 12 + 2 * u16(data, 10)
    require(at <= len(data) and count <= (len(data) - at) // 18)
    items = []
    for _ in range(count):
        size = u16(data, at) + 2
        require(size >= 18 and at + size <= len(data))
        items.append((u32(data, at + 2), u32(data, at + 6),
                      u16(data, at + 10) >> 6, u16(data, at + 16)))
        at += size
    require(at == len(data))
    return items


def inventory(file, scratch):
    listing = json.loads(run('container', '--json', file))['entries']
    members = []
    for entry in listing:
        name = entry.get('path', entry.get('name'))
        require(isinstance(name, str))
        if entry.get('kind') != 'storage' and not name.endswith('/'):
            members.append(name)

    def extract(name):
        destination = scratch / 'stream'
        destination.unlink(missing_ok=True)
        run('extract', file, name, '-o', destination)
        return destination.read_bytes()

    tables = sorted(n for n in members if n.split('/')[-1].lower() == 'psmtypetable')
    require(bool(tables))
    records = []
    for scope, table in enumerate(tables, 1):
        names, links = type_table(extract(table))
        require(all(re.fullmatch(r'[A-Za-z0-9_ .-]+', n) for n in names))
        prefix = table[:-len('PSMtypetable')]
        maps = sorted(n for n in members if re.fullmatch(
            re.escape(prefix) + r'PSMspacemap/0x[0-9a-fA-F]{8}', n, re.IGNORECASE))
        require(bool(maps))
        for name in maps:
            items = space_map(extract(name))
            cluster = int(name.rsplit('/', 1)[1], 16)
            require(cluster & 8191 == 0)
            data = extract(prefix + 'PSMcluster' + str(cluster >> 13))
            require(len(data) >= 8 and u32(data, 0) == 0x6C90F544)
            require(u32(data, 4) == len(items))
            for i, (start, identity, form, flags) in enumerate(items):
                end = items[i + 1][0] if i + 1 < len(items) else len(data)
                require(8 <= start <= end <= len(data) and end - start >= 8)
                require(u16(data, start) == 0x5151 and u16(data, start + 2) == form)
                require(u32(data, start + 4) == identity)
                declaration = form
                if not flags & 0x2000 and form < len(links) and links[form] != 65535:
                    declaration = links[form]
                require(declaration < len(names))
                records.append((identity, scope, names[declaration], data[start:end]))
    records.sort(key=lambda r: (r[0], r[1]))
    require(len({(r[1], r[0]) for r in records}) == len(records))
    ranks = collections.Counter()
    result = []
    for id_rank, (identity, scope, klass, data) in enumerate(records, 1):
        ranks[klass] += 1
        result.append((identity, scope, klass, data, ranks[klass], id_rank))
    return result


def groups(records):
    result = collections.defaultdict(list)
    for record in records:
        result[record[2]].append(record)
    return result


def write(name, header, rows):
    with (OUT / (name + '.counts.tsv')).open('w', encoding='utf-8', newline='') as target:
        writer = csv.writer(target, delimiter='\t', lineterminator='\n')
        writer.writerow(header)
        writer.writerows(rows)
    require((OUT / (name + '.counts.tsv')).stat().st_size < 1024 * 1024)



def candidates(role, records):
    targets = {(r[1], r[0]): r for r in records}
    for identity, scope, klass, data, rank, _ in records:
        if klass not in CLASSES:
            continue
        yield role, klass, rank, 'object-length', 0, len(data), '', ''
        for at in range(8, len(data) - 3):
            target = targets.get((scope, u32(data, at)))
            if target is not None and target[0] != identity:
                yield role, klass, rank, 'reference', at, target[2], target[4], ''
            count = u32(data, at)
            if count <= len(records):
                for stride in (4, 5):
                    start = at + 4
                    end = start + stride * count
                    if count and end <= len(data) and all(
                            (scope, u32(data, start + stride * i)) in targets
                            for i in range(count)):
                        classes = {targets[(scope, u32(data, start + stride * i))][2]
                                   for i in range(count)}
                        label = next(iter(classes)) if len(classes) == 1 else 'mixed'
                        yield role, klass, rank, 'counted-reference-list', at, count, stride, label
        if klass != 'JSheet Object':
            continue
        end = 8
        while end + 4 <= len(data) and (scope, u32(data, end)) in targets:
            end += 4
        yield role, klass, rank, 'reference-run-end', end, '', '', ''
        for at in range(8, min(len(data) - 3, end + 110)):
            for width, fmt in ((1, '<B'), (2, '<H'), (4, '<I')):
                value = struct.unpack_from(fmt, data, at)[0]
                if value <= len(records):
                    yield role, klass, rank, 'bounded-scalar', at, width, value, at - end
        for at in range(end, len(data) - 3):
            count = u32(data, at)
            stop = at + 4 + 2 * count
            if 1 <= count <= 128 and stop <= len(data):
                units = struct.unpack_from('<' + 'H' * count, data, at + 4)
                if all(32 <= unit < 127 for unit in units):
                    yield role, klass, rank, 'name-frame', at, count, stop, at - end


scratch = None
try:
    OUT.mkdir(parents=True, exist_ok=True)
    def inputs():
        root = os.environ['SE_PRIVATE_DR']
        require(bool(root))
        return Path(root) / 'native'
    native = step('all', 'input', inputs)
    scratch = Path(tempfile.mkdtemp(dir='.lane'))
    rows=[]
    if native is not None:
        for role in ROLES:
            records=step(role,'inventory',lambda: inventory(native / ('dft1-'+role+'.dft'),scratch))
            if records is not None:
                result=step(role,'candidates',lambda: list(candidates(role,records)))
                rows.extend(result or [])
    chunks = [[]]
    chunk_bytes = 64
    for row in rows:
        row_bytes = len(('\t'.join(map(str, row)) + '\n').encode('utf-8'))
        if len(chunks[-1]) == 15000 or chunk_bytes + row_bytes >= 1000000:
            chunks.append([])
            chunk_bytes = 64
        chunks[-1].append(row)
        chunk_bytes += row_bytes
    for i, chunk in enumerate(chunks):
        step('all', 'write_candidates', lambda i=i, chunk=chunk: write(
            'candidates-%d' % i,
            ('role', 'class', 'rank', 'candidate', 'offset', 'a', 'b', 'c'), chunk))
finally:
    if scratch is not None:
        step('all','cleanup',lambda: shutil.rmtree(scratch))
    write('status',('role','step','result','exception_type'),status)
PY
