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

OUT = Path('.lane/dft-h')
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


rows = []
chunk = 0
budget = 0


def emit(role, klass, rank, event, offset, a='', b='', c='', d=''):
    global chunk, budget, rows
    row = (role, klass, rank, event, offset, a, b, c, d)
    size = len(('\t'.join(map(str, row)) + '\n').encode('utf-8'))
    if budget + size > 900000:
        flush()
    rows.append(row)
    budget += size


def flush():
    global chunk, budget, rows
    write('candidates-%d' % chunk,
          ('role', 'class', 'rank', 'event', 'offset', 'a', 'b', 'c', 'd'), rows)
    chunk += 1
    rows = []
    budget = 0


def analyse(role, records):
    targets = {(r[1], r[0]): r for r in records}
    for _, scope, klass, data, rank, _ in records:
        if klass not in ('JSheet Object', 'JSheets Object', 'CLSID_JSheetGroup', 'View Set Object'):
            continue
        emit(role, klass, rank, 'record-size', 0, len(data))
        for at in range(len(data)):
            for width in (1, 2, 4):
                if at + width > len(data):
                    continue
                value = int.from_bytes(data[at:at + width], 'little')
                emit(role, klass, rank, 'scalar', at, width, value)
                if width == 4:
                    target = targets.get((scope, value))
                    if target is not None:
                        emit(role, klass, rank, 'reference-candidate', at,
                             target[2], target[4],
                             target[4] if target[2] == 'JSheet Object' else '')


def compare(left_role, left, right_role, right):
    a = {(r[2], r[4]): r for r in left}
    b = {(r[2], r[4]): r for r in right}
    targets = {(r[1], r[0]): r for r in right}
    tab = {}
    for r in right:
        if r[2] == 'CLSID_JSheetGroup':
            data = r[3]
            count = u32(data, 8)
            require(12 + 4 * count <= len(data))
            for i in range(count):
                tab[r[1], u32(data, 12 + 4 * i)] = i + 1
    for key in sorted(a.keys() | b.keys()):
        if key not in a or key not in b:
            emit(right_role, *key, 'pair-unmatched', 0, left_role)
            continue
        old, new = a[key], b[key]
        x, y = old[3], new[3]
        for at in range(max(len(x), len(y))):
            av = x[at] if at < len(x) else -1
            bv = y[at] if at < len(y) else -1
            if av == bv:
                continue
            emit(right_role, *key, 'pair-byte', at, left_role, av, bv)
            for start in range(max(8, at - 3), min(at + 1, len(y) - 3)):
                value = u32(y, start)
                target = targets.get((new[1], value))
                if target is not None:
                    emit(right_role, *key, 'pair-reference-candidate', start,
                         target[2], target[4], tab.get((new[1], value), ''), left_role)


scratch = None
try:
    OUT.mkdir(parents=True, exist_ok=True)
    native = step('all', 'input', lambda: Path(os.environ['SE_PRIVATE_DR']) / 'native')
    scratch = Path(tempfile.mkdtemp(dir='/tmp'))
    roles = ['dft1-' + r for r in ROLES] + ['dft2-' + r for r in
             ('3sheets', '3sheets-reorder', 'rename', 'rename-long', 'noview', 'bg-a2')]
    roles += ['dft3-active1', 'dft3-active2', 'dft3-active3']
    inventories = {}
    if native is not None:
        for role in roles:
            file = native / (role + '.dft')
            if not file.is_file():
                status.append((role, 'inventory', 'missing', ''))
                continue
            records = step(role, 'inventory', lambda: inventory(file, scratch))
            if records is not None:
                inventories[role] = records
                step(role, 'analyse', lambda: analyse(role, records))
    if native is None:
        for role in roles:
            status.append((role, 'inventory', 'missing', ''))
    pairs = [('dft3-active1', 'dft3-active2'),
             ('dft3-active1', 'dft3-active3'), ('dft3-active2', 'dft3-active3'),
             ('dft1-base', 'dft2-rename'), ('dft2-rename', 'dft2-rename-long')]
    for left, right in pairs:
        if left in inventories and right in inventories:
            step(right, 'compare-' + left,
                 lambda: compare(left, inventories[left], right, inventories[right]))
        else:
            status.append((right, 'compare-' + left, 'missing', ''))
    flush()
finally:
    if scratch is not None:
        step('all', 'cleanup', lambda: shutil.rmtree(scratch))
    write('status', ('role', 'step', 'result', 'exception_type'), status)
PY
