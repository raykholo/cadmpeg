#!/usr/bin/env bash
set -euo pipefail
cd -- "$(dirname -- "${BASH_SOURCE[0]}")/.."
exec python3 - <<'PY'
import collections
import json
import os
from pathlib import Path
import re
import shutil
import struct
import subprocess
import tempfile

OUT = Path('.lane/dft-a')
OUT.mkdir(parents=True, exist_ok=True)
BIN = Path('zread/bin/cadmpeg').resolve()
status = collections.defaultdict(lambda: collections.defaultdict(set))
streams = {}
classes = {}
rows = []


def step(index, name, action):
    try:
        result = action()
    except Exception as exc:
        status[name][type(exc).__name__].add(index)
        return None
    status[name]['OK'].add(index)
    return result


def safe_name(name):
    if not re.fullmatch(r'[A-Za-z0-9_ .\x01-\x06-]+', name):
        return 'unprintable'
    return name


def pattern(name):
    return re.sub(r'[0-9]+', 'N', safe_name(name))


def path_pattern(name):
    return '/'.join(pattern(part) for part in name.split('/'))


def add(table, key, index, length):
    if key not in table:
        table[key] = [set(), 0, length, length]
    item = table[key]
    item[0].add(index)
    item[1] += 1
    item[2] = min(item[2], length)
    item[3] = max(item[3], length)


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


def objects(data, items, names, links, record):
    require(len(data) >= 8 and u32(data, 0) == 0x6C90F544)
    require(u32(data, 4) == len(items))
    for i, (start, identity, form, flags) in enumerate(items):
        def read_object():
            end = items[i + 1][0] if i + 1 < len(items) else len(data)
            require(8 <= start <= end <= len(data) and end - start >= 8)
            require(u16(data, start) == 0x5151 and u16(data, start + 2) == form)
            require(u32(data, start + 4) == identity)
            declaration = form
            if not flags & 0x2000 and form < len(links) and links[form] != 65535:
                declaration = links[form]
            require(declaration < len(names))
            return names[declaration], end - start
        record(read_object)


def inventory(index, file, scratch):
    size = step(index, 'size', lambda: file.stat().st_size)
    listing = step(index, 'container', lambda: json.loads(run('container', '--json', file))['entries'])
    if listing is None:
        rows.append((index, '' if size is None else ((size + 65535) // 65536) * 64, '', ''))
        return
    members = {}
    storages = 0
    for entry in listing:
        name = entry.get('path', entry.get('name'))
        if not isinstance(name, str):
            raise ValueError()
        if entry.get('kind') == 'storage' or name.endswith('/'):
            storages += 1
            continue
        length = int(entry.get('size', entry.get('uncompressed_size')))
        members[name] = length
        parent, _, leaf = name.rpartition('/')
        add(streams, (path_pattern(parent), pattern(leaf)), index, length)
    rows.append((index, '' if size is None else ((size + 65535) // 65536) * 64,
                 storages, len(members)))

    def extract(name):
        destination = scratch / 'stream'
        destination.unlink(missing_ok=True)
        run('extract', file, name, '-o', destination)
        return destination.read_bytes()

    tables = [name for name in members if name.split('/')[-1].lower() == 'psmtypetable']
    if not tables:
        step(index, 'type_table', lambda: require(False))
    for table in tables:
        parsed = step(index, 'type_table', lambda: type_table(extract(table)))
        if parsed is None:
            continue
        names, links = parsed
        prefix = table[:-len('PSMtypetable')]
        maps = [name for name in members if re.fullmatch(
            re.escape(prefix) + r'PSMspacemap/0x[0-9a-fA-F]{8}', name, re.IGNORECASE)]
        if not maps:
            step(index, 'space_map', lambda: require(False))
        for name in maps:
            items = step(index, 'space_map', lambda: space_map(extract(name)))
            if items is None:
                continue
            cluster = int(name.rsplit('/', 1)[1], 16)
            def read_cluster():
                require(cluster & 8191 == 0)
                data = extract(prefix + 'PSMcluster' + str(cluster >> 13))
                def record(action):
                    result = step(index, 'object', action)
                    if result is not None:
                        klass, length = result
                        add(classes, (path_pattern(table), safe_name(klass)), index, length)
                objects(data, items, names, links, record)
            step(index, 'cluster', read_cluster)


def write(name, header, values):
    with (OUT / (name + '.counts.tsv')).open('w', encoding='utf-8') as target:
        for row in [header, *values]:
            target.write('\t'.join(map(str, row)) + '\n')


def input_files():
    root = os.environ['SE_PRIVATE_DR']
    require(bool(root))
    native = Path(root) / 'native'
    require(native.is_dir())
    return sorted(native.glob('*.dft'))


scratch = None
try:
    files = step(-1, 'input', input_files)
    if files is not None:
        # Keep all temporary bytes inside the lane.
        scratch = Path(tempfile.mkdtemp(dir='.lane'))
        for index, file in enumerate(files):
            step(index, 'file', lambda: inventory(index, file, scratch))
finally:
    if scratch is not None:
        step(-1, 'cleanup', lambda: shutil.rmtree(scratch))
    write('files', ('index', 'size_kib_64', 'storages', 'streams'), rows)
    write('streams', ('storage_pattern', 'stream_pattern', 'files', 'min_length', 'max_length'),
          [(*key, len(value[0]), value[2], value[3]) for key, value in sorted(streams.items())])
    write('classes', ('table_pattern', 'class', 'files', 'objects', 'min_length', 'max_length'),
          [(*key, len(value[0]), *value[1:]) for key, value in sorted(classes.items())])
    write('status', ('step', 'result', 'files'),
          [(name, result, len(indices)) for name, results in sorted(status.items())
           for result, indices in sorted(results.items())])
PY
