#!/usr/bin/env bash
set -euo pipefail
: "${SE_PRIVATE_DR:?SE_PRIVATE_DR must name the private store}"
cd "$(dirname "$0")/.."
mkdir -p .lane/dr1099h
python3 - <<'PY'
import csv
import os
from pathlib import Path
import re
import struct
import subprocess
import tomllib

out = Path('.lane/dr1099h')
store = Path(os.environ['SE_PRIVATE_DR'])
binary = Path('zread/bin/cadmpeg').resolve()
layout = tomllib.loads(Path('docs/layouts/solidedge.toml').read_text())
records = {r['name']: r for r in layout['record']}

def field(record, name):
    return next(f['offset'] for f in records[record]['field'] if f['name'] == name)

def number(data, record, name, code, base=0):
    return struct.unpack_from('<' + code, data, base + field(record, name))[0]

with (out / 'status.counts.tsv').open('w') as status_file, \
     (out / 'objects.counts.tsv').open('w') as objects_file, \
     (out / 'pairs.counts.tsv').open('w') as pairs_file:
    status = csv.writer(status_file, delimiter='\t')
    inventory = csv.writer(objects_file, delimiter='\t')
    pairs = csv.writer(pairs_file, delimiter='\t')
    status.writerow(['input_index', 'operation_id', 'exit_status'])
    inventory.writerow(['input_index', 'record_type_id', 'ordinal', 'offset', 'length'])
    pairs.writerow(['pair_index', 'record_type_id', 'ordinal', 'length_a', 'length_b', 'run_offset', 'run_length', 'exit_status'])

    def extract(path, member, index, operation):
        result = subprocess.run([str(binary), 'inspect', 'extract', str(path), member],
                                stdout=subprocess.PIPE, stderr=subprocess.DEVNULL, timeout=120)
        status.writerow([index, operation, result.returncode])
        if result.returncode:
            raise ValueError('extract')
        return result.stdout

    def objects(cluster, space):
        assert space[:4] == b'sseg'
        count = number(space, 'space_map_header', 'item_count', 'H')
        free = number(space, 'space_map_header', 'free_count', 'H')
        at = records['space_map_header']['size'] + 2 * free
        items = []
        for _ in range(count):
            size = number(space, 'space_map_item', 'length', 'H', at) + 2
            assert size >= records['space_map_item']['size'] and at + size <= len(space)
            offset = number(space, 'space_map_item', 'object_offset', 'I', at)
            form = number(space, 'space_map_item', 'form_word', 'H', at) >> 6
            ident = number(space, 'space_map_item', 'object_id', 'I', at)
            items.append((offset, form, ident))
            at += size
        assert at == len(space)
        grouped = {}
        for i, (offset, form, ident) in enumerate(items):
            end = items[i + 1][0] if i + 1 < len(items) else len(cluster)
            assert records['cluster_header']['size'] <= offset < end <= len(cluster)
            data = cluster[offset:end]
            assert number(data, 'object_frame', 'form', 'H') == form
            assert number(data, 'object_frame', 'object_id', 'I') == ident
            grouped.setdefault(form, []).append((offset, data))
        return grouped

    variants = ['block', 'pin', 'axial-base', 'axial-equal', 'axial-anti',
                'axial-unset', 'axial-flip', 'axial-argfalse', 'axial-cs-base',
                'axial-cs-anti', 'sketchdim-base', 'sketchdim-equal',
                'sketchdim-driven', 'sketchdim-preset', 'sketchdim-value',
                'featdim-base', 'featdim-equal', 'featdim-driven']
    loaded = {}
    for index, variant in enumerate(variants):
        extension = '.asm' if variant.startswith('axial-') else '.par'
        path = store / 'native' / ('dr1099h-' + variant + extension)
        try:
            cluster = extract(path, 'PSMcluster0', index, 1)
            space = extract(path, 'PSMspacemap/0x00000000', index, 2)
            grouped = objects(cluster, space)
            loaded[variant] = grouped
            for form, entries in sorted(grouped.items()):
                for ordinal, (offset, data) in enumerate(entries):
                    inventory.writerow([index, form, ordinal, offset, len(data)])
            status.writerow([index, 3, 0])
        except (ValueError, AssertionError, struct.error, OSError, subprocess.TimeoutExpired):
            status.writerow([index, 3, 1])

    comparisons = [('axial-base', v) for v in
                   ['axial-equal', 'axial-anti', 'axial-unset', 'axial-flip', 'axial-argfalse']]
    comparisons += [('axial-cs-base', 'axial-cs-anti')]
    comparisons += [('sketchdim-base', v) for v in
                    ['sketchdim-equal', 'sketchdim-driven', 'sketchdim-preset', 'sketchdim-value']]
    comparisons += [('featdim-base', 'featdim-equal'), ('featdim-base', 'featdim-driven'),
                    ('sketchdim-driven', 'sketchdim-preset')]
    for pair_index, (left, right) in enumerate(comparisons):
        if left not in loaded or right not in loaded:
            pairs.writerow([pair_index, -1, -1, 0, 0, -1, 0, 2])
            continue
        a, b = loaded[left], loaded[right]
        for form in sorted(a.keys() | b.keys()):
            aa, bb = a.get(form, []), b.get(form, [])
            if len(aa) != len(bb):
                pairs.writerow([pair_index, form, -1, len(aa), len(bb), -1, 0, 3])
                continue
            for ordinal, ((_, x), (_, y)) in enumerate(zip(aa, bb)):
                fds = []
                try:
                    for data in (x, y):
                        fd = os.memfd_create('probe', 0)
                        fds.append(fd)
                        with os.fdopen(os.dup(fd), 'wb') as stream:
                            stream.write(data)
                    result = subprocess.run(
                        [str(binary), 'inspect', 'cmp', *['/proc/self/fd/' + str(fd) for fd in fds],
                         '--gap', '0', '--context', '0', '--max-runs', '0'],
                        pass_fds=fds, stdout=subprocess.PIPE, stderr=subprocess.DEVNULL, timeout=120)
                    runs = re.findall(rb'^  0x([0-9a-f]+)\.\.0x[0-9a-f]+  ([0-9]+) bytes$',
                                      result.stdout, re.MULTILINE)
                    for offset, length in runs:
                        pairs.writerow([pair_index, form, ordinal, len(x), len(y),
                                        int(offset, 16), int(length), result.returncode])
                    if not runs:
                        pairs.writerow([pair_index, form, ordinal, len(x), len(y), -1, 0, result.returncode])
                except (OSError, subprocess.TimeoutExpired):
                    pairs.writerow([pair_index, form, ordinal, len(x), len(y), -1, 0, 2])
                finally:
                    for fd in fds:
                        os.close(fd)
PY
