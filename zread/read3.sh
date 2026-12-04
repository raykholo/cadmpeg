#!/usr/bin/env bash
set -euo pipefail
: "${SE_PRIVATE_DR:?SE_PRIVATE_DR must name the private store}"
export PYTHONDONTWRITEBYTECODE=1
python3 - <<'PY'
import json
import os
from pathlib import Path
import subprocess

store = Path(os.environ['SE_PRIVATE_DR'])
binary = Path('zread/bin/cadmpeg').resolve()
out = Path('.lane/dr1053c')
out.mkdir(parents=True, exist_ok=True)
variants = ('base', 'equal', 'depth15', 'depth60', 'major18', 'minor4', 'reverse')

def invoke(args):
    try:
        result = subprocess.run([str(binary), *args], stdout=subprocess.PIPE,
                                stderr=subprocess.DEVNULL, timeout=90, check=False)
        return result.returncode, result.stdout
    except subprocess.TimeoutExpired:
        return 124, b''
    except OSError:
        return 127, b''

def differing_runs(base, data, noise=None):
    count = total = 0
    first = last = None
    retained = []
    start = None
    end = max(len(base), len(data))
    for offset in range(end + 1):
        differs = offset < end and (
            offset >= len(base) or offset >= len(data)
            or base[offset] != data[offset])
        if differs and noise is not None:
            differs = (offset < len(base) and offset < len(noise)
                       and base[offset] == noise[offset])
        if differs and start is None:
            start = offset
        if not differs and start is not None:
            length = offset - start
            count += 1
            total += length
            if first is None:
                first = start
            last = start
            if len(retained) < 32:
                retained.append((start, length))
            start = None
    return count, total, first, last, retained


def row(output, *fields):
    line = '\t'.join(str(field) for field in fields) + '\n'
    if output.tell() + len(line.encode('ascii')) > 512 * 1024:
        raise RuntimeError('counts table exceeds structural output limit')
    output.write(line)


with (out / 'inventory.counts.tsv').open('w', encoding='ascii') as inventory, \
     (out / 'differences.counts.tsv').open('w', encoding='ascii') as differences, \
     (out / 'status.counts.tsv').open('w', encoding='ascii') as status:
    row(inventory, 'variant_id', 'member', 'length')
    row(differences, 'variant_id', 'member', 'comparison_id', 'run_count', 'differing_bytes',
        'first_run_offset', 'last_run_offset', 'first_32_runs_offset_length')
    row(status, 'variant_id', 'operation_id', 'member', 'exit_status')
    baseline = {}
    equality = {}
    for index, variant in enumerate(variants):
        native = store / 'native' / f'dr1053a-{variant}.par'
        if not native.is_file():
            row(status, index, 0, '-', 2)
            continue
        rc, payload = invoke(['inspect', 'container', str(native), '--json'])
        row(status, index, 1, '-', rc)
        if rc:
            continue
        try:
            entries = json.loads(payload)['entries']
            members = [(entry['path'], int(entry['size'])) for entry in entries
                       if entry.get('kind') == 'stream']
        except (ValueError, KeyError, TypeError):
            row(status, index, 2, '-', 1)
            continue
        for member, size in members:
            field = json.dumps(member, ensure_ascii=True)
            row(inventory, index, field, size)
            rc, data = invoke(['inspect', 'extract', str(native), member])
            row(status, index, 3, field, rc)
            if rc:
                continue
            if index == 0:
                baseline[member] = data
            if member not in baseline:
                row(status, index, 4, field, 2)
                continue
            if index == 1:
                equality[member] = data
            comparisons = [(0, baseline[member], None)]
            if index >= 2:
                if member not in equality:
                    row(status, index, 5, field, 2)
                    continue
                comparisons.extend([(1, equality[member], None),
                                    (2, baseline[member], equality[member])])
            for comparison, reference, noise in comparisons:
                count, total, first, last, runs = differing_runs(reference, data, noise)
                row(differences, index, field, comparison, count, total,
                    '-' if first is None else first,
                    '-' if last is None else last,
                    ','.join(f'{offset}:{length}' for offset, length in runs) or '-')
PY
