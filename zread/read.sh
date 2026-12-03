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
out = Path('.lane/dr1053a')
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

with (out / 'inventory.counts.tsv').open('w') as inventory, \
     (out / 'differences.counts.tsv').open('w') as differences, \
     (out / 'status.counts.tsv').open('w') as status:
    inventory.write('variant_id\tmember\tlength\n')
    differences.write('variant_id\tmember\toffset\tlength\n')
    status.write('variant_id\toperation_id\texit_status\n')
    baseline = {}
    for index, variant in enumerate(variants):
        native = store / 'native' / f'dr1053a-{variant}.par'
        if not native.is_file():
            status.write(f'{index}\t0\t2\n')
            continue
        rc, payload = invoke(['inspect', 'container', str(native), '--json'])
        status.write(f'{index}\t1\t{rc}\n')
        if rc:
            continue
        try:
            entries = json.loads(payload)['entries']
        except (ValueError, KeyError, TypeError):
            status.write(f'{index}\t2\t1\n')
            continue
        for entry in entries:
            if entry.get('kind') != 'stream':
                continue
            member = entry['path']
            # JSON quoting keeps each member in one TSV field.
            field = json.dumps(member, ensure_ascii=True)
            inventory.write(f'{index}\t{field}\t{int(entry["size"])}\n')
            rc, data = invoke(['inspect', 'extract', str(native), member])
            status.write(f'{index}\t3\t{rc}\n')
            if rc:
                continue
            if index == 0:
                baseline[member] = data
                continue
            if member not in baseline:
                continue
            base = baseline[member]
            start = None
            for offset in range(max(len(base), len(data))):
                differs = (offset >= len(base) or offset >= len(data)
                           or base[offset] != data[offset])
                if differs and start is None:
                    start = offset
                if not differs and start is not None:
                    differences.write(f'{index}\t{field}\t{start}\t{offset-start}\n')
                    start = None
            if start is not None:
                differences.write(f'{index}\t{field}\t{start}\t{max(len(base), len(data))-start}\n')
PY
