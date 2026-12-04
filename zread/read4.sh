#!/usr/bin/env bash
set -euo pipefail
: "${SE_PRIVATE_DR:?SE_PRIVATE_DR must name the private store}"
export PYTHONDONTWRITEBYTECODE=1
python3 - <<'PY'
import json
import os
import re
import subprocess
from pathlib import Path

store = Path(os.environ['SE_PRIVATE_DR'])
binary = Path('zread/bin/cadmpeg').resolve()
out = Path('.lane/dr1053d')
out.mkdir(parents=True, exist_ok=True)
variants = ('base', 'equal', 'depth15', 'depth60', 'major18', 'minor4', 'reverse')
members = ('PARASOLID/STREAM0.P_B', 'PSMcluster0')

def invoke(args):
    try:
        p = subprocess.run([str(binary), *args], stdout=subprocess.PIPE,
                           stderr=subprocess.DEVNULL, timeout=90, check=False)
        return p.returncode, p.stdout
    except subprocess.TimeoutExpired:
        return 124, b''
    except OSError:
        return 127, b''

def row(f, *fields):
    line = '\t'.join(map(str, fields)) + '\n'
    if f.tell() + len(line.encode('ascii')) > 1024 * 1024:
        raise RuntimeError('structural table limit')
    f.write(line)

def runs(base, equal, data):
    start = None
    for i in range(max(len(base), len(data)) + 1):
        changed = (i < min(len(base), len(equal), len(data))
                   and base[i] == equal[i] and base[i] != data[i])
        if changed and start is None:
            start = i
        if not changed and start is not None:
            yield start, i
            start = None

with (out / 'records.counts.tsv').open('w', encoding='ascii') as records, \
     (out / 'mapped.counts.tsv').open('w', encoding='ascii') as mapped, \
     (out / 'sweeps.counts.tsv').open('w', encoding='ascii') as sweeps, \
     (out / 'status.counts.tsv').open('w', encoding='ascii') as status:
    row(records, 'variant_id', 'member', 'type_id', 'offset', 'length')
    row(mapped, 'variant_id', 'member', 'run_offset', 'run_length',
        'record_variant_id', 'type_id', 'record_offset', 'record_length')
    row(sweeps, 'variant_id', 'member', 'offset', 'scale_state_id')
    row(status, 'variant_id', 'operation_id', 'exit_status')
    data_by_variant = []
    records_by_variant = []
    for v, stem in enumerate(variants):
        native = store / 'native' / f'dr1053a-{stem}.par'
        rc, payload = invoke(['inspect', str(native), '--json'])
        row(status, v, 0, rc)
        locations = {m: [] for m in members}
        if rc == 0:
            try:
                summary = json.loads(payload)
                for note in summary['summary']['notes']:
                    match = re.fullmatch(r'structure (partition|object) (\S+) (\d+) (\d+) (\d+)', note)
                    if match and match[2] in members:
                        member = match[2]
                        kind, at, length = map(int, match.group(3, 4, 5))
                        locations[member].append((kind, at, length))
                        row(records, v, member, kind, at, length)
                    match = re.fullmatch(r'structure sweep (\S+) (\d+) ([012])', note)
                    if match and match[1] in members:
                        row(sweeps, v, match[1], match[2], match[3])
                row(status, v, 1, 0 if any(locations.values()) else 2)
            except (ValueError, KeyError, TypeError):
                row(status, v, 1, 1)
        records_by_variant.append(locations)
        data = {}
        for operation, member in enumerate(members, 2):
            rc, payload = invoke(['inspect', 'extract', str(native), member])
            row(status, v, operation, rc)
            if rc == 0:
                data[member] = payload
        data_by_variant.append(data)
    for v in range(2, len(variants)):
        for member in members:
            if not all(member in data_by_variant[i] for i in (0, 1, v)):
                continue
            for start, end in runs(*(data_by_variant[i][member] for i in (0, 1, v))):
                for owner in (0, v):
                    hits = [(kind, at, length) for kind, at, length in records_by_variant[owner][member]
                            if at < end and start < at + length]
                    for kind, at, length in hits or [(0, 0, 0)]:
                        row(mapped, v, member, start, end-start, owner, kind, at, length)
PY
