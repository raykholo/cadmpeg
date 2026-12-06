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
out = Path('.lane/dr1053c')
out.mkdir(parents=True, exist_ok=True)
variants = ('dr1053b-src-d30', 'dr1053b-src-d30b', 'dr1053c-src-d30',
            'dr1053c-scalefeat2', 'dr1053c-scalefeat3', 'dr1053b-base',
            'dr1053b-factor3')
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

def runs(base, data):
    start = None
    end = max(len(base), len(data))
    for i in range(end + 1):
        changed = (i < end and (i >= len(base) or i >= len(data)
                               or base[i] != data[i]))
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
    row(mapped, 'variant_id', 'base_variant_id', 'member', 'run_offset', 'run_length',
        'record_variant_id', 'type_id', 'record_offset', 'record_length')
    row(sweeps, 'variant_id', 'member', 'sweep_count', 'null_scale_count',
        'stated_scale_count', 'unread_scale_count', 'pcurve_count', 'trimmed_edge_count')
    row(status, 'variant_id', 'operation_id', 'exit_status')
    data_by_variant = []
    records_by_variant = []
    for v, stem in enumerate(variants):
        native = store / 'native' / f'{stem}.par'
        if not native.is_file():
            row(status, v, 0, 2)
            records_by_variant.append({m: [] for m in members})
            data_by_variant.append({})
            continue
        rc, payload = invoke(['inspect', str(native), '--json'])
        row(status, v, 0, rc)
        locations = {m: [] for m in members}
        sweep_counts = {m: [0] * 6 for m in members}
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
                    match = re.fullmatch(r'structure sweep (\S+) (\d+) ([012]) ([+\-?]{3}) (\d+) ([012]) ([012])', note)
                    if match and match[1] in members:
                        counts = sweep_counts[match[1]]
                        counts[0] += 1
                        counts[1 + int(match[3])] += 1
                        counts[4] += int(match[6] == '1')
                        counts[5] += int(match[7] == '1')
                row(status, v, 1, 0 if any(locations.values()) else 2)
            except (ValueError, KeyError, TypeError):
                row(status, v, 1, 1)
        for member, counts in sweep_counts.items():
            row(sweeps, v, member, *counts)
        records_by_variant.append(locations)
        data = {}
        for operation, member in enumerate(members, 2):
            rc, payload = invoke(['inspect', 'extract', str(native), member])
            row(status, v, operation, rc)
            if rc == 0:
                data[member] = payload
        data_by_variant.append(data)
    for base, v in ((0, 1), (0, 2), (2, 3), (2, 4), (3, 4), (5, 3), (6, 4)):
        for member in members:
            if not all(member in data_by_variant[i] for i in (base, v)):
                continue
            for start, end in runs(data_by_variant[base][member], data_by_variant[v][member]):
                for owner in (base, v):
                    hits = [(kind, at, length) for kind, at, length in records_by_variant[owner][member]
                            if at < end and start < at + length]
                    for kind, at, length in hits or [(0, 0, 0)]:
                        row(mapped, v, base, member, start, end-start, owner, kind, at, length)
PY
