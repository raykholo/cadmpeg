#!/usr/bin/env python3
# SPDX-License-Identifier: Apache-2.0
"""Collect aggregate operation counts without emitting source identities.

Pass --cadmpeg, --root, and --scratch. Run once per binary against the same
input set. Scratch must be a job-local directory. This probe measures neutral
operations and timeline placement; it does not diagnose native record links.
"""

import argparse
from collections import Counter
import json
from pathlib import Path
import re
import subprocess
import tempfile


def objects(value):
    if isinstance(value, dict):
        yield value
        for child in value.values():
            yield from objects(child)
    elif isinstance(value, list):
        for child in value:
            yield from objects(child)


def run(binary, *args):
    result = subprocess.run(
        [binary, *map(str, args)], stdin=subprocess.DEVNULL,
        stdout=subprocess.PIPE, stderr=subprocess.DEVNULL, timeout=120,
        check=True,
    )
    return json.loads(result.stdout)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--cadmpeg', required=True)
    parser.add_argument('--root', type=Path, required=True)
    parser.add_argument('--scratch', type=Path, required=True)
    args = parser.parse_args()
    counts = Counter()
    kinds = Counter()
    files = sorted(p for p in args.root.rglob('*')
                   if p.suffix.lower() in ('.ipt', '.iam') and p.is_file())
    args.scratch.mkdir(parents=True, exist_ok=True)
    for source in files:
        counts['files_attempted'] += 1
        try:
            with tempfile.TemporaryDirectory(dir=args.scratch) as work:
                document = Path(work) / 'document.json'
                report = run(args.cadmpeg, 'dump', source, '-o', document,
                             '--report', '-')
                # Resolve CLI arena paths before reading serialized records.
                run(args.cadmpeg, 'query', 'counts', document, '--json')
                ir = json.loads(document.read_text())
                features = ir['design']['features']
                local_kinds = Counter(f['definition']['operation']['kind']
                                      for f in features)
                rows = run(args.cadmpeg, 'query', 'features', document, '--json')
                payloads = [o['payload'] for o in objects(rows)
                            if o.get('view') == 'features' and 'payload' in o]
                if len(payloads) != 1 or not isinstance(payloads[0], list):
                    raise ValueError('unsupported query report')
                placed = len({row['id'] for row in payloads[0]})
                losses = [o for o in objects(report)
                          if isinstance(o.get('code'), str)
                          and o['code'].endswith('feature.operation-graph-open')]
                records = 0
                for loss in losses:
                    match = re.match(r'(\d+) typed Inventor feature record',
                                     loss['message'])
                    if match is None:
                        raise ValueError('unsupported loss message')
                    records += int(match[1])
                counts['files_with_loss'] += bool(losses)
                counts['records_charged'] += records
                counts['features_with_history_position'] += placed
                counts['typed_operations'] += sum(
                    count for kind, count in local_kinds.items()
                    if kind not in ('native', 'unresolved', 'stored'))
                kinds.update(local_kinds)
                counts['files_completed'] += 1
        except (subprocess.SubprocessError, OSError, ValueError, KeyError, TypeError):
            counts['files_failed'] += 1
    print(json.dumps({'counts': dict(counts), 'operation_kinds': dict(kinds),
                      'first_unresolved_link': None}, sort_keys=True))
    return int(bool(counts['files_failed']))


if __name__ == '__main__':
    raise SystemExit(main())
