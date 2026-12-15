#!/usr/bin/env python3
"""Report Solid Edge live coverage using anonymous, numbered result inputs."""
import argparse
import hashlib
import json
from pathlib import Path
import re
import sys

if __package__ in (None, ""):
    sys.path.insert(0, str(Path(__file__).resolve().parents[2]))
from builders.gen import core
from builders.gen.emit_solidedge import designs
from builders.tools.rounddiff import load_results


def plan_hash(design):
    """SHA-256 of canonical UTF-8 JSON for the generator's resolved op plan."""
    return hashlib.sha256(json.dumps(design['plan'], sort_keys=True,
                                    separators=(',', ':'), ensure_ascii=True).encode('utf-8')).hexdigest()


def has_number(value):
    if isinstance(value, bool):
        return False
    if isinstance(value, (int, float)):
        return True
    if isinstance(value, dict):
        return any(has_number(v) for k, v in value.items() if k not in ('manual', 'hints'))
    if isinstance(value, list):
        return any(has_number(v) for v in value)
    return False


def part_groups(batch, size=1):
    """Mirror SolidEdgeFixtureHost.PartGroups, including unscripted rows."""
    groups = []
    current = []
    last = None
    for design in batch:
        family = re.match(r'^[A-Z]+[0-9]+', design['id']).group()
        if len(current) >= max(1, size) and family != last:
            groups.append(current)
            current = []
        current.append(design['id'])
        last = family
    if current:
        groups.append(current)
    return groups


def report(batch, inputs):
    # IDs are the only input strings exposed; no filenames, errors or metadata.
    if any(not re.fullmatch(r'[A-Z]+[0-9]+[a-z]*', d['id']) for d in batch):
        raise ValueError('invalid recipe id')
    scripted = [d for d in batch if d['scripted']]
    missing = [d['id'] for d in scripted
               if not any(rows.get(d['id'], {}).get('status') == 'ok' for rows in inputs)]
    comparisons = []
    for number, rows in enumerate(inputs, 1):
        for d in scripted:
            row = rows.get(d['id'], {})
            if row.get('status') != 'ok':
                continue
            digest = row.get('op_plan_hash')
            state = 'unknown' if not digest else 'unchanged' if digest == plan_hash(d) else 'changed'
            comparisons.append(dict(input=number, id=d['id'], definition=state))
    return dict(missing_ok=missing, ok_definitions=comparisons,
                manual_only=[d['id'] for d in scripted
                             if d.get('expect', {}).get('manual') and not has_number(d['expect'])],
                parts=[dict(part=i, recipes=group) for i, group in enumerate(part_groups(batch), 1)
                       if set(group).intersection(missing)])


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('results', nargs='+', help='result JSON lists, numbered in input order')
    parser.add_argument('--spec', help='current Solid Edge spec (defaults to checked-in spec)')
    parser.add_argument('--json', action='store_true', help='emit JSON')
    args = parser.parse_args(argv)
    try:
        if args.spec:
            with open(args.spec, encoding='utf-8') as stream:
                spec = json.load(stream)
        else:
            spec = core.load_spec('solidedge')
        result = report(designs(spec), [load_results(p) for p in args.results])
    except (OSError, ValueError, KeyError, TypeError, AttributeError, IndexError):
        parser.exit(2, 'live_gaps: invalid or unreadable input; expected a current spec and result lists with unique string ids\n')
    if args.json:
        print(json.dumps(result, indent=2))
    else:
        print('No ok row in any input: ' + (', '.join(result['missing_ok']) or 'none'))
        print('Ok definition checks:')
        states = {}
        for row in result['ok_definitions']:
            states.setdefault((row['input'], row['definition']), []).append(row['id'])
        for (number, state), ids in sorted(states.items()):
            # Only a changed definition needs a name; --json lists every row.
            names = ': ' + ', '.join(ids) if state == 'changed' else ''
            print(f'  input {number}: {len(ids)} {state}{names}')
        print('Manual-only checks: ' + (', '.join(result['manual_only']) or 'none'))
        print('Cover missing ok recipes with --part-size 1:')
        for row in result['parts']:
            print(f"  --part {row['part']}: {', '.join(row['recipes'])}")
    return 0


if __name__ == '__main__':
    sys.exit(main())
