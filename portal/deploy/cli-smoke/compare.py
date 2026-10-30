"""Compares solidcraft-cli eval results with baseline.json (the reference files' bodies, faces,
volume and box, as the checker reads them). Usage: compare.py BASELINE EVAL_DIR
Prints one line per file that differs and exits 1 if any does."""
import json
import os
import sys


def measure(path):
    with open(path) as f:
        bodies = json.load(f).get('bodies') or []
    if not bodies:
        return None
    return {
        'bodies': len(bodies),
        'faces': sum(b.get('faces') or 0 for b in bodies),
        'volume_mm3': sum(b.get('volume_mm3') or 0 for b in bodies),
        'min': [min(b['bbox']['min'][i] for b in bodies) for i in range(3)],
        'max': [max(b['bbox']['max'][i] for b in bodies) for i in range(3)],
    }


def main():
    baseline_path, eval_dir = sys.argv[1], sys.argv[2]
    with open(baseline_path) as f:
        baseline = json.load(f)
    bad = []
    for name, want in sorted(baseline.items()):
        try:
            got = measure(os.path.join(eval_dir, name[:-len('.step')] + '.json'))
        except (OSError, ValueError, KeyError, TypeError) as e:
            bad.append(f'{name}: no result ({e.__class__.__name__})')
            continue
        if got is None:
            bad.append(f'{name}: no bodies')
            continue
        if got['bodies'] != want['bodies'] or got['faces'] != want['faces']:
            bad.append(f"{name}: {got['bodies']} bodies {got['faces']} faces, want {want['bodies']} and {want['faces']}")
        elif abs(got['volume_mm3'] - want['volume_mm3']) > 1e-6 * max(1.0, abs(want['volume_mm3'])):
            bad.append(f"{name}: volume {got['volume_mm3']:.6f}, want {want['volume_mm3']:.6f}")
        elif any(abs(a - b) > 1e-6 for a, b in zip(got['min'] + got['max'], want['min'] + want['max'])):
            bad.append(f'{name}: box {got["min"]} {got["max"]}, want {want["min"]} {want["max"]}')
    for line in bad:
        print(line)
    sys.exit(1 if bad else 0)


main()
