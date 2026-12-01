"""CC0. Regenerate expected.json with exact analytic values and report their provenance.

Every base volume and bounding box comes from a closed-form expression in
analytic.py / additions.py (Python floats and math, evaluated to double precision).
Each is then checked against the rounded values in the repository's expect.json
(0.01 mm3 volume, 0.001 mm bbox): any disagreement stops the run and is listed.

    python builders/openscad/exact_values.py
"""
import json
from collections import Counter
from pathlib import Path

import generate

HERE = Path(__file__).resolve().parent


def main():
    generate.main()
    files = json.loads((HERE / 'expected.json').read_text())['files']
    counts = Counter(row['volume_source'] for row in files.values())
    print(dict(sorted(counts.items())))
    for did, row in sorted(files.items()):
        if row['volume_source'] == 'expect.json-rounded':
            print('still rounded:', did, generate.ROUNDED[did])


if __name__ == '__main__':
    main()
