#!/usr/bin/env python3
# SPDX-License-Identifier: Apache-2.0
"""Emit aggregate envelope evidence for an Inventor selector census.

Run with --root INPUT. Output contains counts and save versions only.
History markers indicate presence, not successful history framing. This probe
cannot measure resolved picks or establish a selector grammar. Pair its output
with the codec loss census before changing the reader.
"""

import argparse
from collections import Counter
import importlib.util
import json
from pathlib import Path
import sys


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--root', type=Path, required=True)
    args = parser.parse_args()
    spec = importlib.util.spec_from_file_location(
        'inventor_evidence', Path(__file__).with_name('inventor-evidence.py'))
    evidence = importlib.util.module_from_spec(spec)
    sys.modules[spec.name] = evidence
    spec.loader.exec_module(evidence)
    groups = Counter()
    errors = 0
    files = 0
    for path in evidence.iter_files(args.root):
        if path.suffix.lower() not in {'.ipt', '.iam'}:
            continue
        files += 1
        try:
            document = evidence.locate_document(path.read_bytes(), files, 256 << 20)
            versions = sorted({
                tuple(database['saved_version'][part] for part in ('major', 'minor', 'revision'))
                for database in document.databases
            })
            markers = set()
            for carrier in document.carriers:
                raw = carrier.get('carrier_bytes', b'')
                for branch in ('ASM', 'ACIS'):
                    if f'Begin-of-{branch}-History-Data'.encode() in raw:
                        markers.add(branch)
            selector_count = sum(
                record['type_id'] == '534d8790d011f8d10008cabc0663dc09'
                for segment in document.segments for record in segment['records'])
            key = (tuple(versions), tuple(sorted(markers)), selector_count > 0,
                   bool(document.errors))
            groups[key] += 1
        except (evidence.EvidenceError, OSError, ValueError):
            errors += 1
    rows = [dict(saved_versions=versions, history_markers=markers,
                 selector_records_present=selectors, envelope_errors=partial,
                 files=count)
            for (versions, markers, selectors, partial), count in sorted(groups.items())]
    print(json.dumps(dict(files=files, failed_files=errors, groups=rows), indent=2))
    return int(errors != 0)


if __name__ == '__main__':
    raise SystemExit(main())
