#!/usr/bin/env python3
"""Run a deterministic shard of the complete builder unit suite."""
import argparse
from pathlib import Path
import sys
import unittest

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT))


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--shards', type=int, default=4)
    parser.add_argument('--shard', type=int, required=True)
    parser.add_argument('--list', action='store_true', help='list selected test files without running')
    args = parser.parse_args()
    if args.shards < 1 or not 0 <= args.shard < args.shards:
        parser.error('require 0 <= shard < shards and shards >= 1')
    files = sorted((ROOT / 'builders/tests').glob('test*.py'))
    selected = files[args.shard::args.shards]
    if not selected:
        parser.error('empty shard')
    if args.list:
        print('\n'.join(path.name for path in selected))
        return 0
    suite = unittest.TestSuite()
    for path in selected:
        suite.addTests(unittest.defaultTestLoader.discover(str(path.parent), pattern=path.name))
    print(f'Shard {args.shard + 1}/{args.shards}: {len(selected)} files, {suite.countTestCases()} tests', flush=True)
    return int(not unittest.TextTestRunner(verbosity=2).run(suite).wasSuccessful())


if __name__ == '__main__':
    sys.exit(main())
