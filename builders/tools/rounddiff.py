#!/usr/bin/env python3
"""Compare builder results: python3 builders/tools/rounddiff.py OLD NEW [--tsv].

Only changed recipes are printed. Geometry includes measured and each readback
format. Numbers differ when abs(a-b) > 1e-6 * max(abs(a), abs(b)); zero has
no absolute tolerance. Bounding boxes are compared coordinate by coordinate.
--tsv emits tab-separated columns to stdout, followed by the summary comment.
"""

import argparse
import csv
import json
import math
import sys


FIELDS = ("volume", "faces", "bbox")
HEADER = ("id", "change", "status", *FIELDS)


def load_results(path):
    with open(path, encoding="utf-8") as stream:
        data = json.load(stream)
    if not isinstance(data, list):
        raise ValueError(f"{path}: expected a list of results")
    results = {}
    for item in data:
        if not isinstance(item, dict) or not isinstance(item.get("id"), str):
            raise ValueError(f"{path}: each result needs a string id")
        key = item["id"]
        if key in results:
            raise ValueError(f"{path}: duplicate id {key}")
        results[key] = item
    return results


def differs(a, b):
    if isinstance(a, (int, float)) and isinstance(b, (int, float)):
        return not math.isclose(a, b, rel_tol=1e-6, abs_tol=0.0)
    if isinstance(a, list) and isinstance(b, list):
        return len(a) != len(b) or any(differs(x, y) for x, y in zip(a, b))
    return a != b


def geometry(result):
    groups = {"measured": result.get("measured") or {}}
    for name, values in (result.get("readback") or {}).items():
        groups[f"readback.{name}"] = values or {}
    return groups


def value_text(value):
    return json.dumps(value, separators=(",", ":"), ensure_ascii=True)


def compare(old, new):
    rows = []
    counts = dict(new=0, dropped=0, changed=0, unchanged=0)
    for key in sorted(old.keys() | new.keys()):
        if key not in old or key not in new:
            kind = "new" if key in new else "dropped"
            result = new[key] if key in new else old[key]
            rows.append((key, kind, value_text(result.get("status")), "", "", ""))
            counts[kind] += 1
            continue
        before, after = old[key], new[key]
        status = ""
        if before.get("status") != after.get("status"):
            status = f'{value_text(before.get("status"))} -> {value_text(after.get("status"))}'
        left, right = geometry(before), geometry(after)
        changes = []
        for field in FIELDS:
            entries = []
            for group in sorted(left.keys() | right.keys()):
                a = left.get(group, {}).get(field)
                b = right.get(group, {}).get(field)
                if differs(a, b):
                    entries.append(f"{group}: {value_text(a)} -> {value_text(b)}")
            changes.append("; ".join(entries))
        if status or any(changes):
            rows.append((key, "changed", status, *changes))
            counts["changed"] += 1
        else:
            counts["unchanged"] += 1
    return rows, counts


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("old")
    parser.add_argument("new")
    parser.add_argument("--tsv", action="store_true", help="write TSV to stdout")
    args = parser.parse_args(argv)
    try:
        rows, counts = compare(load_results(args.old), load_results(args.new))
    except (OSError, ValueError) as error:
        parser.exit(2, f"rounddiff: {error}\n")
    if args.tsv:
        writer = csv.writer(sys.stdout, delimiter="\t", lineterminator="\n")
        writer.writerow(HEADER)
        writer.writerows(rows)
    else:
        table = [HEADER, *rows]
        widths = [max(len(row[i]) for row in table) for i in range(len(HEADER))]
        for row in table:
            print("  ".join(cell.ljust(width) for cell, width in zip(row, widths)).rstrip())
    print("# summary: " + ", ".join(f"{name}={count}" for name, count in counts.items()))
    return 0


if __name__ == "__main__":
    sys.exit(main())
