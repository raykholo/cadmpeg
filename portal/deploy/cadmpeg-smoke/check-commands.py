"""Fail closed when Rust command construction changes; review before --record.

This deliberately checks whole source files rather than attempting to parse Rust with regex.
It includes every file naming cadmpeg or a process wrapper, plus command builders and all
fixture_check modules. Unrelated edits in those files also require review. A new source file
using any of these names is detected. --record is only for recording a reviewed inventory,
after commands.json and the updater's command comment have been brought into agreement.
"""
import hashlib
import json
from pathlib import Path
import re
import sys

HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[2]


def inventory(root):
    selected = {}
    for path in sorted((root / "portal/src").rglob("*.rs")):
        text = path.read_text()
        if ("fixture_check" in path.parts or re.search(
            r"cadmpeg|\binvoke\s*\(|sandboxed_output|run_sandboxed|tool_version|"
            r"Command::new|\.args?\s*\(", text
        )):
            selected[str(path.relative_to(root))] = hashlib.sha256(path.read_bytes()).hexdigest()
    smoke = root / "portal/deploy/cadmpeg-smoke"
    selected["commands.json"] = hashlib.sha256((smoke / "commands.json").read_bytes()).hexdigest()
    script = (root / "portal/deploy/cadmpeg-update.sh").read_text()
    comment = "\n".join(line for line in script.splitlines() if line.startswith("# cadmpeg "))
    selected["script command list"] = hashlib.sha256(comment.encode()).hexdigest()
    return selected


def check(root=ROOT):
    want = json.loads((root / "portal/deploy/cadmpeg-smoke/source-inventory.json").read_text())
    got = inventory(root)
    changed = sorted(k for k in want.keys() | got.keys() if want.get(k) != got.get(k))
    if changed:
        raise ValueError("Review cadmpeg command coverage in commands.json and cadmpeg-update.sh, "
                         "then run check-commands.py --record. Changed: " + ", ".join(changed))


if __name__ == "__main__":
    if sys.argv[1:] == ["--record"]:
        (HERE / "source-inventory.json").write_text(json.dumps(inventory(ROOT), indent=2) + "\n")
    else:
        try:
            check()
            print("cadmpeg command inventory matches Rust sources")
        except ValueError as error:
            print(error)
            sys.exit(1)
