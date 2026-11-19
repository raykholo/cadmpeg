"""Compare normalized cadmpeg results: exact counts/status, relative volume, absolute bounds."""
import json
import math
import sys


def differences(want, got, path=""):
    if type(want) is not type(got) and not (
        type(want) in (int, float) and type(got) in (int, float)
    ):
        return [f"{path}: result type changed"]
    if isinstance(want, dict):
        if want.keys() != got.keys():
            return [f"{path}: result keys changed"]
        return [d for k in want for d in differences(want[k], got[k], f"{path}/{k}")]
    if isinstance(want, list):
        if len(want) != len(got):
            return [f"{path}: result length changed"]
        return [d for i, (a, b) in enumerate(zip(want, got))
                for d in differences(a, b, f"{path}/{i}")]
    if type(want) in (int, float):
        tolerance = 0
        if "/volume" in path:
            tolerance = 1e-6 * abs(want)
        elif "/min/" in path or "/max/" in path:
            tolerance = 1e-6
        if not math.isfinite(want) or not math.isfinite(got) or abs(want - got) > tolerance:
            return [f"{path}: got {got}, want {want}"]
    elif want != got:
        return [f"{path}: got {got!r}, want {want!r}"]
    return []


if __name__ == "__main__":
    with open(sys.argv[1]) as f:
        want = json.load(f)
    with open(sys.argv[2]) as f:
        got = json.load(f)
    bad = differences(want, got)
    print("\n".join(bad)) if bad else None
    sys.exit(bool(bad))
