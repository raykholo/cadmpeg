"""Run the reviewed argument list on host references; never installs a binary."""
import hashlib
import json
import math
import os
from pathlib import Path
import shutil
import subprocess
import sys

from compare import differences


def point(value):
    result = [value[k] for k in ("x", "y", "z")] if isinstance(value, dict) else value
    if not isinstance(result, list) or len(result) != 3 or not all(
        type(n) in (int, float) and math.isfinite(n) for n in result
    ):
        raise ValueError("missing or invalid bounds")
    return result


def geometry(report):
    doc = report["measure"]["document"]
    volume = doc["closed_volume"]
    box = doc["bbox"]
    if (report["status"] != "ok" or volume["status"] != "measured"
            or volume["unit"] not in ("mm3", "mm³") or box["status"] != "measured"
            or box["unit"] != "mm" or type(doc["bodies"]) is not int
            or type(doc["faces"]) is not int or doc["bodies"] <= 0 or doc["faces"] <= 0
            or not math.isfinite(volume["value"]) or volume["value"] <= 0):
        raise ValueError("reference has no complete native measurement in mm")
    return dict(bodies=doc["bodies"], faces=doc["faces"], volume=volume["value"],
                min=point(box["min"]), max=point(box["max"]))


def run(mode, binary, refs, smoke, results):
    refs, smoke, results = Path(refs).resolve(), Path(smoke), Path(results)
    results.mkdir()
    commands = json.loads((smoke / "commands.json").read_text())
    files = sorted(p for p in refs.iterdir() if p.is_file() and p.suffix.lower() in
                   (".f3d", ".ipt", ".sldprt", ".step", ".stp"))
    extensions = {p.suffix.lower() for p in files}
    # Our own STEP reference and at least one native part are required. A native format with no
    # public (CC0) reference yet is listed as unchecked, beside the baseline and in the result.
    natives = {".f3d", ".ipt", ".sldprt"}
    if not extensions & natives or not extensions & {".step", ".stp"}:
        raise ValueError("refs must contain our own .step reference and at least one .f3d, .ipt or .sldprt")
    unchecked = sorted(n[1:] for n in natives - extensions)
    baseline_path = smoke / "baseline.json"
    baseline = json.loads(baseline_path.read_text()) if mode != "write" else {}
    if mode != "write" and not baseline:
        raise ValueError("baseline is unseeded; record it with --write-baseline from a trusted binary")
    measured = {}
    for index, ref in enumerate(files):
        records = {"sha256": hashlib.sha256(ref.read_bytes()).hexdigest(), "commands": {}}
        for name, spec in commands.items():
            if "*" not in spec["extensions"] and ref.suffix.lower() not in spec["extensions"]:
                continue
            cwd = results / str(index) / name
            cwd.mkdir(parents=True)
            native = "input" + ref.suffix.lower()
            shutil.copyfile(ref, cwd / native)
            args = [a.replace("{input}", native).replace("{absolute}", str(cwd / native))
                    for a in spec["args"]]
            with (cwd / "stdout").open("wb") as out, (cwd / "stderr").open("wb") as err:
                # GNU timeout kills the whole child process group, including grandchildren.
                proc = subprocess.run(["timeout", "-k", "5", os.environ.get("CADMPEG_TIMEOUT", "300"),
                                       binary, *args], cwd=cwd, stdin=subprocess.DEVNULL,
                                      stdout=out, stderr=err,
                                      env={**os.environ, "HOME": str(cwd), "TMPDIR": str(cwd)})
            stderr = (cwd / "stderr").read_text(errors="replace").lower()
            if proc.returncode == 2 or proc.returncode < 0 or proc.returncode >= 124 or any(
                text in stderr for text in ("unexpected argument", "usage:", "panicked at")
            ):
                raise ValueError(f"{ref.name}/{name}: usage error, crash or timeout (exit {proc.returncode})")
            record = {"exit": proc.returncode}
            if "output" in spec and (not (cwd / spec["output"]).is_file()
                                     or not (cwd / spec["output"]).stat().st_size):
                raise ValueError(f"{ref.name}/{name}: missing output {spec['output']}")
            if spec.get("json"):
                report = json.loads((cwd / "stdout").read_text())
                if spec["json"] == "measure":
                    record["geometry"] = geometry(report)
                else:
                    # inspect is container-only: it does not decode bodies, faces, volume or bounds.
                    # Compare its complete summary (including any counts supplied by the codec).
                    summary = report.get("summary", report)
                    if not isinstance(summary, dict) or not summary.get("identity", summary.get("format")):
                        raise ValueError(f"{ref.name}/{name}: missing inspect identity")
                    record["summary"] = summary
            records["commands"][name] = record
        measured[ref.name] = records
    if mode == "write":
        # Nonzero check findings are legitimate; other failures cannot establish a trusted baseline.
        for name, record in measured.items():
            for command, result in record["commands"].items():
                if result["exit"] and not (result["exit"] == 1 and command in ("portal-check", "worker-check")):
                    raise ValueError(f"{name}/{command}: refusing baseline with exit {result['exit']}")
        temporary = baseline_path.with_suffix(".json.new")
        temporary.write_text(json.dumps(measured, indent=2, sort_keys=True) + "\n")
        temporary.replace(baseline_path)
        (smoke / "unchecked.json").write_text(json.dumps(unchecked) + "\n")
    else:
        bad = differences(baseline, measured)
        if bad:
            raise ValueError("; ".join(bad[:8]))
    if unchecked:
        print(f"unchecked until CC0 references exist: {', '.join(unchecked)}")


if __name__ == "__main__":
    try:
        run(*sys.argv[1:])
    except (OSError, ValueError, KeyError, TypeError, subprocess.SubprocessError) as error:
        print(error)
        sys.exit(1)
