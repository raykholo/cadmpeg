#!/usr/bin/env python3
# SPDX-License-Identifier: Apache-2.0
"""Write carrier counts and CLI scalar measurements beside a CADIR input."""

import argparse
from collections import Counter, defaultdict
import hashlib
import json
import re
from pathlib import Path
import subprocess


def run(binary, *args):
    return subprocess.check_output([binary, *map(str, args)], text=True)


def carrier_kind(surface):
    geometry = surface["geometry"]
    if geometry["kind"] == "solved":
        return geometry["value"]["kind"]
    return geometry["kind"]


def source_provenance(binary, path, sidecar):
    sidecar = sidecar or path.with_suffix(".fidelity.json")
    run(binary, "query", "summary", sidecar)
    run(binary, "query", "fidelity", sidecar)
    run(binary, "query", "schema", "sidecar")
    data = json.loads(sidecar.read_text())
    if data["ir_sha256"] != hashlib.sha256(path.read_bytes()).hexdigest():
        raise ValueError("The decode sidecar does not bind these CADIR bytes.")
    return data["fidelity"]["annotations"]["provenance"]


def scalar(quantity):
    if quantity is None:
        return None
    fields = ("status", "value", "unit", "numeric_error", "model_uncertainty")
    result = {key: quantity[key] for key in fields if key in quantity}
    result["conditional"] = quantity.get("reading") is not None
    result["candidate_count"] = len(quantity.get("candidates", []))
    return result


def measured_counts(report, body_classes):
    measured = report["measure"]
    document = measured["document"]
    bodies = []
    for index, body in enumerate(measured["bodies"]):
        row = {key: body[key] for key in ("kind", "faces", "surface_kinds", "edges", "vertices")}
        row.update(index=index, area=scalar(body.get("area")), volume=scalar(body.get("volume")))
        row["carrier_classes"] = body_classes.get(body["body"], {})
        bodies.append(row)
    return {
        "document": {
            **{key: document[key] for key in ("bodies", "faces", "edges", "surfaces")},
            "area": scalar(document.get("area")),
            "closed_volume": scalar(document.get("closed_volume")),
        },
        "bodies": bodies,
    }


def scalar_rows(rows):
    return [row for row in rows if row["quantity"] in ("area", "volume", "closed_volume")]


def body_indices(report):
    return {body["body"]: index for index, body in enumerate(report["measure"]["bodies"])}


def count_summary(result):
    fields = (
        "faces_by_kind", "faces_by_kind_and_source_tag", "faces_by_source_class",
        "source_class_rank", "approximations_by_scope_and_carrier_family",
        "approximations_by_scope_family_and_surface_classes", "loss_codes_by_scope",
    )
    summary = {key: result[key] for key in fields}
    summary["measurement"] = measured_counts(
        result["measurement"], result["faces_by_body_kind_and_source_class"]
    )
    summary["reference_pending"] = result.get("reference_requested", False)
    if "reference_measurement" in result:
        summary["reference_pending"] = False
        summary["reference_measurement"] = measured_counts(result["reference_measurement"], {})
        comparison = result["reference_comparison"]["geometry"]["comparison"]
        a_indices = body_indices(result["measurement"])
        b_indices = body_indices(result["reference_measurement"])
        summary["comparison"] = {
            "verdict": comparison["verdict"],
            "document": scalar_rows(comparison["document"]),
            "pairs": [
                {
                    "a_index": a_indices.get(pair["a"]),
                    "b_index": b_indices.get(pair["b"]),
                    "pairing": pair["pairing"],
                    "quantities": scalar_rows(pair["quantities"]),
                }
                for pair in comparison["pairs"]
            ],
            **{key + "_count": len(comparison[key]) for key in (
                "unmatched_a", "unmatched_b", "unmeasured_a", "unmeasured_b", "ambiguous"
            )},
        }
    return summary


def write_counts(path, result):
    if path is not None:
        path.write_text(json.dumps(count_summary(result), indent=2, sort_keys=True) + "\n")


def loss_counts(losses):
    approximations = Counter()
    approximation_classes = Counter()
    loss_codes = Counter()
    for line in losses.splitlines()[1:]:
        cells = line.split("\t", 2)
        if len(cells) != 3:
            continue
        scope = "evaluation" if "Evaluation " in cells[2] else "document"
        loss_codes[f"{scope}/{cells[1]}"] += 1
        if "geometry.carrier-approximated" not in cells[1]:
            continue
        match = re.search(r"(\d+) (.*?) use approximate carriers", line)
        if match:
            family, count = match[2], int(match[1])
        else:
            family, count = "face-specific cache miss", 1
        approximations[f"{scope}/{family}"] += count
        class_match = re.search(r"Source surface record classes: \[([^\]]+)\]", cells[2])
        class_labels = class_match[1] if class_match else "unreported"
        approximation_classes[f"{scope}/{family}/{class_labels}"] += count
    return loss_codes, approximations, approximation_classes


def audit(binary, path, report, reference=None, counts_output=None, sidecar=None):
    run(binary, "query", "summary", path)
    run(binary, "query", "counts", path)
    for arena in ("surfaces", "faces", "shells", "regions"):
        run(binary, "query", "schema", "file", path, f"geometry.{arena}")
    document = json.loads(path.read_text())
    geometry = document["geometry"]
    surfaces = {surface["id"]: surface for surface in geometry.get("surfaces", [])}
    provenance = source_provenance(binary, path, sidecar)
    kinds = Counter()
    source_classes = Counter()
    classes = Counter()
    by_body = defaultdict(Counter)
    shell_regions = {shell["id"]: shell["region"] for shell in geometry.get("shells", [])}
    region_bodies = {region["id"]: region["body"] for region in geometry.get("regions", [])}
    for face in geometry.get("faces", []):
        surface = surfaces.get(face["surface"])
        kind = "unresolved" if surface is None else carrier_kind(surface)
        kinds[kind] += 1
        source = {} if surface is None else provenance.get(surface["id"], {})
        source_class = source.get("tag") or "unstated"
        source_classes[f"{kind}/{source_class}"] += 1
        classes[source_class] += 1
        body = region_bodies.get(shell_regions.get(face["shell"]), "unresolved")
        by_body[body][f"{kind}/{source_class}"] += 1
    losses = run(binary, "query", "losses", report)
    loss_codes, approximations, approximation_classes = loss_counts(losses)
    result = {
        "input": str(path),
        "faces_by_kind": dict(sorted(kinds.items())),
        "faces_by_kind_and_source_tag": dict(sorted(source_classes.items())),
        "faces_by_source_class": dict(classes.most_common()),
        "source_class_rank": [
            {"class": kind, "faces": count}
            for kind, count in sorted(classes.items(), key=lambda item: (-item[1], item[0]))
        ],
        "faces_by_body_kind_and_source_class": {
            body: dict(sorted(counts.items())) for body, counts in sorted(by_body.items())
        },
        "approximations_by_scope_and_carrier_family": dict(sorted(approximations.items())),
        "approximations_by_scope_family_and_surface_classes": dict(sorted(approximation_classes.items())),
        "loss_codes_by_scope": dict(sorted(loss_codes.items())),
        "losses": losses,
        "measurement": json.loads(run(binary, "measure", path, "--json")),
    }
    result["reference_requested"] = reference is not None
    write_counts(counts_output, result)
    if reference is not None:
        comparison = subprocess.run(
            [binary, "diff", str(path), str(reference), "--geometry", "--json"],
            text=True,
            capture_output=True,
        )
        if comparison.returncode not in (0, 1):
            raise subprocess.CalledProcessError(
                comparison.returncode, comparison.args,
                output=comparison.stdout, stderr=comparison.stderr,
            )
        result["reference_comparison"] = json.loads(comparison.stdout)
        result["reference_measurement"] = json.loads(
            run(binary, "measure", reference, "--json")
        )
    write_counts(counts_output, result)
    return result


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--cadmpeg", default="cadmpeg")
    parser.add_argument("--report", required=True, type=Path)
    parser.add_argument("--sidecar", type=Path, help="default: INPUT with .fidelity.json suffix")
    parser.add_argument("--reference", type=Path)
    parser.add_argument("--counts-output", type=Path, help="default: INPUT with .counts.json suffix")
    parser.add_argument("input", type=Path)
    args = parser.parse_args()
    print(json.dumps(
        audit(
            args.cadmpeg, args.input, args.report, args.reference,
            args.counts_output or args.input.with_suffix(".counts.json"),
            args.sidecar,
        ), sort_keys=True
    ))


if __name__ == "__main__":
    main()
