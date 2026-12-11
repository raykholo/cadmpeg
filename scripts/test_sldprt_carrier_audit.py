#!/usr/bin/env python3
# SPDX-License-Identifier: Apache-2.0
"""Synthetic checks for carrier count projections."""

import importlib.util
import json
import hashlib
from pathlib import Path
import unittest
from unittest.mock import Mock, patch


SPEC = importlib.util.spec_from_file_location(
    "sldprt_carrier_audit", Path(__file__).with_name("sldprt-carrier-audit.py")
)
audit = importlib.util.module_from_spec(SPEC)
SPEC.loader.exec_module(audit)


def measured():
    area = {"status": "measured", "value": 24.0, "unit": "mm2"}
    volume = {"status": "measured", "value": 8.0, "unit": "mm3"}
    return {"measure": {
        "document": {
            "bodies": 1, "faces": 6, "edges": 12, "surfaces": 6,
            "area": area, "closed_volume": volume,
        },
        "bodies": [{
            "body": "synthetic-body", "name": "synthetic-name", "kind": "solid",
            "faces": 6, "surface_kinds": {"plane": 6}, "edges": 12, "vertices": 8,
            "area": {**area, "provenance": [{"entity": "synthetic-source"}]},
            "volume": volume, "bbox": {"coordinates": "synthetic-box"},
        }],
    }}


def result():
    return {
        "input": "synthetic-input", "faces_by_kind": {"plane": 6},
        "faces_by_kind_and_source_tag": {"plane/00_32": 6},
        "faces_by_source_class": {"00_32": 6},
        "source_class_rank": [{"class": "00_32", "faces": 6}],
        "faces_by_body_kind_and_source_class": {"synthetic-body": {"plane/00_32": 6}},
        "approximations_by_scope_and_carrier_family": {},
        "approximations_by_scope_family_and_surface_classes": {}, "loss_codes_by_scope": {},
        "losses": "synthetic-loss-message", "measurement": measured(),
    }


class CountSummaryTests(unittest.TestCase):
    def test_losses_group_support_classes_and_keep_evaluation_counts_separate(self):
        notes = "severity\tcode\tmessage\n" + "\n".join([
            "degraded\tsldprt/geometry.carrier-approximated\t2 intersection chart curve(s) use approximate carriers; largest fit tolerance 0.5 mm. Source surface record classes: [00_32, 00_33].",
            "degraded\tsldprt/geometry.carrier-approximated\tEvaluation synthetic: 3 intersection chart curve(s) use approximate carriers; largest fit tolerance 0.125 mm. Source surface record classes: [00_32, 00_35].",
            "degraded\tsldprt/geometry.carrier-approximated\t1 fitted surface-parameter curve(s) use approximate carriers; largest sampled fit tolerance 0.25 mm.",
        ])
        codes, families, classes = audit.loss_counts(notes)
        self.assertEqual(codes["document/sldprt/geometry.carrier-approximated"], 2)
        self.assertEqual(families["document/intersection chart curve(s)"], 2)
        self.assertEqual(families["evaluation/intersection chart curve(s)"], 3)
        self.assertEqual(classes["document/intersection chart curve(s)/00_32, 00_33"], 2)
        self.assertEqual(classes["evaluation/intersection chart curve(s)/00_32, 00_35"], 3)
        self.assertEqual(classes["document/fitted surface-parameter curve(s)/unreported"], 1)

    def test_provenance_requires_the_bound_sidecar(self):
        path = Mock()
        path.read_bytes.return_value = b"{}"
        sidecar = Mock()
        wire = {
            "ir_sha256": hashlib.sha256(b"{}").hexdigest(),
            "fidelity": {"annotations": {"provenance": {"synthetic-surface": {"tag": "00_32"}}}},
        }
        sidecar.read_text.return_value = json.dumps(wire)
        with patch.object(audit, "run"):
            self.assertEqual(audit.source_provenance("cadmpeg", path, sidecar), wire["fidelity"]["annotations"]["provenance"])
            wire["ir_sha256"] = "0" * 64
            sidecar.read_text.return_value = json.dumps(wire)
            with self.assertRaises(ValueError):
                audit.source_provenance("cadmpeg", path, sidecar)

    def test_counts_keep_scalar_measures_and_remove_source_identity_and_geometry(self):
        counts = audit.count_summary(result())
        self.assertEqual(counts["measurement"]["document"]["area"]["value"], 24.0)
        self.assertEqual(counts["measurement"]["bodies"][0]["volume"]["value"], 8.0)
        self.assertEqual(counts["measurement"]["bodies"][0]["carrier_classes"], {"plane/00_32": 6})
        self.assertNotIn("synthetic-", json.dumps(counts))

    def test_comparison_keeps_cli_verdicts_and_numbers_with_body_ordinals(self):
        data = result()
        data["reference_requested"] = True
        self.assertTrue(audit.count_summary(data)["reference_pending"])
        row = {"quantity": "area", "a": 24.0, "b": 24.0, "agrees": True}
        data["reference_measurement"] = measured()
        data["reference_comparison"] = {"geometry": {"comparison": {
            "verdict": "agree", "document": [row],
            "pairs": [{"a": "synthetic-body", "b": "synthetic-body", "pairing": "signature", "quantities": [row]}],
            "unmatched_a": [], "unmatched_b": [], "unmeasured_a": [],
            "unmeasured_b": [], "ambiguous": [],
        }}}
        counts = audit.count_summary(data)
        self.assertFalse(counts["reference_pending"])
        self.assertEqual(counts["comparison"]["verdict"], "agree")
        self.assertEqual(counts["comparison"]["pairs"][0]["a_index"], 0)
        self.assertEqual(counts["comparison"]["pairs"][0]["quantities"], [row])
        self.assertNotIn("synthetic-", json.dumps(counts))


if __name__ == "__main__":
    unittest.main()
