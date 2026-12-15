import contextlib
import csv
import io
import json
from pathlib import Path
import unittest
from unittest import mock

from builders.tools.rounddiff import compare, differs, load_results, main


FIXTURES = Path(__file__).parent / "fixtures"
OLD = FIXTURES / "rounddiff_old.json"
NEW = FIXTURES / "rounddiff_new.json"


class RoundDiffTests(unittest.TestCase):
    def test_synthetic_results(self):
        rows, counts = compare(load_results(OLD), load_results(NEW))
        self.assertEqual(counts, dict(new=1, dropped=1, changed=1, unchanged=1))
        self.assertEqual([row[0] for row in rows], ["changed", "dropped", "new"])
        self.assertEqual(rows[0][2], '"ok" -> "failed"')
        self.assertIn("measured: 100 -> 101", rows[0][3])
        self.assertIn("readback.native: 100 -> 102", rows[0][3])
        self.assertIn("6 -> 7", rows[0][4])
        self.assertEqual(rows[0][5], "measured: [[0,0,0],[1,1,1]] -> [[0,0,0],[2,1,1]]")

    def test_relative_tolerance_and_zero(self):
        self.assertFalse(differs(100, 100.00001))
        self.assertTrue(differs(100, 100.001))
        self.assertTrue(differs(0, 1e-12))
        self.assertFalse(differs(-10, -10.000001))
        self.assertTrue(differs([[0, 1]], [[0, 2]]))
        self.assertTrue(differs(None, 0))

    def test_missing_geometry_and_status_only(self):
        rows, counts = compare({"x": {"status": "ok", "measured": {"faces": 6}}},
                               {"x": {"status": "failed"}})
        self.assertEqual(counts["changed"], 1)
        self.assertIn("6 -> null", rows[0][4])
        rows, _ = compare({"x": {"status": "ok"}}, {"x": {"status": "failed"}})
        self.assertTrue(rows[0][2])

    def test_cli_formats(self):
        for options in ([], ["--tsv"]):
            output = io.StringIO()
            with contextlib.redirect_stdout(output):
                self.assertEqual(main([str(OLD), str(NEW), *options]), 0)
            lines = output.getvalue().splitlines()
            self.assertIn("new=1, dropped=1, changed=1, unchanged=1", lines[-1])
            if options:
                table = list(csv.reader(lines[:-1], delimiter="\t"))
                self.assertEqual(table[0], ["id", "change", "status", "volume", "faces", "bbox"])
                self.assertTrue(all(len(row) == 6 for row in table))

    def test_invalid_results(self):
        for data in ({}, [None], [{"status": "ok"}], [{"id": 1}],
                     [{"id": "x"}, {"id": "x"}]):
            with self.subTest(data=data), mock.patch(
                "builtins.open", mock.mock_open(read_data=json.dumps(data))
            ):
                with self.assertRaises(ValueError):
                    load_results("results.json")

    def test_cli_errors(self):
        for content in ("invalid json", "{}"):
            error = io.StringIO()
            output = io.StringIO()
            with mock.patch("builtins.open", mock.mock_open(read_data=content)), \
                    contextlib.redirect_stderr(error), contextlib.redirect_stdout(output):
                with self.assertRaises(SystemExit) as raised:
                    main(["old.json", "new.json"])
            self.assertEqual(raised.exception.code, 2)
            self.assertTrue(error.getvalue().startswith("rounddiff: "))
            self.assertEqual(output.getvalue(), "")

    def test_readback_added_and_dropped_and_metadata_ignored(self):
        before = {"x": {"status": "ok", "readback": {"step": {"volume": 4}},
                        "elapsed": 1}}
        after = {"x": {"status": "ok", "readback": {"native": {"volume": 4}},
                       "elapsed": 2}}
        rows, counts = compare(before, after)
        self.assertEqual(counts["changed"], 1)
        self.assertIn("readback.native: null -> 4", rows[0][3])
        self.assertIn("readback.step: 4 -> null", rows[0][3])
        self.assertEqual(compare({"x": {"elapsed": 1}}, {"x": {"elapsed": 2}})[0], [])

    def test_empty_and_identical(self):
        self.assertEqual(compare({}, {})[0], [])
        data = load_results(OLD)
        rows, counts = compare(data, data)
        self.assertEqual(rows, [])
        self.assertEqual(counts["unchanged"], 3)


if __name__ == "__main__":
    unittest.main()
