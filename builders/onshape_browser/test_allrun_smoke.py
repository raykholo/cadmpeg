import json
import tempfile
import unittest
from contextlib import ExitStack
from pathlib import Path
from unittest.mock import patch

import allrun


class StopLoop(Exception):
    pass


class SmokeTest(unittest.TestCase):
    def setUp(self):
        self.stack = ExitStack()
        self.addCleanup(self.stack.close)
        root = Path(self.stack.enter_context(tempfile.TemporaryDirectory()))
        for key in ("OUT", "OLD_OUT"):
            self.stack.enter_context(patch.object(allrun, key, root))
        for key in ("SMOKE", "STATE", "LOG", "SKIP", "THROTTLED"):
            self.stack.enter_context(patch.object(allrun, key, root / key))
        for key, value in (("drawing_ids", set()), ("step_queue", []),
                           ("requests_last_day", 0), ("rate_wait", {})):
            self.stack.enter_context(patch.object(allrun, key, return_value=value))
        self.stack.enter_context(patch.object(allrun, "backfill_steps"))
        self.stack.enter_context(patch.object(allrun, "built_ids", return_value={"A11a"}))
        self.stack.enter_context(patch.object(allrun, "skipped", return_value={"A11a": "old"}))
        self.version = "v1"
        self.stack.enter_context(patch.object(allrun, "recipe_ids",
            side_effect=lambda: (["A11a", "P01a"], self.version)))
        self.sleep = self.stack.enter_context(patch.object(allrun.time, "sleep"))
        self.run = self.stack.enter_context(patch.object(allrun, "run_sitting"))

    def ok(self):
        return "sitting-1", {"status": "done", "results": [{"id": "A11a", "status": "ok"}]}

    def test_pass_then_normal_even_when_smoke_built_and_skipped(self):
        self.run.side_effect = [self.ok(), StopLoop()]
        with self.assertRaises(StopLoop):
            allrun.main()
        self.assertEqual(self.run.call_args_list[0].args, (["A11a"],))
        self.assertEqual(self.run.call_args_list[1].args, (["P01a"],))
        self.assertEqual(json.loads(allrun.SMOKE.read_text())["status"], "passed")

    def test_failure_persists_and_new_version_retries(self):
        self.run.return_value = ("s", {"status": "failed", "error": "invalid request"})
        self.sleep.side_effect = StopLoop
        for _ in range(2):
            with self.assertRaises(StopLoop):
                allrun.main()
            self.assertEqual(json.loads(allrun.STATE.read_text())["phase"], "smoke failed")
        self.assertEqual(self.run.call_count, 1)
        self.version = "v2"
        with self.assertRaises(StopLoop):
            allrun.main()
        self.assertEqual(self.run.call_count, 2)
        self.assertEqual(json.loads(allrun.SMOKE.read_text())["version"], "v2")

    def test_missing_result_fails(self):
        self.run.return_value = ("s", {"status": "done", "results": []})
        self.sleep.side_effect = StopLoop
        with self.assertRaises(StopLoop):
            allrun.main()
        self.assertEqual(json.loads(allrun.SMOKE.read_text())["status"], "failed")

    def test_deferral_retries(self):
        for proof in ({"status": "throttled"},
                      {"status": "done", "results": [{"id": "A11a", "status": "not_scripted",
                                                     "error": "Onshape rate limit; deferring recipe"}]}):
            with self.subTest(proof=proof):
                allrun.SMOKE.unlink(missing_ok=True)
                self.run.reset_mock()
                self.run.side_effect = [("s", proof), self.ok(), StopLoop()]
                with self.assertRaises(StopLoop):
                    allrun.main()
                self.assertEqual([c.args[0] for c in self.run.call_args_list],
                                 [["A11a"], ["A11a"], ["P01a"]])
                self.assertEqual(json.loads(allrun.SMOKE.read_text())["status"], "passed")


    def test_empty_results_with_spent_bucket_retry(self):
        import onshape_browser
        self.run.return_value = ("s", {"status": "done", "results": []})
        self.sleep.side_effect = StopLoop
        with patch.object(onshape_browser, "recipe_wait", return_value=60):
            with self.assertRaises(StopLoop):
                allrun.run_smoke("v1")
        self.assertFalse(allrun.SMOKE.exists())
