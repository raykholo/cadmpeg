import json
import os
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

import allrun
import onshape_browser as ob
from test_allrun_smoke import SmokeTest, StopLoop


class DailyTest(SmokeTest):
    def test_budget_blocks_smoke(self):
        self.stack.enter_context(patch.object(allrun, 'requests_last_day', return_value=480))
        self.stack.enter_context(patch.object(allrun, 'next_batch_time', return_value=100000))
        self.stack.enter_context(patch.object(allrun.time, 'time', return_value=99000))
        self.sleep.side_effect = StopLoop
        with self.assertRaises(StopLoop):
            allrun.main()
        self.run.assert_not_called()
        self.sleep.assert_called_once_with(1000)
        state = json.loads(allrun.STATE.read_text())
        self.assertEqual(state['daily_budget'], 480)
        self.assertEqual(state['next_batch_at'], '1970-01-02T03:46:40+00:00')
        self.assertIn('daily batch done: 480 requests in 24 h', allrun.LOG.read_text())

    def test_short_normal_sitting(self):
        self.stack.enter_context(patch.object(allrun, "smoke_result", return_value={"status": "passed"}))
        self.stack.enter_context(patch.object(allrun, "requests_last_day", return_value=400))
        self.run.side_effect = StopLoop
        with self.assertRaises(StopLoop):
            allrun.main()
        self.run.assert_called_once_with(["P01a"], max_requests=80)

    def test_short_last_sitting(self):
        self.stack.enter_context(patch.object(allrun, 'requests_last_day', return_value=380))
        self.run.side_effect = StopLoop
        with self.assertRaises(StopLoop):
            allrun.main()
        self.run.assert_called_once_with(['A11a'], max_requests=100)

    def drawing_day(self, available, required=165):
        self.stack.enter_context(patch.object(allrun, 'smoke_result', return_value={'status': 'passed'}))
        self.stack.enter_context(patch.object(allrun, 'recipe_ids', return_value=(['D16a', 'P01a'], 'v1')))
        self.stack.enter_context(patch.object(allrun, 'drawing_ids', return_value={'D16a'}))
        self.stack.enter_context(patch.object(allrun, 'drawing_requests', return_value=required))
        self.stack.enter_context(patch.object(allrun, 'requests_last_day', return_value=allrun.DAILY_BUDGET - available))

    def test_drawing_gets_reserve_above_sitting_split(self):
        self.drawing_day(300, required=260)
        self.run.side_effect = StopLoop
        with self.assertRaises(StopLoop):
            allrun.main()
        self.run.assert_called_once_with(['D16a'], max_requests=260)
        self.assertLessEqual(self.run.call_args.kwargs['max_requests'], 300)

    def test_first_sitting_runs_drawing_with_reserve(self):
        self.drawing_day(165)
        self.run.side_effect = StopLoop
        with self.assertRaises(StopLoop):
            allrun.main()
        self.run.assert_called_once_with(['D16a', 'P01a'], max_requests=165)

    def test_insufficient_day_defers_without_failure(self):
        self.drawing_day(100)
        self.run.return_value = ('s', {'status': 'done', 'results': []})
        self.sleep.side_effect = StopLoop
        with self.assertRaises(StopLoop):
            allrun.main()
        self.run.assert_called_once_with(['P01a'], max_requests=100)
        self.assertIn('sitting: P01a; drawing deferred to next day: D16a', allrun.LOG.read_text())
        self.assertNotIn('D16a', allrun.SKIP.read_text() if allrun.SKIP.exists() else '')

    def test_rolling_allowance_bounds_successive_sittings(self):
        self.drawing_day(300)
        used = allrun.DAILY_BUDGET - 300
        def spent():
            return used
        self.stack.enter_context(patch.object(allrun, 'requests_last_day', side_effect=spent))
        def sitting(ids, max_requests):
            nonlocal used
            self.assertLessEqual(used + max_requests, allrun.DAILY_BUDGET)
            used += max_requests
            return 's', {'status': 'done', 'results': []}
        self.run.side_effect = sitting
        def sleep(seconds):
            if used == allrun.DAILY_BUDGET:
                raise StopLoop
        self.sleep.side_effect = sleep
        with self.assertRaises(StopLoop):
            allrun.main()
        self.assertEqual(used, allrun.DAILY_BUDGET)
        self.assertEqual(self.run.call_count, 2)

    def test_other_recipes_get_next_sitting(self):
        self.drawing_day(480, required=260)
        self.run.side_effect = [('s', {'status': 'done', 'results': []}), StopLoop()]
        with self.assertRaises(StopLoop):
            allrun.main()
        self.assertEqual([call.args[0] for call in self.run.call_args_list], [['D16a'], ['P01a']])


class AccountingTest(unittest.TestCase):
    def test_expiry_leaves_enough_room_and_smoke_counts(self):
        with tempfile.TemporaryDirectory() as directory, patch.object(allrun, 'OUT', Path(directory)), patch.object(allrun.time, 'time', return_value=100000):
            for name, at, requests in [('smoke', 20000, 20), ('normal', 30000, 460), ('old', 1, 240)]:
                folder = Path(directory) / ('sitting-' + name)
                folder.mkdir()
                proof = folder / 'proof.json'
                proof.write_text(json.dumps({'requests': requests}))
                os.utime(proof, (at, at))
            self.assertEqual(allrun.requests_last_day(), 480)
            self.assertEqual(allrun.next_batch_time(), 30000 + allrun.DAY_S)

    def test_unused_featurescript_and_other_buckets(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            rate = root / 'ratelimit.json'
            history = root / 'recipe-buckets.json'
            rate.write_text(json.dumps({'partstudios/featurescript': {'remaining': 0, 'at': 1000},
                                        'documents': {'remaining': 0, 'at': 1000}}))
            history.write_text(json.dumps({'P01a': ['partstudios/featurescript', 'documents']}))
            with patch.object(allrun, 'RATE_FILE', rate), patch.object(allrun, 'BACKOFF', root / 'backoff'), patch.object(allrun.time, 'time', return_value=1000), patch.object(ob, 'RECIPE_BUCKETS', history):
                waits = allrun.rate_wait(by_bucket=True)
                self.assertNotIn('partstudios/featurescript', waits)
                self.assertGreater(waits['documents'], 0)
                self.assertEqual(ob.recipe_bucket_history()['P01a'], ['documents'])
                self.assertEqual(ob.recipe_wait('P01a', {'partstudios/featurescript': 99}), 0)
                self.assertEqual(ob.recipe_wait('P01a', {'documents': 99}), 99)
