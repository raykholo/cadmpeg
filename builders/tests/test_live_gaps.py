"""Small synthetic live-coverage inputs; no CAD installation required."""
import contextlib
import io
import json
import os
from pathlib import Path
import tempfile
import unittest
from unittest.mock import patch

from builders.tools import live_gaps


class LiveGapsTests(unittest.TestCase):
    def setUp(self):
        self.batch = [dict(id=rid, scripted=scripted, plan=[['call', n]], expect=expect)
                      for n, (rid, scripted, expect) in enumerate([
                          ('P01a', True, {'manual': 'inspect 30 degrees'}),
                          ('P01b', True, {'manual': 'inspect', 'angle': 30}),
                          ('P02a', False, {}), ('P03a', True, {})])]

    def test_union_hashes_and_family_parts(self):
        rows = [dict(id='P01a', status='ok', op_plan_hash=live_gaps.plan_hash(self.batch[0])),
                dict(id='P01b', status='ok', op_plan_hash='old')]
        result = live_gaps.report(self.batch, [dict((r['id'], r) for r in rows),
                                               {'P01a': {'status': 'ok'}, 'P03a': {'status': 'failed'}}])
        self.assertEqual(result['missing_ok'], ['P03a'])
        self.assertEqual([r['definition'] for r in result['ok_definitions']],
                         ['unchanged', 'changed', 'unknown'])
        self.assertEqual(result['manual_only'], ['P01a'])
        self.assertEqual(result['parts'], [{'part': 3, 'recipes': ['P03a']}])

    def test_all_missing_and_all_covered(self):
        self.assertEqual(live_gaps.report(self.batch, [{}])['parts'][0],
                         {'part': 1, 'recipes': ['P01a', 'P01b']})
        rows = {d['id']: {'status': 'ok'} for d in self.batch}
        self.assertEqual(live_gaps.report(self.batch, [rows])['parts'], [])
        self.assertFalse(live_gaps.has_number({'manual': '2', 'hints': [12], 'flag': True}))
        self.assertTrue(live_gaps.has_number({'bbox': [[0, 1, 2]]}))

    def test_cli_loader_and_private_errors(self):
        with tempfile.TemporaryDirectory(dir=os.environ.get('TMPDIR')) as folder:
            source = Path(folder) / 'private-results.json'
            source.write_text('[{"id":"P01a","status":"ok"}]')
            for json_mode in (False, True):
                output = io.StringIO()
                with patch.object(live_gaps, 'designs', return_value=self.batch), contextlib.redirect_stdout(output):
                    self.assertEqual(live_gaps.main([str(source)] + (['--json'] if json_mode else [])), 0)
                self.assertNotIn(folder, output.getvalue())
                self.assertNotIn(source.name, output.getvalue())
                if json_mode:
                    self.assertEqual(json.loads(output.getvalue())['missing_ok'], ['P01b', 'P03a'])
            source.write_text('[{"id":"P01a"},{"id":"P01a"}]')
            output = io.StringIO()
            with contextlib.redirect_stderr(output), self.assertRaises(SystemExit) as error:
                live_gaps.main([str(source)])
            self.assertEqual(error.exception.code, 2)
            self.assertNotIn(folder, output.getvalue())
            self.assertNotIn(source.name, output.getvalue())
