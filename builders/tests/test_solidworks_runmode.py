"""Run mode: "only what's left" skips recipes that already built on this SolidWorks version and build.

Run with TMPDIR set to a scratch directory; no CAD or pywin32 needed.
"""
import json
import os
from pathlib import Path
import re
import tempfile
import unittest

from builders.mock import solidworks_com as sw
from builders.tests.test_solidworks_round4 import Round4Base

REVISION = '34.4.0'      # version 2026, build '4-0'
BUILD = '4-0'


def row(design_id, status='ok', build=BUILD, version='2026'):
    return dict(id=design_id, status=status, error='', files=[], app='SolidWorks', version=version, build=build,
                mitigations={}, seconds=1.0)


class RunModeTests(Round4Base):
    def pick(self):
        by_id = {d['id']: d for d in self.designs}
        assembly = next(d for d in self.designs if d['scripted'] and any(o['kind'] == 'assembly' and 'recipe' in o.get('insert', {}) for o in d['ops']))
        parts = [o['insert']['recipe'] for o in assembly['ops'] if o['kind'] == 'assembly' and 'insert' in o]
        part = parts[0]
        other = next(d['id'] for d in self.designs if d['scripted'] and d['id'].startswith('P') and d['id'] not in parts and
                     not any(o['kind'] in ('assembly', 'drawing') for o in d['ops']))
        return assembly['id'], part, other

    def run_ids(self, ids, mode, previous_rows=None, previous_name='FixtureBuilder-SolidWorks-0.0.1', raw=None):
        self.scope['DESIGNS'] = [d for d in self.designs if d['id'] in ids]
        app = sw.Application(REVISION)
        sw.prepare_topology(self.scope, app)
        with tempfile.TemporaryDirectory(dir=os.environ['TMPDIR']) as output:
            if previous_rows is not None or raw is not None:
                folder = Path(output) / previous_name
                folder.mkdir()
                (folder / 'results.json').write_text(raw if raw is not None else json.dumps(previous_rows))
            rows = self.scope['run'](app, output, mode)
            new = next(p for p in Path(output).iterdir() if p.is_dir() and p.name != previous_name)
            log = [json.loads(l) for l in (new / 'FixtureBuilder.log').read_text().splitlines()]
        return {r['id']: r for r in rows}, log

    def test_left_skips_ok_rows_of_same_build(self):
        assembly, part, other = self.pick()
        rows, log = self.run_ids([other, part], 'left', [row(other), row(part)])
        for pid in (other, part):
            self.assertEqual(rows[pid]['status'], 'skipped_built')
            self.assertEqual(rows[pid]['built_in'], 'FixtureBuilder-SolidWorks-0.0.1')
            self.assertEqual(rows[pid]['files'], [])
            self.assertEqual(rows[pid]['error'], '')
        text = [e['Err.Description'] for e in log]
        self.assertIn('run mode: left (2 skipped as already built on 4-0)', text)
        self.assertEqual(sum(1 for e in log if e['step'] == 'skipped'), 2)
        self.assertIn('summary: ok=0 failed=0 not_scripted=0 skipped_built=2', text)

    def test_different_build_or_version_not_skipped(self):
        _, _, other = self.pick()
        for previous in (row(other, build='5-0'), row(other, version='2025')):
            rows, _ = self.run_ids([other], 'left', [previous])
            self.assertEqual(rows[other]['status'], 'ok')

    def test_failed_and_not_scripted_rows_not_skipped(self):
        _, _, other = self.pick()
        for status in ('failed', 'not_scripted', 'skipped_built'):
            rows, _ = self.run_ids([other], 'left', [row(other, status)])
            self.assertEqual(rows[other]['status'], 'ok', status)

    def test_no_or_broken_previous_results_is_a_full_run(self):
        _, _, other = self.pick()
        rows, log = self.run_ids([other], 'left')
        self.assertEqual(rows[other]['status'], 'ok')
        self.assertTrue(any('no previous results found' in e['Err.Description'] for e in log))
        rows, _ = self.run_ids([other], 'left', raw='{not json')
        self.assertEqual(rows[other]['status'], 'ok')

    def test_full_mode_skips_nothing(self):
        _, _, other = self.pick()
        rows, log = self.run_ids([other], 'full', [row(other)])
        self.assertEqual(rows[other]['status'], 'ok')
        self.assertIn('run mode: full', [e['Err.Description'] for e in log])

    def test_needed_dependency_part_is_rebuilt(self):
        assembly, part, other = self.pick()
        deps = [o['insert']['recipe'] for d in self.designs if d['id'] == assembly for o in d['ops'] if o['kind'] == 'assembly' and 'insert' in o]
        ids = list(dict.fromkeys(deps + [assembly]))
        rows, log = self.run_ids(ids, 'left', [row(d) for d in deps])
        for dependency in deps:
            self.assertEqual(rows[dependency]['status'], 'ok', dependency)
            self.assertEqual(rows[dependency]['files'], [dependency + '.sldprt', dependency + '.step'])
        self.assertEqual(rows[assembly]['status'], 'ok', rows[assembly])
        self.assertTrue(any('rebuilt' in e['Err.Description'] for e in log))

    def test_assembly_skipped_with_its_parts_when_all_built(self):
        assembly, part, _ = self.pick()
        deps = [o['insert']['recipe'] for d in self.designs if d['id'] == assembly for o in d['ops'] if o['kind'] == 'assembly' and 'insert' in o]
        ids = list(dict.fromkeys(deps + [assembly]))
        rows, _ = self.run_ids(ids, 'left', [row(d) for d in ids])
        self.assertEqual({r['status'] for r in rows.values()}, {'skipped_built'})

    def test_vba_has_settings_parser_and_skip_rows(self):
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        self.assertIn('GetSetting("DutchmanFixtures", "SolidWorksBuilder", "RunMode", "left")', macro)
        self.assertIn('SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "RunMode", "left"', macro)
        self.assertIn('SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "RunMode", "full"', macro)
        self.assertIn('Build only the recipes that haven\'t built yet on this SolidWorks version? (No = build everything)', macro)
        self.assertIn('"status"":""skipped_built""', macro)
        self.assertIn('""built_in"":', macro)
        self.assertIn('run mode: full', macro)
        self.assertIn('skipped as already built on', macro)
        self.assertRegex(macro, r'Case \d+: DependencyIds = "')
        self.assertIn('skipped_built=', macro)


if __name__ == '__main__':
    unittest.main()
