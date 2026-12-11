# P33 adds one design (scripted in Inventor; a named gap in SolidWorks).
# F42 adds one design; counts and explicit gaps retain the existing coverage contract.
"""Round 17: S02j, SolidWorks only. The Edge Flange keeps its own bend radius (2) and K-factor (0.3) while the
Sheet-Metal feature keeps radius 1 and K 0.44 (cadmpeg DI-93, issue #1908).

Run with TMPDIR set to this lane's scratch directory; no CAD or pywin32 needed.
"""
import json
import math
from pathlib import Path
import re
import unittest
from unittest.mock import patch

from builders.mock import solidworks_com as sw
from builders.mock.solidworks_signatures import METHODS, VOID_METHODS, validate_call
from builders.tests.test_solidworks_round4 import Round4Base

ROOT = Path(__file__).resolve().parents[2]
OTHER_SPECS = ('alibre', 'freecad-n', 'fusion', 'inventor', 'onshape', 'solidedge')


def folded_volume(radius, thickness=2.0, width=100.0, depth=60.0, height=20.0):
    """S02a's folded edge-flange part: a plate to the start of the bend, the 90-degree bend (inside radius r, outside r + t) and the
    wall up to the outer virtual sharp. The K-factor only sets the flat length, not this folded shape."""
    outer = radius + thickness
    plate = width * (depth - outer) * thickness
    bend = width * math.pi / 4 * (outer**2 - radius**2)
    wall = width * thickness * (height - outer)
    return plate + bend + wall


class S02jSpecTests(unittest.TestCase):
    def setUp(self):
        self.expect = json.loads((ROOT / 'expect.json').read_text())
        self.spec = json.loads((ROOT / 'builders/spec/recipes/solidworks.json').read_text())
        self.recipe = next(r for r in self.spec['recipes'] if r['id'] == 'S02')

    def test_the_volume_formula_reproduces_s02a_and_gives_s02j(self):
        self.assertAlmostEqual(folded_volume(1), 15428.32, places=2)
        self.assertAlmostEqual(folded_volume(1) + 1000, 16428.32, places=2)  # S02b: height 25
        self.assertAlmostEqual(folded_volume(2), 15342.478, places=3)
        self.assertEqual(self.expect['files']['S02j']['volume'], 15342.48)
        self.assertEqual(self.expect['files']['S02a']['volume'], 15428.32)

    def test_expect_json_entry(self):
        entry, a = self.expect['files']['S02j'], self.expect['files']['S02a']
        self.assertEqual(entry['bbox'], a['bbox'])
        self.assertEqual(entry['bbox'], [[0, 0, 0], [100, None, 20]])
        # The portal reads the flange's own radius and K (Edge-Flange D1 / D2), the Sheet-Metal feature keeps 1 and 0.44.
        self.assertEqual(entry['solidworks_sheet'], {'thickness': 2, 'bend_radius': 2, 'k_factor': 0.3})
        self.assertEqual(entry['differs_from'], 'a')
        self.assertIn('SolidWorks only', entry['manual'])

    def test_spec_variant_and_expect_match_expect_json(self):
        variant = self.recipe['variants']['j']
        self.assertEqual(variant['from'], 'a')
        self.assertEqual(len(variant['edit']), 1)
        base = self.recipe['variants']['a']['ops'][0]['app']
        flange = variant['edit'][0]['set']['app']
        self.assertEqual({k: v for k, v in flange.items() if k not in ('bend_radius', 'k_factor')}, base)
        self.assertEqual((flange['bend_radius'], flange['k_factor']), (2, 0.3))
        for key in ('solidworks_sheet', 'volume', 'bbox', 'differs_from'):
            self.assertEqual(self.recipe['expect']['j'][key], self.expect['files']['S02j'][key], key)

    def test_revision_history_and_booklet_row(self):
        history = self.expect['revisions']['S02']
        self.assertEqual(history[-1]['rev'], 7)
        self.assertEqual(history[-1]['kind'], 'added')
        booklet = (ROOT / 'recipes.html').read_text()
        row = next(line for line in booklet.splitlines() if 'class="id">S02<' in line)
        self.assertIn('<span class="rev">r7</span>', row)
        self.assertEqual(self.recipe['rev'], 7)
        self.assertIn(' · j: <span class="only">SolidWorks only</span>', row)
        # Every other program's tool table skips j: the portal reads these marks (Twin::skipped).
        self.assertEqual(set(re.findall(r'data-app="([a-z]+)" data-ids="S02j"', booklet)),
                         {'inventor', 'fusion', 'creo', 'catia', 'nx', 'solidedge', 'alibre', 'onshape'})
        self.assertNotIn('solidworks', set(re.findall(r'data-app="([a-z]+)" data-ids="S02j"', booklet)))
        self.assertIn('Flange\'s own bend radius and K-factor (S02j)', re.sub(r'<[^>]+>', '', booklet))

    def test_no_other_program_has_s02j(self):
        for name in OTHER_SPECS:
            text = (ROOT / 'builders/spec/recipes' / (name + '.json')).read_text()
            self.assertNotIn('S02j', text, name)
        for name in ('inventor', 'fusion', 'freecad', 'solidedge', 'alibre', 'onshape'):
            capability = ROOT / 'builders/dist' / name / 'capability.json'
            if capability.exists():
                self.assertNotIn('S02j', capability.read_text(), name)
        capability = json.loads((ROOT / 'builders/dist/solidworks/capability.json').read_text())
        self.assertEqual(capability['S02j'], {'scripted': True, 'why_not': ''})
        # P17a-f add six not-scripted thread designs.
        self.assertEqual(json.loads((ROOT / 'builders/dist/coverage.json').read_text())['solidworks']["designs"], 211)  # A27a/b add the nested placements and Pin helper.  # P04 r6 (booklet 1.90) adds f, g, h


class S02jBuildTests(Round4Base):
    def test_s02j_is_scripted_and_the_total_is_171(self):
        by_id = {d['id']: d for d in self.designs}
        self.assertTrue(by_id['S02j']['scripted'])
        # P17a-f add six not-scripted thread designs.
        self.assertEqual(len(self.designs), 211)  # A27a/b add the nested placements and Pin helper.  # P04 r6 adds f, g, h
        # S02i and S04c are skipped by name; S02j is one more scripted design (round 4's count was 103); round 19 adds 29
        # scripted assembly designs (A11 to A19, A25), round 19b the other 15 (A20 to A24, A26): 104 + 29 + 15 = 148, 148 + 4 not scripted.
        self.assertEqual(sum(d['scripted'] for d in self.designs), 189)  # A27a/b add two scripted designs.  # P04f-h scripted.

    def test_the_flange_gets_its_own_radius_and_k_factor(self):
        for revision in ('26.5.0', '34.4.0'):
            with self.subTest(revision=revision):
                rows, app, entries = self.build(('S02a', 'S02j'), revision)
                self.assertEqual(rows['S02j']['status'], 'ok', rows['S02j'])
                a, j = (dict(c[2]) for c in self.calls(app, 'CreateFeature'))
                self.assertEqual((a['UseDefaultBendRadius'], a['UseDefaultBendAllowance']), (True, True))
                self.assertNotIn('BendRadius', a)
                self.assertEqual((j['UseDefaultBendRadius'], j['UseDefaultBendAllowance']), (False, False))
                self.assertEqual(j['BendRadius'], .002)
                # Everything else as S02a.
                for key in ('OffsetDistance', 'BendAngle', 'OffsetType', 'OffsetDimType', 'PositionType', 'UseDefaultBendRelief'):
                    self.assertEqual(a[key], j[key], key)
                # The allowance: made by IFeatureManager.CreateCustomBendAllowance, type K-factor (2), 0.3, set on the flange data only.
                self.assertEqual(self.calls(app, 'SetCustomBendAllowance'), [('SetCustomBendAllowance', 2, .3)])
                names = [c[0] for c in app.calls]
                self.assertLess(names.index('AddEdges'), names.index('SetCustomBendAllowance'))
                self.assertLess(names.index('SetCustomBendAllowance'), names.index('CreateFeature', names.index('SetCustomBendAllowance')))
                # The Sheet-Metal feature keeps the sheet-metal defaults.
                base = self.calls(app, 'InsertSheetMetalBaseFlange2')[-1]
                self.assertEqual((base[1], base[3], base[10]), (.002, .001, ('KFactor', 2, .44)))

    def test_read_back_is_logged_and_the_check_uses_the_flange_values(self):
        rows, app, entries = self.build(('S02j',))
        notes = [e['Err.Description'] for e in entries if e['recipe'] == 'S02j' and e['step'] == 'option' and 'bend read-back' in e['Err.Description']]
        self.assertEqual(notes, ['edge flange bend read-back: UseDefaultBendRadius=False BendRadius=2 mm; '
                                 'UseDefaultBendAllowance=False allowance type=2 KFactor=0.3'])
        check = next(e for e in entries if e['recipe'] == 'S02j' and e['step'] == 'expect check')['Err.Description']
        for text in ('thickness=2', 'bend_radius=2', 'k_factor=0.3', 'volume=15342.4800'):
            self.assertIn(text, check)
        self.assertEqual(self.calls(app, 'GetDefinition')[0][1], 'EdgeFlange')

    def test_s02a_still_reads_the_sheet_metal_values_and_logs_no_bend_read_back(self):
        rows, app, entries = self.build(('S02a',))
        check = next(e for e in entries if e['step'] == 'expect check')['Err.Description']
        self.assertIn('bend_radius=1', check)
        self.assertIn('k_factor=0.44', check)
        self.assertEqual([e for e in entries if 'bend read-back' in e['Err.Description']], [])
        self.assertEqual(self.calls(app, 'SetCustomBendAllowance'), [])

    def test_an_override_that_did_not_stick_fails_the_recipe(self):
        def ignores_allowance(self, allowance):
            self.app.record('SetCustomBendAllowance', allowance.Type, allowance.KFactor)
            self.allowance = None
        with patch.object(sw.EdgeFlangeFeatureData, 'SetCustomBendAllowance', ignores_allowance):
            rows, app, entries = self.build(('S02j',))
        self.assertEqual(rows['S02j']['status'], 'failed')
        self.assertIn('the flange kept K-factor', rows['S02j']['error'])

        def ignores_radius(self, value):
            self.settings['BendRadius'] = .001
        with patch.object(sw.EdgeFlangeFeatureData, 'BendRadius', property(lambda self: self.settings.get('BendRadius'), ignores_radius)):
            rows, app, entries = self.build(('S02j',))
        self.assertEqual(rows['S02j']['status'], 'failed')
        self.assertIn('the flange kept bend radius', rows['S02j']['error'])

    def test_the_members_are_in_the_2017_interop_so_no_version_gate(self):
        methods = METHODS['IEdgeFlangeFeatureData']
        self.assertEqual((methods['SetCustomBendAllowance'], methods['GetCustomBendAllowance']), ('O', ''))
        self.assertIn(('IEdgeFlangeFeatureData', 'SetCustomBendAllowance'), VOID_METHODS)
        validate_call('IEdgeFlangeFeatureData', 'SetCustomBendAllowance', (object(),))
        # An old revision (SolidWorks 2021, 29.x) builds it too.
        rows, app, entries = self.build(('S02j',), '29.3.0')
        self.assertEqual(rows['S02j']['status'], 'ok', rows['S02j'])

    def test_vba_twin(self):
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        for text in ('flangeData.UseDefaultBendAllowance = (kFactor <= 0#)', 'flangeData.SetCustomBendAllowance flangeAllowance',
                     'flangeAllowance.Type = swBendAllowanceKFactor', 'Private Sub FlangeBendReadBack(',
                     'edge flange bend read-back: UseDefaultBendRadius=', 'Set flangeFeature = FindFeature("EdgeFlange")'):
            self.assertIn(text, macro)
        call = next(line for line in macro.splitlines() if 'Set feature = EdgeFlange(segment, ' in line and '0.3#)' in line)
        self.assertTrue(call.rstrip().endswith('1, 1, 0.002#, 0, 1, 0.0#, 0.0#, 0.3#)'), call)
        # Every other flange passes K 0: the default allowance.
        others = [line for line in macro.splitlines() if 'Set feature = EdgeFlange(segment, ' in line and '0.3#)' not in line]
        self.assertTrue(others)
        self.assertTrue(all(line.rstrip().endswith(', 0)') for line in others), others[:2])
        # The Python twin compiles the same design.
        self.assertTrue(next(d for d in self.designs if d['id'] == 'S02j')['scripted'])


if __name__ == '__main__':
    unittest.main()
