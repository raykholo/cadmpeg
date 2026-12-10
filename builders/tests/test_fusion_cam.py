"""The Fusion Manufacture (CAM) family M, against the recording Fusion mock."""
import json
import re
import tempfile
from pathlib import Path
import unittest

import test_fusion as base

M_IDS = ['M01a', 'M01b', 'M01c', 'M01d', 'M01e', 'M01f', 'M02a', 'M02b', 'M03a', 'M03b', 'M04a', 'M04b',
         'M05a', 'M05b', 'M06a', 'M06b', 'M07a', 'M07b', 'M08a', 'M08b', 'M09a', 'M09b', 'M10a', 'M11a', 'M11b']


class FusionCamTests(unittest.TestCase):
    setUp = base.FusionTests.setUp
    execute = base.FusionTests.execute

    def recipes(self, *ids):
        spec = json.loads(base.SPEC.read_text())
        return {'recipes': [r for r in base.emitter._recipes(spec) if r['id'] in ids]}

    def run_m(self, *ids, prepare=None):
        return self.execute(self.recipes(*ids), queue=True, prepare=prepare)

    def test_spec_has_every_m_recipe_and_twin(self):
        rows = [r['id'] for r in base.emitter._recipes(json.loads(base.SPEC.read_text())) if r['id'].startswith('M')]
        self.assertEqual(rows, M_IDS)

    def test_every_scripted_m_recipe_runs_and_reads_back(self):
        _, rows, log, folder, _ = self.run_m(*M_IDS)
        self.assertEqual([r['id'] for r in rows], M_IDS)
        self.assertEqual([r['status'] for r in rows], ['ok'] * len(M_IDS), rows)
        by_id = {r['id']: r for r in rows}
        self.assertIn('M02a.tools', by_id['M02a']['files'])
        self.assertNotIn('M02b.tools', by_id['M02b']['files'])
        self.assertIn('M11a__fanuc.nc', by_id['M11a']['files'])
        self.assertIn('M11b__haas.nc', by_id['M11b']['files'])
        # results.json never carries a path (it holds the volunteer's account name)
        self.assertNotIn('/', json.dumps([r['observations'] for r in rows]).replace('mm/min', ''))
        generated = [c[1] for c in log if c[0] == 'cam_generate']
        for strategy in ('adaptive2d', 'pocket2d', 'contour2d', 'drill', 'adaptive', 'parallel', 'scallop'):
            self.assertIn(strategy, generated)

    def test_tools_come_only_from_json_and_no_library_is_touched(self):
        namespace, rows, log, folder, _ = self.run_m('M02a', 'M06a')
        self.assertEqual([r['status'] for r in rows], ['ok', 'ok'])
        source = base.emitter.emit(self.recipes('M02a'))['builders/dist/fusion/fixture_job.py']
        for forbidden in ('libraryManager', 'toolLibraries', 'ToolLibraries', 'CAMLibraryManager', 'urlByLocation',
                          'childAssetURLs', 'importToolLibrary', 'LibraryLocations', 'ToolQuery', 'findTools'):
            self.assertNotIn(forbidden, source)
        made = [c for c in log if c[0] == 'cam_tool_json']
        self.assertEqual(sorted((c[1], c[2]) for c in made[:3]),
                         [('ball end mill', 6), ('drill', 6), ('flat end mill', 6)])
        # every tool an operation used is one of those, by number; the library file is built in memory.
        self.assertTrue(all(n in (1, 2, 3) for n in (c[2] for c in log if c[0] == 'cam_operation')))
        self.assertTrue((folder / 'M02a.tools').is_file())
        data = json.loads((folder / 'M02a.tools').read_text())
        self.assertEqual(len(data['data']), 3)

    def test_the_cam_product_is_only_reached_after_activating_the_workspace(self):
        _, rows, log, _, _ = self.run_m('M01a')
        self.assertEqual(rows[0]['status'], 'ok', rows)
        names = [c for c in log if c[0] in ('workspace', 'cam_setup')]
        self.assertEqual(names[0], ('workspace', 'CAMEnvironment'))
        self.assertEqual(names[-1], ('workspace', 'FusionSolidEnvironment'))

    def test_wcs_origin_is_read_back_for_every_corner(self):
        _, rows, _, _, _ = self.run_m('M01a', 'M01b', 'M01c', 'M01d', 'M01e', 'M01f')
        self.assertEqual([r['status'] for r in rows], ['ok'] * 6, rows)

    def test_a_wrong_wcs_origin_fails_the_recipe(self):
        spec = self.recipes('M01c')
        for op in spec['recipes'][0]['ops']:
            if op.get('op') == 'cam_setup':
                op['params']['wcs']['expect_origin'] = [0, 0, 16]
        _, rows, _, _, _ = self.execute(spec, queue=True)
        self.assertEqual(rows[0]['status'], 'failed')
        self.assertIn('WCS origin', rows[0]['error'])
        self.assertFalse(rows[0]['files'])

    def test_failed_toolpath_generation_is_failed_never_ok(self):
        def prepare(design):
            pass
        spec = self.recipes('M03a')
        fusion_api = base.mock
        original = fusion_api.Cam.generateToolpath
        def failing(self, operation):
            self.fail_generation = operation.strategy
            return original(self, operation)
        fusion_api.Cam.generateToolpath = failing
        try:
            _, rows, _, folder, _ = self.execute(spec, queue=True)
        finally:
            fusion_api.Cam.generateToolpath = original
        self.assertEqual(rows[0]['status'], 'failed')
        self.assertIn('no toolpath', rows[0]['error'])
        self.assertFalse(list(folder.glob('M03a*')))

    def test_a_parameter_that_does_not_read_back_fails(self):
        fusion_api = base.mock
        original = fusion_api.CamParameter.expression
        def getter(self):
            return '9 mm' if self.name == 'stepover' else self._expression
        patched = property(getter, original.fset)
        fusion_api.CamParameter.expression = patched
        try:
            _, rows, _, _, _ = self.run_m('M02a')
        finally:
            fusion_api.CamParameter.expression = original
        self.assertEqual(rows[0]['status'], 'failed')
        self.assertIn('stepover reads back 9 mm', rows[0]['error'])

    def test_unknown_operation_settings_are_refused_not_ignored(self):
        spec = self.recipes('M04a')
        for op in spec['recipes'][0]['ops']:
            if op.get('op') == 'cam_operation':
                op['params']['coolant'] = 'flood'
        _, rows, log, _, _ = self.execute(spec, queue=True)
        self.assertEqual(rows[0]['status'], 'not_scripted')
        self.assertIn('coolant', rows[0]['error'])
        self.assertFalse(log)

    def test_nc_program_posts_with_a_post_from_the_application_folder(self):
        _, rows, log, folder, _ = self.run_m('M11a', 'M11b')
        self.assertEqual([r['status'] for r in rows], ['ok', 'ok'], rows)
        self.assertEqual([c[1] for c in log if c[0] == 'cam_post'], ['fanuc.cps', 'haas.cps'])
        self.assertTrue((folder / 'M11a__fanuc.nc').is_file() and (folder / 'M11b__haas.nc').is_file())
        self.assertFalse(list(folder.glob('_post_*')))
        # The saved NC program names the post and the output folder it was given: neither may be under the home folder
        # (the account name), and the output folder is not reset to the default (the user's NC Programs folder).
        values = {}
        for call in log:
            if call[0] == 'cam_param' and call[2] in ('nc_program_post', 'nc_program_output_folder'):
                values.setdefault(call[2], []).append(call[3])
        self.assertNotIn('nc_program_default_output_folder', [v for vs in values.values() for v in vs])
        for name, seen in values.items():
            for value in seen:
                self.assertNotIn(str(Path.home()), value, name)
                self.assertIn('FixtureBuilder-nc', value, name)
                self.assertNotIn('\\', value, name)          # a backslash is an escape in a Fusion expression (Windows: post not found)
        self.assertFalse(Path(tempfile.gettempdir()).joinpath('FixtureBuilder-nc').exists())

    def test_the_settings_each_recipe_names_reach_fusion(self):
        _, rows, log, _, _ = self.run_m(*M_IDS)
        params = [c[2:] for c in log if c[0] == 'cam_param']
        for expected in (('stepover', '4.5mm'), ('stepover', '3mm'), ('optimalLoad', '1mm'), ('optimalLoad', '1.5mm'),
                         ('stockToLeave', '0.3mm'), ('verticalStockToLeave', '0.2mm'), ('maximumStepover', '2.4mm'),
                         ('maximumStepover', '3mm'), ('bottomHeight_offset', '-1mm'), ('group_tabs', 'true'),
                         ('tabDistance', '50mm'), ('cycleType', "'drilling'"), ('cycleType', "'deep-drilling'"),
                         ('peckingDepth', '3mm'), ('breakThroughDepth', '1mm'), ('passAngle', '0deg'),
                         ('passAngle', '90deg'), ('stepover', '0.3mm'), ('stepover', '0.5mm'),
                         ('wcs_orientation_flipZ', 'true'), ('wcs_origin_boxPoint', "'top 4'"),
                         ('tool_feedCutting', '800mmpm'), ('tool_feedPlunge', '200mmpm'),
                         ('job_programName', "'1001'"), ('nc_program_comment', "'M11'")):
            self.assertIn(expected, params)
        selections = [c for c in log if c[0] == 'cam_select']
        self.assertIn(('cam_value', 'drill', 'holeFaces', 4), log)
        self.assertEqual(sorted({(c[2], c[3][0][0], c[3][0][1]) for c in selections}),
                         [('contours', 'chain', 4), ('pockets', 'pocket', 1)])
        self.assertIn(('cam_operation', 'drill', 3), log)


if __name__ == '__main__':
    unittest.main()
