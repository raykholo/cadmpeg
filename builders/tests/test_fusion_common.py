"""The Fusion builder makes the common recipes (P, S, A, X, E, D) too, chosen by its own capability table."""
import importlib.util
import json
import os
from pathlib import Path
import sys
import tempfile
import unittest

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT / 'builders/gen'))
import core  # noqa: E402


def load(name, path):
    spec = importlib.util.spec_from_file_location(name, path)
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


emitter = load('emit_fusion_common', ROOT / 'builders/gen/emit_fusion.py')
mock = load('fusion_api_common', ROOT / 'builders/mock/fusion_api.py')
SPEC = core.load_spec('fusion')


class CommonTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        if not os.environ.get('TMPDIR'):
            raise RuntimeError('Set the Fusion lane TMPDIR before running tests')
        cls.source = emitter.emit(SPEC)['builders/dist/fusion/FixtureBuilder/FixtureBuilder.py']

    def run_designs(self, *ids):
        """Run the generated builder on the given design ids; return {id: (row, log)}."""
        result = {}
        for did in ids:
            api, app, design, log = mock.make_api()
            with tempfile.TemporaryDirectory(dir=os.environ['TMPDIR']) as folder:
                scope = {'__name__': 'common_test', 'adsk': api, 'app': app, 'FIXTURE_OUTPUT': folder,
                         'RECIPE_FILTER': [did]}
                exec(compile(self.source, 'FixtureBuilder.py', 'exec'), scope)
                result[did] = (scope['main'](app, api)[0], log)
        return result

    def feature_calls(self, did):
        row, log = self.run_designs(did)[did]
        self.assertEqual(row['status'], 'ok', row)
        return log

    # The table.
    def test_table_decides_every_common_recipe(self):
        shared = core.load_spec(emitter.COMMON_SOURCE)
        wanted = [r['id'] for r in shared['recipes'] if r['id'][0] in emitter.COMMON_FAMILIES
                  and r['id'] not in {x['id'] for x in SPEC['recipes']}]
        missing = [i for i in wanted if i not in emitter.COMMON]
        self.assertEqual(missing, [], 'decide these in COMMON (scripted or a plain reason)')
        for key, reason in emitter.COMMON.items():
            self.assertTrue(reason is None or (isinstance(reason, str) and len(reason.split()) >= 4), key)

    def test_selection_does_not_use_booklet_program_lists(self):
        # Fusion is not in the Inventor spec's program lists; the rows still come from the table.
        ids = emitter.design_ids(SPEC)
        for did in ('P01a', 'P05f', 'P16a'):
            self.assertIn(did, ids)
        self.assertEqual(len(ids), len(set(ids)))

    def test_every_scripted_common_design_translates_and_runs(self):
        namespace = {'__name__': 'common_test'}
        exec(compile(self.source, 'FixtureBuilder.py', 'exec'), namespace)
        own = {r['id'] for r in SPEC['recipes']}
        scripted = [r for r in emitter._rows(SPEC) if r['scripted'] and r['id'][:-1] not in own
                    and r['id'][0] in emitter.COMMON_FAMILIES]
        self.assertTrue(scripted)
        for row in scripted:
            try:
                namespace['translate'](row['ops'])
            except Exception as exc:  # a table entry that says "Fusion makes it" must translate
                self.fail('%s: %s' % (row['id'], exc))

    def test_not_scripted_rows_keep_a_reason_and_no_ops(self):
        for row in emitter._rows(SPEC):
            if not row['scripted']:
                self.assertTrue(row['why_not'].strip(), row['id'])
                self.assertEqual(row['ops'], [], row['id'])

    # P: one per feature kind.
    def test_p05_chamfer_distance_angle_picks_the_face_by_measuring(self):
        log = self.feature_calls('P05e')
        self.assertIn(('angle_chamfer', 1, '2 mm', '30 deg', False, True), log)
        self.assertNotIn(('delete', 'chamfer'), log)
        # Flipped in the recipe: the first try runs the distance along the wrong face, is removed and redone.
        log = self.feature_calls('P05f')
        flips = [c[4] for c in log if c[0] == 'angle_chamfer']
        self.assertEqual(flips, [False, True])
        self.assertEqual(log.count(('delete', 'chamfer')), 1)

    def test_p06_shell_inside(self):
        log = self.feature_calls('P06a')
        self.assertIn(('input_property', 'insideThickness', '1.5 mm'), log)

    def test_p09_boss_on_the_end_face_then_mirror(self):
        log = self.feature_calls('P09a')
        kinds = [c[1] for c in log if c[0] == 'feature']
        self.assertEqual(kinds, ['extrude', 'extrude', 'mirror'])
        self.assertIn(('input', 'mirror', 'XZ'), log)

    def test_p10_sweep_along_line_arc_line(self):
        log = self.feature_calls('P10a')
        self.assertIn(('arc_center', (3.0, 1.0), (3.0, 0.0), (4.0, 1.0)), log)
        self.assertIn(('dimension', '10 mm'), log)   # the R10 radial dimension
        self.assertEqual([c[1] for c in log if c[0] == 'feature'], ['sweep'])

    def test_p11_loft_two_sections(self):
        log = self.feature_calls('P11a')
        self.assertIn(('loft_sections', 2, True), log)

    def test_p12_user_parameter_drives_the_sketch(self):
        log = self.feature_calls('P12a')
        self.assertIn(('parameter', 'plate_w', '20 mm', 'mm', ''), log)
        self.assertIn(('dimension', 'plate_w'), log)

    def test_p14_three_dimensional_polyline_path(self):
        log = self.feature_calls('P14a')
        self.assertIn(('line', (0.0, 0.0, 0.0), (2.0, 0.0, 0.0)), log)
        self.assertIn(('line', (2.0, 0.0, 0.0), (2.0, 2.0, 1.0)), log)
        self.assertIn(('sweep_path', 'path'), log)

    def test_p15_appearance_by_library_name(self):
        log = self.feature_calls('P15a')
        self.assertIn(('appearance', 'Paint - Enamel Glossy (Red)'), log)
        self.assertIn(('appearance', 'Paint - Enamel Glossy (Blue)'), self.feature_calls('P15b'))


    # X: extra sketch and feature kinds.
    def test_x04_projects_the_block_edge_into_the_sketch(self):
        log = self.feature_calls('X04a')
        self.assertIn(('project',), log)
        self.assertEqual([c[1] for c in log if c[0] == 'feature'], ['extrude', 'extrude'])

    def test_x04_extrudes_only_the_region_the_recipe_names(self):
        # Measured on Fusion 2706.1.17 (X04a built 9000 against 6500, X04b 4200 against 5700): the sketch that
        # projects the block's top edge also holds the rest of the face as a profile, so the whole face was
        # extruded. Only the region bounded by drawn lines and the projected edge is taken.
        for did in ('X04a', 'X04b'):
            picked = [c[1] for c in self.feature_calls(did) if c[0] == 'extrude_profiles']
            self.assertEqual([names for names in picked if 'face_rest' in names], [], did)
            self.assertIn(['drawn_region'], [list(names) for names in picked], did)

    def test_p10_sweep_path_names_every_curve_of_the_path_sketch(self):
        # Measured on Fusion 2706.1.17 (P10a 377 against 826, P10b 589 against 1290): chaining from the first
        # curve swept only the first line (volume = section area x 30).
        for did in ('P10a', 'P10b'):
            self.assertIn(('path_curves', 3, True), self.feature_calls(did), did)

    def test_x06_arc_is_dimensioned_by_its_radius(self):
        log = self.feature_calls('X06a')
        self.assertIn(('arc', (1.0, 0.0), (0.0, 1.0), (-1.0, 0.0)), log)
        self.assertIn(('dimension', '10.0 mm'), log)

    def test_x06b_clockwise_three_point_arc_pairs_its_ends_by_position(self):
        # Fusion stores arcs counter-clockwise, so a clockwise a-through-b arc starts at b. Forcing that start
        # onto a is what real Fusion refused ("failed to create offset: VCS_SKETCH_SOLVING_FAILED").
        log = self.feature_calls('X06b')
        self.assertIn(('arc', (-1.0, 0.0), (0.0, 1.0), (1.0, 0.0)), log)
        self.assertIn(('dimension', '10.0 mm'), log)
        self.assertEqual([c[1] for c in log if c[0] == 'feature'], ['extrude'])

    def test_extrude_of_a_face_sketch_skips_the_faces_own_outline_profile(self):
        # Measured on Fusion 2706.1.17 (X14a): a sketch on a face also has the face minus the drawn shape as a
        # profile; extruding every profile pushed out the whole face, so the boss edges were never there.
        for did in ('P09a', 'X14a', 'X14b'):
            log = self.feature_calls(did)
            picked = [c[1] for c in log if c[0] == 'extrude_profiles']
            self.assertEqual(len(picked), 2, did)
            self.assertNotIn('face_ring', [name for group in picked for name in group], did)

    def test_x14_fillets_the_boss_edges_then_mirrors_both_features(self):
        for did in ('X14a', 'X14b'):
            log = self.feature_calls(did)
            self.assertEqual([c[1] for c in log if c[0] == 'feature'],
                             ['extrude', 'extrude', 'fillet', 'mirror'], did)

    def test_edge_selection_says_how_many_edges_matched(self):
        self.assertIn('straight edges parallel to', self.source)

    def test_e01b_symmetric_extrude_distance_is_the_whole_distance(self):
        # E01b: "distance 10" symmetric is z = -5 to 5 (volume 6000); Fusion's default each-side reading gave 12000.
        log = self.feature_calls('E01b')
        self.assertIn(('symmetric_extent', '10 mm', True, '0 deg'), log)

    def test_x08_sketch_fillet_on_the_dimensioned_corner(self):
        log = self.feature_calls('X08a')
        self.assertIn(('sketch_fillet', 0.3), log)
        self.assertIn(('dimension', '3 mm'), log)

    def test_x09_closed_fit_point_spline(self):
        log = self.feature_calls('X09a')
        self.assertIn(('spline', 4), log)
        self.assertIn(('spline_property', 'isClosed', True), log)

    def test_x11_extrude_to_the_curved_face_against_the_sketch_normal(self):
        log = self.feature_calls('X11a')
        # The XZ sketch normal points along -Y and the recipe says toward -Y, so Fusion's positive direction.
        extents = [c for c in log if c[0] == 'extent' and isinstance(c[1], tuple)]
        self.assertEqual(len(extents), 1)
        self.assertEqual(extents[0][2], 0)
        self.assertIn(('plane_offset', 'XZ', '-30 mm'), log)   # y = +30 is -30 along that normal

    def test_x12_pattern_flip_is_a_negative_spacing(self):
        log = self.feature_calls('X12b')
        self.assertIn(('input', 'rectangularPattern', 'X', 3, '-10 mm', 1), log)

    def test_x13_revolve_the_other_way_is_a_negative_angle(self):
        self.assertIn(('angle', False, '-270 deg'), self.feature_calls('X13b'))

    def test_x10_coil_is_a_circle_swept_along_a_helix_wire(self):
        # CoilFeatures has no create call; the helix is a temporary wire and the circle is swept along it.
        for did, right, heading in (('X10a', True, 1), ('X10b', True, -1), ('X10c', False, 1), ('X10d', True, 1),
                                    ('X10e', True, 1), ('X10g', True, 1)):
            row, log = self.run_designs(did)[did]
            self.assertEqual(row['status'], 'ok', (did, row))
            coil = row['observations'][0]['coil']
            self.assertEqual((coil['pitch'], coil['turns'], coil['right_handed']), (5, 4, right), did)
            self.assertIn(('feature', 'sweep'), log, did)

    def test_x10f_flat_spiral_is_not_scripted_with_a_reason(self):
        row, _ = self.run_designs('X10f')['X10f']
        self.assertEqual(row['status'], 'not_scripted')
        self.assertIn('spiral', row['error'])

    # E: extents and splits.
    def test_e01_between_two_work_planes(self):
        log = self.feature_calls('E01e')
        self.assertEqual([c[1] for c in log if c[0] == 'plane_offset'], ['XY', 'XY'])
        self.assertTrue(any(c[0] == 'input_property' and c[1] == 'startExtent' for c in log))

    def test_e03_split_body_and_split_face_by_a_work_plane(self):
        self.assertIn(('split', 'splitBody'), self.feature_calls('E03a'))
        self.assertIn(('split', 'splitFace'), self.feature_calls('E03d'))

    def test_e03_trim_split_removes_the_half_on_the_named_side(self):
        for did in ('E03b', 'E03c'):
            log = self.feature_calls(did)
            self.assertIn(('split', 'splitBody'), log, did)
            self.assertIn(('remove_body',), log, did)

    def test_e03e_split_by_a_surface_extruded_from_a_line(self):
        log = self.feature_calls('E03e')
        self.assertIn(('surface_extrude', False), log)
        self.assertIn(('split', 'splitBody'), log)
        self.assertIn(('remove_body',), log)   # the surface is removed once it has split the body

    # A: components.
    def test_a01_inserts_components_with_their_grounding(self):
        log = self.feature_calls('A01a')
        self.assertEqual([c for c in log if c[:2] == ('occurrence_property', 'isGrounded')],
                         [('occurrence_property', 'isGrounded', True), ('occurrence_property', 'isGrounded', False)])
        self.assertEqual([c[1] for c in log if c[0] == 'feature'], ['extrude', 'revolve'])

    def test_a07_component_pattern(self):
        log = self.feature_calls('A07a')
        self.assertIn(('input', 'rectangularPattern', 'X', 3, '70 mm', 1), log)

    def test_a10_appearance_override_on_a_component(self):
        log = self.feature_calls('A10a')
        self.assertIn(('occurrence_property', 'appearance', mock.NS(name='Paint - Enamel Glossy (Blue)')), log)

    def test_a01e_suppresses_the_component(self):
        row, log = self.run_designs('A01e')['A01e']
        self.assertEqual(row['status'], 'ok', row)
        self.assertIn(('suppress', 1, True), log)
        self.assertIn({'suppressed': True}, row['observations'])

    def test_a02_a03_mate_and_flush_are_planar_joints(self):
        for did, flipped, offset in (('A02a', True, '0 mm'), ('A02b', True, '5 mm'),
                                     ('A03a', False, '0 mm'), ('A03b', False, '5 mm')):
            row, log = self.run_designs(did)[did]
            self.assertEqual(row['status'], 'ok', (did, row))
            self.assertIn(('joint_planar', 2), log, did)
            self.assertIn(('input_property', 'isFlipped', flipped), log, did)
            self.assertIn(('input_property', 'offset', offset), log, did)
            self.assertEqual(row['observations'][-1]['joint']['type'], '5', did)

    def test_a05_insert_is_a_revolute_joint_with_the_offset_counted_away(self):
        for did, offset in (('A05a', '0 mm'), ('A05b', '-2 mm')):
            row, log = self.run_designs(did)[did]
            self.assertEqual(row['status'], 'ok', (did, row))
            self.assertIn(('joint_revolute', 2), log, did)
            self.assertIn(('input_property', 'offset', offset), log, did)

    def test_a04_a06_a08_a09_are_not_scripted_with_the_exact_reason(self):
        for did, word in (('A04a', 'angle'), ('A04b', 'angle'), ('A06a', 'tangent'), ('A06b', 'tangent'),
                          ('A08a', 'restricted'), ('A08b', 'restricted'), ('A09a', 'restricted'), ('A09b', 'restricted')):
            row, _ = self.run_designs(did)[did]
            self.assertEqual(row['status'], 'not_scripted', did)
            self.assertIn(word, row['error'], did)

    # S: sheet metal. The numbers in the calls are the ones measured on Fusion 2706.1.17 (mini 512).
    def sheet_calls(self, did):
        return self.feature_calls(did)

    def test_s01_base_flange_makes_a_rule_and_the_flange(self):
        log = self.sheet_calls('S01a')
        self.assertIn(('rule_copy', 'Fixture rule'), log)
        self.assertIn(('flange', 'base'), log)
        self.assertIn(('rule_property', 'twoBendReliefShape', 0), log)   # corner relief round

    def test_s02_edge_flange_options(self):
        a = self.sheet_calls('S02a')
        self.assertIn(('flange_property', 'heightDatumType', 1), a)       # outer faces
        self.assertIn(('flange_property', 'bendPositionType', 2), a)      # inside: the bend stays inside the plate edge
        self.assertIn(('flange_property', 'angle', '90 deg'), a)
        self.assertIn(('flange_property', 'angle', '60 deg'), self.sheet_calls('S02c'))
        self.assertIn(('flange_property', 'heightDatumType', 0), self.sheet_calls('S02d'))
        self.assertIn(('flange_property', 'bendPositionType', 1), self.sheet_calls('S02e'))
        self.assertIn(('two_offsets', '-20 mm', '-30.0 mm'), self.sheet_calls('S02f'))
        self.assertIn(('two_offsets', '-10 mm', '-30 mm'), self.sheet_calls('S02g'))
        self.assertTrue(any(c[0] == 'bend_relief_override' and c[1] == 0 for c in self.sheet_calls('S02h')))

    def test_s02i_bend_transition_has_no_call(self):
        row, _ = self.run_designs('S02i')['S02i']
        self.assertEqual(row['status'], 'not_scripted')
        self.assertIn('bend-transition', row['error'])

    def test_s03_corner_relief_of_two_flanges(self):
        self.assertIn(('corner_override', 0, '4 mm', 2), self.sheet_calls('S03a'))
        self.assertIn(('corner_override', 1, '4 mm', 2), self.sheet_calls('S03b'))
        self.assertIn(('corner_override', 2, '4 mm', 2), self.sheet_calls('S03c'))
        self.assertIn(('corner_override', 0, '5 mm', 2), self.sheet_calls('S03d'))

    def test_s03f_is_not_scripted_because_fusion_makes_it_identical_to_s03a(self):
        row, _ = self.run_designs('S03f')['S03f']
        self.assertEqual(row['status'], 'not_scripted')
        self.assertIn('identical', row['error'])

    def test_s04_hems(self):
        self.assertIn(('hem_open', '8 mm', '1 mm', False), self.sheet_calls('S04a'))
        self.assertIn(('hem_open', '8 mm', '1.5 mm', False), self.sheet_calls('S04b'))
        self.assertIn(('hem_double', '2 mm', '8 mm', '0 mm', False), self.sheet_calls('S04c'))
        self.assertIn(('hem_teardrop', '2 mm', '8 mm', '1 mm', False), self.sheet_calls('S04d'))
        self.assertIn(('hem_rolled', '2 mm', '180 deg', False), self.sheet_calls('S04e'))
        self.assertIn(('hem_open', '8 mm', '1 mm', True), self.sheet_calls('S04f'))
        self.assertIn(('hem_open', '12 mm', '1 mm', False), self.sheet_calls('S04g'))

    def test_s05_s13_flat_pattern_and_holes(self):
        self.assertIn(('flat_pattern',), self.sheet_calls('S05a'))
        self.assertIn(('simple_hole', '6 mm'), self.sheet_calls('S13a'))
        self.assertIn(('flat_pattern',), self.sheet_calls('S13d'))

    def test_s06_s07_relief_and_corner_round(self):
        self.assertTrue(any(c[0] == 'bend_relief_override' and c[1] == 2 and c[2] == '3 mm' for c in self.sheet_calls('S06a')))
        self.assertTrue(any(c[0] == 'bend_relief_override' and c[1] == 0 and c[2] == '3 mm' for c in self.sheet_calls('S06b')))
        self.assertIn(('constant_fillet', 1, '3 mm', True), self.sheet_calls('S07a'))
        self.assertIn(('constant_fillet', 1, '5 mm', True), self.sheet_calls('S07b'))
        self.assertIn(('constant_fillet', 4, '3 mm', True), self.sheet_calls('S07c'))

    def test_f_sheet_metal_fusion_only_recipes(self):
        self.assertIn(('flange', 'contour'), self.sheet_calls('F39a'))
        self.assertEqual(sum(c == ('flange', 'edge') for c in self.sheet_calls('F38a')), 2)
        self.assertIn(('flange_property', 'angle', '120 deg'), self.sheet_calls('F38b'))
        self.assertIn(('hem_open', '8 mm', '1 mm', False), self.sheet_calls('F40a'))
        self.assertIn(('export', 'dxf', 'F41a.dxf'), self.sheet_calls('F41a'))
        self.assertIn(('rule_property', 'kFactor', 0.3), self.sheet_calls('F07c'))
        self.assertIn(('rule_property', 'reliefShape', 0), self.sheet_calls('F08e'))   # square: the straight relief
        self.assertIn(('rule_property', 'reliefShape', 1), self.sheet_calls('F08f'))   # tear

    def test_f28c_hides_one_body_of_a_component(self):
        row, _ = self.run_designs('F28c')['F28c']
        self.assertEqual(row['status'], 'ok', row)
        self.assertIn({'body_visible': False}, row['observations'])

    def test_the_rest_of_the_s_family_says_it_is_not_mapped(self):
        for did in ('S08a', 'S11a', 'S15b'):
            row, _ = self.run_designs(did)[did]
            self.assertEqual(row['status'], 'not_scripted', did)
            self.assertIn('Not mapped yet', row['error'], did)

    def test_d04_part_is_scripted_and_d05_drawing_is_not(self):
        self.assertIn(('simple_hole', '6 mm'), self.feature_calls('D04a'))
        row, _ = self.run_designs('D05a')['D05a']
        self.assertEqual(row['status'], 'not_scripted')
        self.assertIn('drawing', row['error'])


if __name__ == '__main__':
    unittest.main()
