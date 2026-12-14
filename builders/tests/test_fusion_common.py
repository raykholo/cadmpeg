"""The Fusion builder makes the common recipes (P, S, A, X, E, D) too, chosen by its own capability table."""
import importlib.util
import json
import math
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

    def test_f49_split_targets_earlier_block_before_upper_half_chamfer(self):
        api, app, design, log = mock.make_api()
        scope = {'__name__': 'f49_test'}
        exec(compile(self.source, 'FixtureBuilder.py', 'exec'), scope)
        recipe = next(r for r in scope['RECIPES'] if r['id'] == 'F49a')
        splits = design.rootComponent.features.splitBodyFeatures
        create_input = splits.createInput
        targets = []
        def capture_target(body, tool, extend):
            self.assertEqual(len(design.rootComponent.bRepBodies), 1)
            targets.append((body.preciseBoundingBox.minPoint.z * 10,
                            body.preciseBoundingBox.maxPoint.z * 10))
            return create_input(body, tool, extend)
        splits.createInput = capture_target
        result = scope['build'](design, scope['translate'](recipe['ops']), api)
        self.assertEqual(targets, [(0, 10)])
        kinds = [r['type'] for r in result['features']]
        self.assertEqual(kinds, ['Sketch', 'Extrude', 'Split', 'Chamfer'])
        self.assertLess(log.index(('split', 'splitBody')),
                        log.index(('equal_chamfer', 1, '1 mm', True)))
        bodies = list(design.rootComponent.bRepBodies)
        self.assertEqual(len(bodies), 2)
        bounds = sorted((b.preciseBoundingBox.minPoint.z * 10,
                         b.preciseBoundingBox.maxPoint.z * 10) for b in bodies)
        self.assertEqual(bounds, [(0, 5), (5, 10)])
        # The top edge can belong only to the upper half, even when body order changes.
        design.rootComponent.bRepBodies.reverse()
        edge = result['selectors']['edge_at']({'edge': {'through': [0, 15, 10], 'dir': 'X'}})
        self.assertEqual(edge.startVertex.geometry.z * 10, 10)
        # The answer lives in the spec (the generated recipe carries only its ops).
        expect = next(r for r in SPEC['recipes'] if r['id'] == 'F49')['expect']['a']
        self.assertEqual(expect['volume'], 20 * 30 * 10 - 20 * 1 * 1 / 2)
        self.assertEqual(expect['faces'], 6 + 7)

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

    def test_p18_patterns_cut_after_second_new_body(self):
        self.feature_calls('P18a')
        row = next(r for r in emitter._rows(SPEC) if r['id'] == 'P18a')
        self.assertEqual([op['op'] for op in row['ops'] if op['type'] == 'extrude'],
                         ['new', 'new', 'cut'])
        self.assertEqual(row['ops'][-1]['feature'], row['ops'][-2]['name'])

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

    def test_p20_cut_participants(self):
        for twin, count in [('a', 2), ('b', 1)]:
            log = self.feature_calls('P20' + twin)
            scopes = [c[2] for c in log if c[:2] == ('input_property', 'participantBodies')]
            self.assertEqual(len(scopes), 1)
            self.assertEqual(len(scopes[0]), count)
            if twin == 'b':
                self.assertGreater(scopes[0][0].boundingBox.minPoint.x, 0)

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

    def test_p33_two_face_splits(self):
        log = self.feature_calls("P33a")
        self.assertEqual(log.count(("split", "splitFace")), 2)
        self.assertNotIn(("split", "splitBody"), log)

    def test_f42_split_precedes_face_supported_pocket(self):
        log = self.feature_calls('F42a')
        split = log.index(('split', 'splitFace'))
        self.assertTrue(any(c[0] == 'sketch' for c in log[split+1:]))
        self.assertTrue(any(c[:2] == ('feature', 'extrude') for c in log[split+1:]))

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
        # The mock occurrence has isGroundToParent like the real one (measured: isGrounded raises inside a subassembly).
        self.assertEqual([c for c in log if c[:2] == ('occurrence_property', 'isGroundToParent')],
                         [('occurrence_property', 'isGroundToParent', True), ('occurrence_property', 'isGroundToParent', False)])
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

    def test_explicit_fusion_sheet_datums_and_rules(self):
        for did, datum in (('F53a', 1), ('F53b', 0), ('F53c', 2), ('F54a', 1), ('F54c', 1)):
            row, log = self.run_designs(did)[did]
            self.assertEqual(row['status'], 'ok', row)
            self.assertIn(('flange_property', 'heightDatumType', datum), log)
        for did in ('F52a', 'F59a', 'F59b', 'F58b'):
            row, log = self.run_designs(did)[did]
            self.assertEqual(row['status'], 'ok', row)
            self.assertIn(('flange', 'base'), log)
        for did in 'F52b F54b F56a F56b F56c F60a F60b F60c F61a F63d F63e F64d F64e'.split():
            row, log = self.run_designs(did)[did]
            self.assertEqual(row['status'], 'ok', row)
            self.assertTrue(log)
        self.assertIn(('unfold', True), self.sheet_calls('F56a'))
        self.assertIn(('refold', 'Unfold'), self.sheet_calls('F56b'))
        self.assertIn(('hem_flat', '8 mm', False), self.sheet_calls('F61a'))
        self.assertIn(('flange_property', 'bendPositionType', 4), self.sheet_calls('F54b'))
        for did, side in [('F63d', 0), ('F63e', 2), ('F64d', 0), ('F64e', 2)]:
            self.assertIn(('thin_extrude', side, '2 mm'), self.sheet_calls(did))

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

    def test_s08_contour_flange_shared_settings(self):
        for did, width in (('S08a', 40), ('S08b', 50)):
            log = self.sheet_calls(did)
            self.assertIn(('flange', 'contour'), log)
            scope = {}
            exec(self.source, scope)
            row = next(r for r in scope['RECIPES'] if r['id'] == did)
            feature = scope['translate'](row['ops'])['features'][-1]
            self.assertEqual(feature['width'], width)
            self.assertEqual(feature['rule']['gap'], 0.5)
            self.assertEqual(feature['rule']['corner_relief'], 'round')
            self.assertEqual(feature['rule']['corner_relief_size'], 4)

    def test_s14_mirrors_the_named_flange(self):
        self.assertIn(('mirror', 1), self.sheet_calls('S14a'))

    def test_s15b_cuts_after_corner_round(self):
        log = self.sheet_calls('S15b')
        self.assertTrue(any(c[:2] == ('input', 'extrude') for c in log))
        scope = {}
        exec(self.source, scope)
        row = next(r for r in scope['RECIPES'] if r['id'] == 'S15b')
        feature = scope['translate'](row['ops'])['features'][-1]
        self.assertEqual(feature, dict(type='Extrude', profile='last', extent='through_all',
                                       direction='-', op='cut'))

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

    def test_shared_contour_flange_preserves_width_and_rule(self):
        for did, width in (('S08a', 40), ('S08b', 50)):
            log = self.sheet_calls(did)
            self.assertIn(('flange', 'contour'), log)
            features = self.translated(did)
            contour = next(f for f in features if f['type'] == 'SheetContour')
            self.assertEqual(contour['width'], width)
            self.assertEqual(contour['rule'], dict(thickness=2, bend_radius=1, k_factor=0.44,
                                                  gap=0.5, corner_relief='round', corner_relief_size=4))

    def translated(self, did):
        scope = {'__name__': 'translation_test'}
        exec(compile(self.source, 'FixtureBuilder.py', 'exec'), scope)
        row = next(r for r in scope['RECIPES'] if r['id'] == did)
        return scope['translate'](row['ops'])['features']

    def test_sheet_flange_mirror_retains_feature_and_world_plane(self):
        features = self.translated('S14a')
        self.assertTrue(any(f['type'] == 'SheetFlange' and f['name'] == 'flange' for f in features))
        self.assertIn(dict(type='Mirror', features=['flange'], plane=dict(base='XZ', offset=30)), features)
        self.assertIn(('mirror', 1), self.sheet_calls('S14a'))

    def test_sheet_cut_follows_the_two_corner_rounds(self):
        features = self.translated('S15b')
        self.assertLess(next(i for i, f in enumerate(features) if f['type'] == 'SheetCornerRound'),
                        next(i for i, f in enumerate(features) if f['type'] == 'Extrude'))
        self.assertEqual(features[-1], dict(type='Extrude', profile='last', extent='through_all',
                                          direction='-', op='cut'))
        self.sheet_calls('S15b')

    def test_remaining_sheet_recipes_have_specific_documentation_blockers(self):
        for did, member in (('S09a', 'createContourFlangeInput'), ('S09b', 'edge extents'),
                            ('S10a', 'two edges'), ('S11a', 'Unfold'), ('S11b', 'Refold'),
                            ('S12a', 'cut')):
            row, log = self.run_designs(did)[did]
            self.assertEqual(row['status'], 'not_scripted', did)
            self.assertIn(member, row['error'], did)
            self.assertNotIn('Not mapped yet', row['error'])
            self.assertFalse(any(c[0] == 'flange' for c in log))

    def test_d04_part_is_scripted_and_d05_drawing_is_not(self):
        self.assertIn(('simple_hole', '6 mm'), self.feature_calls('D04a'))
        row, _ = self.run_designs('D05a')['D05a']
        self.assertEqual(row['status'], 'not_scripted')
        self.assertIn('drawing', row['error'])

    # A11 to A26 (assembly v2): placements, subassemblies, joints, mirror, patterns, suppression; the skips.
    ASM_SKIPS = {'A19c': 'cone limit', 'A23a': 'cloud DataFile', 'A23b': 'cloud DataFile', 'A23c': 'cloud DataFile',
                 'A24a': 'flexible', 'A24b': 'flexible', 'A26a': 'configurations are refused',
                 'A26b': 'configurations are refused', 'A27a': '.f3z export path'}  # A27a needs an archive path the emitter lacks.
    PART_SIZES = {'P01a': (20, 30, 10), 'P04a': (20, 30, 10), 'P04a-mirrored': (20, 30, 10), 'P16a': (5, 5, 20),
                  'P02a': (60, 60, 40)}

    def run_asm(self, did, rows=None):
        """Run one design on the mock; return (row, design, log). `rows` replaces the builder's recipe list."""
        api, app, design, log = mock.make_api()
        with tempfile.TemporaryDirectory(dir=os.environ['TMPDIR']) as folder:
            scope = {'__name__': 'common_test', 'adsk': api, 'app': app, 'FIXTURE_OUTPUT': folder, 'RECIPE_FILTER': [did]}
            exec(compile(self.source, 'FixtureBuilder.py', 'exec'), scope)
            if rows is not None:
                scope['RECIPES'] = rows
            return scope['main'](app, api)[0], design, log

    @staticmethod
    def leaves(component, rotation, shift, found):
        """Every placed part of the design in the top frame: (R, t mm, local size mm, world box mm); t is carried in cm."""
        for occurrence in component.occurrences:
            if occurrence.timelineObject.isSuppressed:
                continue
            r = mock.mul(rotation, mock.rotation_of(occurrence.transform2))
            t = [a+b for a, b in zip(mock.apply(rotation, [occurrence.transform2.cells[i][3] for i in range(3)]), shift)]
            if occurrence.component.occurrences:
                CommonTests.leaves(occurrence.component, r, t, found)
            elif len(occurrence.component.bRepBodies):
                boxes = [b.preciseBoundingBox for b in occurrence.component.bRepBodies]
                low = [min(getattr(b.minPoint, k) for b in boxes)*10 for k in 'xyz']
                high = [max(getattr(b.maxPoint, k) for b in boxes)*10 for k in 'xyz']
                size = tuple(round(h-l, 3) for h, l in zip(high, low))
                corners = [mock.apply(r, [x, y, z]) for x in (low[0], high[0]) for y in (low[1], high[1]) for z in (low[2], high[2])]
                world = ([min(c[i] for c in corners)+t[i]*10 for i in range(3)], [max(c[i] for c in corners)+t[i]*10 for i in range(3)])
                found.append((r, [v*10 for v in t], size, world))

    def asm_expectations(self):
        path = ROOT / 'expect.json'
        return json.loads(path.read_text())['assemblies']

    def test_asm_v2_table_decisions_and_skip_reasons(self):
        rows = {r['id']: r for r in emitter._rows(SPEC) if r['id'][:1] == 'A' and int(r['id'][1:3]) >= 11}
        self.assertEqual(len(rows), 46)  # A27a/b add the nested recipe and Pin helper.
        for did, row in rows.items():
            if did in self.ASM_SKIPS:
                self.assertFalse(row['scripted'], did)
                self.assertIn(self.ASM_SKIPS[did], row['why_not'], did)
                self.assertEqual(row['ops'], [], did)
            else:
                self.assertTrue(row['scripted'], did)
        self.assertIn('pitch Z, yaw X', rows['A19c']['why_not'])
        self.assertIn('editable-file', rows['A23a']['why_not'])
        self.assertIn('createConfiguredDesign', rows['A26a']['why_not'])

    def test_asm_v2_scripted_designs_run_and_skips_say_why(self):
        for did, phrase in self.ASM_SKIPS.items():
            row, _, _ = self.run_asm(did)
            self.assertEqual(row['status'], 'not_scripted', did)
            self.assertIn(phrase, row['error'], did)
        for did in self.asm_expectations():
            if did in self.ASM_SKIPS:
                continue
            row, _, log = self.run_asm(did)
            self.assertEqual(row['status'], 'ok', (did, row['error']))
            self.assertFalse([c for c in log if c[:2] == ('occurrence_property', 'isGrounded')], did)

    def test_asm_v2_placements_match_the_expected_numbers(self):
        checked = 0
        for did, want in self.asm_expectations().items():
            if did in self.ASM_SKIPS:
                continue
            row, design, _ = self.run_asm(did)
            self.assertEqual(row['status'], 'ok', (did, row['error']))
            found = []
            self.leaves(design.rootComponent, [[1, 0, 0], [0, 1, 0], [0, 0, 1]], [0, 0, 0], found)
            self.assertEqual(len(found), want['solids'], did)
            tilted = did in ('A19b', 'A19c')
            if not tilted:   # the mock keeps boxes, so a tilted pin's box is not its exact extent
                low = [min(f[3][0][i] for f in found) for i in range(3)]
                high = [max(f[3][1][i] for f in found) for i in range(3)]
                for got, expect in zip(low+high, want['bbox'][0]+want['bbox'][1]):
                    self.assertAlmostEqual(got, expect, delta=.01, msg=did)
            if did in ('A20a', 'A20b'):
                continue   # scored on the box and the probe points only (a rotated copy or a new mirrored part are both fine)
            left = list(found)
            for instance in want['instances']:
                if instance.get('suppressed'):
                    continue   # listed, but left out of the solids and the box
                size = self.PART_SIZES[instance['part']]
                options = [f for f in left if f[2] == size and all(abs(a-b) < .01 for a, b in zip(f[1], instance['t']))]
                if instance.get('R_scored', True):
                    options = [f for f in options if all(abs(f[0][i][j]-instance['R'][i][j]) < 1e-4 for i in range(3) for j in range(3))]
                self.assertTrue(options, '%s: nothing placed like %s' % (did, instance['path']))
                left.remove(options[0])
                checked += 1
        self.assertGreater(checked, 90)

    def test_asm_v2_a11_is_one_part_twice_and_every_instance_says_its_grounding(self):
        row, design, log = self.run_asm('A11a')
        self.assertEqual(row['status'], 'ok')
        kinds = [c[0] for c in log if c[0] in ('component', 'component_instance')]
        self.assertEqual(kinds, ['component', 'component_instance'])
        first, second = design.rootComponent.occurrences
        self.assertIs(first.component, second.component)
        grounds = [c for c in log if c[:2] == ('occurrence_property', 'isGroundToParent')]
        self.assertEqual([c[2] for c in grounds], [True, False])

    def test_asm_v2_nested_subassemblies_ground_every_level(self):
        row, design, log = self.run_asm('A13a')
        self.assertEqual(row['status'], 'ok', row['error'])
        mid = design.rootComponent.occurrences[0]
        self.assertTrue(mid.isGroundToParent)
        ring, pair = mid.component.occurrences
        self.assertTrue(ring.isGroundToParent and pair.isGroundToParent)
        self.assertTrue(all(o.isGroundToParent for o in pair.component.occurrences))
        self.assertEqual(len(pair.component.occurrences), 2)

    def test_asm_v2_joint_calls_and_read_back(self):
        d = mock.ENUMS['JointDirections']
        expect = {'A14a': [('joint_rigid',)], 'A15a': [('joint_revolute', d['ZAxisJointDirection'])],
                  'A16a': [('joint_slider', d['XAxisJointDirection'])],
                  'A17b': [('joint_cylindrical', d['ZAxisJointDirection'])],
                  'A18b': [('joint_planar', d['ZAxisJointDirection'])],
                  'A19b': [('joint_ball', d['ZAxisJointDirection'], d['XAxisJointDirection'])]}
        for did, calls in expect.items():
            row, _, log = self.run_asm(did)
            self.assertEqual(row['status'], 'ok', (did, row['error']))
            self.assertEqual([c for c in log if c[0].startswith('joint_')], calls, did)
        _, _, log = self.run_asm('A15c')
        self.assertIn(('rotation_limit', 'minimumValue', 0.0), log)
        self.assertIn(('rotation_limit', 'maximumValue', math.pi), log)
        self.assertIn(('motion', 'rotationValue', math.pi/2), log)
        _, _, log = self.run_asm('A18c')
        self.assertIn(('primary_limit', 'maximumValue', 2.0), log)
        self.assertIn(('secondary_limit', 'minimumValue', -2.0), log)
        self.assertIn(('motion', 'secondarySlideValue', -2.0), log)
        _, _, log = self.run_asm('A19b')
        self.assertIn(('motion', 'yawValue', math.radians(30)), log)

    def test_asm_v2_a14c_keeps_its_turn_through_the_rigid_joint_angle(self):
        _, _, log = self.run_asm('A14c')
        self.assertIn(('input_property', 'angle', '180 deg'), log)

    def test_asm_v2_a_value_fusion_rejects_silently_fails_the_recipe(self):
        row = next(r for r in emitter._rows(SPEC) if r['id'] == 'A15b')
        row = json.loads(json.dumps(row))
        motion = next(op['motion'] for op in row['ops'] if 'motion' in op)
        motion['pose']['angle_deg'] = 120   # the limit is 90: the real API keeps the old value and says nothing
        result, _, log = self.run_asm('A15b', [row])
        self.assertEqual(result['status'], 'failed')
        self.assertIn('kept rotationValue', result['error'])
        self.assertIn(('motion', 'rotationValue', math.radians(120)), log)
        # ... and a limit Fusion did not take is caught the same way
        row2 = json.loads(json.dumps(next(r for r in emitter._rows(SPEC) if r['id'] == 'A16a')))
        next(op['motion'] for op in row2['ops'] if 'motion' in op)['pose']['travel_mm'] = 30
        result, _, _ = self.run_asm('A16a', [row2])
        self.assertEqual(result['status'], 'failed')
        self.assertIn('kept slideValue', result['error'])

    def test_asm_v2_a_part_that_ends_up_elsewhere_fails_loudly(self):
        # If Fusion's solver leaves the moving part somewhere the recipe did not ask for, the read-back fails the recipe.
        original = mock.make_joint_motion

        def shifted(log, inp):
            motion = original(log, inp)
            inp.args[0].occurrence.transform2.cells[0][3] += 1   # 1 cm off
            return motion
        mock.make_joint_motion = shifted
        try:
            row, _, _ = self.run_asm('A14a')
        finally:
            mock.make_joint_motion = original
        self.assertEqual(row['status'], 'failed')
        self.assertIn('After the rigid joint block2 is at', row['error'])
        self.assertEqual(self.run_asm('A14a')[0]['status'], 'ok')

    def test_asm_v2_rigid_joint_that_keeps_the_placement_turn_is_retried_without_an_angle(self):
        # If Fusion does not turn the part back before applying the angle (world-aligned joint frames), the 180 degrees
        # would turn A14c's block2 a full circle; the builder deletes that joint and makes it again with no angle.
        original = mock.make_joint_motion

        def world_frames(log, inp):
            moving = inp.args[0].occurrence
            before = moving.transform2.copy()
            motion = original(log, inp)
            angle = float(str(inp.angle).split()[0])
            rotation = mock.mul(mock.rotation_of(before), mock.turn_about('Z', angle))
            moving.transform2 = mock.matrix_from(rotation, [moving.transform2.cells[i][3] for i in range(3)])
            return motion
        mock.make_joint_motion = world_frames
        try:
            row, design, log = self.run_asm('A14c')
        finally:
            mock.make_joint_motion = original
        self.assertEqual(row['status'], 'ok', row['error'])
        angles = [c[2] for c in log if c[:2] == ('input_property', 'angle')]
        self.assertEqual(angles, ['180 deg', '0 deg'])
        self.assertIn(('delete', 'joint'), log)
        self.assertEqual(row['observations'][-1]['motion']['angle'], 0)

    def test_asm_v2_mirror_pattern_and_suppression_calls(self):
        row, design, log = self.run_asm('A20a')
        self.assertEqual(row['status'], 'ok', row['error'])
        self.assertIn(('mirror', 1), log)
        mirrored = [o for o in design.rootComponent.occurrences if o.component.name == 'fillet_m']
        self.assertEqual(len(mirrored), 1)
        self.assertFalse(mirrored[0].isGroundToParent)
        self.assertEqual(row['observations'][-1]['mirror']['bbox'], [[30.0, -15.0, 0.0], [50.0, 15.0, 10.0]])
        row, design, log = self.run_asm('A20b')
        self.assertEqual(row['observations'][-1]['mirror']['bbox'], [[-10.0, 65.0, 0.0], [10.0, 95.0, 10.0]])
        # c is a new component built from the reflected recipe, placed unturned: its fillet edge is at x = -10
        row, design, log = self.run_asm('A20c')
        self.assertEqual(row['status'], 'ok', row['error'])
        self.assertNotIn(('mirror', 1), log)
        self.assertEqual([c[1] for c in log if c[0] == 'feature'].count('fillet'), 2)
        row, _, log = self.run_asm('A22a')
        self.assertIn(('circularPattern_options', ('quantity', '3'), ('totalAngle', '360 deg'), ('isSymmetric', False)), log)
        row, _, log = self.run_asm('A22b')
        self.assertIn(('circularPattern_options', ('quantity', '2'), ('totalAngle', '360 deg'), ('isSymmetric', False)), log)
        row, _, log = self.run_asm('A25d')
        self.assertIn({'constraint_suppressed': True}, row['observations'])
        row, design, log = self.run_asm('A25b')
        self.assertIn(('suppress', 1, True), log)

    def test_asm_v2_pattern_copies_are_not_grounded(self):
        # expect.json: the source pair's leaves are grounded, every pattern copy's are not (A21a-c, A22a-b).
        for did in ('A21a', 'A21b', 'A21c', 'A22a', 'A22b'):
            row, design, _ = self.run_asm(did)
            self.assertEqual(row['status'], 'ok', row['error'])
            occurrences = list(design.rootComponent.occurrences)
            source = [o for o in occurrences if o.name.endswith(':1')]
            copies = [o for o in occurrences if o.name.endswith(':2') or o.name.endswith(':3')]
            self.assertTrue(copies, did)
            self.assertTrue(all(o.isGroundToParent for o in source), did)
            self.assertFalse(any(o.isGroundToParent for o in copies), did)
            seen = [v for ob in row['observations'] for v in ob.get('pattern_copies_grounded', [])]
            self.assertEqual(seen, [False]*len(copies), did)

    def test_asm_v2_pattern_copies_that_stay_grounded_leave_a_note_not_a_failure(self):
        original = mock.Occurrence.__dict__.get('isGroundToParent')

        class Stuck:
            # Fusion keeps the copies grounded: setting False on a pattern copy (:2, :3) is refused or ignored.
            def __get__(self, obj, owner=None): return obj.__dict__.get('_grounded', True)
            def __set__(self, obj, value):
                if not value and obj.name.endswith((':2', ':3')):
                    raise RuntimeError('refused')
                obj.__dict__['_grounded'] = value
        mock.Occurrence.isGroundToParent = Stuck()
        try:
            row, _, _ = self.run_asm('A21a')
        finally:
            if original is None:
                del mock.Occurrence.isGroundToParent
            else:
                mock.Occurrence.isGroundToParent = original
        self.assertEqual(row['status'], 'ok', row['error'])
        notes = [ob['pattern_grounded_note'] for ob in row['observations'] if 'pattern_grounded_note' in ob]
        self.assertEqual(len(notes), 1)
        self.assertIn('keeps pattern copies grounded', notes[0])

    def test_asm_v2_mirror_ops_reflect_the_fillet_edge(self):
        rows = {r['id']: r for r in emitter._rows(SPEC)}
        op = next(o for o in rows['A20c']['ops'] if 'mirror' in o)
        fillet = next(o for o in op['mirror']['ops'] if o['type'] == 'fillet')
        self.assertEqual(fillet['edges'][0]['edge']['through'], [-10, 15, 5])
        self.assertIn('ops', op['mirror'])
        self.assertNotIn('ops', next(o for o in rows['A20a']['ops'] if 'mirror' in o)['mirror'])

    def test_asm_v2_rejected_inputs_are_refused_before_a_document_opens(self):
        scope = {'__name__': 'common_test'}
        exec(compile(self.source, 'FixtureBuilder.py', 'exec'), scope)
        rows = {r['id']: r for r in emitter._rows(SPEC)}
        for did, change, phrase in (
                ('A19b', lambda m: m['limits'].update(cone_half_angle_deg=45), 'cone limit'),
                ('A19b', lambda m: m['pose'].update(tilt_axis='Y'), 'about Y'),
                ('A15a', lambda m: m['limits'].update(travel_mm=[0, 1]), 'no limit travel_mm'),
                ('A15a', lambda m: m.update(kind='gear'), 'joint motion needs')):
            ops = json.loads(json.dumps(rows[did]['ops']))
            change(next(op['motion'] for op in ops if 'motion' in op))
            with self.assertRaises(scope['NotScripted'], msg=did) as caught:
                scope['translate'](ops)
            self.assertIn(phrase, str(caught.exception))


if __name__ == '__main__':
    unittest.main()
