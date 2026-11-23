"""Round 11: W01 (helix and spiral), the field failures of SolidWorks 2026 on builder 2026.11.22.8 (run r108).

Field evidence: a, c, d, e, g: the plane normal to the helix was built (vertex picked by coordinates at the curve start) with the right
normal, but passed through the curve END (0, 20, 10): the start in the sketch was (0, -0.01994, -0.001587) m. b: the plane was right, but the
sweep followed half a turn of four (volume 98.37 mm3 of 792.06, bbox min Y -3.51). f: the spiral sweep came out 1285 mm3 of 1580 (about half a
turn short). h: all four InsertVariablePitchHelix sequences created no feature. The mock reproduces the vertex pick (vertex_by_coordinates_
picks_far_end); the old route is the builder with the curve end unknown (curve_end patched to fail).
"""
from unittest.mock import patch

from builders.tests.test_solidworks_round10_helix import Round10Base
from builders.tests.test_solidworks_vba_lint import bare_references
from builders.tests.test_solidworks_api import validate_vba_dispatch

from builders.tests.test_solidworks_round10_helix import PLANE_NAMES  # round 13 changed the list
VARIABLE_NAMES = ['segments-only-height-pitch', 'first-pitch-before-insert', 'height-revolution-rebuild']  # round 13
FAR_END = dict(helix_starts_at_6_oclock=True, vertex_by_coordinates_picks_far_end=True)


class PlaneThroughTheCurveEnd(Round10Base):
    def old_route(self):
        def fail(builder, feature):
            raise RuntimeError('old route: the curve end is not read')
        return patch.object(self.scope['Builder'], 'curve_end', fail)

    def test_the_old_route_refuses_a_plane_through_the_curve_end(self):
        for design_id in ('W01a', 'W01c', 'W01d', 'W01e', 'W01g'):
            with self.subTest(design=design_id), self.old_route():
                row, app, entries = self.build_one(design_id, **FAR_END)
                probes = {p['name']: p for p in row['probes']}
                self.assertFalse(probes['curve-start-vertex']['ok'])
                self.assertIn('the profile plane does not contain the helix start', probes['curve-start-vertex']['error'])

    def test_the_coordinate_pick_now_builds_with_the_circle_at_the_end(self):
        row, app, entries = self.build_one('W01a', **FAR_END)
        probes = {p['name']: p for p in row['probes']}
        self.assertTrue(probes['curve-start-vertex']['ok'], probes['curve-start-vertex'])
        text = ' '.join(self.log(entries, 'profile plane'))
        self.assertIn('helix END in the sketch', text)
        self.assertIn('the plane passes through the curve END', text)

    def test_every_candidate_builds_for_every_plane_variant(self):
        for design_id in ['W01' + v for v in 'abcdefg']:
            with self.subTest(design=design_id):
                row, app, entries = self.build_one(design_id, **FAR_END)
                self.assertEqual(row['status'], 'ok', row.get('error'))
                self.assertEqual([p['name'] for p in row['probes']], PLANE_NAMES)
                self.assertEqual(row['probe_kept'], PLANE_NAMES[0])
                failed = [(p['name'], p['error']) for p in row['probes'] if not p['ok']]
                # origin-on-curve cannot build the spiral or the taper: no plane (field)
                self.assertTrue(all(n == 'origin-on-curve' for n, _ in failed), failed)

    def test_the_start_vertex_is_selected_by_object_not_by_coordinates(self):
        row, app, entries = self.build_one('W01a', **FAR_END)
        self.assertEqual(self.log(entries, 'plane')[0], 'edge-start-vertex: start vertex of the curve edge selected by object')
        self.assertIn(('GetStartVertex',), [c for c in app.calls if c[0] == 'GetStartVertex'])
        self.assertIn(('Select4', 'Vertex', True, 1), app.calls)
        self.assertEqual(self.log(entries, 'plane')[7], 'curve-start-vertex: start point selected as VERTEX')  # round 13 order
        self.assertEqual(self.log(entries, 'plane')[8], 'edge-end-vertex: end vertex of the curve edge selected by object')

    def test_the_reverse_helix_builds_through_the_start_without_the_fallback(self):
        row, app, entries = self.build_one('W01b', helix_starts_at_6_oclock=True)
        self.assertEqual(row['status'], 'ok', row.get('error'))
        self.assertIn('the plane passes through the curve END', ' '.join(self.log(entries, 'profile plane')))  # edge-end-vertex candidate
        first = self.log(entries, 'profile plane')[0]
        self.assertIn('= 0, 0, 0;', first.replace('-0', '0'))


class SweepPath(Round10Base):
    def test_the_path_is_selected_as_the_feature_by_name_or_as_every_edge_segment(self):
        row, app, entries = self.build_one('W01b', helix_starts_at_6_oclock=True)
        self.assertEqual(self.log(entries, 'sweep path'), ['1 edge segment(s) of the helix selected', 'the helix selected by name'])
        paths = [c for c in app.calls if c[0] == 'SelectByID2' and c[2] == 'REFERENCECURVES' and c[7] == 4]
        self.assertEqual(len(paths), 1)
        self.assertIn(('Select4', 'Edge', True, 4), app.calls)
        # round 13: the featuredata and circular-profile candidates make the sweep by another call
        self.assertEqual(len([c for c in app.calls if c[0] == 'InsertProtrusionSwept3']), len(PLANE_NAMES) - 2)

    def test_a_truncated_sweep_is_caught_by_the_volume_and_the_next_path_mode_is_kept(self):
        # Field (W01b): the sweep followed half a turn of four, 98 mm3 of 792; the mock adds a volume offset to the first candidate only.
        row, app, entries = self.build_one('W01b', helix_starts_at_6_oclock=True, candidate_volume_extra={PLANE_NAMES[0]: -694.0})
        probes = {p['name']: p for p in row['probes']}
        self.assertFalse(probes[PLANE_NAMES[0]]['ok'])
        self.assertIn('volume', probes[PLANE_NAMES[0]]['error'])
        self.assertTrue(probes[PLANE_NAMES[1]]['ok'])
        self.assertEqual(row['probe_kept'], PLANE_NAMES[1])


class VariablePitchWithoutModifyDefinition(Round10Base):
    def test_only_the_insert_variable_pitch_helix_sequences_are_probed(self):
        row, app, entries = self.build_one('W01h', variable_helix_needs_defined=2)
        self.assertEqual([(p['name'], p['ok']) for p in row['probes']], [(VARIABLE_NAMES[0], True), (VARIABLE_NAMES[1], True), (VARIABLE_NAMES[2], False)])
        self.assertEqual(row['probe_kept'], VARIABLE_NAMES[0])
        self.assertEqual([c for c in app.calls if c[0] in ('ModifyDefinition', 'VariablePitch', 'SetRegionParameterAtIndex')], [])


class VbaFront(Round10Base):
    def test_the_macro_mirrors_the_candidates_and_passes_the_lints(self):
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        for name in ('edge-start-vertex', 'edge-end-vertex', 'path-by-name', 'path-segments'):
            self.assertIn('"' + name, macro)
        for name in ('modify-definition-revolution', 'modify-definition-height', 'ModifiedHelix'):
            self.assertNotIn(name, macro)
        for call in ('SelectEdgeVertex(curveFeature', 'SelectSweepPath curveFeature', 'profile-plane-through-curve-end'):
            self.assertIn(call, macro)
        validate_vba_dispatch(macro)
        self.assertEqual(bare_references(macro), [])
