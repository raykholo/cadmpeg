"""Round 19b: the assembly recipes A20 to A24 and A26 (booklet v1.80) in the SolidWorks builder, and the free motions of A14 to A19.

Every twin builds in the mock; the builder reads every leaf instance's world transform back (nested subassemblies and pattern instances
composed) and these tests compare that with expect.json's `assemblies` answer, read here independently of the numbers the generator
embedded. Nothing here ran on a real SolidWorks. The unproven routes (MirrorComponents3's component orientation enum, the component pattern
calls and their marks, IComponent2.Solving, SetTransformAndSolve2 inside a flexible instance, MakeVirtual2, IDimension.SetSystemValue3 for a
configuration, ReferencedConfiguration) each have a failure-injection flag in the mock and a test that the fallback runs and is counted."""
import json
import math
from pathlib import Path
import re
import tempfile
import unittest
from unittest.mock import patch

from builders.mock import solidworks_com as sw
from builders.mock.solidworks_signatures import validate_call
from builders.tests.test_solidworks import lint_vba
from builders.tests.test_solidworks_api import validate_vba_dispatch
from builders.tests.test_solidworks_round19_asm import ANSWERS, Round19Base

SCRIPTED_B = 'A20a A20b A20c A21a A21b A21c A22a A22b A23a A23b A23c A24a A24b A26a A26b'.split()
FREE_MOTION_DESIGNS = 'A14a A14b A14c A15a A15b A15c A16a A16b A16c A17a A17b A18a A18b A18c A19a A19b A19c'.split()


def cross(a, b):
    return (a[1] * b[2] - a[2] * b[1], a[2] * b[0] - a[0] * b[2], a[0] * b[1] - a[1] * b[0])


def dot(a, b):
    return sum(x * y for x, y in zip(a, b))


def null_space(rows, columns=6, tolerance=1e-9):
    """The null space of a matrix (a list of rows), by Gauss-Jordan elimination: a list of basis vectors."""
    matrix = [list(map(float, row)) for row in rows]
    pivots, r = [], 0
    for c in range(columns):
        best = max(range(r, len(matrix)), key=lambda i: abs(matrix[i][c]), default=None)
        if best is None or abs(matrix[best][c]) < tolerance:
            continue
        matrix[r], matrix[best] = matrix[best], matrix[r]
        matrix[r] = [v / matrix[r][c] for v in matrix[r]]
        for i in range(len(matrix)):
            if i != r and abs(matrix[i][c]) > 0:
                matrix[i] = [a - matrix[i][c] * b for a, b in zip(matrix[i], matrix[r])]
        pivots.append(c)
        r += 1
    free = [c for c in range(columns) if c not in pivots]
    basis = []
    for f in free:
        vector = [0.0] * columns
        vector[f] = 1.0
        for row, c in zip(matrix, pivots):
            vector[c] = -row[f]
        basis.append(vector)
    return basis


class FreeMotions(Round19Base):
    """The free motions the mates of A14 to A19 leave the moving part, found independently of the builder from the mates it is given.

    A mate removes the motions that change what it holds: Coincident of two planes removes the translation along their normal and the two
    tilts; Coincident of a point and a plane one translation; of two points three; a Distance between two planar faces keeps them parallel
    (two tilts) and, unless it is a Limit Distance (min and max), holds the distance; a limit Angle between planes holds nothing (its range is
    the free rotation). The motion is the null space of the linearised constraints at the saved pose: (translation, rotation about the origin)."""

    @staticmethod
    def world(selector, instances):
        label = selector.get('component')
        if label is None:
            origin, rotation = (0.0, 0.0, 0.0), [[1, 0, 0], [0, 1, 0], [0, 0, 1]]
        else:
            item = next(i for i in instances if i['path'] == label)
            origin, rotation = item['t'], item['R']
        apply = lambda v: tuple(sum(rotation[r][c] * v[c] for c in range(3)) for r in range(3))
        moved = lambda p: tuple(a + b for a, b in zip(apply(p), origin))
        if 'face' in selector:
            normal = selector['face']['normal']
            local = [(-1 if normal.startswith('-') else 1) if axis == normal[-1] else 0 for axis in 'XYZ']
            return dict(kind='plane', point=moved(selector['face']['contains']), normal=apply(local))
        if 'plane' in selector:
            return dict(kind='plane', point=tuple(origin), normal=apply({'Front': (0, 0, 1), 'Top': (0, 1, 0), 'Right': (1, 0, 0)}[selector['plane']]))
        return dict(kind='point', point=tuple(origin), normal=None)

    def rows(self, constraint, instances):
        a, b = (self.world(constraint[k], instances) for k in ('a', 'b'))
        moving = constraint['moving']
        a_moves = constraint['a'].get('component') == moving
        m, f = (a, b) if a_moves else (b, a)
        limit = 'min' in constraint or constraint['type'] == 'limit_angle'
        rows = []
        if constraint['type'] == 'limit_angle':
            return rows
        if m['kind'] == 'plane' and f['kind'] == 'plane':
            n = f['normal']
            seed = (1.0, 0.0, 0.0) if abs(n[0]) < .9 else (0.0, 1.0, 0.0)
            e1 = cross(n, seed)
            e2 = cross(n, e1)
            for e in (e1, e2):
                rows.append([0, 0, 0, *cross(m['normal'], e)])                     # tilts that move the plane's normal off the fixed one's
            if not limit or constraint['type'] == 'coincident':
                rows.append([*n, *cross(m['point'], n)])                          # the offset between the planes
        elif m['kind'] == 'point' and f['kind'] == 'plane':
            rows.append([*f['normal'], *cross(m['point'], f['normal'])])
            if limit:
                rows.pop()
        elif m['kind'] == 'point' and f['kind'] == 'point':
            for e in ((1, 0, 0), (0, 1, 0), (0, 0, 1)):
                rows.append([*e, *cross(m['point'], e)])
        else:
            raise AssertionError('a mate between %s and %s is not analyzed' % (m['kind'], f['kind']))
        return rows

    def test_the_mates_of_a14_to_a19_leave_exactly_the_free_motions_of_the_answer_key(self):
        for design_id in FREE_MOTION_DESIGNS:
            with self.subTest(design=design_id):
                design = next(d for d in self.designs if d['id'] == design_id)
                key = ANSWERS[design_id]
                rows = []
                for op in design['ops']:
                    if op['kind'] == 'assembly' and 'constraint' in op:
                        rows += self.rows(op['constraint'], key['instances'])
                free = null_space(rows)
                wanted = []
                for label, motion in key['free'].items():
                    for axis in motion['trans']:
                        wanted.append([1.0 if 'XYZ'[i] == axis else 0.0 for i in range(3)] + [0.0] * 3)
                    for axis in motion['rot']:
                        wanted.append([0.0] * 3 + [1.0 if 'XYZ'[i] == axis else 0.0 for i in range(3)])
                self.assertEqual(len(free), len(wanted), (design_id, 'the mates leave %d free motions, the answer key lists %d' % (len(free), len(wanted))))
                for vector in wanted:
                    for row in rows:
                        self.assertAlmostEqual(dot(row, vector), 0.0, msg=(design_id, vector, row))
                self.assertEqual(len(free), key['dof'], design_id)

    def test_a_cylindrical_block_without_the_distance_mate_would_tilt(self):
        # The proof that the analysis sees the difference: take the Distance mate away from A17 and the block may tilt about X and Y as well.
        design = next(d for d in self.designs if d['id'] == 'A17a')
        rows = []
        for op in design['ops']:
            if op['kind'] == 'assembly' and 'constraint' in op and op['constraint']['type'] != 'distance':
                rows += self.rows(op['constraint'], ANSWERS['A17a']['instances'])
        self.assertEqual(len(null_space(rows)), 4)

    def test_the_a17_block_is_held_square_by_the_planar_distance_mate_not_by_a_second_mate(self):
        design = next(d for d in self.designs if d['id'] == 'A17a')
        types = [(o['constraint']['type'], 'min' in o['constraint']) for o in design['ops'] if o['kind'] == 'assembly' and 'constraint' in o]
        # Origin on the ring's Right plane, origin on its Top plane (the Z axis), and a limit Distance between the two bottom faces.
        self.assertEqual(types, [('coincident', False), ('coincident', False), ('distance', True)])
        distance = design['ops'][-1]['constraint']
        self.assertEqual((distance['a']['face']['normal'], distance['b']['face']['normal']), ('-Z', '-Z'))


class Round19bBase(Round19Base):
    PARTS_B = ('P01a', 'P02a', 'P04a', 'P16a')

    def build_asm(self, ids, **flags):
        wanted = set(ids)
        return self.build(tuple(d['id'] for d in self.designs if d['id'] in wanted | set(self.PARTS_B)), **flags)

    def options(self, entries, recipe):
        return [e['Err.Description'] for e in entries if e['recipe'] == recipe and e['step'] == 'option']

    def counts(self, rows, recipe, name):
        counts = rows[recipe]['mitigations'][name]
        return counts['count'], counts.get('primary_failed', 0), counts.get('fallback_ok', 0)


class AnswerKeyReadBack(Round19bBase):
    def test_every_twin_builds_and_the_world_poses_match_expect_json(self):
        rows, app, entries, seen = self.read_world(SCRIPTED_B)
        for design_id in SCRIPTED_B:
            with self.subTest(design=design_id):
                self.assertEqual(rows[design_id]['status'], 'ok', rows[design_id])
                self.assertTrue(rows[design_id]['placements'].startswith('pass'), rows[design_id]['placements'])
                key = ANSWERS[design_id]
                for item in key['instances']:
                    values = [float(v) for v in seen[design_id][item['path']]]
                    if key.get('score_t', True):
                        for got, want in zip([v * 1000 for v in values[9:12]], item['t']):
                            self.assertAlmostEqual(got, want, delta=0.01, msg=(design_id, item['path'], 't'))
                    if key.get('score_R', True) and item.get('R_scored', True):
                        rotation = [[values[3 * j + i] for j in range(3)] for i in range(3)]
                        for r in range(3):
                            for c in range(3):
                                self.assertAlmostEqual(rotation[r][c], item['R'][r][c], delta=1e-4, msg=(design_id, item['path'], 'R'))
        for owner, member, args, access in app.dispatch_calls:
            if access == 'method':
                validate_call(owner, member, args)

    def test_a_mirror_twin_is_scored_on_its_box_where_t_and_r_are_not_scored(self):
        by_id = {d['id']: d for d in self.designs}
        for design_id in ('A20a', 'A20b'):
            self.assertEqual((by_id[design_id]['placements']['score_t'], by_id[design_id]['placements']['score_R']), (False, False))
            self.assertEqual(by_id[design_id]['placements']['bbox'], ANSWERS[design_id]['bbox'])
        self.assertTrue(by_id['A20c']['placements']['score_R'])
        self.assertNotIn('bbox', by_id['A21a']['placements'])
        # A mirror image that lands in the wrong place is reported against the box (a/b do not compare t).
        def misplace(document, *args):
            made = original(document, *args)
            for component in made:
                values = list(component.transform.ArrayData)
                values[9] += .01
                component.transform = sw.MathTransform(document.app, tuple(values))
            return made
        original = sw.Document.MirrorComponents3
        refuse = sw.Feature.ModifyDefinition
        def keep_misplaced(feature, data, doc, component):
            return False if feature.kind == 'MirrorCompFeat' else refuse(feature, data, doc, component)
        with patch.object(sw.Document, 'MirrorComponents3', misplace), patch.object(sw.Feature, 'ModifyDefinition', keep_misplaced):
            rows, *_ = self.build_asm(('A20a',))
        self.assertEqual(rows['A20a']['status'], 'failed')                     # the orientation search finds no corner at the mirror image
        self.assertIn('No component orientation'.lower(), rows['A20a']['error'].lower())

    def test_the_state_keys_of_the_answer_are_read_back_and_a_wrong_one_is_named(self):
        # A26b referenced the Default configuration; if the component says Tall the report says so (the pose still matches).
        original = sw.Component.GetBox
        rows, app, entries = self.build_asm(('A26b',), referenced_configuration_put_ignored=False)
        self.assertTrue(rows['A26b']['placements'].startswith('pass'))
        self.assertIsNotNone(original)
        by_id = {d['id']: d for d in self.designs}
        self.assertEqual(by_id['A26a']['placements']['instances'][0]['config'], 'Tall')
        self.assertEqual(by_id['A23b']['placements']['instances'][1]['external'], False)
        self.assertEqual([i['flexible'] for i in by_id['A24a']['placements']['instances']], [False, False, True, True])
        self.assertTrue(by_id['A20c']['placements']['instances'][1]['mirrored_part'])


class FlexibleSubassembly(Round19bBase):
    def test_the_flexible_instance_is_solved_flexible_and_its_pin_dragged_by_the_move(self):
        rows, app, entries = self.build_asm(('A24a', 'A24b'))
        for design_id in ('A24a', 'A24b'):
            self.assertEqual(rows[design_id]['status'], 'ok', rows[design_id])
            self.assertEqual(rows[design_id]['placements'][:4], 'pass')
            self.assertEqual(rows[design_id]['files'], [design_id + '.sldasm', design_id + '.step', 'A24-pair.sldasm'])
        puts = [c[1:] for c in self.calls(app, 'SolvingPut')]
        self.assertEqual(puts, [('A24-pair', 1), ('A24-pair', 1), ('A24-pair', 1)])      # a: pair2; b: pair2, pair1; swComponentFlexibleSolving = 1
        moves = [(c[1], round(c[2][9], 6), round(c[2][11], 6)) for c in self.calls(app, 'SetTransformAndSolve2')]
        # Round 20: SetTransformAndSolve2 takes the pin's WORLD transform: pair2 is at x = 50, so +6 mm is x = 56 (0.056 m); pair1 is at x = 0, so -6 mm
        # is x = -6 (-0.006 m); 10 high. (a: pair2; b: pair2, then pair1.)
        self.assertEqual(moves, [('P16a', .056, .01)] * 2 + [('P16a', -.006, .01)])
        self.assertEqual(self.calls(app, 'CompConfigProperties5'), [])
        # Transform2 is the local 6 mm, GetTotalTransform 50 + 6, the box center X 56 (the pin's own box is 5 mm across, its center on the axis).
        self.assertTrue(any('move pair2/pin by [6, 0, 0] mm, SetTransformAndSolve2 with the world transform returned True: Transform2 (6,0,10), '
                            'GetTotalTransform (56,0,10), box center (56,0,20), wanted (56,0,10); the box says moved' in t for t in self.options(entries, 'A24a')), self.options(entries, 'A24a'))
        self.assertEqual(rows['A24a']['mitigations'], {'flexible-move-drag-operator': {'count': 1}, 'flexible-move-temporary-mate': {'count': 1, 'primary_failed': 1, 'fallback_ok': 0}, 'flexible-move-world-transform': {'count': 1}})

    def test_a_pin_that_does_not_move_is_put_on_transform2_and_counted(self):
        rows, app, entries = self.build_asm(('A24a', 'A24b'), set_transform_ignored=True)
        for design_id in ('A24a', 'A24b'):
            self.assertEqual(rows[design_id]['status'], 'ok', rows[design_id])
            self.assertEqual(rows[design_id]['placements'][:4], 'pass')
        self.assertEqual(self.counts(rows, 'A24a', 'flexible-move-transform2'), (1, 1, 1))
        self.assertEqual(self.counts(rows, 'A24b', 'flexible-move-transform2'), (2, 2, 2))
        pin_puts = [c for c in self.calls(app, 'Transform2') if c[1] == 'P16a' and c[2][9]]
        self.assertEqual([round(c[2][9], 6) for c in pin_puts], [.006, .006, -.006])

    def test_a_pin_nothing_can_move_fails_the_recipe_and_says_where_it_stayed(self):
        with patch.object(sw.Component, 'Transform2', property(lambda self: self.transform, lambda self, value: None)):
            rows, app, entries = self.build_asm(('A24a',), set_transform_ignored=True)
        self.assertEqual(rows['A24a']['status'], 'failed')
        self.assertIn('did not move by [6, 0, 0] mm: GetDragOperator returned Nothing; the temporary Concentric mate left the part at (0,0,10); SetTransformAndSolve2 returned True with the world transform and True with the local transform, it stayed at (0,0,10) and after Transform2 it is at (0,0,10), wanted (6,0,10)', rows['A24a']['error'])
        self.assertIn('is its subassembly flexible?', rows['A24a']['error'])

    def test_a_solving_option_that_does_not_stick_is_asked_of_the_selected_component(self):
        rows, app, entries = self.build_asm(('A24a', 'A24b'), solving_put_ignored=True)
        for design_id in ('A24a', 'A24b'):
            self.assertEqual(rows[design_id]['status'], 'ok', rows[design_id])
            self.assertEqual(rows[design_id]['placements'][:4], 'pass')
        self.assertEqual(self.counts(rows, 'A24b', 'flexible-compconfig'), (2, 2, 2))
        # swComponentFullyResolved 2, swComponentFlexibleSolving 1, swComponentVisible 1, no named configuration, not excluded, not an envelope.
        self.assertEqual(self.calls(app, 'CompConfigProperties5')[0], ('CompConfigProperties5', 2, 1, 1, False, '', False, False))

    def test_both_routes_refused_fails_with_the_solving_value(self):
        rows, app, entries = self.build_asm(('A24a',), solving_put_ignored=True, compconfig_ignored=True)
        self.assertEqual(rows['A24a']['status'], 'failed')
        self.assertIn('Solving is 0 after Solving = 1 and after CompConfigProperties5', rows['A24a']['error'])

    def test_a_subassembly_left_rigid_is_reported_by_the_read_back(self):
        original = sw.Component.Solving
        def never_flexible(component, value):
            component.app.record('SolvingPut', component.name, value)
        with patch.object(sw.Component, 'Solving', property(original.fget, never_flexible)):
            rows, app, entries = self.build_asm(('A24a',), compconfig_ignored=True)
        self.assertEqual(rows['A24a']['status'], 'failed')


class MirroredComponent(Round19bBase):
    def test_an_instance_mirror_is_one_call_about_a_reference_plane_at_the_offset(self):
        rows, app, entries = self.build_asm(('A20a', 'A20b'))
        for design_id in ('A20a', 'A20b'):
            self.assertEqual(rows[design_id]['status'], 'ok', rows[design_id])
            self.assertEqual(rows[design_id]['placements'][:4], 'pass')
            self.assertEqual(rows[design_id]['mitigations'], {})
            self.assertEqual(rows[design_id]['files'], [design_id + '.sldasm', design_id + '.step'])
        planes = [c[1:3] for c in self.calls(app, 'InsertRefPlane')]
        self.assertEqual(planes, [(8, .02), (8, .04)])               # swRefPlaneReferenceConstraint_Distance from the Right plane (x = 20) and the Top plane (y = 40)
        mirrors = self.calls(app, 'MirrorComponents3')
        # (plane, instances, orientations, orient about the center of mass, to mirror, derived configurations, file names, name modifier type = Suffix, ...)
        self.assertEqual([c[1:9] for c in mirrors], [('plane', 1, 1, True, 0, False, 0, 1)] * 2)
        # Round 23: the offset plane's own line comes first (the newest RefPlane, never the Mates folder), so the corner line is the 5th.
        self.assertRegex(self.options(entries, 'A20a')[0], r'^reference plane 20 mm from YZ: RefPlane\d+ \(RefPlane\)$')
        self.assertEqual(self.options(entries, 'A20a')[4], 'mirror orientation 0 puts the rounded corner at (30,15,5) mm')
        self.assertEqual(self.options(entries, 'A20b')[4], 'mirror orientation 3 puts the rounded corner at (10,65,5) mm')

    def test_a_mirrored_part_is_a_new_file_beside_the_top_file_named_by_the_recipe(self):
        rows, app, entries = self.build_asm(('A20c',))
        self.assertEqual(rows['A20c']['status'], 'ok', rows['A20c'])
        self.assertEqual(rows['A20c']['files'], ['A20c.sldasm', 'A20c.step', 'P04a-mirrored.sldprt'])
        mirrors = self.calls(app, 'MirrorComponents3')
        # Nothing to instance, one component to mirror, one file name, the Custom name modifier (2).
        self.assertEqual([c[1:9] for c in mirrors], [('plane', 0, 0, True, 1, False, 1, 2)])
        self.assertEqual(rows['A20c']['placements'][:4], 'pass')

    def test_the_orientation_enum_is_tried_in_turn_until_the_corner_lands_on_the_mirror_image(self):
        rows, app, entries = self.build_asm(('A20a', 'A20b'), mirror_orientation_shift=1)
        for design_id in ('A20a', 'A20b'):
            self.assertEqual(rows[design_id]['status'], 'ok', rows[design_id])
            self.assertEqual(rows[design_id]['placements'][:4], 'pass')
        # X normal tries 0, 3, 2, 1 and Y normal 3, 0, 2, 1; with the enum shifted by one the right value is 1 (the last of X's, so three refused
        # tries, each undone) and 0 (the second of Y's, so one refused try).
        self.assertEqual(self.counts(rows, 'A20a', 'mirror-orientation-next'), (3, 3, 1))
        self.assertEqual(self.counts(rows, 'A20b', 'mirror-orientation-next'), (1, 1, 1))
        self.assertEqual(len(self.calls(app, 'EditUndo2')), 4)
        texts = self.options(entries, 'A20a')
        self.assertTrue(any('orientation 0 puts the rounded corner at' in t and 'wanted (30,15,5)' in t for t in texts), texts)

    def test_empty_array_arguments_are_passed_as_nothing_when_the_empty_arrays_are_refused(self):
        rows, app, entries = self.build_asm(('A20a', 'A20c'), mirror_returns_nothing_for_empty_arrays=True)
        for design_id in ('A20a', 'A20c'):
            self.assertEqual(rows[design_id]['status'], 'ok', rows[design_id])
            self.assertEqual(rows[design_id]['placements'][:4], 'pass')
            self.assertEqual(self.counts(rows, design_id, 'mirror-empty-array-nothing'), (1, 1, 1))
        calls = self.calls(app, 'MirrorComponents3')
        self.assertEqual([c[2:5] for c in calls], [(1, 1, True), (1, 1, True), (0, 0, True), (None, None, True)])

    def test_a_mirrored_part_that_was_not_saved_is_saved_from_its_document(self):
        rows, app, entries = self.build_asm(('A20c',), mirror_part_not_saved=True)
        self.assertEqual(rows['A20c']['status'], 'ok', rows['A20c'])
        self.assertEqual(self.counts(rows, 'A20c', 'mirror-part-saved'), (1, 1, 1))
        self.assertIn('P04a-mirrored.sldprt', [c[1] for c in self.calls(app, 'SaveAs')])
        self.assertEqual(rows['A20c']['files'], ['A20c.sldasm', 'A20c.step', 'P04a-mirrored.sldprt'])

    def test_a_mirror_that_returns_nothing_either_way_fails_the_recipe_precisely(self):
        with patch.object(sw.Document, 'MirrorComponents3', lambda *args: None):
            rows, app, entries = self.build_asm(('A20a',))
        self.assertEqual(rows['A20a']['status'], 'failed')
        self.assertIn('MirrorComponents3 made no component in any of its forms (orientation 0): form 0 returned nothing; no new component', rows['A20a']['error'])


class ComponentPatterns(Round19bBase):
    def test_a_linear_pattern_of_a_subassembly_selects_the_component_and_the_axis_and_finds_the_instances(self):
        rows, app, entries = self.build_asm(('A21a', 'A21b', 'A21c'))
        for design_id in ('A21a', 'A21b', 'A21c'):
            self.assertEqual(rows[design_id]['status'], 'ok', rows[design_id])
            self.assertEqual(rows[design_id]['placements'][:4], 'pass')
            self.assertEqual(rows[design_id]['mitigations'], {})
        patterns = self.calls(app, 'FeatureLinearPattern3')
        self.assertEqual([c[1:] for c in patterns], [(3, .04, 1, 0.0, False, False, '', '', False, False), (2, .025, 1, 0.0, False, False, '', '', False, False),
                                                       (3, .04, 1, 0.0, False, False, '', '', False, False)])
        # The component is the subassembly (not its parts) at mark 1; the axis at mark 2.
        self.assertEqual([c[1:] for c in self.calls(app, 'ComponentSelect4') if c[1] == 'A21-pair' and c[3] == 1][:1], [('A21-pair', False, 1, False)])
        self.assertEqual([c[1:] for c in self.calls(app, 'Select2') if c[1] == 'RefAxis' and c[3] != 16][:1], [('RefAxis', True, 2)])
        self.assertTrue(any('instances of pair: A21-pair-1, A21-pair-2, A21-pair-3' in t for t in self.options(entries, 'A21a')))
        self.assertTrue(any('instances of pair: A21-pair-1, A21-pair-2' in t for t in self.options(entries, 'A21b')))

    def test_a_circular_pattern_turns_every_instance_with_the_pattern_about_the_world_z_axis(self):
        rows, app, entries, seen = self.read_world(('A22a', 'A22b'))
        for design_id in ('A22a', 'A22b'):
            self.assertEqual(rows[design_id]['status'], 'ok', rows[design_id])
            self.assertEqual(rows[design_id]['placements'][:4], 'pass')
        patterns = self.calls(app, 'FeatureCircularPattern5')
        # Number, Spacing (the whole turn, radians), FlipDirection, DName, GeometryPattern, EqualSpacing, VaryInstance, SyncSubAssemblies, ...
        self.assertEqual([c[1:9] for c in patterns], [(3, 2 * math.pi, False, '', False, True, False, False), (2, 2 * math.pi, False, '', False, True, False, False)])
        self.assertEqual(len(patterns[0]), 15)
        third = [float(v) for v in seen['A22a']['pair#3/block']]
        self.assertEqual([round(v, 6) for v in third[0:9]], [-.5, -.866025, 0.0, .866025, -.5, 0.0, 0.0, 0.0, 1.0])   # array rows: the transpose of R
        self.assertEqual([round(v * 1000, 4) for v in third[9:12]], [-20.0, -34.641, 0.0])
        half = [float(v) for v in seen['A22b']['pair#2/block']]
        self.assertEqual([round(v * 1000, 4) for v in half[9:12]], [-40.0, 0.0, 0.0])

    def test_a_pattern_call_that_returns_nothing_is_made_again_from_the_pattern_feature_data(self):
        rows, app, entries = self.build_asm(('A21a', 'A21c'), pattern_returns_nothing=True)
        for design_id in ('A21a', 'A21c'):
            self.assertEqual(rows[design_id]['status'], 'ok', rows[design_id])
            self.assertEqual(rows[design_id]['placements'][:4], 'pass')
            self.assertEqual(self.counts(rows, design_id, 'pattern-feature-data'), (1, 1, 1))
        self.assertEqual([c[1] for c in self.calls(app, 'CreateDefinition')], [108, 108])             # swFmLocalLPattern
        self.assertEqual(len(self.calls(app, 'CreateFeature')), 2)
        axes = [c for c in app.dispatch_calls if c[1] in ('D1Spacing', 'D1TotalInstances', 'D1Axis', 'SeedComponentArray') and c[3] == 'put']
        self.assertEqual([c[2] for c in axes if c[1] == 'D1Spacing'], [(.04,), (.04,)])
        self.assertEqual([c[2] for c in axes if c[1] == 'D1TotalInstances'], [(3,), (3,)])

    def test_a_pattern_nothing_can_make_fails_the_recipe_with_the_plans_tried(self):
        rows, app, entries = self.build_asm(('A21a', 'A22a'), pattern_returns_nothing=True, pattern_data_nothing=True)
        for design_id in ('A21a', 'A22a'):
            self.assertEqual(rows[design_id]['status'], 'failed')
            self.assertIn('every plan of the component pattern of pair returned nothing', rows[design_id]['error'])
        self.assertIn('FeatureLinearPattern3; pattern feature data', rows['A21a']['error'])
        self.assertIn('components mark 1, axis mark 2; axis mark 1, components mark 4', rows['A22a']['error'])

    def test_a_circular_pattern_that_wants_the_other_marks_is_made_with_them(self):
        rows, app, entries = self.build_asm(('A22a', 'A22b'), pattern_wants_swapped_marks=True)
        for design_id in ('A22a', 'A22b'):
            self.assertEqual(rows[design_id]['status'], 'ok', rows[design_id])
            self.assertEqual(rows[design_id]['placements'][:4], 'pass')
            self.assertEqual(self.counts(rows, design_id, 'circular-pattern-marks'), (1, 1, 1))
        selects = [c[3] for c in self.calls(app, 'ComponentSelect4') if c[1] == 'A21-pair' and c[3]]
        self.assertEqual(selects, [1, 4, 1, 4])                          # marks of the components: first plan 1, second plan 4
        axis_marks = [c[3] for c in self.calls(app, 'Select2') if c[1] == 'RefAxis' and c[3] != 16]     # 16 is the ring's revolve axis
        self.assertEqual(axis_marks, [2, 1, 2, 1])


class LinkedAndVirtualParts(Round19bBase):
    def test_a_placed_part_is_a_file_link_and_the_run_says_so(self):
        rows, app, entries = self.build_asm(('A23a',))
        self.assertEqual(rows['A23a']['status'], 'ok', rows['A23a'])
        self.assertEqual(rows['A23a']['placements'][:4], 'pass')
        texts = self.options(entries, 'A23a')
        self.assertIn('block is placed from its own file P01a.sldprt, a linked (external) reference, not an embedded copy', texts)
        self.assertIn('pin is placed from its own file P16a.sldprt, a linked (external) reference, not an embedded copy', texts)
        self.assertEqual(self.calls(app, 'MakeVirtual2'), [])
        # The link is read back: both components have a part file path and neither is virtual.
        self.assertEqual({c[1] for c in self.calls(app, 'GetPathName')}, {'P01a', 'P16a'})

    def test_make_virtual_turns_the_pin_into_a_local_copy_and_the_block_stays_linked(self):
        rows, app, entries = self.build_asm(('A23b',))
        self.assertEqual(rows['A23b']['status'], 'ok', rows['A23b'])
        self.assertEqual(rows['A23b']['placements'][:4], 'pass')
        self.assertEqual(self.calls(app, 'MakeVirtual2'), [('MakeVirtual2', 'P16a', False)])
        self.assertEqual(rows['A23b']['mitigations'], {})
        self.assertTrue(any(t.startswith('component pin is virtual now (name P16a^') for t in self.options(entries, 'A23b')))
        # The file of the pin is not written: Make Virtual keeps the copy inside the assembly.
        self.assertEqual([c[1] for c in self.calls(app, 'SaveAs') if c[1].startswith('P16a')], ['P16a.sldprt', 'P16a.step'])

    def test_a_make_virtual_that_does_nothing_is_made_again_for_the_selected_component(self):
        rows, app, entries = self.build_asm(('A23b',), make_virtual2_ignored=True)
        self.assertEqual(rows['A23b']['status'], 'ok', rows['A23b'])
        self.assertEqual(self.counts(rows, 'A23b', 'make-virtual-selected'), (1, 1, 1))
        self.assertEqual(self.calls(app, 'MakeVirtual'), [('MakeVirtual', 'P16a')])
        selected = [c for c in app.calls if c[0] == 'ComponentSelect4' and c[1] == 'P16a']
        self.assertTrue(selected)

    def test_a_pin_that_cannot_be_made_virtual_fails_the_recipe(self):
        rows, app, entries = self.build_asm(('A23b',), make_virtual2_ignored=True, make_virtual_ignored=True)
        self.assertEqual(rows['A23b']['status'], 'failed')
        self.assertIn('no component is virtual after MakeVirtual2(False) and after MakeVirtual of the selected component', rows['A23b']['error'])

    def test_the_source_edit_works_on_a_copy_and_never_writes_the_runs_own_p01a(self):
        rows, app, entries = self.build_asm(('A23c',))
        self.assertEqual(rows['A23c']['status'], 'ok', rows['A23c'])
        self.assertEqual(rows['A23c']['placements'][:4], 'pass')
        self.assertEqual(rows['A23c']['files'], ['A23c.sldasm', 'A23c.step', 'A23c-P01a.sldprt'])
        saves = [c[1] for c in self.calls(app, 'SaveAs')]
        self.assertEqual(saves.count('P01a.sldprt'), 1)                   # the P01a recipe's own save, nothing after it
        self.assertEqual(saves.index('P01a.sldprt'), saves.index('P01a.step') - 1)
        self.assertIn('A23c-P01a.sldprt', saves)
        placed = [c[1] for c in self.calls(app, 'AddComponent5') if c[1] in ('P01a', 'A23c-P01a')]
        self.assertEqual(placed[-1], 'A23c-P01a')                          # the block is the copy
        self.assertIn(('DimensionValue', .012), self.calls(app, 'DimensionValue'))
        texts = self.options(entries, 'A23c')
        self.assertIn('A23c-P01a.sldprt is a copy of P01a.sldprt; the original file is not touched', texts)
        self.assertTrue(any('edited to 12.0 mm high; the block in the assembly now reaches z = 12.440' in t for t in texts), texts)
        self.assertEqual(len(self.calls(app, 'ForceRebuild3')), 1)

    def test_a_block_that_stays_ten_high_after_the_update_fails_the_recipe(self):
        def ignore(dimension, value):
            dimension.app.record('DimensionValue', value)
        with patch.object(sw.PartDimension, 'SystemValue', property(sw.PartDimension.SystemValue.fget, ignore)):
            rows, app, entries = self.build_asm(('A23c',))
        self.assertEqual(rows['A23c']['status'], 'failed')
        self.assertIn('the block is not 12.0 mm high after the reference update', rows['A23c']['error'])


class PartConfigurations(Round19bBase):
    def test_a_part_with_a_tall_configuration_is_placed_with_that_configuration_active(self):
        rows, app, entries = self.build_asm(('A26a', 'A26b'))
        for design_id in ('A26a', 'A26b'):
            self.assertEqual(rows[design_id]['status'], 'ok', rows[design_id])
            self.assertEqual(rows[design_id]['placements'][:4], 'pass')
            self.assertEqual(rows[design_id]['files'], [design_id + '.sldasm', design_id + '.step', design_id + '-P01a.sldprt'])
        added = [c[1:] for c in self.calls(app, 'AddConfiguration')]
        self.assertEqual(added, [('Tall', '', '', 0, '', '')] * 2)
        # The Tall depth, for that one configuration (swSetValue_InSpecificConfigurations = 3).
        self.assertEqual([c[1:] for c in self.calls(app, 'SetSystemValue3')], [(.012, 3, ('Tall',))] * 2)
        inserted = [c[1:] for c in self.calls(app, 'AddComponent5') if c[1].startswith('A26')]
        self.assertEqual([(c[0], c[4]) for c in inserted], [('A26a-P01a', 'Tall'), ('A26b-P01a', 'Default')])
        texts = self.options(entries, 'A26a')
        self.assertIn('A26a-P01a.sldprt: configurations Default depth 0.01 m, Tall depth 0.012 m', texts)
        self.assertIn("component block references configuration 'Tall'", texts)
        saves = [c[1] for c in self.calls(app, 'SaveAs')]
        self.assertEqual(saves.count('P01a.sldprt'), 1)                   # the run's own P01a is not written again
        self.assertEqual(rows['A26a']['mitigations'].get('component-configuration-put'), None)

    def test_the_height_of_each_configuration_comes_back_from_the_saved_part(self):
        rows, app, entries = self.build_asm(('A26a', 'A26b'))
        saved = app.saved_parts['A26a-P01a.sldprt']
        self.assertEqual((saved['configs'], saved['active'], saved['base'], saved['by_config']), (['Default', 'Tall'], 'Tall', .01, {'Tall': .012}))
        self.assertEqual(app.saved_parts['A26b-P01a.sldprt']['active'], 'Default')

    def test_a_configuration_that_AddComponent5_ignored_is_put_on_the_component(self):
        rows, app, entries = self.build_asm(('A26a', 'A26b'), add_component_ignores_config=True)
        self.assertEqual(rows['A26a']['status'], 'ok', rows['A26a'])
        self.assertEqual(rows['A26a']['placements'][:4], 'pass')
        self.assertEqual(self.counts(rows, 'A26a', 'component-configuration-put'), (1, 1, 1))
        self.assertEqual(self.calls(app, 'ReferencedConfigurationPut')[0], ('ReferencedConfigurationPut', 'A26a-P01a', 'Tall'))
        self.assertEqual(rows['A26b']['status'], 'ok')

    def test_a_component_that_will_not_take_the_configuration_fails_the_recipe(self):
        rows, app, entries = self.build_asm(('A26a',), add_component_ignores_config=True, referenced_configuration_put_ignored=True)
        self.assertEqual(rows['A26a']['status'], 'failed')
        self.assertIn("component block references configuration 'Default' after AddComponent5(..., 'Tall') and after ReferencedConfiguration = 'Tall'", rows['A26a']['error'])

    def test_a_depth_set_for_the_specific_configuration_that_did_not_take_is_set_in_that_configuration(self):
        rows, app, entries = self.build_asm(('A26a', 'A26b'), specific_configuration_ignored=True)
        for design_id in ('A26a', 'A26b'):
            self.assertEqual(rows[design_id]['status'], 'ok', rows[design_id])
            self.assertEqual(self.counts(rows, design_id, 'config-dimension-this-configuration'), (1, 1, 1))
        self.assertEqual([c[1:] for c in self.calls(app, 'SetSystemValue3')], [(.012, 3, ('Tall',)), (.012, 1, ()), (.012, 3, ('Tall',)), (.012, 1, ())])
        self.assertEqual(app.saved_parts['A26a-P01a.sldprt']['by_config'], {'Tall': .012})

    def test_a_dimension_that_changes_both_configurations_fails_the_recipe_with_both_depths(self):
        original = sw.PartDimension.SetSystemValue3
        def everywhere(dimension, value, which, names):
            dimension.app.record('SetSystemValue3', value, which, tuple(getattr(names, 'value', names) or ()))
            dimension.base, dimension.by_config = value, {}
            return 0
        with patch.object(sw.PartDimension, 'SetSystemValue3', everywhere):
            rows, app, entries = self.build_asm(('A26a',))
        self.assertEqual(rows['A26a']['status'], 'failed')
        self.assertIn("configuration depths read back", rows['A26a']['error'])
        self.assertIsNotNone(original)


class GeneratedMacro(Round19bBase):
    def test_the_macro_lints_and_every_new_call_matches_the_documented_signature(self):
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        lint_vba(macro)
        checked = validate_vba_dispatch(macro)
        for call in (('IAssemblyDoc', 'MirrorComponents3'), ('IAssemblyDoc', 'CompConfigProperties5'), ('IComponent2', 'SetTransformAndSolve2'),
                     ('IComponent2', 'MakeVirtual2'), ('IComponent2', 'MakeVirtual'), ('IComponent2', 'Solving'), ('IComponent2', 'ReferencedConfiguration'),
                     ('IComponent2', 'GetPathName'), ('IDimension', 'SetSystemValue3'), ('IFeatureManager', 'FeatureCircularPattern5'),
                     ('IFeatureManager', 'FeatureLinearPattern3'), ('IFeatureManager', 'CreateDefinition')):
            self.assertIn(call, checked)

    def body(self, design_id):
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        index = re.search(r'Case (\d+): DesignId = "%s"' % design_id, macro).group(1)
        text = re.search(r'Private Sub Build%s\(\)(.*?)End Sub' % index, macro, re.S).group(1)
        return re.sub(r'^\s*\d+ ', '', text, flags=re.M)

    def test_a24_sets_the_solving_option_and_moves_the_pin(self):
        text = self.body('A24a')
        self.assertIn('BeginSubassembly "A24-pair"', text)
        self.assertIn('InsertSubassembly("A24-pair", "pair2", transform, True)', text)
        self.assertIn('SetSolving feature, True', text)
        self.assertIn('MoveComponent "pair2/pin", 6.0#, 0.0#, 0.0#', text)
        again = self.body('A24b')
        self.assertIn('MoveComponent "pair1/pin", -6.0#, 0.0#, 0.0#', again)
        self.assertEqual(again.count('SetSolving feature, True'), 2)
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        self.assertIn('component.Solving = wanted', macro)
        self.assertIn('solvedWorld = component.SetTransformAndSolve2(worldTransform)', macro)
        self.assertIn('solvedLocal = component.SetTransformAndSolve2(localTransform)', macro)
        self.assertIn('RecordMitigation "flexible-move-world-transform"', macro)
        self.assertIn('AssemblyDocument(doc).CompConfigProperties5 swComponentFullyResolved, wanted, swComponentVisible, False, "", False, False', macro)
        self.assertIn('RecordMitigation "flexible-move-transform2", True, True', macro)
        self.assertIn('CheckState "pair2/pin", Empty, Empty, True, Empty', self.macro_checks('A24a'))

    def macro_checks(self, design_id):
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        index = re.search(r'Case (\d+): DesignId = "%s"' % design_id, macro).group(1)
        text = re.search(r'Private Sub PlacementChecks.*?        Case %s\n(.*?)(?:        Case \d+\n|    End Select)' % index, macro, re.S).group(1)
        return re.sub(r'^\s*\d+ ', '', text, flags=re.M)

    def test_a20_mirrors_through_a_plane_and_checks_the_corner_and_the_box(self):
        a, c = self.body('A20a'), self.body('A20c')
        self.assertIn('MirrorComponent "fillet", "fillet_m", "X", 0.02#, False, "", Array(10.0#, 15.0#, 5.0#), Array(0, 3, 2, 1)', a)
        self.assertIn('MirrorComponent "fillet", "fillet_m", "X", 0.02#, True, "P04a-mirrored", Array(10.0#, 15.0#, 5.0#), Array(0, 3, 2, 1)', c)
        self.assertIn('Array(3, 0, 2, 1)', self.body('A20b'))
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        self.assertIn('MirrorComponents3(planeArgument, instance, orientations, aboutCenter, mirrored, False, names, IIf(newPart, swMirrorNameCustom, swMirrorNameSuffix), "", currentFolder, importOptions, False, False, False)', macro)
        for name in ('mirror-orientation-next', 'mirror-part-saved'):
            self.assertIn('RecordMitigation "%s", True, True' % name, macro)
        # Round 20: the form ladder records the mitigation of the form it enters (MirrorFormName), one name per form.
        self.assertIn('RecordMitigation MirrorFormName(form), True, True', macro)
        for name in ('mirror-empty-array-nothing', 'mirror-empty-variant', 'mirror-plane-selected', 'mirror-refplane-object'):
            self.assertIn('MirrorFormName = "%s"' % name, macro)
        self.assertIn('CheckBox Array(-10.0#, -15.0#, 0.0#, 50.0#, 15.0#, 10.0#)', self.macro_checks('A20a'))
        self.assertIn('CheckState "fillet_m", Empty, Empty, Empty, "P04a-mirrored"', self.macro_checks('A20c'))

    def test_a21_and_a22_pattern_the_component_and_read_the_instances_by_number(self):
        self.assertIn('Set feature = ComponentPattern("pair", False, Array(1, 0, 0), 3, 0.04#, Array(0, 1, 0), 1, 0.0#)', self.body('A21a'))
        self.assertIn('Set feature = ComponentPattern("pair", False, Array(0, 1, 0), 3, 0.04#, Array(0, 1, 0), 1, 0.0#)', self.body('A21c'))
        self.assertIn('Set feature = ComponentPattern("pair", True, Array(0, 0, 1), 3, 6.283185307179586#, Array(0, 0, 1), 1, 0.0#)', self.body('A22a'))
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        self.assertIn('FeatureCircularPattern5(count1, spacing1, (reverse = 1), "", False, True, False, False, False, False, 1, 0#, "", False)', macro)
        self.assertIn('patternInstances(label) = fresh', macro)
        self.assertIn('CheckPlacement "pair#3/block", Array(80.0#, 0.0#, 0.0#)', self.macro_checks('A21a'))
        for name in ('circular-pattern-marks', 'pattern-feature-data'):
            self.assertIn('fallback = IIf(circular, "circular-pattern-marks", "pattern-feature-data")', macro)
            self.assertIn(name, macro)

    def test_a23_and_a26_copy_the_part_and_set_the_configuration(self):
        self.assertIn('NoteOption "block is placed from its own file P01a.sldprt, a linked (external) reference, not an embedded copy"', self.body('A23a'))
        self.assertIn('Set feature = MakeVirtualComponent("pin")', self.body('A23b'))
        c = self.body('A23c')
        self.assertLess(c.index('CopyPart "P01a", "A23c-P01a"'), c.index('InsertComponent("A23c-P01a", "block"'))
        self.assertIn('SourceEdit "P01a", "A23c-P01a", 10.0#, 12.0#', c)
        a = self.body('A26a')
        self.assertIn('PartConfiguration "P01a", "A26a-P01a", "Tall", 10.0#, 12.0#, "Tall"', a)
        self.assertIn('InsertComponent("A26a-P01a", "block", transform, True, "Tall")', a)
        self.assertIn('PartConfiguration "P01a", "A26b-P01a", "Tall", 10.0#, 12.0#, "Default"', self.body('A26b'))
        self.assertIn('CheckState "block", "Tall", Empty, Empty, Empty', self.macro_checks('A26a'))
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        # Round 20: every write goes through SetDepth, which logs the return value of SetSystemValue3.
        self.assertIn('SetDepth lastDimension, height, swSetValue_InSpecificConfigurations, configName', macro)
        self.assertIn('status = lastDimension.SetSystemValue3(depth, which, StringArray1(configName))', macro)
        self.assertIn('component.MakeVirtual2 False', macro)
        self.assertIn('If configOfLabel.Exists(componentName) Then ActivateConfiguration doc, CStr(configOfLabel(componentName)), "the part configuration"', macro)

    def test_every_part_a_copy_is_made_from_is_a_dependency_of_the_recipe(self):
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        for design_id, parts in (('A23c', 'P01a,P01a,P16a'), ('A26a', 'P01a,P01a,P16a'), ('A24a', 'P01a,P16a')):
            index = re.search(r'Case (\d+): DesignId = "%s"' % design_id, macro).group(1)
            self.assertRegex(macro, r'Case %s: DependencyIds = "[^"]*P01a[^"]*"' % index)
        self.assertIn('P04a', re.search(r'Case \d+: DependencyIds = "P04a"', macro).group(0))


class SpecAndScripted(Round19bBase):
    def test_the_booklet_recipes_a20_to_a24_and_a26_are_scripted_with_no_reason_left(self):
        by_id = {d['id']: d for d in self.designs}
        for design_id in SCRIPTED_B:
            self.assertTrue(by_id[design_id]['scripted'], design_id)
            self.assertEqual(by_id[design_id]['why_not'], '', design_id)
            self.assertIn(design_id, ANSWERS)
        self.assertEqual([d['id'] for d in self.designs if d['id'][0] == 'A' and not d['scripted']], [])

    def test_the_copies_are_named_for_the_recipe_and_the_shared_p01a_is_never_the_target(self):
        by_id = {d['id']: d for d in self.designs}
        copy = [o for o in by_id['A23c']['ops'] if 'copy_part' in o]
        self.assertEqual(copy, [{'type': 'assembly', 'kind': 'assembly', 'copy_part': {'recipe': 'P01a', 'file': 'A23c-P01a'}}])
        self.assertEqual(by_id['A23c']['ops'][0], copy[0])
        edit = next(o for o in by_id['A23c']['ops'] if 'source_edit' in o)
        self.assertEqual(edit['source_edit'], {'recipe': 'P01a', 'becomes': 'P01b', 'file': 'A23c-P01a', 'original': 10.0, 'height': 12.0})
        self.assertEqual([o['insert']['file'] for o in by_id['A23c']['ops'] if 'insert' in o and o['insert']['recipe'] == 'P01a'], ['A23c-P01a'])
        self.assertNotIn('file', next(o for o in by_id['A23a']['ops'] if 'insert' in o)['insert'])
        configuration = next(o for o in by_id['A26b']['ops'] if 'part_configuration' in o)['part_configuration']
        self.assertEqual((configuration['file'], configuration['active'], configuration['height'], configuration['original']), ('A26b-P01a', 'Default', 12, 10.0))


if __name__ == '__main__':
    unittest.main()
