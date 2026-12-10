"""Solid Edge assemblies A11 to A26 (booklet v1.80): the checks the plans ask Solid Edge for, against expect.json."""
import copy
import json
import os
from pathlib import Path
import sys
import tempfile
import unittest

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT))
from builders.gen import core
from builders.gen.emit_solidedge import designs, assembly_plan, answer_key
from builders.mock.solidedge_com import Application, Node, execute

KEYS = json.loads((ROOT / 'expect.json').read_text())['assemblies']


def calls(plan, member):
    return [c for c in plan if c[1] == 'helpers' and c[2] == member]


def array_items(arg):
    return arg['items']


class AssemblyPlanTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.by_id = {d['id']: d for d in designs(core.load_spec('solidedge'))}

    def plan(self, design_id):
        return self.by_id[design_id]['plan']

    def test_every_new_design_but_a23b_is_scripted_and_checked_against_its_key(self):
        for design_id in KEYS:
            d = self.by_id[design_id]
            if design_id == 'A23b':
                self.assertFalse(d['scripted'])
                continue
            self.assertTrue(d['scripted'], design_id)
            self.assertEqual(len(calls(d['plan'], 'CheckPlacements')), 1, design_id)

    def test_free_motion_of_each_top_level_moving_part_is_the_keys(self):
        # (design, part) -> (free turns, free moves) from expect.json, passed to CheckFree verbatim
        for design_id, name, rot, trans in [('A11a', 'block2', 'XYZ', 'XYZ'), ('A14a', 'block2', '', ''), ('A15b', 'block', 'Z', ''),
                                            ('A16b', 'block2', '', 'X'), ('A17a', 'block', 'Z', 'Z'), ('A18c', 'block2', 'Z', 'XY'),
                                            ('A19a', 'pin', 'XYZ', ''), ('A25a', 'pin', 'Z', 'XY'), ('A25d', 'pin', 'XYZ', 'XYZ')]:
            got = [c[3][1:] for c in calls(self.plan(design_id), 'CheckFree')]
            self.assertIn([name, rot, trans], got, design_id)
            free = KEYS[design_id]['free'].get(name, {'rot': [], 'trans': []})
            self.assertEqual((''.join(free['rot']), ''.join(free['trans'])), (rot, trans), design_id)
        # grounded and suppressed parts and mirror products are not moved
        self.assertEqual([c[3][1] for c in calls(self.plan('A25b'), 'CheckFree')], [])
        self.assertEqual(calls(self.plan('A20a'), 'CheckFree'), [])

    def test_parts_inside_flexible_and_rigid_subassemblies_are_checked(self):
        a24a = [c[3][1:] for c in calls(self.plan('A24a'), 'CheckFreeInSub')]
        self.assertEqual(a24a, [[2, 'pair1/pin', '', '', False], [2, 'pair2/pin', 'Z', 'XY', True]])
        a24b = [c[3][1:] for c in calls(self.plan('A24b'), 'CheckFreeInSub')]
        self.assertEqual(a24b, [[2, 'pair1/pin', 'Z', 'XY', True], [2, 'pair2/pin', 'Z', 'XY', True]])
        self.assertEqual(calls(self.plan('A12a'), 'CheckFreeInSub'), [])

    def test_travel_range_is_negated_and_read_back_after_the_poses(self):
        # Measured on the test machine: on aligned base planes a range lo..hi lets the part travel -hi..-lo.
        for design_id, limits in [('A16a', (-20, 20)), ('A16c', (0, 40)), ('A17b', (0, 40))]:
            plan = self.plan(design_id)
            ranged = [c for c in calls(plan, 'PlaneAlign') if c[3][-1]]
            self.assertEqual(len(ranged), 1, design_id)
            low, high = ranged[0][3][7:9]
            self.assertAlmostEqual(low, -limits[1] / 1000);self.assertAlmostEqual(high, -limits[0] / 1000)
            check = [c for c in calls(plan, 'CheckJoint') if c[3][0] == '@' + ranged[0][0]][0]
            self.assertEqual(check[3][1:], ['ranged', low, high, True])
            # the read-back comes after the last pose
            pose = max(i for i, c in enumerate(plan) if c[2] == 'PutTransform')
            self.assertGreater(plan.index(check), pose)

    def test_relation_and_joint_counts(self):
        # CheckAssembly(doc, components, relations, joints)
        expected = {'A14a': (2, 4, 3),   # ground + mate + two flush
                    'A15a': (2, 3, 2),   # ground + axial + flush
                    'A16a': (2, 4, 3),   # ground + mate + two base-plane aligns
                    'A19a': (2, 4, 3),   # ground + three point-on-plane connects
                    'A24a': (2, 2, 0),   # the two grounds (the mate is inside the subassembly)
                    'A25b': (2, 3, 0),   # pin suppressed: its mate stays in the file but is not read back
                    'A25d': (3, 3, 0),   # the mate suppressed: in the file, not read back
                    'A21a': (-1, 1, 0)}  # pattern: Occurrences lists copies once or twice, distinct count checked instead
        for design_id, counts in expected.items():
            got = calls(self.plan(design_id), 'CheckAssembly')[-1][3][1:]
            self.assertEqual(tuple(got), counts, design_id)
        self.assertEqual(calls(self.plan('A21a'), 'CheckDistinctOccurrences')[0][3][1], 3)
        self.assertEqual(calls(self.plan('A22b'), 'CheckDistinctOccurrences')[0][3][1], 2)
        self.assertEqual(calls(self.plan('A07a'), 'CheckDistinctOccurrences')[0][3][1], 4)

    def test_suppressed_parts_relations_are_not_read_back(self):
        plan = self.plan('A25b')
        mate = [c[0] for c in plan if c[2] == 'AddPlanar'][0]
        self.assertFalse([c for c in calls(plan, 'CheckJoint') if c[3][0] == '@' + mate])
        self.assertTrue([c for c in calls(self.plan('A25a'), 'CheckJoint') if c[3][0] == '@' + mate])

    def test_placements_carry_the_keys_flags(self):
        flat = array_items(calls(self.plan('A12a'), 'CheckPlacements')[0][3][1])
        self.assertEqual(len(flat), 3 * 14)
        rows = [flat[i:i + 14] for i in range(0, len(flat), 14)]
        self.assertEqual([r[:3] for r in rows], [[0, 0, 0], [60, 0, 0], [60, 0, 10]])
        self.assertEqual([r[12:] for r in rows], [[1, 0], [1, 1], [1, 0]])  # ring and pin turns are not scored
        # A20a/b: a rotated instance is scored on its box and probe points only
        self.assertEqual({tuple(r[12:]) for r in (lambda f: [f[i:i + 14] for i in range(0, len(f), 14)])(array_items(calls(self.plan('A20a'), 'CheckPlacements')[0][3][1]))}, {(0.0, 0.0)})
        # A25b: the suppressed pin is not listed (Solid Edge reads no placement for it)
        self.assertEqual(len(array_items(calls(self.plan('A25b'), 'CheckPlacements')[0][3][1])), 2 * 14)

    def test_probe_points_are_read_where_the_key_has_them(self):
        for design_id in ('A20a', 'A20b', 'A20c', 'A23c'):
            items = array_items(calls(self.plan(design_id), 'CheckProbes')[0][3][1])
            want = [float(v) for x, y, z, side in KEYS[design_id]['probes'] for v in (x, y, z, 1.0 if side == 'in' else 0.0)]
            self.assertEqual(items, want, design_id)
        self.assertEqual(calls(self.plan('A11a'), 'CheckProbes'), [])

    def test_a23_card_note_names_the_files_placed(self):
        notes = [c[3][0] for c in calls(self.plan('A23c'), 'CardNote')]
        self.assertEqual(notes, ['every part is already its own file link: placed from A23c-P01a.par and P16a.par'])

    def test_unmeasured_shapes_are_refused_not_built(self):
        d = copy.deepcopy(self.by_id['A21a'])
        d['ops'][2]['pattern']['direction'] = 'Z'
        from builders.gen.emit_solidedge import reason
        self.assertIn('+X or +Y', reason(d))
        d = copy.deepcopy(self.by_id['A26a'])
        d['ops'][0]['family_part']['members'] = ['Default', 'Short']
        self.assertIn('Family of Parts', reason(d))


class PlacementOracleTests(unittest.TestCase):
    """The mock's placement oracle (plain part assemblies): a wrong placement or count fails the design."""

    def run_plan(self, design):
        app = Application()
        with tempfile.TemporaryDirectory(dir=os.environ.get('TMPDIR')) as folder:
            app.folder = Path(folder)
            for part in ('P01a', 'P02a', 'P16a'):
                (app.folder / (part + '.par')).write_text('recording fixture')
            doc = Node(app, 'Document')
            execute(assembly_plan(design), doc, ['', 0])

    def design(self, design_id):
        return copy.deepcopy([d for d in core.iter_recipes(core.load_spec('solidedge')) if d['id'] == design_id][0])

    def test_the_recipes_placement_passes(self):
        self.run_plan(self.design('A11a'))
        self.run_plan(self.design('A11b'))

    def test_a_part_one_millimetre_off_fails(self):
        d = self.design('A11a')
        d['ops'][1]['insert']['at'] = [41, 0, 0]
        with self.assertRaisesRegex(RuntimeError, r'no part placed at t=\[40'):
            self.run_plan(d)

    def test_a_wrong_turn_fails(self):
        d = self.design('A11a')
        d['ops'][1]['insert']['turn'] = {'axis': 'Z', 'deg': -90}
        with self.assertRaisesRegex(RuntimeError, 'no part placed'):
            self.run_plan(d)

    def test_an_extra_part_fails(self):
        d = self.design('A11a')
        d['ops'].append(copy.deepcopy(d['ops'][1]));d['ops'][-1]['insert']['name'] = 'block3'
        with self.assertRaisesRegex(RuntimeError, '3 part placements, expected 2'):
            self.run_plan(d)


if __name__ == '__main__':
    unittest.main()
