"""Onshape assemblies (A01 to A26): the calls the builder makes against the recording mock, the placement check and the clean-up.

The mock keeps the placements that were posted and does not solve mates, so these tests certify the dispatch, the call order, the
fields sent and the checks; the field names themselves are confirmed by the first assembly sitting (docs/onshape.md)."""
import importlib.util
import json
import math
import shutil
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'gen'))
sys.path.insert(0, str(ROOT / 'mock'))

from emit_onshape import designs, assembly_key  # noqa: E402
from onshape_com import Application  # noqa: E402

_spec = importlib.util.spec_from_file_location('build_onshape_assemblies', ROOT / 'dist' / 'onshape' / 'build_onshape.py')
runtime = importlib.util.module_from_spec(_spec)
_spec.loader.exec_module(runtime)

SPEC = json.loads((ROOT / 'spec' / 'recipes' / 'onshape.json').read_text(encoding='utf-8'))
KEYS = json.loads((ROOT.parent / 'expect.json').read_text(encoding='utf-8'))['assemblies']
ROWS = {d['id']: d for d in designs(SPEC)}

SCRIPTED = ['A01a', 'A01b', 'A01c', 'A01d', 'A01e', 'A02a', 'A02b', 'A03a', 'A03b', 'A05a', 'A05b', 'A11a', 'A11b', 'A11c', 'A12a',
            'A12b', 'A12c', 'A13a', 'A13b', 'A14a', 'A14b', 'A14c', 'A15a', 'A15b', 'A15c', 'A17a', 'A17b', 'A18a', 'A18b', 'A18c',
            'A19a', 'A19b', 'A19c', 'A25a', 'A25b', 'A25c', 'A25d']
# design id -> a phrase of the reason it is not scripted
NOT_SCRIPTED = {'A04a': 'angle', 'A04b': 'angle', 'A06a': 'tangent', 'A06b': 'tangent', 'A07a': 'pattern', 'A07b': 'pattern',
                'A08a': 'model states', 'A08b': 'model states', 'A09a': 'view representations', 'A09b': 'view representations',
                'A10a': 'appearance', 'A10b': 'appearance', 'A16a': 'slider', 'A16b': 'slider', 'A16c': 'slider',
                'A20a': 'Mirror', 'A20b': 'Mirror', 'A20c': 'Mirror', 'A21a': 'Pattern', 'A21b': 'Pattern', 'A21c': 'Pattern',
                'A22a': 'Pattern', 'A22b': 'Pattern', 'A23a': 'linked', 'A23b': 'virtual', 'A23c': 'references',
                'A24a': 'flexible', 'A24b': 'flexible', 'A26a': 'configuration', 'A26b': 'configuration'}


class Recorder(Application):
    """The mock, recording every feature posted to any element and the Part Studios created."""

    def __init__(self, design):
        super().__init__(design)
        self.features = []

    def call(self, method, path, query=None, body=None):
        if path.endswith('/features') and method == 'POST':
            self.features.append(body['feature'])
        status, out = super().call(method, path, query, body)
        if status == 429:  # as the real client does: a 429 raises Throttled and the run stops
            raise runtime.throttle_error(method, path, 429, '82800')
        return status, out


def mock_for(ids):
    """A mock whose components are those of every design in `ids` (a run builds several designs against one document)."""
    components = {}
    for i in ids:
        components.update(ROWS[i].get('components') or {})
    return Recorder(dict(ROWS[ids[0]], components=components))


def leftovers_in(out):
    path = Path(out) / 'leftovers.json'
    return json.loads(path.read_text()) if path.is_file() else []


def run_designs(ids, client=None, folder=None):
    """(rows, client, run.log); client.leftovers is what leftovers.json holds after the run (`folder` keeps it for a next run)."""
    client = client or mock_for(ids)
    with tempfile.TemporaryDirectory() as scratch:
        out = folder or scratch
        rows = runtime.run(client, out, designs=[ROWS[i] for i in ids])
        log = sorted(Path(out).glob('*/run.log'))[-1].read_text()
        client.leftovers = leftovers_in(out)
    return rows, client, log


def build(design_id, client=None):
    rows, client, log = run_designs([design_id], client)
    return rows[0], client, log


def kinds(client):
    return [k for k, _ in client.asm_log]


def bodies(client, kind):
    return [b for k, b in client.asm_log if k == kind]


def params(feature):
    return {p['parameterId']: p for p in feature['parameters']}


def connectors(client):
    return [f for f in client.features if f['featureType'] == 'mateConnector']


def mates(client):
    return [f for f in client.features if f['featureType'] == 'mate']


def top_instances(client):
    """The instances of the top Assembly (the last one made), in insertion order."""
    asm = client.assemblies[[e for e in client.made if e in client.assemblies][-1]]
    return list(asm['instances'].values())


class SpecTest(unittest.TestCase):
    def test_every_booklet_row_is_in_the_spec_and_scripted_or_reasoned(self):
        rows = [i for i in ROWS if i[0] == 'A']
        self.assertEqual(sorted(rows), sorted(SCRIPTED + list(NOT_SCRIPTED)))
        for design_id in SCRIPTED:
            self.assertNotIn('not_scripted', ROWS[design_id], design_id)
        for design_id, phrase in NOT_SCRIPTED.items():
            self.assertIn(phrase, ROWS[design_id]['not_scripted'], design_id)

    def test_a_row_that_is_not_scripted_builds_nothing_and_says_why(self):
        for design_id, phrase in NOT_SCRIPTED.items():
            row, client, _ = build(design_id)
            self.assertEqual(row['status'], 'not_scripted', design_id)
            self.assertIn(phrase, row['error'], design_id)
            self.assertEqual(client.asm_log, [], design_id)
            self.assertEqual(row['build_calls'], 0, design_id)

    def test_the_answer_key_is_in_the_row_for_a11_and_up_and_derived_below(self):
        for design_id in SCRIPTED:
            self.assertEqual('assembly_key' in ROWS[design_id], design_id in KEYS, design_id)
            if design_id in KEYS:
                self.assertEqual([i['path'] for i in ROWS[design_id]['assembly_key']['instances']],
                                 [i['path'] for i in KEYS[design_id]['instances']])
        self.assertIsNone(assembly_key('A01a'))

    def test_a_component_that_is_not_scripted_makes_the_assembly_not_scripted(self):
        ops = [{'type': 'assembly', 'insert': {'recipe': 'P15a', 'name': 'x', 'at': [0, 0, 0], 'grounded': True}}]
        why = runtime.static_reason(ops, {'P15a': {'ops': ROWS['P15a']['ops'], 'expect': {}}})
        self.assertTrue(why.startswith('component P15a: appearance'), why)
        self.assertIn('not a part recipe', runtime.static_reason(ops, {}))

    def test_a_row_carries_the_parts_it_places_and_nothing_else(self):
        self.assertEqual(sorted(ROWS['A12a']['components']), ['P01a', 'P02a', 'P16a'])
        self.assertEqual(sorted(ROWS['A11a']['components']), ['P01a'])
        self.assertNotIn('components', ROWS['P01a'])


class RotationTest(unittest.TestCase):
    def test_placements_the_recipe_states_are_the_answer_keys(self):
        """The turn convention (R = R(last) ... R(first), counter-clockwise about the world axes) and the nesting of a subassembly
        reproduce every key's translation and rotation, from the spec alone."""
        for design_id in SCRIPTED:
            if design_id not in KEYS:
                continue
            plan = runtime.parse_assembly(ROWS[design_id]['ops'])
            got = {i['path']: i for i in runtime.derive_key(plan)['instances']}
            want = {i['path']: i for i in KEYS[design_id]['instances']}
            self.assertEqual(sorted(got), sorted(want), design_id)
            for path, item in want.items():
                self.assertLess(max(abs(a - b) for a, b in zip(got[path]['t'], item['t'])), 1e-5, (design_id, path))
                if item.get('R_scored', True):
                    diff = max(abs(got[path]['R'][i][j] - item['R'][i][j]) for i in range(3) for j in range(3))
                    self.assertLess(diff, 1e-5, (design_id, path))

    def test_a_transform_round_trips_through_the_16_numbers(self):
        rot = runtime.rotation_of([{'axis': 'X', 'deg': 30}, {'axis': 'Z', 'deg': 90}])
        flat = runtime.transform_16(rot, [10.0, -20.0, 5.5])
        self.assertEqual(len(flat), 16)
        self.assertEqual(flat[3], 0.01)
        back, t = runtime.transform_parts(flat)
        self.assertLess(max(abs(back[i][j] - rot[i][j]) for i in range(3) for j in range(3)), 1e-9)
        self.assertEqual([round(c, 9) for c in t], [10.0, -20.0, 5.5])
        self.assertNotIn('-0.0', [str(v) for v in runtime.transform_16(runtime.axis_turn('Z', 180), [0, 0, 0])])


class PlacementTest(unittest.TestCase):
    def test_every_scripted_row_builds_and_passes_its_placement_check(self):
        for design_id in SCRIPTED:
            row, client, _ = build(design_id)
            self.assertEqual(row['status'], 'ok', (design_id, row['error']))
            self.assertTrue(row['placements'].startswith('pass ('), (design_id, row['placements']))
            self.assertEqual(client.deleted, [], design_id)

    def test_the_call_sequence_of_a_row_with_no_mate(self):
        row, client, _ = build('A11a')
        # block at the origin is not posted; block2 is turned and moved; block is fixed, block2 is not; then the read-back
        self.assertEqual(kinds(client), ['create_assembly', 'instances', 'instances', 'transforms', 'occurrences', 'occurrences', 'read'])
        [(move)] = bodies(client, 'transforms')
        self.assertEqual(move['isRelative'], False)
        rot, t = runtime.transform_parts(move['transform'])
        self.assertEqual([round(c, 6) for c in t], [40.0, 0.0, 0.0])
        self.assertEqual([round(c, 6) for c in rot[0]], [0.0, -1.0, 0.0])
        self.assertEqual([b['fixed'] for b in bodies(client, 'occurrences')], [True, False])
        self.assertEqual([i['type'] for i in top_instances(client)], ['Part Studio', 'Part Studio'])
        # one Part Studio holds P01a for both instances: document, assembly, Part Studio
        self.assertEqual(len(client.made), 2)

    def test_a_subassembly_is_an_assembly_element_inserted_as_an_instance(self):
        row, client, _ = build('A12a')
        self.assertEqual(kinds(client), ['create_assembly', 'instances', 'instances', 'transforms', 'occurrences',  # A12-sub
                                         'create_assembly', 'instances', 'instances', 'transforms', 'occurrences', 'occurrences',
                                         'read'])
        inserts = bodies(client, 'instances')
        self.assertEqual([b.get('isAssembly', False) for b in inserts], [False, False, False, True])
        self.assertEqual(inserts[-1]['elementId'], client.made[0])  # the subassembly is the first element made
        self.assertEqual(row['placements'], 'pass (3 instances read back, 0 suppressed not compared)')

    def test_two_levels_of_subassembly_and_a_turned_second_instance_of_one(self):
        row, client, _ = build('A13b')
        self.assertEqual(kinds(client).count('create_assembly'), 3)
        self.assertEqual(row['placements'], 'pass (6 instances read back, 0 suppressed not compared)')
        top = top_instances(client)
        self.assertEqual([i['type'] for i in top], ['Assembly', 'Assembly'])

    def test_state_of_the_instances(self):
        def flags(design_id, field):
            _, client, _ = build(design_id)
            return [i[field] for i in top_instances(client)]
        self.assertEqual(flags('A01a', 'fixed'), [True, False])
        self.assertEqual(flags('A01b', 'fixed'), [False, False])
        self.assertEqual(flags('A01c', 'fixed'), [True, True])
        self.assertEqual(flags('A01d', 'hidden'), [False, True])
        self.assertEqual(flags('A01e', 'suppressed'), [False, True])
        self.assertEqual(flags('A25b', 'suppressed'), [False, True, False])
        self.assertEqual(flags('A25c', 'suppressed'), [False, False, True])
        self.assertEqual(flags('A25d', 'suppressed'), [False, False, False])

    def test_the_ring_goes_off_to_the_side(self):
        _, client, _ = build('A01a')
        [move] = bodies(client, 'transforms')
        self.assertEqual([round(c, 6) for c in runtime.transform_parts(move['transform'])[1]], [70.0, 0.0, 0.0])

    def test_a_wrong_placement_fails_and_removes_what_was_made(self):
        class Shifted(Recorder):
            def call(self, method, path, query=None, body=None):
                if path.endswith('/occurrencetransforms'):
                    body['transform'][3] += 0.001  # one millimetre in x
                return super().call(method, path, query, body)
        client = Shifted(ROWS['A11a'])
        row, client, log = build('A11a', client)
        self.assertEqual(row['status'], 'failed')
        self.assertIn('placement check failed', row['error'])
        self.assertIn('block2: t = ', row['error'])
        self.assertEqual(sorted(client.deleted), sorted(client.made))
        self.assertEqual(client.assemblies, {})
        self.assertEqual(client.leftovers, [])

    def test_a_wrong_rotation_and_a_wrong_fixed_state_fail(self):
        problems = runtime.placement_problems(
            {'instances': [{'path': 'a', 't': [0, 0, 0], 'R': runtime.IDENTITY, 'grounded': True}]}, {'a': ['I1']},
            {('I1',): {'transform': runtime.transform_16(runtime.axis_turn('Z', 0.1), [0, 0, 0]), 'fixed': False}}, {})
        self.assertEqual(len(problems), 2, problems)
        self.assertIn('R = ', problems[0])
        self.assertIn('fixed is False', problems[1])

    def test_a_suppressed_instance_is_checked_by_its_state_not_its_place(self):
        key = {'instances': [{'path': 'a', 't': [9, 9, 9], 'R': runtime.IDENTITY, 'suppressed': True}]}
        self.assertEqual(runtime.placement_problems(key, {'a': ['I1']}, {}, {'I1': {'suppressed': True}}), [])
        self.assertEqual(len(runtime.placement_problems(key, {'a': ['I1']}, {}, {'I1': {'suppressed': False}})), 1)

    def test_a_tolerance_inside_bbox_abs_passes(self):
        item = {'path': 'a', 't': [1, 2, 3], 'R': runtime.IDENTITY}
        got = {('I1',): {'transform': runtime.transform_16(runtime.IDENTITY, [1 + runtime.BBOX_ABS / 2, 2, 3])}}
        self.assertEqual(runtime.placement_problems({'instances': [item]}, {'a': ['I1']}, got, {}), [])
        got = {('I1',): {'transform': runtime.transform_16(runtime.IDENTITY, [1 + runtime.BBOX_ABS * 2, 2, 3])}}
        self.assertEqual(len(runtime.placement_problems({'instances': [item]}, {'a': ['I1']}, got, {})), 1)


class MateTest(unittest.TestCase):
    def test_a_face_mate_is_a_planar_mate_between_two_connectors_with_the_offset_on_the_moving_one(self):
        for design_id, offset in (('A02a', None), ('A02b', '5.0 mm')):
            row, client, _ = build(design_id)
            self.assertEqual(row['status'], 'ok', row['error'])
            a, b = connectors(client)
            self.assertEqual(params(a).get('translationZ', {}).get('expression'), offset, design_id)
            self.assertNotIn('translationZ', params(b))
            [mate] = mates(client)
            self.assertEqual((mate['btType'], mate['mateType'], mate['suppressed']), ('BTMMate-64', 'PLANAR', False))
            self.assertEqual(kinds(client)[-4:], ['connector', 'connector', 'mate', 'read'])
            # each connector is on the instance of its part, at the face the selector found in that part's Part Studio
            query = params(a)['originQuery']['queries'][0]
            self.assertEqual(query['btType'], 'BTMInferenceQueryWithOccurrence-1083')
            self.assertEqual(len(query['path']), 1)
            self.assertTrue(query['deterministicIds'] and all(isinstance(i, str) for i in query['deterministicIds']))
            self.assertNotEqual(query['path'], params(b)['originQuery']['queries'][0]['path'])
            # the mate names the two connector features by the entities they created
            queries = params(mate)['matedEntities']['queries']
            self.assertEqual(len(queries), 2)

    def test_a_flush_mate_flips_the_moving_connector(self):
        _, client, _ = build('A03b')
        a, b = connectors(client)
        self.assertTrue(params(a)['flipPrimary']['value'])
        self.assertFalse(params(b)['flipPrimary']['value'])
        self.assertEqual(params(a)['translationZ']['expression'], '5.0 mm')
        _, client, _ = build('A02a')
        self.assertFalse(params(connectors(client)[0])['flipPrimary']['value'])

    def test_an_insert_is_a_revolute_mate_on_circular_edges(self):
        for design_id, offset in (('A05a', None), ('A05b', '2.0 mm')):
            row, client, _ = build(design_id)
            self.assertEqual(row['status'], 'ok', row['error'])
            [mate] = mates(client)
            self.assertEqual(mate['mateType'], 'REVOLUTE')
            self.assertEqual(params(connectors(client)[0]).get('translationZ', {}).get('expression'), offset)

    def test_a_suppressed_mate_is_posted_suppressed_and_the_pin_stays_where_it_was_placed(self):
        for design_id, suppressed in (('A25a', False), ('A25b', False), ('A25d', True)):
            row, client, _ = build(design_id)
            self.assertEqual(row['status'], 'ok', row['error'])
            self.assertEqual([m['suppressed'] for m in mates(client)], [suppressed], design_id)
            self.assertEqual(mates(client)[0]['name'], 'pin_top')

    def test_a_mate_is_not_compared_where_it_moves_a_part_of_a_row_with_no_key(self):
        plan = runtime.parse_assembly(ROWS['A02a']['ops'])
        by_path = {i['path']: i for i in runtime.derive_key(plan)['instances']}
        self.assertTrue(by_path['block']['t_scored'])
        self.assertFalse(by_path['ring']['t_scored'])
        self.assertEqual(by_path['ring']['t'], [70.0, 0.0, 0.0])
        self.assertEqual([by_path[n]['grounded'] for n in ('block', 'ring')], [True, False])


class JointTest(unittest.TestCase):
    def posed(self, client):
        """(t, R) of every transform posted, in order."""
        return [runtime.transform_parts(b['transform']) for b in bodies(client, 'transforms')]

    def test_a_joint_is_built_at_its_home_pose_then_moved_to_the_pose(self):
        # A15b: the block sits turned 30 degrees about Z; both parts start at the origin, the revolute mate is added, then it turns
        row, client, _ = build('A15b')
        self.assertEqual(kinds(client), ['create_assembly', 'instances', 'instances', 'occurrences', 'occurrences', 'connector',
                                         'connector', 'mate', 'transforms', 'read'])
        [(t, rot)] = [(t, r) for r, t in self.posed(client)]
        self.assertEqual([round(c, 9) for c in t], [0.0, 0.0, 0.0])
        self.assertAlmostEqual(rot[0][0], math.cos(math.radians(30)), places=9)
        self.assertEqual(mates(client)[0]['mateType'], 'REVOLUTE')
        # A15a is at its home pose already: no transform at all
        _, client, _ = build('A15a')
        self.assertEqual(bodies(client, 'transforms'), [])

    def test_planar_home_is_the_pose_without_its_slide_and_turn(self):
        _, client, _ = build('A18b')
        home, pose = self.posed(client)
        self.assertEqual([round(c, 6) for c in home[1]], [0.0, 0.0, 10.0])
        self.assertAlmostEqual(home[0][0][0], 1.0)
        self.assertEqual([round(c, 6) for c in pose[1]], [15.0, 5.0, 10.0])
        self.assertAlmostEqual(pose[0][0][0], math.cos(math.radians(30)), places=9)
        # the fixed block's connector sits where the moving part's origin is at home: 10 mm up its own Z
        fixed, moving = connectors(client)
        self.assertEqual(params(fixed)['translationZ']['expression'], '10.0 mm')
        self.assertEqual(params(fixed)['originQuery']['queries'][0]['inferenceType'], 'POINT')
        self.assertNotIn('translationZ', params(moving))
        self.assertEqual(mates(client)[0]['mateType'], 'PLANAR')

    def test_cylindrical_home_is_the_pose_without_its_travel(self):
        _, client, _ = build('A17b')
        [pose] = self.posed(client)  # the home pose (travel 0, no turn) is the origin: nothing to post
        self.assertEqual([round(c, 6) for c in pose[1]], [0.0, 0.0, 35.0])
        self.assertAlmostEqual(pose[0][0][0], math.cos(math.radians(45)), places=9)
        p = params(mates(client)[0])
        self.assertEqual((p['minimumOffset']['expression'], p['maximumOffset']['expression']), ('0.0 mm', '40.0 mm'))
        self.assertNotIn('minimumRotation', p)

    def test_limits_of_each_kind_of_joint(self):
        p = params(mates(build('A15a')[1])[0])
        self.assertTrue(p['limitsEnabled']['value'])
        self.assertEqual((p['minimumRotation']['expression'], p['maximumRotation']['expression']), ('-45.0 deg', '90.0 deg'))
        p = params(mates(build('A18a')[1])[0])
        self.assertEqual((p['minimumOffsetX']['expression'], p['maximumOffsetX']['expression']), ('-20.0 mm', '20.0 mm'))
        self.assertEqual((p['minimumOffsetY']['expression'], p['maximumOffsetY']['expression']), ('-20.0 mm', '20.0 mm'))
        self.assertEqual((p['minimumRotation']['expression'], p['maximumRotation']['expression']), ('-90.0 deg', '90.0 deg'))
        p = params(mates(build('A19c')[1])[0])
        self.assertEqual(p['maximumConeAngle']['expression'], '45.0 deg')
        self.assertNotIn('minimumConeAngle', p)
        self.assertNotIn('limitsEnabled', params(mates(build('A19a')[1])[0]))
        self.assertNotIn('limitsEnabled', params(mates(build('A14a')[1])[0]))

    def test_a_rigid_joint_carries_its_offset_and_turn_on_the_fixed_connector(self):
        for design_id, expect in (('A14a', {'translationZ': '10.0 mm'}),
                                  ('A14b', {'translationX': '5.0 mm', 'translationZ': '10.0 mm'}),
                                  ('A14c', {'translationZ': '10.0 mm', 'rotation': '180.0 deg'})):
            row, client, _ = build(design_id)
            self.assertEqual(row['status'], 'ok', row['error'])
            fixed, moving = connectors(client)
            got = params(fixed)
            self.assertEqual({k: got[k]['expression'] for k in ('translationX', 'translationY', 'translationZ', 'rotation') if k in got},
                             expect, design_id)
            self.assertFalse({'translationX', 'translationY', 'translationZ', 'rotation'} & set(params(moving)), design_id)
            self.assertEqual(mates(client)[0]['mateType'], 'FASTENED')
            self.assertAlmostEqual(self.posed(client)[0][1][2], 10.0)

    def test_a_ball_joint_is_homed_without_its_tilt(self):
        _, client, _ = build('A19b')
        [pose] = [p for p in self.posed(client) if abs(p[0][1][1] - 1.0) > 1e-6]
        self.assertAlmostEqual(pose[0][1][1], math.cos(math.radians(30)), places=9)
        self.assertEqual(mates(client)[0]['mateType'], 'BALL')

    def test_origin_connectors_use_the_part_studio_origin_found_once_per_studio(self):
        _, client, _ = build('A15a')
        evaluations = [m for m, p in client.log if p.endswith('/featurescript')]
        self.assertGreaterEqual(len(evaluations), 4)  # two parts measured, two origins resolved
        a, b = connectors(client)
        self.assertEqual([len(params(c)['originQuery']['queries'][0]['deterministicIds']) for c in (a, b)], [1, 1])

    def test_a_slider_along_x_is_refused_before_any_call(self):
        row, client, _ = build('A16b')
        self.assertEqual(row['status'], 'not_scripted')
        self.assertIn('slider joint runs along the X axis', row['error'])
        self.assertEqual(client.asm_log, [])

    def test_a_joint_whose_moving_part_is_grounded_is_refused(self):
        ops = json.loads(json.dumps(ROWS['A15a']['ops']))
        ops[1]['insert']['grounded'] = True
        with self.assertRaisesRegex(runtime.NotScripted, 'moves a grounded part'):
            runtime.parse_assembly(ops)


class CleanUpTest(unittest.TestCase):
    def test_a_mate_that_fails_removes_every_element_the_design_made(self):
        client = mock_for(['A25a'])
        client.fail('mate', 400)
        row, client, log = build('A25a', client)
        self.assertEqual(row['status'], 'failed')
        self.assertIn('adding pin_top failed (400)', row['error'])
        self.assertIn("sent fields ['btType', 'featureType', 'mateType', 'name', 'parameters', 'suppressed', 'parameters=matedEntities']",
                      row['error'])
        made = client.made
        self.assertEqual(len(made), 4)  # the assembly and three Part Studios
        self.assertEqual(sorted(client.deleted), sorted(made))
        self.assertEqual(client.deleted[0], made[0])  # the assembly goes first, then the Part Studios newest first
        self.assertEqual(client.deleted[1:], made[:0:-1])
        self.assertEqual((client.assemblies, client.studios), ({}, {}))
        self.assertEqual(client.leftovers, [])
        self.assertNotIn('left in the document', log)

    def test_every_endpoint_that_fails_is_cleaned_up_after(self):
        for endpoint in ('instances', 'transforms', 'occurrences', 'connector', 'mate', 'read', 'create_assembly'):
            design_id = 'A15b' if endpoint in ('connector', 'mate') else 'A11a' if endpoint != 'occurrences' else 'A01a'
            client = mock_for([design_id])
            client.fail(endpoint, 500)
            row, client, _ = build(design_id, client)
            self.assertEqual(row['status'], 'failed', endpoint)
            self.assertEqual(client.assemblies, {}, endpoint)
            self.assertEqual(client.studios, {}, endpoint)
            self.assertEqual(sorted(client.deleted), sorted(client.made), endpoint)

    def test_a_part_studio_that_fails_while_building_a_component_is_removed_with_the_rest(self):
        client = mock_for(['A12a'])
        client.fail('create_part_studio', 500, times=None)  # no Part Studio can be made
        row, client, _ = build('A12a', client)
        self.assertEqual(row['status'], 'failed')
        self.assertIn('creating the Part Studio P01a failed (500)', row['error'])
        self.assertEqual(sorted(client.deleted), sorted(client.made))
        self.assertEqual(client.leftovers, [])

    def test_a_failed_design_does_not_leave_its_part_studios_to_the_next_one(self):
        client = mock_for(['A25a', 'A25b'])
        client.fail('mate', 400)
        rows, client, _ = run_designs(['A25a', 'A25b'], client)
        self.assertEqual([r['status'] for r in rows], ['failed', 'ok'])
        self.assertEqual(sum(1 for m, p in client.log if m == 'POST' and p.endswith('/w/' + 'w' * 24)
                             and p.startswith('/partstudios/')), 6)

    def test_a_design_reuses_the_part_studios_an_earlier_design_built(self):
        rows, client, _ = run_designs(['A11a', 'A11b', 'A11c'])
        self.assertEqual([r['status'] for r in rows], ['ok'] * 3)
        studios = [1 for m, p in client.log if m == 'POST' and p.startswith('/partstudios/') and p.endswith('/w/' + 'w' * 24)]
        self.assertEqual(len(studios), 1)
        self.assertEqual(client.deleted, [])

    def test_the_documents_own_part_studio_goes_to_the_first_part_design(self):
        client = Recorder(dict(ROWS['P01a'], components=ROWS['A11a']['components']))
        rows, client, _ = run_designs(['A11a', 'P01a'], client)
        self.assertEqual([r['status'] for r in rows], ['ok', 'ok'])
        self.assertEqual(rows[1]['element'], 'e' * 24)
        self.assertNotEqual(rows[0]['element'], 'e' * 24)


class StopTest(unittest.TestCase):
    def test_a_429_stops_the_whole_run_and_leaves_its_elements_in_leftovers_json(self):
        client = mock_for(['A11a', 'A11b'])
        client.fail('instances', 429)
        rows, client, log = run_designs(['A11a', 'A11b'], client)
        self.assertEqual(len(rows), 1)
        self.assertEqual(rows[0]['status'], 'failed')
        self.assertRegex(rows[0]['error'], r'^Onshape throttled POST .*\(status 429, Retry-After 82800\); stopping this run')
        self.assertEqual([m for m, _ in client.log if m == 'DELETE'], [])
        self.assertEqual(client.deleted, [])
        self.assertEqual(sorted(e['element'] for e in client.leftovers), sorted(client.made))
        self.assertEqual(len(client.leftovers), 2)  # the Assembly A11a and the Part Studio P01a
        self.assertEqual({e['design'] for e in client.leftovers}, {'A11a'})
        self.assertIn('A11a left in the document: ', log)

    def test_a_throttle_mid_assembly_and_the_next_run_deletes_those_elements_first(self):
        folder = tempfile.mkdtemp(prefix='onshape-assemblies-')
        self.addCleanup(shutil.rmtree, folder, True)
        client = mock_for(['A25a'])
        client.fail('mate', 429)
        rows, client, _ = run_designs(['A25a'], client, folder)
        self.assertEqual(rows[0]['status'], 'failed')
        self.assertIn('Onshape throttled', rows[0]['error'])
        pending = client.leftovers
        self.assertEqual(len(pending), 4)  # the Assembly and the three Part Studios, recorded as each was created
        self.assertEqual(client.deleted, [])
        second = mock_for(['A11a'])
        rows, second, _ = run_designs(['A11a'], second, folder)
        self.assertEqual(rows[0]['status'], 'ok', rows[0]['error'])
        deletes = [p for m, p in second.log[:4] if m == 'DELETE']
        self.assertEqual(deletes, ['/elements/d/%s/w/%s/e/%s' % (e['document'], e['workspace'], e['element']) for e in pending])
        self.assertEqual([m for m, _ in second.log[:4]], ['DELETE'] * 4)
        self.assertEqual(second.leftovers, [])

    def test_a_success_releases_its_elements_from_leftovers_json(self):
        rows, client, _ = run_designs(['A11a'])
        self.assertEqual(rows[0]['status'], 'ok')
        self.assertEqual(client.leftovers, [])
        self.assertEqual(client.deleted, [])

    def test_a_429_while_cleaning_up_stops_the_run_and_keeps_the_rest_listed(self):
        client = mock_for(['A11a'])
        client.fail('transforms', 500)
        client.fail('delete', 429)
        rows, client, log = run_designs(['A11a', 'A11b'], client)
        self.assertEqual(len(rows), 1)  # the 429 of the clean-up stops the run
        self.assertEqual(rows[0]['status'], 'failed')
        self.assertIn('cleanup: Onshape throttled DELETE', rows[0]['error'])
        self.assertEqual(len(client.leftovers), 2)
        self.assertIn('left in the document', log)

    def test_the_call_budget_stops_the_run_without_clean_up(self):
        class Budget(Recorder):
            def call(self, method, path, query=None, body=None):
                if self.calls >= 8:
                    raise runtime.BudgetExceeded('API call budget of 8 reached')
                return super().call(method, path, query, body)
        client = Budget(dict(ROWS['A11a']))
        rows, client, log = run_designs(['A11a', 'A11b'], client)
        self.assertEqual(len(rows), 1)
        self.assertIn('budget of 8', rows[0]['error'])
        self.assertEqual(client.deleted, [])
        self.assertTrue(client.leftovers)
        self.assertIn('left in the document', log)

    def test_an_earlier_designs_shared_part_studio_survives_a_later_failure(self):
        class SecondFails(Recorder):
            def call(self, method, path, query=None, body=None):
                if method == 'POST' and path.endswith('/instances') and len(self.made) == 3:  # A11b's Assembly is the third element
                    return 500, {'message': 'mock failure'}
                return super().call(method, path, query, body)
        client = SecondFails(dict(ROWS['A11a'], components=ROWS['A11a']['components']))
        rows, client, _ = run_designs(['A11a', 'A11b'], client)
        self.assertEqual([r['status'] for r in rows], ['ok', 'failed'])
        self.assertEqual(len(client.made), 3)  # A11a's Assembly and Part Studio P01a, then A11b's Assembly (P01a reused)
        self.assertEqual(client.deleted, [client.made[2]])  # only what A11b made; P01a stays for the later designs
        self.assertEqual(client.leftovers, [])

    def test_the_real_client_raises_throttled_on_429(self):
        self.assertTrue(issubclass(runtime.Throttled, Exception))
        self.assertFalse(hasattr(runtime, 'RateLimited'))
        self.assertFalse(hasattr(runtime, 'stop_if_limited'))


class StaticTest(unittest.TestCase):
    def test_what_a_constraint_or_op_the_builder_does_not_script_says(self):
        for ops, phrase in (([{'type': 'assembly', 'pattern': {}}], 'Pattern feature'),
                            ([{'type': 'assembly', 'insert': {'recipe': 'P01a', 'external': True}}], 'linked'),
                            ([{'type': 'assembly', 'insert': {'recipe': 'P01a', 'at': 'nowhere'}}], 'placement'),
                            ([{'type': 'assembly', 'component': 'ghost', 'grounded': True}], 'before it is inserted'),
                            ([{'type': 'assembly', 'insert': {'assembly': 'sub'}}], 'before it is built')):
            with self.assertRaisesRegex(runtime.NotScripted, phrase):
                runtime.parse_assembly(ops)

    def test_a_subassembly_may_insert_the_one_built_before_it(self):
        plan = runtime.parse_assembly(ROWS['A13a']['ops'])
        self.assertEqual([f for f, _ in plan['subs']], ['A13-pair', 'A13-mid'])
        self.assertEqual([i['kind'] for i in plan['subs'][1][1]['inserts']], ['part', 'sub'])


if __name__ == '__main__':
    unittest.main()
