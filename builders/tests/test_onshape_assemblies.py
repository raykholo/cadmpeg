"""Onshape assemblies (A01 to A26): the calls the builder makes against the recording mock, the placement check and the clean-up.

The mock keeps the placements that were posted and does not solve mates, so these tests certify the dispatch, the call order, the
fields sent and the checks; the field names themselves are confirmed by the first assembly sitting (docs/onshape.md)."""
import contextlib
import importlib.util
import io
import json
import math
import shutil
import stat
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path
from unittest import mock

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'gen'))
sys.path.insert(0, str(ROOT / 'mock'))

from emit_onshape import designs, assembly_key  # noqa: E402
from onshape_com import Application, compose, IDENTITY_16  # noqa: E402

_spec = importlib.util.spec_from_file_location('build_onshape_assemblies', ROOT / 'dist' / 'onshape' / 'build_onshape.py')
runtime = importlib.util.module_from_spec(_spec)
_spec.loader.exec_module(runtime)

SPEC = json.loads((ROOT / 'spec' / 'recipes' / 'onshape.json').read_text(encoding='utf-8'))
KEYS = json.loads((ROOT.parent / 'expect.json').read_text(encoding='utf-8'))['assemblies']
ROWS = {d['id']: d for d in designs(SPEC)}

SCRIPTED = ['A16a', 'A16b', 'A16c', 'A20a', 'A20b', 'A20c', 'A26a', 'A26b', 'A22a', 'A22b', 'A21a', 'A21b', 'A21c', 'A23a', 'A23c', 'A06a', 'A06b', 'A07a', 'A07b', 'A10a', 'A10b', 'A01a', 'A01b', 'A01c', 'A01d', 'A01e', 'A02a', 'A02b', 'A03a', 'A03b', 'A05a', 'A05b', 'A11a', 'A11b', 'A11c', 'A12a',
            'A12b', 'A12c', 'A13a', 'A13b', 'A14a', 'A14b', 'A14c', 'A15a', 'A15b', 'A15c', 'A17a', 'A17b', 'A18a', 'A18b', 'A18c',
            'A19a', 'A19b', 'A19c', 'A25a', 'A25b', 'A25c', 'A25d', 'A27a']  # A27a adds nested Pair placements.
# design id -> a phrase of the reason it is not scripted
NOT_SCRIPTED = {'A04a': 'angle', 'A04b': 'angle',
                'A08a': 'model states', 'A08b': 'model states', 'A09a': 'view representations', 'A09b': 'view representations',
                'A23b': 'virtual',
                'A24a': 'flexible', 'A24b': 'flexible'}


class Recorder(Application):
    """The mock, recording every feature posted to any element and the Part Studios created."""

    def __init__(self, design):
        super().__init__(design)
        self.features = []
        self.assembly_feature_posts = []

    def call(self, method, path, query=None, body=None):
        if path.endswith('/features') and method == 'POST':
            self.features.append(body['feature'])
        status, out = super().call(method, path, query, body)
        if '/assemblies/' in path and path.endswith('/features') and method == 'POST':
            self.assembly_feature_posts.append((path, body['feature'], status, out))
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


@contextlib.contextmanager
def output_scratch():
    # Random temporary names can contain an account name by chance. Select a
    # permitted fixture path without bypassing the builder's privacy guard.
    from unittest.mock import patch
    # Offline mock outputs must stay in the lane even when it is under HOME.
    with tempfile.TemporaryDirectory() as scratch, patch.object(runtime, "require_output_outside_profile"):
        yield scratch



def run_designs(ids, client=None, folder=None):
    """(rows, client, run.log); client.leftovers is what leftovers.json holds after the run (`folder` keeps it for a next run)."""
    client = client or mock_for(ids)
    with output_scratch() as scratch:
        out = folder or scratch
        from unittest.mock import patch
        refusal = runtime.output_refusal
        with patch.object(runtime, "output_refusal",
                          side_effect=lambda path: None if str(path) == str(out) else refusal(path)):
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
    return [c for path, f, status, out in client.assembly_feature_posts for c in
            (f.get('mateConnectors', []) if f['featureType'] == 'mate' else
             [f] if f['featureType'] == 'mateConnector' else [])]


def mates(client):
    return [f for f in client.features if f['featureType'] == 'mate']


def top_instances(client):
    """The instances of the top Assembly (the last one made), in insertion order."""
    asm = client.assemblies[[e for e in client.made if e in client.assemblies][-1]]
    return list(asm['instances'].values())


class SpecTest(unittest.TestCase):
    def test_every_booklet_row_is_in_the_spec_and_scripted_or_reasoned(self):
        # A27b is the Pin helper part, rather than an assembly.
        rows = [i for i in ROWS if i[0] == 'A' and i != 'A27b']
        self.assertEqual(sorted(rows), sorted(SCRIPTED + list(NOT_SCRIPTED)))
        for design_id in SCRIPTED:
            self.assertNotIn('not_scripted', ROWS[design_id], design_id)
        for design_id, phrase in NOT_SCRIPTED.items():
            self.assertIn(phrase, ROWS[design_id]['not_scripted'], design_id)

    def test_a_reason_names_a_builder_limit_and_not_an_onshape_one(self):
        angle = ROWS['A04a']['not_scripted']
        self.assertIn('five degrees of freedom', angle)
        self.assertIn('rotationType', angle)
        self.assertNotIn('only the limit', angle)
        for design_id in NOT_SCRIPTED:
            why = ROWS[design_id]['not_scripted']
            for claim in ('Onshape has no', 'an Onshape assembly has no', 'always follows', 'a fixed relation by type'):
                self.assertNotIn(claim, why, design_id)

    def test_assembly_schema_evidence(self):
        cache = json.loads((ROOT / 'tests/onshape_assembly_featurespecs.json').read_text())
        specs = {f['featureType']: f for f in cache['featureSpecs']}
        for kind, fields in [('geometryMate', ['firstEntityQuery', 'secondEntityQuery', 'autoExtend', 'flipAlignment']),
                             ('pattern', ['seeds', 'direction', 'distance', 'instanceCount']),
                             ('mate', ['rotationType', 'rotation'])]:
            self.assertTrue(set(fields) <= {p['parameterId'] for p in specs[kind]['parameters']})

    def test_mirror_payload_and_placement(self):
        for rid, axis, offset, corner in [('A20a', 0, 20, [30, 15, 5]),
                                          ('A20b', 1, 40, [10, 65, 5])]:
            row, client, _ = build(rid)
            self.assertEqual(row['status'], 'ok', row['error'])
            feature = next(f for f in client.features if f['featureType'] == 'assemblyMirror')
            self.assertEqual(set(params(feature)), {'seedInstances', 'mirrorPlane', 'actionTypeArray'})
            p = params(feature)
            seed = p['seedInstances']['queries'][0]['path'][0]
            self.assertEqual(p['seedInstances'], runtime.occurrence_parameter('seedInstances', [seed], []))
            self.assertEqual(p['mirrorPlane']['btType'], 'BTMParameterQueryWithOccurrenceList-67')
            self.assertEqual(p['mirrorPlane']['queries'][0]['btType'], 'BTMFeatureQueryWithOccurrence-157')
            self.assertEqual(p['actionTypeArray'], runtime.array('actionTypeArray', [[
                {'btType': 'BTMParameterString-149', 'parameterId': 'seedInstanceKey', 'value': seed},
                runtime.enum('actionType', 'Mirror action type', 'COPY_AND_TRANSFORM'),
                runtime.enum('placementType', 'Mirror placement type', 'ORIGIN_' + ('YZ', 'ZX')[axis]),
                {'btType': 'BTMParameterReferencePartStudio-3302', 'parameterId': 'elementReference',
                 'configuration': []}]]))
            assembly = next(iter(client.assemblies.values()))
            copies = [i for i in assembly['instances'].values() if i['id'] != seed]
            self.assertEqual(len(copies), 1)
            transform = copies[0]['transform']
            point = [sum(transform[4*i+j] * [10, 15, 5][j] for j in range(3)) +
                     1000 * transform[4*i+3] for i in range(3)]
            self.assertEqual(point, corner)
            # A copy at the wrong plane must fail even though A20 does not score R/t.
            # Placement validation is also pinned independently of the mock geometry.
            key = {'instances': [{'path': 'fillet_m', 'R': [[-1,0,0],[0,1,0],[0,0,1]],
                                  't': [40,0,0]}]}
            self.assertTrue(runtime.placement_problems(key, {'fillet_m': ['copy']},
                {('copy',): {'transform': runtime.transform_16(runtime.IDENTITY, [0,0,0])}}, {}))

    def test_mirrored_new_part_studio_payload_insert_and_key(self):
        row, client, _ = build('A20c')
        self.assertEqual(row['status'], 'ok', row['error'])
        # The new element: a Part Studio named for the mirrored part, built from the seed recipe, then mirrored.
        studios = {eid: s for eid, s in client.studios.items() if s.design.get('id') == 'P04a-mirrored'}
        self.assertEqual(len(studios), 1)
        eid, studio = next(iter(studios.items()))
        self.assertEqual(studio.mirrored, {'body': 'body1', 'axis': 0})
        self.assertIn(('POST', '/partstudios/d/%s/w/%s' % ('d' * 24, 'w' * 24)), client.log)
        mirror = next(f for f in client.features if f['featureType'] == 'mirror')
        self.assertEqual(mirror, {'btType': 'BTMFeature-134', 'featureType': 'mirror', 'name': 'Mirror P04a-mirrored',
                                  'parameters': [runtime.enum('patternType', 'MirrorType', 'PART'),
                                                 runtime.qlist('entities', [runtime.ids_query(['body0'])]),
                                                 runtime.qlist('mirrorPlane', [runtime.ids_query(client.plane_ids['YZ'])]),
                                                 runtime.enum('operationType', 'NewBodyOperationType', 'NEW')]})
        # No assembly Mirror feature: the opposite hand is its own part, not an instance of the seed.
        self.assertFalse([f for f in client.features if f['featureType'] == 'assemblyMirror'])
        inserts = bodies(client, 'instances')
        self.assertEqual(inserts[-1], {'documentId': 'd' * 24, 'elementId': eid, 'partId': 'body1', 'isWholePartStudio': False,
                                       'isFixed': False, 'isHidden': False, 'isSuppressed': False})
        instances = top_instances(client)
        self.assertEqual([i['type'] for i in instances], ['Part Studio', 'Part'])
        self.assertEqual(instances[1]['elementId'], eid)
        self.assertEqual(instances[1]['transform'], runtime.transform_16(runtime.IDENTITY, [40.0, 0.0, 0.0]))
        self.assertNotEqual(instances[0]['elementId'], eid)
        # The answer key the recipe states agrees with the booklet's (expect.json): t (40, 0, 0), a proper identity R.
        plan = runtime.analyse_assembly(ROWS['A20c']['ops'], ROWS['A20c']['components'])
        derived = {i['path']: i for i in runtime.derive_key(plan)['instances']}
        for item in KEYS['A20c']['instances']:
            self.assertEqual(derived[item['path']]['part'], item['part'])
            self.assertEqual(derived[item['path']]['t'], item['t'])
            self.assertEqual(derived[item['path']]['R'], item['R'])
        self.assertTrue(derived['fillet_m']['mirrored_part'])
        self.assertEqual(ROWS['A20c']['assembly_key']['instances'][1]['part'], 'P04a-mirrored')

    def test_mirrored_part_pose_reflects_a_turned_seed(self):
        mirror = {'plane': {'normal': 'Y', 'offset': 40}}
        turn = runtime.axis_turn('Z', 90)
        rot, at = runtime.mirrored_part_pose(mirror, turn, [5.0, 10.0, 0.0])
        self.assertEqual(at, [5.0, 70.0, 0.0])
        flip = runtime.mirror_matrix(1)
        # The image of a seed point R q + t equals rot (M q) + at.
        q = [1.0, 2.0, 3.0]
        image = runtime.mat_vec(flip, [a + b for a, b in zip(runtime.mat_vec(turn, q), [5.0, 10.0, 0.0])])
        image[1] += 80.0
        placed = [a + b for a, b in zip(runtime.mat_vec(rot, runtime.mat_vec(flip, q)), at)]
        self.assertTrue(all(abs(a - b) < 1e-9 for a, b in zip(image, placed)))
        self.assertEqual(runtime.reflected_bbox([[-10, -15, 0], [10, 15, None]], 2), [[-10, -15, None], [10, 15, 0]])

    def test_mirrored_part_refusals(self):
        ops = ROWS['A20c']['ops']
        bad = json.loads(json.dumps(ops))
        bad[1]['mirror']['mode'] = 'linked'
        with self.assertRaises(runtime.NotScripted):
            runtime.parse_assembly(bad)
        bad[1]['mirror'].update(mode='new_part', part='P04a')
        with self.assertRaisesRegex(runtime.NotScripted, 'its own part name'):
            runtime.parse_assembly(bad)

    def test_mirrored_part_wrong_geometry_fails(self):
        client = mock_for(['A20c'])
        with mock.patch.object(runtime, 'reflected_bbox', return_value=[[30, -15, 0], [50, 15, 10]]):
            row, client, _ = build('A20c', client)
        self.assertNotEqual(row['status'], 'ok')
        self.assertIn('mirrored part P04a-mirrored', row['error'])
        self.assertFalse(any(len(a['instances']) > 1 for a in client.assemblies.values()))
        # The new Part Studio is the design's own element: the failure deletes it with the rest.
        self.assertFalse(any(s.design.get('id') == 'P04a-mirrored' for s in client.studios.values()))
        self.assertEqual(client.leftovers, [])

    def test_mirror_post_failure_claims_no_copy(self):
        client = mock_for(['A20a'])
        client.fail('mate', 400)
        row, client, _ = build('A20a', client)
        self.assertNotEqual(row['status'], 'ok')
        self.assertFalse(any(len(a['instances']) > 1 for a in client.assemblies.values()))

    def test_generic_assembly_feature_types_are_rejected(self):
        for rid, kind in [('A06a', 'geometryMate'), ('A07a', 'pattern')]:
            with self.subTest(recipe=rid):
                client = mock_for([rid])
                call = client.call

                def generic_feature(method, path, query=None, body=None):
                    if (method == 'POST' and path.endswith('/features')
                            and body['feature'].get('featureType') == kind):
                        body = dict(body, feature=dict(body['feature'], btType='BTMFeature-134'))
                        result = call(method, path, query, body)
                        self.assertEqual(result, (400, {'message': 'Feature has invalid type'}))
                        return result
                    return call(method, path, query, body)

                with mock.patch.object(client, 'call', side_effect=generic_feature):
                    row, _, _ = build(rid, client)
                self.assertNotEqual(row['status'], 'ok')
                self.assertIn('Feature has invalid type', row['error'])

    def test_tangent_and_pattern_payloads(self):
        for rid in ('A06a', 'A06b', 'A07a', 'A07b'):
            row, client, _ = build(rid)
            self.assertEqual(row['status'], 'ok', row['error'])
            feature = client.features[-1]
            # Pin the complete feature after replacing server-assigned geometry/instance IDs.
            pinned = json.loads(json.dumps(feature))
            for parameter in pinned['parameters']:
                for query in parameter.get('queries', []):
                    if 'queryString' in query:
                        self.assertIn('qContainsPoint(', query.pop('queryString'))
                        query['deterministicIds'] = ['entity']
                    query['path'] = ['occurrence']
                    if query['deterministicIds']:
                        query['deterministicIds'] = ['entity']
            occurrence = lambda pid, ids: {'btType': 'BTMParameterQueryWithOccurrenceList-67',
                'parameterId': pid, 'queries': [{'btType': 'BTMIndividualQueryWithOccurrence-811',
                'path': ['occurrence'], 'deterministicIds': ids}]}
            if rid.startswith('A06'):
                expected = {'btType': 'BTMGeometryMate-1260', 'featureType': 'geometryMate', 'name': 'tangent 1',
                    'parameters': [occurrence('firstEntityQuery', ['entity']), occurrence('secondEntityQuery', ['entity']),
                        runtime.boolean('autoExtend', True), runtime.boolean('flipAlignment', rid == 'A06b')]}
            else:
                expected = {'btType': 'BTMAssemblyPatternFeature-2241', 'featureType': 'pattern', 'name': 'Component pattern',
                    'parameters': [runtime.enum('patternType', 'Pattern type', 'LINEAR'),
                        occurrence('seeds', []), occurrence('direction', ['entity']),
                        runtime.qty('distance', '70.0 mm'), runtime.qty('instanceCount', '3' if rid == 'A07a' else '4'),
                        runtime.boolean('equalSpacing', False), runtime.boolean('flipPrimary', False)]}
            self.assertEqual(pinned, expected)
            p = params(feature)
            if rid.startswith('A06'):
                self.assertEqual(feature['featureType'], 'geometryMate')
                self.assertEqual(p['flipAlignment']['value'], rid == 'A06b')
                self.assertTrue(p['autoExtend']['value'])
                for key in ('firstEntityQuery', 'secondEntityQuery'):
                    self.assertTrue(p[key]['queries'][0]['path'])
                    self.assertEqual(len(p[key]['queries'][0]['deterministicIds']), 1)
                    self.assertNotIn('queryString', p[key]['queries'][0])
            else:
                self.assertEqual(feature['featureType'], 'pattern')
                self.assertEqual(p['patternType']['value'], 'LINEAR')
                self.assertEqual(p['instanceCount']['expression'], '3' if rid == 'A07a' else '4')
                self.assertEqual(p['distance']['expression'], '70.0 mm')

    def test_subassembly_pattern_payloads(self):
        for rid, count, distance, axis in (
                ('A21a', '3', '40.0 mm', 'X'),
                ('A21b', '2', '25.0 mm', 'X'),
                ('A21c', '3', '40.0 mm', 'Y')):
            with self.subTest(recipe=rid):
                row, client, _ = build(rid)
                self.assertEqual(row['status'], 'ok', row['error'])
                feature = next(f for f in client.features if f['featureType'] == 'pattern')
                pinned = json.loads(json.dumps(feature))
                seed_query = params(feature)['seeds']['queries'][0]
                direction_query = params(feature)['direction']['queries'][0]
                self.assertEqual(len(seed_query['path']), 1)
                self.assertEqual(len(direction_query['path']), 2)
                self.assertEqual(direction_query['path'][0], seed_query['path'][0])
                self.assertEqual(seed_query['deterministicIds'], [])
                self.assertEqual(len(direction_query['deterministicIds']), 1)
                self.assertNotIn('queryString', direction_query)
                for parameter in pinned['parameters']:
                    for query in parameter.get('queries', []):
                        if 'queryString' in query:
                            self.assertIn('qParallelPlanes(', query.pop('queryString'))
                            query['deterministicIds'] = ['face']
                        query['path'] = ['seed'] if parameter['parameterId'] == 'seeds' else ['seed', 'block']
                        if query['deterministicIds']:
                            query['deterministicIds'] = ['face']
                def occurrence(pid, path, ids):
                    return {'btType': 'BTMParameterQueryWithOccurrenceList-67', 'parameterId': pid,
                            'queries': [{'btType': 'BTMIndividualQueryWithOccurrence-811',
                                         'path': path, 'deterministicIds': ids}]}
                self.assertEqual(pinned, {
                    'btType': 'BTMAssemblyPatternFeature-2241', 'featureType': 'pattern', 'name': 'Component pattern',
                    'parameters': [runtime.enum('patternType', 'Pattern type', 'LINEAR'),
                        occurrence('seeds', ['seed'], []),
                        occurrence('direction', ['seed', 'block'], ['face']),
                        runtime.qty('distance', distance), runtime.qty('instanceCount', count),
                        runtime.boolean('equalSpacing', False), runtime.boolean('flipPrimary', False)]})

    def test_circular_origin_axis_spec_evidence(self):
        cache = json.loads((ROOT / 'tests/onshape_assembly_featurespecs.json').read_text())
        pattern = next(f for f in cache['featureSpecs'] if f['featureType'] == 'pattern')
        fields = {p['parameterId']: p for p in pattern['parameters']}
        self.assertIn('CIRCULAR', fields['patternType']['options'])
        self.assertIn('equalSpacing', fields)
        self.assertNotIn('assemblyOrigin', json.dumps(fields['axis']['filter']))
        for rid in ('A22a', 'A22b'):
            row, client, _ = build(rid)
            self.assertEqual(row['status'], 'ok', row['error'])
            feature = next(f for f in client.features if f['featureType'] == 'pattern')
            p = params(feature)
            self.assertEqual(p['patternType']['value'], 'CIRCULAR')
            self.assertEqual(p['angle']['expression'], '360 deg')
            self.assertTrue(p['equalSpacing']['value'])
            self.assertEqual(p['instanceCount']['expression'], '3' if rid == 'A22a' else '2')
            connector = next(f for f in client.features if f['featureType'] == 'mateConnector')
            cp = params(connector)
            self.assertEqual(cp['translationX']['expression'], '-40.0 mm')
            self.assertEqual(cp['translationZ']['expression'], '-10.0 mm')
            self.assertEqual(len(cp['originQuery']['queries'][0]['path']), 2)
            self.assertEqual(p['axis']['queries'][0]['btType'], 'BTMFeatureQueryWithOccurrence-157')
            self.assertEqual(set(p), {'patternType', 'seeds', 'axis', 'angle', 'equalSpacing', 'instanceCount'})
            path = cp['originQuery']['queries'][0]['path']
            original_query = cp['originQuery']['queries'][0]
            ids = original_query['deterministicIds']
            clean = json.loads(json.dumps(connector))
            self.assertEqual(clean, runtime.connector_feature(
                'Circular pattern axis', 'face', path, ids, [-40.0, 0.0, -10.0], 0.0, False))
            key = runtime.derive_key(runtime.analyse_assembly(ROWS[rid]['ops'], ROWS[rid]['components']))
            count = int(p['instanceCount']['expression'])
            for k in range(count):
                turn = runtime.axis_turn('Z', k * 360 / count)
                for child, z in (('block', 0), ('pin', 10)):
                    item = next(i for i in key['instances'] if i['path'] == 'pair#%d/%s' % (k+1, child))
                    for actual, expected in zip(item['t'], runtime.mat_vec(turn, [40, 0, z])):
                        self.assertAlmostEqual(actual, expected)
                    self.assertEqual(item['R'], turn)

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
        why = runtime.static_reason(ops, {'P15a': {'ops': [{'type': 'app_specific', 'op': 'unsupported'}], 'expect': {}}})
        self.assertTrue(why.startswith('component P15a: unsupported'), why)
        self.assertIn('not a part recipe', runtime.static_reason(ops, {}))

    def test_a_row_carries_the_parts_it_places_and_nothing_else(self):
        self.assertEqual(sorted(ROWS['A12a']['components']), ['P01a', 'P02a', 'P16a'])
        self.assertEqual(sorted(ROWS['A11a']['components']), ['P01a'])
        self.assertNotIn('components', ROWS['P01a'])


class FixedPlacementTest(unittest.TestCase):
    def test_a_grounded_instance_away_from_the_origin_is_inserted_at_its_pose(self):
        """Onshape refuses to transform a fixed instance, so a grounded instance with a placement is inserted placed."""
        moved = [d for d in SCRIPTED if any(i['grounded'] and not runtime.is_identity(*(i.get('home') or (i['R'], i['t'])))
                                            for i in runtime.parse_assembly(ROWS[d]['ops'])['inserts'])]
        self.assertTrue(moved)
        for design_id in moved:
            row, client, _ = build(design_id)
            self.assertEqual(row['status'], 'ok', (design_id, row['error']))
            groups = [g for b in bodies(client, 'transformedinstances') for g in b['transformGroups']]
            self.assertTrue(groups, design_id)
            for group in groups:
                self.assertEqual(len(group['transform']), 16)
                self.assertTrue(all(i['isFixed'] for i in group['instances']), design_id)


class AssemblyEnumNameTest(unittest.TestCase):
    def test_every_posted_assembly_enum_uses_the_spec_enum_name(self):
        """Onshape refuses an enum whose enumName differs from the feature spec's (live: mate connector originType)."""
        cache = json.loads((ROOT / 'tests/onshape_assembly_featurespecs.json').read_text())
        names = {(f['featureType'], p['parameterId']): (p.get('defaultValue') or {}).get('enumName')
                 for f in cache['featureSpecs'] for p in f['parameters']}
        checked = 0

        def walk(feature_type, params):
            nonlocal checked
            for param in params:
                if param.get('btType', '').startswith('BTMParameterEnum') and (feature_type, param['parameterId']) in names:
                    self.assertEqual(param['enumName'], names[(feature_type, param['parameterId'])], (feature_type, param['parameterId']))
                    checked += 1
                for item in param.get('items') or []:
                    walk(feature_type, item.get('parameters') or [])

        for design_id in SCRIPTED:
            _, client, _ = build(design_id)
            for kind, body in client.asm_log:
                if isinstance(body, dict) and 'feature' in body:
                    walk(body['feature']['featureType'], body['feature']['parameters'])
        self.assertGreater(checked, 0)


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

    def test_empty_insert_response_is_followed_by_definition_read(self):
        row, client, _ = build('A11a')
        self.assertEqual(row['status'], 'ok', row['error'])
        calls = kinds(client)
        for index, kind in enumerate(calls):
            if kind == 'instances':
                self.assertEqual(calls[index + 1], 'read')
        self.assertEqual(len(top_instances(client)), 2)

    def test_empty_success_is_accepted_for_insert_and_transforms(self):
        from types import SimpleNamespace
        run = SimpleNamespace(did='D', wid='W', log=[], call=lambda *args: (200, ''))
        info = SimpleNamespace(eid='E')
        self.assertEqual(runtime.AssemblyRun.post(run, info, runtime.ASM_INSTANCES, {}, 'insert'), '')
        self.assertEqual(runtime.AssemblyRun.post(run, info, runtime.ASM_TRANSFORMS, {}, 'move'), '')
        for suffix in (runtime.ASM_FEATURES, runtime.ASM_MODIFY):
            with self.assertRaisesRegex(RuntimeError, r'failed \(200\)'):
                runtime.AssemblyRun.post(run, info, suffix, {}, 'other')

    def test_insert_still_accepts_a_response_id(self):
        client = mock_for(['A11a'])
        original = client.call

        def call(method, path, query=None, body=None):
            status, out = original(method, path, query, body)
            if method == 'POST' and path.endswith('/instances'):
                instances = next(iter(client.assemblies.values()))['instances']
                out = {'instanceId': list(instances)[-1]}
            return status, out

        client.call = call
        row, _, _ = build('A11a', client)
        self.assertEqual(row['status'], 'ok', row['error'])

    def test_insert_definition_requires_exactly_one_new_id(self):
        for count in (0, 2):
            client = mock_for(['A11a'])
            original = client.call

            def call(method, path, query=None, body=None):
                status, out = original(method, path, query, body)
                if method == 'POST' and path.endswith('/instances'):
                    instances = next(iter(client.assemblies.values()))['instances']
                    if count == 0:
                        instances.clear()
                    else:
                        instances['extra'] = dict(next(iter(instances.values())), id='extra')
                return status, out

            client.call = call
            row, _, _ = build('A11a', client)
            self.assertEqual(row['status'], 'failed')
            self.assertIn('expected exactly one new rootAssembly.instances id, found %d' % count, row['error'])

    def test_assembly_creation_retries_one_500(self):
        client = mock_for(['A21a'])
        client.fail('create_assembly', 500)
        row, client, _ = build('A21a', client)
        self.assertEqual(row['status'], 'ok')
        self.assertEqual(kinds(client).count('create_assembly'), 3)

    def test_source_document_failure_reports_status_and_body(self):
        client = mock_for(['A23a'])
        original = client.call
        def call(method, path, query=None, body=None):
            if method == 'POST' and path == '/documents' and hasattr(client, 'document_count'):
                return 403, {'message': 'source denied'}
            return original(method, path, query, body)
        client.call = call
        row, _, _ = build('A23a', client)
        self.assertIn('creating source document failed (403)', row['error'])
        self.assertIn('source denied', row['error'])

    def test_state_changes_use_modify_or_name_builder_limit(self):
        client = mock_for(['A11a'])
        row, client, _ = build('A11a', client)
        eid = next(iter(client.assemblies))
        info = runtime.AsmInfo(eid, 'test')
        info.ids['block'] = next(iter(client.assemblies[eid]['instances']))
        run = runtime.AssemblyRun(client, 'd', 'w', ROWS['A11a'], {}, [], None)
        run.state(info, 'suppressed', True, ['block'])
        self.assertEqual(bodies(client, 'modify')[-1],
                         {'suppressionStates': {info.ids['block']: {'value': 'true'}}})
        for field in ('hidden', 'fixed'):
            with self.assertRaisesRegex(runtime.NotScripted, 'builder cannot change'):
                run.state(info, field, True, ['block'])

    def test_the_call_sequence_of_a_row_with_no_mate(self):
        row, client, _ = build('A11a')
        # block at the origin is not posted; block2 is turned and moved; block is fixed, block2 is not; then the read-back
        self.assertEqual(kinds(client), ['create_assembly', 'read', 'instances', 'read', 'read', 'instances', 'read', 'transforms', 'read'])
        [(move)] = bodies(client, 'transforms')
        self.assertEqual(move['isRelative'], False)
        rot, t = runtime.transform_parts(move['transform'])
        self.assertEqual([round(c, 6) for c in t], [40.0, 0.0, 0.0])
        self.assertEqual([round(c, 6) for c in rot[0]], [0.0, -1.0, 0.0])
        self.assertEqual([b['isFixed'] for b in bodies(client, 'instances')], [True, False])
        self.assertEqual([i['type'] for i in top_instances(client)], ['Part Studio', 'Part Studio'])
        # one Part Studio holds P01a for both instances: document, assembly, Part Studio
        self.assertEqual(len(client.made), 2)

    def test_a_subassembly_is_an_assembly_element_inserted_as_an_instance(self):
        row, client, _ = build('A12a')
        # A12-sub: its grounded pin sits away from the origin, so it is inserted at its pose and never transformed.
        self.assertEqual(kinds(client), ['create_assembly', 'read', 'instances', 'read', 'read', 'transformedinstances', 'read',
                                         'create_assembly', 'read', 'instances', 'read', 'read', 'instances', 'read', 'transforms',
                                         'read'])
        inserts = bodies(client, 'instances')
        self.assertEqual([b.get('isAssembly', False) for b in inserts], [False, False, True])
        self.assertEqual(inserts[-1]['elementId'], client.made[0])  # the subassembly is the first element made
        self.assertEqual(row['placements'], 'pass (3 read back, 0 not compared)')

    def test_two_levels_of_subassembly_and_a_turned_second_instance_of_one(self):
        row, client, _ = build('A13b')
        self.assertEqual(kinds(client).count('create_assembly'), 3)
        self.assertEqual(row['placements'], 'pass (6 read back, 0 not compared)')
        top = top_instances(client)
        self.assertEqual([i['type'] for i in top], ['Assembly', 'Assembly'])

    def test_nested_leaf_offsets_survive_relative_parent_placement(self):
        for design_id in ('A12a', 'A12c', 'A13b'):
            with self.subTest(design=design_id):
                leaves = {}
                verify = runtime.AssemblyRun.verify

                def capture(run, info, key):
                    leaves.update(info.leaves)
                    return verify(run, info, key)

                with mock.patch.object(runtime.AssemblyRun, 'verify', capture):
                    row, client, _ = build(design_id)
                self.assertEqual(row['status'], 'ok', (design_id, row['error']))
                moves = bodies(client, 'transforms')
                self.assertTrue(moves)
                self.assertTrue(all(move['isRelative'] for move in moves))
                got = {}
                for path, ids in leaves.items():
                    instances = {inst['id']: inst for inst in top_instances(client)}
                    world = IDENTITY_16
                    for index, iid in enumerate(ids):
                        inst = instances[iid]
                        world = compose(world, inst['transform'])
                        if index < len(ids) - 1:
                            instances = client.assemblies[inst['elementId']]['instances']
                    got[path] = runtime.transform_parts(world)

                want = {item['path']: item for item in KEYS[design_id]['instances']}
                self.assertEqual(sorted(got), sorted(want), design_id)
                for path, item in want.items():
                    rot, translation = got[path]
                    self.assertLess(max(abs(a - b) for a, b in zip(translation, item['t'])),
                                    1e-5, (design_id, path))
                    if item.get('R_scored', True):
                        diff = max(abs(rot[i][j] - item['R'][i][j]) for i in range(3) for j in range(3))
                        self.assertLess(diff, 1e-5, (design_id, path))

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


class DefaultOccurrenceTest(unittest.TestCase):
    """Onshape may leave an instance at its default (identity, not fixed, not hidden) out of the read-back."""

    def omitting(self, design_id, base=Recorder):
        client = base(ROWS[design_id])
        client.omit_default_occurrences = True
        return client

    def test_rows_with_an_instance_at_its_default_pass_when_the_read_back_omits_it(self):
        for design_id in ('A01b', 'A15a'):
            client = self.omitting(design_id)
            row, client, _ = build(design_id, client)
            self.assertEqual(row['status'], 'ok', (design_id, row['error']))
            self.assertIn('at the default (no occurrence entry)', row['placements'], design_id)
            self.assertEqual(client.deleted, [], design_id)
        # without the switch the same rows read back every occurrence and say nothing of defaults
        row, _, _ = build('A01b')
        self.assertNotIn('default', row['placements'])

    def test_an_instance_the_key_expects_moved_but_the_read_back_omits_fails(self):
        class DropsMoves(Recorder):
            def call(self, method, path, query=None, body=None):
                if path.endswith('/occurrencetransforms'):
                    return 200, {}  # the move is lost: block2 stays at its default
                return super().call(method, path, query, body)
        row, client, _ = build('A11a', self.omitting('A11a', DropsMoves))
        self.assertEqual(row['status'], 'failed')
        self.assertIn('placement check failed', row['error'])
        self.assertIn('block2: t = [0.0, 0.0, 0.0] mm, expected [40.0, 0.0, 0.0] [default (no occurrence entry)]', row['error'])

    def test_the_default_is_not_fixed_so_a_grounded_instance_without_an_entry_fails(self):
        key = {'instances': [{'path': 'a', 't': [0, 0, 0], 'R': runtime.IDENTITY, 'grounded': True}]}
        problems = runtime.placement_problems(key, {'a': ['I1']}, {}, {})
        self.assertEqual(len(problems), 1, problems)
        self.assertIn('fixed is False, expected True', problems[0])
        self.assertIn('default (no occurrence entry)', problems[0])
        key['instances'][0]['grounded'] = False
        self.assertEqual(runtime.placement_problems(key, {'a': ['I1']}, {}, {}), [])

    def test_a_nested_default_is_its_parents_pose(self):
        moved = runtime.transform_16(runtime.IDENTITY, [10.0, 0.0, 0.0])
        key = {'instances': [{'path': 'sub/a', 't': [10, 0, 0], 'R': runtime.IDENTITY}]}
        self.assertEqual(runtime.placement_problems(key, {'sub/a': ['S', 'I1']}, {('S',): {'transform': moved}}, {}), [])
        key['instances'][0]['t'] = [0, 0, 0]
        self.assertEqual(len(runtime.placement_problems(key, {'sub/a': ['S', 'I1']}, {('S',): {'transform': moved}}, {})), 1)


class PlacementReportTest(unittest.TestCase):
    def test_a_row_with_no_answer_key_says_what_it_did_not_compare(self):
        for design_id in ('A02a', 'A03a', 'A05a'):
            self.assertNotIn('assembly_key', ROWS[design_id], design_id)
            row, _, log = build(design_id)
            self.assertEqual(row['status'], 'ok', (design_id, row['error']))
            counts = row['placement']
            self.assertEqual(counts['read_back'], len(top_instances(build(design_id)[1])), design_id)
            self.assertGreaterEqual(counts['not_compared'], 1, design_id)  # the mate moves a part: its place is not compared
            self.assertEqual(row['placements'], 'pass (%d read back, %d not compared)' % (counts['read_back'], counts['not_compared']))
            self.assertIn('%s placements: %s' % (design_id, row['placements']), log)
            self.assertNotEqual(row['placements'], 'pass')

    def test_a_suppressed_instance_counts_as_not_compared(self):
        row, _, _ = build('A01e')
        self.assertEqual(row['placement']['not_compared'], 1)
        self.assertEqual(row['placements'], 'pass (%d read back, 1 not compared)' % row['placement']['read_back'])

    def test_a_fully_compared_row_reports_zero(self):
        row, _, _ = build('A11a')
        self.assertEqual(row['placement'], {'read_back': 2, 'not_compared': 0})


class MateTest(unittest.TestCase):
    def test_every_mate_references_its_embedded_connectors(self):
        count = 0
        for design_id in SCRIPTED:
            row, client, _ = build(design_id)
            self.assertEqual(row['status'], 'ok', (design_id, row['error']))
            returned = {}
            for path, feature, status, response in client.assembly_feature_posts:
                self.assertEqual(status, 200)
                ids = returned.setdefault(path, set())
                if feature['featureType'] == 'mateConnector':
                    ids.add(response['feature']['featureId'])
                elif feature['featureType'] == 'mate':
                    embedded = feature['mateConnectors']
                    local_ids = {c['featureId'] for c in embedded}
                    self.assertEqual(len(local_ids), 2)
                    self.assertFalse(ids & local_ids)
                    ids.update(local_ids)
                    for c in embedded:
                        self.assertTrue(c['implicit'])
                        self.assertTrue(c['isHidden'])
                        self.assertEqual(c['subFeatures'], [])
                        self.assertFalse(c['suppressed'])
                    queries = params(feature)['mateConnectorsQuery']['queries']
                    self.assertEqual(len(queries), 2)
                    for query in queries:
                        self.assertIn(query['featureId'], local_ids, design_id)
                        self.assertEqual(query, {
                            'btType': 'BTMFeatureQueryWithOccurrence-157',
                            'featureId': query['featureId'], 'path': [], 'queryData': ''})
                    count += 1
        self.assertGreater(count, 0)

    def test_mock_regeneration_rejects_external_or_missing_connector_ids(self):
        for mate_type in ('PLANAR', 'SLIDER', 'FASTENED', 'REVOLUTE', 'BALL', 'CYLINDRICAL'):
            with self.subTest(mate_type=mate_type):
                _, client, _ = build('A02a')
                feature = runtime.mate_feature('test', mate_type, [
                    runtime.connector_feature('a', 'origin', ['instance'], [], [0, 0, 0], 0, False),
                    runtime.connector_feature('b', 'origin', ['instance'], [], [0, 0, 0], 0, False)], False)
                self.assertEqual(client.status(feature), 'OK')
                params(feature)['mateConnectorsQuery']['queries'][0]['featureId'] = 'missing'
                self.assertEqual(client.status(feature), 'ERROR')
                connector = feature['mateConnectors'].pop()
                params(feature)['mateConnectorsQuery']['queries'][0]['featureId'] = connector['featureId']
                # A connector posted separately is outside the mate's scope.
                for assembly in client.assemblies.values():
                    assembly['features'][connector['featureId']] = connector
                self.assertEqual(client.status(feature), 'ERROR')

    def test_moved_or_turned_connectors_enable_transform(self):
        for offset, turn, axis, enabled in (([0, 0, 0], 0, 'Z', False),
                                           ([1, 0, 0], 0, 'Z', True),
                                           ([0, 0, 0], 30, 'Z', True),
                                           ([1, 0, 0], 0, 'X', True)):
            feature = runtime.connector_feature('c', 'origin', [], [], offset, turn, False, axis)
            self.assertEqual(params(feature).get('transform', {}).get('value', False), enabled)
            self.assertLessEqual(sum(p['parameterId'] == 'transform' for p in feature['parameters']), 1)

    def test_mock_rejects_query_string_only_mated_entities(self):
        original = runtime.mate_feature

        def legacy(*args, **kwargs):
            feature = original(*args, **kwargs)
            params(feature)['mateConnectorsQuery']['queries'] = [
                {'btType': 'BTMIndividualQuery-138',
                 'queryString': 'query = qCreatedBy(makeId("%s"), EntityType.BODY);' % fid}
                for fid in args[2]]
            return feature

        with mock.patch.object(runtime, 'mate_feature', side_effect=legacy):
            row, _, _ = build('A02a')
        self.assertEqual(row['status'], 'failed')
        self.assertIn('mate requires an assembly connector feature query', row['error'])

    def test_a_face_mate_is_a_planar_mate_between_two_connectors_with_the_offset_on_the_moving_one(self):
        for design_id, offset in (('A02a', None), ('A02b', '5.0 mm')):
            row, client, _ = build(design_id)
            self.assertEqual(row['status'], 'ok', row['error'])
            a, b = connectors(client)
            self.assertEqual(params(a).get('translationZ', {}).get('expression'), offset, design_id)
            self.assertNotIn('translationZ', params(b))
            [mate] = mates(client)
            self.assertEqual((mate['btType'], params(mate)['mateType']['value'], mate['suppressed']), ('BTMMate-64', 'PLANAR', False))
            self.assertEqual(kinds(client)[-2:], ['mate', 'read'])
            # each connector is on the instance of its part, at the face the selector found in that part's Part Studio
            query = params(a)['originQuery']['queries'][0]
            self.assertEqual(query['btType'], 'BTMInferenceQueryWithOccurrence-1083')
            self.assertEqual(len(query['path']), 1)
            self.assertEqual(len(query['deterministicIds']), 1)
            self.assertNotIn('queryString', query)
            self.assertNotEqual(query['path'], params(b)['originQuery']['queries'][0]['path'])
            # the mate names the two connector features by the entities they created
            queries = params(mate)['mateConnectorsQuery']['queries']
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
            self.assertEqual(params(mate)['mateType']['value'], 'REVOLUTE')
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
        self.assertEqual(kinds(client), ['create_assembly', 'read', 'instances', 'read', 'read', 'instances', 'read', 'mate', 'transforms', 'read'])
        [(t, rot)] = [(t, r) for r, t in self.posed(client)]
        self.assertEqual([round(c, 9) for c in t], [0.0, 0.0, 0.0])
        self.assertAlmostEqual(rot[0][0], math.cos(math.radians(30)), places=9)
        self.assertEqual(params(mates(client)[0])['mateType']['value'], 'REVOLUTE')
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
        self.assertEqual(params(fixed)['originQuery']['queries'][0]['btType'], 'BTMFeatureQueryWithOccurrence-157')
        self.assertNotIn('translationZ', params(moving))
        self.assertEqual(params(mates(client)[0])['mateType']['value'], 'PLANAR')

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
            self.assertEqual(params(mates(client)[0])['mateType']['value'], 'FASTENED')
            self.assertAlmostEqual(self.posed(client)[0][1][2], 10.0)

    def test_a_ball_joint_is_homed_without_its_tilt(self):
        _, client, _ = build('A19b')
        [pose] = [p for p in self.posed(client) if abs(p[0][1][1] - 1.0) > 1e-6]
        self.assertAlmostEqual(pose[0][1][1], math.cos(math.radians(30)), places=9)
        self.assertEqual(params(mates(client)[0])['mateType']['value'], 'BALL')

    def test_origin_connectors_use_the_part_studio_origin_found_once_per_studio(self):
        _, client, _ = build('A15a')
        evaluations = [m for m, p in client.log if p.endswith('/featurescript')]
        self.assertEqual(len(evaluations), 0)  # origins and measurements use ordinary REST requests
        a, b = connectors(client)
        source = [f for f in client.features if f['name'] == 'Assembly origin']
        self.assertEqual(len(source), 2)
        self.assertTrue(all(params(c)['originQuery']['queries'][0]['btType'] ==
                            'BTMFeatureQueryWithOccurrence-157' for c in (a, b)))
        self.assertTrue(all('Origin' in params(f)['originQuery']['queries'][0]['queryString'] for f in source))

    def test_a_slider_along_z_travels_along_the_axis_and_its_limits_start_at_zero(self):
        fixed = {'kind': 'part', 'grounded': True, 'name': 'base', 'R': runtime.IDENTITY, 't': [0.0, 0.0, 0.0]}
        moving = {'kind': 'part', 'grounded': False, 'name': 'slide', 'R': runtime.IDENTITY, 't': [3.0, 4.0, 25.0]}
        joint = {'kind': 'slider', 'axis': 'Z', 'pose': {'travel_mm': 15}, 'limits': {'travel_mm': [-20, 20]}}
        solved = runtime.solve_joint(joint, fixed, moving)
        self.assertEqual(solved['mate_type'], 'SLIDER')
        # home: the pose less the travel along Z only; the posed part stays where the recipe put it
        self.assertEqual(solved['home'][1], [3.0, 4.0, 10.0])
        self.assertEqual(solved['posed'][1], [3.0, 4.0, 25.0])
        self.assertEqual(solved['home'][0], runtime.IDENTITY)
        self.assertEqual(solved['offset'], [3.0, 4.0, 10.0])
        self.assertAlmostEqual(solved['turn_deg'], 0.0)
        # the limits are the recipe's, measured from the home pose (travel zero), not shifted by the travel
        self.assertEqual(solved['limits'], {'travel_mm': [-20, 20]})
        mate = runtime.mate_feature('s', 'SLIDER', [{}, {}], False, solved['limits'], 'slider')
        p = params(mate)
        self.assertEqual((p['minimumOffset']['expression'], p['maximumOffset']['expression']), ('-20.0 mm', '20.0 mm'))
        # a travel of zero is its own home pose
        at_home = runtime.solve_joint(dict(joint, pose={'travel_mm': 0}), fixed, dict(moving, t=[3.0, 4.0, 10.0]))
        self.assertEqual(at_home['home'], at_home['posed'])
        # the travel is not a turn: a slider never changes the rotation
        turned = runtime.solve_joint(dict(joint, pose={'travel_mm': -5}), fixed, dict(moving, t=[0.0, 0.0, 0.0]))
        self.assertEqual(turned['home'][1], [0.0, 0.0, 5.0])
        self.assertEqual(turned['home'][0], runtime.IDENTITY)

    def test_a16_connector_frames_and_slider_limits(self):
        for design_id, high in [('A16a', 20), ('A16b', 20), ('A16c', 40)]:
            row, client, _ = build(design_id)
            self.assertEqual(row['status'], 'ok', row['error'])
            self.assertTrue(row['placements'].startswith('pass ('))
            a, b = connectors(client)
            for c in (a, b):
                p = params(c)
                self.assertEqual(p['rotationType'], runtime.enum('rotationType', 'Rotation axis', 'ABOUT_Y'))
                self.assertEqual(p['rotation'], runtime.qty('rotation', '90.0 deg'))
                self.assertEqual(p['transform'], runtime.boolean('transform', True))
                self.assertFalse(p['flipPrimary']['value'])
            self.assertEqual(params(a)['translationZ'], runtime.qty('translationZ', '10.0 mm'))
            self.assertNotIn('translationZ', params(b))
            mate = next(f for f in client.features if f['featureType'] == 'mate')
            self.assertEqual(params(mate)['mateType']['value'], 'SLIDER')
            self.assertTrue(params(mate)['limitsEnabled']['value'])
            self.assertEqual(params(mate)['maximumOffset']['expression'], '%s.0 mm' % high)
            self.assertEqual(params(mate)['minimumOffset']['expression'], '0.0 mm' if high == 40 else '-20.0 mm')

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
        self.assertIn("sent fields ['btType', 'featureType', 'mateConnectors', 'name', 'parameters', 'suppressed', 'parameters=mateType,mateConnectorsQuery']",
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
        for endpoint in ('instances', 'transforms', 'mate', 'read'):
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
        # the sweep deletes the Assembly first, then the Part Studios newest first (not in the order of the file)
        ordered = sorted(reversed(pending), key=lambda e: e['kind'] == 'Part Studio')
        self.assertEqual([e['kind'] for e in ordered], ['Assembly', 'Part Studio', 'Part Studio', 'Part Studio'])
        self.assertEqual(deletes, ['/elements/d/%s/w/%s/e/%s' % (e['document'], e['workspace'], e['element']) for e in ordered])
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

    def test_raw_onshape_error_text_in_results_is_scrubbed_of_ids_and_cut(self):
        ident = 'a1b2c3d4e5f6a7b8c9d0e1f2'
        self.assertEqual(runtime.scrub_ids('doc %s and short abc123' % ident), 'doc <id> and short abc123')

        class Refuses(Recorder):
            def call(self, method, path, query=None, body=None):
                if method == 'POST' and path.endswith('/instances'):
                    return 400, {'message': 'element %s in document %s is not here %s' % (ident, ident[::-1], 'x' * 400)}
                return super().call(method, path, query, body)
        row, _, _ = build('A11a', Refuses(ROWS['A11a']))
        self.assertEqual(row['status'], 'failed')
        self.assertIn('<id>', row['error'])
        self.assertNotIn(ident, row['error'])
        self.assertNotIn(ident[::-1], row['error'])
        self.assertNotIn('x' * 300, row['error'])  # truncated to 300 characters after the scrub
        self.assertIn('sent fields', row['error'])

    def test_the_sweep_deletes_assembly_and_drawing_elements_before_part_studios_newest_first(self):
        folder = tempfile.mkdtemp(prefix='onshape-sweep-')
        self.addCleanup(shutil.rmtree, folder, True)
        path = Path(folder) / 'leftovers.json'
        rows = [{'document': 'D', 'workspace': 'W', 'element': e, 'design': 'x', 'kind': k}
                for e, k in (('ps1', 'Part Studio'), ('asm1', 'Assembly'), ('ps2', 'Part Studio'), ('dr1', 'drawing'), ('asm2', 'Assembly'))]
        rows.insert(2, {'document': 'D', 'workspace': 'W', 'element': 'old', 'design': 'x'})  # written before the kind was recorded: last
        path.write_text(json.dumps(rows))

        class Deleting:
            def __init__(self):
                self.paths = []

            def call(self, method, url, query=None, body=None):
                self.paths.append(url.rsplit('/', 1)[1])
                return 200, {}
        client = Deleting()
        runtime.sweep_leftovers(client, path, None, lambda text: None)
        self.assertEqual(client.paths, ['asm2', 'dr1', 'asm1', 'ps2', 'ps1', 'old'])
        self.assertEqual(json.loads(path.read_text()), [])

    def test_a_row_records_the_kind_of_its_element(self):
        folder = tempfile.mkdtemp(prefix='onshape-kinds-')
        self.addCleanup(shutil.rmtree, folder, True)
        path = Path(folder) / 'leftovers.json'
        elements = runtime.Elements(path, 'D', 'W', 'A11a')
        elements.add('ps', 'Part Studio')
        elements.add('asm', 'Assembly')
        self.assertEqual([r['kind'] for r in json.loads(path.read_text())], ['Part Studio', 'Assembly'])
        elements.done('asm')
        self.assertEqual([r['element'] for r in json.loads(path.read_text())], ['ps'])

    def test_the_real_client_raises_throttled_on_429(self):
        self.assertTrue(issubclass(runtime.Throttled, Exception))
        self.assertFalse(hasattr(runtime, 'RateLimited'))
        self.assertFalse(hasattr(runtime, 'stop_if_limited'))


class PrivacyTest(unittest.TestCase):
    def test_a_home_path_in_a_deflated_member_of_the_bundle_fails_the_row_and_removes_the_file(self):
        step = b"ISO-10303-21;\nHEADER;\nENDSEC;\nEND-ISO-10303-21;\n"
        out = io.BytesIO()
        with zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as z:
            z.writestr('model/export.step', step)
            z.writestr('model/log.txt', b'saved to /home/alex/Documents/x\n' * 3)
        with tempfile.TemporaryDirectory() as tmp:
            payload = Path(tmp) / 'fake-bundle.bin'
            payload.write_bytes(out.getvalue())
            fake = Path(tmp) / 'fake-dutchman'
            fake.write_text('#!%s\nimport sys, shutil\nshutil.copyfile(%r, sys.argv[sys.argv.index("--out") + 1])\n'
                            'print("{\\"calls\\": 1}")\n' % (sys.executable, str(payload)), encoding='utf-8')
            fake.chmod(fake.stat().st_mode | stat.S_IXUSR)
            client = mock_for(['A01a'])
            output = Path(tmp) / 'out'
            with mock.patch.object(runtime, 'home_dir', lambda: '/home/alex'), \
                    mock.patch.object(runtime.getpass, 'getuser', return_value='alex'), \
                    contextlib.redirect_stdout(io.StringIO()):
                [row] = runtime.run(client, output, designs=[ROWS['A01a']], dutchman=str(fake))
            kept = [p.name for p in (output / row['output']).iterdir()]
        self.assertEqual(row['status'], 'failed')
        self.assertRegex(row['error'], r'^privacy: bundle holds a user path \(.*posix-home-path.*\)$')
        self.assertNotIn('alex', row['error'])
        self.assertEqual(row['files'], [])
        self.assertNotIn('A01a.onshape-bundle', kept)
        self.assertNotIn('A01a.step', kept)


class StaticTest(unittest.TestCase):
    def test_what_a_constraint_or_op_the_builder_does_not_script_says(self):
        for ops, phrase in (([{'type': 'assembly', 'pattern': {}}], 'Pattern feature'),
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

class AssemblyAppearanceTest(unittest.TestCase):
    def test_appearance_payloads_and_source_isolation(self):
        client = mock_for(['A10a', 'A10b', 'A01a'])
        posted = []
        original = client.call

        def record(method, path, query=None, body=None):
            if method == 'POST' and path.startswith('/metadata/'):
                posted.append((path, body))
            return original(method, path, query, body)

        client.call = record
        class Elements:
            def add(self, *args):
                pass

        shared = {}
        for name in ['A10a', 'A10b', 'A01a']:
            runtime.AssemblyRun(client, 'd' * 24, 'w' * 24, ROWS[name], shared, [], Elements()).build()
        self.assertEqual(len(posted), 2)
        for (_, body), color in zip(posted, [{'red': 0, 'green': 0, 'blue': 255},
                                             {'red': 0, 'green': 255, 'blue': 0}]):
            self.assertEqual(body, {'properties': [{'propertyId': '57f3fb8efa3416c06701d60c',
                                                   'value': {'color': color, 'opacity': 255}}]})
        self.assertNotEqual(posted[0][0].split('/e/')[1], posted[1][0].split('/e/')[1])

    def test_shared_part_override_is_refused(self):
        ops = ROWS['A10a']['ops']
        duplicate = {'type': 'assembly', 'insert': {'recipe': 'P01a', 'name': 'another'}}
        for sequence in (ops + [duplicate], ops[:2] + [duplicate] + ops[2:]):
            with self.assertRaisesRegex(runtime.NotScripted, 'unique referenced part'):
                runtime.parse_assembly(sequence)


class LinkedSourceTest(unittest.TestCase):
    def test_linked_source_versions_and_update_are_read_back(self):
        for recipe in ('A23a', 'A23c'):
            row, client, _ = build(recipe)
            self.assertEqual(row['status'], 'ok', row['error'])
            paths = [path for method, path in client.log if method == 'POST']
            source_document = paths.index('/documents', paths.index('/documents') + 1)
            first_version = next(i for i, path in enumerate(paths) if path.endswith('/versions'))
            first_insert = next(i for i, path in enumerate(paths) if path.endswith('/instances'))
            self.assertLess(source_document, first_version)
            self.assertLess(first_version, first_insert)
            self.assertTrue(any(path.startswith('/partstudios/') for path in paths[source_document:first_version]))
            inserts = bodies(client, 'instances')
            self.assertEqual(len(inserts), 2)
            self.assertEqual(inserts[0]['documentId'], inserts[1]['documentId'])
            self.assertEqual(inserts[0]['versionId'], inserts[1]['versionId'])
            self.assertEqual(kinds(client).count('version'), 2 if recipe == 'A23c' else 1)
            if recipe == 'A23c':
                update = bodies(client, 'update_references')[0]['referenceUpdates'][0]
                self.assertEqual(update['fromReference']['versionId'], inserts[0]['versionId'])
                block = next(i for i in top_instances(client) if i['id'] in update['idsToUpdate'])
                self.assertEqual(block['documentVersion'], update['toReference']['versionId'])
                self.assertEqual(block['documentId'], inserts[0]['documentId'])

    def test_version_and_reference_failures_stop_the_build(self):
        for endpoint in ('version', 'update_references'):
            client = mock_for(['A23c'])
            client.fail(endpoint, 400, times=2)
            row, client, _ = build('A23c', client)
            self.assertEqual(row['status'], 'failed')
            self.assertEqual(len(bodies(client, 'instances')), 0 if endpoint == 'version' else 2)

class ConfiguredPartInstances(unittest.TestCase):
    def test_a26_configuration_encoding_and_read_back(self):
        for recipe, active in [('A26a', 'Tall'), ('A26b', 'Default')]:
            row, client, log = build(recipe)
            self.assertEqual(row['status'], 'ok', log)
            self.assertEqual(bodies(client, 'configurationencodings'), [
                {'parameters': [{'parameterId': 'ConfigInput', 'parameterValue': active}]}])
            payload = ROWS[recipe]['part_configuration']['payload']
            self.assertEqual(list(client.configurations.values()), [payload])
            self.assertEqual(payload, {
                'btType': 'BTConfigurationUpdateCall-2933',
                'configurationParameters': [{
                    'btType': 'BTMConfigurationParameterEnum-105',
                    'parameterId': 'ConfigInput', 'parameterName': 'Block height',
                    'enumName': 'ConfigInput_conf', 'defaultValue': active,
                    'options': [{'btType': 'BTMEnumOption-592', 'option': name, 'optionName': name}
                                for name in ('Default', 'Tall')]}],
                'currentConfiguration': [{'btType': 'BTMParameterEnum-145', 'enumName': 'ConfigInput_conf',
                                          'parameterId': 'ConfigInput', 'value': active}]})
            inserted = bodies(client, 'instances')[0]
            self.assertEqual(inserted['configuration'], 'ConfigInput%3D' + active)
            self.assertEqual(top_instances(client)[0]['configuration'], inserted['configuration'])

    def test_old_configuration_shape_is_rejected_with_body(self):
        client = mock_for(['A26a'])
        payload = json.loads(json.dumps(ROWS['A26a']['part_configuration']['payload']))
        payload.pop('currentConfiguration')
        payload.pop('btType')
        payload['configurationParameters'][0].pop('enumName')
        with self.assertRaisesRegex(RuntimeError, r'configuration table failed \(400\): .*invalid configuration table'):
            runtime.post_configuration(client, 'doc', 'work', 'element', payload)
        self.assertEqual(client.configurations, {})

    def test_encoding_failure_inserts_nothing(self):
        client = mock_for(['A26a'])
        client.fail('configurationencodings', 400)
        row, client, log = build('A26a', client)
        self.assertEqual(row['status'], 'failed')
        self.assertEqual(bodies(client, 'instances'), [])

    def test_read_back_must_keep_configuration(self):
        class MissingConfiguration(Recorder):
            def assembly_definition(self, eid):
                result = super().assembly_definition(eid)
                for instance in result['rootAssembly']['instances']:
                    instance.pop('configuration', None)
                return result
        row, client, log = build('A26a', MissingConfiguration(ROWS['A26a']))
        self.assertEqual(row['status'], 'failed')
        self.assertIn('configuration read-back mismatch', log)

def setUpModule():
    from unittest.mock import patch
    global lane_output_guard
    lane_output_guard = patch.object(runtime, "require_output_outside_profile")
    lane_output_guard.start()


def tearDownModule():
    lane_output_guard.stop()


class OccurrenceTopologyRegressionTest(unittest.TestCase):
    def test_all_mate_types_post_source_entity_ids_or_origin_features(self):
        seen = set()
        for rid in ('A02a', 'A03a', 'A05a', 'A06a', 'A14a', 'A15a', 'A16a', 'A17a', 'A18a', 'A19a'):
            with self.subTest(recipe=rid):
                row, client, _ = build(rid)
                self.assertEqual(row['status'], 'ok', row['error'])
                for path, feature, status, response in client.assembly_feature_posts:
                    self.assertEqual(response['featureState']['featureStatus'], 'OK')
                    if feature['featureType'] == 'mate':
                        seen.add(params(feature)['mateType']['value'])
                    selected = feature.get('mateConnectors', [feature])
                    for connector in selected:
                        for parameter in connector.get('parameters', []):
                            for query in parameter.get('queries', []):
                                self.assertNotIn('queryString', query)
                                if query['btType'] in ('BTMInferenceQueryWithOccurrence-1083', 'BTMIndividualQueryWithOccurrence-811'):
                                    self.assertEqual(len(query['deterministicIds']), 1)
        self.assertEqual(seen, {'PLANAR', 'REVOLUTE', 'SLIDER', 'FASTENED', 'CYLINDRICAL', 'BALL'})

    def test_mock_errors_on_query_only_and_foreign_topology_including_embedded_connectors(self):
        for rid in ('A02a', 'A05a', 'A06a', 'A07a', 'A20a', 'A21a', 'A22a'):
            for corruption in ('query-only', 'unknown-id'):
                with self.subTest(recipe=rid, corruption=corruption):
                    client = mock_for([rid])
                    original = client.call
                    changed = []
                    def corrupt(method, path, query=None, body=None):
                        if method == 'POST' and '/assemblies/' in path and path.endswith('/features'):
                            body = json.loads(json.dumps(body))
                            def visit(value):
                                if isinstance(value, list):
                                    for v in value: visit(v)
                                elif isinstance(value, dict):
                                    if value.get('btType') in ('BTMInferenceQueryWithOccurrence-1083', 'BTMIndividualQueryWithOccurrence-811') and value.get('deterministicIds'):
                                        changed.append(True)
                                        if corruption == 'query-only':
                                            value.pop('deterministicIds')
                                            value['queryString'] = 'query=qEverything();'
                                        else:
                                            value['deterministicIds'] = ['not-in-source-studio']
                                    for v in value.values(): visit(v)
                            visit(body)
                        result = original(method, path, query, body)
                        if changed and method == 'POST' and path.endswith('/features') and '/assemblies/' in path:
                            self.assertEqual(result[1]['featureState']['featureStatus'], 'ERROR')
                        return result
                    with mock.patch.object(client, 'call', side_effect=corrupt):
                        row, _, _ = build(rid, client)
                    self.assertTrue(changed)
                    self.assertEqual(row['status'], 'failed')
                    self.assertIn('ERROR', row['error'])

    def test_origin_connector_is_created_once_per_source_studio(self):
        builder = mock.Mock()
        builder.resolve.return_value = [{'ids': [runtime.query_string('qCreatedBy(makeId("Origin"), EntityType.VERTEX)')]}]
        builder.add.return_value = 'source-origin'
        del builder.assembly_origin_connector
        run = runtime.AssemblyRun.__new__(runtime.AssemblyRun)
        self.assertEqual(run.origin_ids(builder), [{'featureId': 'source-origin'}])
        self.assertEqual(run.origin_ids(builder), [{'featureId': 'source-origin'}])
        builder.add.assert_called_once()
        builder.resolve.assert_called_once_with([('origin', None)])
        connector = runtime.connector_feature('origin', 'origin', ['part'], run.origin_ids(builder), [0,0,0], 0, False)
        self.assertEqual(params(connector)['originQuery']['queries'], [{
            'btType': 'BTMFeatureQueryWithOccurrence-157', 'featureId': 'source-origin', 'path': ['part'], 'queryData': ''}])

    def test_vertex_connector_uses_point_inference_and_source_id(self):
        row, client, _ = build('A01a')
        self.assertEqual(row['status'], 'ok', row['error'])
        eid, assembly = next(iter(client.assemblies.items()))
        iid, instance = next(iter(assembly['instances'].items()))
        studio = client.studios[instance['elementId']]
        vertex = studio.call('GET', '/bodydetails')[1]['bodies'][0]['vertices'][0]
        connector = runtime.connector_feature('vertex', 'vertex', [iid], [vertex['id']], [0,0,0], 0, False)
        query = params(connector)['originQuery']['queries'][0]
        self.assertEqual(query['inferenceType'], 'POINT')
        status, result = client.call('POST', runtime.ASM_BASE % ('d'*24, 'w'*24, eid) + '/features', body={'feature': connector})
        self.assertEqual(status, 200)
        self.assertEqual(result['featureState']['featureStatus'], 'OK')
