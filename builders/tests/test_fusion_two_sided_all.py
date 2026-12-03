"""F51 preserves empty participants and separate All extents, without geometry claims."""
import copy
from unittest.mock import patch
import test_fusion as base


class TwoSidedAllTests(base.FusionTests):
    def designs(self):
        import json
        spec = json.loads(base.SPEC.read_text())
        return {'recipes': [r for r in base.emitter._recipes(spec) if r['id'].startswith('F51')]}

    def test_all_extents_tapers_and_empty_participants(self):
        _, rows, log, _, _ = self.execute(self.designs())
        self.assertEqual([r['id'] for r in rows], ['F51a', 'F51b', 'F51c', 'F51d'])
        self.assertTrue(all(r['status'] == 'ok' for r in rows), rows)
        self.assertEqual([c[1:] for c in log if c[0] == 'two_extents'],
                         [('all', 'all', '5 deg', '5 deg'), ('all', 'all', '5 deg', '10 deg'),
                          ('all', 'all', '5 deg', '5 deg'), ('all', 'all', '5 deg', '10 deg')])
        self.assertEqual([c for c in log if c[:2] == ('input_property', 'participantBodies')],
                         [('input_property', 'participantBodies', [])] * 4)

    def test_join_refusal_retains_exact_api_error(self):
        original = base.mock.FeatureCollection.add
        def refuse(collection, inp=None):
            if collection.kind == 'extrude' and getattr(inp, 'participantBodies', None) == []:
                if inp.args[1] == base.mock.ENUMS['FeatureOperations']['JoinFeatureOperation']:
                    raise RuntimeError('synthetic refusal: empty participants')
            return original(collection, inp)
        with patch.object(base.mock.FeatureCollection, 'add', refuse):
            _, rows, _, _, _ = self.execute(self.designs())
        self.assertEqual([r['status'] for r in rows], ['ok', 'ok', 'not_scripted', 'not_scripted'])
        for row in rows[2:]:
            self.assertIn('synthetic refusal: empty participants', row['error'])
            self.assertIn('manual steps', row['error'])

    def test_nonempty_participants_are_rejected(self):
        ops = copy.deepcopy(self.designs()['recipes'][0]['ops'])
        ops[-1]['participant_bodies'] = ['seed']
        ns = {}
        exec(base.emitter.emit({'recipes': []})['builders/dist/fusion/fixture_job.py'], ns)
        with self.assertRaisesRegex(ns['NotScripted'], 'explicit empty list'):
            ns['translate'](ops)
