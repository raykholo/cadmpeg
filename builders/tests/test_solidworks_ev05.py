"""EV-05 comparisons must add no incidental direction helpers."""
import json
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]

class PatternPairs(unittest.TestCase):
    def test_common_prefix_and_only_pattern_deltas(self):
        spec = json.loads((ROOT / 'builders/spec/recipes/solidworks.json').read_text())
        recipe = next(r for r in spec['recipes'] if r['id'] == 'W02')
        variants = recipe['variants']
        base = variants['a']['ops']
        key = json.loads((ROOT / 'expect.json').read_text())['files']
        for letter, count in zip('abcde', (0, 1, 1, 1, 2)):
            ops = variants[letter]['ops']
            self.assertEqual(ops[:len(base)], base)
            self.assertEqual(len(ops) - len(base), count)
            answer = key['W02' + letter]['solidworks_ev05']
            self.assertEqual(answer['pattern_feature_count'], count)
            self.assertEqual(answer['total_feature_count'], 13 + count)
            for op in ops[len(base):]:
                if op['type'] == 'pattern_rect':
                    self.assertEqual(op['dir1']['axis_feature'], 'PatternAxisX')
                elif op['type'] == 'pattern_circ':
                    self.assertEqual(op['axis_feature'], 'PatternAxisZ')
                else:
                    self.assertEqual(op['params']['plane'], 'YZ')
        self.assertEqual(variants['e']['ops'][-2:],
                         variants['b']['ops'][-1:] + variants['c']['ops'][-1:])

    def test_cut_seed_pair_has_only_linear_pattern_delta(self):
        spec = json.loads((ROOT / 'builders/spec/recipes/solidworks.json').read_text())
        variants = next(r for r in spec['recipes'] if r['id'] == 'W02')['variants']
        base = variants['f']['ops']
        patterned = variants['g']['ops']
        self.assertEqual(patterned[:-1], base)
        # All block, sketch and direction helpers match the boss base too.
        self.assertEqual(base[:3], variants['a']['ops'][:3])
        self.assertEqual(base[4:], variants['a']['ops'][4:])
        # The pocket cuts down into the block, against the boss's '+'.
        seed = dict(variants['a']['ops'][3], op='cut', direction='-', name='SeedCut',
                    feature_name='SeedCut')
        self.assertEqual(base[3], seed)
        linear = dict(variants['b']['ops'][-1], feature='SeedCut')
        self.assertEqual(patterned[-1], linear)
        self.assertEqual(linear['dir1']['count'], 2)
        self.assertEqual(linear['dir1']['spacing'], 10)
        key = json.loads((ROOT / 'expect.json').read_text())['files']
        for letter, count in [('f', 0), ('g', 1)]:
            answer = key['W02' + letter]['solidworks_ev05']
            self.assertEqual(answer['seed_feature_name'], 'SeedCut')
            self.assertEqual(answer['total_feature_count'], 13 + count)
            self.assertEqual(answer['pattern_feature_count'], count)
            self.assertEqual(answer['instance_counts'], {'SeedLinear': 2} if count else {})
