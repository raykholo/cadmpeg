"""P17 exercises native table threads, including an inward-facing hole wall."""
import json
import unittest
import test_fusion as base


class ThreadLayouts(unittest.TestCase):
    def test_table_choices_and_native_thread_inputs(self):
        spec = json.loads(base.SPEC.read_text())
        rows = {r['id']: r for r in base.emitter._rows(spec)}
        namespace = {'__name__': 'test'}
        exec(base.emitter.emit({'recipes': []})['builders/dist/fusion/fixture_job.py'], namespace)
        choices = [('a', False, 'ANSI Unified Screw Threads', '1/4-20 UNC', '2A'),
                   ('b', False, 'ISO Metric profile', 'M6x1', '6g'),
                   ('c', True, 'ISO Metric profile', 'M6x1', '6H')]
        for letter, internal, family, designation, fit in choices:
            with self.subTest(letter=letter):
                row = rows['P17' + letter]
                self.assertTrue(row['scripted'])
                settings = row['ops'][-1]['spec']
                self.assertEqual(settings['pitch'], 1.27 if letter == 'a' else 1)
                self.assertEqual(settings['size'], 0.25 if letter == 'a' else 6)
                api, _, design, log = base.mock.make_api()
                namespace['build'](design, namespace['translate'](row['ops']), api)
                self.assertIn(('thread_info', internal, family, designation, fit), log)
                self.assertIn(('input_property', 'isModeled', letter == 'b'), log)
                self.assertIn(('input_property', 'isFullLength', True), log)
                self.assertIn(('feature', 'thread'), log)
                if internal:
                    self.assertIn(('feature', 'hole'), log)
                    self.assertEqual(row['ops'][-1]['face']['face']['normal'], '-X')
