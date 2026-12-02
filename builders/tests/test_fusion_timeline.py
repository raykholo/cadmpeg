"""F50 marker insertion semantics, independent of a CAD installation."""
import sys
import json
import math
import re
import unittest
from pathlib import Path
from types import SimpleNamespace as NS

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'gen'))
import core
import emit_fusion as fusion

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'mock'))
import fusion_api as mock


class TimelineTests(unittest.TestCase):
    def test_rollback_and_restore_after_insertion(self):
        timeline = NS(count=3, markerPosition=3)
        design = NS(timeline=timeline)
        fillet = NS(timelineObject=NS(index=2))
        self.assertEqual(fusion_scope()['move_timeline_marker'](
            design, {'before': 'corner'}, {'corner': fillet}), 2)
        # Sketch insertion grows the timeline and moves the existing fillet right.
        timeline.count = 4
        fillet.timelineObject.index = 3
        move = fusion_scope()['move_timeline_marker']
        self.assertEqual(move(design, {'end': True}, {}), 4)
        self.assertEqual(move(design, {'before': 'corner'}, {'corner': fillet}), 3)

    def test_recording_timeline_inserts_sketch_before_existing_feature(self):
        timeline = mock.Timeline([])
        sketch, block, fillet, boss_sketch, boss = [NS() for _ in range(5)]
        for obj in (sketch, block, fillet):
            timeline.insert(obj)
        move = fusion_scope()['move_timeline_marker']
        move(NS(timeline=timeline), {'before': 'corner'}, {'corner': fillet})
        timeline.insert(boss_sketch)
        move(NS(timeline=timeline), {'end': True}, {})
        timeline.insert(boss)
        self.assertEqual(timeline.items, [sketch, block, boss_sketch, fillet, boss])
        self.assertEqual(fillet.timelineObject.index, 3)
        self.assertEqual(boss_sketch.timelineObject.index, 2)

    def test_refused_marker_write_fails(self):
        class FrozenTimeline:
            count = 4
            @property
            def markerPosition(self):
                return 0
            @markerPosition.setter
            def markerPosition(self, value):
                pass
        with self.assertRaisesRegex(RuntimeError, 'did not take'):
            fusion_scope()['move_timeline_marker'](NS(timeline=FrozenTimeline()), {'end': True}, {})

    def test_f50_preserves_creation_order_and_named_profile(self):
        ops = core.resolve_variant(core.load_spec('fusion'), 'F50', 'a')
        translated = fusion_scope()['translate'](ops)
        self.assertEqual([o['type'] for o in translated],
                         ['Sketch', 'Extrude', 'Fillet', 'TimelineMarker',
                          'Sketch', 'TimelineMarker', 'Extrude'])
        self.assertEqual(translated[-1]['profile']['sketch'], 'boss_profile')
        self.assertEqual(translated[3]['params'], {'before': 'corner'})
        self.assertEqual(translated[5]['params'], {'end': True})


def fusion_scope():
    scope = {'json': json, 'math': math, 're': re,
             'COMMON_SOURCE': fusion.COMMON_SOURCE, 'COMMON_ACTIONS': fusion.COMMON_ACTIONS,
             'APPEARANCES': fusion.APPEARANCES}
    exec(fusion.GEOMETRY + fusion.CAM_RUNTIME + fusion.RUNTIME_FOOTER.split('\ndef clean_step', 1)[0], scope)
    return scope


if __name__ == '__main__':
    unittest.main()
