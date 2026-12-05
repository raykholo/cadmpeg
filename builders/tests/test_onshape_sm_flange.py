"""Pin the first flange's model rule and multi-edge miter parameters offline."""
import json
from pathlib import Path
import unittest

from test_onshape import SPECS, build, params, spec_errors


class FirstFlangeRuleTest(unittest.TestCase):
    def test_corner_rules_and_sizes_are_not_lost(self):
        for recipe, style, size, gap in (
            ('S03a', 'SIZED_ROUND', '4.0 mm', '0.5 mm'),
            ('S03b', 'SIZED_RECTANGLE', '4.0 mm', '0.5 mm'),
            ('S03c', 'SIMPLE', None, '0.5 mm'),
            ('S03d', 'SIZED_ROUND', '5.0 mm', '0.5 mm'),
            ('S03e', 'SIZED_ROUND', '4.0 mm', '0.8 mm'),
        ):
            with self.subTest(recipe=recipe):
                row, client = build(recipe)
                self.assertEqual(row['status'], 'ok', row['error'])
                start = [f for f in client.features if f['featureType'] == 'sheetMetalStart'][-1]
                p = params(start)
                self.assertEqual(p['defaultCornerStyle']['value'], style)
                self.assertEqual(p['minimalClearance']['expression'], gap)
                if size:
                    key = 'defaultSquareReliefWidth' if style == 'SIZED_RECTANGLE' else 'defaultRoundReliefDiameter'
                    self.assertEqual(p[key]['expression'], size)
                self.assertEqual(spec_errors(start['parameters'], SPECS['sheetMetalStart'], recipe), [])
                flange, = [f for f in client.features if f['featureType'] == 'sheetMetalFlange']
                p = params(flange)
                self.assertIs(p['autoMiter']['value'], True)
                self.assertIs(p['holdAdjacentEdges']['value'], False)
                self.assertIs(p['isPartialFlange']['value'], False)
                self.assertEqual(p['distance']['expression'], '20.0 mm')
                self.assertEqual(p['bendAngle']['expression'], '90.0 deg')
                self.assertEqual(spec_errors(flange['parameters'], SPECS['sheetMetalFlange'], recipe), [])

    def test_single_flange_uses_the_same_explicit_miter_defaults(self):
        row, client = build('S02a')
        self.assertEqual(row['status'], 'ok', row['error'])
        flange, = [f for f in client.features if f['featureType'] == 'sheetMetalFlange']
        self.assertIs(params(flange)['autoMiter']['value'], True)

    def test_bend_relief_rule_uses_thickness_scaled_width(self):
        for recipe, style, width in (
            ('S06a', 'OBROUND', '1.5'), ('S06b', 'RECTANGLE', '1.5'),
            ('S06c', 'OBROUND', '1.5'), ('S06d', 'OBROUND', '1.0625'),
            ('S03f', 'OBROUND', '1.0625'),
        ):
            with self.subTest(recipe=recipe):
                row, client = build(recipe)
                self.assertEqual(row['status'], 'ok', row['error'])
                start = [f for f in client.features if f['featureType'] == 'sheetMetalStart'][-1]
                p = params(start)
                self.assertEqual(p['defaultBendReliefStyle']['value'], style)
                self.assertEqual(p['defaultBendReliefScale']['expression'], width)
                self.assertEqual(p['defaultBendReliefDepthScale']['expression'], '2.0')
                self.assertEqual(spec_errors(start['parameters'], SPECS['sheetMetalStart'], recipe), [])

    def test_bend_position_maps_to_solidworks_material_side(self):
        # Default = SolidWorks material inside (outer face on the edge) = Onshape OUTER;
        # the alternative (S02e) = SolidWorks material outside = Onshape INNER.
        for recipe, alignment in (('S02a', 'OUTER'), ('S02b', 'OUTER'), ('S02e', 'INNER')):
            with self.subTest(recipe=recipe):
                row, client = build(recipe)
                self.assertEqual(row['status'], 'ok', row['error'])
                flange, = [f for f in client.features if f['featureType'] == 'sheetMetalFlange']
                self.assertEqual(params(flange)['flangeAlignment']['value'], alignment)


class FlangeAlignmentPayloadTest(unittest.TestCase):
    def test_s02_payloads(self):
        from test_onshape import ROOT
        import json
        pinned = json.loads((ROOT / 'tests' / 'fixtures_onshape_flange_alignment.json').read_text())
        for recipe, expected in pinned.items():
            with self.subTest(recipe=recipe):
                row, client = build(recipe)
                self.assertEqual(row['status'], 'ok', row['error'])
                flange, = [f for f in client.features if f['featureType'] == 'sheetMetalFlange']
                # Resolved edge ids belong to the document; pin the complete parameter
                # payload with a stable edge id, including query and parameter types.
                actual = params(flange)
                self.assertTrue(actual['edges']['queries'][0]['deterministicIds'])
                actual['edges']['queries'][0]['deterministicIds'] = ['selected-edge']
                self.assertEqual(actual, expected)
                self.assertEqual(spec_errors(flange['parameters'], SPECS['sheetMetalFlange'], recipe), [])

    def test_s02d_inner_face_datum_is_posted_as_the_converted_blind_distance(self):
        # S02d measures 20 from the inner face of a 2 mm sheet; the BLIND distance is
        # measured from the outer virtual sharp: 20 + 2 * tan(90 / 2) = 22, material inside.
        from test_onshape import design
        self.assertFalse(design('S02d').get('not_scripted'))
        row, client = build('S02d')
        self.assertEqual(row['status'], 'ok', row['error'])
        flange, = [f for f in client.features if f['featureType'] == 'sheetMetalFlange']
        p = params(flange)
        self.assertEqual(p['distance']['expression'], '22.0 mm')
        self.assertEqual(p['flangeAlignment']['value'], 'OUTER')
        self.assertEqual(p['limitType']['value'], 'BLIND')
        self.assertEqual(p['bendAngle']['expression'], '90.0 deg')
        self.assertIs(p['useDefaultRadius']['value'], True)
        self.assertEqual(spec_errors(flange['parameters'], SPECS['sheetMetalFlange'], 'S02d'), [])

    def test_height_datum_conversion_and_refusals(self):
        from test_onshape import runtime
        base = {'height': 20, 'angle': 90, 'height_datum': 'alternative_default_record_option', 'bend_position': 'default'}
        self.assertEqual(runtime.flange_distance(dict(base, height_datum='default'), 2), 20.0)
        self.assertEqual(runtime.flange_distance(base, 2), 22.0)
        self.assertAlmostEqual(runtime.flange_distance(dict(base, angle=60), 2), 20 + 2 * 3 ** -0.5, places=6)
        for app, text in ((dict(base, height_datum='tangent_bend'), 'no height measurement datum'),
                          (dict(base, bend_position='alternative_default_record_option'), 'no height measurement datum'),
                          (dict(base, angle=180), 'bend angle')):
            with self.subTest(app=app):
                with self.assertRaises(runtime.NotScripted) as caught:
                    runtime.flange_distance(app, 2)
                self.assertIn(text, str(caught.exception))
                self.assertNotIn('Onshape has no', str(caught.exception))

    def test_direction_retries_only_the_bend_direction_boolean(self):
        from test_onshape import runtime, design
        from copy import deepcopy

        class Probe:
            sheet = {'thickness': 2}
            def __init__(self, boxes):
                self.boxes = iter(boxes)
                self.posted, self.removed = [], []
            def resolve(self, selections):
                return [{'ids': ['selected-edge']}]
            def name(self, op, fallback):
                return fallback
            def add(self, payload):
                self.posted.append(payload)
                return str(len(self.posted))
            def measure(self):
                box = next(self.boxes)
                box["centroid"] = [(a + b) / 2 for a, b in zip(box["min"], box["max"])]
                return [box]
            def remove(self, fid):
                self.removed.append(fid)

        op = next(o for o in design('S02a')['ops'] if o.get('action') == 'flange')
        for direction, first, second in (
            ('+Z', {'min': [0, 0, -20], 'max': [100, 60, 2]}, {'min': [0, 0, 0], 'max': [100, 60, 20]}),
            ('-Z', {'min': [0, 0, 0], 'max': [100, 60, 20]}, {'min': [0, 0, -20], 'max': [100, 60, 2]}),
        ):
            with self.subTest(direction=direction):
                probe = Probe([first, second])
                app = dict(op['app'], direction=direction)
                self.assertEqual(runtime.Builder.sheet_flange(probe, op, app), '2')
                self.assertEqual(probe.removed, ['1'])
                before, after = map(params, deepcopy(probe.posted))
                self.assertIs(before['oppositeDirection']['value'], False)
                self.assertIs(after['oppositeDirection']['value'], True)
                before['oppositeDirection']['value'] = True
                self.assertEqual(before, after)


class RemainingFlangeOptionsTest(unittest.TestCase):
    def test_bend_relief_depth_below_onshape_range_is_not_scripted(self):
        # Recipe S02h posts defaultBendReliefDepthScale 0.5. sheetMetalStart.fs (library 3132) accepts 1.0 to 5.0.
        from test_onshape import design
        reason = design('S02h')['not_scripted']
        self.assertIn('defaultBendReliefDepthScale accepts 1.0 to 5.0', reason)
        row, client = build('S02h')
        self.assertEqual(row['status'], 'not_scripted')
        self.assertFalse(client.features)

    def test_unresolved_recipes_have_onshape_spec_evidence(self):
        from test_onshape import design
        for recipe, evidence in (('S04c', 'STRAIGHT, ROLLED and TEAR_DROP'),):
            with self.subTest(recipe=recipe):
                self.assertIn(evidence, design(recipe)['not_scripted'])
        self.assertEqual(SPECS['sheetMetalHem']['hemType']['options'], ['STRAIGHT', 'ROLLED', 'TEAR_DROP'])
        for name in ('sheetMetalStart', 'sheetMetalFlange'):
            self.assertFalse(any('transition' in key.lower() for key in SPECS[name]))


class BendTransitionAnswerKeyTest(unittest.TestCase):
    """S02i: no transition parameter in the flange feature specs, so it is built as S02a and its answer key says so."""

    def test_s02i_is_scripted_as_s02a_without_a_transition(self):
        from test_onshape import design
        s02a, s02i = design('S02a'), design('S02i')
        self.assertNotIn('not_scripted', s02i)
        self.assertEqual(s02i['ops'], s02a['ops'])
        self.assertNotIn('bend_transition', json.dumps(s02i['ops']))
        # S02a's geometry, plus the note on what was not applied
        self.assertEqual({k: v for k, v in s02i['expect'].items() if k != 'note'}, s02a['expect'])
        self.assertIn('volume', s02i['expect'])
        self.assertIn('bbox', s02i['expect'])
        self.assertNotIn('note', s02a['expect'])

    def test_s02i_posts_exactly_s02a_flange_parameters(self):
        posted = {}
        for recipe in ('S02a', 'S02i'):
            row, client = build(recipe)
            self.assertEqual(row['status'], 'ok', row['error'])
            flange, = [f for f in client.features if f['featureType'] == 'sheetMetalFlange']
            p = params(flange)
            p['edges']['queries'][0]['deterministicIds'] = ['selected-edge']
            self.assertFalse(any('transition' in key.lower() for key in p))
            self.assertEqual(spec_errors(flange['parameters'], SPECS['sheetMetalFlange'], recipe), [])
            posted[recipe] = (p, [f['featureType'] for f in client.features])
        self.assertEqual(posted['S02i'], posted['S02a'])
        from test_onshape import ROOT
        pinned = json.loads((ROOT / 'tests' / 'fixtures_onshape_flange_alignment.json').read_text())
        self.assertEqual(posted['S02i'][0], pinned['S02a'])

    def test_results_row_carries_the_answer_key_note(self):
        from test_onshape import Recorder, design, output_scratch, runtime
        import contextlib
        import io
        d = design('S02i')
        with output_scratch() as out, contextlib.redirect_stdout(io.StringIO()):
            [row] = runtime.run(Recorder(d), out, designs=[d])
            written = json.loads((Path(out) / row['output'] / 'results.json').read_text())
        self.assertEqual(row['status'], 'ok', row['error'])
        [saved] = [r for r in written if r['id'] == 'S02i']
        for note in (row['answer_key_note'], saved['answer_key_note']):
            self.assertIn('bend transition: builder default (no transition parameter in the flange feature spec)', note)
            self.assertIn('requested Arc/Straight Line not applied', note)
        a_row, _ = build('S02a')
        self.assertNotIn('answer_key_note', a_row)

    def test_answer_key_is_the_single_s02i_exception(self):
        import copy
        import core
        from test_onshape import SPEC
        rows = [(r['id'] + letter) for r in SPEC['recipes'] for letter, v in r['variants'].items() if 'answer_key' in v]
        self.assertEqual(rows, ['S02i'])
        self.assertEqual(core.ANSWER_KEY_EXCEPTIONS, {('onshape', 'S02i')})
        spec = copy.deepcopy(SPEC)
        s02 = next(r for r in spec['recipes'] if r['id'] == 'S02')
        s02['variants']['b']['answer_key'] = dict(s02['variants']['i']['answer_key'])
        with self.assertRaisesRegex(ValueError, 'answer_key is allowed only on onshape S02i'):
            core.validate_spec(spec)


class PartialFlangeTest(unittest.TestCase):
    def test_partial_flange_payloads(self):
        for recipe, first in (("S02f", "20.0 mm"), ("S02g", "10.0 mm")):
            with self.subTest(recipe=recipe):
                row, client = build(recipe)
                self.assertEqual(row["status"], "ok", row["error"])
                planes = [f for f in client.features if f["featureType"] == "cPlane"]
                self.assertEqual([params(f)["offset"]["expression"] for f in planes],
                                 [first, "70.0 mm"])
                flange, = [f for f in client.features if f["featureType"] == "sheetMetalFlange"]
                payload = [f for f in client.features if f["featureType"] in ("cPlane", "sheetMetalFlange")]
                pinned = json.loads(Path(__file__).with_name("onshape_partial_flanges.json").read_text())
                self.assertEqual(payload, pinned[recipe])
                p = params(flange)
                self.assertTrue(p["isPartialFlange"]["value"])
                self.assertTrue(p["hasSecondBound"]["value"])
                self.assertFalse(p["flipFlangeBounds"]["value"])
                self.assertEqual(p["chainType"]["value"], "PER_EDGE")
                for prefix in ("first", "second"):
                    self.assertEqual(p[prefix + "BoundType"]["value"], "UP_TO_ENTITY")
                    self.assertNotIn(prefix + "BoundOffset", p)
                    self.assertTrue(p[prefix + "BoundingEntity"]["queries"][0]["deterministicIds"])
                self.assertEqual(spec_errors(flange["parameters"], SPECS["sheetMetalFlange"], recipe), [])
