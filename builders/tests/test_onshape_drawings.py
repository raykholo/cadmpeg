"""Drawing companions D13a to D18a on the Onshape builder: the mock answers the drawing API the runtime calls."""
import contextlib
import copy
import importlib.util
import io
import shutil
import json
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'gen'))
sys.path.insert(0, str(ROOT / 'mock'))

from emit_onshape import designs, reason  # noqa: E402
from onshape_com import Application  # noqa: E402

_spec = importlib.util.spec_from_file_location('build_onshape_drawings', ROOT / 'dist' / 'onshape' / 'build_onshape.py')
runtime = importlib.util.module_from_spec(_spec)
_spec.loader.exec_module(runtime)

SPEC = json.loads((ROOT / 'spec' / 'recipes' / 'onshape.json').read_text(encoding='utf-8'))
COMPANIONS = dict(D13a='P03a', D14a='P03b', D15a='P07a', D16a='P08a', D17a='P06a', D18a='P06b')


def design(design_id, spec=None):
    return next(d for d in designs(spec or SPEC) if d['id'] == design_id)


class Recorder(Application):
    """The mock, keeping every call with its body."""

    def __init__(self, design):
        super().__init__(design)
        self.sent = []

    def call(self, method, path, query=None, body=None, raw=False):
        self.sent.append((method, path, copy.deepcopy(body)))
        return super().call(method, path, query, body, raw)

    def drawing_posts(self):
        return [(m, p, b) for m, p, b in self.sent if '/drawings/' in p or '/metadata/' in p or p.startswith('/translations')]


FOLDERS = []


def run(client, d):
    """runtime.run in a new scratch folder (removed when the module's tests end), its console output swallowed."""
    folder = tempfile.mkdtemp(prefix='onshape-drawing-')
    FOLDERS.append(folder)
    with contextlib.redirect_stdout(io.StringIO()):
        [row] = runtime.run(client, folder, designs=[d])
    return row, Path(folder) / row['output']


def tearDownModule():
    for folder in FOLDERS:
        shutil.rmtree(folder, ignore_errors=True)


def build(d, setup=None):
    client = Recorder(d)
    if setup:
        setup(client)
    row, folder = run(client, d)
    return row, client, folder


def modifies(client):
    return [b for m, p, b in client.sent if m == 'POST' and p.endswith('/modify')]


class DrawingCompanionTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        runtime.POLL_SECONDS = 0.0

    def test_every_companion_is_scripted_and_carries_its_model(self):
        for rid, model in COMPANIONS.items():
            d = design(rid)
            self.assertNotIn('not_scripted', d, rid)
            self.assertEqual(d['model']['id'], model)
            source = design(model)
            self.assertEqual((d['model']['ops'], d['model']['expect']), (source['ops'], source['expect']), rid)

    def test_each_companion_builds_with_its_files_and_the_call_sequence(self):
        for rid, model in COMPANIONS.items():
            row, client, folder = build(design(rid))
            self.assertEqual(row['status'], 'ok', (rid, row['error']))
            self.assertEqual(row['files'], [rid + '.pdf', rid + '.dxf', rid + '.drawing.json'])
            for name in row['files']:
                self.assertTrue((folder / name).read_bytes(), name)
            self.assertTrue((folder / row['files'][0]).read_bytes().startswith(b'%PDF'))
            self.assertEqual(row['element'], next(iter(client.drawing.drawings)))
            self.assertNotIn('fetch_calls', row)
            # the model first, in a Part Studio of its own
            [studio] = [b for m, p, b in client.sent if m == 'POST' and p.startswith('/partstudios/') and p.count('/') == 5]
            self.assertEqual(studio, {'name': '%s for %s' % (model, rid)})
            kinds = []
            for m, p, b in client.drawing_posts():
                if m == 'POST' and p.endswith('/create'):
                    kinds.append('create')
                elif m == 'POST' and p.endswith('/modify'):
                    kinds.append(b['jsonRequests'][0]['messageName'])
                elif m == 'POST' and p.startswith('/metadata/'):
                    kinds.append('metadata')
                elif m == 'POST' and p.endswith('/translations'):
                    kinds.append(b['formatName'])
            self.assertEqual(kinds, ['create', 'onshapeCreateViews', 'onshapeCreateViews', 'onshapeEditViews',
                                     'onshapeCreateAnnotations', 'metadata', 'DRAWING_JSON', 'PDF', 'DXF'], rid)
            exports = [b for m, p, b in client.sent if m == 'POST' and p.endswith('/translations')]
            self.assertTrue(all(b['storeInDocument'] is False for b in exports))
            self.assertEqual([b.get('destinationName') for b in exports[1:]], [rid, rid])
            # one document, no storeInDocument true anywhere
            self.assertNotIn('"storeInDocument": true', json.dumps([b for _, _, b in client.sent]))

    def test_the_drawing_is_created_in_iso_a4_first_angle_with_no_views(self):
        row, client, _ = build(design('D13a'))
        [made] = client.drawing.created
        self.assertEqual(made, {'drawingName': 'D13a', 'elementId': client.drawing.drawings[row['element']]['model'],
                                'views': 'zero', 'standard': 'ISO', 'units': 'MILLIMETER', 'size': 'A4',
                                'projection': 'FIRST_ANGLE', 'titleblock': True, 'border': True})

    def test_the_views_are_one_modify_with_a_front_two_projections_and_an_iso(self):
        row, client, _ = build(design('D13a'))
        first = modifies(client)[0]
        self.assertEqual(first['jsonRequests'][0]['formatVersion'], '2021-01-01')
        base, right, top, iso = first['jsonRequests'][0]['views']
        self.assertEqual((base['viewType'], base['orientation'], base['logicalId']), ('TopLevel', 'front', 'base'))
        self.assertEqual(base['scale'], {'scaleSource': 'Custom', 'numerator': 1, 'denumerator': 1})
        self.assertEqual(base['reference']['idTag'], 'JHD')
        self.assertEqual(iso['scale'], {'scaleSource': 'Custom', 'numerator': 1, 'denumerator': 2})
        for view in (right, top, iso):
            self.assertEqual((view['viewType'], view['parentView']), ('Projected', {'logicalId': 'base'}))
        # first angle: the Right view stands left of the Front view and the Top view below it
        self.assertLess(right['position']['x'], base['position']['x'])
        self.assertEqual(right['position']['y'], base['position']['y'])
        self.assertLess(top['position']['y'], base['position']['y'])
        self.assertEqual(top['position']['x'], base['position']['x'])
        w, h = runtime.SHEET_INCHES
        for view in (base, right, top, iso):
            self.assertTrue(0 < view['position']['x'] < w and 0 < view['position']['y'] < h)

    def test_the_section_cuts_the_front_view_through_its_top_and_bottom_edges_at_x(self):
        row, client, _ = build(design('D13a'))
        section = modifies(client)[1]['jsonRequests'][0]['views'][0]
        self.assertEqual((section['viewType'], section['sectionType']), ('Section', 'Vertical'))
        top, bottom = section['attachmentPoints']
        self.assertEqual((top['coordinate'], bottom['coordinate']), ([0.0, 0.01, 0.0], [0.0, 0.0, 0.0]))
        self.assertEqual((top['snapPointType'], bottom['snapPointType']), ('ModeNear', 'ModeNear'))
        self.assertEqual({top['viewId'], bottom['viewId'], section['parentViewId']}, {'V%s1' % row['element']})
        self.assertNotEqual(top['uniqueId'], bottom['uniqueId'])
        edit = modifies(client)[2]['jsonRequests'][0]
        self.assertEqual(edit['messageName'], 'onshapeEditViews')
        self.assertEqual(edit['views'], [{'logicalId': 'section', 'labelDefinition': {'letter': 'A'}}])

    def test_a_front_edge_with_both_cut_points_as_its_ends_is_used_whole(self):
        d = design('D13a')

        client = Recorder(d)
        original = type(client.drawing).edges

        def with_cut(state, view):
            found = original(state, view)
            if view == 'front':
                found.append({'type': 'line', 'visible': True, 'uniqueId': 'cut', 'data': {'start': [0.0, 0.01, 0.0], 'end': [0.0, 0.0, 0.0]}})
            return found
        type(client.drawing).edges = with_cut
        try:
            row, _ = run(client, d)
        finally:
            type(client.drawing).edges = original
        self.assertEqual(row['status'], 'ok', row['error'])
        top, bottom = modifies(client)[1]['jsonRequests'][0]['views'][0]['attachmentPoints']
        self.assertEqual((top['uniqueId'], top['snapPointType']), ('cut', 'ModeStart'))
        self.assertEqual((bottom['uniqueId'], bottom['snapPointType']), ('cut', 'ModeEnd'))

    def test_dimensions_are_one_request_snapped_to_the_geometry_of_a_view(self):
        row, client, _ = build(design('D13a'))
        request = modifies(client)[3]['jsonRequests'][0]
        self.assertEqual(request['messageName'], 'onshapeCreateAnnotations')
        notes = request['annotations']
        self.assertEqual(len(notes), len(design('D13a')['ops'][0]['dimensions']))
        for note in notes:
            self.assertEqual(note['type'], 'Onshape::Dimension::PointToPoint')
            p2p = note['pointToPointDimension']
            self.assertEqual(p2p['formatting']['type'], 'Onshape::Formatting::Dimension')
            self.assertEqual(p2p['textPosition']['type'], 'Onshape::Reference::Point')
            self.assertEqual(len(p2p['textPosition']['coordinate']), 3)
        values = [d['value'] for d in design('D13a')['ops'][0]['dimensions']]
        for note, value in zip(notes, values):
            a, b = (note['pointToPointDimension'][k]['coordinate'] for k in ('point1', 'point2'))
            self.assertAlmostEqual(math_dist(a, b) * 1000.0, value, 6)
        # the hole's centre is a circle centre of the Top view; the left face is reached by a point on its edge
        hole = notes[3]['pointToPointDimension']
        self.assertEqual((hole['point1']['snapPointType'], hole['point2']['snapPointType']), ('ModeNear', 'ModeCenter'))
        self.assertEqual(hole['point2']['coordinate'], [0.0, 0.0, 0.0])
        # the overall height is read in the Front view, between two corners
        height = notes[2]['pointToPointDimension']
        self.assertEqual({height['point1']['snapPointType'], height['point2']['snapPointType']} - {'ModeStart', 'ModeEnd'}, set())
        self.assertEqual(height['point1']['viewId'], 'V%s1' % row['element'])

    def test_every_dimension_of_every_companion_finds_its_view(self):
        for rid in COMPANIONS:
            row, client, _ = build(design(rid))
            self.assertEqual(row['status'], 'ok', (rid, row['error']))
            notes = modifies(client)[3]['jsonRequests'][0]['annotations']
            self.assertEqual(len(notes), len(design(rid)['ops'][0]['dimensions']), rid)

    def test_a_disc_diameter_is_read_between_two_corners_of_the_front_view(self):
        row, client, _ = build(design('D16a'))
        first = modifies(client)[3]['jsonRequests'][0]['annotations'][0]['pointToPointDimension']
        self.assertEqual(first['point1']['coordinate'], [-0.03, 0.005, 0.0])

    def test_the_title_block_sets_title_and_drawn_by(self):
        row, client, _ = build(design('D14a'))
        self.assertEqual(client.drawing.uploaded, [{'propertyId': 'P_Title', 'value': 'P03b drawing'},
                                                   {'propertyId': 'P_Drawn_by', 'value': 'Fixture Builder'}])

    def test_a_missing_title_block_property_fails_naming_it(self):
        class NoDesigner(Recorder):
            def call(self, method, path, query=None, body=None, raw=False):
                status, out = super().call(method, path, query, body, raw)
                if method == 'GET' and path.startswith('/metadata/'):
                    out = {'properties': [p for p in out['properties'] if p['name'] not in ('Drawn by', 'Designer')]}
                return status, out
        d = design('D13a')
        row, _ = run(NoDesigner(d), d)
        self.assertEqual(row['status'], 'failed')
        self.assertIn('Drawn by', row['error'])

    def test_the_export_check_reads_five_views_and_the_dimension_count(self):
        row, client, folder = build(design('D17a'))
        data = json.loads((folder / 'D17a.drawing.json').read_text())
        sheet = data['sheets'][0]
        self.assertEqual(len(sheet['views']), 5)
        self.assertEqual(len(sheet['annotations']), 5)

    def test_without_a_section_the_drawing_shows_four_views(self):
        d = copy.deepcopy(design('D13a'))
        d['ops'][0]['views'] = [v for v in d['ops'][0]['views'] if v['type'] != 'section']
        row, client, folder = build(d)
        self.assertEqual(row['status'], 'ok', row['error'])
        self.assertEqual(len(json.loads((folder / 'D13a.drawing.json').read_text())['sheets'][0]['views']), 4)
        self.assertEqual([b['jsonRequests'][0]['messageName'] for b in modifies(client)], ['onshapeCreateViews', 'onshapeCreateAnnotations'])

    def test_a_failed_modify_item_fails_the_row_with_its_description(self):
        for message in ('onshapeCreateViews', 'onshapeCreateAnnotations', 'onshapeEditViews'):
            row, client, _ = build(design('D13a'), lambda c, m=message: c.drawing.fail_item.update({m: 'view cannot be placed'}))
            self.assertEqual(row['status'], 'failed', message)
            self.assertIn('item 1 is Failed: view cannot be placed', row['error'], message)
            self.assertEqual(row['files'], [])

    def test_a_modify_that_stays_active_fails_after_sixty_polls(self):
        row, client, _ = build(design('D13a'), lambda c: setattr(c.drawing, 'active_polls', 10 ** 6))
        self.assertEqual(row['status'], 'failed')
        self.assertIn('still active after 60 polls', row['error'])
        self.assertEqual(len([1 for m, p, b in client.sent if p.startswith('/drawings/modify/status/')]), 60)

    def test_a_modify_that_is_active_a_while_is_polled_until_done(self):
        row, client, _ = build(design('D13a'), lambda c: setattr(c.drawing, 'active_polls', 2))
        self.assertEqual(row['status'], 'ok', row['error'])

    def test_a_model_absent_from_the_spec_is_not_scripted_with_the_exact_reason(self):
        spec = copy.deepcopy(SPEC)
        spec['recipes'] = [r for r in spec['recipes'] if r['id'] != 'P03']
        d = design('D13a', spec)
        self.assertEqual(d['not_scripted'], 'model P03a not made by the Onshape builder')
        self.assertNotIn('model', d)
        client = Recorder(d)
        row, _ = run(client, d)
        self.assertEqual((row['status'], row['error']), ('not_scripted', 'model P03a not made by the Onshape builder'))
        self.assertEqual(row['build_calls'], 0)

    def test_a_model_that_is_not_scripted_is_not_scripted_too(self):
        spec = copy.deepcopy(SPEC)
        next(r for r in spec['recipes'] if r['id'] == 'P07')['variants']['a'].update(scripted=False, why_not='no')
        self.assertEqual(design('D15a', spec)['not_scripted'], 'model P07a not made by the Onshape builder')

    def test_a_wrong_dimension_value_fails_the_self_check(self):
        d = copy.deepcopy(design('D13a'))
        d['ops'][0]['dimensions'][0]['value'] = 21
        client = Recorder(d)
        row, _ = run(client, d)
        self.assertEqual(row['status'], 'failed')
        self.assertIn('dimension 1', row['error'])
        self.assertIn('not the value 21', row['error'])
        self.assertEqual([b for b in modifies(client) if b['jsonRequests'][0]['messageName'] == 'onshapeCreateAnnotations'], [])

    def test_a_point_no_view_shows_fails_the_row(self):
        d = copy.deepcopy(design('D13a'))
        dim = d['ops'][0]['dimensions'][0]
        dim.update(between=[[-3, -14, 5], [3, -14, 5]], value=6)  # two points on no edge of any view
        row, client, _ = build(d)
        self.assertEqual(row['status'], 'failed')
        self.assertIn('no view shows both points', row['error'])

    def test_a_view_in_error_or_a_dangling_dimension_fails_the_check(self):
        row, client, _ = build(design('D13a'), lambda c: c.drawing.error_state.update(top=3))
        self.assertEqual(row['status'], 'failed')
        self.assertIn('errorState 3', row['error'])
        self.assertEqual(runtime.bad_state([{'a': {'pointToPointDimension': {'isDangling': True}}}]), 'isDangling')
        self.assertEqual(runtime.bad_state([{'errorState': 2}, {'errorState': {'value': 4, 'description': 'x'}}]), 'errorState 4: x')
        self.assertEqual(runtime.bad_state([{'errorState': {'value': 0}}]), '')

    def test_a_wrong_view_count_fails_the_check(self):
        d = copy.deepcopy(design('D13a'))
        original = runtime.Drawing.create_views

        def fewer(self):
            return original(self) + 1
        runtime.Drawing.create_views = fewer
        try:
            row, _, _ = build(d)
        finally:
            runtime.Drawing.create_views = original
        self.assertEqual(row['status'], 'failed')
        self.assertIn('shows 5 views, not 6', row['error'])

    def test_views_that_carry_no_names_are_found_through_the_drawing_export(self):
        row, client, _ = build(design('D13a'), lambda c: setattr(c.drawing, 'bare_views', True))
        self.assertEqual(row['status'], 'ok', row['error'])
        exports = [b['formatName'] for m, p, b in client.sent if m == 'POST' and p.endswith('/translations')]
        self.assertEqual(exports, ['DRAWING_JSON', 'DRAWING_JSON', 'PDF', 'DXF'])

    def test_an_export_format_the_drawing_lacks_fails(self):
        row, client, _ = build(design('D13a'), lambda c: setattr(c.drawing, 'formats', ['PDF', 'DRAWING_JSON']))
        self.assertEqual(row['status'], 'failed')
        self.assertIn('cannot be exported as DXF', row['error'])

    def test_the_format_names_are_taken_from_the_list_in_its_own_case(self):
        row, client, _ = build(design('D13a'), lambda c: setattr(c.drawing, 'formats', ['Pdf', 'dxf', 'DRAWING_JSON']))
        self.assertEqual(row['status'], 'ok', row['error'])
        exports = [b['formatName'] for m, p, b in client.sent if m == 'POST' and p.endswith('/translations')]
        self.assertEqual(exports[-2:], ['Pdf', 'dxf'])

    def test_a_measured_value_is_compared_in_millimetres_or_metres(self):
        d = Application(design('D13a'))
        drawing = runtime.Drawing(d, 'd', 'w', 'e', {'id': 'D13a'}, {'dimensions': [{'value': 20}]}, Path('.'), [])
        drawing.deid = 'x'
        for measurement, ok in ((20.0, True), (0.02, True), (21.0, False)):
            payload = json.dumps({'sheets': [{'views': [], 'annotations': [{'type': 'Onshape::Dimension::PointToPoint',
                                                                           'pointToPointDimension': {'measurement': measurement}}]}]}).encode()
            drawing.translate = lambda name, extra=None, payload=payload: payload
            if ok:
                drawing.check_json(0)
            else:
                with self.assertRaises(RuntimeError):
                    drawing.check_json(0)

    def test_the_drawing_analysis_accepts_the_drawing_op_and_names_what_it_does_not_make(self):
        op = design('D13a')['ops']
        self.assertEqual(runtime.static_reason(op), '')
        for key, value, text in (('parts_list', {'placement': 'top_right'}, 'parts_list'),
                                 ('sheet', 'A3', 'A4 landscape'), ('balloons', True, 'balloons')):
            bad = copy.deepcopy(op)
            bad[0][key] = value
            self.assertIn(text, runtime.static_reason(bad), key)
        extra = copy.deepcopy(op) + copy.deepcopy(op)
        self.assertIn('only operation', runtime.static_reason(extra))
        bad = copy.deepcopy(op)
        bad[0]['dimensions'][0]['type'] = 'radius'
        self.assertIn('linear dimensions', runtime.static_reason(bad))

    def test_a_download_is_a_raw_call_and_every_call_is_counted(self):
        row, client, _ = build(design('D13a'))
        self.assertEqual(row['build_calls'], client.calls - 1)  # all but the call that made the document

    def test_the_mock_projects_as_the_runtime_does(self):
        # Top: (x, y); Right: (y, z); Front: (x, z), metres.
        self.assertEqual(runtime.project('front', [10, -15, 4]), (0.01, 0.004))
        self.assertEqual(runtime.project('top', [10, -15, 4]), (0.01, -0.015))
        self.assertEqual(runtime.project('right', [10, -15, 4]), (-0.015, 0.004))


def math_dist(a, b):
    return sum((x - y) ** 2 for x, y in zip(a, b)) ** 0.5


if __name__ == '__main__':
    unittest.main()
