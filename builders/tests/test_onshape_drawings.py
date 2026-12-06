"""Drawing companions D13a to D18a on the Onshape builder: the mock answers the drawing API the runtime calls."""
import contextlib
import copy
import importlib.util
import io
import re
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
    from unittest.mock import patch
    refusal = runtime.output_refusal
    with patch.object(runtime, "output_refusal",
                      side_effect=lambda path: None if str(path) == folder else refusal(path)):
        with contextlib.redirect_stdout(io.StringIO()):
            [row] = runtime.run(client, folder, designs=[d])
    return row, Path(folder) / row['output']


SLEEPS = []
runtime.SLEEP = SLEEPS.append  # no test sleeps; the delays asked for are recorded


def run_many(client, designs, folder=None, **kw):
    """runtime.run of several designs in one output folder (a fresh one unless given); returns (rows, output parent)."""
    if folder is None:
        folder = tempfile.mkdtemp(prefix='onshape-drawing-')
        FOLDERS.append(folder)
    from unittest.mock import patch
    refusal = runtime.output_refusal
    with patch.object(runtime, "output_refusal",
                      side_effect=lambda path: None if str(path) == str(folder) else refusal(path)):
        with contextlib.redirect_stdout(io.StringIO()):
            rows = runtime.run(client, folder, designs=designs, **kw)
    return rows, Path(folder)


def throttling(design, **switches):
    client = Recorder(design)

    def raise_throttled(method, path, status, retry_after):
        raise runtime.throttle_error(method, path, status, retry_after)
    client.on_throttle = raise_throttled
    for name, value in switches.items():
        setattr(client.drawing, name, value)
    return client


def leftovers(folder):
    return json.loads((folder / 'leftovers.json').read_text())


def cleanup_folders():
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
    def setUp(self):
        del SLEEPS[:]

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

    def test_a_modify_that_stays_active_times_out_after_the_bounded_backoff(self):
        row, client, _ = build(design('D13a'), lambda c: setattr(c.drawing, 'active_polls', 10 ** 6))
        self.assertEqual(row['status'], 'failed')
        self.assertIn('timed out waiting for modify (Add views)', row['error'])
        self.assertEqual(len([1 for m, p, b in client.sent if p.startswith('/drawings/modify/status/')]), runtime.MAX_POLLS)
        self.assertEqual(runtime.MAX_POLLS, 16)
        # the first poll is at once; then 1, 2, 4, 8, then 15 s apart, 180 s in all
        self.assertEqual(SLEEPS[:6], [1, 2, 4, 8, 15, 15])
        self.assertEqual((len(SLEEPS), max(SLEEPS), sum(SLEEPS)), (15, 15, 180))

    def test_a_modify_that_is_active_a_while_is_polled_until_done(self):
        row, client, _ = build(design('D13a'), lambda c: setattr(c.drawing, 'active_polls', 2))
        self.assertEqual(row['status'], 'ok', row['error'])
        self.assertEqual(SLEEPS[:2], [1, 2])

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
            drawing.json_raw = None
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
        self.assertEqual(row['build_calls'], client.calls - 2)  # all but the account call and the call that made the document

    def test_the_mock_projects_as_the_runtime_does(self):
        # Top: (x, y); Right: (y, z); Front: (x, z), metres.
        self.assertEqual(runtime.project('front', [10, -15, 4]), (0.01, 0.004))
        self.assertEqual(runtime.project('top', [10, -15, 4]), (0.01, -0.015))
        self.assertEqual(runtime.project('right', [10, -15, 4]), (-0.015, 0.004))


class ThrottleTest(unittest.TestCase):
    def setUp(self):
        del SLEEPS[:]

    def test_a_429_during_a_drawing_poll_stops_the_whole_run(self):
        first, second = design('D13a'), design('D14a')
        client = throttling(first, throttle_poll=2)
        rows, folder = run_many(client, [first, second])
        [row] = rows  # the second design is not attempted
        self.assertEqual(row['status'], 'failed')
        self.assertRegex(row['error'], r'^Onshape throttled GET /drawings/modify/status/')
        self.assertIn('(status 429, Retry-After 82800); stopping this run', row['error'])
        self.assertEqual(int(re.search(r'Onshape throttled .*?Retry-After (\d+)?', row['error'])[1]), 82800)
        self.assertEqual([p for m, p, b in client.sent if m == 'DELETE'], [])
        self.assertEqual(len([1 for m, p, b in client.sent if m == 'POST' and re.fullmatch(r'/partstudios/d/\w+/w/\w+', p)]), 1)
        self.assertEqual(SLEEPS, [])  # never slept through
        out = folder / row['output']
        self.assertEqual([r['id'] for r in json.loads((out / 'results.json').read_text())], ['D13a'])
        self.assertTrue((out / 'trace.json').is_file())
        log = (out / 'run.log').read_text()
        self.assertIn('Stopped', (out / 'run.log').read_text())
        pending = leftovers(folder)
        self.assertEqual([e['design'] for e in pending], ['D13a', 'D13a'])
        for entry in pending:  # the ids reach run.log and leftovers.json, never results.json
            self.assertIn(entry['element'], log)
            self.assertNotIn(entry['element'], (out / 'results.json').read_text())

    def test_the_next_run_deletes_exactly_the_leftovers_first(self):
        first = design('D13a')
        _, folder = run_many(throttling(first, throttle_poll=2), [first])
        pending = leftovers(folder)
        second = Recorder(design('D14a'))
        rows, _ = run_many(second, [design('D14a')], folder)
        self.assertEqual(rows[0]['status'], 'ok', rows[0]['error'])
        # the drawing goes before its Part Studio (as Elements.cleanup orders them), not in the order of the file
        self.assertEqual([e['kind'] for e in pending], ['Part Studio', 'drawing'])
        self.assertEqual([(m, p) for m, p, b in second.sent[:2]],
                         [('DELETE', '/elements/d/%s/w/%s/e/%s' % (e['document'], e['workspace'], e['element'])) for e in reversed(pending)])
        self.assertEqual([m for m, p, b in second.sent if m == 'DELETE'], ['DELETE', 'DELETE'])
        self.assertEqual(leftovers(folder), [])

    def test_a_run_into_a_document_deletes_only_that_documents_leftovers(self):
        folder = Path(tempfile.mkdtemp(prefix='onshape-drawing-'))
        FOLDERS.append(str(folder))
        mine, other = 'd' * 24, 'a' * 24
        rows = [{'document': doc, 'workspace': 'w' * 24, 'element': 'X' + doc[0], 'design': 'D13a'} for doc in (mine, other)]
        (folder / 'leftovers.json').write_text(json.dumps(rows))
        client = Recorder(design('D14a'))
        run_many(client, [design('D14a')], folder, document=mine)
        self.assertEqual([p for m, p, b in client.sent if m == 'DELETE'], ['/elements/d/%s/w/%s/e/Xd' % (mine, 'w' * 24)])
        self.assertEqual(leftovers(folder), [rows[1]])

    def test_a_404_counts_as_gone_and_a_throttle_while_deleting_stops_the_run(self):
        folder = Path(tempfile.mkdtemp(prefix='onshape-drawing-'))
        FOLDERS.append(str(folder))
        rows = [{'document': 'd' * 24, 'workspace': 'w' * 24, 'element': 'X%d' % i, 'design': 'D13a'} for i in range(2)]
        (folder / 'leftovers.json').write_text(json.dumps(rows))
        client = Recorder(design('D14a'))
        client.drawing.delete_status = {'X0': 404}
        client.drawing.throttle_delete = False
        original = client.call

        def second_throttles(method, path, query=None, body=None, raw=False):
            if method == 'DELETE' and path.endswith('/X1'):
                raise runtime.throttle_error(method, path, 429, '82800')
            return original(method, path, query, body, raw)
        client.call = second_throttles
        out, _ = run_many(client, [design('D14a')], folder)
        # no design was attempted and no document was made; one failed row carries the throttle, so the results are not empty
        self.assertEqual([(r['id'], r['status']) for r in out], [('D14a', 'failed')])
        self.assertRegex(out[0]['error'], r'Onshape throttled DELETE .*Retry-After 82800')
        self.assertEqual(leftovers(folder), [rows[1]])
        self.assertEqual([p for m, p, b in client.sent if not p.startswith('/elements/')], [])

    def test_a_success_leaves_the_leftovers_file_empty(self):
        d = design('D13a')
        rows, folder = run_many(Recorder(d), [d])
        self.assertEqual(rows[0]['status'], 'ok', rows[0]['error'])
        self.assertEqual(leftovers(folder), [])

    def test_the_real_client_raises_on_429_or_a_retry_after_and_counts_the_call(self):
        class Response:
            def __init__(self, status, headers):
                self.status, self.headers = status, headers

            def read(self):
                return b'{}'

            def getheader(self, name):
                return self.headers.get(name)

        class Connection:
            answers = []

            def __init__(self, *args, **kwargs):
                pass

            def request(self, *args, **kwargs):
                pass

            def getresponse(self):
                return Connection.answers.pop(0)
        original = runtime.http.client.HTTPSConnection
        runtime.http.client.HTTPSConnection = Connection
        try:
            for status, headers in ((429, {'Retry-After': '82800'}), (429, {}), (503, {'Retry-After': '5'})):
                Connection.answers = [Response(status, headers)]
                client = runtime.OnshapeClient('a' * 20, 'b' * 20, 10)
                with self.assertRaises(runtime.Throttled) as caught:
                    client.call('GET', '/documents/dd')
                self.assertEqual(str(caught.exception), 'Onshape throttled GET /documents/dd (status %s, Retry-After %s); stopping this run'
                                 % (status, headers.get('Retry-After')))
                self.assertEqual(client.calls, 1)
            Connection.answers = [Response(200, {})]
            self.assertEqual(runtime.OnshapeClient('a' * 20, 'b' * 20, 10).call('GET', '/x'), (200, {}))
        finally:
            runtime.http.client.HTTPSConnection = original


class ReserveTest(unittest.TestCase):
    def test_a_budget_below_the_reserve_skips_the_drawing_with_no_call_for_it(self):
        d = design('D13a')
        client = Recorder(d)
        client.max_calls = runtime.DRAWING_CALL_RESERVE + 1  # the account call and the document call have used two
        row, folder = run(client, d)
        # the portal's rows know ok, failed, not_scripted and skipped_built, so the skip is a not_scripted row
        self.assertEqual(row['status'], 'not_scripted')
        self.assertEqual(row['error'], 'call budget left %d is below the drawing reserve %d; run it with --max-calls %d or more'
                         % (runtime.DRAWING_CALL_RESERVE - 1, runtime.DRAWING_CALL_RESERVE, runtime.DRAWING_CALL_RESERVE + 8))
        self.assertEqual(row['build_calls'], 0)
        self.assertEqual([m for m, p, b in client.sent], ['GET', 'POST'])  # only the account and the document
        self.assertEqual(json.loads((folder / 'results.json').read_text())[0]['status'], 'not_scripted')

    def test_a_budget_at_the_reserve_builds_it(self):
        d = design('D13a')
        client = Recorder(d)
        client.max_calls = runtime.DRAWING_CALL_RESERVE + 2
        row, _ = run(client, d)
        self.assertEqual(row['status'], 'ok', row['error'])

    def test_a_throttle_error_carries_no_onshape_ids(self):
        exc = runtime.throttle_error('GET', '/drawings/modify/status/%s?x=1' % ('a1' * 12), 429, '54000')
        self.assertEqual(str(exc), 'Onshape throttled GET /drawings/modify/status/<id> (status 429, Retry-After 54000); stopping this run')
        self.assertRegex(str(exc), r'Onshape throttled .*?Retry-After (\d+)?')

    def test_the_reserve_is_the_worst_drawing_at_every_poll_bound_and_its_cleanup(self):
        worst = 0
        for rid in COMPANIONS:
            row, client, _ = build(design(rid), lambda c: setattr(c.drawing, 'bare_views', True))
            polled = len([1 for m, p, b in client.sent if m == 'POST' and (p.endswith('/modify') or p.endswith('/translations'))])
            worst = max(worst, row['build_calls'] + polled * (runtime.MAX_POLLS - 1) + 2)
        self.assertEqual(runtime.DRAWING_CALL_RESERVE, worst)


class CleanupTest(unittest.TestCase):
    def setUp(self):
        del SLEEPS[:]

    def test_a_failing_modify_item_deletes_the_drawing_then_the_studio(self):
        d = design('D13a')
        client = Recorder(d)
        client.drawing.fail_item['onshapeCreateAnnotations'] = 'dimension refused'
        rows, folder = run_many(client, [d])
        [row] = rows
        self.assertEqual(row['status'], 'failed')
        self.assertIn('item 1 is Failed: dimension refused', row['error'])
        self.assertNotIn('cleanup', row['error'])
        deletes = [p for m, p, b in client.sent if m == 'DELETE']
        self.assertEqual([p.rsplit('/', 1)[1][:2] for p in deletes], ['DR', 'E1'])
        self.assertTrue(all(re.fullmatch(r'/elements/d/\w+/w/\w+/e/\w+', p) for p in deletes))
        self.assertEqual(client.drawing.deleted, [p.rsplit('/', 1)[1] for p in deletes])
        self.assertEqual(leftovers(folder), [])

    def test_a_failing_delete_keeps_the_first_error_and_appends_its_own(self):
        class DrawingsFail(dict):
            def get(self, key, default=None):
                return 500 if key.startswith('DR') else default
        d = design('D13a')
        client = Recorder(d)
        client.drawing.fail_item['onshapeCreateAnnotations'] = 'dimension refused'
        client.drawing.delete_status = DrawingsFail()
        rows, folder = run_many(client, [d])
        [row] = rows
        self.assertIn('item 1 is Failed: dimension refused; sent pointToPointDimension point1 point2 formatting textPosition; cleanup: drawing: deleting the element failed (500)', row['error'])
        self.assertTrue(row['error'].index('dimension refused') < row['error'].index('cleanup'))
        self.assertEqual(len(client.drawing.deleted), 1)  # the studio still went
        self.assertEqual([e['element'][:2] for e in leftovers(folder)], ['DR'])

    def test_a_failure_before_the_drawing_deletes_only_the_studio(self):
        d = design('D13a')
        client = Recorder(d)
        client.status = lambda feat: 'ERROR'  # the first feature of the model does not regenerate
        rows, folder = run_many(client, [d])
        self.assertEqual(rows[0]['status'], 'failed')
        self.assertEqual(len(client.drawing.deleted), 1)
        self.assertEqual(leftovers(folder), [])

    def test_a_part_design_keeps_its_part_studio_on_failure(self):
        d = design('P03a')
        client = Recorder(d)
        client.status = lambda feat: 'ERROR'
        rows, folder = run_many(client, [d])
        self.assertEqual(rows[0]['status'], 'failed')
        self.assertEqual([m for m, p, b in client.sent if m == 'DELETE'], [])

    def test_a_success_keeps_the_studio_and_the_drawing(self):
        row, client, _ = build(design('D13a'))
        self.assertEqual(row['status'], 'ok')
        self.assertEqual(client.drawing.deleted, [])


class RefusalTest(unittest.TestCase):
    def setUp(self):
        del SLEEPS[:]

    def test_a_refused_create_names_the_fields_sent(self):
        class Refuses(Recorder):
            def call(self, method, path, query=None, body=None, raw=False):
                if method == 'POST' and path.endswith('/create'):
                    self.sent.append((method, path, body))
                    return 400, {'message': 'bad field'}
                return super().call(method, path, query, body, raw)
        d = design('D13a')
        row, _ = run(Refuses(d), d)
        self.assertIn('create refused (400)', row['error'])
        self.assertIn('sent views=zero standard=ISO units=MILLIMETER size=A4 projection=FIRST_ANGLE', row['error'])

    def test_a_refused_modify_names_its_fields(self):
        for message, fields in (('onshapeCreateViews', 'viewType'), ('onshapeEditViews', 'labelDefinition'),
                                ('onshapeCreateAnnotations', 'pointToPointDimension')):
            row, _, _ = build(design('D13a'), lambda c, m=message: c.drawing.fail_item.update({m: 'no'}))
            self.assertRegex(row['error'], r'; sent .*\b%s\b' % fields, message)

    def test_a_missing_property_names_what_was_looked_for_and_found(self):
        class NoTitle(Recorder):
            def call(self, method, path, query=None, body=None, raw=False):
                status, out = super().call(method, path, query, body, raw)
                if method == 'GET' and path.startswith('/metadata/'):
                    out = {'properties': [p for p in out['properties'] if p['name'] not in ('Title', 'Description')]}
                return status, out
        d = design('D13a')
        row, _ = run(NoTitle(d), d)
        self.assertIn('no property named Title or Description (it has [', row['error'])
        self.assertIn('Drawn by', row['error'])


class ExportCacheTest(unittest.TestCase):
    def setUp(self):
        del SLEEPS[:]

    def exports(self, client):
        return [b['formatName'] for m, p, b in client.sent if m == 'POST' and p.endswith('/translations')]

    def test_one_drawing_json_export_per_drawing(self):
        for rid in COMPANIONS:
            row, client, _ = build(design(rid))
            self.assertEqual(self.exports(client).count('DRAWING_JSON'), 1, rid)

    def test_the_view_table_fallback_and_the_check_share_an_export_when_nothing_changed_between(self):
        d = Application(design('D13a'))
        drawing = runtime.Drawing(d, 'd', 'w', 'e', {'id': 'D13a'}, {}, Path('.'), [])
        calls = []
        drawing.translate = lambda name, extra=None: calls.append(name) or b'{"sheets": []}'
        drawing.export_json()
        drawing.json_export()
        self.assertEqual(calls, ['DRAWING_JSON'])
        drawing.json_raw = None  # what a modify does
        drawing.json_export()
        self.assertEqual(calls, ['DRAWING_JSON'] * 2)

    def test_a_modify_between_the_fallback_and_the_check_exports_again(self):
        row, client, _ = build(design('D13a'), lambda c: setattr(c.drawing, 'bare_views', True))
        self.assertEqual(row['status'], 'ok', row['error'])
        self.assertEqual(self.exports(client), ['DRAWING_JSON', 'DRAWING_JSON', 'PDF', 'DXF'])


class SectionFrameTest(unittest.TestCase):
    """Section A-A against a synthetic Front view drawn at 1:2 away from the sheet origin: the view's geometry is in view
    meters from the model origin, so the cut point is model (x, z) / 1000 and the view-to-paper matrix is never applied to it."""

    SCALE, ORIGIN = 0.5, (0.1, 0.12)  # the view's scale and where the model origin lands on the sheet (meters)
    BBOX = [[-30, -30, 0], [30, 30, 5]]  # D16a's disc: diameter 60, thickness 5

    class Sheet(runtime.Drawing):
        def __init__(self, op, edges):
            super().__init__(None, 'd', 'w', 'e', {'id': 'D16a'}, op, None, None)
            self.edges, self.posted = edges, []

        def geometry(self, view_id):
            return self.edges

        def modify(self, requests, what, expected):
            self.posted.append(requests)
            return [{'status': 'OK', 'logicalId': 'section'}] * expected

    def disc_front(self, to_paper=False):
        """The disc's Front view: its outline (the rims seen edge-on as lines) and the hole at x = 20 as hidden lines."""
        def p(u, v):
            u, v = u / 1000.0, v / 1000.0
            if to_paper:
                u, v = self.ORIGIN[0] + self.SCALE * u, self.ORIGIN[1] + self.SCALE * v
            return [u, v, 0.0]
        lines = [((-30, 0), (30, 0), True), ((30, 0), (30, 5), True), ((30, 5), (-30, 5), True), ((-30, 5), (-30, 0), True),
                 ((17, 0), (17, 5), False), ((23, 0), (23, 5), False)]
        return [{'type': 'line', 'visible': shown, 'uniqueId': 'front-e%d' % i, 'data': {'start': p(*a), 'end': p(*b)}}
                for i, (a, b, shown) in enumerate(lines)]

    def views(self):
        s, (ox, oy) = self.SCALE, self.ORIGIN
        return {'VB': {'viewId': 'VB', 'name': 'base', 'matrix': [s, 0, 0, ox, 0, s, 0, oy, 0, 0, s, 0],
                       'position': (ox / runtime.INCH_M, oy / runtime.INCH_M), 'scale': s}}

    def sheet(self, x, edges):
        op = copy.deepcopy(design('D16a')['ops'][0])
        next(v for v in op['views'] if v['type'] == 'section')['line']['x'] = x
        return self.Sheet(op, edges)

    def test_the_recipe_position_crosses_the_rims_in_view_meters(self):
        sheet = self.sheet(20, self.disc_front())
        self.assertEqual(sheet.section(self.BBOX, self.views()), 1)
        top, bottom = sheet.posted[0][0]['views'][0]['attachmentPoints']
        self.assertEqual((top['coordinate'], bottom['coordinate']), ([0.02, 0.005, 0.0], [0.02, 0.0, 0.0]))
        self.assertEqual((top['uniqueId'], bottom['uniqueId']), ('front-e2', 'front-e0'))
        self.assertEqual({top['viewId'], bottom['viewId']}, {'VB'})

    def test_a_cut_outside_the_part_fails_with_the_frame_and_the_nearest_edge(self):
        sheet = self.sheet(40, self.disc_front())
        with self.assertRaises(RuntimeError) as caught:
            sheet.section(self.BBOX, self.views())
        message = str(caught.exception)
        self.assertIn('no edge of the Front view crosses x = 40 at z = 5.0 mm', message)
        self.assertIn('viewToPaperMatrix [0.5, 0, 0, 0.1, 0, 0.5, 0, 0.12, 0, 0, 0.5, 0]', message)
        self.assertIn('point (40.0000, 5.0000) mm in the view, (120.0000, 122.5000) mm on the sheet', message)
        self.assertIn('nearest: line front-e1 from (30.0000, 0.0000) to (30.0000, 5.0000), 10.0000 mm away', message)
        self.assertIn('edges: 4 line, 2 line hidden', message)
        self.assertEqual(sheet.posted, [])

    def test_a_cut_at_the_wrong_height_fails(self):
        sheet = self.sheet(20, self.disc_front())
        with self.assertRaises(RuntimeError) as caught:
            sheet.section([[-30, -30, 0], [30, 30, 6]], self.views())
        self.assertIn('crosses x = 20 at z = 6.0 mm', str(caught.exception))
        self.assertIn('1.0000 mm away', str(caught.exception))

    def test_geometry_on_the_sheet_is_not_mistaken_for_view_geometry(self):
        """Were the edges in sheet coordinates, the cut would not cross them and the message shows both frames to compare."""
        sheet = self.sheet(20, self.disc_front(to_paper=True))
        with self.assertRaises(RuntimeError) as caught:
            sheet.section(self.BBOX, self.views())
        self.assertIn('point (20.0000, 5.0000) mm in the view, (110.0000, 122.5000) mm on the sheet', str(caught.exception))

    def test_without_a_matrix_the_frame_is_the_posted_position_and_scale(self):
        views = self.views()
        views['VB']['matrix'] = None
        sheet = self.sheet(40, self.disc_front())
        with self.assertRaises(RuntimeError) as caught:
            sheet.section(self.BBOX, views)
        self.assertIn('scale 0.5', str(caught.exception))
        self.assertIn('(120.0000, 122.5000) mm on the sheet', str(caught.exception))


def math_dist(a, b):
    return sum((x - y) ** 2 for x, y in zip(a, b)) ** 0.5


if __name__ == '__main__':
    unittest.main()


def setUpModule():
    from unittest.mock import patch
    global lane_output_guard
    lane_output_guard = patch.object(runtime, "require_output_outside_profile")
    lane_output_guard.start()


def tearDownModule():
    lane_output_guard.stop()
    cleanup_folders()
