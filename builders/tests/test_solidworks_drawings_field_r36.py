"""2026.12.01.1 (field run of the drawings package 2026.11.30.2, SolidWorks 2026): D19a failed its post-placement check, and every part PDF was held
private with an "elsewhere" hit that named neither a place nor a kind."""
import re
import zlib
from pathlib import Path
from unittest.mock import patch

from builders.tests import test_solidworks_f10_d19 as f10
from builders.tests import test_solidworks_drawings_field_r32 as r32


def block_top_missing(name, edge):
    """The model edges of the block's top face are not among the edges of the view (a view along Y or X), as in the field: the pin's side outline then
    has no reference except the pin's own top rim."""
    if name != 'block' or edge.kind_of_edge != 'line' or edge.view.GetName2() == 'Drawing View3':
        return True
    return not all(round(v.point[2], 6) == 0.01 for v in edge.vertices)


FIELD = dict(assembly_seating_rim_hidden=True, assembly_edges_part_space=True, assembly_hidden_mode_refused=True)


class ComponentFrame(f10.DrawingRun):
    def lines(self, entries, text):
        return [e['Err.Description'] for e in entries if text in e['Err.Description']]

    def test_the_pin_rim_lands_at_z30_through_the_component_transform(self):
        # The field run: the pin reports its top rim at its own z 20 (its box in the assembly is z 10..30, so z 20 "fit" as an assembly point and the
        # transform was labelled identity). The transform moves it to z 30 and the block's top line (z 10) and that rim give the 20 mm dimension.
        rows, app, out, entries, run = self.run_d19(**FIELD)
        self.assertEqual(rows[0]['status'], 'ok', rows[0])
        self.assertIn('drawing-assembly-edges-part-space', rows[0]['mitigations'])
        self.assertNotIn('drawing-dimension-silhouette-edge', rows[0]['mitigations'])
        values = [float(e['Err.Description'].split('drawing dimension ')[1].split(':')[0]) for e in entries if e['Err.Description'].startswith('drawing dimension ')]
        self.assertEqual(values, [20, 30, 10, 20, 5])

    def test_a_miss_logs_the_transform_used_not_identity(self):
        rows, app, out, entries, run = self.run_d19(assembly_edge_filter=block_top_missing, assembly_no_silhouette_edges=True, **FIELD)
        self.assertEqual(rows[0]['status'], 'failed')
        misses = self.lines(entries, 'drawing: miss 20')
        self.assertEqual(len(misses), 3)
        for line in misses:
            self.assertIn('(pin-1) 1 edges, frame component transform (0,0,10) mm: 0,0,30', line)
            self.assertNotIn('frame identity: 0,0,20', line)
            self.assertIn('(block-1)', line)
            self.assertIn('frame identity:', line)           # the block stands at the origin: identity is true for it
        self.assertEqual(self.lines(entries, 'silhouette line'), ['drawing: view Drawing View%d: 0 silhouette lines read (swViewEntityType_SilhouetteEdge)' % i for i in (1, 2, 3)])

    def test_the_planned_placement_stands_in_when_the_transform_cannot_be_read(self):
        rows, app, out, entries, run = self.run_d19(assembly_component_transform_unreadable=True, assembly_edge_filter=block_top_missing,
                                                    assembly_no_silhouette_edges=True, **FIELD)
        self.assertEqual(rows[0]['status'], 'failed')
        self.assertIn('frame planned placement (0,0,10) mm: 0,0,30', self.lines(entries, 'drawing: miss 20')[0])
        rows, app, out, entries, run = self.run_d19(assembly_component_transform_unreadable=True, **FIELD)
        self.assertEqual(rows[0]['status'], 'ok', rows[0])

    def test_assembly_coordinates_are_kept_when_the_transform_does_not_fit(self):
        # SolidWorks reporting assembly coordinates (the mock's default): the transform would put the pin's rim at z 40, outside its box, so identity is used.
        rows, app, out, entries, run = self.run_d19(assembly_seating_rim_hidden=True)
        self.assertEqual(rows[0]['status'], 'ok', rows[0])
        self.assertNotIn('drawing-assembly-edges-part-space', rows[0].get('mitigations', {}))
        scope = self.twin(f10.D19_STEPS)
        from types import SimpleNamespace as N
        class V:
            def __init__(self, point): self.point = point
            def GetPoint(self): return self.point
        circle = N(GetCurve=lambda: N(IsLine=lambda: False, IsCircle=lambda: True, CircleParams=(0.0, 0.0, 0.03, 0.0, 0.0, 1.0, 0.0025)))
        shift = (1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0, 0.0, 0.01, 1.0, 0.0, 0.0, 0.0)
        view = N(GetName2=lambda: 'v', GetVisibleComponents=lambda: [N(Name2='pin-1', Transform2=N(ArrayData=shift))],
                 GetVisibleEntities2=lambda c, kind: [circle] if kind == 1 else [])
        box = dict(name='pin', low=(-0.0025, -0.0025, 0.01), high=(0.0025, 0.0025, 0.03), shift=(0.0, 0.0, 0.01))
        record = scope['assembly_view_edges'](view, [box])[0]
        self.assertEqual(record['edge_frame'], 'identity (the component transform (0,0,10) mm did not bring the points into the box)')
        self.assertEqual(record['points'][0], (0.0, 0.0, 0.03))

    def test_a_rotated_component_has_its_circle_axis_turned_too(self):
        scope = self.twin(f10.D19_STEPS)
        from types import SimpleNamespace as N
        turn = (0, 1, 0, -1, 0, 0, 0, 0, 1, 0.0, 0.0, 0.0, 1.0)          # a quarter turn about Z, no translation
        class V:
            def __init__(self, point): self.point = point
            def GetPoint(self): return self.point
        circle = N(GetCurve=lambda: N(IsLine=lambda: False, IsCircle=lambda: True, CircleParams=(0.005, 0.0, 0.01, 1.0, 0.0, 0.0, 0.002)))
        component = N(Name2='pin-1', Transform2=N(ArrayData=turn))
        view = N(GetName2=lambda: 'v', GetVisibleComponents=lambda: [component], GetVisibleEntities2=lambda c, kind: [circle] if kind == 1 else [])
        box = dict(name='pin', low=(-0.006, -0.006, 0.0), high=(0.006, 0.006, 0.02), shift=(0.0, 0.0, 0.0))
        records = scope['assembly_view_edges'](view, [box])
        self.assertEqual(len(records), 1)
        self.assertEqual([round(c, 9) for c in records[0]['points'][0]], [0.0, 0.005, 0.01])
        self.assertEqual([round(c, 9) for c in records[0]['axis']], [0.0, 1.0, 0.0])
        self.assertIn('rotated or scaled', records[0]['edge_frame'])


class SilhouetteEdges(f10.DrawingRun):
    def test_the_pin_side_outline_is_accepted_as_a_silhouette_edge(self):
        rows, app, out, entries, run = self.run_d19(assembly_edge_filter=block_top_missing, **FIELD)
        self.assertEqual(rows[0]['status'], 'ok', rows[0])
        counts = rows[0]['mitigations']['drawing-dimension-silhouette-edge']
        self.assertEqual((counts['count'], counts['fallback_ok']), (1, 1))
        text = [e['Err.Description'] for e in entries]
        self.assertIn('drawing: view Drawing View1: 2 silhouette lines read (swViewEntityType_SilhouetteEdge)', text)
        self.assertIn('drawing: the silhouette edge of view Drawing View1 is the reference for the dimension 20', text)
        # The silhouette kind was asked for with the constant, on each component, only after the model edges did not give the dimension.
        asked = [c for c in self.calls(app, 'GetVisibleEntities2') if c[2] == 4]
        self.assertTrue(asked and {c[1] for c in asked} == {'block', 'pin'})
        values = [float(t.split('drawing dimension ')[1].split(':')[0]) for t in text if t.startswith('drawing dimension ')]
        self.assertEqual(values, [20, 30, 10, 20, 5])

    def test_a_dimension_nothing_shows_still_fails(self):
        rows, app, out, entries, run = self.run_d19(assembly_edge_filter=block_top_missing, assembly_no_silhouette_edges=True, **FIELD)
        self.assertEqual(rows[0]['status'], 'failed')
        self.assertIn('no view shows the edges for the 20 dimension between [2.5, 0.0, 10.0] and [2.5, 0.0, 30.0]', rows[0]['error'])
        self.assertNotIn('drawing-dimension-silhouette-edge', rows[0].get('mitigations', {}))

    def test_a_silhouette_is_used_only_when_it_is_the_reference(self):
        # Without the filter the model edges give every dimension: the silhouette kind is never even asked for.
        rows, app, out, entries, run = self.run_d19(**FIELD)
        self.assertEqual(rows[0]['status'], 'ok')
        self.assertFalse([c for c in self.calls(app, 'GetVisibleEntities2') if c[2] == 4])

    def test_the_hidden_edges_rung_still_works_when_the_view_shows_them(self):
        rows, app, out, entries, run = self.run_d19(assembly_edge_filter=block_top_missing, assembly_seating_rim_hidden=True, assembly_edges_part_space=True)
        self.assertEqual(rows[0]['status'], 'ok', rows[0])
        self.assertIn('drawing-assembly-hidden-edges', rows[0]['mitigations'])
        self.assertNotIn('drawing-dimension-silhouette-edge', rows[0]['mitigations'])

    def test_silhouettes_are_read_as_isilhouetteedge_not_as_iedge(self):
        # ISilhouetteEdge has GetCurve, GetStartPoint and GetEndPoint (an IMathPoint) and NO GetStartVertex/GetEndVertex (SolidWorks interop, swconst).
        scope = self.twin(f10.D19_STEPS)
        from types import SimpleNamespace as N
        class V:
            def __init__(self, point): self.point = point
            def GetPoint(self): return self.point
        edge = lambda a, b: N(GetCurve=lambda: N(IsLine=lambda: True, IsCircle=lambda: False), GetStartVertex=lambda: V(a), GetEndVertex=lambda: V(b))
        outline = lambda a, b: N(GetCurve=lambda: N(IsLine=lambda: True), GetStartPoint=lambda: N(ArrayData=a), GetEndPoint=lambda: N(ArrayData=b))
        arc = N(GetCurve=lambda: N(IsLine=lambda: False), GetStartPoint=lambda: N(ArrayData=(0, 0, 0)), GetEndPoint=lambda: N(ArrayData=(0, 0, 0)))
        iedge_shaped = edge((0.01, 0, 0), (0.01, 0, 0.01))        # would have been read by the old IEdge path; an ISilhouetteEdge never looks like this
        view = N(GetName2=lambda: 'v', ModelToViewTransform=N(ArrayData=(1, 0, 0, 0, 0, 1, 0, -1, 0, 0, 0, 0, 1, 0, 0, 0)),
                 GetVisibleEntities2=lambda c, kind: [edge((0, 0, 0), (0.01, 0, 0))] if kind == 1 else [outline((0.01, 0, 0), (0.01, 0, 0.01)), arc, iedge_shaped])
        logs = []
        with patch.dict(scope, run_folder=['x'], log_line=lambda folder, step, text: logs.append(text)):
            records, drop, space = scope['drawing_edges'](view, ((0, 0, 0), (10, 10, 10)), None, '', True)
        self.assertEqual([bool(r.get('silhouette')) for r in records], [False, True])
        self.assertEqual(records[1]['points'], [(0.01, 0.0, 0.0), (0.01, 0.0, 0.01)])
        self.assertEqual(logs, ['drawing: 1 silhouette edge could not be read (ISilhouetteEdge GetCurve, GetStartPoint or GetEndPoint raised AttributeError)'])
        records, drop, space = scope['drawing_edges'](view, ((0, 0, 0), (10, 10, 10)), None, '', False)
        self.assertEqual(len(records), 1)

    def test_the_mock_silhouette_is_an_isilhouetteedge(self):
        from builders.mock import solidworks_com as sw
        for name in ('GetStartVertex', 'GetEndVertex', 'Select4'):
            self.assertFalse(hasattr(sw.SilhouetteEdge, name), name)
        for name in ('GetCurve', 'GetStartPoint', 'GetEndPoint'):
            self.assertTrue(hasattr(sw.SilhouetteEdge, name), name)

    def test_the_macro_does_the_same(self):
        vb = re.sub(r'^\d+ ', '', self.emitted(f10.D19_STEPS)[f10.BAS], flags=re.M)
        for needle in ('Private Function ComponentTransform(', 'data = component.Transform2.ArrayData', 'data = component.GetTotalTransform(True).ArrayData',
                       'frameText = planSource & TransformText(planned)', 'did not bring the points into the box)"',
                       'record("edgeFrame") = frameText', 'rawOutlines = view.GetVisibleEntities2(component, swViewEntityType_SilhouetteEdge)',
                       'Private Sub AddSilhouetteRecords(', 'record("silhouette") = True', 'p0 = entity.GetStartPoint().ArrayData', 'p1 = entity.GetEndPoint().ArrayData',
                       'If Not record.Exists("silhouette") Then picked = TryPick(record("entity"), i > 0)', 'ISilhouetteEdge GetCurve, GetStartPoint or GetEndPoint raised error',
                       'DrawingEdges(activeView, packageLow, packageHigh, drop, spaceName, packageComponents, PackageModelName(), True)',
                       'RecordMitigation "drawing-dimension-silhouette-edge", True, True',
                       'fallbackSuccesses("drawing-dimension-silhouette-edge") = fallbackSuccesses("drawing-dimension-silhouette-edge") + 1',
                       '" silhouette line" & IIf(found = 1, "", "s") & " read (swViewEntityType_SilhouetteEdge)"', '" silhouette edges: "'):
            self.assertIn(needle, vb)
        self.assertNotIn('ShiftPoint', vb)
        self.assertIn('Private Const swViewEntityType_SilhouetteEdge As Long = 4', vb)


class PdfElsewhere(r32.CompressedPrivacy):
    """Every unexplained ("elsewhere") hit says where it is: byte range, object and its /Type and /Filter, never the name; the decode helper runs wherever
    there is a compressed part, and a step of the check that stops is itself a held, located hit."""

    def guard(self, data):
        path = Path(self.temp.name) / 'elsewhere.pdf'
        log = path.parent / 'FixtureDrawings.log'
        if log.exists():
            log.unlink()
        path.write_bytes(data)
        reason = self.runtime['pdf_guard'](path)
        self.assertEqual(path.read_bytes(), data)         # never changed on a hold
        return reason, log.read_text() if log.exists() else ''

    def test_an_unclosed_literal_is_located_by_object_type(self):
        data = b'%PDF-1.4\n3 0 obj\n<< /Type /Page /Contents (never closed >>\nendobj\n'
        reason, log = self.guard(data)
        self.assertTrue(reason)
        offset = data.index(b'(never')
        self.assertIn('privacy: pdf elsewhere at bytes %d-%d of %d, in an object, /Type /Page no /Filter held an unknown name kind; decode helper not run' % (offset, offset + 1, len(data)), log)
        self.assertNotIn('never closed', log)

    def test_a_name_in_a_plain_string_outside_the_known_fields_is_located(self):
        data = b'%PDF-1.4\n4 0 obj\n<< /Type /Font /BaseFont (jdoe) >>\nendobj\n'
        reason, log = self.guard(data)
        self.assertIn('elsewhere held user name', reason)
        self.assertIn('privacy: pdf elsewhere at bytes', log)
        self.assertIn('in an object, /Type /Font no /Filter held user name', log)
        self.assertNotIn('jdoe', log)

    def test_a_name_in_the_header_or_trailer_has_its_own_place(self):
        reason, log = self.guard(b'%PDF-1.4 jdoe\n1 0 obj\n<< /Type /Catalog >>\nendobj\n')
        self.assertRegex(log, r'elsewhere at bytes \d+-\d+ of 50, before the first object \(the header\) held user name')
        reason, log = self.guard(b'1 0 obj\n<< /Type /Catalog >>\nendobj\ntrailer\n<< /Info 9 0 R >>\njdoe\n')
        self.assertIn('between objects (the cross-reference table or the trailer)', log)
        self.assertNotIn('jdoe', log)

    def test_a_name_outside_the_strings_and_streams_is_found_by_window(self):
        data = b'1 0 obj\n<< /Type /Catalog >>\nendobj\n' + b'%' * 3000 + b'\n2 0 obj\n<< /Type /Pages >>\nendobj\n% jdoe %\n'
        reason, log = self.guard(data)
        spot = re.search(r'elsewhere at bytes (\d+)-(\d+) of %d, ' % len(data), log)
        self.assertTrue(spot, log)
        end = data.index(b'jdoe') + 4
        self.assertEqual((int(spot[1]), int(spot[2])), (end - 1, end))      # the byte where the first hit ends, found by halving the window

    def test_a_stream_is_described_by_its_dictionary_never_by_content(self):
        data = b'1 0 obj\n<< /Type /Foo#41 /Length 5 /Subtype /Secret >>\nstream\nabcde\nendstream\nendobj\n2 0 obj\n<< /Type /XObject /Length 9 >>\nstream\n(unclosed\nendstream\nendobj\n'
        from builders.tests import test_solidworks_privacy  # noqa: F401  (keeps the twin importable the same way)
        spot = self.runtime['pdf_spot']
        streams = [(m.start(), m.end()) for m in re.finditer(rb'(?s)\bstream[\r\n].*?(?:\bendstream\b|$)', data)]
        a = data.index(b'abcde')
        self.assertEqual(spot(data, a, a + 5, streams), 'bytes %d-%d of %d, in a stream, /Type /other no /Filter' % (a, a + 5, len(data)))
        b = data.index(b'(unclosed')
        self.assertIn('in a stream, /Type /XObject no /Filter', spot(data, b, b + 1, streams))
        self.assertNotIn('Secret', spot(data, a, a + 5, streams))

    def test_a_step_that_stops_is_a_located_hold_and_the_decode_helper_still_runs(self):
        data = self.pdf(b'BT (anonymous) Tj ET', b'/Type /XObject') + b'\n'
        with patch.dict(self.runtime, pdf_strings=lambda *_: (_ for _ in ()).throw(ValueError('secret jdoe value'))):
            cleaned, notes, unsafe = self.runtime['pdf_inspect'](data)
            self.assertTrue(unsafe)
            self.assertIn(('elsewhere', 'an unknown name kind'), notes)
            self.assertEqual(self.runtime['pdf_inspect'].helper_status, 'ok')              # the stream step ran and decoded the part
            reason, log = self.guard(data)
        self.assertTrue(reason)
        match = re.search(r'privacy: pdf elsewhere at the string scan step stopped with ValueError in \S+, line \d+ held an unknown name kind; decode helper ok', log)
        self.assertTrue(match, log)
        self.assertNotIn('jdoe', log)
        self.assertNotIn('secret', log)

    def test_a_stream_step_that_stops_is_reported_unreadable(self):
        data = self.pdf(b'abc')
        with patch.dict(self.runtime, pdf_dictionary_before=lambda *_: (_ for _ in ()).throw(KeyError('x'))):
            reason, log = self.guard(data)
        # pdf_dictionary_before sits inside the per-stream handler: the stream is a compressed part it could not read, helper held:unreadable.
        self.assertIn('a compressed part it could not read', reason)
        self.assertIn('decode helper held:unreadable', log)

    def test_the_whole_check_stopping_is_located_too(self):
        data = b'1 0 obj\n<< /Type /Catalog >>\nendobj\n'
        with patch.dict(self.runtime, pdf_inspect=lambda *_: (_ for _ in ()).throw(RuntimeError('jdoe'))):
            reason, log = self.guard(data)
        self.assertIn('could not be checked or scrubbed', reason)
        self.assertRegex(log, r'privacy: pdf elsewhere at the check itself, which stopped with RuntimeError in \S+, line \d+ held an unknown name kind; decode helper not run')
        self.assertNotIn('jdoe', log)

    def test_a_hit_in_a_decoded_stream_is_still_the_helper_text(self):
        reason, log = self.guard(self.pdf(b'BT (jdoe) Tj ET'))
        self.assertIn('inside a content stream held user name', reason)
        self.assertIn('decode helper ok', log)
        self.assertNotIn('elsewhere at', log)          # not an unexplained hit: its place is already named

    def test_the_macro_locates_every_elsewhere_hit_and_runs_the_helper_after_a_stop(self):
        from builders.gen import emit_solidworks as emitter
        vb = emitter.VB_RUNTIME
        for needle in ('PdfAddSpot kind, data, pos', 'PdfAddSpot kind, data, PdfKindRegion(outside)', 'PdfAddSpot decodedKind, data, packet.FirstIndex + node.FirstIndex + 1',
                       'PdfAddSpot "an unknown name kind", data, packet.FirstIndex + node.FirstIndex + 1', 'Private Function PdfSpot(', 'Private Function PdfClass(',
                       '"privacy: pdf elsewhere at " & Mid$(CStr(entry), cut + 1) & " held " & Left$(CStr(entry), cut - 1) & "; decode helper " & scanHelperStatus',
                       'PlanStopped:', 'Resume PlanDone', 'pdfFailure = "the " & pdfPhase & " step stopped with error "',
                       'privacy: pdf elsewhere at the check itself, which stopped in the " & pdfPhase & " step with error "',
                       'If Not scanTried And Len(data) > 0 Then', 'privacy: pdf decode helper run after the stop: '):
            self.assertIn(needle, vb)
        guard = vb[vb.index('Private Function PdfGuard'):vb.index('Private Function SummaryStatus')]
        self.assertLess(guard.index('remaining = PdfStreams(path, data)'), guard.index('Failed:'))
        self.assertLess(guard.index('Failed:'), guard.index('remaining = PdfStreams(path, data)', guard.index('Failed:')))
        self.assertNotIn('; decode helper not run"', vb)
        self.assertNotIn('Description & "', vb[vb.index('PlanStopped:'):vb.index('Resume PlanDone')])        # the error text goes through CleanError only
