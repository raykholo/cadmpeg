"""Round 20: the first real assembly run of the SolidWorks builder 2026.11.24.3 (SolidWorks 2026, 152 recipes) and what it showed.

Each class names the field fact it is about; the mock was changed to behave like the field did, so the builder as it was fails these tests:
  1. ZIP: all recipes ran, the finish line was written, and no .zip existed (the exit code of Compress-Archive was 0).
  2. LIMIT READ-BACK: IMate2.MinimumVariation / MaximumVariation are relative to the mate's own value (false "degraded" rows).
  3. A18c: a distance limit mate with a negative value is refused (error 0); the same with the value positive and Flip toggled is accepted.
  4. A20 MIRROR: MirrorComponents3 answered an EMPTY array and made nothing, which was taken for success.
  5. A24 FLEXIBLE DRAG: SetTransformAndSolve2 on a child of a flexible instance takes a world transform; GetTotalTransform misreads there.
  6. A26 CONFIGURATION: a stale dimension handle reads the last written value in every configuration; the geometry is the arbiter.
"""
import json
import math
import os
from pathlib import Path
import re
import tempfile
import unittest
from unittest.mock import patch

from builders.mock import solidworks_com as sw
from builders.tests.test_solidworks_round19_asm import Round19Base
from builders.tests.test_solidworks_round19b_asm import Round19bBase

ROOT = Path(__file__).resolve().parents[1]
DIST = ROOT / 'dist' / 'solidworks'
MACRO = (DIST / 'FixtureBuilder.bas').read_text(encoding='utf-8')


class NoZipFile:
    """zipfile.ZipFile that "succeeds" and writes nothing for the listed methods (the field: exit code 0, no file)."""
    def __init__(self, real, silent):
        self.real, self.silent, self.calls = real, silent, []

    def ZipFile(self, archive, mode, method=None, *args, **kwargs):
        self.calls.append(method)
        if method in self.silent:
            class Empty:
                def __enter__(self_inner):
                    return self_inner

                def __exit__(self_inner, *exc):
                    return False

                def write(self_inner, *a, **k):
                    pass
            return Empty()
        return self.real.ZipFile(archive, mode, method, *args, **kwargs)

    def __getattr__(self, name):
        return getattr(self.real, name)


class ZipChecked(Round19Base):
    def run_first(self, silent=()):
        import zipfile
        self.scope['DESIGNS'] = self.designs[:1]
        fake = NoZipFile(zipfile, silent)
        app = sw.Application('26.5.0')
        sw.prepare_topology(self.scope, app)
        with tempfile.TemporaryDirectory(dir=os.environ['TMPDIR']) as output, patch.dict(self.scope, {'zipfile': fake}):
            results = self.scope['run'](app, output)
            folder = next(p for p in Path(output).iterdir() if p.is_dir())
            lines = [json.loads(l) for l in (folder / 'FixtureBuilder.log').read_text().splitlines()]
            zip_file = Path(str(folder) + '.zip')
            made = zip_file.is_file() and zip_file.stat().st_size > 22
            error_file = Path(str(folder) + '-zip-error.txt')
            error_text = error_file.read_text() if error_file.exists() else None
        return results, app, [l['Err.Description'] for l in lines], made, error_text

    def test_a_zip_that_was_written_is_not_retried(self):
        results, app, lines, made, error_text = self.run_first()
        self.assertTrue(made)
        self.assertEqual([c for c in app.calls if c[0] == 'CloseAllDocuments'], [])
        self.assertFalse(any(l.startswith('zip') for l in lines), lines)
        self.assertEqual(self.scope['LAST_ZIP'][0].suffix, '.zip')

    def test_the_zip_is_retried_after_closing_every_document(self):
        calls = {'n': 0}
        import zipfile
        class FirstSilent(NoZipFile):
            def ZipFile(inner, archive, mode, method=None, *a, **k):
                calls['n'] += 1
                if calls['n'] == 1:
                    return super().ZipFile(archive, mode, method, *a, **k)
                return zipfile.ZipFile(archive, mode, method, *a, **k)
        self.scope['DESIGNS'] = self.designs[:1]
        app = sw.Application('26.5.0')
        sw.prepare_topology(self.scope, app)
        with tempfile.TemporaryDirectory(dir=os.environ['TMPDIR']) as output, patch.dict(self.scope, {'zipfile': FirstSilent(zipfile, [8])}):
            results = self.scope['run'](app, output)
            folder = next(p for p in Path(output).iterdir() if p.is_dir())
            lines = [json.loads(l)['Err.Description'] for l in (folder / 'FixtureBuilder.log').read_text().splitlines()]
            made = Path(str(folder) + '.zip').stat().st_size > 22
        self.assertTrue(made)
        self.assertEqual(len([c for c in app.calls if c[0] == 'CloseAllDocuments']), 1)
        self.assertTrue(any(l.startswith('zip: no zip was written') for l in lines), lines)
        self.assertTrue(any(l.startswith('zip-verify-retry: the second attempt wrote the zip') for l in lines), lines)

    def test_the_stored_zip_is_the_last_resort_and_is_named(self):
        results, app, lines, made, error_text = self.run_first(silent=[8])
        # Deflated writes nothing every time; the stored zip (the macro's Shell.Application route) does.
        self.assertTrue(made)
        self.assertTrue(any(l.startswith('zip-shell-application: the stored zip was written') for l in lines), lines)
        self.assertEqual(len([c for c in app.calls if c[0] == 'CloseAllDocuments']), 1)

    def test_no_zip_at_all_does_not_raise_and_tells_the_person_to_zip_the_folder(self):
        results, app, lines, made, error_text = self.run_first(silent=[8, 0])        # ZIP_STORED = 0
        self.assertFalse(made)
        self.assertEqual(self.scope['LAST_ZIP'], [])
        finish = next(l for l in lines if 'The zip could not be made' in l)
        self.assertIn('Send to > Compressed (zipped) folder', finish)
        self.assertNotIn('Next: send this zip', finish)
        self.assertTrue(any(l.startswith('zip-shell-application: no zip either') for l in lines), lines)

    def test_the_finish_text_names_the_folder_when_the_zip_is_missing(self):
        text = self.scope['finish_message']([{'status': 'ok'}] * 2, 'C:/z/a.zip', False, 'C:/z/a')
        self.assertEqual(text, '2 recipes: 2 built, 0 failed, 0 not scripted (details in FixtureBuilder.log).\n'
                         'The zip could not be made (the reason is in FixtureBuilder.log and C:/z/a-zip-error.txt).\n'
                         'Next: right-click this folder, choose Send to > Compressed (zipped) folder, and send that zip to Dutchy in a Discord direct message:\nC:/z/a')


class ZipChecksInTheMacro(unittest.TestCase):
    def body(self, name):
        return re.search(r'Private (?:Function|Sub) %s\(.*?\nEnd (?:Function|Sub)' % name, MACRO, re.S).group(0)

    def test_the_run_checks_for_the_file_not_the_exit_code(self):
        main = re.search(r'Public Sub main\(\)(.*?)\nEnd Sub', MACRO, re.S).group(1)
        self.assertIn('zipMade = MakeZip(folder)', main)
        self.assertNotIn('Zip creation failed', MACRO)
        self.assertNotIn('Compress-Archive', main)
        self.assertIn('fs.GetFile(zipPath).Size > 22', self.body('ZipReady'))

    def test_the_ladder_is_verify_retry_then_shell_application_and_never_raises(self):
        body = self.body('MakeZip')
        self.assertLess(body.index('ZipPowerShell(folder, errorFile)'), body.index('app.CloseAllDocuments True'))
        self.assertLess(body.index('app.CloseAllDocuments True'), body.index('ZipWithShell(folder)'))
        for name in ('zip-verify-retry', 'zip-shell-application'):
            self.assertIn('RecordMitigation "%s", True, True' % name, body)
            self.assertIn('fallbackSuccesses("%s")' % name, body)
        self.assertIn('On Error Resume Next', body)
        self.assertNotIn('Err.Raise', body)

    def test_powershell_keeps_its_error_text_beside_the_folder(self):
        body = self.body('ZipPowerShell')
        self.assertIn('try { Compress-Archive', body)
        self.assertIn('-ErrorAction Stop', body)
        self.assertIn('catch { $_ | Out-File -LiteralPath', body)
        self.assertIn('exit 1', body)
        self.assertIn('folder & "-zip-error.txt"', self.body('MakeZip'))
        self.assertIn('Left$(text, 300)', self.body('ZipErrorHead'))

    def test_the_shell_application_route_writes_the_empty_zip_header_and_waits(self):
        body = self.body('ZipWithShell')
        self.assertIn('"PK" & Chr(5) & Chr(6) & String(18, 0)', body)
        self.assertIn('Shell.Application', body)
        self.assertIn('.CopyHere', body)
        self.assertIn('< 120', body)
        self.assertIn('DoEvents', body)

    def test_lastzip_is_saved_only_when_the_zip_exists_and_the_message_says_what_to_do_otherwise(self):
        main = re.search(r'Public Sub main\(\)(.*?)\nEnd Sub', MACRO, re.S).group(1)
        self.assertIn('If zipMade Then SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "LastZip", folder & ".zip"', main)
        message = self.body('FinishMessage')
        self.assertIn('The zip could not be made', message)
        self.assertIn('Send to > Compressed (zipped) folder', message)


LIMIT_DESIGNS = 'A14a A14b A14c A15a A15b A15c A16a A16b A16c A17a A17b A18a A18b A18c A19a A19b A19c'.split()


class LimitReadBack(Round19Base):
    """Field: A16b asked -20..20 mm with the distance 20 and read -40..0; A16c 0..40 with 40 read -40..0; A15b -45..90 deg with the angle 30 read
    -75..60; A19c 0..45 with 45 read -45..0; A17b 0..40 with 35 read -35..5; every pose-0 mate read back exactly."""

    def test_the_mock_reads_limits_relative_to_the_mates_value_like_the_field(self):
        info = sw.MateInfo(sw.Application(), type('M', (), {'arguments': (5, 1, False, 0.02, 0.02, -0.02, 0, 0, 0)})())
        self.assertEqual((info.MinimumVariation, info.MaximumVariation), (-0.04, 0.0))              # A16b: -20 - 20 = -40, 20 - 20 = 0 (mm)
        info = sw.MateInfo(sw.Application(), type('M', (), {'arguments': (6, 2, False, 0, 0, 0, math.radians(30), math.radians(90), math.radians(-45))})())
        self.assertAlmostEqual(math.degrees(info.MinimumVariation), -75)                           # A15b: -45 - 30
        self.assertAlmostEqual(math.degrees(info.MaximumVariation), 60)                            # A15b: 90 - 30

    def test_no_limit_mate_of_a14_to_a19_is_degraded_when_the_mock_reads_like_the_field(self):
        rows, app, entries = self.build_asm(LIMIT_DESIGNS)
        for design_id in LIMIT_DESIGNS:
            with self.subTest(design=design_id):
                self.assertEqual(rows[design_id]['status'], 'ok', rows[design_id])
                self.assertNotIn('degraded', rows[design_id], rows[design_id].get('limits'))
                for note in filter(None, rows[design_id].get('limits', '').split('; ')):
                    self.assertIn('stored (read back relative to the pose ', note)
                    self.assertNotIn('requested but', note)

    def test_the_note_gives_the_pose_the_limits_were_read_relative_to(self):
        rows, app, entries = self.build_asm(('A16b', 'A15b'))
        self.assertIn('limits -20..20 mm stored (read back relative to the pose 20 mm)', rows['A16b']['limits'])
        self.assertIn('limits -45..90 deg stored (read back relative to the pose 30 deg)', rows['A15b']['limits'])

    def test_limits_that_genuinely_differ_are_still_degraded_and_say_so(self):
        real = sw.MateInfo.__init__
        def narrower(info, app, mate):
            real(info, app, mate)
            info.MaximumVariation -= 0.005
        with patch.object(sw.MateInfo, '__init__', narrower):
            rows, app, entries = self.build_asm(('A16b',))
        self.assertTrue(rows['A16b']['degraded'])
        self.assertIn('limits -20..20 mm requested but -20..15 mm stored (read back relative to the pose 20 mm)', rows['A16b']['limits'])

    def test_a_mate_that_gives_no_variation_is_still_not_read_back(self):
        rows, app, entries = self.build_asm(('A16b',), mate_variation_unreadable=True)
        self.assertIn('requested, limits not read back', rows['A16b']['limits'])

    def test_the_macro_adds_the_pose_back_before_it_compares(self):
        body = re.search(r'Private Sub ReadBackLimits\(.*?\nEnd Sub', MACRO, re.S).group(0)
        self.assertIn('low = low + poseValue', body)
        self.assertIn('high = high + poseValue', body)
        self.assertLess(body.index('low = low + poseValue'), body.index('If Abs(low - wantedLow)'))
        self.assertIn('stored (read back relative to the pose', body)


class NegativeLimitDistance(Round19Base):
    """Field A18c: AddMate55 with distance -0.02 was refused (error 0, no mate); +0.02 is accepted and negative lower limits are accepted."""

    def mate_calls(self, app):
        return [c for c in self.calls(app, 'AddMate5') if c[1] == 5]

    def test_the_mock_refuses_a_negative_limit_distance_like_the_field(self):
        rows, app, entries = self.build_asm(('A18c',), negative_limit_distance_ok=False)
        self.assertEqual(rows['A18c']['status'], 'ok')
        self.assertTrue(all(c[4] >= 0 for c in self.mate_calls(app)), self.mate_calls(app))

    def test_a_negative_value_is_passed_as_its_size_with_flip_toggled_and_the_limits_mirrored(self):
        rows, app, entries = self.build_asm(('A18c',))
        negative = [c for c in self.mate_calls(app) if c[3] is True]
        # (typ, align, flip, distance, upper, lower): the value -20 mm with limits -20..20 -> 20 mm, Flip, upper = -(-20) = 20, lower = -(20) = -20.
        self.assertEqual(len(negative), 1)
        self.assertEqual((negative[0][4], negative[0][5], negative[0][6]), (0.02, 0.02, -0.02))
        self.assertEqual(self.counts_of(rows, 'A18c', 'limit-mate-negative-flip'), 1)

    def counts_of(self, rows, recipe, name):
        return rows[recipe]['mitigations'][name]['count']

    def test_the_motion_is_limited_not_left_free_and_the_pose_is_right(self):
        rows, app, entries = self.build_asm(('A18c',))
        self.assertEqual(rows['A18c']['status'], 'ok', rows['A18c'])
        self.assertTrue(rows['A18c']['placements'].startswith('pass'), rows['A18c']['placements'])
        self.assertNotIn('degraded', rows['A18c'], rows['A18c'].get('limits'))
        self.assertNotIn('not stored', rows['A18c']['limits'])
        self.assertIn('block2-planar-3: limits -20..20 mm stored (read back relative to the pose -20 mm, passed as 20 mm with Flip toggled)', rows['A18c']['limits'])

    def test_an_asymmetric_negative_limit_is_mapped_min_max_to_minus_max_minus_min_and_read_back_in_that_frame(self):
        c = dict(name='m', type='distance', value=-20, min=-10, max=30)
        frame = self.scope['limit_mate_frame'](c)
        self.assertEqual((frame['pose'], frame['low'], frame['high'], frame['negative']), (20.0, -30.0, 10.0, True))
        label, arguments = self.scope['new_mate_plans'](c)[0]
        self.assertEqual(arguments[2:6], (True, 0.02, 0.01, -0.03))
        self.assertIn('negative value', label)
        # Asked flip toggled already (the retry): the two cancel.
        self.assertEqual(self.scope['new_mate_plans'](c, flip=True)[0][1][2], False)

    def test_a_positive_or_angle_limit_mate_is_unchanged(self):
        for c in (dict(name='m', type='distance', value=20, min=-20, max=20), dict(name='m', type='limit_angle', value=-30, min=-45, max=90)):
            self.assertFalse(self.scope['limit_mate_frame'](c)['negative'])
        self.assertEqual(self.scope['new_mate_plans'](dict(name='m', type='distance', value=20, min=0, max=40))[0][1][2:6], (False, 0.02, 0.04, 0.0))

    def test_the_macro_records_the_mitigation_and_passes_the_flipped_arguments(self):
        self.assertIn('RecordMitigation "limit-mate-negative-flip"', MACRO)
        self.assertRegex(MACRO, r'TryMate\("block2-planar-3", 0, "limits [^"]*negative value[^"]*", 5, 2, True, 0\.02#, 0\.02#, -0\.02#')
        self.assertRegex(MACRO, r'ReadBackLimits "block2-planar-3", False, -20\.0#, 20\.0#, "-20\.\.20 mm", 20\.0#, True, "-20 mm, passed as 20 mm with Flip toggled"')


class MirrorLadder(Round19bBase):
    """Field A20 a, b, c: 'MirrorComponents3 (empty arrays, orientation 0) returned a result', then 'made no new component': the answer was an
    array (empty) and the later forms were never tried."""

    def forms_of(self, app):
        return list(app.mirror_forms_seen)

    def test_the_first_form_that_answers_an_empty_array_is_not_taken_as_success(self):
        rows, app, entries = self.build_asm(('A20a',), mirror_only_form=2)
        self.assertEqual(rows['A20a']['status'], 'ok', rows['A20a'])
        self.assertEqual(self.forms_of(app), [0, 1, 2])
        texts = self.options(entries, 'A20a')
        self.assertEqual(texts[0], 'MirrorComponents3 form 0 (empty arrays, orientation 0) returned an array of 0 item(s), 0 object(s); no new component; last feature RefPlane')
        self.assertTrue(texts[1].startswith('MirrorComponents3 form 1 (Nothing for the unused arrays, orientation 0) returned an array of 0 item(s)'), texts[1])
        self.assertTrue(texts[2].startswith('MirrorComponents3 form 2 (Empty for the unused arrays, orientation 0) returned an array of 1 item(s), 1 object(s); made '), texts[2])

    def test_the_ladder_works_end_to_end_for_a_b_and_c_when_only_form_2_makes_a_component(self):
        rows, app, entries = self.build_asm(('A20a', 'A20b', 'A20c'), mirror_only_form=2)
        for design_id in ('A20a', 'A20b', 'A20c'):
            with self.subTest(design=design_id):
                self.assertEqual(rows[design_id]['status'], 'ok', rows[design_id])
                self.assertEqual(rows[design_id]['placements'][:4], 'pass')
                # Entering form 1 after form 0 failed is recorded, so is entering form 2; only form 2 is a success.
                self.assertEqual(self.counts(rows, design_id, 'mirror-empty-array-nothing'), (1, 1, 0))
                self.assertEqual(self.counts(rows, design_id, 'mirror-empty-variant'), (1, 1, 1))
        # Each recipe starts again at form 0 (A20a, then A20b, then A20c: 3 calls each), the orientation loop remembers the form that worked.
        self.assertEqual(self.forms_of(app), [0, 1, 2] * 3)

    def test_the_form_that_worked_is_where_the_next_orientation_try_starts(self):
        rows, app, entries = self.build_asm(('A20a',), mirror_only_form=2, mirror_orientation_shift=1)
        self.assertEqual(rows['A20a']['status'], 'ok', rows['A20a'])
        # Four orientations (0, 3, 2, 1): the first call walks forms 0, 1, 2; the three after it start at form 2.
        self.assertEqual(self.forms_of(app), [0, 1, 2, 2, 2, 2])
        self.assertEqual(self.counts(rows, 'A20a', 'mirror-empty-variant'), (1, 1, 1))

    def test_form_3_selects_the_plane_and_passes_import_options_0(self):
        rows, app, entries = self.build_asm(('A20a', 'A20c'), mirror_only_form=3)
        for design_id in ('A20a', 'A20c'):
            self.assertEqual(rows[design_id]['status'], 'ok', rows[design_id])
            self.assertEqual(self.counts(rows, design_id, 'mirror-plane-selected'), (1, 1, 1))
        last = self.calls(app, 'MirrorComponents3')[-1]
        self.assertEqual((last[4], last[11]), (False, 0))              # orient about the centre of mass False, ImportOptions 0

    def test_form_4_passes_the_plane_as_the_irefplane_object(self):
        rows, app, entries = self.build_asm(('A20a', 'A20c'), mirror_only_form=4)
        for design_id in ('A20a', 'A20c'):
            self.assertEqual(rows[design_id]['status'], 'ok', rows[design_id])
            self.assertEqual(self.counts(rows, design_id, 'mirror-refplane-object'), (1, 1, 1))
        self.assertEqual(self.calls(app, 'MirrorComponents3')[-1][1], 'refplane')

    def test_a_form_that_answers_an_empty_array_but_made_the_component_counts_through_the_rebuild(self):
        real = sw.Document.MirrorComponents3
        def empty_answer(document, *args):
            real(document, *args)
            return ()
        with patch.object(sw.Document, 'MirrorComponents3', empty_answer):
            rows, app, entries = self.build_asm(('A20a',))
        self.assertEqual(rows['A20a']['status'], 'ok', rows['A20a'])
        self.assertEqual(rows['A20a']['mitigations'], {})
        self.assertTrue(self.options(entries, 'A20a')[0].startswith('MirrorComponents3 form 0 (empty arrays, orientation 0) returned an array of 0 item(s), 0 object(s); made '))

    def test_when_no_form_works_the_recipe_fails_with_what_every_form_returned(self):
        rows, app, entries = self.build_asm(('A20a',), mirror_only_form=9)
        self.assertEqual(rows['A20a']['status'], 'failed')
        error = rows['A20a']['error']
        self.assertIn('MirrorComponents3 made no component in any of its forms (orientation 0)', error)
        for form in range(5):
            self.assertIn('form %d returned an array of 0 item(s), 0 object(s); no new component; last feature RefPlane' % form, error)
        self.assertEqual(self.forms_of(app), [0, 1, 2, 3, 4])

    def test_the_default_mock_still_makes_the_component_in_form_0(self):
        rows, app, entries = self.build_asm(('A20a',))
        self.assertEqual(rows['A20a']['mitigations'], {})
        self.assertEqual(len(self.calls(app, 'MirrorComponents3')), 1)

    def test_the_macro_has_the_same_five_forms_in_the_same_order(self):
        forms = self.scope['MIRROR_FORMS']
        self.assertEqual(len(forms), 5)
        body = re.search(r'Private Function MirrorFormText\(.*?\nEnd Function', MACRO, re.S).group(0)
        names = re.search(r'Private Function MirrorFormName\(.*?\nEnd Function', MACRO, re.S).group(0)
        for number, (text, name) in enumerate(forms):
            self.assertIn('MirrorFormText = "%s"' % text, body, number)
            if name:
                self.assertIn('MirrorFormName = "%s"' % name, names, number)
        call = re.search(r'Private Function MirrorCall\(.*?\nEnd Function', MACRO, re.S).group(0)
        self.assertIn('MirrorMade(result, before)', call)
        self.assertIn('plane.Select2 False, 0', call)
        self.assertIn('plane.GetSpecificFeature2()', call)
        self.assertIn('LastFeatureType()', call)
        self.assertIn('MirrorResultText(result)', call)
        made = re.search(r'Private Function MirrorMade\(.*?\nEnd Function', MACRO, re.S).group(0)
        self.assertLess(made.index('If IsArray(result) Then'), made.index('doc.EditRebuild3()'))
        self.assertIn('NewComponents(before)', made)

    def test_the_typed_arrays_are_what_solidworks_takes(self):
        # ObjectArray1 / LongArray1 / StringArray1 are declared as arrays of Object, Long and String (VT_ARRAY | VT_DISPATCH / VT_I4 / VT_BSTR),
        # not Variant arrays; so no Variant-array form is needed.
        for function, kind in (('ObjectArray1', 'Object'), ('LongArray1', 'Long'), ('StringArray1', 'String')):
            self.assertRegex(MACRO, r'Private Function %s\(.*?\n    Dim values\(0\) As %s\n' % (function, kind))


if __name__ == '__main__':
    unittest.main()
