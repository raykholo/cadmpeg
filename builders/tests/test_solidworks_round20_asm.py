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
        self.assertNotIn('Attach this file in the DM', finish)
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
        self.assertLess(body.index('ZipInMacro(folder, errorFile)'), body.index('app.CloseAllDocuments True'))
        self.assertLess(body.index('app.CloseAllDocuments True'), body.index('ZipWithShell(folder)'))
        for name in ('zip-verify-retry', 'zip-shell-application'):
            self.assertIn('RecordMitigation "%s", True, True' % name, body)
            self.assertIn('fallbackSuccesses("%s")' % name, body)
        self.assertIn('On Error Resume Next', body)
        self.assertNotIn('Err.Raise', body)

    def test_the_macro_zip_keeps_its_error_text_beside_the_folder(self):
        body = self.body('ZipInMacro')
        self.assertIn('wrote = WriteZip(folder, folder & ".zip")', body)
        self.assertIn('Open errorFile For Output As', body)
        self.assertIn('Print #channel, PrivacyScrub(Err.Description)', body)
        self.assertNotIn('Compress-Archive', body)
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
        def add(app, distance, upper, lower):
            document = sw.Document(app)
            errors = sw.Variant('byref', 0)
            made = self.scope['api_interface'](document, 'AssemblyDoc').AddMate5(5, 2, False, distance, upper, lower, 1.0, 1.0, 0.0, 0.0, 0.0, False, False, 0, errors)
            return made, errors.value
        default = sw.Application('26.5.0')
        self.assertEqual(add(default, -0.02, 0.02, -0.02), (None, 0))                          # the field: error 0, no mate
        self.assertIsNotNone(add(default, 0.02, 0.02, -0.02)[0])                               # the same value positive is accepted
        self.assertIsNotNone(add(default, -0.02, 0.02, 0.02)[0])                               # a plain (upper = lower) negative distance is not refused
        earlier = sw.Application('26.5.0')
        earlier.negative_limit_distance_ok = True
        self.assertIsNotNone(add(earlier, -0.02, 0.02, -0.02)[0])                              # the earlier model accepted it
        rows, app, entries = self.build_asm(('A18c',))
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
        c = dict(name='m', type='distance', value=-20, min=-30, max=10)          # the value is inside [min, max], as every recipe's is
        frame = self.scope['limit_mate_frame'](c)
        self.assertEqual((frame['pose'], frame['low'], frame['high'], frame['negative']), (20.0, -10.0, 30.0, True))
        label, arguments = self.scope['new_mate_plans'](c)[0]
        self.assertEqual(arguments[2:6], (True, 0.02, 0.03, -0.01))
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
        # Round 22: the line of where the mirror starts and each form logs 'calling' before its answer. Round 23: the plane's own line ('reference plane ...') is
        # first, so every index is one higher; in an assembly the Mates folder is last in the tree, so "last feature" is MateGroup (the field's own word).
        self.assertEqual(texts[3], 'MirrorComponents3 form 0 (empty arrays, orientation 0) returned an array of 0 item(s), 0 object(s); no new component; last feature MateGroup')
        self.assertTrue(texts[5].startswith('MirrorComponents3 form 1 (Nothing for the unused arrays, orientation 0) returned an array of 0 item(s)'), texts[5])
        self.assertTrue(texts[7].startswith('MirrorComponents3 form 2 (Empty for the unused arrays, orientation 0) returned an array of 1 item(s), 1 object(s); made '), texts[7])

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
        self.assertEqual((last[4], last[11]), (False, 0))              # orient about the center of mass False, ImportOptions 0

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
        self.assertTrue(self.options(entries, 'A20a')[3].startswith('MirrorComponents3 form 0 (empty arrays, orientation 0) returned an array of 0 item(s), 0 object(s); made '))        # [0] the plane (round 23), [1] the mirror's start, [2] 'calling'

    def test_when_no_form_works_the_recipe_fails_with_what_every_form_returned(self):
        rows, app, entries = self.build_asm(('A20a',), mirror_only_form=9)
        self.assertEqual(rows['A20a']['status'], 'failed')
        error = rows['A20a']['error']
        self.assertIn('MirrorComponents3 made no component in any of its forms (orientation 0)', error)
        for form in range(5):
            self.assertIn('form %d returned an array of 0 item(s), 0 object(s); no new component; last feature MateGroup' % form, error)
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
        self.assertIn('MirrorMade(result, standing)', call)       # round 28: judged against the components standing right before the call
        self.assertIn('plane.Select2 False, 0', call)
        self.assertIn('plane.GetSpecificFeature2()', call)
        self.assertIn('LastFeatureType()', call)
        self.assertIn('MirrorResultText(result)', call)
        made = re.search(r'Private Function MirrorMade\(.*?\nEnd Function', MACRO, re.S).group(0)
        self.assertLess(made.index('If IsArray(result) Then'), made.index('RebuildNoted doc, "MirrorComponents3"'))
        self.assertIn('NewComponents(before)', made)

    def test_the_typed_arrays_are_what_solidworks_takes(self):
        # ObjectArray1 / LongArray1 / StringArray1 are declared as arrays of Object, Long and String (VT_ARRAY | VT_DISPATCH / VT_I4 / VT_BSTR),
        # not Variant arrays; so no Variant-array form is needed.
        for function, kind in (('ObjectArray1', 'Object'), ('LongArray1', 'Long'), ('StringArray1', 'String')):
            self.assertRegex(MACRO, r'Private Function %s\(.*?\n    Dim values\(0\) As %s\n' % (function, kind))


class FlexibleDragField(Round19bBase):
    """Field A24 a, b: pair2 at (50,0,10)... SetTransformAndSolve2 with the pin's LOCAL transform (+6 mm) returned True, GetTotalTransform read
    (0,0,10) (the unmoved local position), after Transform2 and a rebuild also (0,0,10); wanted (56,0,10), before (50,0,10)."""

    def moves(self, entries, recipe='A24a'):
        return [t for t in self.options(entries, recipe) if t.startswith('move ')]

    def test_the_mock_takes_the_transform_of_a_child_of_a_flexible_instance_as_a_world_transform(self):
        rows, app, entries = self.build_asm(('A24a',))
        self.assertEqual(rows['A24a']['status'], 'ok', rows['A24a'])
        calls = self.calls(app, 'SetTransformAndSolve2')
        self.assertEqual([(round(c[2][9], 6), round(c[2][11], 6)) for c in calls], [(.056, .01)])       # 50 + 6 mm, 10 high: the world transform
        # The primary route moved it: no fallback, one count of the world-transform rung.
        self.assertEqual(rows['A24a']['mitigations'], {'flexible-move-drag-operator': {'count': 1}, 'flexible-move-temporary-mate': {'count': 1, 'primary_failed': 1, 'fallback_ok': 0}, 'flexible-move-world-transform': {'count': 1}})
        self.assertEqual(len(self.moves(entries)), 3)       # the drag operator rung (the mock has none by default), the temporary Concentric mate rung (round 23, it moves nothing there) and then the world transform

    def test_the_local_transform_of_the_earlier_builder_leaves_the_pin_at_the_wrong_place_in_this_mock(self):
        # What the field showed: the local transform (6,0,10) given to SetTransformAndSolve2 puts the pin at world x = 6, not 56.
        rows, app, entries = self.build_asm(('A24a',))
        flexible = next(c for c in self.calls(app, 'SetTransformAndSolve2'))
        local = list(flexible[2])
        local[9] = .006
        recorded = []
        class Spy:
            pass
        scope_app = sw.Application('26.5.0')
        pin = sw.Component.__new__(sw.Component)
        # The mock's rule, stated directly: the transform becomes the child's local one composed with the inverse of its parent's total.
        parent_total = (1, 0, 0, 0, 1, 0, 0, 0, 1, .05, 0, 0, 1.0, 0, 0, 0)
        self.assertEqual(tuple(round(v, 9) for v in sw.invert_transform(parent_total)[9:12]), (-.05, 0.0, 0.0))
        child_local = sw.compose_transforms(tuple(local), sw.invert_transform(parent_total))
        self.assertAlmostEqual(child_local[9], .006 - .05)             # the world 6 mm is 44 mm left of the subassembly: not the 6 mm asked for

    def test_when_the_world_transform_does_not_move_the_pin_the_local_transform_is_tried_and_counted(self):
        rows, app, entries = self.build_asm(('A24a', 'A24b'), flexible_child_takes_local=True)
        for design_id in ('A24a', 'A24b'):
            with self.subTest(design=design_id):
                self.assertEqual(rows[design_id]['status'], 'ok', rows[design_id])
        # A24a: pair2 is at 50, the world transform read as local puts the pin at 106; the box says not moved; the local transform lands it.
        self.assertEqual(self.counts(rows, 'A24a', 'flexible-move-transform2'), (1, 1, 1))
        self.assertEqual(rows['A24a']['mitigations']['flexible-move-world-transform'], {'count': 1})
        texts = self.moves(entries)[2:]         # the first is the drag operator rung (none in the default mock), the second the temporary Concentric mate rung (round 23: nothing moves)
        self.assertEqual(len(texts), 2, texts)
        self.assertTrue(texts[0].endswith('the box says not moved, GetTotalTransform disagrees') or 'the box says not moved' in texts[0], texts[0])
        self.assertIn('with the local transform returned True', texts[1])
        self.assertTrue(texts[1].endswith('the box says moved'), texts[1])

    def test_transform2_and_a_rebuild_is_the_third_rung(self):
        rows, app, entries = self.build_asm(('A24a',), set_transform_ignored=True)
        self.assertEqual(rows['A24a']['status'], 'ok', rows['A24a'])
        self.assertEqual(self.counts(rows, 'A24a', 'flexible-move-transform2'), (1, 1, 1))
        texts = self.moves(entries)
        self.assertEqual([re.search(r' mm, (.*?): Transform2', t).group(1) for t in texts],
                         ['GetDragOperator returned Nothing', 'temporary Concentric mate to the axis (axis through (56,0,10) mm along (0,0,1); AddMate5 Concentric: Align 2 answered error 1; mates 0 -> 1)',
                          'SetTransformAndSolve2 with the world transform returned True', 'SetTransformAndSolve2 with the local transform returned True',
                          'Transform2 put and the assembly rebuilt'])
        self.assertEqual(len([c for c in self.calls(app, 'EditRebuild3')]) >= 1, True)

    def test_every_try_logs_transform2_gettotaltransform_and_the_box_centre(self):
        rows, app, entries = self.build_asm(('A24a',), set_transform_ignored=True)
        for text in self.moves(entries):
            self.assertRegex(text, r'Transform2 \([^)]*\), GetTotalTransform \([^)]*\), box center \([^)]*\), wanted \(56,0,10\); ')

    def test_the_box_is_the_arbiter_when_gettotaltransform_misreports_after_the_drag(self):
        rows, app, entries = self.build_asm(('A24a',), flexible_total_misreads=True)
        # The move is judged by the box (one rung, no fallback); the placement self-check judges X/Y of a flexible child by the box center too.
        self.assertEqual(rows['A24a']['status'], 'ok', rows['A24a'])
        self.assertEqual(rows['A24a']['placements'][:4], 'pass')
        text = self.moves(entries)[2]           # [0] is the drag operator rung (none in the default mock), [1] the temporary Concentric mate rung (round 23: it does not move the pin there)
        # The field: the transform read (6,0,10), the unmoved local position, the box says the pin is at X 56.
        self.assertIn('GetTotalTransform (6,0,10), box center (56,0,20), wanted (56,0,10); the box says moved, GetTotalTransform disagrees', text)
        self.assertEqual(rows['A24a']['mitigations'], {'flexible-move-drag-operator': {'count': 1}, 'flexible-move-temporary-mate': {'count': 1, 'primary_failed': 1, 'fallback_ok': 0}, 'flexible-move-world-transform': {'count': 1}, 'placement-flexible-box': {'count': 1}})

    def test_the_placement_check_judges_x_y_of_a_flexible_child_by_the_box_centre(self):
        rows, app, entries = self.build_asm(('A24a',), flexible_total_misreads=True)
        texts = self.options(entries, 'A24a')
        self.assertIn('placement pair2/pin: GetTotalTransform misreports a flexible child; X/Y judged by the box center', texts)
        self.assertEqual(rows['A24a']['placements'][:4], 'pass')

    def test_a_box_that_is_wrong_after_the_move_fails_the_recipe(self):
        real = sw.Component.GetBox
        def shifted(component, *args):
            box = real(component, *args)
            if 'P16a' in str(component.name) and component.total()[9] > .0505:        # only once the pin has been moved (x 56 mm)
                return tuple(v + (.003 if i in (0, 3) else 0) for i, v in enumerate(box))
            return box
        with patch.object(sw.Component, 'GetBox', shifted):
            rows, app, entries = self.build_asm(('A24a',), flexible_total_misreads=True)
        # The box moved 9 mm, not the 6 asked for: not moved by the box, not by the transform either.
        self.assertEqual(rows['A24a']['status'], 'failed')
        self.assertIn('did not move by [6, 0, 0] mm', rows['A24a']['error'])

    def test_a_part_that_was_not_moved_is_never_judged_by_its_box(self):
        # A pin whose box center is off its origin axis (an asymmetric part), in a flexible instance but not dragged: the transform decides.
        real = sw.Component.GetBox
        def off_axis(component, *args):
            box = real(component, *args)
            return tuple(v + (.004 if i in (0, 3) else 0) for i, v in enumerate(box)) if 'P16a' in str(component.name) else box
        with patch.object(sw.Component, 'GetBox', off_axis):
            rows, app, entries = self.build_asm(('A24b',))
        # A24b drags pair2/pin and pair1/pin; every other part keeps GetTotalTransform. All pass: the delta of the box is the delta of the part.
        self.assertEqual(rows['A24b']['status'], 'ok', rows['A24b'])
        self.assertNotIn('placement pair2/block: GetTotalTransform misreports a flexible child; X/Y judged by the box center', self.options(entries, 'A24b'))
        self.assertEqual(rows['A24b']['mitigations'].get('placement-flexible-box'), None)

    def test_an_unreadable_box_keeps_the_transform_verdict_in_the_placement_check(self):
        def unreadable(component, *args):
            raise RuntimeError('no box')
        with patch.object(sw.Component, 'GetBox', unreadable):
            rows, app, entries = self.build_asm(('A24a',), flexible_total_misreads=True)
        # No box: today's behavior, the transform decides (it misreports, so the move itself is judged not made).
        self.assertEqual(rows['A24a']['status'], 'failed')
        self.assertIn('did not move by [6, 0, 0] mm', rows['A24a']['error'])
        self.assertNotIn('placement-flexible-box', rows['A24a']['mitigations'])

    def test_a_box_that_cannot_be_read_falls_back_to_the_transform(self):
        def unreadable(component, *args):
            raise RuntimeError('no box')
        with patch.object(sw.Component, 'GetBox', unreadable):
            rows, app, entries = self.build_asm(('A24a',))
        self.assertEqual(rows['A24a']['status'], 'ok', rows['A24a'])
        self.assertIn('box center (unreadable), wanted (56,0,10); the box is unreadable', self.moves(entries)[0])

    def test_a_pin_nothing_can_move_names_every_try(self):
        with patch.object(sw.Component, 'Transform2', property(lambda self: self.transform, lambda self, value: None)):
            rows, app, entries = self.build_asm(('A24a',), set_transform_ignored=True)
        self.assertEqual(rows['A24a']['status'], 'failed')
        self.assertIn('SetTransformAndSolve2 returned True with the world transform and True with the local transform', rows['A24a']['error'])
        # Round 21: the part is dragged on each of the four routes that find it (3 tries each, 4 with the round 22 drag operator rung, 5 with the round 23 temporary
        # Concentric mate rung that comes before the SetTransformAndSolve2 rungs and, in this mock, does not move the pin); every route's handle is the same part.
        self.assertEqual(len(self.moves(entries)), 20)

    def test_the_placement_check_logs_the_box_centre_beside_the_transform_of_a_moved_part(self):
        rows, app, entries = self.build_asm(('A24a',))
        texts = [t for t in self.options(entries, 'A24a') if t.startswith('placement ')]
        self.assertIn('placement pair2/pin (moved part): GetTotalTransform (56,0,10) mm, box center (56,0,20) mm, before the move (50,0,10) and (50,0,20), so the part is at (56,0,10)', texts)
        self.assertFalse([t for t in texts if t.startswith('placement pair2/block')], texts)

    def test_the_macro_has_the_same_ladder_and_the_box_read(self):
        # Round 21: the ladder is DragComponent (MoveComponent chooses the route and calls it).
        move = re.search(r'Private Sub DragComponent\(.*?\nEnd Sub', MACRO, re.S).group(0)
        self.assertLess(move.index('DragOperatorMove(start'), move.index('SetTransformAndSolve2(worldTransform)'))     # round 22: the drag operator is the first rung
        self.assertLess(move.index('SetTransformAndSolve2(worldTransform)'), move.index('SetTransformAndSolve2(localTransform)'))
        self.assertLess(move.index('SetTransformAndSolve2(localTransform)'), move.index('Set component.Transform2 = localTransform'))
        self.assertIn('MovedTransform(startValues, shiftX, shiftY, shiftZ)', move)        # round 22: from the part found through the top assembly
        self.assertIn('MovedTransform(component.Transform2.ArrayData', move)
        read = re.search(r'Private Function MoveRead\(.*?\nEnd Function', MACRO, re.S).group(0)
        self.assertIn('Set fresh = FreshChild(path)', read)       # round 22: judged from a part found again through the top assembly
        self.assertIn('BoxCentre(fresh)', read)
        self.assertIn('MoveRead = IIf(haveBox, byBox, byTotal)', read)
        self.assertIn('component.GetBox(False, False)', re.search(r'Private Function BoxCentre\(.*?\nEnd Function', MACRO, re.S).group(0))
        self.assertIn('NoteFlexibleChild path, component, position', MACRO)
        self.assertIn('RecordMitigation "placement-flexible-box"', MACRO)


class ConfigurationByGeometry(Round19bBase):
    """Field A26 a, b: after AddConfiguration("Tall") and SetSystemValue3(0.012, 3, ["Tall"]) both configurations read 0.012 by dimension.SystemValue
    (each activated and rebuilt); the fallback (activate Tall, SetSystemValue3 for this configuration) read the same. The geometry is the arbiter."""

    def text(self, entries, recipe='A26a'):
        return self.options(entries, recipe)

    def test_a_stale_handle_reads_the_last_written_value_in_every_configuration_like_the_field(self):
        app = sw.Application('26.5.0')
        app.stale_dimension_handles = True
        document = sw.Document(app)
        document.title = 'P01a.sldprt'
        document.open_as_part(None)
        handle = document.extrusion_dimension and sw.PartDimensionHandle(document.extrusion_dimension)
        document.ConfigurationManager.AddConfiguration('Tall', '', '', 0, '', '')
        handle.SetSystemValue3(.012, 3, ['Tall'])
        self.assertEqual(handle.SystemValue, .012)
        document.ShowConfiguration2('Default')
        self.assertEqual(handle.SystemValue, .012)                               # stale: the field's reading of Default
        self.assertEqual(document.extrusion_dimension.depth_of('Default'), .01)    # the geometry knows better
        self.assertEqual(sw.PartDimensionHandle(document.extrusion_dimension).SystemValue, .01)        # a fresh handle too

    def test_the_geometry_arbitrates_when_every_dimension_read_is_stale(self):
        rows, app, entries = self.build_asm(('A26a', 'A26b'), stale_dimension_handles=True)
        for design_id in ('A26a', 'A26b'):
            with self.subTest(design=design_id):
                self.assertEqual(rows[design_id]['status'], 'ok', rows[design_id])
                self.assertEqual(rows[design_id]['placements'][:4], 'pass')
                self.assertEqual(rows[design_id]['mitigations'].get('config-dimension-this-configuration'), None)
                self.assertEqual(rows[design_id]['mitigations'].get('config-dimension-fresh-handle'), None)
        self.assertEqual(app.saved_parts['A26a-P01a.sldprt']['by_config'], {'Tall': .012})
        texts = self.text(entries)
        # The dimension disagrees with the geometry in Default (the field's 0.012), and the log says so.
        self.assertIn('configuration Default depth: geometry 0.01 m, GetSystemValue3 0.012 m (disagrees with the geometry), SystemValue 0.012 m (disagrees with the geometry)', texts)
        self.assertIn('configuration Tall depth: geometry 0.012 m, GetSystemValue3 0.012 m, SystemValue 0.012 m', texts)

    def test_every_set_system_value3_logs_its_return_status(self):
        rows, app, entries = self.build_asm(('A26a',))
        self.assertIn('SetSystemValue3(0.012, InSpecificConfigurations, [Tall]) returned 0', self.text(entries))

    def test_the_saved_part_is_read_back_by_its_geometry_and_not_by_a_stale_handle(self):
        rows, app, entries = self.build_asm(('A26a',), stale_dimension_handles=True)
        checks = [e['Err.Description'] for e in entries if e['recipe'] == 'A26a' and e['step'] == 'saved-file check']
        self.assertTrue(any('A26a-P01a.sldprt read back from the file: depth Tall=0.012 m, Default=0.01 m' in t for t in checks), checks)
        # The reopened part's depth is read without any dimension handle.
        reopened = [c for c in app.calls if c[0] == 'GetBodies2']
        self.assertTrue(reopened)

    def test_when_the_specific_write_does_not_take_this_configuration_is_set_and_checked_by_geometry(self):
        rows, app, entries = self.build_asm(('A26a',), stale_dimension_handles=True, specific_configuration_ignored=True)
        self.assertEqual(rows['A26a']['status'], 'ok', rows['A26a'])
        self.assertEqual(self.counts(rows, 'A26a', 'config-dimension-this-configuration'), (1, 1, 1))
        self.assertIsNone(rows['A26a']['mitigations'].get('config-dimension-fresh-handle'))
        writes = [c[1:] for c in self.calls(app, 'SetSystemValue3')]
        self.assertEqual(writes, [(.012, 3, ('Tall',)), (.012, 1, ())])

    def test_a_stale_handle_whose_write_is_lost_is_replaced_by_a_fresh_one(self):
        rows, app, entries = self.build_asm(('A26a', 'A26b'), stale_dimension_handles=True, specific_configuration_ignored=True, stale_handle_writes_ignored=True)
        for design_id in ('A26a', 'A26b'):
            with self.subTest(design=design_id):
                self.assertEqual(rows[design_id]['status'], 'ok', rows[design_id])
                self.assertEqual(self.counts(rows, design_id, 'config-dimension-this-configuration'), (1, 1, 0))
                self.assertEqual(self.counts(rows, design_id, 'config-dimension-fresh-handle'), (1, 1, 1))
        self.assertEqual([c[1:] for c in self.calls(app, 'SetSystemValue3')][:3], [(.012, 3, ('Tall',)), (.012, 1, ()), (.012, 1, ())])

    def test_a_write_that_changes_every_configuration_is_repaired_with_a_fresh_handle_in_the_original(self):
        real = sw.PartDimension.SetSystemValue3
        seen = []
        def first_changes_both(dimension, value, which, names):
            seen.append(which)
            if len(seen) > 1:
                return real(dimension, value, which, names)
            dimension.app.record('SetSystemValue3', value, which, tuple(getattr(names, 'value', names) or ()))
            dimension.base, dimension.by_config = value, {}
            return 0
        with patch.object(sw.PartDimension, 'SetSystemValue3', first_changes_both):
            rows, app, entries = self.build_asm(('A26a',))
        self.assertEqual(rows['A26a']['status'], 'ok', rows['A26a'])
        # Route 1 made Tall right and Default wrong (both 12 mm); the original depth is set back for Default with a fresh handle: no other route.
        self.assertEqual(self.counts(rows, 'A26a', 'config-dimension-fresh-handle'), (1, 1, 1))
        self.assertIsNone(rows['A26a']['mitigations'].get('config-dimension-this-configuration'))
        self.assertEqual(seen, [3, 3])
        self.assertEqual(app.saved_parts['A26a-P01a.sldprt']['by_config'], {'Default': .01})

    def test_a_this_configuration_write_that_changes_every_configuration_is_repaired_after_route_2(self):
        rows, app, entries = self.build_asm(('A26a',), specific_configuration_ignored=True, this_configuration_writes_all=True)
        # Route 1 writes nothing (ignored, and so is the repair for the specific configuration): the recipe fails, naming the depths by geometry.
        self.assertEqual(rows['A26a']['status'], 'failed')
        self.assertIn("{'Tall': 0.012, 'Default': 0.012} m (by the geometry)", rows['A26a']['error'])
        self.assertEqual(self.counts(rows, 'A26a', 'config-dimension-this-configuration'), (1, 1, 0))

    def test_nothing_works_fails_the_recipe_with_both_geometry_depths(self):
        with patch.object(sw.PartDimension, 'SetSystemValue3', lambda dimension, value, which, names: 0):
            rows, app, entries = self.build_asm(('A26a',))
        self.assertEqual(rows['A26a']['status'], 'failed')
        self.assertIn('configuration depths read back', rows['A26a']['error'])
        self.assertIn('(by the geometry)', rows['A26a']['error'])

    def test_the_macro_has_the_same_routes_and_reads_the_geometry(self):
        body = re.search(r'Private Sub PartConfiguration\(.*?\nEnd Sub', MACRO, re.S).group(0)
        for name in ('config-dimension-this-configuration', 'config-dimension-fresh-handle'):
            self.assertIn('RecordMitigation "%s", True, True' % name, body)
        self.assertIn('SetDepth DepthDimension(model, -1#), height, swSetValue_InThisConfiguration, ""', body)
        self.assertIn('SetDepth DepthDimension(model, -1#), original, swSetValue_InSpecificConfigurations, defaultName', body)
        depth = re.search(r'Private Function ConfigurationDepth\(.*?\nEnd Function', MACRO, re.S).group(0)
        self.assertIn('GetSystemValue3(swSetValue_InSpecificConfigurations, StringArray1(configName))', depth)
        self.assertIn('ConfigurationDepth = geometry', depth)
        geometry = re.search(r'Private Function PartDepthGeometry\(.*?\nEnd Function', MACRO, re.S).group(0)
        self.assertIn('PartDocument(model).GetBodies2(swSolidBody, True)', geometry)
        self.assertIn('body.GetBodyBox()', geometry)
        self.assertIn('PartDocument(model).GetPartBox(True)', geometry)
        self.assertIn('CDbl(box(5)) - CDbl(box(2))', geometry)
        read_back = re.search(r'Private Function ReadBackPart\(.*?\nEnd Function', MACRO, re.S).group(0)
        self.assertIn('got = PartDepthGeometry(model)', read_back)
        self.assertNotIn('lastDimension.SystemValue', read_back)


class ReviewFixes(Round19bBase):
    """The independent review of PR 394: each test fails on the branch as it was."""

    # ---- zip
    def run_with(self, fake_zipfile):
        self.scope['DESIGNS'] = self.designs[:1]
        app = sw.Application('26.5.0')
        sw.prepare_topology(self.scope, app)
        with tempfile.TemporaryDirectory(dir=os.environ['TMPDIR']) as output, patch.dict(self.scope, {'zipfile': fake_zipfile}):
            results = self.scope['run'](app, output)
            folder = next(p for p in Path(output).iterdir() if p.is_dir())
            lines = [json.loads(l)['Err.Description'] for l in (folder / 'FixtureBuilder.log').read_text().splitlines()]
            return results, lines, Path(str(folder) + '.zip').exists(), Path(str(folder) + '-zip-error.txt').exists()

    def test_an_exception_part_way_through_the_zip_leaves_no_partial_zip_and_is_not_success(self):
        import zipfile
        class Boom(zipfile.ZipFile):
            writes = 0
            def write(inner, *args, **kwargs):
                Boom.writes += 1
                if Boom.writes % 2 == 0:
                    raise OSError('disk full')
                return super().write(*args, **kwargs)
        fake = NoZipFile(zipfile, [])
        fake.ZipFile = Boom
        results, lines, zip_exists, error_exists = self.run_with(fake)
        self.assertFalse(zip_exists)                     # results.json was written first: a partial zip of more than 22 bytes was left before
        self.assertEqual(self.scope['LAST_ZIP'], [])
        self.assertTrue(any('The zip could not be made' in l for l in lines), lines)
        self.assertTrue(error_exists)

    def test_an_old_zip_and_an_old_error_file_never_count_and_are_never_shown(self):
        import zipfile
        with tempfile.TemporaryDirectory(dir=os.environ['TMPDIR']) as output:
            folder = Path(output) / 'run'
            folder.mkdir()
            (folder / 'results.json').write_text('[]')
            archive = Path(output) / 'run.zip'
            error = Path(output) / 'run-zip-error.txt'
            archive.write_bytes(b'old zip ' * 20)
            error.write_text('OLD ERROR TEXT')
            app = sw.Application('26.5.0')
            with patch.dict(self.scope, {'zipfile': NoZipFile(zipfile, [8, 0])}):
                made = self.scope['make_zip'](app, folder, [{'status': 'ok', 'files': []}], archive)
            lines = [json.loads(l)['Err.Description'] for l in (folder / 'FixtureBuilder.log').read_text().splitlines()]
            self.assertFalse(made)
            self.assertFalse(archive.exists())
            self.assertFalse(any('OLD ERROR TEXT' in l for l in lines), lines)
            self.assertFalse(error.exists() and 'OLD ERROR TEXT' in error.read_text())

    def test_the_zip_mitigations_are_logged_after_the_zip_step(self):
        import zipfile
        calls = {'n': 0}
        class FirstSilent(NoZipFile):
            def ZipFile(inner, archive, mode, method=None, *a, **k):
                calls['n'] += 1
                return super().ZipFile(archive, mode, method, *a, **k) if calls['n'] == 1 else zipfile.ZipFile(archive, mode, method, *a, **k)
        results, lines, zip_exists, error_exists = self.run_with(FirstSilent(zipfile, [8]))
        self.assertTrue(zip_exists)
        self.assertIn('mitigations: zip-verify-retry=1,primary-failed=1,fallback-ok=1', lines)
        self.assertGreater(len(lines) - 1 - lines[::-1].index('mitigations: zip-verify-retry=1,primary-failed=1,fallback-ok=1'), -1)

    def test_the_macro_zip_steps(self):
        body = lambda name: re.search(r'Private (?:Function|Sub) %s\(.*?\nEnd (?:Function|Sub)' % name, MACRO, re.S).group(0)
        power = body('ZipInMacro')
        self.assertIn('ZipRemoveOld folder', power)
        self.assertIn('ZipInMacro = wrote And ZipReady(folder & ".zip") And Not fs.FileExists(errorFile)', power)
        make = body('MakeZip')
        self.assertLess(make.index('ZipRemoveOld folder'), make.index('If ZipInMacro(folder, errorFile)'))
        self.assertGreaterEqual(make.count('ZipMitigationLine()'), 2)
        old = body('ZipRemoveOld')
        self.assertIn('folder & ".zip"', old)
        self.assertIn('folder & "-zip-error.txt"', old)
        shell = body('ZipWithShell')
        self.assertIn('complete = True', shell)
        self.assertIn('ZipWithShell = complete And ZipReady(zipPath)', shell)
        self.assertLess(shell.index('ZipRemoveOld folder'), shell.index('stream.Write'))
        self.assertIn('mitigations: ', body('ZipMitigationLine'))

    # ---- EditRebuild3 returning False
    def test_a_rebuild_that_answers_false_does_not_stop_the_mirror(self):
        real = self.scope['Builder'].mirror
        def mirror(builder, p):
            builder.app.rebuild_returns_false = True          # SolidWorks answers False when nothing needed rebuilding
            try:
                return real(builder, p)
            finally:
                builder.app.rebuild_returns_false = False
        with patch.object(self.scope['Builder'], 'mirror', mirror):
            rows, app, entries = self.build_asm(('A20a', 'A20c'), mirror_only_form=2)
        for design_id in ('A20a', 'A20c'):
            self.assertEqual(rows[design_id]['status'], 'ok', rows[design_id])
        self.assertTrue(any('EditRebuild3 returned False after MirrorComponents3' in t for t in self.options(entries, 'A20a')))

    def test_a_rebuild_that_answers_false_does_not_stop_the_saved_part_read_back(self):
        real = self.scope['Builder'].read_back_part
        def read_back(builder, entry):
            builder.app.rebuild_returns_false = True
            try:
                return real(builder, entry)
            finally:
                builder.app.rebuild_returns_false = False
        with patch.object(self.scope['Builder'], 'read_back_part', read_back):
            rows, app, entries = self.build_asm(('A26a',))
        self.assertEqual(rows['A26a']['status'], 'ok', rows['A26a'])
        self.assertTrue(any('EditRebuild3 returned False after activating the saved part configuration' in t for t in self.options(entries, 'A26a')))

    def test_the_macro_notes_a_false_rebuild(self):
        self.assertIn('RebuildNoted doc, "MirrorComponents3"', MACRO)
        self.assertIn('RebuildNoted model, "activating the saved part configuration"', MACRO)
        self.assertIn('If Not target.EditRebuild3() Then NoteOption', MACRO)
        self.assertNotIn('Err.Raise 5, , "Saved part rebuild failed"', MACRO)
        self.assertNotIn('Err.Raise 5, , "Rebuild after MirrorComponents3 failed"', MACRO)

    # ---- the moved part only, by delta
    def test_an_asymmetric_part_that_was_moved_is_still_judged_right(self):
        real = sw.Component.GetBox
        def off_axis(component, *args):
            box = real(component, *args)
            return tuple(v + (.004 if i in (0, 3) else 0) for i, v in enumerate(box)) if 'P16a' in str(component.name) else box
        with patch.object(sw.Component, 'GetBox', off_axis):
            rows, app, entries = self.build_asm(('A24a',), flexible_total_misreads=True)
        # The box center is 4 mm off the pin's axis, but only its change counts: t0 (50) + (60 - 54) = 56.
        self.assertEqual(rows['A24a']['status'], 'ok', rows['A24a'])
        self.assertEqual(rows['A24a']['placements'][:4], 'pass')
        self.assertIn('placement pair2/pin: GetTotalTransform misreports a flexible child; X/Y judged by the box center', self.options(entries, 'A24a'))

    def test_the_macro_keeps_t0_and_b0_of_a_moved_part_only(self):
        child = re.search(r'Private Sub NoteFlexibleChild\(.*?\nEnd Sub', MACRO, re.S).group(0)
        self.assertIn('If Not movedParts.Exists(path) Then Exit Sub', child)
        self.assertIn('CDbl(t0(0)) + CDbl(centre(0)) - CDbl(b0(0))', child)
        self.assertIn('RecordMitigation "placement-flexible-box"', child)
        move = re.search(r'Private Sub DragComponent\(.*?\nEnd Sub', MACRO, re.S).group(0)   # round 21: the drag ladder moved there
        self.assertIn('movedParts(path) = Array(before, boxBefore)', move)
        read = re.search(r'Private Function MoveRead\(.*?\nEnd Function', MACRO, re.S).group(0)
        self.assertIn('CDbl(centre(0)) - CDbl(boxBefore(0))', read)          # the move itself is judged by delta, not by the absolute center

    # ---- depth axis
    def test_a_geometry_depth_that_is_not_the_extrusion_depth_is_caught(self):
        with patch.dict(self.scope, {'part_geometry_depth': lambda model: .03}):
            rows, app, entries = self.build_asm(('A26a',))
        self.assertEqual(rows['A26a']['status'], 'failed')
        self.assertIn('the depth is not the Z extent of its box', rows['A26a']['error'])

    def test_the_macro_checks_the_geometry_depth_once_in_the_original_configuration(self):
        body = re.search(r'Private Sub PartConfiguration\(.*?\nEnd Sub', MACRO, re.S).group(0)
        self.assertLess(body.index('If Abs(PartDepthGeometry(model) - original) > 0.000001'), body.index('configManager.AddConfiguration'))
        self.assertIn('the depth is not the Z extent of its box', body)


if __name__ == '__main__':
    unittest.main()
