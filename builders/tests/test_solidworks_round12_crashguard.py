"""Round 12: the crash guard. A SolidWorks crash kills the whole run, so each attempt (a probe candidate, or a whole non-probe recipe)
leaves inprogress.txt in the output folder while it runs; the next run renames a leftover to crashed.txt and skips that attempt.

The mock raises ProcessDied (a BaseException: no handler of the builder sees it, no cleanup, no zip) from NewDocument when
app.crash_on = (recipe id, candidate or '-').
"""
import json
import os
from pathlib import Path
import sys
import tempfile
import unittest
from unittest.mock import patch

from builders.mock import solidworks_com as sw
from builders.tests.test_solidworks_api import validate_vba_dispatch
from builders.tests.test_solidworks_round4 import Round4Base
from builders.tests.test_solidworks_vba_lint import bare_references

FIRST, SECOND = 'fillet3-edge-vertices-mark1', 'featurefillet-edge-vertices-mark1'  # round 13 candidates


class Base(Round4Base):
    probe_variable_fillet = True

    def setUp(self):
        super().setUp()
        self.parent = tempfile.TemporaryDirectory(dir=os.environ['TMPDIR'])
        self.addCleanup(self.parent.cleanup)
        self.original = self.scope['probe_candidates']
        self.scope['probe_candidates'] = lambda design: [] if not any(o['kind'] == 'fillet_variable' for o in design['ops']) else self.original(design)

    def attempt(self, ids, revision='34.4.0', crash_on=None, **flags):
        """One run into the shared parent folder; returns (rows or None when the run died, app, folder, entries)."""
        self.scope['DESIGNS'] = [d for d in self.designs if d['id'] in ids]
        app = sw.Application(revision)
        app.crash_on = crash_on
        for name, value in flags.items():
            setattr(app, name, value)
        sw.prepare_topology(self.scope, app)
        rows = None
        try:
            rows = self.scope['run'](app, self.parent.name, 'full')
        except sw.ProcessDied:
            pass
        folders = sorted(p for p in Path(self.parent.name).iterdir() if p.is_dir())
        folder = folders[-1]
        log = folder / 'FixtureBuilder.log'
        entries = [json.loads(line) for line in log.read_text().splitlines()]
        return rows, app, folder, entries

    def folder(self, number):
        base = 'FixtureBuilder-SolidWorks-' + self.scope['BUILDER_VERSION']
        return Path(self.parent.name) / (base if number == 1 else '%s-%d' % (base, number))


class MarkerLifecycle(Base):
    def test_the_marker_is_written_before_each_attempt_and_removed_after(self):
        seen = []
        original = sw.Application.NewDocument

        def watch(app, *args):
            folder = self.folder(1)
            seen.append((self.scope['probe_candidate'], (folder / 'inprogress.txt').read_text().rstrip('\n')))
            return original(app, *args)
        with patch.object(sw.Application, 'NewDocument', watch):
            rows, app, folder, entries = self.attempt(['P04d'])
        self.assertIsNotNone(rows)
        self.assertEqual([c for c, _ in seen], self.scope['VARIABLE_FILLET_CANDIDATES'])
        for candidate, line in seen:
            fields = line.split('\t')
            self.assertEqual(fields[:3], ['P04d', candidate or '-', 'attempt'])
            self.assertEqual(fields[3], '2026')
            self.assertEqual(len(fields), 5)
        self.assertFalse((folder / 'inprogress.txt').exists())
        starts = [e['Err.Description'] for e in entries if e['step'] == 'start']
        self.assertEqual(starts, ['start P04d candidate ' + n for n in self.scope['VARIABLE_FILLET_CANDIDATES']])

    def test_a_non_probe_recipe_is_a_unit_with_candidate_dash(self):
        seen = []
        original = sw.Application.NewDocument

        def watch(app, *args):
            seen.append((self.folder(1) / 'inprogress.txt').read_text().split('\t')[:2])
            return original(app, *args)
        with patch.object(sw.Application, 'NewDocument', watch):
            rows, app, folder, entries = self.attempt(['P02a'])
        self.assertEqual(seen, [['P02a', '-']])
        self.assertFalse((folder / 'inprogress.txt').exists())
        self.assertIn('start P02a candidate -', [e['Err.Description'] for e in entries])

    def test_a_trapped_failure_removes_the_marker_too(self):
        rows, app, folder, entries = self.attempt(['P04d'], variable_fillet_calls_return_nothing=True, fillet_items_need_access=True,
                                                   fillet_access_selections_disconnects=True)
        self.assertFalse((folder / 'inprogress.txt').exists())
        self.assertFalse((folder / 'crashed.txt').exists())


class CandidateCrash(Base):
    def test_the_crash_leaves_the_marker_and_the_start_line_last(self):
        rows, app, folder, entries = self.attempt(['P04d'], crash_on=('P04d', FIRST))
        self.assertIsNone(rows)
        self.assertEqual((folder / 'inprogress.txt').read_text().split('\t')[:2], ['P04d', FIRST])
        self.assertEqual(entries[-1]['Err.Description'], 'start P04d candidate ' + FIRST)
        self.assertFalse(list(folder.glob('*.zip')) or list(folder.parent.glob('*.zip')))

    def test_the_next_run_renames_the_marker_skips_the_candidate_and_finishes(self):
        self.attempt(['P04d'], crash_on=('P04d', FIRST))
        rows, app, folder, entries = self.attempt(['P04d'])
        crashed_in = self.folder(1)
        self.assertFalse((crashed_in / 'inprogress.txt').exists())
        self.assertTrue((crashed_in / 'crashed.txt').exists())
        self.assertIn('previous run crashed during P04d %s (in %s)' % (FIRST, crashed_in.name),
                      [e['Err.Description'] for e in entries])
        row = {r['id']: r for r in rows}['P04d']
        probes = {p['name']: p for p in row['probes']}
        self.assertEqual(probes[FIRST], dict(name=FIRST, ok=False, error='crashed SolidWorks in %s (skipped)' % crashed_in.name))
        self.assertEqual(list(probes), self.scope['VARIABLE_FILLET_CANDIDATES'])
        self.assertTrue(probes[SECOND]['ok'] or probes[SECOND]['error'])
        self.assertNotIn('start P04d candidate ' + FIRST, [e['Err.Description'] for e in entries])
        self.assertIn('start P04d candidate ' + SECOND, [e['Err.Description'] for e in entries])
        self.assertTrue(list(folder.parent.glob('*.zip')))
        self.assertFalse((folder / 'inprogress.txt').exists())

    def test_the_skip_persists_into_a_third_run_and_is_logged_as_known(self):
        self.attempt(['P04d'], crash_on=('P04d', FIRST))
        self.attempt(['P04d'])
        rows, app, folder, entries = self.attempt(['P04d'])
        probes = {p['name']: p for p in {r['id']: r for r in rows}['P04d']['probes']}
        self.assertIn('crashed SolidWorks in', probes[FIRST]['error'])
        self.assertIn('known crash (crashed.txt): P04d %s (in %s)' % (FIRST, self.folder(1).name), [e['Err.Description'] for e in entries])
        self.assertNotIn('previous run crashed during', ' '.join(e['Err.Description'] for e in entries))
        self.assertEqual(len(list(self.folder(1).glob('crashed*.txt'))), 1)

    def test_another_solidworks_build_does_not_skip(self):
        self.attempt(['P04d'], revision='34.4.0', crash_on=('P04d', FIRST))
        rows, app, folder, entries = self.attempt(['P04d'], revision='34.5.0')
        probes = {p['name']: p for p in {r['id']: r for r in rows}['P04d']['probes']}
        self.assertNotIn('crashed SolidWorks', probes[FIRST]['error'])
        self.assertIn('start P04d candidate ' + FIRST, [e['Err.Description'] for e in entries])
        text = ' '.join(e['Err.Description'] for e in entries)
        self.assertIn('not this one', text)
        # the same recipe and candidate on the same build is still skipped afterwards
        rows, app, folder, entries = self.attempt(['P04d'], revision='34.4.0')
        probes = {p['name']: p for p in {r['id']: r for r in rows}['P04d']['probes']}
        self.assertIn('crashed SolidWorks in', probes[FIRST]['error'])

    def test_the_crashed_candidate_is_matched_by_recipe_and_name(self):
        self.attempt(['P04d', 'P04e'], crash_on=('P04d', FIRST))
        rows, app, folder, entries = self.attempt(['P04d', 'P04e'])
        by_id = {r['id']: {p['name']: p for p in r['probes']} for r in rows}
        self.assertIn('crashed SolidWorks', by_id['P04d'][FIRST]['error'])
        self.assertNotIn('crashed SolidWorks', by_id['P04e'][FIRST]['error'])


class WholeRecipeCrash(Base):
    def test_a_crashed_non_probe_recipe_is_failed_and_not_run(self):
        self.attempt(['P02a', 'P07a'], crash_on=('P02a', '-'))
        rows, app, folder, entries = self.attempt(['P02a', 'P07a'])
        by_id = {r['id']: r for r in rows}
        self.assertEqual(by_id['P02a']['status'], 'failed')
        self.assertEqual(by_id['P02a']['error'], 'crashed SolidWorks in %s; skipped' % self.folder(1).name)
        self.assertEqual(by_id['P07a']['status'], 'ok')
        self.assertNotIn('start P02a candidate -', [e['Err.Description'] for e in entries])
        self.assertIn('start P07a candidate -', [e['Err.Description'] for e in entries])
        self.assertEqual(by_id['P02a']['files'], [])
        self.assertFalse(list(folder.glob('P02a.*')))
        # persistent
        rows, app, folder, entries = self.attempt(['P02a'])
        self.assertEqual(rows[0]['status'], 'failed')


class Order(Base):
    def test_the_clean_route_is_first_and_the_crashing_edits_are_gone(self):
        names = self.scope['VARIABLE_FILLET_CANDIDATES']
        self.assertEqual(names[0], 'fillet3-edge-vertices-mark1')
        self.assertNotIn('legacy-routes', names)  # its AccessSelections route is only the fallback of a run without probing
        self.assertNotIn('constant-then-modify', names)
        self.assertNotIn('constant-then-modify-access', names)


class NoModifyDefinitionInProbePaths(Base):
    """ModifyDefinition crashed SolidWorks 2026 (variable fillet, field run r119): no probe path of W01h or P04d may call it."""

    def test_the_generated_macro_has_no_modify_definition_in_the_w01h_and_p04d_probe_functions(self):
        import re
        macro = re.sub(r'(?m)^\d+ ', '', self.artifacts['builders/dist/solidworks/FixtureBuilder.bas'])
        for function in ('BuildVariableHelix', 'VariableFilletCandidate', 'FilletDataCounts', 'IsVariableCandidate', 'HelixInsertCall'):
            start = macro.index('Function %s(' % function) if ('Function %s(' % function) in macro else macro.index('Sub %s(' % function)
            end = min(i for i in (macro.find('\nEnd Function', start), macro.find('\nEnd Sub', start)) if i >= 0)
            self.assertNotIn('ModifyDefinition', macro[start:end], function)
        for name in ('modify-definition-revolution', 'modify-definition-height', 'constant-then-modify', 'ModifiedHelix'):
            self.assertNotIn(name, macro)

    def test_the_python_twin_has_no_modify_definition_path_for_them(self):
        import re
        source = self.artifacts['builders/dist/solidworks/build_solidworks.py']
        for method in ('helix_spiral', 'variable_fillet_candidate', 'fillet_data_counts'):
            start = source.index('    def %s(' % method)
            end = re.search(r'\n    def ', source[start + 10:]).start() + start + 10
            self.assertNotIn('ModifyDefinition', source[start:end], method)
        self.assertNotIn('def modified_helix', source)
        self.assertFalse(hasattr(self.scope['Builder'], 'modified_helix'))

    def test_a_probe_run_of_w01h_and_p04d_makes_no_modify_definition_call(self):
        for design_id in ('W01h', 'P04d'):
            rows, app, entries = self.build([design_id], '34.4.0')
            self.assertEqual([c for c in app.calls if c[0] == 'ModifyDefinition'], [], design_id)


class Macro(Base):
    def test_the_vba_twin_has_the_guard_and_obeys_the_lint_rules(self):
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        validate_vba_dispatch(macro)
        self.assertEqual(bare_references(macro), [])
        for text in ('Private Sub BeginUnit', 'Private Sub ClearMarker', 'Private Sub ScanCrashes', 'inprogress.txt" For Output',
                     'crashed.txt', '"start " & identity & " candidate " & shown', 'crashedUnits.Exists(identity & "|-")',
                     'crashedUnits.Exists(currentIdentity & "|" & itemName)', '"crashed SolidWorks in "', 'previous run crashed during'):
            self.assertIn(text, macro)
        run_probes = macro[macro.index('Private Sub RunProbes'):]
        self.assertLess(run_probes.index('TryAttempt'), run_probes.index('ClearMarker folder'))
        main = macro[macro.index('Public Sub main'):macro.index('Private Sub RunDesign')]
        self.assertLess(main.index('ScanCrashes target'), main.index('RunDesign i, folder'))


if __name__ == '__main__':
    unittest.main()
