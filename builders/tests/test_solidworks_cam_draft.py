"""Light checks on the SOLIDWORKS CAM draft (builders/drafts/solidworks-cam). No SolidWorks needed.

The builder is fully scripted from the SOLIDWORKS CAM 2026 type-library listing (CamApiProbe output, kept outside the
repo). Set CAM_API_LISTING to that file to also check that every Interface.Member the macro names exists in it."""
import os
import re
import unittest
from pathlib import Path

try:
    from . import test_solidworks_vba_lint as lint
except ImportError:
    import test_solidworks_vba_lint as lint

DRAFT = Path(__file__).resolve().parents[1] / 'drafts' / 'solidworks-cam'
MACRO = DRAFT / 'FixtureBuilder-CAM.bas'
EXTRA_BUILTINS = set('vbmethod vbget vblet callbyname vbexclamation isobject typename ascw freefile vbcalltype seek vbfromunicode copymemory dispcallfunc iidfromstring objptr strptr varptr vblong createstddispatch loadregtypelib clngptr'.split())


def macro_text():
    return MACRO.read_text(encoding='utf-8')


def cam_members_named():
    """Every SOLIDWORKS CAM member the macro names, as Interface.Member (ICW... from cwapiu.dll, IMWAddin from cwaddinu.dll)."""
    return set(re.findall(r'\b((?:ICW|IMW)\w+\.\w+)', macro_text()))


class CamDraftTests(unittest.TestCase):
    def test_option_explicit_and_every_name_is_declared(self):
        src = macro_text()
        self.assertEqual(src.splitlines()[1], 'Option Explicit')
        self.assertEqual(lint.undeclared(src), [])
        saved = set(lint.VBA_BUILTINS)
        lint.VBA_BUILTINS |= EXTRA_BUILTINS
        try:
            self.assertEqual(lint.undeclared_reads(src), [])
        finally:
            lint.VBA_BUILTINS.clear()
            lint.VBA_BUILTINS.update(saved)

    def test_no_function_uses_another_one_without_parentheses(self):
        self.assertEqual(lint.bare_references(macro_text()), [])

    def test_no_line_over_1023_characters_and_no_long_continuation_run(self):
        run = 0
        for number, line in enumerate(macro_text().splitlines(), 1):
            self.assertLessEqual(len(line), 1023, 'line %d' % number)
            run = run + 1 if line.endswith(' _') else 0
            self.assertLessEqual(run, 24, 'line %d' % number)

    def test_every_recipe_id_in_spec_is_in_the_macro_recipe_list(self):
        spec = (DRAFT / 'SPEC.md').read_text(encoding='utf-8')
        listed = re.search(r'RecipeList = "([^"]+)"', macro_text()).group(1).split(',')
        ids = sorted(set(re.findall(r'SW-M\d\d[a-z]\b', spec)))
        self.assertGreaterEqual(len(ids), 20)
        for recipe in ids:
            with self.subTest(recipe=recipe):
                self.assertIn(recipe[3:], listed)

    def test_the_macro_recipe_list_covers_every_fusion_m_id_and_the_two_new_ones(self):
        import json
        spec = json.loads((DRAFT.parents[2] / 'portal' / 'cam-recipes.json').read_text(encoding='utf-8'))
        wanted = []
        for r in spec['recipes']:
            wanted += [r['id'] + 'a'] + [t['id'] for t in r.get('twins', [])]
        listed = re.search(r'RecipeList = "([^"]+)"', macro_text()).group(1).split(',')
        for recipe in wanted:
            self.assertIn(recipe, listed)
        self.assertIn('M12a', listed)
        self.assertIn('M13a', listed)

    def test_the_macro_writes_only_under_the_neutral_folder(self):
        src = macro_text()
        # the only drive paths in the macro are the neutral default root and the fallback of it
        drives = re.findall(r'"([A-Za-z]:\\[^"]*)"', src)
        self.assertEqual(sorted(set(drives)), ['C:\\FixtureBuilder'])
        self.assertIn('\\Documents\\FixtureBuilder', src)
        for forbidden in ('CurDir', 'ChDir', 'MyDocuments', '%TEMP%', 'Environ$("TEMP")', 'Environ$("USERPROFILE")'):
            self.assertNotIn(forbidden, src)
        # The Desktop copy of the finished zip is off by default (COPY_ZIP_TO_DESKTOP); the zip stays in the output folder.
        self.assertIn('Private Const COPY_ZIP_TO_DESKTOP As Boolean = False', src)
        body = src[src.index('Private Function DesktopCopy'):src.index('End Function', src.index('Private Function DesktopCopy'))]
        self.assertLess(body.index('If Not COPY_ZIP_TO_DESKTOP Then'), body.index('SpecialFolders'))
        # The Desktop is used only to copy the finished zip to (DesktopCopy); nothing is built or saved there.
        desktop = [l for l in src.splitlines() if 'SpecialFolders' in l or 'Namespace(0)' in l]
        self.assertEqual(desktop, ['    desk = CreateObject("WScript.Shell").SpecialFolders("Desktop")',
                                   '    If Len(desk) = 0 Then desk = CreateObject("Shell.Application").Namespace(0).Self.Path'])
        self.assertEqual(len(re.findall(r'\.CopyFile\b', src)), 1)
        self.assertIn('fs.CopyFile zipFile, fs.BuildPath(desk, fs.GetFileName(zipFile)), True', src)
        for number, line in enumerate(src.splitlines(), 1):
            code = line.split("'")[0] if '"' not in line.split("'")[0][-1:] else line
            if re.search(r'\bWriteText\b', code) and not code.strip().startswith(('Private', 'Print')):
                self.assertRegex(code, r'WriteText (runFolder|folder)\b', 'line %d' % number)
            if re.search(r'\bOpen .* For (Output|Append)\b', code):
                self.assertRegex(code, r'(runFolder|path)', 'line %d' % number)
            if re.search(r'\.(DeleteFile|CreateFolder|SaveAs)\b', code):
                self.assertRegex(code, r'(runFolder|folder|path|target)', 'line %d' % number)
        self.assertIn('PersonalReason(target)', src)

    def test_every_cam_member_the_macro_names_is_in_the_coverage(self):
        # Clean room: each CAM member is named "Interface.Member" (Called lines, comments) and API-COVERAGE.md cites it.
        coverage = (DRAFT / 'API-COVERAGE.md').read_text(encoding='utf-8')
        named = cam_members_named()
        self.assertGreaterEqual(len(named), 100)
        for member in sorted(named):
            with self.subTest(member=member):
                self.assertIn(member, coverage)

    def test_every_call_on_a_cam_object_is_a_named_member(self):
        # A member called on a CAM object (late-bound) must be one the macro names as Interface.Member, so the
        # coverage table and the log cannot miss a call. SolidWorks' own and Windows objects are listed apart.
        members = {m.split('.')[1] for m in cam_members_named()}
        solidworks_and_windows = set('''GetAddInObject LoadAddIn RevisionNumber Extension SelectByRay ClearSelection2
            Count Item Add RegRead Run GetTitle GetTypeName2 GetNextFeature Select2'''.split())
        objects = r'(?:cw\w*(?:\(\w+\))?|op|nc|p|t|tabs|wp|m|os|f|feat|feats\(\w+\)|got|tool|chosen|events|opSetup|probe|source|obj|s)'
        start = macro_text().index('Private Function CamConnect')
        end = macro_text().index("' ---------------------------------------------------------------- save")
        code = '\n'.join(lint.code_only(l) for l in macro_text()[start:end].splitlines())
        for used in sorted(set(re.findall(r'\b' + objects + r'\.(\w+)', code))):
            with self.subTest(member=used):
                self.assertTrue(used in members or used in solidworks_and_windows, used)

    def test_cam_members_exist_in_the_type_library_listing(self):
        listing = os.environ.get('CAM_API_LISTING', '')
        if not listing or not Path(listing).is_file():
            self.skipTest('set CAM_API_LISTING to the SolidWorksCAM-API.txt listing to run this check')
        interfaces, current = {}, None
        for line in Path(listing).read_text(encoding='utf-8', errors='replace').splitlines():
            m = re.match(r'dispinterface (\w+) ', line)
            if m:
                current = interfaces.setdefault(m.group(1), set())
                continue
            if not line.startswith('  '):
                current = None
                continue
            m = re.match(r'\s+(?:method|get|let|set) (\w+)\(', line)
            if m and current is not None:
                current.add(m.group(1))
        for member in sorted(cam_members_named()):
            interface, name = member.split('.')
            with self.subTest(member=member):
                self.assertIn(name, interfaces.get(interface, set()))
        self.assertIn('CCAC6208-0E19-6455-2022-2026CEB541FA', Path(listing).read_text(encoding='utf-8', errors='replace'))

    def test_callbyname_is_used_only_for_the_solidworks_application(self):
        # Every CAM member is called directly; the one CallByName is SolidWorks' Application.SldWorks, read late-bound
        # so the module also compiles outside SolidWorks.
        calls = [l.strip() for l in macro_text().splitlines() if 'CallByName' in lint.code_only(l)]
        self.assertEqual(calls, ['Set app = CallByName(Application, "SldWorks", VbGet)'])

    def test_the_cam_add_in_is_checked_before_anything_is_built(self):
        src = macro_text()
        main = src[src.index('Public Sub main()'):src.index('End Sub', src.index('Public Sub main()'))]
        self.assertLess(main.index('camNote = CamConnect()'), main.index('fs.CreateFolder folder'))
        self.assertIn('If Left$(camNote, 4) = "STOP" Then', main)
        self.assertIn('Tools > Add-Ins, tick SOLIDWORKS CAM', src)
        for route in ('app.GetAddInObject(CAM_ADDIN_CLSID)', 'cwAddin.GetCWApp()', 'GetObject("new:" & CAM_APP_CLSID)',
                      'CreateObject(CAM_APP_PROGID)', 'app.LoadAddIn(dll)'):
            self.assertIn(route, src)
        self.assertIn('"{CCAC6208-0E19-6455-2022-2026CEB541FA}"', src)
        self.assertIn('"{6015E885-0B0D-11D6-2012-2018CE99E55F}"', src)

    def test_cam_dialogs_are_silenced_and_put_back(self):
        src = macro_text()
        self.assertIn('cwApp.SilentMode = True', src)
        self.assertIn('If silentSet Then cwApp.SilentMode = silentOld', src)
        self.assertIn('events.SetResponse MSG_IDOK', src)
        cleanup = src[src.index('Cleanup:'):src.index('End Sub', src.index('Cleanup:'))]
        self.assertIn('CamQuiet False', cleanup)

    def test_there_is_no_by_hand_path_any_more(self):
        self.assertFalse((DRAFT / 'BY-HAND.md').exists())
        for name in ('FixtureBuilder-CAM.bas', 'SPEC.md', 'API-COVERAGE.md', 'RUN-ME-FIRST.txt'):
            text = (DRAFT / name).read_text(encoding='utf-8')
            for word in ('BY-HAND', 'by_hand', 'cam-members', 'partly', 'CamTry'):
                with self.subTest(file=name, word=word):
                    self.assertNotIn(word, text)
        self.assertNotIn('MsgBox("Is the SOLIDWORKS CAM', macro_text())

    def test_every_cam_step_records_its_members_and_a_failure_names_the_step(self):
        src = macro_text()
        self.assertIn('failedStep = curStep & " (" & curWhat & ")"', src)
        self.assertIn('""members"":" & Quote(curMembers)', src)
        self.assertIn('message = "CAM step " & failedStep & " failed (the part and STEP were still saved)"', src)
        # every step procedure that begins a step either fails it in its handler or is an optional step
        for match in re.finditer(r'Private Sub (Cam\w+)\(.*?\n(.*?)\nEnd Sub', src, re.S):
            body = match.group(2)
            if 'StepBegin(' in body:
                with self.subTest(step=match.group(1)):
                    # StepFail / StepSoftFail take Err.Number too, so the line carries the HRESULT (round 8).
                    self.assertTrue('StepFail Err.Number, Err.Description' in body or 'StepSoftFail Err.Number, Err.Description' in body
                                    or 'StepOptionalFail' in body or match.group(1) == 'CamReadback', match.group(1))

    def test_the_version_constant_and_the_finish_message(self):
        src = macro_text()
        self.assertIn('Private Const BUILDER_VERSION As String = "2026.12.02.21-cam-draft"', src)
        self.assertIn('Succeeded. Attach this file in the DM:', src)
        self.assertIn('FixtureBuilder-CAM.log', src)
        self.assertIn('results.json', src)

    def test_coverage_names_every_cam_step_the_macro_runs(self):
        coverage = (DRAFT / 'API-COVERAGE.md').read_text(encoding='utf-8')
        steps = sorted(set(re.findall(r'StepBegin\((?:IIf\([^,]+, )?"(C\d\d)"', macro_text())) | {'C01', 'C15', 'C16'})
        self.assertGreaterEqual(len(steps), 15)
        for step in steps:
            self.assertIn('| %s |' % step, coverage)

    def test_the_posted_program_is_written_in_the_output_folder(self):
        self.assertIn('path = runFolder & "\\" & OutName(id) & "__" & LCase$(PostName(id)) & ".nc"', macro_text())


def proc(src, name):
    """The text of one Sub or Function of the macro."""
    start = re.search(r'Private (?:Sub|Function) %s\(' % name, src).start()
    end = re.search(r'\nEnd (?:Sub|Function)\n', src[start:]).end()
    return src[start:start + end]


def listing_interfaces(listing):
    """{interface: ({member: dispid}, iid)} from the CamApiProbe listing."""
    interfaces, current = {}, None
    for line in Path(listing).read_text(encoding='utf-8', errors='replace').splitlines():
        m = re.match(r'dispinterface (\w+) (\{[^}]+\})', line)
        if m:
            current = interfaces.setdefault(m.group(1), ({}, m.group(2)))[0]
            continue
        if not line.startswith('  '):
            current = None
            continue
        m = re.match(r'\s+(?:method|get|let|set) (\w+)\(.*\[id (-?\d+)\]', line)
        if m and current is not None:
            current.setdefault(m.group(1), int(m.group(2)))
    return interfaces


class CamPreflightTests(unittest.TestCase):
    """Round 8 (owner: fewer iteration rounds): a self-test before recipe 1 reaches every CAM interface and member the
    recipes use and logs ok / missing / error + HRESULT per line, and every failure names Interface.Member and HRESULT."""

    def test_the_preflight_runs_once_after_the_template_and_before_recipe_1(self):
        main = proc(macro_text().replace('Public Sub main()', 'Private Sub main('), 'main')
        self.assertLess(main.index('foundTemplate = PartTemplate()'), main.index('    PreflightCam\n'))
        self.assertLess(main.index('    PreflightCam\n'), main.index('RunRecipe CStr(ids(i))'))
        self.assertEqual(macro_text().count('    PreflightCam\n'), 1)

    def test_the_preflight_writes_a_block_and_never_stops_the_run(self):
        body = proc(macro_text(), 'PreflightCam')
        self.assertIn('BuildPart "M01a"', body)
        self.assertIn('AppendLog "preflight", "begin"', body)
        self.assertIn('AppendLog "preflight", "end"', body)
        self.assertIn('On Error GoTo Broke', body)
        self.assertIn('Resume Finish', body)
        self.assertNotIn('Err.Raise', body)
        self.assertNotIn('SaveAs', body)
        finish = body[body.index('Finish:'):body.index('Broke:')]
        self.assertIn('CloseRecipeDoc', finish)
        self.assertIn('ReleaseCam', finish)
        # one line per interface (QueryInterface) and per member (GetIDsOfNames, compared with the listing's DISPID)
        po = proc(macro_text(), 'PfObject')
        for text in ('QView(obj, CStr(iface), hr)', 'PfLine CStr(iface), "missing"', 'PfLine CStr(iface), "ok"',
                     'DispIdOf(view, nm, got)', 'PfLine CStr(iface) & "." & nm, "ok"', 'the listing says',
                     'PfLine CStr(iface) & "." & nm, "missing", "GetIDsOfNames HRESULT 0x"'):
            self.assertIn(text, po)
        self.assertIn('AppendLog "preflight", subject', proc(macro_text(), 'PfLine'))
        # GetIDsOfNames is vtable slot 5 and only looks the name up
        self.assertIn('DispCallFunc(ObjPtr(obj), 5 * PTR_SIZE, 4, vbLong, 5,', proc(macro_text(), 'DispIdOf'))

    def test_the_preflight_reaches_every_interface_the_recipes_call(self):
        src = macro_text()
        body = proc(src, 'PreflightCam') + proc(src, 'PfOperation')
        recipes = src[:src.index("' ---------------------------------------------------------------- preflight")]
        used = set(re.findall(r'\b(ICW\w+)\.\w+', recipes))
        for iface in sorted(used):
            with self.subTest(iface=iface):
                self.assertRegex(body, r'"[^"]*\b%s\b[^"]*"' % iface)

    def test_the_preflight_member_table_lists_every_member_the_recipes_call(self):
        src = macro_text()
        recipes = src[:src.index("' ---------------------------------------------------------------- preflight")]
        table = dict(re.findall(r'Case "(\w+)": PfMembers = "([^"]*)"', proc(src, 'PfMembers')))
        listing = os.environ.get('CAM_API_LISTING', '')
        known = listing_interfaces(listing) if listing and Path(listing).is_file() else None
        for iface, member in sorted(set(re.findall(r'\b(ICW\w+)\.(\w+)', recipes))):
            with self.subTest(member=iface + '.' + member):
                pairs = dict(p.split('=') for p in table.get(iface, '').split(',') if p)
                self.assertIn(member, pairs)
                if known is not None:
                    self.assertEqual(int(pairs[member]), known[iface][0][member])

    def test_the_interface_ids_match_the_listing(self):
        listing = os.environ.get('CAM_API_LISTING', '')
        if not listing or not Path(listing).is_file():
            self.skipTest('set CAM_API_LISTING to the SolidWorksCAM-API.txt listing to run this check')
        known = listing_interfaces(listing)
        pairs = re.findall(r'Case "(\w+)": CamIid = "(\{[^}]+\})"', proc(macro_text(), 'CamIid'))
        self.assertGreaterEqual(len(pairs), 30)
        for iface, iid in pairs:
            with self.subTest(iface=iface):
                self.assertEqual(iid.upper(), known[iface][1].upper())


class CamFailureLineTests(unittest.TestCase):
    """Every failure line names the step, the Interface.Member called and the HRESULT in hex, with the description."""

    def test_err_text_gives_the_hresult_in_hex(self):
        body = proc(macro_text(), 'ErrText')
        self.assertIn('ErrText = "HRESULT 0x" & Right$("00000000" & Hex$(h), 8)', body)
        self.assertIn('If h > 0 And h < 65536 Then h = h Or VBA_HRESULT_BASE', body)
        self.assertIn('Private Const VBA_HRESULT_BASE As Long = -2146828288', macro_text())
        self.assertIn('Private Const CHECK_ERR As Long = -2147220991', macro_text())
        self.assertNotIn('Err.Raise 5,', macro_text())

    def test_a_cam_step_failure_names_the_member_the_hresult_and_a_refused_interface(self):
        src = macro_text()
        fail = proc(src, 'FailText')
        self.assertIn('"at " & IIf(Len(curMember) > 0, curMember,', fail)
        self.assertIn('ErrText(n, description)', fail)
        self.assertIn('"; QueryInterface refused: " & qMisses', fail)
        for name in ('StepFail', 'StepSoftFail'):
            body = proc(src, name)
            with self.subTest(proc=name):
                self.assertIn('why = FailText(n, description)', body)
                self.assertIn('AppendLog currentId, "CAM " & curStep, curWhat & ": failed " & why', body)
        self.assertIn('qMisses = qMisses &', proc(src, 'Q'))
        self.assertIn('qMisses = ""', proc(src, 'StepBegin'))
        self.assertIn('curMember & " refused (" & ErrText(Err.Number, Err.Description)', proc(src, 'Soft'))

    def test_a_recipe_failure_outside_cam_names_the_step_and_the_hresult(self):
        src = macro_text()
        run = proc(src, 'RunRecipe')
        self.assertIn('AppendLog id, stepLabel, "failed: " & ErrText(Err.Number, Err.Description)', run)
        # the SolidWorks build steps name the interface they call
        for label in ('IFeatureManager.FeatureCut4', 'IFeatureManager.FeatureExtrusion3', 'ISketchManager.CreateArc',
                      'IModelDocExtension.SelectByRay', 'IFeatureManager.HoleWizard5', 'IModelDocExtension.SaveAs (.step)'):
            self.assertIn(label + '"', src)
        main = src[src.index('Public Sub main()'):src.index('End Sub', src.index('Public Sub main()'))]
        self.assertLess(main.index('errNo = Err.Number'), main.index('Resume Cleanup'))
        self.assertIn('"fatal: " & ErrText(errNo, errDesc)', main)


class CamIsolationTests(unittest.TestCase):
    """One failing recipe logs and the next one runs; no state leaks into the next recipe."""

    def test_each_recipe_closes_its_part_and_cam_checks_the_active_document(self):
        src = macro_text()
        finished = proc(src, 'RunRecipe').split('Finished:')[1]
        self.assertIn('ReleaseCam', finished)
        self.assertIn('CloseRecipeDoc', finished)
        self.assertIn('app.CloseDoc title', proc(src, 'CloseRecipeDoc'))
        self.assertIn('why = EnsureActive()', proc(src, 'CamDoc'))
        self.assertIn('app.ActivateDoc3 title, False, 1, e', proc(src, 'EnsureActive'))

    def test_quiet_settings_are_put_back_on_every_path(self):
        src = macro_text()
        quiet = proc(src, 'CamQuiet')
        self.assertIn('Q(cwApp, "ICWApp5").UseDocumentUnit = True', quiet)
        self.assertIn('If unitSet Then Q(cwApp, "ICWApp5").UseDocumentUnit = unitOld', quiet)
        main = src[src.index('Public Sub main()'):src.index('End Sub', src.index('Public Sub main()'))]
        cleanup = main[main.index('Cleanup:'):]
        self.assertLess(cleanup.index('CloseRecipeDoc'), cleanup.index('CamQuiet False'))
        # a stop after the folder exists still zips what was logged
        self.assertIn('If MakeZip(runFolder) Then', cleanup)

    def test_soft_failures_let_the_later_steps_run(self):
        src = macro_text()
        for name in ('CamOrigins', 'CamPost', 'CamOperation', 'CamFeeds', 'CamDetail'):
            with self.subTest(step=name):
                self.assertIn('StepSoftFail Err.Number, Err.Description', proc(src, name))
        run = proc(src, 'RunRecipe')
        self.assertIn('softFailed = ""', run)
        self.assertIn('ElseIf Len(softFailed) > 0 Then', run)

    def test_every_cam_call_goes_through_q_except_the_ones_field_runs_proved(self):
        # Field run 4: late binding sees only the default interface. Proven on the default interface: the add-in and
        # application calls of C01 and the event generator; collections are their own default interface.
        src = macro_text()
        start = src.index('Private Function CamConnect')
        end = src.index("' ---------------------------------------------------------------- save")
        proven = {'cwAddin.GetCWApp', 'cwApp.GetVersion', 'cwApp.GetServicePack', 'cwApp.SilentMode',
                  'cwApp.SuppressProgressMessages', 'cwApp.IGetEventNotifier', 'events.SetResponse',
                  'source.Count', 'source.Item'}
        cam = r'(?<![\w")])((?:cw\w*(?:\(\w+\))?|op|nc|p|t|tabs|wp|m|os|got|tool|chosen|events|opSetup|probe|source|obj|su|perim|pocket|hole|view|planned|faceF)\.\w+)'
        for line in src[start:end].splitlines():
            for used in re.findall(cam, lint.code_only(line)):
                with self.subTest(call=used):
                    self.assertIn(used, proven)


class CamUnitTests(unittest.TestCase):
    """SolidWorks lengths are metres; CAM lengths are the CAM document's unit, measured in C04 and applied with Cu."""

    def test_lengths_given_to_cam_go_through_cu_and_numbers_are_parsed_locale_free(self):
        src = macro_text()
        for name in ('ConfigureTool', 'CamFeeds', 'CamDetail', 'CamStock'):
            with self.subTest(proc=name):
                body = proc(src, name)
                self.assertNotIn('CDbl(f(', body)
                self.assertIn('Cu(', body)
        self.assertIn('Q(t, "ICWTool").CutDiameter = Cu(6)', src)
        self.assertIn('Q(nc, "ICWNCParam4").XYFeed = Cu(feed)', src)
        self.assertIn('gotFeed = Q(nc, "ICWNCParam4").XYFeed', src)
        stock = proc(src, 'CamStock')
        self.assertIn('bboxScale = found', stock)  # field run 2026-12-01: inputs in mm, the box read-back scaled
        self.assertIn('camScale = 1', stock)
        self.assertIn('""cam_units_per_mm"":', proc(src, 'CamReadback'))

    def test_directions_are_typed_double_arrays(self):
        src = macro_text()
        self.assertNotRegex(src, r'InsertMillSetup2?\(Array\(')
        self.assertIn('Vec3 = d', proc(src, 'Vec3'))


PROBE = DRAFT / 'CamApiProbe.bas'
# Names the shared lint does not know: Windows API Declares, VBA pointer built-ins, #If constants and hex literals (&H10 reads as H10).
PROBE_KNOWN = set('''CLngPtr CopyMemory Debug DispCallFunc H10 H40 HFFFF LoadTypeLibEx ObjPtr RegCloseKey RegEnumKeyExW
    RegOpenKeyExW RegQueryValueExW StrPtr VarPtr VariantCopy Win64 vbLong vbNullChar'''.split())


class CamProbeTests(unittest.TestCase):
    """The CAM API probe runs inside SolidWorks as a macro: no PowerShell, no terminal, no admin rights."""

    def test_option_explicit_and_every_name_is_declared(self):
        src = PROBE.read_text(encoding='utf-8')
        self.assertEqual(src.splitlines()[0], 'Attribute VB_Name = "CamApiProbe"')
        self.assertIn('\nOption Explicit\n', src)
        self.assertEqual(lint.undeclared(src), [])
        saved = set(lint.VBA_BUILTINS)
        lint.VBA_BUILTINS |= EXTRA_BUILTINS
        try:
            self.assertEqual(sorted(set(lint.undeclared_reads(src)) - PROBE_KNOWN), [])
        finally:
            lint.VBA_BUILTINS.clear()
            lint.VBA_BUILTINS.update(saved)
        self.assertEqual(lint.bare_references(src), [])

    def test_no_line_over_1023_characters(self):
        for number, line in enumerate(PROBE.read_text(encoding='utf-8').splitlines(), 1):
            self.assertLessEqual(len(line), 1023, 'line %d' % number)

    def test_writes_only_the_listing_in_the_neutral_folder(self):
        src = PROBE.read_text(encoding='utf-8')
        # The Desktop as Windows resolves it; Public Documents\FixtureBuilder only when the Desktop cannot be written.
        self.assertIn('SpecialFolders("Desktop")', src)
        self.assertIn('desk & "\\SolidWorksCAM-API.txt"', src)
        self.assertIn('folder & "\\SolidWorksCAM-API.txt"', src)
        self.assertIn('Environ$("PUBLIC")', src)
        self.assertIn('& "\\Documents\\FixtureBuilder"', src)
        self.assertEqual(src.count('CreateTextFile('), 2)
        self.assertIn('explorer.exe /select,', src)
        self.assertIn('Attach this file in the DM', src)
        code = '\n'.join(l.split("'")[0] for l in src.splitlines())
        self.assertNotRegex(code, r'\bOpen .* For (Output|Append|Binary)\b')
        for forbidden in ('DeleteFile', 'RegSetValue', 'RegCreateKey', 'RegDeleteKey', 'SaveAs'):
            self.assertNotIn(forbidden, code)

    def test_strips_user_and_computer_names_before_writing(self):
        src = PROBE.read_text(encoding='utf-8')
        for name in ('USERPROFILE', 'USERNAME', 'COMPUTERNAME'):
            self.assertIn('Environ$("%s")' % name, src)
        self.assertIn('ts.WriteLine Scrub(CStr(s))', src)

    def test_both_macros_run_no_other_program(self):
        for path in (PROBE, MACRO):
            src = path.read_text(encoding='utf-8').lower()
            code = '\n'.join(l.split("'")[0] for l in src.splitlines())
            for forbidden in ('powershell', 'cmd.exe', 'cmd /c', 'wscript.shell").run "power', 'shell(', 'compress-archive'):
                with self.subTest(path=path.name, forbidden=forbidden):
                    self.assertNotIn(forbidden, code)


class CamBudgetTests(unittest.TestCase):
    """Owner: the whole CAM set runs at once; a recipe over 2 minutes is stopped, logged and skipped."""

    def test_the_clock_is_checked_before_every_cam_step(self):
        src = macro_text()
        self.assertIn('Private Const RECIPE_BUDGET_S As Double = 120', src)
        begin = src[src.index('Private Function StepBegin('):]
        begin = begin[:begin.index('End Function')]
        self.assertIn('If RecipeSeconds() > RECIPE_BUDGET_S Then', begin)
        self.assertIn('AppendLog currentId, "time budget"', begin)
        self.assertIn('RecipeSeconds = RecipeSeconds + 86400', src)
        self.assertIn('recipeStart = started', src)
        self.assertIn('"Stopped after 2 minutes and skipped: "', src)

    def test_no_parts_prompt_in_the_cam_builder(self):
        self.assertNotIn('InputBox', macro_text())


class NameClashTests(unittest.TestCase):
    """Field run 2026-12-01: a local variable errText shadowed the function ErrText (VBA ignores case), so ErrText(...)
    was read as indexing a String: "Compile error: Expected array". No local, module variable or parameter may share a
    name with a procedure that the same procedure calls with parentheses."""

    def test_no_variable_shadows_a_procedure_it_calls(self):
        lines = [re.sub(r'"[^"]*"', '""', l).split("'")[0] for l in macro_text().splitlines()]
        procs = set()
        for l in lines:
            m = re.match(r'\s*(?:Private |Public )?(?:Function|Sub) (\w+)\(', l)
            if m:
                procs.add(m.group(1).lower())
        body, names, problems = [], set(), []
        for l in lines + ['Private Sub __end__()']:
            m = re.match(r'\s*(?:Private |Public )?(?:Function|Sub) (\w+)\((.*)\)', l)
            if m:
                for n in names:
                    if any(re.search(r'(?<![.\w])' + n + r'\s*\(', b, re.I) for b in body):
                        problems.append(n)
                body, names = [], set()
                for part in m.group(2).split(','):
                    w = [x for x in re.findall(r'\w+', part) if x not in ('ByVal', 'ByRef', 'Optional', 'ParamArray')]
                    if w and w[0].lower() in procs:
                        names.add(w[0])
                continue
            d = re.match(r'\s*(?:Dim|Static) (.*)', l)
            if d:
                for part in d.group(1).split(','):
                    n = re.match(r'\s*(\w+)\s*(\()?', part)
                    if n and n.group(1).lower() in procs and not n.group(2):
                        names.add(n.group(1))
                continue
            body.append(l)
        self.assertEqual(problems, [])


class CrashGuardTests(unittest.TestCase):
    def test_the_marker_file_is_the_same_where_it_is_written_and_read(self):
        # Field run 2026-12-01: a rename turned the read side into cam-crash-path.txt, so a crash was never picked up.
        src = macro_text()
        names = set(re.findall(r'(cam-crash-[a-z]+\.txt)"', src))
        self.assertEqual(names, {'cam-crash-marker.txt', 'cam-crash-skips.txt'})


class JsonNumberTests(unittest.TestCase):
    def test_num_drops_the_trailing_dot_vba_format_leaves(self):
        # Field run 2026-12-01: "origin":[0.,0.,16.] made results.json invalid.
        body = macro_text()
        num = body[body.index('Private Function Num('):]
        num = num[:num.index('End Function')]
        self.assertIn('If Right$(s, 1) = "." Then s = Left$(s, Len(s) - 1)', num)



class ControlledPairTests(unittest.TestCase):
    def test_each_variant_changes_exactly_one_field(self):
        import json
        data = json.loads((DRAFT / 'controlled-pairs.json').read_text())
        recipes = data['recipes']
        src = macro_text()
        self.assertEqual(len(recipes), 18)
        for name, values in recipes.items():
            self.assertEqual(len(values), len(data['fields']), name)
            self.assertIn('Case "' + name + '": PairValues = Split("' + ';'.join(values) + '"', src)
            self.assertIn(name, proc(src, 'RecipeList'))
            if not name.endswith('-base'):
                base = recipes[name.split('-')[0] + '-base']
                self.assertEqual(sum(a != b for a, b in zip(base, values)), 1, name)

    def test_new_calls_are_guarded_and_optional(self):
        body = proc(macro_text(), 'CamPairChanges')
        guarded = body[body.index('If Risky('):body.index('RiskyDone')]
        for member in ('SetMillSetUpOrigin', '.Axis =', '.CutDiameter =', '.NoOfFlutes =', '.StnNo =', '.XYFeed =', '.SetController '):
            self.assertIn(member, guarded)
        self.assertIn('""optional"":true', body)
        self.assertIn('outcome = "not_done"', body)
        self.assertIn('applied_unverified', body)


if __name__ == '__main__':
    unittest.main()
