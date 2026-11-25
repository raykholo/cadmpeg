"""Privacy: no personal path inside the SolidWorks files (builder 2026.11.25.3).

SolidWorks stores the ABSOLUTE path of every file an assembly or a drawing references inside that file. A real D05a.slddrw held
C:\\Users\\<volunteer name>\\Documents\\FixtureBuilder\\FixtureBuilder-SolidWorks-<version>\\D04a.SLDPRT and a real A11a.SLDASM another path
under C:\\Users\\<name>; on one machine the path went through a company OneDrive folder. So the default output root is
Public\\Documents\\FixtureBuilder, and an output folder that carries a personal path is refused before anything is built.
Nothing here ran on a real Windows; the environment values are the mock's (builders.mock.solidworks_com.Environment).
"""
import json
import os
import re
import tempfile
from pathlib import Path
from unittest.mock import patch

from builders.mock import solidworks_com as sw
from builders.tests.test_solidworks_round21_sm2021 import vba_body
from builders.tests.test_solidworks_round4 import Round4Base

PROFILE = 'C:\\Users\\jdoe'
ENV = dict(USERPROFILE=PROFILE, USERNAME='jdoe', PUBLIC='C:\\Users\\Public')

# (folder, a fragment of the reason): every refusal rule, on its own.
REFUSED = [
    ('C:\\Users\\jdoe\\Documents\\FixtureBuilder', 'inside your user profile folder'),
    ('c:\\users\\JDOE\\documents', 'inside your user profile folder'),
    ('C:/Users/jdoe/Documents/FixtureBuilder/', 'inside your user profile folder'),
    ('D:\\work\\JDoe\\fixtures', 'named after your Windows user name'),
    ('C:\\Users\\jdoe\\OneDrive - Acme Tooling\\Documents', 'inside your user profile folder'),
    ('D:\\Acme Tooling OneDrive\\Fixtures', 'a OneDrive folder'),
    ('E:\\OneDrive\\CAD', 'a OneDrive folder'),
    ('C:\\Users\\mary\\Documents\\FixtureBuilder', 'personal folder of a Windows user'),
    ('D:\\Users\\Mary', 'personal folder of a Windows user'),
    ('\\\\server\\Users\\mary\\fixtures', 'personal folder of a Windows user'),
]
NEUTRAL = ['C:\\Users\\Public\\Documents\\FixtureBuilder', 'C:\\FixtureBuilder', 'D:\\Fixtures\\SolidWorks', 'c:\\users\\public',
           'D:\\Shared\\Users\\Public\\Builds', 'C:\\Users']


def plain(text):
    """A VBA body without the builder's generated line numbers and spacing."""
    return [' '.join(re.sub(r'^\s*\d+\s+', '', line).split()) for line in text.splitlines() if line.strip()]


def reason(scope, folder, **env):
    with patch.dict(scope, {'environment_value': sw.Environment(**(env or ENV))}):
        return scope['personal_path_reason'](folder)


class Privacy(Round4Base):
    def environment(self, **values):
        patcher = patch.dict(self.scope, {'environment_value': sw.Environment(**(values or ENV))})
        patcher.start()
        self.addCleanup(patcher.stop)

    def run_in(self, folder, ids=('P01a',), **env):
        self.environment(**env)
        self.scope['DESIGNS'] = [d for d in self.designs if d['id'] in ids]
        app = sw.Application('26.5.0')
        sw.prepare_topology(self.scope, app)
        return app, self.scope['run'](app, folder)

    def test_the_default_root_is_under_public(self):
        self.environment()
        self.assertEqual(self.scope['default_output_root'](), 'C:\\Users\\Public\\Documents\\FixtureBuilder')
        self.environment(PUBLIC='D:\\Shared\\Public\\')
        self.assertEqual(self.scope['default_output_root'](), 'D:\\Shared\\Public\\Documents\\FixtureBuilder')
        self.assertEqual(reason(self.scope, self.scope['default_output_root']()), '')

    def test_an_empty_public_falls_back_to_c_fixturebuilder(self):
        self.environment(USERPROFILE=PROFILE, USERNAME='jdoe', PUBLIC='')
        self.assertEqual(self.scope['default_output_root'](), 'C:\\FixtureBuilder')
        self.environment(USERPROFILE=PROFILE, USERNAME='jdoe')
        self.assertEqual(self.scope['default_output_root'](), 'C:\\FixtureBuilder')

    def test_no_output_given_means_the_default_root_which_passes_the_check(self):
        self.environment()
        with tempfile.TemporaryDirectory(dir=os.environ['TMPDIR']) as folder:
            self.scope['default_output_root'] = lambda: folder     # on Linux a backslash path is not a folder
            self.scope['DESIGNS'] = [d for d in self.designs if d['id'] == 'P01a']
            app = sw.Application('26.5.0')
            sw.prepare_topology(self.scope, app)
            rows = self.scope['run'](app, None)
        self.assertEqual(rows[0]['status'], 'ok', rows[0])

    def test_every_personal_folder_is_refused_with_its_reason_and_nothing_is_built(self):
        for folder, why in REFUSED:
            with self.subTest(folder=folder):
                text = reason(self.scope, folder)
                self.assertIn(why, text)
                self.assertIn('Output folder refused: ' + folder.strip(), text)
                self.assertIn("SolidWorks stores this folder's path inside every assembly and drawing it saves", text)
                self.assertIn('Nothing was built.', text)
                self.assertIn('C:\\Users\\Public\\Documents\\FixtureBuilder', text)

    def test_run_raises_before_it_touches_a_preference_or_makes_a_folder(self):
        for folder, why in REFUSED:
            with self.subTest(folder=folder):
                self.environment()
                app = sw.Application('26.5.0')
                with self.assertRaises(self.scope['PersonalPathError']) as caught:
                    self.scope['run'](app, folder)
                self.assertIn(why, str(caught.exception))
                self.assertEqual(app.calls, [])                    # not one SolidWorks call: no preference changed, no document made
                self.assertFalse(Path(folder).exists())

    def test_a_refused_run_leaves_the_disk_empty(self):
        with tempfile.TemporaryDirectory(dir=os.environ['TMPDIR']) as home:
            mine = os.path.join(home, 'Users', 'jdoe', 'Documents')
            self.environment(USERPROFILE=os.path.join(home, 'Users', 'jdoe'), USERNAME='jdoe', PUBLIC='C:\\Users\\Public')
            with self.assertRaises(self.scope['PersonalPathError']):
                self.scope['run'](sw.Application('26.5.0'), mine)
            self.assertEqual(list(Path(home).iterdir()), [])

    def test_a_neutral_folder_passes_and_the_log_says_so(self):
        for folder in NEUTRAL:
            with self.subTest(folder=folder):
                self.assertEqual(reason(self.scope, folder), '')
        with tempfile.TemporaryDirectory(dir=os.environ['TMPDIR']) as output:
            app, rows = self.run_in(output)
            self.assertEqual(rows[0]['status'], 'ok', rows[0])
            folder = next(p for p in Path(output).iterdir() if p.is_dir())
            first = json.loads((folder / 'FixtureBuilder.log').read_text().splitlines()[0])
        self.assertEqual(first['step'], 'setup')
        self.assertEqual(first['Err.Description'], 'SolidWorks revision 26.5.0; output folder %s; personal-path check: passed' % folder)

    def test_the_registry_output_root_is_honoured_when_neutral_and_refused_when_personal(self):
        # The launcher puts the registry OutputRoot into the builder as its output folder; the twin takes that folder as `output`.
        with tempfile.TemporaryDirectory(dir=os.environ['TMPDIR']) as neutral:
            app, rows = self.run_in(neutral)
            self.assertEqual(rows[0]['status'], 'ok')
            self.assertIn('FixtureBuilder-SolidWorks-' + self.scope['BUILDER_VERSION'], [p.name for p in Path(neutral).iterdir()])
        with tempfile.TemporaryDirectory(dir=os.environ['TMPDIR']) as home:
            personal = os.path.join(home, 'OneDrive - Acme', 'fixtures')
            with self.assertRaises(self.scope['PersonalPathError']):
                self.run_in(personal)
            self.assertFalse(Path(personal).exists())

    def test_a_one_letter_user_name_is_matched_only_as_a_whole_folder_name(self):
        one = dict(USERPROFILE='C:\\Users\\x', USERNAME='x', PUBLIC='C:\\Users\\Public')
        for folder in ('D:\\Fixtures\\Xylophone', 'D:\\exports\\max', 'C:\\Users\\Public\\Documents\\FixtureBuilder', 'D:\\a\\b\\xx', 'X:\\FixtureBuilder'):
            with self.subTest(folder=folder):
                self.assertEqual(reason(self.scope, folder, **one), '')
        self.assertIn('named after your Windows user name', reason(self.scope, 'D:\\work\\X\\fixtures', **one))
        self.assertIn('named after your Windows user name', reason(self.scope, 'D:\\work\\x', **one))

    def test_nothing_is_refused_without_a_profile_or_user_name_but_the_folder_rules_still_apply(self):
        self.assertEqual(reason(self.scope, 'D:\\Fixtures', PUBLIC='C:\\Users\\Public'), '')
        self.assertIn('OneDrive', reason(self.scope, 'D:\\OneDrive\\x', PUBLIC='C:\\Users\\Public'))
        self.assertIn('Windows user', reason(self.scope, 'C:\\Users\\bob\\x', PUBLIC='C:\\Users\\Public'))

    def test_the_twin_reads_the_environment_in_one_place_only(self):
        source = self.artifacts['builders/dist/solidworks/build_solidworks.py']
        self.assertEqual(re.findall(r'os\.environ[^\n]*', source), ["os.environ.get('FIXTURE_UNATTENDED', '').strip() == '1':",
                                                                    "os.environ.get(name, '').strip()"])
        helper = source.split('def environment_value(name):', 1)[1].split('\n\n\n', 1)[0]
        self.assertIn('os.environ.get(name', helper)


class VbaFront(Round4Base):
    def setUp(self):
        super().setUp()
        self.builder = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        self.launcher = (Path(__file__).resolve().parents[1] / 'dist' / 'solidworks' / 'FixtureLauncher.bas').read_text(encoding='utf-8')

    def main(self, text):
        return text.split('Public Sub main()', 1)[1].split('\nEnd Sub', 1)[0]

    def test_the_builder_checks_the_folder_before_a_preference_or_a_folder(self):
        main = self.main(self.builder)
        check = main.index('finalMessage = PersonalPathReason(target)')
        self.assertLess(main.index('If Len(target) = 0 Then target = DefaultOutputRoot()'), check)
        self.assertLess(main.index('target = OUTPUT_FOLDER'), check)
        self.assertIn('If Len(finalMessage) > 0 Then GoTo Cleanup', main)
        for later in ('SetUserPreferenceToggle', 'RunMode', 'CreateFolder', 'EnsureFolder', 'results.json', 'AppendLog'):
            self.assertLess(check, main.index(later), later)
        self.assertNotIn('SpecialFolders', self.builder)
        self.assertNotIn('MyDocuments', self.builder)
        self.assertIn('If Not IsUnattended() Then MsgBox finalMessage', main)             # the refusal is shown in a message box

    def test_the_log_names_the_root_and_the_passed_check_and_never_a_refused_path(self):
        main = self.main(self.builder)
        self.assertIn('"; output folder " & folder & "; personal-path check: passed"', main)
        self.assertEqual(main.count('personal-path check'), 1)
        refused = main[main.index('finalMessage = PersonalPathReason(target)'):main.index('Set app = Application.SldWorks')]
        self.assertNotIn('AppendLog', refused)

    def test_the_default_root_and_the_helpers_in_the_vba(self):
        body = vba_body(self.builder, 'Function DefaultOutputRoot')
        self.assertIn('EnvText("PUBLIC")', body)
        self.assertIn('"C:\\FixtureBuilder"', body)
        self.assertIn('pub & "\\Documents\\FixtureBuilder"', body)
        self.assertIn('Environ$(variable)', vba_body(self.builder, 'Function EnvText'))
        ensure = vba_body(self.builder, 'Sub EnsureFolder')
        self.assertIn('GetParentFolderName', ensure)
        self.assertIn('EnsureFolder fs, parent', ensure)

    def test_the_vba_rules_in_order(self):
        body = vba_body(self.builder, 'Function PersonalPathReason')
        order = [body.index(x) for x in ('EnvText("USERPROFILE")', 'EnvText("USERNAME")', 'inside your user profile folder',
                                         'named after your Windows user name', 'InStr(parts(i), "onedrive")',
                                         'parts(i) = "users" And Len(parts(i + 1)) > 0 And parts(i + 1) <> "public"')]
        self.assertEqual(order, sorted(order))
        self.assertIn('LCase$', body)
        self.assertIn('parts(i) = user', body)          # a whole folder name, never InStr: a one-letter user name has no false hit
        self.assertNotIn('InStr(parts(i), user)', body)
        self.assertNotIn('ReDim', body)

    def test_the_builder_and_the_launcher_carry_the_same_check(self):
        for name in ('Function EnvText', 'Function DefaultOutputRoot', 'Function PersonalPathRefusal', 'Function PersonalPathReason'):
            self.assertEqual(plain(vba_body(self.builder, name)), plain(vba_body(self.launcher, name)), name)

    def test_the_launcher_refuses_a_saved_output_root_and_settings_refuses_an_answer(self):
        main = self.main(self.launcher)
        saved = main.index('savedRoot = Trim$(GetSetting(SETTINGS_APP, SETTINGS_SECTION, "OutputRoot", ""))')
        self.assertLess(saved, main.index('FetchBuilder()'))
        self.assertLess(main.index('refusal = PersonalPathReason(savedRoot)'), main.index('FetchBuilder()'))
        self.assertLess(main.index('refusal = PersonalPathReason(savedRoot)'), main.index('PatchOutputRoot(basPath)'))
        self.assertNotIn('InputBox', main)
        self.assertNotIn('MsgBox(', main)
        settings = self.launcher.split('Public Sub settings()', 1)[1].split('\nEnd Sub', 1)[0]
        self.assertIn('refusal = PersonalPathReason(answer)', settings)
        self.assertLess(settings.index('refusal = PersonalPathReason(answer)'), settings.index('SaveSetting SETTINGS_APP, SETTINGS_SECTION, "OutputRoot", answer'))
        self.assertIn('DefaultOutputRoot()', settings)
        self.assertIn('SolidWorks keeps the full path of the files it references inside every assembly and drawing it saves', settings)
        self.assertNotIn('Documents\\FixtureBuilder.', settings)

    def test_the_twin_and_the_vba_say_the_same_thing(self):
        # Rule texts, in order, from the VBA's PersonalPathReason against the twin's; the refusal text composed from the VBA's literals
        # against the twin's output; the default root against the twin's.
        vba = vba_body(self.builder, 'Function PersonalPathReason')
        vba_whys = re.findall(r'why = "([^"]+)"', vba)
        source = self.artifacts['builders/dist/solidworks/build_solidworks.py']
        twin = source.split('def personal_path_reason(path):', 1)[1].split('\n\n\n', 1)[0]
        twin_whys = [w.replace('\\\\', '\\') for w in re.findall(r"why = '([^']+)'", twin)]
        self.assertEqual(vba_whys, twin_whys)
        self.assertEqual(len(vba_whys), 4)
        literals = [l.replace('""', '"') for l in re.findall(r'"((?:[^"]|"")*)"', vba_body(self.builder, 'Function PersonalPathRefusal'))]
        for folder, why in (('D:\\x', 'it is bad'), ('C:\\Users\\a b', 'a folder is bad')):
            composed = literals[0] + folder + '\n' + literals[1] + why + literals[2] + literals[3] + literals[4] + 'C:\\Users\\Public\\Documents\\FixtureBuilder' + literals[5]
            with patch.dict(self.scope, {'environment_value': sw.Environment(**ENV)}):
                self.assertEqual(composed, self.scope['personal_path_refusal'](folder, why))
        # The same inputs through the twin land on the same rule the VBA's order gives.
        cases = {'C:\\Users\\jdoe': 0, 'D:\\jdoe': 1, 'D:\\OneDrive': 2, 'C:\\Users\\bob': 3}
        for folder, index in cases.items():
            self.assertIn(twin_whys[index], reason(self.scope, folder))
