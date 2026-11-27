"""Privacy: no personal path inside the SolidWorks files (builder 2026.11.25.3).

SolidWorks stores the ABSOLUTE path of every file an assembly or a drawing references inside that file. A real D05a.slddrw held
C:\\Users\\<volunteer name>\\Documents\\FixtureBuilder\\FixtureBuilder-SolidWorks-<version>\\D04a.SLDPRT and a real A11a.SLDASM another path
under C:\\Users\\<name>; on one machine the path went through a company OneDrive folder. So the default output root is
Public\\Documents\\FixtureBuilder, and an output folder that carries a personal path is refused before anything is built.
Nothing here ran on a real Windows; the environment values are the mock's (builders.mock.solidworks_com.Environment).
"""
import json
import zipfile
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
    ('D:\\work\\JDoe\\fixtures', 'contains your Windows user name'),
    ('C:\\Users\\jdoe\\OneDrive - Acme Tooling\\Documents', 'inside your user profile folder'),
    ('D:\\Acme Tooling OneDrive\\Fixtures', 'a OneDrive folder'),
    ('E:\\OneDrive\\CAD', 'a OneDrive folder'),
    ('C:\\Users\\mary\\Documents\\FixtureBuilder', 'personal folder of a Windows user'),
    ('D:\\Users\\Mary', 'personal folder of a Windows user'),
    ('\\\\server\\Users\\mary\\fixtures', 'network share'),
]
NEUTRAL = ['C:\\Users\\Public\\Documents\\FixtureBuilder', 'C:\\FixtureBuilder', 'D:\\Fixtures\\SolidWorks', 'c:\\users\\public',
           'D:\\Shared\\Users\\Public\\Builds', 'C:\\Users']


def plain(text):
    """A VBA body without the builder's generated line numbers and spacing."""
    lines = [' '.join(re.sub(r'^\s*\d+\s+', '', line).split()) for line in text.splitlines() if line.strip()]
    return [line for line in lines if not line.startswith('stepLabel = ')]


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
                self.assertIn('The output folder was refused because', text)
                self.assertNotIn(folder.strip(), text)                  # the message never repeats the folder: a screenshot shows no name
                self.assertIn('SolidWorks stores this path inside every assembly and drawing it saves', text)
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
        self.assertIn('contains your Windows user name', reason(self.scope, 'D:\\work\\X\\fixtures', **one))
        self.assertIn('contains your Windows user name', reason(self.scope, 'D:\\work\\x', **one))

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
        self.assertNotIn('SpecialFolders("MyDocuments"), "FixtureBuilder")', self.builder)       # the old default root
        self.assertIn('If Not IsUnattended() Then MsgBox PrivacyScrub(finalMessage)', main)             # the refusal is shown in a message box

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
        self.assertIn('ExpandEnvironmentStrings("%" & variable & "%")', vba_body(self.builder, 'Function EnvText'))
        ensure = vba_body(self.builder, 'Sub EnsureFolder')
        self.assertIn('GetParentFolderName', ensure)
        self.assertIn('EnsureFolder fs, parent', ensure)

    def test_the_vba_rules_in_order(self):
        body = vba_body(self.builder, 'Function PersonalWhy')
        order = [body.index(x) for x in ('EnvText("USERPROFILE")', 'EnvText("USERNAME")', 'inside your user profile folder',
                                         'contains your Windows user name', 'InStr(parts(i), "onedrive")',
                                         'parts(i) = "users" And Len(parts(i + 1)) > 0 And parts(i + 1) <> "public"')]
        self.assertEqual(order, sorted(order))
        self.assertIn('LCase$', body)
        self.assertIn('SegmentMatches(CStr(parts(i)), names(k))', body)
        segment = vba_body(self.builder, 'Function SegmentMatches')       # a whole folder name always; inside a name only for a word-matched name
        self.assertIn('hit = (part = needle)', segment)
        self.assertIn('If NameInsideComponents(needle) Then hit = WordIn(part, needle)', segment)
        self.assertNotIn('ReDim', body)

    def test_the_builder_and_the_launcher_carry_the_same_check(self):
        for name in ('Function EnvText', 'Function DefaultOutputRoot', 'Function UserNameNotice', 'Function NameInsideComponents', 'Function PersonalPathRefusal',
                     'Function PersonalWhy', 'Function PersonalPathReason', 'Function PersonalTemplateReason', 'Function EscapeRegex', 'Function PrivacyScrub'):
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
        self.assertIn('Scrub(refusal', settings)
        self.assertIn('SolidWorks keeps the full path of the files it references inside every assembly and drawing it saves', settings)
        self.assertNotIn('Documents\\FixtureBuilder.', settings)

    def test_the_twin_and_the_vba_say_the_same_thing(self):
        # Rule texts, in order, from the VBA's PersonalPathReason against the twin's; the refusal text composed from the VBA's literals
        # against the twin's output; the default root against the twin's.
        vba = vba_body(self.builder, 'Function PersonalWhy')
        vba_whys = list(dict.fromkeys(re.findall(r'why = "([^"]+)"', vba)))
        source = self.artifacts['builders/dist/solidworks/build_solidworks.py']
        twin = source.split('def personal_why(path, identity=True):', 1)[1].split('def personal_path_reason(path):', 1)[0]
        twin_whys = [w.replace('\\\\', '\\') for w in re.findall(r"return '([^']+)'", twin)]
        self.assertEqual(vba_whys, twin_whys)
        self.assertEqual(len(vba_whys), 8)       # review 1 adds the drive-letter rule as the eighth, last
        literals = [l.replace('""', '"') for l in re.findall(r'"((?:[^"]|"")*)"', vba_body(self.builder, 'Function PersonalPathRefusal'))]
        for what, why in (('output folder', 'it is bad'), ('thing', 'a folder is bad')):
            composed = literals[0] + what + literals[1] + why + literals[2] + literals[3] + literals[4] + 'C:\\Users\\Public\\Documents\\FixtureBuilder' + literals[5]
            with patch.dict(self.scope, {'environment_value': sw.Environment(**ENV)}):
                self.assertEqual(composed, self.scope['personal_path_refusal'](what, why))
        # The same inputs through the twin land on the same rule the VBA's order gives.
        cases = {'C:\\Users\\jdoe': 0, 'D:\\jdoe': 2, 'D:\\OneDrive': 4, 'C:\\Users\\bob': 6}
        for folder, index in cases.items():
            self.assertIn(twin_whys[index], reason(self.scope, folder))


# ---------------------------------------------------------------------------------------------------------------- addenda
# A: the user name inside a folder name, 8.3 names, any drive. B: the sweep. C: the templates. D: scrubbed messages.
# F/G: SolidWorks stamps the saving user; the notice, the neutral values, the read-back.
RAY = dict(USERPROFILE='C:\\Users\\ray', USERNAME='ray', PUBLIC='C:\\Users\\Public')


class NameRules(Round4Base):
    def test_the_user_name_inside_a_folder_name_is_refused(self):
        rayne = dict(USERPROFILE='C:\\Users\\rayne', USERNAME='rayne', PUBLIC='C:\\Users\\Public')
        for folder in ('D:\\rayne-work', 'E:\\Projects\\rayne_cad', 'D:\\RAYNE', '\tRAYNE'.strip() + '\\x', 'D:\\a.rayne.b'):
            with self.subTest(folder=folder):
                self.assertIn('contains your Windows user name', reason(self.scope, folder, **rayne))
        for folder in ('D:\\Fixtures\\RAYNEMOND\\x', 'D:\\xrayne'):                  # a letter or digit next to it
            with self.subTest(folder=folder):
                self.assertEqual(reason(self.scope, folder, **rayne), '')
        self.assertIn('contains your Windows user name', reason(self.scope, 'D:\\RAY', **RAY))
        # Review decision 3: a name of three characters is a word, so a non-alphanumeric neighbour is enough (it was a whole folder name only).
        self.assertIn('contains your Windows user name', reason(self.scope, 'D:\\ray-work', **RAY))

    def test_a_short_name_and_a_common_word_are_matched_only_as_a_whole_folder_name(self):
        for user in ('jo', 'x', 'admin', 'user', 'owner', 'public', 'default', 'test', 'cad', 'work', 'data', 'home', 'users'):
            env = dict(USERPROFILE='C:\\Users\\' + user, USERNAME=user, PUBLIC='C:\\Users\\Public')
            with self.subTest(user=user):
                self.assertEqual(reason(self.scope, 'D:\\Fixtures\\latest%sing\\a%sb' % (user, user), **env).count('contains your Windows user name'), 0)
                self.assertIn('contains your Windows user name', reason(self.scope, 'D:\\Fixtures\\%s\\a' % user.upper(), **env))

    def test_any_users_folder_on_any_drive_with_short_names_but_public_is_exempt(self):
        for folder in ('C:\\Users\\JOSEPE~1\\Documents', 'D:\\Users\\bob', 'z:\\users\\ray~1\\x'):
            with self.subTest(folder=folder):
                self.assertIn('personal folder of a Windows user', reason(self.scope, folder, PUBLIC='C:\\Users\\Public'))
        for folder in ('C:\\Users\\Public\\Documents', 'D:\\Users\\Public', 'C:\\USERS\\PUBLIC\\x'):
            with self.subTest(folder=folder):
                self.assertEqual(reason(self.scope, folder, **RAY), '')

    def test_the_default_root_is_not_refused_for_a_normal_user_name(self):
        self.assertEqual(reason(self.scope, 'C:\\Users\\Public\\Documents\\FixtureBuilder', **RAY), '')
        self.assertEqual(reason(self.scope, 'C:\\FixtureBuilder', **RAY), '')


class Scrub(Round4Base):
    def scrub(self, text, **env):
        with patch.dict(self.scope, {'environment_value': sw.Environment(**(env or RAY))}):
            return self.scope['scrub_text'](text)

    def test_profile_users_folder_name_and_sentence_ending_paths(self):
        cases = {
            'saved in C:\\Users\\ray\\Documents\\x.sldprt': 'saved in C:\\Users\\<user>\\<path>',         # the whole tail goes
            '"C:\\\\Users\\\\ray\\\\Documents" next': '"C:\\\\Users\\\\<user>\\\\<path>" next',     # the doubled backslashes of a JSON log line
            '"C:/Users/ray/Documents" next': '"C:/Users/<user>/<path>" next',
            '"D:\\Users\\bob\\x" and "E:\\Users\\JOSEPE~1\\y"': '"D:\\Users\\<user>\\<path>" and "E:\\Users\\<user>\\<path>"',
            'the folder is C:\\Users\\mary.': 'the folder is C:\\Users\\<user>.',            # a path ending a sentence keeps its full stop
            'the folder is D:\\work\\ray.': 'the folder is D:\\work\\<user>.',
            'D:\\ray-work\\x': 'D:\\<user>-work\\x',                                 # three characters are a word (review decision 3)
            'C:\\Users\\Public\\Documents\\FixtureBuilder': 'C:\\Users\\Public\\Documents\\FixtureBuilder',
            'C:\\Users\\Public.x\\y': 'C:\\Users\\<user>\\<path>',                   # only Public, Default, All Users and Shared exactly are exempt
            'C:\\Users\\Shared.x\\y': 'C:\\Users\\<user>\\<path>',
            'C:\\Users\\Shared\\y C:\\Users\\Default\\y C:\\Users\\All Users\\y': 'C:\\Users\\Shared\\y C:\\Users\\Default\\y C:\\Users\\All Users\\y',
            'C:\\Users\\bob\\Dropbox (Acme Corp). next': 'C:\\Users\\<user>\\<path>',
            'C:\\Users\\bob\\My Part.x': 'C:\\Users\\<user>\\<path>',
            'a "C:\\Users\\bob\\x y" b <C:\\Users\\bob\\z> c': 'a "C:\\Users\\<user>\\<path>" b <C:\\Users\\<user>\\<path>> c',
            'nothing to hide here': 'nothing to hide here',
        }
        for text, want in cases.items():
            with self.subTest(text=text):
                self.assertEqual(self.scrub(text), want)

    def test_a_short_name_is_scrubbed_only_as_a_whole_folder_name(self):
        env = dict(USERPROFILE='', USERNAME='jo', PUBLIC='')
        self.assertEqual(self.scrub('D:\\jo\\x D:\\jon\\jo. and jolly', **env), 'D:\\<user>\\x D:\\jon\\<user>. and jolly')

    def test_scrubbing_twice_changes_nothing(self):
        once = self.scrub('"C:\\Users\\bob\\x" D:\\ray\\y')
        self.assertEqual(self.scrub(once), once)

    def test_the_top_level_error_is_a_scrubbed_traceback(self):
        try:
            raise PermissionError('cannot create C:\\Users\\ray\\Documents\\FixtureBuilder: access denied')
        except PermissionError as exc:
            with patch.dict(self.scope, {'environment_value': sw.Environment(**RAY)}):
                text = self.scope['scrubbed_traceback'](exc)
        self.assertIn('PermissionError', text)
        self.assertIn('<user>', text)
        self.assertNotIn('ray\\Documents', text)
        self.assertNotIn('C:\\Users\\ray', text)
        source = self.artifacts['builders/dist/solidworks/build_solidworks.py']
        main = source.split("if __name__ == '__main__':", 1)[1]
        self.assertIn('print(scrubbed_traceback(exc), file=sys.stderr)', main)

    def test_log_lines_and_errors_are_scrubbed_as_they_are_written(self):
        with tempfile.TemporaryDirectory(dir=os.environ['TMPDIR']) as folder:
            folder = Path(folder)
            with patch.dict(self.scope, {'environment_value': sw.Environment(**RAY)}):
                self.scope['log_line'](folder, 'x', 'opened C:\\Users\\bob\\a.sldprt')
                self.scope['log_error'](folder, RuntimeError('failed in C:\\Users\\ray\\Documents'))
            text = (folder / 'FixtureBuilder.log').read_text()
        self.assertNotIn('bob', text)
        self.assertNotIn('ray\\\\Documents', text)
        self.assertIn('<user>', text)


class Sweep(Round4Base):
    def setUp(self):
        super().setUp()
        patcher = patch.dict(self.scope, {'environment_value': sw.Environment(**RAY)})
        patcher.start()
        self.addCleanup(patcher.stop)
        self.dir = tempfile.TemporaryDirectory(dir=os.environ['TMPDIR'])
        self.addCleanup(self.dir.cleanup)
        self.folder = Path(self.dir.name)

    def write(self, name, text='saved in C:\\Users\\bob\\Documents and D:\\work\\ray.'):
        (self.folder / name).write_text(text)
        return self.folder / name

    def test_every_file_is_swept_listed_or_not_and_lock_files_go(self):
        self.write('results.json', '{"error": "C:\\\\Users\\\\bob\\\\x"}')
        self.write('notes.txt')                      # nobody lists this one
        self.write('table.csv')
        self.write('FixtureBuilder.log')
        self.write('P01a.SLDPRT', 'C:\\Users\\bob\\ binary stays')
        self.write('~$P01a.SLDPRT', 'lock')
        self.write('half.tmp', 'partial')
        sub = self.folder / 'sub'
        sub.mkdir()
        (sub / 'deep.txt').write_text('C:\\Users\\bob\\x')
        notes = self.scope['privacy_sweep'](self.folder)
        self.assertEqual(notes, [])
        for name in ('results.json', 'notes.txt', 'table.csv', 'FixtureBuilder.log', 'sub/deep.txt'):
            with self.subTest(name=name):
                text = (self.folder / name).read_text()
                self.assertNotIn('bob', text)
                self.assertNotIn('ray.', text.replace('<user>.', ''))
                self.assertIn('<user>', text)
        self.assertEqual(sorted(p.name for p in self.folder.iterdir()), ['FixtureBuilder.log', 'P01a.SLDPRT', 'notes.txt', 'results.json', 'sub', 'table.csv'])
        self.assertIn('C:\\Users\\bob', (self.folder / 'P01a.SLDPRT').read_text())      # a binary cannot be cleaned: the output root prevents it

    def test_a_file_that_cannot_be_read_is_truncated_and_the_list_still_finishes(self):
        locked = self.write('locked.log')
        later = self.write('zz-later.txt')
        original = self.scope['sweep_read']
        def read(path):
            if Path(path).name == 'locked.log':
                raise PermissionError('locked')
            return original(path)
        with patch.dict(self.scope, {'sweep_read': read}):
            notes = self.scope['privacy_sweep'](self.folder)
        self.assertEqual(notes, ['privacy sweep: locked.log truncated (unreadable)'])
        self.assertEqual(locked.read_bytes(), b'')
        self.assertNotIn('bob', later.read_text())              # the file after the failure was still cleaned

    def test_a_file_that_can_neither_be_read_nor_truncated_is_deleted_and_noted(self):
        self.write('stuck.json')
        later = self.write('zz.txt')
        original = self.scope['sweep_read']
        def read(path):
            if Path(path).name == 'stuck.json':
                raise OSError('no')
            return original(path)
        def truncate(path):
            raise OSError('no')
        with patch.dict(self.scope, {'sweep_read': read, 'sweep_truncate': truncate}):
            notes = self.scope['privacy_sweep'](self.folder)
        self.assertEqual(notes, ['privacy sweep: stuck.json removed (unreadable)'])
        self.assertFalse((self.folder / 'stuck.json').exists())
        self.assertNotIn('bob', later.read_text())

    def test_a_file_that_cannot_be_written_back_is_treated_the_same(self):
        target = self.write('a.log')
        def write(path, text, encoding):
            raise PermissionError('read-only')
        with patch.dict(self.scope, {'sweep_write': write}):
            notes = self.scope['privacy_sweep'](self.folder)
        self.assertEqual(notes, ['privacy sweep: a.log truncated (unreadable)'])
        self.assertEqual(target.read_bytes(), b'')

    def test_nothing_that_fails_stops_the_sweep(self):
        for name in ('a.txt', 'b.txt', 'c.txt'):
            self.write(name)
        def boom(path):
            raise OSError('everything fails')
        with patch.dict(self.scope, {'sweep_read': boom, 'sweep_truncate': boom, 'sweep_delete': boom}):
            notes = self.scope['privacy_sweep'](self.folder)
        self.assertEqual(notes, ['privacy sweep: %s could not be cleaned or removed' % n for n in ('a.txt', 'b.txt', 'c.txt')])

    def test_a_lock_file_that_cannot_be_deleted_is_truncated(self):
        lock = self.write('~$x.SLDASM', 'lock')
        def boom(path):
            raise OSError('in use')
        with patch.dict(self.scope, {'sweep_delete': boom}):
            notes = self.scope['privacy_sweep'](self.folder)
        self.assertEqual(notes, ['privacy sweep: ~$x.SLDASM truncated (could not be removed)'])
        self.assertEqual(lock.read_bytes(), b'')


class WholeRun(Round4Base):
    """The run itself: templates, the notice, the neutral values and the read-back, the sweep before the zip."""
    def start(self, folder, ids=('P01a',), env=None, **flags):
        # jdoe, not ray: the mock's folders live under a temp path of this machine.
        patcher = patch.dict(self.scope, {'environment_value': sw.Environment(**(env or ENV))})
        patcher.start()
        self.addCleanup(patcher.stop)
        self.scope['DESIGNS'] = [d for d in self.designs if d['id'] in ids]
        app = sw.Application('26.5.0')
        for name, value in flags.items():
            setattr(app, name, value)
        sw.prepare_topology(self.scope, app)
        return app

    def log(self, folder):
        run = next(p for p in Path(folder).iterdir() if p.is_dir())
        return [json.loads(line) for line in (run / 'FixtureBuilder.log').read_text().splitlines()], run

    def test_a_template_under_a_personal_path_is_refused_before_anything_is_built(self):
        with tempfile.TemporaryDirectory(dir=os.environ['TMPDIR']) as output:
            app = self.start(output)
            original = self.scope['resolve_template']
            def resolve(app_, kind):
                return 'C:\\Users\\bob\\AppData\\Local\\drawing.drwdot' if kind == 'drawing' else original(app_, kind)
            with patch.dict(self.scope, {'resolve_template': resolve}):
                with self.assertRaises(self.scope['PersonalPathError']) as caught:
                    self.scope['run'](app, output)
            text = str(caught.exception)
            self.assertIn('drawing template', text)
            self.assertIn('Users\\<name> folder', text)
            self.assertNotIn('bob', text)
            self.assertNotIn('AppData', text)                      # the path itself is never repeated
            self.assertEqual(list(Path(output).iterdir()), [])
            self.assertEqual([c for c in app.calls if c[0] == 'NewDocument'], [])

    def test_a_neutral_template_is_logged_as_neutral(self):
        with tempfile.TemporaryDirectory(dir=os.environ['TMPDIR']) as output:
            app = self.start(output)
            self.scope['run'](app, output)
            entries, _ = self.log(output)
        self.assertIn('template path: neutral', [e['Err.Description'] for e in entries if e['step'] == 'setup'])

    def test_the_notice_is_shown_once_per_run_and_its_answer_is_logged(self):
        with tempfile.TemporaryDirectory(dir=os.environ['TMPDIR']) as output:
            app = self.start(output, ids=('P01a', 'P02a', 'P04a'))
            asked = []
            def ask(text):
                asked.append(text)
                return True
            with patch.dict(self.scope, {'ask_ok_cancel': ask}):
                rows = self.scope['run'](app, output)
            entries, _ = self.log(output)
        self.assertEqual(len(rows), 3)
        self.assertEqual(asked, ['SolidWorks writes your Windows user name into each file it saves. These files stay private unless you choose CC0; '
                                 'to avoid this, run SolidWorks under a neutral Windows account.'])
        self.assertIn('user name notice: shown, answer OK', [e['Err.Description'] for e in entries])

    def test_cancel_at_the_notice_builds_nothing(self):
        with tempfile.TemporaryDirectory(dir=os.environ['TMPDIR']) as output:
            app = self.start(output)
            with patch.dict(self.scope, {'ask_ok_cancel': lambda text: False}):
                with self.assertRaises(self.scope['UserCancelled']):
                    self.scope['run'](app, output)
            self.assertEqual(list(Path(output).iterdir()), [])
            self.assertEqual([c for c in app.calls if c[0] in ('NewDocument', 'SaveAs', 'SetUserPreferenceToggle')], [])

    def test_an_unattended_run_shows_no_window_and_says_so(self):
        with tempfile.TemporaryDirectory(dir=os.environ['TMPDIR']) as output:
            app = self.start(output)
            with patch.dict(self.scope, {'unattended': lambda: True}):
                self.scope['run'](app, output)
            entries, _ = self.log(output)
        self.assertIn('user name notice: not shown (unattended run)', [e['Err.Description'] for e in entries])

    def read_back(self, output, **flags):
        app = self.start(output, **flags)
        self.scope['run'](app, output)
        entries, folder = self.log(output)
        return app, [e['Err.Description'] for e in entries], folder

    def test_neutral_values_are_set_before_the_save_and_solidworks_restamps_the_user(self):
        with tempfile.TemporaryDirectory(dir=os.environ['TMPDIR']) as output:
            app, lines, folder = self.read_back(output)
        puts = [c[1:] for c in app.calls if c[0] == 'SummaryInfo']
        self.assertEqual(puts[:4], [(2, 'Fixture Builder'), (3, ''), (4, ''), (5, 'Fixture Builder')])
        self.assertIn('summary info read-back after save: author=Fixture Builder keywords=blank comment=blank savedby=set by SolidWorks (redacted)', lines)
        self.assertIn('SolidWorks stamps the saving user in each file: not removable by the API', lines)
        self.assertFalse(any('mock-windows-user' in line for line in lines))       # a value that is not ours is never logged

    def test_the_read_back_when_solidworks_does_not_restamp_or_refuses_the_write(self):
        with tempfile.TemporaryDirectory(dir=os.environ['TMPDIR']) as output:
            app, lines, folder = self.read_back(output, restamp_saved_by=False)
        self.assertIn('summary info read-back after save: author=Fixture Builder keywords=blank comment=blank savedby=Fixture Builder', lines)
        with tempfile.TemporaryDirectory(dir=os.environ['TMPDIR']) as output:
            app, lines, folder = self.read_back(output, restamp_saved_by=False, saved_by_read_only=True)
        self.assertIn('summary info read-back after save: author=Fixture Builder keywords=blank comment=blank savedby=blank', lines)

    def test_the_sweep_runs_before_the_zip_and_cleans_an_unlisted_leftover(self):
        with tempfile.TemporaryDirectory(dir=os.environ['TMPDIR']) as output:
            app = self.start(output)
            original = self.scope['new_output_folder']
            def with_leftovers(parent):
                folder = original(parent)
                (folder / 'notes.txt').write_text('made in C:\\Users\\bob\\Documents by jdoe')
                (folder / '~$P01a.SLDPRT').write_text('lock')
                return folder
            with patch.dict(self.scope, {'new_output_folder': with_leftovers}):
                self.scope['run'](app, output)
            entries, folder = self.log(output)
            with zipfile.ZipFile(str(folder) + '.zip') as bundle:
                names = bundle.namelist()
                self.assertFalse(any('~$' in n for n in names))
                for name in bundle.namelist():
                    if name.endswith(('.log', '.json', '.txt')):
                        self.assertNotIn('bob', bundle.read(name).decode('utf-8'))
            self.assertEqual((folder / 'notes.txt').read_text(), 'made in C:\\Users\\<user>\\<path>')
            self.assertFalse((folder / '~$P01a.SLDPRT').exists())

    def test_a_truncated_file_is_recorded_in_the_run_summary(self):
        with tempfile.TemporaryDirectory(dir=os.environ['TMPDIR']) as output:
            app = self.start(output)
            original, read = self.scope['new_output_folder'], self.scope['sweep_read']
            def with_leftover(parent):
                folder = original(parent)
                (folder / 'locked.txt').write_text('x')
                return folder
            def fail(path):
                if Path(path).name == 'locked.txt':
                    raise PermissionError('locked')
                return read(path)
            with patch.dict(self.scope, {'new_output_folder': with_leftover, 'sweep_read': fail}):
                self.scope['run'](app, output)
            entries, folder = self.log(output)
        self.assertIn('privacy sweep: locked.txt truncated (unreadable)', [e['Err.Description'] for e in entries])


class VbaAddenda(Round4Base):
    def setUp(self):
        super().setUp()
        self.builder = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        self.launcher = (Path(__file__).resolve().parents[1] / 'dist' / 'solidworks' / 'FixtureLauncher.bas').read_text(encoding='utf-8')
        self.source = self.artifacts['builders/dist/solidworks/build_solidworks.py']

    def main(self, text):
        return text.split('Public Sub main()', 1)[1].split('\nEnd Sub', 1)[0]

    def test_the_notice_text_is_the_same_in_the_builder_the_launcher_and_the_twin(self):
        text = ('SolidWorks writes your Windows user name into each file it saves. These files stay private unless you choose CC0; '
                'to avoid this, run SolidWorks under a neutral Windows account.')
        for macro in (self.builder, self.launcher):
            self.assertIn('"' + text + '"', macro)
        self.assertEqual(self.scope['USER_NAME_NOTICE'], text)
        self.assertIn(text, (Path(__file__).resolve().parents[1] / 'dist' / 'solidworks' / 'README.md').read_text(encoding='utf-8'))

    def test_the_builder_asks_once_before_a_preference_and_cancel_builds_nothing(self):
        main = self.main(self.builder)
        asked = main.index('noticeNote = NoticeStep(launched)')
        self.assertEqual(main.count('NoticeStep('), 1)
        self.assertLess(main.index('finalMessage = TemplateRefusal()'), asked)
        self.assertLess(asked, main.index('SetUserPreferenceToggle'))
        self.assertLess(asked, main.index('EnsureFolder'))
        cancel = main[asked:main.index('For i = 2 To 5')]
        self.assertIn('If Len(noticeNote) = 0 Then', cancel)
        self.assertIn('GoTo Cleanup', cancel)
        step = vba_body(self.builder, 'Function NoticeStep')
        self.assertIn('vbOKCancel', step)
        self.assertIn('= vbOK Then', step)
        self.assertEqual(step.count('MsgBox('), 1)
        self.assertIn('If launched Then', step)                # the launcher already asked: not twice
        self.assertIn('IsUnattended()', step)
        self.assertIn('"user name notice: shown, answer OK"', step)
        self.assertIn('AppendLog folder, "setup", "user name notice", 0, 0, noticeNote', main)
        self.assertNotIn('Do While', step)

    def test_the_launcher_asks_in_its_first_prompt_and_cancel_runs_nothing(self):
        main = self.main(self.launcher)
        self.assertEqual(main.count('ConfirmNotice()'), 1)
        self.assertLess(main.index('If Not ConfirmNotice() Then Exit Sub'), main.index('FetchBuilder()'))
        self.assertLess(main.index('refusal = PersonalPathReason(savedRoot)'), main.index('ConfirmNotice()'))
        body = vba_body(self.launcher, 'Function ConfirmNotice')
        self.assertIn('vbOKCancel', body)
        for text in ('"user name notice: shown, answer OK"', '"user name notice: shown, answer Cancel; nothing was built"', '"NoticeAnswer"'):
            self.assertIn(text, body)
        self.assertIn('"NoticeAnswer", "OK")', vba_body(self.builder, 'Function NoticeStep'))

    def test_every_message_box_goes_through_the_scrub(self):
        main = self.main(self.builder)
        self.assertIn('MsgBox PrivacyScrub(finalMessage)', main)
        self.assertIn('MsgBox PrivacyScrub(finishText)', main)
        statements = re.findall(r'^\s*(?:\d+\s+)?MsgBox [^\n]*', self.launcher, re.M)
        self.assertTrue(statements)
        for line in statements:
            self.assertTrue('Scrub(' in line or 'UserNameNotice()' in line or 'static' in line or line.strip().endswith('_'), line)
        launcher_scrub = vba_body(self.launcher, 'Function Scrub')
        self.assertIn('Scrub = PrivacyScrub(text)', launcher_scrub)
        for name in ('Function CleanError', 'Function ZipErrorHead'):
            self.assertIn('PrivacyScrub(', vba_body(self.builder, name), name)

    def test_the_sweep_comes_before_the_zip_and_has_the_same_notes_as_the_twin(self):
        main = self.main(self.builder)
        self.assertLess(main.index('sweepNotes = PrivacySweep(folder)'), main.index('zipMade = MakeZip(folder)'))
        self.assertLess(main.index('AppendLog folder, "setup", "summary info"'), main.index('PrivacySweep(folder)'))
        sweep = vba_body(self.builder, 'Sub SweepFile')
        for note in (' truncated (could not be removed)', ' could not be removed', ' could not be cleaned or removed'):
            self.assertIn('"' + note + '"', sweep)
        # Review 5: the reason is a variable now ("unreadable", or "too large to check (over 4 MB)" for a file over the cap).
        for note in (' truncated (" & reason & ")"', ' removed (" & reason & ")"', 'reason = "unreadable"'):
            self.assertIn(note, sweep)
        text_part = sweep[sweep.index('For attempt = 1 To 3'):]
        order = [text_part.index(x) for x in ('SweepRead(path)', 'SweepTruncate(fs, path)', 'SweepDelete(fs, path)')]
        self.assertEqual(order, sorted(order))
        self.assertIn('"~$"', sweep)
        for ext in ('|log|', '|json|', '|txt|', '|csv|'):
            self.assertIn(ext, sweep)
        self.assertIn('SweepFolder fs, CStr(entries(i)), notes', vba_body(self.builder, 'Sub SweepFolder'))      # subfolders too
        self.assertIn('For attempt = 1 To 3', sweep)                                                            # retried
        for note in ('truncated (could not be removed)', 'could not be removed', 'truncated (%s)', 'removed (%s)', "reason = TOO_LARGE if reasons else 'unreadable'", 'could not be cleaned or removed'):       # review 5: the reason is a variable
            self.assertIn(note, self.source)

    def test_templates_are_checked_before_anything_is_built(self):
        body = vba_body(self.builder, 'Function TemplateRefusal')
        for kind in ('"part"', '"assembly"', '"drawing"'):
            self.assertIn(kind, body)
        self.assertIn('PersonalTemplateReason(CStr(kind), path)', body)
        self.assertIn('AppendLog folder, "setup", "template path", 0, 0, "template path: neutral"', self.main(self.builder))
        self.assertEqual(plain(vba_body(self.builder, 'Function PersonalTemplateReason')), plain(vba_body(self.launcher, 'Function PersonalTemplateReason')))

    def test_the_vba_sets_the_neutral_values_and_reads_every_field_back_after_the_save(self):
        blank = vba_body(self.builder, 'Sub BlankProperties')
        self.assertIn('doc.SummaryInfo(2) = NEUTRAL_VALUE', blank)
        self.assertIn('doc.SummaryInfo(3) = ""', blank)
        self.assertIn('doc.SummaryInfo(4) = ""', blank)
        self.assertLess(blank.index('On Error Resume Next'), blank.index('doc.SummaryInfo(5) = NEUTRAL_VALUE'))     # saved-by may be refused
        self.assertIn('Private Const NEUTRAL_VALUE As String = "Fixture Builder"', self.builder)
        save = vba_body(self.builder, 'Sub SaveFile')
        self.assertLess(save.index('SaveAs('), save.index('RecordReadback'))
        status = vba_body(self.builder, 'Function SummaryStatus')
        for word in ('"blank"', 'NEUTRAL_VALUE', '"set by SolidWorks (redacted)"'):
            self.assertIn(word, status)
        self.assertNotIn('Print', status)
        text = vba_body(self.builder, 'Function ReadbackText')
        self.assertIn('"summary info read-back after save:"', text)
        self.assertIn('Array("author", "keywords", "comment", "savedby")', text)
        self.assertIn('"SolidWorks stamps the saving user in each file: not removable by the API"', self.main(self.builder))
        self.assertIn("'summary info read-back after save: '", self.source)
        self.assertIn('SolidWorks stamps the saving user in each file: not removable by the API', self.source)

    def test_the_scrub_patterns_are_the_same_in_the_twin_and_the_vba(self):
        scrub = vba_body(self.builder, 'Function PrivacyScrub')
        patterns = [p.replace('""', '"') for p in re.findall(r'regex\.Pattern = "((?:[^"]|"")*)"', scrub)]
        needle = vba_body(self.builder, 'Function ScrubNeedle')
        # Review finding 7: the needle goes in as CaseForms(needle) (as written, lower-cased, upper-cased), not EscapeRegex(needle) alone.
        self.assertIn('"([\\\\/])" & CaseForms(needle) & "(?=[.,;)]*(?:[\\\\/\\s""\'<>|:*?]|$))"', needle)
        self.assertIn('"(^|[^A-Za-z0-9])" & CaseForms(needle) & "(?=[^A-Za-z0-9]|$)"', needle)
        for common in ('admin', 'user', 'users', 'owner', 'public', 'default', 'test', 'cad', 'work', 'data', 'home'):
            self.assertIn('|' + common + '|', vba_body(self.builder, 'Function NameInsideComponents'))
            self.assertIn("'" + common + "'", self.source)
        self.assertIn('Len(user) >= 3', vba_body(self.builder, 'Function NameInsideComponents'))


# ---------------------------------------------------------------------------------------------------------------- addendum I
CYRILLIC = dict(USERPROFILE='C:\\Users\\Иван', USERNAME='Иван', PUBLIC='C:\\Users\\Public')
CJK3 = dict(USERPROFILE='C:\\Users\\张伟明', USERNAME='张伟明', PUBLIC='C:\\Users\\Public')
CJK2 = dict(USERPROFILE='C:\\Users\\李明', USERNAME='李明', PUBLIC='C:\\Users\\Public')


class NonLatin(Round4Base):
    def test_a_cyrillic_or_cjk_user_name_is_refused_in_a_path_segment(self):
        for env, folders in ((CYRILLIC, ('D:\\Иван', 'D:\\ИВАН-work', 'E:\\проекты\\иван_cad')), (CJK3, ('D:\\张伟明', 'D:\\张伟明\\x')),
                             (CJK2, ('D:\\李明', 'D:\\李明'.upper()))):
            for folder in folders:
                with self.subTest(folder=folder):
                    self.assertIn('contains your Windows user name', reason(self.scope, folder, **env))

    def test_a_cjk_name_of_three_characters_is_a_word_and_of_two_a_whole_folder_name_only(self):
        # Review decision 3: three characters are a word (a non-ASCII neighbour is no letter or digit), so the name inside 张伟明的文件 is found.
        self.assertIn('contains your Windows user name', reason(self.scope, 'D:\\张伟明的文件', **CJK3))
        self.assertEqual(reason(self.scope, 'D:\\李明的文件', **CJK2), '')          # fewer than 3 characters: not matched inside a name
        self.assertEqual(reason(self.scope, 'C:\\Users\\Public\\Documents\\FixtureBuilder', **CYRILLIC), '')

    def test_the_scrub_matches_the_name_and_the_profile_as_unicode(self):
        with patch.dict(self.scope, {'environment_value': sw.Environment(**CYRILLIC)}):
            scrub = self.scope['scrub_text']
            self.assertEqual(scrub('открыт "C:\\Users\\Иван\\Документы" и D:\\иван\\x'), 'открыт "C:\\Users\\<user>\\<path>" и D:\\<user>\\x')
            self.assertEqual(scrub('"C:\\\\Users\\\\Иван\\\\x"'), '"C:\\\\Users\\\\<user>\\\\<path>"')
        with patch.dict(self.scope, {'environment_value': sw.Environment(**CJK3)}):
            self.assertEqual(self.scope['scrub_text']('保存于 "C:\\Users\\张伟明\\文档"。'), '保存于 "C:\\Users\\<user>\\<path>"。')
        with patch.dict(self.scope, {'environment_value': sw.Environment(**CJK2)}):
            self.assertEqual(self.scope['scrub_text']('D:\\李明\\x 李明的'), 'D:\\<user>\\x 李明的')       # whole folder name only

    def test_a_log_line_with_a_non_latin_name_is_scrubbed(self):
        with tempfile.TemporaryDirectory(dir=os.environ['TMPDIR']) as folder:
            folder = Path(folder)
            with patch.dict(self.scope, {'environment_value': sw.Environment(**CYRILLIC)}):
                self.scope['log_line'](folder, 'x', 'opened C:\\Users\\Иван\\a.sldprt')
            raw = (folder / 'FixtureBuilder.log').read_text(encoding='utf-8')
        self.assertNotIn('Иван', raw)
        self.assertNotIn('\\u0418', raw)


class SweepEncodings(Round4Base):
    def setUp(self):
        super().setUp()
        for env in (CYRILLIC,):
            patcher = patch.dict(self.scope, {'environment_value': sw.Environment(**env)})
            patcher.start()
            self.addCleanup(patcher.stop)
        self.dir = tempfile.TemporaryDirectory(dir=os.environ['TMPDIR'])
        self.addCleanup(self.dir.cleanup)
        self.folder = Path(self.dir.name)

    def sweep(self, name, data):
        path = self.folder / name
        path.write_bytes(data)
        notes = self.scope['privacy_sweep'](self.folder)
        return path, notes

    TEXT = 'saved in C:\\Users\\Иван\\Документы by Иван'

    def test_utf16_files_are_cleaned_and_written_back_utf16_with_their_mark(self):
        for name, mark, codec in (('a.txt', b'\xff\xfe', 'utf-16-le'), ('b.txt', b'\xfe\xff', 'utf-16-be')):
            with self.subTest(name=name):
                path, notes = self.sweep(name, mark + self.TEXT.encode(codec))
                self.assertEqual(notes, [])
                data = path.read_bytes()
                self.assertEqual(data[:2], mark)
                text = data[2:].decode(codec)
                self.assertEqual(text, 'saved in C:\\Users\\<user>\\<path>')

    def test_utf8_files_with_and_without_a_mark_keep_their_encoding(self):
        path, notes = self.sweep('plain.json', self.TEXT.encode('utf-8'))
        self.assertEqual(path.read_bytes(), 'saved in C:\\Users\\<user>\\<path>'.encode('utf-8'))
        path, notes = self.sweep('marked.csv', b'\xef\xbb\xbf' + self.TEXT.encode('utf-8'))
        self.assertEqual(path.read_bytes(), b'\xef\xbb\xbf' + 'saved in C:\\Users\\<user>\\<path>'.encode('utf-8'))
        self.assertEqual(notes, [])

    def test_an_ansi_file_is_read_in_the_codepage_and_written_back_in_it(self):
        with patch.dict(self.scope, {'environment_value': sw.Environment(USERPROFILE='C:\\Users\\José', USERNAME='José', PUBLIC='')}):
            path, notes = self.sweep('FixtureBuilder.log', 'made in C:\\Users\\José\\Café by José'.encode('cp1252'))
        self.assertEqual(path.read_bytes(), 'made in C:\\Users\\<user>\\<path>'.encode('cp1252'))
        self.assertEqual(notes, [])

    def test_anything_that_cannot_be_read_with_certainty_is_a_hit_never_clean(self):
        cases = {'nul.txt': b'a\x00b C:\\Users\\x', 'undecodable.log': b'\x81\x8d\x8f\x90 C:\\Users\\x\xff\xfe\x81', 'big.json': b'x' * 64}
        for name, data in cases.items():
            self.folder.joinpath(name).write_bytes(data)
        with patch.dict(self.scope, {'SWEEP_CAP': 32}):
            notes = self.scope['privacy_sweep'](self.folder)
        self.assertEqual(sorted(notes), ['privacy sweep: big.json truncated (too large to check (over 4 MB))', 'privacy sweep: nul.txt truncated (unreadable)',
                                         'privacy sweep: undecodable.log truncated (unreadable)'])
        for name in cases:
            self.assertEqual(self.folder.joinpath(name).read_bytes(), b'')


class StepGuard(Round4Base):
    def setUp(self):
        super().setUp()
        self.dir = tempfile.TemporaryDirectory(dir=os.environ['TMPDIR'])
        self.addCleanup(self.dir.cleanup)
        self.folder = Path(self.dir.name)

    def export(self, mode, **flags):
        app = sw.Application('26.5.0')
        app.step_header = mode
        return sw.step_file_bytes(app, self.folder / 'P01a.step')

    def test_a_real_header_is_left_alone(self):
        path = self.folder / 'P01a.step'
        path.write_bytes(self.export('neutral'))
        before = path.read_bytes()
        self.assertFalse(self.scope['step_header_guard'](path))
        self.assertEqual(path.read_bytes(), before)

    def test_a_neutral_author_is_accepted(self):
        path = self.folder / 'P01a.step'
        path.write_bytes(self.export('neutral').replace(b"(''),(''),", b"('Fixture Builder'),('Fixture Builder'),"))
        self.assertFalse(self.scope['step_header_guard'](path))

    def test_a_path_a_name_and_an_organisation_are_rewritten_and_nothing_else_changes(self):
        path = self.folder / 'P01a.step'
        original = self.export('personal')
        path.write_bytes(original)
        self.assertTrue(self.scope['step_header_guard'](path))
        text = path.read_bytes().decode('latin-1')
        self.assertIn("FILE_NAME('P01a.step','2026-11-25T10:00:00',(''),(''),'SwSTEP 2.0','SolidWorks 2023','');", text)
        for leaked in ('jdoe', 'Acme', 'Users', 'Documents'):
            self.assertNotIn(leaked, text)
        before = original.decode('latin-1').replace("FILE_NAME('C:\\Users\\jdoe\\Documents\\P01a.step','2026-11-25T10:00:00',('jdoe'),('Acme Tooling'),", '')
        self.assertEqual(text.replace("FILE_NAME('P01a.step','2026-11-25T10:00:00',(''),(''),", ''), before)
        self.assertFalse(self.scope['step_header_guard'](path))           # and now it passes

    def test_a_forward_slash_path_and_a_comma_inside_a_name_are_handled(self):
        path = self.folder / 'P01a.step'
        path.write_bytes(b"HEADER;\nFILE_NAME('/home/a, b/P01a.step','t',('x, y'),(''),'','','');\nENDSEC;\n")
        self.assertTrue(self.scope['step_header_guard'](path))
        self.assertIn(b"FILE_NAME('P01a.step','t',(''),(''),'','','');", path.read_bytes())

    def test_a_file_without_a_file_name_in_its_first_4_kb_fails(self):
        path = self.folder / 'P01a.step'
        path.write_bytes(self.export('missing'))
        with self.assertRaisesRegex(RuntimeError, 'no FILE_NAME in the first 4 KB'):
            self.scope['step_header_guard'](path)

    def run_one(self, mode, patcher=None):
        patch.dict(self.scope, {'environment_value': sw.Environment(**ENV)}).start()
        self.addCleanup(patch.stopall)
        self.scope['DESIGNS'] = [d for d in self.designs if d['id'] == 'P01a']
        app = sw.Application('26.5.0')
        app.step_header = mode
        sw.prepare_topology(self.scope, app)
        with tempfile.TemporaryDirectory(dir=os.environ['TMPDIR']) as output:
            if patcher:
                with patcher:
                    rows = self.scope['run'](app, output)
            else:
                rows = self.scope['run'](app, output)
            run = next(p for p in Path(output).iterdir() if p.is_dir())
            lines = [json.loads(l)['Err.Description'] for l in (run / 'FixtureBuilder.log').read_text().splitlines()]
            step = (run / 'P01a.step').read_bytes() if (run / 'P01a.step').exists() else None
        return rows[0], lines, step

    def test_the_run_logs_a_rewrite_and_the_file_in_the_zip_is_clean(self):
        row, lines, step = self.run_one('personal')
        self.assertEqual(row['status'], 'ok', row)
        self.assertIn('step header: rewritten', lines)
        self.assertNotIn(b'jdoe', step)

    def test_a_real_header_logs_nothing_and_a_missing_one_fails_the_row(self):
        row, lines, step = self.run_one('neutral')
        self.assertEqual(row['status'], 'ok')
        self.assertNotIn('step header: rewritten', lines)
        row, lines, step = self.run_one('missing')
        self.assertEqual(row['status'], 'failed')
        self.assertIn('no FILE_NAME in the first 4 KB', row['error'])

    def test_a_rewrite_that_cannot_be_written_fails_the_row(self):
        original = Path.write_bytes
        def refuse(path, data):
            if str(path).endswith('.step'):
                raise PermissionError('locked')
            return original(path, data)
        row, lines, step = self.run_one('personal', patch.object(Path, 'write_bytes', refuse))
        self.assertEqual(row['status'], 'failed')
        self.assertIn('locked', row['error'])


class VbaEncodings(Round4Base):
    def setUp(self):
        super().setUp()
        self.builder = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        self.main = self.builder.split('Public Sub main()', 1)[1].split('\nEnd Sub', 1)[0]

    def test_names_are_read_as_unicode_never_through_environ(self):
        body = vba_body(self.builder, 'Function EnvText')
        self.assertIn('ExpandEnvironmentStrings("%" & variable & "%")', body)
        self.assertNotIn('Environ$(variable)', body)
        shared = vba_body(self.builder, 'Function PrivacyScrub') + vba_body(self.builder, 'Function PersonalWhy')
        self.assertNotIn('Environ', shared)
        self.assertNotIn('StrConv', self.builder)
        self.assertNotIn('vbFromUnicode', self.builder)

    def test_the_sweep_reads_utf8_utf16_and_the_ansi_codepage_and_writes_back_the_same(self):
        read = vba_body(self.builder, 'Function SweepRead')
        for needle in ('"unicode"', '"unicodeFFFE"', '"utf-8"', 'bytes(0) = 255 And bytes(1) = 254', 'bytes(0) = 254 And bytes(1) = 255',
                       'bytes(0) = 239 And bytes(1) = 187 And bytes(2) = 191', 'SweepReencodes(text, bytes)', 'Open path For Binary Access Read',
                       'size > 4194304', 'NUL bytes without a UTF-16 byte-order mark', 'sweepEncoding = "ansi"'):
            self.assertIn(needle, read)
        write = vba_body(self.builder, 'Sub SweepWrite')
        for needle in ('"unicode"', '"unicodeFFFE"', 'WriteUtf8 path, text', 'Open path For Binary Access Write'):
            self.assertIn(needle, write)
        self.assertIn('SweepWrite path, cleaned', vba_body(self.builder, 'Sub SweepFile'))
        self.assertNotIn('WriteUtf8 path, cleaned', vba_body(self.builder, 'Sub SweepFile'))
        # An error from the read (a cap, a decode problem) leaves done False: the file is truncated, then deleted, never passed as clean.
        file_body = vba_body(self.builder, 'Sub SweepFile')
        self.assertIn('done = (Err.Number = 0)', file_body)
        for encoding in ('utf-16-le-bom', 'utf-16-be-bom', 'utf-8-bom', 'ansi'):
            self.assertIn(encoding, read)

    def test_the_vba_step_guard_follows_every_step_export_and_matches_the_twin(self):
        body = vba_body(self.builder, 'Function StepHeaderGuard')
        for needle in ('Charset = "iso-8859-1"', 'Left$(text, 4096)', 'FILE_NAME\\s*\\(([\\s\\S]*?)\\)\\s*;', 'InStrRev(bare, "\\")', 'InStrRev(bare, "/")',
                       '"(\'\')"', 'no FILE_NAME in the first 4 KB', 'the rewrite did not take', 'StepHeaderProblem(again)'):
            self.assertIn(needle.replace('\\\\', '\\'), body.replace('""', '"') if needle.startswith("\"") else body, needle)
        run = self.builder[self.builder.index('Private Sub RunDesign'):]
        self.assertLess(run.index('SaveFile fs.BuildPath(folder, stepFile)'), run.index('StepHeaderGuard(fs.BuildPath(folder, stepFile))'))
        self.assertIn('AppendLog folder, identity, "step header", 0, 0, "step header: rewritten"', run)
        problem = vba_body(self.builder, 'Function StepHeaderProblem')
        self.assertIn('UBound(args) < 3', problem)
        self.assertIn('InStr(name(0).SubMatches(0), "\\") > 0 Or InStr(name(0).SubMatches(0), "/") > 0', problem.replace('itemName', 'name'))
        self.assertIn('<> NEUTRAL_VALUE', vba_body(self.builder, 'Function StepFieldBad'))


# ---------------------------------------------------------------------------------------------------------------- addendum J
ACME = dict(USERPROFILE='C:\\Users\\jsmith.ACME', USERNAME='jsmith', PUBLIC='C:\\Users\\Public', COMPUTERNAME='ACMEPC01', USERDOMAIN='ACME',
            LOGONSERVER='\\\\ACMEDC01', OneDriveCommercial='D:\\Sync\\OneDrive - Acme Corp', MYDOCUMENTS='\\\\fs01\\home\\jsmith\\Documents')


class MachineAndTail(Round4Base):
    def why(self, folder, **env):
        return reason(self.scope, folder, **(env or ACME))

    def scrub(self, text, **env):
        with patch.dict(self.scope, {'environment_value': sw.Environment(**(env or ACME))}):
            return self.scope['scrub_text'](text)

    def test_a_computer_domain_or_logon_server_name_in_the_path_is_refused_as_a_whole_folder_name(self):
        for folder in ('D:\\ACMEPC01\\x', 'D:\\work\\acme', 'E:\\acmedc01\\y'):
            with self.subTest(folder=folder):
                self.assertIn('named after this computer', self.why(folder))
        self.assertEqual(self.why('D:\\Fixtures\\acmeish'), '')                          # a token, not a part of a name
        self.assertEqual(self.why('D:\\Fixtures', COMPUTERNAME='PC', USERDOMAIN='WORKGROUP', LOGONSERVER='\\\\X1'), '')   # PC and X1 are under 3 characters

    def test_a_short_or_common_machine_name_is_a_whole_folder_name_only(self):
        env = dict(ACME, COMPUTERNAME='DATA', USERDOMAIN='HOME', LOGONSERVER='\\\\PC', USERPROFILE='', USERNAME='')
        self.assertIn('named after this computer', self.why('D:\\data\\x', **env))
        self.assertIn('named after this computer', self.why('D:\\x\\pc', **env))
        self.assertEqual(self.why('D:\\mydata\\home-made\\pcs', **env), '')
        self.assertEqual(self.scrub('mydata data', **env), 'mydata data')                      # a common word is not scrubbed from the text

    def test_a_unc_share_is_refused_and_scrubbed(self):
        self.assertIn('network share', self.why('\\\\nas01\\fixtures\\out', **dict(ACME, COMPUTERNAME='')))
        self.assertEqual(self.scrub('copied to \\\\nas01\\fixtures\\out ok'), 'copied to <share>')          # the head and the rest of the line
        self.assertEqual(self.scrub('"\\\\\\\\nas01\\\\fixtures\\\\out" next'), '"<share>" next')

    def test_the_whole_tail_under_a_users_folder_goes_even_with_a_company_name_and_spaces(self):
        self.assertEqual(self.scrub('opened "C:\\Users\\bob\\Dropbox (Acme Corp)\\x y.sldprt" now', **dict(ACME, USERPROFILE='', USERNAME='')),
                         'opened "C:\\Users\\<user>\\<path>" now')
        text = self.scrub('saved C:\\Users\\bob\\Dropbox (Acme Corp)\\x.sldprt')
        self.assertNotIn('Acme', text)
        self.assertNotIn('bob', text)
        self.assertEqual(self.scrub('"C:\\\\Users\\\\bob\\\\Dropbox (Acme Corp)\\\\x"'), '"C:\\\\Users\\\\<user>\\\\<path>"')

    def test_a_two_word_name_leaves_no_second_word(self):
        env = dict(USERPROFILE='C:\\Users\\John Smith', USERNAME='John Smith', PUBLIC='C:\\Users\\Public')
        for text in ('hello John Smith!', 'C:\\Users\\John Smith', 'by "John Smith" and john smith'):
            with self.subTest(text=text):
                out = self.scrub(text, **env)
                self.assertNotIn('Smith', out)
                self.assertNotIn(' Smith', out)
        self.assertEqual(self.scrub('hello John Smith!', **env), 'hello <user>!')

    def test_the_profile_leaf_name_differs_from_the_user_name(self):
        self.assertIn('contains your Windows user name', self.why('D:\\work\\JSMITH.acme\\x'))
        self.assertIn('contains your Windows user name', self.why('D:\\work\\jsmith'))
        self.assertEqual(self.scrub('mapped D:\\files\\jsmith.ACME.'), 'mapped D:\\files\\<user>.')
        self.assertNotIn('ACME', self.scrub('profile jsmith.ACME here', **dict(ACME, COMPUTERNAME='', USERDOMAIN='', LOGONSERVER='')))

    def test_a_onedrive_variable_and_the_redirected_documents_folder_are_refused_and_scrubbed(self):
        self.assertIn('OneDrive or redirected Documents', self.why('D:\\Sync\\OneDrive - Acme Corp\\FixtureBuilder'))
        self.assertIn('OneDrive or redirected Documents', self.why('\\\\fs01\\home\\jsmith\\Documents\\out'))
        for variable in ('OneDrive', 'OneDriveCommercial', 'OneDriveConsumer'):
            env = dict(USERPROFILE='', USERNAME='', PUBLIC='C:\\Users\\Public', **{variable: 'E:\\Cloud\\Mine'})
            with self.subTest(variable=variable):
                self.assertIn('OneDrive or redirected Documents', self.why('E:\\Cloud\\Mine\\FixtureBuilder', **env))
                self.assertEqual(self.scrub('in "E:\\Cloud\\Mine\\sub\\x" ok', **env), 'in "<user>\\<path>" ok')
        docs = dict(USERPROFILE='', USERNAME='', PUBLIC='C:\\Users\\Public', MYDOCUMENTS='D:\\Redirected\\Docs')
        self.assertIn('redirected Documents', self.why('D:\\Redirected\\Docs\\FixtureBuilder', **docs))
        self.assertEqual(self.why('D:\\Redirected\\Other', **docs), '')

    def test_the_machine_names_are_scrubbed_as_whole_tokens(self):
        self.assertEqual(self.scrub('on ACMEPC01, domain ACME, server \\ACMEDC01 and ACMEISH', **dict(ACME, USERPROFILE='', USERNAME='')),
                         'on <host>, domain <host>, server \\<host> and ACMEISH')

    def test_a_default_output_root_passes_with_all_the_identity_values_set(self):
        self.assertEqual(self.why('C:\\Users\\Public\\Documents\\FixtureBuilder'), '')

    def test_the_documents_folder_is_read_through_the_same_helper(self):
        source = self.artifacts['builders/dist/solidworks/build_solidworks.py']
        self.assertIn("name == 'MYDOCUMENTS'", source)
        builder = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        self.assertIn('SpecialFolders("MyDocuments")', vba_body(builder, 'Function EnvText'))


class SweepOnEveryExit(Round4Base):
    def start(self, output):
        patch.dict(self.scope, {'environment_value': sw.Environment(**ENV)}).start()
        self.addCleanup(patch.stopall)
        self.scope['DESIGNS'] = [d for d in self.designs if d['id'] in ('P01a', 'P02a')]
        app = sw.Application('26.5.0')
        sw.prepare_topology(self.scope, app)
        return app

    def leftover(self):
        original = self.scope['new_output_folder']
        def made(parent):
            folder = original(parent)
            (folder / 'notes.txt').write_text('made in "C:\\Users\\bob\\Documents"')
            return folder
        return patch.dict(self.scope, {'new_output_folder': made})

    def test_a_crash_part_way_still_sweeps_the_folder(self):
        with tempfile.TemporaryDirectory(dir=os.environ['TMPDIR']) as output:
            app = self.start(output)
            def crash(*args, **kwargs):
                raise RuntimeError('simulated crash after the first recipe')
            with self.leftover(), patch.dict(self.scope, {'release_documents': crash}):
                with self.assertRaises(RuntimeError):
                    self.scope['run'](app, output)
            folder = next(p for p in Path(output).iterdir() if p.is_dir())
            self.assertEqual((folder / 'notes.txt').read_text(), 'made in "C:\\Users\\<user>\\<path>"')
            log = (folder / 'FixtureBuilder.log').read_text()
        self.assertNotIn('bob', log)

    def test_a_normal_run_sweeps_once(self):
        with tempfile.TemporaryDirectory(dir=os.environ['TMPDIR']) as output:
            app = self.start(output)
            calls = []
            original = self.scope['privacy_sweep']
            def spy(folder, expected=None):
                calls.append(folder)
                return original(folder, expected)
            with self.leftover(), patch.dict(self.scope, {'privacy_sweep': spy}):
                self.scope['run'](app, output)
        self.assertEqual(len(calls), 1)

    def test_a_run_refused_before_its_folder_sweeps_nothing_and_not_an_old_folder(self):
        with tempfile.TemporaryDirectory(dir=os.environ['TMPDIR']) as output:
            app = self.start(output)
            self.scope['run'](app, output)
            calls = []
            with patch.dict(self.scope, {'privacy_sweep': lambda folder: calls.append(folder) or []}):
                with patch.dict(self.scope, {'check_templates': lambda a: (_ for _ in ()).throw(self.scope['PersonalPathError']('no'))}):
                    with self.assertRaises(self.scope['PersonalPathError']):
                        self.scope['run'](app, output)
        self.assertEqual(calls, [])

    def test_the_vba_sweeps_at_cleanup_unless_it_already_did(self):
        builder = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        main = builder.split('Public Sub main()', 1)[1].split('\nEnd Sub', 1)[0]
        cleanup = main.split('Cleanup:', 1)[1]
        self.assertIn('If Len(folder) > 0 And Not swept Then', cleanup)
        self.assertIn('sweepNotes = PrivacySweep(folder)', cleanup)
        self.assertLess(cleanup.index('If Len(folder) > 0 And Not swept Then'), cleanup.index('SetUserPreferenceIntegerValue'))
        before = main.split('Cleanup:', 1)[0]
        self.assertLess(before.index('swept = True'), before.index('zipMade = MakeZip(folder)'))       # the pre-zip sweep counts as the one
        fatal = main[main.index('Fatal:'):main.index('Cleanup:')]
        self.assertIn('Resume Cleanup', fatal)                                                       # the error handler goes through Cleanup too


class VbaIdentity(Round4Base):
    def setUp(self):
        super().setUp()
        self.builder = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']

    def test_the_vba_reads_every_identity_value_and_applies_the_same_guards(self):
        why = vba_body(self.builder, 'Function PersonalWhy')
        for variable in ('USERPROFILE', 'USERNAME', 'COMPUTERNAME', 'USERDOMAIN', 'LOGONSERVER', 'OneDrive', 'OneDriveCommercial', 'OneDriveConsumer', 'MYDOCUMENTS'):
            self.assertIn('EnvText("%s")' % variable, why, variable)
        self.assertIn('Replace(EnvText("LOGONSERVER"), "\\", "")', why)                  # leading backslashes stripped
        self.assertIn('SegmentMatches(CStr(parts(i)), machines(k))', why)                      # a word (4+ characters, not common) or the whole folder name
        self.assertIn('Left$(p, 2) = "\\\\"', why)                                           # a UNC share is refused
        scrub = vba_body(self.builder, 'Function PrivacyScrub')
        for variable in ('USERPROFILE', 'OneDrive', 'OneDriveCommercial', 'MYDOCUMENTS', 'USERNAME', 'COMPUTERNAME', 'USERDOMAIN', 'LOGONSERVER'):
            self.assertIn('EnvText("%s")' % variable, scrub, variable)
        self.assertIn('"<host>"', scrub.replace('$1<host>', '"<host>"'))
        self.assertIn('<share>', scrub)

    def test_the_users_tail_patterns_are_the_same_in_the_twin_and_the_vba(self):
        scrub = vba_body(self.builder, 'Function PrivacyScrub')
        exempt = re.search(r'exempt = "((?:[^"]|"")*)"', scrub).group(1).replace('""', '"')
        twin_tail = self.scope['_USERS_TAIL'].pattern.replace("\\'", "'").replace('(?i)', '')
        self.assertIn(exempt, twin_tail)
        self.assertIn(exempt, self.scope['_USERS_FOLDER'].pattern.replace("\\'", "'"))
        tail = re.search(r'regex\.Pattern = "\(\[\\\\/\]Users\[\\\\/\]\+\)" & exempt & "((?:[^"]|"")*)"\n', scrub).group(1).replace('""', '"')
        self.assertTrue(twin_tail.endswith(tail), (tail, twin_tail))
        unc = re.findall(r'regex\.Pattern = "((?:[^"]|"")*)"', scrub)[-1].replace('""', '"')
        self.assertEqual(unc, self.scope['_UNC_SHARE'].pattern.replace("\\'", "'"))
        self.assertIn('exempt = "(?!(?:public|default|all users|shared)', scrub)


# ---------------------------------------------------------------------------------------------------------------- addendum K
SMITH = dict(USERPROFILE='C:\\Users\\jsmith', USERNAME='jsmith', PUBLIC='C:\\Users\\Public', COMPUTERNAME='ACMEPC01')


class WordBoundaries(Round4Base):
    def scrub(self, text, **env):
        with patch.dict(self.scope, {'environment_value': sw.Environment(**(env or SMITH))}):
            return self.scope['scrub_text'](text)

    def test_a_word_needle_matches_wherever_no_letter_or_digit_is_next_to_it(self):
        cases = {
            'jsmith': '<user>',                                     # alone, at the start of the file
            'jsmith opened it': '<user> opened it',
            'a\tjsmith\tb': 'a\t<user>\tb',                         # after a tab
            '["jsmith"]': '["<user>"]',                             # inside ["..."]
            'x\x05jsmith\x00y': 'x\x05<user>\x00y',                 # after a length byte
            'JSMITH.': '<user>.',
            'ajsmith jsmithx jsmith1 9jsmith': 'ajsmith jsmithx jsmith1 9jsmith',    # a letter or digit next to it: not a match
            'PC ACMEPC01 acmepc01x': 'PC <host> acmepc01x',
        }
        for text, want in cases.items():
            with self.subTest(text=text):
                self.assertEqual(self.scrub(text), want)

    def test_a_shorter_name_matches_only_as_a_whole_path_segment(self):
        env = dict(USERPROFILE='', USERNAME='jo', PUBLIC='')
        self.assertEqual(self.scrub('jo and \\jo\\ and D:\\jo.', **env), 'jo and \\<user>\\ and D:\\<user>.')

    def test_the_names_are_matched_in_utf8_utf16_and_the_ansi_codepage(self):
        # Through the sweep, which decodes each file in its own encoding (the three encodings the log and the json can be in).
        env = dict(USERPROFILE='C:\\Users\\Jürgen', USERNAME='Jürgen', PUBLIC='')
        with tempfile.TemporaryDirectory(dir=os.environ['TMPDIR']) as folder:
            folder = Path(folder)
            files = {'a.txt': 'x\tJürgen'.encode('utf-8'), 'b.txt': b'\xff\xfe' + 'x\tJürgen'.encode('utf-16-le'), 'c.txt': 'x\tJürgen'.encode('cp1252')}
            for name, data in files.items():
                (folder / name).write_bytes(data)
            with patch.dict(self.scope, {'environment_value': sw.Environment(**env)}):
                self.assertEqual(self.scope['privacy_sweep'](folder), [])
            self.assertEqual((folder / 'a.txt').read_bytes(), 'x\t<user>'.encode('utf-8'))
            self.assertEqual((folder / 'b.txt').read_bytes(), b'\xff\xfe' + 'x\t<user>'.encode('utf-16-le'))
            self.assertEqual((folder / 'c.txt').read_bytes(), 'x\t<user>'.encode('cp1252'))


class StrayFiles(Round4Base):
    def setUp(self):
        super().setUp()
        patcher = patch.dict(self.scope, {'environment_value': sw.Environment(**SMITH)})
        patcher.start()
        self.addCleanup(patcher.stop)
        self.dir = tempfile.TemporaryDirectory(dir=os.environ['TMPDIR'])
        self.addCleanup(self.dir.cleanup)
        self.folder = Path(self.dir.name)

    def sweep(self, files, expected=None):
        for name, data in files.items():
            (self.folder / name).write_bytes(data)
        notes = self.scope['privacy_sweep'](self.folder, expected)
        return notes, sorted(p.name for p in self.folder.iterdir())

    def test_a_stray_file_with_the_name_in_any_encoding_is_deleted(self):
        files = {'a.bin': b'\x07jsmith\x00data', 'b.dat': 'jsmith'.encode('utf-16-le') + b'rest', 'c.cache': b'x\\JSMITH\\y', 'd.bin': b'clean bytes only',
                 'e.sldprt': b'\x05jsmith', 'f.xyz': b'ACMEPC01'}
        notes, left = self.sweep(files, expected={'results.json'})
        self.assertEqual(left, ['d.bin'])
        self.assertEqual(sorted(notes), ['privacy sweep: %s removed (stray file, name found)' % n for n in ('a.bin', 'b.dat', 'c.cache', 'e.sldprt', 'f.xyz')])

    def test_the_name_after_a_length_byte_a_tab_or_at_the_start_is_found_but_not_inside_a_word(self):
        files = {'start.bin': b'jsmith tail', 'tab.bin': b'a\tjsmith', 'len.bin': b'\x06jsmith', 'word.bin': b'xjsmithy and 9jsmith1'}
        notes, left = self.sweep(files, expected=set())
        self.assertEqual(left, ['word.bin'])

    def test_a_short_name_is_found_only_between_separators(self):
        with patch.dict(self.scope, {'environment_value': sw.Environment(USERNAME='jo', USERPROFILE='', PUBLIC='')}):
            notes, left = self.sweep({'seg.bin': b'C:\\jo\\x', 'seg16.bin': 'D:\\jo\\x'.encode('utf-16-le'), 'in.bin': b'bijou jo.', 'in2.bin': b'a jo b'}, expected=set())
        self.assertEqual(left, ['in.bin', 'in2.bin'])

    def test_the_builders_own_files_are_never_deleted_even_with_the_name_in_them(self):
        files = {'P01a.sldprt': b'\x05jsmith', 'P01a.step': b'jsmith', 'P01a.slddrw': b'jsmith', 'results.json': b'[]'}
        notes, left = self.sweep(files, expected={'P01a.sldprt', 'P01a.step', 'P01a.slddrw', 'results.json'})
        self.assertEqual(left, sorted(files))
        # With no list given a file with a builder extension counts as the builder's own.
        notes, left = self.sweep({'P02a.sldprt': b'jsmith', 'q.bin': b'jsmith'})
        self.assertEqual(left, sorted(list(files) + ['P02a.sldprt']))

    def test_a_stray_file_over_the_cap_or_unreadable_is_deleted(self):
        files = {'big.bin': b'x' * 64, 'ok.bin': b'x' * 8}
        with patch.dict(self.scope, {'SWEEP_CAP': 32}):
            notes, left = self.sweep(files, expected=set())
        self.assertEqual(left, ['ok.bin'])
        self.assertEqual(notes, ['privacy sweep: big.bin removed (stray file, too large to check (over 4 MB))'])       # review 5: the cap is not a name
        (self.folder / 'big.bin').write_bytes(b'x')
        original = self.scope['sweep_scan']
        def scan(path):
            if Path(path).name == 'big.bin':
                raise PermissionError('locked')
            return original(path)
        with patch.dict(self.scope, {'sweep_scan': scan}):
            notes = self.scope['privacy_sweep'](self.folder, set())
        self.assertEqual(notes, ['privacy sweep: big.bin removed (stray file, unreadable)'])

    def test_a_stray_file_that_cannot_be_deleted_is_truncated_and_the_list_finishes(self):
        def refuse(path):
            raise PermissionError('in use')
        with patch.dict(self.scope, {'sweep_delete': refuse}):
            notes, left = self.sweep({'a.bin': b'jsmith', 'b.bin': b'jsmith'}, expected=set())
        self.assertEqual(notes, ['privacy sweep: a.bin truncated (stray file, name found)', 'privacy sweep: b.bin truncated (stray file, name found)'])
        self.assertEqual([(self.folder / n).read_bytes() for n in left], [b'', b''])

    def test_a_stray_tmp_file_goes_and_other_text_like_files_are_scrubbed(self):
        files = {'half.tmp': b'jsmith', 'settings.ini': b'user=jsmith', 'page.html': b'<p>C:\\Users\\bob\\x</p>'.replace(b'</p>', b'')}
        notes, left = self.sweep(files, expected=set())
        self.assertEqual(left, ['page.html', 'settings.ini'])
        self.assertEqual((self.folder / 'settings.ini').read_bytes(), b'user=<user>')
        self.assertNotIn(b'bob', (self.folder / 'page.html').read_bytes())

    def test_the_run_passes_the_builders_own_files_to_the_sweep(self):
        patch.dict(self.scope, {'environment_value': sw.Environment(**ENV)}).start()
        self.addCleanup(patch.stopall)
        self.scope['DESIGNS'] = [d for d in self.designs if d['id'] == 'P01a']
        app = sw.Application('26.5.0')
        sw.prepare_topology(self.scope, app)
        seen = []
        original = self.scope['privacy_sweep']
        def spy(folder, expected=None):
            seen.append(expected)
            return original(folder, expected)
        with tempfile.TemporaryDirectory(dir=os.environ['TMPDIR']) as output:
            with patch.dict(self.scope, {'privacy_sweep': spy}):
                self.scope['run'](app, output)
        self.assertEqual(seen, [{'results.json', 'FixtureBuilder.log', 'P01a.sldprt', 'P01a.step'}])


class VbaStrays(Round4Base):
    def setUp(self):
        super().setUp()
        self.builder = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']

    def test_the_vba_sweeps_strays_in_the_three_encodings_and_deletes_on_a_hit_a_cap_or_an_error(self):
        stray = vba_body(self.builder, 'Sub SweepStray')
        # The builder's own files, found without regard to case (review finding 6); its own PDF is still scanned.
        self.assertIn('InStr(1, resultRows, Chr$(34) & fileName & Chr$(34), vbTextCompare) > 0 And ext <> "pdf" Then Exit Sub', stray)
        self.assertIn('hit = StrayHasNeedle(path)', stray)
        self.assertIn('hit = True', stray)                                                               # an error counts as a hit
        self.assertLess(stray.index('SweepDelete(fs, path)'), stray.index('SweepTruncate(fs, path)'))
        for note in ('removed (', 'truncated (', 'stray file, name found', 'stray file, unreadable'):
            self.assertIn(note, stray)
        has = vba_body(self.builder, 'Function StrayHasNeedle')
        for needle in ('ReadLatin1(path, 4194304)', 'BytesAsLatin1(forms(f), "utf-8")', 'BytesAsLatin1(forms(f), "unicode")', 'AnsiAsLatin1(forms(f))',
                       'EnvText("COMPUTERNAME")', 'EnvText("USERDOMAIN")', 'EnvText("LOGONSERVER")', 'EnvText("USERNAME")'):
            self.assertIn(needle, has)
        bytes_ = vba_body(self.builder, 'Function NeedleInBytes')
        self.assertIn('ByVal word As Boolean', bytes_)           # review finding 5: decided on the decoded name in StrayHasNeedle, not on the bytes
        self.assertIn('Not IsAsciiAlnum(before)', bytes_)
        self.assertIn('(before = "\\" Or before = "/") And (after = "\\" Or after = "/")', bytes_)
        file_body = vba_body(self.builder, 'Sub SweepFile')
        self.assertIn('SweepStray fs, path, fileName, ext, notes', file_body)
        for ext in ('log', 'json', 'txt', 'csv', 'tsv', 'xml', 'html', 'htm', 'md', 'ini', 'cfg', 'yaml', 'yml'):
            self.assertIn('|' + ext + '|', file_body)
        source = self.artifacts['builders/dist/solidworks/build_solidworks.py']
        for note in ('stray file, name found', 'stray file, unreadable'):
            self.assertIn(note, source)

    def test_the_vba_text_matching_uses_the_non_alphanumeric_boundary_and_the_exemptions(self):
        word = vba_body(self.builder, 'Function WordIn')
        self.assertIn('Not IsAsciiAlnum(before)', word)
        self.assertIn('Not IsAsciiAlnum(after)', word)
        self.assertIn('inside = (Len(user) >= 3)', vba_body(self.builder, 'Function NameInsideComponents'))
        self.assertIn('parts(i + 1) <> "public" And parts(i + 1) <> "default" And parts(i + 1) <> "all users" And parts(i + 1) <> "shared"',
                      vba_body(self.builder, 'Function PersonalWhy'))
        self.assertEqual(self.scope['USERS_EXEMPT'], ('public', 'default', 'all users', 'shared'))
        self.assertEqual(self.scope['name_inside_components']('jsmi'), True)
        self.assertEqual(self.scope['name_inside_components']('jsm'), True)       # review decision 3: three characters are a word
        self.assertEqual(self.scope['name_inside_components']('js'), False)
        self.assertEqual(self.scope['name_inside_components']('test'), False)
