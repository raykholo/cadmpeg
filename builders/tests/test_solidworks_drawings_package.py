"""The optional drawings package (FixtureDrawings.bas and build_solidworks_drawings.py).

Run with TMPDIR set to this lane's scratch directory; no CAD or pywin32 needed. The recording mock (builders/mock/solidworks_com.py, "the drawings
package") checks dispatch signatures, enums and call order; with app.sheet_space_views its views carry sheet-space transforms and outlines. Where a
test needs SolidWorks to misbehave it injects exactly that (a knob on the application), one knob per ladder rung.

THE STEPS are the SolidWorks spec's own companion drawing recipes D10a to D18a (booklet v1.82, builders/spec/recipes/solidworks.json), read by
drawing_package_steps(). Most tests run D11a alone (the L bracket, D04a: it is the default `steps`); pass steps='spec' for all nine. D11a's geometry:
  D04a is the L of recipes D04: on XZ the profile (0,0) (40,0) (40,5) (5,5) (5,30) (0,30), extruded 30 along Y, with a hole of diameter 6 at (25, 15) through
  the base (z 0..5); expect.json bbox [[0,0,0],[40,30,30]]. The L is seen along model Y with X to the right and Z up, which is SolidWorks' *Bottom (D05a's *Top shows Z pointing down), so the booklet name of that
  view is Front (recipe world, Z up: Front looks along Y; SolidWorks' Top plane is the recipe's XZ plane): base orientation "Front", scale 1:1.
  Its horizontal model axis is X and its vertical one Z. The section line goes through the hole's center, x = 25 (inside the box 0..40, and 25 - 25 < the
  hole radius 3), and is vertical in that view (a vertical line sits at an X coordinate), which is the D03a convention: its `x` is the model X in
  millimeters and the cut plane is x = const (emit_freecad's add_section_view: SectionNormal (1,0,0), SectionOrigin x = line.x; emit_solidedge's draft
  macro: the cutting line is drawn at base view origin + line.x). The section view therefore looks along X. The four dimensions are D05a's, unchanged.
"""
import contextlib
import copy
import hashlib
import json
import os
from pathlib import Path
import re
import sys
import tempfile
import unittest
from unittest.mock import patch
import zipfile

from builders.gen import emit_solidworks as builder_emitter
from builders.gen import emit_solidworks_drawings as drawings
from builders.gen import swdrawings_subset as subset
from builders.mock import solidworks_com as sw
from builders.mock.solidworks_signatures import validate_call
from builders.tests.test_solidworks import lint_vba, source_spec
from builders.tests.test_solidworks_api import RECEIVERS, validate_vba_dispatch
from builders.tests.test_solidworks_vba_lint import bare_references, undeclared, undeclared_reads

RECEIVERS.update({'sketchLine': ('ISketchLine',), 'lineStart': ('ISketchPoint',), 'lineEnd': ('ISketchPoint',), 'sectionData': ('IDrSection',), 'titleBlock': ('ITitleBlock',), 'noteItem': ('INote',), 'packageSheetObject': ('ISheet',)})
ROOT = Path(__file__).resolve().parents[2]
DIST = ROOT / 'builders' / 'dist' / 'solidworks'
BAS = 'builders/dist/solidworks/FixtureDrawings.bas'
TWIN = 'builders/dist/solidworks/build_solidworks_drawings.py'
RUN_NAME = 'FixtureBuilder-SolidWorks-' + builder_emitter.BUILDER_VERSION
OUT_NAME = 'FixtureDrawings-SolidWorks-' + builder_emitter.BUILDER_VERSION
D11A_FILES = ['D11a.slddrw', 'D11a.pdf', 'D11a.dxf']
SPEC = source_spec()
DESIGNS = builder_emitter._designs(SPEC)
D04Z = dict(copy.deepcopy(next(d for d in DESIGNS if d['id'] == 'D04a')), id='D04z')   # a second drawable part, for error isolation
ALL_DESIGNS = DESIGNS + [D04Z]


def entry(**changes):
    """The spec's D11a entry (the D04a drawing) with changes (a key set to None is removed)."""
    op = copy.deepcopy(drawings.drawing_package_steps(SPEC)['D11a'])
    for key, value in changes.items():
        if value is None:
            op.pop(key, None)
        else:
            op[key] = value
    return op


DEFAULT_STEPS = {'D11a': entry()}
COMPANIONS = ['D10a', 'D11a', 'D12a', 'D13a', 'D14a', 'D15a', 'D16a', 'D17a', 'D18a']
MODELS = {'D10a': 'F04a', 'D11a': 'D04a', 'D12a': 'D06a', 'D13a': 'P03a', 'D14a': 'P03b', 'D15a': 'P07a', 'D16a': 'P08a', 'D17a': 'P06a', 'D18a': 'P06b', 'D19a': 'F10a'}
# D10a to D18a are drawings of parts, each with a section view; D19a is the drawing of the F10a assembly with a parts list (test_solidworks_f10_d19.py).
ALL_COMPANIONS = COMPANIONS + ['D19a']


def resolve(steps):
    """None: D11a alone; 'spec': every companion drawing recipe the spec has; else the steps as given."""
    if steps is None:
        return DEFAULT_STEPS
    return drawings.drawing_package_steps(SPEC) if steps == 'spec' else steps


def tree(folder):
    return {str(p.relative_to(folder)): hashlib.sha256(p.read_bytes()).hexdigest() for p in sorted(Path(folder).rglob('*')) if p.is_file()}


class PackageBase(unittest.TestCase):
    cache = {}

    def setUp(self):
        self.assertTrue(os.environ.get('TMPDIR'), 'set lane TMPDIR before tests')
        self.temp = tempfile.TemporaryDirectory(dir=os.environ['TMPDIR'])
        self.addCleanup(self.temp.cleanup)
        modules = patch.dict(sys.modules, sw.install_pywin32())
        modules.start()
        self.addCleanup(modules.stop)

    @classmethod
    def emitted(cls, steps=None):
        key = json.dumps(steps, sort_keys=True)
        if key not in cls.cache:
            cls.cache[key] = drawings.emit_files(SPEC, resolve(steps), ALL_DESIGNS)
        return cls.cache[key]

    def twin(self, steps=None):
        text = self.emitted(steps)[TWIN]
        scope = {'__name__': 'drawings_twin'}
        exec(compile(text, '<generated SolidWorks drawings Python>', 'exec'), scope)
        # The privacy check reads the user's names and folders: a fixed neutral identity, so the temp folders of this machine are neutral.
        scope['environment_value'] = sw.Environment(USERPROFILE='C:\\Users\\jdoe', USERNAME='jdoe', PUBLIC='C:\\Users\\Public')
        return scope

    def run_package(self, steps=None, parts=('D04a',), revision='26.5.0', before=None, patches=(), **flags):
        """Run the twin on a fresh Fixture Builder run folder holding the given part files. Returns (rows, app, out folder, log entries, run folder)."""
        scope = self.twin(steps)
        self.runs = getattr(self, 'runs', 0) + 1
        base = Path(self.temp.name) / ('run%d' % self.runs)
        base.mkdir()
        run = base / RUN_NAME
        run.mkdir()
        for part in parts:
            (run / (part + ('.sldasm' if part == 'F10a' else '.sldprt'))).write_text('assembly' if part == 'F10a' else 'part')
        (run / 'results.json').write_text('[]')
        app = sw.Application(revision)
        app.sheet_space_views = True
        for name, value in flags.items():
            if not hasattr(app, name):
                raise AssertionError('no such mock knob: ' + name)
            setattr(app, name, value)
        if 'install_path' not in flags:
            # A real install has its default BOM table template at lang/<language>/bom-standard.sldbomtbt, which D19a's parts list needs
            # (the same install folder test_solidworks_f10_d19.py makes).
            install = Path(self.temp.name) / ('install%d' % self.runs)
            (install / 'lang' / 'english').mkdir(parents=True)
            (install / 'lang' / 'english' / drawings.BOM_TEMPLATE).write_text('template')
            app.install_path = str(install)
        sw.prepare_drawing_models(app, ALL_DESIGNS, [d['id'] for d in ALL_DESIGNS if d['id'] in parts])
        if before:
            before(app)
        self.before = tree(run)
        with contextlib.ExitStack() as stack:
            for target, name, value in patches:
                stack.enter_context(patch.object(target, name, value))
            rows = scope['run'](app, run, output=base)       # the output root is the folder the fixture's run sits in
        self.scope, self.finish = scope, scope['LAST_FINISH'][0]
        out = base / OUT_NAME
        entries = [json.loads(line) for line in (out / 'FixtureDrawings.log').read_text().splitlines()]
        return rows, app, out, entries, run

    @staticmethod
    def calls(app, name):
        return [c for c in app.calls if c[0] == name]


class StepSourceTests(unittest.TestCase):
    def test_all_step_reading_is_in_one_function(self):
        steps = drawings.drawing_package_steps(SPEC)
        self.assertEqual(list(steps), ALL_COMPANIONS)
        self.assertEqual({k: v['model'] for k, v in steps.items()}, MODELS)
        text = Path(drawings.__file__).read_text(encoding='utf-8')
        # The steps come from the spec's recipes, read in this one function; the interim file is gone.
        self.assertEqual(text.count("spec['recipes']"), 1)
        self.assertNotIn('INTERIM', text)
        self.assertNotIn('drawing_package.json', text)
        self.assertFalse((ROOT / 'builders/spec/drawing_package.json').exists())
        # Only the ids the builder never makes (D10a..D19a) are read, one drawing op each; the spec has all ten (D19a, the parts list of the F10a assembly, since the SolidWorks spec has F10).
        self.assertEqual(set(steps) - drawings.PACKAGE_IDS, set())
        self.assertEqual(sorted(drawings.PACKAGE_IDS - set(steps)), [])
        for recipe_id, op in steps.items():
            with self.subTest(recipe=recipe_id):
                self.assertEqual(op['type'], 'drawing')
                self.assertEqual(op['title_block'], {'title': MODELS[recipe_id] + ' drawing', 'designer': 'Fixture Builder'})

    def test_the_d11a_entry_matches_d05a_and_the_geometry(self):
        op = drawings.drawing_package_steps(SPEC)['D11a']
        d05 = next(d for d in DESIGNS if d['id'] == 'D05a')['ops'][0]
        d04 = next(d for d in DESIGNS if d['id'] == 'D04a')
        self.assertEqual([(d['value'], d['between']) for d in op['dimensions']], [(d['value'], d['between']) for d in d05['dimensions']])
        self.assertEqual([d['expect'] for d in op['dimensions']], [d['value'] for d in op['dimensions']])
        self.assertEqual(op['model'], 'D04a')
        self.assertEqual((op['standard'], op['units'], op['sheet'], op['orientation']), ('ISO', 'mm', 'A4', 'landscape'))
        self.assertEqual(op['title_block'], {'title': 'D04a drawing', 'designer': 'Fixture Builder'})
        box = d04['expect']['bbox']
        self.assertEqual(box, [[0, 0, 0], [40, 30, 30]])
        self.assertEqual([v['type'] for v in op['views']], ['base', 'projected', 'projected', 'iso', 'section'])
        self.assertEqual([v.get('orientation') for v in op['views'][1:3]], ['Right', 'Top'])
        self.assertEqual(op['views'][3]['scale'], '1:2')
        self.assertEqual(op['views'][0], {'type': 'base', 'orientation': 'Front', 'scale': '1:1'})
        # The base view shows the L with X to the right and Z up: SolidWorks' *Bottom (it looks along Y); D05a's *Top has Z pointing down.
        self.assertEqual(drawings.RECIPE_VIEWS['Front'], '*Bottom')
        self.assertEqual(drawings.SW_VIEW_AXES['*Bottom'][0], 1)
        hole = next(o for o in d04['ops'] if o['kind'] == 'hole')
        section = op['views'][4]
        self.assertEqual(section['line'], {'x': hole['at'][0], 'direction': 'vertical'})
        self.assertTrue(box[0][0] <= section['line']['x'] <= box[1][0])
        self.assertEqual(section['label'], 'A-A')
        self.assertEqual(op['export'], {'format': 'DXF', 'pdf': True, 'version': [2018, 2000], 'scale': '1:1', 'text': 'not_exploded'})

    def test_the_table_says_what_each_entry_becomes(self):
        steps = {'D10a': entry(model='F04z'), 'D11a': entry(), 'D12a': entry(model='D06z'), 'D19a': entry(model='F10z', parts_list={'placement': 'top_right'}),
                 'D13a': entry(model='D04z', views=[{'type': 'base', 'orientation': 'Front', 'scale': '1:1'}, {'type': 'detail'}])}
        table = drawings.package_table(SPEC, steps, ALL_DESIGNS)
        self.assertEqual([(p, e['state'], e['model']) for p, e in table.items()],
                         [('D10a', 'not_scripted', 'F04z'), ('D11a', 'plan', 'D04a'), ('D12a', 'not_scripted', 'D06z'), ('D19a', 'not_scripted', 'F10z'),
                          ('D13a', 'not_scripted', 'D04z')])
        self.assertEqual(table['D10a']['reason'], 'drawing: the model F04z is not a SolidWorks builder recipe')
        self.assertEqual(table['D19a']['reason'], 'drawing: the model F10z is not a SolidWorks builder recipe, and the drawing needs a parts list, which is only scripted for an assembly the builder makes')
        self.assertIn('detail views are not scripted yet', table['D13a']['reason'])


class PlanTests(unittest.TestCase):
    def plan(self, **changes):
        return drawings.package_plan('D11a', entry(**changes), [[0, 0, 0], [40, 30, 30]])

    def refused(self, text, **changes):
        with self.assertRaisesRegex(drawings.NotScripted, text):
            self.plan(**changes)

    def test_the_d04a_plan_is_the_whole_entry(self):
        plan = self.plan()
        self.assertEqual([step[0] for step in plan['build']], ['Sheet', 'Base', 'Projected', 'Projected', 'Iso', 'Dimension', 'Dimension', 'Dimension', 'Dimension', 'Section'])
        sheet, base, beside, vertical, iso = plan['build'][:5]
        # standard ISO 2, units mm 0, paper A4 landscape 6 (0.297 x 0.21 m), scale 1:1.
        self.assertEqual(sheet, ('Sheet', 2, 0, 6, 0.297, 0.21, 1.0, 1.0))
        self.assertEqual(base[:5], ('Base', '*Bottom', 1, 0, 2))
        # The base view looks along Y with X across and Z up: the Top view (viewer on +Z) is above and looks along Z, the Right view (viewer on +X) is to the right.
        self.assertEqual((vertical[:4], beside[:4]), (('Projected', 'vertical', 2, 1), ('Projected', 'beside', 0, 1)))
        self.assertEqual((vertical[4:6], beside[4:6]), (drawings.SLOTS['vertical'], drawings.SLOTS['beside']))
        self.assertEqual(iso[:3], ('Iso', 1.0, 2.0))
        section = plan['build'][-1]
        self.assertEqual(section[:6], ('Section', 'A', 0, 2, True, 25.0))
        self.assertEqual(plan['title'], [('Title', 'D04a drawing'), ('DrawnBy', 'Fixture Builder')])

    def test_precise_reasons_when_the_entry_asks_for_something_else(self):
        base = {'type': 'base', 'orientation': 'Front', 'scale': '1:1'}
        section = lambda **line: {'type': 'section', 'label': 'A-A', 'line': dict(line), 'placement': 'beside'}
        self.refused('detail views are not scripted yet', views=[base, {'type': 'detail'}])
        self.refused('a parts list needs an assembly, and the model D04a is a part', parts_list={'placement': 'top_right'})
        self.refused('several sheets are not scripted yet', sheets=[{}])
        self.refused('gives no `between` points', dimensions=[{'type': 'linear', 'value': 40}])
        self.refused('only linear dimensions', dimensions=[{'type': 'angle', 'value': 40, 'between': [[0, 0, 0], [40, 0, 0]]}])
        self.refused('is outside the model box', dimensions=[{'type': 'linear', 'value': 40, 'between': [[0, 0, 0], [99, 0, 0]]}])
        self.refused('asks for dimensions and lists none', dimensions=[])
        self.refused('dims is not set', dims=False)
        self.refused('names no model', model=None)
        self.refused('the standard must be one of', standard='NOPE')
        self.refused('the units must be one of', units='furlong')
        self.refused('has no A3 portrait sheet', sheet='A3', orientation='portrait')
        self.refused('an orientation needs a sheet size', sheet=None, orientation='portrait')
        self.refused('the first view must be the base view', views=[{'type': 'iso'}])
        self.refused('base view orientation must be one of', views=[{'type': 'base', 'orientation': 'Isometric', 'scale': '1:1'}])
        self.refused('scale must be written n:m', views=[{'type': 'base', 'orientation': 'Front', 'scale': '1:0'}])
        self.refused('with a scale of its own is not scripted yet', views=[base, {'type': 'projected', 'direction': 'vertical', 'scale': '1:2'}])
        self.refused('needs the direction vertical or beside', views=[base, {'type': 'projected', 'orientation': 'Front'}])
        self.refused('two vertical projected views', views=[base, {'type': 'projected', 'direction': 'vertical'}, {'type': 'projected', 'direction': 'vertical'}])
        self.refused('the view type', views=[base, {'type': 'balloon'}])
        self.refused('in the Front view a vertical line is at a x coordinate', views=[base, section(y=5, direction='vertical')])
        self.refused('needs one of x, y or z', views=[base, section(x=5, y=5, direction='vertical')])
        self.refused('is outside the model box', views=[base, section(x=99, direction='vertical')])
        self.refused('label must start with one capital letter', views=[base, dict(section(x=25, direction='vertical'), label='a-a')])
        self.refused('placement must be beside or below', views=[base, dict(section(x=25, direction='vertical'), placement='above')])
        self.refused('title_block must be', title_block={'title': ''})
        self.refused('title_block must be', title_block='custom')
        self.refused('only the default drawing template', template='custom')
        with self.assertRaisesRegex(drawings.NotScripted, 'no complete bounding box'):
            drawings.package_plan('D11a', entry(), [[0, 0, 0], [40, None, 30]])

    def test_a_horizontal_section_line_is_at_the_views_vertical_coordinate(self):
        base = {'type': 'base', 'orientation': 'Front', 'scale': '1:1'}
        plan = self.plan(views=[base, {'type': 'section', 'label': 'B-B', 'line': {'z': 3, 'direction': 'horizontal'}, 'placement': 'below'}])
        step = plan['build'][-1]
        # cut normal Z (2), the line runs along X (0), not vertical, at z = 3, placed in the 'below' slot.
        self.assertEqual(step[:6], ('Section', 'B', 2, 0, False, 3.0))
        self.assertEqual(step[6:], drawings.SLOTS['section-below'])

    def test_title_block_fields_become_custom_properties(self):
        plan = self.plan(title_block={'title': 'D04A', 'designer': 'VOL', 'revision': 'A'})
        self.assertEqual(plan['title'], [('Title', 'D04A'), ('DrawnBy', 'VOL'), ('Revision', 'A')])

    def test_views_follow_the_booklet_names_through_the_mapping(self):
        # Z up: the recipe's Front is *Bottom and its Top is *Front; the others have no SolidWorks view with Z up and are refused as a base view.
        for name, sw_view, up in (('Front', '*Bottom', 2), ('Top', '*Front', 1)):
            plan = self.plan(views=[{'type': 'base', 'orientation': name, 'scale': '2:1'}], dims=False, dimensions=None)
            self.assertEqual(plan['build'][1][:2], ('Base', sw_view))
            self.assertEqual(plan['build'][1][3:5], (0, up))
            self.assertEqual(plan['build'][0][6:], (2.0, 1.0))
        for name in ('Right', 'Back', 'Bottom', 'Left'):
            self.refused('a %s base view needs a rotated view' % name, views=[{'type': 'base', 'orientation': name, 'scale': '1:1'}], dims=False, dimensions=None)

    def test_a_projected_view_wants_the_viewer_on_the_side_its_name_says(self):
        base = {'type': 'base', 'orientation': 'Front', 'scale': '1:1'}
        plan = self.plan(views=[base, {'type': 'projected', 'orientation': 'Bottom'}, {'type': 'projected', 'orientation': 'Left'}], dims=False, dimensions=None)
        bottom, left = plan['build'][2:4]
        # A viewer on the negative side: the third-angle side of it is first (below, to the left).
        self.assertEqual((bottom[:4], left[:4]), (('Projected', 'vertical', 2, -1), ('Projected', 'beside', 0, -1)))
        self.assertEqual(bottom[4:6], drawings.SLOTS['vertical-opposite'])
        self.assertEqual(left[4:6], drawings.SLOTS['beside-opposite'])
        self.refused('needs the direction vertical or beside', views=[base, {'type': 'projected', 'orientation': 'Front'}])


class HappyPathTests(PackageBase):
    def test_d04a_is_drawn_with_everything_read_back(self):
        rows, app, out, entries, run = self.run_package()
        self.assertEqual(len(rows), 1)
        row = rows[0]
        self.assertEqual(row['status'], 'ok', row)
        self.assertEqual(list(row), ['id', 'status', 'error', 'files', 'app', 'version', 'build', 'seconds', 'mitigations', 'setup'])
        self.assertEqual((row['id'], row['error'], row['app'], row['version'], row['build']), ('D11a', '', 'SolidWorks', '2018', '5-0'))
        self.assertEqual(row['files'], D11A_FILES)
        self.assertEqual(row['mitigations'], {})
        self.assertEqual(sorted(p.name for p in out.iterdir()), sorted(D11A_FILES + ['FixtureDrawings.log', 'results.json']))
        self.assertEqual(json.loads((out / 'results.json').read_text()), rows)
        for name in D11A_FILES:
            self.assertGreater((out / name).stat().st_size, 0, name)
        log = [e['Err.Description'] for e in entries if e['step'] == 'option']
        self.assertIn('drawing read-back: Drawing View1 40 mm, Drawing View1 30 mm, Drawing View1 5 mm, Drawing View3 25 mm', log)
        self.assertIn('drawing: sheet 0.297x0.21 m, scale 1:1, first angle False', log)
        self.assertIn('drawing: base view Drawing View1 *Bottom looks along Y', log)
        self.assertIn('drawing: vertical view Drawing View3 looks along Z', log)
        self.assertIn('drawing: beside view Drawing View2 looks along X', log)
        self.assertIn('drawing: isometric view Drawing View4 is not axis-aligned', log)
        self.assertIn('drawing: the iso view has its own scale 1:2, set on the view and read back', log)
        self.assertTrue(any(l.startswith('drawing: section view Drawing View5, label A, looks along X') for l in log), log)
        self.assertTrue(any(l.startswith('drawing PDF: D11a.pdf') for l in log))
        self.assertTrue(any(l.startswith('drawing DXF: D11a.dxf') and 'DXF version R2000 (3)' in l for l in log))
        self.assertEqual({e['builder'] for e in entries}, {builder_emitter.BUILDER_VERSION})

    def test_the_call_sequence_and_the_dispatch_contract(self):
        rows, app, out, entries, run = self.run_package()
        names = [c[0] for c in app.calls]
        order = ('OpenDoc6', 'NewDocument', 'GetUserPreferenceInteger', 'GetProperties2', 'SetScale', 'GetProperties2', 'CreateDrawViewFromModelView3',
                 'SelectByID2', 'CreateUnfoldedViewAt3', 'SelectByID2', 'CreateUnfoldedViewAt3', 'CreateDrawViewFromModelView3', 'GetVisibleEntities2',
                 'ActivateView', 'AddDimension2', 'ActivateView', 'CreateLine', 'CreateSectionViewAt5', 'GetSection', 'GetLabel', 'SummaryInfo', 'SaveAs')
        position = names.index('OpenDoc6')
        for member in order:
            position = names.index(member, position) + 1
        # The part is opened silent and read-only (1 + 2); the sheet is set to 1:1 before any view; every dimension is added before the section line.
        self.assertEqual(self.calls(app, 'OpenDoc6')[0][1:], ('D04a.sldprt', 1, 3, ''))
        self.assertEqual(self.calls(app, 'SetScale'), [('SetScale', 1.0, 1.0, False, False)])
        self.assertLess(names.index('SetScale'), names.index('CreateDrawViewFromModelView3'))
        self.assertLess(len(names) - 1 - names[::-1].index('AddDimension2'), names.index('CreateLine'))
        self.assertEqual(self.calls(app, 'CreateDrawViewFromModelView3')[0][1:], ('D04a.sldprt', '*Bottom', 0.34 * 0.297, 0.45 * 0.21, 0.0))
        self.assertEqual(self.calls(app, 'CreateDrawViewFromModelView3')[1][2], '*Isometric')
        self.assertEqual([c[1:] for c in self.calls(app, 'GetUserPreferenceInteger')], [(13, 0), (47, 0)])
        self.assertEqual(self.calls(app, 'SetUserPreferenceInteger'), [])
        saves = [c[1] for c in app.calls if c[0] == 'SaveAs']
        self.assertEqual(saves, D11A_FILES)
        self.assertEqual(len(self.calls(app, 'CloseDoc')), 2)
        for owner, member, args, access in app.dispatch_calls:
            if access == 'method':
                validate_call(owner, member, args)
        # Every new member is one the mock's signature table documents.
        used = {(o, m) for o, m, _, a in app.dispatch_calls if a == 'method'}
        for pair in (('IDrawingDoc', 'CreateSectionViewAt5'), ('ISheet', 'GetProperties2'), ('IView', 'GetSection'), ('IDrSection', 'GetLabel'),
                     ('IModelDocExtension', 'GetUserPreferenceInteger')):
            self.assertIn(pair, used)

    def test_the_section_line_is_drawn_where_the_model_points_land_on_the_sheet(self):
        rows, app, out, entries, run = self.run_package()
        self.assertEqual(rows[0]['status'], 'ok', rows[0])
        line = self.calls(app, 'CreateLine')[0]
        # The base view is placed at (0.34, 0.60) of the 0.297 x 0.21 m sheet with the model box center (x 20 mm) there; the L is 40 mm wide at 1:1, so the
        # line x = 25 mm lands 5 mm right of the view's center, and it runs 10 mm beyond the view's outline (30 mm tall) top and bottom.
        centre_x, centre_y = 0.34 * 0.297, 0.45 * 0.21
        self.assertAlmostEqual(line[1], centre_x + 0.005, places=9)
        self.assertAlmostEqual(line[4], centre_x + 0.005, places=9)
        self.assertAlmostEqual(line[2], centre_y - 0.015 - 0.01, places=9)
        self.assertAlmostEqual(line[5], centre_y + 0.015 + 0.01, places=9)
        self.assertEqual((line[3], line[6]), (0.0, 0.0))
        section = self.calls(app, 'CreateSectionViewAt5')[0]
        self.assertAlmostEqual(section[1], 0.83 * 0.297, places=9)
        self.assertAlmostEqual(section[2], 0.65 * 0.21, places=9)
        self.assertEqual(section[3:], (0.0, 'A', 0, None, 0.0))

    def test_a_two_to_one_base_scale_sets_the_sheet_and_every_view(self):
        steps = {'D11a': entry(views=[{'type': 'base', 'orientation': 'Front', 'scale': '2:1'}, {'type': 'projected', 'direction': 'vertical'},
                                      {'type': 'section', 'label': 'A-A', 'line': {'x': 25, 'direction': 'vertical'}, 'placement': 'beside'}])}
        rows, app, out, entries, run = self.run_package(steps)
        self.assertEqual(rows[0]['status'], 'ok', rows[0])
        self.assertEqual(self.calls(app, 'SetScale'), [('SetScale', 2.0, 1.0, False, False)])
        line = self.calls(app, 'CreateLine')[0]
        self.assertAlmostEqual(line[1], 0.34 * 0.297 + 0.005 * 2, places=9)
        self.assertEqual(rows[0]['mitigations'], {})

    def test_a_title_block_text_is_set_after_the_privacy_blanking_and_read_back(self):
        steps = {'D11a': entry(title_block={'title': 'D04A', 'designer': 'VOL'})}
        rows, app, out, entries, run = self.run_package(steps)
        self.assertEqual(rows[0]['status'], 'ok', rows[0])
        adds = [c for c in app.calls if c[0] == 'Add3']
        blanking = [i for i, c in enumerate(adds) if c[4] == '']
        values = [i for i, c in enumerate(adds) if c[4] in ('D04A', 'VOL')]
        self.assertEqual([adds[i][2] for i in blanking][:4], ['Author', 'Company', 'DrawnBy', 'CheckedBy'])
        self.assertEqual([adds[i][2:5] for i in values], [('Title', 30, 'D04A'), ('DrawnBy', 30, 'VOL')])
        # Add3(name, swCustomInfoText, text, swCustomPropertyReplaceValue).
        self.assertEqual([adds[i][5] for i in values], [2, 2])
        # The non-personal value survives the blanking: it is added after DrawnBy was blanked, and replaces it.
        self.assertGreater(min(values), max(blanking))
        self.assertEqual(len(self.calls(app, 'Get5')), 2)
        self.assertEqual(rows[0]['mitigations'], {})
        log = [e['Err.Description'] for e in entries]
        self.assertIn('title block: the properties Title, DrawnBy are set, read back, and shown in the title block notes', log)

    def test_the_log_the_zip_and_the_finish_message(self):
        rows, app, out, entries, run = self.run_package()
        self.assertEqual(entries[0]['Err.Description'], 'SolidWorks revision 26.5.0; run folder %s; output folder %s; personal-path check: passed (output folder and run folder)' % (RUN_NAME, OUT_NAME))
        archive = out.parent / (OUT_NAME + '.zip')
        self.assertTrue(archive.is_file())
        with zipfile.ZipFile(archive) as bundle:
            names = sorted(bundle.namelist())
            self.assertEqual(names, sorted(OUT_NAME + '/' + n for n in D11A_FILES + ['FixtureDrawings.log', 'results.json']))
            self.assertEqual(json.loads(bundle.read(OUT_NAME + '/results.json')), rows)
        finish = self.finish
        self.assertEqual(finish.splitlines()[0], '1 drawing: 1 made, 0 failed, 0 not scripted, 0 skipped (details in FixtureDrawings.log).')
        self.assertIn('post this zip in your builder thread, or send it to Dutchy in a Discord direct message:', finish)
        self.assertTrue(finish.endswith(str(archive)))
        self.assertNotIn('licen', finish.lower())
        # Nothing private: no drive path, no user name, anywhere in what is zipped.
        text = (out / 'FixtureDrawings.log').read_text()
        self.assertNotIn(self.temp.name, text)
        self.assertNotIn('FixtureBuilder.log', text)

    def test_the_output_folder_is_new_and_the_run_folder_is_never_touched(self):
        rows, app, out, entries, run = self.run_package()
        self.assertEqual(out.parent, run.parent)
        self.assertEqual(tree(run), self.before)
        # A second run on the same folder takes -2: nothing is reused or deleted.
        scope = self.twin()
        app2 = sw.Application('26.5.0')
        app2.sheet_space_views = True
        sw.prepare_drawing_models(app2, ALL_DESIGNS, ['D04a'])
        scope['run'](app2, run, output=run.parent)
        self.assertTrue((run.parent / (OUT_NAME + '-2')).is_dir())
        self.assertTrue((run.parent / (OUT_NAME + '-2.zip')).is_file())
        self.assertTrue((run.parent / OUT_NAME).is_dir())
        self.assertEqual(tree(run), self.before)
        # A taken zip name counts as taken too.
        (run.parent / (OUT_NAME + '-3.zip')).write_text('x')
        app3 = sw.Application('26.5.0')
        app3.sheet_space_views = True
        sw.prepare_drawing_models(app3, ALL_DESIGNS, ['D04a'])
        scope['run'](app3, run, output=run.parent)
        self.assertTrue((run.parent / (OUT_NAME + '-4')).is_dir())

    def test_the_run_is_quiet_about_licences(self):
        for text in self.emitted().values():
            self.assertNotIn('licensed copy', text.lower())
            self.assertNotIn('please use a licensed', text.lower())


class SkipAndIsolationTests(PackageBase):
    def test_a_missing_part_file_is_skipped_never_failed(self):
        rows, app, out, entries, run = self.run_package(parts=())
        self.assertEqual([(r['id'], r['status'], r['error'], r['files']) for r in rows], [('D11a', 'skipped', 'the part file is not in this folder', [])])
        self.assertEqual(self.calls(app, 'OpenDoc6'), [])
        self.assertEqual(self.calls(app, 'NewDocument'), [])
        self.assertEqual(sorted(p.name for p in out.iterdir()), ['FixtureDrawings.log', 'results.json'])
        self.assertEqual(self.finish.splitlines()[0], '1 drawing: 0 made, 0 failed, 0 not scripted, 1 skipped (details in FixtureDrawings.log).')

    def test_a_model_the_builder_does_not_make_is_not_scripted_with_that_reason(self):
        steps = {'D10a': entry(model='F04z'), 'D11a': entry(), 'D12a': entry(model='D06z'), 'D19a': entry(model='F10z', parts_list={'placement': 'top_right'})}
        rows, app, out, entries, run = self.run_package(steps)
        self.assertEqual([(r['id'], r['status'], r['error']) for r in rows],
                         [('D10a', 'not_scripted', 'drawing: the model F04z is not a SolidWorks builder recipe'), ('D11a', 'ok', ''),
                          ('D12a', 'not_scripted', 'drawing: the model D06z is not a SolidWorks builder recipe'),
                          ('D19a', 'not_scripted', 'drawing: the model F10z is not a SolidWorks builder recipe, and the drawing needs a parts list, which is only scripted for an assembly the builder makes')])
        self.assertEqual(len(self.calls(app, 'NewDocument')), 1)
        self.assertEqual(sorted(p.name for p in out.iterdir()), sorted(D11A_FILES + ['FixtureDrawings.log', 'results.json']))

    def test_a_step_that_cannot_be_scripted_says_why_and_draws_nothing(self):
        steps = {'D11a': entry(parts_list={'placement': 'top_right'})}
        rows, app, out, entries, run = self.run_package(steps)
        self.assertEqual([(r['status'], r['error'], r['files']) for r in rows], [('not_scripted', 'drawing: a parts list needs an assembly, and the model D04a is a part', [])])
        self.assertEqual(self.calls(app, 'OpenDoc6'), [])
        self.assertEqual(sorted(p.name for p in out.iterdir()), ['FixtureDrawings.log', 'results.json'])

    def test_a_failing_step_is_isolated_and_names_the_step_and_the_call_inputs(self):
        steps = {'D11a': entry(), 'D13a': entry(model='D04z')}
        original = sw.Application.OpenDoc6

        def open_doc(app, path, typ, options, config, errors, warnings):
            if Path(path).name == 'D04a.sldprt':
                errors.value = 2
                return None
            return original(app, path, typ, options, config, errors, warnings)
        rows, app, out, entries, run = self.run_package(steps, parts=('D04a', 'D04z'), patches=[(sw.Application, 'OpenDoc6', open_doc)])
        self.assertEqual([(r['id'], r['status']) for r in rows], [('D11a', 'failed'), ('D13a', 'ok')])
        self.assertIn('D11a: run_quiet OpenDoc6', rows[0]['error'])
        self.assertIn('SolidWorks OpenDoc6 error 2 opening the drawing model', rows[0]['error'])
        self.assertEqual(rows[0]['files'], [])
        self.assertEqual(rows[1]['files'], ['D13a.slddrw', 'D13a.pdf', 'D13a.dxf'])
        self.assertFalse((out / 'D11a.pdf').exists())
        self.assertTrue((out / 'D13a.pdf').is_file())
        self.assertEqual(self.finish.splitlines()[0], '2 drawings: 1 made, 1 failed, 0 not scripted, 0 skipped (details in FixtureDrawings.log).')


class KnobTests(PackageBase):
    """One knob per ladder rung: the mitigation that answers it, or the precise failure that names the step and the call inputs."""

    def ok(self, steps=None, **flags):
        rows, app, out, entries, run = self.run_package(steps, **flags)
        self.assertEqual(rows[0]['status'], 'ok', rows[0])
        self.assertEqual(tree(run), self.before)
        return rows[0], app, out, entries

    def failed(self, text, steps=None, **flags):
        rows, app, out, entries, run = self.run_package(steps, **flags)
        row = rows[0]
        self.assertEqual(row['status'], 'failed', row)
        self.assertRegex(row['error'], re.compile(text, re.I))
        self.assertEqual(row['files'], [])
        # A failed drawing leaves none of its files behind, and the run folder is as it was.
        self.assertEqual([p.name for p in out.iterdir() if p.name.startswith('D11a')], [])
        self.assertEqual(tree(run), self.before)
        self.assertEqual(len(app.file_docs) + len(app.open_docs), 0, 'every document is closed')
        return row, app, out, entries

    def test_a_projected_view_on_the_wrong_axis_is_deleted_and_placed_on_the_opposite_side(self):
        row, app, out, entries = self.ok(projection_wrong_side=True)
        self.assertEqual(row['mitigations'], {'drawing-projection-opposite-side': {'count': 2, 'primary_failed': 2, 'fallback_ok': 2}})
        self.assertEqual(len(self.calls(app, 'CreateUnfoldedViewAt3')), 4)
        self.assertEqual(len(self.calls(app, 'DeleteSelection2')), 2)
        positions = [c[1:3] for c in self.calls(app, 'CreateUnfoldedViewAt3')]
        w, h = 0.297, 0.21
        self.assertEqual(positions, [(0.57 * w, 0.45 * h), (0.10 * w, 0.45 * h), (0.34 * w, 0.80 * h), (0.34 * w, 0.12 * h)])
        log = ' '.join(e['Err.Description'] for e in entries)
        self.assertIn('deleting it and projecting on the opposite side', log)

    def test_a_projected_view_that_is_wrong_on_both_sides_fails(self):
        self.failed(r'The beside view looks along Z, not X \(viewer side 1\), on either side of the base view: projected from Drawing View1 at\(m\)=0\.0297,0\.0945',
                    projection_both_wrong=True)

    def test_a_first_angle_template_puts_the_views_on_the_other_side_and_the_macro_moves_them(self):
        # The views look along the same axes, but with the viewer on the wrong side (the Top view would be a Bottom view): the sign is checked too.
        row, app, out, entries = self.ok(first_angle=True)
        self.assertEqual(row['mitigations'], {'drawing-projection-opposite-side': {'count': 2, 'primary_failed': 2, 'fallback_ok': 2}})
        self.assertIn('first angle True', ' '.join(e['Err.Description'] for e in entries))
        self.assertEqual(len(self.calls(app, 'DeleteSelection2')), 2)

    def test_a_base_view_with_z_pointing_down_fails_on_the_sign(self):
        self.failed(r"The base view \*Bottom does not show the recipe's orientation: model \+X runs right on the sheet \(x component 1\) and model \+Z runs down \(y component -1\)",
                    base_view_upside_down=True)

    def test_a_view_local_transform_is_mapped_from_the_outline(self):
        normal, app0, out0, entries0 = self.ok()
        row, app, out, entries = self.ok(view_local_transform=True)
        self.assertEqual(row['mitigations'], {'drawing-section-outline-fit': {'count': 1, 'primary_failed': 1, 'fallback_ok': 1}})
        # The outline fit puts the line where the true transform does.
        for a, b in zip(self.calls(app0, 'CreateLine')[0][1:], self.calls(app, 'CreateLine')[0][1:]):
            self.assertAlmostEqual(a, b, places=9)
        log = [e['Err.Description'] for e in entries]
        self.assertTrue(any('mapping from the outline instead' in l and 'scale 1' in l and 'translation' in l for l in log), log)
        self.assertTrue(any('section line mapped through the base view transform' in l for l in [e['Err.Description'] for e in entries0]))

    def test_the_section_line_end_points_are_read_back_and_logged_even_when_they_differ(self):
        row, app, out, entries = self.ok()
        log = [e['Err.Description'] for e in entries]
        self.assertTrue(any(l.startswith('drawing: section line asked at(m)=') and l.endswith(': the same') for l in log), log)
        row, app, out, entries = self.ok(line_points_shifted=True)
        log = [e['Err.Description'] for e in entries]
        self.assertTrue(any(l.startswith('drawing: section line asked at(m)=') and 'DIFFERENT' in l for l in log), log)
        self.assertEqual(row['mitigations'], {})

    def test_the_view_that_cannot_be_deleted_fails_the_opposite_side_rung(self):
        self.failed(r'the view could not be deleted: delete Drawing View2', projection_wrong_side=True, delete_selection_fails=True)

    def test_an_isometric_view_that_is_flat_fails(self):
        self.failed(r'The isometric view is an axis-aligned view \(it looks along Z\): model=D04a\.sldprt view=\*Isometric', iso_axis_aligned=True)

    def test_every_section_failure_names_the_inputs(self):
        inputs = r'section A line\(m\)=0\.10598,0\.0695 to 0\.10598,0\.1195 in Drawing View1, cut normal X, view at\(m\)=0\.24651,0\.1365'
        self.failed(r'CreateSectionViewAt5 returned no view: ' + inputs, section_returns_nothing=True)
        self.failed(r'The section view Drawing View5 looks along Y, not along the cut normal X: ' + inputs, section_wrong_axis=True)
        self.failed(r"The section view reads back the label 'B', not 'A': " + inputs, section_label_wrong=True)
        self.failed(r'IView\.GetSection returned no section data for the new view: ' + inputs, section_no_data=True)

    def test_a_section_line_that_is_not_left_selected_is_selected_again(self):
        row, app, out, entries = self.ok(section_line_unselected=True)
        self.assertEqual(row['mitigations'], {'drawing-section-line-reselect': {'count': 1, 'primary_failed': 1, 'fallback_ok': 1}})

    def test_a_section_line_that_cannot_be_selected_fails(self):
        def refuse(app):
            def select(feature, append, data):
                app.record('Select4', feature.kind, append, 0)
                return False
            patcher = patch.object(sw.Feature, 'Select4', select)
            patcher.start()
            self.addCleanup(patcher.stop)
        self.failed(r'The section line could not be selected: section A', section_line_unselected=True, before=refuse)

    def test_the_title_block_that_does_not_show_the_text_is_logged_as_property_only(self):
        steps = {'D11a': entry(title_block={'designer': 'VOL'})}
        for mode in ('unlinked', 'absent'):
            with self.subTest(title_block=mode):
                row, app, out, entries = self.ok(steps, title_block=mode)
                self.assertEqual(row['mitigations'], {'title-block-property-only': {'count': 1, 'primary_failed': 1, 'fallback_ok': 1}})
                log = ' '.join(e['Err.Description'] for e in entries)
                self.assertIn('so it is not claimed as shown', log)
                self.assertNotIn('shown in the title block notes', log)
                # The property is there all the same, read back.
                self.assertEqual(len(self.calls(app, 'Get5')), 1)

    def test_a_title_property_that_reads_back_wrong_fails(self):
        self.failed(r'The title block property reads back .*: property=DrawnBy', {'D11a': entry(title_block={'designer': 'VOL'})}, title_property_unreadable=True)

    def test_a_property_that_cannot_be_set_fails_at_the_blanking_first(self):
        self.failed(r'custom property blanking failed: Author', {'D11a': entry(title_block={'designer': 'VOL'})}, property_error=1)

    def test_the_pdf_and_the_dxf_must_hold_data(self):
        self.failed(r'D11a: PDF file check: the PDF export wrote no data to D11a\.pdf', pdf_missing=True)
        self.failed(r'D11a: PDF file check: the PDF export wrote no data to D11a\.pdf', pdf_empty=True)
        self.failed(r'D11a: DXF file check: the DXF export wrote no data to D11a\.dxf', dxf_missing=True)
        self.failed(r'D11a: DXF file check: the DXF export wrote no data to D11a\.dxf', dxf_empty=True)

    def test_a_dimension_that_measures_differently_or_is_extra_fails_like_d05a(self):
        self.failed(r'measured 22\.000000 mm, not 25 mm: dimension 4 view=Drawing View3 edges=\[.line., .circle.\]', circle_tangent=True)
        self.failed(r"the drawing holds the dimensions \[5\.0, 25\.0, 30\.0, 40\.0, 123\.0\] mm, not the recipe's \[5\.0, 25\.0, 30\.0, 40\.0\] mm", extra_drawing_dimension=True)
        self.failed(r'AddDimension2 returned no dimension: dimension 1 view=Drawing View1', dimension_returns_nothing=True)

    def test_when_select4_fails_the_view_selects_the_entity(self):
        row, app, out, entries = self.ok(select4_fails_for_views=True)
        self.assertEqual(row['mitigations']['drawing-select-entity-via-view'], {'count': 5, 'primary_failed': 5, 'fallback_ok': 5})
        self.assertEqual(len(self.calls(app, 'SelectEntity')), 5)

    def test_a_view_that_is_not_at_the_sheet_scale_is_set_explicitly(self):
        row, app, out, entries = self.ok(view_scale_wrong=True)
        self.assertEqual(row['mitigations'], {'drawing-view-scale-explicit': {'count': 4, 'primary_failed': 4, 'fallback_ok': 4}})
        self.failed(r'The base view scale is 0\.5, not 1, after setting it: model=D04a\.sldprt view=\*Bottom', view_scale_wrong=True, view_scale_stuck=True)

    def test_the_template_standard_units_and_sheet_are_set_when_they_differ_and_read_back(self):
        row, app, out, entries = self.ok(template_standard=1, template_units=3, template_paper=(8, 0.42, 0.297))
        self.assertEqual(row['mitigations'], {'drawing-standard-set': {'count': 1, 'primary_failed': 1, 'fallback_ok': 1},
                                              'drawing-units-set': {'count': 1, 'primary_failed': 1, 'fallback_ok': 1},
                                              'drawing-sheet-size-set': {'count': 1, 'primary_failed': 1, 'fallback_ok': 1}})
        self.assertEqual([c[1:] for c in self.calls(app, 'SetUserPreferenceInteger')], [(13, 0, 2), (47, 0, 0)])
        self.assertEqual(self.calls(app, 'SetProperties2'), [('SetProperties2', 6, 0, 1.0, 2.0, False, 0.297, 0.21, False)])
        self.failed(r'The drawing standard stays 1, not 2, after setting it: preference=13 wanted=2', template_standard=1, preference_set_ignored=True)
        self.failed(r'The sheet size stays 8, not 6, after setting it: PaperSz=6 Width=0\.297 Height=0\.21', template_paper=(8, 0.42, 0.297), paper_set_ignored=True)

    def test_a_sheet_that_does_not_keep_its_scale_fails_and_an_unreadable_one_is_checked_through_the_views(self):
        self.failed(r'The sheet scale reads back 1:2, not 1:1: Numerator=1 Denominator=1', sheet_scale_ignored=True)
        self.failed(r'ISheet\.GetProperties2 returned no sheet properties: PaperSz=6', sheet_properties_unreadable=True)
        steps = {'D11a': entry(sheet=None, orientation=None, standard=None, units=None)}
        row, app, out, entries = self.ok(steps, sheet_properties_unreadable=True)
        self.assertEqual(row['mitigations'], {'drawing-sheet-scale-from-views': {'count': 1, 'primary_failed': 1, 'fallback_ok': 1}})

    def test_an_old_solidworks_is_not_scripted_and_a_part_that_will_not_open_fails(self):
        rows, app, out, entries, run = self.run_package(revision='25.5.0')
        self.assertEqual([(r['status'], r['error']) for r in rows], [('not_scripted', 'needs SolidWorks 2018+')])

    def test_the_failure_row_is_in_results_json_and_the_zip_and_the_log(self):
        rows, app, out, entries, run = self.run_package(section_returns_nothing=True)
        stored = json.loads((out / 'results.json').read_text())
        self.assertEqual(stored, rows)
        self.assertEqual(stored[0]['status'], 'failed')
        failure = next(e for e in entries if e['recipe'] == 'D11a' and 'CreateSectionViewAt5 returned no view' in e['Err.Description'])
        self.assertIn('step_section', failure['step'])
        with zipfile.ZipFile(out.parent / (OUT_NAME + '.zip')) as bundle:
            self.assertNotIn(OUT_NAME + '/D11a.pdf', bundle.namelist())


class ReadOnlyTests(PackageBase):
    def test_a_package_run_never_saves_a_part(self):
        rows, app, out, entries, run = self.run_package()
        self.assertEqual(rows[0]['status'], 'ok', rows[0])
        saved = [c[1] for c in app.calls if c[0] == 'SaveAs']
        self.assertEqual(saved, D11A_FILES)
        self.assertEqual([n for n in saved if n.endswith('.sldprt')], [])
        self.assertEqual(self.calls(app, 'OpenDoc6')[0][3], 3)       # silent + read-only
        self.assertEqual(tree(run), self.before)

    def test_the_mock_refuses_to_save_a_part_that_was_opened_read_only(self):
        app = sw.Application('26.5.0')
        part = Path(self.temp.name) / 'P.sldprt'
        part.write_text('part')
        errors, warnings = sw.Variant(16387, 0), sw.Variant(16387, 0)
        for options, saved in ((1, True), (3, False)):
            model = app.OpenDoc6(str(part), 1, options, '', sw.Variant(16387, 0), sw.Variant(16387, 0))
            app.file_docs.clear()
            errors.value = 0
            result = model.Extension.SaveAs(str(part), 0, 1, None, errors, warnings)
            self.assertEqual((result, errors.value), (True, 0) if saved else (False, 2))


class ReuseTests(unittest.TestCase):
    def test_the_package_reuses_the_builders_drawing_code_by_name(self):
        text = drawings.emit_files(SPEC, None, ALL_DESIGNS)
        vb = text[BAS]
        builder = (DIST / 'FixtureBuilder.bas').read_text()

        def procedure(source, name):
            match = re.search(r'^(?:Public |Private )?(Sub|Function) %s\b.*?^End \1' % name, source, re.M | re.S)
            self.assertIsNotNone(match, name)
            body = re.sub(r'^\d+ ', '', match.group(0), flags=re.M)
            return '\n'.join(l for l in body.splitlines() if not l.strip().startswith('stepLabel = currentIdentity'))
        for name in ('DrawingEdges', 'DimensionPlan', 'PlanSingle', 'PlanDiameter', 'PlanReference', 'RotateToModel', 'AddDrawingDimension', 'DrawingReadBack', 'ExportDrawing', 'ViewDrop',
                     'ViewToModel', 'FlatPoint', 'MatrixPoint', 'MatrixUsable', 'ResolveTemplate', 'BlankProperties', 'SaveFile', 'MakeZip', 'Pick', 'Quote',
                     'RecordMitigation', 'MitigationJson', 'CleanError', 'WriteUtf8', 'ZipPowerShell', 'ZipWithShell'):
            with self.subTest(procedure=name):
                self.assertEqual(procedure(vb, name), procedure(builder, name))
        # The builder's own drawing recipe is not in the package, and the builder's log name is not either.
        for name in ('BuildDrawing', 'DrawingView', 'RunDesign', 'AttemptDesign', 'BuildDesign'):
            self.assertNotRegex(vb, r'(?m)^(?:Public |Private )?(?:Sub|Function) %s\b' % name)
        self.assertNotIn('FixtureBuilder.log', vb)
        self.assertNotIn('FixtureBuilder.log', text[TWIN].replace('FixtureBuilder-SolidWorks-', ''))

    def test_the_python_twin_has_the_builders_functions_unchanged(self):
        twin = drawings.emit_files(SPEC, None, ALL_DESIGNS)[TWIN]
        builder = (DIST / 'build_solidworks.py').read_text()
        import ast

        def source(text, name):
            for node in ast.parse(text).body:
                if isinstance(node, ast.FunctionDef) and node.name == name:
                    return ast.dump(node)
        for name in ('drawing_edges', 'dimension_plan', 'drawing_dimension_values', 'drawing_axis', 'view_to_model', 'matrix_point', 'matrix_usable',
                     'resolve_template', 'privacy', 'save', 'property_manager', 'safe_error', 'select', 'check', 'record_mitigation'):
            with self.subTest(function=name):
                self.assertEqual(source(twin, name), source(builder, name))
        # The two methods copied by name from the builder's class.
        self.assertIn('def drawing_dimension(self, view, plan, position, expected, label):', twin)
        self.assertIn('def export_drawing(self, path):', twin)

    def test_the_subset_refuses_a_builder_that_changed_under_it(self):
        text = 'Option Explicit\nPrivate Sub A()\n    x = 1\nEnd Sub\n'
        with self.assertRaisesRegex(ValueError, 'the builder changed'):
            subset.vba_subset(text, ['A'], replace=[('A', 'y = 2', 'z')])
        declarations, copied, seen = subset.vba_subset(text, ['A'], replace=[('A', 'x = 1', 'x = 2')])
        self.assertEqual(copied, {'A': 'Private Sub A()\n    x = 2\nEnd Sub'})


class TwinTests(PackageBase):
    def test_the_vba_calls_are_the_plan_the_python_twin_runs(self):
        table = drawings.package_table(SPEC, None, ALL_DESIGNS)
        self.assertEqual({p: e['state'] for p, e in table.items()}, {p: 'plan' for p in ALL_COMPANIONS})
        vb = self.emitted('spec')[BAS]
        text = re.sub(r'^\d+ ', '', vb, flags=re.M)
        scope = self.twin('spec')
        for index, recipe in enumerate(ALL_COMPANIONS):
            with self.subTest(recipe=recipe):
                plan = table[recipe]['plan']
                body = re.search(r'Private Sub BuildPackage%d\(\)\n(.*?)\nEnd Sub' % index, text, re.S).group(1)
                lines = [l.strip() for l in body.splitlines() if l.strip() and not l.strip().startswith('stepLabel')]
                self.assertEqual(lines, [drawings._vba_call(step[0], step[1:]).strip() for step in [('Start', MODELS[recipe] + plan['extension'], *plan['box'])] + plan['build']])
                self.assertEqual(json.loads(json.dumps(scope['PACKAGE'][recipe]['plan']['build'])), json.loads(json.dumps(plan['build'])))
                title = re.search(r'Private Sub BuildPackageTitle%d\(\)\n(.*?)\nEnd Sub' % index, text, re.S).group(1)
                self.assertEqual([l.strip() for l in title.splitlines() if 'PackageProperty' in l],
                                 [drawings._vba_call('Property', item).strip() for item in plan['title']])
        self.assertEqual({p: e['state'] for p, e in scope['PACKAGE'].items()}, {p: 'plan' for p in ALL_COMPANIONS})

    def test_both_front_ends_make_the_same_api_calls_in_each_step(self):
        vb = re.sub(r'^\d+ ', '', self.emitted()[BAS], flags=re.M)
        twin = self.emitted()[TWIN]
        pairs = (('step_sheet', 'PackageSheet'), ('preference', 'PackageSetting'), ('model_view', 'PackageModelView'), ('projected_view', 'PackageProjectedView'),
                 ('delete_view', 'PackageDeleteView'), ('step_base', 'PackageBase'), ('step_projected', 'PackageProjected'), ('step_iso', 'PackageIso'),
                 ('step_dimension', 'PackageDimension'), ('step_section', 'PackageSection'), ('finish', 'PackageFinish'),
                 ('title_properties', 'PackageProperty'), ('check_scale', 'PackageCheckScale'))
        def vba_members(text):
            lines = [re.sub(r"'.*$", '', re.sub(r'"(?:[^"]|"")*"', '""', line)) for line in text.splitlines()]
            return set(re.findall(r'\.([A-Z]\w+)', '\n'.join(lines)))

        def py_members(text):
            lines = [re.sub(r'#.*$', '', re.sub(r"'(?:[^'\\]|\\.)*'", "''", line)) for line in text.splitlines()]
            return set(re.findall(r'\.([A-Z]\w+)', '\n'.join(lines)))
        for python_name, vba_name in pairs:
            py = re.search(r'    def %s\(.*?(?=\n    def |\n\ndef |\Z)' % python_name, twin, re.S).group(0)
            va = re.search(r'Private (?:Sub|Function) %s\(.*?\nEnd (?:Sub|Function)' % vba_name, vb, re.S).group(0)
            if vba_name == 'PackageProperty':
                va += re.search(r'Private Sub PackageTitleCheck\(.*?\nEnd Sub', vb, re.S).group(0)
            with self.subTest(step=python_name):
                common = {'GetProperties2', 'SetProperties2', 'SetScale', 'GetCurrentSheet', 'GetUserPreferenceInteger', 'SetUserPreferenceInteger', 'ClearSelection2',
                          'CreateDrawViewFromModelView3', 'SelectByID2', 'CreateUnfoldedViewAt3', 'DeleteSelection2', 'GetName2', 'ScaleDecimal', 'UseSheetScale',
                          'ModelToViewTransform', 'ArrayData', 'GetOutline', 'ActivateView', 'CreateLine', 'GetSelectedObjectCount2', 'CreateSelectData', 'Select4',
                          'CreateSectionViewAt5', 'GetSection', 'GetLabel', 'Add3', 'Get5', 'TitleBlock', 'GetNotes', 'GetText', 'SketchManager',
                          'SelectionManager'}
                # (doc.Extension is left out: the twin reaches the custom property manager through the builder's property_manager helper.)
                self.assertEqual(py_members(py) & common, vba_members(va) & common)

    def test_both_front_ends_name_the_same_mitigations_and_messages(self):
        vb = self.emitted()[BAS]
        twin = self.emitted()[TWIN]
        pattern = r'["\'](drawing-[a-z-]+|title-block-property-only)["\']'
        py_names = set(re.findall(pattern, twin))
        vb_names = set(re.findall(pattern, vb))
        # The builder's own D05a rungs come with its code; the package adds these and uses them in both.
        self.assertEqual(py_names, vb_names)
        for name in ('drawing-projection-opposite-side', 'title-block-property-only', 'drawing-view-scale-explicit', 'drawing-select-entity-via-view',
                     'drawing-section-line-reselect', 'drawing-sheet-size-set', 'drawing-sheet-scale-from-views',
                     'drawing-dimension-circle-diameter', 'drawing-dimension-edge-on-circles'):
            self.assertIn(name, py_names)
        for phrase in ('looks along', 'on either side of the base view', 'is an axis-aligned view', 'not along the cut normal', 'reads back the label',
                       'returned no section data', 'could not be deleted', 'is not vertical in the base view', 'is not horizontal in the base view',
                       'even when mapped from it', 'the sheet scale reads back', 'stays', 'after setting it', 'reads back', 'file check',
                       'not claimed as shown', 'so it is not claimed as shown', 'are set and read back'):
            with self.subTest(phrase=phrase):
                self.assertIn(phrase.lower(), vb.lower())
                self.assertIn(phrase.lower(), twin.lower())

    def test_the_vba_data_matches_the_table_for_every_kind_of_entry(self):
        steps = {'D10a': entry(model='F04z'), 'D11a': entry(), 'D13a': entry(model='D04z', parts_list={'placement': 'top_right'})}
        vb = re.sub(r'^\d+ ', '', self.emitted(steps)[BAS], flags=re.M)
        self.assertIn('PackageCount = 3', vb)
        self.assertIn('Case 0: PackageId = "D10a"', vb)
        self.assertIn('Case 1: PackageModel = "D04a"', vb)
        self.assertIn('Case 0: PackageState = 1', vb)
        self.assertIn('Case 1: PackageState = 0', vb)
        self.assertIn('Case 0: PackageReason = "drawing: the model F04z is not a SolidWorks builder recipe"', vb)
        self.assertIn('Case 1: BuildPackage1', vb)
        self.assertNotIn('BuildPackage0()', vb)
        self.assertIn('message = "the part file is not in this folder"', vb)
        scope = self.twin(steps)
        self.assertEqual({p: e['state'] for p, e in scope['PACKAGE'].items()}, {'D10a': 'not_scripted', 'D11a': 'plan', 'D13a': 'not_scripted'})
        self.assertEqual(scope['NO_PART'], 'the part file is not in this folder')


class MacroLintTests(PackageBase):
    def macro(self):
        return self.emitted()[BAS]

    def test_the_macro_passes_the_builders_lints(self):
        vb = self.macro()
        lint_vba(vb)
        self.assertEqual(undeclared(vb), [])
        self.assertEqual(undeclared_reads(vb), [])
        self.assertEqual(bare_references(vb), [])
        self.assertIn('Option Explicit', vb)
        self.assertNotRegex(vb, r'ReDim \w+\(0 To -1\)')
        self.assertTrue(vb.startswith('Attribute VB_Name = "FixtureDrawings"\nOption Explicit\n'))

    def test_every_api_call_in_the_macro_is_a_documented_one_with_the_right_arity(self):
        checked = validate_vba_dispatch(self.macro())
        for pair in (('IDrawingDoc', 'CreateSectionViewAt5'), ('ISheet', 'SetProperties2'), ('IView', 'GetSection'), ('IDrSection', 'GetLabel'),
                     ('ITitleBlock', 'GetNotes'), ('INote', 'GetText'), ('ICustomPropertyManager', 'Get5'), ('IModelDocExtension', 'DeleteSelection2'),
                     ('IModelDocExtension', 'GetUserPreferenceInteger'), ('IModelDocExtension', 'SetUserPreferenceInteger'), ('ISketchSegment', 'Select4')):
            with self.subTest(pair=pair):
                self.assertIn(pair, checked)
        with self.assertRaises(AssertionError):
            validate_vba_dispatch(self.macro().replace('drawingInterface.CreateSectionViewAt5(placeX, placeY, 0#, letter, 0, Nothing, 0#)',
                                                       'drawingInterface.CreateSectionViewAt5(placeX, placeY, 0#, letter, 0, Nothing)'))

    def test_the_macro_never_writes_into_the_run_folder_and_opens_parts_read_only(self):
        vb = re.sub(r'^\d+ ', '', self.macro(), flags=re.M)
        self.assertIn('swOpenDocOptions_Silent + swOpenDocOptions_ReadOnly', vb)
        self.assertIn('Private Const swOpenDocOptions_ReadOnly As Long = 2', vb)
        # Every file it saves, exports, deletes or logs goes to `folder` (the new one), never to packageFolder (the run's).
        for line in vb.splitlines():
            if re.search(r'SaveFile|ExportDrawing|WriteUtf8|DeleteFile|Open .* For Append', line) and 'Sub ' not in line and 'Function ' not in line:
                self.assertNotIn('packageFolder', line, line)
        # The run folder's name appears only where a part is looked up or opened, and once where it is set; never next to anything that is written.
        allowed = (r'^NameHold identity & "\.(slddrw|pdf|dxf)", "run folder held user name / profile folder", PersonalNameList\(packageFolder\)$', r'^Private packageFolder As String$' , r'^packageFolder = runFolder$', r'FileExists\(packageFolder & "\\" & PackageModel\(index\) & PackageExtension\(index\)\)',
                   r'OpenDoc6\(packageFolder & "\\" & PackageModel\(index\) & PackageExtension\(index\)', r'^packagePart = packageFolder & "\\" & partFile$')
        for line in vb.splitlines():
            if 'packageFolder' in line:
                self.assertTrue(any(re.search(pattern, line.strip()) for pattern in allowed), line)
        self.assertIn('folder = fs.BuildPath(target, outName)', vb)        # the new folder is in the output root, not beside the run

    def test_the_macro_asks_for_the_folder_and_defaults_to_the_newest_run_under_the_builders_output_root(self):
        vb = re.sub(r'^\d+ ', '', self.macro(), flags=re.M)
        self.assertIn('InputBox("Folder of an earlier Fixture Builder run', vb)
        self.assertIn('target = PackageOutputRoot()', vb)
        self.assertIn('runFolder = PackageNewestRun(target)', vb)
        self.assertIn('GetSetting("DutchmanFixtures", "SolidWorksBuilder", "OutputRoot", "")', vb)
        self.assertIn('"FixtureBuilder-SolidWorks-"', vb)
        self.assertIn('"FixtureDrawings-SolidWorks-" & BUILDER_VERSION', vb)
        self.assertIn('Private Const BUILDER_VERSION As String = "%s"' % builder_emitter.BUILDER_VERSION, vb)
        self.assertIn('Open folder & "\\FixtureDrawings.log" For Append', vb)

    def test_the_python_twin_asks_the_same_questions(self):
        twin = self.emitted()[TWIN]
        self.assertIn("RUN_PREFIX = 'FixtureBuilder-SolidWorks-'", twin)
        self.assertIn("OUTPUT_PREFIX = 'FixtureDrawings-SolidWorks-'", twin)
        self.assertIn('Software\\\\VB and VBA Program Settings\\\\DutchmanFixtures\\\\SolidWorksBuilder', twin)
        self.assertIn("BUILDER_VERSION = %r" % builder_emitter.BUILDER_VERSION, twin)
        compile(twin, '<twin>', 'exec')
        self.assertEqual(drawings._undefined_names(twin), [])

    def test_the_committed_dist_is_what_the_generator_writes(self):
        text = drawings.emit(SPEC)
        for path, content in text.items():
            with self.subTest(path=path):
                self.assertEqual((ROOT / path).read_text(encoding='utf-8'), content)

    def test_the_builder_files_carry_the_version_and_their_hash(self):
        committed = (DIST / 'FixtureBuilder.bas').read_text()
        self.assertIn('Private Const BUILDER_VERSION As String = "%s"' % builder_emitter.BUILDER_VERSION, committed)
        latest = json.loads((DIST / 'latest.json').read_text())
        self.assertEqual(latest['version'], builder_emitter.BUILDER_VERSION)
        self.assertEqual(latest['sha256'], hashlib.sha256(committed.encode('utf-8')).hexdigest())


class BuilderExclusionTests(unittest.TestCase):
    def test_the_builder_never_tries_the_companion_drawings(self):
        # D10a to D18a are in solidworks.json; the builder lists them as not scripted with this reason and never builds them.
        reason = 'made by the drawings package (FixtureDrawings.bas)'
        spec = SPEC
        artifacts = builder_emitter.emit(spec)
        macro = artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        twin = {'__name__': 'twin'}
        with patch.dict(sys.modules, sw.install_pywin32()):
            exec(compile(artifacts['builders/dist/solidworks/build_solidworks.py'], '<twin>', 'exec'), twin)
            designs = twin['DESIGNS']
            self.assertEqual(twin['DRAWINGS_PACKAGE_IDS'], frozenset('D%da' % n for n in range(10, 20)))
            self.assertEqual(twin['DRAWINGS_PACKAGE_REASON'], reason)
            ids = COMPANIONS
            self.assertTrue(all(any(d['id'] == i for d in designs) for i in ids))
            for design in designs:
                if design['id'] in ids:
                    with self.assertRaisesRegex(twin['NotScripted'], re.escape(reason)):
                        twin['preflight'](design)
                    self.assertIn('Case %d: Unsupported = "%s"' % (designs.index(design), reason), macro)
            # And a run builds none of them: not_scripted, no document made for them.
            twin['DESIGNS'] = [d for d in designs if d['id'] in ids]
            app = sw.Application('26.5.0')
            sw.prepare_topology(twin, app)
            with tempfile.TemporaryDirectory(dir=os.environ['TMPDIR']) as output:
                rows = twin['run'](app, output)
            self.assertEqual([(r['id'], r['status'], r['error'], r['files']) for r in rows], [(i, 'not_scripted', reason, []) for i in ids])
            self.assertEqual([c for c in app.calls if c[0] in ('NewDocument', 'OpenDoc6')], [])
        # The package builds only these ids, and the builder's own D05a is still built by the builder.
        self.assertEqual(set(drawings.drawing_package_steps(SPEC)) - twin['DRAWINGS_PACKAGE_IDS'], set())
        self.assertNotIn('D05a', twin['DRAWINGS_PACKAGE_IDS'])
        # The committed macro and Python builder say the same: every companion is listed there as not scripted, with that reason.
        committed = (DIST / 'FixtureBuilder.bas').read_text(encoding='utf-8')
        committed_twin = (DIST / 'build_solidworks.py').read_text(encoding='utf-8')
        self.assertEqual(committed, macro)
        self.assertEqual(committed_twin, artifacts['builders/dist/solidworks/build_solidworks.py'])
        capability = json.loads((DIST / 'capability.json').read_text(encoding='utf-8'))
        for recipe in COMPANIONS:
            self.assertEqual(capability[recipe], {'scripted': False, 'why_not': reason}, recipe)
            self.assertIn('Unsupported = "%s"' % reason, committed)


class DocsTests(unittest.TestCase):
    def test_the_guide_has_the_drawings_package_section_and_the_dist_readme_matches(self):
        docs = (ROOT / 'builders' / 'docs' / 'solidworks.md').read_text(encoding='utf-8')
        self.assertIn('## Drawings package (optional)', docs)
        section = docs[docs.index('## Drawings package (optional)'):]
        section = section[:section.index('\n## ', 5)] if '\n## ' in section[5:] else section
        for text in ('FixtureDrawings.bas', 'main', 'FixtureDrawings-SolidWorks-', 'never changes', 'drawing-projection-opposite-side', 'title-block-property-only',
                     'drawing-view-scale-explicit', 'drawing-select-entity-via-view', 'drawing-section-line-reselect', 'drawing-sheet-size-set', 'drawing-standard-set',
                     'drawing-units-set', 'drawing-sheet-scale-from-views', 'drawing-dimension-circle-diameter', 'drawing-dimension-edge-on-circles',
                     'D10a', 'D11a', 'D12a', 'D13a', 'D14a', 'D15a', 'D16a', 'D17a', 'D18a', 'F04a', 'D06a', 'P03a', 'P03b', 'P07a', 'P08a', 'P06a', 'P06b'):
            with self.subTest(text=text):
                self.assertIn(text, section)
        self.assertRegex(section, r'(?m)^1\. ')
        self.assertRegex(section, r'(?m)^5\. ')
        self.assertIn(builder_emitter.BUILDER_VERSION, docs)
        self.assertNotIn('licensed copy', section.lower())
        self.assertNotIn('nothing private is copied', docs.lower())
        for text in ("keeps SolidWorks' reference to the part file", 'name folders and files, not paths', 'privacy scan', 'Bottom', 'needs a rotated view', 'drawing-section-outline-fit'):
            self.assertIn(text, section)
        self.assertEqual((DIST / 'README.md').read_text(encoding='utf-8'), docs)


# Every dimension of every companion recipe: (value, the view it is made in, the selection), as the mock's model edges allow. The views are the package's
# labels: base = Front (looks along Y), vertical = Top (looks along Z), beside = Right (looks along X). Derived by hand from each part's edges:
# D10a (F04a) is D13a's block and hole, so the same five; D12a (D06a) is the plate on XY with a sloped corner: its 20 along Y is the straight right edge
# (60, 0)-(60, 20), a line in the Right view; its hole's 20 from the left face is read in the Top view.
#   line               a line whose two ends are the recipe's two points (its length);
#   line + circle      an edge and a circle seen face-on: the edge to the circle's center (the hole);
#   line + line        two parallel edges (a shell's outer and inner wall: the wall thickness);
#   circle + circle    two circles seen face-on, center to center (two holes, or the disc and a hole);
#   circle             one circle seen face-on, selected alone: a diameter dimension (the disc, 60);
#   circle + circle    in the Front view for D16's 5: the disc's two rims seen edge-on (they show as two parallel lines).
SELECTIONS = {
    'D10a': [(20, 'base', 'line'), (30, 'beside', 'line'), (10, 'base', 'line'), (10, 'vertical', 'line + circle'), (15, 'vertical', 'line + circle')],
    'D12a': [(60, 'base', 'line'), (40, 'beside', 'line'), (10, 'base', 'line'), (20, 'vertical', 'line + circle'), (20, 'beside', 'line')],
    'D11a': [(40, 'base', 'line'), (30, 'base', 'line'), (5, 'base', 'line'), (25, 'vertical', 'line + circle')],
    'D13a': [(20, 'base', 'line'), (30, 'beside', 'line'), (10, 'base', 'line'), (10, 'vertical', 'line + circle'), (15, 'vertical', 'line + circle')],
    'D14a': [(20, 'base', 'line'), (30, 'beside', 'line'), (10, 'base', 'line'), (10, 'vertical', 'line + circle'), (15, 'vertical', 'line + circle')],
    'D15a': [(60, 'base', 'line'), (40, 'beside', 'line'), (5, 'base', 'line'), (5, 'vertical', 'line + circle'), (10, 'vertical', 'circle + circle'),
             (10, 'vertical', 'circle + circle')],
    'D16a': [(60, 'vertical', 'circle'), (5, 'base', 'circle + circle'), (20, 'vertical', 'circle + circle'), (40, 'vertical', 'circle + circle')],
    'D17a': [(20, 'base', 'line'), (30, 'beside', 'line'), (10, 'base', 'line'), (1.5, 'vertical', 'line + line'), (1.5, 'vertical', 'line + line')],
    'D18a': [(20, 'base', 'line'), (30, 'beside', 'line'), (10, 'base', 'line'), (2, 'vertical', 'line + line'), (2, 'vertical', 'line + line')],
}
RUNGS = {'D16a': {'drawing-dimension-circle-diameter': {'count': 1, 'primary_failed': 1, 'fallback_ok': 1},
                  'drawing-dimension-edge-on-circles': {'count': 1, 'primary_failed': 1, 'fallback_ok': 1}}}


class CompanionRecipeTests(PackageBase):
    def run_one(self, recipe, **flags):
        step = drawings.drawing_package_steps(SPEC)[recipe]
        cuts = []
        original = sw.DrawingDocument.CreateSectionViewAt5

        def section(doc, *args):
            view = original(doc, *args)
            cuts.append(None if view is None else view.section_cut)
            return view
        rows, app, out, entries, run = self.run_package({recipe: step}, parts=(MODELS[recipe],), patches=[(sw.DrawingDocument, 'CreateSectionViewAt5', section)], **flags)
        return rows, app, out, [e['Err.Description'] for e in entries], cuts

    def test_every_companion_recipe_is_drawn_with_everything_read_back(self):
        for recipe in COMPANIONS:
            with self.subTest(recipe=recipe):
                step = drawings.drawing_package_steps(SPEC)[recipe]
                rows, app, out, log, cuts = self.run_one(recipe)
                files = [recipe + e for e in ('.slddrw', '.pdf', '.dxf')]
                # The row has exactly the builder's shape: no `kind` key (the companions are ordinary recipes, like D01 to D09).
                self.assertEqual(len(rows), 1)
                row = rows[0]
                self.assertEqual(row['status'], 'ok', row)
                self.assertEqual(list(row), ['id', 'status', 'error', 'files', 'app', 'version', 'build', 'seconds', 'mitigations', 'setup'])
                self.assertNotIn('kind', row)
                self.assertEqual((row['id'], row['error'], row['files'], row['mitigations']), (recipe, '', files, RUNGS.get(recipe, {})))
                self.assertEqual(sorted(p.name for p in out.iterdir()), sorted(files + ['FixtureDrawings.log', 'results.json']))
                for name in files:
                    self.assertGreater((out / name).stat().st_size, 0, name)
                # Every dimension, in the view and with the selection it is made with, and every one read back at exactly its value.
                found = [re.match(r'drawing dimension ([\d.]+): (\w+) view Drawing View\d+, (.*?), entity coordinates were \w+ coordinates, measured ([\d.]+) mm$', l) for l in log
                         if l.startswith('drawing dimension ')]
                made = [(float(m.group(1)), m.group(2), m.group(3)) for m in found]
                self.assertEqual(made, [(float(v), view, kinds) for v, view, kinds in SELECTIONS[recipe]])
                self.assertEqual([m[0] for m in made], [float(d['value']) for d in step['dimensions']])
                self.assertEqual([float(m.group(4)) for m in found], [float(d['value']) for d in step['dimensions']])      # each one measured exactly its value
                readback = next(l for l in log if l.startswith('drawing read-back: '))
                self.assertEqual(sorted(float(x) for x in re.findall(r' ([\d.]+) mm', readback)), sorted(float(d['value']) for d in step['dimensions']))
                # The section: label A, looking along X (the cut normal), cut at the recipe's x; the iso view at 1:2; the sheet at 1:1 on A4 landscape ISO.
                self.assertTrue(any(l.startswith('drawing: section view Drawing View5, label A, looks along X') for l in log), log)
                self.assertEqual(len(cuts), 1)
                self.assertEqual(cuts[0][0], 0)
                self.assertAlmostEqual(cuts[0][1], float(step['views'][4]['line']['x']), places=6)
                self.assertIn('drawing: the iso view has its own scale 1:2, set on the view and read back', log)
                self.assertIn('drawing: sheet 0.297x0.21 m, scale 1:1, first angle False', log)
                self.assertEqual(self.calls(app, 'SetScale'), [('SetScale', 1.0, 1.0, False, False)])
                self.assertEqual(self.calls(app, 'GetLabel')[0][0], 'GetLabel')
                # Title = "<part> drawing", DrawnBy = "Fixture Builder", read back.
                adds = [c for c in app.calls if c[0] == 'Add3' and c[4] != '']
                self.assertEqual([c[2:5] for c in adds], [('Title', 30, MODELS[recipe] + ' drawing'), ('DrawnBy', 30, 'Fixture Builder')])
                self.assertEqual(len(self.calls(app, 'Get5')), 2)
                self.assertIn('title block: the properties Title, DrawnBy are set, read back, and shown in the title block notes', log)
                self.assertEqual(self.calls(app, 'OpenDoc6')[0][1:], (MODELS[recipe] + '.sldprt', 1, 3, ''))

    def test_each_section_line_goes_through_the_geometry_it_names(self):
        designs = {d['id']: d for d in DESIGNS}
        for recipe in COMPANIONS:
            with self.subTest(recipe=recipe):
                step = drawings.drawing_package_steps(SPEC)[recipe]
                line = step['views'][4]['line']
                design = designs[MODELS[recipe]]
                hole = next((o for o in design['ops'] if o['kind'] == 'hole'), None)
                box = design['expect']['bbox']
                self.assertEqual(line['direction'], 'vertical')
                if recipe in ('D11a', 'D12a'):
                    self.assertEqual(line['x'], hole['at'][0])              # through the hole's center (D06a's: x = 20, the plate's sloped corner is at x = 40..60)
                elif recipe == 'D15a':
                    self.assertEqual(line['x'], hole['at'][0])              # the first column of the 3 x 2 pattern (x = 5, 15, 25)
                elif recipe == 'D16a':
                    self.assertEqual(line['x'], hole['at'][0])              # the hole on the x axis (20, 0)
                elif recipe in ('D10a', 'D13a', 'D14a'):
                    self.assertEqual((line['x'], hole['at'][0]), (0, 0))     # the hole at the center of the block
                else:
                    self.assertEqual(line['x'], (box[0][0] + box[1][0]) / 2)  # the shell's pocket is centered
                self.assertTrue(box[0][0] <= line['x'] <= box[1][0])

    def test_the_edge_on_pair_logs_what_solidworks_reported_so_a_first_real_run_shows_what_happened(self):
        rows, app, out, log, cuts = self.run_one('D16a')
        self.assertEqual(rows[0]['status'], 'ok', rows[0])
        line = next(l for l in log if l.startswith('edge-on circles: '))
        # Each circle's CircleParams raw (center, axis, radius in meters), the selection count and swDimensionType_e of the dimension made (the mock says 3).
        self.assertRegex(line, r'^edge-on circles: circle 1 CircleParams 0, 0, 0, 0, 0, 1, 0\.03; circle 2 CircleParams 0, 0, 0\.005, 0, 0, 1, 0\.03; '
                               r'2 edges selected; dimension type \(swDimensionType_e\) 3$')
        self.assertEqual(len(self.calls(app, 'GetType')), 1)

    def test_an_edge_on_pair_that_measures_wrong_says_so_in_those_words(self):
        rows, app, out, log, cuts = self.run_one('D16a', circle_tangent=True)
        self.assertRegex(rows[0]['error'], r'edge-on circles: SolidWorks measured -55\.000000 mm, not center to center \(5 mm\): ')

    def test_rims_that_come_back_as_lines_are_dimensioned_by_the_ordinary_plan_first(self):
        # Where the disc's rims come back as line edges (the straight projection of the circle), D05a's own plan makes both dimensions: no new form is used.
        rows, app, out, log, cuts = self.run_one('D16a', edge_on_rims_as_lines=True)
        self.assertEqual(rows[0]['status'], 'ok', rows[0])
        made = [(m.group(1), m.group(2), m.group(3)) for m in (re.match(r'drawing dimension ([\d.]+): (\w+) view Drawing View\d+, (.*?), entity', l) for l in log) if m]
        self.assertEqual(made, [('60', 'base', 'line'), ('5', 'base', 'line + line'), ('20', 'vertical', 'circle + circle'), ('40', 'vertical', 'circle + circle')])
        self.assertEqual(rows[0]['mitigations'], {})

    def test_a_circle_axis_that_is_unknown_never_takes_the_new_forms_and_never_costs_an_ordinary_dimension(self):
        # The axis from ICurve.CircleParams has never been checked in the field. Zero or not a unit vector: the ordinary plan still makes every dimension it made
        # before (D11a, D13a to D15a, D17a, D18a all pass), and D16a, which needs the new forms for 60 and 5, fails exactly there.
        for mode in ('zero', 'scaled'):
            for recipe in COMPANIONS:
                with self.subTest(mode=mode, recipe=recipe):
                    rows, app, out, log, cuts = self.run_one(recipe, circle_axis_mode=mode)
                    if recipe == 'D16a':
                        self.assertEqual(rows[0]['status'], 'failed')
                        self.assertRegex(rows[0]['error'], r'no view shows the edges for the 60 dimension between \[-30\.0, 0\.0, 5\.0\] and \[30\.0, 0\.0, 5\.0\]')
                    else:
                        self.assertEqual(rows[0]['status'], 'ok', rows[0])
                        self.assertEqual(rows[0]['mitigations'], {})

    def test_a_disc_diameter_selected_alone_that_comes_out_as_a_radius_fails_the_read_back(self):
        rows, app, out, log, cuts = self.run_one('D16a', single_circle_radius=True)
        self.assertEqual(rows[0]['status'], 'failed')
        self.assertRegex(rows[0]['error'], r'measured 30\.000000 mm, not 60 mm: dimension 1 view=Drawing View3 edges=\[.circle.\]')
        self.assertEqual(rows[0]['files'], [])

    def test_two_edge_on_rims_dimensioned_to_their_gap_instead_of_their_centres_fail_the_read_back(self):
        rows, app, out, log, cuts = self.run_one('D16a', circle_tangent=True)
        self.assertEqual(rows[0]['status'], 'failed')
        self.assertRegex(rows[0]['error'], r'measured -55\.000000 mm, not 5 mm: dimension 2 view=Drawing View1 edges=\[.circle., .circle.\]')

    def test_hole_centres_that_come_out_as_a_gap_fail_the_read_back_like_d05a(self):
        rows, app, out, log, cuts = self.run_one('D15a', circle_tangent=True)
        self.assertEqual(rows[0]['status'], 'failed')
        self.assertRegex(rows[0]['error'], r'measured 3\.000000 mm, not 5 mm: dimension 4 view=Drawing View3 edges=\[.line., .circle.\]')

    def test_the_new_selection_forms_fall_back_through_the_view_when_select4_fails(self):
        rows, app, out, log, cuts = self.run_one('D16a', select4_fails_for_views=True)
        self.assertEqual(rows[0]['status'], 'ok', rows[0])
        self.assertEqual(rows[0]['mitigations']['drawing-select-entity-via-view'], {'count': 7, 'primary_failed': 7, 'fallback_ok': 7})
        self.assertEqual(rows[0]['mitigations']['drawing-dimension-circle-diameter'], {'count': 1, 'primary_failed': 1, 'fallback_ok': 1})

    def test_the_full_set_runs_in_one_pass_and_a_missing_part_skips_only_its_own_drawing(self):
        steps = drawings.drawing_package_steps(SPEC)
        parts = tuple(p for p in MODELS.values() if p != 'P08a')
        rows, app, out, entries, run = self.run_package('spec', parts=parts)
        self.assertEqual([(r['id'], r['status']) for r in rows], [(r, 'skipped' if r == 'D16a' else 'ok') for r in ALL_COMPANIONS])
        self.assertEqual(self.finish.splitlines()[0], '10 drawings: 9 made, 0 failed, 0 not scripted, 1 skipped (details in FixtureDrawings.log).')
        self.assertTrue(all('kind' not in r for r in rows))
        self.assertEqual(set(steps), set(ALL_COMPANIONS))


class MockGeometryTests(unittest.TestCase):
    """What the mock's drawing views show as MODEL EDGES (GetVisibleEntities2 returns edges, not silhouettes), part by part."""

    def edges(self, part, orientation):
        app = sw.Application('26.5.0')
        app.sheet_space_views = True
        wire = sw.part_wire(next(d for d in DESIGNS if d['id'] == part))
        doc = type('Doc', (), {'sheet': type('S', (), {'scale': 1.0})()})()
        view = sw.DrawingView(app, doc, 'V', orientation, wire, (0.1, 0.1))
        return view.GetVisibleEntities2(None, 1)

    def summary(self, part, orientation):
        found = self.edges(part, orientation)
        return sorted((e.kind_of_edge, tuple(round(c * 1000, 6) for p in e.flat_points for c in p)) for e in found)

    def test_a_disc_has_two_rim_circles_and_no_side_edge(self):
        # Top (looks along Z): the rim and six holes; the hole circles at the bottom are the same ones. Front (along Y): the two rims edge-on, and nothing else
        # (the cylinder's side is not an edge; the holes are inside the material).
        top = self.summary('P08a', '*Front')
        self.assertEqual([k for k, _ in top], ['circle'] * 7)
        self.assertEqual(sorted(round(e.circle[6] * 1000, 6) for e in self.edges('P08a', '*Front')), [3.0] * 6 + [30.0])
        front = self.edges('P08a', '*Bottom')
        self.assertEqual(sorted((e.kind_of_edge, e.flat_points[0]) for e in front), [('circle', (0.0, 0.0)), ('circle', (0.0, 0.005))])
        self.assertTrue(all(abs(e.circle[5]) == 1 and e.circle[6] == 0.03 for e in front))   # a circle curve, axis Z, radius 30: the view only draws it as a line

    def test_the_six_holes_are_on_a_circle_of_radius_20(self):
        centres = sorted((round(e.flat_points[0][0] * 1000, 6), round(e.flat_points[0][1] * 1000, 6)) for e in self.edges('P08a', '*Front') if e.circle[6] < 0.01)
        want = sorted((round(20 * math_cos(a), 6), round(20 * math_sin(a), 6)) for a in (k * 60 for k in range(6)))
        self.assertEqual(centres, want)

    def test_a_plate_pattern_has_six_holes_and_a_counterbore_two_circles(self):
        self.assertEqual(sorted(e.flat_points[0] for e in self.edges('P07a', '*Front') if e.kind_of_edge == 'circle'),
                         sorted(((x * 0.001, y * 0.001) for y in (5, 15) for x in (5, 15, 25))))
        self.assertEqual(sorted(round(e.circle[6] * 1000, 6) for e in self.edges('P03b', '*Front') if e.kind_of_edge == 'circle'), [2.5, 4.5])
        self.assertEqual(sorted(round(e.circle[6] * 1000, 6) for e in self.edges('P03a', '*Front') if e.kind_of_edge == 'circle'), [2.5])
        # From below the body hides the counterbore: its rim and its floor ring are not listed, only the hole's own circle at the bottom face.
        self.assertEqual(sorted(round(e.circle[6] * 1000, 6) for e in self.edges('P03b', '*Back') if e.kind_of_edge == 'circle'), [2.5])      # *Back looks up from below
        self.assertEqual(sorted(round(e.circle[6] * 1000, 6) for e in self.edges('P03a', '*Back') if e.kind_of_edge == 'circle'), [2.5])
        self.assertEqual([e for e in self.edges('P03a', '*Bottom') if e.kind_of_edge == 'circle'], [])   # edge-on and inside the material: hidden

    def test_a_shell_shows_its_inside_from_the_open_side_only(self):
        def lines(part, orientation):
            return sorted((tuple(round(c * 1000, 6) for c in p) for e in self.edges(part, orientation) for p in [e.flat_points[0] + e.flat_points[1]]))
        top = lines('P06a', '*Front')
        self.assertEqual(len(top), 8)                  # the outer rectangle and the opening's rim (the floor's edges are the same ones, beneath it)
        self.assertTrue(any(sorted((l[0], l[2])) == [-8.5, -8.5] and sorted((l[1], l[3])) == [-13.5, 13.5] for l in top))      # the rim's left side
        front = lines('P06a', '*Bottom')
        self.assertEqual(len(front), 5)                # the box's four edges and the rim edge at the top; the floor and the inner corners are behind the wall
        self.assertEqual(len(lines('P06a', '*Right')), 5)
        # 2 mm walls: the same edges, the rim 2 mm in.
        self.assertTrue(any(abs(l[0] + 8.0) < 1e-9 for l in lines('P06b', '*Front')))

    def test_f04a_is_p03a_and_d06a_is_a_five_line_plate_with_a_hole(self):
        # F04a: the 20 x 30 centered rectangle extruded 10 with a 5 mm through hole at the center, the same edges as P03a in every view.
        for orientation in ('*Front', '*Top', '*Right', '*Bottom', '*Back'):
            self.assertEqual(self.summary('F04a', orientation), self.summary('P03a', orientation), orientation)
        self.assertEqual(sorted(round(e.circle[6] * 1000, 6) for e in self.edges('F04a', '*Front') if e.kind_of_edge == 'circle'), [2.5])
        # D06a: five profile lines on XY (60 x 40 with the corner cut from (60, 20) to (40, 40)), extruded 10: 5 + 5 + 5 edges, and the 10 mm hole at (20, 20).
        wire = sw.part_wire(next(d for d in ALL_DESIGNS if d['id'] == 'D06a'))
        self.assertEqual(len(wire['segments']), 15)
        self.assertEqual([(tuple(round(c * 1000, 6) for c in centre), round(r * 1000, 6)) for centre, _, r in wire['circles']],
                         [((20.0, 20.0, 10.0), 5.0), ((20.0, 20.0, 0.0), 5.0)])
        top = self.edges('D06a', '*Front')
        self.assertEqual(sorted(e.kind_of_edge for e in top).count('circle'), 1)
        self.assertEqual(sorted(e.kind_of_edge for e in top).count('line'), 5)



def math_cos(degrees):
    import math
    return math.cos(math.radians(degrees))


def math_sin(degrees):
    import math
    return math.sin(math.radians(degrees))


if __name__ == '__main__':
    unittest.main()
