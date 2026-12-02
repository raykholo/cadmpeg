"""Emit the optional SolidWorks drawings package: FixtureDrawings.bas and its Python twin build_solidworks_drawings.py.

A second macro for volunteers who already have a Fixture Builder run: for each companion drawing entry it opens the part
file the builder left in that run's folder, makes a drawing of it, and writes the drawing, a PDF and a DXF into a NEW folder
in the builder's neutral output root (the run folder is never written to; it must itself be neutral, because a part keeps its own
save path and a drawing keeps the part's: see solidworks_privacy.py, which the package shares with the builder). Everything the builder already does and the field has proven (the drawing
edge and dimension code, template lookup, selection ladders, zip, results, logs) is taken from the builder's own runtime by
name (swdrawings_subset.py); what is new here is the widened drawing recipe (views, section, iso, title block, sheet) and the
macro around it.

All reading of the step list is in drawing_package_steps(): the companion drawing recipes D10a..D19a of the SolidWorks spec
(booklet v1.82).
"""
import ast
import builtins
import json
import pathlib
import re

try:
    from . import emit_solidworks as sw
    from . import swdrawings_subset as subset
    from .solidworks_privacy import PERSONAL_PATH_VBA
except ImportError:
    import emit_solidworks as sw
    import swdrawings_subset as subset
    from solidworks_privacy import PERSONAL_PATH_VBA

DIST = 'builders/dist/solidworks/'

# Constants the package adds to the builder's (swconst values, read from the 32.1.0 interop). EXTRA_CONSTANTS are two swUserPreferenceIntegerValue_e
# members the builder does not carry.
PACKAGE_CONSTANTS = {
    'swDetailingNoOptionSpecified': 0,      # swUserPreferenceOption_e
    'swOpenDocOptions_ReadOnly': 2,         # swOpenDocOptions_e
    'swDelete_Absorbed': 2,                 # swDeleteSelectionOptions_e
    'swCustomInfoText': 30,                 # swCustomInfoType_e
    'swCustomPropertyReplaceValue': 2,      # swCustomPropertyAddOption_e
    'swCustomInfoGetResult_NotPresent': 1,  # swCustomInfoGetResult_e (cached 0, resolved 2)
    # The parts list (IView.InsertBomTable4). From the SolidWorks API help (help.solidworks.com, swBOMConfigurationAnchorType_e, swBomType_e,
    # swNumberingType_e): not readable in this lane, so the values are the ones remembered of the swconst interop and are listed as unverified in the audit.
    'swBOMConfigurationAnchor_TopLeft': 1, 'swBOMConfigurationAnchor_TopRight': 2,
    'swBOMConfigurationAnchor_BottomLeft': 3, 'swBOMConfigurationAnchor_BottomRight': 4,
    'swBomType_TopLevelOnly': 2,
    'swNumberingType_Detailed': 1,
}
EXTRA_CONSTANTS = {'swDetailingDimensionStandard': 13, 'swUnitsLinear': 47}

# ---------------------------------------------------------------- the recipe vocabulary

# SolidWorks view -> (the model axis it looks along, its horizontal model axis, its vertical model axis), 0 = X, 1 = Y, 2 = Z. A view the
# drawing shows is checked against this with IView.ModelToViewTransform (drawing_axis), never taken on trust.
SW_VIEW_AXES = {'*Front': (2, 0, 1), '*Back': (2, 0, 1), '*Top': (1, 0, 2), '*Bottom': (1, 0, 2), '*Right': (0, 2, 1), '*Left': (0, 2, 1)}
# The booklet's view names as the recipe means them: world XYZ as written, Z up. SolidWorks keeps the same XYZ, so only a view that shows +Z pointing up
# on the sheet draws the part the way the recipe does: the recipe's Front (looks along +Y: X to the right, Z up) is SolidWorks' *Bottom, and its Top
# (from +Z: X right, Y up) is *Front. SolidWorks' *Top would show +Z pointing DOWN. The recipe's Right, Back, Bottom and Left have no SolidWorks
# standard view with Z up (or the right way round), so as a base view they need a rotated view: precise NotScripted until a recipe needs one.
RECIPE_VIEWS = {'Front': '*Bottom', 'Top': '*Front', 'show_L': '*Bottom'}
ROTATED_VIEWS = ('Right', 'Back', 'Bottom', 'Left')
# A projected view named by the booklet: (the model axis it looks along, the side the viewer is on: +1 / -1 along that axis).
PROJECTED_VIEWS = {'Front': (1, -1), 'Back': (1, 1), 'Top': (2, 1), 'Bottom': (2, -1), 'Right': (0, 1), 'Left': (0, -1)}
STANDARDS = {'ANSI': 1, 'ISO': 2, 'DIN': 3, 'JIS': 4, 'BS': 5, 'GOST': 6, 'GB': 7}      # swDetailingStandard_e
UNITS = {'mm': 0, 'cm': 1, 'm': 2, 'in': 3}                                               # swLengthUnit_e
# swDwgPaperSizes_e and the sheet's size in meters: (size, orientation) -> (enum, width, height). SolidWorks has no portrait A3 and up.
PAPER = {('A4', 'landscape'): (6, 0.297, 0.210), ('A4', 'portrait'): (7, 0.210, 0.297), ('A3', 'landscape'): (8, 0.420, 0.297),
         ('A2', 'landscape'): (9, 0.594, 0.420), ('A1', 'landscape'): (10, 0.841, 0.594), ('A0', 'landscape'): (11, 1.189, 0.841),
         ('Letter', 'landscape'): (0, 0.2794, 0.2159), ('Letter', 'portrait'): (1, 0.2159, 0.2794), ('A', 'landscape'): (0, 0.2794, 0.2159),
         ('A', 'portrait'): (1, 0.2159, 0.2794), ('B', 'landscape'): (2, 0.4318, 0.2794), ('C', 'landscape'): (3, 0.5588, 0.4318),
         ('D', 'landscape'): (4, 0.8636, 0.5588), ('E', 'landscape'): (5, 1.1176, 0.8636)}
# Where each view goes, as fractions of the sheet (x, y from the lower left). The projected views have an opposite side to be placed on
# when the template's projection puts the first one on the wrong axis.
SLOTS = {'base': (0.34, 0.45), 'vertical': (0.34, 0.80), 'vertical-opposite': (0.34, 0.12), 'beside': (0.57, 0.45), 'beside-opposite': (0.10, 0.45),
         'iso': (0.83, 0.20), 'section-beside': (0.83, 0.65), 'section-below': (0.57, 0.12)}
# Title block fields -> the drawing custom property each is written to. A field not listed is written under its own name.
TITLE_PROPERTIES = {'title': 'Title', 'part_number': 'PartNo', 'designer': 'DrawnBy', 'drawn_by': 'DrawnBy', 'checked_by': 'CheckedBy',
                    'company': 'Company', 'author': 'Author', 'description': 'Description', 'revision': 'Revision', 'material': 'Material'}
NO_PART = 'the part file is not in this folder'
# A parts list's placement as the corner of the sheet it goes in: (the table's anchor corner, swBOMConfigurationAnchorType_e; the place as fractions of the
# sheet from its lower left). The table hangs from that corner, 3 percent in from the sheet's edges.
CORNERS = {'top_left': ('swBOMConfigurationAnchor_TopLeft', 1, 0.03, 0.95), 'top_right': ('swBOMConfigurationAnchor_TopRight', 2, 0.97, 0.95),
           'bottom_left': ('swBOMConfigurationAnchor_BottomLeft', 3, 0.03, 0.05), 'bottom_right': ('swBOMConfigurationAnchor_BottomRight', 4, 0.97, 0.05)}
BOM_TEMPLATE = 'bom-standard.sldbomtbt'     # the default BOM table template of the SolidWorks install (lang/<language>/)
# The companion drawing recipes (booklet v1.82); the builder's runtime lists the same ids as DRAWINGS_PACKAGE_IDS and never makes them.
PACKAGE_IDS = frozenset('D%da' % n for n in range(10, 20))


class NotScripted(Exception):
    pass


def drawing_package_steps(spec):
    """{recipe id: drawing op} for every companion drawing recipe (D10a..D19a, each one {type: drawing, model: <part>} op) in the
    SolidWorks spec, in id order. THE ONE PLACE the steps are read (booklet v1.82, PR #411)."""
    steps = {}
    for recipe in sorted(spec['recipes'], key=lambda r: r['id']):
        for variant, body in sorted((recipe.get('variants') or {}).items()):
            recipe_id = recipe['id'] + variant
            if recipe_id not in PACKAGE_IDS:
                continue
            ops = body.get('ops') or []
            if len(ops) != 1 or ops[0].get('type') != 'drawing':
                raise ValueError('%s: a companion drawing recipe is one drawing op, got %d ops' % (recipe_id, len(ops)))
            steps[recipe_id] = dict(ops[0])
    return steps


def _ratio(text):
    match = re.fullmatch(r'\s*(\d+)\s*:\s*(\d+)\s*', str(text))
    if not match or int(match.group(1)) == 0 or int(match.group(2)) == 0:
        raise NotScripted('drawing view: the scale must be written n:m with whole numbers, got %r' % (text,))
    return int(match.group(1)), int(match.group(2))


def assembly_facts(design):
    """None for a part. For an assembly built by the builder: {rows: [[part name, quantity]], components: [[name, low, high, shift]]} (the parts list the
    drawing must show, and each component's box in the assembly with the place of its origin, meters), or NotScripted with the reason when the assembly is
    not one a parts list is read back for: only plain inserts (each file counted), no pattern, mirror, subassembly or suppressed component, every
    component with a pose in the answer key and a box."""
    ops = [o for o in design['ops'] if o['kind'] == 'assembly']
    if not ops:
        return None
    inserts = [o['insert'] for o in ops if 'insert' in o]
    odd = sorted({k for o in ops for k in ('pattern', 'mirror', 'subassembly', 'make_virtual', 'copy_part', 'part_configuration', 'source_edit') if k in o}
                 | ({'suppressed'} if any(o.get('suppressed') for o in ops) else set()))
    if odd or not inserts:
        raise NotScripted('drawing: the parts list of an assembly with %s is not scripted (only plain component inserts are counted)' % (', '.join(odd) or 'no components'))
    parts = {o['build_part']['file']: sw._built_part_box(o['build_part']['ops']) for o in ops if 'build_part' in o}
    poses = {i['path']: i['t'] for i in (design.get('placements') or {}).get('instances', ())}
    counts, components = {}, []
    for insertion in inserts:
        file = insertion.get('file') or insertion.get('assembly') or insertion['recipe']
        counts[file] = counts.get(file, 0) + 1
        if insertion.get('name', file) not in poses or not parts.get(file):
            raise NotScripted('drawing: the component %s of the assembly has no pose or no box known from the recipe, so its edges cannot be checked' % insertion.get('name', file))
        low, high, shift = parts[file][0], parts[file][1], poses[insertion.get('name', file)]
        components.append([file] + [[(low[k] + shift[k]) * 0.001 for k in range(3)], [(high[k] + shift[k]) * 0.001 for k in range(3)], [shift[k] * 0.001 for k in range(3)]])
    if len({c[0] for c in components}) != len(components):
        raise NotScripted('drawing: two components made from one file are not scripted (their edges are told apart by file name)')
    return dict(rows=[[file, count] for file, count in counts.items()], components=components)


def package_plan(part, op, box, assembly=None):
    """The drawing op of one part as the plan both front ends run, or NotScripted with the precise reason. Nothing a plan leaves out is
    silently dropped: every key the entry sets is either planned or refused here."""
    if op.get('type') != 'drawing':
        raise NotScripted('drawing: the entry is not a drawing op')
    if not isinstance(op.get('model'), str):
        raise NotScripted('drawing: the entry names no model')
    if 'sheets' in op:
        raise NotScripted('drawing: several sheets are not scripted yet')
    parts_list = op.get('parts_list')
    if parts_list:
        if assembly is None:
            raise NotScripted('drawing: a parts list needs an assembly, and the model %s is a part' % op['model'])
        if not isinstance(parts_list, dict) or set(parts_list) - {'placement'}:
            raise NotScripted('drawing: a parts list is {placement: <corner>}, got ' + json.dumps(parts_list, sort_keys=True))
        if parts_list.get('placement', 'top_right') not in CORNERS:
            raise NotScripted('drawing: the parts list placement must be one of %s, got %r' % (', '.join(sorted(CORNERS)), parts_list.get('placement')))
    if op.get('template', 'default_metric') != 'default_metric':
        raise NotScripted('drawing: only the default drawing template is implemented, got ' + repr(op.get('template')))
    if not box or any(not isinstance(v, (int, float)) for row in box for v in row):
        raise NotScripted('drawing: %s has no complete bounding box in its expect.json; the drawing views are checked against it' % part)
    low, high = box
    plan = dict(id=part, model=op['model'], box=[list(map(float, low)), list(map(float, high))], build=[], title=[],
                extension='.sldasm' if assembly is not None else '.sldprt')
    standard = units = paper = None
    width = height = 0.0
    if 'standard' in op:
        if op['standard'] not in STANDARDS:
            raise NotScripted('drawing: the standard must be one of %s, got %r' % (', '.join(STANDARDS), op['standard']))
        standard = STANDARDS[op['standard']]
    if 'units' in op:
        if op['units'] not in UNITS:
            raise NotScripted('drawing: the units must be one of %s, got %r' % (', '.join(UNITS), op['units']))
        units = UNITS[op['units']]
    if 'sheet' in op:
        key = (op['sheet'], op.get('orientation', 'landscape'))
        if key not in PAPER:
            raise NotScripted('drawing: SolidWorks has no %s %s sheet in swDwgPaperSizes_e (sheets: %s)' % (key[0], key[1], ', '.join(sorted({'%s %s' % k for k in PAPER}))))
        paper, width, height = PAPER[key]
    elif 'orientation' in op and op['orientation'] != 'landscape':
        raise NotScripted('drawing: an orientation needs a sheet size')
    views = op.get('views') or []
    if not views or views[0].get('type') != 'base':
        raise NotScripted('drawing views: the first view must be the base view, got ' + json.dumps(views[:1], sort_keys=True))
    base = views[0]
    if base.get('orientation') in ROTATED_VIEWS:
        raise NotScripted('drawing views: a %s base view needs a rotated view (SolidWorks has no standard view that shows it with Z up), which is not scripted yet' % base['orientation'])
    if base.get('orientation') not in RECIPE_VIEWS:
        raise NotScripted('drawing views: the base view orientation must be one of %s, got %r' % (', '.join(sorted(RECIPE_VIEWS)), base.get('orientation')))
    numerator, denominator = _ratio(base.get('scale', '1:1'))
    orientation = RECIPE_VIEWS[base['orientation']]
    look, across, up = SW_VIEW_AXES[orientation]
    build = ([('Assembly', assembly['components'])] if assembly is not None else []) + [
             ('Sheet', standard if standard is not None else -1, units if units is not None else -1, paper if paper is not None else -1,
              float(width), float(height), float(numerator), float(denominator)),
             ('Base', orientation, look, across, up) + SLOTS['base']]
    seen = set()
    sections = []
    for view in views[1:]:
        kind = view.get('type')
        if kind != 'iso' and 'scale' in view and _ratio(view['scale']) != (numerator, denominator):
            raise NotScripted('drawing views: a %s view with a scale of its own is not scripted yet (the views follow the base view scale)' % kind)
        if kind == 'projected':
            direction, looks, sign = view.get('direction'), None, 0
            if direction is None and view.get('orientation') in PROJECTED_VIEWS:
                # A projected view named by the booklet's view: the one above or below the base view when it looks along the base view's vertical
                # model axis, the one beside it when along its horizontal axis (Front base: Top is above, Right is to the right), with the side
                # the viewer must be on (checked on the view SolidWorks makes; a first-angle template puts it on the other side).
                looks, sign = PROJECTED_VIEWS[view['orientation']]
                direction = 'vertical' if looks == up else 'beside' if looks == across else None
            if direction not in ('vertical', 'beside'):
                raise NotScripted('drawing views: a projected view needs the direction vertical or beside (or an orientation that is one of the base view\'s neighbors), got '
                                  + json.dumps(view, sort_keys=True))
            if direction in seen:
                raise NotScripted('drawing views: two %s projected views are not scripted' % direction)
            seen.add(direction)
            first_slot, second_slot = SLOTS[direction], SLOTS[direction + '-opposite']
            if sign < 0:
                first_slot, second_slot = second_slot, first_slot     # the third-angle side of a viewer on the negative side
            build.append(('Projected', direction, up if direction == 'vertical' else across, sign) + first_slot + second_slot)
        elif kind == 'iso':
            if 'iso' in seen:
                raise NotScripted('drawing views: two isometric views are not scripted')
            seen.add('iso')
            # The isometric view may have a scale of its own (set on the view and read back; it is not the sheet scale).
            own = _ratio(view['scale']) if 'scale' in view else (numerator, denominator)
            build.append(('Iso', float(own[0]), float(own[1])) + SLOTS['iso'])
        elif kind == 'section':
            sections.append(view)
        elif kind == 'detail':
            raise NotScripted('drawing: detail views are not scripted yet')
        else:
            raise NotScripted('drawing views: the view type %r is not scripted' % (kind,))
    dimensions = op.get('dimensions') or []
    if op.get('dims') and not dimensions:
        raise NotScripted('drawing: the recipe asks for dimensions and lists none')
    if dimensions and not op.get('dims'):
        raise NotScripted('drawing: the entry lists dimensions but dims is not set')
    for dimension in dimensions:
        if dimension.get('type') != 'linear' or not isinstance(dimension.get('value'), (int, float)) or dimension['value'] <= 0:
            raise NotScripted('drawing dimension: only linear dimensions with a positive value are implemented, got ' + json.dumps(dimension, sort_keys=True))
        between = dimension.get('between')
        if not between:
            raise NotScripted('drawing dimension %s: the entry gives no `between` points; a dimension is made between two model points, so it is not scripted without them'
                              % dimension['value'])
        if len(between) != 2 or any(len(p) != 3 or not all(isinstance(v, (int, float)) for v in p) for p in between):
            raise NotScripted('drawing dimension: `between` must be two [x, y, z] points, got ' + json.dumps(dimension, sort_keys=True))
        for point in between:
            if any(not box[0][i] <= point[i] <= box[1][i] for i in range(3)):
                raise NotScripted('drawing dimension %s: the point %s is outside the model box %s' % (dimension['value'], point, box))
        build.append(('Dimension', float(dimension['value']), [float(c) for c in between[0]], [float(c) for c in between[1]]))
    for view in sections:
        line = view.get('line') or {}
        keys = [k for k in 'xyz' if k in line]
        if len(keys) != 1 or not isinstance(line[keys[0]], (int, float)) or line.get('direction') not in ('vertical', 'horizontal'):
            raise NotScripted('drawing section: the line needs one of x, y or z (model millimeters) and a direction vertical or horizontal, got ' + json.dumps(line, sort_keys=True))
        cut_axis = 'xyz'.index(keys[0])
        vertical = line['direction'] == 'vertical'
        # The line is the cut plane (the model axis it names is its normal) seen in the base view: a vertical line sits at a place along the
        # view's horizontal axis, a horizontal one along its vertical axis.
        expected = across if vertical else up
        if cut_axis != expected:
            raise NotScripted('drawing section: in the %s view a %s line is at a %s coordinate (the view runs %s across and %s up), got %s'
                              % (base['orientation'], line['direction'], 'XYZ'[expected].lower(), 'XYZ'[across], 'XYZ'[up], keys[0]))
        if not box[0][cut_axis] <= line[keys[0]] <= box[1][cut_axis]:
            raise NotScripted('drawing section: the line %s = %s is outside the model box %s' % (keys[0], line[keys[0]], box))
        letter = str(view.get('label', 'A-A')).split('-')[0].strip()
        if not re.fullmatch(r'[A-Z]', letter):
            raise NotScripted('drawing section: the label must start with one capital letter (A-A), got %r' % (view.get('label'),))
        placement = view.get('placement', 'beside')
        if placement not in ('beside', 'below'):
            raise NotScripted('drawing section: the placement must be beside or below, got %r' % (placement,))
        build.append(('Section', letter, cut_axis, up if vertical else across, vertical, float(line[keys[0]])) + SLOTS['section-' + placement])
    if parts_list:
        _, anchor, fraction_x, fraction_y = CORNERS[parts_list.get('placement', 'top_right')]
        build.append(('PartsList', anchor, fraction_x, fraction_y, assembly['rows']))
    title = op.get('title_block', 'default')
    if title != 'default':
        if not isinstance(title, dict) or not title or any(not isinstance(k, str) or not isinstance(v, str) or not v.strip() for k, v in title.items()):
            raise NotScripted('drawing: title_block must be "default" or an object of field -> text, got ' + json.dumps(title, sort_keys=True))
        plan['title'] = [(TITLE_PROPERTIES.get(field, field), text) for field, text in title.items()]
    plan['build'] = build
    return plan


def package_table(spec, steps=None, designs=None):
    """{recipe id: {state, reason, plan, model}} in run order: state 'plan' (it is drawn) or 'not_scripted' (the reason says why: the model is not a
    SolidWorks builder recipe, or the entry asks for something the package does not script yet)."""
    steps = drawing_package_steps(spec) if steps is None else steps
    made = {d['id']: d for d in (sw._designs(spec) if designs is None else designs) if d['scripted']}
    table = {}
    for recipe, op in steps.items():
        model = op.get('model')
        if model not in made:
            reason = 'drawing: the model %s is not a SolidWorks builder recipe' % model
            if op.get('parts_list'):
                reason += ', and the drawing needs a parts list, which is only scripted for an assembly the builder makes'
            table[recipe] = dict(state='not_scripted', reason=reason, plan=None, model=model)
            continue
        try:
            design = made[model]
            # A part's drawing is checked against its expect.json box; an assembly has none (expect {}), so its box is the one worked out from its
            # own components' poses (the placement answer, emit_solidworks._derived_placements).
            box = (design.get('expect') or {}).get('bbox') or (design.get('placements') or {}).get('bbox')
            table[recipe] = dict(state='plan', reason='', plan=package_plan(recipe, op, box, assembly_facts(design)), model=model)
        except NotScripted as exc:
            table[recipe] = dict(state='not_scripted', reason=str(exc), plan=None, model=model)
    return table


# ---------------------------------------------------------------- the Python twin

PY_NEW = r'''
SHARED_NOTE = 'in the shared Public Documents folder, which other users of this computer can read'
RUN_PREFIX = 'FixtureBuilder-SolidWorks-'
OUTPUT_PREFIX = 'FixtureDrawings-SolidWorks-'
LOG_FILE = 'FixtureDrawings.log'
PACKAGE_TEXT_STEP = 0.012
SHEET_FALLBACK = (0.297, 0.21)
SECTION_MARGIN = 0.01
SECTION_TOLERANCE = 0.005
NO_PART = @@NO_PART@@
BOM_TEMPLATE = @@BOM_TEMPLATE@@
PACKAGE = @@PACKAGE@@


def axis_text(index):
    return 'XYZ'[index] if 0 <= index < 3 else 'no model axis'


def new_output_folder(parent):
    # Never delete or reuse a folder: take the first free name, -2, -3, ... (a zip of the same name counts as taken).
    base = OUTPUT_PREFIX + BUILDER_VERSION
    parent = pathlib.Path(parent)
    parent.mkdir(parents=True, exist_ok=True)
    number = 1
    while True:
        name = base if number == 1 else '%s-%d' % (base, number)
        if not (parent / (name + '.zip')).exists():
            try:
                (parent / name).mkdir(exist_ok=False)
                return parent / name
            except FileExistsError:
                pass
        number += 1


def log_setup(folder, run_name, revision, personal=False):
    run_name = '(personal, name not logged)' if personal else run_name
    # Folder names only: the zip carries this log, and a full path can carry a person's name.
    entry = dict(time=time.strftime('%Y-%m-%dT%H:%M:%S%z'), builder=BUILDER_VERSION, recipe='setup', step='setup', Erl=0,
                 **{'Err.Number': 0, 'Err.Description': 'SolidWorks revision %s; run folder %s; output folder %s; personal-path check: passed (%s)'
                    % (revision, run_name, folder.name, 'output folder; the run folder is personal, see its option line' if personal
                       else 'output folder and run folder')})
    with (folder / LOG_FILE).open('a', encoding='utf-8') as stream:
        stream.write(dump_json(entry) + '\n')


def output_root():
    """The builder's output root: the launcher's OutputRoot setting when there is one, else the neutral default (Public\\Documents\\FixtureBuilder).
    The old Documents\\FixtureBuilder is never looked in: it is a personal folder."""
    try:
        import winreg
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, r'Software\VB and VBA Program Settings\DutchmanFixtures\SolidWorksBuilder') as key:
            value = winreg.QueryValueEx(key, 'OutputRoot')[0]
            if value:
                return pathlib.Path(value)
    except Exception:
        pass
    return pathlib.Path(default_output_root())


def run_folder_reason(run_dir):
    """'' unless the run folder is not a full path starting with a drive letter, which is refused. A personal run folder is not refused: see
    personal_run_notice. The text never repeats the folder."""
    if personal_why_drive(run_dir):
        return 'The run folder was refused because the folder must be a full path starting with a drive letter. Nothing was drawn.'
    return ''


def move_private(folder, names):
    """Move a private drawing's files out of the zipped output folder into the sibling folder <output folder name>-private (same neutral output root).
    Returns the row's files list: the names with the note that they are on this computer, not in the zip."""
    target = folder.parent / (folder.name + '-private')
    target.mkdir(exist_ok=True)
    for name in names:
        (folder / name).replace(target / name)
    return ['%s (kept in %s, %s; not in the zip and not published)' % (name, target.name, SHARED_NOTE) for name in names]


def personal_run_notice(run_dir):
    """(go, option line). When the run folder is personal (the builder's own rule text, never the path) one OK/Cancel box says which rule fired:
    OK draws (the output still goes to the neutral root and stays private), Cancel or an unattended run draws nothing. ('' line: not personal.)"""
    why = personal_why(str(run_dir))
    if not why:
        return True, ''
    answer = ask_ok_cancel('The run folder looks personal: ' + why + ". Drawings store their part's full path, so these drawings would carry it. "
                           'If you press OK they are drawn and kept private (not published). Press Cancel to draw nothing.')
    if answer is None:
        return False, 'run folder: personal (%s); cancelled (unattended run, not asked)' % why
    return bool(answer), 'run folder: personal (%s); %s' % (why, 'drawing anyway on OK' if answer else 'cancelled')


def model_files():
    """The model file name each drawing needs (one per distinct model), as the run folder must hold them."""
    names = []
    for entry in PACKAGE.values():
        name = str(entry['model']) + (entry['plan']['extension'] if entry['plan'] else '.sldprt')
        if name not in names:
            names.append(name)
    return names


def is_link(path):
    """True for a symbolic link, a junction or any other reparse point (never descended into)."""
    try:
        if os.path.islink(path) or getattr(os.path, 'isjunction', lambda p: False)(path):
            return True
        return bool(getattr(os.lstat(path), 'st_file_attributes', 0) & 0x400)          # FILE_ATTRIBUTE_REPARSE_POINT
    except OSError:
        return False


def folder_listing(folder):
    """(file names, folder names) directly inside folder; both empty when it cannot be listed."""
    try:
        children = list(pathlib.Path(folder).iterdir())
    except OSError:
        return [], []
    return [p.name for p in children if p.is_file()], [p.name for p in children if p.is_dir()]


def held_models(folder):
    """The model files of the package that folder holds, in package order (names compared without regard to case)."""
    have = {name.lower() for name in folder_listing(folder)[0]}
    return [name for name in model_files() if name.lower() in have]


def descend_run_folder(run_dir, hide=False):
    """(folder to draw from, log line). A zip extracted inside a folder of its own name leaves the parts one folder down: when the chosen folder
    holds none of the model files and exactly one folder named like it (or FixtureBuilder-SolidWorks-*) that holds some, that folder is used.
    One level only; a folder that holds parts is never descended from. The line names folders by name only, and not at all (hide) when the
    run folder is personal: a leaf such as "OneDrive - Acme" or another user's name must not reach the log."""
    run_dir = pathlib.Path(run_dir)
    if held_models(run_dir):
        return run_dir, ''
    own = run_dir.name
    named = [n for n in folder_listing(run_dir)[1]
             if (n.lower() == own.lower() or n.lower().startswith(RUN_PREFIX.lower())) and not is_link(run_dir / n)]
    if len(named) != 1 or not held_models(run_dir / named[0]):
        return run_dir, ''
    shown_own, shown_inner = ('(personal, name not logged)',) * 2 if hide else (own, named[0])
    if named[0].lower() == own.lower():
        note = ('run folder: %s holds no part files but one folder of the same name that does (a zip extracted inside a folder of its own name); '
                'drawing from that folder' % shown_own)
    else:
        note = ('run folder: %s holds no part files but one folder, %s, that does (a zip extracted inside another folder); '
                'drawing from that folder' % (shown_own, shown_inner))
    return run_dir / named[0], note


def holds_text(folder):
    """What the run folder holds, in counts and model file names only (never a path), for a run with a skipped drawing."""
    files, folders = folder_listing(folder)
    held = held_models(folder)
    wanted = model_files()
    shown = ', '.join(held) if held else ', '.join(wanted[:2] + ['...'])
    return ('run folder holds %d of the %d model files (%s); it holds %d folder%s and %d other file%s'
            % (len(held), len(wanted), shown, len(folders), '' if len(folders) == 1 else 's', len(files) - len(held),
               '' if len(files) - len(held) == 1 else 's'))


def check_drawing_template(app):
    """The drawing template is the only one the package uses (a drawing keeps the path of its template and sheet format)."""
    try:
        path = resolve_template(app, 'drawing')
    except TemplateError:
        raise                 # no template and no built-in way to make a document: the run stops at once, with what to do
    except Exception:
        return                # any other failure is reported by the drawing that needs it, as before
    if path in BUILTIN_TEMPLATES:
        return
    reason = personal_template_reason('drawing', path)
    if reason:
        raise PersonalPathError(reason)


def newest_run(root):
    """The newest FixtureBuilder-SolidWorks-* folder under root, or None."""
    try:
        runs = [p for p in pathlib.Path(root).iterdir() if p.is_dir() and p.name.startswith(RUN_PREFIX)]
    except OSError:
        return None
    return max(runs, key=lambda p: p.stat().st_mtime, default=None)


def finish_message(rows, zip_path, zip_made=True, folder=None):
    """The outcome and the next step, in plain words. If the zip could not be made, the person is told to zip the folder by hand."""
    def count(status):
        return sum(1 for row in rows if row['status'] == status)
    counts = ('%d drawing%s: %d made, %d failed, %d not scripted, %d skipped (details in FixtureDrawings.log).'
              % (len(rows), '' if len(rows) == 1 else 's', count('ok'), count('failed'), count('not_scripted'), count('skipped')))
    counts += emptied_line()
    kept = [row['id'] for row in rows if row.get('private')]
    if kept:
        counts += ("\n%d drawing%s (%s) %s in the folder %s-private, %s; %s not in the zip and not published. %s a personal name or path (the run folder is personal, as you agreed)."
                   % (len(kept), '' if len(kept) == 1 else 's', ', '.join(kept), 'is' if len(kept) == 1 else 'are', pathlib.PurePath(str(zip_path)).name[:-4],
                      SHARED_NOTE, 'it is' if len(kept) == 1 else 'they are', 'It carries' if len(kept) == 1 else 'They carry'))
    if not private_run: counts = counts.replace('(the run folder is personal, as you agreed)', '(see the privacy option lines)')
    counts += '\nThe drawings package reads the builder run folder, so keep that folder.'
    if private_stuck:
        return counts + ('\nThe zip was not made because kept in place, not zipped: could not move to the -private folder (see the row error): %s; nothing was sent.'
                         % ', '.join(private_stuck)) + ' There is no file to attach: tell Dutchy what this box says.'
    if sweep_failed:
        return counts + '\nThe zip was not made because the output folder could not be checked; nothing was sent. There is no file to attach: tell Dutchy what this box says.'
    if zip_made and kept and not any(row['status'] == 'ok' and not row.get('private') for row in rows):
        return counts + '\nNothing else needs posting: the zip holds only results.json and the log, which hold no path, and it is the only file to send.\n' + ATTACH_LINE + '\n' + str(zip_path)
    if zip_made:
        return counts + '\n' + ATTACH_LINE + '\n' + str(zip_path)
    return (counts + '\nThe zip could not be made (the reason is in FixtureDrawings.log and %s-zip-error.txt).\n'
            'Next: right-click this folder, choose Send to > Compressed (zipped) folder, and post that zip in your builder thread or send it to Dutchy in a Discord direct message:\n%s'
            % (folder, folder))


def sheet_properties(sheet):
    """ISheet.GetProperties2: [paper size, template, scale numerator, scale denominator, first angle, width, height, same custom property],
    or None when SolidWorks does not give them."""
    try:
        values = list(sheet.GetProperties2() or ())
    except Exception:
        return None
    if len(values) < 7:
        return None
    return values[:7] + [values[7] if len(values) > 7 else False]


def dimension_rung(plan):
    """The mitigation name of a dimension made by one of the two forms D05a's plan does not make ('' for a line, or two references): the
    plan's records carry it (dimension_plan tries D05a's own plan first and these forms only when it finds nothing, so the first way did fail
    when a name is here). One circle seen face-on is selected alone: IModelDoc2.AddDimension2 then adds a diameter dimension. Circles seen
    edge-on (a disc's two rims, which show as two parallel lines) are dimensioned between their centers."""
    return next((r['rung'] for r in plan if r.get('rung')), '')


def last_dimension_type(view):
    """swDimensionType_e of the view's last display dimension (IDisplayDimension.GetType), for the log; never a failure on its own."""
    try:
        display, last = view.GetFirstDisplayDimension5(), None
        while display is not None:
            last, display = display, display.GetNext3()
        return str(int(last.GetType()))
    except Exception as exc:
        return 'unreadable (%s)' % safe_error(exc)


class PackageBuilder:
    def __init__(self, app, doc, folder, part, box):
        self.app, self.doc, self.folder, self.part, self.box = app, doc, folder, str(part), box
        self.loaded = []
        self.drawing_interface = None
        self.sheet = None
        self.sheet_size = SHEET_FALLBACK
        self.ratio = (1.0, 1.0)
        self.scale_pending = False
        self.views, self.search, self.cache = {}, [], {}
        self.values = []
        self.components = None       # an assembly's components: [{name, low, high, shift}] in meters, from the plan's Assembly step
        self.model = None            # the opened model document (an assembly: its active configuration names the parts list's)

    def log(self, text):
        log_line(self.folder, 'option', text)

    def place(self, fraction_x, fraction_y):
        return fraction_x * self.sheet_size[0], fraction_y * self.sheet_size[1]

    def apply(self, step_):
        getattr(self, 'step_' + step_[0].lower())(*step_[1:])

    def preference(self, label, preference, wanted):
        """A document preference the drawing must have (the standard, the units): read from the template's drawing, set when it differs, read again."""
        global call_inputs
        extension = self.doc.Extension
        call_inputs = 'preference=%d wanted=%d' % (preference, wanted)
        found = extension.GetUserPreferenceInteger(preference, swDetailingNoOptionSpecified)
        if found == wanted:
            return
        mitigation = 'drawing-%s-set' % label
        record_mitigation(mitigation, primary_failed=True, always=True)
        check(extension.SetUserPreferenceInteger(preference, swDetailingNoOptionSpecified, wanted), 'the drawing %s could not be set: %s' % (label, call_inputs))
        again = extension.GetUserPreferenceInteger(preference, swDetailingNoOptionSpecified)
        if again != wanted:
            raise RuntimeError('the drawing %s stays %d, not %d, after setting it: %s' % (label, again, wanted, call_inputs))
        mitigations[mitigation]['fallback_ok'] += 1
        self.log('drawing %s: the template had %d, set to %d' % (label, found, wanted))

    def step_assembly(self, components):
        self.components = [dict(name=c[0], low=tuple(c[1]), high=tuple(c[2]), shift=tuple(c[3])) for c in components]

    def step_sheet(self, standard, units, paper, paper_width, paper_height, numerator, denominator):
        global call_inputs
        drawing = self.drawing_interface = api_interface(self.doc, 'DrawingDoc')
        sheet = self.sheet = check(drawing.GetCurrentSheet(), 'the new drawing has no current sheet')
        if standard >= 0:
            self.preference('standard', swDetailingDimensionStandard, standard)
        if units >= 0:
            self.preference('units', swUnitsLinear, units)
        properties = sheet_properties(sheet)
        if paper >= 0:
            call_inputs = 'PaperSz=%d Width=%g Height=%g' % (paper, paper_width, paper_height)
            check(properties, 'ISheet.GetProperties2 returned no sheet properties: ' + call_inputs)
            if int(properties[0]) != paper:
                record_mitigation('drawing-sheet-size-set', primary_failed=True, always=True)
                # ISheet.SetProperties2 returns nothing (interop 32.1.0, void): it is read back, not checked for a result.
                sheet.SetProperties2(paper, int(properties[1]), float(properties[2]), float(properties[3]), bool(properties[4]), paper_width, paper_height,
                                     bool(properties[7]))
                properties = check(sheet_properties(sheet), 'ISheet.GetProperties2 returned no sheet properties after setting the size: ' + call_inputs)
                if int(properties[0]) != paper:
                    raise RuntimeError('the sheet size stays %d, not %d, after setting it: %s' % (int(properties[0]), paper, call_inputs))
                mitigations['drawing-sheet-size-set']['fallback_ok'] += 1
        if properties is not None:
            self.sheet_size = (float(properties[5]), float(properties[6]))
        call_inputs = 'Numerator=%g Denominator=%g' % (numerator, denominator)
        check(sheet.SetScale(numerator, denominator, False, False), 'ISheet.SetScale(%g, %g) failed: ' % (numerator, denominator) + call_inputs)
        self.ratio = (numerator, denominator)
        properties = sheet_properties(sheet)
        if properties is None:
            # The scale cannot be read from the sheet: every view's own scale is checked instead (and counted once the first one is right).
            record_mitigation('drawing-sheet-scale-from-views', primary_failed=True, always=True)
            self.scale_pending = True
        elif abs(float(properties[2]) * denominator - float(properties[3]) * numerator) > 1e-9:
            raise RuntimeError('the sheet scale reads back %g:%g, not %g:%g: %s' % (float(properties[2]), float(properties[3]), numerator, denominator, call_inputs))
        self.log('drawing: sheet %gx%g m, scale %g:%g, first angle %s' % (self.sheet_size[0], self.sheet_size[1], numerator, denominator,
                                                                           'unknown' if properties is None else bool(properties[4])))

    def check_scale(self, view, label, own=None):
        """The view is at the sheet's scale, or at `own` (a scale the recipe gives that view alone, set on the view and read back)."""
        ratio = own or self.ratio
        want = ratio[0] / ratio[1]
        if abs(float(view.ScaleDecimal) - want) > 1e-9:
            # The sheet scale was set first; a view that still is not at it is given the scale itself.
            if own is None:
                record_mitigation('drawing-view-scale-explicit', primary_failed=True, always=True)
            view.UseSheetScale = 0
            view.ScaleDecimal = want
            if abs(float(view.ScaleDecimal) - want) > 1e-9:
                raise RuntimeError('the %s view scale is %g, not %g, after setting it: %s' % (label, float(view.ScaleDecimal), want, call_inputs))
            if own is None:
                mitigations['drawing-view-scale-explicit']['fallback_ok'] += 1
            else:
                self.log('drawing: the %s view has its own scale %g:%g, set on the view and read back' % (label, ratio[0], ratio[1]))
        if self.scale_pending:
            self.scale_pending = False
            mitigations['drawing-sheet-scale-from-views']['fallback_ok'] += 1

    def model_view(self, orientation, label, x, y, own=None):
        global call_inputs
        self.doc.ClearSelection2(True)
        call_inputs = 'model=%s view=%s at(m)=%g,%g,0' % (pathlib.Path(self.part).name, orientation, x, y)
        view = check(self.drawing_interface.CreateDrawViewFromModelView3(self.part, orientation, x, y, 0.0), 'the %s view was not created: %s' % (label, call_inputs))
        self.doc.ClearSelection2(True)
        self.check_scale(view, label, own)
        return view

    def projected_view(self, label, x, y):
        global call_inputs
        base = self.views['base']
        self.doc.ClearSelection2(True)
        call_inputs = 'projected from %s at(m)=%g,%g,0' % (base.GetName2(), x, y)
        check(self.doc.Extension.SelectByID2(base.GetName2(), 'DRAWINGVIEW', 0.0, 0.0, 0.0, False, 0, None, 0),
              'the base view could not be selected to project from: ' + call_inputs)
        view = check(self.drawing_interface.CreateUnfoldedViewAt3(x, y, 0.0, False), 'the %s view was not created: %s' % (label, call_inputs))
        self.doc.ClearSelection2(True)
        self.check_scale(view, label)
        return view

    def view_axis(self, view):
        """The model axis a view looks along, or -1 when it looks along none (a tilted view)."""
        try:
            return drawing_axis(tuple(float(v) for v in view.ModelToViewTransform.ArrayData))
        except RuntimeError:
            return -1

    def delete_view(self, view):
        global call_inputs
        call_inputs = 'delete %s' % view.GetName2()
        self.doc.ClearSelection2(True)
        check(self.doc.Extension.SelectByID2(view.GetName2(), 'DRAWINGVIEW', 0.0, 0.0, 0.0, False, 0, None, 0), 'the view could not be selected to delete it: ' + call_inputs)
        check(self.doc.Extension.DeleteSelection2(swDelete_Absorbed), 'the view could not be deleted: ' + call_inputs)
        self.doc.ClearSelection2(True)

    def view_sign(self, view, axis):
        """Which side of the model the viewer is on along `axis` (+1 or -1): the view's own z axis (toward the viewer) is column 2 of the rotation."""
        return 1 if float(view.ModelToViewTransform.ArrayData[3 * axis + 2]) > 0 else -1

    def step_base(self, orientation, axis, across, up, fraction_x, fraction_y):
        x, y = self.place(fraction_x, fraction_y)
        view = self.model_view(orientation, 'base', x, y)
        found = self.view_axis(view)
        if found != axis:
            raise RuntimeError('the base view %s looks along %s, not %s: %s' % (orientation, axis_text(found), axis_text(axis), call_inputs))
        # The sign, not only the axis: model +across must point to the right on the sheet and model +up must point up (the recipe's Z-up world).
        matrix = [float(v) for v in view.ModelToViewTransform.ArrayData]
        if matrix[3 * across] <= 0.5 or matrix[3 * up + 1] <= 0.5:
            raise RuntimeError('the base view %s does not show the recipe\'s orientation: model +%s runs %s on the sheet (x component %g) and model +%s runs %s (y component %g); '
                               'it must be right and up: %s' % (orientation, axis_text(across), 'right' if matrix[3 * across] > 0 else 'left', matrix[3 * across],
                                                                axis_text(up), 'up' if matrix[3 * up + 1] > 0 else 'down', matrix[3 * up + 1], call_inputs))
        self.views['base'] = view
        self.search.append('base')
        self.log('drawing: base view %s %s looks along %s' % (view.GetName2(), orientation, axis_text(found)))

    def view_ok(self, view, axis, sign):
        found = self.view_axis(view)
        return found == axis and (sign == 0 or self.view_sign(view, axis) == sign)

    def step_projected(self, direction, axis, sign, fraction_x, fraction_y, opposite_x, opposite_y):
        x, y = self.place(fraction_x, fraction_y)
        view = self.projected_view(direction, x, y)
        found = self.view_axis(view)
        if not self.view_ok(view, axis, sign):
            # A first-angle template puts the projected view on the other side: delete it and place it on the opposite side of the base view.
            record_mitigation('drawing-projection-opposite-side', primary_failed=True, always=True)
            self.log('drawing: the %s view %s looks along %s with the viewer on side %s, wanted %s along %s; deleting it and projecting on the opposite side'
                     % (direction, view.GetName2(), axis_text(found), self.view_sign(view, found) if found >= 0 else '?', sign or 'either', axis_text(axis)))
            self.delete_view(view)
            x, y = self.place(opposite_x, opposite_y)
            view = self.projected_view(direction, x, y)
            found = self.view_axis(view)
            if not self.view_ok(view, axis, sign):
                raise RuntimeError('the %s view looks along %s, not %s (viewer side %s), on either side of the base view: %s' % (direction, axis_text(found), axis_text(axis), sign or 'either', call_inputs))
            mitigations['drawing-projection-opposite-side']['fallback_ok'] += 1
        self.views[direction] = view
        self.search.append(direction)
        self.log('drawing: %s view %s looks along %s' % (direction, view.GetName2(), axis_text(found)))

    def step_iso(self, numerator, denominator, fraction_x, fraction_y):
        x, y = self.place(fraction_x, fraction_y)
        view = self.model_view('*Isometric', 'iso', x, y, None if (numerator, denominator) == self.ratio else (numerator, denominator))
        matrix = tuple(float(v) for v in view.ModelToViewTransform.ArrayData)
        check(matrix_usable(matrix), 'the isometric view transform is not a rotation: ' + call_inputs)
        if self.view_axis(view) >= 0:
            raise RuntimeError('the isometric view is an axis-aligned view (it looks along %s): %s' % (axis_text(self.view_axis(view)), call_inputs))
        self.views['iso'] = view
        self.log('drawing: isometric view %s is not axis-aligned' % view.GetName2())

    def step_dimension(self, value, first_mm, second_mm):
        index = len(self.values)
        first, second = (tuple(c * MM for c in point) for point in (first_mm, second_mm))
        chosen = None
        for label in self.search:
            view = self.views[label]
            if label not in self.cache:
                self.cache[label] = drawing_edges(view, self.box, self.components, pathlib.PureWindowsPath(self.part).stem)
            records, drop, space = self.cache[label]
            try:
                plan = dimension_plan(records, flat(first, drop), flat(second, drop))
            except RuntimeError as exc:
                # A view that looks along the line between the two points cannot show it: the next view is tried.
                if 'coincide' not in str(exc):
                    raise
                plan = None
            if plan:
                chosen = (label, view, plan, space)
                break
        if chosen is None and self.components:
            # A pin's seating rim can be hidden by the block. Ask SolidWorks to show hidden edges,
            # then obtain fresh per-component entities; never dimension synthetic geometry.
            for label in self.search:
                view = self.views[label]
                if not view.SetDisplayMode3(False, 1, False, False):
                    continue
                self.cache[label] = drawing_edges(view, self.box, self.components, pathlib.PureWindowsPath(self.part).stem)
                records, drop, space = self.cache[label]
                if near(flat(first, drop), flat(second, drop)):
                    continue
                plan = dimension_plan(records, flat(first, drop), flat(second, drop))
                if plan:
                    chosen = (label, view, plan, space)
                    record_mitigation('drawing-assembly-hidden-edges', primary_failed=True, always=True)
                    self.log('drawing: hidden edges shown for the assembly dimension %g' % value)
                    break
        outlined, outline_used = {}, False
        if chosen is None:
            # The side outline of a cylinder seen across its axis (the 20 mm height of a pin) is a silhouette edge, not a model edge, so no edge list holds it.
            # It is accepted only as ONE straight silhouette edge SolidWorks reports for the view (swViewEntityType_SilhouetteEdge) whose two ends are exactly the
            # dimension's two points (never as one reference of a pair, so a circle whose axis is unknown still gets no new form); the dimension is then still
            # read back at its value. A dimension that no edge or silhouette shows stays a miss.
            for label in self.search:
                view = self.views[label]
                records, drop, space = drawing_edges(view, self.box, self.components, pathlib.PureWindowsPath(self.part).stem, True)
                outlined[label] = records
                outlines = [r for r in records if r.get('silhouette')]
                self.log('drawing: view %s: %d silhouette line%s read (swViewEntityType_SilhouetteEdge)' % (view.GetName2(), len(outlines), '' if len(outlines) == 1 else 's'))
                if not outlines or near(flat(first, drop), flat(second, drop)):
                    continue
                plan = dimension_plan(outlines, flat(first, drop), flat(second, drop))
                if plan and len(plan) == 1 and plan[0].get('silhouette'):
                    chosen, outline_used = (label, view, plan, space), True
                    record_mitigation('drawing-dimension-silhouette-edge', primary_failed=True, always=True)
                    self.log('drawing: the silhouette edge of view %s is the reference for the dimension %g' % (view.GetName2(), value))
                    break
        if chosen is None:
            for label in self.search:
                self.log(drawing_miss(self.views[label], outlined.get(label, self.cache[label][0]), value))
            raise RuntimeError('no view shows the edges for the %g dimension between %s and %s' % (value, first_mm, second_mm))
        label, view, plan, space = chosen
        outline = view.GetOutline()
        position = (max(outline[0], outline[2]) + PACKAGE_TEXT_STEP * (index + 1), max(outline[1], outline[3]) + PACKAGE_TEXT_STEP * (index + 1))
        rung = dimension_rung(plan)
        if rung:
            record_mitigation(rung, primary_failed=True, always=True)
        try:
            measured = self.drawing_dimension(view, plan, position, float(value), 'dimension %d' % (index + 1))
        except RuntimeError as exc:
            found = re.search(r'measured (-?[\d.]+) mm, not', str(exc))
            if rung == 'drawing-dimension-edge-on-circles' and found:
                raise RuntimeError('edge-on circles: SolidWorks measured %s mm, not center to center (%g mm): %s' % (found.group(1), value, exc)) from exc
            raise
        if rung:
            mitigations[rung]['fallback_ok'] += 1
        if outline_used:
            mitigations['drawing-dimension-silhouette-edge']['fallback_ok'] += 1
        if rung == 'drawing-dimension-edge-on-circles':
            # What SolidWorks reported, raw, so a first real run shows what happened: each circle's CircleParams (center, axis, radius), how many
            # edges were selected and the type of the dimension SolidWorks made.
            self.log('edge-on circles: %s; %d edges selected; dimension type (swDimensionType_e) %s' % (
                '; '.join('circle %d CircleParams %s' % (i + 1, ', '.join('%.9g' % v for v in r['raw'])) for i, r in enumerate(plan) if r['kind'] == 'circle'),
                len(plan), last_dimension_type(view)))
        self.values.append(float(value))
        self.log('drawing dimension %g: %s view %s, %s, entity coordinates were %s coordinates, measured %.6f mm'
                 % (value, label, view.GetName2(), ' + '.join(r['kind'] for r in plan), space, measured))

    def step_section(self, letter, cut_axis, line_axis, vertical, coordinate, fraction_x, fraction_y):
        """A section view from a line drawn in the base view, in sheet coordinates: the model points of the line go through the base view's
        ModelToViewTransform (model metres -> sheet metres, scale and position included) and the line is extended past the view's outline."""
        global call_inputs
        doc, drawing = self.doc, self.drawing_interface
        source = self.views['base']
        matrix = tuple(float(v) for v in source.ModelToViewTransform.ArrayData)
        low, high = ([c * MM for c in row] for row in self.box)
        middle = [(low[i] + high[i]) / 2 for i in range(3)]
        outline = [float(v) for v in source.GetOutline()]
        left_edge, right_edge = min(outline[0], outline[2]), max(outline[0], outline[2])
        bottom_edge, top_edge = min(outline[1], outline[3]), max(outline[1], outline[3])
        corners = [(a, b, c) for a in (low[0], high[0]) for b in (low[1], high[1]) for c in (low[2], high[2])]

        def fits(m):
            points = [matrix_point(m, corner) for corner in corners]
            return all(left_edge - SECTION_TOLERANCE <= p[0] <= right_edge + SECTION_TOLERANCE and bottom_edge - SECTION_TOLERANCE <= p[1] <= top_edge + SECTION_TOLERANCE
                       for p in points), points
        fitted, points = fits(matrix)
        if fitted:
            self.log('drawing: section line mapped through the base view transform (the model box lands inside the outline %s)' % mm_list(outline))
        else:
            # The transform does not map model meters to sheet meters (it may be view-local): the mapping is derived from the outline instead. Its rotation
            # is the transform's, its scale the view's own, and its translation puts the model box center at the center of the outline.
            record_mitigation('drawing-section-outline-fit', primary_failed=True, always=True)
            scale = float(source.ScaleDecimal)
            rotated = matrix_point(tuple(matrix[0:9]) + (0.0, 0.0, 0.0, scale), middle)
            translation = ((left_edge + right_edge) / 2 - rotated[0], (bottom_edge + top_edge) / 2 - rotated[1])
            self.log('drawing: the base view transform puts the model box at %s on the sheet, outside the outline %s; mapping from the outline instead: rotation of the '
                     'transform, scale %g (the view\'s), translation %g,%g m' % ([tuple(round(c, 6) for c in p[:2]) for p in points[:2]], mm_list(outline), scale, translation[0], translation[1]))
            matrix = tuple(matrix[0:9]) + (translation[0], translation[1], 0.0, scale)
            fitted, points = fits(matrix)
            if not fitted:
                raise RuntimeError('the model box does not land inside the view outline %s even when mapped from it (corners at %s): the section line cannot be placed'
                                   % (outline, [p[:2] for p in points]))
            mitigations['drawing-section-outline-fit']['fallback_ok'] += 1
        ends = []
        for value in (low[line_axis], high[line_axis]):
            point = list(middle)
            point[cut_axis] = coordinate * MM
            point[line_axis] = value
            ends.append(matrix_point(matrix, point))
        if vertical:
            if abs(ends[0][0] - ends[1][0]) > 1e-9:
                raise RuntimeError('the %s section line is not vertical in the base view (its ends are at x = %g and %g m)' % (letter, ends[0][0], ends[1][0]))
            first, second = (ends[0][0], bottom_edge - SECTION_MARGIN), (ends[0][0], top_edge + SECTION_MARGIN)
        else:
            if abs(ends[0][1] - ends[1][1]) > 1e-9:
                raise RuntimeError('the %s section line is not horizontal in the base view (its ends are at y = %g and %g m)' % (letter, ends[0][1], ends[1][1]))
            first, second = (left_edge - SECTION_MARGIN, ends[0][1]), (right_edge + SECTION_MARGIN, ends[0][1])
        x, y = self.place(fraction_x, fraction_y)
        call_inputs = 'section %s line(m)=%g,%g to %g,%g in %s, cut normal %s, view at(m)=%g,%g' % (letter, first[0], first[1], second[0], second[1],
                                                                                                source.GetName2(), axis_text(cut_axis), x, y)
        check(drawing.ActivateView(source.GetName2()), 'ActivateView failed: ' + call_inputs)
        doc.ClearSelection2(True)
        segment = check(doc.SketchManager.CreateLine(first[0], first[1], 0.0, second[0], second[1], 0.0), 'the section line was not created: ' + call_inputs)
        # The end points as SolidWorks reports them, logged beside the ones asked for (never a failure on its own: it tells whether a view's sketch takes sheet coordinates).
        try:
            start, end = segment.GetStartPoint2(), segment.GetEndPoint2()
            got = (float(start.X), float(start.Y), float(end.X), float(end.Y))
            same = all(abs(a - b) <= 1e-6 for a, b in zip(got, (first[0], first[1], second[0], second[1])))
            self.log('drawing: section line asked at(m)=%s, SolidWorks reports %s: %s' % (mm_list(first + second), mm_list(got), 'the same' if same else 'DIFFERENT (the view sketch does not take sheet coordinates as given)'))
        except Exception as exc:
            self.log('drawing: section line end points could not be read back: ' + safe_error(exc))
        if doc.SelectionManager.GetSelectedObjectCount2(-1) != 1:
            # The new line is normally still selected; when it is not, select it.
            record_mitigation('drawing-section-line-reselect', primary_failed=True, always=True)
            doc.ClearSelection2(True)
            check(segment.Select4(False, doc.SelectionManager.CreateSelectData()), 'the section line could not be selected: ' + call_inputs)
            if doc.SelectionManager.GetSelectedObjectCount2(-1) != 1:
                raise RuntimeError('%d objects are selected, not the one section line: %s' % (doc.SelectionManager.GetSelectedObjectCount2(-1), call_inputs))
            mitigations['drawing-section-line-reselect']['fallback_ok'] += 1
        created = check(drawing.CreateSectionViewAt5(x, y, 0.0, letter, 0, None, 0.0), 'CreateSectionViewAt5 returned no view: ' + call_inputs)
        doc.ClearSelection2(True)
        self.check_scale(created, 'section')
        found = self.view_axis(created)
        if found != cut_axis:
            raise RuntimeError('the section view %s looks along %s, not along the cut normal %s: %s' % (created.GetName2(), axis_text(found), axis_text(cut_axis), call_inputs))
        section = check(created.GetSection(), 'IView.GetSection returned no section data for the new view: ' + call_inputs)
        read = str(section.GetLabel())
        if read.strip().upper() != letter:
            raise RuntimeError('the section view reads back the label %r, not %r: %s' % (read, letter, call_inputs))
        self.views['section'] = created
        self.log('drawing: section view %s, label %s, looks along %s' % (created.GetName2(), read, axis_text(found)))

    def bom_template(self):
        """The BOM table template: bom-standard.sldbomtbt, exactly, from the install's template folder (lang/<language>/). No other file is taken
        instead and the empty path (SolidWorks's own default) is not asked for: a template in a personal folder could put a path in the file, so one
        that is absent or personal fails the drawing precisely. Only the file name is ever logged."""
        try:
            install = pathlib.Path(self.app.GetExecutablePath())
            if install.suffix.lower() == '.exe':
                install = install.parent
            chosen = install / 'lang' / self.app.GetCurrentLanguage() / BOM_TEMPLATE
            found = chosen.is_file()
        except Exception:
            chosen, found = None, False
        if found and personal_template_reason('BOM table', str(chosen)):
            self.log('parts list: the install\'s BOM template %s is in a personal folder and is not used' % BOM_TEMPLATE)
            found = False
        if not found:
            raise RuntimeError('no usable BOM template (%s) outside personal folders' % BOM_TEMPLATE)
        return str(chosen)

    def step_partslist(self, anchor, fraction_x, fraction_y, rows):
        """The parts list: the base view is selected and IView.InsertBomTable4 inserts a top-level BOM table hanging from the recipe's corner of
        the sheet (UseAnchorPoint False, so X and Y are the corner), then the table is read back and must be the assembly's components.
        InsertBomTable4 answers a BomTableAnnotation; RowCount, ColumnCount and Text belong to ITableAnnotation, which is asked for explicitly."""
        global call_inputs
        base = self.views['base']
        x, y = self.place(fraction_x, fraction_y)
        configuration = str(check(self.model.ConfigurationManager.ActiveConfiguration, 'the assembly has no active configuration').Name)
        template = self.bom_template()
        self.doc.ClearSelection2(True)
        call_inputs = 'parts list in %s at(m)=%g,%g anchor %d top level only, configuration %s, template %s' % (
            base.GetName2(), x, y, anchor, configuration, pathlib.PureWindowsPath(template).name)
        check(self.doc.Extension.SelectByID2(base.GetName2(), 'DRAWINGVIEW', 0.0, 0.0, 0.0, False, 0, None, 0),
              'the base view could not be selected for the parts list: ' + call_inputs)
        result = base.InsertBomTable4(False, x, y, anchor, swBomType_TopLevelOnly, configuration, template, False, swNumberingType_Detailed, False)
        self.doc.ClearSelection2(True)
        check(result, 'IView.InsertBomTable4 returned no table: ' + call_inputs)
        self.read_parts_list(api_interface(result, 'TableAnnotation'), rows)

    def read_parts_list(self, table, rows):
        """The table's rows (ITableAnnotation.RowCount, ColumnCount, Text) against the assembly: its header row has PART NUMBER and QTY. columns, and
        each other row is one component and its quantity: every (part name, quantity) of the recipe's assembly, and nothing else. A quantity is a
        whole number written in digits."""
        row_count, column_count = int(table.RowCount), int(table.ColumnCount)
        cells = [[str(table.Text(r, c)).strip() for c in range(column_count)] for r in range(row_count)]
        header = next((r for r in range(row_count) if any(re.fullmatch(r'qty\.?', cell, re.I) for cell in cells[r])), None)
        if header is None:
            raise RuntimeError('the parts list has no header row with a QTY. column in its %d rows and %d columns' % (row_count, column_count))
        name_column = next((c for c in range(column_count) if re.fullmatch(r'part\s*number', cells[header][c], re.I)), None)
        quantity_column = next(c for c in range(column_count) if re.fullmatch(r'qty\.?', cells[header][c], re.I))
        if name_column is None:
            raise RuntimeError('the parts list has no PART NUMBER column (its header reads %s)' % ' | '.join(cells[header]))
        body = [cells[r] for r in range(row_count) if r != header]
        if len(body) != len(rows):
            raise RuntimeError('the parts list has %d rows, the assembly has %d components' % (len(body), len(rows)))
        got = []
        for line in body:
            name = re.sub(r'\.sld(prt|asm)$', '', re.sub(r'<[^>]*>', '', line[name_column]).strip(), flags=re.I).lower()
            if not re.fullmatch(r'[0-9]+', line[quantity_column]):
                raise RuntimeError('the parts list quantity %r of %s is not a whole number' % (line[quantity_column], name))
            got.append((name, int(line[quantity_column])))
        want = sorted((str(name).lower(), int(count)) for name, count in rows)
        if sorted(got) != want:
            raise RuntimeError('the parts list reads %s, not the assembly\'s components %s (part name, quantity)' % (sorted(got), want))
        self.log('drawing parts list: %d rows read back, %s' % (len(body), ', '.join('%s %d' % pair for pair in want)))

    def finish(self):
        """Every display dimension in the drawing, read from the drawing, must be exactly the recipe's."""
        found = drawing_dimension_values(self.drawing_interface)
        want = sorted(round(v, 4) for v in self.values)
        got = sorted(round(value, 4) for _, value in found)
        if got != want:
            raise RuntimeError('the drawing holds the dimensions %s mm, not the recipe\'s %s mm' % (got, want))
        self.log('drawing read-back: %s' % (', '.join('%s %g mm' % pair for pair in found) or 'no dimensions'))

    def title_properties(self, items):
        """The drawing's custom properties from the recipe's title block text, after the privacy blanking, read back; then a look at the title
        block's own notes. Never claims the text is shown on the sheet when the notes do not show it."""
        global call_inputs
        import pythoncom
        from win32com.client import VARIANT
        if not items:
            return
        manager = property_manager(self.doc, '')
        for name, text in items:
            call_inputs = 'property=%s' % name
            if manager.Add3(name, swCustomInfoText, text, swCustomPropertyReplaceValue) != 0:
                raise RuntimeError('the title block property could not be set: ' + call_inputs)
        for name, text in items:
            call_inputs = 'property=%s' % name
            value = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_BSTR, '')
            resolved = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_BSTR, '')
            was_resolved = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_BOOL, False)
            result = manager.Get5(name, False, value, resolved, was_resolved)
            if result == swCustomInfoGetResult_NotPresent or text not in (str(value.value), str(resolved.value)):
                raise RuntimeError('the title block property reads back %r, not %r: %s' % (str(value.value), text, call_inputs))
        shown = False
        try:
            block = self.sheet.TitleBlock
            notes = [str(note.GetText()) for note in (block.GetNotes() or ())] if block is not None else []
        except Exception:
            block, notes = None, []
        if block is not None:
            shown = all(any(text in note for note in notes) for _, text in items)
        if not shown:
            # The properties are set and read back; the sheet's title block does not show their text (no title block, or one that does not link them).
            record_mitigation('title-block-property-only', primary_failed=True, always=True)
            mitigations['title-block-property-only']['fallback_ok'] += 1
            self.log('title block: the properties %s are set and read back; the sheet\'s title block notes do not show their text, so it is not claimed as shown'
                     % ', '.join(name for name, _ in items))
        else:
            self.log('title block: the properties %s are set, read back, and shown in the title block notes' % ', '.join(name for name, _ in items))

    def export_pdf(self, path):
        """Save a copy of the sheet as PDF (the extension picks the format) and check the file."""
        save(self.doc, path)
        set_step('PDF file check')
        if not path.is_file() or path.stat().st_size == 0:
            raise RuntimeError('the PDF export wrote no data to ' + path.name)
        self.log('drawing PDF: %s, %d bytes' % (path.name, path.stat().st_size))


def run(app, run_dir, output=None):
    """Draw every companion entry whose part is in run_dir (a Fixture Builder output folder); the result is a new folder in the output root
    (the builder's: Public\\Documents\\FixtureBuilder unless the launcher's setting says otherwise). Both folders and the drawing template are
    checked for a personal path before SolidWorks is touched; the notice is shown once; the output folder is swept on every way out."""
    run_folder.clear()
    swept.clear()
    run_results.clear()
    emptied_files.clear()
    sweep_failed.clear()
    ansi_skipped.clear()
    root = pathlib.Path(output) if output else output_root()
    run_dir = pathlib.Path(run_dir)
    private_run.clear()
    private_kept.clear()
    name_holds.clear()
    name_found.clear()
    names_allowed.clear()
    private_stuck.clear()
    reason = personal_path_reason(str(root)) or run_folder_reason(run_dir)
    descend_note = ''
    if not reason:
        chosen = run_dir
        run_dir, descend_note = descend_run_folder(chosen, bool(personal_why(str(chosen))))
        if descend_note:
            reason = run_folder_reason(run_dir)         # the folder drawn from is checked exactly as the chosen one
            if personal_why(str(run_dir)):
                descend_note = descend_run_folder(chosen, True)[1]       # a personal run: no folder name in the log
    if reason:
        raise PersonalPathError(reason)
    go, personal_note = personal_run_notice(run_dir)
    if not go:
        raise UserCancelled('Canceled at the run folder notice (%s). Nothing was drawn.' % personal_note)
    private_run[:] = [True] if personal_note.endswith('drawing anyway on OK') else []
    template_cache.clear()
    template_pending.clear()
    template_root[:] = [str(root)]
    check_drawing_template(app)
    go, notice_note = confirm_user_name_notice()
    if not go:
        raise UserCancelled('Canceled at the user name notice; nothing was drawn.')
    readback_state.clear()
    notices[:] = [notice_note]
    toggles = [(swInputDimValOnCreate, False), (swShowErrorsEveryRebuild, False), (swWarnSaveUpdateErrors, False)]
    saved = []
    old_action = app.GetUserPreferenceIntegerValue(swRebuildErrorAction)
    try:
        for key, value in toggles:
            saved.append((key, app.GetUserPreferenceToggle(key)))
            app.SetUserPreferenceToggle(key, value)
        check(app.SetUserPreferenceIntegerValue(swRebuildErrorAction, swContinueResponse_Stop), 'cannot disable rebuild prompt')
        try:
            return run_quiet(app, run_dir, root, descend_note, personal_note)
        finally:
            final_sweep()
    finally:
        app.SetUserPreferenceIntegerValue(swRebuildErrorAction, old_action)
        for key, value in reversed(saved):
            app.SetUserPreferenceToggle(key, value)


def run_quiet(app, run_dir, root, descend_note='', personal_note=''):
    global current_identity, sw_major, api_inputs, call_inputs, mitigations
    api_inputs = call_inputs = ''
    revision = str(app.RevisionNumber())
    parts = revision.split('.')
    major = int(parts[0])
    sw_major = major
    version = str(major + 1992)
    build = '-'.join(re.sub(r'[^0-9A-Za-z_-]', '_', p) for p in parts[1:]) or '0'
    preflight_output(root)
    folder = new_output_folder(root)
    run_folder[:] = [folder]
    swept.clear()
    current_identity = 'setup'
    log_setup(folder, run_dir.name, revision, bool(personal_note))
    for note in template_pending:
        log_line(folder, 'template', note)
    template_pending.clear()
    preflight_run(app, folder, {'drawing'})
    log_line(folder, 'setup', 'template path: neutral')
    if descend_note:
        log_line(folder, 'option', descend_note)
    if personal_note:
        log_line(folder, 'option', personal_note)
    for note in notices:
        log_line(folder, 'setup', note)
    results = []
    run_results[:] = [results]
    write_results(folder, results)
    try:
        for part, entry in PACKAGE.items():
            api_inputs = call_inputs = ''
            mitigations = {}
            current_identity = part
            set_step('preflight')
            start = time.perf_counter()
            row = dict(id=part, status='failed', error='', files=[], app='SolidWorks', version=version, build=build, seconds=0,
                       mitigations=mitigations)
            doc = builder = None
            old_feature_errors = None
            early = []
            try:
                part_file = run_dir / (str(entry['model']) + (entry['plan']['extension'] if entry['plan'] else '.sldprt'))
                if entry['state'] == 'not_scripted':
                    row.update(status='not_scripted', error=entry['reason'])
                elif major < 26:
                    row.update(status='not_scripted', error='needs SolidWorks 2018+')
                elif not part_file.is_file():
                    row.update(status='skipped', error=NO_PART)
                else:
                    plan = entry['plan']
                    template = resolve_template(app, 'drawing')
                    # The part is opened read-only and silent, first, so the new drawing is the active document afterwards; it is closed unsaved.
                    set_step('model open')
                    import pythoncom
                    from win32com.client import VARIANT
                    errors = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
                    warnings = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
                    model = app.OpenDoc6(str(part_file), swDocASSEMBLY if plan['extension'] == '.sldasm' else swDocPART, swOpenDocOptions_Silent + swOpenDocOptions_ReadOnly, '', errors, warnings)
                    if errors.value:
                        raise RuntimeError('SolidWorks OpenDoc6 error %s opening the drawing model' % errors.value)
                    early.append(check(model, 'the drawing model could not be opened').GetTitle())
                    doc = new_document(app, template)
                    if doc is None:
                        raise TemplateError('Template could not be opened. Paths tried: ' + template)
                    log_line(folder, 'option', 'drawing template: ' + (template if template in BUILTIN_TEMPLATES else pathlib.Path(template).name))
                    old_feature_errors = doc.ShowFeatureErrorDialog
                    doc.ShowFeatureErrorDialog = False
                    builder = PackageBuilder(app, doc, folder, part_file, plan['box'])
                    builder.model = model
                    for step_ in plan['build']:
                        builder.apply(step_)
                    builder.finish()
                    privacy(doc)
                    builder.title_properties(plan['title'])
                    private_kept.clear()
                    native, pdf_file, dxf_file = (part + extension for extension in ('.slddrw', '.pdf', '.dxf'))
                    save(doc, folder / native)
                    builder.export_pdf(folder / pdf_file)
                    set_step('dxf export')
                    builder.export_drawing(folder / dxf_file)
                    row.update(status='ok', files=[native, pdf_file, dxf_file])
                    if private_run:
                        for name in (native, pdf_file, dxf_file):
                            name_holds.setdefault(name, 'run folder held user name / profile folder')
                            name_found[name] = list(dict.fromkeys(name_found.get(name, []) + personal_name_list(run_dir)))
            except NotScripted as exc:
                row.update(status='not_scripted', error=safe_error(exc))
            except Exception as exc:
                log_error(folder, exc)
                row.update(status='failed', error=diagnostic_error(exc), files=[])
            finally:
                row['seconds'] = round(time.perf_counter() - start, 4)
                results.append(row)
                write_results(folder, results)
                release_documents(app, folder, row, results, doc, old_feature_errors, early, builder)
                if row['status'] != 'ok' or not row.get('files'):
                    for extension in ('.slddrw', '.pdf', '.dxf'):
                        if part + extension in name_holds:
                            private_stuck.append(part + extension)
                            continue
                        try:
                            (folder / (part + extension)).unlink(missing_ok=True)
                        except Exception as exc:
                            # The row keeps the failure that led here; a removal that fails is added after it, never in its place.
                            log_error(folder, exc)
                            reason = getattr(exc, 'strerror', '') or safe_error(exc)
                            row['error'] = (row['error'] + '; then ' if row['error'] else '') + 'removing the files failed: %s (%s)' % (reason, part + extension)
                            row.update(status='failed' if row['status'] == 'ok' else row['status'], files=[])
                            if private_run or part + '.pdf' in name_holds:
                                private_stuck.append(part + extension)         # still in the zipped folder: no zip is made
                row['seconds'] = round(time.perf_counter() - start, 4)
                write_results(folder, results)
                log_mitigations(folder)
        current_identity = 'setup'
        if any(r['status'] == 'skipped' and r['error'] == NO_PART for r in results):
            log_line(folder, 'option', holds_text(run_dir))        # once per run: what the folder holds, so a wrong folder shows
        finish_name_choice(app, folder, results)
        counts = {}
        for r in results:
            counts[r['status']] = counts.get(r['status'], 0) + 1
        current_identity = 'setup'
        log_line(folder, 'summary', 'summary: ' + ' '.join('%s=%d' % (k, counts.get(k, 0)) for k in ('ok', 'failed', 'not_scripted', 'skipped')))
        log_line(folder, 'summary', readback_text())
        log_line(folder, 'summary', 'SolidWorks stamps the saving user in each file: not removable by the API')
        log_line(folder, 'summary', "SolidWorks also records its Windows temp folder (under your user profile) in each native file; we keep native files private and publish only STEP and files we've checked clean.")
        # Before the zip: every file in the output folder, listed or not, is scrubbed (see privacy_sweep); a crash part way is swept by final_sweep.
        swept[:] = [True]
        for note in privacy_sweep(folder, sweep_expected(results)):
            log_line(folder, 'summary', note)
        archive = folder.parent / (folder.name + '.zip')
        zip_made = False if sweep_failed or private_stuck else make_zip(app, folder, results, archive)       # a folder that could not be checked is never zipped
        zip_error = folder.parent / (folder.name + '-zip-error.txt')
        if zip_error.exists():
            sweep_file(zip_error)
        # Only the zip that passed every check above is copied to the Desktop (a personal run's zip holds only results.json and the log; the
        # -private files, the drawings and the PDFs are never copied).
        desktop_copy = copy_to_desktop(folder, archive) if zip_made else None
        send = desktop_copy or (archive if zip_made else None)
        LAST_ZIP[:] = [archive] if zip_made else []
        LAST_SEND[:] = [send] if send else []
        LAST_FOLDER[:] = [folder]
        LAST_FINISH[:] = [finish_message(results, send or archive, zip_made, folder)]
        # The log is zipped: the finish message names the zip's folder, which can carry a person's name; the Desktop path is never written.
        log_line(folder, 'summary', safe_error(Exception(finish_log_text(LAST_FINISH[0], send, desktop_copy, archive))))
    except Exception as exc:
        swept.clear()            # an error after the sweep (in the zip step): the folder is swept again on the way out
        log_error(folder, exc)
        raise
    return results


if __name__ == '__main__':
    import win32com.client
    application = win32com.client.Dispatch('SldWorks.Application')
    application.Visible = True
    chosen = pathlib.Path(sys.argv[1]) if len(sys.argv) > 1 else newest_run(output_root())
    if chosen is None or not chosen.is_dir():
        print('No Fixture Builder run folder found. Pass the folder of an earlier run: python build_solidworks_drawings.py <folder>')
    else:
        try:
            run(application, chosen)
        except Exception as exc:
            print(scrubbed_traceback(exc), file=sys.stderr)       # a volunteer may screenshot this: no user name in it
            raise SystemExit(1)
        if LAST_FINISH:
            print(LAST_FINISH[0])
            if not unattended():
                reveal_file(LAST_SEND[0] if LAST_SEND else LAST_FOLDER[0])
'''

PY_METHODS = (('Builder', 'drawing_dimension'), ('Builder', 'export_drawing'))
# Builder names the new Python code starts from; the rest follows from them.
PY_ROOTS = ('check', 'set_step', 'record_mitigation', 'log_mitigations', 'log_line', 'log_error', 'write_results', 'make_zip', 'release_documents',
            'resolve_template', 'privacy', 'save', 'property_manager', 'safe_error', 'diagnostic_error', 'api_interface', 'drawing_axis', 'drawing_edges', 'drawing_miss',
            'dimension_plan', 'drawing_dimension_values', 'flat', 'matrix_point', 'matrix_usable', 'unattended', 'reveal_file', 'TemplateError',
            'MM', 'preflight_run', 'preflight_output', 'LAST_ZIP', 'LAST_FINISH', 'LAST_FOLDER', 'LAST_SEND', 'ATTACH_LINE', 'copy_to_desktop', 'finish_log_text', 'BUILDER_VERSION', 'sw_major', 'api_inputs', 'call_inputs', 'mitigations', 'current_identity',
            'step')


def _undefined_names(source):
    """Names a module loads but never defines (and are not builtins): a subset that lost a dependency fails here, at generation."""
    tree = ast.parse(source)
    defined = set(dir(builtins)) | {'__name__'}
    for node in ast.walk(tree):
        if isinstance(node, (ast.FunctionDef, ast.ClassDef)):
            defined.add(node.name)
            if isinstance(node, ast.FunctionDef):
                args = node.args
                for arg in args.posonlyargs + args.args + args.kwonlyargs + [a for a in (args.vararg, args.kwarg) if a]:
                    defined.add(arg.arg)
        elif isinstance(node, ast.Lambda):
            for arg in node.args.args:
                defined.add(arg.arg)
        elif isinstance(node, (ast.Import, ast.ImportFrom)):
            for alias in node.names:
                defined.add((alias.asname or alias.name).split('.')[0])
        elif isinstance(node, ast.Name) and isinstance(node.ctx, (ast.Store, ast.Del)):
            defined.add(node.id)
        elif isinstance(node, ast.ExceptHandler) and node.name:
            defined.add(node.name)
        elif isinstance(node, ast.comprehension):
            for sub in ast.walk(node.target):
                if isinstance(sub, ast.Name):
                    defined.add(sub.id)
    used = {n.id for n in ast.walk(tree) if isinstance(n, ast.Name) and isinstance(n.ctx, ast.Load)}
    return sorted(used - defined)


def python_twin(table):
    package = {part: dict(state=e['state'], reason=e['reason'], plan=e['plan'], model=e['model']) for part, e in table.items()}
    new = (PY_NEW.replace('@@PACKAGE@@', repr(package)).replace('@@NO_PART@@', repr(NO_PART)).replace('@@BOM_TEMPLATE@@', repr(BOM_TEMPLATE)))
    tree = ast.parse(new)
    skip = set()
    for node in tree.body:
        skip |= subset._defined_names(node)
    # The builder's code the new code uses, and the builder code that code needs in turn.
    roots = set(PY_ROOTS) | set().union(*(subset._used_names(node) for node in tree.body))
    source = sw.PY_RUNTIME.replace('@@BUILDER_VERSION@@', sw.BUILDER_VERSION)
    statements, methods, _ = subset.python_subset(source, sorted(roots - skip), skip=skip, methods=list(PY_METHODS))
    text = '\n\n\n'.join(s for s in statements)
    if text.count("'FixtureBuilder.log'") < 4:
        raise ValueError('the builder changed: its log file name is no longer written where the drawings package replaces it')
    text = text.replace("'FixtureBuilder.log'", 'LOG_FILE')
    head = ['# Generated from the shared SolidWorks recipe spec. Python 3 + pywin32. The optional drawings package: run it after a Fixture Builder run.',
            '# Full template paths; empty means automatic discovery.', 'TEMPLATE_PART = ""\nTEMPLATE_ASSEMBLY = ""\nTEMPLATE_DRAWING = ""', '']
    head += ['%s = %d' % pair for pair in {**sw.SW_CONSTANTS, **PACKAGE_CONSTANTS, **EXTRA_CONSTANTS}.items()]
    methods_text = '\n\n'.join(methods[key] for key in PY_METHODS)
    new_text = new.replace('class PackageBuilder:\n', 'class PackageBuilder:\n' + methods_text + '\n\n', 1)
    # The header (comments and constants) is written as it is, like the builder's twin; the code goes through the same step instrumentation.
    twin = '\n'.join(head) + '\n' + _instrument_python(text + '\n\n' + new_text)
    missing = [n for n in _undefined_names(twin) if n not in ('SUPPORTED_NAMES', 'DESIGNS')]
    if missing:
        raise ValueError('the drawings twin uses names nothing defines: ' + ', '.join(missing))
    return twin


def _instrument_python(source):
    try:
        from .solidworks_diagnostics import instrument_python
    except ImportError:
        from solidworks_diagnostics import instrument_python
    return instrument_python(source)


# ---------------------------------------------------------------- the VBA macro

VBA_HEAD = '''Attribute VB_Name = "FixtureDrawings"
Option Explicit
' SolidWorks 2018+. Tools > Macro > New, import this .bas, run main. Optional second macro: it draws the parts an earlier Fixture Builder run left in a folder.
' Fixture Drawings version @@BUILDER_VERSION@@ (the drawings package). It opens the parts read-only and never writes into that folder.
' Privacy: the drawings go into a new folder in the builder's neutral output root (Public, Documents, FixtureBuilder), never beside a run in a personal
' folder, and the run folder it reads must itself be neutral, because a part keeps its own save path and a drawing keeps the part's. Same checks,
' notice, neutral summary fields, scrub and sweep as the builder (one text: PersonalPathReason, NoticeStep, PrivacyScrub, PrivacySweep).
' No PowerShell, no terminal: the zip is written by the macro itself.
Private Const PACKAGE_TEXT_STEP As Double = 0.012
Private Const SECTION_MARGIN As Double = 0.01
Private Const SECTION_TOLERANCE As Double = 0.005
Private Const BOM_TEMPLATE As String = "bom-standard.sldbomtbt"
Private packageFolder As String
Private packageComponents As Variant
Private packageModelDoc As Object
Private packagePart As String
Private packageLow As Variant
Private packageHigh As Variant
Private packageViews As Object
Private packageRecords As Object
Private packageDrops As Object
Private packageSpaces As Object
Private packageOrder As String
Private packageDimCount As Long
Private packageValues() As Double
Private packageRatioN As Double
Private packageRatioD As Double
Private packageSheetW As Double
Private packageSheetH As Double
Private packageScalePending As Boolean
Private packageTitle As Object
Private packageSheetObject As Object'''

VBA_BODY = r'''
Public Sub main()
    Dim revision As String, pieces As Variant, version As String, build As String
    Dim folder As String, target As String, outName As String, runFolder As String, i As Long, attempt As Long
    Dim fs As Object, oldInput As Boolean, inputSaved As Boolean, oldRebuild As Boolean, rebuildSaved As Boolean
    Dim oldWarn As Boolean, warnSaved As Boolean, oldAction As Long, actionSaved As Boolean
    Dim finalMessage As String, fatalDescription As String, fatalStep As String
    Dim fatalNumber As Long, fatalLine As Long
    Dim finishText As String, zipMade As Boolean
    Dim noticeNote As String, sweepNotes As String, zipError As String, swept As Boolean, descendNote As String, personalNote As String, chosenFolder As String, hideNames As Boolean
    On Error GoTo Fatal
    currentIdentity = "setup"
    ' First of all, before SolidWorks is touched or a folder made: the output root (the builder's, in Public\Documents unless the settings say
    ' otherwise) must carry no personal path; the run folder is checked next, then the drawing template.
    target = PackageOutputRoot()
    templateRoot = target
    templateLogFolder = ""
    templateNotes = ""
    Set templateCache = CreateObject("Scripting.Dictionary")
    finalMessage = PersonalPathReason(target)
    If Len(finalMessage) > 0 Then GoTo Cleanup
    Set app = Application.SldWorks
    Set fs = CreateObject("Scripting.FileSystemObject")
    runFolder = PackageNewestRun(target)
    If Not IsUnattended() Then
        runFolder = InputBox("Folder of an earlier Fixture Builder run (the one that holds the .sldprt files; it must be in a neutral folder, as the builder 2026.11.25.3 or later makes). The drawings go into a new folder in the builder's output folder; nothing in the run folder is changed.", "Dutchman Fixtures", runFolder)
    End If
    runFolder = Trim$(runFolder)
    Do While Len(runFolder) > 3 And Right$(runFolder, 1) = "\"
        runFolder = Left$(runFolder, Len(runFolder) - 1)
    Loop
    If Len(runFolder) = 0 Then
        If Not IsUnattended() Then MsgBox "No folder was chosen, so nothing was drawn.", vbInformation, "SolidWorks fixtures"
        Exit Sub
    End If
    ' Only a folder that is not a full path with a drive letter is refused here; a personal one is asked about below, once the folder to draw from is known.
    finalMessage = PackageRunFolderReason(runFolder)
    If Len(finalMessage) > 0 Then GoTo Cleanup
    If Not fs.FolderExists(runFolder) Then
        finalMessage = "That folder was not found, so nothing was drawn: " & runFolder
        GoTo Cleanup
    End If
    ' A zip extracted inside a folder of its own name leaves the parts one folder down: use that folder, and check it exactly as the chosen one.
    chosenFolder = runFolder
    hideNames = (Len(PersonalWhy(chosenFolder, True)) > 0)
    runFolder = PackageDescend(chosenFolder, descendNote, hideNames)
    If Len(descendNote) > 0 Then
        finalMessage = PackageRunFolderReason(runFolder)
        If Len(finalMessage) > 0 Then GoTo Cleanup
        ' A personal run: no folder name in the log.
        If Not hideNames Then
            If Len(PersonalWhy(runFolder, True)) > 0 Then runFolder = PackageDescend(chosenFolder, descendNote, True)
        End If
    End If
    ' A part keeps its own save path and a drawing keeps the part's: a run in a personal folder puts that path into every drawing. One OK/Cancel box
    ' says which rule fired; OK draws (the output stays in the neutral root and private), Cancel draws nothing.
    finalMessage = PackageRunFolderNotice(runFolder, personalNote)
    If Len(finalMessage) > 0 Then GoTo Cleanup
    finalMessage = PackageTemplateRefusal()
    If Len(finalMessage) > 0 Then GoTo Cleanup
    finalMessage = PackageTemplateMissing()
    If Len(finalMessage) > 0 Then GoTo Cleanup
    ' The up-front notice, once per run: Cancel draws nothing.
    noticeNote = NoticeStep(False)
    If Len(noticeNote) = 0 Then
        finalMessage = "Canceled at the user name notice. Nothing was drawn."
        GoTo Cleanup
    End If
    For i = 2 To 5
        rbStatus(i) = ""
    Next i
    sweepEmptied = ""
    privateRun = (InStr(personalNote, "drawing anyway on OK") > 0)
    Set nameHolds = CreateObject("Scripting.Dictionary")
    Set nameFound = CreateObject("Scripting.Dictionary")
    namesAllowed = False
    privateKept = False
    privateCount = 0
    privateIds = ""
    privateStuck = ""
    sweepEmptiedCount = 0
    sweepListFailed = False
    sweepAnsiSkipped = False
    packageFolder = runFolder
    oldInput = app.GetUserPreferenceToggle(swInputDimValOnCreate)
    inputSaved = True
    app.SetUserPreferenceToggle swInputDimValOnCreate, False
    oldRebuild = app.GetUserPreferenceToggle(swShowErrorsEveryRebuild)
    rebuildSaved = True
    app.SetUserPreferenceToggle swShowErrorsEveryRebuild, False
    oldWarn = app.GetUserPreferenceToggle(swWarnSaveUpdateErrors)
    warnSaved = True
    app.SetUserPreferenceToggle swWarnSaveUpdateErrors, False
    oldAction = app.GetUserPreferenceIntegerValue(swRebuildErrorAction)
    actionSaved = True
    If Not app.SetUserPreferenceIntegerValue(swRebuildErrorAction, swContinueResponse_Stop) Then Err.Raise 5, , "Cannot disable rebuild prompt"
    revision = app.RevisionNumber()
    pieces = Split(revision, ".")
    swMajor = CLng(pieces(0))
    version = CStr(CLng(pieces(0)) + 1992)
    build = "0"
    If UBound(pieces) > 0 Then
        build = pieces(1)
        For i = 2 To UBound(pieces)
            build = build & "-" & pieces(i)
        Next i
    End If
    ' The output folder is made when missing and must be writable (one small file made and deleted); if not, the run stops once with the fix.
    finalMessage = PreflightOutput(fs, target)
    If Len(finalMessage) > 0 Then GoTo Cleanup
    ' Always a NEW folder in the output root: FixtureDrawings-SolidWorks-<version>, then -2, -3 ... Never deleted or reused.
    outName = "FixtureDrawings-SolidWorks-" & BUILDER_VERSION
    folder = fs.BuildPath(target, outName)
    attempt = 1
    Do While fs.FolderExists(folder) Or fs.FileExists(folder & ".zip")
        attempt = attempt + 1
        outName = "FixtureDrawings-SolidWorks-" & BUILDER_VERSION & "-" & CStr(attempt)
        folder = fs.BuildPath(target, outName)
    Loop
    fs.CreateFolder folder
    resultRows = ""
    WriteUtf8 fs.BuildPath(folder, "results.json"), "[]"
    AppendLog folder, "setup", "Fixture Drawings " & BUILDER_VERSION, 0, 0, "SolidWorks revision " & revision & "; run folder " & IIf(Len(personalNote) > 0, "(personal, name not logged)", fs.GetFileName(runFolder)) & "; output folder " & outName & "; personal-path check: passed (" & PackageCheckScope(personalNote) & ")"
    AppendLog folder, "setup", "template path", 0, 0, "template path: neutral"
    TemplateFlush folder
    PreflightRun folder, "drawing"
    If Len(descendNote) > 0 Then AppendLog folder, "setup", "option", 0, 0, descendNote
    If Len(personalNote) > 0 Then AppendLog folder, "setup", "option", 0, 0, personalNote
    AppendLog folder, "setup", "user name notice", 0, 0, noticeNote
    For i = 0 To PackageCount() - 1
        RunPackage i, folder, version, build, CLng(pieces(0))
    Next i
    ' Once per run: what the folder holds (counts and file names only), so a wrong folder shows.
    NameFinish folder
    If CountStatus("skipped") > 0 Then AppendLog folder, "setup", "option", 0, 0, PackageHoldsText(runFolder)
    AppendLog folder, "setup", "summary", 0, 0, "summary: ok=" & CStr(CountStatus("ok")) & " failed=" & CStr(CountStatus("failed")) & _
        " not_scripted=" & CStr(CountStatus("not_scripted")) & " skipped=" & CStr(CountStatus("skipped"))
    AppendLog folder, "setup", "summary info", 0, 0, ReadbackText()
    AppendLog folder, "setup", "summary info", 0, 0, "SolidWorks stamps the saving user in each file: not removable by the API"
    AppendLog folder, "setup", "summary info", 0, 0, "SolidWorks also records its Windows temp folder (under your user profile) in each native file; we keep native files private and publish only STEP and files we've checked clean."
    ' Before the zip: every file in the output folder, listed or not, is scrubbed (see PrivacySweep).
    swept = True
    sweepNotes = PrivacySweep(folder)
    If Len(sweepNotes) > 0 Then AppendLog folder, "setup", "privacy sweep", 0, 0, sweepNotes
    zipMade = False
    If Not sweepListFailed And Len(privateStuck) = 0 Then zipMade = MakeZip(folder)        ' a folder that could not be checked, or that still holds a private file, is never zipped
    zipError = folder & "-zip-error.txt"
    If fs.FileExists(zipError) Then SweepFile fs, zipError, sweepNotes
    If zipMade Then SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "LastZip", folder & ".zip"
    ' Only the zip that passed every check above is copied to the Desktop (a personal run's zip holds only results.json and the log; the -private files,
    ' the drawings and the PDFs are never copied); the file the person must send is that copy, else the zip where it is.
    sendPath = ""
    If zipMade Then sendPath = PlaceOnDesktop(folder)
    finishText = FinishMessage(CountStatus("ok") + CountStatus("failed") + CountStatus("not_scripted") + CountStatus("skipped"), _
        CountStatus("ok"), CountStatus("failed"), CountStatus("not_scripted"), CountStatus("skipped"), sendPath, zipMade, folder)
    AppendLog folder, "setup", "finish", 0, 0, FinishLogText(finishText, sendPath, folder & ".zip")
    GoTo Cleanup
Fatal:
    fatalLine = Erl: fatalNumber = Err.Number: fatalDescription = Err.Description: fatalStep = step
    finalMessage = fatalStep & " (line " & CStr(fatalLine) & "): " & fatalDescription
    On Error Resume Next
    swept = False        ' an error after the sweep (in the zip step) is swept again on the way out
    If Len(folder) > 0 Then AppendLog folder, currentIdentity, fatalStep, fatalLine, fatalNumber, fatalDescription
    Resume Cleanup
Cleanup:
    On Error Resume Next
    Err.Clear
    If Len(scanTempDir) > 0 Then ScanTempRemove scanTempDir
    ' Every way out of main passes here: the folder is swept once, so an error part way leaves no unswept text file.
    If Len(folder) > 0 And Not swept Then
        swept = True
        sweepNotes = PrivacySweep(folder)
        If Len(sweepNotes) > 0 Then AppendLog folder, "setup", "privacy sweep", 0, 0, sweepNotes
    End If
    Err.Clear
    If actionSaved Then app.SetUserPreferenceIntegerValue swRebuildErrorAction, oldAction
    If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
    Err.Clear
    If warnSaved Then app.SetUserPreferenceToggle swWarnSaveUpdateErrors, oldWarn
    If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
    Err.Clear
    If rebuildSaved Then app.SetUserPreferenceToggle swShowErrorsEveryRebuild, oldRebuild
    If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
    Err.Clear
    If inputSaved Then app.SetUserPreferenceToggle swInputDimValOnCreate, oldInput
    If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
    Err.Clear
    ' FIXTURE_UNATTENDED=1: no Explorer window and no message box, only the log line written above.
    If Len(finalMessage) > 0 Then
        ' The run stopped: say so, that nothing is zipped or sent, and where the log is (the folder is in the neutral root, never a personal one).
        If Len(folder) > 0 Then finalMessage = finalMessage & vbLf & "The run stopped; there is no file to attach. The log is FixtureDrawings.log in " & folder
        If Not IsUnattended() Then MsgBox PrivacyScrub(finalMessage), vbExclamation, "SolidWorks fixtures"
    ElseIf Len(finishText) > 0 And Not IsUnattended() Then
        ' Select the file to send (the Desktop copy, else the zip; the folder when no zip was made); its path is shown whole, the rest is scrubbed.
        If Len(sendPath) > 0 Then
            CreateObject("WScript.Shell").Run "explorer.exe /select,""" & sendPath & """", 1, False
        Else
            CreateObject("WScript.Shell").Run "explorer.exe """ & folder & """", 1, False
        End If
        Err.Clear
        MsgBox BoxText(finishText, sendPath), vbInformation, "SolidWorks fixtures"
    End If
End Sub

Private Function PackageOutputRoot() As String
    ' The builder's output root: OUTPUT_FOLDER when it is set, else the launcher's OutputRoot setting, else the neutral default
    ' (Public\Documents\FixtureBuilder). The old Documents\FixtureBuilder is never looked in: it is a personal folder.
    Dim rootFolder As String
    rootFolder = OUTPUT_FOLDER
    If Len(rootFolder) = 0 Then rootFolder = GetSetting("DutchmanFixtures", "SolidWorksBuilder", "OutputRoot", "")
    If Len(rootFolder) = 0 Then rootFolder = DefaultOutputRoot()
    PackageOutputRoot = rootFolder
End Function

Private Function PackageRunFolderReason(ByVal runFolder As String) As String
    ' "" unless the run folder is not a full path starting with a drive letter, which is refused. A personal run folder is asked about instead
    ' (PackageRunFolderNotice). The text never repeats the folder.
    If Not DriveRooted(runFolder) Then
        PackageRunFolderReason = "The run folder was refused because the folder must be a full path starting with a drive letter. Nothing was drawn."
    End If
End Function

Private Function PackageRunFolderNotice(ByVal runFolder As String, ByRef note As String) As String
    ' "" to go on, else the message that nothing was drawn. note is the option line for the log ("" when the run folder is not personal): the rule
    ' PersonalWhy gives, never the path. One OK/Cancel box; an unattended run is not asked and draws nothing.
    Dim why As String
    note = ""
    why = PersonalWhy(runFolder, True)
    If Len(why) = 0 Then Exit Function
    If IsUnattended() Then
        note = "run folder: personal (" & why & "); cancelled (unattended run, not asked)"
    ElseIf MsgBox("The run folder looks personal: " & why & ". Drawings store their part's full path, so these drawings would carry it. If you press OK they are drawn and kept private (not published). Press Cancel to draw nothing.", vbOKCancel + vbInformation, "SolidWorks fixtures") = vbOK Then
        note = "run folder: personal (" & why & "); drawing anyway on OK"
        Exit Function
    Else
        note = "run folder: personal (" & why & "); cancelled"
    End If
    PackageRunFolderNotice = "Canceled at the run folder notice (" & note & "). Nothing was drawn."
End Function

Private Function PackageCheckScope(ByVal personalNote As String) As String
    ' What the setup line says was checked and passed.
    PackageCheckScope = "output folder and run folder"
    If Len(personalNote) > 0 Then PackageCheckScope = "output folder; the run folder is personal, see its option line"
End Function

Private Function PackageModelName() As String
    ' The assembly's own name (its file name without the extension): the one prefix a component name may carry and still be top-level.
    Dim fs As Object
    Set fs = CreateObject("Scripting.FileSystemObject")
    PackageModelName = fs.GetBaseName(packagePart)
End Function

Private Function PackageModelFiles() As Variant
    ' The model file names the drawings need, one each (a model two drawings share counts once).
    Dim names() As String, total As Long, i As Long, k As Long, fileName As String, seen As Boolean
    ReDim names(0 To PackageCount() - 1)
    For i = 0 To PackageCount() - 1
        fileName = PackageModel(i) & PackageExtension(i)
        seen = False
        For k = 0 To total - 1
            If names(k) = fileName Then seen = True
        Next k
        If Not seen Then
            names(total) = fileName
            total = total + 1
        End If
    Next i
    ReDim Preserve names(0 To total - 1)
    PackageModelFiles = names
End Function

Private Function PackageHeldCount(ByVal folderPath As String) As Long
    ' How many of the model files the drawings need are in the folder (FileExists ignores case).
    Dim fs As Object, names As Variant, i As Long
    Set fs = CreateObject("Scripting.FileSystemObject")
    names = PackageModelFiles()
    For i = 0 To UBound(names)
        If fs.FileExists(folderPath & "\" & CStr(names(i))) Then PackageHeldCount = PackageHeldCount + 1
    Next i
End Function

Private Function PackageDescend(ByVal runFolder As String, ByRef note As String, ByVal hide As Boolean) As String
    ' A zip extracted inside a folder of its own name leaves the parts one folder down. When the chosen folder holds none of the model files and exactly
    ' one folder named like it (or FixtureBuilder-SolidWorks-*) that holds some, that folder is used. One level only; a folder that holds parts is never
    ' descended from. The note names folders by name only.
    Dim fs As Object, child As Object, found As Object, matches As Long, ownName As String, shownOwn As String, shownInner As String
    note = ""
    PackageDescend = runFolder
    If PackageHeldCount(runFolder) > 0 Then Exit Function
    Set fs = CreateObject("Scripting.FileSystemObject")
    ownName = fs.GetFileName(runFolder)
    For Each child In fs.GetFolder(runFolder).SubFolders
        ' A junction or symbolic link (a reparse point) is never descended into.
        If (child.Attributes And 1024) = 0 And (StrComp(child.Name, ownName, vbTextCompare) = 0 Or InStr(1, child.Name, "FixtureBuilder-SolidWorks-", vbTextCompare) = 1) Then
            matches = matches + 1
            Set found = child
        End If
    Next child
    If matches <> 1 Then Exit Function
    If PackageHeldCount(found.Path) = 0 Then Exit Function
    shownOwn = ownName
    shownInner = found.Name
    If hide Then
        shownOwn = "(personal, name not logged)"
        shownInner = "(personal, name not logged)"
    End If
    If StrComp(found.Name, ownName, vbTextCompare) = 0 Then
        note = "run folder: " & shownOwn & " holds no part files but one folder of the same name that does (a zip extracted inside a folder of its own name); drawing from that folder"
    Else
        note = "run folder: " & shownOwn & " holds no part files but one folder, " & shownInner & ", that does (a zip extracted inside another folder); drawing from that folder"
    End If
    PackageDescend = found.Path
End Function

Private Function PackageHoldsText(ByVal folderPath As String) As String
    ' What the run folder holds, in counts and model file names only (never a path), for a run with a skipped drawing.
    Dim fs As Object, held As String, wanted As String, heldCount As Long, i As Long, fileName As String, names As Variant
    Dim folderCount As Long, otherCount As Long, shown As String, folderNoun As String, fileNoun As String
    Set fs = CreateObject("Scripting.FileSystemObject")
    names = PackageModelFiles()
    For i = 0 To UBound(names)
        fileName = CStr(names(i))
        If fs.FileExists(folderPath & "\" & fileName) Then
            heldCount = heldCount + 1
            If Len(held) > 0 Then held = held & ", "
            held = held & fileName
        End If
        If i < 2 Then wanted = wanted & fileName & ", "
    Next i
    shown = held
    If heldCount = 0 Then shown = wanted & "..."
    folderCount = fs.GetFolder(folderPath).SubFolders.Count
    otherCount = fs.GetFolder(folderPath).Files.Count - heldCount
    folderNoun = " folders"
    If folderCount = 1 Then folderNoun = " folder"
    fileNoun = " other files"
    If otherCount = 1 Then fileNoun = " other file"
    PackageHoldsText = "run folder holds " & CStr(heldCount) & " of the " & CStr(UBound(names) + 1) & " model files (" & shown & "); it holds " & CStr(folderCount) & folderNoun & " and " & CStr(otherCount) & fileNoun
End Function

Private Function PackageTemplateRefusal() As String
    ' The drawing template is the only one the package uses (a drawing keeps the path of its template and sheet format).
    Dim path As String
    On Error Resume Next
    path = ResolveTemplate("drawing")
    Err.Clear
    On Error GoTo 0
    If Len(path) > 0 Then
        If Left$(path, 1) <> "<" Then PackageTemplateRefusal = PersonalTemplateReason("drawing", path)
    End If
End Function

Private Function PackageTemplateMissing() As String
    ' "" or the message that stops the run at once: the drawing template is missing and SolidWorks' own new document cannot make one either.
    Dim path As String
    needKinds = "drawing"
    On Error Resume Next
    path = ResolveTemplate("drawing")
    If Err.Number <> 0 Then PackageTemplateMissing = Err.Description
    Err.Clear
    On Error GoTo 0
End Function

Private Function PackageNewestRun(ByVal rootFolder As String) As String
    ' The newest FixtureBuilder-SolidWorks-* folder under the (neutral) output root ("" when there is none).
    Dim fs As Object, candidate As Object, best As Object
    Set fs = CreateObject("Scripting.FileSystemObject")
    If Not fs.FolderExists(rootFolder) Then Exit Function
    For Each candidate In fs.GetFolder(rootFolder).SubFolders
        If InStr(1, candidate.Name, "FixtureBuilder-SolidWorks-", vbTextCompare) = 1 Then
            If best Is Nothing Then
                Set best = candidate
            ElseIf candidate.DateLastModified > best.DateLastModified Then
                Set best = candidate
            End If
        End If
    Next candidate
    If Not best Is Nothing Then PackageNewestRun = best.Path
End Function

Private Function FinishMessage(ByVal total As Long, ByVal made As Long, ByVal failed As Long, ByVal notScripted As Long, ByVal skipped As Long, ByVal zipPath As String, ByVal zipMade As Boolean, ByVal folder As String) As String
    Dim noun As String, counts As String, fs As Object
    Set fs = CreateObject("Scripting.FileSystemObject")
    noun = "drawings"
    If total = 1 Then noun = "drawing"
    counts = CStr(total) & " " & noun & ": " & CStr(made) & " made, " & CStr(failed) & " failed, " & CStr(notScripted) & _
        " not scripted, " & CStr(skipped) & " skipped (details in FixtureDrawings.log)." & EmptiedLine()
    If privateCount > 0 Then
        counts = counts & vbLf & CStr(privateCount) & IIf(privateCount = 1, " drawing", " drawings") & " (" & privateIds & ") " & IIf(privateCount = 1, "is", "are") & " in the folder " & fs.GetBaseName(zipPath) & "-private, in the shared Public Documents folder, which other users of this computer can read; " & _
            IIf(privateCount = 1, "it is", "they are") & " not in the zip and not published. " & IIf(privateCount = 1, "It carries", "They carry") & " a personal name or path (the run folder is personal, as you agreed)."
    End If
    If Not privateRun Then counts = Replace(counts, "(the run folder is personal, as you agreed)", "(see the privacy option lines)")
    counts = counts & vbLf & "The drawings package reads the builder run folder, so keep that folder."
    If Len(privateStuck) > 0 Then
        FinishMessage = counts & vbLf & "The zip was not made because kept in place, not zipped: could not move to the -private folder (see the row error): " & privateStuck & "; nothing was sent. There is no file to attach: tell Dutchy what this box says."
    ElseIf sweepListFailed Then
        FinishMessage = counts & vbLf & "The zip was not made because the output folder could not be checked; nothing was sent. There is no file to attach: tell Dutchy what this box says."
    ElseIf zipMade And privateCount > 0 And made = privateCount Then
        FinishMessage = counts & vbLf & "Nothing else needs posting: the zip holds only results.json and the log, which hold no path, and it is the only file to send." & vbLf & "Attach this file in the DM:" & vbLf & zipPath
    ElseIf zipMade Then
        FinishMessage = counts & vbLf & "Attach this file in the DM:" & vbLf & zipPath
    Else
        FinishMessage = counts & vbLf & "The zip could not be made (the reason is in FixtureDrawings.log and " & folder & "-zip-error.txt)." & vbLf & _
            "Next: right-click this folder, choose Send to > Compressed (zipped) folder, and post that zip in your builder thread or send it to Dutchy in a Discord direct message:" & vbLf & folder
    End If
End Function

Private Sub AppendLog(ByVal folder As String, ByVal identity As String, ByVal failedStep As String, ByVal lineNumber As Long, ByVal errorNumber As Long, ByVal description As String)
    Dim channel As Integer
    channel = FreeFile
    Open folder & "\FixtureDrawings.log" For Append As #channel
    Print #channel, Format$(Now, "yyyy-mm-dd hh:nn:ss") & " builder=" & BUILDER_VERSION & " recipe=" & identity & _
        " step=" & failedStep & " Erl=" & CStr(lineNumber) & " Err.Number=" & CStr(errorNumber) & _
        " Err.Description=" & Replace(Replace(CleanError(description), vbCr, "\r"), vbLf, "\n")
    Close #channel
End Sub

Private Sub RunPackage(ByVal index As Long, ByVal folder As String, ByVal version As String, ByVal build As String, ByVal major As Long)
    ' One companion drawing entry: skipped (not made by the builder, or its part file is not in the folder), not scripted, drawn, or failed with
    ' the step and the call inputs. A failure never stops the next entry.
    Dim identity As String, status As String, message As String, files As String, started As Double, elapsed As Double
    Dim fs As Object, title As Variant, removeFailed As String
    Dim failureLine As Long, failureNumber As Long, failureDescription As String, failureStep As String
    On Error GoTo Failed
    Set doc = Nothing
    Set loadedDocs = Nothing
    privateKept = False
    attemptErrorsSaved = False
    started = Timer
    identity = PackageId(index)
    currentIdentity = identity
    currentFolder = folder
    Set mitigations = CreateObject("Scripting.Dictionary")
    Set primaryFailures = CreateObject("Scripting.Dictionary")
    Set fallbackSuccesses = CreateObject("Scripting.Dictionary")
    apiInputs = "": callInputs = ""
    step = identity & ": preflight"
    status = "failed"
    files = "[]"
    Set fs = CreateObject("Scripting.FileSystemObject")
    Select Case PackageState(index)
        Case 1
            status = "not_scripted"
            message = PackageReason(index)
        Case Else
            If major < 26 Then
                status = "not_scripted"
                message = "needs SolidWorks 2018+"
            ElseIf Not fs.FileExists(packageFolder & "\" & PackageModel(index) & PackageExtension(index)) Then
                status = "skipped"
                message = "the part file is not in this folder"
            Else
                AttemptPackage index, folder
                status = "ok"
                files = "[" & Quote(identity & ".slddrw") & "," & Quote(identity & ".pdf") & "," & Quote(identity & ".dxf") & "]"
                If privateRun Then
                    NameHold identity & ".slddrw", "run folder held user name / profile folder", PersonalNameList(packageFolder)
                    NameHold identity & ".pdf", "run folder held user name / profile folder", PersonalNameList(packageFolder)
                    NameHold identity & ".dxf", "run folder held user name / profile folder", PersonalNameList(packageFolder)
                End If
            End If
    End Select
    GoTo Finished
Failed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = step
    AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
    message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
    status = "failed"
    files = "[]"
    Resume Finished
Finished:
    On Error GoTo CleanupFailed
    If Not doc Is Nothing Then
        If attemptErrorsSaved Then doc.ShowFeatureErrorDialog = attemptOldErrors
        app.CloseDoc doc.GetTitle()
    End If
    Set doc = Nothing
    If Not loadedDocs Is Nothing Then
        For Each title In loadedDocs
            app.CloseDoc CStr(title)
        Next title
    End If
    Set loadedDocs = Nothing
    ' The drawing is closed first, so its files are not locked; a removal that fails is added after the error that led here, never in its place.
    If status <> "ok" Then
        removeFailed = PackageRemoveFiles(folder, identity)
        If Len(removeFailed) > 0 Then
            AppendLog folder, currentIdentity, "removing the files", 0, 0, removeFailed
            If privateRun Or privateKept Then privateStuck = privateStuck & IIf(Len(privateStuck) > 0, ", ", "") & removeFailed         ' still in the zipped folder: no zip
            If Len(message) > 0 Then message = message & "; then "
            message = message & "removing the files failed: " & removeFailed
            files = "[]"
        End If
    End If
    On Error GoTo ReportFailed
    elapsed = Timer - started
    If elapsed < 0 Then elapsed = elapsed + 86400#
    PackageRow identity, status, message, files, version, build, elapsed
    AppendLog folder, currentIdentity, "recipe complete: " & status, 0, 0, MitigationText()
    Exit Sub
CleanupFailed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = step
    AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
    ' A row that already has an error keeps it; the close failure is added after it, never in its place.
    If Len(message) > 0 Then
        message = message & "; then closing failed: " & failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
    Else
        message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
    End If
    status = "failed"
    files = "[]"
    Resume Next
ReportFailed:
    ' Propagate reporting failures to main's final visible error, never swallow them.
    Err.Raise Err.Number, "RunPackage reporting", Err.Description
End Sub

Private Sub NamePrivateCount(ByVal identity As String)
    privateCount = privateCount + 1
    privateIds = privateIds & IIf(Len(privateIds) > 0, ", ", "") & identity
End Sub

Private Sub PackageRow(ByVal identity As String, ByVal status As String, ByVal message As String, ByVal files As String, ByVal version As String, ByVal build As String, ByVal elapsed As Double)
    Dim resultRow As String, priorRows As String
    priorRows = resultRows
    If Len(priorRows) > 0 Then priorRows = priorRows & ","
    resultRow = "{""id"":" & Quote(identity) & ",""status"":" & Quote(status) & _
        ",""error"":" & Quote(CleanError(message)) & ",""files"":" & files & _
        ",""setup"":{""name_opt_in"":" & IIf(namesAllowed, "true", "false") & "},""app"":""SolidWorks"",""version"":" & Quote(version) & _
        ",""build"":" & Quote(build) & ",""mitigations"":" & MitigationJson() & ",""seconds"":" & Replace(Format$(elapsed, "0.0000"), ",", ".") & "" & "}"
    resultRows = priorRows & resultRow
    WriteUtf8 currentFolder & "\results.json", "[" & resultRows & "]"
End Sub

Private Function PackageRemoveFiles(ByVal folder As String, ByVal identity As String) As String
    ' A drawing that did not finish leaves no half-made file behind. "" when all are gone, else what failed: the reason and the file name (never a path).
    Dim fs As Object, extension As Variant, path As String
    Set fs = CreateObject("Scripting.FileSystemObject")
    For Each extension In Array(".slddrw", ".pdf", ".dxf")
        path = fs.BuildPath(folder, identity & CStr(extension))
        If fs.FileExists(path) Then
            If nameHolds.Exists(identity & CStr(extension)) Then
                privateStuck = privateStuck & IIf(Len(privateStuck) > 0, ", ", "") & identity & CStr(extension)
                GoTo KeepHeldFile
            End If
            On Error Resume Next
            Err.Clear
            fs.DeleteFile path
            If Err.Number <> 0 Then
                If Len(PackageRemoveFiles) > 0 Then PackageRemoveFiles = PackageRemoveFiles & ", "
                PackageRemoveFiles = PackageRemoveFiles & Err.Description & " (" & identity & CStr(extension) & ")"
                Err.Clear
            End If
            On Error GoTo 0
        End If
KeepHeldFile:
    Next extension
End Function

Private Sub AttemptPackage(ByVal index As Long, ByVal folder As String)
    ' One drawing in its own new document: the part opened read-only and silent first (so the new drawing is the active document afterwards, and the
    ' part is closed unsaved), the plan, the read-backs, the privacy blanking, the title block text, then the three files.
    Dim identity As String, fs As Object, template As String, model As Object, modelErrors As Long, modelWarnings As Long
    Dim native As String, pdfFile As String, dxfFile As String
    identity = currentIdentity
    Set loadedDocs = New Collection
    Set fs = CreateObject("Scripting.FileSystemObject")
    template = ResolveTemplate("drawing")
    step = identity & ": model open"
    Set model = app.OpenDoc6(packageFolder & "\" & PackageModel(index) & PackageExtension(index), PackageDocType(index), swOpenDocOptions_Silent + swOpenDocOptions_ReadOnly, "", modelErrors, modelWarnings)
    If modelErrors <> 0 Then Err.Raise 5, , "SolidWorks OpenDoc6 error " & CStr(modelErrors) & " opening the drawing model"
    Require model, "The drawing model could not be opened"
    Set packageModelDoc = model
    loadedDocs.Add model.GetTitle()
    Set doc = NewFromTemplate(template)
    If doc Is Nothing Then Err.Raise 5, , "Template could not be opened. Paths tried: " & template
    AppendLog folder, currentIdentity, "option", 0, 0, "drawing template: " & fs.GetFileName(template)
    attemptOldErrors = doc.ShowFeatureErrorDialog
    attemptErrorsSaved = True
    doc.ShowFeatureErrorDialog = False
    BuildPackage index
    PackageFinish
    BlankProperties
    BuildPackageTitle index
    native = identity & ".slddrw"
    pdfFile = identity & ".pdf"
    dxfFile = identity & ".dxf"
    SaveFile fs.BuildPath(folder, native)
    step = identity & ": pdf export"
    SaveFile fs.BuildPath(folder, pdfFile)
    PackageFileCheck fs.BuildPath(folder, pdfFile), "PDF"
    step = identity & ": dxf export"
    ExportDrawing fs.BuildPath(folder, dxfFile)
End Sub

Private Sub PackageFileCheck(ByVal path As String, ByVal kind As String)
    Dim fs As Object
    step = currentIdentity & ": " & kind & " file check"
    Set fs = CreateObject("Scripting.FileSystemObject")
    If Not fs.FileExists(path) Then Err.Raise 5, , "The " & kind & " export wrote no file"
    If fs.GetFile(path).Size = 0 Then Err.Raise 5, , "The " & kind & " export wrote an empty file"
    AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing " & kind & ": " & fs.GetFileName(path) & ", " & CStr(fs.GetFile(path).Size) & " bytes"
End Sub

Private Sub PackageStart(ByVal partFile As String, ByVal lowMm As Variant, ByVal highMm As Variant)
    packagePart = packageFolder & "\" & partFile
    packageComponents = Empty
    packageLow = Array(CDbl(lowMm(0)) * 0.001, CDbl(lowMm(1)) * 0.001, CDbl(lowMm(2)) * 0.001)
    packageHigh = Array(CDbl(highMm(0)) * 0.001, CDbl(highMm(1)) * 0.001, CDbl(highMm(2)) * 0.001)
    Set packageViews = CreateObject("Scripting.Dictionary")
    Set packageRecords = CreateObject("Scripting.Dictionary")
    Set packageDrops = CreateObject("Scripting.Dictionary")
    Set packageSpaces = CreateObject("Scripting.Dictionary")
    Set packageTitle = CreateObject("Scripting.Dictionary")
    packageOrder = ""
    packageDimCount = 0
    packageRatioN = 1#
    packageRatioD = 1#
    packageSheetW = 0.297
    packageSheetH = 0.21
    packageScalePending = False
End Sub

Private Sub PackageAssembly(ByVal components As Variant)
    ' An assembly's components: Array(name, low, high, shift) in meters (their boxes in the assembly and where each one's origin stands), for the edges.
    packageComponents = components
End Sub

Private Function PackageBomTemplate() As String
    ' The BOM table template: bom-standard.sldbomtbt, exactly, from the install's template folder (lang\<language>\). No other file is taken instead and the empty
    ' path (SolidWorks's own default) is not asked for: a template in a personal folder could put a path in the file, so one that is absent or personal fails
    ' the drawing precisely. Only the file name is ever logged.
    Dim fs As Object, install As String, candidate As String, found As Boolean
    Set fs = CreateObject("Scripting.FileSystemObject")
    On Error Resume Next
    install = app.GetExecutablePath()
    If LCase$(fs.GetExtensionName(install)) = "exe" Then install = fs.GetParentFolderName(install)
    candidate = fs.BuildPath(fs.BuildPath(fs.BuildPath(install, "lang"), app.GetCurrentLanguage()), BOM_TEMPLATE)
    found = fs.FileExists(candidate)
    If Err.Number <> 0 Then
        found = False
        Err.Clear
    End If
    On Error GoTo 0
    If found Then
        If Len(PersonalTemplateReason("BOM table", candidate)) > 0 Then
            AppendLog currentFolder, currentIdentity, "option", 0, 0, "parts list: the install's BOM template " & BOM_TEMPLATE & " is in a personal folder and is not used"
            found = False
        End If
    End If
    If Not found Then Err.Raise 5, , "no usable BOM template (" & BOM_TEMPLATE & ") outside personal folders"
    PackageBomTemplate = candidate
End Function

Private Sub PackagePartsList(ByVal anchor As Long, ByVal fractionX As Double, ByVal fractionY As Double, ByVal rows As Variant)
    ' The parts list: the base view is selected and IView.InsertBomTable4 inserts a top-level BOM table hanging from the recipe's corner of the sheet
    ' (UseAnchorPoint False, so X and Y are the corner); the table is then read back and must be the assembly's components. InsertBomTable4 answers a
    ' BomTableAnnotation; RowCount, ColumnCount and Text belong to ITableAnnotation, so the answer is assigned to a variable of that type (the query).
    Dim fs As Object, baseView As Object, x As Double, y As Double, configuration As String, template As String
    Dim bomResult As Object, tableAnnotation As SldWorks.TableAnnotation
    Set fs = CreateObject("Scripting.FileSystemObject")
    Set baseView = packageViews("base")
    x = fractionX * packageSheetW
    y = fractionY * packageSheetH
    configuration = CStr(packageModelDoc.ConfigurationManager.ActiveConfiguration.Name)
    template = PackageBomTemplate()
    doc.ClearSelection2 True
    callInputs = "parts list in " & baseView.GetName2() & " at(m)=" & NumberList(Array(x, y)) & " anchor " & CStr(anchor) & " top level only, configuration " & configuration & ", template " & fs.GetFileName(template)
    If Not doc.Extension.SelectByID2(baseView.GetName2(), "DRAWINGVIEW", 0#, 0#, 0#, False, 0, Nothing, 0) Then Err.Raise 5, , "The base view could not be selected for the parts list: " & callInputs
    Set bomResult = baseView.InsertBomTable4(False, x, y, anchor, swBomType_TopLevelOnly, configuration, template, False, swNumberingType_Detailed, False)
    doc.ClearSelection2 True
    Require bomResult, "IView.InsertBomTable4 returned no table: " & callInputs
    Set tableAnnotation = bomResult
    Require tableAnnotation, "The parts list table does not answer ITableAnnotation: " & callInputs
    PackagePartsListCheck tableAnnotation, rows
End Sub

Private Function PackageWholeNumber(ByVal text As String) As Boolean
    ' Only digits: "1" is a quantity, "1.5", "1,0", "-1" and "" are not.
    Dim i As Long
    If Len(text) = 0 Or Len(text) > 9 Then Exit Function
    For i = 1 To Len(text)
        If Not Mid$(text, i, 1) Like "#" Then Exit Function
    Next i
    PackageWholeNumber = True
End Function

Private Function PackagePartName(ByVal text As String) As String
    ' A parts list's part number cell as a part name: without any <...> part, lower case, without .sldprt or .sldasm.
    Dim opens As Long, closes As Long
    text = Trim$(text)
    opens = InStr(text, "<")
    Do While opens > 0
        closes = InStr(opens, text, ">")
        If closes = 0 Then Exit Do
        text = Left$(text, opens - 1) & Mid$(text, closes + 1)
        opens = InStr(text, "<")
    Loop
    text = LCase$(Trim$(text))
    If Right$(text, 7) = ".sldprt" Or Right$(text, 7) = ".sldasm" Then text = Left$(text, Len(text) - 7)
    PackagePartName = text
End Function

Private Sub PackagePartsListCheck(ByVal tableAnnotation As SldWorks.TableAnnotation, ByVal rows As Variant)
    ' The table's rows (ITableAnnotation RowCount, ColumnCount, Text) against the assembly: its header row has PART NUMBER and QTY. columns, and each
    ' other row is one component and its quantity: every (part name, quantity) of the recipe's assembly, and nothing else.
    Dim rowCount As Long, columnCount As Long, r As Long, c As Long, header As Long, nameColumn As Long, quantityColumn As Long, cell As String
    Dim count As Long, i As Long, k As Long, names() As String, quantities() As Long, used() As Boolean, matched As Boolean, quantityText As String
    Dim got As String, headerText As String
    rowCount = CLng(tableAnnotation.RowCount)
    columnCount = CLng(tableAnnotation.ColumnCount)
    header = -1
    nameColumn = -1
    quantityColumn = -1
    For r = 0 To rowCount - 1
        For c = 0 To columnCount - 1
            cell = UCase$(Trim$(CStr(tableAnnotation.Text(r, c))))
            If header < 0 And (cell = "QTY" Or cell = "QTY.") Then
                header = r
                quantityColumn = c
            End If
        Next c
    Next r
    If header < 0 Then Err.Raise 5, , "The parts list has no header row with a QTY. column in its " & CStr(rowCount) & " rows and " & CStr(columnCount) & " columns"
    For c = 0 To columnCount - 1
        cell = UCase$(Trim$(CStr(tableAnnotation.Text(header, c))))
        If Len(headerText) > 0 Then headerText = headerText & " | "
        headerText = headerText & cell
        If nameColumn < 0 And Replace(cell, " ", "") = "PARTNUMBER" Then nameColumn = c
    Next c
    If nameColumn < 0 Then Err.Raise 5, , "The parts list has no PART NUMBER column (its header reads " & headerText & ")"
    count = rowCount - 1
    If count <> UBound(rows) + 1 Then Err.Raise 5, , "The parts list has " & CStr(count) & " rows, the assembly has " & CStr(UBound(rows) + 1) & " components"
    ReDim names(count - 1)
    ReDim quantities(count - 1)
    ReDim used(count - 1)
    i = 0
    For r = 0 To rowCount - 1
        If r <> header Then
            names(i) = PackagePartName(CStr(tableAnnotation.Text(r, nameColumn)))
            quantityText = Trim$(CStr(tableAnnotation.Text(r, quantityColumn)))
            If Not PackageWholeNumber(quantityText) Then Err.Raise 5, , "The parts list quantity " & quantityText & " of " & names(i) & " is not a whole number"
            quantities(i) = CLng(quantityText)
            If Len(got) > 0 Then got = got & ", "
            got = got & names(i) & " " & CStr(quantities(i))
            i = i + 1
        End If
    Next r
    For k = 0 To UBound(rows)
        matched = False
        For i = 0 To count - 1
            If Not used(i) And names(i) = LCase$(CStr(rows(k)(0))) And quantities(i) = CLng(rows(k)(1)) Then
                used(i) = True
                matched = True
                Exit For
            End If
        Next i
        If Not matched Then Err.Raise 5, , "The parts list has no row for " & CStr(rows(k)(0)) & " with the quantity " & CStr(rows(k)(1)) & " (it reads: " & got & ")"
    Next k
    AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing parts list: " & CStr(count) & " rows read back, " & got
End Sub

Private Function PackageSheetProperties(ByVal sheetObject As Object) As Variant
    ' ISheet.GetProperties2 as exactly eight values (paper size, template, scale numerator and denominator, first angle, width, height,
    ' same custom property), or Empty when SolidWorks does not give them.
    Dim values As Variant, first As Long, same As Variant
    On Error Resume Next
    values = sheetObject.GetProperties2()
    If Err.Number <> 0 Then
        Err.Clear
        Exit Function
    End If
    On Error GoTo 0
    If Not IsArray(values) Then Exit Function
    first = LBound(values)
    If UBound(values) - first < 6 Then Exit Function
    same = False
    If UBound(values) - first >= 7 Then same = values(first + 7)
    PackageSheetProperties = Array(values(first), values(first + 1), values(first + 2), values(first + 3), values(first + 4), values(first + 5), values(first + 6), same)
End Function

Private Sub PackageSetting(ByVal what As String, ByVal preference As Long, ByVal wanted As Long)
    ' A document preference the drawing must have (the standard, the units): read from the template's drawing, set when it differs, read again.
    Dim found As Long, again As Long, mitigation As String
    callInputs = "preference=" & CStr(preference) & " wanted=" & CStr(wanted)
    found = doc.Extension.GetUserPreferenceInteger(preference, swDetailingNoOptionSpecified)
    If found = wanted Then Exit Sub
    mitigation = "drawing-" & what & "-set"
    RecordMitigation mitigation, True, True
    If Not doc.Extension.SetUserPreferenceInteger(preference, swDetailingNoOptionSpecified, wanted) Then Err.Raise 5, , "The drawing " & what & " could not be set: " & callInputs
    again = doc.Extension.GetUserPreferenceInteger(preference, swDetailingNoOptionSpecified)
    If again <> wanted Then Err.Raise 5, , "The drawing " & what & " stays " & CStr(again) & ", not " & CStr(wanted) & ", after setting it: " & callInputs
    fallbackSuccesses(mitigation) = fallbackSuccesses(mitigation) + 1
    AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing " & what & ": the template had " & CStr(found) & ", set to " & CStr(wanted)
End Sub

Private Sub PackageSheet(ByVal standard As Long, ByVal units As Long, ByVal paper As Long, ByVal paperWidth As Double, ByVal paperHeight As Double, ByVal numerator As Double, ByVal denominator As Double)
    Dim sheetObject As Object, properties As Variant, text As String
    Set drawingInterface = DrawingDocument(doc)
    Set sheetObject = drawingInterface.GetCurrentSheet()
    Require sheetObject, "The new drawing has no current sheet"
    Set packageSheetObject = sheetObject
    If standard >= 0 Then PackageSetting "standard", swDetailingDimensionStandard, standard
    If units >= 0 Then PackageSetting "units", swUnitsLinear, units
    properties = PackageSheetProperties(sheetObject)
    If paper >= 0 Then
        callInputs = "PaperSz=" & CStr(paper) & " Width=" & NumberList(Array(paperWidth)) & " Height=" & NumberList(Array(paperHeight))
        If IsEmpty(properties) Then Err.Raise 5, , "ISheet.GetProperties2 returned no sheet properties: " & callInputs
        If CLng(properties(0)) <> paper Then
            RecordMitigation "drawing-sheet-size-set", True, True
            ' ISheet.SetProperties2 returns nothing (interop 32.1.0, void): it is read back, not checked for a result.
            sheetObject.SetProperties2 paper, CLng(properties(1)), CDbl(properties(2)), CDbl(properties(3)), CBool(properties(4)), paperWidth, paperHeight, CBool(properties(7))
            properties = PackageSheetProperties(sheetObject)
            If IsEmpty(properties) Then Err.Raise 5, , "ISheet.GetProperties2 returned no sheet properties after setting the size: " & callInputs
            If CLng(properties(0)) <> paper Then Err.Raise 5, , "The sheet size stays " & CStr(CLng(properties(0))) & ", not " & CStr(paper) & ", after setting it: " & callInputs
            fallbackSuccesses("drawing-sheet-size-set") = fallbackSuccesses("drawing-sheet-size-set") + 1
        End If
    End If
    If Not IsEmpty(properties) Then
        packageSheetW = CDbl(properties(5))
        packageSheetH = CDbl(properties(6))
    End If
    callInputs = "Numerator=" & NumberList(Array(numerator)) & " Denominator=" & NumberList(Array(denominator))
    If Not sheetObject.SetScale(numerator, denominator, False, False) Then Err.Raise 5, , "ISheet.SetScale failed: " & callInputs
    packageRatioN = numerator
    packageRatioD = denominator
    properties = PackageSheetProperties(sheetObject)
    If IsEmpty(properties) Then
        ' The scale cannot be read from the sheet: every view's own scale is checked instead (and counted once the first one is right).
        RecordMitigation "drawing-sheet-scale-from-views", True, True
        packageScalePending = True
        text = "unknown"
    Else
        If Abs(CDbl(properties(2)) * denominator - CDbl(properties(3)) * numerator) > 0.000000001 Then Err.Raise 5, , "The sheet scale reads back " & NumberList(Array(properties(2), properties(3))) & ", not " & NumberList(Array(numerator, denominator)) & ": " & callInputs
        text = CStr(CBool(properties(4)))
    End If
    AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: sheet " & NumberList(Array(packageSheetW, packageSheetH)) & " m, scale " & NumberList(Array(numerator, denominator)) & ", first angle " & text
End Sub

Private Sub PackageCheckScale(ByVal view As Object, ByVal what As String, ByVal ownN As Double, ByVal ownD As Double)
    ' The view is at the sheet's scale, or at (ownN : ownD), a scale the recipe gives that view alone (ownD = 0 means none): set on the view and read back.
    Dim wanted As Double
    wanted = packageRatioN / packageRatioD
    If ownD > 0 Then wanted = ownN / ownD
    If Abs(view.ScaleDecimal - wanted) > 0.000000001 Then
        ' The sheet scale was set first; a view that still is not at it is given the scale itself.
        If ownD = 0 Then RecordMitigation "drawing-view-scale-explicit", True, True
        view.UseSheetScale = 0
        view.ScaleDecimal = wanted
        If Abs(view.ScaleDecimal - wanted) > 0.000000001 Then Err.Raise 5, , "The " & what & " view scale is " & NumberList(Array(view.ScaleDecimal)) & ", not " & NumberList(Array(wanted)) & ", after setting it: " & callInputs
        If ownD = 0 Then
            fallbackSuccesses("drawing-view-scale-explicit") = fallbackSuccesses("drawing-view-scale-explicit") + 1
        Else
            AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: the " & what & " view has its own scale " & NumberList(Array(ownN, ownD)) & ", set on the view and read back"
        End If
    End If
    If packageScalePending Then
        packageScalePending = False
        fallbackSuccesses("drawing-sheet-scale-from-views") = fallbackSuccesses("drawing-sheet-scale-from-views") + 1
    End If
End Sub

Private Function PackageModelView(ByVal orientation As String, ByVal what As String, ByVal x As Double, ByVal y As Double, ByVal ownN As Double, ByVal ownD As Double) As Object
    Dim created As Object
    doc.ClearSelection2 True
    callInputs = "model=" & Mid$(packagePart, InStrRev(packagePart, "\") + 1) & " view=" & orientation & " at(m)=" & NumberList(Array(x, y)) & ",0"
    Set created = drawingInterface.CreateDrawViewFromModelView3(packagePart, orientation, x, y, 0#)
    Require created, "The " & what & " view was not created: " & callInputs
    doc.ClearSelection2 True
    PackageCheckScale created, what, ownN, ownD
    Set PackageModelView = created
End Function

Private Function PackageProjectedView(ByVal what As String, ByVal x As Double, ByVal y As Double) As Object
    Dim created As Object, source As Object
    Set source = packageViews("base")
    doc.ClearSelection2 True
    callInputs = "projected from " & source.GetName2() & " at(m)=" & NumberList(Array(x, y)) & ",0"
    If Not doc.Extension.SelectByID2(source.GetName2(), "DRAWINGVIEW", 0#, 0#, 0#, False, 0, Nothing, 0) Then Err.Raise 5, , "The base view could not be selected to project from: " & callInputs
    Set created = drawingInterface.CreateUnfoldedViewAt3(x, y, 0#, False)
    Require created, "The " & what & " view was not created: " & callInputs
    doc.ClearSelection2 True
    PackageCheckScale created, what, 0#, 0#
    Set PackageProjectedView = created
End Function

Private Function PackageViewAxis(ByVal view As Object) As Long
    ' The model axis a view looks along, or -1 when it looks along none (a tilted view).
    On Error Resume Next
    PackageViewAxis = ViewDrop(view)
    If Err.Number <> 0 Then
        PackageViewAxis = -1
        Err.Clear
    End If
End Function

Private Function PackageAxisText(ByVal axisIndex As Long) As String
    If axisIndex >= 0 And axisIndex < 3 Then PackageAxisText = Mid$("XYZ", axisIndex + 1, 1) Else PackageAxisText = "no model axis"
End Function

Private Sub PackageDeleteView(ByVal view As Object)
    callInputs = "delete " & view.GetName2()
    doc.ClearSelection2 True
    If Not doc.Extension.SelectByID2(view.GetName2(), "DRAWINGVIEW", 0#, 0#, 0#, False, 0, Nothing, 0) Then Err.Raise 5, , "The view could not be selected to delete it: " & callInputs
    If Not doc.Extension.DeleteSelection2(swDelete_Absorbed) Then Err.Raise 5, , "The view could not be deleted: " & callInputs
    doc.ClearSelection2 True
End Sub

Private Function PackageViewSign(ByVal view As Object, ByVal axisIndex As Long) As Long
    ' Which side of the model the viewer is on along the axis (+1 or -1): the view's own z axis (toward the viewer) is column 2 of the rotation.
    Dim matrix As Variant
    matrix = view.ModelToViewTransform.ArrayData
    If CDbl(matrix(LBound(matrix) + 3 * axisIndex + 2)) > 0 Then PackageViewSign = 1 Else PackageViewSign = -1
End Function

Private Function PackageViewOk(ByVal view As Object, ByVal axisIndex As Long, ByVal signValue As Long) As Boolean
    If PackageViewAxis(view) <> axisIndex Then Exit Function
    If signValue <> 0 Then
        If PackageViewSign(view, axisIndex) <> signValue Then Exit Function
    End If
    PackageViewOk = True
End Function

Private Sub PackageBase(ByVal orientation As String, ByVal axisIndex As Long, ByVal acrossIndex As Long, ByVal upIndex As Long, ByVal fractionX As Double, ByVal fractionY As Double)
    Dim created As Object, found As Long, matrix As Variant, rightPart As Double, upPart As Double
    Set created = PackageModelView(orientation, "base", fractionX * packageSheetW, fractionY * packageSheetH, 0#, 0#)
    found = PackageViewAxis(created)
    If found <> axisIndex Then Err.Raise 5, , "The base view " & orientation & " looks along " & PackageAxisText(found) & ", not " & PackageAxisText(axisIndex) & ": " & callInputs
    ' The sign, not only the axis: model +across must point to the right on the sheet and model +up must point up (the recipe's Z-up world).
    matrix = created.ModelToViewTransform.ArrayData
    rightPart = CDbl(matrix(LBound(matrix) + 3 * acrossIndex))
    upPart = CDbl(matrix(LBound(matrix) + 3 * upIndex + 1))
    If rightPart <= 0.5 Or upPart <= 0.5 Then Err.Raise 5, , "The base view " & orientation & " does not show the recipe's orientation: model +" & PackageAxisText(acrossIndex) & " has the x component " & NumberList(Array(rightPart)) & " and model +" & PackageAxisText(upIndex) & " the y component " & NumberList(Array(upPart)) & " on the sheet; they must be right and up: " & callInputs
    Set packageViews("base") = created
    packageOrder = "base"
    AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: base view " & created.GetName2() & " " & orientation & " looks along " & PackageAxisText(found)
End Sub

Private Sub PackageProjected(ByVal direction As String, ByVal axisIndex As Long, ByVal signValue As Long, ByVal fractionX As Double, ByVal fractionY As Double, ByVal oppositeX As Double, ByVal oppositeY As Double)
    Dim created As Object, found As Long
    Set created = PackageProjectedView(direction, fractionX * packageSheetW, fractionY * packageSheetH)
    found = PackageViewAxis(created)
    If Not PackageViewOk(created, axisIndex, signValue) Then
        ' A first-angle template puts the projected view on the other side: delete it and place it on the opposite side of the base view.
        RecordMitigation "drawing-projection-opposite-side", True, True
        AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: the " & direction & " view " & created.GetName2() & " looks along " & PackageAxisText(found) & " with the viewer on another side than wanted (" & CStr(signValue) & " along " & PackageAxisText(axisIndex) & "); deleting it and projecting on the opposite side"
        PackageDeleteView created
        Set created = PackageProjectedView(direction, oppositeX * packageSheetW, oppositeY * packageSheetH)
        found = PackageViewAxis(created)
        If Not PackageViewOk(created, axisIndex, signValue) Then Err.Raise 5, , "The " & direction & " view looks along " & PackageAxisText(found) & ", not " & PackageAxisText(axisIndex) & " (viewer side " & CStr(signValue) & "), on either side of the base view: " & callInputs
        fallbackSuccesses("drawing-projection-opposite-side") = fallbackSuccesses("drawing-projection-opposite-side") + 1
    End If
    Set packageViews(direction) = created
    packageOrder = packageOrder & "," & direction
    AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: " & direction & " view " & created.GetName2() & " looks along " & PackageAxisText(found)
End Sub

Private Sub PackageIso(ByVal numerator As Double, ByVal denominator As Double, ByVal fractionX As Double, ByVal fractionY As Double)
    Dim created As Object, ownN As Double, ownD As Double
    If numerator * packageRatioD <> denominator * packageRatioN Then
        ownN = numerator
        ownD = denominator
    End If
    Set created = PackageModelView("*Isometric", "iso", fractionX * packageSheetW, fractionY * packageSheetH, ownN, ownD)
    If Not MatrixUsable(created.ModelToViewTransform.ArrayData) Then Err.Raise 5, , "The isometric view transform is not a rotation: " & callInputs
    If PackageViewAxis(created) >= 0 Then Err.Raise 5, , "The isometric view is an axis-aligned view (it looks along " & PackageAxisText(PackageViewAxis(created)) & "): " & callInputs
    Set packageViews("iso") = created
    AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: isometric view " & created.GetName2() & " is not axis-aligned"
End Sub

Private Function PackageTryPlan(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant) As Collection
    ' The dimension plan of a view, or Nothing when the two points coincide in that view (a view that looks along the line between them cannot show it).
    Dim failure As String, failureNumber As Long
    On Error Resume Next
    Set PackageTryPlan = DimensionPlan(records, first, second)
    failureNumber = Err.Number
    failure = Err.Description
    Err.Clear
    On Error GoTo 0
    If failureNumber <> 0 Then
        If InStr(1, failure, "coincide", vbTextCompare) = 0 Then Err.Raise failureNumber, , failure
        Set PackageTryPlan = Nothing
    End If
End Function

Private Function PackageRung(ByVal plan As Collection) As String
    ' The mitigation name of a dimension made by a plan form D05a's plan does not make: the plan's records carry it (see dimension_rung in the Python twin).
    Dim k As Long
    For k = 1 To plan.Count
        If plan(k).Exists("rung") Then
            PackageRung = plan(k)("rung")
            Exit Function
        End If
    Next k
End Function

Private Function PackageLastDimensionType(ByVal view As Object) As String
    ' swDimensionType_e of the view's last display dimension (IDisplayDimension.GetType), for the log; never a failure on its own.
    Dim display As Object, last As Object, failure As Long
    On Error Resume Next
    Set display = view.GetFirstDisplayDimension5()
    Do While Not display Is Nothing
        Set last = display
        Set display = display.GetNext3()
    Loop
    If Not last Is Nothing Then PackageLastDimensionType = CStr(last.GetType())
    failure = Err.Number
    Err.Clear
    On Error GoTo 0
    If failure <> 0 Or last Is Nothing Then PackageLastDimensionType = "unreadable"
End Function

Private Sub PackageDimension(ByVal valueMm As Double, ByVal firstMm As Variant, ByVal secondMm As Variant)
    Dim first As Variant, second As Variant, labels As Variant, k As Long, key As String, plan As Collection, chosen As String
    Dim activeView As Object, outline As Variant, measured As Double, text As String, drop As Long, spaceName As String, index As Long, rung As String, failure As String, failureNumber As Long, found As Long, stopAt As Long
    Dim outlined As Object, onlyOutlines As Collection, record As Object, silhouetteUsed As Boolean
    index = packageDimCount
    packageDimCount = packageDimCount + 1
    If index = 0 Then
        ReDim packageValues(0)
    Else
        ReDim Preserve packageValues(index)
    End If
    packageValues(index) = valueMm
    first = Array(CDbl(firstMm(0)) * 0.001, CDbl(firstMm(1)) * 0.001, CDbl(firstMm(2)) * 0.001)
    second = Array(CDbl(secondMm(0)) * 0.001, CDbl(secondMm(1)) * 0.001, CDbl(secondMm(2)) * 0.001)
    labels = Split(packageOrder, ",")
    For k = 0 To UBound(labels)
        key = CStr(labels(k))
        If Not packageRecords.Exists(key) Then
            Set activeView = packageViews(key)
            Set packageRecords(key) = DrawingEdges(activeView, packageLow, packageHigh, drop, spaceName, packageComponents, PackageModelName())
            packageDrops(key) = drop
            packageSpaces(key) = spaceName
        End If
        Set plan = PackageTryPlan(packageRecords(key), FlatPoint(first, packageDrops(key)), FlatPoint(second, packageDrops(key)))
        If Not plan Is Nothing Then
            chosen = key
            Exit For
        End If
    Next k
    If Len(chosen) = 0 And IsArray(packageComponents) Then
        ' A seating rim may be obscured by the other component: show hidden edges and ask again, never invent a reference.
        For k = 0 To UBound(labels)
            key = CStr(labels(k))
            Set activeView = packageViews(key)
            If activeView.SetDisplayMode3(False, 1, False, False) Then
                Set packageRecords(key) = DrawingEdges(activeView, packageLow, packageHigh, drop, spaceName, packageComponents, PackageModelName())
                packageDrops(key) = drop
                packageSpaces(key) = spaceName
                Set plan = PackageTryPlan(packageRecords(key), FlatPoint(first, drop), FlatPoint(second, drop))
                If Not plan Is Nothing Then
                    chosen = key
                    RecordMitigation "drawing-assembly-hidden-edges", True, True
                    AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: hidden edges shown for the assembly dimension " & CStr(valueMm)
                    Exit For
                End If
            End If
        Next k
    End If
    Set outlined = CreateObject("Scripting.Dictionary")
    If Len(chosen) = 0 Then
        ' The side outline of a cylinder seen across its axis (the height of a pin) is a silhouette edge, not a model edge, so no edge list holds it. It is accepted
        ' only as ONE straight silhouette edge SolidWorks reports for the view (swViewEntityType_SilhouetteEdge) whose two ends are exactly the dimension's two
        ' points (never as one reference of a pair); the dimension is still read back at its value. A dimension that no edge or silhouette shows stays a miss.
        For k = 0 To UBound(labels)
            key = CStr(labels(k))
            Set activeView = packageViews(key)
            Set outlined(key) = DrawingEdges(activeView, packageLow, packageHigh, drop, spaceName, packageComponents, PackageModelName(), True)
            found = 0
            For Each record In outlined(key)
                If record.Exists("silhouette") Then found = found + 1
            Next record
            AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: view " & activeView.GetName2() & ": " & CStr(found) & " silhouette line" & IIf(found = 1, "", "s") & " read (swViewEntityType_SilhouetteEdge)"
            If found > 0 Then
                Set onlyOutlines = New Collection
                For Each record In outlined(key)
                    If record.Exists("silhouette") Then onlyOutlines.Add record
                Next record
                Set plan = PackageTryPlan(onlyOutlines, FlatPoint(first, drop), FlatPoint(second, drop))
                If Not plan Is Nothing Then
                    If plan.Count = 1 Then
                        If plan(1).Exists("silhouette") Then
                            chosen = key
                            silhouetteUsed = True
                            packageSpaces(key) = spaceName
                            RecordMitigation "drawing-dimension-silhouette-edge", True, True
                            AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: the silhouette edge of view " & activeView.GetName2() & " is the reference for the dimension " & CStr(valueMm)
                            Exit For
                        End If
                    End If
                End If
            End If
        Next k
    End If
    If Len(chosen) = 0 Then
        For k = 0 To UBound(labels)
            key = CStr(labels(k))
            If outlined.Exists(key) Then
                AppendLog currentFolder, currentIdentity, "option", 0, 0, DrawingMiss(packageViews(key), outlined(key), valueMm)
            Else
                AppendLog currentFolder, currentIdentity, "option", 0, 0, DrawingMiss(packageViews(key), packageRecords(key), valueMm)
            End If
        Next k
    End If
    If Len(chosen) = 0 Then Err.Raise 5, , "No view shows the edges for the " & NumberList(Array(valueMm)) & " dimension between " & NumberList(firstMm) & " and " & NumberList(secondMm) & " (mm)"
    Set activeView = packageViews(chosen)
    outline = activeView.GetOutline()
    rung = PackageRung(plan)
    If Len(rung) > 0 Then RecordMitigation rung, True, True
    On Error Resume Next
    measured = AddDrawingDimension(activeView, plan, IIf(outline(0) > outline(2), outline(0), outline(2)) + PACKAGE_TEXT_STEP * (index + 1), IIf(outline(1) > outline(3), outline(1), outline(3)) + PACKAGE_TEXT_STEP * (index + 1), valueMm, "dimension " & CStr(index + 1))
    failureNumber = Err.Number
    failure = Err.Description
    Err.Clear
    On Error GoTo 0
    If failureNumber <> 0 Then
        found = InStr(1, failure, "measured ", vbTextCompare)
        stopAt = 0
        If found > 0 Then stopAt = InStr(found, failure, " mm, not", vbTextCompare)
        ' " mm, not" absent (or before the number): a negative length would raise Err 5 here, so the failure goes out as it is.
        If rung = "drawing-dimension-edge-on-circles" And found > 0 And stopAt > found + 9 Then
            Err.Raise failureNumber, , "edge-on circles: SolidWorks measured " & Mid$(failure, found + 9, stopAt - found - 9) & " mm, not center to center (" & NumberList(Array(valueMm)) & " mm): " & failure
        End If
        Err.Raise failureNumber, , failure
    End If
    If Len(rung) > 0 Then fallbackSuccesses(rung) = fallbackSuccesses(rung) + 1
    If silhouetteUsed Then fallbackSuccesses("drawing-dimension-silhouette-edge") = fallbackSuccesses("drawing-dimension-silhouette-edge") + 1
    If rung = "drawing-dimension-edge-on-circles" Then
        ' What SolidWorks reported, raw, so a first real run shows what happened: each circle's CircleParams (center, axis, radius), how many edges were
        ' selected and the type of the dimension SolidWorks made.
        For k = 1 To plan.Count
            If plan(k)("kind") = "circle" Then text = text & "; circle " & CStr(k) & " CircleParams " & NumberList(plan(k)("raw"))
        Next k
        AppendLog currentFolder, currentIdentity, "option", 0, 0, "edge-on circles: " & Mid$(text, 3) & "; " & CStr(plan.Count) & " edges selected; dimension type (swDimensionType_e) " & PackageLastDimensionType(activeView)
        text = ""
    End If
    For k = 0 To plan.Count - 1
        If k > 0 Then text = text & " + "
        text = text & plan(k + 1)("kind")
    Next k
    AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing dimension " & NumberList(Array(valueMm)) & ": " & chosen & " view " & activeView.GetName2() & ", " & text & ", entity coordinates were " & packageSpaces(chosen) & " coordinates, measured " & Replace(Format$(measured, "0.000000"), ",", ".") & " mm"
End Sub

Private Function PackageBoxFits(ByVal matrix As Variant, ByVal outline As Variant) As Boolean
    ' Every corner of the model box, mapped through the matrix, lies inside the view's outline (within SECTION_TOLERANCE).
    Dim a As Long, b As Long, c As Long, p As Variant
    Dim leftEdge As Double, rightEdge As Double, bottomEdge As Double, topEdge As Double
    leftEdge = IIf(outline(0) < outline(2), outline(0), outline(2))
    rightEdge = IIf(outline(0) > outline(2), outline(0), outline(2))
    bottomEdge = IIf(outline(1) < outline(3), outline(1), outline(3))
    topEdge = IIf(outline(1) > outline(3), outline(1), outline(3))
    For a = 0 To 1
        For b = 0 To 1
            For c = 0 To 1
                p = MatrixPoint(matrix, CDbl(IIf(a = 0, packageLow(0), packageHigh(0))), CDbl(IIf(b = 0, packageLow(1), packageHigh(1))), CDbl(IIf(c = 0, packageLow(2), packageHigh(2))))
                If p(0) < leftEdge - SECTION_TOLERANCE Or p(0) > rightEdge + SECTION_TOLERANCE Or p(1) < bottomEdge - SECTION_TOLERANCE Or p(1) > topEdge + SECTION_TOLERANCE Then Exit Function
            Next c
        Next b
    Next a
    PackageBoxFits = True
End Function

Private Function PackageFitMatrix(ByVal matrix As Variant, ByVal outline As Variant, ByVal scaleFactor As Double) As Variant
    ' The view's rotation, the given scale, and the translation that puts the model box center at the center of the view's outline.
    Dim first As Long, rotation As Variant, rotated As Variant
    first = LBound(matrix)
    rotation = Array(matrix(first), matrix(first + 1), matrix(first + 2), matrix(first + 3), matrix(first + 4), matrix(first + 5), matrix(first + 6), matrix(first + 7), matrix(first + 8), 0#, 0#, 0#, scaleFactor)
    rotated = MatrixPoint(rotation, (CDbl(packageLow(0)) + CDbl(packageHigh(0))) / 2, (CDbl(packageLow(1)) + CDbl(packageHigh(1))) / 2, (CDbl(packageLow(2)) + CDbl(packageHigh(2))) / 2)
    PackageFitMatrix = Array(matrix(first), matrix(first + 1), matrix(first + 2), matrix(first + 3), matrix(first + 4), matrix(first + 5), matrix(first + 6), matrix(first + 7), matrix(first + 8), (outline(0) + outline(2)) / 2 - rotated(0), (outline(1) + outline(3)) / 2 - rotated(1), 0#, scaleFactor)
End Function

Private Sub PackageSection(ByVal letter As String, ByVal cutAxis As Long, ByVal lineAxis As Long, ByVal vertical As Boolean, ByVal coordinate As Double, ByVal fractionX As Double, ByVal fractionY As Double)
    ' A section view from a line drawn in the base view, in sheet coordinates: the model points of the line go through the base view's
    ' ModelToViewTransform (model meters to sheet meters, scale and position included) and the line is extended past the view's outline.
    Dim source As Object, created As Object, segment As Object, sectionData As Object, matrix As Variant, outline As Variant
    Dim middle(2) As Double, endPoint(1) As Variant, point(2) As Double
    Dim leftEdge As Double, rightEdge As Double, bottomEdge As Double, topEdge As Double
    Dim firstX As Double, firstY As Double, secondX As Double, secondY As Double, placeX As Double, placeY As Double
    Dim i As Long, found As Long, side As Long, labelText As String, fitted As Variant, readText As String
    Dim sketchLine As Object, lineStart As Object, lineEnd As Object
    Set source = packageViews("base")
    matrix = source.ModelToViewTransform.ArrayData
    For i = 0 To 2
        middle(i) = (CDbl(packageLow(i)) + CDbl(packageHigh(i))) / 2
    Next i
    outline = source.GetOutline()
    leftEdge = IIf(outline(0) < outline(2), outline(0), outline(2))
    rightEdge = IIf(outline(0) > outline(2), outline(0), outline(2))
    bottomEdge = IIf(outline(1) < outline(3), outline(1), outline(3))
    topEdge = IIf(outline(1) > outline(3), outline(1), outline(3))
    If PackageBoxFits(matrix, outline) Then
        AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: section line mapped through the base view transform (the model box lands inside the outline " & NumberList(outline) & ")"
    Else
        ' The transform does not map model meters to sheet meters (it may be view-local): the mapping is derived from the outline instead. Its rotation
        ' is the transform's, its scale the view's own, and its translation puts the model box center at the center of the outline.
        RecordMitigation "drawing-section-outline-fit", True, True
        fitted = PackageFitMatrix(matrix, outline, CDbl(source.ScaleDecimal))
        AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: the base view transform puts the model box outside the outline " & NumberList(outline) & "; mapping from the outline instead: rotation of the transform, scale " & NumberList(Array(fitted(12))) & " (the view's), translation " & NumberList(Array(fitted(9), fitted(10))) & " m"
        If Not PackageBoxFits(fitted, outline) Then Err.Raise 5, , "The model box does not land inside the view outline " & NumberList(outline) & " even when mapped from it: the section line cannot be placed"
        matrix = fitted
        fallbackSuccesses("drawing-section-outline-fit") = fallbackSuccesses("drawing-section-outline-fit") + 1
    End If
    For side = 0 To 1
        For i = 0 To 2
            point(i) = middle(i)
        Next i
        point(cutAxis) = coordinate * 0.001
        point(lineAxis) = IIf(side = 0, packageLow(lineAxis), packageHigh(lineAxis))
        endPoint(side) = MatrixPoint(matrix, point(0), point(1), point(2))
    Next side
    If vertical Then
        If Abs(endPoint(0)(0) - endPoint(1)(0)) > 0.000000001 Then Err.Raise 5, , "The " & letter & " section line is not vertical in the base view (its ends are at x = " & NumberList(Array(endPoint(0)(0), endPoint(1)(0))) & " m)"
        firstX = endPoint(0)(0)
        secondX = endPoint(0)(0)
        firstY = bottomEdge - SECTION_MARGIN
        secondY = topEdge + SECTION_MARGIN
    Else
        If Abs(endPoint(0)(1) - endPoint(1)(1)) > 0.000000001 Then Err.Raise 5, , "The " & letter & " section line is not horizontal in the base view (its ends are at y = " & NumberList(Array(endPoint(0)(1), endPoint(1)(1))) & " m)"
        firstX = leftEdge - SECTION_MARGIN
        secondX = rightEdge + SECTION_MARGIN
        firstY = endPoint(0)(1)
        secondY = endPoint(0)(1)
    End If
    placeX = fractionX * packageSheetW
    placeY = fractionY * packageSheetH
    callInputs = "section " & letter & " line(m)=" & NumberList(Array(firstX, firstY, secondX, secondY)) & " in " & source.GetName2() & ", cut normal " & PackageAxisText(cutAxis) & ", view at(m)=" & NumberList(Array(placeX, placeY))
    If Not drawingInterface.ActivateView(source.GetName2()) Then Err.Raise 5, , "ActivateView failed: " & callInputs
    doc.ClearSelection2 True
    Set segment = doc.SketchManager.CreateLine(firstX, firstY, 0#, secondX, secondY, 0#)
    Require segment, "The section line was not created: " & callInputs
    ' The end points as SolidWorks reports them, logged beside the ones asked for (never a failure on its own: it tells whether a view's sketch takes sheet coordinates).
    readText = ""
    On Error Resume Next
    Set sketchLine = segment
    Set lineStart = sketchLine.GetStartPoint2()
    Set lineEnd = sketchLine.GetEndPoint2()
    readText = NumberList(Array(lineStart.X, lineStart.Y, lineEnd.X, lineEnd.Y))
    If Err.Number <> 0 Then
        readText = ""
        Err.Clear
    End If
    On Error GoTo 0
    If Len(readText) = 0 Then
        AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: section line end points could not be read back"
    Else
        AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: section line asked at(m)=" & NumberList(Array(firstX, firstY, secondX, secondY)) & ", SolidWorks reports " & readText
    End If
    If doc.SelectionManager.GetSelectedObjectCount2(-1) <> 1 Then
        ' The new line is normally still selected; when it is not, select it.
        RecordMitigation "drawing-section-line-reselect", True, True
        doc.ClearSelection2 True
        If Not segment.Select4(False, doc.SelectionManager.CreateSelectData()) Then Err.Raise 5, , "The section line could not be selected: " & callInputs
        If doc.SelectionManager.GetSelectedObjectCount2(-1) <> 1 Then Err.Raise 5, , CStr(doc.SelectionManager.GetSelectedObjectCount2(-1)) & " objects are selected, not the one section line: " & callInputs
        fallbackSuccesses("drawing-section-line-reselect") = fallbackSuccesses("drawing-section-line-reselect") + 1
    End If
    Set created = drawingInterface.CreateSectionViewAt5(placeX, placeY, 0#, letter, 0, Nothing, 0#)
    Require created, "CreateSectionViewAt5 returned no view: " & callInputs
    doc.ClearSelection2 True
    PackageCheckScale created, "section", 0#, 0#
    found = PackageViewAxis(created)
    If found <> cutAxis Then Err.Raise 5, , "The section view " & created.GetName2() & " looks along " & PackageAxisText(found) & ", not along the cut normal " & PackageAxisText(cutAxis) & ": " & callInputs
    Set sectionData = created.GetSection()
    Require sectionData, "IView.GetSection returned no section data for the new view: " & callInputs
    labelText = CStr(sectionData.GetLabel())
    If UCase$(Trim$(labelText)) <> letter Then Err.Raise 5, , "The section view reads back the label " & labelText & ", not " & letter & ": " & callInputs
    Set packageViews("section") = created
    AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: section view " & created.GetName2() & ", label " & labelText & ", looks along " & PackageAxisText(found)
End Sub

Private Sub PackageFinish()
    ' Every display dimension in the drawing, read from the drawing, must be exactly the recipe's.
    Dim listing As String
    If packageDimCount = 0 Then listing = DrawingReadBack(Array()) Else listing = DrawingReadBack(packageValues)
    If Len(listing) = 0 Then listing = "no dimensions"
    AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing read-back: " & listing
End Sub

Private Sub PackageProperty(ByVal propertyName As String, ByVal propertyText As String)
    ' One title block field as a drawing custom property, set after the privacy blanking and read back.
    Dim manager As Object, valueText As String, resolvedText As String, wasResolved As Boolean
    callInputs = "property=" & propertyName
    Set manager = doc.Extension.CustomPropertyManager("")
    If manager.Add3(propertyName, swCustomInfoText, propertyText, swCustomPropertyReplaceValue) <> 0 Then Err.Raise 5, , "The title block property could not be set: " & callInputs
    If manager.Get5(propertyName, False, valueText, resolvedText, wasResolved) = swCustomInfoGetResult_NotPresent Or (valueText <> propertyText And resolvedText <> propertyText) Then
        Err.Raise 5, , "The title block property reads back " & valueText & ", not " & propertyText & ": " & callInputs
    End If
    packageTitle(propertyName) = propertyText
End Sub

Private Sub PackageTitleCheck()
    ' A look at the title block's own notes: never claims the text is shown on the sheet when the notes do not show it.
    Dim titleBlock As Object, notes As Variant, noteItem As Variant, key As Variant, shown As Boolean, found As Boolean, names As String
    shown = False
    On Error Resume Next
    Set titleBlock = packageSheetObject.TitleBlock
    If Err.Number <> 0 Then
        Err.Clear
        Set titleBlock = Nothing
    End If
    If Not titleBlock Is Nothing Then
        notes = titleBlock.GetNotes()
        If Err.Number <> 0 Then
            Err.Clear
            notes = Empty
        End If
    End If
    On Error GoTo 0
    If Not titleBlock Is Nothing Then
        shown = True
        For Each key In packageTitle.Keys
            found = False
            If IsArray(notes) Then
                For Each noteItem In notes
                    If InStr(1, CStr(noteItem.GetText()), CStr(packageTitle(key)), vbBinaryCompare) > 0 Then found = True
                Next noteItem
            End If
            If Not found Then shown = False
        Next key
    End If
    For Each key In packageTitle.Keys
        If Len(names) > 0 Then names = names & ", "
        names = names & CStr(key)
    Next key
    If Not shown Then
        ' The properties are set and read back; the sheet's title block does not show their text (no title block, or one that does not link them).
        RecordMitigation "title-block-property-only", True, True
        fallbackSuccesses("title-block-property-only") = fallbackSuccesses("title-block-property-only") + 1
        AppendLog currentFolder, currentIdentity, "option", 0, 0, "title block: the properties " & names & " are set and read back; the sheet's title block notes do not show their text, so it is not claimed as shown"
    Else
        AppendLog currentFolder, currentIdentity, "option", 0, 0, "title block: the properties " & names & " are set, read back, and shown in the title block notes"
    End If
End Sub
'''

VBA_ROOT_WORDS = ('EmptiedLine', 'PersonalPathReason', 'PersonalWhy', 'PersonalTemplateReason', 'DefaultOutputRoot', 'NoticeStep', 'PrivacyScrub', 'PrivacySweep', 'SweepFile',
                  'ReadbackText', 'RecordReadback', 'EnsureFolder', 'IsUnattended', 'Require', 'RecordMitigation', 'MitigationText', 'MitigationJson', 'CleanError', 'Quote', 'WriteUtf8', 'MakeZip', 'ResolveTemplate',
                  'SaveFile', 'BlankProperties', 'ExportDrawing', 'DrawingReadBack', 'AddDrawingDimension', 'DrawingEdges', 'DrawingMiss', 'DimensionPlan', 'FlatPoint',
                  'ViewDrop', 'MatrixPoint', 'MatrixUsable', 'NumberList', 'DrawingDocument', 'CountStatus', 'ReportCleanupError', 'BudgetCheck')


def _vba_call(name, args):
    def literal(value):
        if isinstance(value, (list, tuple)):
            return 'Array(%s)' % ', '.join(literal(v) for v in value)
        return sw._vb(value)
    return '    Package%s %s' % (name, ', '.join(literal(a) for a in args))


def vba_macro(table):
    """(the FixtureDrawings.bas text, the names of the builder procedures it reuses)."""
    version = sw.BUILDER_VERSION
    head = VBA_HEAD.replace('@@BUILDER_VERSION@@', version)
    top, _, mine = head.partition('\nPrivate Const PACKAGE_TEXT_STEP')
    mine = 'Private Const PACKAGE_TEXT_STEP' + mine
    parts = list(table)
    state = {'plan': 0, 'not_scripted': 1}
    generated = ['', 'Private Function PackageCount() As Long', '    PackageCount = %d' % len(parts), 'End Function', '',
                 'Private Function PackageId(ByVal index As Long) As String', '    Select Case index']
    generated += ['        Case %d: PackageId = %s' % (i, sw._vb(p)) for i, p in enumerate(parts)]
    generated += ['    End Select', 'End Function', '', 'Private Function PackageModel(ByVal index As Long) As String', '    Select Case index']
    generated += ['        Case %d: PackageModel = %s' % (i, sw._vb(str(table[p]['model']))) for i, p in enumerate(parts)]
    generated += ['    End Select', 'End Function', '', 'Private Function PackageExtension(ByVal index As Long) As String',
                  "    ' the model's file extension: .sldasm for an assembly (a parts list is read back from its components), else .sldprt", '    PackageExtension = ".sldprt"',
                  '    Select Case index']
    generated += ['        Case %d: PackageExtension = %s' % (i, sw._vb(table[p]['plan']['extension'])) for i, p in enumerate(parts)
                  if table[p]['state'] == 'plan' and table[p]['plan']['extension'] != '.sldprt']
    generated += ['    End Select', 'End Function', '', 'Private Function PackageDocType(ByVal index As Long) As Long', '    PackageDocType = swDocPART',
                  '    If PackageExtension(index) = ".sldasm" Then PackageDocType = swDocASSEMBLY']
    generated += ['End Function', '', 'Private Function PackageState(ByVal index As Long) As Long',
                  "    ' 0 drawn, 1 not scripted (PackageReason says why)", '    Select Case index']
    generated += ['        Case %d: PackageState = %d' % (i, state[table[p]['state']]) for i, p in enumerate(parts)]
    generated += ['    End Select', 'End Function', '', 'Private Function PackageReason(ByVal index As Long) As String', '    Select Case index']
    generated += ['        Case %d: PackageReason = %s' % (i, sw._vb(table[p]['reason'])) for i, p in enumerate(parts) if table[p]['state'] == 'not_scripted']
    generated += ['    End Select', 'End Function', '', 'Private Sub BuildPackage(ByVal index As Long)', '    Select Case index']
    generated += ['        Case %d: BuildPackage%d' % (i, i) for i, p in enumerate(parts) if table[p]['state'] == 'plan']
    generated += ['    End Select', 'End Sub', '', 'Private Sub BuildPackageTitle(ByVal index As Long)', '    Select Case index']
    generated += ['        Case %d: BuildPackageTitle%d' % (i, i) for i, p in enumerate(parts) if table[p]['state'] == 'plan' and table[p]['plan']['title']]
    generated += ['    End Select', 'End Sub']
    for i, p in enumerate(parts):
        entry = table[p]
        if entry['state'] != 'plan':
            continue
        plan = entry['plan']
        generated += ['', 'Private Sub BuildPackage%d()' % i, _vba_call('Start', (entry['model'] + plan['extension'], plan['box'][0], plan['box'][1]))]
        generated += [_vba_call(step[0], step[1:]) for step in plan['build']]
        generated.append('End Sub')
        if plan['title']:
            generated += ['', 'Private Sub BuildPackageTitle%d()' % i]
            generated += [_vba_call('Property', item) for item in plan['title']]
            generated += ['    PackageTitleCheck', 'End Sub']
    body = VBA_BODY + '\n'.join(generated) + '\n'
    own = {m.group(2).lower() for m in subset.PROCEDURE.finditer(body)} | {n.lower() for n, _ in subset.vba_declarations(mine.split('\n'))}
    words = set(re.findall(r'[A-Za-z_]\w*', '\n'.join(subset._code(line) for line in (mine + body).split('\n'))))
    source = sw.VB_RUNTIME.replace('@@BUILDER_VERSION@@', version).replace('PERSONAL_PATH_FUNCTIONS', PERSONAL_PATH_VBA)
    declarations, procedures, _ = subset.vba_subset(source, sorted(words | set(VBA_ROOT_WORDS)), skip=own)
    code = '\n'.join(declarations + list(procedures.values()) + [mine, body])
    used = {w.lower() for w in re.findall(r'[A-Za-z_]\w*', '\n'.join(subset._code(line) for line in code.split('\n')))}
    constants = {**sw.SW_CONSTANTS, **PACKAGE_CONSTANTS, **EXTRA_CONSTANTS}
    constant_lines = ['Private Const %s As Long = %d' % (n, v) for n, v in constants.items() if n.lower() in used]
    text = top + '\n' + '\n'.join(constant_lines + declarations) + '\n' + mine + '\n' + body + '\n' + '\n\n'.join(procedures.values()) + '\n'
    return text, sorted(procedures)


def emit_files(spec, steps=None, designs=None):
    """{dist path: text} of the package: the macro and its Python twin, instrumented and renamed exactly as the builder's are."""
    try:
        from .solidworks_diagnostics import instrument_vba
    except ImportError:
        from solidworks_diagnostics import instrument_vba
    table = package_table(spec, steps, designs)
    vb, _ = vba_macro(table)
    vb = sw.rename_vba_reserved(instrument_vba(vb))
    clashes = sw.vba_reserved_identifiers(vb)
    if clashes:
        raise ValueError('generated VBA uses reserved words as identifiers: ' + ', '.join(clashes))
    return {DIST + 'FixtureDrawings.bas': vb, DIST + 'build_solidworks_drawings.py': python_twin(table)}


def emit(spec):
    """Dist files for generate.py (the shared CLI owns writing dist)."""
    return emit_files(spec)
