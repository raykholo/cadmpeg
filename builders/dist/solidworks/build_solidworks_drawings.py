# Generated from the shared SolidWorks recipe spec. Python 3 + pywin32. The optional drawings package: run it after a Fixture Builder run.
# Full template paths; empty means automatic discovery.
TEMPLATE_PART = ""
TEMPLATE_ASSEMBLY = ""
TEMPLATE_DRAWING = ""

swInputDimValOnCreate = 10
swShowErrorsEveryRebuild = 77
swRebuildActiveDoc = 2
swWarnSaveUpdateErrors = 329
swRebuildErrorAction = 306
swContinueResponse_Stop = 1
swDefaultTemplatePart = 8
swDefaultTemplateAssembly = 9
swDefaultTemplateDrawing = 10
swFileLocationsDocumentTemplates = 6
swSolidBody = 0
swFmEdgeFlange = 37
swBendAllowanceKFactor = 2
swSheetMetalReliefRectangular = 1
swSheetMetalReliefObround = 3
swReliefTearTypeRip = 1
swSheetMetalReliefTear = 2
swFlangePositionTypeMaterialInside = 1
swFlangePositionTypeMaterialOutside = 2
swFlangeDimTypeOuterVirtualSharp = 1
swFlangeDimTypeInnerVirtualSharp = 2
swFlangeOffsetBlind = 1
swHemTypeOpen = 0
swHemTypeClosed = 1
swHemPositionTypeInside = 0
swBreakCornerTypeFillet = 0
swCornerReliefError_InvalidBody = 2
swMateDISTANCE = 5
swAddMateError_ErrorUknown = 0
swSuppressionChangeOk = 2
swThisConfiguration = 1
swAddMateError_NoError = 1
swFmFillet = 1
swFmBaseFlange = 34
swFmCornerRelief = 120
swFmVarFillet = 23
swFmSweep = 17
swFeatureFilletType_VariableRadius = 1
swCornerReliefBendType_TwoBend = 0
swCornerCircularRelief = 0
swCornerSquareRelief = 1
swCornerTearRelief = 3
swEndCondBlind = 0
swChamferAngleDistance = 1
swChamferVertex = 3
swWrapSketchType_Emboss = 0
swWrapSketchType_Engrave = 1
swWrapMethods_Analytical = 0
swInsertPartImportSolids = 1
swInsertPartBreakLink = 512
swMateTANGENT = 4
swMateAlignALIGNED = 0
swMateAlignANTI_ALIGNED = 1
swMateCOINCIDENT = 0
swMateANGLE = 6
swMateAlignCLOSEST = 2
swSuppressFeature = 0
swMateCONCENTRIC = 1
swComponentHidden = 0
swComponentVisible = 1
swSpecifyDisplayState = 3
swDocASSEMBLY = 2
swOpenDocOptions_Silent = 1
swDocPART = 1
swViewEntityType_Edge = 1
swDxfVersion = 0
swDxfFormat_R2000 = 3
swViewEntityType_SilhouetteEdge = 4
swHelixDefinedBy_PitchAndRevolution = 0
swHelixDefinedBy_HeightAndRevolution = 1
swHelixDefinedBy_HeightAndPitch = 2
swHelixDefinedBy_Spiral = 3
swVariablePitchHelixRegionParameter_Revolution = 0
swVariablePitchHelixRegionParameter_Pitch = 1
swVariablePitchHelixRegionParameter_Height = 2
swVariablePitchHelixRegionParameter_Diameter = 3
swRefPlaneReferenceConstraint_Perpendicular = 2
swRefPlaneReferenceConstraint_Coincident = 4
swRefPlaneReferenceConstraint_OptionOriginOnCurve = 512
swComponentRigidSolving = 0
swComponentFlexibleSolving = 1
swComponentFullyResolved = 2
swSetValue_InThisConfiguration = 1
swSetValue_InSpecificConfigurations = 3
swDelete_Children = 1
swDelete_Absorbed = 2
swMirrorNameSuffix = 1
swMirrorNameCustom = 2
swFmLocalLPattern = 108
swFmLocalCirPattern = 109
swDragTransformTranslation = 0
swDragModeMinimumMove = 0
swDetailingNoOptionSpecified = 0
swOpenDocOptions_ReadOnly = 2
swCustomInfoText = 30
swCustomPropertyReplaceValue = 2
swCustomInfoGetResult_NotPresent = 1
swBOMConfigurationAnchor_TopLeft = 1
swBOMConfigurationAnchor_TopRight = 2
swBOMConfigurationAnchor_BottomLeft = 3
swBOMConfigurationAnchor_BottomRight = 4
swBomType_TopLevelOnly = 2
swNumberingType_Detailed = 1
swDetailingDimensionStandard = 13
swUnitsLinear = 47
import json
import math
import os
import pathlib
import re
import sys
import time
import zipfile
COPY_ZIP_TO_DESKTOP = False
MM = 0.001
step = 'setup'
current_identity = 'setup'
LAST_ZIP = []
LAST_FINISH = []
LAST_FOLDER = []
LAST_SEND = []
BUILDER_VERSION = '2026.12.15.1'
BUDGET_SECONDS = 120
sw_major = 26
api_inputs = ''
call_inputs = ''
mitigations = {}

def record_mitigation(name, primary_failed=False, always=False):
    counts = mitigations.setdefault(name, dict(count=0))
    counts['count'] += 1
    if primary_failed:
        counts['primary_failed'] = counts.get('primary_failed', 0) + 1
        counts.setdefault('fallback_ok', 0)

def mitigation_text():
    entries = []
    for name, counts in mitigations.items():
        entry = name + '=' + str(counts['count'])
        for key in ('primary_failed', 'fallback_ok'):
            if key in counts:
                entry += ',' + key.replace('_', '-') + '=' + str(counts[key])
        entries.append(entry)
    return 'mitigations: ' + (' '.join(entries) or 'none')

def log_mitigations(folder):
    entry = dict(time=time.strftime('%Y-%m-%dT%H:%M:%S%z'), builder=BUILDER_VERSION, recipe=current_identity, step='recipe complete', Erl=0, **{'Err.Number': 0, 'Err.Description': mitigation_text()})
    with (folder / LOG_FILE).open('a', encoding='utf-8') as stream:
        stream.write(dump_json(entry) + '\n')

def set_step(label, procedure=''):
    global step
    step = current_identity + ': ' + (procedure + ' ' if procedure else '') + label
    geometric_call = label.startswith(('Create', 'Select', 'MultiSelect', 'InsertSketch', 'Insert3DSketch', 'InsertSheetMetal', 'AddEdges', 'SketchUseEdge')) or label in ('ActiveSketch', 'MultiplyTransform')
    if api_inputs and geometric_call:
        step += ' inputs(mm)=' + api_inputs
    if call_inputs and geometric_call:
        step += ' call(m)=' + call_inputs
    budget_check()

class BudgetExceeded(Exception):
    """The recipe has used its time budget; raised at the next step, and again at every later step of that recipe (a ladder that swallows it is stopped at its next call)."""
budget = dict(start=0.0, on=False, tripped='')

def budget_check():
    """Stop the recipe at this step when it has run over BUDGET_SECONDS: no further candidates or retries."""
    if not budget['on'] or time.perf_counter() - budget['start'] <= BUDGET_SECONDS:
        return
    if not budget['tripped']:
        budget['tripped'] = 'time budget: over %d s at %s' % (BUDGET_SECONDS, step)
    raise BudgetExceeded(budget['tripped'])

class KFactorFailed(Exception):
    """Round 23, kfactor-continue-diagnostic: the K-factor could not be set, the recipe was carried on to the end (nothing saved); the text starts with
    the K-factor error and ends with what the later features did."""

def diagnostic_error(exc):
    if isinstance(exc, KFactorFailed):
        return safe_error(exc)
    return step + ': ' + safe_error(exc)

class NotScripted(Exception):
    pass

class TemplateError(RuntimeError):
    pass
BUILTIN_TEMPLATES = ('<NewPart>', '<NewAssembly>', '<Empty>', '<EmptyDrawing>')
TEMPLATE_SEARCH_DEPTH = 8
TEMPLATE_SEARCH_BUDGET = 20000
template_cache = {}
template_pending = []
template_root = []

def template_say(text):
    if run_folder:
        log_line(run_folder[0], 'template', text)
    else:
        template_pending.append(text)

def find_by_ext(path, ext, standard, depth, budget, first):
    """A recursive, case-insensitive search of path for files named *.ext (depth 8, a shared budget of entries): the file named `standard` wins
    wherever it is; else the first other file is left in `first`."""
    if depth > TEMPLATE_SEARCH_DEPTH or budget[0] <= 0:
        return ''
    try:
        entries = sorted(pathlib.Path(path).iterdir())
    except OSError:
        return ''
    for item in entries:
        budget[0] -= 1
        try:
            hit = item.is_file() and item.suffix.lower() == '.' + ext
        except OSError:
            continue
        if hit:
            if item.name.lower() == standard.lower():
                return str(item)
            if not first:
                first.append(str(item))
    for item in entries:
        if budget[0] <= 0:
            break
        budget[0] -= 1
        try:
            folder = item.is_dir() and (not item.is_symlink())
        except OSError:
            continue
        if folder:
            hit = find_by_ext(item, ext, standard, depth + 1, budget, first)
            if hit:
                return hit
    return ''

def program_roots():
    """Where SolidWorks keeps what it ships: every %ProgramData%\\SOLIDWORKS* folder and %ProgramFiles%\\SOLIDWORKS Corp."""
    roots = []
    data = environment_value('PROGRAMDATA')
    if data:
        try:
            roots += [str(p) for p in sorted(pathlib.Path(data).iterdir()) if p.name.upper().startswith('SOLIDWORKS') and p.is_dir()]
        except OSError:
            pass
    files = environment_value('PROGRAMFILES')
    if files:
        roots.append(str(pathlib.Path(files) / 'SOLIDWORKS Corp'))
    return roots

def search_roots(app):
    """The folders searched when the usual places hold no template: the File Locations template folders, every %ProgramData%\\SOLIDWORKS* folder,
    %ProgramFiles%\\SOLIDWORKS Corp and %PUBLIC%."""
    set_step('GetUserPreferenceStringValue', 'search_roots')
    roots = [p.strip() for p in str(app.GetUserPreferenceStringValue(swFileLocationsDocumentTemplates)).split(';') if p.strip()]
    roots += program_roots()
    if environment_value('PUBLIC'):
        roots.append(environment_value('PUBLIC'))
    return roots

def shipped_part():
    """A .sldprt that ships with SolidWorks (Program Files\\SOLIDWORKS Corp, or a ProgramData\\SOLIDWORKS* folder), or ''."""
    budget, first = ([2 * TEMPLATE_SEARCH_BUDGET], [])
    for root in program_roots():
        hit = find_by_ext(root, 'sldprt', '', 0, budget, first)
        if first:
            return first[0]
    return ''

def make_part_template(app):
    """Last route for a part: open a part that ships with SolidWorks read-only, delete every feature after the origin so no body is left and save it
    as FixtureBuilder-Part.prtdot in a template folder under the neutral output root (never under the user's folder). Returns the path or ''."""
    import pythoncom
    from win32com.client import VARIANT
    source = shipped_part()
    if not source:
        template_say('part template: no part shipped with SolidWorks was found to make a template from')
        return ''
    errors = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
    warnings = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
    set_step('OpenDoc6', 'make_part_template')
    part = app.OpenDoc6(source, swDocPART, 3, '', errors, warnings)
    if part is None:
        template_say('part template: could not open %s (error %s)' % (pathlib.Path(source).name, errors.value))
        return ''
    set_step('GetTitle', 'make_part_template')
    title = part.GetTitle()
    try:
        set_step('ClearSelection2', 'make_part_template')
        part.ClearSelection2(True)
        set_step('FirstFeature', 'make_part_template')
        feature, after_origin = (part.FirstFeature(), False)
        while feature is not None:
            if after_origin:
                set_step('Select2', 'make_part_template')
                feature.Select2(True, -1)
            set_step('GetTypeName2', 'make_part_template')
            if feature.GetTypeName2() == 'OriginProfileFeature':
                after_origin = True
            set_step('GetNextFeature', 'make_part_template')
            feature = feature.GetNextFeature()
        try:
            set_step('DeleteSelection2', 'make_part_template')
            deleted = part.Extension.DeleteSelection2(3)
        except Exception:
            deleted = False
        if not deleted:
            set_step('EditDelete', 'make_part_template')
            part.EditDelete()
        set_step('ForceRebuild3', 'make_part_template')
        part.ForceRebuild3(False)
        set_step('GetBodies2', 'make_part_template')
        if part.GetBodies2(0, False):
            template_say('part template: %s still has a body after its features were deleted; not used' % pathlib.Path(source).name)
            return ''
        folder = pathlib.Path(template_root[0]) / 'template' if template_root else None
        if folder is None or personal_why(str(folder)):
            template_say('part template: no neutral folder to save the made template in')
            return ''
        folder.mkdir(parents=True, exist_ok=True)
        out = folder / 'FixtureBuilder-Part.prtdot'
        set_step('SaveAs', 'make_part_template')
        if not part.Extension.SaveAs(str(out), 0, 1, None, errors, warnings) or not out.is_file():
            template_say('part template: saving the made template failed (error %s)' % errors.value)
            return ''
        template_say('part template: made FixtureBuilder-Part.prtdot from %s (features deleted, no body)' % pathlib.Path(source).name)
        return str(out)
    finally:
        try:
            set_step('CloseDoc', 'make_part_template')
            app.CloseDoc(title)
        except Exception:
            pass

def built_in_document(app, kind):
    """One test document from SolidWorks' own new-document calls, closed again; the stand-in that works, or ''."""
    if kind == 'part':
        set_step('NewPart', 'built_in_document')
        tries = [('<NewPart>', lambda: app.NewPart()), ('<Empty>', lambda: app.NewDocument('', 0, 0.0, 0.0))]
    elif kind == 'assembly':
        set_step('NewAssembly', 'built_in_document')
        tries = [('<NewAssembly>', lambda: app.NewAssembly()), ('<Empty>', lambda: app.NewDocument('', 0, 0.0, 0.0))]
    else:
        set_step('NewDocument', 'built_in_document')
        tries = [('<EmptyDrawing>', lambda: app.NewDocument('', 12, 0.2794, 0.4318))]
    for name, make in tries:
        try:
            test = make()
        except Exception as exc:
            template_say('%s template: %s gave nothing (%s)' % (kind, name, safe_error(exc)))
            continue
        if test is None:
            template_say('%s template: %s gave nothing' % (kind, name))
            continue
        try:
            set_step('CloseDoc', 'built_in_document')
            app.CloseDoc(test.GetTitle())
        except Exception:
            pass
        template_say("%s template: SolidWorks' own %s made one test document: used for every recipe" % (kind, name))
        return name
    return ''

def new_document(app, template):
    """app.NewDocument for a resolved template: a file path, or one of the built-in stand-ins."""
    if template == '<NewPart>':
        set_step('NewPart', 'new_document')
        return app.NewPart()
    if template == '<NewAssembly>':
        set_step('NewAssembly', 'new_document')
        return app.NewAssembly()
    if template == '<Empty>':
        set_step('NewDocument', 'new_document')
        return app.NewDocument('', 0, 0.0, 0.0)
    if template == '<EmptyDrawing>':
        set_step('NewDocument', 'new_document')
        return app.NewDocument('', 12, 0.2794, 0.4318)
    set_step('NewDocument', 'new_document')
    return app.NewDocument(template, 0, 0.0, 0.0)

def resolve_template(app, kind):
    """The template for a kind, once per run: the override, the default preference, GetDocumentTemplate, the File Locations folders (the standard
    name, then any template of the kind, then the install's language folders), a recursive search, then SolidWorks' own new document (and, for a
    part, a template made from a part that ships with SolidWorks). The log says what was used and where it looked."""
    if kind in template_cache:
        if isinstance(template_cache[kind], Exception):
            raise template_cache[kind]
        return template_cache[kind]
    try:
        found = find_template(app, kind)
    except TemplateError as exc:
        template_cache[kind] = exc
        raise
    template_cache[kind] = found
    return found

def find_template(app, kind):
    override, preference, filename, mode = {'part': (TEMPLATE_PART, swDefaultTemplatePart, 'part.prtdot', 1), 'assembly': (TEMPLATE_ASSEMBLY, swDefaultTemplateAssembly, 'assem.asmdot', 2), 'drawing': (TEMPLATE_DRAWING, swDefaultTemplateDrawing, 'drawing.drwdot', 3)}[kind]
    tried = []

    def existing(path, how):
        tried.append(str(path))
        if pathlib.Path(path).is_file():
            template_say('%s template: %s (%s)' % (kind, pathlib.Path(path).name, how))
            return True
        return False
    if override:
        if existing(override, 'the override in the macro'):
            return override
    set_step('GetUserPreferenceStringValue', 'find_template')
    default = app.GetUserPreferenceStringValue(preference)
    if default and existing(default, 'the default template'):
        return default
    try:
        set_step('GetDocumentTemplate', 'find_template')
        asked = str(app.GetDocumentTemplate(mode, '', 0, 0.0, 0.0) or '')
    except Exception:
        asked = ''
    tried.append('GetDocumentTemplate')
    if asked and existing(asked, 'GetDocumentTemplate'):
        return asked
    set_step('GetUserPreferenceStringValue', 'find_template')
    folders = [p.strip() for p in app.GetUserPreferenceStringValue(swFileLocationsDocumentTemplates).split(';') if p.strip()]
    install = pathlib.Path(app.GetExecutablePath())
    if install.suffix.lower() == '.exe':
        install = install.parent
    set_step('GetCurrentLanguage', 'find_template')
    language = install / 'lang' / app.GetCurrentLanguage()
    folders += [language, language / 'Tutorial']
    for folder in folders:
        folder = pathlib.Path(folder)
        canonical = folder / filename
        if existing(canonical, 'in a template folder'):
            return str(canonical)
        pattern = '*' + pathlib.Path(filename).suffix
        tried.append(str(folder / pattern))
        for path in sorted(folder.glob(pattern)):
            if path != canonical and existing(path, 'in a template folder'):
                return str(path)
    roots = search_roots(app)
    budget, first, hit = ([TEMPLATE_SEARCH_BUDGET], [], '')
    for root in roots:
        tried.append(root + ' (and below)')
        hit = find_by_ext(root, pathlib.Path(filename).suffix[1:], filename, 0, budget, first)
        if hit:
            break
    hit = hit or (first[0] if first else '')
    if hit:
        template_say('%s template: %s (found by searching below %s)' % (kind, pathlib.Path(hit).name, '; '.join(roots)))
        return hit
    template_say("%s template: none found (looked in: %s); trying SolidWorks' own new document" % (kind, '; '.join(tried)))
    built_in = built_in_document(app, kind)
    if built_in:
        return built_in
    if kind == 'part':
        made = make_part_template(app)
        if made:
            return made
    raise TemplateError('SolidWorks has no %s template installed: run the SolidWorks installer > Modify and add templates' % kind)

def check(value, message):
    if value is None or value is False:
        raise RuntimeError(message)
    return value

def axis(value):
    sign = -1 if value.startswith('-') else 1
    return tuple((sign if c == value[-1] else 0 for c in 'XYZ'))

def matrix_usable(m):
    """IMathTransform.ArrayData: rotation 0-8, translation 9-11, scale 12."""
    if m is None or len(m) < 13 or (not all((math.isfinite(v) for v in m[:13]))):
        return False
    rows = [m[0:3], m[3:6], m[6:9]]
    for i in range(3):
        for j in range(3):
            dot = sum((a * b for a, b in zip(rows[i], rows[j])))
            if abs(dot - (1 if i == j else 0)) > 1e-06:
                return False
    return abs(m[12]) > 1e-09

def matrix_point(m, p):
    """Row-vector convention: local = (p x R) * scale + translation."""
    return tuple(((p[0] * m[j] + p[1] * m[3 + j] + p[2] * m[6 + j]) * m[12] + m[9 + j] for j in range(3)))

def mm_list(values):
    """Compact millimeters for a probe note: 5 significant digits, no negative zero."""
    return ','.join(('%.5g' % (0.0 if abs(v) < 1e-09 else v) for v in values))

def api_interface(obj, name):
    """Query the documented COM interface using the installed type library's IID."""
    import pythoncom
    from win32com.client import dynamic
    set_step('GetContainingTypeLib', 'api_interface')
    library, _ = obj._oleobj_.GetTypeInfo().GetContainingTypeLib()
    for candidate in ('I' + name, name):
        set_step('GetTypeInfoCount', 'api_interface')
        for index in range(library.GetTypeInfoCount()):
            set_step('GetDocumentation', 'api_interface')
            if library.GetDocumentation(index)[0] != candidate:
                continue
            set_step('GetTypeAttr', 'api_interface')
            attributes = library.GetTypeInfo(index).GetTypeAttr()
            if attributes.typekind == 4:
                set_step('Dispatch', 'api_interface')
                return dynamic.Dispatch(obj._oleobj_.QueryInterface(attributes[0], pythoncom.IID_IDispatch))
    raise RuntimeError('SolidWorks interface unavailable: ' + name)

def select(doc, entity, append=False, mark=0, topology=True, view=None):
    global call_inputs
    if topology:
        entity = api_interface(entity, 'Entity')
    set_step('CreateSelectData', 'select')
    data = doc.SelectionManager.CreateSelectData()
    set_step('Mark', 'select')
    data.Mark = mark
    if view is not None:
        set_step('View', 'select')
        data.View = view
    modern = topology
    set_step('GetSelectedObjectCount2', 'select')
    before = doc.SelectionManager.GetSelectedObjectCount2(-1) if modern else 0
    try:
        set_step('Select4', 'select')
        selected = entity.Select4(append, data)
    except Exception:
        if not modern:
            raise
        selected = False
    after_select4 = before
    if not selected and modern:
        set_step('GetSelectedObjectCount2', 'select')
        after_select4 = doc.SelectionManager.GetSelectedObjectCount2(-1)
        call_inputs += ' select4=False selected-before=%d after-select4=%d' % (before, after_select4)
        if select4_grew(append, before, after_select4):
            record_mitigation('select4-false-but-selected', primary_failed=True)
            mitigations['select4-false-but-selected']['fallback_ok'] += 1
            selected = True
    if not selected and modern:
        import pythoncom
        from win32com.client import VARIANT
        record_mitigation('select4->multiselect2', primary_failed=True)
        set_step('MultiSelect2', 'select')
        selected = doc.Extension.MultiSelect2(VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_DISPATCH, (entity,)), append, data) == 1
        if not selected and append:
            selected = append_count_confirms(doc, before, after_select4)
        if selected:
            mitigations['select4->multiselect2']['fallback_ok'] += 1
    check(selected, 'entity selection failed: append=%s mark=%s' % (append, mark))

def select4_grew(append, before, after):
    """Did a Select4 that returned False select the entity anyway?

    Appending: the selection grew by exactly one. Replacing: only from an empty
    selection to exactly one; otherwise the count cannot tell, so fall back."""
    return after == before + 1 if append else before == 0 and after == 1

def append_count_confirms(doc, before, after_select4=None):
    """An appending MultiSelect2 may report the whole selection count, not 1.

    Field evidence (revision 34.4.0): the first entity (append=False) returned 1,
    every appended second entity failed the "== 1" test. Accept it when the
    selection grew by exactly the one entity since before Select4."""
    global call_inputs
    record_mitigation('multiselect2-append-count', primary_failed=True)
    set_step('GetSelectedObjectCount2', 'append_count_confirms')
    after = doc.SelectionManager.GetSelectedObjectCount2(-1)
    call_inputs += ' selected-before=%d after-select4=%s after=%d' % (before, '-' if after_select4 is None else after_select4, after)
    set_step('MultiSelect2', 'append_count_confirms')
    if after != before + 1:
        return False
    mitigations['multiselect2-append-count']['fallback_ok'] += 1
    return True

def log_line(folder, label, text):
    entry = dict(time=time.strftime('%Y-%m-%dT%H:%M:%S%z'), builder=BUILDER_VERSION, recipe=current_identity, step=label, Erl=0, **{'Err.Number': 0, 'Err.Description': scrub_text(text)})
    with (folder / LOG_FILE).open('a', encoding='utf-8') as stream:
        stream.write(dump_json(entry) + '\n')
ATTACH_LINE = 'Attach this file in the DM:'

def emptied_line():
    """'' unless the sweep had to empty or delete a text file it could not clean: then the volunteer is told the zip is incomplete."""
    if not emptied_files:
        return ''
    return '\n%d file(s) could not be cleaned and were emptied: %s' % (len(emptied_files), ', '.join(emptied_files))

def zip_ready(archive):
    """The zip exists and holds something (an empty zip is 22 bytes)."""
    try:
        return pathlib.Path(archive).is_file() and pathlib.Path(archive).stat().st_size > 22
    except OSError:
        return False

def make_zip(app, folder, results, archive):
    """The run's zip, checked by looking for the file. An old zip or error file of the same name (a manual Send to, an earlier run) is deleted first and
    before every attempt, so it never counts and is never shown; an attempt that fails part way deletes its partial zip. A second try after closing
    every document (zip-verify-retry, its error text kept in <folder>-zip-error.txt), then a stored (uncompressed) zip (zip-shell-application, the
    macro's Shell.Application route). Counted in a `mitigations:` line of its own (the recipes' lines are written before the zip). Never raises."""
    if private_stuck:
        return False
    if any((p.name.lower().startswith('fixturescan-') for p in folder.rglob('*'))):
        log_line(folder, 'zip', 'zip refused: scan temp in output folder')
        return False
    names = list(dict.fromkeys(['results.json'] + [n for r in results if not r.get('private') for n in r['files']]))
    if (folder / 'selection.json').exists():
        names.append('selection.json')
    if (folder / LOG_FILE).exists():
        names.append(LOG_FILE)
    error_file = folder.parent / (folder.name + '-zip-error.txt')
    counts = {}

    def count(name, primary_failed=False, ok=False):
        entry = counts.setdefault(name, dict(count=0, primary_failed=0, fallback_ok=0))
        entry['count'] += 0 if ok else 1
        entry['primary_failed'] += 1 if primary_failed else 0
        entry['fallback_ok'] += 1 if ok else 0

    def remove_old():
        for old in (archive, error_file):
            try:
                pathlib.Path(old).unlink()
            except OSError:
                pass

    def attempt(method):
        remove_old()
        try:
            with zipfile.ZipFile(archive, 'w', method) as bundle:
                for name in names:
                    bundle.write(folder / name, folder.name + '/' + name)
        except Exception as exc:
            try:
                pathlib.Path(archive).unlink()
            except OSError:
                pass
            try:
                error_file.write_text(safe_error(exc), encoding='ascii', errors='replace')
            except Exception:
                pass
            return False
        return zip_ready(archive)

    def error_head():
        try:
            return scrub_text(' '.join(error_file.read_text(encoding='ascii', errors='replace').split()))[:300] or 'no error text'
        except Exception:
            return 'no error text'

    def finish(made):
        if counts:
            log_line(folder, 'zip', 'mitigations: ' + ' '.join(('%s=%d,primary-failed=%d,fallback-ok=%d' % (n, c['count'], c['primary_failed'], c['fallback_ok']) for n, c in counts.items())))
        return made
    remove_old()
    if attempt(zipfile.ZIP_DEFLATED):
        return True
    log_line(folder, 'zip', 'zip: no zip was written; ' + error_head())
    count('zip-verify-retry', primary_failed=True)
    try:
        set_step('CloseAllDocuments', 'make_zip')
        app.CloseAllDocuments(True)
    except Exception:
        pass
    if attempt(zipfile.ZIP_DEFLATED):
        count('zip-verify-retry', ok=True)
        log_line(folder, 'zip', 'zip-verify-retry: the second attempt wrote the zip')
        return finish(True)
    log_line(folder, 'zip', 'zip-verify-retry: still no zip; ' + error_head())
    count('zip-shell-application', primary_failed=True)
    if attempt(zipfile.ZIP_STORED):
        count('zip-shell-application', ok=True)
        log_line(folder, 'zip', 'zip-shell-application: the stored zip was written')
        return finish(True)
    log_line(folder, 'zip', 'zip-shell-application: no zip either; the folder is complete, the person zips it by hand')
    return finish(False)

def unattended():
    """No person is watching: FIXTURE_UNATTENDED=1, or output that is not a console."""
    if os.environ.get('FIXTURE_UNATTENDED', '').strip() == '1':
        return True
    try:
        return not sys.stdout.isatty()
    except Exception:
        return True

def reveal_file(path):
    """Select the file in Explorer. Never raises, never waits."""
    try:
        import subprocess
        set_step('Popen', 'reveal_file')
        subprocess.Popen(['explorer', '/select,' + str(path)])
    except Exception:
        pass

def desktop_folder():
    """The Desktop as Windows resolves it: WScript.Shell SpecialFolders('Desktop'), then Shell.Application's Desktop namespace when that is empty.
    Never a typed or USERPROFILE-built path. '' when neither answers."""
    import win32com.client
    asks = (lambda: win32com.client.Dispatch('WScript.Shell').SpecialFolders('Desktop'), lambda: win32com.client.Dispatch('Shell.Application').Namespace(0).Self.Path)
    for ask in asks:
        try:
            found = str(ask() or '').strip()
        except Exception:
            found = ''
        if found:
            return found
    return ''

def copy_to_desktop(folder, archive):
    """Copy the run's checked zip, and nothing else, to the Desktop. Returns the copy's path, or None (the zip stays where it is; the reason is
    logged without a path). Only a zip that exists, holds something and that no check held back is ever copied. Never raises."""
    if not COPY_ZIP_TO_DESKTOP:
        log_line(folder, 'desktop', 'Desktop copy: off by setting; the zip stays in the output folder')
        return None
    archive = pathlib.Path(archive)
    try:
        if sweep_failed or private_stuck or archive.suffix.lower() != '.zip' or (not zip_ready(archive)):
            log_line(folder, 'desktop', 'Desktop copy: not made (no checked zip to copy)')
            return None
        desktop = desktop_folder()
        if not desktop:
            log_line(folder, 'desktop', 'Desktop copy: not made (Windows names no Desktop folder); the zip stays in the output folder')
            return None
        if not pathlib.Path(desktop).is_dir():
            log_line(folder, 'desktop', 'Desktop copy: not made (the Desktop folder is missing); the zip stays in the output folder')
            return None
        target = pathlib.Path(desktop) / archive.name
        import win32com.client
        try:
            win32com.client.Dispatch('Scripting.FileSystemObject').CopyFile(str(archive), str(target), True)
            same = target.is_file() and target.stat().st_size == archive.stat().st_size
        except Exception as exc:
            same = False
            log_line(folder, 'desktop', 'Desktop copy: not made (%s); the zip stays in the output folder' % safe_error(exc))
        else:
            if not same:
                log_line(folder, 'desktop', 'Desktop copy: not made (the copy is not the same size); the zip stays in the output folder')
        if not same:
            try:
                target.unlink()
            except OSError:
                pass
            return None
        log_line(folder, 'desktop', 'copied to the Desktop')
        return target
    except Exception as exc:
        log_line(folder, 'desktop', 'Desktop copy: not made (%s); the zip stays in the output folder' % safe_error(exc))
        return None

def finish_log_text(text, send, copied, archive):
    """The finish text for the log: the Desktop path is never written; <Desktop>\\<zip name> stands in for it."""
    if copied:
        return text.replace(str(send), '<Desktop>\\' + pathlib.Path(str(archive)).name)
    return text

def drawing_axis(matrix):
    """The model axis a drawing view looks along (0, 1, 2), from IView.ModelToViewTransform.ArrayData.

    Row-vector convention (as every transform here): view = (model x R) * scale + t, so the view's z
    axis is column 2 of R. Round 8 (field, 34.4.0): the view projected beside the Top view has the rows
    (0,0,1), (-1,0,0), (0,-1,0), so its z column names X and its z row names Y; the old "column and row
    must agree" test failed a perfectly good Right view. The rotation must be a signed axis permutation
    (every row and every column holds exactly one +-1 and zeros, within 1e-9); anything else (a tilted or
    oblique view) fails. The convention is confirmed by the same field data: the view's origin offset
    (0.16, 0.15, 0) m is the model box centre run through the rows as row vectors, at the sheet position
    the view was placed at."""
    if not matrix_usable(matrix):
        raise RuntimeError('the drawing view transform is not a rotation: ' + repr(tuple(matrix)))
    rotation = tuple((float(v) for v in matrix[0:9]))
    for line in (rotation[0:3], rotation[3:6], rotation[6:9], rotation[0::3], rotation[1::3], rotation[2::3]):
        ones = [v for v in line if abs(abs(v) - 1) <= 1e-09]
        zeros = [v for v in line if abs(v) <= 1e-09]
        if len(ones) != 1 or len(zeros) != 2:
            raise RuntimeError('the drawing view is not an axis-aligned view: its rotation is not a signed axis permutation: %s' % (rotation,))
    return next((i for i in range(3) if abs(rotation[3 * i + 2]) > 0.5))

def view_to_model(matrix, point):
    """Undo IView.ModelToViewTransform for a point (row-vector convention, orthonormal rotation)."""
    v = [(point[j] - matrix[9 + j]) / matrix[12] for j in range(3)]
    return tuple((sum((v[j] * matrix[3 * i + j] for j in range(3))) for i in range(3)))

def flat(point, drop):
    return tuple((point[i] for i in range(3) if i != drop))

def near(a, b, tol=1e-06):
    return all((abs(x - y) <= tol for x, y in zip(a, b)))

def view_edge_records(entities):
    """The line and circle records (entity, points in the coordinates SolidWorks reports) of a list of IEdge."""
    found = []
    for entity in entities:
        set_step('GetCurve', 'view_edge_records')
        curve = entity.GetCurve()
        if curve is None:
            continue
        set_step('IsLine', 'view_edge_records')
        if curve.IsLine():
            set_step('GetPoint', 'view_edge_records')
            found.append(dict(kind='line', entity=entity, points=[tuple(entity.GetStartVertex().GetPoint()), tuple(entity.GetEndVertex().GetPoint())]))
        else:
            set_step('IsCircle', 'view_edge_records')
            if curve.IsCircle():
                set_step('CircleParams', 'view_edge_records')
                parameters = tuple(curve.CircleParams)
                found.append(dict(kind='circle', entity=entity, points=[tuple(parameters[0:3])], radius=parameters[6], axis=tuple(parameters[3:6]), raw=parameters))
    return found

def view_component_label(name2, assembly=''):
    """The component name a drawing view's IComponent2.Name2 stands for: a prefix that is exactly the assembly's own name (F10a/block-1) and any
    "@..." suffix (block-1@F10a) removed, then the trailing -<digits> (the instance number). Compared without regard to case. A component under any
    other prefix (sub-1/pin-1) is not top-level: its label keeps the "/", so it never matches a top-level name."""
    text = str(name2).split('@')[0]
    head, slash, tail = text.partition('/')
    if slash and assembly and re.fullmatch(re.escape(str(assembly)) + '(?:-[0-9]+)?', head, re.I) and ('/' not in tail):
        text = tail
    return re.sub('-\\d+$', '', text)
IDENTITY_TRANSFORM = (1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0)

def component_transform(component):
    """The component's real transform (IComponent2.Transform2, else IComponent2.GetTotalTransform(True)) as IMathTransform.ArrayData (rotation 0-8,
    translation 9-11 in meters, scale 12), or None when neither can be read or it is not a rotation."""
    set_step('Transform2', 'component_transform')
    for read in (lambda: component.Transform2, lambda: component.GetTotalTransform(True)):
        try:
            set_step('ArrayData', 'component_transform')
            data = tuple((float(v) for v in read().ArrayData))
        except Exception:
            continue
        if matrix_usable(data):
            return data[:13]
    return None

def transform_is_identity(m):
    return all((abs(a - b) <= 1e-09 for a, b in zip(m[:13], IDENTITY_TRANSFORM)))

def transform_text(m):
    """The translation in mm (and a note when the transform also turns or scales), as logged for the frame an edge list was read in."""
    rotated = any((abs(a - b) > 1e-09 for a, b in zip(m[:9] + (m[12],), IDENTITY_TRANSFORM[:9] + (1.0,))))
    return '(%s) mm%s' % (','.join(('%.9g' % round(v / MM, 6) for v in m[9:12])), ', rotated or scaled' if rotated else '')

def transform_direction(m, v):
    """A direction (a circle's axis) through the transform's rotation only."""
    return tuple((v[0] * m[j] + v[1] * m[3 + j] + v[2] * m[6 + j] for j in range(3)))

def silhouette_records(entities):
    """The straight silhouette edges (the side outline of a cylinder seen across its axis is one, not a model edge) of the entities
    IView.GetVisibleEntities2(component, swViewEntityType_SilhouetteEdge) answers, as line records marked silhouette. These are ISilhouetteEdge, not
    IEdge: GetCurve, GetStartPoint and GetEndPoint (an IMathPoint, read through ArrayData), and no vertices. An entity that cannot be read is counted and
    logged once (the error class), never dropped silently."""
    found, unreadable, error = ([], 0, '')
    for entity in entities:
        try:
            set_step('GetCurve', 'silhouette_records')
            curve = entity.GetCurve()
            set_step('IsLine', 'silhouette_records')
            line = curve is not None and bool(curve.IsLine())
            set_step('ArrayData', 'silhouette_records')
            start = tuple((float(v) for v in entity.GetStartPoint().ArrayData[:3]))
            set_step('ArrayData', 'silhouette_records')
            end = tuple((float(v) for v in entity.GetEndPoint().ArrayData[:3]))
        except Exception as exc:
            unreadable, error = (unreadable + 1, type(exc).__name__)
            continue
        if line:
            found.append(dict(kind='line', entity=entity, points=[start, end], silhouette=True))
    if unreadable and run_folder:
        log_line(run_folder[0], 'option', 'drawing: %d silhouette edge%s could not be read (ISilhouetteEdge GetCurve, GetStartPoint or GetEndPoint raised %s)' % (unreadable, '' if unreadable == 1 else 's', error))
    return found

def assembly_view_edges(view, components, assembly='', silhouettes=False):
    """The edge records of the drawing view of an assembly (D19a): IView.GetVisibleEntities2 takes the component whose edges are wanted (Nothing
    gives a part's), so each component the view shows is asked in turn (IView.GetVisibleComponents). `components` is the plan's list of
    {name, low, high, shift}: the box of the component in the assembly (meters) and where its own origin stands in the assembly.

    The frame of a component's edge points: SolidWorks reports them in the component's own (part) frame, so the component's real transform
    (IComponent2.Transform2, else GetTotalTransform; the plan's shift when neither reads) is tried first, mapping them into assembly coordinates, and
    the points as they are (assembly coordinates) only when the transform does not bring them into the component's box. Taking the points as
    assembly coordinates first, when they happened to lie in the box, mislabelled a pin's rim at its own z 20 as being at z 20 in the assembly (it is at
    z 30). The frame used is logged with its translation in mm (mitigation drawing-assembly-edges-part-space when the transform was used); when no frame
    puts all the points in the box, the recipe fails naming the component.

    silhouettes: also ask each component for its silhouette edges (swViewEntityType_SilhouetteEdge) and keep the straight ones that lie in the same
    box (records marked silhouette). Returns the records."""
    set_step('GetName2', 'assembly_view_edges')
    name = view.GetName2()
    wanted = {c['name'].lower(): c for c in components}
    set_step('GetVisibleComponents', 'assembly_view_edges')
    shown = list(view.GetVisibleComponents() or ())
    if not shown:
        raise RuntimeError('%s: GetVisibleComponents returned no components' % name)
    set_step('Name2', 'assembly_view_edges')
    names = [str(component.Name2) for component in shown]
    if run_folder and (not silhouettes):
        log_line(run_folder[0], 'option', 'drawing: view %s shows %d component%s: %s' % (name, len(names), '' if len(names) == 1 else 's', ', '.join(names)))
    records, seen = ([], set())
    for component in shown:
        set_step('Name2', 'assembly_view_edges')
        key = view_component_label(component.Name2, assembly).lower()
        if key not in wanted:
            continue
        label = wanted[key]['name']
        seen.add(label)
        set_step('GetVisibleEntities2', 'assembly_view_edges')
        entities = list(view.GetVisibleEntities2(component, swViewEntityType_Edge) or ())
        found = view_edge_records(entities)
        if not found:
            raise RuntimeError('%s: GetVisibleEntities2 returned no edges for the component %s' % (name, label))
        box = wanted[label]
        real = component_transform(component)
        planned = real or IDENTITY_TRANSFORM[:9] + tuple(box['shift']) + (1.0,)

        def fits(m, group):
            return all((box['low'][i] - 1e-06 <= q[i] <= box['high'][i] + 1e-06 for r in group for p in r['points'] for q in [matrix_point(m, p)] for i in range(3)))
        frames = []
        if not transform_is_identity(planned):
            frames.append((('component transform ' if real else 'planned placement ') + transform_text(planned), planned, 'drawing-assembly-edges-part-space'))
        frames.append(('identity' if not frames else 'identity (the %s did not bring the points into the box)' % frames[0][0], IDENTITY_TRANSFORM, ''))
        for frame, matrix, rung in frames:
            if fits(matrix, found):
                break
        else:
            raise RuntimeError('%s: the edge points of the component %s lie outside its box %s mm in assembly coordinates and in part coordinates moved to its place' % (name, label, [[round(v / MM, 6) for v in box['low']], [round(v / MM, 6) for v in box['high']]]))
        if rung:
            record_mitigation(rung, primary_failed=True, always=True)
            mitigations[rung]['fallback_ok'] += 1
        extra = []
        if silhouettes:
            set_step('GetVisibleEntities2', 'assembly_view_edges')
            extra = silhouette_records(list(view.GetVisibleEntities2(component, swViewEntityType_SilhouetteEdge) or ()))
            extra = [r for r in extra if fits(matrix, [r])]
        for record in found + extra:
            record['points'] = [matrix_point(matrix, p) for p in record['points']]
            if 'raw' in record:
                axis = transform_direction(matrix, record['raw'][3:6])
                record['axis'] = axis
                record['raw'] = tuple(record['points'][0]) + tuple(axis) + tuple(record['raw'][6:])
            record['component'] = label
            set_step('Name2', 'assembly_view_edges')
            record['asked_component'] = str(component.Name2)
            record['edge_count'] = len(entities)
            record['edge_frame'] = frame
        records += found + extra
    missing = sorted((c['name'] for c in components if c['name'] not in seen))
    if missing:
        raise RuntimeError('%s: the view shows no edges of the component %s; the view showed: %s' % (name, ', '.join(missing), ', '.join(names)))
    return records

def drawing_miss(view, records, value):
    """One bounded sample per view, using the same model frame as the requested points. The edges come first, a component's silhouette
    edges (when they were asked for) after them, counted apart."""
    groups = {}
    for record in records:
        groups.setdefault(record.get('asked_component', ''), []).append(record)
    parts = []
    remaining = 8

    def sample_of(group):
        nonlocal remaining
        text = '; '.join(('-'.join((','.join(('%.9g' % (c / MM) for c in p)) for p in r['model_points'])) for r in group[:remaining]))
        remaining = max(0, remaining - len(group))
        return text
    for component, found in groups.items():
        edges = [r for r in found if not r.get('silhouette')]
        outlines = [r for r in found if r.get('silhouette')]
        first = found[0]
        text = '(%s) %d edges, frame %s: %s' % (component, first['edge_count'], first['edge_frame'], sample_of(edges))
        if outlines:
            text += '; %d silhouette edges: %s' % (len(outlines), sample_of(outlines))
        parts.append(text)
    set_step('GetName2', 'drawing_miss')
    return 'drawing: miss %g: %s %s' % (value, view.GetName2(), '; '.join(parts))

def drawing_edges(view, bbox, components=None, assembly='', silhouettes=False):
    """The visible line and circle edges of a drawing view, in model meters, flattened along the
    view's axis. Entity coordinates are taken as model coordinates; when they do not all lie inside
    the model's box they are tried as view coordinates (undoing the view transform), and when that
    fails too the recipe fails naming both. An assembly's view is read component by component
    (`components`, assembly_view_edges). silhouettes: the straight silhouette edges of the view (a cylinder's side outline across its axis) are read too, as
    line records marked silhouette. Returns (records, drop axis, space name)."""
    set_step('GetName2', 'drawing_edges')
    name = view.GetName2()
    set_step('ArrayData', 'drawing_edges')
    matrix = tuple((float(v) for v in view.ModelToViewTransform.ArrayData))
    drop = drawing_axis(matrix)
    if components:
        found = assembly_view_edges(view, components, assembly, silhouettes)
    else:
        set_step('GetVisibleEntities2', 'drawing_edges')
        raw = view.GetVisibleEntities2(None, swViewEntityType_Edge)
        entities = list(raw or ())
        if not entities:
            raise RuntimeError('%s: GetVisibleEntities2 returned no edges' % name)
        found = view_edge_records(entities)
        if silhouettes:
            set_step('GetVisibleEntities2', 'drawing_edges')
            found += silhouette_records(list(view.GetVisibleEntities2(None, swViewEntityType_SilhouetteEdge) or ()))
    if not found:
        raise RuntimeError('%s: none of its visible edges is a line or a circle' % name)
    low, high = ([c * MM for c in row] for row in bbox)

    def inside(point):
        return all((low[i] - 1e-06 <= point[i] <= high[i] + 1e-06 for i in range(3)))
    for space, convert in (('model', lambda p: p), ('view', lambda p: view_to_model(matrix, p))):
        if all((inside(convert(p)) for record in found for p in record['points'])):
            break
    else:
        sample = found[0]['points'][0]
        raise RuntimeError('%s: the visible edge points lie outside the model box %s mm as model coordinates and as view coordinates (first point %s, transform %s)' % (name, bbox, sample, matrix))
    for record in found:
        record['model_points'] = [convert(p) for p in record['points']]
        record.setdefault('edge_count', len(entities) if not components else 0)
        record.setdefault('edge_frame', 'identity' if space == 'model' else 'view inverse')
        record['flat'] = [flat(convert(p), drop) for p in record['points']]
        if record['kind'] == 'circle':
            axis = record['axis']
            if space == 'view':
                axis = tuple((sum((axis[j] * matrix[3 * i + j] for j in range(3))) for i in range(3)))
            size = math.sqrt(sum((c * c for c in axis)))
            if abs(size - 1) > 1e-06:
                record['face_on'] = None
            elif abs(abs(axis[drop]) - 1) <= 1e-06:
                record['face_on'] = True
            elif abs(axis[drop]) <= 1e-06:
                record['face_on'] = False
            else:
                record['face_on'] = None
            record['flat_axis'] = flat(axis, drop)
    return (found, drop, space)

def dimension_plan(records, first, second):
    """The one or two edges whose selection makes SolidWorks measure the distance between two points
    (flattened, metres): a line whose two ends are the points (its length), else two references, each a
    circle centred on its point or a line through it that is perpendicular to the measuring direction.
    None when the view cannot show it. This is the plan D05a has always made, and it is tried first.

    Only when it finds nothing, two more forms are tried (their records are copies marked with `rung`, the mitigation name; the axis of a
    circle, ICurve.CircleParams[3:6], decides: a zero or non-unit axis is unknown and no circle is taken for either):
    a circle seen face-on whose diameter the points are the ends of (selected alone, IModelDoc2.AddDimension2 adds a diameter dimension),
    and circles seen edge-on, each the straight line through its centre 2 x radius long, as references (SolidWorks dimensions two circle
    edges between their centres, which is the distance between the lines they show)."""
    delta = (second[0] - first[0], second[1] - first[1])
    length = math.hypot(*delta)
    if length < 1e-09:
        raise RuntimeError('the two dimension points coincide in the view: %s' % (first,))
    unit = (delta[0] / length, delta[1] / length)
    lines = [r for r in records if r['kind'] == 'line']
    for record in lines:
        a, b = record['flat']
        if near(a, first) and near(b, second) or (near(a, second) and near(b, first)):
            return [record]

    def line_reference(point):
        for record in lines:
            a, b = record['flat']
            run = (b[0] - a[0], b[1] - a[1])
            size = math.hypot(*run)
            if size < 1e-09 or abs(run[0] * unit[0] + run[1] * unit[1]) > 1e-06 * size:
                continue
            along = ((point[0] - a[0]) * run[0] + (point[1] - a[1]) * run[1]) / (size * size)
            off = abs((point[0] - a[0]) * run[1] - (point[1] - a[1]) * run[0]) / size
            if -1e-09 <= along <= 1 + 1e-09 and off <= 1e-06:
                return record
        return None

    def reference(point):
        for record in records:
            if record['kind'] == 'circle' and near(record['flat'][0], point):
                return record
        return line_reference(point)
    one, two = (reference(first), reference(second))
    if one is not None and two is not None and (one is not two):
        return [one, two]
    for record in records:
        if record['kind'] == 'circle' and record.get('face_on') is True and (abs(2 * record['radius'] - length) <= 1e-06) and near(record['flat'][0], ((first[0] + second[0]) / 2, (first[1] + second[1]) / 2)):
            return [dict(record, rung='drawing-dimension-circle-diameter')]

    def rim_reference(point):
        for record in records:
            if record['kind'] == 'circle' and record.get('face_on') is False:
                centre, axis = (record['flat'][0], record['flat_axis'])
                run = (point[0] - centre[0], point[1] - centre[1])
                if abs(-axis[1] * unit[0] + axis[0] * unit[1]) <= 1e-06 and abs(run[0] * axis[0] + run[1] * axis[1]) <= 1e-06 and (abs(-run[0] * axis[1] + run[1] * axis[0]) <= record['radius'] + 1e-09):
                    return dict(record, rung='drawing-dimension-edge-on-circles')
        return None
    one, two = (rim_reference(first), rim_reference(second))
    if one is None and two is None:
        return None
    one = one or reference(first)
    two = two or reference(second)
    return [one, two] if one is not None and two is not None and (one['entity'] is not two['entity']) else None

def drawing_dimension_values(drawing):
    """Every display dimension in the drawing, read from the drawing itself: (view name, millimeters)."""
    found = []
    set_step('GetFirstView', 'drawing_dimension_values')
    view = drawing.GetFirstView()
    while view is not None:
        set_step('GetFirstDisplayDimension5', 'drawing_dimension_values')
        display = view.GetFirstDisplayDimension5()
        while display is not None:
            set_step('GetName2', 'drawing_dimension_values')
            found.append((view.GetName2(), float(display.GetDimension2(0).SystemValue) / MM))
            set_step('GetNext3', 'drawing_dimension_values')
            display = display.GetNext3()
        set_step('GetNextView', 'drawing_dimension_values')
        view = view.GetNextView()
    return found

def property_manager(doc, config):
    from win32com.client import Dispatch
    set_step('Extension', 'property_manager')
    extension = doc.Extension
    set_step('GetIDsOfNames', 'property_manager')
    dispatch = extension._oleobj_.GetIDsOfNames('CustomPropertyManager')
    set_step('Invoke', 'property_manager')
    return Dispatch(extension._oleobj_.Invoke(dispatch, 0, 2, True, config))

def privacy(doc):
    for field, value in ((2, NEUTRAL_VALUE), (3, ''), (4, '')):
        set_step('Invoke', 'privacy')
        doc._oleobj_.Invoke(doc._oleobj_.GetIDsOfNames('SummaryInfo'), 0, 4, 0, field, value)
    try:
        set_step('Invoke', 'privacy')
        doc._oleobj_.Invoke(doc._oleobj_.GetIDsOfNames('SummaryInfo'), 0, 4, 0, 5, NEUTRAL_VALUE)
    except Exception:
        pass
    set_step('GetConfigurationNames', 'privacy')
    for config in [''] + list(doc.GetConfigurationNames() or ()):
        manager = property_manager(doc, config)
        for name in ('Author', 'Company', 'DrawnBy', 'CheckedBy'):
            set_step('Delete2', 'privacy')
            manager.Delete2(name)
            set_step('Add3', 'privacy')
            if manager.Add3(name, 30, '', 2) != 0:
                raise RuntimeError('custom property blanking failed: ' + name)

def save(doc, path):
    import pythoncom
    from win32com.client import VARIANT
    errors = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
    warnings = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
    set_step('SaveAs', 'save')
    success = doc.Extension.SaveAs(str(path), 0, 1, None, errors, warnings)
    if errors.value:
        raise RuntimeError('SolidWorks SaveAs error %s' % errors.value)
    check(success, 'SaveAs returned false')
    if str(path).lower().endswith('.step') and (not STEP_CHECKED):
        STEP_CHECKED.append(True)
        try:
            schema = step_schema(path.read_bytes()[:2048].decode('ascii', errors='replace'))
            log_line(path.parent, 'setup', 'STEP FILE_SCHEMA: ' + schema)
            if schema == 'CONFIG_CONTROL_DESIGN':
                log_line(path.parent, 'setup', 'STEP files are AP203; the setting did not take')
        except Exception as exc:
            log_line(path.parent, 'setup', 'STEP header: ' + str(exc))
    export_guard(path)
    summary_readback(doc)
NAME_CHOICE_HEAD = 'These files still contain your name as SolidWorks wrote it:'
NAME_CHOICE_OK = "OK: Keep my name in these files. They go into the zip. They may be published in the public domain with your name in them, and that can't be undone after upload."
NAME_CHOICE_CANCEL = 'Cancel: keep them out of the zip, in the -private folder next to it (not deleted).'

def plain_place(reason):
    places = []
    for note in reason.split('; '):
        where, _, kinds = note.partition(' held ')
        place = {'/Author': "in the PDF's author field", 'dc:creator': "in the PDF's author field", '/Title': "in the PDF's title field", 'dc:title': "in the PDF's title field", '/Subject': "in the PDF's subject field", 'dc:description': "in the PDF's subject field", '/Keywords': "in the PDF's keywords field", 'pdf:Keywords': "in the PDF's keywords field", '/Creator': "in the PDF's creator field", 'xmp:CreatorTool': "in the PDF's creator field", '/Producer': "in the PDF's producer field", 'pdf:Producer': "in the PDF's producer field", 'inside a content stream': 'printed inside the drawing', 'run folder': 'in the saved file path (your run folder)'}.get(where, 'elsewhere in the PDF')
        labels = [label for kind, label in [('user name', 'your name'), ('profile folder', 'your profile folder name'), ('computer name', 'computer name'), ('domain', 'domain name'), ('logon server', 'logon server name')] if kind in kinds.split(' / ')]
        joined = ' and '.join(labels) if len(labels) < 3 else ', '.join(labels[:-1]) + ' and ' + labels[-1]
        if joined and joined != 'your name':
            place += ': ' + joined
        if place not in places:
            places.append(place)
    return '; '.join(places)

def name_choice_text(items):
    lines = list(items)
    shown = lines[:15]
    if len(lines) > 15:
        shown.append('+%d more' % (len(lines) - 15))
    return NAME_CHOICE_HEAD + '\n' + '\n'.join(shown) + '\n\n' + NAME_CHOICE_OK + '\n' + NAME_CHOICE_CANCEL

def name_values(reason):
    pairs = [('user name', environment_value('USERNAME')), ('profile folder', leaf_of(_backslashes(environment_value('USERPROFILE')))), ('computer name', environment_value('COMPUTERNAME')), ('domain', environment_value('USERDOMAIN')), ('logon server', environment_value('LOGONSERVER').replace('\\', ''))]
    return list(dict.fromkeys((value for kind, value in pairs if value and kind in reason)))

def personal_name_list(path):
    text = str(path)
    names = [m[1] for m in re.finditer('(?i)(?:^|[\\\\/])Users[\\\\/]([^\\\\/]+)', text) if m[1].lower() not in ('public', 'default', 'all users', 'shared')]
    data = text.encode('utf-8')
    names += [word for word in needle_words() if any((pattern.search(data) for pattern in needle_patterns(word)))]
    return list(dict.fromkeys(names))

def finish_name_choice(app, folder, results):
    """Only the final consent window may display raw identity values; no persisted text contains them."""
    global current_identity
    saved_identity = current_identity
    active = {name: reason for name, reason in name_holds.items() if (folder / name).is_file() and any((name in row.get('files', []) for row in results))}
    names_allowed.clear()
    if not active:
        return
    current_identity = 'setup'
    consentable = {name: reason for name, reason in active.items() if name_found.get(name, name_values(reason))}
    allowed = False
    if consentable:
        items = [name + ': ' + ', '.join(name_found.get(name, name_values(reason))) + ' (' + plain_place(reason) + ')' for name, reason in consentable.items()]
        if hasattr(app, 'name_opt_in'):
            allowed = bool(app.name_opt_in)
            if hasattr(app, 'record'):
                app.record('NameOptIn', name_choice_text(items))
        elif not unattended():
            import ctypes
            set_step('MessageBoxW', 'finish_name_choice')
            allowed = ctypes.windll.user32.MessageBoxW(0, name_choice_text(items), 'SolidWorks fixtures', 321) == 1
        if allowed:
            names_allowed.append(True)
        log_line(folder, 'setup', ('name opt-in: allowed for %d file(s)' if allowed else 'not allowed, %d file(s) kept private') % len(consentable) + '; ' + ', '.join(consentable))
    for row in results:
        held = [n for n in row.get('files', []) if n in active]
        if not held:
            continue
        current_identity = row.get('id', saved_identity)
        if allowed and all((name in consentable for name in held)):
            counts = row.setdefault('mitigations', {}).setdefault('name-allowed', dict(count=0))
            counts['count'] += 1
            for name in held:
                log_line(folder, 'option', 'kept as written: the volunteer allowed their name (pdf %s)' % active[name])
            log_line(folder, 'option', 'mitigations: name-allowed=1')
        else:
            target = folder.parent / (folder.name + '-private')
            original = list(row['files'])
            moved = []
            try:
                target.mkdir(exist_ok=True)
                for name in original:
                    destination = target / name
                    number = 2
                    while destination.exists():
                        destination = target / ('%s (%d)%s' % (pathlib.Path(name).stem, number, pathlib.Path(name).suffix))
                        number += 1
                    (folder / name).replace(destination)
                    moved.append((name, destination))
                row.update(private=True, files=['%s (kept in %s, in the shared Public Documents folder, which other users of this computer can read; not in the zip and not published)' % (n, target.name) for n in [dest.name for _, dest in moved]])
                if private_run:
                    log_line(folder, 'option', 'kept private: the run folder is personal, as agreed; moved to %s-private, in the shared Public Documents folder, which other users of this computer can read; not in the zip and not published' % folder.name)
                for name in held:
                    if not active[name].startswith('run folder held'):
                        log_line(folder, 'option', 'kept private: the pdf %s; moved to %s-private; not in the zip and not published' % (active[name], folder.name))
            except Exception as exc:
                for name, destination in reversed(moved):
                    try:
                        destination.replace(folder / name)
                    except Exception:
                        pass
                message = 'kept in place, not zipped: could not move to the -private folder (%s)' % safe_error(exc)
                row.update(status='failed', files=original, error=message)
                private_stuck.extend(original)
                log_line(folder, 'option', message)
    private_stuck.extend((name for name in active if (not allowed or name not in consentable) and (folder / name).exists() and (name not in private_stuck)))
    current_identity = saved_identity
    write_results(folder, results)

def pdf_kind(data):
    words = [environment_value('USERNAME'), leaf_of(_backslashes(environment_value('USERPROFILE'))), environment_value('COMPUTERNAME'), environment_value('USERDOMAIN'), environment_value('LOGONSERVER').replace('\\', '')]
    kinds = []
    for kind, word in zip(('user name', 'profile folder', 'computer name', 'domain', 'logon server'), words):
        hit = word and any((pattern.search(data) for pattern in needle_patterns(word)))
        if word:
            for form in (word, word.lower(), word.upper()):
                raw = re.escape(form.encode('utf-16-be'))
                before, after = (b'(?<!\\x00[A-Za-z0-9])', b'(?!\\x00[A-Za-z0-9])') if name_inside_components(word.lower()) else (b'\\x00[\\\\/]', b'(?=\\x00[\\\\/])')
                hit = hit or bool(re.search(before + raw + after, data, re.I))
        if hit:
            kinds.append(kind)
    return ' / '.join(kinds)

def pdf_xmp_decoded(raw):
    """Decode XML references once, rejecting every unknown or malformed reference."""
    entities = {b'amp': b'&', b'lt': b'<', b'gt': b'>', b'quot': b'"', b'apos': b"'"}

    def reference(match):
        if not match[0].endswith(b';'):
            raise ValueError('XML reference')
        token = match[0][1:-1]
        if token in entities:
            return entities[token]
        if re.fullmatch(b'#[0-9]+', token):
            code = int(token[1:])
        elif re.fullmatch(b'#x[0-9A-Fa-f]+', token):
            code = int(token[2:], 16)
        else:
            raise ValueError('XML reference')
        if not (code in (9, 10, 13) or 32 <= code <= 55295 or 57344 <= code <= 65533 or (65536 <= code <= 1114111)):
            raise ValueError('XML character')
        return chr(code).encode('utf-8')
    return re.sub(b'&[^;]*;|&[^;]*$', reference, raw)

def pdf_names_normalized(dictionary):
    """Decode #xx escapes in every PDF name of a dictionary; a name still holding '#' (invalid hex) cannot be read."""

    def fix(match):
        name = re.sub(b'#([0-9A-Fa-f]{2})', lambda h: bytes([int(h[1], 16)]), match[0])
        if b'#' in name:
            raise ValueError('name')
        return name
    return re.sub(b'/[^\\x00\\t\\n\\f\\r ()<>\\[\\]{}/%]*', fix, dictionary)

def pdf_literal_end(data, start, limit):
    """Index just past the ')' closing the literal string whose '(' is at start; -1 when it never closes."""
    depth, i = (0, start)
    while i < limit:
        c = data[i]
        if c == 92:
            i += 2
            continue
        if c == 40:
            depth += 1
        elif c == 41:
            depth -= 1
            if depth == 0:
                return i + 1
        i += 1
    return -1

def pdf_strings(data, streams):
    """Yield (key, start, end, value) for every literal/hex string; end is -1 for a literal that never closes outside a stream."""
    import bisect
    starts = [a for a, _ in streams]
    opener = re.compile(b'(?:/([A-Za-z0-9#]+)\\s*)?(\\(|<(?!<)[0-9A-Fa-f\\s]*>)', re.S)
    pos = 0
    while True:
        token = opener.search(data, pos)
        if not token:
            return
        a = token.start(2)
        if token[2] != b'(':
            pos = token.end(2)
            yield (token[1], a, pos, token[2])
            continue
        k = bisect.bisect_right(starts, a) - 1
        in_stream = k >= 0 and a < streams[k][1]
        end = pdf_literal_end(data, a, streams[k][1] if in_stream else len(data))
        if end < 0:
            if in_stream:
                pos = streams[k][1]
                continue
            yield (token[1], a, -1, b'')
            return
        pos = end
        yield (token[1], a, end, data[a:end])

def pdf_dictionary_before(data, keyword):
    """The dictionary (nested ones included) that ends just before the `stream` keyword at `keyword`; ValueError when none does."""
    prefix = data[:keyword].rstrip()
    if not prefix.endswith(b'>>'):
        raise ValueError('dictionary')
    depth, i = (1, len(prefix) - 2)
    while i > 0 and depth:
        i -= 1
        if prefix[max(0, i - 1):i + 1] == b'>>':
            depth += 1
            i -= 1
        elif prefix[max(0, i - 1):i + 1] == b'<<':
            depth -= 1
            i -= 1
    if depth:
        raise ValueError('dictionary')
    return prefix[i:]
PDF_TYPES = (b'Metadata', b'ObjStm', b'XObject', b'Page', b'Pages', b'Catalog', b'Font', b'FontDescriptor', b'XRef', b'Annot', b'ExtGState', b'Pattern', b'Group')

def pdf_class(dictionary):
    """'/Type /Page /Filter /FlateDecode' for a dictionary: only names from a short list of structural ones are ever written (any other is '/other'),
    never a value. A missing /Type or /Filter is said so."""
    try:
        dictionary = pdf_names_normalized(dictionary)
    except ValueError:
        return '/Type unreadable'
    kind = re.search(b'/Type\\s*/([A-Za-z0-9]+)', dictionary)
    filtered = re.search(b'/Filter\\s*\\[?\\s*/([A-Za-z0-9]+)', dictionary)
    return '%s %s' % ('/Type /' + (kind[1].decode() if kind[1] in PDF_TYPES else 'other') if kind else 'no /Type', '/Filter /' + (filtered[1].decode() if filtered[1] in (b'FlateDecode', b'ASCIIHexDecode', b'ASCII85Decode', b'LZWDecode', b'DCTDecode') else 'other') if filtered else 'no /Filter')

def pdf_spot(data, a, b, streams):
    """Where a hit is, without the hit: its byte range, and the object holding it (a stream: its dictionary's /Type and /Filter; a plain object: its
    /Type and /Filter; else the header, a cross-reference table or the trailer)."""
    where = 'bytes %d-%d of %d' % (a, b, len(data))
    hit = next(((start, end) for start, end in streams if a < end and b > start), None)
    try:
        if hit:
            return '%s, in a stream, %s' % (where, pdf_class(pdf_dictionary_before(data, hit[0])))
    except ValueError:
        return where + ', in a stream whose dictionary could not be read'
    objects = [m for m in re.finditer(b'\\b\\d+\\s+\\d+\\s+obj\\b', data[:a])]
    if not objects:
        return where + ', before the first object (the header)'
    last = objects[-1]
    close = data.find(b'endobj', last.end())
    if 0 <= close < a:
        return where + ', between objects (the cross-reference table or the trailer)'
    return '%s, in an object, %s' % (where, pdf_class(data[last.end():a + 1 if close < 0 else min(close, last.end() + 4096)]))

def pdf_kind_region(data, width=512, overlap=256):
    """The byte range (one byte: where the first hit ends) of the first name pdf_kind finds in `data`, found by window and then by halving the window
    (the whole file when it is over 1 MB or no window finds one)."""
    if len(data) > 1024 * 1024:
        return (0, len(data))
    for start in range(0, len(data), width):
        window = data[start:start + width + overlap]
        if pdf_kind(window):
            low, high = (1, len(window))
            while low < high:
                middle = (low + high) // 2
                if pdf_kind(window[:middle]):
                    high = middle
                else:
                    low = middle + 1
            return (start + low - 1, start + low)
    return (0, len(data))

def pdf_fault_text(exc):
    """Exception class, function and line of where a check stopped (the twin's own source), never the exception's message."""
    last = exc.__traceback__
    while last is not None and last.tb_next is not None:
        last = last.tb_next
    return '%s in %s, line %d' % (type(exc).__name__, last.tb_frame.f_code.co_name if last else '?', last.tb_lineno if last else 0)

class PdfPhase:
    """One step of pdf_inspect. An unexpected exception inside it is kept (step and fault_text, no message) and the next step still runs, so the
    decode helper and the other checks are never skipped because an earlier step stopped; the stop itself counts as an unexplained hit."""

    def __init__(self, name, faults):
        self.name, self.faults = (name, faults)

    def __enter__(self):
        return self

    def __exit__(self, kind, exc, trace):
        if exc is None or not isinstance(exc, Exception):
            return False
        self.faults.append((self.name, pdf_fault_text(exc)))
        return True

def pdf_inspect(data):
    """Conservative byte-preserving metadata scrub plan. Anything outside a recognized string/text node is unsafe.
    Only allow-listed XMP text in validated unfiltered metadata streams can be scrubbed. Never return any document value."""
    if len(data) > SWEEP_CAP:
        raise SweepTooLarge('over the sweep size cap')
    streams = [(m.start(), m.end()) for m in re.finditer(b'(?s)\\bstream[\\r\\n].*?(?:\\bendstream\\b|$)', data)]

    def inside(a, b):
        return any((a < end and b > start for start, end in streams))
    changes, notes, metadata, diagnostics = ([], [], [], [])
    spots, faults = ([], [])
    compressed_hit = False
    helper_status = 'not run'
    pdf_inspect.helper_status = helper_status
    with PdfPhase('stream scan', faults):
        for match in re.finditer(b'\\bstream(?:\\r\\n|\\n|\\r)', data):
            if match.start() and data[match.start() - 1:match.start()].isalnum():
                continue
            start = match.end()
            finish = data.find(b'endstream', start)
            where = 'inside a content stream'
            try:
                dictionary = pdf_names_normalized(pdf_dictionary_before(data, match.start()))
                is_metadata = bool(re.search(b'/Type\\s*/Metadata\\b', dictionary))
                if is_metadata:
                    where = 'in compressed metadata'
                type_name = re.search(b'/Type\\s*(/[A-Za-z0-9]+)', dictionary)
                filter_name = re.search(b'/Filter\\s*(/[A-Za-z0-9]+)', dictionary)
                if type_name and type_name[1] not in (b'/Metadata', b'/ObjStm', b'/XObject'):
                    type_name = (None, b'/other')
                if filter_name and filter_name[1] != b'/FlateDecode':
                    filter_name = (None, b'/unsupported')
                location = 'stream' + (' /Type ' + type_name[1].decode() if type_name else '') + (' ' + filter_name[1].decode() if filter_name else ' no filter')
                length = re.search(b'/Length\\s+(\\d+)\\b(?!\\s+\\d+\\s+R)', dictionary)
                if not length or finish < 0:
                    raise ValueError('length')
                size = int(length[1])
                if finish < start + size or data[start + size:finish] not in (b'', b'\n', b'\r', b'\r\n'):
                    raise ValueError('length')
                content = data[start:start + size]
                if re.search(b'/Filter\\b', dictionary):
                    if not re.search(b'/Filter\\s*/FlateDecode\\b', dictionary):
                        raise ValueError('filter')
                    predictor = re.search(b'/Predictor\\s+(\\d+)', dictionary)
                    if predictor and int(predictor[1]) >= 2:
                        raise ValueError('predictor')
                    import zlib
                    inflater = zlib.decompressobj()
                    content = inflater.decompress(content, SWEEP_CAP + 1)
                    if len(content) > SWEEP_CAP or not inflater.eof or inflater.unused_data:
                        raise ValueError('inflate')
                    _, hits, _ = pdf_inspect(content)
                    if helper_status in ('not run', 'ok'):
                        child_status = pdf_inspect.helper_status
                        helper_status = 'ok' if child_status == 'not run' else child_status
                    kind = pdf_kind(content)
                    if kind:
                        hits.append((where, kind))
                    if hits:
                        compressed_hit = True
                    for field, kind in hits:
                        notes.append((field if field.startswith('/') else where, kind))
                        diagnostics.append((location + ' ' + field, kind, 'ok'))
                elif is_metadata:
                    metadata.append((start, start + size))
                kind = pdf_kind(content)
                if kind:
                    diagnostics.append((location, kind, 'ok' if filter_name else 'not run'))
            except TimeoutError:
                helper_status = 'timeout'
                kind = 'an unknown name kind'
                notes.append(('a compressed part it could not read', kind))
                diagnostics.append(('stream', kind, helper_status))
            except Exception:
                helper_status = 'held:unreadable'
                kind = pdf_kind(data[start:finish if finish >= 0 else len(data)]) or 'an unknown name kind'
                notes.append(('a compressed part it could not read', kind))
                diagnostics.append(('stream', kind, 'held:unreadable'))

    def plain_metadata(a, b):
        return any((a >= start and b <= end for start, end in metadata))
    with PdfPhase('string scan', faults):
        for key, a, b, value in pdf_strings(data, streams):
            if b < 0:
                notes.append(('elsewhere', 'an unknown name kind'))
                spots.append(('an unknown name kind', a, a + 1))
                break
            try:
                if value.startswith(b'<'):
                    digits = re.sub(b'\\s', b'', value[1:-1])
                    if len(digits) % 2:
                        digits += b'0'
                    decoded = bytes.fromhex(digits.decode('ascii'))
                    replacement = b'<' + re.sub(b'[0-9A-Fa-f]', b'0', value[1:-1]) + b'>'
                else:
                    decoded = re.sub(b'\\\\([0-7]{1,3}|\\r\\n|[\\r\\n]|.)', lambda m: bytes([int(m[1], 8) & 255]) if re.fullmatch(b'[0-7]{1,3}', m[1]) else {b'n': b'\n', b'r': b'\r', b't': b'\t', b'b': b'\x08', b'f': b'\x0c', b'\r': b'', b'\n': b'', b'\r\n': b''}.get(m[1], m[1]), value[1:-1])
                    replacement = b'(' + b'x' * (len(value) - 2) + b')'
                scan = decoded[2:].decode('utf-16-be').encode('utf-16-le') if decoded.startswith(b'\xfe\xff') else decoded
                kind = pdf_kind(scan)
            except (ValueError, UnicodeError):
                continue
            if kind:
                in_dictionary = data.rfind(b'<<', 0, a) > data.rfind(b'>>', 0, a)
                try:
                    fname = pdf_names_normalized(b'/' + key)[1:] if key else b''
                except ValueError:
                    fname = b''
                where = 'inside a content stream' if inside(a, b) else '/' + fname.decode('ascii') if in_dictionary and fname in (b'Author', b'Title', b'Creator', b'Producer', b'Subject', b'Keywords') else 'elsewhere'
                notes.append((where, kind))
                if where == 'elsewhere':
                    spots.append((kind, a, b))
                if where != 'elsewhere' and (not inside(a, b)):
                    changes.append((a, b, replacement))
    with PdfPhase('xmp scan', faults):
        for packet in re.finditer(b'(?s)<(?:x:xmpmeta|xmpmeta|dc:creator|xmp:CreatorTool|pdf:Producer|dc:title|dc:description|pdf:Keywords)\\b.*?</(?:x:xmpmeta|xmpmeta|dc:creator|xmp:CreatorTool|pdf:Producer|dc:title|dc:description|pdf:Keywords)>', data):
            field, stack = ('elsewhere', [])
            for node in re.finditer(b'<[^>]*>|[^<]+', packet[0]):
                raw = node[0]
                try:
                    decoded_kind = pdf_kind(pdf_xmp_decoded(raw))
                except ValueError:
                    notes.append(('elsewhere', 'an unknown name kind'))
                    spots.append(('an unknown name kind', packet.start() + node.start(), packet.start() + node.end()))
                    continue
                if raw.startswith(b'<'):
                    if decoded_kind:
                        notes.append(('elsewhere', decoded_kind))
                        spots.append((decoded_kind, packet.start() + node.start(), packet.start() + node.end()))
                    tag = re.match(b'<(dc:creator|xmp:CreatorTool|pdf:Producer|dc:title|dc:description|pdf:Keywords)\\b', raw)
                    if raw.startswith(b'</'):
                        field = stack.pop() if stack else 'elsewhere'
                    elif not raw.startswith((b'<?', b'<!')) and (not raw.endswith(b'/>')):
                        stack.append(field)
                        if tag:
                            field = tag[1].decode('ascii')
                        elif not re.match(b'<rdf:(?:Seq|Bag|Alt|li)\\b', raw):
                            field = 'elsewhere'
                    continue
                kind = decoded_kind
                if kind:
                    a, b = (packet.start() + node.start(), packet.start() + node.end())
                    where = 'inside a content stream' if inside(a, b) and (not plain_metadata(a, b)) else field
                    notes.append((where, kind))
                    if where == 'elsewhere':
                        spots.append((kind, a, b))
                    if field != 'elsewhere' and (not inside(a, b) or plain_metadata(a, b)):
                        changes.append((a, b, b'x' * len(raw)))
    masked = bytearray(data)
    with PdfPhase('final check', faults):
        for a, b, replacement in changes:
            masked[a:b] = replacement
        for start, end in streams:
            kind = pdf_kind(bytes(masked[start:end]))
            if kind:
                notes.append(('inside a content stream', kind))
        outside = bytearray(masked)
        for start, end in streams:
            outside[start:end] = b'\x00' * (end - start)
        kind = pdf_kind(bytes(outside))
        if kind:
            notes.append(('elsewhere', kind))
            spots.append((kind,) + pdf_kind_region(bytes(outside)))
    if any((step == 'stream scan' for step, _ in faults)):
        helper_status = 'held:unreadable'
    for step, fault in faults:
        notes.append(('elsewhere', 'an unknown name kind'))
        spots.append(('an unknown name kind', None, 'the %s step stopped with %s' % (step, fault)))
    for kind, a, b in spots:
        diagnostics.append(('elsewhere at ' + (b if a is None else pdf_spot(data, a, b, streams)), kind, helper_status))
    pdf_inspect.diagnostics = diagnostics
    pdf_inspect.helper_status = helper_status
    unsafe = compressed_hit or any((w in ('elsewhere', 'inside a content stream', 'in compressed metadata', 'a compressed part it could not read') for w, k in notes))
    return (bytes(masked), list(dict.fromkeys(notes)), unsafe)

def pdf_guard(path):
    set_step('pdf privacy check')
    notes, diagnostics = ([], [])
    helper_status = 'not run'

    def held(reason):
        for where, kind in notes or [('elsewhere', 'an unknown name kind')]:
            log_line(path.parent, 'pdf privacy check', 'privacy: pdf %s held %s; decode helper %s' % (where, kind, helper_status))
        for where, kind, status in diagnostics:
            log_line(path.parent, 'pdf privacy check', 'privacy: pdf %s held %s; decode helper %s' % (where, kind, status))
        return reason
    try:
        original = path.read_bytes()
        cleaned, notes, unsafe = pdf_inspect(original)
        diagnostics = pdf_inspect.diagnostics
        helper_status = pdf_inspect.helper_status
        if not notes:
            return ''
        reason = '; '.join(('%s held %s' % note for note in notes))
        if unsafe:
            return held(reason)
        path.write_bytes(cleaned)
        verified = path.read_bytes()
        if verified != cleaned or len(verified) != len(original):
            return held(reason + '; write/read verification failed')
        again, remaining, unsafe = pdf_inspect(verified)
        if remaining:
            return held(reason + '; re-check found a hit')
        for where, kind in notes:
            log_line(path.parent, 'pdf privacy check', 'privacy: pdf %s held %s; replaced in place, re-checked clean' % (where, kind))
        record_mitigation('pdf-metadata-scrubbed', always=True)
        return ''
    except SweepTooLarge:
        return held('elsewhere held an unknown name kind; ' + TOO_LARGE)
    except Exception as exc:
        diagnostics = diagnostics + [('elsewhere at the check itself, which stopped with ' + pdf_fault_text(exc), 'an unknown name kind', helper_status)]
        return held(('; '.join(('%s held %s' % note for note in notes)) or 'elsewhere held an unknown name kind') + '; could not be checked or scrubbed')

def export_guard(path):
    path = pathlib.Path(path)
    suffix = path.suffix.lower()
    if suffix not in ('.dxf', '.pdf') or not path.is_file():
        return
    problem = ''
    try:
        if suffix == '.dxf':
            text, encoding = sweep_read(path)
            cleaned = scrub_text(text)
            if cleaned != text:
                sweep_write(path, cleaned, encoding)
        else:
            problem = pdf_guard(path)
    except SweepTooLarge:
        problem = TOO_LARGE
    except Exception:
        problem = 'could not be checked'
    if problem:
        if suffix == '.pdf':
            private_kept.append(problem)
            name_holds[path.name] = problem
            name_found[path.name] = name_values(problem)
            log_line(path.parent, 'pdf privacy check', 'privacy: pdf %s; held for the final privacy decision' % problem)
            return
        if not sweep_try(sweep_delete, path):
            sweep_try(sweep_truncate, path)
        set_step('pdf privacy check' if suffix == '.pdf' else 'dxf privacy check')
        raise RuntimeError('privacy: %s %s' % (suffix[1:], problem))

def safe_error(exc):
    if isinstance(exc, TemplateError):
        return scrub_text(str(exc))
    text = scrub_text(str(exc))
    text = re.sub('[A-Za-z]:[\\\\/][^"\\\'\\r\\n]*', '<path>', text)
    text = re.sub('\\\\\\\\[^\\s\\"\\\']+', '<path>', text)
    text = re.sub('(^|[\\s\\"\\\'(\\[=,;:])/[^\\s\\"\\\']+', '\\1<path>', text)
    return scrub_text(text)
ONLY_DESIGNS = []
ONLY_ACTIVE = []
STEP_CHECKED = []

def step_schema(text):
    match = re.search("FILE_SCHEMA\\s*\\(\\s*\\(\\s*'([^']+)'", text, re.I)
    return match.group(1) if match else 'unknown'

def write_results(folder, results):
    for row in results:
        row['setup'] = {'name_opt_in': bool(names_allowed)}
        if ONLY_ACTIVE:
            row['only_designs'] = list(ONLY_DESIGNS)
    pending = folder / 'results.json.tmp'
    pending.write_text(dump_json([dict(row, setup={'name_opt_in': bool(names_allowed)}) for row in results], indent=2), encoding='utf-8')
    pending.replace(folder / 'results.json')

def log_error(folder, exc):
    number = getattr(exc, 'hresult', getattr(exc, 'errno', 0)) or 0
    frames = []
    trace = exc.__traceback__
    while trace is not None:
        frames.append(trace.tb_lineno)
        trace = trace.tb_next
    entry = dict(time=time.strftime('%Y-%m-%dT%H:%M:%S%z'), builder=BUILDER_VERSION, recipe=current_identity, step=step, Erl=frames[-1] if frames else 0, **{'Err.Number': number, 'Err.Description': scrub_text(safe_error(exc))})
    with (folder / LOG_FILE).open('a', encoding='utf-8') as stream:
        stream.write(dump_json(entry) + '\n')

def release_documents(app, folder, row, results, doc, old_feature_errors, early, builder):
    """Close, unsaved, every document a recipe attempt left open; a close that fails turns the row into a failure."""

    def failed(exc):
        log_error(folder, exc)
        reason = diagnostic_error(exc)
        row.update(status='failed', error=row['error'] + '; then closing failed: ' + reason if row.get('error') else reason, files=[])
        write_results(folder, results)
    if doc is not None:
        try:
            try:
                if old_feature_errors is not None:
                    set_step('ShowFeatureErrorDialog', 'release_documents')
                    doc.ShowFeatureErrorDialog = old_feature_errors
            finally:
                set_step('CloseDoc', 'release_documents')
                app.CloseDoc(doc.GetTitle())
        except Exception as exc:
            failed(exc)
    for title in list(early) + list(builder.loaded if builder is not None else ()):
        try:
            set_step('CloseDoc', 'release_documents')
            app.CloseDoc(title)
        except Exception as exc:
            failed(exc)

class UserCancelled(RuntimeError):
    """Cancel at the up-front notice: nothing is built."""
notices = []
private_run = []
private_kept = []
name_holds = {}
name_found = {}
names_allowed = []
private_stuck = []

class PersonalPathError(RuntimeError):
    """The output folder or a template would put a personal path inside every assembly and drawing; nothing is built."""
USERS_EXEMPT = ('public', 'default', 'all users', 'shared')
COMMON_NAMES = ('admin', 'user', 'users', 'owner', 'public', 'default', 'test', 'cad', 'work', 'data', 'home', 'the', 'and', 'pro', 'dev', 'lab', 'app', 'sys', 'doc', 'docs', 'temp', 'office', 'pc', 'laptop', 'desktop')
NEUTRAL_VALUE = 'Fixture Builder'
USER_NAME_NOTICE = "SolidWorks writes your Windows user name into each file it saves. We keep these native files private and publish only STEP and files we've checked clean; to keep your name out of the files entirely, run SolidWorks under a neutral Windows account."

def environment_value(name):
    """The one place the twin reads the environment (the VBA reads it with WScript.Shell); tests replace it. MYDOCUMENTS is the (possibly
    redirected) Documents folder, which has no environment variable."""
    value = os.environ.get(name, '').strip()
    if name == 'MYDOCUMENTS' and (not value) and (sys.platform == 'win32'):
        try:
            import ctypes
            buffer = ctypes.create_unicode_buffer(1024)
            ctypes.windll.shell32.SHGetFolderPathW(None, 5, None, 0, buffer)
            value = buffer.value.strip()
        except Exception:
            value = ''
    return value

def _backslashes(text):
    return str(text).strip().replace('/', '\\').lower().rstrip('\\')

def name_inside_components(user):
    """A word-matched name: 3 or more characters and not a common word. It is matched wherever the characters on both sides are not ASCII
    letters or digits (the start of the text, a tab, a quote, a length byte, "-", "_" ...); any other name (and a shorter one) only as a whole
    path segment. This holds for the user name, the profile folder's own name and the computer, domain and logon-server names."""
    return len(user) >= 3 and user not in COMMON_NAMES
_NOT_ALNUM_BEFORE = '(?<![A-Za-z0-9])'
_NOT_ALNUM_AFTER = '(?![A-Za-z0-9])'

def word_in(text, needle):
    return re.search(_NOT_ALNUM_BEFORE + re.escape(needle) + _NOT_ALNUM_AFTER, text, flags=re.IGNORECASE) is not None

def segment_matches(part, needle):
    """A path segment is the needle, or (a word-matched needle) holds it with no letter or digit next to it."""
    return bool(needle) and (part == needle or (name_inside_components(needle) and word_in(part, needle)))

def leaf_of(normal):
    return normal.rsplit('\\', 1)[-1]

def identity_names():
    """The Windows user name and the profile folder's own name (jsmith.ACME is often not the user name)."""
    return [n for n in (environment_value('USERNAME'), leaf_of(_backslashes(environment_value('USERPROFILE')))) if n]

def identity_machines():
    return [m for m in (environment_value('COMPUTERNAME'), environment_value('USERDOMAIN'), environment_value('LOGONSERVER').replace('\\', '')) if m]

def identity_roots():
    return [environment_value(n) for n in ('OneDrive', 'OneDriveCommercial', 'OneDriveConsumer', 'MYDOCUMENTS') if environment_value(n)]

def default_output_root():
    public = environment_value('PUBLIC').replace('/', '\\').rstrip('\\')
    return public + '\\Documents\\FixtureBuilder' if public else 'C:\\FixtureBuilder'

def personal_path_refusal(what, why):
    return 'The ' + what + ' was refused because ' + why + '. SolidWorks stores this path inside every assembly and drawing it saves, so the files you send would show it. Choose a neutral one instead, for example ' + default_output_root() + ' for the output folder. Nothing was built.'

def under_root(p, root):
    return bool(root) and (p == root or p.startswith(root + '\\'))

def personal_why(path, identity=True):
    """Why a path is personal, or ''. Same rules and order as PersonalWhy in the VBA. With identity False (the default output root, the one folder
    the builder names itself) only the UNC and the Users\\<name> rules apply: a user called Documents, Public or FixtureBuilder is not locked out
    of the folder the builder chose."""
    p = _backslashes(path)
    profile = _backslashes(environment_value('USERPROFILE'))
    parts = p.split('\\')
    if not identity:
        return personal_why_folder(p, parts) or personal_why_drive(path)
    if under_root(p, profile):
        return 'it is inside your user profile folder'
    if any((under_root(p, _backslashes(root)) for root in identity_roots() if root != environment_value('USERPROFILE'))):
        return 'it is inside your OneDrive or redirected Documents folder'
    for name in (environment_value('USERNAME').lower(), leaf_of(profile)):
        if name and any((segment_matches(part, name) for part in parts)):
            return 'a folder in its path contains your Windows user name'
    for machine in identity_machines():
        machine = machine.lower()
        if any((segment_matches(part, machine) for part in parts)):
            return 'a folder in its path is named after this computer, its domain or its logon server'
    if any(('onedrive' in part for part in parts)):
        return 'a folder in its path is a OneDrive folder'
    return personal_why_folder(p, parts) or personal_why_drive(path)

def personal_why_folder(p, parts):
    """The folder rules that name nobody: a UNC share, a Users\\<name> folder that is not Public."""
    if p.startswith('\\\\'):
        return 'it is on a network share (a \\\\server\\share path)'
    if any((part == 'users' and following and (following not in USERS_EXEMPT) for part, following in zip(parts, parts[1:]))):
        return 'it is inside the personal folder of a Windows user (a Users\\<name> folder)'
    return ''

def drive_path_required():
    """The twin runs on Windows, where every folder is a drive path; the tests on another system force this on to check the rule."""
    return os.name == 'nt'

def personal_why_drive(path):
    """The last rule, for every folder: it must be a full path with a drive letter. "FixtureOut", "..\\x" and "%USERPROFILE%\\x" (which is not
    expanded) resolve against SolidWorks' own current folder, which may be under the profile."""
    if drive_path_required() and (not re.match('[A-Za-z]:[\\\\/]', str(path).strip())):
        return 'the folder must be a full path starting with a drive letter'
    return ''

def personal_path_reason(path):
    """'' when the output folder is neutral, else the refusal text (which never repeats the folder). The default root is checked by the folder
    rules only (see personal_why)."""
    why = personal_why(path, _backslashes(path) != _backslashes(default_output_root()))
    return personal_path_refusal('output folder', why) if why else ''

def personal_template_reason(kind, path):
    why = personal_why(path)
    if not why:
        return ''
    return 'The ' + kind + ' template SolidWorks would use was refused because ' + why + '. A SolidWorks drawing stores the path of its sheet format and template, so the files you send would show it. In SolidWorks, under Tools > Options > Default Templates, choose a ' + kind + ' template in a neutral folder (for example the SolidWorks install folder or C:\\ProgramData). Nothing was built.'
_TAIL_END = '(?=[.,;)]*(?:["\\\'\\r\\n<>|]|$))'
_USERS_HEAD = '(?i)([\\\\/]Users[\\\\/]+)(?!(?:public|default|all users|shared)(?:[\\\\/"\\\'\\r\\n<>|]|$))[^\\\\/"\\\'\\r\\n<>|:*?]+?'
_TAIL = '(?:[^"\\\'\\r\\n<>|\\\\]|\\\\\\\\|\\\\(?!["\\\']))*'
_SEP = '(?:\\\\\\\\|[\\\\/](?!["\\\']))+'
_USERS_TAIL = re.compile(_USERS_HEAD + '(' + _SEP + ')' + _TAIL)
_USERS_FOLDER = re.compile(_USERS_HEAD + _TAIL_END)
_UNC_SHARE = re.compile('(^|[^\\\\/\\w:])(?:\\\\\\\\|//){1,2}[^\\\\/\\s"\\\'<>|:*?]+' + _SEP + _TAIL)

def root_pattern(root):
    """A folder path as a pattern that also matches its doubled-backslash (JSON) and forward-slash forms."""
    return re.escape(root).replace('\\\\', '[\\\\/]+')

def scrub_needle(result, needle, replacement):
    if name_inside_components(needle.lower()):
        return re.sub('(?i)(^|[^A-Za-z0-9])' + re.escape(needle) + '(?=[^A-Za-z0-9]|$)', '\\1' + replacement, result)
    return re.sub('(?i)([\\\\/])' + re.escape(needle) + '(?=[.,;)]*(?:[\\\\/\\s"\\\'<>|:*?]|$))', '\\1' + replacement, result)

def scrub_text(text):
    """Same as PrivacyScrub in the VBA. In order: after a \\Users\\<x> head (Public, Default, All Users and Shared exactly are exempt) everything
    to the end of the line, a quote or one of < > | becomes <user>\\<path> (spaces and parentheses included); so do the profile, OneDrive and
    Documents folders; the Windows user name and the profile folder's own name become <user> (longest first), the computer, domain and
    logon-server names <host>, each as a word (3+ characters, not a common word: no letter or digit next to it) or else as a whole folder
    name; a \\\\server\\share head and everything after it on the line becomes <share>."""
    result = str(text)
    result = _USERS_TAIL.sub('\\1<user>\\2<path>', result)
    result = _USERS_FOLDER.sub('\\1<user>', result)
    for root in identity_roots() + ([environment_value('USERPROFILE')] if environment_value('USERPROFILE') else []):
        pattern = root_pattern(root)
        result = re.sub(pattern + '(' + _SEP + ')' + _TAIL, '<user>\\1<path>', result, flags=re.IGNORECASE)
        result = re.sub(pattern, '<user>', result, flags=re.IGNORECASE)
    for user in sorted(identity_names(), key=len, reverse=True):
        result = scrub_needle(result, user, '<user>')
    for machine in identity_machines():
        result = scrub_needle(result, machine, '<host>')
    return _UNC_SHARE.sub('\\1<share>', result)

def scrub_value(value):
    """Every string in a value (dict, list or text) through scrub_text: scrubbed BEFORE it is JSON, never after (the scrub then cannot eat a
    JSON escape and leave a file that does not parse)."""
    if isinstance(value, str):
        return scrub_text(value)
    if isinstance(value, dict):
        return {key: scrub_value(item) for key, item in value.items()}
    if isinstance(value, (list, tuple)):
        return [scrub_value(item) for item in value]
    return value

def dump_json(value, **options):
    """JSON text with every string scrubbed first, and non-ASCII kept as it is (a non-Latin user name stays matchable by the sweep)."""
    return json.dumps(scrub_value(value), ensure_ascii=False, **options)

def scrubbed_traceback(exc):
    import traceback
    return scrub_text(''.join(traceback.format_exception(type(exc), exc, exc.__traceback__)))
TEXT_SUFFIXES = ('.log', '.json', '.txt', '.csv', '.tsv', '.xml', '.html', '.htm', '.md', '.ini', '.cfg', '.yaml', '.yml', '.dxf')
BUILDER_SUFFIXES = ('.sldprt', '.sldasm', '.slddrw', '.step', '.pdf', '.dxf', '.zip')
TEMPORARY_SUFFIXES = ('.tmp', '.temp', '.partial')
SWEEP_CAP = 4 * 1024 * 1024

class SweepTooLarge(ValueError):
    """A file over the 4 MB cap: it cannot be checked, which is not the same as a name being in it."""
TOO_LARGE = 'too large to check (over 4 MB)'
sweep_failed = []
ansi_skipped = []

def ansi_codepage():
    return 'mbcs' if sys.platform == 'win32' else 'cp1252'

def sweep_decode(data):
    """(text, encoding) from a file's bytes: UTF-16 or UTF-8 with a byte-order mark, UTF-8 without one, else the ANSI codepage (the VBA log
    is written in it). A file over the cap, NUL bytes without a UTF-16 mark, or a decode error raises: the sweep counts that as a hit."""
    if len(data) > SWEEP_CAP:
        raise SweepTooLarge('over the sweep size cap')
    if data[:2] == b'\xff\xfe':
        return (data[2:].decode('utf-16-le'), 'utf-16-le-bom')
    if data[:2] == b'\xfe\xff':
        return (data[2:].decode('utf-16-be'), 'utf-16-be-bom')
    if data[:3] == b'\xef\xbb\xbf':
        return (data[3:].decode('utf-8'), 'utf-8-bom')
    if b'\x00' in data:
        raise ValueError('NUL bytes without a UTF-16 byte-order mark')
    try:
        return (data.decode('utf-8'), 'utf-8')
    except UnicodeDecodeError:
        return (data.decode(ansi_codepage()), 'ansi')

def sweep_encode(text, encoding):
    """The text back in the encoding it was read in."""
    return {'utf-16-le-bom': lambda: b'\xff\xfe' + text.encode('utf-16-le'), 'utf-16-be-bom': lambda: b'\xfe\xff' + text.encode('utf-16-be'), 'utf-8-bom': lambda: b'\xef\xbb\xbf' + text.encode('utf-8'), 'utf-8': lambda: text.encode('utf-8'), 'ansi': lambda: text.encode(ansi_codepage())}[encoding]()

def sweep_read(path):
    return sweep_decode(pathlib.Path(path).read_bytes())

def sweep_write(path, text, encoding):
    pathlib.Path(path).write_bytes(sweep_encode(text, encoding))

def sweep_truncate(path):
    pathlib.Path(path).write_bytes(b'')

def sweep_delete(path):
    pathlib.Path(path).unlink()

def sweep_try(action, *args, tries=3):
    """True when the action worked within a few tries."""
    for _ in range(tries):
        try:
            action(*args)
            return True
        except Exception:
            continue
    return False

def needle_words():
    return [w for w in identity_names() + identity_machines() if w]

def needle_patterns(word):
    """Byte patterns for a needle in UTF-8, UTF-16-LE and the ANSI codepage. A word-matched needle (3+ characters, not a common word) needs no
    ASCII letter or digit next to it; any other needs a path separator on both sides."""
    patterns = []
    decoded_word = name_inside_components(word.lower())
    for form, encoding in ((f, e) for f in dict.fromkeys((word, word.lower(), word.upper())) for e in ('utf-8', 'utf-16-le', ansi_codepage())):
        try:
            raw = form.encode(encoding)
        except (UnicodeEncodeError, LookupError):
            if encoding == ansi_codepage() and word not in ansi_skipped:
                ansi_skipped.append(word)
            continue
        wide = encoding == 'utf-16-le'
        if decoded_word:
            before = b'(?<![A-Za-z0-9]\\x00)' if wide else b'(?<![A-Za-z0-9])'
            after = b'(?![A-Za-z0-9]\\x00)' if wide else b'(?![A-Za-z0-9])'
        else:
            separator = b'(?:\\\\\\x00|/\\x00)' if wide else b'[\\\\/]'
            before, after = (separator, b'(?=' + separator + b')')
        patterns.append(re.compile(before + re.escape(raw) + after, re.IGNORECASE))
    return patterns

def sweep_scan(path):
    """True when a needle is in the file's bytes (UTF-8, UTF-16-LE or ANSI). A file over the cap or one that cannot be read raises."""
    data = pathlib.Path(path).read_bytes()
    if len(data) > SWEEP_CAP:
        raise SweepTooLarge('over the sweep size cap')
    return any((pattern.search(data) for word in needle_words() for pattern in needle_patterns(word)))

def sweep_file(path, expected=None):
    """Scrub one file. Returns the note to log (a file that had to be truncated or removed), else ''. Never raises. A text-like file is
    scrubbed in its own encoding; a file that is not text and is not one of the builder's own outputs (named in results.json, or, when no
    list is given, with a builder extension) is scanned for the needles in its bytes and deleted on a hit, a cap or an error."""
    name = pathlib.Path(path).name
    suffix = pathlib.Path(path).suffix.lower()
    if name.lower().startswith('fixturescan-'):
        private_stuck.append(name)
        return 'zip refused: scan temp in output folder'
    if name in private_stuck:
        return ''
    if name in name_holds:
        if not names_allowed and name not in private_stuck:
            private_stuck.append(name)
        return ''
    try:
        if name.startswith('~$') or suffix in TEMPORARY_SUFFIXES:
            if sweep_try(sweep_delete, path) or not pathlib.Path(path).exists():
                return ''
            if sweep_try(sweep_truncate, path):
                return 'privacy sweep: %s truncated (could not be removed)' % name
            return 'privacy sweep: %s could not be removed' % name
        if suffix not in TEXT_SUFFIXES:
            own = name.lower() in {n.lower() for n in expected} if expected is not None else suffix in BUILDER_SUFFIXES
            if own and (suffix != '.pdf' or (names_allowed and name in name_holds)):
                return ''
            try:
                hit = sweep_scan(path)
                why = 'stray file, name found'
            except SweepTooLarge:
                hit, why = (True, 'stray file, ' + TOO_LARGE)
            except Exception:
                hit, why = (True, 'stray file, unreadable')
            if not hit:
                return ''
            if sweep_try(sweep_delete, path):
                return 'privacy sweep: %s removed (%s)' % (name, why)
            if sweep_try(sweep_truncate, path):
                return 'privacy sweep: %s truncated (%s)' % (name, why)
            return 'privacy sweep: %s could not be cleaned or removed' % name
        reasons = []

        def clean():
            try:
                text, encoding = sweep_read(path)
            except SweepTooLarge:
                reasons.append(TOO_LARGE)
                raise
            cleaned = scrub_text(text)
            if cleaned != text:
                sweep_write(path, cleaned, encoding)
        if sweep_try(clean):
            return ''
        reason = TOO_LARGE if reasons else 'unreadable'
        emptied_files.append(name)
        if sweep_try(sweep_truncate, path):
            return 'privacy sweep: %s truncated (%s)' % (name, reason)
        if sweep_try(sweep_delete, path):
            return 'privacy sweep: %s removed (%s)' % (name, reason)
        return 'privacy sweep: %s could not be cleaned or removed' % name
    except Exception:
        return 'privacy sweep: %s could not be cleaned or removed' % name
run_folder = []
swept = []
run_results = []
emptied_files = []

def sweep_expected(results):
    """The files the builder itself made in this run: results.json, the log, and every file a row lists."""
    own = {'results.json', LOG_FILE} | ({'selection.json'} if ONLY_ACTIVE else set())
    return own | {name for row in results for name in row.get('files', [])}

def final_sweep():
    """On every exit of a run (done, an error, a crash part way): the output folder is swept once. The sweep before the zip counts as that
    once; a run that stopped before it is swept here, so a crash leaves no unswept text file. Never raises."""
    try:
        if run_folder and (not swept):
            swept.append(True)
            for note in privacy_sweep(run_folder[0], sweep_expected(run_results[0]) if run_results else None):
                log_line(run_folder[0], 'summary', note)
    except Exception:
        pass

def privacy_sweep(folder, expected=None):
    """Before the zip: EVERY file in the output folder, listed or not. Text files are scrubbed; a file that cannot be read or written is
    truncated, then removed; lock files and temporary files are deleted. Always finishes the list. Returns the notes."""
    notes = []
    failures = []
    try:
        paths = sweep_list(folder, failures)
    except Exception as exc:
        paths = []
        failures.append(exc)
    for failure in failures:
        sweep_failed.append(True)
        notes.append('privacy sweep: could not list ' + scrub_text(pathlib.Path(str(getattr(failure, 'filename', None) or folder)).name))
    for path in paths:
        note = sweep_file(path, expected)
        if note:
            notes.append(note)
            if note.endswith(('could not be cleaned or removed', 'could not be removed')):
                sweep_failed.append(True)
    if ansi_skipped:
        notes.append('privacy sweep: ansi form not applicable (a name has characters the ANSI codepage cannot hold); UTF-8 and UTF-16 searched')
        ansi_skipped.clear()
    return notes

def sweep_list(folder, failures):
    """Every file under the folder. A folder that cannot be listed (access denied, a path too long) goes into failures; the rest is listed."""
    found = []
    for root, _, names in os.walk(folder, onerror=failures.append):
        found.extend((pathlib.Path(root) / name for name in names))
    if not pathlib.Path(folder).is_dir():
        failures.append(FileNotFoundError(2, 'not a folder', str(folder)))
    return sorted(found)

def ask_ok_cancel(text):
    """The up-front notice: OK or Cancel. No window for an unattended run (FIXTURE_UNATTENDED=1 or no console)."""
    if unattended():
        return None
    import ctypes
    set_step('MessageBoxW', 'ask_ok_cancel')
    return ctypes.windll.user32.MessageBoxW(0, text, 'SolidWorks fixtures', 65) == 1

def confirm_user_name_notice():
    """Once per run. Returns (go, note): note says whether it was shown and the answer; Cancel means nothing is built."""
    answer = ask_ok_cancel(USER_NAME_NOTICE)
    if answer is None:
        return (True, 'user name notice: not shown (unattended run)')
    return (bool(answer), 'user name notice: shown, answer ' + ('OK' if answer else 'Cancel'))

class PreflightStop(RuntimeError):
    """A precondition that would fail every recipe (no template at all, an output folder that cannot be written): the run stops once, with the fix."""

def error_hex(exc):
    return '0x%X' % ((getattr(exc, 'hresult', None) or getattr(exc, 'errno', None) or 0) & 4294967295)

def writable_probe(folder):
    """Makes and deletes one small file in folder; the exception when that cannot be done, else None."""
    try:
        probe = pathlib.Path(folder) / '.fixture-write-test'
        probe.write_text('x', encoding='ascii')
        probe.unlink()
    except Exception as exc:
        return exc
    return None

def preflight_output(output):
    """Before the run folder is made: the neutral output folder must be writable, else the run stops once with what to do."""
    try:
        pathlib.Path(output).mkdir(parents=True, exist_ok=True)
        failure = writable_probe(output)
    except Exception as exc:
        failure = exc
    if failure is not None:
        raise PreflightStop("The output folder cannot be written (%s, error %s). Fix: choose a folder this Windows account can write to (the launcher's settings, or OUTPUT_FOLDER at the top of the macro), but not one in your user profile or OneDrive. Nothing was built." % (safe_error(failure), error_hex(failure)))

def preflight_run(app, folder, kinds, wants_desktop=True):
    """The short check before the first recipe (about 5 s), one `preflight` log line each: the templates resolve, one throw-away part is made and closed
    without saving, STEP AP214 is set, the output folder and the Desktop are writable. Anything wrong is logged and the recipes still run: a broken
    precondition that would fail every recipe has already stopped the run (preflight_output, the template check)."""
    global current_identity
    saved, current_identity = (current_identity, 'preflight')

    def say(name, failure=None, detail=''):
        if failure is None:
            log_line(folder, 'preflight', 'preflight: %s: ok%s' % (name, ' (%s)' % detail if detail else ''))
        else:
            log_line(folder, 'preflight', 'preflight: %s: error %s %s' % (name, error_hex(failure), safe_error(failure)))
    try:
        for kind in ('part', 'assembly', 'drawing'):
            if kind in kinds:
                try:
                    found = resolve_template(app, kind)
                    say(kind + ' template', None, found if found in BUILTIN_TEMPLATES else 'a template file')
                except Exception as exc:
                    say(kind + ' template', exc)
        if 'part' in kinds:
            try:
                test = check(new_document(app, resolve_template(app, 'part')), 'no part was made')
                set_step('CloseDoc', 'preflight_run')
                app.CloseDoc(test.GetTitle())
                say('throw-away part')
            except Exception as exc:
                say('throw-away part', exc)
        if 'part' in kinds or 'assembly' in kinds:
            try:
                set_step('GetUserPreferenceIntegerValue', 'preflight_run')
                actual = app.GetUserPreferenceIntegerValue(78)
                log_line(folder, 'setup', 'STEP AP: wanted 214, SolidWorks reports %s' % actual)
                check(actual in (214, 242), 'STEP AP214 is not set (SolidWorks reports %s)' % actual)
                say('STEP AP214')
            except Exception as exc:
                say('STEP AP214', exc)
        say('output folder', writable_probe(folder))
        if wants_desktop:
            desktop = desktop_folder()
            if not desktop or not pathlib.Path(desktop).is_dir():
                say('Desktop', RuntimeError('no Desktop folder: the zip will stay in the output folder'))
            else:
                say('Desktop', writable_probe(desktop))
    finally:
        current_identity = saved
SUMMARY_FIELDS = ((2, 'author'), (3, 'keywords'), (4, 'comment'), (5, 'savedby'))
READBACK_RANK = {'blank': 1, NEUTRAL_VALUE: 2, 'set by SolidWorks (redacted)': 3}
readback_state = {}

def summary_readback(doc):
    """After a save: each summary field is ours (Fixture Builder), blank, or written by SolidWorks. Never a value that is not ours."""
    for field, label in SUMMARY_FIELDS:
        try:
            set_step('Invoke', 'summary_readback')
            value = doc._oleobj_.Invoke(doc._oleobj_.GetIDsOfNames('SummaryInfo'), 0, 2, 1, field)
        except Exception:
            continue
        status = 'blank' if not str(value or '').strip() else NEUTRAL_VALUE if str(value) == NEUTRAL_VALUE else 'set by SolidWorks (redacted)'
        if READBACK_RANK[status] > READBACK_RANK.get(readback_state.get(label), 0):
            readback_state[label] = status

def readback_text():
    if not readback_state:
        return 'summary info read-back: no file was saved'
    return 'summary info read-back after save: ' + ' '.join(('%s=%s' % (label, readback_state.get(label, 'not read')) for _, label in SUMMARY_FIELDS))
SHARED_NOTE = 'in the shared Public Documents folder, which other users of this computer can read'
RUN_PREFIX = 'FixtureBuilder-SolidWorks-'
OUTPUT_PREFIX = 'FixtureDrawings-SolidWorks-'
LOG_FILE = 'FixtureDrawings.log'
PACKAGE_TEXT_STEP = 0.012
SHEET_FALLBACK = (0.297, 0.21)
SECTION_MARGIN = 0.01
SECTION_TOLERANCE = 0.005
NO_PART = 'the part file is not in this folder'
BOM_TEMPLATE = 'bom-standard.sldbomtbt'
PACKAGE = {'D10a': {'state': 'plan', 'reason': '', 'plan': {'id': 'D10a', 'model': 'F04a', 'box': [[-10.0, -15.0, 0.0], [10.0, 15.0, 10.0]], 'build': [('Sheet', 2, 0, 6, 0.297, 0.21, 1.0, 1.0), ('Base', '*Bottom', 1, 0, 2, 0.34, 0.45), ('Projected', 'beside', 0, 1, 0.57, 0.45, 0.1, 0.45), ('Projected', 'vertical', 2, 1, 0.34, 0.8, 0.34, 0.12), ('Iso', 1.0, 2.0, 0.83, 0.2), ('Dimension', 20.0, [-10.0, -15.0, 10.0], [10.0, -15.0, 10.0]), ('Dimension', 30.0, [-10.0, -15.0, 10.0], [-10.0, 15.0, 10.0]), ('Dimension', 10.0, [10.0, -15.0, 0.0], [10.0, -15.0, 10.0]), ('Dimension', 10.0, [-10.0, 0.0, 10.0], [0.0, 0.0, 10.0]), ('Dimension', 15.0, [0.0, -15.0, 10.0], [0.0, 0.0, 10.0]), ('Section', 'A', 0, 2, True, 0.0, 0.83, 0.65)], 'title': [('Title', 'F04a drawing'), ('DrawnBy', 'Fixture Builder')], 'extension': '.sldprt'}, 'model': 'F04a'}, 'D11a': {'state': 'plan', 'reason': '', 'plan': {'id': 'D11a', 'model': 'D04a', 'box': [[0.0, 0.0, 0.0], [40.0, 30.0, 30.0]], 'build': [('Sheet', 2, 0, 6, 0.297, 0.21, 1.0, 1.0), ('Base', '*Bottom', 1, 0, 2, 0.34, 0.45), ('Projected', 'beside', 0, 1, 0.57, 0.45, 0.1, 0.45), ('Projected', 'vertical', 2, 1, 0.34, 0.8, 0.34, 0.12), ('Iso', 1.0, 2.0, 0.83, 0.2), ('Dimension', 40.0, [0.0, 0.0, 0.0], [40.0, 0.0, 0.0]), ('Dimension', 30.0, [0.0, 0.0, 0.0], [0.0, 0.0, 30.0]), ('Dimension', 5.0, [40.0, 0.0, 0.0], [40.0, 0.0, 5.0]), ('Dimension', 25.0, [0.0, 15.0, 5.0], [25.0, 15.0, 5.0]), ('Section', 'A', 0, 2, True, 25.0, 0.83, 0.65)], 'title': [('Title', 'D04a drawing'), ('DrawnBy', 'Fixture Builder')], 'extension': '.sldprt'}, 'model': 'D04a'}, 'D12a': {'state': 'plan', 'reason': '', 'plan': {'id': 'D12a', 'model': 'D06a', 'box': [[0.0, 0.0, 0.0], [60.0, 40.0, 10.0]], 'build': [('Sheet', 2, 0, 6, 0.297, 0.21, 1.0, 1.0), ('Base', '*Bottom', 1, 0, 2, 0.34, 0.45), ('Projected', 'beside', 0, 1, 0.57, 0.45, 0.1, 0.45), ('Projected', 'vertical', 2, 1, 0.34, 0.8, 0.34, 0.12), ('Iso', 1.0, 2.0, 0.83, 0.2), ('Dimension', 60.0, [0.0, 0.0, 0.0], [60.0, 0.0, 0.0]), ('Dimension', 40.0, [0.0, 0.0, 10.0], [0.0, 40.0, 10.0]), ('Dimension', 10.0, [60.0, 0.0, 0.0], [60.0, 0.0, 10.0]), ('Dimension', 20.0, [0.0, 20.0, 10.0], [20.0, 20.0, 10.0]), ('Dimension', 20.0, [60.0, 0.0, 10.0], [60.0, 20.0, 10.0]), ('Section', 'A', 0, 2, True, 20.0, 0.83, 0.65)], 'title': [('Title', 'D06a drawing'), ('DrawnBy', 'Fixture Builder')], 'extension': '.sldprt'}, 'model': 'D06a'}, 'D13a': {'state': 'plan', 'reason': '', 'plan': {'id': 'D13a', 'model': 'P03a', 'box': [[-10.0, -15.0, 0.0], [10.0, 15.0, 10.0]], 'build': [('Sheet', 2, 0, 6, 0.297, 0.21, 1.0, 1.0), ('Base', '*Bottom', 1, 0, 2, 0.34, 0.45), ('Projected', 'beside', 0, 1, 0.57, 0.45, 0.1, 0.45), ('Projected', 'vertical', 2, 1, 0.34, 0.8, 0.34, 0.12), ('Iso', 1.0, 2.0, 0.83, 0.2), ('Dimension', 20.0, [-10.0, -15.0, 10.0], [10.0, -15.0, 10.0]), ('Dimension', 30.0, [-10.0, -15.0, 10.0], [-10.0, 15.0, 10.0]), ('Dimension', 10.0, [10.0, -15.0, 0.0], [10.0, -15.0, 10.0]), ('Dimension', 10.0, [-10.0, 0.0, 10.0], [0.0, 0.0, 10.0]), ('Dimension', 15.0, [0.0, -15.0, 10.0], [0.0, 0.0, 10.0]), ('Section', 'A', 0, 2, True, 0.0, 0.83, 0.65)], 'title': [('Title', 'P03a drawing'), ('DrawnBy', 'Fixture Builder')], 'extension': '.sldprt'}, 'model': 'P03a'}, 'D14a': {'state': 'plan', 'reason': '', 'plan': {'id': 'D14a', 'model': 'P03b', 'box': [[-10.0, -15.0, 0.0], [10.0, 15.0, 10.0]], 'build': [('Sheet', 2, 0, 6, 0.297, 0.21, 1.0, 1.0), ('Base', '*Bottom', 1, 0, 2, 0.34, 0.45), ('Projected', 'beside', 0, 1, 0.57, 0.45, 0.1, 0.45), ('Projected', 'vertical', 2, 1, 0.34, 0.8, 0.34, 0.12), ('Iso', 1.0, 2.0, 0.83, 0.2), ('Dimension', 20.0, [-10.0, -15.0, 10.0], [10.0, -15.0, 10.0]), ('Dimension', 30.0, [-10.0, -15.0, 10.0], [-10.0, 15.0, 10.0]), ('Dimension', 10.0, [10.0, -15.0, 0.0], [10.0, -15.0, 10.0]), ('Dimension', 10.0, [-10.0, 0.0, 10.0], [0.0, 0.0, 10.0]), ('Dimension', 15.0, [0.0, -15.0, 10.0], [0.0, 0.0, 10.0]), ('Section', 'A', 0, 2, True, 0.0, 0.83, 0.65)], 'title': [('Title', 'P03b drawing'), ('DrawnBy', 'Fixture Builder')], 'extension': '.sldprt'}, 'model': 'P03b'}, 'D15a': {'state': 'plan', 'reason': '', 'plan': {'id': 'D15a', 'model': 'P07a', 'box': [[0.0, 0.0, 0.0], [60.0, 40.0, 5.0]], 'build': [('Sheet', 2, 0, 6, 0.297, 0.21, 1.0, 1.0), ('Base', '*Bottom', 1, 0, 2, 0.34, 0.45), ('Projected', 'beside', 0, 1, 0.57, 0.45, 0.1, 0.45), ('Projected', 'vertical', 2, 1, 0.34, 0.8, 0.34, 0.12), ('Iso', 1.0, 2.0, 0.83, 0.2), ('Dimension', 60.0, [0.0, 0.0, 5.0], [60.0, 0.0, 5.0]), ('Dimension', 40.0, [0.0, 0.0, 5.0], [0.0, 40.0, 5.0]), ('Dimension', 5.0, [60.0, 0.0, 0.0], [60.0, 0.0, 5.0]), ('Dimension', 5.0, [0.0, 5.0, 5.0], [5.0, 5.0, 5.0]), ('Dimension', 10.0, [5.0, 5.0, 5.0], [15.0, 5.0, 5.0]), ('Dimension', 10.0, [5.0, 5.0, 5.0], [5.0, 15.0, 5.0]), ('Section', 'A', 0, 2, True, 5.0, 0.83, 0.65)], 'title': [('Title', 'P07a drawing'), ('DrawnBy', 'Fixture Builder')], 'extension': '.sldprt'}, 'model': 'P07a'}, 'D16a': {'state': 'plan', 'reason': '', 'plan': {'id': 'D16a', 'model': 'P08a', 'box': [[-30.0, -30.0, 0.0], [30.0, 30.0, 5.0]], 'build': [('Sheet', 2, 0, 6, 0.297, 0.21, 1.0, 1.0), ('Base', '*Bottom', 1, 0, 2, 0.34, 0.45), ('Projected', 'beside', 0, 1, 0.57, 0.45, 0.1, 0.45), ('Projected', 'vertical', 2, 1, 0.34, 0.8, 0.34, 0.12), ('Iso', 1.0, 2.0, 0.83, 0.2), ('Dimension', 60.0, [-30.0, 0.0, 5.0], [30.0, 0.0, 5.0]), ('Dimension', 5.0, [30.0, 0.0, 0.0], [30.0, 0.0, 5.0]), ('Dimension', 20.0, [0.0, 0.0, 5.0], [20.0, 0.0, 5.0]), ('Dimension', 40.0, [-20.0, 0.0, 5.0], [20.0, 0.0, 5.0]), ('Section', 'A', 0, 2, True, 20.0, 0.83, 0.65)], 'title': [('Title', 'P08a drawing'), ('DrawnBy', 'Fixture Builder')], 'extension': '.sldprt'}, 'model': 'P08a'}, 'D17a': {'state': 'plan', 'reason': '', 'plan': {'id': 'D17a', 'model': 'P06a', 'box': [[-10.0, -15.0, 0.0], [10.0, 15.0, 10.0]], 'build': [('Sheet', 2, 0, 6, 0.297, 0.21, 1.0, 1.0), ('Base', '*Bottom', 1, 0, 2, 0.34, 0.45), ('Projected', 'beside', 0, 1, 0.57, 0.45, 0.1, 0.45), ('Projected', 'vertical', 2, 1, 0.34, 0.8, 0.34, 0.12), ('Iso', 1.0, 2.0, 0.83, 0.2), ('Dimension', 20.0, [-10.0, -15.0, 10.0], [10.0, -15.0, 10.0]), ('Dimension', 30.0, [-10.0, -15.0, 10.0], [-10.0, 15.0, 10.0]), ('Dimension', 10.0, [10.0, -15.0, 0.0], [10.0, -15.0, 10.0]), ('Dimension', 1.5, [-10.0, 0.0, 10.0], [-8.5, 0.0, 10.0]), ('Dimension', 1.5, [0.0, -15.0, 10.0], [0.0, -13.5, 10.0]), ('Section', 'A', 0, 2, True, 0.0, 0.83, 0.65)], 'title': [('Title', 'P06a drawing'), ('DrawnBy', 'Fixture Builder')], 'extension': '.sldprt'}, 'model': 'P06a'}, 'D18a': {'state': 'plan', 'reason': '', 'plan': {'id': 'D18a', 'model': 'P06b', 'box': [[-10.0, -15.0, 0.0], [10.0, 15.0, 10.0]], 'build': [('Sheet', 2, 0, 6, 0.297, 0.21, 1.0, 1.0), ('Base', '*Bottom', 1, 0, 2, 0.34, 0.45), ('Projected', 'beside', 0, 1, 0.57, 0.45, 0.1, 0.45), ('Projected', 'vertical', 2, 1, 0.34, 0.8, 0.34, 0.12), ('Iso', 1.0, 2.0, 0.83, 0.2), ('Dimension', 20.0, [-10.0, -15.0, 10.0], [10.0, -15.0, 10.0]), ('Dimension', 30.0, [-10.0, -15.0, 10.0], [-10.0, 15.0, 10.0]), ('Dimension', 10.0, [10.0, -15.0, 0.0], [10.0, -15.0, 10.0]), ('Dimension', 2.0, [-10.0, 0.0, 10.0], [-8.0, 0.0, 10.0]), ('Dimension', 2.0, [0.0, -15.0, 10.0], [0.0, -13.0, 10.0]), ('Section', 'A', 0, 2, True, 0.0, 0.83, 0.65)], 'title': [('Title', 'P06b drawing'), ('DrawnBy', 'Fixture Builder')], 'extension': '.sldprt'}, 'model': 'P06b'}, 'D19a': {'state': 'plan', 'reason': '', 'plan': {'id': 'D19a', 'model': 'F10a', 'box': [[-10.0, -15.0, 0.0], [10.0, 15.0, 30.0]], 'build': [('Assembly', [['block', [-0.01, -0.015, 0.0], [0.01, 0.015, 0.01], [0.0, 0.0, 0.0]], ['pin', [-0.0025, -0.0025, 0.01], [0.0025, 0.0025, 0.03], [0.0, 0.0, 0.01]]]), ('Sheet', 2, 0, 6, 0.297, 0.21, 1.0, 1.0), ('Base', '*Bottom', 1, 0, 2, 0.34, 0.45), ('Projected', 'beside', 0, 1, 0.57, 0.45, 0.1, 0.45), ('Projected', 'vertical', 2, 1, 0.34, 0.8, 0.34, 0.12), ('Iso', 1.0, 2.0, 0.83, 0.2), ('Dimension', 20.0, [-10.0, -15.0, 0.0], [10.0, -15.0, 0.0]), ('Dimension', 30.0, [-10.0, -15.0, 0.0], [-10.0, 15.0, 0.0]), ('Dimension', 10.0, [10.0, -15.0, 0.0], [10.0, -15.0, 10.0]), ('Dimension', 20.0, [2.5, 0.0, 10.0], [2.5, 0.0, 30.0]), ('Dimension', 5.0, [-2.5, 0.0, 30.0], [2.5, 0.0, 30.0]), ('PartsList', 2, 0.97, 0.95, [['block', 1], ['pin', 1]])], 'title': [('Title', 'F10a drawing'), ('DrawnBy', 'Fixture Builder')], 'extension': '.sldasm'}, 'model': 'F10a'}}

def axis_text(index):
    return 'XYZ'[index] if 0 <= index < 3 else 'no model axis'

def new_output_folder(parent):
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
    entry = dict(time=time.strftime('%Y-%m-%dT%H:%M:%S%z'), builder=BUILDER_VERSION, recipe='setup', step='setup', Erl=0, **{'Err.Number': 0, 'Err.Description': 'SolidWorks revision %s; run folder %s; output folder %s; personal-path check: passed (%s)' % (revision, run_name, folder.name, 'output folder; the run folder is personal, see its option line' if personal else 'output folder and run folder')})
    with (folder / LOG_FILE).open('a', encoding='utf-8') as stream:
        stream.write(dump_json(entry) + '\n')

def output_root():
    """The builder's output root: the launcher's OutputRoot setting when there is one, else the neutral default (Public\\Documents\\FixtureBuilder).
    The old Documents\\FixtureBuilder is never looked in: it is a personal folder."""
    try:
        import winreg
        set_step('OpenKey', 'output_root')
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, 'Software\\VB and VBA Program Settings\\DutchmanFixtures\\SolidWorksBuilder') as key:
            set_step('QueryValueEx', 'output_root')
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
        return (True, '')
    answer = ask_ok_cancel('The run folder looks personal: ' + why + ". Drawings store their part's full path, so these drawings would carry it. If you press OK they are drawn and kept private (not published). Press Cancel to draw nothing.")
    if answer is None:
        return (False, 'run folder: personal (%s); cancelled (unattended run, not asked)' % why)
    return (bool(answer), 'run folder: personal (%s); %s' % (why, 'drawing anyway on OK' if answer else 'cancelled'))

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
        return bool(getattr(os.lstat(path), 'st_file_attributes', 0) & 1024)
    except OSError:
        return False

def folder_listing(folder):
    """(file names, folder names) directly inside folder; both empty when it cannot be listed."""
    try:
        children = list(pathlib.Path(folder).iterdir())
    except OSError:
        return ([], [])
    return ([p.name for p in children if p.is_file()], [p.name for p in children if p.is_dir()])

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
        return (run_dir, '')
    own = run_dir.name
    named = [n for n in folder_listing(run_dir)[1] if (n.lower() == own.lower() or n.lower().startswith(RUN_PREFIX.lower())) and (not is_link(run_dir / n))]
    if len(named) != 1 or not held_models(run_dir / named[0]):
        return (run_dir, '')
    shown_own, shown_inner = ('(personal, name not logged)',) * 2 if hide else (own, named[0])
    if named[0].lower() == own.lower():
        note = 'run folder: %s holds no part files but one folder of the same name that does (a zip extracted inside a folder of its own name); drawing from that folder' % shown_own
    else:
        note = 'run folder: %s holds no part files but one folder, %s, that does (a zip extracted inside another folder); drawing from that folder' % (shown_own, shown_inner)
    return (run_dir / named[0], note)

def holds_text(folder):
    """What the run folder holds, in counts and model file names only (never a path), for a run with a skipped drawing."""
    files, folders = folder_listing(folder)
    held = held_models(folder)
    wanted = model_files()
    shown = ', '.join(held) if held else ', '.join(wanted[:2] + ['...'])
    return 'run folder holds %d of the %d model files (%s); it holds %d folder%s and %d other file%s' % (len(held), len(wanted), shown, len(folders), '' if len(folders) == 1 else 's', len(files) - len(held), '' if len(files) - len(held) == 1 else 's')

def check_drawing_template(app):
    """The drawing template is the only one the package uses (a drawing keeps the path of its template and sheet format)."""
    try:
        path = resolve_template(app, 'drawing')
    except TemplateError:
        raise
    except Exception:
        return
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
        return sum((1 for row in rows if row['status'] == status))
    counts = '%d drawing%s: %d made, %d failed, %d not scripted, %d skipped (details in FixtureDrawings.log).' % (len(rows), '' if len(rows) == 1 else 's', count('ok'), count('failed'), count('not_scripted'), count('skipped'))
    counts += emptied_line()
    kept = [row['id'] for row in rows if row.get('private')]
    if kept:
        set_step('PurePath', 'finish_message')
        counts += '\n%d drawing%s (%s) %s in the folder %s-private, %s; %s not in the zip and not published. %s a personal name or path (the run folder is personal, as you agreed).' % (len(kept), '' if len(kept) == 1 else 's', ', '.join(kept), 'is' if len(kept) == 1 else 'are', pathlib.PurePath(str(zip_path)).name[:-4], SHARED_NOTE, 'it is' if len(kept) == 1 else 'they are', 'It carries' if len(kept) == 1 else 'They carry')
    if not private_run:
        counts = counts.replace('(the run folder is personal, as you agreed)', '(see the privacy option lines)')
    counts += '\nThe drawings package reads the builder run folder, so keep that folder.'
    if private_stuck:
        return counts + '\nThe zip was not made because kept in place, not zipped: could not move to the -private folder (see the row error): %s; nothing was sent.' % ', '.join(private_stuck) + ' There is no file to attach: tell Dutchy what this box says.'
    if sweep_failed:
        return counts + '\nThe zip was not made because the output folder could not be checked; nothing was sent. There is no file to attach: tell Dutchy what this box says.'
    if zip_made and kept and (not any((row['status'] == 'ok' and (not row.get('private')) for row in rows))):
        return counts + '\nNothing else needs posting: the zip holds only results.json and the log, which hold no path, and it is the only file to send.\n' + ATTACH_LINE + '\n' + str(zip_path)
    if zip_made:
        return counts + '\n' + ATTACH_LINE + '\n' + str(zip_path)
    return counts + '\nThe zip could not be made (the reason is in FixtureDrawings.log and %s-zip-error.txt).\nNext: right-click this folder, choose Send to > Compressed (zipped) folder, and post that zip in your builder thread or send it to Dutchy in a Discord direct message:\n%s' % (folder, folder)

def sheet_properties(sheet):
    """ISheet.GetProperties2: [paper size, template, scale numerator, scale denominator, first angle, width, height, same custom property],
    or None when SolidWorks does not give them."""
    try:
        set_step('GetProperties2', 'sheet_properties')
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
        set_step('GetFirstDisplayDimension5', 'last_dimension_type')
        display, last = (view.GetFirstDisplayDimension5(), None)
        while display is not None:
            set_step('GetNext3', 'last_dimension_type')
            last, display = (display, display.GetNext3())
        set_step('GetType', 'last_dimension_type')
        return str(int(last.GetType()))
    except Exception as exc:
        return 'unreadable (%s)' % safe_error(exc)

class PackageBuilder:

    def drawing_dimension(self, view, plan, position, expected, label):
        """Select the planned edges in the view, add the dimension and read its value back."""
        global call_inputs
        doc = self.doc
        set_step('GetName2', 'drawing_dimension')
        call_inputs = '%s view=%s edges=%s text(m)=%g,%g expected(mm)=%g' % (label, view.GetName2(), [r['kind'] for r in plan], position[0], position[1], expected)
        set_step('ActivateView', 'drawing_dimension')
        check(self.drawing_interface.ActivateView(view.GetName2()), 'ActivateView failed: ' + call_inputs)
        set_step('ClearSelection2', 'drawing_dimension')
        doc.ClearSelection2(True)
        for index, record in enumerate(plan):
            try:
                if record.get('silhouette'):
                    raise RuntimeError('an ISilhouetteEdge has no Select4; the view selects it')
                select(doc, record['entity'], index > 0, 0, True, view)
            except RuntimeError as exc:
                record_mitigation('drawing-select-entity-via-view', primary_failed=True, always=True)
                set_step('SelectEntity', 'drawing_dimension')
                check(view.SelectEntity(record['entity'], index > 0), 'IView.SelectEntity failed after: %s: %s' % (exc, call_inputs))
                mitigations['drawing-select-entity-via-view']['fallback_ok'] += 1
        set_step('GetSelectedObjectCount2', 'drawing_dimension')
        selected = doc.SelectionManager.GetSelectedObjectCount2(-1)
        if selected != len(plan):
            raise RuntimeError('%d edges are selected, not %d: %s' % (selected, len(plan), call_inputs))
        set_step('AddDimension2', 'drawing_dimension')
        display = check(doc.AddDimension2(position[0], position[1], 0.0), 'AddDimension2 returned no dimension: ' + call_inputs)
        set_step('SystemValue', 'drawing_dimension')
        measured = float(check(display.GetDimension2(0), 'the new dimension has no value object: ' + call_inputs).SystemValue) / MM
        if abs(measured - expected) > 1e-06:
            raise RuntimeError('the drawing dimension measured %.6f mm, not %g mm: %s' % (measured, expected, call_inputs))
        set_step('ClearSelection2', 'drawing_dimension')
        doc.ClearSelection2(True)
        return measured

    def export_drawing(self, path):
        """Save a copy of the sheet as DXF (R2000, which the recipe allows) and check the file."""
        global step
        app = self.app
        set_step('GetUserPreferenceIntegerValue', 'export_drawing')
        previous = app.GetUserPreferenceIntegerValue(swDxfVersion)
        try:
            set_step('SetUserPreferenceIntegerValue', 'export_drawing')
            check(app.SetUserPreferenceIntegerValue(swDxfVersion, swDxfFormat_R2000), 'cannot set the DXF version')
            set_step('GetUserPreferenceIntegerValue', 'export_drawing')
            if app.GetUserPreferenceIntegerValue(swDxfVersion) != swDxfFormat_R2000:
                raise RuntimeError('the DXF version did not stay at R2000 (%d)' % swDxfFormat_R2000)
            save(self.doc, path)
        finally:
            failing_step = step
            set_step('SetUserPreferenceIntegerValue', 'export_drawing')
            app.SetUserPreferenceIntegerValue(swDxfVersion, previous)
            step = failing_step
        set_step('DXF file check')
        if not path.is_file() or path.stat().st_size == 0:
            raise RuntimeError('the DXF export wrote no data to ' + path.name)
        if self.folder is not None:
            log_line(self.folder, 'option', 'drawing DXF: %s, %d bytes, DXF version R2000 (3), previous setting %d restored; scale and text options left at the user defaults (the interop does not say what their values mean)' % (path.name, path.stat().st_size, previous))

    def __init__(self, app, doc, folder, part, box):
        self.app, self.doc, self.folder, self.part, self.box = (app, doc, folder, str(part), box)
        self.loaded = []
        self.drawing_interface = None
        self.sheet = None
        self.sheet_size = SHEET_FALLBACK
        self.ratio = (1.0, 1.0)
        self.scale_pending = False
        self.views, self.search, self.cache = ({}, [], {})
        self.values = []
        self.components = None
        self.model = None

    def log(self, text):
        log_line(self.folder, 'option', text)

    def place(self, fraction_x, fraction_y):
        return (fraction_x * self.sheet_size[0], fraction_y * self.sheet_size[1])

    def apply(self, step_):
        getattr(self, 'step_' + step_[0].lower())(*step_[1:])

    def preference(self, label, preference, wanted):
        """A document preference the drawing must have (the standard, the units): read from the template's drawing, set when it differs, read again."""
        global call_inputs
        set_step('Extension', 'preference')
        extension = self.doc.Extension
        call_inputs = 'preference=%d wanted=%d' % (preference, wanted)
        set_step('GetUserPreferenceInteger', 'preference')
        found = extension.GetUserPreferenceInteger(preference, swDetailingNoOptionSpecified)
        if found == wanted:
            return
        mitigation = 'drawing-%s-set' % label
        record_mitigation(mitigation, primary_failed=True, always=True)
        set_step('SetUserPreferenceInteger', 'preference')
        check(extension.SetUserPreferenceInteger(preference, swDetailingNoOptionSpecified, wanted), 'the drawing %s could not be set: %s' % (label, call_inputs))
        set_step('GetUserPreferenceInteger', 'preference')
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
        set_step('GetCurrentSheet', 'step_sheet')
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
                set_step('SetProperties2', 'step_sheet')
                sheet.SetProperties2(paper, int(properties[1]), float(properties[2]), float(properties[3]), bool(properties[4]), paper_width, paper_height, bool(properties[7]))
                properties = check(sheet_properties(sheet), 'ISheet.GetProperties2 returned no sheet properties after setting the size: ' + call_inputs)
                if int(properties[0]) != paper:
                    raise RuntimeError('the sheet size stays %d, not %d, after setting it: %s' % (int(properties[0]), paper, call_inputs))
                mitigations['drawing-sheet-size-set']['fallback_ok'] += 1
        if properties is not None:
            self.sheet_size = (float(properties[5]), float(properties[6]))
        call_inputs = 'Numerator=%g Denominator=%g' % (numerator, denominator)
        set_step('SetScale', 'step_sheet')
        check(sheet.SetScale(numerator, denominator, False, False), 'ISheet.SetScale(%g, %g) failed: ' % (numerator, denominator) + call_inputs)
        self.ratio = (numerator, denominator)
        properties = sheet_properties(sheet)
        if properties is None:
            record_mitigation('drawing-sheet-scale-from-views', primary_failed=True, always=True)
            self.scale_pending = True
        elif abs(float(properties[2]) * denominator - float(properties[3]) * numerator) > 1e-09:
            raise RuntimeError('the sheet scale reads back %g:%g, not %g:%g: %s' % (float(properties[2]), float(properties[3]), numerator, denominator, call_inputs))
        self.log('drawing: sheet %gx%g m, scale %g:%g, first angle %s' % (self.sheet_size[0], self.sheet_size[1], numerator, denominator, 'unknown' if properties is None else bool(properties[4])))

    def check_scale(self, view, label, own=None):
        """The view is at the sheet's scale, or at `own` (a scale the recipe gives that view alone, set on the view and read back)."""
        ratio = own or self.ratio
        want = ratio[0] / ratio[1]
        set_step('ScaleDecimal', 'check_scale')
        if abs(float(view.ScaleDecimal) - want) > 1e-09:
            if own is None:
                record_mitigation('drawing-view-scale-explicit', primary_failed=True, always=True)
            set_step('UseSheetScale', 'check_scale')
            view.UseSheetScale = 0
            set_step('ScaleDecimal', 'check_scale')
            view.ScaleDecimal = want
            set_step('ScaleDecimal', 'check_scale')
            if abs(float(view.ScaleDecimal) - want) > 1e-09:
                set_step('ScaleDecimal', 'check_scale')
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
        set_step('ClearSelection2', 'model_view')
        self.doc.ClearSelection2(True)
        call_inputs = 'model=%s view=%s at(m)=%g,%g,0' % (pathlib.Path(self.part).name, orientation, x, y)
        set_step('CreateDrawViewFromModelView3', 'model_view')
        view = check(self.drawing_interface.CreateDrawViewFromModelView3(self.part, orientation, x, y, 0.0), 'the %s view was not created: %s' % (label, call_inputs))
        set_step('ClearSelection2', 'model_view')
        self.doc.ClearSelection2(True)
        self.check_scale(view, label, own)
        return view

    def projected_view(self, label, x, y):
        global call_inputs
        base = self.views['base']
        set_step('ClearSelection2', 'projected_view')
        self.doc.ClearSelection2(True)
        set_step('GetName2', 'projected_view')
        call_inputs = 'projected from %s at(m)=%g,%g,0' % (base.GetName2(), x, y)
        set_step('SelectByID2', 'projected_view')
        check(self.doc.Extension.SelectByID2(base.GetName2(), 'DRAWINGVIEW', 0.0, 0.0, 0.0, False, 0, None, 0), 'the base view could not be selected to project from: ' + call_inputs)
        set_step('CreateUnfoldedViewAt3', 'projected_view')
        view = check(self.drawing_interface.CreateUnfoldedViewAt3(x, y, 0.0, False), 'the %s view was not created: %s' % (label, call_inputs))
        set_step('ClearSelection2', 'projected_view')
        self.doc.ClearSelection2(True)
        self.check_scale(view, label)
        return view

    def view_axis(self, view):
        """The model axis a view looks along, or -1 when it looks along none (a tilted view)."""
        try:
            set_step('ArrayData', 'view_axis')
            return drawing_axis(tuple((float(v) for v in view.ModelToViewTransform.ArrayData)))
        except RuntimeError:
            return -1

    def delete_view(self, view):
        global call_inputs
        set_step('GetName2', 'delete_view')
        call_inputs = 'delete %s' % view.GetName2()
        set_step('ClearSelection2', 'delete_view')
        self.doc.ClearSelection2(True)
        set_step('SelectByID2', 'delete_view')
        check(self.doc.Extension.SelectByID2(view.GetName2(), 'DRAWINGVIEW', 0.0, 0.0, 0.0, False, 0, None, 0), 'the view could not be selected to delete it: ' + call_inputs)
        set_step('DeleteSelection2', 'delete_view')
        check(self.doc.Extension.DeleteSelection2(swDelete_Absorbed), 'the view could not be deleted: ' + call_inputs)
        set_step('ClearSelection2', 'delete_view')
        self.doc.ClearSelection2(True)

    def view_sign(self, view, axis):
        """Which side of the model the viewer is on along `axis` (+1 or -1): the view's own z axis (toward the viewer) is column 2 of the rotation."""
        set_step('ArrayData', 'view_sign')
        return 1 if float(view.ModelToViewTransform.ArrayData[3 * axis + 2]) > 0 else -1

    def step_base(self, orientation, axis, across, up, fraction_x, fraction_y):
        x, y = self.place(fraction_x, fraction_y)
        view = self.model_view(orientation, 'base', x, y)
        found = self.view_axis(view)
        if found != axis:
            raise RuntimeError('the base view %s looks along %s, not %s: %s' % (orientation, axis_text(found), axis_text(axis), call_inputs))
        set_step('ArrayData', 'step_base')
        matrix = [float(v) for v in view.ModelToViewTransform.ArrayData]
        if matrix[3 * across] <= 0.5 or matrix[3 * up + 1] <= 0.5:
            raise RuntimeError("the base view %s does not show the recipe's orientation: model +%s runs %s on the sheet (x component %g) and model +%s runs %s (y component %g); it must be right and up: %s" % (orientation, axis_text(across), 'right' if matrix[3 * across] > 0 else 'left', matrix[3 * across], axis_text(up), 'up' if matrix[3 * up + 1] > 0 else 'down', matrix[3 * up + 1], call_inputs))
        self.views['base'] = view
        self.search.append('base')
        set_step('GetName2', 'step_base')
        self.log('drawing: base view %s %s looks along %s' % (view.GetName2(), orientation, axis_text(found)))

    def view_ok(self, view, axis, sign):
        found = self.view_axis(view)
        return found == axis and (sign == 0 or self.view_sign(view, axis) == sign)

    def step_projected(self, direction, axis, sign, fraction_x, fraction_y, opposite_x, opposite_y):
        x, y = self.place(fraction_x, fraction_y)
        view = self.projected_view(direction, x, y)
        found = self.view_axis(view)
        if not self.view_ok(view, axis, sign):
            record_mitigation('drawing-projection-opposite-side', primary_failed=True, always=True)
            set_step('GetName2', 'step_projected')
            self.log('drawing: the %s view %s looks along %s with the viewer on side %s, wanted %s along %s; deleting it and projecting on the opposite side' % (direction, view.GetName2(), axis_text(found), self.view_sign(view, found) if found >= 0 else '?', sign or 'either', axis_text(axis)))
            self.delete_view(view)
            x, y = self.place(opposite_x, opposite_y)
            view = self.projected_view(direction, x, y)
            found = self.view_axis(view)
            if not self.view_ok(view, axis, sign):
                raise RuntimeError('the %s view looks along %s, not %s (viewer side %s), on either side of the base view: %s' % (direction, axis_text(found), axis_text(axis), sign or 'either', call_inputs))
            mitigations['drawing-projection-opposite-side']['fallback_ok'] += 1
        self.views[direction] = view
        self.search.append(direction)
        set_step('GetName2', 'step_projected')
        self.log('drawing: %s view %s looks along %s' % (direction, view.GetName2(), axis_text(found)))

    def step_iso(self, numerator, denominator, fraction_x, fraction_y):
        x, y = self.place(fraction_x, fraction_y)
        view = self.model_view('*Isometric', 'iso', x, y, None if (numerator, denominator) == self.ratio else (numerator, denominator))
        set_step('ArrayData', 'step_iso')
        matrix = tuple((float(v) for v in view.ModelToViewTransform.ArrayData))
        check(matrix_usable(matrix), 'the isometric view transform is not a rotation: ' + call_inputs)
        if self.view_axis(view) >= 0:
            raise RuntimeError('the isometric view is an axis-aligned view (it looks along %s): %s' % (axis_text(self.view_axis(view)), call_inputs))
        self.views['iso'] = view
        set_step('GetName2', 'step_iso')
        self.log('drawing: isometric view %s is not axis-aligned' % view.GetName2())

    def step_dimension(self, value, first_mm, second_mm):
        index = len(self.values)
        first, second = (tuple((c * MM for c in point)) for point in (first_mm, second_mm))
        chosen = None
        for label in self.search:
            view = self.views[label]
            if label not in self.cache:
                set_step('PureWindowsPath', 'step_dimension')
                self.cache[label] = drawing_edges(view, self.box, self.components, pathlib.PureWindowsPath(self.part).stem)
            records, drop, space = self.cache[label]
            try:
                plan = dimension_plan(records, flat(first, drop), flat(second, drop))
            except RuntimeError as exc:
                if 'coincide' not in str(exc):
                    raise
                plan = None
            if plan:
                chosen = (label, view, plan, space)
                break
        if chosen is None and self.components:
            for label in self.search:
                view = self.views[label]
                set_step('SetDisplayMode3', 'step_dimension')
                if not view.SetDisplayMode3(False, 1, False, False):
                    continue
                set_step('PureWindowsPath', 'step_dimension')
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
        outlined, outline_used = ({}, False)
        if chosen is None:
            for label in self.search:
                view = self.views[label]
                set_step('PureWindowsPath', 'step_dimension')
                records, drop, space = drawing_edges(view, self.box, self.components, pathlib.PureWindowsPath(self.part).stem, True)
                outlined[label] = records
                outlines = [r for r in records if r.get('silhouette')]
                set_step('GetName2', 'step_dimension')
                self.log('drawing: view %s: %d silhouette line%s read (swViewEntityType_SilhouetteEdge)' % (view.GetName2(), len(outlines), '' if len(outlines) == 1 else 's'))
                if not outlines or near(flat(first, drop), flat(second, drop)):
                    continue
                plan = dimension_plan(outlines, flat(first, drop), flat(second, drop))
                if plan and len(plan) == 1 and plan[0].get('silhouette'):
                    chosen, outline_used = ((label, view, plan, space), True)
                    record_mitigation('drawing-dimension-silhouette-edge', primary_failed=True, always=True)
                    set_step('GetName2', 'step_dimension')
                    self.log('drawing: the silhouette edge of view %s is the reference for the dimension %g' % (view.GetName2(), value))
                    break
        if chosen is None:
            for label in self.search:
                self.log(drawing_miss(self.views[label], outlined.get(label, self.cache[label][0]), value))
            raise RuntimeError('no view shows the edges for the %g dimension between %s and %s' % (value, first_mm, second_mm))
        label, view, plan, space = chosen
        set_step('GetOutline', 'step_dimension')
        outline = view.GetOutline()
        position = (max(outline[0], outline[2]) + PACKAGE_TEXT_STEP * (index + 1), max(outline[1], outline[3]) + PACKAGE_TEXT_STEP * (index + 1))
        rung = dimension_rung(plan)
        if rung:
            record_mitigation(rung, primary_failed=True, always=True)
        try:
            measured = self.drawing_dimension(view, plan, position, float(value), 'dimension %d' % (index + 1))
        except RuntimeError as exc:
            found = re.search('measured (-?[\\d.]+) mm, not', str(exc))
            if rung == 'drawing-dimension-edge-on-circles' and found:
                raise RuntimeError('edge-on circles: SolidWorks measured %s mm, not center to center (%g mm): %s' % (found.group(1), value, exc)) from exc
            raise
        if rung:
            mitigations[rung]['fallback_ok'] += 1
        if outline_used:
            mitigations['drawing-dimension-silhouette-edge']['fallback_ok'] += 1
        if rung == 'drawing-dimension-edge-on-circles':
            self.log('edge-on circles: %s; %d edges selected; dimension type (swDimensionType_e) %s' % ('; '.join(('circle %d CircleParams %s' % (i + 1, ', '.join(('%.9g' % v for v in r['raw']))) for i, r in enumerate(plan) if r['kind'] == 'circle')), len(plan), last_dimension_type(view)))
        self.values.append(float(value))
        set_step('GetName2', 'step_dimension')
        self.log('drawing dimension %g: %s view %s, %s, entity coordinates were %s coordinates, measured %.6f mm' % (value, label, view.GetName2(), ' + '.join((r['kind'] for r in plan)), space, measured))

    def step_section(self, letter, cut_axis, line_axis, vertical, coordinate, fraction_x, fraction_y):
        """A section view from a line drawn in the base view, in sheet coordinates: the model points of the line go through the base view's
        ModelToViewTransform (model metres -> sheet metres, scale and position included) and the line is extended past the view's outline."""
        global call_inputs
        doc, drawing = (self.doc, self.drawing_interface)
        source = self.views['base']
        set_step('ArrayData', 'step_section')
        matrix = tuple((float(v) for v in source.ModelToViewTransform.ArrayData))
        low, high = ([c * MM for c in row] for row in self.box)
        middle = [(low[i] + high[i]) / 2 for i in range(3)]
        set_step('GetOutline', 'step_section')
        outline = [float(v) for v in source.GetOutline()]
        left_edge, right_edge = (min(outline[0], outline[2]), max(outline[0], outline[2]))
        bottom_edge, top_edge = (min(outline[1], outline[3]), max(outline[1], outline[3]))
        corners = [(a, b, c) for a in (low[0], high[0]) for b in (low[1], high[1]) for c in (low[2], high[2])]

        def fits(m):
            points = [matrix_point(m, corner) for corner in corners]
            return (all((left_edge - SECTION_TOLERANCE <= p[0] <= right_edge + SECTION_TOLERANCE and bottom_edge - SECTION_TOLERANCE <= p[1] <= top_edge + SECTION_TOLERANCE for p in points)), points)
        fitted, points = fits(matrix)
        if fitted:
            self.log('drawing: section line mapped through the base view transform (the model box lands inside the outline %s)' % mm_list(outline))
        else:
            record_mitigation('drawing-section-outline-fit', primary_failed=True, always=True)
            set_step('ScaleDecimal', 'step_section')
            scale = float(source.ScaleDecimal)
            rotated = matrix_point(tuple(matrix[0:9]) + (0.0, 0.0, 0.0, scale), middle)
            translation = ((left_edge + right_edge) / 2 - rotated[0], (bottom_edge + top_edge) / 2 - rotated[1])
            self.log("drawing: the base view transform puts the model box at %s on the sheet, outside the outline %s; mapping from the outline instead: rotation of the transform, scale %g (the view's), translation %g,%g m" % ([tuple((round(c, 6) for c in p[:2])) for p in points[:2]], mm_list(outline), scale, translation[0], translation[1]))
            matrix = tuple(matrix[0:9]) + (translation[0], translation[1], 0.0, scale)
            fitted, points = fits(matrix)
            if not fitted:
                raise RuntimeError('the model box does not land inside the view outline %s even when mapped from it (corners at %s): the section line cannot be placed' % (outline, [p[:2] for p in points]))
            mitigations['drawing-section-outline-fit']['fallback_ok'] += 1
        ends = []
        for value in (low[line_axis], high[line_axis]):
            point = list(middle)
            point[cut_axis] = coordinate * MM
            point[line_axis] = value
            ends.append(matrix_point(matrix, point))
        if vertical:
            if abs(ends[0][0] - ends[1][0]) > 1e-09:
                raise RuntimeError('the %s section line is not vertical in the base view (its ends are at x = %g and %g m)' % (letter, ends[0][0], ends[1][0]))
            first, second = ((ends[0][0], bottom_edge - SECTION_MARGIN), (ends[0][0], top_edge + SECTION_MARGIN))
        else:
            if abs(ends[0][1] - ends[1][1]) > 1e-09:
                raise RuntimeError('the %s section line is not horizontal in the base view (its ends are at y = %g and %g m)' % (letter, ends[0][1], ends[1][1]))
            first, second = ((left_edge - SECTION_MARGIN, ends[0][1]), (right_edge + SECTION_MARGIN, ends[0][1]))
        x, y = self.place(fraction_x, fraction_y)
        set_step('GetName2', 'step_section')
        call_inputs = 'section %s line(m)=%g,%g to %g,%g in %s, cut normal %s, view at(m)=%g,%g' % (letter, first[0], first[1], second[0], second[1], source.GetName2(), axis_text(cut_axis), x, y)
        set_step('ActivateView', 'step_section')
        check(drawing.ActivateView(source.GetName2()), 'ActivateView failed: ' + call_inputs)
        set_step('ClearSelection2', 'step_section')
        doc.ClearSelection2(True)
        set_step('CreateLine', 'step_section')
        segment = check(doc.SketchManager.CreateLine(first[0], first[1], 0.0, second[0], second[1], 0.0), 'the section line was not created: ' + call_inputs)
        try:
            set_step('GetStartPoint2', 'step_section')
            start, end = (segment.GetStartPoint2(), segment.GetEndPoint2())
            got = (float(start.X), float(start.Y), float(end.X), float(end.Y))
            same = all((abs(a - b) <= 1e-06 for a, b in zip(got, (first[0], first[1], second[0], second[1]))))
            self.log('drawing: section line asked at(m)=%s, SolidWorks reports %s: %s' % (mm_list(first + second), mm_list(got), 'the same' if same else 'DIFFERENT (the view sketch does not take sheet coordinates as given)'))
        except Exception as exc:
            self.log('drawing: section line end points could not be read back: ' + safe_error(exc))
        set_step('GetSelectedObjectCount2', 'step_section')
        if doc.SelectionManager.GetSelectedObjectCount2(-1) != 1:
            record_mitigation('drawing-section-line-reselect', primary_failed=True, always=True)
            set_step('ClearSelection2', 'step_section')
            doc.ClearSelection2(True)
            set_step('Select4', 'step_section')
            check(segment.Select4(False, doc.SelectionManager.CreateSelectData()), 'the section line could not be selected: ' + call_inputs)
            set_step('GetSelectedObjectCount2', 'step_section')
            if doc.SelectionManager.GetSelectedObjectCount2(-1) != 1:
                set_step('GetSelectedObjectCount2', 'step_section')
                raise RuntimeError('%d objects are selected, not the one section line: %s' % (doc.SelectionManager.GetSelectedObjectCount2(-1), call_inputs))
            mitigations['drawing-section-line-reselect']['fallback_ok'] += 1
        set_step('CreateSectionViewAt5', 'step_section')
        created = check(drawing.CreateSectionViewAt5(x, y, 0.0, letter, 0, None, 0.0), 'CreateSectionViewAt5 returned no view: ' + call_inputs)
        set_step('ClearSelection2', 'step_section')
        doc.ClearSelection2(True)
        self.check_scale(created, 'section')
        found = self.view_axis(created)
        if found != cut_axis:
            set_step('GetName2', 'step_section')
            raise RuntimeError('the section view %s looks along %s, not along the cut normal %s: %s' % (created.GetName2(), axis_text(found), axis_text(cut_axis), call_inputs))
        set_step('GetSection', 'step_section')
        section = check(created.GetSection(), 'IView.GetSection returned no section data for the new view: ' + call_inputs)
        set_step('GetLabel', 'step_section')
        read = str(section.GetLabel())
        if read.strip().upper() != letter:
            raise RuntimeError('the section view reads back the label %r, not %r: %s' % (read, letter, call_inputs))
        self.views['section'] = created
        set_step('GetName2', 'step_section')
        self.log('drawing: section view %s, label %s, looks along %s' % (created.GetName2(), read, axis_text(found)))

    def bom_template(self):
        """The BOM table template: bom-standard.sldbomtbt, exactly, from the install's template folder (lang/<language>/). No other file is taken
        instead and the empty path (SolidWorks's own default) is not asked for: a template in a personal folder could put a path in the file, so one
        that is absent or personal fails the drawing precisely. Only the file name is ever logged."""
        try:
            install = pathlib.Path(self.app.GetExecutablePath())
            if install.suffix.lower() == '.exe':
                install = install.parent
            set_step('GetCurrentLanguage', 'bom_template')
            chosen = install / 'lang' / self.app.GetCurrentLanguage() / BOM_TEMPLATE
            found = chosen.is_file()
        except Exception:
            chosen, found = (None, False)
        if found and personal_template_reason('BOM table', str(chosen)):
            self.log("parts list: the install's BOM template %s is in a personal folder and is not used" % BOM_TEMPLATE)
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
        set_step('Name', 'step_partslist')
        configuration = str(check(self.model.ConfigurationManager.ActiveConfiguration, 'the assembly has no active configuration').Name)
        template = self.bom_template()
        set_step('ClearSelection2', 'step_partslist')
        self.doc.ClearSelection2(True)
        set_step('GetName2', 'step_partslist')
        call_inputs = 'parts list in %s at(m)=%g,%g anchor %d top level only, configuration %s, template %s' % (base.GetName2(), x, y, anchor, configuration, pathlib.PureWindowsPath(template).name)
        set_step('SelectByID2', 'step_partslist')
        check(self.doc.Extension.SelectByID2(base.GetName2(), 'DRAWINGVIEW', 0.0, 0.0, 0.0, False, 0, None, 0), 'the base view could not be selected for the parts list: ' + call_inputs)
        set_step('InsertBomTable4', 'step_partslist')
        result = base.InsertBomTable4(False, x, y, anchor, swBomType_TopLevelOnly, configuration, template, False, swNumberingType_Detailed, False)
        set_step('ClearSelection2', 'step_partslist')
        self.doc.ClearSelection2(True)
        check(result, 'IView.InsertBomTable4 returned no table: ' + call_inputs)
        self.read_parts_list(api_interface(result, 'TableAnnotation'), rows)

    def read_parts_list(self, table, rows):
        """The table's rows (ITableAnnotation.RowCount, ColumnCount, Text) against the assembly: its header row has PART NUMBER and QTY. columns, and
        each other row is one component and its quantity: every (part name, quantity) of the recipe's assembly, and nothing else. A quantity is a
        whole number written in digits."""
        set_step('RowCount', 'read_parts_list')
        row_count, column_count = (int(table.RowCount), int(table.ColumnCount))
        set_step('Text', 'read_parts_list')
        cells = [[str(table.Text(r, c)).strip() for c in range(column_count)] for r in range(row_count)]
        header = next((r for r in range(row_count) if any((re.fullmatch('qty\\.?', cell, re.I) for cell in cells[r]))), None)
        if header is None:
            raise RuntimeError('the parts list has no header row with a QTY. column in its %d rows and %d columns' % (row_count, column_count))
        name_column = next((c for c in range(column_count) if re.fullmatch('part\\s*number', cells[header][c], re.I)), None)
        quantity_column = next((c for c in range(column_count) if re.fullmatch('qty\\.?', cells[header][c], re.I)))
        if name_column is None:
            raise RuntimeError('the parts list has no PART NUMBER column (its header reads %s)' % ' | '.join(cells[header]))
        body = [cells[r] for r in range(row_count) if r != header]
        if len(body) != len(rows):
            raise RuntimeError('the parts list has %d rows, the assembly has %d components' % (len(body), len(rows)))
        got = []
        for line in body:
            name = re.sub('\\.sld(prt|asm)$', '', re.sub('<[^>]*>', '', line[name_column]).strip(), flags=re.I).lower()
            if not re.fullmatch('[0-9]+', line[quantity_column]):
                raise RuntimeError('the parts list quantity %r of %s is not a whole number' % (line[quantity_column], name))
            got.append((name, int(line[quantity_column])))
        want = sorted(((str(name).lower(), int(count)) for name, count in rows))
        if sorted(got) != want:
            raise RuntimeError("the parts list reads %s, not the assembly's components %s (part name, quantity)" % (sorted(got), want))
        self.log('drawing parts list: %d rows read back, %s' % (len(body), ', '.join(('%s %d' % pair for pair in want))))

    def finish(self):
        """Every display dimension in the drawing, read from the drawing, must be exactly the recipe's."""
        found = drawing_dimension_values(self.drawing_interface)
        want = sorted((round(v, 4) for v in self.values))
        got = sorted((round(value, 4) for _, value in found))
        if got != want:
            raise RuntimeError("the drawing holds the dimensions %s mm, not the recipe's %s mm" % (got, want))
        self.log('drawing read-back: %s' % (', '.join(('%s %g mm' % pair for pair in found)) or 'no dimensions'))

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
            set_step('Add3', 'title_properties')
            if manager.Add3(name, swCustomInfoText, text, swCustomPropertyReplaceValue) != 0:
                raise RuntimeError('the title block property could not be set: ' + call_inputs)
        for name, text in items:
            call_inputs = 'property=%s' % name
            value = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_BSTR, '')
            resolved = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_BSTR, '')
            was_resolved = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_BOOL, False)
            set_step('Get5', 'title_properties')
            result = manager.Get5(name, False, value, resolved, was_resolved)
            if result == swCustomInfoGetResult_NotPresent or text not in (str(value.value), str(resolved.value)):
                raise RuntimeError('the title block property reads back %r, not %r: %s' % (str(value.value), text, call_inputs))
        shown = False
        try:
            set_step('TitleBlock', 'title_properties')
            block = self.sheet.TitleBlock
            set_step('GetText', 'title_properties')
            notes = [str(note.GetText()) for note in block.GetNotes() or ()] if block is not None else []
        except Exception:
            block, notes = (None, [])
        if block is not None:
            shown = all((any((text in note for note in notes)) for _, text in items))
        if not shown:
            record_mitigation('title-block-property-only', primary_failed=True, always=True)
            mitigations['title-block-property-only']['fallback_ok'] += 1
            self.log("title block: the properties %s are set and read back; the sheet's title block notes do not show their text, so it is not claimed as shown" % ', '.join((name for name, _ in items)))
        else:
            self.log('title block: the properties %s are set, read back, and shown in the title block notes' % ', '.join((name for name, _ in items)))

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
            reason = run_folder_reason(run_dir)
            if personal_why(str(run_dir)):
                descend_note = descend_run_folder(chosen, True)[1]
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
    set_step('GetUserPreferenceIntegerValue', 'run')
    old_action = app.GetUserPreferenceIntegerValue(swRebuildErrorAction)
    try:
        for key, value in toggles:
            set_step('GetUserPreferenceToggle', 'run')
            saved.append((key, app.GetUserPreferenceToggle(key)))
            set_step('SetUserPreferenceToggle', 'run')
            app.SetUserPreferenceToggle(key, value)
        set_step('SetUserPreferenceIntegerValue', 'run')
        check(app.SetUserPreferenceIntegerValue(swRebuildErrorAction, swContinueResponse_Stop), 'cannot disable rebuild prompt')
        try:
            return run_quiet(app, run_dir, root, descend_note, personal_note)
        finally:
            final_sweep()
    finally:
        set_step('SetUserPreferenceIntegerValue', 'run')
        app.SetUserPreferenceIntegerValue(swRebuildErrorAction, old_action)
        for key, value in reversed(saved):
            set_step('SetUserPreferenceToggle', 'run')
            app.SetUserPreferenceToggle(key, value)

def run_quiet(app, run_dir, root, descend_note='', personal_note=''):
    global current_identity, sw_major, api_inputs, call_inputs, mitigations
    api_inputs = call_inputs = ''
    set_step('RevisionNumber', 'run_quiet')
    revision = str(app.RevisionNumber())
    parts = revision.split('.')
    major = int(parts[0])
    sw_major = major
    version = str(major + 1992)
    build = '-'.join((re.sub('[^0-9A-Za-z_-]', '_', p) for p in parts[1:])) or '0'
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
            row = dict(id=part, status='failed', error='', files=[], app='SolidWorks', version=version, build=build, seconds=0, mitigations=mitigations)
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
                    set_step('model open')
                    import pythoncom
                    from win32com.client import VARIANT
                    errors = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
                    warnings = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
                    set_step('OpenDoc6', 'run_quiet')
                    model = app.OpenDoc6(str(part_file), swDocASSEMBLY if plan['extension'] == '.sldasm' else swDocPART, swOpenDocOptions_Silent + swOpenDocOptions_ReadOnly, '', errors, warnings)
                    if errors.value:
                        raise RuntimeError('SolidWorks OpenDoc6 error %s opening the drawing model' % errors.value)
                    set_step('GetTitle', 'run_quiet')
                    early.append(check(model, 'the drawing model could not be opened').GetTitle())
                    doc = new_document(app, template)
                    if doc is None:
                        raise TemplateError('Template could not be opened. Paths tried: ' + template)
                    log_line(folder, 'option', 'drawing template: ' + (template if template in BUILTIN_TEMPLATES else pathlib.Path(template).name))
                    set_step('ShowFeatureErrorDialog', 'run_quiet')
                    old_feature_errors = doc.ShowFeatureErrorDialog
                    set_step('ShowFeatureErrorDialog', 'run_quiet')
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
                            log_error(folder, exc)
                            reason = getattr(exc, 'strerror', '') or safe_error(exc)
                            row['error'] = (row['error'] + '; then ' if row['error'] else '') + 'removing the files failed: %s (%s)' % (reason, part + extension)
                            row.update(status='failed' if row['status'] == 'ok' else row['status'], files=[])
                            if private_run or part + '.pdf' in name_holds:
                                private_stuck.append(part + extension)
                row['seconds'] = round(time.perf_counter() - start, 4)
                write_results(folder, results)
                log_mitigations(folder)
        current_identity = 'setup'
        if any((r['status'] == 'skipped' and r['error'] == NO_PART for r in results)):
            log_line(folder, 'option', holds_text(run_dir))
        finish_name_choice(app, folder, results)
        counts = {}
        for r in results:
            counts[r['status']] = counts.get(r['status'], 0) + 1
        current_identity = 'setup'
        log_line(folder, 'summary', 'summary: ' + ' '.join(('%s=%d' % (k, counts.get(k, 0)) for k in ('ok', 'failed', 'not_scripted', 'skipped'))))
        log_line(folder, 'summary', readback_text())
        log_line(folder, 'summary', 'SolidWorks stamps the saving user in each file: not removable by the API')
        log_line(folder, 'summary', "SolidWorks also records its Windows temp folder (under your user profile) in each native file; we keep native files private and publish only STEP and files we've checked clean.")
        swept[:] = [True]
        for note in privacy_sweep(folder, sweep_expected(results)):
            log_line(folder, 'summary', note)
        archive = folder.parent / (folder.name + '.zip')
        zip_made = False if sweep_failed or private_stuck else make_zip(app, folder, results, archive)
        zip_error = folder.parent / (folder.name + '-zip-error.txt')
        if zip_error.exists():
            sweep_file(zip_error)
        desktop_copy = copy_to_desktop(folder, archive) if zip_made else None
        send = desktop_copy or (archive if zip_made else None)
        LAST_ZIP[:] = [archive] if zip_made else []
        LAST_SEND[:] = [send] if send else []
        LAST_FOLDER[:] = [folder]
        LAST_FINISH[:] = [finish_message(results, send or archive, zip_made, folder)]
        log_line(folder, 'summary', safe_error(Exception(finish_log_text(LAST_FINISH[0], send, desktop_copy, archive))))
    except Exception as exc:
        swept.clear()
        log_error(folder, exc)
        raise
    return results
if __name__ == '__main__':
    import win32com.client
    set_step('Dispatch')
    application = win32com.client.Dispatch('SldWorks.Application')
    set_step('Visible')
    application.Visible = True
    chosen = pathlib.Path(sys.argv[1]) if len(sys.argv) > 1 else newest_run(output_root())
    if chosen is None or not chosen.is_dir():
        print('No Fixture Builder run folder found. Pass the folder of an earlier run: python build_solidworks_drawings.py <folder>')
    else:
        try:
            run(application, chosen)
        except Exception as exc:
            print(scrubbed_traceback(exc), file=sys.stderr)
            raise SystemExit(1)
        if LAST_FINISH:
            print(LAST_FINISH[0])
            if not unattended():
                reveal_file(LAST_SEND[0] if LAST_SEND else LAST_FOLDER[0])
