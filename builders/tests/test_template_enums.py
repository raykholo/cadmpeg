"""Regression tests for real API enum boundaries and filesystem template discovery."""
from builders.gen.emit_solidworks import BUILDER_VERSION
import json
import os
from pathlib import Path
import sys
import tempfile
import unittest
from unittest.mock import patch

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT))
from builders.gen import emit_solidworks
from builders.mock import solidworks_com as sw, inventor_com as iv, fusion_api as fu
from test_solidworks import runtime, lint_vba


class TemplateTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory(dir=os.environ['TMPDIR'])
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        self.scope, self.artifacts = runtime({'recipes': [{'id': 'T', 'scripted': True, 'variants': {'a': {'ops': []}}}]})
        self.scope['DESIGNS'] = [{'id': 'T', 'ops': [], 'scripted': True}]
        self.app = sw.Application(revision='31.5.0')
        self.app.string_preferences = {6: '', 8: '', 9: '', 10: ''}
        self.app.install_path = str(self.root / 'SolidWorks' / 'sldworks.exe')
        self.language = self.root / 'SolidWorks' / 'lang' / 'english'
        resolve = self.scope['resolve_template']

        def lookup(app, kind):
            self.scope['template_cache'].clear()          # the answer is kept once per run; these tests change the machine between lookups
            return resolve(app, kind)
        self.lookup = lookup

    def file(self, path):
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text('template')
        return str(path)

    def test_shared_documented_ids_and_vba_structure(self):
        expected = {'swInputDimValOnCreate': 10, 'swShowErrorsEveryRebuild': 77,
                    'swRebuildActiveDoc': 2, 'swWarnSaveUpdateErrors': 329,
                    'swRebuildErrorAction': 306, 'swContinueResponse_Stop': 1, 'swDefaultTemplatePart': 8, 'swDefaultTemplateAssembly': 9,
                    'swDefaultTemplateDrawing': 10, 'swFileLocationsDocumentTemplates': 6}
        # Round 4 (sheet metal): each value must equal the mock's independent enum table.
        round4 = {'swSolidBody': ('swBodyType_e', 'swSolidBody'), 'swFmEdgeFlange': ('swFeatureNameID_e', 'swFmEdgeFlange'),
                  'swBendAllowanceKFactor': ('swBendAllowanceTypes_e', 'swBendAllowanceKFactor'),
                  'swSheetMetalReliefRectangular': ('swSheetMetalReliefTypes_e', 'swSheetMetalReliefRectangular'),
                  'swSheetMetalReliefObround': ('swSheetMetalReliefTypes_e', 'swSheetMetalReliefObround'),
                  # Round 23: the relief type of the Help example's base flange call (swSheetMetalReliefTypes_e Tear 2).
                  'swSheetMetalReliefTear': ('swSheetMetalReliefTypes_e', 'swSheetMetalReliefTear'),
                  'swReliefTearTypeRip': ('swReliefTearTypes_e', 'swReliefTearTypeRip'),
                  'swFlangePositionTypeMaterialInside': ('swFlangePositionTypes_e', 'swFlangePositionTypeMaterialInside'),
                  'swFlangePositionTypeMaterialOutside': ('swFlangePositionTypes_e', 'swFlangePositionTypeMaterialOutside'),
                  'swFlangeDimTypeOuterVirtualSharp': ('swFlangeDimTypes_e', 'swFlangeDimTypeOuterVirtualSharp'),
                  'swFlangeDimTypeInnerVirtualSharp': ('swFlangeDimTypes_e', 'swFlangeDimTypeInnerVirtualSharp'),
                  'swFlangeOffsetBlind': ('swFlangeOffsetTypes_e', 'swFlangeOffsetBlind'),
                  'swHemTypeOpen': ('swHemTypes_e', 'swHemTypeOpen'), 'swHemTypeClosed': ('swHemTypes_e', 'swHemTypeClosed'),
                  'swHemPositionTypeInside': ('swHemPositionTypes_e', 'swHemPositionTypeInside'),
                  'swBreakCornerTypeFillet': ('swBreakCornerTypes_e', 'swBreakCornerTypeFillet'),
                  'swSuppressionChangeOk': ('swSuppressionError_e', 'swSuppressionChangeOk'), 'swThisConfiguration': ('swInConfigurationOpts_e', 'swThisConfiguration'), 'swAddMateError_NoError': ('swAddMateError_e', 'swAddMateError_NoError'),
                  # Round 5
                  'swFmFillet': ('swFeatureNameID_e', 'swFmFillet'), 'swFmBaseFlange': ('swFeatureNameID_e', 'swFmBaseFlange'),
                  'swFmCornerRelief': ('swFeatureNameID_e', 'swFmCornerRelief'), 'swFmSweep': ('swFeatureNameID_e', 'swFmSweep'),  # round 13
                  'swFmVarFillet': ('swFeatureNameID_e', 'swFmVarFillet'),  # round 15
                  'swFeatureFilletType_VariableRadius': ('swFeatureFilletType_e', 'swFeatureFilletType_VariableRadius'),
                  'swCornerReliefBendType_TwoBend': ('swCornerReliefBendType_e', 'swCornerReliefBendType_TwoBend'),
                  'swCornerCircularRelief': ('swCornerReliefType_e', 'swCornerCircularRelief'),
                  'swCornerSquareRelief': ('swCornerReliefType_e', 'swCornerSquareRelief'),
                  'swCornerTearRelief': ('swCornerReliefType_e', 'swCornerTearRelief'),
                  'swEndCondBlind': ('swEndConditions_e', 'swEndCondBlind'),
                  'swChamferAngleDistance': ('swChamferType_e', 'swChamferAngleDistance'),
                  # W03 vertex chamfer and W04 Wrap
                  'swChamferVertex': ('swChamferType_e', 'swChamferVertex'),
                  'swWrapSketchType_Emboss': ('swWrapSketchType_e', 'swWrapSketchType_Emboss'),
                  'swWrapSketchType_Engrave': ('swWrapSketchType_e', 'swWrapSketchType_Engrave'),
                  'swWrapMethods_Analytical': ('swWrapMethods_e', 'swWrapMethods_Analytical'),
                  # W05 Insert Part
                  'swInsertPartImportSolids': ('swInsertPartOptions_e', 'swInsertPartImportSolids'),
                  'swInsertPartBreakLink': ('swInsertPartOptions_e', 'swInsertPartBreakLink'),
                  # Round 6
                  'swMateTANGENT': ('swMateType_e', 'swMateTANGENT'),
                  'swMateAlignALIGNED': ('swMateAlign_e', 'swMateAlignALIGNED'),
                  'swMateAlignANTI_ALIGNED': ('swMateAlign_e', 'swMateAlignANTI_ALIGNED'),
                  'swComponentHidden': ('swComponentVisibilityState_e', 'swComponentHidden'),
                  'swComponentVisible': ('swComponentVisibilityState_e', 'swComponentVisible'),
                  'swSpecifyDisplayState': ('swDisplayStateOpts_e', 'swSpecifyDisplayState'),
                  'swDocASSEMBLY': ('swDocumentTypes_e', 'swDocASSEMBLY'),
                  'swOpenDocOptions_Silent': ('swOpenDocOptions_e', 'swOpenDocOptions_Silent'),
                  # Round 7
                  'swDocPART': ('swDocumentTypes_e', 'swDocPART'),
                  'swViewEntityType_Edge': ('swViewEntityType_e', 'swViewEntityType_Edge'),
                  'swViewEntityType_SilhouetteEdge': ('swViewEntityType_e', 'swViewEntityType_SilhouetteEdge'),
                  'swDxfVersion': ('swUserPreferenceIntegerValue_e', 'swDxfVersion'),
                  'swDxfFormat_R2000': ('swDxfFormat_e', 'swDxfFormat_R2000'),
                  # Round 8
                  'swCornerReliefError_InvalidBody': ('swCornerReliefError_e', 'swCornerReliefError_InvalidBody'),
                  'swMateDISTANCE': ('swMateType_e', 'swMateDISTANCE'),
                  'swAddMateError_ErrorUknown': ('swAddMateError_e', 'swAddMateError_ErrorUknown'),
                  # Round 9
                  'swHelixDefinedBy_PitchAndRevolution': ('swHelixDefinedBy_e', 'swHelixDefinedBy_PitchAndRevolution'),
                  'swHelixDefinedBy_HeightAndRevolution': ('swHelixDefinedBy_e', 'swHelixDefinedBy_HeightAndRevolution'),
                  'swHelixDefinedBy_HeightAndPitch': ('swHelixDefinedBy_e', 'swHelixDefinedBy_HeightAndPitch'),
                  'swHelixDefinedBy_Spiral': ('swHelixDefinedBy_e', 'swHelixDefinedBy_Spiral'),
                  'swRefPlaneReferenceConstraint_Perpendicular': ('swRefPlaneReferenceConstraints_e', 'swRefPlaneReferenceConstraint_Perpendicular'),
                  'swRefPlaneReferenceConstraint_Coincident': ('swRefPlaneReferenceConstraints_e', 'swRefPlaneReferenceConstraint_Coincident'),
                  # Round 11
                  'swVariablePitchHelixRegionParameter_Revolution': ('swVariablePitchHelixRegionParameter_e', 'swVariablePitchHelixRegionParameter_Revolution'),
                  'swVariablePitchHelixRegionParameter_Pitch': ('swVariablePitchHelixRegionParameter_e', 'swVariablePitchHelixRegionParameter_Pitch'),
                  'swVariablePitchHelixRegionParameter_Height': ('swVariablePitchHelixRegionParameter_e', 'swVariablePitchHelixRegionParameter_Height'),
                  'swVariablePitchHelixRegionParameter_Diameter': ('swVariablePitchHelixRegionParameter_e', 'swVariablePitchHelixRegionParameter_Diameter'),
                  # Round 19
                  'swMateCOINCIDENT': ('swMateType_e', 'swMateCOINCIDENT'), 'swMateANGLE': ('swMateType_e', 'swMateANGLE'),
                  'swMateAlignCLOSEST': ('swMateAlign_e', 'swMateAlignCLOSEST'),
                  'swSuppressFeature': ('swFeatureSuppressionAction_e', 'swSuppressFeature'),
                  # Round 23: the temporary Concentric mate of A24 (swMateType_e Concentric 1)
                  'swMateCONCENTRIC': ('swMateType_e', 'swMateCONCENTRIC'),
                  # Round 10
                  'swRefPlaneReferenceConstraint_OptionOriginOnCurve': ('swRefPlaneReferenceConstraints_e', 'swRefPlaneReferenceConstraint_OptionOriginOnCurve'),
                  # Round 19b
                  'swComponentRigidSolving': ('swComponentSolvingOption_e', 'swComponentRigidSolving'),
                  'swComponentFlexibleSolving': ('swComponentSolvingOption_e', 'swComponentFlexibleSolving'),
                  'swComponentFullyResolved': ('swComponentSuppressionState_e', 'swComponentFullyResolved'),
                  'swSetValue_InThisConfiguration': ('swSetValueInConfiguration_e', 'swSetValue_InThisConfiguration'),
                  'swSetValue_InSpecificConfigurations': ('swSetValueInConfiguration_e', 'swSetValue_InSpecificConfigurations'),
                  'swMirrorNameSuffix': ('swMirrorComponentNameModifier_e', 'swMirrorNameSuffix'),
                  'swMirrorNameCustom': ('swMirrorComponentNameModifier_e', 'swMirrorNameCustom'),
                  'swFmLocalLPattern': ('swFeatureNameID_e', 'swFmLocalLPattern'),
                  'swFmLocalCirPattern': ('swFeatureNameID_e', 'swFmLocalCirPattern'),
                  # Round 22
                  'swDragTransformTranslation': ('swDragOperatorTransformType', 'swDragTransformTranslation'),
                  'swDragModeMinimumMove': ('swDragOperatorDragMode', 'swDragModeMinimumMove'),
                  # Round 28: the delete that cleans up a mirror try (swDeleteSelectionOptions_e Children 1, Absorbed 2)
                  'swDelete_Children': ('swDeleteSelectionOptions_e', 'swDelete_Children'),
                  'swDelete_Absorbed': ('swDeleteSelectionOptions_e', 'swDelete_Absorbed')}
        for name, source in round4.items():
            expected[name] = sw.ENUMS[source[0]][source[1]]
        self.assertEqual(emit_solidworks.SW_CONSTANTS, expected)
        vb = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        lint_vba(vb)
        for name, value in expected.items():
            self.assertEqual(self.scope[name], value)
            self.assertIn('Private Const %s As Long = %d' % (name, value), vb)
        for kind in ('PART', 'ASSEMBLY', 'DRAWING'):
            self.assertIn('Private Const TEMPLATE_%s As String = ""' % kind, vb)
            self.assertEqual(self.scope['TEMPLATE_' + kind], '')
        for fragment in ('app.GetExecutablePath()', 'app.GetCurrentLanguage()',
                         'swFileLocationsDocumentTemplates', '"Tutorial"', '"Paths tried: "'):
            self.assertIn(fragment, vb)
        self.assertNotIn('IIf(IsAssembly(index), 2, 1)', vb)

    def test_each_default_and_override(self):
        for kind, key in (('part', 8), ('assembly', 9), ('drawing', 10)):
            with self.subTest(kind=kind):
                default = self.file(self.root / (kind + '.default'))
                self.app.string_preferences[key] = default
                self.assertEqual(self.lookup(self.app, kind), default)
                self.assertEqual(self.app.calls[-1], ('GetUserPreferenceStringValue', key))
                override = self.file(self.root / (kind + '.override'))
                self.scope['TEMPLATE_' + kind.upper()] = override
                self.assertEqual(self.lookup(self.app, kind), override)
                self.scope['TEMPLATE_' + kind.upper()] = str(self.root / 'missing override')
                self.assertEqual(self.lookup(self.app, kind), default)

    def test_folder_order_canonical_then_wildcard_then_language_and_tutorial(self):
        for kind, key, name in (('part', 8, 'part.prtdot'), ('assembly', 9, 'assem.asmdot'),
                                ('drawing', 10, 'drawing.drwdot')):
            with self.subTest(kind=kind):
                folders = [self.root / kind / 'first folder', self.root / kind / 'second']
                self.app.string_preferences[key] = str(self.root / 'stale default')
                self.app.string_preferences[6] = ' ; %s ; ; %s ;' % tuple(folders)
                second = Path(self.file(folders[1] / name))
                wildcard = Path(self.file(folders[0] / ('custom' + Path(name).suffix)))
                canonical = Path(self.file(folders[0] / name))
                tutorial = Path(self.file(self.language / 'Tutorial' / name))
                language = Path(self.file(self.language / name))
                for expected in (canonical, wildcard, second, language, tutorial):
                    self.assertEqual(self.lookup(self.app, kind), str(expected))
                    expected.unlink()
                # A wildcard in Tutorial also works with no configured folders.
                self.app.string_preferences[6] = ''
                custom = self.file(self.language / 'Tutorial' / ('localized' + Path(name).suffix))
                self.assertEqual(self.lookup(self.app, kind), custom)
                Path(custom).unlink()

    def test_directory_does_not_count_as_template(self):
        directory = self.root / 'part.prtdot'
        directory.mkdir()
        self.app.string_preferences[8] = str(directory)
        fallback = self.file(self.language / 'part.prtdot')
        self.assertEqual(self.lookup(self.app, 'part'), fallback)

    def test_missing_templates_stop_the_run_at_once_with_what_to_do(self):
        # 2026.12.02.1: nothing on disk and SolidWorks' own new document gives nothing either: the run stops before anything is built.
        override = str(self.root / 'custom templates' / 'override.prtdot')
        self.scope['TEMPLATE_PART'] = override
        self.app.string_preferences.update({8: str(self.root / 'missing default.prtdot'), 6: ';'.join(map(str, [self.root / 'folder one', self.root / 'folder two']))})
        self.app.no_builtin_documents = True
        with patch.dict(sys.modules, sw.install_pywin32()):
            with self.assertRaises(self.scope['TemplateError']) as caught:
                self.scope['run'](self.app, self.root / 'output')
        self.assertEqual(str(caught.exception), 'SolidWorks has no part template installed: run the SolidWorks installer > Modify and add templates')
        self.assertFalse(any(c[0] == 'NewDocument' and c[1] for c in self.app.calls))          # no document from a template file
        self.assertEqual(list((self.root / 'output').glob('*')) if (self.root / 'output').exists() else [], [])

    def test_regression_wrong_part_id_fails_before_new_document(self):
        self.scope['swDefaultTemplatePart'] = 1
        with patch.dict(sys.modules, sw.install_pywin32()):
            row = self.scope['run'](self.app, self.root / 'output')[0]
        self.assertEqual(row['status'], 'failed')
        self.assertIn('unknown swUserPreferenceStringValue_e value: 1', row['error'])
        self.assertFalse(any(c[0] == 'NewDocument' and c[1] for c in self.app.calls))


class EnumBoundaryTests(unittest.TestCase):
    def test_all_tables_reject_unknown_values_and_wrong_types(self):
        for mock in (sw, iv, fu):
            for group, members in mock.ENUMS.items():
                with self.subTest(app=mock.__name__, enum=group):
                    for value in members.values():
                        mock.validate_enum(group, value)
                    for bad in (-98765, 987654321, '1', True, None):
                        with self.assertRaises(ValueError):
                            mock.validate_enum(group, bad)

    def test_every_solidworks_enum_argument_is_validated(self):
        app = sw.Application()
        for method, parameters in sw.ENUM_ARGUMENTS.items():
            args = [None] * (max(parameters) + 1)
            for index, group in parameters.items():
                args[index] = next(iter(sw.ENUMS[group].values()))
            if method == 'SetUserPreferenceIntegerValue':
                args.append(214)
            app.record(method, *args)
            for index in parameters:
                with self.subTest(method=method, position=index):
                    corrupted = args.copy()
                    corrupted[index] = 987654321
                    with self.assertRaises(ValueError):
                        app.record(method, *corrupted)
        for bad in (0, 1, 2):
            with self.assertRaises(ValueError):
                app.GetUserPreferenceStringValue(bad)
        with self.assertRaises(ValueError):
            app.OpenDoc6('unused', 12290, 1, '', sw.Variant(16387, 0), sw.Variant(16387, 0))
        with self.assertRaises(ValueError):
            sw.Document(app).Extension.SelectByRay(0, 0, 0, 0, 0, 1, .1, 999, False, 0, 0)

    def test_every_inventor_feature_enum_argument_is_validated(self):
        app = iv.Application()
        for method, parameters in iv.ENUM_ARGUMENTS.items():
            collection, member = method.split('.')
            args = [None] * iv.METHODS[collection][member]
            for index, group in parameters.items():
                args[index] = next(iter(iv.ENUMS[group].values()))
            call = getattr(iv.Methods(app, collection), member)
            call(*args)
            for index in parameters:
                with self.subTest(method=method, position=index):
                    corrupted = args.copy()
                    corrupted[index] = 987654321
                    with self.assertRaises(ValueError):
                        call(*corrupted)
        for kind in (12290, 12291, 12292):
            template = app.FileManager.GetTemplateFile(kind)
            app.Documents.Add(kind, template, True)
            self.assertIn(('FileManager.GetTemplateFile', kind, 8961), app.calls)
        for bad in (1, 8, 999):
            with self.assertRaises(ValueError):
                app.FileManager.GetTemplateFile(bad)
            with self.assertRaises(ValueError):
                app.Documents.Add(bad, 'template', True)
        for call in (lambda: iv.Definition(app, 'Extrude', ()).SetDistanceExtent(1, 1),
                     lambda: iv.Definition(app, 'CutFeatures', ()).SetThroughAllExtent(1),
                     lambda: setattr(iv.Definition(app, 'Face', ()), 'Direction', 1),
                     lambda: setattr(iv.Settings(app, 'Style'), 'CornerReliefShape', 1),
                     lambda: setattr(app.TransientObjects.CreateTranslationContext(), 'Type', 1)):
            with self.assertRaises(ValueError):
                call()

    def test_fusion_rejects_unknown_enums_at_api_boundaries(self):
        api, app, design, log = fu.make_api()
        self.assertEqual(api.fusion.FeatureOperations.NewBodyFeatureOperation, 3)
        self.assertEqual(api.fusion.FeatureOperations.JoinFeatureOperation, 0)
        self.assertEqual(api.core.DocumentTypes.FusionDesignDocumentType, 0)
        calls = [lambda: app.documents.add(999),
                 lambda: setattr(design, 'designType', 999),
                 lambda: setattr(design.unitsManager, 'distanceDisplayUnits', 999),
                 lambda: fu.Sketch(log, 'XY').dimension(None, None, 999, None),
                 lambda: fu.FeatureCollection(log, 'extrude').createInput(None, 999),
                 lambda: fu.FeatureCollection(log, 'revolve').createInput(None, None, 999),
                 lambda: fu.FeatureCollection(log, 'rectangularPattern').createInput(None, None, 2, 1, 999),
                 lambda: fu.Input(log).setOneSideExtent('10 mm', 999),
                 lambda: fu.Input(log).setAllExtent(999),
                 lambda: setattr(fu.Recorded(log, 'fillet'), 'continuity', 999),
                 lambda: fu.Body().getPhysicalProperties(999)]
        for method, arity in (('setAsRevoluteJointMotion', 1), ('setAsSliderJointMotion', 1),
                              ('setAsCylindricalJointMotion', 1), ('setAsPlanarJointMotion', 1),
                              ('setAsPinSlotJointMotion', 2), ('setAsBallJointMotion', 2)):
            for position in range(arity):
                args = [0] * arity
                args[position] = 999
                calls.append(lambda method=method, args=args: getattr(fu.Input(log), method)(*args))
        for call in calls:
            with self.assertRaises(ValueError):
                call()


if __name__ == '__main__':
    unittest.main()
