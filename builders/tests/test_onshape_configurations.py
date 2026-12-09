"""Pinned configuration tables: these deliberately do not certify configured suppression."""
import json
from pathlib import Path
import unittest

from test_onshape_assemblies import ROWS, runtime, Application


class ConfigurationTables(unittest.TestCase):
    def test_a08_tables_and_suppression_intent(self):
        for recipe, active in (('A08a', 'master'), ('A08b', 'second')):
            with self.subTest(recipe=recipe):
                expected = {'configurationParameters': [{
                    'btType': 'BTMConfigurationParameterEnum-105',
                    'parameterId': 'model_state', 'parameterName': 'Model state',
                    'options': [
                        {'btType': 'BTMEnumOption-592', 'option': 'master', 'optionName': 'master'},
                        {'btType': 'BTMEnumOption-592', 'option': 'second', 'optionName': 'second'}],
                    'defaultValue': active}]}
                table = ROWS[recipe]['model_state_configuration']
                self.assertEqual(table['payload'], expected)
                self.assertEqual(table['suppressed_by_state'], {'master': [], 'second': ['ring']})
                self.assertEqual(runtime.model_state_configuration(ROWS[recipe]['ops']), table)
                reason = ROWS[recipe]['not_scripted']
                for phrase in ('BTMSuppressionStateConfigured-2598', 'no endpoint this builder drives writes',
                               'POST /modify suppressionStates', 'plain true/false'):
                    self.assertIn(phrase, reason)
                self.assertNotIn('Onshape has no', reason)
                names = json.loads((Path(__file__).parent / 'onshape_bttypes.json').read_text())['btTypes']
                for cited in ('BTMSuppressionStateConfigured-2598',
                              'BTMConfiguredValueByEnum-1923', 'BTMConfigurationParameterEnum-105'):
                    self.assertIn(cited, names)
                    self.assertIn(cited, reason)
                client = Application(ROWS[recipe])
                self.assertEqual(runtime.post_configuration(client, 'doc', 'work', 'element', expected), expected)
                self.assertEqual(client.log[-1], ('POST', '/elements/d/doc/w/work/e/element/configuration'))
                self.assertEqual(client.configurations, {'element': expected})

    def test_configuration_failure_is_not_success(self):
        client = Application(ROWS['A08a'])
        client.fail('configuration', status=400)
        with self.assertRaisesRegex(RuntimeError, 'configuration table failed \\(400\\)'):
            runtime.post_configuration(client, 'doc', 'work', 'element',
                                       ROWS['A08a']['model_state_configuration']['payload'])
        self.assertEqual(client.configurations, {})


class PartConfigurationTables(unittest.TestCase):
    def test_a26_proposals_and_insertion_boundary(self):
        specs = json.loads((Path(__file__).parent / 'onshape_featurespecs.json').read_text())
        self.assertEqual(specs['extrude']['depth']['kind'], 'quantity')
        for recipe, active, z in (('A26a', 'Tall', 12), ('A26b', 'Default', 10)):
            with self.subTest(recipe=recipe):
                row = ROWS[recipe]
                proposal = row['part_configuration']
                expected = {'btType': 'BTConfigurationUpdateCall-2933',
                            'currentConfiguration': [{'btType': 'BTMParameterEnum-145', 'enumName': 'ConfigInput_conf',
                                                      'parameterId': 'ConfigInput', 'value': active}],
                            'configurationParameters': [{
                    'btType': 'BTMConfigurationParameterEnum-105',
                    'parameterId': 'ConfigInput', 'parameterName': 'Block height', 'enumName': 'ConfigInput_conf',
                    'options': [
                        {'btType': 'BTMEnumOption-592', 'option': 'Default', 'optionName': 'Default'},
                        {'btType': 'BTMEnumOption-592', 'option': 'Tall', 'optionName': 'Tall'}],
                    'defaultValue': active}]}
                self.assertEqual(proposal, {
                    'recipe': 'P01a', 'values_mm': {'Default': 10, 'Tall': 12},
                    'payload': expected,
                    'depth_parameter': {'btType': 'BTMParameterQuantity-147',
                                        'parameterId': 'depth',
                                        'expression': '#ConfigInput == "Tall" ? 12 mm : 10 mm'}})
                self.assertEqual(runtime.part_configuration(row['ops']), proposal)
                client = Application(row)
                self.assertEqual(runtime.post_configuration(client, 'doc', 'work', 'element', expected), expected)
                self.assertEqual(client.log[-1], ('POST', '/elements/d/doc/w/work/e/element/configuration'))
                self.assertEqual(client.configurations, {'element': expected})
                self.assertEqual(row['ops'][1]['insert']['config'], active)
                self.assertEqual(row['ops'][2]['insert']['at'], [0, 0, z])
                self.assertNotIn('not_scripted', row)
                self.assertIn('configuration', runtime.parse_assembly(row['ops']))
