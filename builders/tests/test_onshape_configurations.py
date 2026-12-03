"""Pinned configuration tables: these deliberately do not certify configured suppression."""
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
                self.assertIn('no suppressionConfigured or BTMSuppressionStateConfigured schema',
                              ROWS[recipe]['not_scripted'])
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
