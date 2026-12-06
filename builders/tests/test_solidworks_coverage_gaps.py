"""Corner relief coverage must include build and rejecting read-back, on its supported release."""
from unittest.mock import patch

from builders.mock import solidworks_com as sw
from builders.tests.test_solidworks_round4 import Round4Base

CORNERS = tuple('S03' + v for v in 'abcdef') + ('S05a',)


class CornerCoverage(Round4Base):
    def test_supported_release_checks_every_corner_before_saving(self):
        rows, app, entries = self.build(CORNERS, '30.0.0', multi_edge_flange_exact=False)
        self.assertEqual(set(rows), set(CORNERS))
        for identity, row in rows.items():
            self.assertEqual(row['status'], 'ok', row)
            self.assertTrue(any(e['recipe'] == identity and 'body_count=1' in e['Err.Description']
                                for e in entries))
            design = next(d for d in self.designs if d['id'] == identity)
            self.assertEqual(design['expect']['body_count'], 1)
            for member in ('bbox', 'solidworks_sheet'):
                self.assertIn(member, design['expect'])
            index = self.designs.index(design)
            macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
            verify = macro.split('Private Sub VerifyDesign(', 1)[1].split('End Sub', 1)[0]
            case = verify.split('Case %d\n' % index, 1)[1].split('Case ', 1)[0]
            self.assertIn('ExpectBodyCount 1', case)
            if 'volume' in design['expect']:
                self.assertIn('ExpectVolume ', case)
            self.assertIn('ExpectBound ', case)

    def test_extra_body_is_rejected(self):
        original = self.scope['verify_expect']

        def verify(doc, expect):
            bodies = self.scope['solid_bodies']
            with patch.dict(self.scope, solid_bodies=lambda model: bodies(model) * 2):
                return original(doc, expect)
        with patch.dict(self.scope, verify_expect=verify):
            rows, _, _ = self.build(('S03a',), '30.0.0')
        self.assertEqual(rows['S03a']['status'], 'failed')
        self.assertIn('body_count 2, expected 1', rows['S03a']['error'])
