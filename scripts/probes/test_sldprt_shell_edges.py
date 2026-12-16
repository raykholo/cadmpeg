# SPDX-License-Identifier: Apache-2.0
"""Synthetic ownership witnesses for the shell-edge probe."""
import unittest

from sldprt_shell_edges import analyze


def geometry():
    return {
        'bodies': [{'id': 'body#2', 'kind': 'solid'}],
        'regions': [{'id': 'region#3', 'body': 'body#2'}],
        'shells': [{'id': 'shell#4', 'region': 'region#3'}],
        'faces': [{'id': 'face#5', 'shell': 'shell#4'}],
        'loops': [{'id': 'loop#6', 'face': 'face#5'}],
        'edges': [{'id': 'edge#7', 'ends': {'start': 'vertex#8', 'end': 'vertex#8'}}],
        'coedges': [{'id': 'coedge#9', 'edge': 'edge#7', 'owner_loop': 'loop#6'}],
    }


class WitnessTests(unittest.TestCase):
    def test_no_source_does_not_establish_stored_solid(self):
        counts = analyze(geometry(), None)
        self.assertEqual(counts['body-source:unresolved'], 1)
        self.assertEqual(counts['cause:source-unread'], 1)
        self.assertEqual(counts['ends:closed'], 1)
        self.assertEqual(counts['decoded:coedges'], 1)

    def test_dummy_partner_and_stored_sheet_are_independent_witnesses(self):
        nodes = [
            {'kind': 12, 'id': 2, 'xmt': 2, 'body_type': 3},
            {'kind': 16, 'id': 7, 'xmt': 7, 'halfedge': 9, 'curve': 1},
            {'kind': 17, 'xmt': 9, 'edge': 7, 'other': 10},
            {'kind': 17, 'xmt': 10, 'edge': 7, 'other': 9, 'loop': 1},
        ]
        counts = analyze(geometry(), nodes)
        self.assertEqual(counts['body-source:stored-type-3'], 1)
        self.assertEqual(counts['cause:partner-no-loop'], 1)
        self.assertEqual(counts['source-fins:2'], 1)
        self.assertEqual(counts['source-curve:null'], 1)


if __name__ == '__main__':
    unittest.main()
