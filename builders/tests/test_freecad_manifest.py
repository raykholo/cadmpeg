"""The saved FreeCAD fixture set generated/freecad-1.1.4: its manifest and files are consistent.

CI has no FreeCAD, so this cannot rebuild the models. It checks what the generator and generated/freecad/verify.py
recorded: every fixture file exists and is a valid archive, every row passed its check, every measured volume,
bounds and solid count meets the expected value in the row (within the manifest's own tolerances), no native file
carries a path outside the repository, and the recipes added in the "more fixtures" change are made or omitted with a reason.
"""
import json
import re
import unittest
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
SET = ROOT / 'generated' / 'freecad-1.1.4'

MORE_MADE = (
    ['X%02d' % n for n in range(2, 15)] + ['E01', 'E03', 'W01', 'F19', 'F20d', 'F22', 'F23', 'F28', 'F29', 'F30',
                                          'F32', 'F33', 'F34', 'F35', 'F37', 'N36c'])
MORE_OMITTED = {'W01h', 'F21c'}


class FreecadManifest(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.manifest = json.loads((SET / 'manifest.json').read_text())
        cls.rows = cls.manifest['fixtures']
        cls.tol = cls.manifest['tolerance']

    def test_every_row_has_a_valid_file_and_passed(self):
        ids = [r['id'] for r in self.rows]
        self.assertEqual(len(ids), len(set(ids)))
        for r in self.rows:
            path = SET / r['file']
            self.assertTrue(path.is_file(), r['id'])
            with zipfile.ZipFile(path) as z:
                self.assertIsNone(z.testzip(), r['id'])
            self.assertEqual(r['check'], 'pass', r['id'])
        self.assertEqual({p.name for p in SET.glob('*.FCStd')}, {r['file'] for r in self.rows})

    def test_measured_meets_expected(self):
        for r in self.rows:
            want, got = r['expected'], r['measured']
            v = want.get('volume_mm3')
            if v is not None:
                self.assertLessEqual(abs(got['volume_mm3'] - v), abs(v) * self.tol['volume_rel'], r['id'])
            for i, row in enumerate(want.get('bbox_mm') or []):
                for j, x in enumerate(row):
                    if x is not None:
                        self.assertLessEqual(abs(got['bbox_mm'][i][j] - x), self.tol['length_mm'], r['id'])
            for j, x in enumerate(want.get('size') or []):
                if x is not None:
                    size = got['bbox_mm'][1][j] - got['bbox_mm'][0][j]
                    self.assertLessEqual(abs(size - x), self.tol['length_mm'], r['id'])
            for key in ('solids', 'visible_bodies'):
                if key in want:
                    self.assertEqual(got[key], want[key], r['id'])
            for s in got.get('sketches', []):
                self.assertEqual(s['dof'], 0, r['id'])

    def test_more_fixtures_are_made_or_omitted_with_a_reason(self):
        made = {r['id'] for r in self.rows}
        omitted = {n['recipe']: n['reason'] for n in self.manifest['not_made']}
        for name in MORE_MADE:
            self.assertTrue(any(i == name or (i.startswith(name) and len(name) == 3) for i in made), name)
        for name in MORE_OMITTED:
            self.assertTrue(omitted.get(name), name)
            self.assertFalse(any(i == name for i in made), name)
        for n in omitted:
            self.assertFalse(any(i == n or i.startswith(n) and re.fullmatch(r'[A-Z]\d\d', n) for i in made), n)

    def test_no_native_file_names_a_local_path(self):
        pattern = re.compile(rb'/home/|/var/mnt|/Users/|[A-Za-z]:\\\\Users|' + b'au' + b'rora|inland')
        for path in sorted(SET.glob('*.FCStd')):
            with zipfile.ZipFile(path) as z:
                for name in z.namelist():
                    self.assertIsNone(pattern.search(z.read(name)), path.name + ':' + name)


if __name__ == '__main__':
    unittest.main()
