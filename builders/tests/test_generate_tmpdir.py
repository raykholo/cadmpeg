"""generate.py runs every builder against its mock. The Onshape builder refuses an output folder inside the user's home,
so generation must still work when TMPDIR sits under the home folder (as it does on the fleet machines)."""
import os
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]


class GenerateWithTmpdirUnderHome(unittest.TestCase):
    def test_generation_succeeds_with_tmpdir_inside_a_fake_home(self):
        with tempfile.TemporaryDirectory(dir='/var/tmp' if os.path.isdir('/var/tmp') else None) as base:
            home = Path(base) / 'home' / 'alex'
            tmp = home / 'builds' / 'tmp'
            out = Path(base) / 'out'
            tmp.mkdir(parents=True)
            env = dict(os.environ, HOME=str(home), TMPDIR=str(tmp), USERPROFILE=str(home))
            proc = subprocess.run([sys.executable, str(ROOT / 'builders' / 'gen' / 'generate.py'), '--output-dir', str(out)],
                                  cwd=ROOT, env=env, capture_output=True, text=True, timeout=1800)
            self.assertEqual(proc.returncode, 0, proc.stderr[-2000:])
            self.assertNotIn('inside your home folder', proc.stderr)
            self.assertTrue((out / 'onshape' / 'build_onshape.py').is_file())


if __name__ == '__main__':
    unittest.main()
