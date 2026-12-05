"""Every typed object the Onshape builder posts names a type the public API defines."""
import json
import re
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]


class BtTypeTest(unittest.TestCase):
    def test_every_bttype_literal_is_a_public_api_type(self):
        known = set(json.loads((ROOT / "tests" / "onshape_bttypes.json").read_text())["btTypes"])
        used = set()
        for path in (ROOT / "gen" / "onshape_runtime.py", ROOT / "onshape_browser" / "onshape_browser.py"):
            used |= set(re.findall(r'"(BT[A-Za-z0-9]+-[0-9]+)"', path.read_text()))
        self.assertTrue(used)
        self.assertEqual(sorted(used - known), [])


if __name__ == "__main__":
    unittest.main()
