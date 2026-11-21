"""Client contract checks with an in-memory HTTPS stand-in (no fleet access)."""
import contextlib
import importlib.machinery
import io
import json
import os
from pathlib import Path
import tempfile
import unittest
from unittest.mock import patch
import urllib.error

client = importlib.machinery.SourceFileLoader(
    "report_read", str(Path(__file__).resolve().parents[1] / "report-read")
).load_module()


class ReportRead(unittest.TestCase):
    def setUp(self):
        self.folder = tempfile.TemporaryDirectory()
        self.addCleanup(self.folder.cleanup)
        home = Path(self.folder.name)
        (home / ".secrets").mkdir()
        (home / ".secrets/fixtures-report-reader-token").write_text("a" * 64 + "\n")
        (home / ".config/fixture-portal").mkdir(parents=True)
        (home / ".config/fixture-portal/admin-url").write_text("https://fixtures.example:8443/admin/" + "b" * 64)
        self.env = patch.dict(os.environ, {"HOME": str(home)}, clear=True)
        self.env.start()
        self.addCleanup(self.env.stop)
        self.row = {"id": "abcd000000000000", "status": "new", "deleted": False, "signature": "decoder stage", "group_counts": []}

    def run_client(self, args, result=None, error=None):
        seen = []
        def open_request(req, timeout):
            seen.append(req)
            if error:
                raise error
            return contextlib.closing(io.BytesIO(json.dumps(result or self.row).encode()))
        out, err = io.StringIO(), io.StringIO()
        with patch.object(client.urllib.request.OpenerDirector, "open", side_effect=open_request), patch("sys.argv", ["report-read"] + args), contextlib.redirect_stdout(out), contextlib.redirect_stderr(err):
            code = client.main()
        return code, out.getvalue(), err.getvalue(), seen

    def test_json_auth_origin_and_named_agent(self):
        code, out, err, seen = self.run_client(["abcd", "--json"])
        self.assertEqual(code, 0)
        self.assertEqual(json.loads(out), self.row)
        self.assertEqual(seen[0].full_url, "https://fixtures.example:8443/api/reports/abcd?")
        self.assertEqual(seen[0].get_header("Authorization"), "Bearer " + "a" * 64)
        self.assertEqual(seen[0].get_header("User-agent"), "fixtures-report-read/1.0")
        self.assertNotIn("a" * 64, out + err)
        self.assertNotIn("b" * 64, seen[0].full_url)

    def test_list_and_personal_summary(self):
        row = dict(self.row, deleted=True, discord_user_id="123")
        code, out, err, seen = self.run_client(["--list", "--status", "new", "--limit", "2", "--personal"], {"reports": [row]})
        self.assertEqual(code, 0)
        self.assertIn("DELETED", out)
        self.assertIn("discord_user_id: 123", out)
        self.assertIn("personal=1", seen[0].full_url)
        self.assertIn("limit=2", seen[0].full_url)
        self.assertIn("status=new", seen[0].full_url)

    def test_http_errors_fail_without_token_or_body(self):
        for status in (404, 409, 429):
            code, out, err, _ = self.run_client(["abcd"], error=urllib.error.HTTPError("https://fixtures.example", status, "secret body", {}, None))
            self.assertEqual(code, 1)
            self.assertEqual(out, "")
            self.assertIn(str(status), err)
            self.assertNotIn("secret body", err)

    def test_redirects_disabled(self):
        # Exercise the installed redirect handler rather than a mock of it.
        with patch.object(client.urllib.request, "build_opener", wraps=client.urllib.request.build_opener) as build:
            self.run_client(["abcd"])
            handler = build.call_args.args[0]
            self.assertIsNone(handler.redirect_request(None, None, 302, "", {}, "https://elsewhere.example"))


if __name__ == "__main__":
    unittest.main()
