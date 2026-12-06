"""Mock tests: a fake page stands in for the signed-in onshape.com tab. No network, no account."""
import json
import tempfile
import unittest
import urllib.parse
import zipfile
from pathlib import Path

import onshape_browser as ob
from browser_mock import Application

def setUpModule():
    from unittest.mock import patch
    global output_guard
    output_guard = patch.object(ob.runtime, "require_output_outside_profile")
    output_guard.start()


def tearDownModule():
    output_guard.stop()


MID = "a" * 24


class Clock:
    def __init__(self):
        self.now, self.slept = 0.0, []

    def __call__(self):
        return self.now

    def sleep(self, s):
        self.slept.append(round(s, 3))
        self.now += s


class FakePage:
    """Answers the builder's requests from the recording mock, plus the reads a bundle fetch makes."""

    def __init__(self, design, throttle_at=None, retry_after_at=None):
        self.app = Application(design)
        self.design = design
        self.requests = []
        self.throttle_at, self.retry_after_at = throttle_at, retry_after_at
        self.features = []
        self.url = ob.ORIGIN + "/documents"

    def evaluate(self, js, args):
        assert js is ob.FETCH_JS
        self.requests.append(args)
        n = len(self.requests)
        if n == self.throttle_at:
            return {"status": 429, "text": "slow down", "retryAfter": "54000"}
        parsed = urllib.parse.urlparse(args["url"])
        assert parsed.path.startswith(ob.runtime.API)
        path = parsed.path[len(ob.runtime.API):]
        status, out = self.answer(args["method"], path, args["body"], args["accept"])
        text = out if isinstance(out, str) else json.dumps(out)
        return {"status": status, "text": text, "retryAfter": "60" if n == self.retry_after_at else None}

    def answer(self, method, path, body, accept):
        if path == "/x":
            return 200, {}
        if path.endswith("/currentmicroversion"):
            return 200, {"microversion": MID}
        if path.endswith("/elements") and method == "GET":
            return 200, [{"id": self.features_element, "elementType": "PARTSTUDIO", "name": "P01a"}]
        if "/m/" in path and path.endswith("/features"):
            return 200, {"features": [dict(f, featureId="F%d" % i) for i, f in enumerate(self.features)]}
        if path.endswith("/bodydetails"):
            return 200, {"bodies": [{"id": "solid", "type": "SOLID", "faces": [], "edges": []}]}
        if path.endswith("/configuration"):
            return 404, {"message": "none"}
        if path.endswith("/variables"):
            return 200, []
        if path.endswith("/export/step"):
            return 200, {"id": "T1", "requestState": "ACTIVE"}
        if path.startswith("/translations/"):
            return 200, {"id": "T1", "requestState": "DONE", "resultExternalDataIds": ["X1"]}
        if "/externaldata/" in path:
            assert accept == "*/*"
            return 200, "ISO-10303-21;\nEND-ISO-10303-21;\n"
        if path.endswith("/sketches"):
            return 200, {"sketches": []}
        if "/m/" in path and path.endswith("/featurescript"):
            return 200, {"result": {"bodies": [{"id": "solid", "type": "SOLID", "faces": [], "edges": []}]}}
        if path.startswith("/documents/") and method == "GET" and path.count("/") == 2:
            return 200, {"name": "Fixture Builder", "id": path.rsplit("/", 1)[1]}
        if path.endswith("/features") and method == "POST":
            self.features.append(body["feature"])
            self.features_element = path.split("/e/")[1].split("/")[0]
        return self.app.call(method, path, None, body)


def p01a():
    return next(d for d in ob.runtime.DESIGNS if d["id"] == "P01a")


def client_for(page, clock, max_calls=150):
    return ob.BrowserClient(page, max_calls, sleep=clock.sleep, clock=clock, log=lambda *_: None)


class BundleTest(unittest.TestCase):
    def test_standalone_member_bytes_match_legacy_writer(self):
        import hashlib
        page = FakePage(p01a())
        page.features_element = "E"
        page.features = [{"featureType": "extrude"}]
        with tempfile.TemporaryDirectory() as directory:
            out = Path(directory) / "bundle.zip"
            ob.fetch_bundle(client_for(page, Clock()), "D", "W", "E", out)
            with zipfile.ZipFile(out) as z:
                members = {n: z.read(n).decode() for n in z.namelist()}
            manifest = json.loads(members["manifest.json"])
            manifest.pop("fetched_at")
            members["manifest.json"] = json.dumps(manifest, sort_keys=True)
            # Legacy writer's complete member bytes, excluding only the fetch timestamp and the dropped
            # featurescript-final member (with its source entry and one fewer call).
            self.assertNotIn("partstudios/E/featurescript-final.json", members)
            self.assertEqual(hashlib.sha256(json.dumps(members, sort_keys=True).encode()).hexdigest(),
                             "1428e8c7f99d38c472c495ec59df332ba0138266221f465548efc71ba1368b12")

    def test_assembly_bundle_deduplicates_studios_and_records_external_references(self):
        page = FakePage(p01a())
        page.features_element = "P"
        page.features = [{"featureType": "extrude"}]
        original = page.answer
        def answer(method, path, body, accept):
            if path.endswith("/elements"):
                return 200, [{"id": e, "elementType": kind, "name": e}
                             for e, kind in [("A", "ASSEMBLY"), ("S", "ASSEMBLY"), ("P", "PARTSTUDIO")]]
            if path.startswith("/assemblies/"):
                return page.app.call(method, path, body=body)
            return original(method, path, body, accept)
        page.answer = answer
        part = {"type": "Part", "documentId": "D", "elementId": "P", "documentMicroversion": MID, "partId": "p"}
        sub = {"type": "Assembly", "documentId": "D", "elementId": "S", "documentMicroversion": MID}
        external = dict(part, documentId="OTHER", elementId="X", documentMicroversion="EXTERNAL")
        page.app.assembly_definitions = {
            "A": {"rootAssembly": {"instances": [dict(part, id="one"), dict(part, id="two"), dict(sub, id="sub"), dict(external, id="ext")],
                                    "occurrences": [], "features": []},
                  "subAssemblies": [dict(sub, instances=[dict(part, id="nested")])], "parts": [part, external]},
            "S": {"rootAssembly": {"instances": [dict(part, id="nested")], "occurrences": [], "features": []},
                  "subAssemblies": [], "parts": [part]}}
        with tempfile.TemporaryDirectory() as directory:
            files, calls = ob.bundle_fetcher(client_for(page, Clock()))(None, "https://cad.onshape.com/documents/D/w/W/e/A", Path(directory), "A11a")
            self.assertEqual(files, ["A11a.onshape-bundle"])
            with zipfile.ZipFile(Path(directory) / files[0]) as z:
                manifest = json.loads(z.read("manifest.json"))
                self.assertEqual(manifest["root_element"], "A")
                self.assertEqual({e["id"] for e in manifest["elements"]}, {"A", "S", "P"})
                self.assertEqual(manifest["external"], [{"documentId": "OTHER", "elementId": "X", "microversionId": "EXTERNAL"}])
                for eid in ("A", "S"):
                    for member in ("definition", "features"):
                        self.assertIn("assemblies/%s/%s.json" % (eid, member), z.namelist())
                self.assertEqual(manifest["calls"], calls)
            feature_reads = [r for r in page.requests if "/partstudios/" in r["url"] and r["url"].split("?")[0].endswith("/features")]
            self.assertEqual(len(feature_reads), 1)
            self.assertEqual(sum("/currentmicroversion" in r["url"] for r in page.requests), 2)


class BrowserClientTest(unittest.TestCase):
    def test_request_logs_redact_document_workspace_and_element_ids(self):
        messages = []
        page, clock = FakePage(p01a()), Clock()
        client = ob.BrowserClient(page, 10, sleep=clock.sleep, clock=clock, log=messages.append)
        client.call("GET", "/documents/d/" + "d" * 24 + "/w/" + "w" * 24 + "/currentmicroversion")
        text = "\n".join(messages)
        self.assertNotIn("d" * 24, text)
        self.assertNotIn("w" * 24, text)
        self.assertIn("<id>", text)

    def test_requests_are_two_seconds_apart(self):
        clock, page = Clock(), FakePage(p01a())
        client = client_for(page, clock)
        client.call("GET", "/documents/d/x/w/y/currentmicroversion")
        clock.now += 0.5
        client.call("GET", "/documents/d/x/w/y/currentmicroversion")
        client.call("GET", "/documents/d/x/w/y/currentmicroversion")
        self.assertEqual(clock.slept, [1.5, 2.0])
        self.assertEqual(client.calls, 3)

    def test_a_429_stops_at_once(self):
        clock, page = Clock(), FakePage(p01a(), throttle_at=2)
        client = client_for(page, clock)
        client.call("GET", "/x")
        with self.assertRaises(ob.Throttled):
            client.call("GET", "/x")
        self.assertIsInstance(ob.Throttled("x"), ob.runtime.BudgetExceeded)

    def test_a_retry_after_header_stops_even_on_success(self):
        clock, page = Clock(), FakePage(p01a(), retry_after_at=1)
        with self.assertRaises(ob.Throttled):
            client_for(page, clock).call("GET", "/x")

    def test_the_request_cap_stops_before_sending(self):
        clock, page = Clock(), FakePage(p01a())
        client = client_for(page, clock, max_calls=1)
        client.call("GET", "/x")
        with self.assertRaises(ob.runtime.BudgetExceeded):
            client.call("GET", "/x")
        self.assertEqual(len(page.requests), 1)

    def test_json_requests_send_the_builder_body_and_query(self):
        clock, page = Clock(), FakePage(p01a())
        client_for(page, clock).call("POST", "/documents", {"a": "1 2"}, {"name": "n", "isPublic": False})
        self.assertEqual(page.requests[0]["url"], "/api/v10/documents?a=1+2")
        self.assertEqual(page.requests[0]["body"], {"name": "n", "isPublic": False})
        self.assertEqual(page.requests[0]["accept"], ob.JSON_ACCEPT)


class SittingTest(unittest.TestCase):
    def test_at_most_ten_recipes_per_sitting(self):
        ids = [d["id"] for d in ob.runtime.DESIGNS][:11]
        with self.assertRaises(SystemExit):
            ob.select(ids)
        self.assertEqual(len(ob.select(ids[:10])), 10)

    def test_recipes_must_be_named_and_known(self):
        with self.assertRaises(SystemExit):
            ob.select(None)
        with self.assertRaises(SystemExit):
            ob.select(["P01a", "Z99z"])


class MockOutputTest(unittest.TestCase):
    def setUp(self):
        # Mock fixture outputs stay in the caller's TMPDIR, including lane worktrees.
        # Profile-path enforcement is covered by the builder's own tests.
        from unittest.mock import patch
        guard = patch.object(ob.runtime, "require_output_outside_profile")
        guard.start()
        self.addCleanup(guard.stop)


class BuildTest(MockOutputTest):
    def run_build(self, page, fetch=True):
        clock = Clock()
        original = ob.BrowserClient.__init__

        def init(self, p, max_calls, **_):
            original(self, p, max_calls, sleep=clock.sleep, clock=clock, log=lambda *_: None)
            clock.client = self
        ob.BrowserClient.__init__ = init
        try:
            out = self.enterContext(tempfile.TemporaryDirectory())
            results = ob.build(page, out, [p01a()], 150, fetch)
        finally:
            ob.BrowserClient.__init__ = original
        return results, Path(out), clock

    def test_p01a_builds_the_same_feature_json_and_fetches_its_bundle_over_the_session(self):
        page = FakePage(p01a())
        [row], out, clock = self.run_build(page)
        self.assertEqual(row["status"], "ok", row["error"])
        self.assertEqual([f["featureType"] for f in page.features], ["newSketch", "extrude"])
        created = next(r for r in page.requests if r["method"] == "POST" and r["url"] == "/api/v10/documents")
        self.assertIs(created["body"]["isPublic"], False)
        [root] = [p for p in out.iterdir() if p.is_dir()]
        self.assertEqual(row["files"], ["P01a.onshape-bundle", "P01a.step"])
        with zipfile.ZipFile(root / "P01a.onshape-bundle") as z:
            manifest = json.loads(z.read("manifest.json"))
            names = set(z.namelist())
        eid = manifest["root_element"]
        self.assertIn("partstudios/%s/features.json" % eid, names)
        self.assertIn("partstudios/%s/export.step" % eid, names)
        self.assertEqual(manifest["calls"], row["fetch_calls"])
        self.assertTrue((root / "P01a.step").read_text().startswith("ISO-10303-21"))
        # Every request after the first waited out the 2 s pause.
        self.assertEqual(len(clock.slept), clock.client.calls - 1)
        self.assertTrue(all(s == 2.0 for s in clock.slept))

    def test_low_export_bucket_defers_step_and_keeps_native_bundle(self):
        from unittest.mock import patch
        with tempfile.TemporaryDirectory() as tmp:
            queue = Path(tmp) / "step-backfill.jsonl"
            defer = Path(tmp) / "defer-step"
            defer.touch()
            with patch.object(ob, "STEP_QUEUE", queue), patch.object(ob, "DEFER_STEP", defer):
                page = FakePage(p01a())
                [row], out, _ = self.run_build(page)
                self.assertEqual(row["status"], "ok", row["error"])
                self.assertEqual(row["files"], ["P01a.onshape-bundle"])
                queued = json.loads(queue.read_text())
                self.assertEqual(queued["mid"], MID)
                self.assertTrue(Path(queued["bundle"]).is_file())
                self.assertFalse(any("/export/step" in r["url"] for r in page.requests))

    def test_a_throttle_mid_build_stops_the_sitting_and_keeps_the_log(self):
        page = FakePage(p01a(), throttle_at=3)
        [row], out, _ = self.run_build(page)
        self.assertEqual(row["status"], "failed")
        self.assertIn("throttled", row["error"])
        self.assertEqual(len(page.requests), 3)
        [root] = [p for p in out.iterdir() if p.is_dir()]
        self.assertTrue((root / "results.json").is_file())

    def test_build_restores_the_api_key_fetcher(self):
        before = ob.runtime.fetch_bundle
        self.run_build(FakePage(p01a()), fetch=False)
        self.assertIs(ob.runtime.fetch_bundle, before)


class SignInTest(unittest.TestCase):
    def test_a_live_session_counts_even_on_the_sign_in_page_and_a_failed_check_does_not(self):
        class P:
            def __init__(self, url, status):
                self.url, self.status = url, status

            def evaluate(self, js, *a):
                assert js is ob.SESSION_JS
                return self.status
        quiet = lambda *_: None
        # Signed in from another tab: the sign-in form is still showing, the session is live.
        self.assertTrue(ob.signed_in(P(ob.ORIGIN + "/signin", {"status": 200, "home": False}), quiet))
        self.assertFalse(ob.signed_in(P(ob.ORIGIN + "/signin", {"status": 204, "home": True}), quiet))
        self.assertFalse(ob.signed_in(P("about:blank", {"status": 200, "home": True}), quiet))
        self.assertFalse(ob.signed_in(P(ob.ORIGIN + "/documents", {"status": 204, "home": False}), quiet))
        self.assertTrue(ob.signed_in(P(ob.ORIGIN + "/documents", {"status": 200, "home": False}), quiet))
        self.assertTrue(ob.signed_in(P(ob.ORIGIN + "/documents?x=1", {"status": 204, "home": True}), quiet))

class PublicTest(MockOutputTest):
    def public_page(self):
        page = FakePage(p01a())
        answer = page.answer

        def public(method, path, body, accept):
            status, out = answer(method, path, body, accept)
            if path == "/documents" and method == "POST":
                out = dict(out, public=True)
            return status, out
        page.answer = public
        return page

    def test_a_public_document_stops_the_build_unless_allowed(self):
        page = self.public_page()
        with self.assertRaisesRegex(RuntimeError, "public"):
            ob.runtime.run(client_for(page, Clock()), tempfile.mkdtemp(), [p01a()])
        self.assertEqual(page.features, [])

    def test_an_allowed_account_builds_in_a_public_document_and_records_it(self):
        page = self.public_page()
        clock = Clock()
        client = ob.BrowserClient(page, 150, sleep=clock.sleep, clock=clock, log=lambda *_: None, allow_public=True)
        [row] = ob.runtime.run(client, tempfile.mkdtemp(), [p01a()])
        self.assertEqual(row["status"], "ok", row["error"])
        self.assertEqual(client.public_documents, ["d" * 24])


class CounterTest(unittest.TestCase):
    def test_the_developer_page_request_count_is_read(self):
        import fixture_app
        text = ("Developer\nAll Onshape subscriptions have a yearly API limit. Learn more about API limits\n"
                "Annual API limits for:\nMy account (personal)\nRequests\tDays into billing cycle\n"
                "1,234 / 2,500 (49%)\t6 / 365 (1.64%)\nResources\n")
        got = fixture_app.parse_counter(text)
        self.assertEqual(got["requests"], {"used": 1234, "limit": 2500})
        self.assertFalse(got["no_api_access"])
        self.assertTrue(fixture_app.parse_counter("Developer\nAPI keys\n")["no_api_access"])

    def test_an_allowed_free_account_creates_its_document_public(self):
        seen = []

        class Page:
            def evaluate(self, js, arg):
                seen.append(arg["body"])
                return {"status": 200, "text": json.dumps({"id": "d" * 24, "public": True})}
        client = ob.BrowserClient(Page(), 5, sleep=lambda _: None, log=lambda *_: None, allow_public=True)
        client.call("POST", "/documents", body={"name": "x", "isPublic": False})
        self.assertEqual(seen[-1]["isPublic"], True)
        client = ob.BrowserClient(Page(), 5, sleep=lambda _: None, log=lambda *_: None)
        client.call("POST", "/documents", body={"name": "x", "isPublic": False})
        self.assertEqual(seen[-1]["isPublic"], False)


class ThrottleTest(unittest.TestCase):
    def test_a_429_in_any_result_holds_every_later_sitting_until_retry_after(self):
        import fixture_app
        rows = [{"id": "X01a", "status": "ok", "error": ""},
                {"id": "X06a", "status": "failed",
                 "error": "Onshape throttled POST /x (status 429, Retry-After 83884); stopping this sitting"}]
        self.assertEqual(fixture_app.throttle_until(rows, 1000), 1000 + 83884)
        self.assertEqual(fixture_app.throttle_until(rows[:1], 1000), None)
        short = [{"error": "Onshape throttled GET /y (status 429, Retry-After None); stopping this sitting"}]
        self.assertEqual(fixture_app.throttle_until(short, 1000), 1000 + 3600)


class KeeperTest(unittest.TestCase):
    def test_the_browser_listens_only_locally_with_the_profile_and_its_keychain(self):
        import browser_keeper as bk
        args = bk.chrome_args("/chrome", "/p")
        self.assertIn("--user-data-dir=/p", args)
        self.assertIn("--remote-debugging-port=%d" % bk.PORT, args)
        self.assertIn("--remote-debugging-address=127.0.0.1", args)
        self.assertIn("--use-mock-keychain", args)
        plist = bk.agent_plist("/chrome", "/p", "/log")
        self.assertIn("<string>%s</string>" % bk.AGENT, plist)
        self.assertIn("<key>RunAtLoad</key><true/>", plist)

    def test_the_profile_keeps_session_cookies_across_restarts(self):
        import browser_keeper as bk
        with tempfile.TemporaryDirectory() as d:
            prefs = Path(d) / "Default" / "Preferences"
            prefs.parent.mkdir()
            prefs.write_text(json.dumps({"session": {"restore_on_startup": 5}, "other": 1}))
            self.assertTrue(bk.keep_session_cookies(d))
            data = json.loads(prefs.read_text())
            self.assertEqual(data["session"]["restore_on_startup"], 1)
            self.assertEqual(data["other"], 1)
            self.assertFalse(bk.keep_session_cookies(d))

    def test_a_running_browser_is_reused_and_never_relaunched(self):
        import browser_keeper as bk
        calls = []
        self.assertFalse(bk.ensure_running("/nonexistent", run=lambda *a, **k: calls.append(a), check=lambda: True))
        self.assertEqual(calls, [])

    def test_a_missing_browser_is_started_through_its_launch_agent(self):
        import browser_keeper as bk
        calls, up = [], iter([False, False, True])

        class R:
            returncode = 0
        with tempfile.TemporaryDirectory() as d:
            self.assertTrue(bk.ensure_running(d, run=lambda a, **k: calls.append(a[:2]) or R(),
                                              sleep=lambda _: None, check=lambda: next(up)))
        self.assertEqual(calls, [["launchctl", "print"], ["launchctl", "kickstart"]])

    def test_the_newest_installed_chrome_for_testing_is_used(self):
        import browser_keeper as bk
        with tempfile.TemporaryDirectory() as d:
            for n in ("1200", "1223", "999"):
                exe = Path(d, "chromium-" + n, "chrome-mac-arm64", "Google Chrome for Testing.app", "Contents",
                           "MacOS", "Google Chrome for Testing")
                exe.parent.mkdir(parents=True)
                exe.write_text("")
            self.assertIn("chromium-1223", bk.chrome_binary(d))

    def _fake_pw(self, pages):
        class Ctx:
            def __init__(s):
                s.pages = pages
            def cookies(s, *a):
                return [{"name": "on-session-id", "domain": ".onshape.com"}]

        class Browser:
            contexts = [Ctx()]

        class Chromium:
            def connect_over_cdp(s, url):
                return Browser()

        class PW:
            chromium = Chromium()
        return PW()

    def _page(self, url, status, calls):
        class Page:
            def __init__(s):
                s.url = url
            def evaluate(s, js):
                calls.append(url)
                if isinstance(status, Exception):
                    raise status
                return status
            def goto(s, *a, **k):
                raise AssertionError("keepalive must not navigate")
            def close(s):
                raise AssertionError("keepalive must not close a page")
        return Page()

    def test_keepalive_pings_from_an_open_onshape_tab_and_saves_the_session(self):
        import browser_keeper as bk
        calls = []
        pages = [self._page("about:blank", 200, calls), self._page(bk.ORIGIN + "/documents", 200, calls)]
        with tempfile.TemporaryDirectory() as d:
            self.assertEqual(bk.keepalive(self._fake_pw(pages), d, check=lambda: True, log=lambda m: None), 200)
            self.assertTrue((Path(d) / bk.SAVED).is_file())
        self.assertEqual(calls, [bk.ORIGIN + "/documents"])

    def test_keepalive_signed_out_does_not_overwrite_the_saved_session(self):
        import browser_keeper as bk
        pages = [self._page(bk.ORIGIN + "/signin", 204, [])]
        with tempfile.TemporaryDirectory() as d:
            self.assertEqual(bk.keepalive(self._fake_pw(pages), d, check=lambda: True, log=lambda m: None), 204)
            self.assertFalse((Path(d) / bk.SAVED).exists())

    def test_keepalive_does_nothing_without_a_browser_or_an_onshape_tab(self):
        import browser_keeper as bk
        self.assertIsNone(bk.keepalive(None, "/nonexistent", check=lambda: False, log=lambda m: None))
        pages = [self._page("about:blank", 200, []), self._page(bk.ORIGIN + "/x", RuntimeError("navigated"), [])]
        self.assertIsNone(bk.keepalive(self._fake_pw(pages), "/nonexistent", check=lambda: True, log=lambda m: None))

    def test_the_keepalive_agent_runs_every_fifteen_minutes(self):
        import browser_keeper as bk
        plist = bk.keepalive_plist("/py", "/log")
        self.assertIn("<string>%s</string>" % bk.KEEPALIVE_AGENT, plist)
        self.assertIn("<integer>900</integer>", plist)
        self.assertIn("<string>keepalive</string>", plist)




class SavedAccountNameTest(unittest.TestCase):
    def test_reads_the_one_saved_onshape_account_name(self):
        import sqlite3
        import tempfile
        with tempfile.TemporaryDirectory() as root:
            (Path(root) / "Default").mkdir()
            db = sqlite3.connect(str(Path(root) / "Default" / "Login Data"))
            db.execute("create table logins (signon_realm text, username_value text, blacklisted_by_user int)")
            db.execute("insert into logins values ('https://cad.onshape.com/', 'someone@example.com', 0)")
            db.execute("insert into logins values ('https://other.example/', 'x', 0)")
            db.commit()
            db.close()
            self.assertEqual(ob.saved_account_name(root), "someone@example.com")
            db = sqlite3.connect(str(Path(root) / "Default" / "Login Data"))
            db.execute("insert into logins values ('https://cad.onshape.com/', 'second@example.com', 0)")
            db.commit()
            db.close()
            self.assertIsNone(ob.saved_account_name(root))

    def test_no_login_store_gives_none(self):
        import tempfile
        with tempfile.TemporaryDirectory() as root:
            self.assertIsNone(ob.saved_account_name(root))


class StepBackfillTest(unittest.TestCase):
    def test_backfill_uses_verified_history_version_and_preserves_bundle(self):
        self.check_backfill(False)

    def test_wrong_history_version_retries_three_times_without_export(self):
        self.check_backfill(True)

    def check_backfill(self, wrong):
        from unittest.mock import patch
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            bundle = root / "X01a.onshape-bundle"
            with zipfile.ZipFile(bundle, "w") as z:
                z.writestr("partstudios/E/features.json", "{}")
                z.writestr("manifest.json", json.dumps({
                    "elements": [{"files": {"features": "partstudios/E/features.json"}}],
                    "file_sources": {}}))

            class Client:
                calls = 0
                export_low = False
                paths = []

                def call(self, method, path, query=None, body=None, **kwargs):
                    self.calls += 1
                    self.paths.append(path)
                    if method == "POST" and path.endswith("/versions"):
                        self_test.assertEqual({k: body[k] for k in (
                            "documentId", "workspaceId", "microversionId", "fromHistory")},
                            {"documentId": "D", "workspaceId": "W",
                             "microversionId": "M", "fromHistory": True})
                        return 200, {"id": "V"}
                    if path.endswith("/versions/V"):
                        return 200, {"microversion": "wrong" if wrong else "M"}
                    if path.endswith("/export/step"):
                        self_test.assertEqual(path, "/partstudios/d/D/v/V/e/E/export/step")
                        self_test.assertEqual(body, {
                            "storeInDocument": False, "notifyUser": False,
                            "triggerAutoDownload": False, "grouping": True,
                            "isYAxisUp": False, "excludeHiddenEntities": False,
                            "stepVersionString": "AP242", "stepUnit": "METER"})
                        return 200, {"requestState": "DONE", "resultExternalDataIds": ["X"]}
                    if "externaldata" in path:
                        return 200, "ISO-10303-21;"
                    raise AssertionError(path)

            self_test = self
            client = Client()
            with patch.object(ob, "STEP_QUEUE", root / "q.jsonl"), patch.object(
                    ob, "DEFER_STEP", root / "defer"):
                ob.DEFER_STEP.touch()
                ob.queue_step(bundle, "D", "W", "E", "M")
                if wrong:
                    for _ in range(4):
                        self.assertEqual(ob.backfill_steps(client, log=lambda _: None), (0, 1))
                    self.assertEqual(client.calls, 6)
                    self.assertEqual(json.loads(ob.STEP_QUEUE.read_text())["attempts"], 3)
                    self.assertFalse(any("/export/" in p for p in client.paths))
                    self.assertFalse(bundle.with_suffix(".step").exists())
                else:
                    self.assertEqual(ob.backfill_steps(client, log=lambda _: None), (1, 0))
                    self.assertEqual(ob.STEP_QUEUE.read_text(), "")
                    self.assertFalse(ob.DEFER_STEP.exists())
                    self.assertEqual(bundle.with_suffix(".step").read_text(), "ISO-10303-21;")
                    with zipfile.ZipFile(bundle) as z:
                        self.assertEqual(z.read("partstudios/E/features.json"), b"{}")
                        manifest = json.loads(z.read("manifest.json"))
                        self.assertEqual(manifest["elements"][0]["files"]["step"],
                                         "partstudios/E/export.step")
                        self.assertEqual(manifest["file_sources"]["partstudios/E/export.step"],
                                         {"microversion": "M", "path_kind": "w"})


class AllrunTest(unittest.TestCase):
    def test_recipes_come_from_repository_dist(self):
        import allrun
        from unittest.mock import patch
        with patch.object(allrun, "D", Path(__file__).resolve().parents[1] / "dist" / "onshape"):
            ids, version = allrun.recipe_ids()
        self.assertEqual(ids, [d["id"] for d in ob.runtime.DESIGNS])
        self.assertEqual(version, ob.runtime.BUILDER_VERSION)

    def test_skip_list_keeps_recipe_failures_but_retries_transient_failures(self):
        import allrun
        from unittest.mock import patch
        with tempfile.TemporaryDirectory() as tmp, patch.object(allrun, "SKIP", Path(tmp) / "skip.tsv"):
            allrun.record_failures([
                {"id": "P01a", "status": "failed", "error": "invalid feature"},
                {"id": "P02a", "status": "failed", "error": "Onshape throttled"},
                {"id": "P03a", "status": "not_scripted", "error": "unsupported feature"}])
            self.assertEqual(set(allrun.skipped()), {"P01a", "P03a"})

    def test_bucket_backoff_doubles_until_reading_recovers(self):
        import allrun
        from unittest.mock import patch
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            with patch.object(allrun, "RATE_FILE", root / "rate.json"), patch.object(
                    allrun, "BACKOFF", root / "backoff.json"), patch.object(allrun.time, "time", return_value=100):
                def reading(remaining, at):
                    allrun.RATE_FILE.write_text(json.dumps({
                        "/features": {"remaining": remaining, "at": at, "peak": 1000}}))
                reading(20, 100)
                self.assertEqual(allrun.rate_wait(), 3600)
                self.assertEqual(allrun.rate_wait(export=True), 0)
                reading(20, 200)
                self.assertEqual(allrun.rate_wait(), 7300)
                reading(500, 300)
                self.assertEqual(allrun.rate_wait(), 0)


if __name__ == "__main__":
    unittest.main()


class BucketIsolationTest(MockOutputTest):
    def test_spent_bucket_skips_known_recipe_but_builds_unknown_recipe(self):
        from unittest.mock import patch
        import allrun
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            rates, history = root / 'rates.json', root / 'recipes.json'
            bucket = '/partstudios/d/<id>/<wvm>/e/<id>/features'
            rates.write_text(json.dumps({bucket: {'spent_until': 2000}}))
            history.write_text(json.dumps({'needs-script': [bucket]}))
            with patch.object(ob, 'RATE_FILE', rates), patch.object(ob, 'RECIPE_BUCKETS', history), \
                    patch.object(allrun, 'RATE_FILE', rates), patch.object(allrun, 'BACKOFF', root / 'backoff.json'), \
                    patch.object(allrun.time, 'time', return_value=1000):
                client = client_for(FakePage(p01a()), Clock())
                self.assertEqual(client.begin_recipe('needs-script'), 1000)
                self.assertEqual(client.begin_recipe('plain'), 0)
                self.assertEqual(client.call('GET', '/x'), (200, {}))
                self.assertEqual(client.calls, 1)
                self.assertEqual(json.loads(history.read_text())['plain'], ['/x'])

    def test_sitting_builds_after_skipping_spent_recipe(self):
        from unittest.mock import patch
        import allrun
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            rates, history = root / 'rates.json', root / 'recipes.json'
            # Assembly fetching uses this bucket; the Part Studio recipe does not.
            bucket = '/assemblies/d/<id>/<wvm>/e/<id>/features'
            rates.write_text(json.dumps({bucket: {'spent_until': 2000}}))
            history.write_text(json.dumps({'blocked': [bucket]}))
            blocked = dict(p01a(), id='blocked')
            page = FakePage(p01a())
            with patch.object(ob, 'RECIPE_BUCKETS', history), patch.object(ob, 'RATE_FILE', rates), \
                    patch.object(allrun, 'RATE_FILE', rates), patch.object(allrun, 'BACKOFF', root / 'backoff'), \
                    patch.object(allrun.time, 'time', return_value=1000):
                rows = ob.build(page, root / 'out', [blocked, p01a()], 150, False)
            self.assertEqual([r['id'] for r in rows], ['P01a'])
            self.assertEqual(rows[0]['status'], 'ok', rows[0]['error'])
            self.assertEqual([f['featureType'] for f in page.features], ['newSketch', 'extrude'])

    def test_spent_featurescript_bucket_does_not_skip_recipe_or_delay_sitting(self):
        from unittest.mock import patch
        import allrun
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            rates, history = root / 'rates.json', root / 'recipes.json'
            bucket = '/partstudios/d/<id>/<wvm>/e/<id>/featurescript'
            rates.write_text(json.dumps({bucket: {'remaining': 0, 'spent_until': 2000}}))
            history.write_text(json.dumps({'P01a': [bucket]}))
            page = FakePage(p01a())
            with patch.object(ob, 'RECIPE_BUCKETS', history), patch.object(ob, 'RATE_FILE', rates), \
                    patch.object(allrun, 'RATE_FILE', rates), patch.object(allrun, 'BACKOFF', root / 'backoff'), \
                    patch.object(allrun.time, 'time', return_value=1000):
                self.assertEqual(allrun.rate_wait(), 0)
                self.assertEqual(allrun.rate_wait(by_bucket=True), {})
                self.assertEqual(client_for(page, Clock()).begin_recipe('P01a'), 0)
                rows = ob.build(page, root / 'out', [p01a()], 150, False)
            self.assertEqual([r['id'] for r in rows], ['P01a'])
            self.assertEqual(rows[0]['status'], 'ok', rows[0]['error'])
            self.assertEqual([f['featureType'] for f in page.features], ['newSketch', 'extrude'])

    def test_bucket_429_records_retry_after_without_global_throttle(self):
        from unittest.mock import patch
        import fixture_app
        with tempfile.TemporaryDirectory() as tmp:
            rates = Path(tmp) / 'rates.json'
            page = FakePage(p01a())
            with patch.object(page, 'evaluate', return_value={
                    'status': 429, 'text': '', 'retryAfter': '7200',
                    'limits': {'x-rate-limit-remaining': '0'}}), \
                    patch.object(ob, 'RATE_FILE', rates), patch.object(ob.time, 'time', return_value=1000):
                with self.assertRaises(ob.NearLimit) as caught:
                    client_for(page, Clock()).call('POST', '/partstudios/featurescript')
            error = str(caught.exception)
            self.assertIn('/partstudios/featurescript', error)
            self.assertEqual(json.loads(rates.read_text())['/partstudios/featurescript']['spent_until'], 8200)
            self.assertIsNone(fixture_app.throttle_until([{'error': error}], 1000))

    def test_global_429_keeps_retry_after(self):
        import fixture_app
        client = client_for(FakePage(p01a(), throttle_at=1), Clock())
        with self.assertRaises(ob.Throttled) as caught:
            client.call('GET', '/x')
        self.assertEqual(fixture_app.throttle_until([{'error': str(caught.exception)}], 1000), 55000)


def setUpModule():
    from unittest.mock import patch
    # Permit offline disposable output under a lane-local TMPDIR.
    global _output_guard_patch
    original = ob.runtime.output_refusal
    root = Path(tempfile.gettempdir()).resolve()
    def refusal(path):
        if Path(path).resolve().is_relative_to(root):
            return None
        return original(path)
    _output_guard_patch = patch.object(ob.runtime, "output_refusal", side_effect=refusal)
    _output_guard_patch.start()


def tearDownModule():
    _output_guard_patch.stop()
