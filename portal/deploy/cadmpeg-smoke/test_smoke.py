"""Local checks with synthetic stand-ins only; no upload files or installed tools needed."""
import copy
import importlib.util
import json
import os
from pathlib import Path
import shutil
import subprocess
import tempfile
import unittest

from compare import differences

HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[2]
spec = importlib.util.spec_from_file_location("commands_check", HERE / "check-commands.py")
commands_check = importlib.util.module_from_spec(spec)
spec.loader.exec_module(commands_check)


class SmokeTest(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        self.smoke = self.root / "smoke"
        shutil.copytree(HERE, self.smoke, ignore=shutil.ignore_patterns("__pycache__"))
        self.state = self.root / "state"
        self.refs = self.state / "refs"
        self.refs.mkdir(parents=True)
        for ext in ("f3d", "ipt", "sldprt", "step"):
            (self.refs / ("own." + ext)).write_text("synthetic test input")
        self.bin = self.root / "bin"
        self.bin.mkdir()
        self.env = {**os.environ, "CADMPEG_SMOKE_DIR": str(self.smoke),
                    "STATE_DIRECTORY": str(self.state), "CADMPEG_BIN_DIR": str(self.bin),
                    "CADMPEG_TIMEOUT": "1", "PYTHONDONTWRITEBYTECODE": "1"}

    def candidate(self, behavior="good", version="1.2.3"):
        path = self.root / ("candidate-" + behavior + "-" + version)
        path.write_text('''#!/usr/bin/env python3
import json, sys, time
behavior = BEHAVIOR
args = sys.argv[1:]
if args == ['--version']:
    print('cadmpeg VERSION'); sys.exit(0)
if behavior == 'usage':
    print('Usage: unexpected argument --json', file=sys.stderr); sys.exit(2)
if behavior == 'stderr':
    print('Usage: unexpected argument', file=sys.stderr); sys.exit(0)
if behavior == 'timeout': time.sleep(30)
if behavior == 'crash':
    import signal, os
    os.kill(os.getpid(), signal.SIGKILL)
if behavior == 'missing-flag' and '--json' in args:
    # A release that dropped a flag the portal still passes (as 0.6.12 did with --allow-errors).
    print('error: unexpected argument --json found', file=sys.stderr); sys.exit(2)
if args[0] == 'inspect': print(json.dumps({'summary': {'identity': {'format': 'test'}}}))
elif args[0] == 'measure':
    print(json.dumps({'status':'ok','measure':{'document':{'bodies':1,'faces':6,
      'closed_volume':{'status':'measured','unit':'mm3','value':2000 if behavior == 'geometry' else 1000},
      'bbox':{'status':'measured','unit':'mm','min':{'x':0,'y':0,'z':0},'max':[10,10,10]}}}}))
elif '-o' in args:
    from pathlib import Path
    Path(args[args.index('-o')+1]).write_text('{}')
else: print('{}')
'''.replace("BEHAVIOR", repr(behavior)).replace("VERSION", version))
        path.chmod(0o755)
        return path

    def update(self, candidate, write=False):
        return subprocess.run([str(ROOT / "portal/deploy/cadmpeg-update.sh"),
                               *(["--write-baseline"] if write else []), str(candidate)],
                              env=self.env, text=True, capture_output=True)

    def seed(self):
        result = self.update(self.candidate(), write=True)
        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
        self.assertFalse((self.bin / "cadmpeg").exists())
        self.assertFalse((self.state / "recheck").exists())

    def test_compare_matching_and_differing(self):
        value = {"own.ipt": {"bodies": 1, "faces": 6, "volume": 1000.0,
                             "min": [0.0, 0.0, 0.0], "max": [10.0, 10.0, 10.0]}}
        got = copy.deepcopy(value)
        got["own.ipt"]["volume"] += 0.0005
        self.assertEqual(differences(value, got), [])
        got["own.ipt"]["volume"] += 1
        self.assertTrue(differences(value, got))
        got = copy.deepcopy(value)
        got["own.ipt"]["faces"] = 7
        self.assertTrue(differences(value, got))
        got = copy.deepcopy(value)
        got["own.ipt"]["min"][0] = 0.001
        self.assertTrue(differences(value, got))
        got["own.ipt"]["volume"] = float("nan")
        self.assertTrue(differences(value, got))

    def test_compare_command(self):
        want = self.root / "want.json"
        got = self.root / "got.json"
        want.write_text('{"part.ipt":{"volume":1000,"faces":6}}')
        shutil.copyfile(want, got)
        cmd = ["python3", str(HERE / "compare.py"), str(want), str(got)]
        self.assertEqual(subprocess.run(cmd, capture_output=True).returncode, 0)
        got.write_text('{"part.ipt":{"volume":1100,"faces":6}}')
        result = subprocess.run(cmd, capture_output=True, text=True)
        self.assertEqual(result.returncode, 1)
        self.assertIn("volume", result.stdout)

    def test_empty_baseline_and_missing_refs_refused(self):
        self.assertNotEqual(self.update(self.candidate()).returncode, 0)
        # A native format without a reference yet is recorded as unchecked, not refused.
        (self.refs / "own.ipt").unlink()
        self.assertEqual(self.update(self.candidate(), write=True).returncode, 0)
        self.assertEqual(json.loads((self.smoke / "unchecked.json").read_text()), ["ipt"])
        # Our own STEP reference, and at least one native part, are still required.
        for p in self.refs.iterdir():
            if p.suffix.lower() in (".f3d", ".sldprt"):
                p.unlink()
        self.assertNotEqual(self.update(self.candidate(), write=True).returncode, 0)

    def test_install_backup_note_and_recheck(self):
        self.seed()
        old = self.candidate(version="1.0.0")
        shutil.copyfile(old, self.bin / "cadmpeg")
        (self.bin / "cadmpeg").chmod(0o755)
        new = self.candidate(version="1.2.4")
        result = self.update(new)
        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
        self.assertEqual((self.bin / "cadmpeg").read_bytes(), new.read_bytes())
        self.assertEqual((self.bin / "cadmpeg-1.0.0").read_bytes(), old.read_bytes())
        self.assertIn("sha256", (self.bin / "cadmpeg.VERSION").read_text())
        self.assertTrue((self.state / "recheck").exists())

    def test_rev_sidecar_names_the_commit_in_the_note(self):
        self.seed()
        new = self.candidate(version="1.2.4")
        Path(str(new) + ".rev").write_text("BB7402D9C85C34E5FA448B8BAFD4BB7CAF7F6E20\n")
        result = self.update(new)
        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
        note = (self.bin / "cadmpeg.VERSION").read_text()
        self.assertTrue(note.startswith("cadmpeg 1.2.4 at bb7402d9c85c34e5fa448b8bafd4bb7caf7f6e20 (from CANDIDATE.rev); sha256 "), note)

    def test_bad_rev_sidecar_is_refused(self):
        self.seed()
        original = self.candidate()
        shutil.copyfile(original, self.bin / "cadmpeg")
        new = self.candidate(version="1.2.4")
        Path(str(new) + ".rev").write_text("main\n")
        self.assertNotEqual(self.update(new).returncode, 0)
        self.assertEqual((self.bin / "cadmpeg").read_bytes(), original.read_bytes())

    def test_refusals_preserve_binary(self):
        self.seed()
        original = self.candidate()
        shutil.copyfile(original, self.bin / "cadmpeg")
        for behavior in ("usage", "stderr", "missing-flag", "geometry", "crash", "timeout"):
            with self.subTest(behavior=behavior):
                result = self.update(self.candidate(behavior))
                self.assertNotEqual(result.returncode, 0, result.stdout + result.stderr)
                self.assertEqual((self.bin / "cadmpeg").read_bytes(), original.read_bytes())
                self.assertIn("refused 1.2.3:", (self.state / "status").read_text())
                self.assertFalse((self.state / "recheck").exists())

    def test_watcher_alerts_once_per_host_and_version(self):
        stubs = self.root / "stubs"
        stubs.mkdir()
        scripts = {
            "curl": "#!/bin/sh\necho '{}'\n",
            "jq": "#!/bin/sh\ncat >/dev/null\necho v1.0.0\n",
            "ssh": "#!/bin/sh\ncase \"$*\" in *cadmpeg*) echo '2026-01-01T00:00:00Z refused 1.2.3: reference differs';; *) printf 'solidcraft-cli 1.0.0\\n---\\nup to date\\n';; esac\n",
            "solidcraft": "#!/bin/sh\necho 'solidcraft-cli 1.0.0'\n",
            "alert": "#!/bin/sh\nprintf '%s\\n' \"$*\" >>\"$ALERT_LOG\"\n",
        }
        for name, content in scripts.items():
            path = stubs / name
            path.write_text(content)
            path.chmod(0o755)
        status = self.root / "cadmpeg-status"
        status.write_text("2026-01-01T00:00:00Z refused 1.2.3: usage error")
        log = self.root / "alerts"
        env = {**os.environ, "PATH": str(stubs) + ":" + os.environ["PATH"],
               "STATE_DIRECTORY": str(self.root / "watch-state"),
               "CLI_WATCH_LARGE_CADMPEG_STATUS": str(status),
               "CLI_WATCH_LARGE_BIN": str(stubs / "solidcraft"),
               "CLI_WATCH_LARGE_STATUS": str(self.root / "unused"),
               "ALERT_CMD": str(stubs / "alert"), "ALERT_LOG": str(log)}
        for _ in range(2):
            result = subprocess.run(["bash", str(ROOT / "portal/deploy/cli-watch.sh")],
                                    env=env, text=True, capture_output=True)
            self.assertEqual(result.returncode, 0, result.stderr)
        self.assertEqual(len(log.read_text().splitlines()), 2)
        self.assertIn("portal VM refused cadmpeg 1.2.3", log.read_text())
        self.assertIn("large-file worker refused cadmpeg 1.2.3", log.read_text())

    def test_ref_hash_and_command_drift(self):
        self.seed()
        (self.refs / "own.ipt").write_text("changed")
        self.assertNotEqual(self.update(self.candidate()).returncode, 0)
        commands_check.check()
        root = self.root / "repo"
        shutil.copytree(ROOT / "portal/src", root / "portal/src")
        shutil.copytree(HERE, root / "portal/deploy/cadmpeg-smoke")
        shutil.copyfile(ROOT / "portal/deploy/cadmpeg-update.sh", root / "portal/deploy/cadmpeg-update.sh")
        source = root / "portal/src/check.rs"
        source.write_text(source.read_text().replace('"-o", "out.step"]', '"-o", "out.step", "--new-flag"]', 1))
        with self.assertRaises(ValueError):
            commands_check.check(root)
        shutil.copyfile(ROOT / "portal/src/check.rs", source)
        (root / "portal/src/new_reader.rs").write_text('fn new() { Command::new("cadmpeg").arg("new"); }')
        with self.assertRaises(ValueError):
            commands_check.check(root)


if __name__ == "__main__":
    unittest.main()
