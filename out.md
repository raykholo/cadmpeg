CAM is listed and tracked in Fusion alone, with M01–M11 names, section intros,
dependencies, .f3d/.f3z uploads, required .tools libraries, and optional NC exports.
Companions use the existing upload, folder import, storage, and download paths,
and the file page lists the companions received. Drawings retain their optional
PDF and required DXF rules.

All 22 M files have volume and bounds in expect.json. Readable part geometry is
compared automatically; setups, tools, and operations are checked by hand.
Archives the reader cannot open are also received for hand checking.

Added native FreeCAD reference parts, PDF and PNG drawings, manifest entries,
and the M01/M07 reference links. Recipe instructions are unchanged. The exact
volume arithmetic is in the reference geometry commit. Two analytic methods
and FreeCAD 1.1.4 agree, including the dome's intersecting fillet corners.

Updated the welcome notes, portal guide, chat attachments and help, landing
page, social card, and changelog. Rebuilt cad-fixture-recipes-v1.53.pdf with
local headless Chrome, replacing v1.52 with a Git rename. Nothing was pushed.

Completed checks, with summary lines:

```text
M01a pass
M07a pass
CAM: 2 reference parts passed
DRAWN M01a
DRAWN M07a
M01a part verified
M07a part verified
Reference drawings: 98 manifest entries; 2 CAM source hashes verified; no failures.
Recipe instructions unchanged; only two drawing links added.
CAM answer key: 22 files with volume, bounds, and hand checks.
Dome volume: corner overlap and horizontal section calculations agree.
```

The saved CAM parts passed isolated verification using partial manifests.
The local FreeCAD 1.1.4 distribution is under
`~/builds/usb-key/.tools`; a temporary runner adapter selected it
through generated/freecad/run.sh. CairoSVG and Pillow ran in a temporary
virtual environment. The PDF build reported:

```text
1276900 bytes written to file /tmp/cad-fixture-recipes-v1.53.pdf
```

Rust tests and cargo fmt did not run: the requests stayed queued for about
25 minutes while the only available Linux worker remained above its load limit.
They were cancelled before this report was committed, so nothing can later
rewrite the worktree. There are no Rust test summary lines or claimed passes.
The last scheduling result was:

```text
buildq: waiting: z87: disabled; aurora: load 31.4 (incl. 16 from jobs just started); xps: unreachable; rog: Linux-only job
```

Run the tests when a worker is available:

```sh
buildq run fixtures "$PWD" --cwd portal -- cargo test --no-fail-fast
```

 The package-only request was replaced
with a repository-root request using `--cwd portal`, so the remote worker gets
recipes.html and expect.json alongside the crate. No cargo command ran outside
buildq. CI runs cargo test and does not run Clippy.
