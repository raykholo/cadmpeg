Implemented `portal/deploy/cadmpeg-update.sh CANDIDATE_BINARY` for both hosts. It tests a
private copy of the candidate, preserves the live binary on refusal, backs up the previous
binary, installs by atomic rename, writes `cadmpeg.VERSION`, and leaves `STATE/recheck`.
The new oneshot units consume that marker and start the existing check services. The fleet
watcher reports cadmpeg refusals once per host and candidate version.

The executable inventory is `portal/deploy/cadmpeg-smoke/commands.json`. These are the exact
argument forms covered, with input path placeholders standing for scratch reference files:

| Source | Command |
|---|---|
| `check.rs` | `cadmpeg check input.f3d` |
| `check.rs` | `cadmpeg check input.ipt` |
| `check.rs` | `cadmpeg convert input.f3d -o out.step --allow-errors` |
| `check.rs` | `cadmpeg convert input.ipt -o out.step --allow-errors` |
| `check/solidworks.rs` | `cadmpeg dump input.sldprt -o dump.json --limits service` |
| `check/solidworks.rs` | `cadmpeg measure --json input.sldprt --limits service` |
| `pairs.rs` intake, including calls from `pairs/bundles.rs` | `cadmpeg inspect --json ABSOLUTE_INPUT` |
| `bin/fixture-check.rs` preview | `cadmpeg convert INPUT -o preview.step` |
| `bin/fixture-check.rs` analysis | `cadmpeg check --json INPUT` |
| `bin/fixture-check.rs` native analysis | `cadmpeg convert INPUT -o measure.step --allow-errors` |
| `bin/fixture-check.rs` STEP analysis | `cadmpeg convert INPUT.step -o measure.step --allow-errors --to step:ap214` |
| `bin/fixture-check.rs` startup and preview tool version | `cadmpeg --version` |

Native references use `.f3d`, `.ipt` and `.sldprt`; a STEP reference exercises the worker's
extra `--to step:ap214` branch. Each command gets a fresh scratch directory, input copy,
HOME/TMPDIR, no stdin, and a timeout with forced termination after five further seconds.
Exit 2, usage diagnostics on stderr, crashes, timeouts, absent output files and baseline
mismatches refuse installation. Reference hashes and exit codes are compared as well as
geometry. Volume tolerance is 1e-6 relative; bounds tolerance is 1e-6 mm; counts are exact.
`inspect` only reports container identity, so its complete summary is compared; native
bodies, faces, volume and bounds come from SolidWorks `measure`.

No native reference parts of our own exist in this checkout. No upload or third-party CAD
files were added. Host operators must select small uploads with verified public CC0 consent,
copy their native files into the configured reference directory under neutral names, and
keep their provenance receipt outside Git. Add our existing `cli-smoke/01-box.step` there.
The default reference directory is `<STATE_DIRECTORY>/refs`. See `portal/DEPLOY.md` for
seeding commands, both host install commands, service setup and watcher access.

`cadmpeg-smoke/baseline.json` is intentionally empty until those references are available.
An empty baseline refuses installation. On the host, run
`cadmpeg-update.sh --write-baseline /absolute/path/to/trusted/cadmpeg`, verify the measurements,
and commit only the resulting JSON. Copy the identical references and reviewed baseline to
fleet. Baseline mode installs no binary and creates no recheck request. A binary missing
`--allow-errors` cannot establish a baseline.

Validation passed:

- `bash -n portal/deploy/cadmpeg-update.sh portal/deploy/cli-watch.sh`.
- `python3 portal/deploy/cadmpeg-smoke/check-commands.py`.
- `PYTHONDONTWRITEBYTECODE=1 python3 -m unittest discover -s portal/deploy/cadmpeg-smoke -p 'test_*.py' -v`: seven tests passed.
- `git diff --check`.

Tests cover the compare command with matching and differing JSON, count/volume/bounds
changes, invalid numbers, missing references and baseline, reference hash changes, successful
installation with backup/note/recheck, usage errors even with exit zero, the missing
`--allow-errors` regression, crashes, timeouts and alert deduplication on both hosts. The
command drift test rejects both a changed Rust flag and a new Rust invocation file. The
inventory deliberately requires review for unrelated edits in relevant Rust files too.
No Rust sources changed, so no Rust build or test was run.

Host work remains: seed and review the real baseline, deploy the scripts and oneshot units,
provide the VM status read permission to the fleet watcher, and run the same candidate
through the guard on each host. No host installation or message was sent from this worktree.
