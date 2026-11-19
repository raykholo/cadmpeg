# Large checker output limits

## Original uses and their replacements

The line numbers below refer to the original source. All `OUTPUT_CAP` and `RESULT_CAP` uses were traced, including the list-response uses beyond the four initially identified locations.

| Original location | What it guarded | Change |
| --- | --- | --- |
| `portal/src/bin/fixture-check.rs`, `bounded`, near 322 | Every child stdout and stderr pipe, collected into a `Vec`: check JSON, conversion messages, eval/snapshot messages, and version text | Check stdout streams to `check-stdout.json` with an 8 KiB buffer and a 512 MiB disk cap. It is parsed from a buffered file reader into a summary. Other stdout and all stderr drain to EOF, keeping a 32 KiB head and 32 KiB tail with an omission marker. Log length does not produce `OutputLimit`. A bounded prefix of check stdout remains available for allocation-error recognition. |
| Same file, `analyze`, near 780 | SolidCraft's `eval.json` file, read entirely into a `Vec` | Read through the selective report parser, with a separate 512 MiB disk cap. Aggregate bodies, faces, volume, and bounds one body at a time. Remove the measurement STEP and both raw reports after successful analysis. |
| Same file, `mesh_only_step`, near 832 | Optional classification of the downloaded reference STEP; this was not a STEP export limit | Keep a separately named `STEP_SCAN_CAP` of 4 MiB. A larger reference declines this optional classification and continues to normal checking. It does not fail the check. The existing full-exchange scan remains conservative about exact geometry beyond its scan bound. |
| Same file, `RetryState::load`, near 1093 | Private retry-state JSON on disk | Keep a separately named `STATE_CAP` of 4 MiB. This is small bookkeeping, unrelated to geometry. |
| Same file, `fetch_list`, near 1447 | HTTP Content-Length check on the portal pair list | Keep `LIST_CAP` at 4 MiB; the list contains pair metadata, not tool reports. |
| Same file, `fetch_list`, near 1462 | Running byte count for chunked pair-list responses | Apply the same `LIST_CAP`, including when Content-Length is absent. |
| `portal/src/bin/fixture_check/public.rs`, `verify`, near 338 | Downloaded public-run `result.json` on disk, not the status POST | Replace `RESULT_CAP` with `PUBLIC_RESULT_DISK_CAP`, 512 MiB. Parse selectively from disk; retain identity, versions, step status, preview metadata and the curated report. Ignore raw geometry and other unused data. Post only `Report`. |

`cadmpeg convert` already writes `measure.step` and `preview.step` to scratch; neither was read through `OUTPUT_CAP`. Both now have a separate 2 GiB per-file tool limit, enforced with inherited `RLIMIT_FSIZE`. Eval consumes the STEP by path. The checker never loads an exported STEP into memory. A 300 MiB uploaded design can expand substantially in STEP, so 2 GiB allows roughly seven times the input limit while bounding runaway exports.

## New limits and safeguards

- Report files: 512 MiB each, 128 times the previous shared cap. Check stdout is stopped before writing beyond that cap. Eval and downloaded public results are watched while being written and checked again before parsing.
- STEP exports and other tool-created files: 2 GiB per file. File-size signals, including shell exit codes for those signals, map to `Why::OutputLimit`.
- Scratch files: a 4 GiB aggregate watchdog, checked every 25 ms, plus a 4 GiB free-space reserve. The sampled limits can overshoot between checks; they are not filesystem quotas. The per-file limit is enforced by the kernel for CAD tools. Disk checks also run before and after each child. Directory scans ignore symlinks, tolerate disappearing temporary files, and stop at 64 directory levels or 100,000 entries. Process groups are killed and reaped on limits or deadlines. Scratch cleanup still runs on handled errors and service termination.
- Report parsing: findings and bodies are folded into counts and measurements rather than retained arrays. Loss codes are deduplicated and bounded. Unknown fields are skipped. Retained fields have a 256 KiB accounting budget, retained strings are at most 1 KiB, and individual JSON tokens are at most 1 MiB. Token checking bounds serde's temporary storage for hostile strings and keys. These accounting limits are not an assertion about total process RSS; the existing tool address-space and service memory limits remain.
- Human logs: at most 64 KiB plus the omission marker per pipe. Allocation-error detection uses retained output, without publishing private tool text.
- Pair lists and retry state: separate 4 MiB limits retained.
- Status POST: `STATUS_CAP` is 32,768 bytes, matching the explicit `to_bytes(..., 32768)` in `pairs::check_status`. The route is defined in `pairs.rs` and merged by `portal/src/web.rs`; its explicit bound is tighter than the general router body limit. Both workers send only the curated report, never raw reports. The sender checks serialized size before making a request.
- Public downloads: the same scratch watchdog covers `gh run download`; structured `gh` stdout is bounded at 4 MiB and stderr uses head/tail retention. Public preview reads are bounded at 2 MiB plus one byte before validation.
- Service scratch moved from memory-backed runtime paths into the private state directories. Runtime paths still hold the existing locks. Scratch roots are canonicalized so HOME, TMPDIR and the shell's PWD agree on hosts with symlinked home directories. This keeps large report and STEP files off `/run` and the user runtime filesystem. `portal/DEPLOY.md` describes the updated limits and paths.

`Why::OutputLimit` and its explanation retain their meaning: a tool result exceeded what this checker can retain safely. Ordinary multi-megabyte reports and long logs no longer trigger that reason.

## Verification

The fake tools exercise check stdout and eval files larger than 4 MiB, a sparse eval report past 512 MiB, and logs larger than 4 MiB. Unit checks cover streaming findings and body aggregation, public-result summaries, an 8 KiB maximum spool read request, bounded retained buffers, report/token limits, and disk-limit classification. No real uploaded designs or identifying filenames were used.

Rust commands were run only through:

`buildq run fixtures /var/home/ray/Documents/GitHub/fixtures-bigresults --cwd portal -- cargo test --no-fail-fast`

Changed Rust files were formatted with `~/.cargo/bin/rustfmt --edition 2021 --config-path /dev/null`.

Final run (all passed):

```text
test result: ok. 60 passed; 0 failed; 0 ignored; 0 measured; 0 filtered out; finished in 0.50s
test result: ok. 202 passed; 0 failed; 0 ignored; 0 measured; 0 filtered out; finished in 28.56s
test result: ok. 3 passed; 0 failed; 0 ignored; 0 measured; 0 filtered out; finished in 20.08s
```

The final run included the corrections to the spool-bound assertion and preview count, and
a regression check for a scratch root reached through a symlink. An earlier run on the second
worker exposed the HOME/TMPDIR/PWD alias mismatch; scratch canonicalization fixes that case.
The real large design was not rerun. Aggregate disk
and free-space safeguards are sampled watchdogs, not hard filesystem quotas.

`git diff --check` passed.
