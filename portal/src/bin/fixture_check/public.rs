//! The public-pair worker, `fixture-check --public`. Public (CC0) pairs are checked on GitHub's
//! free runners instead of our machines: this worker runs no CAD tool. Per run it takes at most
//! one pair from the portal's `public` queue, hands its files to the `pair-check` workflow of
//! dutchman-cad/fixtures through a draft release, waits for the run, checks the run's
//! `result.json` against what the portal holds, and posts the report as the large-file worker
//! posts its own. Every GitHub call goes through the `gh` command line (already signed in on the
//! host) behind the `Gh` trait, and every wait through `Clock`, so tests use fakes.
use super::*;

const REPO: &str = "dutchman-cad/fixtures";
const WORKFLOW: &str = "pair-check.yml";
const INPUTS_TAG: &str = "check-inputs";
/// The most often GitHub is asked about a run. The API limit is shared, so never tighter.
pub(super) const POLL: Duration = Duration::from_secs(120);
/// How long a dispatched run may stay out of the run list before the worker gives up on it.
const FIND_LIMIT: Duration = Duration::from_secs(15 * 60);
/// Failed run-list calls in a row that end the wait.
const LIST_FAILURES: u32 = 5;
/// The longest the worker waits for a run: under the portal's four-hour lease.
const MAX_WAIT: Duration = Duration::from_secs(3 * 3600 + 45 * 60);
/// GitHub refuses release assets of 2 GiB and more.
const ASSET_CAP: u64 = 2_000_000_000;
const PUBLIC_RESULT_DISK_CAP: u64 = REPORT_DISK_CAP;
/// How long an input stays on the `check-inputs` release when its check did not succeed, so a
/// failed check can be run again. A successful check deletes its inputs at once.
const KEEP_FAILED_INPUTS: u64 = 7 * 24 * 3600;
const GH_CALL_LIMIT: Duration = Duration::from_secs(30 * 60);
const TOO_BIG_FOR_RUNNER: &str =
    "Too big to check for now: the design is larger than the public runner accepts.";

/// Runs one `gh` command and returns its standard output.
pub(super) trait Gh {
    async fn run(&self, args: &[String]) -> Result<Vec<u8>>;
}
/// Time since the worker started waiting, and sleeping.
pub(super) trait Clock {
    fn elapsed(&self) -> Duration;
    /// Seconds since the Unix epoch, to age the inputs a failed check left behind.
    fn unix_now(&self) -> u64;
    async fn sleep(&self, duration: Duration);
}

struct RealGh;
impl Gh for RealGh {
    async fn run(&self, args: &[String]) -> Result<Vec<u8>> {
        let mut cmd = Command::new("gh");
        cmd.args(args)
            .env("GH_PROMPT_DISABLED", "1")
            .env("NO_COLOR", "1")
            .stdin(Stdio::null())
            .kill_on_drop(true);
        // `gh run download` writes an artifact to disk. Apply the same scratch watchdog,
        // and drain its progress log without collecting unbounded output.
        let download_dir = args
            .windows(2)
            .find(|w| w[0] == "-D")
            .map(|w| PathBuf::from(&w[1]));
        cmd.stdout(Stdio::piped())
            .stderr(Stdio::piped())
            .process_group(0);
        if let Some(dir) = &download_dir {
            check_disk(dir)?;
        }
        let mut child = cmd.spawn().map_err(|e| {
            eprintln!("fixture-check: could not start gh: {e}");
            Error::Retry("gh")
        })?;
        let pid = child.id().ok_or(Error::Retry("spawn"))?;
        let stdout = child.stdout.take().ok_or(Error::Retry("pipe"))?;
        let stderr = child.stderr.take().ok_or(Error::Retry("pipe"))?;
        let result = tokio::time::timeout(GH_CALL_LIMIT, async {
            tokio::select! {
                out = async { tokio::try_join!(
                    async { child.wait().await.map_err(Error::from) },
                    gh_stdout(stdout),
                    bounded(stderr)
                ) } => out,
                result = async {
                    if let Some(dir) = &download_dir { watch_disk(dir).await }
                    else { std::future::pending::<Result<()>>().await }
                } => { result?; unreachable!() },
            }
        })
        .await;
        unsafe {
            libc::kill(-(pid as i32), libc::SIGKILL);
        }
        let _ = child.wait().await;
        let (status, stdout, stderr) = result.map_err(|_| Error::Retry("gh timeout"))??;
        if let Some(dir) = &download_dir {
            check_disk(dir)?;
        }
        if !status.success() {
            let message = String::from_utf8_lossy(&stderr);
            let line: String = message
                .lines()
                .next()
                .unwrap_or("")
                .chars()
                .filter(|c| !c.is_control())
                .take(200)
                .collect();
            eprintln!("fixture-check: gh failed: {line}");
            return Err(Error::Retry("gh"));
        }
        Ok(stdout)
    }
}
async fn gh_stdout<R: AsyncRead + Unpin>(reader: R) -> Result<Vec<u8>> {
    let mut bytes = Vec::new();
    reader
        .take((LIST_CAP + 1) as u64)
        .read_to_end(&mut bytes)
        .await?;
    if bytes.len() > LIST_CAP {
        return Err(Error::Retry("gh response limit"));
    }
    Ok(bytes)
}
struct RealClock(Instant);
impl Clock for RealClock {
    fn elapsed(&self) -> Duration {
        self.0.elapsed()
    }
    fn unix_now(&self) -> u64 {
        std::time::SystemTime::now()
            .duration_since(std::time::UNIX_EPOCH)
            .map_or(0, |d| d.as_secs())
    }
    async fn sleep(&self, duration: Duration) {
        tokio::time::sleep(duration).await;
    }
}

fn args(parts: &[&str]) -> Vec<String> {
    parts.iter().map(|s| (*s).to_owned()).collect()
}
fn json_of(bytes: &[u8]) -> Result<Value> {
    serde_json::from_slice(bytes).map_err(|_| Error::Retry("gh json"))
}

/// The cadmpeg commit inside the VM checker's version line: its last 7 to 40 hex digit word.
pub(super) fn hex_rev(version: &str) -> Option<String> {
    version
        .split(|c: char| !c.is_ascii_alphanumeric())
        .rev()
        .find(|w| (7..=40).contains(&w.len()) && w.bytes().all(|b| b.is_ascii_hexdigit()))
        .map(str::to_ascii_lowercase)
}
/// The release tag (`v0.28.0`) for a `solidcraft-cli 0.28.0` version line.
pub(super) fn solidcraft_tag(version: &str) -> Option<String> {
    version
        .split_whitespace()
        .find(|w| {
            let parts: Vec<&str> = w.split('.').collect();
            parts.len() == 3
                && parts
                    .iter()
                    .all(|p| (1..=6).contains(&p.len()) && p.bytes().all(|b| b.is_ascii_digit()))
        })
        .map(|w| format!("v{w}"))
}
fn asset_ext_ok(ext: &str) -> bool {
    (1..=16).contains(&ext.len()) && ext.bytes().all(|b| b.is_ascii_alphanumeric() || b == b'_')
}

/// One pair to check on GitHub.
pub(super) struct Request<'a> {
    pub(super) pair: &'a Pair,
    /// Random, fresh for every dispatch; the workflow echoes it in the run name.
    pub(super) request_id: String,
    pub(super) native: &'a Path,
    pub(super) step: Option<&'a Path>,
    pub(super) cadmpeg_rev: String,
    pub(super) solidcraft_version: String,
    /// The VM checker's own version lines, which the run's tools must match.
    pub(super) vm_cadmpeg: String,
    pub(super) vm_solidcraft: String,
    pub(super) timeout: Duration,
    pub(super) limit: Duration,
}
/// A verified run: the report to post, and the preview picture if there is one.
pub(super) struct Checked {
    pub(super) report: Report,
    /// The PNG and where it came from (`native` or `step`).
    pub(super) preview: Option<(Vec<u8>, String)>,
    pub(super) reader: String,
    pub(super) renderer: String,
}

/// Seconds since the Unix epoch of a GitHub timestamp such as `2026-11-24T20:41:07Z`.
pub(super) fn unix_of(stamp: &str) -> Option<u64> {
    let b = stamp.as_bytes();
    if b.len() < 19 || b[4] != b'-' || b[7] != b'-' || b[13] != b':' || b[16] != b':' {
        return None;
    }
    let n = |r: std::ops::Range<usize>| stamp.get(r)?.parse::<i64>().ok();
    let (y, m, d) = (n(0..4)?, n(5..7)?, n(8..10)?);
    let (h, mi, s) = (n(11..13)?, n(14..16)?, n(17..19)?);
    if !(1..=12).contains(&m) || !(1..=31).contains(&d) || h > 23 || mi > 59 || s > 60 {
        return None;
    }
    // Days from the civil date (Howard Hinnant's algorithm).
    let y = if m <= 2 { y - 1 } else { y };
    let era = y.div_euclid(400);
    let yoe = y - era * 400;
    let doy = (153 * (m + if m > 2 { -3 } else { 9 }) + 2) / 5 + d - 1;
    let doe = yoe * 365 + yoe / 4 - yoe / 100 + doy;
    let days = era * 146_097 + doe - 719_468;
    u64::try_from(days * 86_400 + h * 3600 + mi * 60 + s).ok()
}

/// The draft release that holds inputs, created when missing. A successful check deletes its own
/// inputs, and a failed one keeps them for `KEEP_FAILED_INPUTS` so it can be run again; only
/// inputs older than that (or with no readable date) are removed here.
async fn ensure_release<G: Gh, C: Clock>(gh: &G, clock: &C) -> Result<u64> {
    let listing = gh
        .run(&args(&[
            "api",
            "--paginate",
            &format!("repos/{REPO}/releases?per_page=100"),
        ]))
        .await?;
    let mut releases = Vec::new();
    for page in serde_json::Deserializer::from_slice(&listing).into_iter::<Vec<Value>>() {
        releases.extend(page.map_err(|_| Error::Retry("gh json"))?);
    }
    let found = releases
        .iter()
        .find(|r| r["tag_name"] == INPUTS_TAG)
        .cloned();
    let Some(release) = found else {
        let created = gh
            .run(&args(&[
                "api",
                "--method",
                "POST",
                &format!("repos/{REPO}/releases"),
                "-f",
                &format!("tag_name={INPUTS_TAG}"),
                "-f",
                "name=Check inputs",
                "-f",
                "body=Files of one pair while a check runs. They are removed afterwards.",
                "-F",
                "draft=true",
            ]))
            .await?;
        return json_of(&created)?["id"]
            .as_u64()
            .ok_or(Error::Retry("gh json"));
    };
    // Public files must never sit on a published release.
    if release["draft"] != true {
        eprintln!("fixture-check: the {INPUTS_TAG} release is published; refusing to use it");
        return Err(Error::Retry("release"));
    }
    for asset in release["assets"].as_array().into_iter().flatten() {
        if let (Some(id), Some(name)) = (asset["id"].as_u64(), asset["name"].as_str()) {
            let age = asset["created_at"]
                .as_str()
                .and_then(unix_of)
                .map(|t| clock.unix_now().saturating_sub(t));
            if name.starts_with("pair-") && age.is_none_or(|a| a >= KEEP_FAILED_INPUTS) {
                let _ = delete_asset(gh, id).await;
            }
        }
    }
    release["id"].as_u64().ok_or(Error::Retry("gh json"))
}
async fn upload<G: Gh>(gh: &G, release: u64, name: &str, path: &Path) -> Result<u64> {
    let url =
        format!("https://uploads.github.com/repos/{REPO}/releases/{release}/assets?name={name}");
    let path = path.to_str().ok_or(Error::Retry("path"))?;
    let out = gh
        .run(&args(&[
            "api",
            "--method",
            "POST",
            "-H",
            "Content-Type: application/octet-stream",
            &url,
            "--input",
            path,
        ]))
        .await?;
    json_of(&out)?["id"].as_u64().ok_or(Error::Retry("gh json"))
}
async fn delete_asset<G: Gh>(gh: &G, id: u64) -> Result<()> {
    gh.run(&args(&[
        "api",
        "--method",
        "DELETE",
        &format!("repos/{REPO}/releases/assets/{id}"),
    ]))
    .await
    .map(|_| ())
}

/// Wait for the run named with `request_id` to finish; its database id. Looks at most every
/// `POLL`, and gives up (cancelling the run) after `limit`.
async fn wait_for_run<G: Gh, C: Clock>(
    gh: &G,
    clock: &C,
    pair_id: u64,
    request_id: &str,
    limit: Duration,
) -> Result<u64> {
    let mut failures = 0;
    let mut found = None;
    loop {
        clock.sleep(POLL).await;
        let title = format!("pair {pair_id} {request_id}");
        match gh
            .run(&args(&[
                "run",
                "list",
                "--workflow",
                WORKFLOW,
                "-R",
                REPO,
                "--json",
                "databaseId,displayTitle,status,conclusion",
                "--limit",
                "50",
            ]))
            .await
            .and_then(|out| json_of(&out))
        {
            Ok(runs) => {
                failures = 0;
                let run = runs.as_array().into_iter().flatten().find(|r| {
                    r["displayTitle"]
                        .as_str()
                        .is_some_and(|t| t.contains(&title))
                });
                if let Some(id) = run.and_then(|r| r["databaseId"].as_u64()) {
                    found = Some(id);
                    if run.is_some_and(|r| r["status"] == "completed") {
                        return Ok(id);
                    }
                }
            }
            Err(_) => {
                failures += 1;
                if failures >= LIST_FAILURES {
                    return Err(Error::Retry("gh"));
                }
            }
        }
        if found.is_none() && clock.elapsed() >= FIND_LIMIT {
            eprintln!("fixture-check: the dispatched run never appeared");
            return Err(Error::Retry("run missing"));
        }
        if clock.elapsed() >= limit {
            if let Some(id) = found {
                let _ = gh
                    .run(&args(&["run", "cancel", &id.to_string(), "-R", REPO]))
                    .await;
            }
            return Err(Error::Retry("timeout"));
        }
    }
}

/// The step of the run that stopped, from the run's own step list: the last tool step that did not
/// finish. Preview and version steps never stop a pair.
fn stopped_step(result: &Value) -> Option<Step> {
    result["steps"]
        .as_array()?
        .iter()
        .rev()
        .filter(|s| s["status"].as_str().is_some_and(|status| status != "ok"))
        .find_map(|s| {
            let label = s["step"].as_str()?;
            if label.ends_with(".check") {
                Some(Step::Check)
            } else if label.ends_with(".convert") && !label.starts_with("preview") {
                Some(Step::Convert)
            } else if label.ends_with(".eval") {
                Some(Step::Eval)
            } else {
                None
            }
        })
}
/// The run's `stopped` word as the large-file worker's `Why`; the same words as `why_of`.
fn stopped_why(word: &str) -> Option<Why> {
    match word {
        "timeout" => Some(Why::TimeLimit),
        "too large to check here" => Some(Why::MemoryLimit),
        "convert failed" | "eval failed" => Some(Why::ToolError),
        "output limit" => Some(Why::OutputLimit),
        _ => None,
    }
}

#[derive(Deserialize)]
struct Wire {
    status: String,
    reason: String,
    cadmpeg_rev: String,
    #[serde(default)]
    metrics: BTreeMap<String, f64>,
    #[serde(default)]
    losses: BTreeSet<String>,
}

/// Check `result.json` and the files next to it against the request.
fn verify(req: &Request<'_>, dir: &Path) -> Result<Checked> {
    let path = dir.join("result.json");
    let size = fs::metadata(&path)
        .map_err(io_at("reading the run's result", &path))?
        .len();
    if size > PUBLIC_RESULT_DISK_CAP {
        return Err(Error::Retry("result size"));
    }
    let result = summary::read(&path, PUBLIC_RESULT_DISK_CAP)?;
    let same = |value: &Value, expected: &str| {
        value
            .as_str()
            .is_some_and(|v| v.eq_ignore_ascii_case(expected))
    };
    let step_ok = match (&req.pair.step_sha256, req.pair.has_step) {
        (Some(hash), true) => same(&result["step_sha256"], hash),
        _ => result["step_sha256"].is_null(),
    };
    if result["schema"] != 1
        || result["pair_id"] != req.pair.id
        || !same(&result["native_sha256"], &req.pair.native_sha256)
        || !step_ok
    {
        eprintln!("fixture-check: the run's result is for other files than the portal's");
        return Err(Error::Retry("hash mismatch"));
    }
    let (Some(cadmpeg), Some(renderer)) = (
        result["tools"]["cadmpeg"].as_str(),
        result["tools"]["solidcraft_cli"].as_str(),
    ) else {
        eprintln!("fixture-check: the run did not report its tool versions");
        return Err(Error::Retry("version mismatch"));
    };
    for (tool, run, vm) in [
        ("cadmpeg", cadmpeg, req.vm_cadmpeg.as_str()),
        ("solidcraft-cli", renderer, req.vm_solidcraft.as_str()),
    ] {
        if run != vm {
            eprintln!("fixture-check: {tool} version mismatch: run={run} VM={vm}; posting nothing");
            return Err(Error::Retry("version mismatch"));
        }
    }
    let wire: Wire =
        serde_json::from_value(result["report"].clone()).map_err(|_| Error::Retry("no report"))?;
    if !matches!(
        wire.status.as_str(),
        "pass" | "partial" | "fail" | "unknown"
    ) || wire.metrics.len() > 50
        || wire.metrics.values().any(|v| !v.is_finite())
        || wire.losses.len() > 50
    {
        return Err(Error::Retry("report"));
    }
    let mut report = Report::new(&wire.status, &wire.reason, &wire.cadmpeg_rev);
    report.metrics = wire.metrics;
    report.losses = wire.losses;
    report.reader = Some(cadmpeg.to_owned());
    report.renderer = Some(renderer.to_owned());
    // A tool step that hit a limit is recorded as the large-file worker records it.
    if result["outcome"].as_str().is_some_and(|o| o != "ok") {
        let why = result["stopped"].as_str().and_then(stopped_why);
        if let (Some(why), Some(step)) = (why, stopped_step(&result)) {
            let file = if step == Step::Eval {
                req.step.unwrap_or(req.native)
            } else {
                req.native
            };
            let stop = Stop {
                step,
                why,
                size: fs::metadata(file).ok().map(|m| m.len()),
            };
            if stop.replaces_reason() {
                report.reason = stop.reason(req.timeout).chars().take(300).collect();
            }
            report.stopped_step = Some(stop.step.code());
            report.stopped_why = Some(stop.why.code());
        }
    }
    let mut preview = None;
    if result["preview"]["file"] == "preview.png" {
        let source = result["preview"]["source"].as_str().unwrap_or("native");
        if let (true, Ok(png)) = (
            matches!(source, "native" | "step"),
            (|| -> std::io::Result<Vec<u8>> {
                let mut bytes = Vec::new();
                std::io::Read::read_to_end(
                    &mut std::io::Read::take(
                        fs::File::open(dir.join("preview.png"))?,
                        (PNG_CAP + 1) as u64,
                    ),
                    &mut bytes,
                )?;
                Ok(bytes)
            })(),
        ) {
            if valid_png(&png) {
                preview = Some((png, source.to_owned()));
            }
        }
    }
    Ok(Checked {
        report,
        preview,
        reader: cadmpeg.to_owned(),
        renderer: renderer.to_owned(),
    })
}

/// Hand the pair's files to GitHub, wait for the run, and verify its result. The uploaded assets
/// are deleted after a successful check only. After an `Err` they stay on the release for
/// `KEEP_FAILED_INPUTS`, so the check can be run again (`ensure_release` removes old ones). An
/// `Err` posts nothing and leaves the portal's lease to expire, like the large-file worker's
/// retry path.
pub(super) async fn check_pair<G: Gh, C: Clock>(
    gh: &G,
    clock: &C,
    req: &Request<'_>,
    work: &Path,
) -> Result<Checked> {
    let release = ensure_release(gh, clock).await?;
    let mut assets = Vec::new();
    let result = run_on_github(gh, clock, req, release, work, &mut assets).await;
    if result.is_ok() {
        for id in assets {
            if delete_asset(gh, id).await.is_err() {
                eprintln!(
                    "fixture-check: could not delete an uploaded input; a later run removes it after {} days",
                    KEEP_FAILED_INPUTS / 86_400
                );
            }
        }
    }
    result
}
async fn run_on_github<G: Gh, C: Clock>(
    gh: &G,
    clock: &C,
    req: &Request<'_>,
    release: u64,
    work: &Path,
    assets: &mut Vec<u64>,
) -> Result<Checked> {
    let (id, rid) = (req.pair.id, &req.request_id);
    if !asset_ext_ok(&req.pair.native_ext) {
        return Err(Error::Retry("file type"));
    }
    let native_asset = format!("pair-{id}-{rid}.{}", req.pair.native_ext);
    assets.push(upload(gh, release, &native_asset, req.native).await?);
    let mut step_asset = String::new();
    if let Some(step) = req.step {
        step_asset = format!("pair-{id}-{rid}-step.step");
        assets.push(upload(gh, release, &step_asset, step).await?);
    }
    let inputs = [
        format!("pair_id={id}"),
        format!("release_tag={INPUTS_TAG}"),
        format!("native_asset={native_asset}"),
        format!("step_asset={step_asset}"),
        format!("cadmpeg_rev={}", req.cadmpeg_rev),
        format!("solidcraft_version={}", req.solidcraft_version),
        format!("timeout_secs={}", req.timeout.as_secs()),
        format!("request_id={rid}"),
    ];
    let mut dispatch = args(&["workflow", "run", WORKFLOW, "-R", REPO, "--ref", "main"]);
    for input in inputs {
        dispatch.push("-f".into());
        dispatch.push(input);
    }
    gh.run(&dispatch).await?;
    let run = wait_for_run(gh, clock, id, rid, req.limit).await?;
    let dir = work.join("result");
    fs::create_dir_all(&dir).map_err(io_at("creating the result folder", &dir))?;
    gh.run(&args(&[
        "run",
        "download",
        &run.to_string(),
        "-R",
        REPO,
        "-n",
        &format!("pair-{id}-result"),
        "-D",
        dir.to_str().ok_or(Error::Retry("path"))?,
    ]))
    .await?;
    verify(req, &dir)
}

async fn post_preview(portal: &Portal, id: u64, checked: &Checked) -> Result<()> {
    let Some((png, source)) = &checked.preview else {
        return Err(Error::Retry("no preview"));
    };
    let mut query = vec![
        ("source", source.clone()),
        ("renderer", checked.renderer.clone()),
    ];
    if source == "native" {
        query.push(("reader", checked.reader.clone()));
    }
    let response = portal
        .client
        .post(format!("{}/api/check/pairs/{id}/preview", portal.base))
        .query(&query)
        .bearer_auth(&portal.token)
        .header(reqwest::header::CONTENT_TYPE, "image/png")
        .body(png.clone())
        .send()
        .await?;
    if response.status() != reqwest::StatusCode::NO_CONTENT {
        return Err(Error::Retry("upload failed"));
    }
    Ok(())
}

pub(super) async fn run(config: &Config) -> Result<()> {
    let portal = connect(config)?;
    let (pairs, http, bytes) = fetch_list(&portal, "public").await?;
    let listed = pairs.pairs.len();
    let (Some(vm_cadmpeg), Some(vm_solidcraft)) = (
        pairs.versions.cadmpeg.clone(),
        pairs.versions.solidcraft_cli.clone(),
    ) else {
        eprintln!(
            "fixture-check: the portal reports no tool versions yet; the VM checker seeds them"
        );
        return Err(Error::Retry("version mismatch"));
    };
    let (Some(cadmpeg_rev), Some(solidcraft_version)) = (
        pairs
            .versions
            .cadmpeg_rev
            .as_deref()
            .and_then(hex_rev)
            .or_else(|| hex_rev(&vm_cadmpeg)),
        solidcraft_tag(&vm_solidcraft),
    ) else {
        eprintln!("fixture-check: cannot read a cadmpeg commit and a SolidCraft release from the VM's version lines");
        return Err(Error::Retry("version mismatch"));
    };
    if !(10..=6000).contains(&config.timeout.as_secs()) {
        return Err(Error::Retry("configuration"));
    }
    let limit = (config.timeout * 3 + Duration::from_secs(3600)).min(MAX_WAIT);
    // At most one pair per run: a run can take hours, and the timer starts the next one.
    for pair in pairs.pairs.iter().filter(|p| !p.is_test) {
        if !claim(&portal, pair.id).await? {
            continue;
        }
        let start = Instant::now();
        if pair.native_size > ASSET_CAP || pair.step_size.is_some_and(|n| n > ASSET_CAP) {
            let report = Report::new("fail", TOO_BIG_FOR_RUNNER, &vm_cadmpeg);
            deliver(&portal, pair.id, &report).await?;
            eprintln!(
                "{}",
                pair_line(pair.id, &report, start.elapsed(), "skipped")
            );
            return Ok(());
        }
        if !asset_ext_ok(&pair.native_ext) {
            return Err(Error::Retry("file type"));
        }
        let scratch = Scratch::new(&config.scratch)?;
        let native = scratch.0.join(format!("native.{}", pair.native_ext));
        portal.download(pair, "native", &native).await?;
        let step = scratch.0.join("reference.step");
        if pair.has_step {
            portal.download(pair, "step", &step).await?;
        }
        let req = Request {
            pair,
            request_id: format!("{:016x}", rand::thread_rng().gen::<u64>()),
            native: &native,
            step: pair.has_step.then_some(step.as_path()),
            cadmpeg_rev: cadmpeg_rev.clone(),
            solidcraft_version: solidcraft_version.clone(),
            vm_cadmpeg: vm_cadmpeg.clone(),
            vm_solidcraft: vm_solidcraft.clone(),
            timeout: config.timeout,
            limit,
        };
        let checked = check_pair(&RealGh, &RealClock(Instant::now()), &req, &scratch.0).await?;
        // The preview goes first: the final status removes the worker's access to the pair.
        let preview = if checked.preview.is_none() {
            "skipped".to_owned()
        } else {
            match post_preview(&portal, pair.id, &checked).await {
                Ok(()) => "ok".to_owned(),
                Err(e) => format!("failed ({})", log_preview(e)),
            }
        };
        deliver(&portal, pair.id, &checked.report).await?;
        eprintln!(
            "{}",
            pair_line(pair.id, &checked.report, start.elapsed(), &preview)
        );
        return Ok(());
    }
    eprintln!("{}", run_line("public", http, bytes, listed, 0));
    Ok(())
}
