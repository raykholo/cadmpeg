//! Private, one-shot pair checker. Only curated numeric results cross the HTTP boundary.
use rand::Rng;
use reqwest::{Client, Response};
use serde::{Deserialize, Serialize};
use serde_json::Value;
use sha2::{Digest, Sha256};
use std::{
    collections::{BTreeMap, BTreeSet},
    env, fs,
    os::unix::{fs::DirBuilderExt, process::ExitStatusExt},
    path::{Path, PathBuf},
    process::Stdio,
    time::{Duration, Instant},
};
use tokio::{
    io::{AsyncRead, AsyncReadExt},
    process::Command,
};

const OUTPUT_CAP: usize = 4 * 1024 * 1024;
const DOWNLOAD_CAP: u64 = 100 * 1024 * 1024;
type Result<T> = std::result::Result<T, Error>;
#[derive(Debug)]
enum Error {
    Retry(&'static str),
    File(String),
}
impl From<std::io::Error> for Error {
    fn from(_: std::io::Error) -> Self {
        Self::Retry("io")
    }
}
impl From<reqwest::Error> for Error {
    fn from(_: reqwest::Error) -> Self {
        Self::Retry("http")
    }
}

struct Config {
    cadmpeg: PathBuf,
    scratch: PathBuf,
    timeout: Duration,
    memory: u64,
    cap: usize,
    recheck: bool,
}
fn number(name: &str, default: u64) -> Result<u64> {
    match env::var(name) {
        Ok(s) => s
            .parse()
            .ok()
            .filter(|n| *n > 0)
            .ok_or(Error::Retry("configuration")),
        Err(_) => Ok(default),
    }
}
impl Config {
    fn load() -> Result<Self> {
        Ok(Self {
            cadmpeg: env::var_os("FIXTURE_CADMPEG")
                .unwrap_or_else(|| "/opt/fixture-portal/bin/cadmpeg".into())
                .into(),
            scratch: env::var_os("FIXTURE_CHECK_SCRATCH")
                .unwrap_or_else(|| env::temp_dir().into_os_string())
                .into(),
            timeout: Duration::from_secs(number("FIXTURE_CHECK_TIMEOUT_SECS", 300)?),
            memory: number("FIXTURE_CHECK_MEMORY_BYTES", 4 * 1024 * 1024 * 1024)?,
            cap: number("FIXTURE_CHECK_CAP", 20)?.min(1000) as usize,
            recheck: env::args().any(|s| s == "--recheck"),
        })
    }
}
struct Scratch(PathBuf);
impl Scratch {
    fn new(root: &Path) -> Result<Self> {
        for _ in 0..10 {
            let path = root.join(format!(
                "fixture-check-{:032x}",
                rand::thread_rng().gen::<u128>()
            ));
            match fs::DirBuilder::new().mode(0o700).create(&path) {
                Ok(()) => return Ok(Self(path)),
                Err(e) if e.kind() == std::io::ErrorKind::AlreadyExists => continue,
                Err(e) => return Err(e.into()),
            }
        }
        Err(Error::Retry("scratch"))
    }
}
impl Drop for Scratch {
    fn drop(&mut self) {
        let _ = fs::remove_dir_all(&self.0);
    }
}

async fn bounded<R: AsyncRead + Unpin>(reader: R) -> Result<Vec<u8>> {
    let mut bytes = Vec::new();
    reader
        .take((OUTPUT_CAP + 1) as u64)
        .read_to_end(&mut bytes)
        .await?;
    if bytes.len() > OUTPUT_CAP {
        return Err(Error::Retry("output limit"));
    }
    Ok(bytes)
}
async fn invoke(config: &Config, cwd: &Path, args: &[&str]) -> Result<(bool, Vec<u8>)> {
    let mut cmd = Command::new(&config.cadmpeg);
    cmd.args(args)
        .current_dir(cwd)
        .env_clear()
        .env("PATH", "/usr/bin:/bin")
        .env("HOME", cwd)
        .env("TMPDIR", cwd)
        .stdin(Stdio::null())
        .stdout(Stdio::piped())
        .stderr(Stdio::piped())
        .kill_on_drop(true);
    let memory = config.memory;
    // Only async-signal-safe syscalls between fork and exec. Give each invocation its own
    // process group so deadlines and pipe limits also terminate descendants.
    unsafe {
        cmd.pre_exec(move || {
            if libc::setpgid(0, 0) != 0 {
                return Err(std::io::Error::last_os_error());
            }
            let limit = libc::rlimit {
                rlim_cur: memory as libc::rlim_t,
                rlim_max: memory as libc::rlim_t,
            };
            let no_core = libc::rlimit {
                rlim_cur: 0,
                rlim_max: 0,
            };
            if libc::setrlimit(libc::RLIMIT_CORE, &no_core) != 0
                || libc::setrlimit(libc::RLIMIT_AS, &limit) != 0
                || libc::setpriority(libc::PRIO_PROCESS, 0, 10) != 0
            {
                return Err(std::io::Error::last_os_error());
            }
            Ok(())
        });
    }
    let mut child = cmd.spawn()?;
    let pid = child.id().ok_or(Error::Retry("spawn"))?;
    let stdout = child.stdout.take().ok_or(Error::Retry("pipe"))?;
    let stderr = child.stderr.take().ok_or(Error::Retry("pipe"))?;
    let result = tokio::time::timeout(config.timeout, async {
        tokio::try_join!(
            async { child.wait().await.map_err(Error::from) },
            bounded(stdout),
            bounded(stderr)
        )
    })
    .await;
    // Also clean up descendants after a successful parent exit.
    unsafe {
        libc::kill(-(pid as i32), libc::SIGKILL);
    }
    let _ = child.wait().await;
    let (status, out, _) = result.map_err(|_| Error::Retry("timeout"))??;
    if matches!(
        status.signal(),
        Some(libc::SIGKILL | libc::SIGXCPU | libc::SIGABRT | libc::SIGSEGV)
    ) {
        return Err(Error::Retry("resource limit"));
    }
    Ok((status.success(), out))
}
fn json(bytes: &[u8]) -> Result<Value> {
    serde_json::from_slice(bytes).map_err(|_| Error::File("decode invalid_json".into()))
}
fn finite(v: &Value) -> Option<f64> {
    v.as_f64().filter(|n| n.is_finite())
}
fn quantity(v: &Value) -> Option<f64> {
    (v["status"] == "measured")
        .then(|| finite(&v["value"]))
        .flatten()
}
fn code_token(s: &str) -> bool {
    !s.is_empty()
        && s.len() <= 100
        && s.bytes()
            .all(|b| b.is_ascii_alphanumeric() || b"._:-".contains(&b))
}
fn losses(v: &Value, out: &mut BTreeSet<String>) {
    for path in ["/decode_report/losses", "/check_report/losses"] {
        if let Some(items) = v.pointer(path).and_then(Value::as_array) {
            for item in items {
                let c = &item["code"];
                let value = if let Some(s) = c.as_str() {
                    s.to_owned()
                } else if let (Some(ns), Some(code)) = (c["namespace"].as_str(), c["code"].as_str())
                {
                    format!("{ns}:{code}")
                } else {
                    c["kind"].as_str().unwrap_or("").to_owned()
                };
                if code_token(&value) && out.len() < 50 {
                    out.insert(value);
                }
            }
        }
    }
}
#[derive(Debug, Clone)]
struct Analysis {
    rev: Option<String>,
    bodies: f64,
    faces: f64,
    volume: Option<f64>,
    bbox: Option<[f64; 3]>,
    errors: f64,
    warnings: f64,
    seconds: f64,
    losses: BTreeSet<String>,
}
fn parse(check: &Value, measure: &Value) -> Result<Analysis> {
    let findings = check
        .pointer("/check_report/findings")
        .and_then(Value::as_array)
        .ok_or_else(|| Error::File("check invalid_json".into()))?;
    let doc = &measure["measure"]["document"];
    let count = |key: &str| {
        doc[key]
            .as_u64()
            .map(|n| n as f64)
            .ok_or_else(|| Error::File("measure invalid_json".into()))
    };
    let b = &doc["bbox"];
    let bbox = (|| {
        if b["status"] != "measured" {
            return None;
        }
        let mut extents = [0.; 3];
        for (i, extent) in extents.iter_mut().enumerate() {
            *extent = finite(&b["max"][i])? - finite(&b["min"][i])?;
            if !extent.is_finite() || *extent < 0. {
                return None;
            }
        }
        Some(extents)
    })();
    let mut codes = BTreeSet::new();
    losses(check, &mut codes);
    losses(measure, &mut codes);
    Ok(Analysis {
        rev: check["generator"]
            .as_str()
            .filter(|s| {
                s.len() <= 150
                    && s.bytes()
                        .all(|c| c.is_ascii_alphanumeric() || b" ._+-".contains(&c))
            })
            .map(str::to_owned),
        bodies: count("bodies")?,
        faces: count("faces")?,
        volume: quantity(&doc["closed_volume"]),
        bbox,
        errors: findings.iter().filter(|f| f["severity"] == "error").count() as f64,
        warnings: findings
            .iter()
            .filter(|f| f["severity"] == "warning")
            .count() as f64,
        seconds: 0.,
        losses: codes,
    })
}
fn refusal(v: &Value) -> Error {
    let r = &v["refusal"];
    if r["code"] == "resource_limit" {
        return Error::Retry("resource limit");
    }
    // Never echo decoder messages or arbitrary strings: they may contain source paths/data.
    let stage = match r["stage"].as_str() {
        Some("detect") => "detect",
        Some("check") => "check",
        Some("measure") => "measure",
        _ => "decode",
    };
    let class = match r["code"].as_str() {
        Some("unsupported_dialect") => "unsupported_dialect",
        Some("empty_geometry") => "empty_geometry",
        Some("decode_failed") => "decode_failed",
        _ => "refused",
    };
    Error::File(format!("{stage} {class}"))
}
async fn analyze(config: &Config, cwd: &Path, file: &str) -> Result<Analysis> {
    let start = Instant::now();
    let (ok, bytes) = invoke(config, cwd, &["check", "--json", file]).await?;
    let check = json(&bytes)?;
    if (!ok || check["status"] == "refused")
        && (check["refusal"]["code"] != "check_failed"
            || check.pointer("/check_report/findings").is_none())
    {
        return Err(refusal(&check));
    }
    let (ok, bytes) = invoke(config, cwd, &["measure", "--json", file]).await?;
    let measure = json(&bytes)?;
    if !ok || measure["status"] == "refused" {
        return Err(refusal(&measure));
    }
    let mut a = parse(&check, &measure)?;
    a.seconds = start.elapsed().as_secs_f64();
    Ok(a)
}
fn verdict(native: &Analysis, step: Option<&Analysis>) -> (&'static str, String) {
    if native.errors > 0. {
        return (
            "partial",
            format!(
                "check_errors: native {} vs expected 0{}",
                native.errors,
                if step.is_none() {
                    "; no STEP reference"
                } else {
                    ""
                }
            ),
        );
    }
    let Some(step) = step else {
        return ("pass", "no STEP reference".into());
    };
    if step.errors > 0. {
        return (
            "partial",
            format!("check_errors: STEP {} vs expected 0", step.errors),
        );
    }
    for (key, a, b, tol) in [
        ("bodies", Some(native.bodies), Some(step.bodies), 0.),
        ("faces", Some(native.faces), Some(step.faces), 0.),
        (
            "volume_mm3",
            native.volume,
            step.volume,
            step.volume.unwrap_or(0.).abs() * 0.001,
        ),
    ] {
        match (a, b) {
            (Some(a), Some(b)) if (a - b).abs() <= tol => (),
            (Some(a), Some(b)) => return ("partial", format!("{key}: native {a} vs STEP {b}")),
            _ => {
                return (
                    "partial",
                    format!(
                        "{key}: native {} vs STEP {}",
                        a.map_or("unavailable".into(), |n| n.to_string()),
                        b.map_or("unavailable".into(), |n| n.to_string())
                    ),
                )
            }
        }
    }
    match (native.bbox, step.bbox) {
        (Some(a), Some(b)) => {
            let tol = 0.01_f64.max(1e-5 * b.iter().map(|v| v * v).sum::<f64>().sqrt());
            for i in 0..3 {
                if (a[i] - b[i]).abs() > tol {
                    return (
                        "partial",
                        format!(
                            "bbox_{}: native {} vs STEP {}",
                            ["dx", "dy", "dz"][i],
                            a[i],
                            b[i]
                        ),
                    );
                }
            }
        }
        _ => return ("partial", "bbox: native or STEP unavailable".into()),
    }
    ("pass", "matches STEP reference".into())
}
#[derive(Debug, Serialize)]
struct Report {
    status: String,
    reason: String,
    cadmpeg_rev: String,
    metrics: BTreeMap<String, f64>,
    losses: BTreeSet<String>,
}
impl Report {
    fn new(status: &str, reason: &str, rev: &str) -> Self {
        Self {
            status: status.into(),
            reason: reason.chars().take(300).collect(),
            cadmpeg_rev: rev.into(),
            metrics: BTreeMap::new(),
            losses: BTreeSet::new(),
        }
    }
    fn add(&mut self, prefix: &str, a: &Analysis) {
        if prefix == "native" {
            if let Some(rev) = &a.rev {
                self.cadmpeg_rev.clone_from(rev);
            }
        }
        for (k, v) in [
            ("bodies", Some(a.bodies)),
            ("faces", Some(a.faces)),
            ("volume_mm3", a.volume),
            ("check_errors", Some(a.errors)),
            ("check_warnings", Some(a.warnings)),
            ("seconds", Some(a.seconds)),
        ] {
            if let Some(v) = v {
                self.metrics.insert(format!("{prefix}_{k}"), v);
            }
        }
        if let Some(b) = a.bbox {
            for (k, v) in ["dx", "dy", "dz"].iter().zip(b) {
                self.metrics.insert(format!("{prefix}_bbox_{k}"), v);
            }
        }
        self.losses.extend(a.losses.iter().cloned());
        self.losses = self.losses.iter().take(50).cloned().collect();
    }
}
#[derive(Deserialize)]
struct Pair {
    id: u64,
    native_ext: String,
    native_sha256: String,
    native_size: u64,
    has_step: bool,
    step_sha256: Option<String>,
    step_size: Option<u64>,
}
#[derive(Deserialize)]
struct Pairs {
    pairs: Vec<Pair>,
}
struct Portal {
    client: Client,
    base: String,
    token: String,
}
impl Portal {
    async fn get(&self, path: &str) -> Result<Response> {
        Ok(self
            .client
            .get(format!("{}{path}", self.base))
            .bearer_auth(&self.token)
            .send()
            .await?
            .error_for_status()?)
    }
    async fn post(&self, id: u64, report: &Report) -> Result<()> {
        self.client
            .post(format!("{}/api/check/pairs/{id}/status", self.base))
            .bearer_auth(&self.token)
            .json(report)
            .send()
            .await?
            .error_for_status()?;
        Ok(())
    }
    async fn download(&self, pair: &Pair, kind: &str, path: &Path) -> Result<()> {
        let mut response = self
            .get(&format!("/api/check/pairs/{}/{kind}", pair.id))
            .await?;
        let expected_size = if kind == "native" {
            Some(pair.native_size)
        } else {
            pair.step_size
        };
        let hash = if kind == "native" {
            Some(pair.native_sha256.as_str())
        } else {
            pair.step_sha256.as_deref()
        }
        .ok_or_else(|| Error::File("download mismatch".into()))?;
        let content_length = response.content_length();
        let mut file = tokio::fs::File::create(path).await?;
        let mut sha = Sha256::new();
        let mut size = 0;
        while let Some(chunk) = response.chunk().await? {
            size += chunk.len() as u64;
            if size > DOWNLOAD_CAP || expected_size.is_some_and(|n| size > n) {
                return Err(Error::File("download mismatch".into()));
            }
            sha.update(&chunk);
            tokio::io::AsyncWriteExt::write_all(&mut file, &chunk).await?;
        }
        if expected_size.is_some_and(|n| size != n)
            || content_length.is_some_and(|n| size != n)
            || format!("{:x}", sha.finalize()) != hash.to_ascii_lowercase()
        {
            return Err(Error::File("download mismatch".into()));
        }
        Ok(())
    }
}
async fn row(portal: &Portal, config: &Config, pair: &Pair, rev: &str) -> Result<Report> {
    let scratch = Scratch::new(&config.scratch)?;
    if pair.native_ext.is_empty()
        || pair.native_ext.len() > 16
        || !pair.native_ext.bytes().all(|c| c.is_ascii_alphanumeric())
    {
        return Err(Error::File("detect invalid_extension".into()));
    }
    let native_name = format!("native.{}", pair.native_ext);
    portal
        .download(pair, "native", &scratch.0.join(&native_name))
        .await?;
    if pair.has_step {
        portal
            .download(pair, "step", &scratch.0.join("reference.step"))
            .await?;
    }
    let native = analyze(config, &scratch.0, &native_name).await?;
    let step = if pair.has_step {
        match analyze(config, &scratch.0, "reference.step").await {
            Ok(a) => Some(a),
            Err(Error::File(_)) => {
                let mut r = Report::new("partial", "STEP unreadable", rev);
                r.add("native", &native);
                return Ok(r);
            }
            Err(e) => return Err(e),
        }
    } else {
        None
    };
    let (status, reason) = verdict(&native, step.as_ref());
    let mut report = Report::new(status, &reason, rev);
    report.add("native", &native);
    if let Some(a) = step {
        report.add("step", &a);
    }
    Ok(report)
}
async fn run() -> Result<()> {
    let config = Config::load()?;
    // A local-only analysis mode for public synthetic fixtures; never contacts the portal.
    let args: Vec<String> = env::args().collect();
    let scratch = Scratch::new(&config.scratch)?;
    let (ok, version) = invoke(&config, &scratch.0, &["--version"]).await?;
    let version = String::from_utf8_lossy(&version);
    let rev = version.trim();
    if !ok
        || rev.len() > 150
        || !rev
            .bytes()
            .all(|c| c.is_ascii_alphanumeric() || b" ._+-".contains(&c))
    {
        return Err(Error::Retry("version"));
    }
    if args.get(1).is_some_and(|s| s == "--analyze") {
        if args.len() != 4 {
            return Err(Error::Retry("arguments"));
        }
        fs::copy(&args[2], scratch.0.join("native.step"))?;
        fs::copy(&args[3], scratch.0.join("reference.step"))?;
        let a = analyze(&config, &scratch.0, "native.step").await?;
        let b = analyze(&config, &scratch.0, "reference.step").await?;
        let (status, reason) = verdict(&a, Some(&b));
        let mut r = Report::new(status, &reason, rev);
        r.add("native", &a);
        r.add("step", &b);
        println!(
            "{}",
            serde_json::to_string(&r).map_err(|_| Error::Retry("json"))?
        );
        return Ok(());
    }
    if args.iter().skip(1).any(|s| s != "--recheck") {
        return Err(Error::Retry("arguments"));
    }
    let token = fs::read_to_string(
        env::var_os("FIXTURE_CHECK_TOKEN_FILE")
            .unwrap_or_else(|| "/etc/fixture-check.token".into()),
    )?;
    let base = env::var("FIXTURE_CHECK_URL").unwrap_or_else(|_| "http://127.0.0.1:8787".into());
    let url = reqwest::Url::parse(&base).map_err(|_| Error::Retry("configuration"))?;
    if url.scheme() != "http"
        || url.host_str() != Some("127.0.0.1")
        || url.path() != "/"
        || url.query().is_some()
        || !url.username().is_empty()
        || url.password().is_some()
    {
        return Err(Error::Retry("configuration"));
    }
    let portal = Portal {
        client: Client::builder()
            .no_proxy()
            .redirect(reqwest::redirect::Policy::none())
            .timeout(Duration::from_secs(60))
            .build()?,
        base: base.trim_end_matches('/').into(),
        token: token.trim().into(),
    };
    let statuses = if config.recheck {
        vec!["new", "partial", "fail"]
    } else {
        vec!["new"]
    };
    let mut seen = BTreeSet::new();
    let mut count = 0;
    for status in statuses {
        let bytes = portal
            .get(&format!("/api/check/pairs?status={status}"))
            .await?;
        if bytes
            .content_length()
            .is_some_and(|n| n > OUTPUT_CAP as u64)
        {
            return Err(Error::Retry("response limit"));
        }
        let mut response = bytes;
        let mut bytes = Vec::new();
        while let Some(chunk) = response.chunk().await? {
            if bytes.len() + chunk.len() > OUTPUT_CAP {
                return Err(Error::Retry("response limit"));
            }
            bytes.extend_from_slice(&chunk);
        }
        let pairs: Pairs =
            serde_json::from_slice(&bytes).map_err(|_| Error::Retry("portal json"))?;
        for pair in pairs.pairs {
            if count >= config.cap {
                return Ok(());
            }
            if !seen.insert(pair.id) {
                continue;
            }
            count += 1;
            let result = async {
                portal
                    .post(pair.id, &Report::new("checked", "", rev))
                    .await?;
                row(&portal, &config, &pair, rev).await
            }
            .await;
            let report = match result {
                Ok(r) => r,
                Err(Error::File(s)) => Report::new("fail", &s, rev),
                Err(Error::Retry(s)) => Report::new("new", &format!("requeued: {s}"), rev),
            };
            if portal.post(pair.id, &report).await.is_err() {
                // A failed final POST may have reached the server. Replace it with a retry
                // result; bound retries so an unavailable portal does not hold the service.
                let retry = Report::new("new", "requeued: http", rev);
                let mut delivered = false;
                for _ in 0..3 {
                    if portal.post(pair.id, &retry).await.is_ok() {
                        delivered = true;
                        break;
                    }
                }
                if !delivered {
                    return Err(Error::Retry("status delivery"));
                }
            }
        }
    }
    Ok(())
}
#[tokio::main]
async fn main() {
    if let Err(e) = run().await {
        match e {
            Error::Retry(s) => eprintln!("fixture-check: {s}"),
            Error::File(s) => eprintln!("fixture-check: {s}"),
        }
        std::process::exit(1);
    }
}

#[cfg(test)]
#[path = "fixture_check/tests.rs"]
mod tests;
