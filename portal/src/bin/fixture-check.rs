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
    process::{ExitStatus, Stdio},
    sync::Mutex,
    time::{Duration, Instant},
};
use tokio::{
    io::{AsyncRead, AsyncReadExt},
    process::Command,
};

#[allow(dead_code)]
#[path = "../formats.rs"]
mod formats;
#[path = "fixture_check/public.rs"]
mod public;

#[allow(dead_code)]
#[path = "../changes.rs"]
mod changes;
#[allow(dead_code)]
#[path = "../check.rs"]
mod check;

// Reports may be much larger than their useful summary.
const REPORT_DISK_CAP: u64 = 512 * 1024 * 1024;
const EXPORT_DISK_CAP: u64 = 2 * 1024 * 1024 * 1024;
const SCRATCH_DISK_CAP: u64 = 4 * 1024 * 1024 * 1024;
const LOG_CAP: usize = 64 * 1024;
const STATE_CAP: usize = 4 * 1024 * 1024;
const LIST_CAP: usize = 4 * 1024 * 1024;
const STEP_SCAN_CAP: usize = 4 * 1024 * 1024;
const STATUS_CAP: usize = 32768;
#[path = "fixture_check/summary.rs"]
mod summary;
const TESSELLATED_REASON: &str = "tessellated STEP: no exact geometry to compare";
const NOT_CHECKABLE_REASON: &str = "not checkable yet: no geometry reader for this format";
const PNG_CAP: usize = 2 * 1024 * 1024;
const DOWNLOAD_CAP: u64 = 300 * 1024 * 1024;
type Result<T> = std::result::Result<T, Error>;
#[derive(Debug)]
enum Error {
    Retry(&'static str),
    File(String),
}
// The retry reason stays a short word for the requeue logic; the error itself goes to the log first,
// so a failed run says which file or address failed and why.
impl From<std::io::Error> for Error {
    fn from(e: std::io::Error) -> Self {
        eprintln!("fixture-check: io error: {e}");
        Self::Retry("io")
    }
}
impl From<reqwest::Error> for Error {
    fn from(e: reqwest::Error) -> Self {
        eprintln!("fixture-check: http error: {e}");
        Self::Retry("http")
    }
}
/// An io error with what was being done and on which path, logged before it becomes a retry.
fn io_at<'a>(what: &'static str, path: &'a Path) -> impl FnOnce(std::io::Error) -> Error + 'a {
    move |e| {
        eprintln!("fixture-check: io error: {what} {}: {e}", path.display());
        Error::Retry("io")
    }
}

struct Config {
    cadmpeg: PathBuf,
    renderer: PathBuf,
    scratch: PathBuf,
    state: PathBuf,
    timeout: Duration,
    memory: u64,
    cap: usize,
    recheck: bool,
    large: bool,
    // The public-pair worker: it runs no CAD tool here; GitHub's runners check the pair.
    public: bool,
    // The VM checker hands CC0 pairs to the public runner only once that worker is set up
    // (FIXTURE_CHECK_PUBLIC_HANDOFF=1 in the VM's env); until then it checks them itself.
    handoff: bool,
    // The large-file worker runs as a user unit on a shared host, without the VM unit's systemd
    // hardening, so its tools run inside bubblewrap (no network, own PID namespace, read-only
    // root). FIXTURE_CHECK_SANDBOX=off turns that off where namespaces can't be made (containers).
    sandbox: bool,
    // The tool step now running and the size of the file it reads, so a failure can say which
    // step stopped. Pairs are checked one at a time, so the last one set is the one that failed.
    running: Mutex<Option<(Step, Option<u64>)>>,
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
/// Shared deadline for recipe and pair rechecks; an in-flight check may finish.
struct RecheckBudget {
    start: Instant,
    limit: Duration,
}
impl RecheckBudget {
    fn expired(&self, now: Instant) -> bool {
        now.duration_since(self.start) >= self.limit
    }
}

impl Config {
    fn load() -> Result<Self> {
        let large = env::args().any(|s| s == "--large");
        let public = env::args().any(|s| s == "--public");
        if large && public {
            return Err(Error::Retry("arguments"));
        }
        Ok(Self {
            large,
            public,
            handoff: env::var("FIXTURE_CHECK_PUBLIC_HANDOFF").as_deref() == Ok("1"),
            sandbox: large && env::var("FIXTURE_CHECK_SANDBOX").as_deref() != Ok("off"),
            cadmpeg: env::var_os("FIXTURE_CADMPEG")
                .unwrap_or_else(|| "/opt/fixture-portal/bin/cadmpeg".into())
                .into(),
            renderer: env::var_os("FIXTURE_SOLIDCRAFT_CLI")
                .unwrap_or_else(|| "/opt/fixture-portal/bin/solidcraft-cli".into())
                .into(),
            scratch: env::var_os("FIXTURE_CHECK_SCRATCH")
                .unwrap_or_else(|| env::temp_dir().into_os_string())
                .into(),
            state: env::var_os("FIXTURE_CHECK_STATE")
                .unwrap_or_else(|| "/var/lib/fixture-check".into())
                .into(),
            timeout: Duration::from_secs(number(
                "FIXTURE_CHECK_TIMEOUT_SECS",
                if large {
                    3600
                } else if public {
                    1800
                } else {
                    300
                },
            )?),
            memory: number(
                "FIXTURE_CHECK_MEMORY_BYTES",
                if large {
                    16 * 1024 * 1024 * 1024
                } else {
                    1200 * 1024 * 1024
                },
            )?,
            cap: number("FIXTURE_CHECK_CAP", 20)?.min(1000) as usize,
            recheck: env::args().any(|s| s == "--recheck"),
            running: Mutex::new(None),
        })
    }
}
/// The tool step of a pair check that can stop a large pair.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
enum Step {
    Check,
    Measure,
    Convert,
    Eval,
}
impl Step {
    /// The machine value posted as `stopped_step`.
    fn code(self) -> &'static str {
        match self {
            Self::Check => "cadmpeg check",
            Self::Measure => "cadmpeg measure",
            Self::Convert => "cadmpeg convert",
            Self::Eval => "solidcraft-cli eval",
        }
    }
    fn who(self) -> &'static str {
        match self {
            Self::Check | Self::Measure | Self::Convert => "cadmpeg",
            Self::Eval => "SolidCraft",
        }
    }
}
/// Why a tool step did not finish. The machine value is posted as `stopped_why`.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
enum Why {
    TimeLimit,
    MemoryLimit,
    ToolError,
    OutputLimit,
}
impl Why {
    fn code(self) -> &'static str {
        match self {
            Self::TimeLimit => "time_limit",
            Self::MemoryLimit => "memory_limit",
            Self::ToolError => "tool_error",
            Self::OutputLimit => "output_limit",
        }
    }
}
/// How a finished (or timed-out) tool process ended. `allocation` is whether its bounded output
/// carried an allocation diagnostic.
fn exit_why(status: &ExitStatus, allocation: bool, timed_out: bool) -> Option<Why> {
    if timed_out {
        return Some(Why::TimeLimit);
    }
    if [libc::SIGKILL, libc::SIGXCPU, libc::SIGABRT, libc::SIGSEGV]
        .iter()
        .any(|signal| status.signal() == Some(*signal) || status.code() == Some(128 + signal))
    {
        return Some(Why::MemoryLimit);
    }
    if status.success() {
        None
    } else if allocation {
        Some(Why::MemoryLimit)
    } else {
        Some(Why::ToolError)
    }
}
/// The `Why` an error from a tool step stands for, when it is one of the step-stopped errors.
fn why_of(error: &Error) -> Option<Why> {
    match error {
        Error::Retry("timeout") => Some(Why::TimeLimit),
        Error::File(s) => match s.as_str() {
            "too large to check here" => Some(Why::MemoryLimit),
            "convert failed" | "eval failed" => Some(Why::ToolError),
            "output limit" => Some(Why::OutputLimit),
            _ => None,
        },
        Error::Retry(_) => None,
    }
}
/// Which step stopped, why, and how big its input was.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
struct Stop {
    step: Step,
    why: Why,
    size: Option<u64>,
}
impl Stop {
    /// The step that was running when `error` came back, if the error says a step stopped.
    fn of(config: &Config, error: &Error) -> Option<Self> {
        let why = why_of(error)?;
        let (step, size) = (*config.running.lock().ok()?)?;
        Some(Self { step, why, size })
    }
    fn object(&self) -> String {
        let what = if self.step == Step::Eval {
            "STEP"
        } else {
            "design file"
        };
        match self.size {
            Some(n) => format!(
                "the {} MB {what}",
                (n.saturating_add(500_000) / 1_000_000).max(1)
            ),
            None => format!("the {what}"),
        }
    }
    fn action(&self) -> String {
        match self.step {
            Step::Convert => format!("converting {} to STEP", self.object()),
            _ => format!("reading {}", self.object()),
        }
    }
    /// The sentence a person reads as the pair's reason.
    fn reason(&self, limit: Duration) -> String {
        let who = self.step.who();
        let action = self.action();
        match self.why {
            Why::MemoryLimit => {
                format!("Too big to check for now: {who} ran out of memory {action}.")
            }
            Why::TimeLimit => {
                let secs = limit.as_secs();
                let span = if secs >= 3600 && secs.is_multiple_of(3600) {
                    format!(
                        "{} hour{}",
                        secs / 3600,
                        if secs == 3600 { "" } else { "s" }
                    )
                } else if secs >= 60 && secs.is_multiple_of(60) {
                    format!("{} minutes", secs / 60)
                } else {
                    format!("{secs} seconds")
                };
                format!("Too big to check for now: {who} did not finish {action} within {span}.")
            }
            Why::OutputLimit => format!(
                "Too big to check for now: the result of {who} {action} is larger than we can keep."
            ),
            Why::ToolError => format!("Could not check: {who} stopped with an error {action}."),
        }
    }
    /// Memory, time, and output limits replace the generic reason; a tool error keeps its own.
    fn replaces_reason(&self) -> bool {
        self.why != Why::ToolError
    }
}
fn set_running(config: &Config, step: Step, file: &Path) {
    let size = fs::metadata(file).ok().map(|m| m.len());
    if let Ok(mut running) = config.running.lock() {
        *running = Some((step, size));
    }
}
struct Scratch(PathBuf);
impl Scratch {
    fn new(root: &Path) -> Result<Self> {
        // Shells canonicalize PWD. Keep HOME and TMPDIR identical even when the host's
        // temporary directory is reached through a symlink (for example /home -> /var/home).
        let root = fs::canonicalize(root).map_err(io_at("opening the scratch root", root))?;
        for _ in 0..10 {
            let path = root.join(format!(
                "fixture-check-{:032x}",
                rand::thread_rng().gen::<u128>()
            ));
            match fs::DirBuilder::new().mode(0o700).create(&path) {
                Ok(()) => return Ok(Self(path)),
                Err(e) if e.kind() == std::io::ErrorKind::AlreadyExists => continue,
                Err(e) => return Err(io_at("creating the scratch folder", &path)(e)),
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

// Drain logs regardless of size, retaining a head and a rolling tail.
async fn bounded<R: AsyncRead + Unpin>(mut reader: R) -> Result<Vec<u8>> {
    let mut head = Vec::new();
    let mut tail = std::collections::VecDeque::new();
    let mut chunk = [0; 8192];
    let mut total = 0;
    loop {
        let n = reader.read(&mut chunk).await?;
        if n == 0 {
            break;
        }
        total += n;
        for &byte in &chunk[..n] {
            if head.len() < LOG_CAP / 2 {
                head.push(byte);
            } else {
                if tail.len() == LOG_CAP / 2 {
                    tail.pop_front();
                }
                tail.push_back(byte);
            }
        }
    }
    if total > LOG_CAP {
        head.extend_from_slice(b"\n[output omitted]\n");
    }
    head.extend(tail);
    Ok(head)
}
async fn spool<R: AsyncRead + Unpin>(mut reader: R, path: &Path, cap: u64) -> Result<Vec<u8>> {
    use tokio::io::AsyncWriteExt;
    let mut file = tokio::fs::File::create(path).await?;
    let mut chunk = [0; 8192];
    let mut total = 0;
    let mut head = Vec::new();
    loop {
        let n = reader.read(&mut chunk).await?;
        if n == 0 {
            break;
        }
        total += n as u64;
        if total > cap {
            file.flush().await?;
            return Err(Error::File("output limit".into()));
        }
        if head.len() < LOG_CAP {
            head.extend_from_slice(&chunk[..n.min(LOG_CAP - head.len())]);
        }
        file.write_all(&chunk[..n]).await?;
    }
    file.flush().await?;
    Ok(head)
}
fn scratch_size(path: &Path) -> std::io::Result<u64> {
    fn scan(path: &Path, depth: usize, entries: &mut usize) -> std::io::Result<u64> {
        if depth > 64 {
            return Ok(SCRATCH_DISK_CAP + 1);
        }
        let dir = match fs::read_dir(path) {
            Ok(dir) => dir,
            Err(e) if e.kind() == std::io::ErrorKind::NotFound => return Ok(0),
            Err(e) => return Err(e),
        };
        let mut size = 0_u64;
        for entry in dir {
            let entry = entry?;
            *entries += 1;
            if *entries > 100_000 {
                return Ok(SCRATCH_DISK_CAP + 1);
            }
            // Temporary files can disappear during a scan. Do not follow tool-created links.
            let meta = match entry.path().symlink_metadata() {
                Ok(meta) => meta,
                Err(e) if e.kind() == std::io::ErrorKind::NotFound => continue,
                Err(e) => return Err(e),
            };
            size = size.saturating_add(if meta.is_dir() {
                scan(&entry.path(), depth + 1, entries)?
            } else {
                meta.len()
            });
            if size > SCRATCH_DISK_CAP {
                break;
            }
        }
        Ok(size)
    }
    scan(path, 0, &mut 0)
}
// statvfs integer widths vary by target.
#[allow(clippy::unnecessary_cast)]
fn disk_available(path: &Path) -> std::io::Result<u64> {
    use std::os::unix::ffi::OsStrExt;
    let path = std::ffi::CString::new(path.as_os_str().as_bytes())
        .map_err(|_| std::io::Error::other("invalid scratch path"))?;
    let mut stat = std::mem::MaybeUninit::<libc::statvfs>::uninit();
    if unsafe { libc::statvfs(path.as_ptr(), stat.as_mut_ptr()) } != 0 {
        return Err(std::io::Error::last_os_error());
    }
    let stat = unsafe { stat.assume_init() };
    Ok((stat.f_bavail as u64).saturating_mul(stat.f_frsize as u64))
}
fn check_disk(cwd: &Path) -> Result<()> {
    if scratch_size(cwd)? > SCRATCH_DISK_CAP || disk_available(cwd)? < SCRATCH_DISK_CAP {
        return Err(Error::File("output limit".into()));
    }
    for name in ["eval.json", "result.json"] {
        if fs::metadata(cwd.join(name)).is_ok_and(|m| m.len() > REPORT_DISK_CAP) {
            return Err(Error::File("output limit".into()));
        }
    }
    Ok(())
}
async fn watch_disk(cwd: &Path) -> Result<()> {
    loop {
        check_disk(cwd)?;
        tokio::time::sleep(Duration::from_millis(25)).await;
    }
}
async fn invoke(config: &Config, cwd: &Path, args: &[&str]) -> Result<(bool, Vec<u8>)> {
    child(
        config.sandbox,
        &config.cadmpeg,
        cwd,
        args,
        config.memory,
        config.timeout,
        false,
    )
    .await
}
async fn child(
    sandbox: bool,
    executable: &Path,
    cwd: &Path,
    args: &[&str],
    memory: u64,
    timeout: Duration,
    renderer: bool,
) -> Result<(bool, Vec<u8>)> {
    let mut cmd = if sandbox {
        let mut cmd = Command::new("bwrap");
        cmd.args([
            "--die-with-parent",
            "--unshare-net",
            "--unshare-pid",
            "--ro-bind",
            "/",
            "/",
            "--dev",
            "/dev",
            "--proc",
            "/proc",
            "--bind",
        ])
        .arg(cwd)
        .arg(cwd)
        .arg("--chdir")
        .arg(cwd)
        .arg("--")
        .arg(executable);
        cmd
    } else {
        Command::new(executable)
    };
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
    if renderer {
        cmd.env("SOLIDCRAFT_GPU", "cpu");
    }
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
            // An already lower-priority worker (for example buildq at nice 19)
            // must not try to raise its priority, which requires permission.
            let priority = libc::getpriority(libc::PRIO_PROCESS, 0).max(10);
            if libc::setrlimit(libc::RLIMIT_CORE, &no_core) != 0
                || libc::setrlimit(libc::RLIMIT_AS, &limit) != 0
                || libc::setrlimit(
                    libc::RLIMIT_FSIZE,
                    &libc::rlimit {
                        rlim_cur: EXPORT_DISK_CAP as libc::rlim_t,
                        rlim_max: EXPORT_DISK_CAP as libc::rlim_t,
                    },
                ) != 0
                || libc::setpriority(libc::PRIO_PROCESS, 0, priority) != 0
            {
                return Err(std::io::Error::last_os_error());
            }
            Ok(())
        });
    }
    check_disk(cwd)?;
    let mut child = cmd.spawn()?;
    let pid = child.id().ok_or(Error::Retry("spawn"))?;
    let stdout = child.stdout.take().ok_or(Error::Retry("pipe"))?;
    let stderr = child.stderr.take().ok_or(Error::Retry("pipe"))?;
    let report_path = cwd.join("check-stdout.json");
    let report_stdout = matches!(args.first(), Some(&"check" | &"measure"));
    let result = tokio::time::timeout(timeout, async {
        tokio::select! {
        result = async { tokio::try_join!(
            async { child.wait().await.map_err(Error::from) },
            async {
                if report_stdout { spool(stdout, &report_path, REPORT_DISK_CAP).await }
                else { bounded(stdout).await }
            },
            bounded(stderr)
        ) } => result,
        result = watch_disk(cwd) => { result?; unreachable!() },
        }
    })
    .await;
    // Also clean up descendants after a successful parent exit.
    unsafe {
        libc::kill(-(pid as i32), libc::SIGKILL);
    }
    let _ = child.wait().await;
    let (status, out, err) = result.map_err(|_| Error::Retry("timeout"))??;
    check_disk(cwd)?;
    if exit_why(
        &status,
        !status.success() && allocation_failure(&out, &err),
        false,
    ) == Some(Why::MemoryLimit)
    {
        return Err(Error::File("too large to check here".into()));
    }
    if status.signal() == Some(libc::SIGXFSZ)
        || status.code() == Some(128 + libc::SIGXFSZ)
        || ["measure.step", "preview.step", "eval.json"]
            .iter()
            .any(|name| fs::metadata(cwd.join(name)).is_ok_and(|m| m.len() >= EXPORT_DISK_CAP))
    {
        return Err(Error::File("output limit".into()));
    }
    let out = if report_stdout {
        serde_json::to_vec(&summary::read(&report_path, REPORT_DISK_CAP)?)
            .map_err(|_| Error::File("decode invalid_json".into()))?
    } else {
        out
    };
    Ok((status.success(), out))
}
// Check the bounded PNG header before sending any renderer-produced bytes.
fn valid_png(bytes: &[u8]) -> bool {
    bytes.len() <= PNG_CAP
        && bytes.len() >= 33
        && &bytes[..8] == b"\x89PNG\r\n\x1a\n"
        && bytes[8..12] == 13_u32.to_be_bytes()
        && &bytes[12..16] == b"IHDR"
        && bytes[16..20] == 1200_u32.to_be_bytes()
        && bytes[20..24] == 800_u32.to_be_bytes()
}
async fn preview(config: &Config, cwd: &Path, native: &str, geometry: bool) -> Result<Vec<u8>> {
    if !geometry {
        return Err(Error::Retry("empty geometry"));
    }
    let (ok, _) = invoke(config, cwd, &["convert", native, "-o", "preview.step"]).await?;
    if !ok {
        return Err(Error::Retry("conversion failed"));
    }
    snapshot(config, cwd, "preview.step").await
}
async fn snapshot(config: &Config, cwd: &Path, step: &str) -> Result<Vec<u8>> {
    // A failed native attempt must not leave an image for the STEP attempt to reuse.
    match fs::remove_file(cwd.join("preview.png")) {
        Ok(()) => (),
        Err(e) if e.kind() == std::io::ErrorKind::NotFound => (),
        Err(e) => return Err(e.into()),
    }
    let (ok, _) = child(
        config.sandbox,
        &config.renderer,
        cwd,
        &[
            "snapshot",
            step,
            "--out",
            "preview.png",
            "--width",
            "1200",
            "--height",
            "800",
            "--view",
            "iso",
            "--no-grid",
        ],
        if config.large {
            config.memory
        } else {
            2 * 1024 * 1024 * 1024
        },
        if config.large {
            config.timeout
        } else {
            Duration::from_secs(120)
        },
        true,
    )
    .await?;
    if !ok {
        return Err(Error::Retry("render failed"));
    }
    let mut bytes = Vec::new();
    std::io::Read::read_to_end(
        &mut std::io::Read::take(
            fs::File::open(cwd.join("preview.png"))?,
            (PNG_CAP + 1) as u64,
        ),
        &mut bytes,
    )?;
    if !valid_png(&bytes) {
        return Err(Error::Retry("invalid PNG"));
    }
    Ok(bytes)
}
async fn pair_preview(
    config: &Config,
    cwd: &Path,
    native: &str,
    geometry: bool,
    report: &Report,
) -> Result<(Vec<u8>, &'static str)> {
    let native_error = if matches!(report.status.as_str(), "pass" | "partial") {
        match preview(config, cwd, native, geometry).await {
            Ok(png) => return Ok((png, "native")),
            Err(e) => e,
        }
    } else {
        Error::Retry("verdict fail")
    };
    if report.metrics.get("step_bodies").is_some_and(|n| *n > 0.) {
        return Ok((snapshot(config, cwd, "reference.step").await?, "step"));
    }
    Err(native_error)
}
/// A tool's own `--version` line ("cadmpeg 0.6.7", "solidcraft-cli 0.22.0"), for the record of how
/// checks and previews were made; None when the tool won't say. Only a short plain line.
/// How long `--version` may take before the tool counts as unavailable.
const VERSION_PROBE_SECS: u64 = 90;
async fn tool_version(
    sandbox: bool,
    executable: &Path,
    cwd: &Path,
    renderer: bool,
) -> Option<String> {
    let (ok, out) = child(
        sandbox,
        executable,
        cwd,
        &["--version"],
        512 * 1024 * 1024,
        // A loaded host can take tens of seconds just to start a sandboxed child; a short limit here
        // reads as "version unavailable" and refuses the whole large check (12-08: load 124 on 12 cores).
        Duration::from_secs(VERSION_PROBE_SECS),
        renderer,
    )
    .await
    .ok()?;
    let line = first_version_line(&out)?;
    (ok && version_line(&line)).then_some(line)
}
/// The first non-empty, trimmed line of a tool's stdout alone (stderr never reaches it).
fn first_version_line(stdout: &[u8]) -> Option<String> {
    String::from_utf8_lossy(stdout)
        .lines()
        .map(str::trim)
        .find(|l| !l.is_empty())
        .map(str::to_owned)
}
fn version_line(s: &str) -> bool {
    (1..=80).contains(&s.len())
        && s.starts_with(|c: char| c.is_ascii_alphabetic())
        && s.chars()
            .all(|c| c.is_ascii_alphanumeric() || " .+-_()".contains(c))
}
fn log_preview(error: Error) -> &'static str {
    // All classes originate here or in the sandbox runner; never log child output or paths.
    let class = match error {
        Error::Retry(s) => s,
        Error::File(_) => "child failed",
    };
    eprintln!("fixture-check: preview skipped: {class}");
    class
}
// Inspect bounded output only for fixed allocation diagnostics; never expose the text.
fn allocation_failure(out: &[u8], err: &[u8]) -> bool {
    [out, err].iter().any(|bytes| {
        let text = String::from_utf8_lossy(bytes).to_ascii_lowercase();
        [
            "memory allocation",
            "cannot allocate memory",
            "out of memory",
            "bad_alloc",
            "allocation failed",
            "failed to allocate",
        ]
        .iter()
        .any(|s| text.contains(s))
    })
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
/// One body as the evaluator reports it. Empty when only a summary is available.
#[derive(Debug, Clone)]
struct Part {
    faces: u64,
    volume: Option<f64>,
    dims: [f64; 3],
}
#[derive(Debug, Clone)]
struct Analysis {
    parts: Vec<Part>,
    rev: Option<String>,
    bodies: f64,
    faces: f64,
    volume: Option<f64>,
    bbox: Option<[f64; 3]>,
    errors: f64,
    warnings: f64,
    seconds: f64,
    losses: BTreeSet<String>,
    visible: Option<(check::Measured, usize)>,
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
        // cadmpeg writes each corner as {"x", "y", "z"}; an [x, y, z] array is also accepted.
        let corner = |v: &Value, i: usize| match v {
            Value::Array(_) => finite(&v[i]),
            _ => finite(&v[["x", "y", "z"][i]]),
        };
        let mut extents = [0.; 3];
        for (i, extent) in extents.iter_mut().enumerate() {
            *extent = corner(&b["max"], i)? - corner(&b["min"], i)?;
            if !extent.is_finite() || *extent < 0. {
                return None;
            }
        }
        Some(extents)
    })();
    let mut codes = BTreeSet::new();
    losses(check, &mut codes);
    losses(measure, &mut codes);
    let parts = doc["parts"]
        .as_array()
        .map(|a| {
            a.iter()
                .filter_map(|p| {
                    let d = |i: usize| finite(&p["dims"][i]);
                    Some(Part {
                        faces: p["faces"].as_u64()?,
                        volume: finite(&p["volume_mm3"]),
                        dims: [d(0)?, d(1)?, d(2)?],
                    })
                })
                .collect()
        })
        .unwrap_or_default();
    Ok(Analysis {
        parts,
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
        errors: check["check_report"]["error_count"]
            .as_f64()
            .unwrap_or_else(|| findings.iter().filter(|f| f["severity"] == "error").count() as f64),
        warnings: check["check_report"]["warning_count"]
            .as_f64()
            .unwrap_or_else(|| {
                findings
                    .iter()
                    .filter(|f| f["severity"] == "warning")
                    .count() as f64
            }),
        seconds: 0.,
        losses: codes,
        visible: None,
    })
}

/// The same worker sandbox, memory limit and deadline as check/convert. Only Fusion pairs
/// request visibility; older readers without per-body visibility keep the existing verdict.
async fn fusion_visibility(
    config: &Config,
    cwd: &Path,
    file: &str,
) -> Result<Option<(check::Measured, usize)>> {
    set_running(config, Step::Measure, &cwd.join(file));
    let measured = invoke(
        config,
        cwd,
        &["measure", "--json", "--limits", "service", file],
    )
    .await;
    let (ok, bytes) = match measured {
        Ok(output) => output,
        Err(Error::File(s)) if s != "too large to check here" && s != "output limit" => {
            return Ok(None)
        }
        Err(e) => return Err(e),
    };
    if !ok {
        return Ok(None);
    }
    let Ok(report) = json(&bytes) else {
        return Ok(None);
    };
    if report["status"] == "refused" {
        return Ok(None);
    }
    Ok(serde_json::from_value(report["measure"]["bodies"].clone()).ok())
}

async fn analyze_reference(config: &Config, cwd: &Path, native: &Analysis) -> Result<Analysis> {
    let result = analyze(config, cwd, "reference.step").await;
    // Some tool versions cannot convert or evaluate an empty exchange. Confirm that it
    // decoded to zero bodies, rather than interpreting a generic tool failure as emptiness.
    if matches!(&result, Err(Error::File(s)) if s == "convert failed" || s == "eval failed")
        && native
            .visible
            .as_ref()
            .is_some_and(|(m, hidden)| m.bodies == 0 && *hidden > 0)
        && !mesh_only_step(&cwd.join("reference.step"))?
    {
        set_running(config, Step::Measure, &cwd.join("reference.step"));
        let (ok, bytes) = invoke(
            config,
            cwd,
            &["measure", "--json", "--limits", "service", "reference.step"],
        )
        .await?;
        let m = json(&bytes)?;
        if m["refusal"]["code"] == "empty_geometry" {
            return Err(refusal(&m));
        }
        if ok
            && m["status"] == "ok"
            && m["measure"]["document"]["bodies"] == 0
            && m["measure"]["document"]["faces"] == 0
        {
            return parse(&serde_json::json!({"check_report":{"findings":[]}}), &m);
        }
    }
    result
}
fn refusal(v: &Value) -> Error {
    let r = &v["refusal"];
    if matches!(
        r["code"].as_str(),
        Some("resource_limit" | "out_of_memory" | "allocation_failed")
    ) {
        return Error::File("too large to check here".into());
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
fn is_step(file: &str) -> bool {
    Path::new(file)
        .extension()
        .and_then(|e| e.to_str())
        .is_some_and(|e| e.eq_ignore_ascii_case("step") || e.eq_ignore_ascii_case("stp"))
}
/// IGES is measured by SolidCraft's own import, not through cadmpeg: Dutchman's IGES path is to open the
/// file in SolidCraft directly, and cadmpeg 0.6.12's IGES -> STEP route can drop every surface of a
/// B-rep (portal pair 757 came out a STEP with no solid while SolidCraft opens it as one closed solid).
fn is_iges(file: &str) -> bool {
    Path::new(file)
        .extension()
        .and_then(|e| e.to_str())
        .is_some_and(|e| e.eq_ignore_ascii_case("igs") || e.eq_ignore_ascii_case("iges"))
}
async fn analyze(config: &Config, cwd: &Path, file: &str) -> Result<Analysis> {
    let start = Instant::now();
    set_running(config, Step::Check, &cwd.join(file));
    let (ok, bytes) = invoke(config, cwd, &["check", "--json", file]).await?;
    let check = json(&bytes)?;
    if (!ok || check["status"] == "refused")
        && (check["refusal"]["code"] != "check_failed"
            || check.pointer("/check_report/findings").is_none())
    {
        return Err(refusal(&check));
    }
    for name in ["measure.step", "eval.json"] {
        match fs::remove_file(cwd.join(name)) {
            Ok(()) => (),
            Err(e) if e.kind() == std::io::ErrorKind::NotFound => (),
            Err(e) => return Err(e.into()),
        }
    }
    let measured = if is_iges(file) {
        file
    } else {
        convert_for_measure(config, cwd, file).await?;
        "measure.step"
    };
    set_running(config, Step::Eval, &cwd.join(measured));
    let (ok, _) = child(
        config.sandbox,
        &config.renderer,
        cwd,
        &["eval", measured, "--json-out", "eval.json"],
        config.memory.max(2 * 1024 * 1024 * 1024),
        config.timeout,
        true,
    )
    .await?;
    if !ok {
        return Err(Error::File("eval failed".into()));
    }
    let measure = eval_measure(&summary::read(&cwd.join("eval.json"), REPORT_DISK_CAP)?)?;
    let mut a = parse(&check, &measure)?;
    // Do not retain a large exchange or raw report alongside the preview export.
    for name in ["measure.step", "eval.json", "check-stdout.json"] {
        match fs::remove_file(cwd.join(name)) {
            Ok(()) => (),
            Err(e) if e.kind() == std::io::ErrorKind::NotFound && name == "measure.step" => (),
            Err(e) => return Err(e.into()),
        }
    }
    a.seconds = start.elapsed().as_secs_f64();
    Ok(a)
}

/// The native file re-written as measure.step (AP214) for SolidCraft to measure.
async fn convert_for_measure(config: &Config, cwd: &Path, file: &str) -> Result<()> {
    set_running(config, Step::Convert, &cwd.join(file));
    // A STEP reference is re-written for measuring. Name the dialect: cadmpeg keeps the input's
    // own dialect for a same-format conversion and refuses one it cannot name (an AP242 header
    // it does not know reads as step:unknown). AP214 is what every native file is measured in.
    // cadmpeg 0.6.12 writes the output when its check finds errors (it reports them), and has
    // no --allow-errors flag any more; an older cadmpeg would refuse instead.
    let mut args = vec!["convert", file, "-o", "measure.step"];
    if is_step(file) {
        args.extend(["--to", "step:ap214"]);
    }
    let (ok, _) = invoke(config, cwd, &args).await?;
    if !ok {
        return Err(Error::File("convert failed".into()));
    }
    Ok(())
}
fn eval_measure(eval: &Value) -> Result<Value> {
    if let Some(document) = eval.get("document_summary") {
        return Ok(document.clone());
    }
    let invalid = || Error::File("eval invalid_json".into());
    let bodies = eval["bodies"].as_array().ok_or_else(invalid)?;
    let mut faces = 0_u64;
    let mut volume = Some(0.);
    let mut min = [f64::INFINITY; 3];
    let mut max = [f64::NEG_INFINITY; 3];
    let mut parts = Vec::new();
    for body in bodies {
        faces = faces
            .checked_add(body["faces"].as_u64().ok_or_else(invalid)?)
            .ok_or_else(invalid)?;
        volume = volume
            .zip(finite(&body["volume_mm3"]))
            .map(|(a, b)| a + b)
            .filter(|n| n.is_finite());
        for i in 0..3 {
            let lo = finite(&body["bbox"]["min"][i]).ok_or_else(invalid)?;
            let hi = finite(&body["bbox"]["max"][i]).ok_or_else(invalid)?;
            if hi < lo {
                return Err(invalid());
            }
            min[i] = min[i].min(lo);
            max[i] = max[i].max(hi);
        }
        let dim =
            |i: usize| Some(finite(&body["bbox"]["max"][i])? - finite(&body["bbox"]["min"][i])?);
        if let (Some(f), Some(x), Some(y), Some(z)) =
            (body["faces"].as_u64(), dim(0), dim(1), dim(2))
        {
            parts.push(serde_json::json!({
                "faces": f, "volume_mm3": finite(&body["volume_mm3"]), "dims": [x, y, z]
            }));
        }
    }
    Ok(serde_json::json!({"measure":{"document":{
        "parts":parts,
        "bodies":bodies.len(),"faces":faces,
        "closed_volume":volume.map(|v| serde_json::json!({"status":"measured","value":v})),
        "bbox":if bodies.is_empty() { Value::Null } else { serde_json::json!({"status":"measured","min":min,"max":max}) }
    }}}))
}

// cadmpeg counts exact topology separately from tessellations. FACETED_BREP is
// decoded as an ordinary Solid, without a distinguishing loss or measurement kind.
// Only for that missing distinction (or a refusal without counts), inspect names.
// Require the complete bounded exchange so an exact body beyond the cap cannot hide.
fn mesh_only_step(path: &Path) -> Result<bool> {
    use std::io::Read;
    let mut bytes = Vec::new();
    fs::File::open(path)?
        .take((STEP_SCAN_CAP + 1) as u64)
        .read_to_end(&mut bytes)?;
    if bytes.len() > STEP_SCAN_CAP {
        return Ok(false);
    }
    // Remove literals and comments before looking at section or entity names.
    let stripped = regex::Regex::new(r"(?s)'(?:''|[^'])*'|/\*.*?\*/")
        .map_err(|e| {
            eprintln!("fixture-check: invalid STEP regex: {e}");
            Error::Retry("regex")
        })?
        .replace_all(std::str::from_utf8(&bytes).unwrap_or(""), " ")
        .to_ascii_uppercase();
    if !stripped.trim_start().starts_with("ISO-10303-21;")
        || !stripped.trim_end().ends_with("END-ISO-10303-21;")
    {
        return Ok(false);
    }
    let sections =
        regex::Regex::new(r"(?s)\bDATA\s*(?:\([^;]*\))?\s*;(.*?)\bENDSEC\s*;").map_err(|e| {
            eprintln!("fixture-check: invalid STEP regex: {e}");
            Error::Retry("regex")
        })?;
    let records = regex::Regex::new(r"(?s)#\s*[0-9]+\s*=([^;]*);").map_err(|e| {
        eprintln!("fixture-check: invalid STEP regex: {e}");
        Error::Retry("regex")
    })?;
    let names = regex::Regex::new(r"\b([A-Z][A-Z0-9_]*)\s*\(").map_err(|e| {
        eprintln!("fixture-check: invalid STEP regex: {e}");
        Error::Retry("regex")
    })?;
    let mut mesh = false;
    let mut exact = false;
    for section in sections.captures_iter(&stripped) {
        for record in records.captures_iter(&section[1]) {
            let entities: BTreeSet<_> = names
                .captures_iter(&record[1])
                .map(|c| c[1].to_owned())
                .collect();
            let faceted = entities.contains("FACETED_BREP");
            mesh |= faceted
                || entities.iter().any(|n| {
                    n.starts_with("TESSELLATED_")
                        || n.starts_with("TRIANGULATED_")
                        || n == "COMPLEX_TRIANGULATED_FACE"
                        || n == "COMPLEX_TRIANGULATED_SURFACE_SET"
                });
            exact |= !faceted
                && entities.iter().any(|n| {
                    matches!(
                        n.as_str(),
                        "MANIFOLD_SOLID_BREP"
                            | "BREP_WITH_VOIDS"
                            | "ADVANCED_BREP_SHAPE_REPRESENTATION"
                            | "ADVANCED_FACE"
                            | "SHELL_BASED_SURFACE_MODEL"
                            | "FACE_BASED_SURFACE_MODEL"
                            | "MANIFOLD_SURFACE_SHAPE_REPRESENTATION"
                            | "GEOMETRIC_CURVE_SET"
                            | "EDGE_BASED_WIREFRAME_MODEL"
                    )
                });
        }
    }
    Ok(mesh && !exact)
}

/// Per-body tolerance: the whole-design rules, applied to one body.
fn same_part(n: &Part, s: &Part) -> bool {
    let (Some(nv), Some(sv)) = (n.volume, s.volume) else {
        return false;
    };
    let tol = 0.01_f64.max(1e-5 * s.dims.iter().map(|v| v * v).sum::<f64>().sqrt());
    n.faces == s.faces
        && (nv - sv).abs() <= sv.abs() * 0.001
        && (0..3).all(|i| (n.dims[i] - s.dims[i]).abs() <= tol)
}
/// The volumes of the native bodies left over when EVERY STEP body is matched by its own native
/// body and the native side has more bodies. None for anything else, or without per-body data.
fn extra_bodies(native: &Analysis, step: &Analysis) -> Option<Vec<f64>> {
    let (n, s) = (native.parts.len(), step.parts.len());
    if s == 0 || n <= s || n as f64 != native.bodies || s as f64 != step.bodies {
        return None;
    }
    let mut used = vec![false; n];
    for sp in &step.parts {
        let found = (0..n).find(|&i| !used[i] && same_part(&native.parts[i], sp))?;
        used[found] = true;
    }
    Some(
        native
            .parts
            .iter()
            .zip(used)
            .filter(|(_, u)| !u)
            .map(|(p, _)| p.volume.unwrap_or(0.))
            .collect(),
    )
}
fn incomplete_reason(extra: &[f64]) -> String {
    let list: Vec<String> = extra.iter().take(5).map(|v| format!("{v:.1}")).collect();
    let more = extra.len().saturating_sub(5);
    format!(
        "pass, reference incomplete: every STEP body matched; the design has {} more {} ({} mm3{}) that the STEP doesn't contain",
        extra.len(),
        if extra.len() == 1 { "body" } else { "bodies" },
        list.join(", "),
        if more > 0 { format!(", and {more} more") } else { String::new() }
    )
}
fn verdict(native: &Analysis, step: Option<&Analysis>) -> (&'static str, String) {
    if step.is_some_and(|s| s.bodies == 0.) {
        return ("partial", TESSELLATED_REASON.into());
    }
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
            (Some(a), Some(b)) => {
                if key == "bodies" {
                    if let Some(extra) = extra_bodies(native, step) {
                        return ("pass", incomplete_reason(&extra));
                    }
                }
                return ("partial", format!("{key}: native {a} vs STEP {b}"));
            }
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
    (
        "pass",
        "reads the same as its STEP reference (bodies, faces, volume, box)".into(),
    )
}

fn visibility_verdict(native: &Analysis, step: &Analysis) -> Option<String> {
    let (m, hidden) = native.visible.as_ref()?;
    if *hidden == 0
        || native.errors > 0.
        || step.errors > 0.
        || m.bodies as f64 + *hidden as f64 != native.bodies
    {
        return None;
    }
    let mut visible = native.clone();
    visible.parts = Vec::new();
    visible.bodies = m.bodies as f64;
    visible.faces = m.faces as f64;
    visible.volume = Some(m.volume);
    visible.bbox = Some([0, 1, 2].map(|i| m.bbox[1][i] - m.bbox[0][i]));
    // Empty geometry has no box. Accept it only when the native really has hidden bodies
    // and no visible ones; ordinary empty and tessellated STEP verdicts stay unchanged.
    let same = if m.bodies == 0 {
        step.bodies == 0. && step.faces == 0. && step.volume.is_none_or(|v| v == 0.)
    } else {
        verdict(&visible, Some(step)).0 == "pass"
    };
    same.then(|| format!("{hidden} hidden bodies in your design, so they aren't in its STEP (Fusion's STEP export skips hidden bodies)"))
}
#[derive(Debug, Serialize)]
struct Report {
    status: String,
    reason: String,
    cadmpeg_rev: String,
    metrics: BTreeMap<String, f64>,
    losses: BTreeSet<String>,
    reader: Option<String>,
    renderer: Option<String>,
    // Set only when a tool step stopped: which step and why, as machine values.
    #[serde(skip_serializing_if = "Option::is_none")]
    stopped_step: Option<&'static str>,
    #[serde(skip_serializing_if = "Option::is_none")]
    stopped_why: Option<&'static str>,
}
impl Report {
    fn new(status: &str, reason: &str, rev: &str) -> Self {
        Self {
            reader: None,
            renderer: None,
            stopped_step: None,
            stopped_why: None,
            status: status.into(),
            reason: reason.chars().take(300).collect(),
            cadmpeg_rev: rev.into(),
            metrics: BTreeMap::new(),
            losses: BTreeSet::new(),
        }
    }
    /// A failed result that says which tool step stopped and why. Memory, time, and output limits
    /// also give the reason a person reads; `limit` is the per-tool time limit.
    fn stopped(stop: &Stop, limit: Duration, fallback: &str, rev: &str) -> Self {
        let mut report = Self::new(
            "fail",
            &if stop.replaces_reason() {
                stop.reason(limit)
            } else {
                fallback.to_owned()
            },
            rev,
        );
        report.stopped_step = Some(stop.step.code());
        report.stopped_why = Some(stop.why.code());
        report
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
            for (k, v) in ["x_mm", "y_mm", "z_mm"].iter().zip(b) {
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
    #[serde(default, rename = "step_schema")]
    _step_schema: Option<String>,
    #[serde(default)]
    program: String,
    #[serde(default)]
    is_test: bool,
    #[serde(default)]
    consent: String,
    /// The portal's privacy scan found a folder path in the file: never handed to the public runner.
    #[serde(default)]
    privacy_hit: bool,
    /// 1 when the scan finished; anything else (not scanned yet, or stopped at a cap) is not released.
    #[serde(default)]
    privacy_scan: Option<i64>,
}
// Intake accepts formats beyond the readers registered in the shared catalog.
/// A known format with no reader yet: kept for the team, not checked automatically.
const NO_CHECK: &str = "no automatic check for this format yet";
/// The reason a pair shows while it waits for the public runner.
const PUBLIC_REASON: &str = "waiting for the public runner";
/// A CC0 pair that is not a test pair, and that the portal's privacy scan finished clean (scanned, not flagged), is
/// checked by the public worker.
fn hands_to_public(pair: &Pair) -> bool {
    pair.consent == "cc0" && !pair.is_test && !pair.privacy_hit && pair.privacy_scan == Some(1)
}
fn no_reader(ext: &str) -> bool {
    !formats::has_reader(ext)
}
// Creo and NX parts open in cadmpeg but may decode without geometry. A decoded body is checked
// as usual, so a decoder update needs no change here.
fn geometry_optional(program: &str) -> bool {
    matches!(program, "Creo" | "NX")
}
// The current list API omits metrics. Keep a bounded, private fallback across timer runs.
// Both services hold the same flock, so atomic replacement needs no second lock.
struct RetryState {
    path: PathBuf,
    counts: BTreeMap<String, u8>,
}
impl RetryState {
    fn load(root: &Path) -> Result<Self> {
        fs::create_dir_all(root)?;
        let path = root.join("requeues.json");
        let counts = match fs::File::open(&path) {
            Ok(file) => {
                let mut bytes = Vec::new();
                std::io::Read::read_to_end(
                    &mut std::io::Read::take(file, (STATE_CAP + 1) as u64),
                    &mut bytes,
                )?;
                if bytes.len() > STATE_CAP {
                    return Err(Error::Retry("state limit"));
                }
                serde_json::from_slice(&bytes).map_err(|_| Error::Retry("state invalid"))?
            }
            Err(e) if e.kind() == std::io::ErrorKind::NotFound => BTreeMap::new(),
            Err(e) => return Err(e.into()),
        };
        Ok(Self { path, counts })
    }
    fn key(pair: &Pair) -> String {
        format!(
            "{}:{:x}",
            pair.id,
            Sha256::digest(pair.native_sha256.to_ascii_lowercase())
        )
    }
    fn count(&self, pair: &Pair) -> u8 {
        self.counts
            .get(&Self::key(pair))
            .copied()
            .unwrap_or(0)
            .min(3)
    }
    fn retry(&mut self, pair: &Pair, class: &str, rev: &str) -> Result<Report> {
        let key = Self::key(pair);
        if self.counts.len() >= 10_000 && !self.counts.contains_key(&key) {
            return Err(Error::Retry("state limit"));
        }
        let count = (self.count(pair) + 1).min(3);
        self.counts.insert(key, count);
        let bytes = serde_json::to_vec(&self.counts).map_err(|_| Error::Retry("state json"))?;
        let temporary = self.path.with_extension("new");
        use std::os::unix::fs::OpenOptionsExt;
        let mut file = fs::OpenOptions::new()
            .write(true)
            .create(true)
            .truncate(true)
            .mode(0o600)
            .open(&temporary)?;
        std::io::Write::write_all(&mut file, &bytes)?;
        file.sync_all()?;
        fs::rename(temporary, &self.path)?;
        fs::File::open(self.path.parent().ok_or(Error::Retry("state path"))?)?.sync_all()?;
        let reason = if count == 3 {
            if class == "timeout" {
                "timed out 3 times".into()
            } else {
                format!("failed after 3 attempts: {class}")
            }
        } else {
            format!("requeued {count}/3: {class}")
        };
        let mut report = Report::new(
            if count == 3 && class == "timeout" {
                "large"
            } else if count == 3 {
                "fail"
            } else {
                "new"
            },
            &reason,
            rev,
        );
        report.metrics.insert("requeues".into(), count.into());
        Ok(report)
    }
}
#[derive(Deserialize)]
struct Pairs {
    pairs: Vec<Pair>,
    #[serde(default)]
    versions: Versions,
}
#[derive(Default, Deserialize)]
struct Versions {
    cadmpeg: Option<String>,
    /// The commit the VM's cadmpeg was built from, when the portal knows it.
    #[serde(default)]
    cadmpeg_rev: Option<String>,
    solidcraft_cli: Option<String>,
}
struct Portal {
    client: Client,
    base: String,
    token: String,
    download_cap: u64,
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
        let body = serde_json::to_vec(report).map_err(|_| Error::Retry("report json"))?;
        if body.len() > STATUS_CAP {
            return Err(Error::Retry("report size"));
        }
        self.client
            .post(format!("{}/api/check/pairs/{id}/status", self.base))
            .bearer_auth(&self.token)
            .header(reqwest::header::CONTENT_TYPE, "application/json")
            .body(body)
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
        let mut file = tokio::fs::File::create(path)
            .await
            .map_err(io_at("creating the download", path))?;
        let mut sha = Sha256::new();
        let mut size = 0;
        while let Some(chunk) = response.chunk().await? {
            size += chunk.len() as u64;
            if size > self.download_cap || expected_size.is_some_and(|n| size > n) {
                return Err(Error::File("download mismatch".into()));
            }
            sha.update(&chunk);
            tokio::io::AsyncWriteExt::write_all(&mut file, &chunk)
                .await
                .map_err(io_at("writing the download", path))?;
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
async fn row(
    portal: &Portal,
    config: &Config,
    pair: &Pair,
    rev: &str,
) -> Result<(Report, Scratch, String, bool)> {
    let scratch = Scratch::new(&config.scratch)?;
    if no_reader(&pair.native_ext) {
        let reason = if formats::format(&pair.native_ext).is_some() {
            NO_CHECK
        } else {
            "unknown format"
        };
        // No reader for the CAD file, but its STEP export can still be measured and previewed.
        let mut report = Report::new("unknown", reason, rev);
        if pair.has_step {
            portal
                .download(pair, "step", &scratch.0.join("reference.step"))
                .await?;
            if let Ok(a) = analyze(config, &scratch.0, "reference.step").await {
                report.add("step", &a);
            }
        }
        return Ok((report, scratch, String::new(), false));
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
    analyze_pair(config, pair, scratch, native_name, rev).await
}
// Separate downloaded-file processing so refusal paths can be tested with synthetic readers.
async fn analyze_pair(
    config: &Config,
    pair: &Pair,
    scratch: Scratch,
    native_name: String,
    rev: &str,
) -> Result<(Report, Scratch, String, bool)> {
    let not_checkable = |scratch, name| {
        Ok((
            Report::new("partial", NOT_CHECKABLE_REASON, rev),
            scratch,
            name,
            false,
        ))
    };
    let mut native = match analyze(config, &scratch.0, &native_name).await {
        Ok(a) if a.bodies > 0. || !geometry_optional(&pair.program) => a,
        Ok(_) => return not_checkable(scratch, native_name),
        Err(Error::File(s))
            if geometry_optional(&pair.program)
                && s != "too large to check here"
                && s != "output limit" =>
        {
            return not_checkable(scratch, native_name)
        }
        Err(Error::File(reason))
            if pair.has_step && reason != "too large to check here" && reason != "output limit" =>
        {
            // The reference check below moves the running step on; note this one first.
            let stop = Stop::of(config, &Error::File(reason.clone()));
            let step = analyze(config, &scratch.0, "reference.step").await;
            let mut report = failed_native_report(&reason, step, rev);
            if let Some(stop) = stop {
                report.stopped_step = Some(stop.step.code());
                report.stopped_why = Some(stop.why.code());
            }
            return Ok((report, scratch, native_name, false));
        }
        Err(e) => return Err(e),
    };
    if pair.program == "Fusion" && pair.has_step {
        native.visible = fusion_visibility(config, &scratch.0, &native_name).await?;
    }
    let step = if pair.has_step {
        Some(analyze_reference(config, &scratch.0, &native).await)
    } else {
        None
    };
    let report = pair_report(&native, step, &scratch.0.join("reference.step"), rev)?;
    Ok((report, scratch, native_name, native.bodies > 0.))
}
// Native failure remains the verdict even if the reference also cannot be analyzed.
fn failed_native_report(reason: &str, step: Result<Analysis>, rev: &str) -> Report {
    let mut report = Report::new("fail", reason, rev);
    if let Ok(a) = step {
        report.add("step", &a);
    }
    report
}
fn pair_report(
    native: &Analysis,
    step: Option<Result<Analysis>>,
    step_path: &Path,
    rev: &str,
) -> Result<Report> {
    let step = match step {
        Some(Ok(a)) => Some(a),
        Some(Err(Error::File(s)))
            if matches!(
                s.as_str(),
                "detect empty_geometry"
                    | "decode empty_geometry"
                    | "check empty_geometry"
                    | "measure empty_geometry"
            ) && native
                .visible
                .as_ref()
                .is_some_and(|(m, hidden)| m.bodies == 0 && *hidden > 0)
                && !mesh_only_step(step_path)? =>
        {
            let mut empty = native.clone();
            empty.bodies = 0.;
            empty.faces = 0.;
            empty.volume = Some(0.);
            empty.bbox = None;
            empty.errors = 0.;
            empty.visible = None;
            empty.parts = Vec::new();
            Some(empty)
        }
        Some(Err(Error::File(s))) if s != "too large to check here" && s != "output limit" => {
            let reason = if mesh_only_step(step_path)? {
                TESSELLATED_REASON
            } else {
                "STEP unreadable"
            };
            let mut report = Report::new("partial", reason, rev);
            report.add("native", native);
            return Ok(report);
        }
        Some(Err(e)) => return Err(e),
        None => None,
    };
    let (mut status, mut reason) =
        if step.as_ref().is_some_and(|s| s.bodies > 0.) && mesh_only_step(step_path)? {
            ("partial", TESSELLATED_REASON.into())
        } else {
            verdict(native, step.as_ref())
        };
    if status != "pass" && native.visible.is_some() && step.is_some() && !mesh_only_step(step_path)?
    {
        if let Some(note) = step.as_ref().and_then(|s| visibility_verdict(native, s)) {
            status = "pass";
            reason = format!(
                "reads the same as its STEP reference (bodies, faces, volume, box). {note}"
            );
        }
    }
    let mut report = Report::new(status, &reason, rev);
    report.add("native", native);
    if let Some(a) = step {
        if status == "pass" && reason.starts_with("pass, reference incomplete") {
            if let Some(extra) = extra_bodies(native, &a) {
                report.metrics.insert("reference_incomplete".into(), 1.);
                report
                    .metrics
                    .insert("extra_bodies".into(), extra.len() as f64);
                for (i, v) in extra.iter().take(10).enumerate() {
                    report
                        .metrics
                        .insert(format!("extra_body_{}_volume_mm3", i + 1), *v);
                }
            }
        }
        report.add("step", &a);
    }
    Ok(report)
}
// Inputs are local status/class constants, numeric metadata, and the sanitized posted report.
fn run_line(status: &str, http: u16, bytes: usize, seen: usize, checked: usize) -> String {
    format!(
        "fixture-check: list http={http} bytes={bytes} run status={status} seen={seen} checked={checked}{}",
        if seen == 0 { " (no rows)" } else { "" }
    )
}
fn pair_line(id: u64, report: &Report, elapsed: Duration, preview: &str) -> String {
    format!(
        "fixture-check: pair #{id} -> {} ({}) in {:.1}s, preview {preview}",
        report.status,
        report.reason,
        elapsed.as_secs_f64()
    )
}
async fn deliver(portal: &Portal, id: u64, report: &Report) -> Result<()> {
    for _ in 0..3 {
        if portal.post(id, report).await.is_ok() {
            return Ok(());
        }
    }
    Err(Error::Retry("status delivery"))
}
fn connect(config: &Config) -> Result<Portal> {
    // One token covers the large-file worker and the public-pair worker.
    let worker = config.large || config.public;
    let token = fs::read_to_string(
        env::var_os(if worker {
            "FIXTURE_LARGE_CHECK_TOKEN_FILE"
        } else {
            "FIXTURE_CHECK_TOKEN_FILE"
        })
        .unwrap_or_else(|| {
            if worker {
                "/etc/fixtures-large-check.token".into()
            } else {
                "/etc/fixture-check.token".into()
            }
        }),
    )?;
    let base = env::var("FIXTURE_CHECK_URL").unwrap_or_else(|_| "http://127.0.0.1:8787".into());
    let url = reqwest::Url::parse(&base).map_err(|_| Error::Retry("configuration"))?;
    if !(url.scheme() == "http" && url.host_str() == Some("127.0.0.1")
        || worker && url.scheme() == "https" && url.host_str().is_some())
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
        download_cap: if worker {
            5 * 1024 * 1024 * 1024
        } else {
            DOWNLOAD_CAP
        },
    };
    Ok(portal)
}
/// One page of the checker's pair list, with its HTTP status and size for the log line.
async fn fetch_list(portal: &Portal, status: &str) -> Result<(Pairs, u16, usize)> {
    let mut response = portal
        .client
        .get(format!("{}/api/check/pairs?status={status}", portal.base))
        .bearer_auth(&portal.token)
        .send()
        .await?;
    let http = response.status();
    if let Some(length) = response.content_length().filter(|n| *n > LIST_CAP as u64) {
        eprintln!(
            "fixture-check: list http={} bytes={length} run status={status} response limit",
            http.as_u16()
        );
        return Err(Error::Retry(
            if http.is_client_error() || http.is_server_error() {
                "http"
            } else {
                "response limit"
            },
        ));
    }
    let mut bytes = Vec::new();
    while let Some(chunk) = response.chunk().await? {
        if bytes.len() + chunk.len() > LIST_CAP {
            eprintln!(
                "fixture-check: list http={} bytes={} run status={status} response limit",
                http.as_u16(),
                bytes.len() + chunk.len()
            );
            return Err(Error::Retry("response limit"));
        }
        bytes.extend_from_slice(&chunk);
    }
    // Log metadata even for an HTTP error or malformed JSON, without echoing the body.
    if http.is_client_error() || http.is_server_error() {
        eprintln!(
            "fixture-check: list http={} bytes={} run status={status} http error",
            http.as_u16(),
            bytes.len()
        );
        return Err(Error::Retry("http"));
    }
    let pairs: Pairs = serde_json::from_slice(&bytes).map_err(|_| {
        eprintln!(
            "fixture-check: list http={} bytes={} run status={status} invalid list",
            http.as_u16(),
            bytes.len()
        );
        Error::Retry("portal json")
    })?;
    Ok((pairs, http.as_u16(), bytes.len()))
}
/// Take the lease on a listed pair. False when another worker holds it or it left the queue.
async fn claim(portal: &Portal, id: u64) -> Result<bool> {
    let claim = portal
        .client
        .post(format!("{}/api/check/pairs/{id}/claim", portal.base))
        .bearer_auth(&portal.token)
        .send()
        .await?;
    if matches!(claim.status().as_u16(), 404 | 409) {
        return Ok(false);
    }
    claim.error_for_status()?;
    Ok(true)
}
async fn run() -> Result<()> {
    let config = Config::load()?;
    let recheck_budget = if config.recheck {
        Some(RecheckBudget {
            start: Instant::now(),
            limit: Duration::from_secs(number("FIXTURE_RECHECK_BUDGET_SECS", 7 * 3600)?),
        })
    } else {
        None
    };
    if config.public {
        return public::run(&config).await;
    }
    // A local-only analysis mode for public synthetic fixtures; never contacts the portal.
    let args: Vec<String> = env::args().collect();
    let scratch = Scratch::new(&config.scratch)?;
    if args.get(1).is_some_and(|s| s == "--recipe") {
        if args.len() != 5 {
            return Err(Error::Retry("arguments"));
        }
        let key: check::ExpectFile =
            serde_json::from_slice(&fs::read(&args[3])?).map_err(|_| Error::Retry("answer key"))?;
        let tools = check::Tools {
            cadmpeg_inventor: config.cadmpeg.clone(),
            cadmpeg_f3d: config.cadmpeg.clone(),
            solidcraft_cli: config.renderer.clone(),
            timeout_secs: 60,
        };
        let input = fs::canonicalize(&args[2])?;
        let (r, log) =
            check::solidworks::decode(&tools, &input, &scratch.0).map_err(Error::File)?;
        let id = &args[4];
        let recipe = id.get(..3).unwrap_or(id);
        let (verdict, summary, notes) = check::solidworks::judge(
            id,
            &r,
            key.files.get(id),
            changes::current(&key.revisions, recipe),
            &key.revisions,
        );
        let outcome = check::Outcome {
            verdict,
            summary,
            notes,
            measured: r.measured(),
            solidworks: Some(r),
            internal: log,
        };
        println!(
            "{}",
            serde_json::to_string(&outcome).map_err(|_| Error::Retry("json"))?
        );
        return Ok(());
    }

    let (ok, version) = invoke(&config, &scratch.0, &["--version"]).await?;
    let version = String::from_utf8_lossy(&version);
    let rev = version.trim();
    if !ok
        || rev.is_empty()
        || rev.len() > 150
        || !rev
            .bytes()
            .all(|c| c.is_ascii_alphanumeric() || b" ._+-".contains(&c))
    {
        return Err(Error::Retry("version"));
    }
    if args.get(1).is_some_and(|s| s == "--analyze") {
        if args.len() != 4 && !(args.len() == 6 && args[4] == "--out-dir") {
            return Err(Error::Retry("arguments"));
        }
        let extension = Path::new(&args[2])
            .extension()
            .and_then(|s| s.to_str())
            .filter(|s| {
                !s.is_empty() && s.len() <= 16 && s.bytes().all(|c| c.is_ascii_alphanumeric())
            })
            .unwrap_or("step");
        let native_name = format!("native.{extension}");
        fs::copy(&args[2], scratch.0.join(&native_name))?;
        fs::copy(&args[3], scratch.0.join("reference.step"))?;
        let a = analyze(&config, &scratch.0, &native_name).await;
        let geometry = a.as_ref().is_ok_and(|a| a.bodies > 0.);
        let r = match a {
            Ok(mut a) => {
                if formats::format(extension).is_some_and(|f| f.program == "Fusion") {
                    a.visible = fusion_visibility(&config, &scratch.0, &native_name).await?;
                }
                let b = analyze_reference(&config, &scratch.0, &a).await;
                pair_report(&a, Some(b), &scratch.0.join("reference.step"), rev)?
            }
            Err(Error::File(reason))
                if reason != "too large to check here" && reason != "output limit" =>
            {
                failed_native_report(
                    &reason,
                    analyze(&config, &scratch.0, "reference.step").await,
                    rev,
                )
            }
            Err(e) => return Err(e),
        };
        println!(
            "{}",
            serde_json::to_string(&r).map_err(|_| Error::Retry("json"))?
        );
        if let Some(out_dir) = args.get(5) {
            fs::create_dir_all(out_dir)?;
            fs::write(
                Path::new(out_dir).join("result.json"),
                serde_json::to_vec(&r).map_err(|_| Error::Retry("json"))?,
            )?;
            match pair_preview(&config, &scratch.0, &native_name, geometry, &r).await {
                Ok((png, _)) => {
                    if let Err(e) = fs::write(Path::new(out_dir).join("preview.png"), png) {
                        log_preview(e.into());
                    }
                }
                Err(e) => {
                    log_preview(e);
                }
            }
        } else {
            eprintln!("fixture-check: preview skipped: no output directory");
        }
        return Ok(());
    }
    if args
        .iter()
        .skip(1)
        .any(|s| s != "--recheck" && s != "--large")
    {
        return Err(Error::Retry("arguments"));
    }
    let portal = connect(&config)?;
    if config.recheck && !config.large {
        let ids: Vec<u64> = portal
            .get("/api/check/recipes/solidworks?stale=1")
            .await?
            .json()
            .await?;
        eprintln!(
            "fixture-check: {} SolidWorks recipe uploads to recheck",
            ids.len()
        );
        let total = ids.len();
        for (index, id) in ids.into_iter().enumerate() {
            if recheck_budget
                .as_ref()
                .is_some_and(|budget| budget.expired(Instant::now()))
            {
                eprintln!(
                    "fixture-check: recheck budget reached; {} SolidWorks recipe uploads left",
                    total - index
                );
                return Ok(());
            }
            portal
                .client
                .post(format!("{}/api/check/recipes/solidworks/{id}", portal.base))
                .bearer_auth(&portal.token)
                .timeout(Duration::from_secs(240))
                .send()
                .await?
                .error_for_status()?;
            eprintln!("fixture-check: rechecked SolidWorks recipe upload #{id}");
        }
    }
    let renderer_version = tool_version(config.sandbox, &config.renderer, &scratch.0, true).await;
    let statuses = if config.large {
        vec!["large"]
    } else if config.recheck {
        vec!["new", "partial", "fail", "unknown"]
    } else {
        vec!["new"]
    };
    let mut state = RetryState::load(&config.state)?;
    let mut seen = BTreeSet::new();
    let mut count = 0;
    for status in statuses {
        let (pairs, http, bytes_len) = fetch_list(&portal, status).await?;
        if config.large {
            for (tool, local, remote) in [
                ("cadmpeg", Some(rev), pairs.versions.cadmpeg.as_deref()),
                (
                    "solidcraft-cli",
                    renderer_version.as_deref(),
                    pairs.versions.solidcraft_cli.as_deref(),
                ),
            ] {
                if local.is_none() || remote.is_none() || local != remote {
                    eprintln!("fixture-check: {tool} version mismatch: local={} VM={}; refusing large checks", local.unwrap_or("unavailable"), remote.unwrap_or("unavailable"));
                    return Err(Error::Retry("version mismatch"));
                }
            }
        }
        let listed = pairs.pairs.len();
        let mut checked = 0;
        for (index, pair) in pairs.pairs.into_iter().enumerate() {
            if recheck_budget
                .as_ref()
                .is_some_and(|budget| budget.expired(Instant::now()))
            {
                eprintln!(
                    "fixture-check: recheck budget reached; {} pairs left in {status} list (later statuses deferred)",
                    listed - index
                );
                return Ok(());
            }
            if count >= config.cap {
                eprintln!(
                    "{}; cap reached",
                    run_line(status, http, bytes_len, listed, checked)
                );
                return Ok(());
            }
            if !seen.insert(pair.id) {
                continue;
            }
            // Public (CC0) pairs are checked on GitHub's runners, not here.
            if !config.large && config.handoff && hands_to_public(&pair) {
                deliver(&portal, pair.id, &Report::new("public", PUBLIC_REASON, rev)).await?;
                eprintln!(
                    "fixture-check: pair #{} -> public ({PUBLIC_REASON})",
                    pair.id
                );
                continue;
            }
            let start = Instant::now();
            if config.large && !claim(&portal, pair.id).await? {
                continue;
            }
            count += 1;
            checked += 1;
            let result = async {
                if !config.large {
                    let mut claim = Report::new("checked", "", rev);
                    claim.reader = Some(rev.into());
                    claim.renderer = renderer_version.clone();
                    claim
                        .metrics
                        .insert("requeues".into(), state.count(&pair).into());
                    portal.post(pair.id, &claim).await?;
                }
                row(&portal, &config, &pair, rev).await
            }
            .await;
            let mut preview_source = None;
            let mut report = match result {
                Ok((r, scratch, name, geometry)) => {
                    preview_source = Some((scratch, name, geometry));
                    r
                }
                Err(Error::File(s)) if s == "too large to check here" && !config.large => {
                    Report::new(
                        "large",
                        "too large to check here; waiting for the large-file worker",
                        rev,
                    )
                }
                Err(e @ (Error::File(_) | Error::Retry("timeout")))
                    if config.large && Stop::of(&config, &e).is_some() =>
                {
                    let reason = match &e {
                        Error::File(s) => s.as_str(),
                        Error::Retry(_) => "large-file worker timed out",
                    };
                    match Stop::of(&config, &e) {
                        Some(stop) => Report::stopped(&stop, config.timeout, reason, rev),
                        None => Report::new("fail", reason, rev),
                    }
                }
                Err(Error::File(s)) => Report::new(
                    "fail",
                    if s == "too large to check here" {
                        "large-file worker resource limit exceeded"
                    } else {
                        &s
                    },
                    rev,
                ),
                Err(Error::Retry("timeout")) if config.large => {
                    Report::new("fail", "large-file worker timed out", rev)
                }
                Err(Error::Retry(s)) if config.large => return Err(Error::Retry(s)),
                Err(Error::Retry(s)) => state.retry(
                    &pair,
                    match s {
                        "timeout" => "timeout",
                        "http" => "http",
                        _ => "host load",
                    },
                    rev,
                )?,
            };
            report.reader = Some(rev.into());
            report.renderer = renderer_version.clone();
            report
                .metrics
                .entry("requeues".into())
                .or_insert(state.count(&pair).into());
            if !config.large {
                deliver(&portal, pair.id, &report).await?;
            }
            let mut preview_status = "skipped".to_owned();
            if !pair.is_test {
                if let Some((scratch, name, geometry)) = preview_source {
                    let result = async {
                        let (png, source) =
                            pair_preview(&config, &scratch.0, &name, geometry, &report).await?;
                        // Record how the picture was made: the reader only for a native render.
                        let mut query = vec![("source", source.to_owned())];
                        if source == "native" {
                            if let Some(v) =
                                tool_version(config.sandbox, &config.cadmpeg, &scratch.0, false)
                                    .await
                            {
                                query.push(("reader", v));
                            }
                        }
                        if let Some(v) =
                            tool_version(config.sandbox, &config.renderer, &scratch.0, true).await
                        {
                            query.push(("renderer", v));
                        }
                        let response = portal
                            .client
                            .post(format!(
                                "{}/api/check/pairs/{}/preview",
                                portal.base, pair.id
                            ))
                            .query(&query)
                            .bearer_auth(&portal.token)
                            .header(reqwest::header::CONTENT_TYPE, "image/png")
                            .body(png)
                            .send()
                            .await?;
                        if response.status() != reqwest::StatusCode::NO_CONTENT {
                            return Err(Error::Retry("upload failed"));
                        }
                        Ok(())
                    }
                    .await;
                    preview_status = match result {
                        Ok(()) => "ok".into(),
                        Err(e) => {
                            let class = log_preview(e);
                            if config.renderer.is_file() {
                                format!("failed ({class})")
                            } else {
                                "skipped".into()
                            }
                        }
                    };
                }
            }
            if config.large {
                deliver(&portal, pair.id, &report).await?;
            }
            eprintln!(
                "{}",
                pair_line(pair.id, &report, start.elapsed(), &preview_status)
            );
        }
        eprintln!("{}", run_line(status, http, bytes_len, listed, checked));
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
