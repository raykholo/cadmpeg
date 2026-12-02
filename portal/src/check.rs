//! The automatic check: decode an upload, measure it, compare with the recipe.
//!
//! Uploads are untrusted. They are decoded inside bubblewrap (no network, read-only system,
//! only the work folder writable), at low priority and under a time limit.

#[path = "check/solidworks.rs"]
pub mod solidworks;

use serde::{Deserialize, Serialize};
use serde_json::Value;
use std::collections::BTreeMap;
use std::path::{Path, PathBuf};
use std::process::Command;

#[derive(Clone, Debug, Default, Deserialize)]
pub struct Expect {
    pub volume: Option<f64>,
    /// SolidWorks sheet settings, in mm (K-factor is unitless).
    pub solidworks_sheet: Option<solidworks::Sheet>,
    pub bbox: Option<[[Option<f64>; 3]; 2]>,
    pub size: Option<[f64; 3]>,
    /// The same extents for SolidWorks where its own start position turns the part (X and Z swap).
    pub solidworks_size: Option<[f64; 3]>,
    /// The volume SolidWorks' kernel gives where it differs from the analytic one, and why.
    pub solidworks_volume: Option<f64>,
    pub solidworks_why: Option<String>,
    /// Sheet metal: the flat pattern's extents (length × width). Shown to the volunteer to
    /// check in the app; the decoder doesn't measure it yet.
    pub flat: Option<[f64; 2]>,
    pub differs_from: Option<String>,
    pub manual: Option<String>,
    /// Known wrong results and what they usually mean.
    #[serde(default)]
    pub hints: Vec<Hint>,
}

#[derive(Clone, Debug, Default, Deserialize)]
pub struct Hint {
    pub volume: Option<f64>,
    pub bbox: Option<[[Option<f64>; 3]; 2]>,
    pub text: String,
}

#[derive(Debug, Default, Deserialize)]
pub struct ExpectFile {
    pub files: BTreeMap<String, Expect>,
    /// Each recipe's revisions, and what they mean for files made from an earlier one.
    #[serde(default)]
    pub revisions: crate::changes::History,
}

#[derive(Clone, Debug, Default, Serialize, Deserialize, PartialEq)]
pub struct Measured {
    pub volume: f64,
    pub bbox: [[f64; 3]; 2],
    pub bodies: usize,
    pub faces: usize,
}

#[derive(Clone, Copy, Debug, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "snake_case")]
pub enum Verdict {
    /// Matches every value we know for this file.
    Match,
    /// Read fine, but something differs from the recipe.
    Mismatch,
    /// Read fine; some required values cannot be compared automatically.
    Unchecked,
    /// We couldn't read it. Usually our decoder's gap, not the volunteer's mistake.
    Unreadable,
    /// Set by hand only: the booklet skips this recipe in this program, so no file is needed.
    NotNeeded,
    /// Set by hand only: a version sample, not an attempt at the recipe.
    Sample,
}

#[derive(Clone, Debug, Serialize, Deserialize)]
pub struct Outcome {
    pub verdict: Verdict,
    /// One friendly sentence for the volunteer.
    pub summary: String,
    /// Specific differences or hints, for the volunteer.
    pub notes: Vec<String>,
    pub measured: Option<Measured>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub solidworks: Option<solidworks::Readings>,
    /// Raw decoder output, for us only.
    pub internal: String,
}

#[derive(Clone)]
pub struct Tools {
    pub cadmpeg_inventor: PathBuf,
    pub cadmpeg_f3d: PathBuf,
    pub solidcraft_cli: PathBuf,
    pub timeout_secs: u32,
}

impl Tools {
    /// Decoder programs given as a path that isn't there (a deleted build folder, say). Without
    /// them every upload reads "couldn't open", so the admin page and `serve` say so.
    pub fn missing(&self) -> Vec<String> {
        [
            &self.cadmpeg_inventor,
            &self.cadmpeg_f3d,
            &self.solidcraft_cli,
        ]
        .into_iter()
        .filter(|p| p.components().count() > 1 && !p.is_file())
        .map(|p| p.display().to_string())
        .collect()
    }
}

/// Most of a combined log that is shown to people.
const LOG_CAP: usize = 20_000;
/// How much of the start of a cut log is kept; the rest of the cap is its end.
const LOG_HEAD: usize = 8_000;

/// Cuts a long log to the head and the tail (cadmpeg and solidcraft-cli print the failure last),
/// on char boundaries, with a line saying how much was left out. For showing people only: never
/// parse the result.
pub(crate) fn shorten_log(text: String) -> String {
    let total = text.len();
    if total <= LOG_CAP {
        return text;
    }
    let mut head = LOG_HEAD;
    while !text.is_char_boundary(head) {
        head -= 1;
    }
    let mut tail = total - (LOG_CAP - LOG_HEAD);
    while !text.is_char_boundary(tail) {
        tail += 1;
    }
    format!(
        "{}\n… (log shortened: {total} bytes total)\n{}",
        &text[..head],
        &text[tail..]
    )
}

pub(crate) fn run_sandboxed(
    work: &Path,
    timeout: u32,
    prog: &Path,
    args: &[&str],
) -> (bool, String) {
    match sandboxed_output(work, timeout, prog, args) {
        Ok(o) => {
            let mut text = String::from_utf8_lossy(&o.stdout).to_string();
            text.push_str(&String::from_utf8_lossy(&o.stderr));
            let text = shorten_log(text);
            (o.status.success(), text)
        }
        Err(e) => (false, format!("could not start {}: {e}", prog.display())),
    }
}

/// Runs `prog` in the same sandbox and returns its stdout and stderr apart and whole, for a
/// caller that parses stdout (a log line on stderr, or a long report, must not break it).
pub(crate) fn sandboxed_output(
    work: &Path,
    timeout: u32,
    prog: &Path,
    args: &[&str],
) -> std::io::Result<std::process::Output> {
    let w = work.to_string_lossy().to_string();
    let mut cmd = Command::new("timeout");
    cmd.arg("--kill-after=5")
        .arg(timeout.to_string())
        .args([
            "nice",
            "-n",
            "19",
            "bwrap",
            "--ro-bind",
            "/",
            "/",
            "--dev",
            "/dev",
            "--proc",
            "/proc",
        ])
        .args(["--tmpfs", "/tmp", "--bind", &w, &w, "--chdir", &w])
        .args([
            "--setenv",
            "HOME",
            &w,
            "--setenv",
            "XDG_DATA_HOME",
            &w,
            "--setenv",
            "XDG_CONFIG_HOME",
            &w,
        ])
        .args(["--unshare-all", "--die-with-parent", "--new-session"])
        .arg(prog)
        .args(args);
    cmd.output()
}

fn measure(eval: &Value) -> Option<Measured> {
    let bodies = eval.get("bodies")?.as_array()?;
    if bodies.is_empty() {
        return None;
    }
    let mut m = Measured {
        volume: 0.0,
        bbox: [[f64::INFINITY; 3], [f64::NEG_INFINITY; 3]],
        bodies: bodies.len(),
        faces: 0,
    };
    for b in bodies {
        m.volume += b.get("volume_mm3").and_then(Value::as_f64).unwrap_or(0.0);
        m.faces += b.get("faces").and_then(Value::as_u64).unwrap_or(0) as usize;
        let bb = b.get("bbox")?;
        for (k, key) in ["min", "max"].iter().enumerate() {
            let arr = bb.get(*key)?.as_array()?;
            for i in 0..3 {
                let v = arr.get(i)?.as_f64()?;
                if !v.is_finite() {
                    return None;
                }
                m.bbox[k][i] = if k == 0 {
                    m.bbox[k][i].min(v)
                } else {
                    m.bbox[k][i].max(v)
                };
            }
        }
    }
    Some(m)
}

/// Accumulates cadmpeg's per-body native measurements without retaining geometry or names.
/// Missing visibility is deliberately not treated as hidden.
pub(crate) struct VisibleBodies {
    measured: Measured,
    hidden: usize,
    valid: bool,
}

impl Default for VisibleBodies {
    fn default() -> Self {
        Self {
            measured: Measured {
                bbox: [[f64::INFINITY; 3], [f64::NEG_INFINITY; 3]],
                ..Default::default()
            },
            hidden: 0,
            valid: true,
        }
    }
}

impl VisibleBodies {
    pub(crate) fn add(&mut self, body: &Value) {
        let Some(visible) = body["visible"].as_bool() else {
            self.valid = false;
            return;
        };
        if !visible {
            self.hidden += 1;
            return;
        }
        let Some(volume) = body["volume"]["value"].as_f64().filter(|v| v.is_finite()) else {
            self.valid = false;
            return;
        };
        let Some(faces) = body["faces"].as_u64() else {
            self.valid = false;
            return;
        };
        self.measured.bodies += 1;
        let Some(faces) = usize::try_from(faces)
            .ok()
            .and_then(|n| self.measured.faces.checked_add(n))
        else {
            self.valid = false;
            return;
        };
        self.measured.faces = faces;
        self.measured.volume += volume;
        for i in 0..3 {
            let coordinate = |key: &str| {
                let corner = &body["bbox"][key];
                (if corner.is_array() {
                    &corner[i]
                } else {
                    &corner[["x", "y", "z"][i]]
                })
                .as_f64()
                .filter(|v| v.is_finite())
            };
            let (Some(lo), Some(hi)) = (coordinate("min"), coordinate("max")) else {
                self.valid = false;
                return;
            };
            if lo > hi {
                self.valid = false;
            }
            self.measured.bbox[0][i] = self.measured.bbox[0][i].min(lo);
            self.measured.bbox[1][i] = self.measured.bbox[1][i].max(hi);
        }
    }

    pub(crate) fn finish(mut self) -> Option<(Measured, usize)> {
        if !self.valid || !self.measured.volume.is_finite() {
            return None;
        }
        if self.measured.bodies == 0 {
            self.measured.bbox = [[0.; 3]; 2];
        }
        Some((self.measured, self.hidden))
    }
}

/// Most an Onshape bundle's STEP export may unpack to.
const BUNDLE_STEP_CAP: u64 = 512 * 1024 * 1024;

/// Copies the one Part Studio's STEP export (`partstudios/<id>/export.step`) out of an
/// `.onshape-bundle`, the zip Dutchman makes from an Onshape document, to `out`. Only that
/// entry is read, found by name and written to a fixed path, so no name in the zip reaches the
/// disk; it is cut off past `BUNDLE_STEP_CAP`.
pub(crate) fn bundle_step(file: &Path, out: &Path) -> Result<(), String> {
    use std::io::Read;
    let f = std::fs::File::open(file).map_err(|e| format!("bundle: {e}"))?;
    let mut zip = zip::ZipArchive::new(f).map_err(|e| format!("bundle is not a zip: {e}"))?;
    let names: Vec<String> = zip
        .file_names()
        .filter(|n| {
            let parts: Vec<&str> = n.split('/').collect();
            matches!(parts.as_slice(), ["partstudios", id, "export.step"]
                if !id.is_empty() && id.bytes().all(|b| b.is_ascii_alphanumeric()))
        })
        .map(str::to_string)
        .collect();
    let [name] = names.as_slice() else {
        return Err(format!(
            "bundle holds {} Part Studio STEP exports; one is expected",
            names.len()
        ));
    };
    let entry = zip
        .by_name(name)
        .map_err(|e| format!("bundle {name}: {e}"))?;
    if entry.size() > BUNDLE_STEP_CAP {
        return Err(format!(
            "bundle {name} is too large ({} bytes)",
            entry.size()
        ));
    }
    let mut dest = std::fs::File::create(out).map_err(|e| format!("{}: {e}", out.display()))?;
    let n = std::io::copy(&mut entry.take(BUNDLE_STEP_CAP + 1), &mut dest)
        .map_err(|e| format!("bundle {name}: {e}"))?;
    if n > BUNDLE_STEP_CAP {
        let _ = std::fs::remove_file(out);
        return Err(format!(
            "bundle {name} unpacks past {BUNDLE_STEP_CAP} bytes"
        ));
    }
    Ok(())
}

/// Decode and measure. `Err` carries the internal log when nothing could be measured.
pub fn decode(
    tools: &Tools,
    file: &Path,
    ext: &str,
    work: &Path,
) -> Result<(Measured, String), String> {
    if ext.eq_ignore_ascii_case("onshape-bundle") {
        std::fs::create_dir_all(work).map_err(|e| format!("work folder: {e}"))?;
        bundle_step(file, &work.join("out.step"))?;
        return eval_step(tools, work, "== onshape bundle: export.step\n".into());
    }
    let cadmpeg = match crate::formats::format(ext) {
        Some(f) if f.program == "Inventor" => &tools.cadmpeg_inventor,
        Some(f) if !f.readers.is_empty() => &tools.cadmpeg_f3d,
        _ => return Err(format!("no reader for .{ext} yet")),
    };
    std::fs::create_dir_all(work).map_err(|e| format!("work folder: {e}"))?;
    let input = work.join(format!("input.{ext}"));
    std::fs::copy(file, &input).map_err(|e| format!("copy: {e}"))?;
    let mut log = String::new();
    let (_, check) = run_sandboxed(
        work,
        tools.timeout_secs,
        cadmpeg,
        &["check", &format!("input.{ext}")],
    );
    log.push_str("== cadmpeg check\n");
    log.push_str(&check);
    let input_name = format!("input.{ext}");
    let mut args = vec!["convert", &input_name, "-o", "out.step"];
    if matches!(ext.to_ascii_lowercase().as_str(), "step" | "stp") {
        args.extend(["--to", "step:ap214"]);
    }
    let (ok, conv) = run_sandboxed(work, tools.timeout_secs, cadmpeg, &args);
    log.push_str("\n== cadmpeg convert\n");
    log.push_str(&conv);
    if !ok || !work.join("out.step").exists() {
        return Err(log);
    }
    eval_step(tools, work, log)
}

/// Measures `out.step` in `work` with solidcraft-cli, after `log` so far.
fn eval_step(tools: &Tools, work: &Path, mut log: String) -> Result<(Measured, String), String> {
    let (ok, ev) = run_sandboxed(
        work,
        tools.timeout_secs,
        &tools.solidcraft_cli,
        &["eval", "out.step", "--json-out", "eval.json"],
    );
    log.push_str("\n== solidcraft-cli eval\n");
    log.push_str(&ev);
    if !ok {
        return Err(log);
    }
    let text = std::fs::read_to_string(work.join("eval.json"))
        .map_err(|e| format!("{log}\neval.json: {e}"))?;
    let v: Value = serde_json::from_str(&text).map_err(|e| format!("{log}\neval.json: {e}"))?;
    match measure(&v) {
        Some(m) => Ok((m, log)),
        None => Err(format!("{log}\nno solid bodies measured")),
    }
}

fn close(a: f64, b: f64, tol: f64) -> bool {
    (a - b).abs() <= tol
}

fn vol_close(a: f64, b: f64) -> bool {
    close(a, b, (b.abs() * 1.5e-4).max(0.06))
}

fn bbox_diffs(m: &Measured, want: &[[Option<f64>; 3]; 2]) -> Vec<String> {
    const AX: [&str; 3] = ["x", "y", "z"];
    let mut out = Vec::new();
    for (i, axis) in AX.iter().enumerate() {
        let lo = want[0][i]
            .map(|w| close(m.bbox[0][i], w, 0.02))
            .unwrap_or(true);
        let hi = want[1][i]
            .map(|w| close(m.bbox[1][i], w, 0.02))
            .unwrap_or(true);
        if !(lo && hi) {
            let fmt = |v: Option<f64>| v.map(fmt_num).unwrap_or_else(|| "…".into());
            out.push(format!(
                "Your part spans {} {} to {}; the recipe has {} to {}.",
                axis,
                fmt_num(m.bbox[0][i]),
                fmt_num(m.bbox[1][i]),
                fmt(want[0][i]),
                fmt(want[1][i])
            ));
        }
    }
    out
}

pub fn fmt_num(v: f64) -> String {
    let r = (v * 100.0).round() / 100.0;
    let s = format!("{r:.2}");
    let s = s.trim_end_matches('0').trim_end_matches('.').to_string();
    if s == "-0" {
        "0".into()
    } else {
        s
    }
}

fn matches(m: &Measured, e: &Expect) -> bool {
    diffs(m, e).is_empty()
}

fn diffs(m: &Measured, e: &Expect) -> Vec<String> {
    let mut out = Vec::new();
    if let Some(v) = e.volume {
        if !vol_close(m.volume, v) {
            out.push(format!(
                "The volume is {} mm³; the recipe gives {} mm³.",
                fmt_num(m.volume),
                fmt_num(v)
            ));
        }
    }
    if let Some(b) = &e.bbox {
        out.extend(bbox_diffs(m, b));
    }
    if let Some(s) = e.size {
        let got = [0, 1, 2].map(|i| m.bbox[1][i] - m.bbox[0][i]);
        if !(0..3).all(|i| close(got[i], s[i], 0.02)) {
            out.push(format!(
                "Your part is {} × {} × {} (X × Y × Z); the recipe gives {} × {} × {}.",
                fmt_num(got[0]),
                fmt_num(got[1]),
                fmt_num(got[2]),
                fmt_num(s[0]),
                fmt_num(s[1]),
                fmt_num(s[2])
            ));
        }
    }
    out
}

fn transformed(e: &Expect, f: impl Fn([[Option<f64>; 3]; 2]) -> [[Option<f64>; 3]; 2]) -> Expect {
    // Shape only: a turned or flipped part may also carry a feature in the wrong place.
    Expect {
        volume: None,
        solidworks_sheet: None,
        bbox: e.bbox.map(f),
        size: e.size,
        solidworks_size: None,
        solidworks_volume: None,
        solidworks_why: None,
        flat: None,
        differs_from: None,
        manual: None,
        hints: vec![],
    }
}

/// Compare a measurement with the recipe and with the volunteer's other files.
///
/// `siblings` holds the expected values of the recipe's other variants (file id → values);
/// `own_base` is this volunteer's measurement of the file named by `differs_from`.
pub fn judge(
    file_id: &str,
    m: &Measured,
    expect: Option<&Expect>,
    siblings: &[(String, Expect)],
    own_base: Option<(&str, &Measured)>,
) -> (Verdict, String, Vec<String>) {
    let Some(e) = expect else {
        return (
            Verdict::Unchecked,
            "Got it, and it opens fine. We check this one by hand.".into(),
            vec![],
        );
    };
    let mut notes = diffs(m, e);
    if let (Some(_), Some((base_id, base))) = (&e.differs_from, own_base) {
        if vol_close(base.volume, m.volume) && base.faces == m.faces && bbox_same(base, m) {
            notes.push(format!(
                "It looks identical to your {base_id}. Did the change save? Check it shows in the part, then save again."
            ));
        }
    }
    if notes.is_empty() {
        if let Some(why) = &e.manual {
            return (
                Verdict::Unchecked,
                format!("Got it, and it opens fine. {why}"),
                vec![],
            );
        }
        return (
            Verdict::Match,
            format!("{file_id} matches the recipe."),
            vec![],
        );
    }
    for h in &e.hints {
        let as_expect = Expect {
            volume: h.volume,
            bbox: h.bbox,
            ..Default::default()
        };
        if (h.volume.is_some() || h.bbox.is_some()) && matches(m, &as_expect) {
            notes.push(h.text.clone());
        }
    }
    // Hints: is it a sibling's file, upside down, or turned 90°? A twin only says so when its
    // values tell it apart from this file's: one checked by hand (no volume) with the same
    // outline would "match" any part that fits that outline.
    for (sid, se) in siblings {
        let tells_apart = se.volume.is_some() || (se.bbox.is_some() && se.bbox != e.bbox);
        if sid != file_id && tells_apart && matches(m, se) {
            notes.push(format!(
                "These numbers match {sid}, not {file_id}. Did you start from the wrong file, or save over the wrong one? Every twin starts from {}a.",
                &file_id[..3.min(file_id.len())]
            ));
            break;
        }
    }
    let flipped = transformed(e, |b| {
        [
            [b[0][0], b[0][1], b[1][2].map(|z| -z)],
            [b[1][0], b[1][1], b[0][2].map(|z| -z)],
        ]
    });
    if e.bbox.is_some() && matches(m, &flipped) {
        notes.push(
            "It sits below the XY plane (upside down). Fig. 2 shows how to keep it above.".into(),
        );
    }
    let swapped = transformed(e, |b| {
        [[b[0][1], b[0][0], b[0][2]], [b[1][1], b[1][0], b[1][2]]]
    });
    let swapped = Expect {
        size: e.size.map(|s| [s[1], s[0], s[2]]),
        ..swapped
    };
    if (e.bbox.is_some() || e.size.is_some()) && matches(m, &swapped) {
        notes.push(
            "It's turned 90° about Z: X and Y are swapped. Fig. 1 shows the block's orientation."
                .into(),
        );
    }
    // A recipe hint can say the same thing as a built-in one (P02b's upside-down hint).
    let mut seen = std::collections::HashSet::new();
    notes.retain(|n| seen.insert(n.clone()));
    (
        Verdict::Mismatch,
        format!("{file_id} opens fine, but it doesn't match the recipe yet."),
        notes,
    )
}

/// Compare stored and fresh geometry with the same tolerances used for duplicate checks.
pub(crate) fn measurements_same(a: &Measured, b: &Measured) -> bool {
    a.bodies == b.bodies && a.faces == b.faces && vol_close(a.volume, b.volume) && bbox_same(a, b)
}

fn bbox_same(a: &Measured, b: &Measured) -> bool {
    (0..2).all(|k| (0..3).all(|i| close(a.bbox[k][i], b.bbox[k][i], 0.01)))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn fusion_visibility_requires_explicit_visibility_and_valid_visible_geometry() {
        let body = serde_json::json!({"visible":true,"volume":{"value":10},"faces":6,"bbox":{"min":[0,0,0],"max":[1,2,5]}});
        let mut hidden = body.clone();
        hidden["visible"] = false.into();
        let mut visible = VisibleBodies::default();
        visible.add(&body);
        visible.add(&hidden);
        let (m, count) = visible.finish().unwrap();
        assert_eq!(count, 1);
        assert_eq!(m.bodies, 1);
        assert_eq!(m.volume, 10.);
        assert_eq!(m.faces, 6);
        assert_eq!(m.bbox, [[0., 0., 0.], [1., 2., 5.]]);
        for key in ["visible", "volume", "faces", "bbox"] {
            let mut incomplete = body.clone();
            incomplete.as_object_mut().unwrap().remove(key);
            let mut visible = VisibleBodies::default();
            visible.add(&incomplete);
            assert!(visible.finish().is_none(), "{key}");
        }
        let mut visible = VisibleBodies::default();
        visible.add(&hidden);
        let (m, count) = visible.finish().unwrap();
        assert_eq!(m, Measured::default());
        assert_eq!(count, 1);
    }

    /// The upload check parses `cadmpeg inspect --json` from stdout: a report far past the log
    /// cap (a 264 KB one refused a real STEP) and a line on stderr must both leave it whole.
    #[test]
    fn sandboxed_output_keeps_long_stdout_whole_and_apart_from_stderr() {
        let probe = Command::new("bwrap")
            .args(["--ro-bind", "/", "/", "--unshare-all", "true"])
            .stderr(std::process::Stdio::null())
            .status()
            .is_ok_and(|s| s.success());
        if !probe {
            assert!(
                std::env::var("FIXTURE_CHECK_REQUIRE_BWRAP").as_deref() != Ok("1"),
                "bubblewrap can't create namespaces here, and FIXTURE_CHECK_REQUIRE_BWRAP=1"
            );
            eprintln!("SKIP sandbox: bwrap cannot create namespaces here");
            return;
        }
        let work = std::env::temp_dir().join(format!("sandboxed-output-{}", std::process::id()));
        std::fs::create_dir_all(&work).unwrap();
        let o = sandboxed_output(
            &work,
            30,
            Path::new("/bin/sh"),
            &[
                "-c",
                "head -c 300000 /dev/zero | tr '\\0' x; echo warning >&2",
            ],
        )
        .unwrap();
        std::fs::remove_dir_all(&work).unwrap();
        assert!(o.status.success());
        assert_eq!(o.stdout.len(), 300_000);
        assert!(o.stdout.iter().all(|b| *b == b'x'));
        assert_eq!(o.stderr, b"warning\n");
    }

    #[test]
    fn stored_measurement_comparison_checks_counts_volume_and_bounds() {
        let old = Measured {
            volume: 6000.0,
            bodies: 2,
            faces: 12,
            bbox: [[0.0; 3], [20.0; 3]],
        };
        let mut new = old.clone();
        new.volume += 0.5;
        new.bbox[1][0] += 0.005;
        assert!(measurements_same(&old, &new));
        new.volume += 1.0;
        assert!(!measurements_same(&old, &new));
        new = old.clone();
        new.bbox[1][1] += 0.02;
        assert!(!measurements_same(&old, &new));
        new = old.clone();
        new.faces += 1;
        assert!(!measurements_same(&old, &new));
        new = old.clone();
        new.bodies += 1;
        assert!(!measurements_same(&old, &new));
    }

    /// A cut log keeps its start and its end (where the failure is), says it was cut, and cuts
    /// on char boundaries.
    #[test]
    fn shorten_log_keeps_head_and_tail_with_a_marker() {
        let short = "fine\n".repeat(100);
        assert_eq!(shorten_log(short.clone()), short);
        // Three-byte chars, so both cut points land inside one unless moved.
        let long = format!("START{}ERROR: the end", "€".repeat(20_000));
        let total = long.len();
        let cut = shorten_log(long);
        assert!(cut.starts_with("START"));
        assert!(cut.ends_with("ERROR: the end"));
        assert!(cut.contains(&format!("… (log shortened: {total} bytes total)")));
        assert!(cut.len() < 20_200);
        assert!(std::str::from_utf8(cut.as_bytes()).is_ok());
    }

    #[test]
    fn a_hint_that_repeats_a_built_in_note_is_shown_once() {
        let ex: ExpectFile =
            serde_json::from_str(&std::fs::read_to_string("../expect.json").unwrap()).unwrap();
        let e = &ex.files["P02b"];
        let volume = e.volume.unwrap();
        let m = blk(volume, [[-30.0, -30.0, -40.0], [30.0, 30.0, 0.0]]);
        let (verdict, _, notes) = judge("P02b", &m, Some(e), &[], None);
        assert_eq!(verdict, Verdict::Mismatch);
        let upside = notes.iter().filter(|n| n.contains("upside down")).count();
        assert_eq!(upside, 1, "{notes:?}");
    }

    #[test]
    fn nested_archive_answer_loads_with_booklet_revision() {
        let content = crate::web::load_content(
            std::path::Path::new("../recipes.html"),
            std::path::Path::new("../expect.json"),
        )
        .expect("booklet and answer key must agree");
        let e = &content.expect["F43a"];
        assert!(e
            .manual
            .as_deref()
            .is_some_and(|text| text.contains("three external links")));
        assert_eq!(content.booklet.recipe("F43").unwrap().rev, 2);
        assert_eq!(e.size, Some([30.0, 20.0, 10.0]));
    }

    #[test]
    fn cam_parts_keep_known_geometry_and_manual_checks() {
        let ex: ExpectFile =
            serde_json::from_str(&std::fs::read_to_string("../expect.json").unwrap()).unwrap();
        let cam: Vec<_> = ex
            .files
            .iter()
            .filter(|(id, _)| id.starts_with('M'))
            .collect();
        assert_eq!(cam.len(), 25);
        for (id, e) in cam {
            let dome = matches!(&id[..3], "M07" | "M08" | "M09");
            let volume = if dome {
                104000.0 / 3.0 + 3000.0 * std::f64::consts::PI
            } else {
                33500.0 - 665.0 * std::f64::consts::PI
            };
            assert!((e.volume.unwrap() - volume).abs() < 1e-7, "{id}");
            let m = blk(
                volume,
                [
                    [-30.0, -20.0, 0.0],
                    [30.0, 20.0, if dome { 20.0 } else { 15.0 }],
                ],
            );
            assert_eq!(judge(id, &m, Some(e), &[], None).0, Verdict::Unchecked);
            let mut wrong = m;
            wrong.volume /= 2.0;
            assert_eq!(judge(id, &wrong, Some(e), &[], None).0, Verdict::Mismatch);
            assert!(e.differs_from.is_none(), "{id}");
        }
    }

    /// A twin that must differ from its base file can't be told apart when the recipe expects
    /// the same volume and box for both; a correct file would read as "identical to your …a".
    /// Such twins are checked by hand instead. Assemblies are never measured, so they are exempt.
    #[test]
    fn differs_from_twins_have_measurably_different_expectations() {
        let text = std::fs::read_to_string("../expect.json").unwrap();
        let ex: ExpectFile = serde_json::from_str(&text).unwrap();
        for (id, e) in &ex.files {
            let Some(d) = &e.differs_from else { continue };
            let recipe = &id[..id.len() - 1];
            if recipe.starts_with('A') || matches!(recipe, "F10" | "F12" | "F28" | "F30") {
                continue;
            }
            let base = &ex.files[&format!("{recipe}{d}")];
            // Twins whose values the recipe leaves open (S03) can still be told apart.
            let same_volume = match (e.volume, base.volume) {
                (Some(a), Some(b)) => vol_close(a, b),
                _ => false,
            };
            assert!(
                !(same_volume && e.bbox == base.bbox),
                "{id} must differ from {recipe}{d}, but expects the same volume and box"
            );
        }
    }

    #[test]
    fn unknown_extension_never_opens_a_reader_or_creates_work() {
        let work =
            std::env::temp_dir().join(format!("unknown-reader-{:032x}", rand::random::<u128>()));
        let tools = Tools {
            cadmpeg_inventor: work.join("must-not-run"),
            cadmpeg_f3d: work.join("must-not-run"),
            solidcraft_cli: work.join("must-not-run"),
            timeout_secs: 1,
        };
        let error = decode(&tools, &work.join("absent.cad2027"), "cad2027", &work).unwrap_err();
        assert_eq!(error, "no reader for .cad2027 yet");
        assert!(!work.exists());
    }

    /// An Onshape bundle gives up its one Part Studio STEP export and nothing else: a name that
    /// climbs out of the folder is never taken, and two Part Studios or none are refused.
    #[test]
    fn onshape_bundle_yields_its_one_step_export() {
        use std::io::Write;
        let work = std::env::temp_dir().join(format!("bundle-{:032x}", rand::random::<u128>()));
        std::fs::create_dir(&work).unwrap();
        let bundle = |entries: &[(&str, &str)]| {
            let path = work.join("test.onshape-bundle");
            let mut z = zip::ZipWriter::new(std::fs::File::create(&path).unwrap());
            let opts = zip::write::SimpleFileOptions::default()
                .compression_method(zip::CompressionMethod::Deflated);
            for (name, text) in entries {
                z.start_file(*name, opts).unwrap();
                z.write_all(text.as_bytes()).unwrap();
            }
            z.finish().unwrap();
            path
        };
        let out = work.join("out.step");
        let one = bundle(&[
            ("manifest.json", "{}"),
            ("partstudios/../export.step", "climbs out"),
            ("partstudios/abc123/features.json", "{}"),
            ("partstudios/abc123/export.step", "ISO-10303-21;"),
        ]);
        bundle_step(&one, &out).unwrap();
        assert_eq!(std::fs::read_to_string(&out).unwrap(), "ISO-10303-21;");
        let two = bundle(&[
            ("partstudios/a1/export.step", "ISO-10303-21;"),
            ("partstudios/b2/export.step", "ISO-10303-21;"),
        ]);
        assert!(bundle_step(&two, &out).unwrap_err().contains("holds 2"));
        let none = bundle(&[("manifest.json", "{}")]);
        assert!(bundle_step(&none, &out).unwrap_err().contains("holds 0"));
        std::fs::write(work.join("plain.onshape-bundle"), b"ISO-10303-21;").unwrap();
        assert!(bundle_step(&work.join("plain.onshape-bundle"), &out).is_err());
        std::fs::remove_dir_all(&work).unwrap();
    }

    fn blk(v: f64, b: [[f64; 3]; 2]) -> Measured {
        Measured {
            volume: v,
            bbox: b,
            bodies: 1,
            faces: 8,
        }
    }

    fn e(v: f64) -> Expect {
        Expect {
            volume: Some(v),
            bbox: Some([
                [Some(-10.0), Some(-15.0), Some(0.0)],
                [Some(10.0), Some(15.0), Some(10.0)],
            ]),
            ..Default::default()
        }
    }

    #[test]
    fn spots_a_chained_twin() {
        let m = blk(5961.36, [[-10.0, -15.0, 0.0], [10.0, 15.0, 10.0]]);
        let sib = vec![
            ("P04a".to_string(), e(5991.42)),
            ("P04b".to_string(), e(5980.69)),
        ];
        let mut ex = e(5982.83);
        ex.hints.push(Hint {
            volume: Some(5961.36),
            bbox: None,
            text: "made from P04b".into(),
        });
        let (v, _, notes) = judge("P04c", &m, Some(&ex), &sib, None);
        assert_eq!(v, Verdict::Mismatch);
        assert!(notes.iter().any(|n| n.contains("5961.36")));
        assert!(notes.iter().any(|n| n == "made from P04b"));
        let m = blk(5980.69, [[-10.0, -15.0, 0.0], [10.0, 15.0, 10.0]]);
        let (_, _, notes) = judge("P04c", &m, Some(&e(5982.83)), &sib, None);
        assert!(notes.iter().any(|n| n.contains("match P04b")));
        // P04d is checked by hand: same outline, no volume. It must not claim the file.
        let mut by_hand = e(5982.83);
        by_hand.volume = None;
        let sib = vec![("P04d".to_string(), by_hand)];
        let m = blk(5961.36, [[-10.0, -15.0, 0.0], [10.0, 15.0, 10.0]]);
        let (_, _, notes) = judge("P04c", &m, Some(&e(5982.83)), &sib, None);
        assert!(!notes.iter().any(|n| n.contains("match P04d")));
    }

    #[test]
    fn tolerance_keeps_close_twins_apart() {
        // A revolve measures ~0.01 % low; P04b and P04c are 0.036 % apart.
        assert!(vol_close(62825.68, 62831.85));
        assert!(!vol_close(5980.69, 5982.83));
    }

    #[test]
    fn spots_rotation_and_flip() {
        let m = blk(6000.0, [[-15.0, -10.0, 0.0], [15.0, 10.0, 10.0]]);
        let (v, _, notes) = judge("F01a", &m, Some(&e(6000.0)), &[], None);
        assert_eq!(v, Verdict::Mismatch);
        assert!(notes.iter().any(|n| n.contains("turned 90°")));
        let ring = Expect {
            volume: Some(62831.85),
            bbox: Some([
                [Some(-30.0), Some(-30.0), Some(0.0)],
                [Some(30.0), Some(30.0), Some(40.0)],
            ]),
            ..Default::default()
        };
        let m = blk(62831.85, [[-30.0, -30.0, -40.0], [30.0, 30.0, 0.0]]);
        let (_, _, notes) = judge("P02a", &m, Some(&ring), &[], None);
        assert!(notes.iter().any(|n| n.contains("below the XY plane")));
    }

    #[test]
    fn match_and_identical_twin() {
        let m = blk(6000.0, [[-10.0, -15.0, 0.0], [10.0, 15.0, 10.0]]);
        assert_eq!(
            judge("P01a", &m, Some(&e(6000.0)), &[], None).0,
            Verdict::Match
        );
        let mut ex = e(6000.0);
        ex.differs_from = Some("a".into());
        let (v, _, notes) = judge("S03b", &m, Some(&ex), &[], Some(("S03a", &m)));
        assert_eq!(v, Verdict::Mismatch);
        assert!(notes[0].contains("identical to your S03a"));
        assert_eq!(judge("A01a", &m, None, &[], None).0, Verdict::Unchecked);
    }
}
