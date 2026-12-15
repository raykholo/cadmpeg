//! Fixture Builder output: the files our builder scripts make for a volunteer (named by recipe
//! id, each design with its STEP export), their results.json, and FixtureBuilder.log. They are
//! recipe fixtures, not one-off submissions, so they are recorded as recipe uploads through the
//! same steps as `import`, under the run's flow, with the builder's own result for each recipe.
use super::*;
use rusqlite::OptionalExtension;
use std::path::Path as FsPath;

/// Everything one run may send at once (its designs, STEP exports, results, and log).
pub const MAX_BUILDER_BYTES: usize = 300 * 1024 * 1024;
const MAX_BUILDER_FILES: usize = 1000;
const MAX_RESULT_ROWS: usize = 2000;
pub const RESULTS_NAME: &str = "results.json";
pub const LOG_NAME: &str = "FixtureBuilder.log";
const LEFT_OUT: &str = "the builder didn't mark it ok in results.json, left out";

pub(super) fn routes() -> Router<Arc<AppState>> {
    Router::new()
        .route("/api/bot/builder-output", post(bot_builder_output_json))
        .route("/api/bot/builder-receipts", get(bot_builder_receipts_json))
        .layer(DefaultBodyLimit::max(MAX_BUILDER_BYTES + 1024 * 1024))
        .merge(
            Router::new()
                .route("/v/{token}/builder", post(portal_builder))
                .route_layer(axum::middleware::from_fn(
                    crate::pairs::bundles::pace_upload,
                ))
                .layer(DefaultBodyLimit::max(MAX_BUILDER_BYTES + 1024 * 1024))
                .layer(axum::middleware::from_fn(portal_json_errors)),
        )
}

/// One row of a builder's results.json.
#[derive(Clone, Debug, Deserialize)]
pub(crate) struct ResultRow {
    pub id: String,
    pub status: String,
    #[serde(default)]
    pub error: String,
    #[serde(default)]
    pub app: String,
    #[serde(default)]
    pub version: serde_json::Value,
    #[serde(default)]
    pub build: serde_json::Value,
    #[serde(default)]
    pub mitigations: serde_json::Value,
    #[serde(default)]
    pub measured: serde_json::Value,
    #[serde(default)]
    pub seconds: Option<f64>,
    #[serde(default)]
    pub builder: Option<String>,
    /// The builder's run folder name ("build_solidedge-SolidEdge-2026.11.22.4"), when it writes one.
    #[serde(default)]
    pub output: Option<String>,
    /// For skipped_built: the folder name it was built in earlier (a plain name).
    #[serde(default)]
    pub built_in: Option<String>,
    /// Optional probes the builder tried for this recipe; kept bounded, never a reason to refuse.
    #[serde(default)]
    pub probes: serde_json::Value,
    #[serde(default)]
    pub probe_kept: serde_json::Value,
    /// What the row is a result of: absent or "model" for the part itself, "drawing" for the
    /// drawing companion (`<id>-drawing.<ext>`). A drawing row never counts as the part's result.
    #[serde(default)]
    pub kind: Option<String>,
}

/// File extensions of a drawing companion: native drawing formats and the usual exports.
pub(crate) const DRAWING_EXTS: &[&str] = &["slddrw", "idw", "dwg", "dft", "f2d", "pdf", "dxf"];

/// The recipe id ("P03a") of a drawing companion's file name (`P03a-drawing.slddrw`), or None
/// for any other name. Case-insensitive, like the rest of the intake.
pub(crate) fn drawing_file_id(booklet: &crate::booklet::Booklet, name: &str) -> Option<String> {
    let lower = name.to_ascii_lowercase();
    let (stem, ext) = lower.rsplit_once('.')?;
    if !DRAWING_EXTS.contains(&ext) {
        return None;
    }
    let mut id = stem.strip_suffix("-drawing")?.to_string();
    id.get_mut(0..1)?.make_ascii_uppercase();
    let id = booklet.typed_id(&id).into_owned();
    recipe_id(&id).then_some(id)
}

/// Canonical lookup keys; paths and original uploaded names remain intact.
fn canonical_files(booklet: &crate::booklet::Booklet, files: HashMap<String, std::path::PathBuf>) -> Result<HashMap<String, std::path::PathBuf>, String> {
    let mut out = HashMap::new();
    for (name, path) in files {
        let key = match name.get(..4) {
            Some(id) => format!("{}{}", booklet.typed_id(id).to_ascii_lowercase(), &name[4..]),
            None => name,
        };
        if out.insert(key.clone(), path).is_some() {
            return Err(format!("More than one file names {key}"));
        }
    }
    Ok(out)
}

/// Whether a folder (lower-case name to path) holds a file for a drawing row of recipe `id`: its
/// `<id>-drawing.<ext>` companion, or a file named by the id itself (`D13a.slddrw`).
fn has_drawing_file(files: &HashMap<String, std::path::PathBuf>, id: &str) -> bool {
    let id = id.to_ascii_lowercase();
    DRAWING_EXTS.iter().any(|e| {
        files.contains_key(&format!("{id}-drawing.{e}")) || files.contains_key(&format!("{id}.{e}"))
    })
}

/// The key that says "this exact run was already recorded": the results.json hash, and for a run that
/// carries `<id>-drawing.<ext>` files their names and hashes too, so a regenerated drawing is a new batch.
fn run_key(booklet: &crate::booklet::Booklet, run: &BuilderRun, staged: &FsPath) -> Result<String, String> {
    let files = folder_files(staged)?;
    let mut drawing: Vec<(&String, &std::path::PathBuf)> = files
        .iter()
        .filter(|(n, _)| drawing_file_id(booklet, n).is_some())
        .collect();
    if drawing.is_empty() {
        return Ok(run.results_sha256.clone());
    }
    drawing.sort();
    let mut h = Sha256::new();
    h.update(run.results_sha256.as_bytes());
    for (name, path) in drawing {
        let bytes = std::fs::read(path).map_err(|e| format!("{}: {e}", path.display()))?;
        h.update(format!("\n{name}:{}", hex(&Sha256::digest(&bytes))).as_bytes());
    }
    Ok(hex(&h.finalize()))
}

impl ResultRow {
    /// True for a drawing companion's row (`"kind": "drawing"`).
    pub fn is_drawing(&self) -> bool {
        self.kind.as_deref() == Some("drawing")
    }

    /// The stored kind: "drawing" or "model".
    pub fn kind_text(&self) -> &'static str {
        if self.is_drawing() {
            "drawing"
        } else {
            "model"
        }
    }

    /// The probes as stored: at most 20, each {name, ok, error} with short text. Anything that
    /// isn't that shape is dropped, not refused.
    pub fn probes_json(&self) -> Option<String> {
        let short = |v: &serde_json::Value, n: usize| -> String {
            v.as_str()
                .unwrap_or("")
                .chars()
                .filter(|c| !c.is_control())
                .take(n)
                .collect()
        };
        let list: Vec<serde_json::Value> = self
            .probes
            .as_array()?
            .iter()
            .filter(|p| p.is_object())
            .take(20)
            .map(|p| {
                serde_json::json!({
                    "name": short(&p["name"], 60),
                    "ok": p["ok"].as_bool().unwrap_or(false),
                    "error": short(&p["error"], 300),
                })
            })
            .collect();
        (!list.is_empty()).then(|| serde_json::Value::Array(list).to_string())
    }

    pub fn probe_kept_text(&self) -> Option<String> {
        let t: String = self
            .probe_kept
            .as_str()?
            .chars()
            .filter(|c| !c.is_control())
            .take(60)
            .collect();
        (!t.is_empty()).then_some(t)
    }
}

/// A builder run read from its results.json and log.
#[derive(Clone, Debug)]
pub(crate) struct BuilderRun {
    pub rows: Vec<ResultRow>,
    pub app: App,
    /// The builder's own version ("2026.11.21.2").
    pub builder: String,
    /// The CAD program's own version ("34.4.0"), or its year and build.
    pub app_version: String,
    pub results_sha256: String,
}

impl BuilderRun {
    /// Model rows with this status. Drawing rows are counted by `drawings`, never here.
    pub fn count(&self, status: &str) -> usize {
        self.rows
            .iter()
            .filter(|r| !r.is_drawing() && r.status == status)
            .count()
    }

    /// Drawing rows with this status.
    pub fn drawings(&self, status: &str) -> usize {
        self.rows
            .iter()
            .filter(|r| r.is_drawing() && r.status == status)
            .count()
    }

    /// The recipes it built, as lower-case file ids ("p04a").
    pub fn built(&self) -> HashSet<String> {
        self.rows
            .iter()
            .filter(|r| !r.is_drawing() && r.status == "ok")
            .map(|r| r.id.to_ascii_lowercase())
            .collect()
    }
}

/// Preserve the builder intake's existing family case normalization.
pub(super) fn inferred_id(booklet: &crate::booklet::Booklet, stem: &str) -> Option<String> {
    let split = stem.char_indices().nth(3).map_or(stem.len(), |(i, _)| i);
    let id = format!("{}{}", stem[..split].to_ascii_uppercase(), &stem[split..]);
    let id = booklet.typed_id(&id).into_owned();
    recipe_id(&id).then_some(id)
}

fn recipe_id(id: &str) -> bool {
    let b = id.as_bytes();
    b.len() == 4
        && b[0].is_ascii_uppercase()
        && b[1].is_ascii_digit()
        && b[2].is_ascii_digit()
        && b[3].is_ascii_lowercase()
}

fn value_text(v: &serde_json::Value) -> Option<String> {
    match v {
        serde_json::Value::String(s) if !s.trim().is_empty() => Some(s.trim().to_string()),
        serde_json::Value::Number(n) => Some(n.to_string()),
        _ => None,
    }
}

/// A version or label we store: one short plain line.
fn plain(s: &str) -> Option<String> {
    let s = s.trim();
    ((1..=60).contains(&s.len())
        && s.chars()
            .all(|c| c.is_ascii_alphanumeric() || " .+-_()".contains(c)))
    .then(|| s.to_string())
}

/// The flow a results.json row names: its app ("SolidWorks", "Solid Edge") and, for apps with
/// yearly releases, the year or release in `version`.
/// The bot routes answer an error as JSON ({"error": ...}), the shape the bot reads and shows,
/// never as the HTML error page.
type BotR = Result<Response, crate::pairs::Error>;

async fn bot_builder_output_json(
    st: St,
    mp: Result<Multipart, axum::extract::multipart::MultipartRejection>,
) -> BotR {
    Ok(bot_builder_output(st, mp).await?)
}

async fn bot_builder_receipts_json(
    st: St,
    query: Result<Query<ReceiptQuery>, axum::extract::rejection::QueryRejection>,
) -> BotR {
    Ok(bot_builder_receipts(st, query).await?)
}

fn row_app(app: &str, version: Option<&str>) -> Option<App> {
    let norm: String = app
        .chars()
        .filter(|c| c.is_ascii_alphanumeric())
        .collect::<String>()
        .to_ascii_lowercase();
    let kind = Kind::ALL.into_iter().find(|k| {
        k.key() == norm
            || k.label()
                .chars()
                .filter(|c| c.is_ascii_alphanumeric())
                .collect::<String>()
                .eq_ignore_ascii_case(&norm)
            || (norm.starts_with(k.key()) && *k == Kind::Fusion)
    })?;
    if kind.years().is_empty() {
        return Some(App { kind, year: None });
    }
    let version = version?.trim().trim_start_matches(['r', 'R', 'V', 'v']);
    // Solid Edge rows carry the application's own number ("226.00.01.04" is Solid Edge 2026):
    // 200 + the last two digits of the year, then the update.
    let year: u16 = match version.split_once('.') {
        Some((major, _)) if kind == Kind::SolidEdge => 1800 + major.parse::<u16>().ok()?,
        // Alibre rows carry the full build ("28.1.1.28227" is Alibre Design 28).
        Some((major, _)) if kind == Kind::Alibre => major.parse().ok()?,
        // Others carry the year, sometimes with an update after a dot ("2026.4" is Inventor 2026).
        _ => version.split('.').next()?.parse().ok()?,
    };
    kind.years().contains(&year).then_some(App {
        kind,
        year: Some(year),
    })
}

/// The builder version in a run folder name: the dotted digits after its last "-"
/// ("build_solidedge-SolidEdge-2026.11.22.4" is 2026.11.22.4; "-2" suffixes of a repeat run are ignored).
fn output_version(output: &str) -> Option<String> {
    output
        .rsplit(['-', '\\', '/'])
        .find(|t| t.split('.').count() >= 3)
        .filter(|t| {
            t.split('.')
                .all(|p| !p.is_empty() && p.bytes().all(|b| b.is_ascii_digit()))
        })
        .and_then(plain)
}

/// The text after `marker` up to the next space, from the first log line that has it.
fn log_value(log: &str, marker: &str) -> Option<String> {
    log.lines().find_map(|l| {
        let rest = &l[l.find(marker)? + marker.len()..];
        plain(rest.split_whitespace().next()?)
    })
}

/// The CAD revision the builder's setup line names ("SolidWorks revision 34.4.0; output folder
/// ..."): dotted digits only, after the first " revision ", from any line. A trailing ';' or ','
/// is dropped, and a word such as "(the" in a later error message is never taken.
fn log_revision(log: &str) -> Option<String> {
    log.lines().find_map(|l| {
        let mut rest = l;
        while let Some(i) = rest.find(" revision ") {
            rest = &rest[i + " revision ".len()..];
            let tok = rest
                .split_whitespace()
                .next()
                .unwrap_or("")
                .trim_end_matches([';', ',', '.']);
            let dotted = tok
                .split('.')
                .all(|p| !p.is_empty() && p.bytes().all(|b| b.is_ascii_digit()));
            if dotted && tok.contains('.') && tok.len() <= 20 {
                return Some(tok.to_string());
            }
        }
        None
    })
}

/// Reads a run: the results rows must all be recipe rows of one app and version. The flow, the
/// builder version, and the app version come from the arguments when given, else from the rows
/// and the log ("builder=2026.11.21.2", "Fixture Builder 2026.11.21.2", "SolidWorks revision
/// 34.4.0"), else the app's year and build.
pub(crate) fn read_run(
    booklet: &crate::booklet::Booklet,
    results: &[u8],
    log: Option<&str>,
    flow: Option<&str>,
    builder: Option<&str>,
    app_version: Option<&str>,
) -> Result<BuilderRun, String> {
    // Windows PowerShell 5.1 writes UTF-8 with a byte-order mark (Set-Content -Encoding UTF8); serde_json refuses it.
    let results = results.strip_prefix(b"\xEF\xBB\xBF").unwrap_or(results);
    let mut rows: Vec<ResultRow> = serde_json::from_slice(results)
        .map_err(|_| "results.json isn't a Fixture Builder results list".to_string())?;
    if rows.is_empty() || rows.len() > MAX_RESULT_ROWS {
        return Err("results.json has no rows, or too many".into());
    }
    let mut seen = HashSet::new();
    for r in &mut rows {
        r.id = booklet.typed_id(&r.id).into_owned();
        if !recipe_id(&r.id)
            || !matches!(
                r.status.as_str(),
                "ok" | "failed" | "not_scripted" | "skipped_built"
            )
        {
            return Err(format!(
                "results.json row {:?} isn't a builder result (recipe id and ok, failed, not_scripted or skipped_built)",
                r.id.chars().take(20).collect::<String>()
            ));
        }
        if r.status == "ok"
            && r.app.replace(' ', "").eq_ignore_ascii_case("SolidEdge")
            && !r.is_drawing()
        {
            let misses = crate::check::solidedge_readbacks::compare(&r.id, &r.measured);
            if !misses.is_empty() {
                r.status = "failed".into();
                r.error = format!("readback check: {}", misses.join("; "));
            }
        }
        if let Some(b) = &r.built_in {
            if base_name(b).as_deref() != Some(b.as_str())
                || b.chars().count() > 80
                || b.contains(['/', '\\'])
            {
                return Err(format!(
                    "results.json row {} has a built_in that isn't a plain folder name",
                    r.id
                ));
            }
        }
        if !matches!(r.kind.as_deref(), None | Some("model") | Some("drawing")) {
            return Err(format!(
                "results.json row {} has a kind that isn't model or drawing",
                r.id
            ));
        }
        if !seen.insert((r.id.clone(), r.is_drawing())) {
            return Err(format!("results.json lists {} twice", r.id));
        }
    }
    let first = &rows[0];
    let year = value_text(&first.version);
    if rows
        .iter()
        .any(|r| r.app != first.app || value_text(&r.version) != year)
    {
        return Err("results.json mixes apps or versions; send one run at a time".into());
    }
    let app = match flow {
        Some(f) => App::from_key(f).ok_or_else(|| format!("no flow {f}"))?,
        None => row_app(&first.app, year.as_deref()).ok_or_else(|| {
            format!(
                "results.json names an app or version we have no flow for ({} {})",
                first.app.chars().take(30).collect::<String>(),
                year.as_deref().unwrap_or("")
            )
        })?,
    };
    let log = log.unwrap_or("");
    let builder = match builder {
        Some(b) => plain(b).ok_or("give the builder version as one short plain line")?,
        None => rows
            .iter()
            .find_map(|r| r.builder.as_deref().and_then(plain))
            .or_else(|| {
                rows.iter()
                    .find_map(|r| output_version(r.output.as_deref()?))
            })
            .or_else(|| log_value(log, "builder="))
            .or_else(|| log_value(log, "Fixture Builder "))
            .unwrap_or_else(|| "unknown".into()),
    };
    let app_version = match app_version {
        Some(v) => plain(v).ok_or("give the app version as one short plain line")?,
        None => {
            // The rows are the canonical source ("2026 build 4-0"); the setup line's revision
            // ("34.4.0") stands in when the rows have no build.
            let build = value_text(&first.build);
            // Solid Edge's row version is its own number ("226.00.01.04") and its build repeats
            // the end of it, so it is stored as the year with that number: "2026 (226.00.01.04)".
            let solid_edge = match (app.kind, app.year, &year) {
                (Kind::SolidEdge, Some(a), Some(y)) => plain(&format!("{a} ({y})")),
                _ => None,
            };
            solid_edge
                .or_else(|| match (&year, build) {
                    (Some(y), Some(b)) => plain(&format!("{y} build {b}")),
                    _ => None,
                })
                .or_else(|| log_revision(log))
                .or_else(|| year.as_deref().and_then(plain))
                .unwrap_or_else(|| "unknown".into())
        }
    };
    Ok(BuilderRun {
        rows,
        app,
        builder,
        app_version,
        results_sha256: hex(&Sha256::digest(results)),
    })
}

/// Who sent a run and on what terms.
pub(crate) struct BatchTerms<'a> {
    /// private (the default) or cc0, for every file without its own entry in `per_file`.
    pub consent: &'a str,
    /// Where and when they agreed, for cc0.
    pub consent_note: Option<&'a str>,
    /// A file's own consent and note, by lower-case file id (a refiled pair keeps its own).
    pub per_file: HashMap<String, (String, Option<String>)>,
    /// bot, refile or portal.
    pub via: &'a str,
    /// The message or pairs it came from.
    pub origin: Option<&'a str>,
    pub booklet: &'a str,
}

/// What a run became.
#[derive(Debug)]
pub(crate) struct BatchReceipt {
    pub batch: i64,
    pub new: bool,
    pub imported: Vec<Imported>,
    /// Recipes whose CC0 choice was not applied because the file did not pass the privacy check.
    pub held_private: Vec<String>,
    /// Drawing rows marked ok whose drawing file is not in the run: stored as failed.
    pub missing_drawings: Vec<String>,
    /// Kept `<id>-drawing.<ext>` files that no drawing row lists.
    pub unlisted_drawings: Vec<String>,
}

/// Puts the flow in the volunteer's list when it isn't there yet, so the files show on their page
/// and the scoreboard.
fn ensure_flow(st: &AppState, v: &Volunteer, app: App) -> Result<Volunteer, String> {
    let c = st.conn().map_err(|e| e.1)?;
    let apps = steps::parse_apps(&v.apps);
    if !apps.contains(&app) {
        let list: Vec<String> = apps.iter().map(|a| a.key()).chain([app.key()]).collect();
        db::set_apps(&c, v.id, &list.join(","))?;
        db::log_event(
            &c,
            v.id,
            "apps",
            &format!("{} added for Fixture Builder output", app.label()),
        )?;
    }
    db::volunteer_by_id(&c, v.id)?.ok_or_else(|| "volunteer vanished".to_string())
}

/// Records a staged run (the folder holds its files, results.json, and the log) as recipe
/// uploads: only the recipes the builder marked ok, each with its STEP, the builder and app
/// versions as the upload's note and app version. The folder is kept as the batch's record.
pub(crate) async fn record_run(
    st: &AppState,
    v: &Volunteer,
    staged: &FsPath,
    run: &BuilderRun,
    terms: &BatchTerms<'_>,
) -> Result<BatchReceipt, String> {
    let v = ensure_flow(st, v, run.app)?;
    let content = st.content();
    let booklet = &content.booklet;
    let mut files = canonical_files(booklet, folder_files(staged)?)?;
    files.remove(&RESULTS_NAME.to_ascii_lowercase());
    files.remove(&LOG_NAME.to_ascii_lowercase());
    // Drawing rows are checked against the files: an ok row with no file is stored as failed, and a kept
    // companion file no row lists is reported. Companions are never imported as the part's design.
    let missing_drawings: Vec<String> = run
        .rows
        .iter()
        .filter(|r| r.is_drawing() && r.status == "ok" && !has_drawing_file(&files, &r.id))
        .map(|r| r.id.clone())
        .collect();
    let mut unlisted_drawings: Vec<String> = files
        .keys()
        .filter(|n| {
            drawing_file_id(booklet, n).is_some_and(|id| {
                !run.rows
                    .iter()
                    .any(|r| r.is_drawing() && r.id.eq_ignore_ascii_case(&id))
            })
        })
        .cloned()
        .collect();
    unlisted_drawings.sort();
    let key = run_key(booklet, run, staged)?;
    files.retain(|name, _| drawing_file_id(booklet, name).is_none());
    let built = run.built();
    let note = format!(
        "Fixture Builder {}, {} version {}",
        run.builder,
        run.app.label(),
        run.app_version
    );
    let plan = ImportPlan {
        booklet: terms.booklet,
        keep_note: None,
        apps: vec![run.app],
        only: Some(&built),
        left_out_why: LEFT_OUT,
        step_beside: true,
        note: Some(&note),
        app_version: Some(&run.app_version),
    };
    let imported = import_files(st, &v, &files, &plan).await?;
    let new = imported
        .iter()
        .any(|i| matches!(i, Imported::Recorded { .. }));
    // CC0 is released only for a file that passes the privacy check (fail closed: no scanner, no CC0 for a Fusion
    // design). The check runs before the transaction opens because it waits on an external command.
    let mut held_private = Vec::new();
    let mut held_ids = HashSet::new();
    for i in &imported {
        let Imported::Recorded { key, upload, .. } = i else {
            continue;
        };
        let fid = key
            .rsplit_once(':')
            .map_or(key.as_str(), |x| x.1)
            .to_ascii_lowercase();
        let wants_cc0 = terms
            .per_file
            .get(&fid)
            .map_or(terms.consent, |(c, _)| c.as_str())
            == "cc0";
        if !wants_cc0 {
            continue;
        }
        let found = {
            let c = st.conn().map_err(|e| e.1)?;
            db::upload(&c, *upload)?
        };
        let Some(found) = found else { continue };
        // The inflate-aware scan already ran when the file was stored: a flagged file, or one whose scan did not finish
        // clean, is never released.
        if found.privacy_hit || found.privacy_scan != Some(1) {
            held_ids.insert(*upload);
            held_private.push(fid);
            continue;
        }
        let stored = found.stored_path;
        if !crate::privacy::needs_check(&ext_of(&stored)) {
            continue;
        }
        let tool = crate::privacy::configured();
        if crate::privacy::scan_with(tool.as_deref(), &st.data_dir.join(&stored))
            .await
            .is_err()
        {
            held_ids.insert(*upload);
            held_private.push(fid);
        }
    }
    let mut c = st.conn().map_err(|e| e.1)?;
    // The same run sent again records nothing new: point at the batch it already is.
    if !new {
        let same: Option<i64> = c
            .query_row(
                "SELECT id FROM builder_batches WHERE volunteer_id=?1 AND results_sha256=?2 AND flow=?3 ORDER BY id DESC LIMIT 1",
                rusqlite::params![v.id, key, run.app.key()],
                |r| r.get(0),
            )
            .optional()
            .map_err(|e| e.to_string())?;
        if let Some(batch) = same {
            let _ = std::fs::remove_dir_all(staged);
            return Ok(BatchReceipt {
                batch,
                new: false,
                imported,
                held_private: Vec::new(),
                missing_drawings: Vec::new(),
                unlisted_drawings: Vec::new(),
            });
        }
    }
    let upload_of = |id: &str| {
        let key = format!("{}:{id}", run.app.key());
        imported.iter().find_map(|i| match i {
            Imported::Recorded { key: k, upload, .. } | Imported::Already { key: k, upload }
                if *k == key =>
            {
                Some(*upload)
            }
            _ => None,
        })
    };
    let tx = c
        .transaction_with_behavior(rusqlite::TransactionBehavior::Immediate)
        .map_err(|e| e.to_string())?;
    let dir = st.data_dir.join("builder");
    tx.execute(
        "INSERT INTO builder_batches(volunteer_id,flow,builder,app_version,consent,consent_note,via,origin,results_sha256,dir,built,failed,not_scripted,created,skipped_built) VALUES(?1,?2,?3,?4,?5,?6,?7,?8,?9,'',?10,?11,?12,?13,?14)",
        rusqlite::params![
            v.id,
            run.app.key(),
            run.builder,
            run.app_version,
            terms.consent,
            terms.consent_note,
            terms.via,
            terms.origin,
            key,
            run.count("ok") as i64,
            run.count("failed") as i64,
            run.count("not_scripted") as i64,
            db::now(),
            run.count("skipped_built") as i64
        ],
    )
    .map_err(|e| e.to_string())?;
    let batch = tx.last_insert_rowid();
    let kept = dir.join(batch.to_string());
    tx.execute(
        "UPDATE builder_batches SET dir=?2 WHERE id=?1",
        rusqlite::params![batch, rel_path(&st.data_dir, &kept)],
    )
    .map_err(|e| e.to_string())?;
    for r in &run.rows {
        let mitigations = (!r.mitigations.is_null()).then(|| r.mitigations.to_string());
        let no_file = r.is_drawing() && missing_drawings.contains(&r.id);
        let (status, error) = if no_file {
            (
                "failed",
                "marked ok, but the run has no drawing file for it".to_string(),
            )
        } else {
            (
                r.status.as_str(),
                r.error.chars().take(2000).collect::<String>(),
            )
        };
        tx.execute(
            "INSERT INTO builder_results(batch_id,recipe,status,error,mitigations,seconds,upload_id,built_in,probes,probe_kept,kind) VALUES(?1,?2,?3,?4,?5,?6,?7,?8,?9,?10,?11)",
            rusqlite::params![
                batch,
                r.id,
                status,
                error,
                mitigations,
                r.seconds,
                if r.is_drawing() { None } else { upload_of(&r.id) },
                r.built_in,
                r.probes_json(),
                r.probe_kept_text(),
                r.kind_text()
            ],
        )
        .map_err(|e| e.to_string())?;
    }
    // Consent is per file: a new upload takes the run's choice (or its pair's, when refiled).
    for i in &imported {
        let Imported::Recorded { key, upload, .. } = i else {
            continue;
        };
        let fid = key
            .rsplit_once(':')
            .map_or(key.as_str(), |x| x.1)
            .to_ascii_lowercase();
        let (consent, note) = terms
            .per_file
            .get(&fid)
            .map(|(c, n)| (c.as_str(), n.as_deref()))
            .unwrap_or((terms.consent, terms.consent_note));
        if consent == "cc0" && !held_ids.contains(upload) {
            tx.execute(
                "UPDATE uploads SET consent='cc0', consent_note=?2, consent_at=?3 WHERE id=?1 AND privacy_hit=0 AND privacy_scan=1",
                rusqlite::params![upload, note, db::now()],
            )
            .map_err(|e| e.to_string())?;
        }
    }
    let recorded = imported
        .iter()
        .filter(|i| matches!(i, Imported::Recorded { .. }))
        .count();
    db::log_event(
        &tx,
        v.id,
        "builder output",
        &format!(
            "batch {batch} ({}): {}, builder {}, app {}: {recorded} recorded; built {}, failed {}, not scripted {}, skipped (already built) {}; {}",
            terms.via,
            run.app.key(),
            run.builder,
            run.app_version,
            run.count("ok"),
            run.count("failed"),
            run.count("not_scripted"),
            run.count("skipped_built"),
            terms.consent
        ),
    )?;
    std::fs::create_dir_all(&dir).map_err(|e| format!("storage: {e}"))?;
    std::fs::rename(staged, &kept).map_err(|e| format!("storage: {e}"))?;
    if let Err(e) = tx.commit() {
        let _ = std::fs::rename(&kept, staged);
        return Err(e.to_string());
    }
    Ok(BatchReceipt {
        batch,
        new: true,
        imported,
        held_private,
        missing_drawings,
        unlisted_drawings,
    })
}

/// Reassigns a batch after verifying copies of all its linked uploads.
pub fn move_batch(st: &AppState, batch: i64, handle: &str, apply: bool) -> Result<Vec<String>, String> {
    let mut c = st.conn().map_err(|e| e.1)?;
    let (old, flow): (i64, String) = c.query_row(
        "SELECT volunteer_id,flow FROM builder_batches WHERE id=?1", [batch],
        |r| Ok((r.get(0)?, r.get(1)?)),
    ).optional().map_err(|e| e.to_string())?.ok_or("unknown batch")?;
    let source = db::volunteer_by_id(&c, old)?.ok_or("unknown source volunteer")?;
    let target = db::volunteer_by_handle(&c, handle)?.ok_or("unknown handle")?;
    if old == target.id { return Err("batch already belongs to that volunteer".into()); }
    let uploads: Vec<(i64, String, String)> = {
        let mut q = c.prepare("SELECT DISTINCT u.id,u.stored_path,u.sha256 FROM uploads u JOIN builder_results r ON r.upload_id=u.id WHERE r.batch_id=?1 AND u.volunteer_id=?2 ORDER BY u.id").map_err(|e| e.to_string())?;
        let rows = q.query_map(rusqlite::params![batch,old], |r| Ok((r.get(0)?,r.get(1)?,r.get(2)?))).map_err(|e| e.to_string())?;
        rows.collect::<Result<_,_>>().map_err(|e| e.to_string())?
    };
    let linked: i64 = c.query_row("SELECT COUNT(DISTINCT upload_id) FROM builder_results WHERE batch_id=?1", [batch], |r| r.get(0)).map_err(|e| e.to_string())?;
    if linked != uploads.len() as i64 { return Err("batch has uploads owned by another volunteer".into()); }
    let shared: i64 = c.query_row(
        "SELECT COUNT(*) FROM builder_results WHERE batch_id<>?1 AND upload_id IN (SELECT upload_id FROM builder_results WHERE batch_id=?1)",
        [batch], |r| r.get(0),
    ).map_err(|e| e.to_string())?;
    if shared != 0 { return Err("an upload is also linked to another batch".into()); }
    let old_dir = std::path::PathBuf::from("uploads").join(safe_handle(&source.handle));
    let new_dir = std::path::PathBuf::from("uploads").join(safe_handle(&target.handle));
    let mut files = Vec::new();
    for (id, path, sha) in &uploads {
        let path = FsPath::new(path);
        if path.parent() != Some(old_dir.as_path()) { return Err("upload is outside its volunteer folder".into()); }
        let name = path.file_name().ok_or("upload has no file name")?;
        let dest = new_dir.join(name);
        if st.data_dir.join(&dest).try_exists().map_err(|e| e.to_string())? { return Err(format!("target file already exists: {}", dest.display())); }
        files.push((*id, path.to_path_buf(), dest, sha.clone()));
    }
    let mut lines = vec![format!("{} batch {batch}: {} -> {}, {} uploads, flow {flow}", if apply { "Move" } else { "Dry run: move" }, source.handle, target.handle, files.len()), "Apps events left unchanged because they do not identify a batch.".into()];
    for (_, from, to, _) in &files { lines.push(format!("{} -> {}", from.display(), to.display())); }
    if !apply { return Ok(lines); }
    // Keep the connection locked throughout preparation and the transaction.
    let folder = st.data_dir.join(&new_dir);
    let made_folder = !folder.exists();
    std::fs::create_dir_all(&folder).map_err(|e| e.to_string())?;
    let mut copies = Vec::new();
    let result = (|| -> Result<(), String> {
        for (_, from, to, sha) in &files {
            use std::io::Write;
            let bytes = std::fs::read(st.data_dir.join(from)).map_err(|e| e.to_string())?;
            let dest = st.data_dir.join(to);
            let mut out = std::fs::OpenOptions::new().write(true).create_new(true).open(&dest).map_err(|e| e.to_string())?;
            copies.push(dest.clone());
            out.write_all(&bytes).map_err(|e| e.to_string())?;
            out.sync_all().map_err(|e| e.to_string())?;
            let copied = std::fs::read(dest).map_err(|e| e.to_string())?;
            if hex(&Sha256::digest(&copied)) != *sha { return Err(format!("checksum mismatch: {}", from.display())); }
        }
        let tx = c.transaction_with_behavior(rusqlite::TransactionBehavior::Immediate).map_err(|e| e.to_string())?;
        let checked = |actual: usize, expected: usize| -> Result<(), String> {
            if actual == expected { Ok(()) } else { Err("rows changed while moving batch".into()) }
        };
        for (id, from, to, _) in &files {
            checked(tx.execute("UPDATE uploads SET volunteer_id=?1,stored_path=?2 WHERE id=?3 AND volunteer_id=?4 AND stored_path=?5", rusqlite::params![target.id,to.to_string_lossy(),id,old,from.to_string_lossy()]).map_err(|e| e.to_string())?, 1)?;
        }
        checked(tx.execute("UPDATE builder_batches SET volunteer_id=?1 WHERE id=?2 AND volunteer_id=?3", rusqlite::params![target.id,batch,old]).map_err(|e| e.to_string())?, 1)?;
        let receipts: usize = tx.query_row("SELECT COUNT(*) FROM builder_receipts WHERE batch_id=?1", [batch], |r| r.get(0)).map_err(|e| e.to_string())?;
        checked(tx.execute("UPDATE builder_receipts SET volunteer_id=?1 WHERE batch_id=?2", rusqlite::params![target.id,batch]).map_err(|e| e.to_string())?, receipts)?;
        let prefix = format!("batch {batch} (");
        let events: usize = tx.query_row("SELECT COUNT(*) FROM events WHERE volunteer_id=?1 AND substr(detail,1,length(?2))=?2", rusqlite::params![old,prefix], |r| r.get(0)).map_err(|e| e.to_string())?;
        checked(tx.execute("UPDATE events SET volunteer_id=?1 WHERE volunteer_id=?2 AND substr(detail,1,length(?3))=?3", rusqlite::params![target.id,old,prefix]).map_err(|e| e.to_string())?, events)?;
        let mut apps: Vec<&str> = target.apps.split(',').filter(|a| !a.is_empty()).collect();
        if !apps.contains(&flow.as_str()) { apps.push(&flow); }
        checked(tx.execute("UPDATE volunteers SET apps=?1 WHERE id=?2 AND apps=?3", rusqlite::params![apps.join(","),target.id,target.apps]).map_err(|e| e.to_string())?, 1)?;
        let remaining: i64 = tx.query_row("SELECT (SELECT COUNT(*) FROM builder_batches WHERE volunteer_id=?1 AND flow=?2)+(SELECT COUNT(*) FROM uploads WHERE volunteer_id=?1 AND substr(step,1,length(?2)+1)=?2||':')", rusqlite::params![old,flow], |r| r.get(0)).map_err(|e| e.to_string())?;
        if remaining == 0 {
            let apps = source.apps.split(',').filter(|a| *a != flow).collect::<Vec<_>>().join(",");
            checked(tx.execute("UPDATE volunteers SET apps=?1 WHERE id=?2 AND apps=?3", rusqlite::params![apps,old,source.apps]).map_err(|e| e.to_string())?, 1)?;
        }
        db::log_event(&tx, target.id, "move batch", &format!("batch {batch}: {} -> {}", source.handle, target.handle))?;
        tx.commit().map_err(|e| e.to_string())
    })();
    if let Err(error) = result {
        let mut errors = vec![error];
        for copy in copies { if let Err(e) = std::fs::remove_file(copy) { errors.push(format!("copy cleanup: {e}")); } }
        if made_folder { if let Err(e) = std::fs::remove_dir(folder) { errors.push(format!("folder cleanup: {e}")); } }
        return Err(errors.join("; "));
    }
    for (_, from, _, _) in &files {
        if let Err(e) = std::fs::remove_file(st.data_dir.join(from)) {
            lines.push(format!("Moved; original file needs cleanup: {}: {e}", from.display()));
        }
    }
    Ok(lines)
}

/// Records the recipes a batch built but stored no upload for (say the flow had no step for them
/// then), from the files the batch kept, as `record_run` would have, and links them to the batch's
/// results. Safe to repeat: a file already recorded byte for byte is left alone. Returns a line each.
pub async fn rerecord_batch(st: &AppState, batch: i64) -> Result<Vec<String>, String> {
    let (volunteer, flow, builder, app_version, consent, consent_note, dir): (
        i64,
        String,
        String,
        String,
        String,
        Option<String>,
        String,
    ) = st
        .conn()
        .map_err(|e| e.1)?
        .query_row(
            "SELECT volunteer_id,flow,builder,app_version,consent,consent_note,dir FROM builder_batches WHERE id=?1",
            [batch],
            |r| {
                Ok((
                    r.get(0)?,
                    r.get(1)?,
                    r.get(2)?,
                    r.get(3)?,
                    r.get(4)?,
                    r.get(5)?,
                    r.get(6)?,
                ))
            },
        )
        .optional()
        .map_err(|e| e.to_string())?
        .ok_or_else(|| format!("no batch {batch}"))?;
    let v = db::volunteer_by_id(&*st.conn().map_err(|e| e.1)?, volunteer)?
        .ok_or("the batch's volunteer is gone")?;
    let app = App::from_key(&flow).ok_or_else(|| format!("no flow {flow}"))?;
    let missing: HashSet<String> = {
        let c = st.conn().map_err(|e| e.1)?;
        let mut q = c
            .prepare("SELECT recipe FROM builder_results WHERE batch_id=?1 AND kind='model' AND status='ok' AND upload_id IS NULL")
            .map_err(|e| e.to_string())?;
        let rows = q
            .query_map([batch], |r| r.get::<_, String>(0))
            .map_err(|e| e.to_string())?
            .collect::<Result<Vec<_>, _>>()
            .map_err(|e| e.to_string())?;
        rows.into_iter().map(|r| r.to_ascii_lowercase()).collect()
    };
    if missing.is_empty() {
        return Ok(vec![format!(
            "batch {batch}: every built recipe has its upload"
        )]);
    }
    let content = st.content();
    let booklet = &content.booklet;
    let mut files = canonical_files(booklet, folder_files(&st.data_dir.join(&dir))?)?;
    files.remove(&RESULTS_NAME.to_ascii_lowercase());
    files.remove(&LOG_NAME.to_ascii_lowercase());
    files.retain(|name, _| drawing_file_id(booklet, name).is_none());
    let v = ensure_flow(st, &v, app)?;
    let note = format!(
        "Fixture Builder {builder}, {} version {app_version}",
        app.label()
    );
    let booklet = st.content().booklet.version.clone();
    let plan = ImportPlan {
        booklet: &booklet,
        keep_note: None,
        apps: vec![app],
        only: Some(&missing),
        left_out_why: "already recorded with the batch",
        step_beside: true,
        note: Some(&note),
        app_version: Some(&app_version),
    };
    let imported = import_files(st, &v, &files, &plan).await?;
    let mut lines = Vec::new();
    let mut seen = HashSet::new();
    for i in &imported {
        match i {
            Imported::Recorded { key, upload, .. } | Imported::Already { key, upload } => {
                let id = key.rsplit_once(':').map_or(key.as_str(), |x| x.1);
                if !missing.contains(&id.to_ascii_lowercase()) {
                    continue;
                }
                seen.insert(id.to_ascii_lowercase());
                let c = st.conn().map_err(|e| e.1)?;
                c.execute(
                    "UPDATE builder_results SET upload_id=?3 WHERE batch_id=?1 AND recipe=?2 COLLATE NOCASE AND kind='model' AND upload_id IS NULL",
                    rusqlite::params![batch, id, upload],
                )
                .map_err(|e| e.to_string())?;
                if consent == "cc0" && matches!(i, Imported::Recorded { .. }) {
                    c.execute(
                        "UPDATE uploads SET consent='cc0', consent_note=?2, consent_at=?3 WHERE id=?1 AND privacy_hit=0 AND privacy_scan=1",
                        rusqlite::params![upload, consent_note, db::now()],
                    )
                    .map_err(|e| e.to_string())?;
                }
                lines.push(i.line());
            }
            Imported::Skipped { key, why } => {
                let id = key.rsplit_once(':').map_or(key.as_str(), |x| x.1);
                if missing.contains(&id.to_ascii_lowercase()) {
                    seen.insert(id.to_ascii_lowercase());
                    lines.push(format!("{key}: {why}"));
                }
            }
            Imported::LeftOut { .. } => {}
        }
    }
    for id in missing.iter().filter(|m| !seen.contains(*m)) {
        lines.push(format!("{id}: no file for it in the batch's folder"));
    }
    lines.sort();
    Ok(lines)
}

/// The volunteer a Discord account sends as: the one matched to that id, else the one with that
/// username (matched now), else a new volunteer for them (no link is sent; the team can).
pub(crate) fn volunteer_for_discord(
    c: &Connection,
    user_id: &str,
    username: Option<&str>,
) -> Result<Volunteer, String> {
    let by_id: Option<i64> = c
        .query_row(
            "SELECT id FROM volunteers WHERE discord_user_id=?1 ORDER BY id LIMIT 1",
            [user_id],
            |r| r.get(0),
        )
        .optional()
        .map_err(|e| e.to_string())?;
    if let Some(id) = by_id {
        return db::volunteer_by_id(c, id)?.ok_or_else(|| "volunteer vanished".into());
    }
    let username = username.map(str::trim).filter(|u| !u.is_empty());
    if let Some(u) = username {
        if db::match_discord(c, u, user_id)? == Some(true) {
            let id: i64 = c
                .query_row(
                    "SELECT id FROM volunteers WHERE discord_user_id=?1 ORDER BY id LIMIT 1",
                    [user_id],
                    |r| r.get(0),
                )
                .map_err(|e| e.to_string())?;
            return db::volunteer_by_id(c, id)?.ok_or_else(|| "volunteer vanished".into());
        }
    }
    let base: String = username
        .map(|u| {
            u.chars()
                .map(|c| {
                    if c.is_ascii_alphanumeric() || c == '-' || c == '_' {
                        c.to_ascii_lowercase()
                    } else {
                        '-'
                    }
                })
                .take(30)
                .collect::<String>()
        })
        .filter(|h| valid_handle(h) && h.chars().any(|c| c.is_ascii_alphanumeric()))
        .unwrap_or_else(|| format!("discord-{}", &user_id[user_id.len().saturating_sub(6)..]));
    let mut handle = base.clone();
    let mut n = 2;
    while db::volunteer_by_handle(c, &handle)?.is_some() {
        handle = format!("{base}-{n}");
        n += 1;
    }
    let tx = c.unchecked_transaction().map_err(|e| e.to_string())?;
    db::create_volunteer(&tx, &handle, &new_token())?;
    let v = db::volunteer_by_handle(&tx, &handle)?.ok_or("volunteer not created")?;
    // A username already taken by another volunteer stays theirs; the id is enough here.
    let free = match username {
        Some(u) => tx
            .query_row(
                "SELECT 1 FROM volunteers WHERE discord_username=?1 COLLATE NOCASE",
                [u],
                |_| Ok(()),
            )
            .optional()
            .map_err(|e| e.to_string())?
            .is_none(),
        None => false,
    };
    if free {
        db::set_discord(&tx, v.id, username)?;
    }
    tx.execute(
        "UPDATE volunteers SET discord_user_id=?1 WHERE id=?2",
        rusqlite::params![user_id, v.id],
    )
    .map_err(|e| e.to_string())?;
    db::log_event(
        &tx,
        v.id,
        "created",
        "from Fixture Builder output sent on Discord",
    )?;
    tx.commit().map_err(|e| e.to_string())?;
    db::volunteer_by_id(c, v.id)?.ok_or_else(|| "volunteer not created".into())
}

/// A file name as sent: its base name only (zips from Windows use backslashes), one plain name.
pub(crate) fn base_name(name: &str) -> Option<String> {
    let n = name.rsplit(['/', '\\']).next()?.trim();
    (!n.is_empty()
        && n.len() <= 120
        && !n.starts_with('.')
        && !n.chars().any(|c| c.is_control() || c == ':'))
    .then(|| n.to_string())
}

/// The same volunteer's run before this batch on the same flow (counts, builder version, when
/// it was recorded), or null on a first run, so the bot can say how this run compares.
fn previous_batch(st: &AppState, volunteer: i64, flow: &str, batch: i64) -> serde_json::Value {
    let Ok(c) = st.conn() else {
        return serde_json::Value::Null;
    };
    c.query_row(
        "SELECT id,built,failed,not_scripted,builder,created,skipped_built FROM builder_batches WHERE volunteer_id=?1 AND flow=?2 AND id<?3 ORDER BY id DESC LIMIT 1",
        rusqlite::params![volunteer, flow, batch],
        |r| {
            Ok(serde_json::json!({
                "batch": r.get::<_, i64>(0)?,
                "built": r.get::<_, i64>(1)?,
                "failed": r.get::<_, i64>(2)?,
                "not_scripted": r.get::<_, i64>(3)?,
                "builder": r.get::<_, String>(4)?,
                "created": r.get::<_, i64>(5)?,
                "skipped_built": r.get::<_, i64>(6)?,
            }))
        },
    )
    .optional()
    .ok()
    .flatten()
    .unwrap_or(serde_json::Value::Null)
}

/// The files a recorded batch kept (lower-case name to path), or None when its folder is gone.
fn batch_files(st: &AppState, batch: i64) -> Option<HashMap<String, std::path::PathBuf>> {
    let dir: String = st
        .conn()
        .ok()?
        .query_row(
            "SELECT dir FROM builder_batches WHERE id=?1",
            [batch],
            |r| r.get(0),
        )
        .ok()?;
    (!dir.is_empty())
        .then(|| folder_files(&st.data_dir.join(dir)).ok())
        .flatten()
}

/// Why a recipe the builder made ("ok") has no upload row of its own, in plain words, and that
/// the build still counts. Four causes: the flow has no step for it, its file wasn't in the
/// zip, a file that must go with it wasn't, or it is too large.
fn not_stored_why(st: &AppState, app: App, id: &str, batch: i64) -> String {
    let step = steps::steps_for(&st.content().booklet, &[app])
        .into_iter()
        .find(|s| s.file_id().eq_ignore_ascii_case(id));
    let Some(step) = step else {
        return format!(
            "{id}: kept with this batch's files, but no upload row of its own: the {} list on the portal has no step for {id} (a recipe marked for another app only, say). The build still counts.",
            app.label()
        );
    };
    let generic = format!(
        "{id}: built, but not stored as an upload (its file couldn't be used); the build still counts. Send the file again any time."
    );
    let Some(files) = batch_files(st, batch) else {
        return generic;
    };
    let by_step = import_names(&st.content().booklet, files.keys());
    let lower = step.file_id().to_ascii_lowercase();
    let Some(name) = step
        .extensions()
        .iter()
        .find_map(|e| by_step.get(&format!("{lower}.{e}")))
    else {
        return format!(
            "{id}: built, but its file wasn't in the zip (left out before upload), so there's no upload row; the build still counts. Send the file again any time."
        );
    };
    let too_large = files
        .get(name)
        .and_then(|p| std::fs::metadata(p).ok())
        .is_some_and(|m| m.len() as usize > MAX_CAD_BYTES);
    if too_large {
        return format!(
            "{id}: built, but its file is larger than {} MB, which is the most the portal takes in a zip, so there's no upload row; the build still counts. Send that one file on its own from your upload page.",
            MAX_CAD_BYTES / (1024 * 1024)
        );
    }
    let stem = name.rsplit_once('.').map_or(name.as_str(), |x| x.0);
    for (field, exts, _) in step.companions() {
        if Step::companion_required(field)
            && !exts
                .iter()
                .any(|e| files.contains_key(&format!("{stem}.{e}")))
        {
            return format!(
                "{id}: built, but a file that goes with it (.{}) wasn't in the zip, so there's no upload row; the build still counts. Send the zip again with it, any time.",
                exts.join(" or .")
            );
        }
    }
    generic
}

/// One plain sentence over `not_stored_why` rows, or None when every built recipe has its row.
fn not_stored_summary(built: usize, not_stored: usize) -> Option<String> {
    (not_stored > 0).then(|| {
        format!(
            "{built} recipes built: {} stored as uploads, {not_stored} kept with the batch's files without an upload row (see not_stored).",
            built - not_stored
        )
    })
}

fn receipt_json(
    st: &AppState,
    v: &Volunteer,
    run: &BuilderRun,
    r: &BatchReceipt,
    consent: &str,
) -> serde_json::Value {
    let mut recorded = Vec::new();
    let mut already = Vec::new();
    let mut skipped = Vec::new();
    for i in &r.imported {
        let fid = |k: &str| k.rsplit_once(':').map_or(k, |x| x.1).to_string();
        match i {
            Imported::Recorded {
                key,
                upload,
                verdict,
                ..
            } => recorded.push(serde_json::json!({"recipe": fid(key), "upload": upload, "verdict": verdict})),
            Imported::Already { key, .. } => already.push(fid(key)),
            Imported::Skipped { key, why } => {
                skipped.push(serde_json::json!({"name": fid(key), "why": why}))
            }
            Imported::LeftOut { name, older } => skipped.push(serde_json::json!({
                "name": name,
                "why": if *older { "an older copy, left out" } else { "not a recipe file of this flow, left out" },
            })),
        }
    }
    let stored = |id: &str| {
        let key = format!("{}:{id}", run.app.key());
        r.imported.iter().any(|i| match i {
            Imported::Recorded { key: k, .. } | Imported::Already { key: k, .. } => *k == key,
            _ => false,
        })
    };
    let not_stored: Vec<serde_json::Value> = run
        .rows
        .iter()
        .filter(|row| !row.is_drawing() && row.status == "ok" && !stored(&row.id))
        .map(|row| serde_json::json!({"recipe": row.id, "why": not_stored_why(st, run.app, &row.id, r.batch)}))
        .collect();
    let previous = previous_batch(st, v.id, run.app.key().as_str(), r.batch);
    serde_json::json!({
        "not_stored": not_stored,
        "not_stored_note": not_stored_summary(run.count("ok"), not_stored.len()),
        "batch": r.batch,
        "previous": previous,
        "handle": v.handle,
        "flow": run.app.key(),
        "program": run.app.label(),
        "builder": run.builder,
        "app_version": run.app_version,
        "consent": consent,
        "built": run.count("ok"),
        "failed": run.count("failed"),
        "not_scripted": run.count("not_scripted"),
        "skipped_built": run.count("skipped_built"),
        "drawings": run.drawings("ok") - r.missing_drawings.len(),
        "drawings_failed": run.drawings("failed") + r.missing_drawings.len(),
        "drawings_not_scripted": run.drawings("not_scripted"),
        "unlisted_drawings": r.unlisted_drawings,
        "recorded": recorded,
        "already": already,
        "skipped": skipped,
        "kept_private": r.held_private.iter().map(|id| serde_json::json!({"recipe": id, "why": crate::privacy::HELD_PRIVATE})).collect::<Vec<_>>(),
    })
}

/// Removes a staging folder on every early return.
struct Staging(std::path::PathBuf);
impl Drop for Staging {
    fn drop(&mut self) {
        if !self.0.as_os_str().is_empty() {
            let _ = std::fs::remove_dir_all(&self.0);
        }
    }
}

fn new_staging(st: &AppState) -> Result<Staging, String> {
    let dir = st
        .data_dir
        .join("builder")
        .join(format!("incoming-{:032x}", rand::random::<u128>()));
    std::fs::create_dir_all(&dir).map_err(|e| format!("storage: {e}"))?;
    Ok(Staging(dir))
}

/// POST /api/bot/builder-output (bot token): one Fixture Builder run sent on Discord. Fields:
/// discord_user_id, discord_username, consent (private or cc0), consent_note (where and when,
/// for cc0), source (the message), flow / app_version / builder (else read from the run), the
/// run's results.json as `results`, its log as `log`, and every other file as `file`. The built
/// recipes become recipe uploads; no pair, no submission card.
async fn bot_builder_output(
    State(st): St,
    mp: Result<Multipart, axum::extract::multipart::MultipartRejection>,
) -> R {
    let mut mp = mp.map_err(|_| bad("Send the run as multipart form data."))?;
    let staging = new_staging(&st)?;
    let mut fields: HashMap<String, String> = HashMap::new();
    let (mut results, mut log): (Option<Vec<u8>>, Option<Vec<u8>>) = (None, None);
    let (mut total, mut count) = (0usize, 0usize);
    let mut names = HashSet::new();
    while let Some(mut field) = mp
        .next_field()
        .await
        .map_err(|_| bad("The upload broke off; send it again."))?
    {
        let name = field.name().unwrap_or_default().to_string();
        let file_name = field.file_name().map(str::to_string);
        let mut bytes = Vec::new();
        while let Some(chunk) = field
            .chunk()
            .await
            .map_err(|_| bad("The upload broke off; send it again."))?
        {
            total += chunk.len();
            if total > MAX_BUILDER_BYTES {
                return Err(AppError(
                    StatusCode::PAYLOAD_TOO_LARGE,
                    "A builder run can be at most 300 MB.".into(),
                ));
            }
            bytes.extend_from_slice(&chunk);
        }
        match name.as_str() {
            "results" => results = Some(bytes),
            "log" => log = Some(bytes),
            "file" => {
                count += 1;
                let n = file_name
                    .as_deref()
                    .and_then(base_name)
                    .ok_or_else(|| bad("Every file needs a plain name."))?;
                if count > MAX_BUILDER_FILES || !names.insert(n.to_ascii_lowercase()) {
                    return Err(bad("Too many files, or one name twice."));
                }
                let lower = n.to_ascii_lowercase();
                if lower == RESULTS_NAME.to_ascii_lowercase()
                    || lower == LOG_NAME.to_ascii_lowercase()
                {
                    return Err(bad("Send results.json as results and the log as log."));
                }
                std::fs::write(staging.0.join(&n), &bytes).map_err(|e| format!("storage: {e}"))?;
            }
            "discord_user_id" | "discord_username" | "consent" | "consent_note" | "source"
            | "flow" | "app_version" | "builder" => {
                let text = String::from_utf8(bytes).map_err(|_| bad("Fields are plain text."))?;
                if text.chars().count() > 500 || text.chars().any(|c| c.is_control()) {
                    return Err(bad("Fields are one short line each."));
                }
                fields.insert(name.clone(), text.trim().to_string());
            }
            _ => return Err(bad("Unknown field.")),
        }
    }
    let field = |k: &str| fields.get(k).map(String::as_str).filter(|s| !s.is_empty());
    let user_id = field("discord_user_id")
        .filter(|id| (17..=20).contains(&id.len()) && id.bytes().all(|b| b.is_ascii_digit()))
        .ok_or_else(|| bad("Invalid Discord user id."))?;
    let consent = field("consent").unwrap_or("private");
    if !matches!(consent, "private" | "cc0") {
        return Err(bad("Choose private or cc0."));
    }
    let consent_note = field("consent_note");
    if consent == "cc0" && consent_note.is_none() {
        return Err(bad(
            "Public (CC0) needs a note of where and when they chose it.",
        ));
    }
    if field("source").is_some_and(|s| s.chars().count() > 300) {
        return Err(bad("The source is one short line."));
    }
    let results = results.ok_or_else(|| bad("Send the run's results.json as results."))?;
    let log_text = log
        .as_deref()
        .map(String::from_utf8_lossy)
        .map(|l| l.into_owned());
    let run = read_run(
        &st.content().booklet,
        &results,
        log_text.as_deref(),
        field("flow"),
        field("builder"),
        field("app_version"),
    )
    .map_err(|e| bad(&e))?;
    std::fs::write(staging.0.join(RESULTS_NAME), &results).map_err(|e| format!("storage: {e}"))?;
    if let Some(l) = &log {
        std::fs::write(staging.0.join(LOG_NAME), l).map_err(|e| format!("storage: {e}"))?;
    }
    let v = {
        let c = st.conn()?;
        let v = volunteer_for_discord(&c, user_id, field("discord_username"))?;
        if db::bytes_for(&c, v.id)? + total as i64 > MAX_BYTES_PER_VOLUNTEER {
            return Err(bad("Their stored files would exceed the 5 GB limit."));
        }
        v
    };
    let booklet = st.content().booklet.version.clone();
    let terms = BatchTerms {
        consent,
        consent_note: if consent == "cc0" { consent_note } else { None },
        per_file: HashMap::new(),
        via: "bot",
        origin: field("source"),
        booklet: &booklet,
    };
    let mut staging = staging;
    let receipt = record_run(&st, &v, &staging.0, &run, &terms).await?;
    // record_run kept or removed the folder itself.
    staging.0 = std::path::PathBuf::new();
    let v = db::volunteer_by_id(&*st.conn()?, v.id)?.unwrap_or(v);
    Ok((
        if receipt.new {
            StatusCode::CREATED
        } else {
            StatusCode::OK
        },
        [(header::CACHE_CONTROL, "no-store")],
        Json(receipt_json(&st, &v, &run, &receipt, consent)),
    )
        .into_response())
}

/// What `refile-as-fixtures` is told about the run the pairs came from.
pub struct RefileArgs<'a> {
    pub flow: Option<&'a str>,
    pub builder: Option<&'a str>,
    pub app_version: Option<&'a str>,
    pub results: Option<&'a FsPath>,
    pub log: Option<&'a FsPath>,
    pub booklet: Option<&'a str>,
    /// Say what would happen, change nothing.
    pub dry_run: bool,
}

/// Moves pairs that were really Fixture Builder output into the recipe intake: their designs
/// and STEPs go through the same steps as a run sent to the bot (each keeps its pair's consent),
/// and each pair that became a recipe upload is marked refiled, so it no longer counts as a
/// submission anywhere. Pairs whose file names aren't recipe files stay as they are.
pub async fn refile_pairs(
    st: &AppState,
    ids: &[i64],
    a: &RefileArgs<'_>,
) -> Result<Vec<String>, String> {
    refile_pairs_via(st, ids, a, "refile").await
}

pub(crate) async fn refile_link_pairs(
    st: &AppState,
    ids: &[i64],
    results: &FsPath,
    log: Option<&FsPath>,
) -> Result<(), String> {
    let bytes = std::fs::read(results).map_err(|e| e.to_string())?;
    let text = log.and_then(|p| std::fs::read_to_string(p).ok());
    // An ordinary design archive may contain an unrelated results.json.
    if read_run(&st.content().booklet, &bytes, text.as_deref(), None, None, None).is_err() {
        return Ok(());
    }
    if ids.is_empty() {
        return Ok(());
    }
    refile_pairs_via(st, ids, &RefileArgs {
        flow: None, builder: None, app_version: None,
        results: Some(results), log, booklet: None, dry_run: false,
    }, "link").await?;
    Ok(())
}

async fn refile_pairs_via(
    st: &AppState,
    ids: &[i64],
    a: &RefileArgs<'_>,
    via: &str,
) -> Result<Vec<String>, String> {
    if ids.is_empty() {
        return Err("give pair numbers".into());
    }
    let mut sources = Vec::new();
    {
        let c = st.conn().map_err(|e| e.1)?;
        for &id in ids {
            let p = crate::pairs::refile_source(&c, &st.data_dir, id)?;
            if let Some(r) = &p.refiled {
                return Err(format!("pair #{id} is already refiled: {r}"));
            }
            if p.is_test {
                return Err(format!("pair #{id} is an internal test"));
            }
            sources.push(p);
        }
    }
    let owner = |p: &crate::pairs::RefileSource| (p.volunteer_id, p.discord_user_id.clone());
    if sources.iter().any(|p| owner(p) != owner(&sources[0])) {
        return Err(
            "those pairs are from more than one person; refile one person's at a time".into(),
        );
    }
    let staging = new_staging(st)?;
    let mut names: HashMap<String, i64> = HashMap::new();
    for p in &sources {
        let name = base_name(&p.native_name)
            .ok_or_else(|| format!("pair #{}: no usable file name", p.id))?;
        if let Some(other) = names.insert(name.to_ascii_lowercase(), p.id) {
            return Err(format!(
                "pairs #{other} and #{} are both {name}; refile them separately",
                p.id
            ));
        }
        std::fs::copy(&p.native, staging.0.join(&name))
            .map_err(|e| format!("pair #{}: {e}", p.id))?;
        if let Some((path, step)) = &p.step {
            std::fs::copy(path, staging.0.join(step))
                .map_err(|e| format!("pair #{} STEP: {e}", p.id))?;
        }
    }
    let results = match a.results {
        Some(path) => std::fs::read(path).map_err(|e| format!("{}: {e}", path.display()))?,
        // No results file: each pair named by a recipe counts as built.
        None => {
            let flow = a.flow.ok_or("without --results, give --flow")?;
            let app = App::from_key(flow).ok_or_else(|| format!("no flow {flow}"))?;
            let rows: Vec<serde_json::Value> = names
                .keys()
                .filter_map(|n| n.split_once('.').map(|x| x.0))
                .filter_map(|stem| inferred_id(&st.content().booklet, stem))
                .map(|id| serde_json::json!({"id": id, "status": "ok", "app": app.kind.label(), "version": app.year.map(|y| y.to_string()).unwrap_or_default()}))
                .collect();
            serde_json::to_vec(&rows).map_err(|e| e.to_string())?
        }
    };
    let log = match a.log {
        Some(path) => Some(std::fs::read(path).map_err(|e| format!("{}: {e}", path.display()))?),
        None => None,
    };
    let log_text = log
        .as_deref()
        .map(String::from_utf8_lossy)
        .map(|l| l.into_owned());
    let run = read_run(
        &st.content().booklet,
        &results,
        log_text.as_deref(),
        a.flow,
        a.builder,
        a.app_version,
    )?;
    std::fs::write(staging.0.join(RESULTS_NAME), &results).map_err(|e| format!("storage: {e}"))?;
    if let Some(l) = &log {
        std::fs::write(staging.0.join(LOG_NAME), l).map_err(|e| format!("storage: {e}"))?;
    }
    let first = &sources[0];
    if a.dry_run {
        let built = run.built();
        let mut out = vec![format!(
            "dry run: {} {}, builder {}, app {}: {} built, {} failed, {} not scripted, {} skipped (already built) in results.json",
            run.app.key(),
            first
                .discord_username
                .as_deref()
                .or(first.discord_user_id.as_deref())
                .unwrap_or("portal volunteer"),
            run.builder,
            run.app_version,
            run.count("ok"),
            run.count("failed"),
            run.count("not_scripted"),
            run.count("skipped_built")
        )];
        for p in &sources {
            let stem = p
                .native_name
                .rsplit_once('.')
                .map_or(p.native_name.as_str(), |x| x.0)
                .to_ascii_lowercase();
            out.push(if built.contains(&stem) {
                format!(
                    "pair #{} ({}, {}{}): would be refiled",
                    p.id,
                    p.native_name,
                    p.consent,
                    if p.step.is_some() { ", with STEP" } else { "" }
                )
            } else {
                format!(
                    "pair #{} ({}): not a built recipe file, would stay a submission",
                    p.id, p.native_name
                )
            });
        }
        return Ok(out);
    }
    let v = {
        let c = st.conn().map_err(|e| e.1)?;
        match first.volunteer_id {
            Some(id) => db::volunteer_by_id(&c, id)?.ok_or("no volunteer for the pairs")?,
            None => volunteer_for_discord(
                &c,
                first
                    .discord_user_id
                    .as_deref()
                    .ok_or("the pairs have no sender")?,
                first.discord_username.as_deref(),
            )?,
        }
    };
    // Each design keeps the consent its pair was sent with.
    let per_file: HashMap<String, (String, Option<String>)> = sources
        .iter()
        .filter_map(|p| {
            let stem = p.native_name.rsplit_once('.')?.0.to_ascii_lowercase();
            let note = (p.consent == "cc0").then(|| {
                format!(
                    "sent as public CC0 with pair #{} on {}",
                    p.id,
                    crate::html::date(p.created)
                )
            });
            Some((stem, (p.consent.clone(), note)))
        })
        .collect();
    let origin = format!(
        "pairs {}",
        ids.iter()
            .map(|i| i.to_string())
            .collect::<Vec<_>>()
            .join(",")
    );
    let booklet = a
        .booklet
        .map(str::to_string)
        .unwrap_or_else(|| st.content().booklet.version.clone());
    let terms = BatchTerms {
        consent: if via == "link" { &first.consent } else { "private" },
        consent_note: None,
        per_file,
        via,
        origin: Some(&origin),
        booklet: &booklet,
    };
    let mut staging = staging;
    let receipt = record_run(st, &v, &staging.0, &run, &terms).await?;
    staging.0 = std::path::PathBuf::new();
    let mut out: Vec<String> = receipt.imported.iter().map(Imported::line).collect();
    out.push(format!(
        "batch {} for {}: {} {}, builder {}, app {}",
        receipt.batch,
        v.handle,
        if receipt.new {
            "recorded"
        } else {
            "already recorded as"
        },
        run.app.key(),
        run.builder,
        run.app_version
    ));
    let c = st.conn().map_err(|e| e.1)?;
    let mut refiled = Vec::new();
    for p in &sources {
        let fid = p
            .native_name
            .rsplit_once('.')
            .map_or(p.native_name.as_str(), |x| x.0)
            .to_ascii_lowercase();
        let became = receipt.imported.iter().find_map(|i| match i {
            Imported::Recorded { key, upload, .. } | Imported::Already { key, upload }
                if key
                    .rsplit_once(':')
                    .is_some_and(|x| x.1.eq_ignore_ascii_case(&fid)) =>
            {
                Some((key.clone(), *upload))
            }
            _ => None,
        });
        match became {
            Some((key, upload)) => {
                crate::pairs::mark_refiled(
                    &c,
                    p.id,
                    &format!("fixture batch {}: {key} upload {upload}", receipt.batch),
                )?;
                refiled.push(p.id.to_string());
                out.push(format!(
                    "pair #{} ({}): refiled as {key} (upload #{upload})",
                    p.id, p.native_name
                ));
            }
            None => out.push(format!(
                "pair #{} ({}): not a built recipe file of {}, left as a submission",
                p.id,
                p.native_name,
                run.app.key()
            )),
        }
    }
    if !refiled.is_empty() {
        db::log_event(
            &c,
            v.id,
            "refiled",
            &format!(
                "pairs {} moved into fixture batch {} ({}, builder {})",
                refiled.join(","),
                receipt.batch,
                run.app.key(),
                run.builder
            ),
        )?;
    }
    Ok(out)
}

// ---- POST /v/{token}/builder: a volunteer's launcher uploads a Fixture Builder zip itself ----

/// The most a builder zip may unpack to (designs and STEPs of a whole run).
const MAX_UNPACKED_BYTES: u64 = 1024 * 1024 * 1024;
const MAX_ZIP_ENTRIES: usize = 2000;
const MAX_TEXT_BYTES: u64 = 8 * 1024 * 1024;

/// A rejected upload: status, a stable code the macro can branch on, a message a person can
/// read, and where to go to fix it. Always JSON; this path is for the launcher macro.
struct Refusal(StatusCode, &'static str, String);

fn refuse(status: StatusCode, code: &'static str, message: impl Into<String>) -> Refusal {
    Refusal(status, code, message.into())
}

fn refusal_response(r: Refusal, token: Option<&str>) -> Response {
    let fix_url = match (r.0, token) {
        (StatusCode::NOT_FOUND, _) | (_, None) => "/agents.txt".to_string(),
        (_, Some(t)) => format!("/v/{t}"),
    };
    let message = if r.0.is_server_error() {
        "The portal could not complete this request. Try again or ask a person.".to_string()
    } else {
        r.2
    };
    (
        r.0,
        [(header::CACHE_CONTROL, "no-store")],
        Json(serde_json::json!({
            "status": r.0.as_u16(), "error": r.1, "message": message, "fix_url": fix_url,
        })),
    )
        .into_response()
}

/// Extractor, method and body-limit rejections happen before the handler: answer them as JSON
/// too, so the macro always reads one error shape.
async fn portal_json_errors(req: axum::extract::Request, next: axum::middleware::Next) -> Response {
    let response = next.run(req).await;
    let json = response
        .headers()
        .get(header::CONTENT_TYPE)
        .and_then(|v| v.to_str().ok())
        .is_some_and(|v| v.starts_with("application/json"));
    if response.status().is_success() || json {
        return response;
    }
    let status = response.status();
    let (code, message) = match status {
        StatusCode::PAYLOAD_TOO_LARGE => (
            "payload_too_large",
            "A builder zip can be at most 300 MB.".to_string(),
        ),
        StatusCode::METHOD_NOT_ALLOWED => (
            "method_not_allowed",
            "Use POST with the zip in the bundle field.".to_string(),
        ),
        _ => (
            "request_rejected",
            "Send multipart form data with the zip in the bundle field.".to_string(),
        ),
    };
    refusal_response(Refusal(status, code, message), None)
}

fn app_error(e: AppError) -> Refusal {
    let code = match e.0 {
        StatusCode::NOT_FOUND => "not_found",
        s if s.is_server_error() => "internal_error",
        _ => "request_rejected",
    };
    Refusal(e.0, code, e.1)
}

fn internal(e: impl std::fmt::Display) -> Refusal {
    eprintln!("builder upload: {e}");
    refuse(StatusCode::INTERNAL_SERVER_ERROR, "internal_error", "")
}

/// What reading the zip found.
struct Unzipped {
    /// Names of entries that aren't recipe files of a run, left out.
    left_out: Vec<String>,
}

/// Unpacks a builder zip flat into `dest`: only results.json, the log, and files named by a
/// recipe id are kept. Any path that could leave the folder (zip-slip), a symlink, a program or
/// script, a repeated name, or more than the size limits refuses the whole zip.
fn unzip_run(booklet: &crate::booklet::Booklet, zip_path: &FsPath, dest: &FsPath, budget: u64) -> Result<Unzipped, Refusal> {
    use std::io::Read;
    let bad_zip = || {
        refuse(
            StatusCode::BAD_REQUEST,
            "bad_zip",
            "That isn't a readable ZIP (it may be damaged, encrypted, or use unsupported compression).",
        )
    };
    let file = std::fs::File::open(zip_path).map_err(internal)?;
    let mut archive = zip::ZipArchive::new(file).map_err(|_| bad_zip())?;
    if archive.len() > MAX_ZIP_ENTRIES {
        return Err(refuse(
            StatusCode::BAD_REQUEST,
            "bad_zip",
            format!("A builder zip may hold at most {MAX_ZIP_ENTRIES} entries."),
        ));
    }
    let mut seen = HashSet::new();
    let mut left_out = Vec::new();
    let mut total = 0u64;
    let limit = budget.min(MAX_UNPACKED_BYTES);
    for i in 0..archive.len() {
        let mut item = archive.by_index(i).map_err(|_| bad_zip())?;
        let raw = item.name().to_string();
        // Windows zips use backslashes; read them as folder separators.
        let path = raw.replace('\\', "/");
        let unsafe_path = path.starts_with('/')
            || path.contains(['\0', ':'])
            || path.split('/').any(|c| c == "..")
            || item.unix_mode().is_some_and(|m| m & 0o170000 == 0o120000);
        if unsafe_path {
            return Err(refuse(
                StatusCode::BAD_REQUEST,
                "unsafe_path",
                format!(
                    "The zip has an unsafe path or link ({}); nothing was stored.",
                    raw.chars().take(60).collect::<String>()
                ),
            ));
        }
        if item.is_dir() || path.split('/').any(|c| c == "__MACOSX") {
            continue;
        }
        let Some(name) = base_name(&path) else {
            continue; // dotfiles and the like
        };
        if name.eq_ignore_ascii_case("Thumbs.db") {
            continue;
        }
        let lower = name.to_ascii_lowercase();
        let is_text =
            lower == RESULTS_NAME.to_ascii_lowercase() || lower == LOG_NAME.to_ascii_lowercase();
        let stem = lower.rsplit_once('.').map_or(lower.as_str(), |x| x.0);
        let recipe_file = {
            let mut id = stem.to_string();
            if let Some(first) = id.get_mut(0..1) {
                first.make_ascii_uppercase();
            }
            recipe_id(&booklet.typed_id(&id))
        };
        let mut head = Vec::new();
        Read::by_ref(&mut item)
            .take(1024)
            .read_to_end(&mut head)
            .map_err(|_| bad_zip())?;
        if crate::upload_policy::blocked(&name, &head, &[]) {
            return Err(refuse(
                StatusCode::BAD_REQUEST,
                "blocked_file",
                crate::upload_policy::message(&name.chars().take(60).collect::<String>()),
            ));
        }
        let drawing_file = drawing_file_id(booklet, &name).is_some();
        if !is_text && !recipe_file && !drawing_file {
            left_out.push(name);
            continue;
        }
        let lookup = match lower.get(..4) {
            Some(id) => format!("{}{}", booklet.typed_id(id).to_ascii_lowercase(), &lower[4..]),
            None => lower.clone(),
        };
        if !seen.insert(lookup) {
            return Err(refuse(
                StatusCode::BAD_REQUEST,
                "duplicate_name",
                format!("The zip has {name} twice; send one run at a time."),
            ));
        }
        if seen.len() > MAX_BUILDER_FILES {
            return Err(refuse(
                StatusCode::BAD_REQUEST,
                "bad_zip",
                "The zip holds too many files.",
            ));
        }
        let cap = if is_text { MAX_TEXT_BYTES } else { limit };
        if item.size() > cap || total + item.size() > limit {
            return Err(refuse(
                StatusCode::PAYLOAD_TOO_LARGE,
                "payload_too_large",
                "The zip unpacks to more than the portal accepts (or than your 5 GB storage has room for).",
            ));
        }
        use std::os::unix::fs::OpenOptionsExt;
        let mut out = std::fs::OpenOptions::new()
            .create_new(true)
            .write(true)
            .mode(0o600)
            .open(dest.join(&name))
            .map_err(internal)?;
        // The archive's declared size is not trusted: stop at the real byte limit.
        let mut input = std::io::Cursor::new(head).chain(&mut item).take(cap + 1);
        let n = std::io::copy(&mut input, &mut out).map_err(|_| bad_zip())?;
        if n > cap || total + n > limit {
            return Err(refuse(
                StatusCode::PAYLOAD_TOO_LARGE,
                "payload_too_large",
                "The zip unpacks to more than the portal accepts.",
            ));
        }
        total += n;
    }
    Ok(Unzipped { left_out })
}

/// A batch's drawing rows as (ok, failed, not_scripted), read from the stored rows.
fn drawing_counts(c: &rusqlite::Connection, batch: i64) -> rusqlite::Result<(i64, i64, i64)> {
    let n = |status: &str| -> rusqlite::Result<i64> {
        c.query_row(
            "SELECT COUNT(*) FROM builder_results WHERE batch_id=?1 AND kind='drawing' AND status=?2",
            rusqlite::params![batch, status],
            |r| r.get(0),
        )
    };
    Ok((n("ok")?, n("failed")?, n("not_scripted")?))
}

/// A batch as the launcher sees it, read back from the records so a re-post answers the same.
fn portal_receipt(
    st: &AppState,
    batch: i64,
    already: bool,
    left_out: &[String],
    unlisted_drawings: &[String],
) -> Result<serde_json::Value, Refusal> {
    let c = st.conn().map_err(app_error)?;
    let (flow, builder, app_version, consent, built, failed, not_scripted, skipped_built): (
        String,
        String,
        String,
        String,
        i64,
        i64,
        i64,
        i64,
    ) = c
        .query_row(
            "SELECT flow,builder,app_version,consent,built,failed,not_scripted,skipped_built FROM builder_batches WHERE id=?1",
            [batch],
            |r| {
                Ok((
                    r.get(0)?,
                    r.get(1)?,
                    r.get(2)?,
                    r.get(3)?,
                    r.get(4)?,
                    r.get(5)?,
                    r.get(6)?,
                    r.get(7)?,
                ))
            },
        )
        .map_err(internal)?;
    let mut q = c
        .prepare(
            "SELECT r.recipe,r.upload_id,u.verdict FROM builder_results r LEFT JOIN uploads u ON u.id=r.upload_id WHERE r.batch_id=?1 AND r.upload_id IS NOT NULL ORDER BY r.recipe",
        )
        .map_err(internal)?;
    let uploads: Vec<serde_json::Value> = q
        .query_map([batch], |r| {
            Ok(serde_json::json!({
                "recipe": r.get::<_, String>(0)?,
                "upload": r.get::<_, i64>(1)?,
                "verdict": r.get::<_, Option<String>>(2)?,
            }))
        })
        .map_err(internal)?
        .collect::<Result<_, _>>()
        .map_err(internal)?;
    drop(q);
    let (drawings, drawings_failed, drawings_not_scripted) =
        drawing_counts(&c, batch).map_err(internal)?;
    let app = App::from_key(&flow);
    let unstored: Vec<String> = {
        let mut q = c
            .prepare("SELECT recipe FROM builder_results WHERE batch_id=?1 AND kind='model' AND status='ok' AND upload_id IS NULL ORDER BY recipe")
            .map_err(internal)?;
        let ids = q
            .query_map([batch], |r| r.get(0))
            .map_err(internal)?
            .collect::<Result<_, _>>()
            .map_err(internal)?;
        ids
    };
    // The reasons read the batch's files and the database again: give the connection back first.
    drop(c);
    let not_stored: Vec<serde_json::Value> = unstored
        .iter()
        .map(|id| {
            let why = app.map_or_else(
                || format!("{id}: no upload row of its own."),
                |a| not_stored_why(st, a, id, batch),
            );
            serde_json::json!({"recipe": id, "why": why})
        })
        .collect();
    let program = app.map(|a| a.label());
    Ok(serde_json::json!({
        "not_stored": not_stored,
        "not_stored_note": not_stored_summary(built as usize, not_stored.len()),
        "batch_id": batch,
        "already_recorded": already,
        "flow": flow,
        "program": program,
        "builder": builder,
        "app_version": app_version,
        "consent": consent,
        "counts": {
            "built": built, "failed": failed, "not_scripted": not_scripted,
            "skipped_built": skipped_built,
            "drawings": drawings,
            "drawings_failed": drawings_failed,
            "drawings_not_scripted": drawings_not_scripted,
        },
        "unlisted_drawings": unlisted_drawings,
        "uploads": uploads,
        "left_out": left_out,
    }))
}

/// A portal-route send gets the same Discord receipt as a zip sent in a DM: queue it for Dutchy
/// when this volunteer has a linked Discord account. Returns whether one was queued.
fn queue_discord_receipt(
    st: &AppState,
    v: &Volunteer,
    batch: i64,
    already: bool,
) -> Result<bool, Refusal> {
    let c = st.conn().map_err(app_error)?;
    let discord: Option<String> = c
        .query_row(
            "SELECT discord_user_id FROM volunteers WHERE id=?1",
            [v.id],
            |r| r.get(0),
        )
        .optional()
        .map_err(internal)?
        .flatten();
    let Some(discord) = discord else {
        return Ok(false);
    };
    c.execute(
        "INSERT INTO builder_receipts(batch_id,volunteer_id,discord_user_id,already,created) VALUES(?1,?2,?3,?4,?5)",
        rusqlite::params![batch, v.id, discord, already, db::now()],
    )
    .map_err(internal)?;
    Ok(true)
}

fn add_discord_receipt(body: &mut serde_json::Value, queued: bool) {
    body["discord_receipt"] = serde_json::json!(if queued { "queued" } else { "no_discord" });
    body["discord_receipt_note"] = serde_json::json!(if queued {
        "A receipt for this run is on its way to you on Discord."
    } else {
        "Link Discord to get a receipt there."
    });
}

#[derive(Deserialize)]
struct ReceiptQuery {
    after: Option<i64>,
    limit: Option<i64>,
}

/// GET /api/bot/builder-receipts?after=&limit= (bot token): the Discord receipts queued by
/// portal-route sends, oldest first, in the same shape as the reply to `builder-output` so
/// the bot words them with the same code. `next` is the cursor to ask from next time.
async fn bot_builder_receipts(
    State(st): St,
    query: Result<Query<ReceiptQuery>, axum::extract::rejection::QueryRejection>,
) -> R {
    let Query(q) = query.map_err(|_| bad("Invalid receipt cursor or limit."))?;
    let after = q.after.unwrap_or(0);
    let limit = q.limit.unwrap_or(50);
    if after < 0 || !(1..=100).contains(&limit) {
        return Err(bad("Use after >= 0 and limit 1 to 100."));
    }
    let rows: Vec<(i64, i64, i64, String, bool)> = {
        let c = st.conn()?;
        let mut stmt = c
            .prepare("SELECT id,batch_id,volunteer_id,discord_user_id,already FROM builder_receipts WHERE id>?1 ORDER BY id LIMIT ?2")
            .map_err(|e| e.to_string())?;
        let rows = stmt
            .query_map(rusqlite::params![after, limit], |r| {
                Ok((r.get(0)?, r.get(1)?, r.get(2)?, r.get(3)?, r.get(4)?))
            })
            .map_err(|e| e.to_string())?
            .collect::<Result<Vec<_>, _>>()
            .map_err(|e| e.to_string())?;
        rows
    };
    let mut receipts = Vec::new();
    for (id, batch, volunteer, discord, already) in rows.iter() {
        let c = st.conn()?;
        let row: Option<(String, String, String, String, i64, i64, i64)> = c
            .query_row(
                "SELECT flow,builder,app_version,consent,built,failed,not_scripted FROM builder_batches WHERE id=?1",
                [batch],
                |r| {
                    Ok((
                        r.get(0)?,
                        r.get(1)?,
                        r.get(2)?,
                        r.get(3)?,
                        r.get(4)?,
                        r.get(5)?,
                        r.get(6)?,
                    ))
                },
            )
            .optional()
            .map_err(|e| e.to_string())?;
        let Some((flow, builder, app_version, consent, built, failed, not_scripted)) = row else {
            continue;
        };
        drop(c);
        let app = App::from_key(&flow);
        let (drawings, drawings_failed, drawings_not_scripted) =
            drawing_counts(&*st.conn()?, *batch).map_err(|e| e.to_string())?;
        let ids: Vec<String> = {
            let c = st.conn()?;
            let mut q = c
                .prepare("SELECT recipe FROM builder_results WHERE batch_id=?1 AND kind='model' AND status='ok' AND upload_id IS NULL ORDER BY recipe")
                .map_err(|e| e.to_string())?;
            let ids = q
                .query_map([batch], |r| r.get::<_, String>(0))
                .map_err(|e| e.to_string())?
                .collect::<Result<Vec<_>, _>>()
                .map_err(|e| e.to_string())?;
            ids
        };
        let not_stored: Vec<serde_json::Value> = ids
            .iter()
            .map(|rid| {
                let why = app.map_or_else(
                    || format!("{rid}: no upload row of its own."),
                    |a| not_stored_why(&st, a, rid, *batch),
                );
                serde_json::json!({"recipe": rid, "why": why})
            })
            .collect();
        receipts.push(serde_json::json!({
            "id": id,
            "discord_user_id": discord,
            "already": already,
            "batch": batch,
            "flow": flow,
            "program": app.map(|a| a.label()),
            "builder": builder,
            "app_version": app_version,
            "consent": consent,
            "built": built,
            "failed": failed,
            "not_scripted": not_scripted,
            "drawings": drawings,
            "drawings_failed": drawings_failed,
            "drawings_not_scripted": drawings_not_scripted,
            "previous": previous_batch(&st, *volunteer, &flow, *batch),
            "not_stored": not_stored,
        }));
    }
    let next = rows.last().map_or(after, |r| r.0);
    Ok((
        [(header::CACHE_CONTROL, "no-store")],
        Json(serde_json::json!({"receipts": receipts, "next": next})),
    )
        .into_response())
}

/// POST /v/{token}/builder (the volunteer's own link): one Fixture Builder zip in the multipart
/// field `bundle`, optionally `consent` (private by default, or cc0) and `consent_note`. The zip
/// holds results.json, optionally FixtureBuilder.log, and the run's files named by recipe id. It
/// is recorded exactly like a run sent through the bot (the built recipes become recipe uploads
/// with their STEPs, every results row is kept), as a batch with via='portal'. Always answers
/// JSON: 201 with the receipt for a new batch, 200 with the same receipt when this results.json
/// was already recorded for this volunteer and flow, else an error with `status`, `error` (a
/// stable code), `message` and `fix_url`.
async fn portal_builder(
    State(st): St,
    Path(token): Path<String>,
    mp: Result<Multipart, axum::extract::multipart::MultipartRejection>,
) -> Response {
    match portal_builder_inner(st, &token, mp).await {
        Ok(r) => r,
        Err(r) => refusal_response(r, Some(&token)),
    }
}

async fn portal_builder_inner(
    st: Arc<AppState>,
    token: &str,
    mp: Result<Multipart, axum::extract::multipart::MultipartRejection>,
) -> Result<Response, Refusal> {
    let v = st.volunteer(token).map_err(app_error)?;
    let mut mp = mp.map_err(|e| {
        refuse(
            e.status(),
            "request_rejected",
            "Send multipart form data with the zip in the bundle field.",
        )
    })?;
    let cut_off = || {
        refuse(
            StatusCode::BAD_REQUEST,
            "upload_broke_off",
            "The upload broke off; send it again.",
        )
    };
    let stored = db::bytes_for(&*st.conn().map_err(app_error)?, v.id).map_err(internal)?;
    if stored >= MAX_BYTES_PER_VOLUNTEER {
        return Err(refuse(
            StatusCode::BAD_REQUEST,
            "storage_limit",
            "Your stored files would exceed the 5 GB limit.",
        ));
    }
    let zip_dir = new_staging(&st).map_err(internal)?;
    let zip_path = zip_dir.0.join("bundle.zip");
    let mut have_zip = false;
    let mut fields: HashMap<String, String> = HashMap::new();
    while let Some(mut field) = mp.next_field().await.map_err(|_| cut_off())? {
        let name = field.name().unwrap_or_default().to_string();
        if name == "bundle" {
            let named_zip = field
                .file_name()
                .is_some_and(|n| n.to_ascii_lowercase().ends_with(".zip"));
            if have_zip || !named_zip {
                return Err(refuse(
                    StatusCode::BAD_REQUEST,
                    "bad_zip",
                    "Send one .zip in the bundle field.",
                ));
            }
            use tokio::io::AsyncWriteExt;
            let mut out = tokio::fs::OpenOptions::new()
                .create_new(true)
                .write(true)
                .open(&zip_path)
                .await
                .map_err(internal)?;
            let (mut size, mut head) = (0usize, Vec::new());
            while let Some(chunk) = field.chunk().await.map_err(|_| cut_off())? {
                size += chunk.len();
                if size > MAX_BUILDER_BYTES {
                    return Err(refuse(
                        StatusCode::PAYLOAD_TOO_LARGE,
                        "payload_too_large",
                        "A builder zip can be at most 300 MB.",
                    ));
                }
                if stored + size as i64 > MAX_BYTES_PER_VOLUNTEER {
                    return Err(refuse(
                        StatusCode::BAD_REQUEST,
                        "storage_limit",
                        "Your stored files would exceed the 5 GB limit.",
                    ));
                }
                head.extend_from_slice(&chunk[..chunk.len().min(4 - head.len())]);
                out.write_all(&chunk).await.map_err(internal)?;
            }
            out.flush().await.map_err(internal)?;
            if !crate::pairs::bundles::zip_signature(&head) {
                return Err(refuse(
                    StatusCode::BAD_REQUEST,
                    "bad_zip",
                    "That isn't a ZIP file (PK signature missing).",
                ));
            }
            have_zip = true;
        } else if matches!(name.as_str(), "consent" | "consent_note") {
            let mut bytes = Vec::new();
            while let Some(chunk) = field.chunk().await.map_err(|_| cut_off())? {
                bytes.extend_from_slice(&chunk);
                if bytes.len() > 2048 {
                    break;
                }
            }
            let text = String::from_utf8(bytes)
                .ok()
                .filter(|t| t.chars().count() <= 500 && !t.chars().any(|c| c.is_control()))
                .ok_or_else(|| {
                    refuse(
                        StatusCode::BAD_REQUEST,
                        "request_rejected",
                        "Fields are one short line of plain text.",
                    )
                })?;
            if fields.insert(name, text.trim().to_string()).is_some() {
                return Err(refuse(
                    StatusCode::BAD_REQUEST,
                    "request_rejected",
                    "A field was sent twice.",
                ));
            }
        } else {
            return Err(refuse(
                StatusCode::BAD_REQUEST,
                "request_rejected",
                "Unknown field. Send the zip as bundle, and optionally consent.",
            ));
        }
    }
    if !have_zip {
        return Err(refuse(
            StatusCode::BAD_REQUEST,
            "bad_zip",
            "Send one .zip in the bundle field.",
        ));
    }
    let consent = fields
        .get("consent")
        .map(String::as_str)
        .filter(|s| !s.is_empty())
        .unwrap_or("private")
        .to_string();
    if !matches!(consent.as_str(), "private" | "cc0") {
        return Err(refuse(
            StatusCode::BAD_REQUEST,
            "bad_consent",
            "Choose private or cc0.",
        ));
    }
    let consent_note = (consent == "cc0").then(|| {
        fields
            .get("consent_note")
            .filter(|n| !n.is_empty())
            .cloned()
            .unwrap_or_else(|| {
                format!(
                    "chosen by the volunteer when uploading from the launcher on {}",
                    crate::html::date(db::now())
                )
            })
    });
    // Unpack on a blocking thread; the staging folder is the batch's record if it is recorded.
    let staging = new_staging(&st).map_err(internal)?;
    let budget = (MAX_BYTES_PER_VOLUNTEER - stored).max(0) as u64;
    let (zp, dest) = (zip_path.clone(), staging.0.clone());
    let content = st.content();
    let unzipped = tokio::task::spawn_blocking(move || unzip_run(&content.booklet, &zp, &dest, budget))
        .await
        .map_err(internal)??;
    drop(zip_dir);
    let read = |name: &str| std::fs::read(staging.0.join(name)).ok();
    let results = read(RESULTS_NAME).ok_or_else(|| {
        refuse(
            StatusCode::BAD_REQUEST,
            "bad_results",
            "The zip has no results.json.",
        )
    })?;
    let log = read(LOG_NAME).map(|l| String::from_utf8_lossy(&l).into_owned());
    let run = read_run(&st.content().booklet, &results, log.as_deref(), None, None, None)
        .map_err(|m| refuse(StatusCode::BAD_REQUEST, "bad_results", m))?;
    // The same results.json (and drawing files) already recorded for this volunteer and flow: answer with that batch.
    let key = run_key(&st.content().booklet, &run, &staging.0).map_err(internal)?;
    let same: Option<i64> = st
        .conn()
        .map_err(app_error)?
        .query_row(
            "SELECT id FROM builder_batches WHERE volunteer_id=?1 AND results_sha256=?2 AND flow=?3 ORDER BY id DESC LIMIT 1",
            rusqlite::params![v.id, key, run.app.key()],
            |r| r.get(0),
        )
        .optional()
        .map_err(internal)?;
    if let Some(batch) = same {
        let discord = queue_discord_receipt(&st, &v, batch, true)?;
        let mut body = portal_receipt(&st, batch, true, &unzipped.left_out, &[])?;
        add_discord_receipt(&mut body, discord);
        return Ok(receipt_response(StatusCode::OK, body));
    }
    let booklet = st.content().booklet.version.clone();
    let terms = BatchTerms {
        consent: &consent,
        consent_note: consent_note.as_deref(),
        per_file: HashMap::new(),
        via: "portal",
        origin: Some("launcher upload"),
        booklet: &booklet,
    };
    let mut staging = staging;
    let receipt = record_run(&st, &v, &staging.0, &run, &terms)
        .await
        .map_err(internal)?;
    // record_run kept or removed the folder itself.
    staging.0 = std::path::PathBuf::new();
    let discord = queue_discord_receipt(&st, &v, receipt.batch, !receipt.new)?;
    let mut body = portal_receipt(
        &st,
        receipt.batch,
        !receipt.new,
        &unzipped.left_out,
        &receipt.unlisted_drawings,
    )?;
    add_discord_receipt(&mut body, discord);
    body["kept_private"] = receipt
        .held_private
        .iter()
        .map(|id| serde_json::json!({"recipe": id, "why": crate::privacy::HELD_PRIVATE}))
        .collect();
    Ok(receipt_response(
        if receipt.new {
            StatusCode::CREATED
        } else {
            StatusCode::OK
        },
        body,
    ))
}

fn receipt_response(status: StatusCode, body: serde_json::Value) -> Response {
    (status, [(header::CACHE_CONTROL, "no-store")], Json(body)).into_response()
}
