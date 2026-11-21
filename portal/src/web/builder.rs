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
        .route("/api/bot/builder-output", post(bot_builder_output))
        .layer(DefaultBodyLimit::max(MAX_BUILDER_BYTES + 1024 * 1024))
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
    pub seconds: Option<f64>,
    #[serde(default)]
    pub builder: Option<String>,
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
    pub fn count(&self, status: &str) -> usize {
        self.rows.iter().filter(|r| r.status == status).count()
    }

    /// The recipes it built, as lower-case file ids ("p04a").
    pub fn built(&self) -> HashSet<String> {
        self.rows
            .iter()
            .filter(|r| r.status == "ok")
            .map(|r| r.id.to_ascii_lowercase())
            .collect()
    }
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
    let year: u16 = version?
        .trim()
        .trim_start_matches(['r', 'R', 'V', 'v'])
        .parse()
        .ok()?;
    kind.years().contains(&year).then_some(App {
        kind,
        year: Some(year),
    })
}

/// The text after `marker` up to the next space, from the first log line that has it.
fn log_value(log: &str, marker: &str) -> Option<String> {
    log.lines().find_map(|l| {
        let rest = &l[l.find(marker)? + marker.len()..];
        plain(rest.split_whitespace().next()?)
    })
}

/// Reads a run: the results rows must all be recipe rows of one app and version. The flow, the
/// builder version, and the app version come from the arguments when given, else from the rows
/// and the log ("builder=2026.11.21.2", "Fixture Builder 2026.11.21.2", "SolidWorks revision
/// 34.4.0"), else the app's year and build.
pub(crate) fn read_run(
    results: &[u8],
    log: Option<&str>,
    flow: Option<&str>,
    builder: Option<&str>,
    app_version: Option<&str>,
) -> Result<BuilderRun, String> {
    let rows: Vec<ResultRow> = serde_json::from_slice(results)
        .map_err(|_| "results.json isn't a Fixture Builder results list".to_string())?;
    if rows.is_empty() || rows.len() > MAX_RESULT_ROWS {
        return Err("results.json has no rows, or too many".into());
    }
    let mut seen = HashSet::new();
    for r in &rows {
        if !recipe_id(&r.id) || !matches!(r.status.as_str(), "ok" | "failed" | "not_scripted") {
            return Err(format!(
                "results.json row {:?} isn't a builder result (recipe id and ok, failed or not_scripted)",
                r.id.chars().take(20).collect::<String>()
            ));
        }
        if !seen.insert(r.id.clone()) {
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
            .or_else(|| log_value(log, "builder="))
            .or_else(|| log_value(log, "Fixture Builder "))
            .unwrap_or_else(|| "unknown".into()),
    };
    let app_version = match app_version {
        Some(v) => plain(v).ok_or("give the app version as one short plain line")?,
        None => log_value(log, " revision ").unwrap_or_else(|| {
            let build = value_text(&first.build);
            plain(&format!(
                "{}{}",
                year.as_deref().unwrap_or(""),
                build.map(|b| format!(" build {b}")).unwrap_or_default()
            ))
            .unwrap_or_else(|| "unknown".into())
        }),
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
    /// bot or refile.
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
    let mut files = folder_files(staged)?;
    files.remove(&RESULTS_NAME.to_ascii_lowercase());
    files.remove(&LOG_NAME.to_ascii_lowercase());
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
    let mut c = st.conn().map_err(|e| e.1)?;
    // The same run sent again records nothing new: point at the batch it already is.
    if !new {
        let same: Option<i64> = c
            .query_row(
                "SELECT id FROM builder_batches WHERE volunteer_id=?1 AND results_sha256=?2 AND flow=?3 ORDER BY id DESC LIMIT 1",
                rusqlite::params![v.id, run.results_sha256, run.app.key()],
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
        "INSERT INTO builder_batches(volunteer_id,flow,builder,app_version,consent,consent_note,via,origin,results_sha256,dir,built,failed,not_scripted,created) VALUES(?1,?2,?3,?4,?5,?6,?7,?8,?9,'',?10,?11,?12,?13)",
        rusqlite::params![
            v.id,
            run.app.key(),
            run.builder,
            run.app_version,
            terms.consent,
            terms.consent_note,
            terms.via,
            terms.origin,
            run.results_sha256,
            run.count("ok") as i64,
            run.count("failed") as i64,
            run.count("not_scripted") as i64,
            db::now()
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
        tx.execute(
            "INSERT INTO builder_results(batch_id,recipe,status,error,mitigations,seconds,upload_id) VALUES(?1,?2,?3,?4,?5,?6,?7)",
            rusqlite::params![
                batch,
                r.id,
                r.status,
                r.error.chars().take(2000).collect::<String>(),
                mitigations,
                r.seconds,
                upload_of(&r.id)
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
        if consent == "cc0" {
            tx.execute(
                "UPDATE uploads SET consent='cc0', consent_note=?2, consent_at=?3 WHERE id=?1",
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
            "batch {batch} ({}): {}, builder {}, app {}: {recorded} recorded; built {}, failed {}, not scripted {}; {}",
            terms.via,
            run.app.key(),
            run.builder,
            run.app_version,
            run.count("ok"),
            run.count("failed"),
            run.count("not_scripted"),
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
    })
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
        "SELECT id,built,failed,not_scripted,builder,created FROM builder_batches WHERE volunteer_id=?1 AND flow=?2 AND id<?3 ORDER BY id DESC LIMIT 1",
        rusqlite::params![volunteer, flow, batch],
        |r| {
            Ok(serde_json::json!({
                "batch": r.get::<_, i64>(0)?,
                "built": r.get::<_, i64>(1)?,
                "failed": r.get::<_, i64>(2)?,
                "not_scripted": r.get::<_, i64>(3)?,
                "builder": r.get::<_, String>(4)?,
                "created": r.get::<_, i64>(5)?,
            }))
        },
    )
    .optional()
    .ok()
    .flatten()
    .unwrap_or(serde_json::Value::Null)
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
    let previous = previous_batch(st, v.id, run.app.key().as_str(), r.batch);
    serde_json::json!({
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
        "recorded": recorded,
        "already": already,
        "skipped": skipped,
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
                .filter_map(|stem| {
                    let id = format!("{}{}", stem[..stem.len().min(3)].to_ascii_uppercase(), &stem[stem.len().min(3)..]);
                    recipe_id(&id).then_some(id)
                })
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
            "dry run: {} {}, builder {}, app {}: {} built, {} failed, {} not scripted in results.json",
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
            run.count("not_scripted")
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
        consent: "private",
        consent_note: None,
        per_file,
        via: "refile",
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
