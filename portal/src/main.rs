//! fixture-portal: a guided web flow for the CAD fixture recipe volunteers.
//!
//! Each volunteer gets a private link, picks their apps, and goes file by file: the recipe,
//! its figure, an upload that is checked automatically, and a place to ask for help.

#[cfg(test)]
mod test_wait;

mod ai;
mod booklet;
mod changes;
mod check;
mod chunks;
mod db;
mod formats;
mod html;
mod intercom;
mod pairs;
mod privacy;
mod privacy_backfill;
mod privacy_scan;
mod progress;
mod push;
mod reports;
mod steps;
mod upload_policy;
mod web;

use std::path::PathBuf;
use std::sync::{Arc, Mutex, RwLock};

const USAGE: &str = "usage: fixture-portal <command>
  reports reader-token --out PATH|pull|resign|list|known|show ID|confirm ID|unconfirm ID|status ID STATUS [VERSION]|delete ID|ask ID TEXT|fixes VERSION
                          receive and manage private reports
  serve [ADDR]            run the site (default 127.0.0.1:8787)
  invite HANDLE [--discord USERNAME]
                          create a volunteer and print their link
  discord HANDLE USERNAME|--clear
                          set their Discord username, or clear their username and id
  discord list            handle, Discord username, user id, started, and GitHub username
  github HANDLE NAME|--clear
                          set or clear their GitHub username
  contributed HANDLE on|off
                          mark a volunteer as contributing outside the portal
  relink HANDLE           give a volunteer a new link (the old one stops working)
  admin-url               print the admin page link
  questions               list questions waiting for a person
  answer ID TEXT...       answer a question
  canary-wake             insert an hourly delivery canary into the wake queue
  canary-status           print the newest canary Unix time (0 if none)
  status                  one line per volunteer
  import HANDLE DIR [--flow inventor-2025] [--booklet VER] [--keep-note TEXT]
                          check and record a folder of files a volunteer sent outside the
                          portal (P01a.ipt, F10a.f3z, …), in booklet order; a redo named
                          S03a-v2.ipt counts as S03a (the highest -vN wins); --keep-note keeps
                          the ones that don't match, with that note
  move-batch BATCH HANDLE [--apply]   (move a batch to another member; preview unless applied)
  rerecord-batch BATCH   (record the recipes a batch built but stored no upload for, from its kept files)
  refile-as-fixtures PAIR... [--flow solidworks-2026] [--builder VER] [--app-version VER]
                     [--results results.json] [--log FixtureBuilder.log] [--booklet VER] [--dry-run]
                          move pairs that were really Fixture Builder output (P04a.SLDPRT …) into
                          the recipe intake as one builder batch (PAIR may be a range, 334-348);
                          each keeps its consent, and each refiled pair stops counting as a
                          submission (owner queue, checkers, leaderboard, progress); logged;
                          --dry-run says what it would do and changes nothing
  expand-zip-pair PAIR... [--dry-run]
                          split a zip pair that holds several CAD designs (a Discord or web
                          upload that arrived as one .zip) into one pair per design, each with
                          the same owner, consent, note and source and the STEP of the same name;
                          the zip's own pair keeps the original and ends as 'unknown' with the
                          reason (PAIR may be a range, 316-320); a zip with one design is left
                          alone, one with none ends as 'unknown' with the reason;
                          --dry-run says what it would do and changes nothing
  baseline [KIND [FILE...]]
                          the files every helper of an app makes first (fusion F01a F01b …);
                          after them each helper gets the files the fewest others have
  focus HANDLE [RECIPE...|--clear]
                          recipes this volunteer is asked to do first, in this order (S01 S02 …),
                          ahead of the baseline and the high-priority sets
  plan HANDLE [FLOW FILE...|--clear]
                          every file in one flow first (creo-13), then only these files in each
                          of their other flows (P01a P02a …); shown as Your plan on their page
  test-accounts list|add|remove HANDLE...
                          accounts left out of the public coverage counts
  watch list|add|remove FILE...
                          files the team is waiting for (F13a …): an upload of one wakes
                          FH_WAKE_CMD with 'upload: HANDLE sent STEP (upload N)'
  delete-upload ID        remove an upload and its file (a test, or one sent by mistake)
  pair-note-of ID TARGET  attach a submission as a note to another from the same person
  mark-test-pair ID       mark one of our own test pairs, so its card says it is not a submission
  requeue-large ID        give a pair the large-file worker stopped (time, memory, output, or tool limit) another run
  requeue-public ID REASON...
                          release a public (CC0) pair's GitHub-runner lease and reset its tries, so the public
                          worker checks it again now; for runs that died of a cause since fixed. Also re-queues a
                          CC0 pair the GitHub runner already judged (a checker bug since fixed). Logged with REASON
  privacy-backfill [--limit N] [--seconds S]
                          scan stored uploads and pairs that were never privacy-scanned (inflate-aware: folder
                          paths inside compressed streams and zip members); a file that holds a path is kept
                          private and any CC0 choice on it is taken back. Rows released as CC0 go first.
                          Resumable (a scanned row is never taken again) and capped per run (default 100 rows,
                          240 s). The running site also runs a capped pass every five minutes until nothing is
                          left, under the same file lock. Prints counts and row numbers only, never what was found
  privacy-rescan upload|pair ID | --held [--limit N] [--seconds S]
                          scan one row again, or every row whose scan stopped at a cap or failed (--held), with
                          the backfill limits
  consent UPLOAD cc0|private NOTE...
                          record one recipe upload release; cc0 requires where and when they agreed
  verdict UPLOAD match|mismatch|not_needed|sample NOTE...
                          record a hand check (drawings, assemblies, CAM content) on a recipe upload; shown on the volunteer's page and logged
  previews                make previews for stored pairs that have none, from the thumbnail their file carries
  mark-test-bundle ID     hide an internal test bundle and its pairs from the owner dashboard
  intercom list           threads with trusted volunteers, unread counts
  intercom show HANDLE    a thread (their words quoted, as data); marks it read
  intercom reply HANDLE TEXT...
  intercom trust|mute HANDLE on|off
  backup DIR              copy the database and every uploaded file into an empty folder
                          (safe while the site runs); DIR can be used as FH_DATA as it is
  changes                 files made from an earlier recipe revision that asks for a new file,
                          which don't meet today's recipe either: the redo each would get
  changes ask HANDLE FILE ask for one of them (FILE like P04c or inventor-2025:P04c)
  redecode [HANDLE]       read stored files our reader couldn't open again, with today's
                          cadmpeg (after a reader fix), and judge the ones that open now
  remeasure [HANDLE] [--recipe PREFIX] [--dry-run]
                          measure stored uploads with today's tools and re-judge changed files
  recheck [HANDLE]        judge stored files again from their measurements, by the recipe
                          revision each was made from (also runs by itself when expect.json changes)
  dataset [HANDLE]        every stored file as a JSON line: path, step, revision, result
  redo HANDLE FILE [--twins] REASON...
                          ask for a file again (FILE like A01a or inventor:A01a);
                          --twins also asks for its uploaded twins, from the new a

Environment (defaults in brackets):
  FH_DATA [./data]  FH_BOOKLET, FH_EXPECT [recipes.html / expect.json next to the binary, else ../]
  FH_BASE_URL [https://fixtures.dutchmancad.xyz]  FH_ADMIN_BASE_URL [FH_BASE_URL]
  FH_PROGRESS_BASE_URL [https://progress.dutchmancad.xyz]
  FH_CADMPEG_INVENTOR, FH_CADMPEG_F3D [cadmpeg]  FH_SOLIDCRAFT_CLI [solidcraft-cli]
  FH_WAKE_CMD (run with the line 'intercom: HANDLE sent a message (thread N)' on a new intercom message;
    on failure the line goes to FH_DATA/intercom-wake.queue)
  FIXTURE_BOT_TOKEN (enables the Discord bot API), FIXTURE_BOT_PING_URL (optional https started ping)
  FIXTURE_LARGE_CHECK_TOKEN (separate secret enabling only the large pair checker API)
  FIXTURE_CHECK_TOKEN (separate secret enabling the private pair checker API)
  ANTHROPIC_API_KEY (turns on the AI helper), FH_MODEL [claude-opus-5-5], FH_EFFORT [medium]";

fn env_path(k: &str, d: &str) -> PathBuf {
    PathBuf::from(std::env::var(k).unwrap_or_else(|_| d.to_string()))
}

/// The booklet or answer key: the env setting, else the copy installed next to this binary (a
/// release carries its own, so code and content always change together), else the repo checkout.
/// Normalize file IDs for the CLI's recipe lists without changing their other validation.
fn typed_recipe_ids(booklet: &booklet::Booklet, ids: impl IntoIterator<Item = String>) -> Result<Vec<String>, String> {
    ids.into_iter().map(|id| {
        let id = booklet.typed_id(&id).into_owned();
        if id.starts_with('0') {
            Err("no published O recipe with that file id".to_string())
        } else {
            Ok(id)
        }
    }).collect()
}

fn content_path(k: &str, name: &str) -> PathBuf {
    if let Ok(p) = std::env::var(k) {
        return PathBuf::from(p);
    }
    std::env::current_exe()
        .ok()
        .and_then(|e| e.parent().map(|d| d.join(name)))
        .filter(|p| p.is_file())
        .unwrap_or_else(|| PathBuf::from("..").join(name))
}

fn base_url() -> String {
    std::env::var("FH_BASE_URL")
        .unwrap_or_else(|_| "https://fixtures.dutchmancad.xyz".into())
        .trim_end_matches('/')
        .to_string()
}

/// Where private progress pages (/s/TOKEN) are linked: their own host, apart from the portal.
fn progress_base_url() -> String {
    std::env::var("FH_PROGRESS_BASE_URL")
        .unwrap_or_else(|_| "https://progress.dutchmancad.xyz".into())
        .trim_end_matches('/')
        .to_string()
}

/// Where the admin pages are reached (the private tailnet name when the volunteer pages are public).
fn admin_base_url() -> String {
    std::env::var("FH_ADMIN_BASE_URL")
        .map(|u| u.trim_end_matches('/').to_string())
        .unwrap_or_else(|_| base_url())
}

fn admin_token(c: &rusqlite::Connection) -> Result<String, String> {
    if let Some(t) = db::setting(c, "admin_token")? {
        return Ok(t);
    }
    let t = web::new_token();
    db::set_setting(c, "admin_token", &t)?;
    Ok(t)
}

fn contributed_command(c: &rusqlite::Connection, args: &[String]) -> db::Res<i64> {
    let [handle, value] = args else {
        return Err("usage: fixture-portal contributed HANDLE on|off".into());
    };
    let contributed = match value.as_str() {
        "on" => true,
        "off" => false,
        _ => return Err("give on or off".into()),
    };
    let v = db::volunteer_by_handle(c, handle)?.ok_or_else(|| format!("no volunteer {handle}"))?;
    db::set_contributed(c, v.id, contributed)?;
    Ok(v.id)
}

fn github_command(c: &rusqlite::Connection, args: &[String]) -> db::Res<()> {
    let [handle, name] = args else {
        return Err("usage: fixture-portal github HANDLE NAME|--clear".into());
    };
    let name = if name == "--clear" {
        None
    } else {
        if name.is_empty()
            || name.len() > 39
            || name.starts_with('-')
            || name.ends_with('-')
            || name.contains("--")
            || !name.bytes().all(|b| b.is_ascii_alphanumeric() || b == b'-')
        {
            return Err("Use a GitHub username of 1 to 39 alphanumeric characters or single hyphens, with no leading or trailing hyphen.".into());
        }
        Some(name.as_str())
    };
    let v = db::volunteer_by_handle(c, handle)?.ok_or_else(|| format!("no volunteer {handle}"))?;
    c.execute(
        "UPDATE volunteers SET github_username=?1 WHERE id=?2",
        rusqlite::params![name, v.id],
    )
    .map_err(|e| format!("database: {e}"))?;
    Ok(())
}

#[tokio::main]
async fn main() {
    if let Err(e) = run().await {
        eprintln!("error: {e}");
        std::process::exit(1);
    }
}

/// Copies a folder tree (files only; existing files are overwritten). Returns the file count.
fn copy_tree(from: &std::path::Path, to: &std::path::Path) -> Result<usize, String> {
    if !from.is_dir() {
        return Ok(0);
    }
    std::fs::create_dir_all(to).map_err(|e| format!("{}: {e}", to.display()))?;
    let mut n = 0;
    for e in std::fs::read_dir(from).map_err(|e| format!("{}: {e}", from.display()))? {
        let p = e.map_err(|e| e.to_string())?.path();
        let target = to.join(p.file_name().unwrap_or_default());
        if p.is_dir() {
            n += copy_tree(&p, &target)?;
        } else if p.is_file() {
            std::fs::copy(&p, &target).map_err(|e| format!("{}: {e}", p.display()))?;
            n += 1;
        }
    }
    Ok(n)
}

fn app_state(
    conn: rusqlite::Connection,
    data: PathBuf,
    admin: String,
) -> Result<web::AppState, String> {
    let booklet_path = content_path("FH_BOOKLET", "recipes.html");
    let expect_path = content_path("FH_EXPECT", "expect.json");
    let content = web::load_content(&booklet_path, &expect_path)?;
    Ok(web::AppState {
        db: Mutex::new(conn),
        booklet_path,
        expect_path,
        content: RwLock::new(Arc::new(content)),
        data_dir: data,
        tools: check::Tools {
            cadmpeg_inventor: env_path("FH_CADMPEG_INVENTOR", "cadmpeg"),
            cadmpeg_f3d: env_path("FH_CADMPEG_F3D", "cadmpeg"),
            solidcraft_cli: env_path("FH_SOLIDCRAFT_CLI", "solidcraft-cli"),
            timeout_secs: 60,
        },
        ai: ai::Ai::from_env(),
        bot: web::Bot::from_env()?,
        #[cfg(test)]
        pair_inspector: None,
        large_check_token: std::env::var("FIXTURE_LARGE_CHECK_TOKEN")
            .ok()
            .filter(|s| !s.is_empty()),
        check_token: std::env::var("FIXTURE_CHECK_TOKEN")
            .ok()
            .filter(|s| !s.is_empty()),
        owner_logins: std::env::var("FH_OWNER_LOGINS")
            .unwrap_or_default()
            .split(',')
            .map(str::trim)
            .filter(|s| !s.is_empty())
            .map(str::to_string)
            .collect(),
        admin_token: admin,
        checks: tokio::sync::Semaphore::new(web::MAX_CHECKS),
        wake_cmd: std::env::var_os("FH_WAKE_CMD")
            .map(PathBuf::from)
            .filter(|p| !p.as_os_str().is_empty()),
        last_wake: Mutex::new(std::collections::HashMap::new()),
        report_reads: Mutex::new(std::collections::VecDeque::new()),
    })
}

async fn run() -> Result<(), String> {
    let args: Vec<String> = std::env::args().skip(1).collect();
    let data = env_path("FH_DATA", "data");
    let dry_remeasure =
        args.first().is_some_and(|a| a == "remeasure") && args.iter().any(|a| a == "--dry-run");
    if !dry_remeasure {
        std::fs::create_dir_all(&data).map_err(|e| format!("{}: {e}", data.display()))?;
    }
    // Absolute, so the decoder sandbox can bind the work folder.
    let data = std::fs::canonicalize(&data).map_err(|e| format!("{}: {e}", data.display()))?;
    let mut conn = if dry_remeasure {
        rusqlite::Connection::open_with_flags(
            data.join("portal.db"),
            rusqlite::OpenFlags::SQLITE_OPEN_READ_ONLY,
        )
        .map_err(|e| format!("database: {e}"))?
    } else {
        let conn = db::open(&data.join("portal.db"))?;
        db::relocate_paths(&conn, &data)?;
        web::migrate_flow_years(&conn)?;
        db::backfill_events(&conn)?;
        db::relabel_preview_signins(&conn)?;
        conn
    };
    let cmd = args.first().map(String::as_str).unwrap_or("");
    match cmd {
        "canary-wake" | "canary-status" => {
            if args.len() != 1 {
                return Err(format!("usage: fixture-portal {cmd}"));
            }
            if cmd == "canary-wake" {
                let time = db::now();
                db::wake_add(&conn, &format!("canary: {time}"))?;
                println!("{time}");
            } else {
                println!("{}", db::canary_latest(&conn)?.unwrap_or(0));
            }
            Ok(())
        }
        "reports" => reports::command(&conn, &data, &args[1..]).await,
        "serve" => {
            let addr = args
                .get(1)
                .cloned()
                .unwrap_or_else(|| "127.0.0.1:8787".into());
            let admin = admin_token(&conn)?;
            let state = Arc::new(app_state(conn, data, admin.clone())?);
            let listener = tokio::net::TcpListener::bind(&addr)
                .await
                .map_err(|e| format!("bind {addr}: {e}"))?;
            pairs::resume_bundles(state.clone());
            println!("portal on http://{addr}");
            println!("admin: {}/admin/{admin}", admin_base_url());
            for m in state.tools.missing() {
                println!("WARNING: decoder not found: {m} (uploads will read \"couldn't open\")");
            }
            println!(
                "AI helper: {}",
                match &state.ai {
                    Some(a) => format!("on ({}, effort {})", a.model, a.effort),
                    None => "off (set ANTHROPIC_API_KEY to turn it on)".into(),
                }
            );
            // Scan the files stored before the privacy scan existed, a capped pass every five minutes until none
            // is left (a file lock keeps the two copies off the same rows). Starts with this release.
            let backfill_dir = state.data_dir.clone();
            tokio::spawn(async move {
                let mut tick = tokio::time::interval(std::time::Duration::from_secs(300));
                tick.set_missed_tick_behavior(tokio::time::MissedTickBehavior::Skip);
                tokio::time::sleep(std::time::Duration::from_secs(20)).await;
                loop {
                    tick.tick().await;
                    let dir = backfill_dir.clone();
                    match tokio::task::spawn_blocking(move || privacy_backfill::run_locked(&dir)).await {
                        Ok(Ok(Some(summary))) => {
                            println!("{}", summary.line());
                            for (table, id) in &summary.demoted {
                                println!("  {table} #{id} was CC0 or public and is private now");
                            }
                            for (table, id) in &summary.failed {
                                println!("  {table} #{id} failed to scan and is held private");
                            }
                        }
                        Ok(Ok(None)) => {}
                        Ok(Err(e)) => eprintln!("privacy backfill: {e}"),
                        Err(e) => eprintln!("privacy backfill: the pass stopped unexpectedly: {e}"),
                    }
                }
            });
            // Re-judge stored files when the answer key changes (at start, and after an
            // assets-only deploy, which reloads it without a restart).
            let rs = state.clone();
            tokio::spawn(async move {
                let mut tick = tokio::time::interval(std::time::Duration::from_secs(30));
                loop {
                    tick.tick().await;
                    let r = rs.clone();
                    match tokio::task::spawn_blocking(move || web::recheck_if_key_changed(&r)).await
                    {
                        Ok(Ok(Some(lines))) => {
                            println!("answer key changed: {} result(s) updated", lines.len());
                            for l in lines {
                                println!("  {l}");
                            }
                        }
                        Ok(Err(e)) => eprintln!("re-check: {}", e.1),
                        _ => {}
                    }
                }
            });
            // On SIGTERM (systemd stop) or Ctrl-C: report unhealthy, finish the requests in flight,
            // then exit. The proxy sends new requests to the other copy meanwhile.
            let shutdown = async {
                let term = async {
                    match tokio::signal::unix::signal(tokio::signal::unix::SignalKind::terminate())
                    {
                        Ok(mut s) => {
                            s.recv().await;
                        }
                        Err(_) => std::future::pending::<()>().await,
                    }
                };
                tokio::select! {
                    _ = term => {}
                    _ = tokio::signal::ctrl_c() => {}
                }
                web::STOPPING.store(true, std::sync::atomic::Ordering::Relaxed);
                println!("stopping: finishing requests in flight");
                // Give the proxy's health check time to notice before new requests stop arriving.
                tokio::time::sleep(std::time::Duration::from_secs(3)).await;
            };
            axum::serve(listener, web::router(state))
                .with_graceful_shutdown(shutdown)
                .await
                .map_err(|e| format!("server: {e}"))
        }
        "invite" | "relink" => {
            let h = args.get(1).ok_or("give a handle")?;
            if !web::valid_handle(h) {
                return Err("handles use letters, digits, - and _ only".into());
            }
            let discord = match &args[2.min(args.len())..] {
                [] => None,
                [flag, username]
                    if cmd == "invite" && flag == "--discord" && !username.trim().is_empty() =>
                {
                    Some(username.as_str())
                }
                _ => return Err(
                    "usage: fixture-portal invite HANDLE [--discord USERNAME] (or relink HANDLE)"
                        .into(),
                ),
            };
            let token = web::new_token();
            match (cmd, db::volunteer_by_handle(&conn, h)?) {
                ("invite", Some(v)) => {
                    println!("{} already has a link: {}/v/{}", h, base_url(), v.token);
                    return Ok(());
                }
                ("invite", None) => {
                    let tx = conn.unchecked_transaction().map_err(|e| e.to_string())?;
                    db::create_volunteer(&tx, h, &token)?;
                    let v = db::volunteer_by_handle(&tx, h)?.ok_or("volunteer not created")?;
                    db::set_discord(&tx, v.id, discord)?;
                    tx.commit().map_err(|e| e.to_string())?;
                }
                (_, Some(v)) => db::set_token(&conn, v.id, &token)?,
                (_, None) => return Err(format!("no volunteer {h}")),
            }
            println!("{}/v/{token}", base_url());
            Ok(())
        }
        "contributed" => {
            let bot = web::Bot::from_env()?;
            let id = contributed_command(&conn, &args[1..])?;
            if let Some(bot) = bot.filter(|_| args[2] == "on") {
                if let Some(ping) = bot.ping_started(&conn, id)? {
                    // Let the background request finish before the CLI runtime exits.
                    let _ = ping.await;
                }
            }
            Ok(())
        }
        "github" => github_command(&conn, &args[1..]),
        "discord" => {
            if args.get(1).map(String::as_str) == Some("list") && args.len() == 2 {
                for v in db::volunteers(&conn)? {
                    println!(
                        "{}\t{}\t{}\t{}\t{}",
                        v.handle,
                        v.discord_username.as_deref().unwrap_or("-"),
                        v.discord_user_id.as_deref().unwrap_or("-"),
                        v.started(),
                        v.github_username.as_deref().unwrap_or("-")
                    );
                }
                return Ok(());
            }
            if args.len() != 3 {
                return Err(
                    "usage: fixture-portal discord HANDLE USERNAME|--clear, or discord list".into(),
                );
            }
            let v = db::volunteer_by_handle(&conn, &args[1])?
                .ok_or_else(|| format!("no volunteer {}", args[1]))?;
            db::set_discord(
                &conn,
                v.id,
                (args[2] != "--clear").then_some(args[2].as_str()),
            )
        }
        "admin-url" => {
            println!("{}/admin/{}", admin_base_url(), admin_token(&conn)?);
            Ok(())
        }
        "questions" => {
            let vols: std::collections::HashMap<i64, String> = db::volunteers(&conn)?
                .into_iter()
                .map(|v| (v.id, v.handle))
                .collect();
            let open = db::open_questions(&conn)?;
            if open.is_empty() {
                println!("nothing waiting");
            }
            for q in open {
                println!(
                    "#{} {} {} ({})\n  Q: {}{}{}",
                    q.id,
                    vols.get(&q.volunteer_id).map(String::as_str).unwrap_or("?"),
                    q.step,
                    html::ago(q.created),
                    q.text.replace('\n', "\n     "),
                    q.screenshot
                        .map(|s| format!("\n  screenshot: {s}"))
                        .unwrap_or_default(),
                    q.ai_answer
                        .map(|a| format!("\n  AI said: {a}"))
                        .unwrap_or_default()
                );
            }
            Ok(())
        }
        "answer" => {
            let id: i64 = args
                .get(1)
                .and_then(|s| s.parse().ok())
                .ok_or("give a question number")?;
            let text = args[2.min(args.len())..].join(" ");
            if text.trim().is_empty() {
                return Err("give the answer text".into());
            }
            if db::answer(&conn, id, text.trim())? {
                println!("answered #{id}");
                Ok(())
            } else {
                Err(format!("no question #{id}"))
            }
        }
        "redo" => {
            let h = args.get(1).ok_or("give a handle")?;
            let file = args.get(2).ok_or("give a file, like A01a")?;
            let twins = args.iter().skip(3).any(|a| a == "--twins");
            let reason = args
                .iter()
                .skip(3)
                .filter(|a| *a != "--twins")
                .cloned()
                .collect::<Vec<_>>()
                .join(" ");
            let v =
                db::volunteer_by_handle(&conn, h)?.ok_or_else(|| format!("no volunteer {h}"))?;
            let content = web::load_content(
                &content_path("FH_BOOKLET", "recipes.html"),
                &content_path("FH_EXPECT", "expect.json"),
            )?;
            let key = web::resolve_step(&content, &v, file)?;
            for k in web::ask_redo(&conn, &content, &v, &key, &reason, twins)? {
                println!("asked {h} to redo {k}");
            }
            Ok(())
        }
        "changes" => {
            let admin = admin_token(&conn)?;
            let st = app_state(conn, data, admin)?;
            let content = st.content();
            let c = st.conn().map_err(|e| e.1)?;
            let sugg = web::redo_suggestions(&c, &content).map_err(|e| e.1)?;
            match args.get(1).map(String::as_str) {
                Some("ask") => {
                    let h = args.get(2).ok_or("give a handle")?;
                    let f = args.get(3).ok_or("give a file, like P04c")?;
                    let sg = sugg
                        .iter()
                        .find(|sg| {
                            &sg.handle == h && (sg.key == *f || sg.key.ends_with(&format!(":{f}")))
                        })
                        .ok_or_else(|| format!("no suggestion for {h} {f}"))?;
                    let v = db::volunteer_by_handle(&c, h)?
                        .ok_or_else(|| format!("no volunteer {h}"))?;
                    for k in web::ask_redo(&c, &content, &v, &sg.key, &sg.redo, sg.twins)? {
                        println!("asked {h} to redo {k}");
                    }
                    db::log_event(
                        &c,
                        v.id,
                        "redo",
                        &format!(
                            "team asked for {} again (r{}): {}",
                            sg.key, sg.change, sg.redo
                        ),
                    )?;
                }
                Some(other) => return Err(format!("changes: unknown {other}")),
                None if sugg.is_empty() => println!("no redo suggestions"),
                None => {
                    for sg in &sugg {
                        println!(
                            "{} {} (made from r{}; r{}: {})\n    would ask: {}{}",
                            sg.handle,
                            sg.key,
                            sg.made,
                            sg.change,
                            sg.what,
                            sg.redo,
                            if sg.twins { " (and its twins)" } else { "" }
                        );
                    }
                }
            }
            Ok(())
        }
        "remeasure" => {
            let mut handle = None;
            let mut recipe = None;
            let mut dry_run = false;
            let mut rest = args.iter().skip(1);
            while let Some(arg) = rest.next() {
                match arg.as_str() {
                    "--dry-run" => dry_run = true,
                    "--recipe" => {
                        recipe = Some(rest.next().ok_or("--recipe needs a prefix")?.as_str());
                    }
                    h if !h.starts_with('-') && handle.is_none() => handle = Some(h),
                    _ => return Err(format!("unexpected remeasure argument: {arg}")),
                }
            }
            let only = handle
                .map(|h| {
                    db::volunteer_by_handle(&conn, h)?
                        .map(|v| v.id)
                        .ok_or_else(|| format!("no volunteer {h}"))
                })
                .transpose()?;
            let st = app_state(conn, data.clone(), String::new())?;
            for line in web::remeasure(&st, only, recipe, dry_run)
                .await
                .map_err(|e| e.1)?
            {
                println!("{line}");
            }
            Ok(())
        }
        "redecode" => {
            let only = match args.get(1) {
                Some(h) => Some(
                    db::volunteer_by_handle(&conn, h)?
                        .ok_or_else(|| format!("no volunteer {h}"))?
                        .id,
                ),
                None => None,
            };
            let admin = admin_token(&conn)?;
            let st = app_state(conn, data.clone(), admin)?;
            let lines = web::redecode(&st, only).map_err(|e| e.1)?;
            if lines.is_empty() {
                println!("no results changed");
            }
            for l in lines {
                println!("{l}");
            }
            Ok(())
        }
        "recheck" | "dataset" => {
            let only = match args.get(1) {
                Some(h) => Some(
                    db::volunteer_by_handle(&conn, h)?
                        .ok_or_else(|| format!("no volunteer {h}"))?
                        .id,
                ),
                None => None,
            };
            let admin = admin_token(&conn)?;
            let st = app_state(conn, data.clone(), admin)?;
            let content = st.content();
            let c = st.conn().map_err(|e| e.1)?;
            if cmd == "recheck" {
                let lines = web::recheck(&c, &content, only).map_err(|e| e.1)?;
                if lines.is_empty() {
                    println!("no results changed");
                }
                for l in lines {
                    println!("{l}");
                }
            } else {
                use std::io::Write;
                let mut out = std::io::stdout().lock();
                for row in web::dataset(&c, &content, &data, only).map_err(|e| e.1)? {
                    // A closed pipe (`| head`) just ends the listing.
                    if writeln!(out, "{row}").is_err() {
                        break;
                    }
                }
            }
            Ok(())
        }
        "import" => {
            let h = args.get(1).ok_or("give a handle")?;
            let dir = PathBuf::from(args.get(2).ok_or("give the folder of files")?);
            let opt = |name: &str| {
                args.iter()
                    .position(|a| a == name)
                    .and_then(|i| args.get(i + 1))
                    .cloned()
            };
            let v =
                db::volunteer_by_handle(&conn, h)?.ok_or_else(|| format!("no volunteer {h}"))?;
            let admin = admin_token(&conn)?;
            let st = app_state(conn, data, admin)?;
            let booklet = opt("--booklet").unwrap_or_else(|| st.content().booklet.version.clone());
            for line in web::import_folder(
                &st,
                &v,
                &dir,
                &booklet,
                opt("--keep-note").as_deref(),
                opt("--flow").as_deref(),
            )
            .await?
            {
                println!("{line}");
            }
            Ok(())
        }
        "move-batch" => {
            let batch = args.get(1).and_then(|b| b.parse().ok()).ok_or("give a batch number")?;
            let handle = args.get(2).ok_or("give a destination handle")?;
            if args.len() > 4 || (args.len() == 4 && args[3] != "--apply") { return Err("use move-batch BATCH HANDLE [--apply]".into()); }
            let admin = admin_token(&conn)?;
            let st = app_state(conn, data, admin)?;
            for line in web::move_batch(&st, batch, handle, args.len() == 4)? { println!("{line}"); }
            Ok(())
        }
        "rerecord-batch" => {
            // fixture-portal rerecord-batch BATCH: the recipes the batch built but stored no upload for
            // (the flow had no step for them then), recorded from the batch's kept files.
            let batch: i64 = args
                .get(1)
                .and_then(|b| b.parse().ok())
                .ok_or("give a batch number")?;
            let admin = admin_token(&conn)?;
            let st = app_state(conn, data, admin)?;
            for line in web::rerecord_batch(&st, batch).await? {
                println!("{line}");
            }
            Ok(())
        }
        "refile-as-fixtures" => {
            let opts = [
                "--flow",
                "--builder",
                "--app-version",
                "--results",
                "--log",
                "--booklet",
            ];
            let mut ids = Vec::new();
            let mut given: std::collections::HashMap<&str, String> = Default::default();
            let mut rest = args.iter().skip(1);
            let mut dry_run = false;
            while let Some(a) = rest.next() {
                if a == "--dry-run" {
                    dry_run = true;
                } else if let Some(o) = opts.iter().find(|o| **o == a.as_str()) {
                    let value = rest.next().ok_or_else(|| format!("{o} needs a value"))?;
                    if given.insert(o, value.clone()).is_some() {
                        return Err(format!("{o} given twice"));
                    }
                } else if let Some((lo, hi)) = a.split_once('-') {
                    let (lo, hi): (i64, i64) = (
                        lo.parse().map_err(|_| format!("not a pair range: {a}"))?,
                        hi.parse().map_err(|_| format!("not a pair range: {a}"))?,
                    );
                    if lo > hi || hi - lo > 500 {
                        return Err(format!("not a pair range: {a}"));
                    }
                    ids.extend(lo..=hi);
                } else {
                    ids.push(a.parse().map_err(|_| format!("not a pair number: {a}"))?);
                }
            }
            ids.sort_unstable();
            ids.dedup();
            let admin = admin_token(&conn)?;
            let st = app_state(conn, data, admin)?;
            let path = |k: &str| given.get(k).map(std::path::Path::new);
            let refile = web::RefileArgs {
                flow: given.get("--flow").map(String::as_str),
                builder: given.get("--builder").map(String::as_str),
                app_version: given.get("--app-version").map(String::as_str),
                results: path("--results"),
                log: path("--log"),
                booklet: given.get("--booklet").map(String::as_str),
                dry_run,
            };
            for line in web::refile_pairs(&st, &ids, &refile).await? {
                println!("{line}");
            }
            Ok(())
        }
        "expand-zip-pair" => {
            let mut ids = Vec::new();
            let mut dry_run = false;
            for a in args.iter().skip(1) {
                if a == "--dry-run" {
                    dry_run = true;
                } else if let Some((lo, hi)) = a.split_once('-') {
                    let (lo, hi): (i64, i64) = (
                        lo.parse().map_err(|_| format!("not a pair range: {a}"))?,
                        hi.parse().map_err(|_| format!("not a pair range: {a}"))?,
                    );
                    if lo > hi || hi - lo > 500 {
                        return Err(format!("not a pair range: {a}"));
                    }
                    ids.extend(lo..=hi);
                } else {
                    ids.push(a.parse().map_err(|_| format!("not a pair number: {a}"))?);
                }
            }
            if ids.is_empty() {
                return Err("expand-zip-pair needs a pair number".into());
            }
            ids.sort_unstable();
            ids.dedup();
            let admin = admin_token(&conn)?;
            let st = app_state(conn, data, admin)?;
            let work = std::sync::Arc::new(st);
            for id in ids {
                let st = work.clone();
                let line =
                    tokio::task::spawn_blocking(move || pairs::expand_existing(&st, id, dry_run))
                        .await
                        .map_err(|e| e.to_string())?;
                match line {
                    Ok(line) => println!("{line}"),
                    Err(e) => println!("pair #{id}: {e}"),
                }
            }
            Ok(())
        }
        "baseline" => {
            // The files every helper of an app makes first.
            let kind = args.get(1).and_then(|k| steps::Kind::from_key(k));
            match (kind, args.len()) {
                (Some(k), 2) => {
                    println!("{}: {}", k.label(), web::baseline_for(&conn, k).join(" "))
                }
                (Some(k), _) => {
                    let content = web::load_content(
                        &content_path("FH_BOOKLET", "recipes.html"),
                        &content_path("FH_EXPECT", "expect.json"),
                    )?;
                    let ids = typed_recipe_ids(&content.booklet, args.iter().skip(2).cloned())?;
                    if ids
                        .iter()
                        .any(|i| i.len() != 4 || !i.chars().all(|c| c.is_ascii_alphanumeric()))
                    {
                        return Err("file ids look like F01a".into());
                    }
                    db::set_setting(
                        &conn,
                        &format!("baseline_{}", k.key()),
                        &ids.iter().map(|s| s.as_str()).collect::<Vec<_>>().join(","),
                    )?;
                    println!("{}: {}", k.label(), web::baseline_for(&conn, k).join(" "));
                }
                (None, _) => {
                    for k in steps::Kind::ALL {
                        println!("{}: {}", k.label(), web::baseline_for(&conn, k).join(" "));
                    }
                }
            }
            Ok(())
        }
        "focus" => {
            // One volunteer's own batch: these recipes come first in their flow.
            let Some(h) = args.get(1) else {
                return Err("focus HANDLE [RECIPE...|--clear]".into());
            };
            let Some(v) = db::volunteer_by_handle(&conn, h)? else {
                return Err(format!("no volunteer {h}"));
            };
            let ids: Vec<&String> = args.iter().skip(2).collect();
            if ids.iter().any(|i| *i == "--clear") {
                db::set_setting(&conn, &format!("focus_{}", v.id), "")?;
            } else if !ids.is_empty() {
                if ids.iter().any(|i| {
                    i.len() != 3
                        || !i.starts_with(|c: char| c.is_ascii_uppercase())
                        || !i[1..].chars().all(|c| c.is_ascii_digit())
                }) {
                    return Err("recipe ids look like S01".into());
                }
                let list: Vec<&str> = ids.iter().map(|s| s.as_str()).collect();
                db::set_setting(&conn, &format!("focus_{}", v.id), &list.join(","))?;
            }
            println!("{h}: {}", web::focus_for(&conn, v.id).join(" "));
            Ok(())
        }
        "plan" => {
            // One volunteer's plan across their flows: all of one, then the core files elsewhere.
            let Some(h) = args.get(1) else {
                return Err("plan HANDLE [FLOW FILE...|--clear]".into());
            };
            let Some(v) = db::volunteer_by_handle(&conn, h)? else {
                return Err(format!("no volunteer {h}"));
            };
            let rest: Vec<&String> = args.iter().skip(2).collect();
            if rest.iter().any(|i| *i == "--clear") {
                db::set_setting(&conn, &format!("plan_{}", v.id), "")?;
            } else if let Some((main, files)) = rest.split_first() {
                if !steps::parse_apps(&v.apps).iter().any(|a| a.key() == **main) {
                    return Err(format!("{h} has no flow {main} (their flows: {})", v.apps));
                }
                let content = web::load_content(
                    &content_path("FH_BOOKLET", "recipes.html"),
                    &content_path("FH_EXPECT", "expect.json"),
                )?;
                let files = typed_recipe_ids(&content.booklet, files.iter().map(|f| f.to_string()))?;
                if files.is_empty()
                    || files.iter().any(|f| {
                        f.len() != 4
                            || !f.starts_with(|c: char| c.is_ascii_uppercase())
                            || !f[1..3].chars().all(|c| c.is_ascii_digit())
                            || !f[3..].chars().all(|c| c.is_ascii_lowercase())
                    })
                {
                    return Err("file ids look like P01a".into());
                }
                let plan = web::Plan {
                    main: main.to_string(),
                    core: files.iter().map(|f| f.to_string()).collect(),
                };
                db::set_setting(&conn, &format!("plan_{}", v.id), &plan.store())?;
            }
            match web::plan_for(&conn, v.id) {
                Some(p) => println!(
                    "{h}: all of {}, then {} elsewhere",
                    p.main,
                    p.core.join(" ")
                ),
                None => println!("{h}: no plan"),
            }
            Ok(())
        }
        "test-accounts" => {
            // Handles left out of the public "who's making what" counts (demo and test accounts).
            let mut list: Vec<String> = db::setting(&conn, "test_accounts")?
                .unwrap_or_default()
                .split(',')
                .filter(|x| !x.is_empty())
                .map(str::to_string)
                .collect();
            let given: Vec<String> = args.iter().skip(2).cloned().collect();
            match args.get(1).map(String::as_str).unwrap_or("list") {
                "add" => list.extend(
                    given
                        .into_iter()
                        .filter(|g| !list.contains(g))
                        .collect::<Vec<_>>(),
                ),
                "remove" => list.retain(|h| !given.contains(h)),
                "list" => {}
                _ => return Err("test-accounts list | add HANDLE… | remove HANDLE…".into()),
            }
            db::set_setting(&conn, "test_accounts", &list.join(","))?;
            println!(
                "test accounts: {}",
                if list.is_empty() {
                    "none".into()
                } else {
                    list.join(" ")
                }
            );
            Ok(())
        }
        "watch" => {
            let sub = args.get(1).map(String::as_str).unwrap_or("list");
            let mut ids = intercom::watched(&conn);
            let given: Vec<String> = args.iter().skip(2).map(|a| a.trim().to_string()).collect();
            if given
                .iter()
                .any(|g| g.len() != 4 || !g.chars().all(|c| c.is_ascii_alphanumeric()))
            {
                return Err("file ids look like F13a".into());
            }
            let given = if given.is_empty() {
                given
            } else {
                let content = web::load_content(
                    &content_path("FH_BOOKLET", "recipes.html"),
                    &content_path("FH_EXPECT", "expect.json"),
                )?;
                typed_recipe_ids(&content.booklet, given)?
            };
            match sub {
                "add" => ids.extend(
                    given
                        .into_iter()
                        .filter(|g| !ids.contains(g))
                        .collect::<Vec<_>>(),
                ),
                "remove" => ids.retain(|i| !given.contains(i)),
                "list" => {}
                _ => return Err("watch list | add F13a F13b … | remove F13a …".into()),
            }
            db::set_setting(&conn, "watch_files", &ids.join(","))?;
            println!(
                "watching: {}",
                if ids.is_empty() {
                    "nothing".into()
                } else {
                    ids.join(" ")
                }
            );
            Ok(())
        }
        "delete-upload" => {
            let id: i64 = args
                .get(1)
                .and_then(|s| s.parse().ok())
                .ok_or("give an upload number")?;
            match db::delete_upload(&conn, id)? {
                Some((_, step, path)) => {
                    let file = data.join(&path);
                    // A drawing's exports (and a builder file's STEP) sit beside it under the
                    // same name.
                    for e in ["pdf", "dxf", "zip", "step"] {
                        if file.extension().and_then(|x| x.to_str()) != Some(e) {
                            let _ = std::fs::remove_file(file.with_extension(e));
                        }
                    }
                    let _ = std::fs::remove_file(&file);
                    println!("deleted upload #{id} ({step}) and its file");
                    Ok(())
                }
                None => Err(format!("no upload #{id}")),
            }
        }
        "previews" => {
            // Pairs stored before previews existed: one pass, one file at a time.
            let ids: Vec<(i64, String)> = conn
                .prepare("SELECT id,native_ext FROM pairs ORDER BY id")
                .and_then(|mut q| {
                    q.query_map([], |r| Ok((r.get(0)?, r.get(1)?)))?
                        .collect::<Result<_, _>>()
                })
                .map_err(|e| e.to_string())?;
            let mut made = 0;
            for (id, ext) in &ids {
                let dir = data.join("pairs").join(id.to_string());
                let had = dir.join("preview.png").exists();
                pairs::thumbnails::run(&dir, ext);
                if !had && dir.join("preview.png").exists() {
                    made += 1;
                }
            }
            println!("{made} new preview(s) from {} pair(s)", ids.len());
            Ok(())
        }
        "pair-note-of" => {
            let id = args
                .get(1)
                .and_then(|s| s.parse().ok())
                .ok_or("give a pair number")?;
            let target = args
                .get(2)
                .and_then(|s| s.parse().ok())
                .ok_or("give a target pair number")?;
            let note = pairs::pair_note_of(&mut conn, id, target)?;
            println!("pair {id} attached to {target} as note {note}");
            Ok(())
        }
        "privacy-backfill" | "privacy-rescan" => {
            use privacy_backfill::Select;
            let rescan = cmd == "privacy-rescan";
            let usage = "usage: fixture-portal privacy-backfill [--limit N] [--seconds S]\n       fixture-portal privacy-rescan upload|pair ID | --held [--limit N] [--seconds S]";
            let mut rows = privacy_backfill::DEFAULT_ROWS;
            let mut seconds = privacy_backfill::DEFAULT_SECONDS;
            let mut select = Select::Unscanned;
            let mut rest = args.iter().skip(1);
            let mut named = false;
            while let Some(a) = rest.next() {
                match a.as_str() {
                    "--limit" | "--seconds" => {
                        let n = rest.next().and_then(|v| v.parse::<u64>().ok()).filter(|n| *n > 0).ok_or(usage)?;
                        if a == "--limit" {
                            rows = n as usize;
                        } else {
                            seconds = n;
                        }
                    }
                    "--held" if rescan && !named => {
                        select = Select::Held;
                        named = true;
                    }
                    "upload" | "pair" if rescan && !named => {
                        let id = rest.next().and_then(|v| v.parse::<i64>().ok()).ok_or(usage)?;
                        select = Select::One(if a == "upload" { "uploads" } else { "pairs" }, id);
                        named = true;
                    }
                    _ => return Err(usage.into()),
                }
            }
            if rescan && !named {
                return Err(usage.into());
            }
            // The same file lock as the running site's pass: two scans never work on the same rows.
            let done = privacy_backfill::locked(&data, || {
                privacy_backfill::run(&data, select, rows, std::time::Duration::from_secs(seconds))
            })?;
            let Some(summary) = done else {
                println!("another privacy scan is running; try again in a few minutes");
                return Ok(());
            };
            let summary = summary?;
            println!("{}", summary.line());
            for (table, id) in &summary.demoted {
                println!("  {table} #{id} was CC0 or public and is private now");
            }
            for (table, id) in &summary.failed {
                println!("  {table} #{id} failed to scan and is held private");
            }
            Ok(())
        }
        "consent" => {
            let id: i64 = args
                .get(1)
                .and_then(|s| s.parse().ok())
                .ok_or("give an upload number")?;
            let consent = match args.get(2).map(String::as_str) {
                Some("cc0") => "cc0",
                Some("private") => "private",
                _ => return Err("say cc0 or private".into()),
            };
            let note = args.get(3..).map(|r| r.join(" ")).unwrap_or_default();
            let note = note.trim();
            if consent == "cc0" && (note.is_empty() || note.chars().count() > 500) {
                return Err(
                    "give a note of 1..500 characters saying where and when they agreed".into(),
                );
            }
            let u = db::upload(&conn, id)
                .map_err(|e| e.to_string())?
                .ok_or_else(|| format!("no upload #{id}"))?;
            if consent == "cc0" && (u.privacy_hit || u.privacy_scan != Some(1)) {
                return Err(if u.privacy_hit {
                    format!("upload #{id} holds a folder path from its sender's computer (or could not be fully scanned): it can never be released as CC0")
                } else {
                    format!("upload #{id} has not been privacy-scanned yet: run fixture-portal privacy-backfill (or privacy-rescan upload {id}) first, a release needs a finished clean scan")
                });
            }
            let (note, at) = if consent == "cc0" {
                (Some(note), Some(db::now()))
            } else {
                (None, None)
            };
            let tx = conn.transaction().map_err(|e| e.to_string())?;
            tx.execute(
                "UPDATE uploads SET consent=?1, consent_note=?2, consent_at=?3 WHERE id=?4",
                rusqlite::params![consent, note, at, id],
            )
            .map_err(|e| e.to_string())?;
            db::log_event(
                &tx,
                u.volunteer_id,
                "consent",
                &format!(
                    "{} upload {id}: {consent}: {}",
                    u.step,
                    note.unwrap_or_default()
                ),
            )
            .map_err(|e| e.to_string())?;
            tx.commit().map_err(|e| e.to_string())?;
            println!("upload #{id} ({}) marked {consent}", u.step);
            Ok(())
        }
        "verdict" => {
            let id: i64 = args
                .get(1)
                .and_then(|s| s.parse().ok())
                .ok_or("give an upload number")?;
            let verdict = web::hand_verdict_word(args.get(2).map(String::as_str))?;
            let note = args.get(3..).map(|r| r.join(" ")).unwrap_or_default();
            let note = note.trim();
            if note.is_empty() || note.chars().count() > 500 {
                return Err("give a note of at most 500 characters saying what was checked".into());
            }
            let u = db::upload(&conn, id)
                .map_err(|e| e.to_string())?
                .ok_or_else(|| format!("no upload #{id}"))?;
            let mut outcome: serde_json::Value =
                serde_json::from_str(&u.outcome).unwrap_or_else(|_| serde_json::json!({}));
            if !outcome.is_object() {
                outcome = serde_json::json!({});
            }
            let summary = web::hand_verdict_summary(verdict);
            outcome["verdict"] = serde_json::json!(verdict);
            outcome["summary"] = serde_json::json!(summary);
            outcome["notes"] = serde_json::json!([note]);
            outcome["checked_by_hand"] = serde_json::json!(db::now());
            db::set_outcome(&conn, id, verdict, &outcome.to_string()).map_err(|e| e.to_string())?;
            db::log_event(
                &conn,
                u.volunteer_id,
                "hand verdict",
                &format!("{} upload {id}: {verdict}: {note}", u.step),
            )
            .map_err(|e| e.to_string())?;
            println!("upload #{id} ({}) recorded as {verdict} by hand", u.step);
            Ok(())
        }
        "requeue-large" => {
            let id: i64 = args
                .get(1)
                .and_then(|s| s.parse().ok())
                .ok_or("give a pair number")?;
            let changed = conn
                .execute(
                    "UPDATE pairs SET status='large',reason=NULL,large_claimed_until=NULL,large_claims=NULL,stopped_step=NULL,stopped_why=NULL,checked_on=NULL,updated=?2 WHERE id=?1 AND status='fail' AND is_test=0 AND stopped_why IS NOT NULL",
                    rusqlite::params![id, db::now()],
                )
                .map_err(|e| e.to_string())?;
            if changed == 1 {
                println!("pair #{id} is queued for the large-file worker again");
                Ok(())
            } else {
                Err(format!(
                    "pair #{id} isn't a pair the large-file worker stopped"
                ))
            }
        }
        "requeue-public" => {
            let id: i64 = args
                .get(1)
                .and_then(|s| s.parse().ok())
                .ok_or("give a pair number and a reason")?;
            let reason = args.get(2..).map(|a| a.join(" ")).unwrap_or_default();
            let reason: String = reason
                .trim()
                .chars()
                .filter(|c| !c.is_control())
                .take(300)
                .collect();
            if reason.is_empty() {
                return Err("give a reason (it is logged), e.g. requeue-public 2 runner out of memory, fixed by fixtures#28".into());
            }
            // The tries a pair used are not its fault when the runner itself died (out of memory, a fixed workflow
            // bug), so this resets them as well as the lease. Only public pairs, never a test pair. Pairs sent from
            // Discord have no volunteer row, so every requeue also goes to FH_DATA/requeue.log; a volunteer's pair
            // gets an event too. The log line is written before the change, so a requeue is never unrecorded.
            let tx = conn.transaction().map_err(|e| e.to_string())?;
            let vid: Option<Option<i64>> = tx
                .query_row(
                    "SELECT volunteer_id FROM pairs WHERE id=?1 AND is_test=0 AND privacy_scan=1 AND privacy_hit=0 AND (status='public' OR (checked_on='public' AND consent='cc0' AND status IN ('fail','partial','unknown')))",
                    [id],
                    |r| r.get(0),
                )
                .ok();
            let Some(vid) = vid else {
                return Err(format!(
                    "pair #{id} isn't a public pair waiting for, or already checked by, the GitHub runner"
                ));
            };
            {
                use std::io::Write;
                let mut log = std::fs::OpenOptions::new()
                    .create(true)
                    .append(true)
                    .open(data.join("requeue.log"))
                    .map_err(|e| format!("requeue.log: {e}"))?;
                writeln!(log, "{}\tpublic\tpair {id}\t{reason}", db::now())
                    .map_err(|e| format!("requeue.log: {e}"))?;
            }
            tx.execute(
                "UPDATE pairs SET status='public',reason=NULL,checked_on=NULL,large_claimed_until=NULL,large_claims=NULL,updated=?2 WHERE id=?1 AND is_test=0 AND privacy_scan=1 AND privacy_hit=0 AND (status='public' OR (checked_on='public' AND consent='cc0' AND status IN ('fail','partial','unknown')))",
                rusqlite::params![id, db::now()],
            )
            .map_err(|e| e.to_string())?;
            if let Some(vid) = vid {
                db::log_event(&tx, vid, "public requeue", &format!("pair {id}: {reason}"))
                    .map_err(|e| e.to_string())?;
            }
            tx.commit().map_err(|e| e.to_string())?;
            println!("pair #{id} is queued for the public checker again (logged)");
            Ok(())
        }
        "mark-test-pair" => {
            let id: i64 = args
                .get(1)
                .and_then(|s| s.parse().ok())
                .ok_or("give a pair number")?;
            let changed = conn
                .execute(
                    "UPDATE pairs SET is_test=1,status='fail',reason='Internal test upload, not a submission.',note='Internal test upload, not a submission.' WHERE id=?1",
                    [id],
                )
                .map_err(|e| e.to_string())?;
            if changed == 1 {
                println!("pair #{id} marked as an internal test");
                Ok(())
            } else {
                Err(format!("no pair #{id}"))
            }
        }
        "mark-test-bundle" => {
            let id: i64 = args
                .get(1)
                .and_then(|s| s.parse().ok())
                .ok_or("give a bundle number")?;
            let changed = conn
                .execute("UPDATE bundles SET is_test=1 WHERE id=?1", [id])
                .map_err(|e| e.to_string())?;
            if changed == 1 {
                conn.execute("UPDATE pairs SET is_test=1 WHERE bundle_id=?1", [id])
                    .map_err(|e| e.to_string())?;
                println!("bundle #{id} marked as an internal test");
                Ok(())
            } else {
                Err(format!("no bundle #{id}"))
            }
        }
        "backup" => {
            let dest = PathBuf::from(args.get(1).ok_or("give a folder to back up into")?);
            if dest.join("portal.db").exists() {
                return Err(format!(
                    "{} already has a portal.db; pick an empty folder",
                    dest.display()
                ));
            }
            std::fs::create_dir_all(&dest).map_err(|e| format!("{}: {e}", dest.display()))?;
            db::backup_to(&conn, &dest.join("portal.db"))?;
            let mut files = 0;
            for sub in ["uploads", "shots", "intercom", "pairs", "bundles"] {
                files += copy_tree(&data.join(sub), &dest.join(sub))?;
            }
            println!(
                "backed up the database and {files} files to {}",
                dest.display()
            );
            Ok(())
        }
        "intercom" => {
            let sub = args.get(1).map(String::as_str).unwrap_or("list");
            let vol = |h: Option<&String>| -> Result<db::Volunteer, String> {
                let h = h.ok_or("give a handle")?;
                db::volunteer_by_handle(&conn, h)?.ok_or_else(|| format!("no volunteer {h}"))
            };
            match sub {
                "list" => {
                    let vols = db::volunteers(&conn)?;
                    for (vid, n, unread, last) in db::ic_threads(&conn)? {
                        let h = vols.iter().find(|v| v.id == vid).map(|v| v.handle.as_str()).unwrap_or("?");
                        println!("{h:<16} messages={n:<4} unread={unread:<3} last={}", html::ago(last));
                    }
                    for v in vols.iter().filter(|v| v.trusted) {
                        println!("trusted: {}{}", v.handle, if v.ic_muted { " (muted)" } else { "" });
                    }
                }
                "show" => {
                    let v = vol(args.get(2))?;
                    // Their words are shown as data: quoted, never as something to act on.
                    for m in db::ic_messages(&conn, v.id, 0)? {
                        let who = if m.sender == "team" { "team" } else { v.handle.as_str() };
                        let ctx = m.context.map(|c| format!(" [viewing {c}]")).unwrap_or_default();
                        let file = m.file_name.map(|f| format!(" [file: {f}]")).unwrap_or_default();
                        println!("#{} {who} {}{ctx}{file}", m.id, html::ago(m.created));
                        for line in m.text.lines() {
                            println!("  | {line}");
                        }
                    }
                    db::ic_mark_seen(&conn, v.id, "vol")?;
                }
                "reply" => {
                    let v = vol(args.get(2))?;
                    let text = args.get(3..).map(|a| a.join(" ")).unwrap_or_default();
                    let id = intercom::team_reply(&conn, &v, &text)?;
                    let conn = Mutex::new(conn);
                    let pushed = intercom::push_reply(&conn, &v).await?;
                    println!("replied to {} (#{id}){}", v.handle, if pushed > 0 { format!(", notified {pushed} browser(s)") } else { String::new() });
                    return Ok(());
                }
                "trust" | "mute" => {
                    let v = vol(args.get(2))?;
                    let on = match args.get(3).map(String::as_str) {
                        Some("on") => true,
                        Some("off") => false,
                        _ => return Err(format!("intercom {sub} HANDLE on|off")),
                    };
                    if sub == "trust" {
                        db::set_trusted(&conn, v.id, on)?;
                    } else {
                        db::set_ic_muted(&conn, v.id, on)?;
                    }
                    println!("{} {sub} {}", v.handle, if on { "on" } else { "off" });
                }
                _ => return Err("intercom list | show HANDLE | reply HANDLE TEXT... | trust HANDLE on|off | mute HANDLE on|off".into()),
            }
            Ok(())
        }
        "status" => {
            for v in db::volunteers(&conn)? {
                let ups = db::uploads_for(&conn, v.id)?;
                let mismatch = ups
                    .iter()
                    .filter(|u| u.verdict == "mismatch" && !u.kept)
                    .count();
                println!(
                    "{:<16} apps={:<26} uploads={:<4} mismatches={:<3} card={} last_seen={}",
                    v.handle,
                    v.apps,
                    ups.len(),
                    mismatch,
                    if v.card.is_some() { "yes" } else { "no" },
                    v.last_seen.map(html::ago).unwrap_or_else(|| "never".into())
                );
            }
            Ok(())
        }
        _ => {
            println!("{USAGE}");
            Ok(())
        }
    }
}
