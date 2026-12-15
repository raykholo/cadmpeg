//! Refresh stored measurements with today's sandboxed reader and recipe judging.

use super::*;

/// Pair comparisons need both source files and the worker's CAD sandbox. Recipe rechecks
/// have only cached measurements, so send old Fusion pair failures back through that worker.
pub(super) fn queue_fusion_pair_rechecks(
    c: &Connection,
    only: Option<i64>,
    recipe: Option<&str>,
    dry_run: bool,
) -> Result<Vec<String>, AppError> {
    let mut q = c
        .prepare(
            "SELECT id,status FROM pairs WHERE program='Fusion'
        AND lower(native_ext) IN ('f3d','f3z') AND step_sha256 IS NOT NULL
        AND status IN ('partial','fail','unknown')
        AND (?1 IS NULL OR volunteer_id=?1 OR (volunteer_id IS NULL AND discord_user_id=
            (SELECT NULLIF(discord_user_id,'') FROM volunteers WHERE id=?1)))
        AND (?2 IS NULL OR native_name LIKE ?2 || '%') ORDER BY id",
        )
        .map_err(|e| e.to_string())?;
    let pairs = q
        .query_map(rusqlite::params![only, recipe], |r| {
            Ok((r.get::<_, i64>(0)?, r.get::<_, String>(1)?))
        })
        .map_err(|e| e.to_string())?
        .collect::<Result<Vec<_>, _>>()
        .map_err(|e| e.to_string())?;
    let mut lines = Vec::new();
    for (id, old) in pairs {
        if !dry_run {
            c.execute("UPDATE pairs SET status='new',reason='Checking visibility against your STEP reference.',updated=?2 WHERE id=?1",
                rusqlite::params![id, db::now()]).map_err(|e| e.to_string())?;
        }
        lines.push(format!(
            "Fusion pair #{id}: {old} -> new; queued for visibility recheck{}",
            if dry_run { " (dry-run)" } else { "" }
        ));
    }
    Ok(lines)
}

pub async fn remeasure(
    st: &AppState,
    only: Option<i64>,
    recipe: Option<&str>,
    dry_run: bool,
) -> Result<Vec<String>, AppError> {
    let content = st.content();
    let recipe = recipe.map(|id| content.booklet.typed_id(id));
    let recipe = recipe.as_deref();
    let volunteers = db::volunteers(&*st.conn()?)?;
    let mut lines = Vec::new();
    let mut fresh = HashMap::new();
    let mut changed = 0;
    let mut failed = 0;
    let mut measured = 0;
    for v in volunteers {
        if only.is_some_and(|id| id != v.id) {
            continue;
        }
        let uploads = db::uploads_for(&*st.conn()?, v.id)?;
        for u in uploads {
            let Some(s) = Step::parse(&u.step) else {
                continue;
            };
            if s.is_drawing() || recipe.is_some_and(|p| !s.file_id().starts_with(p)) {
                continue;
            }
            let _permit = st
                .checks
                .acquire()
                .await
                .map_err(|e| format!("check queue: {e}"))?;
            let tools = st.tools.clone();
            let stored = st.data_dir.join(&u.stored_path);
            let ext = ext_of(&u.original_name);
            let work = st.data_dir.join("work").join(format!(
                "remeasure-{}-{:032x}",
                u.id,
                rand::random::<u128>()
            ));
            let sw = s.app.kind == Kind::SolidWorks && !s.is_assembly();
            let decoded = tokio::task::spawn_blocking(move || {
                let result = if sw {
                    check::solidworks::decode(&tools, &stored, &work)
                        .map(|(r, log)| (r.measured().unwrap_or(Measured {
                            volume: 0.0, bbox: [[0.0; 3]; 2], bodies: 0, faces: 0,
                        }), log, Some(r)))
                } else {
                    check::decode(&tools, &stored, &ext, &work).map(|(m, log)| (m, log, None))
                };
                let _ = std::fs::remove_dir_all(&work);
                result
            })
            .await;
            let result = (|| -> Result<Option<String>, AppError> {
                let decoded = decoded.map_err(|e| format!("check task: {e}"))?;
                // Both commands use the same reconciliation, including failed native dumps.
                if sw && !hand_checked(&u.outcome) {
                    let candidate = solidworks_outcome(&content, &s, made_rev(&content, &s, &u),
                        decoded.map(|(_, log, r)| (r.unwrap_or_default(), log)));
                    let old = serde_json::from_str::<Outcome>(&u.outcome).ok();
                    let Some(o) = check::solidworks::refresh(old.as_ref(), candidate,
                        &s.file_id(), content.expect.get(&s.file_id()),
                        made_rev(&content, &s, &u), &content.revisions) else {
                        measured += 1;
                        return Ok(None);
                    };
                    measured += 1;
                    let mut json: serde_json::Value = serde_json::from_str(&u.outcome).map_err(|e| format!("stored outcome: {e}"))?;
                    let next = serde_json::to_value(&o).map_err(|e| e.to_string())?;
                    for key in ["verdict", "summary", "notes", "measured", "solidworks", "internal"] {
                        json[key] = next[key].clone();
                    }
                    let name = next["verdict"].as_str().unwrap_or("unchecked");
                    let line = format!("{} {} (upload {}): {} -> {}", v.handle, u.step, u.id, u.verdict, name);
                    if !dry_run {
                        let c = st.conn()?;
                        let tx = c.unchecked_transaction().map_err(|e| e.to_string())?;
                        db::set_outcome(&tx, u.id, name, &json.to_string())?;
                        db::log_event(&tx, v.id, "remeasure", &line)?;
                        tx.commit().map_err(|e| e.to_string())?;
                    }
                    return Ok(Some(line));
                }
                let (m, log, readings) = decoded.map_err(|e| format!("measurement failed: {e}"))?;
                measured += 1;
                // Keep unknown fields, especially the hand-review attribution and timestamp.
                let mut json: serde_json::Value =
                    serde_json::from_str(&u.outcome).map_err(|e| format!("stored outcome: {e}"))?;
                if !json.is_object() {
                    return Err("stored outcome is not an object".to_string().into());
                }
                let old = json
                    .get("measured")
                    .and_then(|m| serde_json::from_value::<Measured>(m.clone()).ok());
                if old
                    .as_ref()
                    .is_some_and(|old| check::measurements_same(old, &m))
                {
                    return Ok(None);
                }
                let c = st.conn()?;
                let name = if hand_checked(&u.outcome) {
                    u.verdict.clone()
                } else {
                    let made = made_rev(&content, &s, &u);
                    let (verdict, summary, notes) = if s.is_assembly() {
                        (
                            Verdict::Unchecked,
                            "Got it. We check assemblies by hand for now.".into(),
                            vec![],
                        )
                    } else if let Some(r) = &readings {
                        check::solidworks::judge(&s.file_id(), r,
                            content.expect.get(&s.file_id()), made, &content.revisions)
                    } else {
                        judge_upload_with_measurements(&c, &content, &v, &s, &m, made, &fresh)?
                    };
                    json["solidworks"] = serde_json::to_value(&readings).map_err(|e| e.to_string())?;
                    json["verdict"] = serde_json::to_value(verdict).map_err(|e| e.to_string())?;
                    json["summary"] = summary.into();
                    json["notes"] = serde_json::to_value(notes).map_err(|e| e.to_string())?;
                    json["verdict"].as_str().unwrap_or("unchecked").to_string()
                };
                let numbers = |m: &Measured| {
                    format!("{} bodies/{} faces/{} mm3", m.bodies, m.faces, m.volume)
                };
                let line = format!(
                    "{} {} (upload {}): {} -> {}; {} -> {}",
                    v.handle,
                    u.step,
                    u.id,
                    u.verdict,
                    name,
                    old.as_ref()
                        .map(numbers)
                        .unwrap_or_else(|| "unmeasured".into()),
                    numbers(&m)
                );
                let line = format!(
                    "{line}; bbox {:?} -> {:?}",
                    old.as_ref().map(|m| m.bbox),
                    m.bbox
                );
                json["measured"] = serde_json::to_value(&m).map_err(|e| e.to_string())?;
                json["internal"] = format!("{log}\n== remeasure\n{line}").into();
                if !dry_run {
                    let savepoint = c.unchecked_transaction().map_err(|e| e.to_string())?;
                    db::set_outcome(&savepoint, u.id, &name, &json.to_string())?;
                    db::log_event(&savepoint, v.id, "remeasure", &line)?;
                    savepoint.commit().map_err(|e| e.to_string())?;
                }
                // Subsequent twins see the projected measurements in dry-run too.
                fresh.insert(u.id, m);
                Ok(Some(line))
            })();
            match result {
                Ok(Some(line)) => {
                    changed += 1;
                    lines.push(line);
                }
                Ok(None) => {}
                Err(e) => {
                    failed += 1;
                    let line = format!(
                        "{} {} (upload {}): skipped: {}",
                        v.handle,
                        u.step,
                        u.id,
                        e.1.split_whitespace().collect::<Vec<_>>().join(" ")
                    );
                    if !dry_run {
                        if let Err(e) = st.conn().and_then(|c| {
                            db::log_event(&c, v.id, "remeasure", &line).map_err(Into::into)
                        }) {
                            lines.push(format!("could not log upload {} failure: {}", u.id, e.1));
                        }
                    }
                    lines.push(line);
                }
            }
        }
    }
    lines.extend(queue_fusion_pair_rechecks(
        &*st.conn()?,
        only,
        recipe,
        dry_run,
    )?);
    lines.push(format!(
        "remeasure: {changed} changed, {measured} measured, {failed} failed{}",
        if dry_run { " (dry-run)" } else { "" }
    ));
    Ok(lines)
}
