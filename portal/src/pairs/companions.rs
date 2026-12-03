//! CAM data stays under the pair's private directory and inherits its consent and access gates.
use super::*;

pub(super) const MAX_FILES: usize = 100;

fn kind(ext: &str) -> Option<&'static str> {
    match ext {
        "nc" | "tap" | "txt" | "ngc" | "gcode" => Some("nc"),
        "cps" => Some("post"),
        "ipj" => Some("project"),
        _ => None,
    }
}

pub(super) fn validate_name(name: &str) -> Result<(), Error> {
    if name.is_empty()
        || name.len() > 200
        || name.starts_with('.')
        || name.contains(['/', '\\', ':'])
        || name.chars().any(char::is_control)
        || name.contains(['\u{2028}', '\u{2029}'])
    {
        return Err(bad(
            "Unsafe companion filename; use a plain filename of at most 200 bytes.",
        ));
    }
    if kind(&extension(name)).is_none() {
        return Err(bad(
            "Companions must be .nc, .tap, .txt, .ngc, .gcode, .cps, or .ipj files.",
        ));
    }
    Ok(())
}

pub(super) fn metadata(c: &Connection, id: i64) -> Result<Value, Error> {
    let mut q = c.prepare("SELECT kind,seq,original_name,sha256,size,created FROM pair_files WHERE pair_id=?1 AND kind IS NOT NULL ORDER BY role,seq").map_err(sql)?;
    let rows = q
        .query_map([id], |r| {
            let kind: String = r.get(0)?;
            let seq: i64 = r.get(1)?;
            Ok(json!({"file":format!("{kind}-{}", seq+1),"kind":kind,
            "original_name":r.get::<_,String>(2)?,"sha256":r.get::<_,String>(3)?,
            "size":r.get::<_,i64>(4)?,"created":r.get::<_,i64>(5)?}))
        })
        .map_err(sql)?
        .collect::<Result<Vec<_>, _>>()
        .map_err(sql)?;
    Ok(json!(rows))
}

// Caller holds an immediate transaction and disarms the directory guard only after commit.
pub(super) fn store(
    st: &AppState,
    c: &Connection,
    p: &Value,
    files: &[File],
) -> Result<Option<Temporary>, Error> {
    if files.is_empty() {
        return Ok(None);
    }
    let id = p["id"].as_i64().ok_or_else(missing)?;
    let added: i64 = files.iter().map(|f| f.size).sum();
    let link: Option<i64> = c
        .query_row("SELECT link_id FROM pairs WHERE id=?1", [id], |r| r.get(0))
        .map_err(sql)?;
    let used = if let Some(volunteer) = p["volunteer_id"].as_i64() {
        db::bytes_for(c, volunteer)?
    } else {
        c.query_row(
            "SELECT COALESCE(SUM(bytes_used),0) FROM discord_storage WHERE discord_user_id=?1",
            [p["discord_user_id"].as_str()],
            |r| r.get::<_, i64>(0),
        )
        .map_err(sql)?
    };
    if used.saturating_add(added) > MAX_BYTES_PER_VOLUNTEER {
        return Err(bad("Your stored files would exceed the 5 GB limit."));
    }
    let relative = format!("companions/{:032x}", rand::random::<u128>());
    let guard = Temporary(
        st.data_dir
            .join("pairs")
            .join(id.to_string())
            .join(&relative),
    );
    std::fs::create_dir_all(&guard.0)?;
    for (i, f) in files.iter().enumerate() {
        validate_name(&f.name)?;
        let role = kind(&f.ext).ok_or_else(|| bad("Unsupported companion type."))?;
        let seq: i64 = c
            .query_row(
                "SELECT COALESCE(MAX(seq)+1,0) FROM pair_files WHERE pair_id=?1 AND role=?2",
                params![id, role],
                |r| r.get(0),
            )
            .map_err(sql)?;
        let stored = format!("{relative}/{i}.{}", f.ext);
        std::fs::rename(&f.path, guard.0.join(format!("{i}.{}", f.ext)))?;
        c.execute("INSERT INTO pair_files(pair_id,role,seq,name,ext,sha256,size,kind,original_name,stored_path,created) VALUES(?1,?2,?3,?4,?5,?6,?7,?2,?4,?8,?9)", params![id,role,seq,f.name,f.ext,f.hash,f.size,stored,db::now()]).map_err(sql)?;
    }
    if let Some(link) = link {
        c.execute(
            "UPDATE upload_links SET bytes_used=bytes_used+?1 WHERE id=?2",
            params![added, link],
        )
        .map_err(sql)?;
    }
    c.execute(
        "UPDATE pairs SET updated=?1 WHERE id=?2",
        params![db::now(), id],
    )
    .map_err(sql)?;
    Ok(Some(guard))
}

pub(super) async fn upload(State(st): St, Path(id): Path<i64>, mp: Upload) -> R {
    // Check existence before receiving a potentially large body. Recheck under the transaction.
    row(&*st.conn()?, id)?;
    let parts = read_parts_budget(
        &st,
        mp.map_err(|_| bad("Use multipart/form-data with companion file fields."))?,
        false,
        false,
        crate::web::MAX_CAD_BYTES,
        None,
        true,
    )
    .await?;
    if !parts.files.is_empty()
        || !parts.fields.is_empty()
        || parts.many.is_empty()
        || parts.many.iter().any(|(name, _)| name != "companion")
    {
        return Err(bad(
            "Send one or more files in repeated companion fields, with no other fields.",
        ));
    }
    let files: Vec<_> = parts.many.into_iter().map(|(_, f)| f).collect();
    // Companion files added later are received content too: scanned before commit (one set of limits for all of
    // them), and a hit keeps the pair private for good, even if it was sent as CC0.
    let _permit = st
        .checks
        .acquire()
        .await
        .map_err(|_| bad("Try again later."))?;
    let scan = crate::privacy_scan::scan_files_blocking(
        files.iter().map(|f| f.path.clone()).collect(),
        crate::privacy_scan::Limits::INTAKE,
    )
    .await;
    let mut c = st.conn()?;
    let tx = c
        .transaction_with_behavior(rusqlite::TransactionBehavior::Immediate)
        .map_err(sql)?;
    let p = row(&tx, id)?;
    super::flag_pair(&tx, id, scan)?;
    let mut kept = store(&st, &tx, &p, &files)?;
    let result = metadata(&tx, id)?;
    tx.commit().map_err(sql)?;
    if let Some(guard) = &mut kept {
        guard.0.clear();
    }
    Ok((
        StatusCode::CREATED,
        [(header::CACHE_CONTROL, "no-store")],
        Json(json!({"pair_id":id,"files":result})),
    )
        .into_response())
}

pub(super) fn download_path(
    c: &Connection,
    id: i64,
    file: &str,
) -> Result<(String, String), Error> {
    let (role, n) = file.split_once('-').ok_or_else(missing)?;
    let seq: i64 = n
        .parse::<i64>()
        .ok()
        .and_then(|n| n.checked_sub(1))
        .filter(|n| *n >= 0)
        .ok_or_else(missing)?;
    c.query_row(
        "SELECT stored_path,original_name FROM pair_files WHERE pair_id=?1 AND kind=?2 AND seq=?3",
        params![id, role, seq],
        |r| Ok((r.get(0)?, r.get(1)?)),
    )
    .map_err(|_| missing())
}

pub(super) async fn page(State(st): St, Path((token, id)): Path<(String, i64)>) -> R {
    let v = st.volunteer(&token)?;
    let c = st.conn()?;
    let p = row(&c, id)?;
    if !volunteer_owns(
        &v,
        p["volunteer_id"].as_i64(),
        p["discord_user_id"].as_str(),
    ) {
        return Err(missing());
    }
    let mut body = format!(
        "<h2>Submission {id}</h2><p>{}</p><ul>",
        text(&p, "native_name")
    );
    for (role, seq, name, size) in pair_files(&c, id)? {
        let file = if role == "pdf" {
            role.clone()
        } else {
            format!("{role}-{}", seq + 1)
        };
        body.push_str(&format!(
            "<li><a href=\"/me/files/{id}/{file}\">{}</a> ({role}, {size} bytes)</li>",
            esc(&name)
        ));
    }
    body.push_str("</ul>");
    Ok((
        [(header::CACHE_CONTROL, "no-store")],
        Html(send_page::design_page("Submission", "", &body, "", true)),
    )
        .into_response())
}
