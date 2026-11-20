//! CAM batch intake shares both the bundle safeguards and the step upload checks.
use super::*;
use crate::pairs::bundles;
use crate::steps::CamName;
use axum::http::HeaderMap;
use serde_json::{json, Value};

pub(super) fn routes() -> Router<Arc<AppState>> {
    Router::new()
        .route("/v/{token}/bulk", post(upload))
        .route_layer(axum::middleware::from_fn(bundles::pace_upload))
        .layer(DefaultBodyLimit::max(bundles::MAX_BUNDLE_BYTES + 16384))
        .route("/v/{token}/bulk/{id}", get(receipt))
}

pub(super) async fn recipes() -> Response {
    (
        [(header::CONTENT_TYPE, "application/json")],
        include_str!("../../../cam-recipes.json"),
    )
        .into_response()
}
pub(super) async fn guide() -> Response {
    (
        [(header::CONTENT_TYPE, "text/plain; charset=utf-8")],
        include_str!("../../agents.txt"),
    )
        .into_response()
}
fn bundle_error(e: crate::pairs::Error) -> AppError {
    AppError(e.0, e.1)
}
fn wants_json(headers: &HeaderMap) -> bool {
    headers
        .get(header::ACCEPT)
        .and_then(|v| v.to_str().ok())
        .is_some_and(|v| {
            v.split(',')
                .any(|s| s.trim().split(';').next() == Some("application/json"))
        })
}
fn render(headers: &HeaderMap, value: Value) -> Response {
    let response = if wants_json(headers) {
        Json(value).into_response()
    } else {
        let mut body = format!("<h1>Batch {}</h1><p>{}</p><table><tr><th>File</th><th>Step</th><th>Stored</th><th>Verdict</th><th>Summary</th><th>Reason</th></tr>", value["batch"], esc(value["summary"].as_str().unwrap_or("")));
        for row in value["files"].as_array().into_iter().flatten() {
            body.push_str("<tr>");
            for field in ["name", "step", "stored", "verdict", "summary", "reason"] {
                let text = row[field].as_str().map(str::to_string).unwrap_or_else(|| {
                    if row[field].is_null() {
                        String::new()
                    } else {
                        row[field].to_string()
                    }
                });
                body.push_str(&format!("<td>{}</td>", esc(&text)));
            }
            body.push_str("</tr>");
        }
        body.push_str("</table>");
        Html(page("Batch receipt", "", &body)).into_response()
    };
    let mut response = response;
    response.headers_mut().insert(
        header::CACHE_CONTROL,
        header::HeaderValue::from_static("no-store"),
    );
    response
}

async fn receipt(State(st): St, Path((token, id)): Path<(String, i64)>, headers: HeaderMap) -> R {
    let v = st.volunteer(&token)?;
    let summary: String = st
        .conn()?
        .query_row(
            "SELECT summary FROM bundles WHERE id=?1 AND volunteer_id=?2 AND status='done' AND json_extract(summary,'$.kind')='cam'",
            rusqlite::params![id, v.id],
            |r| r.get(0),
        )
        .map_err(|_| not_found())?;
    let value = serde_json::from_str(&summary).map_err(|e| format!("receipt: {e}"))?;
    Ok(render(&headers, value))
}

async fn upload(State(st): St, Path(token): Path<String>, headers: HeaderMap, mp: Multipart) -> R {
    let v = st.volunteer(&token)?;
    let content = st.content();
    let own = steps::steps_for(&content.booklet, &steps::parse_apps(&v.apps));
    if !own.iter().any(Step::is_cam) {
        return Err(bad("Choose Fusion on your card first."));
    }
    let id = bundles::receive(&st, mp, Some(v.id), bundles::MAX_BUNDLE_BYTES)
        .await
        .map_err(bundle_error)?;
    // The generic bundle worker must never pair a CAM batch as unrelated submissions.
    st.conn()?
        .execute(
            "UPDATE bundles SET status='done',summary=?1 WHERE id=?2",
            rusqlite::params![json!({"kind":"cam","batch":id,"processing":true,"summary":"Processing this batch.","files":[]}).to_string(),id],
        )
        .map_err(|e| e.to_string())?;
    let dir = st.data_dir.join("bundles").join(id.to_string());
    let zip = dir.join("bundle.zip");
    let files = dir.join("files");
    let budget = (MAX_BYTES_PER_VOLUNTEER - db::bytes_for(&*st.conn()?, v.id)?).max(0) as u64;
    let unpack_to = files.clone();
    let entries =
        tokio::task::spawn_blocking(move || bundles::unpack_receipts(&zip, &unpack_to, budget))
            .await
            .map_err(|e| format!("unpack: {e}"))?
            .map_err(bundle_error);
    let entries = match entries {
        Ok(entries) => entries,
        Err(error) => {
            let value = json!({"kind":"cam","batch":id,"files":[],"summary":error.1,"error":"Archive rejected before storing any member."});
            finish(&st, &v, id, 0, &value)?;
            let _ = std::fs::remove_dir_all(files);
            let mut response = render(&headers, value);
            *response.status_mut() = StatusCode::BAD_REQUEST;
            return Ok(response);
        }
    };
    let parsed: Vec<_> = entries
        .iter()
        .map(|e| steps::cam_name(&e.original))
        .collect();
    let mut counts = HashMap::new();
    for e in &entries {
        *counts
            .entry(e.original.to_ascii_lowercase())
            .or_insert(0usize) += 1;
    }
    let mut rows: Vec<Value> = entries.iter().map(|e| json!({"name":e.original,"step":null,"stored":false,"verdict":null,"summary":"Not stored."})).collect();
    // First designs in recipe order, then their exports; the ZIP's directory order is irrelevant.
    let mut order: Vec<usize> = (0..entries.len()).collect();
    let matched = |name: &Option<CamName>| -> Option<&Step> {
        let id = match name.as_ref()? {
            CamName::Design(id) | CamName::Program { id, .. } => id.as_str(),
            CamName::Library => "M02a",
            CamName::Post(_) => return None,
        };
        own.iter().find(|s| s.is_cam() && s.file_id() == id)
    };
    order.sort_by_key(|&i| {
        (
            if matches!(parsed[i], Some(CamName::Post(_))) {
                0
            } else if matches!(parsed[i], Some(CamName::Design(_))) {
                1
            } else {
                2
            },
            matched(&parsed[i])
                .and_then(|s| own.iter().position(|o| o.key() == s.key()))
                .unwrap_or(usize::MAX),
            i,
        )
    });
    for i in order {
        let e = &entries[i];
        let s = matched(&parsed[i]);
        rows[i]["step"] = s.map(|s| json!(s.key())).unwrap_or(Value::Null);
        let reason = if let Some(reason) = &e.reason {
            Some(reason.clone())
        } else if e.blocked {
            Some("blocked: program or script".into())
        } else if counts[&e.original.to_ascii_lowercase()] > 1 {
            Some("Duplicate file name in ZIP.".into())
        } else if parsed[i].is_none()
            || (s.is_none() && !matches!(parsed[i], Some(CamName::Post(_))))
        {
            Some("Unknown name in your Fusion steps.".into())
        } else if e.file.size == 0 {
            Some("Pick a file to upload.".into())
        } else if e.file.size > MAX_CAD_BYTES as i64 {
            Some("That file is too large (50 MiB per file).".into())
        } else {
            None
        };
        if let Some(reason) = reason {
            rows[i]["reason"] = json!(reason);
            continue;
        }
        if let Some(CamName::Post(post)) = &parsed[i] {
            if db::bytes_for(&*st.conn()?, v.id)? + e.file.size > MAX_BYTES_PER_VOLUNTEER {
                rows[i]["reason"] = json!("Storage limit exceeded.");
                continue;
            }
            // Posts are shared batch files. Every program with this slug links here in its receipt.
            st.conn()?
                .execute(
                    "UPDATE bundles SET extracted_size=extracted_size+?1 WHERE id=?2",
                    rusqlite::params![e.file.size, id],
                )
                .map_err(|e| e.to_string())?;
            rows[i]["stored"] = json!(true);
            rows[i]["verdict"] = json!("unchecked");
            rows[i]["summary"] = json!("Post processor stored for this batch.");
            rows[i]["post"] = json!(post);
            continue;
        }
        let Some(s) = s else {
            rows[i]["reason"] = json!("Unknown name in your Fusion steps.");
            continue;
        };
        let mut extras = HashMap::new();
        if matches!(parsed[i], Some(CamName::Design(_))) && s.file_id() == "M02a" {
            if let Some((_, library)) = entries.iter().enumerate().find(|(j, e)| {
                !e.blocked
                    && e.file.size <= MAX_CAD_BYTES as i64
                    && counts[&e.original.to_ascii_lowercase()] == 1
                    && parsed[*j] == Some(CamName::Library)
            }) {
                extras.insert(
                    "tools".into(),
                    (
                        library.original.clone(),
                        std::fs::read(&library.file.path).map_err(|e| e.to_string())?,
                    ),
                );
            }
        }
        if let Some(CamName::Program { post, .. }) = &parsed[i] {
            let post_name = format!("posts/{post}.cps");
            let post_entry = entries.iter().enumerate().find(|(j, e)| {
                !e.blocked
                    && e.reason.is_none()
                    && e.file.size <= MAX_CAD_BYTES as i64
                    && e.original == post_name
                    && counts[&e.original.to_ascii_lowercase()] == 1
                    && matches!(&parsed[*j], Some(CamName::Post(p)) if p == post)
            });
            if let Some((j, _)) = post_entry.filter(|(j, _)| rows[*j]["stored"] == true) {
                rows[i]["post_processor"] = json!({"name":post_name,"file":j,"batch":id});
            } else {
                rows[i]["reason"] = json!(format!("Missing safe post processor {post_name}."));
                continue;
            }
        }
        let bytes = std::fs::read(&e.file.path).map_err(|e| e.to_string())?;
        let companion_size: i64 = extras.values().map(|(_, bytes)| bytes.len() as i64).sum();
        let parts = Parts {
            file: Some((e.original.clone(), bytes)),
            extras,
            fields: HashMap::new(),
        };
        match save_step_file(&st, &v, &s.key(), parts, false).await {
            Ok(upload) => {
                // Upload rows account for the primary file; companions are extra disk bytes.
                if companion_size != 0 {
                    st.conn()?
                        .execute(
                            "UPDATE bundles SET extracted_size=extracted_size+?1 WHERE id=?2",
                            rusqlite::params![companion_size, id],
                        )
                        .map_err(|e| e.to_string())?;
                }
                let u = db::upload(&*st.conn()?, upload)?.ok_or_else(not_found)?;
                let outcome: Outcome =
                    serde_json::from_str(&u.outcome).map_err(|e| e.to_string())?;
                rows[i]["stored"] = json!(true);
                rows[i]["verdict"] = json!(u.verdict);
                rows[i]["summary"] = json!(outcome.summary);
                rows[i]["upload"] = json!(upload);
            }
            Err(error) => {
                rows[i]["reason"] = json!(error.1);
            }
        }
    }
    // Only shared posts remain here; step files and companions have their ordinary storage.
    for (i, e) in entries.iter().enumerate() {
        if !matches!(parsed[i], Some(CamName::Post(_))) || rows[i]["stored"] != true {
            let _ = std::fs::remove_file(&e.file.path);
        }
    }
    let stored = rows.iter().filter(|r| r["stored"] == true).count();
    let value = json!({"kind":"cam","batch":id,"files":rows,"summary":format!("Stored {stored} of {} files.",entries.len())});
    finish(&st, &v, id, entries.len(), &value)?;
    Ok(render(&headers, value))
}

fn finish(
    st: &AppState,
    v: &Volunteer,
    id: i64,
    count: usize,
    value: &Value,
) -> Result<(), AppError> {
    st.conn()?
        .execute(
            "UPDATE bundles SET status='done',summary=?1 WHERE id=?2",
            rusqlite::params![value.to_string(), id],
        )
        .map_err(|e| e.to_string())?;
    crate::intercom::send_wake(
        st,
        &format!(
            "upload: {} sent a batch of {count} files (batch {id})",
            safe_handle(&v.handle)
        ),
    );
    Ok(())
}
