//! Token-free owner pages, reachable only through the identity-aware tailnet front.
use super::*;

pub(super) fn routes() -> Router<Arc<AppState>> {
    Router::new()
        .route("/owner/pairs", get(dashboard))
        .route("/owner/pairs/{id}", get(show))
        .route("/owner/pairs/{id}/preview", get(owner_preview))
        .route("/owner/pairs/{id}/{file}", get(file))
        .route("/owner/bundles/{id}/{file}", get(bundle_file))
}

pub(crate) async fn gate(
    State(st): St,
    req: axum::extract::Request,
    next: axum::middleware::Next,
) -> Response {
    // Serve replaces this header for tailnet requests. No forwarded identity, cookies,
    // bearer tokens or admin tokens are accepted. Reject ambiguous duplicate headers.
    let identities = req.headers().get_all("tailscale-user-login");
    let mut values = identities.iter();
    let login = values.next().and_then(|v| v.to_str().ok());
    if values.next().is_some()
        || !login.is_some_and(|login| {
            !login.is_empty() && st.owner_logins.iter().any(|allowed| allowed == login)
        })
    {
        return StatusCode::NOT_FOUND.into_response();
    }
    let mut response = next.run(req).await;
    let headers = response.headers_mut();
    headers.insert(header::CACHE_CONTROL, "no-store".parse().unwrap());
    headers.insert(header::REFERRER_POLICY, "no-referrer".parse().unwrap());
    headers.insert("x-robots-tag", "noindex".parse().unwrap());
    response
}

fn route(p: &Value) -> &'static str {
    if p["bundle_id"].is_i64() {
        "bundle"
    } else {
        match p["source"].as_str() {
            Some("link") => "link",
            Some("portal") => "portal",
            _ => "discord",
        }
    }
}
fn route_label(p: &Value) -> &'static str {
    match route(p) {
        "bundle" => "Bundle",
        "link" => "/upload link",
        "portal" => "Portal",
        _ => "DM drop / /sendfile",
    }
}
fn who(p: &Value) -> String {
    ["discord_username", "portal_login", "discord_user_id"]
        .iter()
        .find_map(|key| p[*key].as_str().filter(|s| !s.is_empty()))
        .map(esc)
        .unwrap_or_else(|| "Discord".into())
}
fn response(title: &str, body: &str) -> Response {
    Html(page(
        title,
        "<a href=\"/owner/pairs\">Submissions</a>",
        &format!("<style>.owner-detail{{overflow-wrap:anywhere}}.owner-detail img{{max-width:100%;height:auto}}.owner-detail pre{{white-space:pre-wrap;overflow-wrap:anywhere}}.owner-detail dd{{margin:0 0 12px}}.owner-detail dt{{font-weight:600}}</style><div class=\"owner-detail\">{body}</div>"),
    ))
    .into_response()
}
fn download_button(base: &str, file: &str, name: &str, size: i64) -> String {
    format!(
        "<p><a class=\"btn\" href=\"{base}/{file}\">Download {}</a> <small>{size} bytes</small></p>",
        esc(name)
    )
}
async fn show(State(st): St, Path(id): Path<i64>) -> R {
    let c = st.conn()?;
    let p = row(&c, id)?;
    let mut body = format!(
        "<h1>Submission {id}</h1><dl><dt>Who</dt><dd>{}</dd><dt>Route</dt><dd>{}</dd>",
        who(&p),
        route_label(&p)
    );
    for (label, key) in [
        ("Program", "program"),
        ("Version", "version"),
        ("Consent", "consent"),
        ("Note", "note"),
        ("Status", "status"),
        ("Reason", "reason"),
        ("Received", "created_at"),
        ("Checked", "checked_at"),
        ("Checker revision", "cadmpeg_rev"),
        ("STEP schema", "step_schema"),
        ("STEP conflict", "step_conflict"),
    ] {
        body.push_str(&format!("<dt>{label}</dt><dd>{}</dd>", text(&p, key)));
    }
    body.push_str("</dl><h2>Checker metrics</h2>");
    body.push_str(&format!(
        "<pre>{}</pre><h2>Preview</h2><div class=\"preview\">",
        esc(&serde_json::to_string_pretty(&p["metrics"]).unwrap_or_default())
    ));
    if preview_path(&st, id).is_file() {
        body.push_str(&format!(
            "<img src=\"/owner/pairs/{id}/preview\" alt=\"Submission preview\">"
        ));
    }
    body.push_str("</div><h2>Files</h2>");
    let base = format!("/owner/pairs/{id}");
    body.push_str(&download_button(
        &base,
        "native",
        p["native_name"].as_str().unwrap_or("Native"),
        p["native_size"].as_i64().unwrap_or(0),
    ));
    if !p["step_sha256"].is_null() {
        body.push_str(&download_button(
            &base,
            "step",
            p["step_name"].as_str().unwrap_or("STEP"),
            p["step_size"].as_i64().unwrap_or(0),
        ));
    }
    for (role, seq, name, size) in pair_files(&c, id)? {
        let file = if role == "pdf" {
            role
        } else {
            format!("{role}-{}", seq + 1)
        };
        body.push_str(&download_button(&base, &file, &name, size));
    }
    if let Some(bundle) = p["bundle_id"].as_i64() {
        body.push_str(&bundle_html(&c, bundle)?);
    }
    Ok(response(&format!("Submission {id}"), &body))
}
async fn file(State(st): St, Path((id, file)): Path<(i64, String)>) -> R {
    download(&st, id, &file).await
}
async fn owner_preview(State(st): St, Path(id): Path<i64>) -> R {
    preview(&st, id).await
}
async fn bundle_file(State(st): St, Path((id, file)): Path<(i64, String)>) -> R {
    bundles::download(&st, id, &file, None).await
}

fn bundle_html(c: &Connection, id: i64) -> Result<String, Error> {
    let (name, status, summary, size, extracted): (String, String, String, i64, i64) = c
        .query_row(
            "SELECT original_name,status,summary,size,extracted_size FROM bundles WHERE id=?1",
            [id],
            |r| Ok((r.get(0)?, r.get(1)?, r.get(2)?, r.get(3)?, r.get(4)?)),
        )
        .map_err(sql)?;
    let summary: Value = serde_json::from_str(&summary).unwrap_or_default();
    let files = summary["files"].as_array();
    let count = files.map_or(0, Vec::len);
    let base = format!("/owner/bundles/{id}");
    let mut body = format!("<article id=\"bundle-{id}\"><h2>Bundle {id}: {}</h2><p>Status: {} · {count} files · {extracted} extracted bytes</p>", esc(&name), esc(&status));
    body.push_str(&download_button(&base, "zip", "Original zip", size));
    if let Some(error) = summary["error"].as_str() {
        body.push_str(&format!("<p>{}</p>", esc(error)));
    }
    if let Some(files) = files {
        for (i, file) in files.iter().enumerate() {
            body.push_str(&format!(
                "<p><a class=\"btn\" href=\"{base}/{i}\">Download {}</a> {}</p>",
                text(file, "name"),
                text(file, "reason")
            ));
        }
    }
    body.push_str("</article>");
    Ok(body)
}

#[derive(Default, Deserialize)]
struct Filters {
    status: Option<String>,
    program: Option<String>,
    consent: Option<String>,
    route: Option<String>,
    page: Option<usize>,
}
impl Filters {
    fn matches(&self, p: &Value) -> bool {
        [
            ("status", &self.status),
            ("program", &self.program),
            ("consent", &self.consent),
        ]
        .iter()
        .all(|(key, value)| {
            value
                .as_deref()
                .filter(|s| !s.is_empty())
                .is_none_or(|s| p[*key].as_str() == Some(s))
        }) && self
            .route
            .as_deref()
            .filter(|s| !s.is_empty())
            .is_none_or(|s| route(p) == s)
    }
    fn url(&self, page: usize) -> String {
        let mut url = reqwest::Url::parse("http://localhost/owner/pairs").unwrap();
        let mut serializer = url.query_pairs_mut();
        for (key, value) in [
            ("status", &self.status),
            ("program", &self.program),
            ("consent", &self.consent),
            ("route", &self.route),
        ] {
            if let Some(value) = value.as_deref().filter(|s| !s.is_empty()) {
                serializer.append_pair(key, value);
            }
        }
        serializer.append_pair("page", &page.to_string());
        drop(serializer);
        format!("/owner/pairs?{}", url.query().unwrap_or(""))
    }
}
async fn dashboard(State(st): St, Query(q): Query<Filters>) -> R {
    let c = st.conn()?;
    let page_number = q.page.unwrap_or(1).max(1);
    let offset = page_number.saturating_sub(1).saturating_mul(50);
    let all = rows(&c)?;
    let filtered: Vec<_> = all.iter().filter(|p| q.matches(p)).collect();
    let mut body = "<h1>Submissions</h1><form method=\"get\">".to_string();
    for (label, key, value) in [
        ("Status", "status", &q.status),
        ("Program", "program", &q.program),
        ("Consent", "consent", &q.consent),
        ("Route", "route", &q.route),
    ] {
        body.push_str(&format!(
            "<label>{label}<input name=\"{key}\" value=\"{}\"></label>",
            esc(value.as_deref().unwrap_or(""))
        ));
    }
    body.push_str("<p>Routes: discord (DM drop / /sendfile), link (/upload), portal, bundle.</p><button>Filter</button></form>");
    body.push_str(&format!("<p>{} submissions · Page {page_number}</p><div class=\"tbl\"><table><tr><th>Submission</th><th>Who</th><th>Route</th><th>Program</th><th>Consent</th><th>Status</th></tr>", filtered.len()));
    for p in filtered.iter().skip(offset).take(50) {
        let id = p["id"].as_i64().unwrap_or(0);
        body.push_str(&format!("<tr><td><a href=\"/owner/pairs/{id}\">{id}</a><br>{}</td><td>{}</td><td>{}</td><td>{} {}</td><td>{}</td><td>{}</td></tr>", text(p, "created_at"), who(p), route_label(p), text(p, "program"), text(p, "version"), text(p, "consent"), text(p, "status")));
    }
    body.push_str("</table></div><nav>");
    if page_number > 1 {
        body.push_str(&format!(
            "<a href=\"{}\">Previous</a> ",
            esc(&q.url(page_number - 1))
        ));
    }
    if filtered.len() > offset.saturating_add(50) {
        body.push_str(&format!(
            "<a href=\"{}\">Next</a>",
            esc(&q.url(page_number + 1))
        ));
    }
    body.push_str("</nav><h2>Bundles</h2><p>Newest first; 50 bundles per page, independent of submission filters.</p>");
    let mut stmt = c
        .prepare("SELECT id FROM bundles ORDER BY id DESC LIMIT 51 OFFSET ?1")
        .map_err(sql)?;
    let ids = stmt
        .query_map([i64::try_from(offset).unwrap_or(i64::MAX)], |r| {
            r.get::<_, i64>(0)
        })
        .map_err(sql)?
        .collect::<Result<Vec<_>, _>>()
        .map_err(sql)?;
    for id in ids.iter().take(50) {
        body.push_str(&bundle_html(&c, *id)?);
    }
    if ids.len() > 50 {
        body.push_str(&format!(
            "<a href=\"{}\">More bundles</a>",
            esc(&q.url(page_number + 1))
        ));
    }
    Ok(response("Submissions", &body))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn route_filters_keep_intake_and_bundle_routes_distinct() {
        for (source, bundle, expected) in [
            ("discord", None, "discord"),
            ("portal", None, "portal"),
            ("link", None, "link"),
            ("portal", Some(9), "bundle"),
            ("link", Some(9), "bundle"),
        ] {
            let p = json!({"source":source,"bundle_id":bundle});
            for candidate in ["discord", "portal", "link", "bundle"] {
                let filters = Filters {
                    route: Some(candidate.into()),
                    ..Filters::default()
                };
                assert_eq!(filters.matches(&p), candidate == expected);
            }
        }
    }

    #[test]
    fn paging_links_encode_filter_values_and_identity_falls_back_to_handle() {
        let filters = Filters {
            program: Some("CAD & <script>".into()),
            ..Filters::default()
        };
        assert_eq!(
            filters.url(2),
            "/owner/pairs?program=CAD+%26+%3Cscript%3E&page=2"
        );
        assert_eq!(who(&json!({"portal_login":"<owner>"})), "&lt;owner&gt;");
        assert_eq!(who(&json!({"discord_user_id":"123"})), "123");
    }
}
