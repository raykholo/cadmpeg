//! Token-free owner pages, reachable only through the identity-aware tailnet front.
use super::uploader_result as result;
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
    let display = p["discord_display_name"]
        .as_str()
        .filter(|s| !s.is_empty())
        .or_else(|| p["portal_login"].as_str().filter(|s| !s.is_empty()))
        .unwrap_or("Discord");
    let username = p["discord_username"].as_str().filter(|s| !s.is_empty());
    match username {
        Some(username) => format!(
            "{} <small>@{}</small>",
            esc(display),
            esc(username.trim_start_matches('@'))
        ),
        None => esc(display),
    }
}
fn response(body: &str) -> Response {
    Html(send_page::design_page(
        "Submissions",
        "<nav><a href=\"/owner/pairs\">All submissions</a></nav>",
        body,
        "",
        true,
    ))
    .into_response()
}
fn download_button(base: &str, file: &str, name: &str, size: i64) -> String {
    format!(
        "<a class=\"button download\" href=\"{base}/{file}\">Download {}<small>{}</small></a>",
        esc(name),
        send_page::mb(size),
    )
}
/// The uploader's own answer (Dutchy asks after the upload), as escaped HTML; empty when there is none.
/// `full` adds their words, version, and when they answered; the list shows the badge and a short excerpt.
fn result_html(p: &Value, full: bool) -> String {
    let r = &p["uploader_result"];
    let Some(kind) = r["kind"].as_str() else {
        return String::new();
    };
    let mut html = result::pill(kind);
    let words = r["text"].as_str().unwrap_or("");
    if full {
        if !words.is_empty() {
            html.push_str(&format!("<p class=\"uploader-result\">{}</p>", esc(words)));
        }
        if let Some(v) = r["dutchman_version"].as_str() {
            html.push_str(&format!("<small>Dutchman {}</small> ", esc(v)));
        }
        if let Some(at) = r["answered_at"].as_str() {
            html.push_str(&format!(
                "<small>answered {}</small>",
                send_page::time_html(at, false)
            ));
        }
    } else if !words.is_empty() {
        let short: String = words.chars().take(80).collect();
        let dots = if words.chars().count() > 80 {
            "…"
        } else {
            ""
        };
        html.push_str(&format!("<small>{}{dots}</small>", esc(&short)));
    }
    html
}
fn detail_html(
    p: &Value,
    extras: &[(String, i64, String, i64)],
    has_preview: bool,
    bundle: &str,
) -> String {
    let id = p["id"].as_i64().unwrap_or(0);
    let mut body = format!("<div class=\"owner-detail\"><h2 class=\"page-title\">Submission {id}</h2><p class=\"page-meta\">{} · {}</p>", who(p), route_label(p));
    if has_preview {
        body.push_str(&format!("<div class=\"preview-slot\"><img src=\"/owner/pairs/{id}/preview\" alt=\"Submission preview\"></div>"));
    }
    body.push_str("<div class=\"downloads\">");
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
    for (role, seq, name, size) in extras {
        let file = if role == "pdf" {
            role.clone()
        } else {
            format!("{role}-{}", seq + 1)
        };
        body.push_str(&download_button(&base, &file, name, *size));
        body.push_str(&format!("<small>{} · {size} bytes</small>", esc(role)));
    }
    body.push_str("</div><dl class=\"facts\">");
    let program = format!("{} {}", text(p, "program"), text(p, "version"));
    for (label, value) in [
        ("Program", program),
        ("Source program", text(p, "source_program")),
        ("Who", who(p)),
        ("Route", route_label(p).into()),
        (
            "Consent",
            if p["consent"] == "cc0" {
                "Public (CC0)".into()
            } else {
                "Private".into()
            },
        ),
        ("Status", send_page::pair_status_pill(p)),
        (
            "Received",
            send_page::time_html(p["created_at"].as_str().unwrap_or(""), false),
        ),
        (
            "Checked",
            send_page::time_html(p["checked_at"].as_str().unwrap_or(""), false),
        ),
        ("Their result", result_html(p, true)),
        ("Note", text(p, "note")),
        ("Reason", text(p, "reason")),
        ("Checker revision", text(p, "cadmpeg_rev")),
        ("STEP schema", text(p, "step_schema")),
        ("STEP conflict", text(p, "step_conflict")),
    ] {
        // Facts with nothing to say are left out rather than shown as empty labels.
        if value.trim().is_empty() || value.trim() == "—" {
            continue;
        }
        body.push_str(&format!("<div><dt>{label}</dt><dd>{value}</dd></div>"));
    }
    body.push_str("</dl><details class=\"card\"><summary>Checker metrics</summary>");
    body.push_str(&format!(
        "<pre>{}</pre></details>{bundle}</div>",
        esc(&serde_json::to_string_pretty(&p["metrics"]).unwrap_or_default())
    ));
    body
}
async fn show(State(st): St, Path(id): Path<i64>) -> R {
    let c = st.conn()?;
    let mut p = [row(&c, id)?];
    result::attach(&c, &mut p)?;
    let [p] = p;
    let notes = notes_html(&c, id, &format!("/owner/pairs/{id}"))?;
    let bundle = p["bundle_id"]
        .as_i64()
        .map(|id| bundle_html(&c, id))
        .transpose()?
        .unwrap_or_default();
    Ok(response(&detail_html(
        &p,
        &pair_files(&c, id)?,
        preview_path(&st, id).is_file(),
        &format!("{notes}{bundle}"),
    )))
}
async fn file(State(st): St, Path((id, file)): Path<(i64, String)>) -> R {
    if let Some(note) = file.strip_prefix("note-") {
        return note_download(&st, id, note.parse().map_err(|_| missing())?).await;
    }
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
    let plural = if count == 1 { "file" } else { "files" };
    let mut body = format!("<article class=\"card bundle-card\" id=\"bundle-{id}\"><h2>Bundle {id}: {}</h2><p>{} · {count} {plural} · {} extracted</p><div class=\"downloads\">", esc(&name), send_page::status_pill(&status), send_page::mb(extracted));
    body.push_str(&download_button(&base, "zip", "Original zip", size));
    body.push_str("</div>");
    if let Some(error) = summary["error"].as_str() {
        body.push_str(&format!("<p>{}</p>", esc(error)));
    }
    if let Some(files) = files {
        for (i, file) in files.iter().enumerate() {
            body.push_str(&format!(
                "<p><a class=\"button\" href=\"{base}/{i}\">Download {}</a> {}</p>",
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
    /// problem, worked, or not_tried: what the uploader said about converting it.
    result: Option<String>,
    page: Option<usize>,
    tests: Option<u8>,
}
impl Filters {
    fn matches(&self, p: &Value) -> bool {
        (self.tests == Some(1) || p["is_test"] != true)
            && is_design_pair(p)
            && [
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
            })
            && self
                .route
                .as_deref()
                .filter(|s| !s.is_empty())
                .is_none_or(|s| route(p) == s)
            && self
                .result
                .as_deref()
                .filter(|s| !s.is_empty())
                .is_none_or(|s| p["uploader_result"]["kind"].as_str() == Some(s))
    }
    fn url(&self, page: usize) -> String {
        let mut url = reqwest::Url::parse("http://localhost/owner/pairs").unwrap();
        let mut serializer = url.query_pairs_mut();
        for (key, value) in [
            ("status", &self.status),
            ("program", &self.program),
            ("consent", &self.consent),
            ("route", &self.route),
            ("result", &self.result),
        ] {
            if let Some(value) = value.as_deref().filter(|s| !s.is_empty()) {
                serializer.append_pair(key, value);
            }
        }
        if self.tests == Some(1) {
            serializer.append_pair("tests", "1");
        }
        serializer.append_pair("page", &page.to_string());
        drop(serializer);
        format!("/owner/pairs?{}", url.query().unwrap_or(""))
    }
}
fn select(label: &str, key: &str, selected: Option<&str>, options: &[String]) -> String {
    let mut html = format!("<label>{label}<select name=\"{key}\"><option value=\"\">All</option>");
    for value in options {
        let checked = if selected == Some(value.as_str()) {
            " selected"
        } else {
            ""
        };
        html.push_str(&format!(
            "<option value=\"{}\"{checked}>{}</option>",
            esc(value),
            esc(value)
        ));
    }
    html.push_str("</select></label>");
    html
}
fn result_select(selected: Option<&str>) -> String {
    let mut html =
        "<label>Their result<select name=\"result\"><option value=\"\">All</option>".to_string();
    for kind in ["problem", "worked", "not_tried"] {
        let picked = if selected == Some(kind) {
            " selected"
        } else {
            ""
        };
        html.push_str(&format!(
            "<option value=\"{kind}\"{picked}>{}</option>",
            result::label(kind)
        ));
    }
    html.push_str("</select></label>");
    html
}
fn dashboard_html(q: &Filters, all: &[Value], previews: &[i64]) -> String {
    let page_number = q.page.unwrap_or(1).max(1);
    let offset = page_number.saturating_sub(1).saturating_mul(50);
    let filtered: Vec<_> = all.iter().filter(|p| q.matches(p)).collect();
    let mut body = "<h2 class=\"page-title\">Submissions</h2><p class=\"lead\">Designs shared with Dutchman CAD.</p><form id=\"owner-filters\" class=\"filter-bar\" method=\"get\">".to_string();
    for (label, key, value) in [
        ("Status", "status", &q.status),
        ("Program", "program", &q.program),
        ("Consent", "consent", &q.consent),
        ("Route", "route", &q.route),
    ] {
        let mut options: std::collections::BTreeSet<String> = match key {
            "status" => [
                "new", "checked", "pass", "partial", "fail", "unknown", "large", "public",
            ]
            .into_iter()
            .map(String::from)
            .collect(),
            "consent" => ["private", "cc0"].into_iter().map(String::from).collect(),
            "route" => ["discord", "link", "portal", "bundle"]
                .into_iter()
                .map(String::from)
                .collect(),
            _ => all
                .iter()
                .filter_map(|p| p["program"].as_str())
                .map(String::from)
                .collect(),
        };
        if let Some(value) = value.as_ref().filter(|s| !s.is_empty()) {
            options.insert(value.clone());
        }
        body.push_str(&select(
            label,
            key,
            value.as_deref(),
            &options.into_iter().collect::<Vec<_>>(),
        ));
    }
    body.push_str(&result_select(q.result.as_deref()));
    let checked = if q.tests == Some(1) { " checked" } else { "" };
    body.push_str(&format!("<label class=\"test-toggle\"><input type=\"checkbox\" name=\"tests\" value=\"1\"{checked}>Show tests</label><noscript><button>Apply filters</button></noscript></form>"));
    body.push_str(&format!("<p class=\"page-meta\">{} submissions · Page {page_number}</p><div class=\"table-wrap\"><table><thead><tr><th aria-label=\"Preview\"></th><th>Submission</th><th>Who</th><th>Route</th><th>Program</th><th>Size</th><th>Consent</th><th>Status</th><th>Their result</th></tr></thead><tbody>", filtered.len()));
    for p in filtered.iter().skip(offset).take(50) {
        let id = p["id"].as_i64().unwrap_or(0);
        let thumb = if previews.contains(&id) {
            format!("<img class=\"thumbnail\" src=\"/owner/pairs/{id}/preview\" alt=\"\" loading=\"lazy\">")
        } else {
            "<span class=\"thumbnail\" aria-hidden=\"true\"></span>".into()
        };
        let size = p["native_size"].as_i64().unwrap_or(0)
            + p["step_size"].as_i64().unwrap_or(0)
            + p["extra_size"].as_i64().unwrap_or(0);
        body.push_str(&format!("<tr><td>{thumb}</td><td><a class=\"file-name\" href=\"/owner/pairs/{id}\">#{id} · {}</a><small>{}</small></td><td>{}</td><td>{}</td><td>{} {}<small>{}</small></td><td>{}</td><td>{}</td><td>{}</td><td>{}</td></tr>", text(p, "native_name"), send_page::time_html(p["created_at"].as_str().unwrap_or(""), false), who(p), route_label(p), text(p, "program"), text(p, "version"), text(p, "source_program"), send_page::mb(size), if p["consent"] == "cc0" { "Public (CC0)" } else { "Private" }, send_page::pair_status_pill(p), result_html(p, false)));
    }
    body.push_str("</tbody></table></div><nav aria-label=\"Pages\">");
    if page_number > 1 {
        body.push_str(&format!(
            "<a href=\"{}\">Previous</a>",
            esc(&q.url(page_number - 1))
        ));
    }
    if filtered.len() > offset.saturating_add(50) {
        body.push_str(&format!(
            "<a href=\"{}\">Next</a>",
            esc(&q.url(page_number + 1))
        ));
    }
    body.push_str("</nav>");
    body
}
async fn dashboard(State(st): St, Query(q): Query<Filters>) -> R {
    let c = st.conn()?;
    let page_number = q.page.unwrap_or(1).max(1);
    let offset = page_number.saturating_sub(1).saturating_mul(50);
    let mut all = rows(&c)?;
    result::attach(&c, &mut all)?;
    let previews: Vec<_> = all
        .iter()
        .filter_map(|p| p["id"].as_i64())
        .filter(|id| preview_path(&st, *id).is_file())
        .collect();
    let mut body = dashboard_html(&q, &all, &previews);
    body.push_str("<h2>Bundles</h2><p class=\"quiet\">Newest first; 50 bundles per page, independent of submission filters.</p>");
    let mut stmt = c
        .prepare(
            "SELECT id FROM bundles WHERE is_test=0 OR ?2=1 ORDER BY id DESC LIMIT 51 OFFSET ?1",
        )
        .map_err(sql)?;
    let ids = stmt
        .query_map(
            params![
                i64::try_from(offset).unwrap_or(i64::MAX),
                q.tests.unwrap_or(0)
            ],
            |r| r.get::<_, i64>(0),
        )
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
    Ok(response(&body))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn owner_design_samples_and_test_filter() {
        let rows = [
            json!({"id":103,"native_name":"Bracket.FCStd","program":"FreeCAD","version":"1.1","native_size":8808038,"step_size":2202010,"step_sha256":"step","step_name":"Bracket.step","source":"link","consent":"private","status":"new","created_at":"2026-10-26T10:22:00Z","discord_display_name":"Maya Chen","discord_username":"maya.cad","is_test":false}),
            json!({"id":102,"native_name":"Housing.f3d","program":"Fusion","source_program":"Custom CAD <2027>","version":"3-2-0-0","native_size":26004685,"source":"discord","consent":"cc0","status":"pass","created_at":"2026-10-26T09:15:00Z","discord_display_name":"Alex <Designer>","discord_username":"alex.design","note":"Assembly conversion test","metrics":{"faces":128},"is_test":false}),
            json!({"id":101,"native_name":"Pin.ipt","program":"Inventor","version":"2025","native_size":1048576,"source":"portal","consent":"private","status":"fail","created_at":"2026-10-25T16:00:00Z","portal_login":"Robin","is_test":false}),
            json!({"id":100,"native_name":"internal-test.prt","program":"Creo","source":"discord","status":"new","is_test":true}),
        ];
        let body = dashboard_html(&Filters::default(), &rows, &[]);
        assert!(!body.contains("href=\"/owner/pairs/100\""));
        assert!(body.contains("<select name=\"status\""));
        assert!(body.contains("<select name=\"program\""));
        assert!(body.contains("Show tests"));
        assert!(body.contains("class=\"thumbnail\""));
        assert!(body.contains("Maya Chen <small>@maya.cad</small>"));
        assert!(body.contains("Alex &lt;Designer&gt;"));
        assert!(body.contains("10.5 MB"));
        let with_tests = Filters {
            tests: Some(1),
            ..Filters::default()
        };
        assert!(dashboard_html(&with_tests, &rows, &[]).contains("href=\"/owner/pairs/100\""));
        assert!(with_tests.url(2).contains("tests=1&page=2"));
        let detail = detail_html(&rows[1], &[], false, "");
        assert!(detail.contains("Fusion 3-2-0-0"));
        assert!(detail.contains("Custom CAD &lt;2027&gt;"));
        assert!(body.contains("Custom CAD &lt;2027&gt;"));
        assert!(!detail.contains("preview-slot"));
        assert!(detail.contains("button download"));
        assert!(detail.contains("data-local-time=\"2026-10-26T09:15:00Z\""));
        let dir = std::path::Path::new(env!("CARGO_MANIFEST_DIR")).join("target/page-samples");
        std::fs::create_dir_all(&dir).unwrap();
        for (name, body) in [
            ("owner-dashboard.html", body),
            ("owner-detail.html", detail),
        ] {
            std::fs::write(
                dir.join(name),
                send_page::design_page(
                    "Submissions",
                    "<nav><a href=\"/owner/pairs\">All submissions</a></nav>",
                    &body,
                    "",
                    true,
                ),
            )
            .unwrap();
        }
    }

    #[test]
    fn uploader_result_badge_filter_and_escaping() {
        let rows = [
            json!({"id":2,"native_name":"a.f3d","program":"Fusion","source":"discord","status":"new","is_test":false,
                   "uploader_result":{"kind":"problem","text":format!("<b>x</b> {}", "y".repeat(200)),"dutchman_version":"0.4.0","answered_at":"2026-11-27T10:00:00Z"}}),
            json!({"id":1,"native_name":"b.f3d","program":"Fusion","source":"discord","status":"new","is_test":false}),
        ];
        let all = dashboard_html(&Filters::default(), &rows, &[]);
        assert!(all.contains("<th>Their result</th>") && all.contains("2 submissions"));
        assert!(
            all.contains("Reported problem")
                && all.contains("&lt;b&gt;x&lt;/b&gt;")
                && all.contains("…")
        );
        assert!(!all.contains("<b>x</b>") && !all.contains(&"y".repeat(100)));
        let only = Filters {
            result: Some("problem".into()),
            ..Filters::default()
        };
        let filtered = dashboard_html(&only, &rows, &[]);
        assert!(
            filtered.contains("1 submissions")
                && filtered.contains("/owner/pairs/2")
                && !filtered.contains("/owner/pairs/1\"")
        );
        assert!(only.url(1).contains("result=problem"));
        assert!(detail_html(&rows[0], &[], false, "").contains("Dutchman 0.4.0"));
        assert!(!detail_html(&rows[1], &[], false, "").contains("Their result"));
    }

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
        assert_eq!(who(&json!({"discord_user_id":"123"})), "Discord");
    }
}
