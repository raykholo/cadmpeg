//! One upload screen for bearer links and signed-in volunteers. All dynamic text is escaped.
use super::*;

pub(super) fn wants_json(headers: &HeaderMap) -> bool {
    headers
        .get(header::ACCEPT)
        .and_then(|v| v.to_str().ok())
        .is_some_and(|v| {
            v.split(',')
                .any(|v| v.split(';').next().unwrap_or("").trim() == "application/json")
        })
}

/// `note` is what the person should know about a saved upload (a STEP that wasn't kept).
pub(super) fn success(name: &str, size: i64, note: Option<&str>) -> Response {
    let mut body = json!({"ok":true,"name":name,"size":size});
    if let Some(note) = note {
        body["note"] = json!(note);
    }
    Json(body).into_response()
}

pub(super) fn summary(input: &Intake) -> (String, i64) {
    let size = input.native.size
        + input.step.as_ref().map_or(0, |f| f.size)
        + input.models.iter().map(|f| f.size).sum::<i64>()
        + input.sheets.iter().map(|f| f.size).sum::<i64>()
        + input.pdf.as_ref().map_or(0, |f| f.size)
        + input.companions.iter().map(|f| f.size).sum::<i64>();
    (input.native.name.clone(), size)
}

pub(super) fn bundle_success(c: &Connection, id: i64) -> Result<Response, Error> {
    let (name, size): (String, i64) = c
        .query_row(
            "SELECT original_name,size FROM bundles WHERE id=?1",
            [id],
            |r| Ok((r.get(0)?, r.get(1)?)),
        )
        .map_err(sql)?;
    Ok(success(&name, size, None))
}

#[cfg_attr(test, derive(Clone))]
pub(super) struct Received {
    pub(super) name: String,
    pub(super) program: Option<String>,
    pub(super) progress_token: Option<String>,
    pub(super) size: i64,
    pub(super) created: i64,
    pub(super) consent: String,
    pub(super) status: String,
    pub(super) reason: Option<String>,
    /// Bundle members refused as programs or scripts.
    pub(super) left_out: i64,
    /// 0 for a file that passed the privacy scan; 1 when it holds a folder path, 2 when the scan could not finish.
    /// Either way it stays private.
    pub(super) held: i64,
}

pub(super) fn received(
    c: &Connection,
    volunteer: Option<i64>,
    link: Option<i64>,
) -> Result<Vec<Received>, Error> {
    // Receipts retain duplicate link submissions too. Look up their current checking state.
    let query = if link.is_some() {
        "SELECT file_name,size,created,consent,CASE WHEN kind='bundle' THEN
            COALESCE((SELECT status FROM bundles b WHERE b.link_id=r.link_id AND b.original_name=r.file_name ORDER BY id DESC LIMIT 1),'received') ELSE
            COALESCE((SELECT status FROM pairs p WHERE p.link_id=r.link_id AND p.native_name=r.file_name ORDER BY id DESC LIMIT 1),'received') END,
            CASE WHEN kind='bundle' THEN COALESCE((SELECT (SELECT COUNT(*) FROM json_each(COALESCE(b.summary,'{}'),'$.files') WHERE json_extract(value,'$.reason')='blocked: program or script') FROM bundles b WHERE b.link_id=r.link_id AND b.original_name=r.file_name ORDER BY id DESC LIMIT 1),0) ELSE 0 END,NULL,NULL,
            CASE WHEN kind!='bundle' THEN (SELECT reason FROM pairs p WHERE p.link_id=r.link_id AND p.native_name=r.file_name ORDER BY id DESC LIMIT 1) END,
            CASE WHEN kind='bundle' THEN COALESCE((SELECT MAX(COALESCE(privacy_scan,1)) FROM pairs WHERE privacy_hit=1 AND bundle_id=(SELECT id FROM bundles b WHERE b.link_id=r.link_id AND b.original_name=r.file_name ORDER BY id DESC LIMIT 1)),0) ELSE COALESCE((SELECT CASE WHEN privacy_hit=1 THEN COALESCE(privacy_scan,1) ELSE 0 END FROM pairs p WHERE p.link_id=r.link_id AND p.native_name=r.file_name ORDER BY id DESC LIMIT 1),0) END
            FROM upload_receipts r WHERE link_id=?1 ORDER BY created DESC,id DESC"
    } else {
        "WITH owner AS (SELECT id, NULLIF(discord_user_id,'') AS discord FROM volunteers WHERE id=?1)
        SELECT name,size,created,consent,status,left_out,program,token,reason,held FROM (
            SELECT COALESCE(native_name,'CAD file') AS name,native_size+COALESCE(step_size,0)+
                COALESCE((SELECT SUM(size) FROM pair_files WHERE pair_id=pairs.id),0) AS size,
                created,consent,status,id,0 AS is_bundle,0 AS left_out,program,
                (SELECT token FROM progress_tokens WHERE pair_id=pairs.id) AS token,reason,CASE WHEN privacy_hit=1 THEN COALESCE(privacy_scan,1) ELSE 0 END AS held FROM pairs
                WHERE (volunteer_id=?1 OR (volunteer_id IS NULL AND discord_user_id=(SELECT discord FROM owner)))
            UNION ALL SELECT original_name,size,created,consent,status,id,1,(SELECT COUNT(*) FROM json_each(COALESCE(b.summary,'{}'),'$.files') WHERE json_extract(value,'$.reason')='blocked: program or script'),NULL,NULL,NULL,COALESCE((SELECT MAX(COALESCE(privacy_scan,1)) FROM pairs WHERE bundle_id=b.id AND privacy_hit=1),0) FROM bundles b
                WHERE volunteer_id=?1 OR (volunteer_id IS NULL AND discord_user_id=(SELECT discord FROM owner))
        ) ORDER BY created DESC,id DESC,is_bundle DESC"
    };
    let mut q = c.prepare(query).map_err(sql)?;
    let result = q
        .query_map([link.or(volunteer)], |r| {
            Ok(Received {
                name: r.get(0)?,
                size: r.get(1)?,
                created: r.get(2)?,
                consent: r.get(3)?,
                status: r.get(4)?,
                left_out: r.get(5)?,
                program: r.get(6)?,
                progress_token: r.get(7)?,
                reason: r.get(8)?,
                held: r.get(9)?,
            })
        })
        .map_err(sql)?
        .collect::<Result<Vec<_>, _>>()
        .map_err(sql)?;
    Ok(result)
}

pub(super) fn status_pill(status: &str) -> String {
    let status = if matches!(status, "large" | "public") {
        "checking"
    } else {
        status
    };
    let tone = match status {
        "pass" | "checked" | "done" | "Done" => "success",
        "fail" | "failed" | "Failed" => "danger",
        "checking" | "unpacking" | "Sending" => "accent",
        "partial" => "warning",
        _ => "neutral",
    };
    let check = if tone == "success" { "✓ " } else { "" };
    format!("<span class=\"pill {tone}\">{check}{}</span>", esc(status))
}

/// The pill for a pair row: a pass whose reference STEP lacks bodies the design has says so.
pub(super) fn pair_status_pill(pair: &serde_json::Value) -> String {
    let status = pair["status"].as_str().unwrap_or("new");
    if status == "pass" && pair["metrics"]["reference_incomplete"].as_f64() == Some(1.) {
        return "<span class=\"pill success\">✓ Pass, reference incomplete</span>".into();
    }
    status_pill(status)
}

pub(super) fn mb(size: i64) -> String {
    // KB under a tenth of a megabyte, so small parts never read "0.0 MB".
    if size < 1024 * 1024 / 10 {
        return format!("{} KB", ((size.max(0) + 512) / 1024).max(1));
    }
    format!("{:.1} MB", size as f64 / (1024.0 * 1024.0))
}

pub(super) fn time_html(iso: &str, relative: bool) -> String {
    if iso.is_empty() {
        return "—".into();
    }
    let date = iso.split('T').next().unwrap_or(iso);
    format!(
        "<time datetime=\"{}\" data-local-time=\"{}\" data-relative=\"{relative}\">{}</time>",
        esc(iso),
        esc(iso),
        esc(date),
    )
}

fn received_html(items: &[Received]) -> String {
    if items.is_empty() {
        return "<p class=\"empty\">Nothing sent yet</p>".into();
    }
    let mut html = String::from("<ul class=\"received\">");
    for item in items {
        let status = match item.status.as_str() {
            // "unknown": kept for the team, with no automatic check for its format.
            "new" | "received" | "unknown" => "received",
            "large" | "public" | "unpacking" | "queued" | "checking" | "processing" => "checking",
            "failed" | "fail" => "failed",
            _ => "checked",
        };
        let released = item.consent == "cc0" && item.held == 0;
        let consent = if released {
            "Public (CC0)"
        } else {
            "Private"
        };
        let seconds = item.created.rem_euclid(86400);
        let iso = format!(
            "{}T{:02}:{:02}:{:02}Z",
            date(item.created),
            seconds / 3600,
            seconds / 60 % 60,
            seconds % 60
        );
        let left_out = match item.left_out {
            0 => String::new(),
            1 => "<span class=\"received-meta\">1 file left out: programs and scripts can't be sent.</span>".into(),
            n => format!("<span class=\"received-meta\">{n} files left out: programs and scripts can't be sent.</span>"),
        };
        let program = item
            .program
            .as_deref()
            .map(|p| format!("{} · ", esc(p)))
            .unwrap_or_default();
        let progress = item
            .progress_token
            .as_deref()
            .map(|token| {
                format!(
                    "<a href=\"{}/s/{}\">View progress</a>",
                    esc(&crate::progress_base_url()),
                    esc(token)
                )
            })
            .unwrap_or_default();
        let held = match item.held {
            0 => String::new(),
            n => format!(
                "<span class=\"received-meta privacy-note\">{}</span>",
                esc(crate::web::privacy_note(Some(n)))
            ),
        };
        let reason = item
            .reason
            .as_deref()
            .map(|r| format!("<span class=\"received-meta\">{}</span>", esc(r)))
            .unwrap_or_default();
        html.push_str(&format!(
            "<li><strong>{}</strong><span class=\"received-meta\">{program}{} · {} · <span data-consent=\"{}\">{consent}</span></span>{left_out}{held}{progress}{reason}<div class=\"received-status\">{}</div></li>",
            esc(&item.name), mb(item.size), time_html(&iso, true), if released { "cc0" } else { "private" }, status_pill(status),
        ));
    }
    html.push_str("</ul>");
    html
}

const FUSION_LINKED_NOTICE: &str = "Fusion design with linked components (parts inserted from other designs)? Export it as a Fusion archive so the linked designs come with it: <b>File → Export</b>, type <b>Fusion Archive Files (*.f3z)</b>. A plain .f3d leaves them out.";
const NATIVE_NOTICE: &str = "Native CAD files (.sldprt, .ipt, .par…) carry your Windows user and computer name inside them; we keep native files private and publish only STEP and files we've checked clean.";
const CHOICE: &str = r#"<fieldset class="choice"><legend>Sharing for new files</legend><label><input type="radio" name="consent" value="private" checked> Private</label><label><input type="radio" name="consent" value="cc0"> Public (CC0)</label></fieldset><p class="quiet">Private: only the Dutchman CAD team sees it. Public (CC0): may go in the public test collection. You can change it for each design or .zip in the list above before sending.</p><label class="note">Anything we should know?<textarea name="note" maxlength="200" rows="3" placeholder="Tell us about the design or what went wrong (optional)"></textarea></label>"#;

pub(super) fn design_page(
    subtitle: &str,
    nav: &str,
    body: &str,
    script: &str,
    wide: bool,
) -> String {
    let class = if wide { "owner-page" } else { "send-page" };
    let title = esc(subtitle);
    format!(
        r#"<!doctype html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1"><meta name="robots" content="noindex"><title>Dutchman CAD · {title}</title>{icons}<style>{}</style></head><body><main class="{class}"><header><div class="brand">{}<h1><span class="brand-name">Dutchman CAD</span><span class="brand-separator"> · </span><span class="brand-subtitle">{title}</span></h1></div>{nav}</header>{body}</main><script>{}{}{script}</script></body></html>"#,
        include_str!("send_page.css"),
        include_str!("dutchman-mark.svg"),
        include_str!("../upload.js"),
        include_str!("page.js"),
        icons = crate::html::ICON_TAGS,
    )
}

fn shell(body: &str, volunteer: bool) -> String {
    let nav = if volunteer {
        format!(
            r#"<nav aria-label="Portal"><a href="{}/booklet.pdf" download>Booklet (PDF)</a><a href="/me">My progress</a><a href="/me/files">Your own files</a><a href="/me/signout">Sign out</a></nav>"#,
            esc(&crate::base_url())
        )
    } else {
        String::new()
    };
    design_page(
        "Send us files",
        &nav,
        body,
        include_str!("send_page.js"),
        false,
    )
}

pub(super) fn inactive(message: &str) -> String {
    shell(&format!("<p>{}</p>", esc(message)), false)
}

#[derive(Clone, Copy)]
pub(super) enum OfferState {
    Invite,
    Requested,
    Member,
}
impl OfferState {
    pub(super) fn message(self) -> &'static str {
        match self {
            Self::Invite => "Become a fixture volunteer: make small test parts from short recipes in your CAD program.",
            Self::Requested => "Thanks! Check your Discord DMs for your welcome and your volunteer link.",
            Self::Member => "You're already a fixture volunteer: your portal link is in your Discord DMs.",
        }
    }
}
pub(super) fn offer_html(action: &str, state: OfferState) -> String {
    let action = esc(action);
    let button = if matches!(state, OfferState::Invite) {
        format!(
            r#"<form id="volunteer-request" action="{action}" method="post"><button type="submit">Become a fixture volunteer</button></form>"#
        )
    } else {
        String::new()
    };
    format!(
        r#"<section id="volunteer-offer" class="card offer"><h2>Want to help more?</h2><p id="volunteer-message" role="status">{}</p><div class="offer-actions"><a href="https://dutchmancad.xyz/fixtures/">See what it involves</a>{button}</div></section>"#,
        esc(state.message())
    )
}

pub(super) fn render(
    files: &str,
    bundle: &str,
    volunteer: bool,
    received: &[Received],
    message: Option<&str>,
    offer: &str,
) -> String {
    render_inner(files, bundle, volunteer, received, message, offer, None)
}
pub(super) fn render_report(files: &str, bundle: &str, expires: i64) -> String {
    render_inner(files, bundle, false, &[], None, "", Some(expires))
}
#[allow(clippy::too_many_arguments)]
fn render_inner(
    files: &str,
    bundle: &str,
    volunteer: bool,
    received: &[Received],
    message: Option<&str>,
    offer: &str,
    report_expires: Option<i64>,
) -> String {
    let private_only = report_expires.is_some();
    let choice = if private_only {
        r#"<input type="hidden" name="consent" value="private"><label class="note">Anything we should know?<textarea name="note" maxlength="200" rows="3"></textarea></label>"#
    } else {
        CHOICE
    };
    let lead = if let Some(expires) = report_expires {
        format!(
            "This link works once, for one design with its STEP export, or one .zip. Only our team sees the file. It expires {} at {:02}:{:02} UTC.",
            date(expires),
            expires.rem_euclid(86400) / 3600,
            expires.rem_euclid(3600) / 60
        )
    } else {
        "A design file that won’t convert, a design to test, or a whole collection. Send it privately, or share it with everyone.".into()
    };
    let known = esc(&crate::formats::known_line());
    let formats = esc(&serde_json::to_string(crate::formats::FORMATS).unwrap_or_default());
    let files = esc(files);
    let bundle = esc(bundle);
    let heading = if volunteer {
        "Your own files"
    } else {
        "Send a design our way"
    };
    let drawing = if volunteer {
        format!(
            r#"<p>Drawings: include the drawing, its part or assembly, and DXF sheets with the same name. Sheet suffixes such as “-Sheet1” are welcome; PDF is optional. A Fusion drawing is a .f3z with DXF sheets. DXF export: {DXF_SETTINGS}.</p>"#
        )
    } else {
        String::new()
    };
    let drawing_inputs = if volunteer {
        r#"<label>Part or assembly <input type="file" name="model" multiple></label><label>DXF sheets or one sheet .zip <input type="file" name="dxf" accept=".dxf,.zip" multiple></label><label>PDF (optional) <input type="file" name="pdf" accept=".pdf"></label>"#
    } else {
        ""
    };
    let footer = if volunteer || private_only {
        String::new()
    } else {
        format!(
            r#"<footer>This link is yours; keep it private. If it leaks, type /upload new in Discord to replace it.</footer>{offer}"#
        )
    };
    let received = if private_only {
        String::new()
    } else {
        format!(
            "<section id=\"received\"><h2>Received</h2>{}</section>",
            received_html(received)
        )
    };
    let message = message
        .map(|m| format!("<p role=\"status\">{}</p>", esc(m)))
        .unwrap_or_default();
    shell(
        &format!(
            r#"{message}<h2 class="intro">{heading}</h2><p class="lead">{lead}</p>
<section id="uploader" data-files="{files}" data-bundle="{bundle}" data-drawings="{volunteer}" data-private-only="{private_only}" data-formats="{formats}" hidden>
<button type="button" id="drop-zone"><span class="upload-icon" aria-hidden="true"><svg viewBox="0 0 48 48" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M24 31V9m-8 8 8-8 8 8M10 29v9a3 3 0 0 0 3 3h22a3 3 0 0 0 3-3v-9"/></svg></span><strong>Drop any design file or a .zip here, or click to choose</strong><span class="quiet">We’ll match each design file with its STEP export.</span></button><input id="file-picker" type="file" multiple hidden>
<p class="quiet known-formats">{known}</p>
<p class="limits">Up to 500 MB per file, 500 MB per request (including .zip), 5 GB in total.</p>
<p class="quiet native-notice">{NATIVE_NOTICE}</p><p class="quiet fusion-linked-notice">{FUSION_LINKED_NOTICE}</p>
<ul id="pending" aria-label="Files to send"></ul><form id="send-form">{choice}<button id="send" type="submit">Send</button><span id="queue-status" role="status"></span></form></section>
<noscript><section class="fallback"><h2>Choose files to send</h2><p>{RULE}</p><form method="post" enctype="multipart/form-data" action="{files}"><label>Design file <input type="file" name="native" required></label><label>Which program made it, and which version? <input type="text" name="source_program" maxlength="120"></label><label>STEP export (optional) <input type="file" name="step" accept=".step,.stp"></label>{drawing_inputs}{choice}<button>Send files</button></form><h2>Send a .zip</h2><form method="post" enctype="multipart/form-data" action="{bundle}"><label>Bundle <input type="file" name="bundle" accept=".zip" required></label>{choice}<button>Send bundle</button></form><p class="limits">Up to 500 MB per file, 500 MB per request (including .zip), 5 GB in total.</p></section></noscript>
<details><summary>File formats and export tips</summary><p>{known}</p><p>STEP: AP242 if available, otherwise AP214; solid (B-rep), same units as the design. A STEP can also be sent on its own as a design. For a .zip, put each design in its own folder; we unpack and check it in the background. Total storage includes the zip and unpacked files.</p>{drawing}<p>You must have permission to share these files. Upload allowances still apply.</p></details>
{received}{footer}"#,
        ),
        volunteer,
    )
}

#[cfg(test)]
mod tests {
    use super::*;

    /// Breaks out of an attribute, then out of the element, then runs script.
    const HOSTILE: &str = "\"><script>alert(1)</script>'&";
    const HOSTILE_ESCAPED: &str = "&quot;&gt;&lt;script&gt;alert(1)&lt;/script&gt;&#39;&amp;";

    fn item() -> Received {
        Received {
            name: "Bracket.ipt".into(),
            program: None,
            progress_token: None,
            size: 2048,
            created: 1_700_000_000,
            consent: "private".into(),
            status: "pass".into(),
            reason: None,
            left_out: 0,
            held: 0,
        }
    }

    fn page(received: &[Received]) -> String {
        render("/files", "/bundle", false, received, None, "")
    }

    /// The page's own script is allowed; an injected one is not.
    fn assert_inert(html: &str) {
        assert!(!html.contains("<script>alert(1)"), "unescaped script");
        assert!(!html.contains("\"><script"), "attribute break-out");
    }

    fn headers(accept: &str) -> HeaderMap {
        let mut h = HeaderMap::new();
        h.insert(header::ACCEPT, accept.parse().unwrap());
        h
    }

    #[test]
    fn json_is_wanted_only_when_the_accept_header_lists_it() {
        assert!(wants_json(&headers("application/json")));
        assert!(wants_json(&headers("text/html, application/json;q=0.9")));
        assert!(wants_json(&headers("application/json ; charset=utf-8")));
        assert!(!wants_json(&headers("text/html")));
        assert!(!wants_json(&headers("*/*")));
        assert!(!wants_json(&headers("application/jsonx")));
        assert!(!wants_json(&headers("")));
        assert!(!wants_json(&HeaderMap::new()));
        let mut binary = HeaderMap::new();
        binary.insert(header::ACCEPT, header::HeaderValue::from_bytes(b"\xff\xfe").unwrap());
        assert!(!wants_json(&binary));
    }

    #[tokio::test]
    async fn success_body_carries_name_size_and_optional_note() {
        async fn body(r: Response) -> Value {
            let bytes = axum::body::to_bytes(r.into_body(), 1 << 20).await.unwrap();
            serde_json::from_slice(&bytes).unwrap()
        }
        assert_eq!(
            body(success("a.ipt", 5, None)).await,
            json!({"ok":true,"name":"a.ipt","size":5})
        );
        // Control characters and quotes are JSON-escaped by the encoder, not interpolated.
        let sent = body(success(HOSTILE, -1, Some("kept\n\"private\""))).await;
        assert_eq!(sent["name"], HOSTILE);
        assert_eq!(sent["note"], "kept\n\"private\"");
    }

    #[test]
    fn mb_never_reads_zero_and_survives_extremes() {
        assert_eq!(mb(0), "1 KB");
        assert_eq!(mb(-5), "1 KB");
        assert_eq!(mb(1), "1 KB");
        assert_eq!(mb(1536), "2 KB");
        assert_eq!(mb(1024 * 1024 / 10 - 1), "102 KB");
        assert_eq!(mb(1024 * 1024 / 10), "0.1 MB");
        assert_eq!(mb(1024 * 1024), "1.0 MB");
        assert_eq!(mb(500 * 1024 * 1024), "500.0 MB");
        assert!(mb(i64::MAX).ends_with(" MB"));
        assert_eq!(mb(i64::MIN), "1 KB");
    }

    #[test]
    fn status_pills_map_every_state_and_escape_unknown_ones() {
        for (status, tone, label) in [
            ("pass", "success", "✓ pass"),
            ("checked", "success", "✓ checked"),
            ("Done", "success", "✓ Done"),
            ("fail", "danger", "fail"),
            ("Failed", "danger", "Failed"),
            ("checking", "accent", "checking"),
            ("large", "accent", "checking"),
            ("public", "accent", "checking"),
            ("unpacking", "accent", "unpacking"),
            ("partial", "warning", "partial"),
            ("new", "neutral", "new"),
            ("", "neutral", ""),
        ] {
            assert_eq!(
                status_pill(status),
                format!("<span class=\"pill {tone}\">{label}</span>"),
                "{status}"
            );
        }
        let pill = status_pill(HOSTILE);
        assert_eq!(pill, format!("<span class=\"pill neutral\">{HOSTILE_ESCAPED}</span>"));
    }

    #[test]
    fn pair_pill_flags_only_an_incomplete_reference_on_a_pass() {
        let incomplete = json!({"status":"pass","metrics":{"reference_incomplete":1.0}});
        assert!(pair_status_pill(&incomplete).contains("Pass, reference incomplete"));
        for pair in [
            json!({"status":"pass","metrics":{"reference_incomplete":0.0}}),
            json!({"status":"pass","metrics":{"reference_incomplete":"1"}}),
            json!({"status":"pass"}),
        ] {
            assert_eq!(pair_status_pill(&pair), status_pill("pass"));
        }
        let failed = json!({"status":"fail","metrics":{"reference_incomplete":1.0}});
        assert_eq!(pair_status_pill(&failed), status_pill("fail"));
        assert_eq!(pair_status_pill(&json!({})), status_pill("new"));
        assert_eq!(pair_status_pill(&json!({"status":7})), status_pill("new"));
        let hostile = json!({"status":HOSTILE});
        assert!(!pair_status_pill(&hostile).contains("<script"));
        assert!(pair_status_pill(&hostile).contains(HOSTILE_ESCAPED));
    }

    #[test]
    fn times_are_escaped_and_an_empty_time_is_a_dash() {
        assert_eq!(time_html("", true), "—");
        let html = time_html("2026-12-07T10:00:00Z", false);
        assert!(html.contains("datetime=\"2026-12-07T10:00:00Z\""));
        assert!(html.contains("data-relative=\"false\""));
        assert!(html.contains(">2026-12-07</time>"));
        let hostile = time_html(HOSTILE, true);
        assert!(!hostile.contains("<script"));
        assert!(!hostile.contains("\"><"));
        assert_eq!(hostile.matches(HOSTILE_ESCAPED).count(), 3);
    }

    #[test]
    fn received_list_is_empty_or_one_row_per_item() {
        assert!(page(&[]).contains("Nothing sent yet"));
        let html = page(&[item(), item()]);
        assert_eq!(html.matches("<li>").count(), 2);
        assert!(html.contains("2 KB"));
        assert!(html.contains("2023-11-14T22:13:20Z"));
    }

    #[test]
    fn every_received_field_is_escaped() {
        let mut hostile = item();
        hostile.name = HOSTILE.into();
        hostile.program = Some(HOSTILE.into());
        hostile.progress_token = Some(HOSTILE.into());
        hostile.reason = Some(HOSTILE.into());
        hostile.status = HOSTILE.into();
        hostile.consent = HOSTILE.into();
        hostile.held = 1;
        let html = page(&[hostile]);
        assert_inert(&html);
        // name, program, token (in the link), reason.
        assert!(html.matches(HOSTILE_ESCAPED).count() >= 4);
        assert!(html.contains("data-consent=\"private\""));
        // An unknown status is shown as "checked", never echoed.
        assert!(html.contains("class=\"pill success\">✓ checked"));
    }

    #[test]
    fn received_row_shows_consent_status_and_notes() {
        let mut open = item();
        open.consent = "cc0".into();
        assert!(page(&[open.clone()]).contains("data-consent=\"cc0\">Public (CC0)"));
        // A file held by the privacy scan is never shown as public.
        let mut held = open.clone();
        held.held = 1;
        let html = page(&[held]);
        assert!(html.contains("data-consent=\"private\">Private"));
        assert!(html.contains(&esc(crate::web::privacy_note(Some(1)))));
        let mut capped = open.clone();
        capped.held = 2;
        assert!(page(&[capped]).contains(&esc(crate::web::privacy_note(Some(2)))));
        assert!(!page(&[open.clone()]).contains("privacy-note"));
        for (status, label) in [
            ("new", "received"),
            ("received", "received"),
            ("unknown", "received"),
            ("queued", "checking"),
            ("processing", "checking"),
            ("large", "checking"),
            ("fail", "failed"),
            ("failed", "failed"),
            ("pass", "checked"),
            ("partial", "checked"),
        ] {
            let mut row = item();
            row.status = status.into();
            assert!(page(&[row]).contains(&status_pill(label)), "{status}");
        }
        let mut left = item();
        left.left_out = 1;
        assert!(page(&[left.clone()]).contains("1 file left out"));
        left.left_out = 3;
        assert!(page(&[left]).contains("3 files left out"));
        let mut linked = item();
        linked.program = Some("Inventor".into());
        linked.progress_token = Some("abc123".into());
        let html = page(&[linked]);
        assert!(html.contains("Inventor · "));
        assert!(html.contains("/s/abc123\">View progress</a>"));
    }

    #[test]
    fn received_times_survive_extreme_timestamps() {
        for created in [0, -1, i64::MIN, i64::MAX, 253_402_300_800] {
            let mut row = item();
            row.created = created;
            row.size = i64::MIN;
            let html = page(&[row]);
            assert!(html.contains("<time datetime=\""), "{created}");
        }
        assert!(page(&[Received { created: 0, ..item() }]).contains("1970-01-01T00:00:00Z"));
        assert!(page(&[Received { created: -1, ..item() }]).contains("1969-12-31T23:59:59Z"));
    }

    #[test]
    fn page_escapes_message_and_both_action_urls() {
        let html = render(HOSTILE, HOSTILE, false, &[], Some(HOSTILE), "");
        assert_inert(&html);
        assert!(html.contains(&format!("<p role=\"status\">{HOSTILE_ESCAPED}</p>")));
        assert!(html.contains(&format!("data-files=\"{HOSTILE_ESCAPED}\"")));
        assert!(html.contains(&format!("data-bundle=\"{HOSTILE_ESCAPED}\"")));
        assert!(html.contains(&format!("action=\"{HOSTILE_ESCAPED}\"")));
        let plain = render("/f", "/b", false, &[], None, "");
        assert!(!plain.contains("<p role=\"status\">"));
    }

    #[test]
    fn page_differs_for_bearer_links_volunteers_and_one_time_reports() {
        let link = render("/f", "/b", false, &[], None, "<i id=\"offer\"></i>");
        assert!(link.contains("Send a design our way"));
        assert!(link.contains("data-drawings=\"false\""));
        assert!(link.contains("data-private-only=\"false\""));
        assert!(link.contains("This link is yours; keep it private."));
        assert!(link.contains("id=\"offer\""));
        assert!(link.contains("name=\"consent\" value=\"cc0\""));
        assert!(link.contains("<section id=\"received\">"));
        assert!(!link.contains("Booklet (PDF)"));
        assert!(!link.contains("name=\"model\""));
        let volunteer = render("/f", "/b", true, &[], None, "<i id=\"offer\"></i>");
        assert!(volunteer.contains("Your own files"));
        assert!(volunteer.contains("data-drawings=\"true\""));
        assert!(volunteer.contains("Booklet (PDF)"));
        assert!(volunteer.contains("/me/signout"));
        assert!(volunteer.contains("name=\"model\""));
        assert!(volunteer.contains(DXF_SETTINGS));
        assert!(!volunteer.contains("This link is yours"));
        assert!(!volunteer.contains("id=\"offer\""));
        // 1_700_000_000 is 2023-11-14 22:13:20 UTC.
        let report = render_report("/f", "/b", 1_700_000_000);
        assert!(report.contains("data-private-only=\"true\""));
        assert!(report.contains("It expires 2023-11-14 at 22:13 UTC."));
        assert!(report.contains("<input type=\"hidden\" name=\"consent\" value=\"private\">"));
        assert!(!report.contains("value=\"cc0\""));
        assert!(!report.contains("<section id=\"received\">"));
        assert!(!report.contains("This link is yours"));
        assert!(!report.contains("Booklet (PDF)"));
        // Out-of-range expiry still renders.
        for expires in [i64::MIN, -1, i64::MAX] {
            assert!(render_report("/f", "/b", expires).contains("It expires"));
        }
    }

    #[test]
    fn page_shell_title_and_offers_are_escaped() {
        let html = design_page(HOSTILE, "<nav></nav>", "<p>body</p>", "", false);
        assert_inert(&html);
        assert!(html.contains(&format!("<title>Dutchman CAD · {HOSTILE_ESCAPED}</title>")));
        assert!(html.contains("<main class=\"send-page\">"));
        assert!(html.contains("<nav></nav><"));
        assert!(design_page("x", "", "", "", true).contains("<main class=\"owner-page\">"));
        let gone = inactive(HOSTILE);
        assert_inert(&gone);
        assert!(gone.contains(&format!("<p>{HOSTILE_ESCAPED}</p>")));
        assert!(!gone.contains("Booklet (PDF)"));
        let offer = offer_html(HOSTILE, OfferState::Invite);
        assert_inert(&offer);
        assert!(offer.contains(&format!("action=\"{HOSTILE_ESCAPED}\"")));
        assert!(offer.contains("Become a fixture volunteer</button>"));
        for state in [OfferState::Requested, OfferState::Member] {
            let offer = offer_html("/volunteer", state);
            assert!(!offer.contains("<form"));
            assert!(offer.contains(&esc(state.message())));
        }
    }

    #[test]
    fn summary_adds_every_part_of_an_intake() {
        let part = |name: &str, size: i64| crate::pairs::File {
            name: name.into(),
            path: PathBuf::new(),
            ext: "ipt".into(),
            hash: String::new(),
            size,
            step_schema: None,
            head: Vec::new(),
        };
        let input = Intake {
            native: part("a.ipt", 1),
            step: Some(part("a.step", 10)),
            models: vec![part("m1", 100), part("m2", 1000)],
            sheets: vec![part("s", 10_000)],
            pdf: Some(part("a.pdf", 100_000)),
            companions: vec![part("c", 1_000_000)],
            force_private: false,
            report_id: None,
            temp: Temporary(PathBuf::from("/nonexistent/send-page-summary")),
            step_dropped: false,
            consent: "private".into(),
            note: String::new(),
            source_program: None,
            discord: None,
            discord_username: None,
            discord_display_name: None,
            operator: false,
        };
        assert_eq!(summary(&input), ("a.ipt".into(), 1_111_111));
    }

    #[test]
    fn receipts_report_current_status_and_reason_for_each_link_upload() {
        let dir = std::env::temp_dir().join(format!("send-page-{:032x}", rand::random::<u128>()));
        std::fs::create_dir(&dir).unwrap();
        let _cleanup = Temporary(dir.clone());
        let c = db::open(&dir.join("pairs.db")).unwrap();
        c.execute_batch(
            "INSERT INTO upload_links(id,token_hash,discord_user_id,username,created,expires)
                VALUES(1,x'01','1','u',1,9999999999),(2,x'02','2','v',1,9999999999);
            INSERT INTO upload_receipts(link_id,discord_user_id,file_name,size,kind,consent,created) VALUES
                (1,'11111111111111111','<b>x</b>.ipt',10,'file','cc0',100),
                (1,'11111111111111111','waiting.ipt',20,'file','private',200),
                (1,'11111111111111111','all.zip',30,'bundle','private',300),
                (2,'22222222222222222','other.ipt',40,'file','private',400);
            INSERT INTO pairs(link_id,discord_user_id,source,program,native_ext,native_sha256,native_size,native_name,created,updated,status,reason)
                VALUES(1,'11111111111111111','discord','Inventor','ipt','h',10,'<b>x</b>.ipt',100,100,'fail','bad <i>');",
        )
        .unwrap();
        let rows = received(&c, None, Some(1)).unwrap();
        let names: Vec<_> = rows.iter().map(|r| r.name.as_str()).collect();
        assert_eq!(names, ["all.zip", "waiting.ipt", "<b>x</b>.ipt"]);
        assert_eq!(rows[0].status, "received");
        assert_eq!(rows[1].status, "received");
        assert_eq!(rows[2].status, "fail");
        assert_eq!(rows[2].reason.as_deref(), Some("bad <i>"));
        assert_eq!(rows[2].consent, "cc0");
        assert_eq!(rows[2].size, 10);
        assert!(rows.iter().all(|r| r.held == 0 && r.left_out == 0));
        // Stored text is escaped when it reaches the page.
        let html = page(&rows);
        assert!(!html.contains("<b>x</b>"));
        assert!(html.contains("&lt;b&gt;x&lt;/b&gt;.ipt"));
        assert!(html.contains("bad &lt;i&gt;"));
        // Another link sees only its own receipts; an unknown one sees none.
        assert_eq!(received(&c, None, Some(2)).unwrap().len(), 1);
        assert!(received(&c, None, Some(99)).unwrap().is_empty());
        assert!(received(&c, Some(99), None).unwrap().is_empty());
    }
}
