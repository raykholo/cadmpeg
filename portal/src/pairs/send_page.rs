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
