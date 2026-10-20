//! Page shell, escaping and small formatting helpers.

pub fn esc(s: &str) -> String {
    let mut o = String::with_capacity(s.len());
    for ch in s.chars() {
        match ch {
            '&' => o.push_str("&amp;"),
            '<' => o.push_str("&lt;"),
            '>' => o.push_str("&gt;"),
            '"' => o.push_str("&quot;"),
            '\'' => o.push_str("&#39;"),
            c => o.push(c),
        }
    }
    o
}

/// Escaped text with line breaks kept.
pub fn esc_lines(s: &str) -> String {
    esc(s).replace('\n', "<br>")
}

/// Strip tags from a trusted booklet fragment (for plain-text contexts).
pub fn strip_tags(s: &str) -> String {
    let mut o = String::new();
    let mut inside = false;
    for ch in s.chars() {
        match ch {
            '<' => inside = true,
            '>' => inside = false,
            c if !inside => o.push(c),
            _ => {}
        }
    }
    o.replace("&amp;", "&").replace("&lt;", "<").replace("&gt;", ">").replace("&quot;", "\"")
}

pub fn ago(t: i64) -> String {
    let d = crate::db::now() - t;
    match d {
        i64::MIN..=59 => "just now".into(),
        60..=3599 => format!("{} min ago", d / 60),
        3600..=86_399 => format!("{} h ago", d / 3600),
        _ => format!("{} days ago", d / 86_400),
    }
}

/// UTC date as YYYY-MM-DD.
pub fn date(t: i64) -> String {
    let days = t.div_euclid(86_400);
    // Civil-from-days (Howard Hinnant's algorithm).
    let z = days + 719_468;
    let era = z.div_euclid(146_097);
    let doe = z - era * 146_097;
    let yoe = (doe - doe / 1460 + doe / 36_524 - doe / 146_096) / 365;
    let y = yoe + era * 400;
    let doy = doe - (365 * yoe + yoe / 4 - yoe / 100);
    let mp = (5 * doy + 2) / 153;
    let d = doy - (153 * mp + 2) / 5 + 1;
    let m = if mp < 10 { mp + 3 } else { mp - 9 };
    let y = if m <= 2 { y + 1 } else { y };
    format!("{y:04}-{m:02}-{d:02}")
}

const CSS: &str = r#"
:root{--bg:#f6f7f5;--panel:#fff;--fg:#1d2321;--muted:#5b6662;--line:#d9dfdb;--accent:#1f6f5c;--accent-soft:#e2efe9;
--warn:#8a5a00;--warn-soft:#fbf1dc;--bad:#a3341f;--bad-soft:#fbe5df;--body:"IBM Plex Sans",system-ui,sans-serif;--mono:"IBM Plex Mono",ui-monospace,monospace;--display:"Archivo",system-ui,sans-serif}
*{box-sizing:border-box}
body{margin:0;background:var(--bg);color:var(--fg);font-family:var(--body);font-size:16px;line-height:1.55}
.wrap{max-width:860px;margin:0 auto;padding:20px 16px 64px}
header.top{display:flex;justify-content:space-between;align-items:center;gap:12px;flex-wrap:wrap;border-bottom:1px solid var(--line);padding-bottom:10px;margin-bottom:18px}
header.top a{color:var(--accent);text-decoration:none;font-weight:600}
h1{font-family:var(--display);font-weight:800;font-size:1.8rem;line-height:1.15;margin:6px 0 10px}
h2{font-family:var(--display);font-weight:600;font-size:1.25rem;margin:28px 0 8px}
h3{font-size:1rem;margin:18px 0 6px;color:var(--accent)}
p{margin:8px 0;max-width:70ch}
a{color:var(--accent)}
.muted{color:var(--muted)}
.mono,code{font-family:var(--mono);font-size:.92em}
.panel{background:var(--panel);border:1px solid var(--line);border-radius:10px;padding:14px 16px;margin:12px 0}
.how{color:var(--muted);font-size:.95em}
.note{background:var(--warn-soft);border-left:3px solid var(--warn);padding:10px 14px;margin:12px 0;border-radius:0 8px 8px 0}
.ok{background:var(--accent-soft);border-left:3px solid var(--accent);padding:10px 14px;margin:12px 0;border-radius:0 8px 8px 0}
.bad{background:var(--bad-soft);border-left:3px solid var(--bad);padding:10px 14px;margin:12px 0;border-radius:0 8px 8px 0}
.do{font-size:1.1rem}
.do b{font-family:var(--mono)}
button,.btn{font:inherit;font-weight:600;background:var(--accent);color:#fff;border:0;border-radius:8px;padding:9px 16px;cursor:pointer;text-decoration:none;display:inline-block}
button.ghost,.btn.ghost{background:transparent;color:var(--accent);border:1px solid var(--accent)}
button:focus-visible,a:focus-visible,input:focus-visible,textarea:focus-visible,select:focus-visible{outline:2px solid var(--accent);outline-offset:2px}
input[type=text],textarea,select{font:inherit;width:100%;padding:8px 10px;border:1px solid var(--line);border-radius:8px;background:var(--panel);color:var(--fg)}
textarea{min-height:90px}
label{display:block;margin:10px 0 4px;font-weight:600}
.row{display:flex;gap:10px;flex-wrap:wrap;align-items:center;margin-top:12px}
.meter{height:8px;background:var(--line);border-radius:4px;overflow:hidden;margin:8px 0}
.meter i{display:block;height:100%;background:var(--accent)}
table{border-collapse:collapse;width:100%}
th,td{text-align:left;vertical-align:top;padding:7px 8px;border-bottom:1px solid var(--line)}
th{font-size:.75rem;text-transform:uppercase;letter-spacing:.05em;color:var(--muted);font-weight:500}
.tbl{overflow-x:auto;border:1px solid var(--line);border-radius:10px;background:var(--panel)}
.chips{display:flex;flex-wrap:wrap;gap:6px}
.chip{display:inline-block;border:1px solid var(--line);border-radius:999px;padding:2px 10px;font-size:.85rem;font-family:var(--mono);text-decoration:none;color:var(--fg);background:var(--panel)}
.chip.done{background:var(--accent-soft);border-color:var(--accent)}
.chip.attn{background:var(--bad-soft);border-color:var(--bad)}
.chip.skip{background:var(--warn-soft);border-color:var(--warn)}
.chip.unchecked{background:#eef2f6;border-color:#9aa8b6}
.chip.here{outline:2px solid var(--fg)}
.msg{border:1px solid var(--line);border-radius:10px;padding:10px 12px;margin:8px 0;background:var(--panel)}
.msg .who{font-size:.8rem;color:var(--muted);font-weight:600;text-transform:uppercase;letter-spacing:.04em}
.msg img{max-width:100%;border-radius:6px;margin-top:6px}
.figs{display:grid;grid-template-columns:repeat(auto-fit,minmax(280px,1fr));gap:12px;margin:12px 0}
.figs.one{grid-template-columns:1fr}
.figs{justify-items:start}
figure{margin:0;max-width:560px;width:100%;background:var(--panel);border:1px solid var(--line);border-radius:10px;padding:10px 12px}
figure svg{display:block;width:100%;height:auto}
figure svg text{font-family:var(--body);font-size:11px;fill:#1d2321}
figure svg text.b{font-weight:600}
figure svg text.w{fill:#8a5a00}
figure svg text.a{fill:#1f6f5c}
figcaption{font-size:.88rem;color:var(--muted);margin-top:6px}
figcaption b{color:var(--fg)}
.fig{font-family:var(--mono);font-size:.85em;color:var(--accent);white-space:nowrap}
.rules{display:grid;gap:10px;grid-template-columns:repeat(auto-fit,minmax(230px,1fr));margin:12px 0}
.rule{background:var(--panel);border:1px solid var(--line);border-radius:10px;padding:12px 14px}
.rule b{display:block;margin-bottom:2px}
details summary{cursor:pointer;color:var(--accent);font-weight:600}
.lede{font-size:1.08rem;max-width:62ch}
.steps3{display:grid;grid-template-columns:repeat(auto-fit,minmax(220px,1fr));gap:12px;margin:16px 0}
figure.art{max-width:none;display:flex;flex-direction:column}
figure.art svg{max-width:240px;margin:0 auto}
figure.art figcaption{color:#1d2321;font-size:.95rem}
figure.art figcaption b{display:block;font-size:1.02rem;margin-bottom:2px}
figure.art svg text.lbl{font-size:12px;fill:#1d2321}
figure.art svg text.acc{fill:#1f6f5c;font-weight:600;font-size:14px}
figure.art svg text.mono-t{font-family:var(--mono);font-size:11px;fill:#1d2321}
label.check{display:flex;gap:10px;align-items:flex-start;font-weight:400;margin:14px 0}
label.check input{margin-top:5px;width:18px;height:18px;flex:none;accent-color:var(--accent)}
ul{padding-left:1.2em;margin:6px 0}
.appcard{background:var(--panel);border:1px solid var(--line);border-radius:10px;padding:6px 16px 12px;margin:10px 0}
.appcard:has(input[type=checkbox]:checked){border-color:var(--accent)}
.appcard:has(input[type=checkbox]:not(:checked)) .appfields{display:none}
.appfields{padding-left:28px}
label.check.big{font-weight:600;font-size:1.1rem;margin:8px 0}
.rulebox{display:grid;gap:10px;margin:10px 0}
.rrow{display:grid;grid-template-columns:120px 1fr;gap:14px;align-items:start;background:var(--panel);border:1px solid var(--line);border-radius:10px;padding:12px 14px}
.rrow svg{width:120px;height:auto;background:#fff;border-radius:8px}
.rrow b{font-size:1.02rem}
.rrow p{margin:4px 0 0}
.rrow svg text{font-family:var(--mono);text-anchor:middle;fill:#1d2321}
.rrow svg text.g{font-size:11px;font-weight:600}
.rrow svg text.gs{font-size:8.5px;fill:#1f6f5c;font-family:var(--body);font-weight:600}
.rrow svg text.gw{font-size:13px;font-weight:600;fill:#fff}
@media (max-width:480px){.rrow{grid-template-columns:84px 1fr;gap:10px}.rrow svg{width:84px}}
@media (prefers-color-scheme:dark){:root:not([data-theme=light]){--bg:#141816;--panel:#1d2321;--fg:#e8ecea;--muted:#a3ada9;--line:#323a37;--accent:#5fbf9f;--accent-soft:#1f3a31;--warn:#e0b05a;--warn-soft:#3a2f1a;--bad:#f08a72;--bad-soft:#3d221c}
figure{background:#fff}figure figcaption{color:#5b6662}figure figcaption b{color:#1d2321}button,.btn{color:#0d1110}}
"#;

pub fn page(title: &str, top_right: &str, body: &str) -> String {
    format!(
        r#"<!doctype html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><meta name="robots" content="noindex,nofollow"><meta name="referrer" content="no-referrer"><title>{t}</title>
<link rel="stylesheet" href="https://fonts.googleapis.com/css2?family=IBM+Plex+Sans:wght@400;600&family=IBM+Plex+Mono:wght@400;500&family=Archivo:wght@600;800&display=swap">
<style>{CSS}</style></head><body><div class="wrap"><header class="top"><span><b>CAD Fixture Recipes</b> <span class="muted">· helpdesk</span></span><span>{top_right}</span></header>
{body}</div></body></html>"#,
        t = esc(title)
    )
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn escapes_and_dates() {
        assert_eq!(esc("<a href=\"x\">&'"), "&lt;a href=&quot;x&quot;&gt;&amp;&#39;");
        assert_eq!(date(0), "1970-01-01");
        assert_eq!(date(1_792_454_400), "2026-10-20");
        assert_eq!(strip_tags("a <b>b</b> &amp; c"), "a b & c");
    }
}
