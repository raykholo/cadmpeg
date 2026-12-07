//! Page shell, escaping, and small formatting helpers.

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
    o.replace("&amp;", "&")
        .replace("&lt;", "<")
        .replace("&gt;", ">")
        .replace("&quot;", "\"")
}

/// The file screen: steps, figure, and drop zone side by side, no scrolling on a wide monitor;
/// the file's questions under the drop zone.
const WIDE: &str = r#"
body.wide .wrap{max-width:none;padding:10px 22px 0}
body.wide header.top{margin-bottom:10px}
.stephead{display:flex;align-items:center;gap:14px;flex-wrap:wrap;margin-bottom:12px}
.stephead h1{margin:0;font-size:2rem}
.stephead .where{color:var(--muted)}
.stephead .spacer{flex:1}
.stephead form{display:inline}
.stepgrid{display:grid;grid-template-columns:minmax(340px,1.15fr) minmax(320px,1fr) minmax(320px,.95fr);gap:18px;height:calc(100vh - 118px);min-height:560px}
.stepgrid.nofig{grid-template-columns:minmax(380px,1.3fr) minmax(340px,1fr)}
.col{min-height:0;overflow:auto;display:flex;flex-direction:column;gap:12px}
.card2{background:var(--panel);border:1px solid var(--line);border-radius:12px;padding:16px 18px}
.goal{font-size:1.12rem;margin:0}
.bigsteps{list-style:none;counter-reset:st;padding:0;margin:4px 0 0}
.bigsteps li{counter-increment:st;position:relative;padding:8px 0 8px 46px;font-size:1.12rem;line-height:1.45;border-top:1px solid var(--line)}
.bigsteps li:first-child{border-top:0}
.bigsteps li::before{content:counter(st);position:absolute;left:0;top:7px;width:32px;height:32px;border-radius:50%;background:var(--accent);color:#fff;font-weight:700;display:flex;align-items:center;justify-content:center;font-size:1rem}
.bigsteps li.drop::before{background:var(--fg)}
.coords{font-size:.88rem;color:var(--muted);margin:0}
.figcol figure{max-width:none;flex:1 1 0;min-height:0;display:flex;flex-direction:column;margin:0}
.figcol figure svg{flex:1 1 0;min-height:0;width:100%;height:100%}
.dropcol{gap:10px;padding-bottom:62px}
.dropzone{flex:1 1 auto;min-height:220px;border:3px dashed #9aa8a2;border-radius:16px;background:var(--panel);display:flex;flex-direction:column;align-items:center;justify-content:center;gap:10px;text-align:center;padding:20px;transition:background .15s,border-color .15s}
.dropzone .big{font-size:1.35rem;font-weight:700}
.dropzone .name{font-family:var(--mono);font-variant-numeric:slashed-zero;font-size:1.5rem;font-weight:600}
.dropzone svg{width:64px;height:64px}
body.dragging .dropzone,.dropzone.over{border-color:var(--accent);background:var(--accent-soft)}
.dropzone.busy{border-style:solid;border-color:var(--accent)}
.dropzone .err{color:var(--bad);font-weight:600}
.dropzone.locked{border-style:solid;border-color:var(--line);background:#f0f2f1}
.dropzone.locked p{max-width:36ch;font-size:1.05rem}
.pick{font-size:.95rem}
.pick input{font-size:.9rem}
#dragveil{position:fixed;inset:0;background:rgba(31,111,92,.12);border:6px solid var(--accent);pointer-events:none;display:none;z-index:40}
body.dragging #dragveil{display:block}
.result{border-radius:12px;padding:12px 14px}
.result.ok{background:var(--accent-soft);border:2px solid var(--accent)}
.result.bad{background:var(--bad-soft);border:2px solid var(--bad)}
.result.neutral{background:var(--panel);border:2px solid var(--line)}
.result.note{background:var(--warn-soft);border:2px solid var(--warn)}
.result.redo{background:var(--redo-soft);border:2px solid var(--redo)}
.earlier{font-size:.88rem;margin:0}
.redo-panel{border-left:4px solid var(--redo)}
.redolist{margin:6px 0 10px;padding-left:22px}.redolist li{margin:6px 0}
.plan{list-style:none;margin:6px 0 4px;padding-left:0}.plan>li{margin:10px 0}.planrow{margin:6px 0}.planrow>b{display:inline-block;min-width:5.5em}
.result ul{margin:6px 0}
.btn.next{font-size:1.1rem;padding:12px 20px}
@media (max-width:1100px){.stepgrid,.stepgrid.nofig{grid-template-columns:minmax(0,1fr);height:auto}.col{overflow:visible}.figcol figure svg{height:auto}.dropzone{min-height:200px}}
.tocsections{display:flex;flex-direction:column;gap:18px}
.tocsec h3{margin:6px 0 8px;font-size:1.1rem;color:var(--fg)}
.tset{margin:6px 0}
.tset.root{background:var(--panel);border:1px solid var(--line);border-left:4px solid var(--accent);border-radius:10px;padding:8px 10px}
.tkids{margin:4px 0 0 10px;padding-left:12px;border-left:2px solid var(--line)}
.tkids .tset{padding-top:4px}
.thead{display:flex;gap:8px;align-items:baseline;flex-wrap:wrap}
.tid{font-family:var(--mono);font-variant-numeric:slashed-zero;color:var(--muted);font-size:.9rem}
.tag{font-size:.75rem;border:1px solid var(--line);border-radius:999px;padding:0 8px;color:var(--muted);background:var(--bg)}
.tfiles{display:flex;flex-direction:column;gap:2px;margin-top:4px}
.tfile{display:flex;gap:8px;align-items:center;text-decoration:none;color:var(--fg);padding:3px 8px;min-height:40px;border-radius:6px;border:1px solid transparent;min-width:0}
.tfile:hover{background:var(--accent-soft)}
.tfile::before{content:"";flex:none;width:11px;height:11px;border-radius:50%;border:1.5px solid var(--muted);background:transparent}
.tfile.done::before{background:var(--accent);border-color:var(--accent)}
.tfile.unchecked::before{background:#9aa8b6;border-color:#9aa8b6}
.tfile.attn::before{background:var(--bad);border-color:var(--bad)}
.tfile.skip::before{background:var(--warn);border-color:var(--warn)}
.tfile.redo::before{background:var(--redo);border-color:var(--redo)}
.tfile.locked{opacity:.45}
.tfile.locked::before{border-style:dashed}
.tfile.here{border-color:var(--fg);background:var(--accent-soft)}
.tfile .fid{font-family:var(--mono);font-variant-numeric:slashed-zero;font-weight:600;min-width:3.4em}
.tfile .tdesc{color:var(--muted);font-size:.88rem;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;min-width:0}
.tlegend{display:flex;flex-wrap:wrap;gap:4px 14px;margin:6px 0 12px}
.tlegend .tfile{padding:0;min-height:0}
.tlegend .fid{font-family:var(--body);font-weight:400;font-size:.88rem;min-width:0;color:var(--muted)}
#tocd{position:fixed;top:0;bottom:0;left:0;width:min(480px,94vw);background:var(--bg);box-shadow:8px 0 30px rgba(0,0,0,.2);z-index:60;overflow:auto;padding:14px 16px}
#tocd[hidden],#tocback[hidden]{display:none}
#tocd{overflow-x:hidden}
.tocsec,.tset,.tfiles,.tkids{min-width:0}
#tocback{position:fixed;inset:0;background:rgba(0,0,0,.25);z-index:55}
.tochead{display:flex;align-items:center;gap:12px;margin-bottom:6px}
.tochead b{flex:1;font-size:1.1rem}
.tochead button{padding:2px 10px;font-size:1.2rem}
#toc-open{padding:6px 12px}
#hw{position:fixed;right:20px;bottom:20px;z-index:50;font-size:15px}
#hw-btn{border-radius:999px;padding:12px 18px;box-shadow:0 6px 20px rgba(0,0,0,.18);position:relative}
#hw-btn .dot{position:absolute;top:-3px;right:-3px;width:14px;height:14px;border-radius:50%;background:var(--bad);border:2px solid #fff;display:none}
#hw.unread #hw-btn .dot{display:block}
#hw-panel{position:absolute;right:0;bottom:60px;width:380px;max-width:calc(100vw - 32px);height:min(600px,calc(100vh - 110px));background:var(--panel);border:1px solid var(--line);border-radius:14px;box-shadow:0 12px 40px rgba(0,0,0,.22);display:flex;flex-direction:column;overflow:hidden}
#hw-panel[hidden]{display:none}
.hw-head{display:flex;align-items:center;justify-content:space-between;padding:12px 14px;background:var(--accent);color:#fff}
.hw-head b{display:inline}
.hw-head small{opacity:.9}
.hw-head button{background:transparent;border:0;color:#fff;font-size:1.4rem;padding:0 6px;line-height:1}
#hw-thread{flex:1;overflow:auto;padding:10px 12px;display:flex;flex-direction:column;gap:6px}
#hw-thread .msg{margin:0;font-size:.95rem}
#hw-thread .msg img{max-height:160px;width:auto;max-width:100%;display:block}
#hw-thread .msg.me{background:var(--accent-soft);align-self:flex-end;max-width:90%}
#hw-thread .empty{color:var(--muted);font-size:.92rem}
#hw-form{border-top:1px solid var(--line);padding:10px 12px;display:flex;flex-direction:column;gap:8px}
#hw-text{min-height:64px;max-height:140px;resize:vertical}
#hw-drop{border:2px dashed var(--line);border-radius:10px;padding:8px;text-align:center;font-size:.85rem;color:var(--muted)}
#hw-drop.over{border-color:var(--accent);background:var(--accent-soft)}
#hw-drop.has{border-style:solid;border-color:var(--accent);color:var(--fg)}
#hw-form .row{margin:0;justify-content:space-between}
#hw-form .err{color:var(--bad);font-size:.88rem}
#hw.inline{position:static;z-index:auto;display:flex;flex-direction:column;gap:6px;font-size:inherit}
#hw.inline #hw-panel{position:static;width:auto;max-width:none;height:min(380px,50vh);box-shadow:none;border-radius:12px}
#hw.inline #hw-panel[hidden]{display:none}
#hw.inline .hw-head{display:none}
#hw.inline #hw-text{min-height:44px}
#hw.inline .hw-toggle{align-self:flex-start;background:transparent;border:0;border-radius:0;padding:4px 0;color:var(--accent);font-weight:600;box-shadow:none;position:relative}
.hw-toggle .dot{position:absolute;top:2px;right:-14px;width:10px;height:10px;border-radius:50%;background:var(--bad);display:none}
#hw.inline.unread .hw-toggle .dot{display:block}
#hw-drop{border:0;padding:0;text-align:left;font-size:.88rem}
#hw-drop .pick{display:inline}
#hw-drop.over{outline:2px dashed var(--accent);outline-offset:4px;background:transparent}
#hw-drop.has{color:var(--fg)}
.dz-actions{display:flex;gap:8px;align-items:center;justify-content:center}
.pick{font-weight:600;color:var(--accent);cursor:pointer;margin:0}
label.pick{display:inline-flex;align-items:center;min-height:40px}
.linkish{background:transparent;border:0;padding:0;color:var(--accent);font-weight:600;cursor:pointer;font-size:inherit}
#cad-note{width:min(420px,100%)}
.redo-line{margin:0 0 10px;padding:8px 12px;border-left:4px solid var(--redo);background:var(--redo-soft);border-radius:6px}
.redo-line .muted{font-size:.88rem}
.how-note{margin:8px 0 0;padding-top:8px;border-top:1px solid var(--line);font-size:.95rem;color:var(--muted)}
.how-note b{color:var(--fg)}
.expect-line{margin:8px 0 0;padding-top:8px;border-top:1px solid var(--line);font-size:.95rem}
.figcol .coords{margin-top:auto}
"#;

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
--warn:#8a5a00;--warn-soft:#fbf1dc;--redo:#6b3fa0;--redo-soft:#efe7f8;--bad:#a3341f;--bad-soft:#fbe5df;--body:"IBM Plex Sans",system-ui,sans-serif;--mono:"IBM Plex Mono",ui-monospace,"Cascadia Mono","DejaVu Sans Mono",Menlo,Consolas,monospace;--display:"Archivo",system-ui,sans-serif}
*{box-sizing:border-box}
body{margin:0;background:var(--bg);color:var(--fg);font-family:var(--body);font-size:16px;line-height:1.55}
.wrap{max-width:860px;margin:0 auto;padding:20px 16px 64px;overflow-wrap:break-word}
h1,h2,h3{overflow-wrap:anywhere}
footer.foot{margin-top:32px;padding:12px 0 8px;border-top:1px solid var(--line);color:var(--muted);font-size:.85rem}footer.foot a{color:var(--muted)}
header.top{display:flex;justify-content:space-between;align-items:center;gap:12px;flex-wrap:wrap;border-bottom:1px solid var(--line);padding-bottom:10px;margin-bottom:18px}
header.top a{color:var(--accent);text-decoration:none;font-weight:600;display:inline-flex;align-items:center;min-height:44px;padding:0 4px}
h1{font-family:var(--display);font-weight:800;font-size:1.8rem;line-height:1.15;margin:6px 0 10px}
h2{font-family:var(--display);font-weight:600;font-size:1.25rem;margin:28px 0 8px}
h3{font-size:1rem;margin:18px 0 6px;color:var(--accent)}
p{margin:8px 0;max-width:70ch}
a{color:var(--accent)}
.muted{color:var(--muted)}
.mono,code{font-family:var(--mono);font-variant-numeric:slashed-zero;font-size:.92em}
.panel{background:var(--panel);border:1px solid var(--line);border-radius:10px;padding:14px 16px;margin:12px 0}
.how{color:var(--muted);font-size:.95em}
.note{background:var(--warn-soft);border-left:3px solid var(--warn);padding:10px 14px;margin:12px 0;border-radius:0 8px 8px 0}
.ok{background:var(--accent-soft);border-left:3px solid var(--accent);padding:10px 14px;margin:12px 0;border-radius:0 8px 8px 0}
.bad{background:var(--bad-soft);border-left:3px solid var(--bad);padding:10px 14px;margin:12px 0;border-radius:0 8px 8px 0}
.do{font-size:1.1rem}
.do b{font-family:var(--mono);font-variant-numeric:slashed-zero}
button,.btn{font:inherit;font-weight:600;background:var(--accent);color:#fff;border:0;border-radius:8px;padding:9px 16px;min-height:40px;cursor:pointer;text-decoration:none;display:inline-block}
button.ghost,.btn.ghost{background:transparent;color:var(--accent);border:1px solid var(--accent);min-height:44px}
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
.chip{display:inline-block;border:1px solid var(--line);border-radius:999px;padding:2px 10px;font-size:.85rem;font-family:var(--mono);font-variant-numeric:slashed-zero;text-decoration:none;color:var(--fg);background:var(--panel)}
a.chip{display:inline-flex;align-items:center;min-height:40px;padding:2px 12px}
.chip.done{background:var(--accent-soft);border-color:var(--accent)}
.chip.attn{background:var(--bad-soft);border-color:var(--bad)}
.chip.skip{background:var(--warn-soft);border-color:var(--warn)}
.chip.notneeded{background:var(--panel);border-color:var(--muted);border-style:dotted;color:var(--muted)}
.chip.unchecked{background:#eef2f6;border-color:#9aa8b6}
.chip.here{outline:2px solid var(--fg)}
.chip.locked{opacity:.45;border-style:dashed}
.chip.redo{background:var(--redo-soft);border-color:var(--redo)}
.msg{border:1px solid var(--line);border-radius:10px;padding:10px 12px;margin:8px 0;background:var(--panel)}
.msg .who{font-size:.8rem;color:var(--muted);font-weight:600;text-transform:uppercase;letter-spacing:.04em}
.msg img{max-width:100%;border-radius:6px;margin-top:6px}
.figs{display:grid;grid-template-columns:repeat(auto-fit,minmax(280px,1fr));gap:12px;margin:12px 0}
.figs.one{grid-template-columns:1fr}
.figs{justify-items:start}
figure{margin:0;max-width:560px;width:100%;background:var(--panel);border:1px solid var(--line);border-radius:10px;padding:10px 12px}
figure svg{display:block;width:100%;height:auto}
figure svg text{font-family:var(--body);font-size:12px;fill:#1d2321}
figure svg text.b{font-weight:600}
figure svg text.w{fill:#8a5a00}
figure svg text.a{fill:#1f6f5c}
figcaption{font-size:.88rem;color:var(--muted);margin-top:6px}
figcaption b{color:var(--fg)}
.fig{font-family:var(--mono);font-variant-numeric:slashed-zero;font-size:.85em;color:var(--accent);white-space:nowrap}
.booklet{margin:6px 0 12px}
.prio-panel{border-left:5px solid var(--warn)}
.apphead{font-size:1.15rem}
.years{display:flex;flex-wrap:wrap;gap:6px 14px;margin:4px 0 10px}
.yearbox{margin:0;font-variant-numeric:tabular-nums}
.yeardetail[hidden]{display:none}
.capp{margin:14px 0 0}.capp h3{margin:0 0 8px;font-size:1.05rem}.capp h3 .muted{font-weight:400;font-size:.9rem;margin-left:6px}
.ctiles{display:grid;grid-template-columns:repeat(auto-fill,minmax(118px,1fr));gap:8px}
.ctile{border:1px solid var(--line);border-radius:10px;padding:8px 10px;background:var(--panel);display:flex;flex-direction:column;gap:3px;font-size:.88rem}
.ctile b{font-size:1rem;font-variant-numeric:tabular-nums}
.ctile.wanted{border-style:dashed;background:transparent;color:var(--muted)}
.ctile.mine,.capp.mine .cset{outline:2px solid var(--accent);outline-offset:-1px}
.cbar{display:block;height:6px;border-radius:3px;background:var(--line);overflow:hidden}.cbar i{display:block;height:100%;background:var(--accent)}
.cnum{font-size:.8rem;color:var(--muted)}
.cset{display:grid;grid-template-columns:70px 1fr 90px;align-items:center;gap:10px;padding:6px 10px;border:1px solid var(--line);border-radius:10px;margin:6px 0;background:var(--panel);font-size:.9rem}
.cset .clabel{font-weight:600}.cset .cnum{text-align:right}
.cnote{font-size:.88rem;color:var(--muted);margin:6px 0 0}
table.activity td.when{white-space:nowrap}
.kpis{display:grid;grid-template-columns:repeat(auto-fit,minmax(150px,1fr));gap:10px;margin:12px 0}
.kpi{background:var(--panel);border:1px solid var(--line);border-radius:12px;padding:12px 14px;display:flex;flex-direction:column}
.kpi b{font-family:var(--display);font-size:2rem;line-height:1.1}.kpi span{color:var(--muted);font-size:.9rem}
.kpi.hot{border-color:var(--accent);background:var(--accent-soft)}
.needs ul{margin:0;padding-left:0;list-style:none}.needs li{padding:6px 0;border-top:1px solid var(--line)}.needs li:first-child{border-top:0}
.vcards{display:grid;grid-template-columns:repeat(auto-fill,minmax(330px,1fr));gap:12px}
.vcard{background:var(--panel);border:1px solid var(--line);border-radius:12px;padding:12px 14px;display:flex;flex-direction:column;gap:6px}
.vcard.on{border-color:var(--accent);box-shadow:0 0 0 2px var(--accent-soft)}
.vhead{display:flex;align-items:center;gap:8px}.vhead b{font-size:1.08rem}.vstate{margin-left:auto;font-size:.85rem}
.dot{width:10px;height:10px;border-radius:50%;background:var(--line);flex:none}.dot.on{background:#2e9e62;box-shadow:0 0 0 3px #d4f0df}.dot.today{background:#d9a62e}.dot.away{background:#b9c2be}
.vstage{margin:0;font-size:.9rem;color:var(--muted)}
.vset{display:grid;grid-template-columns:120px 1fr auto;align-items:center;gap:8px;font-size:.88rem}.vapp{font-weight:600}
.vbadges{display:flex;flex-wrap:wrap;gap:6px}.vb{font-size:.78rem;padding:1px 8px;border-radius:999px;background:var(--line)}
.vb.chat,.vb.q{background:var(--warn-soft);color:var(--warn);font-weight:600}.vb.redo{background:var(--redo-soft)}.vb.attn{background:var(--bad-soft)}.vb.plain{background:transparent;border:1px solid var(--line)}
.vlast{margin:0;font-size:.85rem}
.ovcols{display:grid;grid-template-columns:minmax(0,3fr) minmax(0,2fr);gap:16px;align-items:start}
@media (max-width:1100px){.ovcols{grid-template-columns:1fr}}
.feed{list-style:none;margin:0;padding:0}.feed li{display:grid;grid-template-columns:62px 110px 92px 1fr;gap:8px;align-items:baseline;padding:5px 0;border-top:1px solid var(--line);font-size:.88rem}
.feed li:first-child{border-top:0}.feed time{color:var(--muted);font-variant-numeric:tabular-nums}.feed .ev{justify-self:start}
.tests{margin:10px 0}.tests summary{cursor:pointer;color:var(--muted)}
.ovtime{font-size:.8rem;margin-top:10px}
.ev{display:inline-block;padding:0 8px;border-radius:999px;font-size:.8rem;background:var(--line);white-space:nowrap}
.ev-upload{background:var(--accent-soft)}.ev-chat,.ev-question{background:var(--warn-soft)}.ev-reply,.ev-redo{background:var(--redo-soft)}.ev-sign-in,.ev-sign-out{background:#e8eef7}.ev-preview{background:transparent;border:1px dashed var(--line)}
.howlist{margin:6px 0;padding-left:22px}.howlist li{margin:6px 0}
.dropcol .dropzone.vcheck{border-style:solid;border-color:var(--warn);background:var(--warn-soft)}
.vcheck p{max-width:42ch}
.vform{display:flex;flex-wrap:wrap;gap:8px;align-items:end;justify-content:center}
.vform label{width:100%;text-align:center;margin:0}
.vform input{width:200px}
#ic{position:fixed;right:20px;bottom:20px;z-index:51;font-size:15px}
#ic-btn{border-radius:999px;padding:12px 18px;box-shadow:0 6px 20px rgba(0,0,0,.18);background:var(--redo);border-color:var(--redo)}
.ic-badge{display:inline-block;min-width:20px;padding:0 6px;margin-left:6px;border-radius:999px;background:var(--bad);color:#fff;font-size:.8rem;line-height:20px;text-align:center}
.ic-badge[hidden]{display:none}
#ic-panel{position:absolute;right:0;bottom:60px;width:400px;max-width:calc(100vw - 32px);height:min(620px,calc(100vh - 110px));background:var(--panel);border:1px solid var(--line);border-radius:14px;box-shadow:0 12px 40px rgba(0,0,0,.22);display:flex;flex-direction:column;overflow:hidden}
#ic-panel[hidden]{display:none}
.ic-head{display:flex;align-items:center;justify-content:space-between;gap:8px;padding:12px 14px;background:var(--redo);color:#fff}
.ic-head b{display:inline}.ic-head small{opacity:.9}
.ic-head button{background:transparent;border:0;color:#fff;font-size:1.4rem;padding:0 6px;line-height:1}
.ic-head button.ic-notify{font-size:.8rem;border:1px solid rgba(255,255,255,.7);border-radius:999px;padding:3px 10px;margin-right:4px}
#ic-list,.ic-thread{flex:1;overflow:auto;padding:10px 12px;display:flex;flex-direction:column;gap:8px}
.ic-thread{max-width:760px;overflow:visible}
.ic-msg{max-width:85%;padding:8px 11px;border-radius:12px;background:var(--redo-soft);align-self:flex-start;overflow-wrap:anywhere}
.ic-msg.me{align-self:flex-end;background:#e2efe9}
.ic-msg ul{margin:4px 0;padding-left:18px}.ic-msg code{font-family:var(--mono);font-variant-numeric:slashed-zero;font-size:.9em;background:rgba(0,0,0,.06);padding:0 3px;border-radius:3px}
.ic-meta{font-size:.75rem;color:var(--muted);margin-top:3px}.ic-file{margin-top:4px;font-size:.9rem}
.ic-note{margin:0 12px;font-size:.85rem;color:var(--warn)}
#ic-form{border-top:1px solid var(--line);padding:8px 10px;display:flex;flex-direction:column;gap:6px}
#ic-form textarea{width:100%;min-height:64px;resize:vertical}
.ic-row{display:flex;align-items:center;gap:8px}.ic-row button{margin-left:auto}
.ic-attach{margin:0;font-weight:600;color:var(--accent);cursor:pointer}.ic-err{color:var(--bad);font-size:.85rem}
#ic-fname{font-size:.8rem;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;max-width:140px}
.only{display:inline-block;font-size:.8rem;font-weight:600;color:var(--accent);border:1px solid var(--accent);border-radius:4px;padding:0 6px;margin-right:6px;white-space:nowrap}
.step-label,.prio{display:inline-block;font-size:.8rem;font-weight:600;color:#fff;background:var(--warn);border-radius:4px;padding:0 6px;margin-right:6px;white-space:nowrap}
.step-label{color:var(--muted);background:var(--bg);border:1px solid var(--line)}
.plan>li.current{border-left:3px solid var(--accent);padding-left:8px}
.plan>li.done>b{color:var(--accent)}
.tfile{flex-wrap:wrap}
.drawing{font-size:.9rem}
.drawing a,.chips>a:not(.chip),p.booklet a,p.linkrow a{display:inline-flex;align-items:center;justify-content:center;min-height:40px;min-width:40px}
.tfiles>.drawing{margin:0 8px 6px}

.rules{display:grid;gap:10px;grid-template-columns:repeat(auto-fit,minmax(230px,1fr));margin:12px 0}
.rule{background:var(--panel);border:1px solid var(--line);border-radius:10px;padding:12px 14px}
.rule b{display:block;margin-bottom:2px}
details summary{cursor:pointer;color:var(--accent);font-weight:600;padding:8px 0}
.lede{font-size:1.08rem}
.landing p{max-width:none}
.steps3{display:grid;grid-template-columns:repeat(auto-fit,minmax(220px,1fr));gap:12px;margin:16px 0}
figure.art{max-width:none;display:flex;flex-direction:column}
figure.art svg{max-width:240px;margin:0 auto}
figure.art figcaption{color:#1d2321;font-size:.95rem}
figure.art figcaption b{display:block;font-size:1.02rem;margin-bottom:2px}
figure.art svg text.lbl{font-size:12px;fill:#1d2321}
figure.art svg text.acc{fill:#1f6f5c;font-weight:600;font-size:14px}
figure.art svg text.mono-t{font-family:var(--mono);font-variant-numeric:slashed-zero;font-size:12px;fill:#1d2321}
label.check{display:flex;gap:10px;align-items:flex-start;font-weight:400;margin:14px 0;min-height:44px}
label.check input{margin-top:5px;width:18px;height:18px;flex:none;accent-color:var(--accent)}
ul{padding-left:1.2em;margin:6px 0}
.appcard{background:var(--panel);border:1px solid var(--line);border-radius:10px;padding:6px 16px 12px;margin:10px 0}
.appcard:has(input[type=checkbox]:checked){border-color:var(--accent)}
.appcard:not(.yearcard):has(input[type=checkbox]:not(:checked)) .appfields{display:none}
.yearcard:not(:has(input[data-year]:checked)) .appfields{display:none}
.appfields{padding-left:28px}
label.check.big{font-weight:600;font-size:1.1rem;margin:8px 0}
.rulebox{display:grid;gap:10px;margin:10px 0}
.rrow{display:grid;grid-template-columns:120px 1fr;gap:14px;align-items:start;background:var(--panel);border:1px solid var(--line);border-radius:10px;padding:12px 14px}
.rrow svg{width:120px;height:auto;background:#fff;border-radius:8px}
.rrow b{font-size:1.02rem}
.rrow p{margin:4px 0 0}
.rrow svg text{font-family:var(--mono);font-variant-numeric:slashed-zero;text-anchor:middle;fill:#1d2321}
.rrow svg text.g{font-size:12px;font-weight:600}
.rrow svg text.gs{font-size:12px;fill:#1f6f5c;font-family:var(--body);font-weight:600}
.rrow svg text.gw{font-size:13px;font-weight:600;fill:#fff}
@media (max-width:480px){.rrow{grid-template-columns:84px 1fr;gap:10px}.rrow svg{width:84px}}
@media (prefers-color-scheme:dark){:root:not([data-theme=light]){--bg:#141816;--panel:#1d2321;--fg:#e8ecea;--muted:#a3ada9;--line:#323a37;--accent:#5fbf9f;--accent-soft:#1f3a31;--warn:#e0b05a;--warn-soft:#3a2f1a;--bad:#f08a72;--bad-soft:#3d221c}
figure{background:#fff}figure figcaption{color:#5b6662}figure figcaption b{color:#1d2321}button,.btn{color:#0d1110}}
"#;

pub fn page(title: &str, top_right: &str, body: &str) -> String {
    page_with(title, top_right, body, false)
}

/// `wide` pages use the whole window (the file screens on a big monitor).
pub fn page_with(title: &str, top_right: &str, body: &str, wide: bool) -> String {
    page_full(title, "", top_right, body, wide)
}

/// A page with extra tags in its head (the front page's social preview).
pub fn page_full(title: &str, head: &str, top_right: &str, body: &str, wide: bool) -> String {
    page_shell(title, head, top_right, body, wide, true, false)
}

/// Private progress cards use the portal tokens with system fonts and no external assets.
pub fn progress_page(body: &str) -> String {
    page_shell("Your file in Dutchman", "<style>.progress-card{max-width:760px;margin:auto;overflow-wrap:anywhere}.progress-preview{max-width:100%;max-height:320px;object-fit:contain}.progress-steps li{padding:10px 0}progress{width:100%;accent-color:var(--accent)}.progress-card table{width:100%;table-layout:fixed}.progress-card td{overflow-wrap:anywhere}</style>", "", body, false, false, false)
}

/// Public builder entry pages use local system fonts and concise consent text.
pub fn fixture_page(title: &str, head: &str, top_right: &str, body: &str) -> String {
    page_shell(title, head, top_right, body, false, false, true)
}

/// Our fonts are served by the portal itself (`/assets/fonts/`, files in `assets/fonts/`): no
/// request to a font CDN, so nothing renders late behind a third party and no visitor address
/// leaves for one. `font-display:swap` shows text at once in the fallback face. The Plex Sans
/// and Archivo files are variable fonts, one file for all the weights the pages use.
pub const FONT_HEAD: &str = r#"<link rel="preload" href="/assets/fonts/plex-sans-v23-latin.woff2" as="font" type="font/woff2" crossorigin><style>@font-face{font-family:"IBM Plex Sans";font-style:normal;font-weight:100 700;font-display:swap;src:url(/assets/fonts/plex-sans-v23-latin.woff2) format("woff2")}@font-face{font-family:"IBM Plex Mono";font-style:normal;font-weight:400;font-display:swap;src:url(/assets/fonts/plex-mono-v23-400-latin.woff2) format("woff2")}@font-face{font-family:"IBM Plex Mono";font-style:normal;font-weight:500;font-display:swap;src:url(/assets/fonts/plex-mono-v23-500-latin.woff2) format("woff2")}@font-face{font-family:"Archivo";font-style:normal;font-weight:100 900;font-display:swap;src:url(/assets/fonts/archivo-v25-latin.woff2) format("woff2")}</style>"#;

/// The favicon tags every page carries; the files are served by the routes in web.rs.
pub const ICON_TAGS: &str = r#"<link rel="icon" href="/favicon.ico" sizes="any"><link rel="icon" href="/favicon.svg" type="image/svg+xml"><link rel="icon" href="/favicon-32.png" type="image/png" sizes="32x32"><link rel="apple-touch-icon" href="/apple-touch-icon.png">"#;

/// Style recipe IDs in rendered text, including booklet fragments and escaped user text.
/// Tags/attributes and raw-text elements are copied verbatim; SVG text uses tspan.
pub fn recipe_text(html: &str) -> String {
    let re = regex::Regex::new(r"[ADEFMNOPSWX][0-9]{2}[a-z]?").unwrap();
    let classes = regex::Regex::new(r#"class=["']([^"']*)["']"#).unwrap();
    let mut out = String::with_capacity(html.len());
    let mut stack: Vec<(String, bool)> = Vec::new();
    let mut rest = html;
    while !rest.is_empty() {
        if let Some((name, _)) = stack.last().filter(|(n, _)| matches!(n.as_str(), "script" | "style" | "textarea" | "title")) {
            let close = format!("</{name}");
            if !rest.starts_with(&close) {
                let end = rest.find(&close).unwrap_or(rest.len());
                out.push_str(&rest[..end]);
                rest = &rest[end..];
                continue;
            }
        }
        if rest.starts_with('<') {
            let mut quote = None;
            let end = rest.char_indices().skip(1).find_map(|(i, c)| {
                if let Some(q) = quote { if c == q { quote = None; } }
                else if c == '\'' || c == '"' { quote = Some(c); }
                else if c == '>' { return Some(i + 1); }
                None
            }).unwrap_or(rest.len());
            let tag = &rest[..end];
            let closing = tag.starts_with("</");
            let name = tag.trim_start_matches('<').trim_start_matches('/').split(|c: char| !c.is_ascii_alphanumeric()).next().unwrap_or("").to_ascii_lowercase();
            if closing {
                if let Some(i) = stack.iter().rposition(|(n, _)| n == &name) { stack.truncate(i); }
            } else if !name.is_empty() && !tag.ends_with("/>") && !matches!(name.as_str(), "br"|"hr"|"img"|"input"|"meta"|"link"|"source"|"wbr") {
                let styled = name == "code" || classes.captures(tag).is_some_and(|c| {
                    c[1].split_whitespace().any(|class| matches!(class,
                        "mono" | "mono-t" | "id" | "fid" | "tid" | "chip" | "rl-id" | "pchip" | "fig"))
                });
                stack.push((name, styled));
            }
            out.push_str(tag);
            rest = &rest[end..];
        } else {
            let end = rest.find('<').unwrap_or(rest.len());
            let text = &rest[..end];
            if stack.iter().any(|(n, styled)| *styled || matches!(n.as_str(), "script"|"style"|"title"|"textarea"|"option")) {
                out.push_str(text);
            } else {
                let svg = stack.iter().any(|(n, _)| n == "svg");
                let tag = if svg { "tspan" } else { "span" };
                out.push_str(&re.replace_all(text, |c: &regex::Captures<'_>| {
                    let m = c.get(0).unwrap();
                    if text[..m.start()].chars().next_back().is_some_and(char::is_alphanumeric)
                        || text[m.end()..].chars().next().is_some_and(char::is_alphanumeric) {
                        m.as_str().to_string()
                    } else {
                        format!("<{tag} class=\"mono\">{}</{tag}>", m.as_str())
                    }
                }));
            }
            rest = &rest[end..];
        }
    }
    out
}

fn page_shell(
    title: &str,
    head: &str,
    top_right: &str,
    body: &str,
    wide: bool,
    self_hosted_fonts: bool,
    fixture_home: bool,
) -> String {
    let body = recipe_text(body);
    let top_right = recipe_text(top_right);
    let fonts = if self_hosted_fonts { FONT_HEAD } else { "" };
    let recipe_footer = if fixture_home {
        ""
    } else {
        r#"<br>Recipes: Dutchman CAD fixture recipes, © Dutchman contributors, <a href="https://creativecommons.org/licenses/by/4.0/">CC BY 4.0</a> · Files you send stay private; CC0 1.0 only if you tick the public dedication"#
    };
    format!(
        r#"<!doctype html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><meta name="robots" content="noindex,nofollow"><meta name="referrer" content="no-referrer"><title>{t}</title>{icons}{head}
{fonts}
<script>{upload_js}</script><style>{CSS}{WIDE}</style></head><body class="{cls}"><div class="wrap"><header class="top"><span><b>CAD Fixture Recipes</b> <span class="muted">· portal</span></span><span>{top_right}</span></header>
{body}<footer class="foot">Fixtures, part of <a href="https://github.com/dutchman-cad">Dutchman CAD</a> · <a href="https://github.com/dutchman-cad/fixtures">About the project</a> · <a href="https://discord.gg/yTcseBEdeu">Discord</a>{recipe_footer}</footer></div></body></html>"#,
        upload_js = include_str!("upload.js"),
        t = esc(title),
        icons = ICON_TAGS,
        cls = if wide { "wide" } else { "" }
    )
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn recipe_ids_are_styled_only_in_visible_text() {
        let html = r#"<h1>O01a and P18a</h1><p>S01 starts at O01a.step</p><a href="/recipes/O01a">O01a</a><code>O01a</code><span class="mono">P18a</span><script>if (x < 2) show('O01a')</script>"#;
        let shown = recipe_text(html);
        assert!(shown.contains(r#"<h1><span class="mono">O01a</span> and <span class="mono">P18a</span></h1>"#));
        assert!(shown.contains(r#"href="/recipes/O01a""#));
        assert!(shown.contains("<script>if (x < 2) show('O01a')</script>"));
        assert!(!shown.contains(r#"<code><span"#));
        assert_eq!(recipe_text(r#"<a class="chip done">O01a</a>"#), r#"<a class="chip done">O01a</a>"#);
        assert_eq!(recipe_text(&shown), shown);
        assert!(recipe_text("<svg><text>O01a</text></svg>").contains(r#"<tspan class="mono">O01a</tspan>"#));
    }

    #[test]
    fn escapes_and_dates() {
        assert_eq!(
            esc("<a href=\"x\">&'"),
            "&lt;a href=&quot;x&quot;&gt;&amp;&#39;"
        );
        assert_eq!(date(0), "1970-01-01");
        assert_eq!(date(1_792_454_400), "2026-10-20");
        assert_eq!(strip_tags("a <b>b</b> &amp; c"), "a b & c");
        assert!(page("t", "", "").contains("https://github.com/dutchman-cad/fixtures"));
    }
}
