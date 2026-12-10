//! The public Recipes section: `/recipes` lists every recipe in the booklet with a small status per
//! program, and `/recipes/{id}` shows one recipe with its twins, the numbers a correct file has, a
//! status table per twin and the CC0 files people have released for it.
//!
//! Everything here is read-only and built from public inputs only: the booklet (`recipes.html`), the
//! expected values (`expect.json`), the builders' `capability.json` lists, the reference drawings, and
//! the published scoreboard folder (`score.json`, `public-files.json`, `files/`). A volunteer's own
//! upload, the private database and the numbers-only private results never become a link.

use super::Content;
use super::{builder_root, AppError, AppState};
use super::{header, scoreboard, Html, IntoResponse, Path, Response, St, State, StatusCode, R};
use crate::booklet::Recipe;
use crate::check::Expect;
use crate::html::{esc, fixture_page, strip_tags};
use crate::steps::{App, Kind};
use std::collections::{HashMap, HashSet};
use std::path::PathBuf;
use std::sync::Arc;

// ---------- programs ----------

/// One CAD program as the scoreboard and the builders know it.
struct Program {
    key: &'static str,
    label: &'static str,
    /// Short name for the small status chips on the index.
    short: &'static str,
}

/// The scoreboard's order. FreeCAD has a builder and N recipes but is not a volunteer flow (`Kind`).
const PROGRAMS: [Program; 10] = [
    Program {
        key: "inventor",
        label: "Inventor",
        short: "Inv",
    },
    Program {
        key: "fusion",
        label: "Fusion",
        short: "Fus",
    },
    Program {
        key: "solidworks",
        label: "SolidWorks",
        short: "SW",
    },
    Program {
        key: "creo",
        label: "Creo",
        short: "Creo",
    },
    Program {
        key: "catia",
        label: "CATIA",
        short: "CATIA",
    },
    Program {
        key: "nx",
        label: "NX",
        short: "NX",
    },
    Program {
        key: "solidedge",
        label: "Solid Edge",
        short: "SE",
    },
    Program {
        key: "alibre",
        label: "Alibre Design",
        short: "Alibre",
    },
    Program {
        key: "onshape",
        label: "Onshape",
        short: "Onshape",
    },
    Program {
        key: "freecad",
        label: "FreeCAD",
        short: "FC",
    },
];

/// "Alibre Design" and "Solid Edge" in `score.json` are `alibre` and `solidedge` everywhere else.
pub(super) fn program_key(name: &str) -> Option<&'static str> {
    let n: String = name
        .chars()
        .filter(|c| c.is_ascii_alphanumeric())
        .map(|c| c.to_ascii_lowercase())
        .collect();
    let n = if n == "alibredesign" {
        "alibre"
    } else {
        n.as_str()
    };
    PROGRAMS.iter().find(|p| p.key == n).map(|p| p.key)
}

fn family_title(group: char) -> &'static str {
    match group {
        'P' => "Parts",
        'X' => "Feature history",
        'E' => "Extents and operations",
        'S' => "Sheet metal",
        'A' => "Assemblies",
        'D' => "Drawings",
        'F' => "Fusion",
        'W' => "Curves",
        'N' => "FreeCAD",
        'O' => "Onshape",
        'M' => "CAM",
        _ => "Other",
    }
}

// ---------- inputs ----------

/// How far a result on the scoreboard got. Best first, so `min` picks the best.
#[derive(Clone, Copy, PartialEq, Eq, PartialOrd, Ord, Debug)]
pub(super) enum Grade {
    Full,
    Partial,
    Geometry,
    Failing,
    Awaiting,
}

impl Grade {
    pub(super) fn from_status(s: &str) -> Grade {
        match s.trim().to_ascii_lowercase().as_str() {
            "full history" => Grade::Full,
            "partial history" => Grade::Partial,
            "geometry only" => Grade::Geometry,
            "failing" => Grade::Failing,
            _ => Grade::Awaiting,
        }
    }

    pub(super) fn label(self) -> &'static str {
        match self {
            Grade::Full => "full",
            Grade::Partial => "partial",
            Grade::Geometry => "geometry only",
            Grade::Failing => "failing",
            Grade::Awaiting => "awaiting a reader",
        }
    }

    fn class(self) -> &'static str {
        match self {
            Grade::Full => "g-full",
            Grade::Partial => "g-partial",
            Grade::Geometry => "g-geometry",
            Grade::Failing => "g-failing",
            Grade::Awaiting => "g-wait",
        }
    }
}

/// One entry of a builder's `capability.json`.
struct Cap {
    scripted: bool,
    why_not: String,
    visible_only: bool,
    min_version: Option<u64>,
}

/// What the published scoreboard says. Public rows and the numbers-only private results both count
/// toward a grade; nothing but the grade and a count is kept of either.
#[derive(Default)]
struct Score {
    /// (file id, program key) -> the grade of each result.
    grades: HashMap<(String, &'static str), Vec<Grade>>,
    /// File id -> the programs the scoreboard lists for it.
    programs_of: HashMap<String, Vec<&'static str>>,
    generated: String,
}

/// A CC0 file listed in the published `public-files.json`.
struct PublicFile {
    name: String,
    app: String,
    bytes: u64,
    verdict: String,
}

struct Data {
    /// The booklet and the expected values, as the rest of the portal reads them.
    content: Arc<Content>,
    /// Program key -> file id -> capability, for each program whose list could be read.
    caps: HashMap<&'static str, HashMap<String, Cap>>,
    score: Score,
    /// Twin id -> released CC0 files.
    files: HashMap<String, Vec<PublicFile>>,
    /// Ids that have a reference drawing PNG, and ids with a scoreboard render of our own recipe.
    drawings: HashSet<String>,
    renders: HashSet<String>,
}

/// The scoreboard's publication folder, if it is a real folder (never a link to somewhere else).
fn public_root(st: &AppState) -> Option<PathBuf> {
    let root = st.data_dir.join("scoreboard");
    if !std::fs::symlink_metadata(&root).ok()?.is_dir() {
        return None;
    }
    std::fs::canonicalize(root).ok()
}

/// A file inside the publication folder, read only if it really lives there.
fn read_public(root: &std::path::Path, rel: &str) -> Option<Vec<u8>> {
    let file = std::fs::canonicalize(root.join(rel)).ok()?;
    if !file.starts_with(root) || !std::fs::metadata(&file).ok()?.is_file() {
        return None;
    }
    std::fs::read(file).ok()
}

fn png_ids(dir: &std::path::Path) -> HashSet<String> {
    std::fs::read_dir(dir)
        .into_iter()
        .flatten()
        .filter_map(|e| e.ok()?.file_name().into_string().ok())
        .filter_map(|n| n.strip_suffix(".png").map(str::to_string))
        .filter(|id| is_file_id(id))
        .collect()
}

fn is_file_id(id: &str) -> bool {
    let b = id.as_bytes();
    b.len() == 4
        && b[0].is_ascii_uppercase()
        && b[1].is_ascii_digit()
        && b[2].is_ascii_digit()
        && b[3].is_ascii_lowercase()
}

fn is_recipe_id(id: &str) -> bool {
    let b = id.as_bytes();
    b.len() == 3 && b[0].is_ascii_uppercase() && b[1].is_ascii_digit() && b[2].is_ascii_digit()
}

impl Data {
    fn load(st: &AppState) -> Result<Data, AppError> {
        let content = st.content();
        let booklet_dir = st
            .booklet_path
            .parent()
            .map(|p| p.to_path_buf())
            .unwrap_or_default();

        let mut caps = HashMap::new();
        if let Ok(root) = builder_root(st) {
            for p in &PROGRAMS {
                let Ok(text) = std::fs::read_to_string(root.join(p.key).join("capability.json"))
                else {
                    continue;
                };
                if let Some(list) = parse_caps(&text) {
                    caps.insert(p.key, list);
                }
            }
        }

        let root = public_root(st);
        let mut score = Score::default();
        let mut files = HashMap::new();
        let mut renders = HashSet::new();
        if let Some(root) = &root {
            if let Some(bytes) = read_public(root, "score.json") {
                score = parse_score(&bytes);
            }
            if let Some(bytes) = read_public(root, "public-files.json") {
                files = parse_public_files(root, &bytes);
            }
            renders = png_ids(&root.join("designs").join("recipes"));
        }
        Ok(Data {
            content,
            caps,
            score,
            files,
            drawings: png_ids(&booklet_dir.join("drawings")),
            renders,
        })
    }
}

fn parse_caps(text: &str) -> Option<HashMap<String, Cap>> {
    let v: serde_json::Value = serde_json::from_str(text).ok()?;
    let map = v.as_object()?;
    Some(
        map.iter()
            .filter_map(|(id, c)| {
                let c = c.as_object()?;
                Some((
                    id.clone(),
                    Cap {
                        scripted: c.get("scripted")?.as_bool()?,
                        why_not: c
                            .get("why_not")
                            .and_then(|w| w.as_str())
                            .unwrap_or_default()
                            .to_string(),
                        visible_only: c
                            .get("visible_only")
                            .and_then(|w| w.as_bool())
                            .unwrap_or(false),
                        min_version: c.get("min_version").and_then(|w| w.as_u64()),
                    },
                ))
            })
            .collect(),
    )
}

/// Only grades and counts are taken from `rows` and `private_results`; nothing else in them is read.
fn parse_score(bytes: &[u8]) -> Score {
    let mut score = Score::default();
    let Ok(v) = serde_json::from_slice::<serde_json::Value>(bytes) else {
        return score;
    };
    score.generated = v
        .get("generated_at")
        .and_then(|g| g.as_str())
        .unwrap_or_default()
        .chars()
        .take(10)
        .collect();
    for list in ["rows", "private_results"] {
        for row in v.get(list).and_then(|r| r.as_array()).into_iter().flatten() {
            let (Some(id), Some(program), Some(status)) = (
                row.get("recipe").and_then(|x| x.as_str()),
                row.get("program")
                    .and_then(|x| x.as_str())
                    .and_then(program_key),
                row.get("status").and_then(|x| x.as_str()),
            ) else {
                continue;
            };
            if is_file_id(id) {
                score
                    .grades
                    .entry((id.to_string(), program))
                    .or_default()
                    .push(Grade::from_status(status));
            }
        }
    }
    for r in v
        .get("recipes")
        .and_then(|r| r.as_array())
        .into_iter()
        .flatten()
    {
        let Some(id) = r.get("id").and_then(|x| x.as_str()) else {
            continue;
        };
        let programs = r
            .get("programs")
            .and_then(|p| p.as_array())
            .into_iter()
            .flatten()
            .filter_map(|p| program_key(p.as_str()?))
            .collect();
        score.programs_of.insert(id.to_string(), programs);
    }
    score
}

/// The released files, from `public-files.json` only: CC0 consent, a plain published name, and the
/// file really present in the publication folder.
fn parse_public_files(root: &std::path::Path, bytes: &[u8]) -> HashMap<String, Vec<PublicFile>> {
    let mut out: HashMap<String, Vec<PublicFile>> = HashMap::new();
    let Ok(v) = serde_json::from_slice::<serde_json::Value>(bytes) else {
        return out;
    };
    for f in v
        .get("files")
        .and_then(|f| f.as_array())
        .into_iter()
        .flatten()
    {
        let text = |k: &str| f.get(k).and_then(|x| x.as_str()).unwrap_or_default();
        let (name, id) = (text("file"), text("recipe"));
        if text("consent") != "cc0"
            || !is_file_id(id)
            || !scoreboard::is_released_file(&format!("files/{name}"))
        {
            continue;
        }
        let on_disk = std::fs::canonicalize(root.join("files").join(name))
            .ok()
            .filter(|p| p.starts_with(root))
            .and_then(|p| std::fs::metadata(p).ok())
            .is_some_and(|m| m.is_file());
        if !on_disk {
            continue;
        }
        out.entry(id.to_string()).or_default().push(PublicFile {
            name: name.to_string(),
            app: text("app").to_string(),
            bytes: f.get("bytes").and_then(|b| b.as_u64()).unwrap_or(0),
            verdict: text("verdict").to_string(),
        });
    }
    for list in out.values_mut() {
        list.sort_by(|a, b| a.name.cmp(&b.name));
    }
    out
}

// ---------- status ----------

#[derive(Clone, Copy, PartialEq, Eq, Debug)]
enum Mark {
    /// The program's builder scripts this file.
    Built,
    NotScripted,
    /// The booklet says this program skips the file.
    NotNeeded,
    /// Scripted, but only with the CAD window visible.
    VisibleWindow,
    NotInProgram,
}

impl Mark {
    fn label(self) -> &'static str {
        match self {
            Mark::Built => "built",
            Mark::NotScripted => "not scripted",
            Mark::NotNeeded => "not needed",
            Mark::VisibleWindow => "needs a visible window",
            Mark::NotInProgram => "not in this program",
        }
    }

    fn class(self) -> &'static str {
        match self {
            Mark::Built => "m-built",
            Mark::NotScripted => "m-todo",
            Mark::NotNeeded => "m-skip",
            Mark::VisibleWindow => "m-window",
            Mark::NotInProgram => "m-none",
        }
    }
}

struct Cell {
    mark: Mark,
    reason: String,
    best: Option<Grade>,
    results: usize,
}

impl Data {
    /// The twin's letters in order, the base file `a` first.
    fn file_ids(r: &Recipe) -> Vec<(char, String)> {
        std::iter::once('a')
            .chain(r.twins.iter().map(|t| t.letter))
            .map(|l| (l, format!("{}{l}", r.id)))
            .collect()
    }

    /// Whether the booklet has this program make the recipe at all.
    fn makes(&self, p: &Program, r: &Recipe, id: &str) -> bool {
        match Kind::from_key(p.key) {
            Some(kind) => App { kind, year: None }.makes(r),
            None => {
                r.group == 'N'
                    || self.caps.get(p.key).is_some_and(|c| c.contains_key(id))
                    || self
                        .score
                        .programs_of
                        .get(id)
                        .is_some_and(|l| l.contains(&p.key))
            }
        }
    }

    fn cell(&self, r: &Recipe, letter: char, id: &str, p: &Program) -> Cell {
        let grades = self.score.grades.get(&(id.to_string(), p.key));
        let best = grades.and_then(|g| g.iter().min().copied());
        let results = grades.map_or(0, Vec::len);
        let done = |mark: Mark, reason: String| Cell {
            mark,
            reason,
            best,
            results,
        };
        let skipped = r
            .twins
            .iter()
            .any(|t| t.letter == letter && t.skipped.iter().any(|a| a == p.key));
        let made = self.makes(p, r, id);
        if skipped && made {
            let note = self
                .content
                .booklet
                .skip_notes
                .get(&(p.key.to_string(), id.to_string()))
                .cloned()
                .unwrap_or_else(|| format!("The booklet says to skip {id} in {}.", p.label));
            return done(Mark::NotNeeded, note);
        }
        let has_file =
            Kind::from_key(p.key).is_none_or(|kind| App { kind, year: None }.has_file(r, id));
        if (!made || !has_file) && results == 0 {
            return done(
                Mark::NotInProgram,
                format!("The booklet does not mark {id} for {}.", p.label),
            );
        }
        match self.caps.get(p.key) {
            Some(list) => match list.get(id) {
                Some(c) if c.scripted && c.visible_only => done(
                    Mark::VisibleWindow,
                    if c.why_not.is_empty() {
                        "The builder runs this one only while the CAD window is visible.".into()
                    } else {
                        c.why_not.clone()
                    },
                ),
                Some(c) if c.scripted => done(
                    Mark::Built,
                    c.min_version
                        .map(|v| format!("Needs {} {v} or newer.", p.label))
                        .unwrap_or_default(),
                ),
                Some(c) => done(
                    Mark::NotScripted,
                    if c.why_not.is_empty() {
                        "The builder does not script this file yet.".into()
                    } else {
                        c.why_not.clone()
                    },
                ),
                None => done(
                    Mark::NotScripted,
                    "The builder does not list this file yet.".into(),
                ),
            },
            None => done(
                Mark::NotScripted,
                format!(
                    "There is no Fixture Builder for {} yet; make it by hand from the booklet.",
                    p.label
                ),
            ),
        }
    }
}

// ---------- shared HTML ----------

const STYLES: &str = r#"<style>
.wrap:has(.recipes){max-width:1120px}
.recipes{overflow-wrap:break-word}
header.top>span:last-child{display:flex;gap:18px;flex-wrap:wrap}
.recipes table.status th[scope=row]{text-transform:none;letter-spacing:0;font-size:.92rem;font-weight:600;color:inherit;white-space:nowrap}
.recipes table.status .why{display:block;margin-top:4px;color:var(--muted);font-size:.85rem}
.recipes h1{font-size:clamp(2rem,5vw,3rem);letter-spacing:-.03em;margin:4px 0 8px}
.recipes .lede{font-size:1.1rem;max-width:62ch}
.recipes nav.crumbs{display:flex;flex-wrap:wrap;gap:6px 18px;margin:0 0 6px;font-size:.95rem}
.recipes nav.crumbs a{display:inline-flex;align-items:center;min-height:40px}
.recipes .tools{display:flex;flex-wrap:wrap;gap:10px 18px;align-items:center;margin:14px 0 4px}
.recipes .search{flex:1 1 280px;max-width:520px}
.recipes .search input{font:inherit;width:100%;padding:10px 12px;border:1px solid var(--line);border-radius:8px;background:var(--panel);color:var(--fg)}
.recipes .count{color:var(--muted);font-size:.9rem}
.recipes .legend{display:flex;flex-wrap:wrap;gap:6px 14px;font-size:.85rem;color:var(--muted);margin:6px 0 0}
.recipes section.fam{margin:26px 0}
.recipes section.fam h2{margin:0 0 10px;font-size:1.3rem}
.recipes ul.rlist{list-style:none;margin:0;padding:0;display:grid;grid-template-columns:repeat(auto-fill,minmax(480px,1fr));gap:10px}
.recipes li.rl{display:flex;flex-direction:column;gap:8px;background:var(--panel);border:1px solid var(--line);border-radius:10px;padding:10px 12px;min-width:0}
.recipes li.rl[hidden],.recipes section.fam[hidden]{display:none}
.recipes a.rl-main{display:grid;grid-template-columns:72px 1fr;gap:12px;align-items:center;color:inherit;text-decoration:none}
.recipes a.rl-main:hover .rl-title{text-decoration:underline}
.recipes .rl-thumb{width:72px;height:54px;background:#fff;border:1px solid var(--line);border-radius:6px;display:flex;align-items:center;justify-content:center;overflow:hidden}
.recipes .rl-thumb img{max-width:100%;max-height:100%;object-fit:contain}
.recipes .rl-id{font-family:var(--mono);font-variant-numeric:slashed-zero;font-weight:600;color:var(--accent)}
.recipes .rl-title{display:block}
.recipes .rl-meta{color:var(--muted);font-size:.85rem}
.recipes .chips{display:flex;flex-wrap:wrap;gap:5px}
.recipes .pchip{display:inline-block;border:1px solid var(--line);border-radius:999px;padding:1px 9px;font-size:.78rem;font-family:var(--mono);font-variant-numeric:slashed-zero;background:var(--panel);color:var(--fg);white-space:nowrap}
.recipes .pchip.s-full{background:var(--accent-soft);border-color:var(--accent)}
.recipes .pchip.s-some{background:var(--warn-soft);border-color:var(--warn)}
.recipes .pchip.s-bad{background:var(--bad-soft);border-color:var(--bad)}
.recipes .pchip.s-todo{border-style:solid}
.recipes .pchip.s-na{border-style:dotted;color:var(--muted)}
.recipes .panel h3{margin:0 0 6px;color:var(--fg);font-size:1.15rem}
.recipes .panel h3 .mono{color:var(--accent)}
.recipes .twin-grid{display:grid;grid-template-columns:minmax(0,1.2fr) minmax(0,1fr);gap:8px 22px}
.recipes .twin-grid h4{margin:12px 0 4px;font-size:.78rem;text-transform:uppercase;letter-spacing:.05em;color:var(--muted);font-weight:600}
.recipes .refimg{font-family:var(--mono);font-variant-numeric:slashed-zero;display:block;min-height:40px;max-width:100%;height:auto;background:#fff;border:1px solid var(--line);border-radius:8px}
.recipes ul.expect{margin:4px 0;padding-left:1.2em}
.recipes table.status{font-size:.92rem}
.recipes table.status td,.recipes table.status th{padding:6px 8px}
.recipes .mark{display:inline-flex;align-items:center;justify-content:center;min-height:40px;min-width:40px;border-radius:999px;padding:0 12px;font-size:.82rem;border:1px solid var(--line);white-space:nowrap;text-decoration:none}
.recipes .m-built{background:var(--accent-soft);border-color:var(--accent)}
.recipes .m-todo{background:var(--warn-soft);border-color:var(--warn)}
.recipes .m-window{background:var(--redo-soft);border-color:var(--redo)}
.recipes .m-skip{border-style:dotted}
.recipes .m-none{color:var(--muted);border-style:dashed}
.recipes .g-full{color:var(--accent);font-weight:600}
.recipes .g-partial{color:var(--warn);font-weight:600}
.recipes .g-geometry{color:var(--warn)}
.recipes .g-failing{color:var(--bad);font-weight:600}
.recipes .g-wait{color:var(--muted)}
.recipes .dl{display:flex;flex-wrap:wrap;gap:8px;margin:6px 0}
.recipes .dl a{display:inline-flex;align-items:center;min-height:40px;border:1px solid var(--accent);border-radius:8px;padding:4px 10px;text-decoration:none;font-size:.9rem}
.recipes details.toolrows{margin:8px 0}
.recipes summary{padding:8px 0;min-height:40px}
.recipes details.toolrows .tbl{margin-top:8px}
.recipes .sr{position:absolute;left:-9999px}
@media (max-width:720px){
.recipes ul.rlist{grid-template-columns:minmax(0,1fr)}
.recipes .twin-grid{grid-template-columns:minmax(0,1fr)}
.recipes a.rl-main{grid-template-columns:56px minmax(0,1fr)}
.recipes ul.expect li{overflow-wrap:anywhere}
.recipes .rl-thumb{width:56px;height:44px}
}
</style>"#;

fn top_right() -> &'static str {
    r#"<a href="/recipes">Recipes</a><a href="/builders/">Fixture Builders</a><a href="/scoreboard">Progress scoreboard</a>"#
}

fn page(title: &str, body: &str, script: &str) -> Response {
    let html = fixture_page(
        title,
        STYLES,
        top_right(),
        &format!("<main class=\"recipes\">{body}</main>{script}"),
    );
    ([(header::CACHE_CONTROL, "no-cache")], Html(html)).into_response()
}

/// A recipe's one-line name: the booklet's first sentence, without tags.
fn short_title(html: &str) -> String {
    let text = strip_tags(html)
        .split_whitespace()
        .collect::<Vec<_>>()
        .join(" ");
    let cut = text.find(". ").map(|i| i + 1).unwrap_or(text.len());
    let first = &text[..cut];
    if first.chars().count() > 110 {
        let head: String = first.chars().take(107).collect();
        format!("{}…", head.trim_end())
    } else {
        first.to_string()
    }
}

// ---------- index ----------

pub(super) async fn index(State(st): St) -> R {
    let d = Data::load(&st)?;
    let b = &d.content.booklet;
    let mut groups: Vec<(char, Vec<&Recipe>)> = Vec::new();
    for r in &b.recipes {
        match groups.iter_mut().find(|g| g.0 == r.group) {
            Some(g) => g.1.push(r),
            None => groups.push((r.group, vec![r])),
        }
    }
    let total = b.recipes.len();
    let mut sections = String::new();
    for (group, recipes) in &groups {
        let mut items = String::new();
        for r in recipes {
            items.push_str(&row(&d, r));
        }
        sections.push_str(&format!(
            r#"<section class="fam" id="fam-{group}"><h2>{group} · {title} <span class="muted">({n})</span></h2><ul class="rlist">{items}</ul></section>"#,
            title = esc(family_title(*group)),
            n = recipes.len(),
        ));
    }
    let scoreboard_note = if d.score.generated.is_empty() {
        String::new()
    } else {
        format!(" Results as of {}.", esc(&d.score.generated))
    };
    let body = format!(
        r##"<nav class="crumbs"><a href="/">Home</a><a href="/scoreboard">Progress scoreboard</a><a href="/booklet.pdf">Booklet v{ver} (PDF)</a></nav>
<h1>Recipes</h1>
<p class="lede">Every standard test part in the booklet (v{ver}), what a correct file measures, and how far each CAD program has got with it.{scoreboard_note} Open a recipe for its steps, its numbers and the public CC0 files.</p>
<div class="tools"><form class="search" id="rsearch" role="search" onsubmit="return false" hidden><label class="sr" for="rq">Search recipes</label><input id="rq" type="search" placeholder="Search: P04, fillet, sheet metal…" autocomplete="off"></form><span class="count" id="rcount" aria-live="polite">{total} recipes</span></div>
<p class="legend"><span>Chips show files with a scoreboard result out of files the program makes.</span><span class="pchip s-full">all full</span><span class="pchip s-some">some results</span><span class="pchip s-bad">failing</span><span class="pchip s-todo">not run yet</span><span class="pchip s-na">no builder</span></p>
{sections}
<p class="muted" id="rnone" hidden>No recipe matches that search.</p>"##,
        ver = esc(&b.version),
    );
    Ok(page("Recipes · CAD Fixture Recipes", &body, SEARCH_JS))
}

const SEARCH_JS: &str = r#"<script>
(function(){
var form=document.getElementById('rsearch'),box=document.getElementById('rq');
if(!form||!box||!document.querySelectorAll)return;
form.hidden=false;
var rows=[].slice.call(document.querySelectorAll('li.rl')),secs=[].slice.call(document.querySelectorAll('section.fam')),
count=document.getElementById('rcount'),none=document.getElementById('rnone'),total=rows.length;
function run(){
var words=box.value.toLowerCase().split(/\s+/).filter(Boolean),shown=0;
rows.forEach(function(r){var q=r.getAttribute('data-q'),ok=words.every(function(w){return q.indexOf(w)>=0});r.hidden=!ok;if(ok)shown++;});
secs.forEach(function(s){s.hidden=!s.querySelector('li.rl:not([hidden])');});
count.textContent=words.length?shown+' of '+total+' recipes':total+' recipes';
none.hidden=shown>0;
}
box.addEventListener('input',run);
try{var q=new URLSearchParams(location.search).get('q');if(q){box.value=q;run();}}catch(e){}
})();
</script>"#;

/// One recipe in the index: thumbnail, name, and a small chip per program.
fn row(d: &Data, r: &Recipe) -> String {
    let title = short_title(&r.make_html);
    let ids = Data::file_ids(r);
    let base = format!("{}a", r.id);
    let thumb = if d.drawings.contains(&base) {
        format!(r#"<img src="/drawings/{base}.png" alt="" loading="lazy" width="72" height="54">"#)
    } else if d.renders.contains(&base) {
        format!(
            r#"<img src="/scoreboard/designs/recipes/{base}.png" alt="" loading="lazy" width="72" height="54">"#
        )
    } else {
        String::new()
    };
    let mut search = format!("{} {} {}", r.id, title, family_title(r.group));
    for (_, id) in &ids {
        search.push(' ');
        search.push_str(id);
    }
    for t in &r.twins {
        search.push(' ');
        search.push_str(&strip_tags(&t.html));
    }
    let mut chips = String::new();
    for p in &PROGRAMS {
        let cells: Vec<Cell> = ids.iter().map(|(l, id)| d.cell(r, *l, id, p)).collect();
        let counted: Vec<&Cell> = cells
            .iter()
            .filter(|c| !matches!(c.mark, Mark::NotInProgram | Mark::NotNeeded))
            .collect();
        if counted.is_empty() {
            continue;
        }
        let with: Vec<Grade> = counted.iter().filter_map(|c| c.best).collect();
        let scripted = counted
            .iter()
            .filter(|c| matches!(c.mark, Mark::Built | Mark::VisibleWindow))
            .count();
        let class = if with.is_empty() {
            if scripted > 0 {
                "s-todo"
            } else {
                "s-na"
            }
        } else if with.len() == counted.len() && with.iter().all(|g| *g == Grade::Full) {
            "s-full"
        } else if with.iter().all(|g| matches!(g, Grade::Failing)) {
            "s-bad"
        } else {
            "s-some"
        };
        let tip = format!(
            "{}: {} of {} files have a result; the builder can script {}.",
            p.label,
            with.len(),
            counted.len(),
            scripted
        );
        chips.push_str(&format!(
            r#"<span class="pchip {class}" title="{tip}" aria-label="{tip}">{} {}/{}</span>"#,
            esc(p.short),
            with.len(),
            counted.len(),
            tip = esc(&tip),
        ));
    }
    let files = ids.len();
    format!(
        r#"<li class="rl" data-q="{q}"><a class="rl-main" href="/recipes/{id}"><span class="rl-thumb">{thumb}</span><span><span class="rl-title"><span class="rl-id">{id}</span> {title}</span><span class="rl-meta">{files} file{s}{prio}</span></span></a><div class="chips">{chips}</div></li>"#,
        q = esc(&search.to_lowercase()),
        id = esc(&r.id),
        title = esc(&title),
        s = if files == 1 { "" } else { "s" },
        prio = if r.priority { " · high priority" } else { "" },
    )
}

// ---------- one recipe ----------

pub(super) async fn recipe(State(st): St, Path(id): Path<String>) -> R {
    let missing = || {
        AppError(
            StatusCode::NOT_FOUND,
            "There is no recipe with that ID. See the list of recipes.".into(),
        )
    };
    let id = st.content().booklet.typed_id(&id).into_owned();
    if is_file_id(&id) {
        // A twin lives on its recipe's page.
        let (recipe_id, letter) = id.split_at(3);
        let b = st.content();
        let r = b.booklet.recipe(recipe_id).ok_or_else(missing)?;
        let letter = letter.chars().next().unwrap_or('a');
        if letter != 'a' && !r.twins.iter().any(|t| t.letter == letter) {
            return Err(missing());
        }
        let to = format!("/recipes/{recipe_id}#{id}");
        return Ok(axum::response::Redirect::to(&to).into_response());
    }
    if !is_recipe_id(&id) {
        return Err(missing());
    }
    let d = Data::load(&st)?;
    let r = d.content.booklet.recipe(&id).ok_or_else(missing)?;
    Ok(recipe_page(&d, r))
}

fn recipe_page(d: &Data, r: &Recipe) -> Response {
    let b = &d.content.booklet;
    let ids = Data::file_ids(r);
    let title = short_title(&r.make_html);

    let mut badges = String::new();
    if r.priority {
        badges.push_str(r#"<span class="prio">High priority</span>"#);
    }
    if let Some(only) = &r.only {
        badges.push_str(&format!(r#"<span class="only">{} only</span>"#, esc(only)));
    }
    if r.rev > 1 {
        badges.push_str(&format!(
            r#"<span class="muted">recipe revision {} · </span>"#,
            r.rev
        ));
    }

    // The recipe itself: what to make and how, then the figures it points to.
    let mut figs: Vec<u32> = r.figs.clone();
    for t in &r.twins {
        for f in &t.figs {
            if !figs.contains(f) {
                figs.push(*f);
            }
        }
    }
    let figures: String = figs
        .iter()
        .filter_map(|n| b.figures.get(n))
        .map(String::as_str)
        .collect();
    let how = if r.how_html.is_empty() {
        String::new()
    } else {
        format!(r#"<h2>How</h2><p class="how">{}</p>"#, r.how_html)
    };
    let figure_block = if figures.is_empty() {
        String::new()
    } else {
        format!(r#"<div class="figs">{}{figures}</div>"#, b.fig_defs)
    };

    let mut twins_html = String::new();
    for (letter, id) in &ids {
        twins_html.push_str(&twin_block(d, r, *letter, id));
    }

    let tools = tool_rows(d, r);
    let id = &r.id;
    let body = format!(
        r##"<nav class="crumbs"><a href="/recipes">← All recipes</a><a href="/booklet.pdf">Booklet v{ver} (PDF)</a><a href="/scoreboard/#{id}a">Scoreboard</a></nav>
<h1><span class="mono">{id}</span> {title}</h1>
<p>{badges}<span class="muted">Booklet v{ver}</span></p>
<h2>What to make</h2>
<p>{make}</p>
{how}
{figure_block}
<h2>The files</h2>
<p class="muted">Every file starts from <span class="mono">{id}a</span>. Each twin changes one thing.</p>
{twins_html}
{tools}
<p class="muted">This page and the <a href="/booklet.pdf">Booklet v{ver} (PDF)</a> are made from the same source.</p>"##,
        title = esc(&title),
        ver = esc(&b.version),
        make = r.make_html,
    );
    page(&format!("{id} · Recipes"), &body, NUMBER_JS)
}

const NUMBER_JS: &str = r#"<script>
(function(){
try{[].slice.call(document.querySelectorAll('.num[data-n]')).forEach(function(e){
var n=parseFloat(e.getAttribute('data-n'));
if(isFinite(n))e.textContent=n.toLocaleString(undefined,{maximumFractionDigits:3});
});}catch(e){}
})();
</script>"#;

/// A number the page shows as written; the browser re-formats it for its own locale.
fn num(v: f64) -> String {
    let s = format!("{v:.3}");
    let s = s.trim_end_matches('0').trim_end_matches('.');
    let s = if s == "-0" || s.is_empty() { "0" } else { s };
    format!(
        r#"<span class="num" data-n="{s}">{}</span>"#,
        s.replace('-', "−")
    )
}

fn join_words(mut parts: Vec<String>) -> String {
    match parts.len() {
        0 => String::new(),
        1 => parts.remove(0),
        2 => parts.join(" and "),
        _ => {
            let last = parts.pop().unwrap_or_default();
            format!("{}, and {last}", parts.join(", "))
        }
    }
}

/// What a correct file measures, in plain sentences (HTML: the numbers are marked for the browser).
pub(super) fn expected_words(e: Option<&Expect>) -> Vec<String> {
    let Some(e) = e else {
        return vec![];
    };
    let mut out = Vec::new();
    if let Some(v) = e.volume {
        out.push(format!("Its volume is {} cubic millimeters (mm³).", num(v)));
    }
    if let Some(bb) = &e.bbox {
        let axes: Vec<String> = ["x", "y", "z"]
            .iter()
            .enumerate()
            .filter_map(|(i, a)| match (bb[0][i], bb[1][i]) {
                (Some(lo), Some(hi)) => Some(format!("{a} from {} to {}", num(lo), num(hi))),
                (None, Some(hi)) => Some(format!("{a} up to {}", num(hi))),
                (Some(lo), None) => Some(format!("{a} from {}", num(lo))),
                (None, None) => None,
            })
            .collect();
        if !axes.is_empty() {
            out.push(format!(
                "It reaches {} (mm, from the origin).",
                axes.join("; ")
            ));
        }
    }
    if let Some(s) = e.size {
        out.push(format!(
            "It measures {} × {} × {} mm along X, Y and Z.",
            num(s[0]),
            num(s[1]),
            num(s[2])
        ));
    }
    if let Some([l, w]) = e.flat {
        out.push(format!(
            "Its flat pattern measures {} × {} mm.",
            num(l),
            num(w)
        ));
    }
    if let Some(sheet) = &e.solidworks_sheet {
        let mut parts = Vec::new();
        for (label, value, unit) in [
            ("thickness", sheet.thickness, " mm"),
            ("bend radius", sheet.bend_radius, " mm"),
            ("K-factor", sheet.k_factor, ""),
        ] {
            if let Some(v) = value {
                parts.push(format!("{label} {}{unit}", num(v)));
            }
        }
        if !parts.is_empty() {
            out.push(format!("Sheet settings: {}.", join_words(parts)));
        }
    }
    if let Some(s) = e.solidworks_size {
        out.push(format!(
            "In SolidWorks the part starts turned, so it measures {} × {} × {} mm along X, Y and Z.",
            num(s[0]),
            num(s[1]),
            num(s[2])
        ));
    }
    if let Some(v) = e.solidworks_volume {
        let why = e
            .solidworks_why
            .as_deref()
            .map(|w| format!(" {}", esc(w)))
            .unwrap_or_default();
        out.push(format!(
            "In SolidWorks the volume is {} mm³ (its own kernel answer).{why}",
            num(v)
        ));
    }
    if let Some(m) = &e.manual {
        out.push(format!("A person checks this by hand: {}", esc(m)));
    }
    for h in &e.hints {
        out.push(format!("Common mix-up: {}", esc(&h.text)));
    }
    out
}

fn human_bytes(n: u64) -> String {
    if n >= 1_000_000 {
        format!("{:.1} MB", n as f64 / 1_000_000.0)
    } else {
        format!("{} kB", n.div_ceil(1000))
    }
}

fn twin_block(d: &Data, r: &Recipe, letter: char, id: &str) -> String {
    let text = if letter == 'a' {
        "The base file: the recipe above, as written.".to_string()
    } else {
        r.twins
            .iter()
            .find(|t| t.letter == letter)
            .map(|t| t.html.clone())
            .unwrap_or_default()
    };
    let words = expected_words(d.content.expect.get(id));
    let expected = if words.is_empty() {
        r#"<p class="muted">No numbers are fixed for this file; a person checks it against the steps.</p>"#
            .to_string()
    } else {
        format!(
            r#"<ul class="expect">{}</ul>"#,
            words
                .iter()
                .map(|w| format!("<li>{w}</li>"))
                .collect::<String>()
        )
    };
    let drawing = if d.drawings.contains(id) {
        format!(
            r#"<h4>Reference drawing</h4><p><a href="/drawings/{id}.png"><img class="refimg" src="/drawings/{id}.png" alt="Reference drawing of {id}" loading="lazy"></a></p>"#
        )
    } else {
        String::new()
    };
    // A volunteer's remade drawing (FH_DATA/drawings/volunteer/list.json), credited to the handle they chose.
    let volunteer = super::volunteer_drawing_links(id);
    let drawing = if volunteer.is_empty() {
        drawing
    } else {
        format!("{drawing}<p>{volunteer}</p>")
    };

    let mut rows = String::new();
    for p in &PROGRAMS {
        let c = d.cell(r, letter, id, p);
        let link = format!("/scoreboard/#{id}");
        let result = match c.best {
            Some(g) => format!(
                r#"<a class="{}" href="{link}">{}</a>{}"#,
                g.class(),
                g.label(),
                if c.results > 1 {
                    format!(" <span class=\"muted\">({} results)</span>", c.results)
                } else {
                    String::new()
                }
            ),
            None => r#"<span class="muted">none yet</span>"#.to_string(),
        };
        rows.push_str(&format!(
            r#"<tr><th scope="row"><a href="{link}">{label}</a></th><td><a class="mark {cls}" href="{link}">{mark}</a>{reason}</td><td>{result}</td></tr>"#,
            label = esc(p.label),
            cls = c.mark.class(),
            mark = c.mark.label(),
            reason = if c.reason.is_empty() {
                String::new()
            } else {
                format!(r#"<span class="why">{}</span>"#, esc(&c.reason))
            },
        ));
    }
    let downloads = downloads_block(d, id);
    format!(
        r##"<article class="panel" id="{id}"><h3><span class="mono">{id}</span> <span class="muted">{kind}</span></h3>
<div class="twin-grid"><div><p>{text}</p><h4>What a correct file measures</h4>{expected}{drawing}</div>
<div><h4>Status by program</h4><div class="tbl"><table class="status"><thead><tr><th>Program</th><th>Status</th><th>Scoreboard</th></tr></thead><tbody>{rows}</tbody></table></div>{downloads}</div></div></article>"##,
        kind = if letter == 'a' { "base file" } else { "twin" },
    )
}

/// The recipe's rows from each program's tool table in the booklet (those that name this recipe).
fn tool_rows(d: &Data, r: &Recipe) -> String {
    let Ok(row_re) = regex::Regex::new(r"(?s)<tr>.*?</tr>") else {
        return String::new();
    };
    let Ok(mention) = regex::Regex::new(&format!(r"\b{}[a-z]?\b", regex::escape(&r.id))) else {
        return String::new();
    };
    let mut out = String::new();
    for p in &PROGRAMS {
        let Some(kind) = Kind::from_key(p.key) else {
            continue;
        };
        if !(App { kind, year: None }).makes(r) {
            continue;
        }
        let Some((_, table)) = d.content.booklet.mapping(kind) else {
            continue;
        };
        let rows: Vec<&str> = row_re
            .find_iter(table)
            .map(|m| m.as_str())
            .filter(|row| !row.contains("<th>") && mention.is_match(&strip_tags(row)))
            .collect();
        if rows.is_empty() {
            continue;
        }
        let head = row_re
            .find(table)
            .filter(|m| m.as_str().contains("<th>"))
            .map(|m| m.as_str())
            .unwrap_or_default();
        out.push_str(&format!(
            r#"<details class="toolrows" open><summary>{label}: the tools for {id}</summary><div class="tbl"><table><thead>{head}</thead><tbody>{rows}</tbody></table></div></details>"#,
            label = esc(p.label),
            id = esc(&r.id),
            rows = rows.concat(),
        ));
    }
    if out.is_empty() {
        return String::new();
    }
    format!(
        r#"<h2>Tool tables</h2><p class="muted">The booklet's rows that name {id}, per program. The general rows (planes, extrude, and so on) are in the <a href="/booklet.pdf">Booklet v{} (PDF)</a>.</p>{out}"#, esc(&d.content.booklet.version),
        id = esc(&r.id)
    )
}

// ---------- downloads ----------

/// The released CC0 files of one file id, and nothing else: the list comes only from the
/// publisher's `public-files.json`, and each link is the public scoreboard URL of the file.
fn downloads_block(d: &Data, id: &str) -> String {
    let Some(files) = d.files.get(id) else {
        return r#"<h4>CC0 files</h4><p class="muted">No public CC0 file for this one yet.</p>"#
            .to_string();
    };
    let mut links = String::new();
    for f in files {
        let app = App::from_key(&f.app)
            .map(|a| a.label())
            .unwrap_or_else(|| f.app.clone());
        let verdict = if f.verdict.is_empty() {
            String::new()
        } else {
            format!(", check: {}", esc(&f.verdict))
        };
        links.push_str(&format!(
            r#"<a href="/scoreboard/files/{name}" download="{name}">{name}<br><small class="muted">{app}, {size}{verdict}</small></a>"#,
            name = esc(&f.name),
            app = esc(&app),
            size = human_bytes(f.bytes),
        ));
    }
    format!(
        r#"<h4>CC0 files</h4><p class="muted">Released by their authors under CC0 1.0 (public domain).</p><div class="dl">{links}</div>"#
    )
}
