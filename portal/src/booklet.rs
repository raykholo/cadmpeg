//! Reads the recipe booklet (`recipes.html`) so the site and the PDF never disagree.
//!
//! The booklet is our own file, so its HTML fragments are shown as they are.

use regex::Regex;
use std::collections::BTreeMap;

#[derive(Clone, Debug)]
pub struct Twin {
    pub letter: char,
    pub html: String,
    /// Figure numbers this twin's change points to.
    pub figs: Vec<u32>,
    /// App keys ("solidworks", "solidedge", ...) whose tool table says to skip this twin
    /// (`<span class="skip" data-app="..." data-ids="S02i">`): that app has no file for it.
    pub skipped: Vec<String>,
}

#[derive(Clone, Debug)]
pub struct Recipe {
    /// e.g. "P04"
    pub id: String,
    /// 'P', 'S', 'A', 'F', 'O', and so on: the first letter of the ID
    pub group: char,
    pub make_html: String,
    pub how_html: String,
    pub twins: Vec<Twin>,
    /// Figure numbers the recipe's `a` points to (twins have their own).
    pub figs: Vec<u32>,
    /// Marked "High priority" in the booklet: the files we need most right now.
    pub priority: bool,
    /// The recipe's own revision ("r3" under its ID; 1 when it has none).
    pub rev: u32,
    /// Marked "Inventor only", "Fusion only" or "Inventor, FreeCAD and Fusion only": the apps' labels; other apps don't get it.
    pub only: Option<String>,
    /// App keys whose tool table says to skip the recipe's base file `a` (e.g. A24a): the base has
    /// no `Twin` of its own, so its skip marks are kept here.
    pub skipped_a: Vec<String>,
}

#[derive(Clone, Debug, Default)]
pub struct Booklet {
    pub version: String,
    /// The date on the version line, e.g. "2026-10-21".
    pub date: String,
    pub recipes: Vec<Recipe>,
    /// The booklet's own sentence for each skipped twin, as plain text, keyed by (app key, file id):
    /// ("solidworks", "S02i") -> "S02i has no SolidWorks equivalent (...): skip it".
    pub skip_notes: BTreeMap<(String, String), String>,
    pub figures: BTreeMap<u32, String>,
    /// Reference links keyed by model ID, separated from recipe instructions.
    pub drawings: BTreeMap<String, String>,
    /// The hidden `<svg id="figdefs">` every figure refers to.
    pub fig_defs: String,
    pub rules_html: String,
    pub coords_html: String,
    pub inventor_intro: String,
    pub fusion_intro: String,
    pub sheet_intro: String,
    pub history_intro: String,
    pub fusion_history_intro: String,
    pub asm_intro: String,
    pub drawings_intro: String,
    pub cam_intro: String,
    pub sw_intro: String,
    pub sw_table: String,
    pub creo_intro: String,
    pub creo_table: String,
    pub catia_intro: String,
    pub catia_table: String,
    pub nx_intro: String,
    pub nx_table: String,
    pub solidedge_intro: String,
    pub solidedge_table: String,
    pub alibre_intro: String,
    pub alibre_table: String,
    /// The Onshape section's introduction, shown on each O recipe's page.
    pub onshape_intro: String,
    /// The Fusion section's tool table for the common (P, S, A, X, E) recipes.
    pub fusion_common_intro: String,
    pub fusion_common_table: String,
    /// The Onshape section's tool table for the common recipes.
    pub onshape_common_intro: String,
    pub onshape_common_table: String,
}

impl Booklet {
    /// Accept the leading-zero spelling only for a published O file ID.
    pub fn typed_id<'a>(&self, id: &'a str) -> std::borrow::Cow<'a, str> {
        let b = id.as_bytes();
        if b.len() == 4 && b[0] == b'0' && b[1..3].iter().all(u8::is_ascii_digit)
            && b[3].is_ascii_lowercase()
        {
            let canonical = format!("O{}", &id[1..]);
            if self.recipe(&canonical[..3]).is_some_and(|r|
                b[3] == b'a' || r.twins.iter().any(|t| t.letter == b[3] as char))
            {
                return canonical.into();
            }
        }
        id.into()
    }

    pub fn recipe(&self, id: &str) -> Option<&Recipe> {
        self.recipes.iter().find(|r| r.id == id)
    }

    /// For an app made through a tool table (SolidWorks, Creo, CATIA, NX, Solid Edge, and Alibre; for Fusion and
    /// Onshape, the table for their common P, S, A, X, and E recipes): its intro and table.
    pub fn mapping(&self, kind: crate::steps::Kind) -> Option<(&str, &str)> {
        match kind {
            crate::steps::Kind::SolidWorks => Some((&self.sw_intro, &self.sw_table)),
            crate::steps::Kind::Creo => Some((&self.creo_intro, &self.creo_table)),
            crate::steps::Kind::Catia => Some((&self.catia_intro, &self.catia_table)),
            crate::steps::Kind::Nx => Some((&self.nx_intro, &self.nx_table)),
            crate::steps::Kind::SolidEdge => Some((&self.solidedge_intro, &self.solidedge_table)),
            crate::steps::Kind::Alibre => Some((&self.alibre_intro, &self.alibre_table)),
            crate::steps::Kind::Fusion => {
                Some((&self.fusion_common_intro, &self.fusion_common_table))
            }
            crate::steps::Kind::Onshape => {
                Some((&self.onshape_common_intro, &self.onshape_common_table))
            }
            _ => None,
        }
    }
}

fn re(p: &str) -> Result<Regex, String> {
    Regex::new(p).map_err(|e| format!("bad pattern {p}: {e}"))
}

fn first(re: &Regex, s: &str) -> String {
    re.captures(s)
        .and_then(|c| c.get(1))
        .map(|m| m.as_str().trim().to_string())
        .unwrap_or_default()
}

pub fn parse(src: &str) -> Result<Booklet, String> {
    // Display-only wrappers must not change instruction/reference parsing.
    let unstyled = re(r#"<(?:span|tspan) class="mono recipe-id">([A-Z][0-9]{2}[a-z]?)</(?:span|tspan)>"#)?
        .replace_all(src, "$1");
    let src = unstyled.as_ref();
    let mut b = Booklet {
        version: first(&re(r#"<div class="ver">Version ([0-9.]+)"#)?, src),
        date: first(&re(r#"<div class="ver">Version [0-9.]+ · ([0-9-]+)"#)?, src),
        ..Default::default()
    };
    if b.version.is_empty() {
        return Err("no version line in the booklet".into());
    }

    let drawing = re(r#"(?s)<span class="drawing" data-id="([A-Z]\d\d[a-z])">.*?</span>"#)?;
    for c in drawing.captures_iter(src) {
        b.drawings.insert(
            c[1].to_string(),
            c[0].replace("https://portal.dutchmancad.xyz/drawings/", "/drawings/")
                .replace("https://fixtures.dutchmancad.xyz/drawings/", "/drawings/"),
        );
    }
    let clean = drawing.replace_all(src, "");
    let src = clean.as_ref();
    let row = re(
        r#"(?s)<tr><td class="chk">.*?</td><td class="id">([A-Z]\d\d)(?:<span class="rev">r(\d+)</span>)?</td><td>(.*?)</td><td class="twin">(.*?)</td></tr>"#,
    )?;
    let fig_ref = re(r"Fig\. (\d+)(?:, (\d+))?")?;
    let twin_re = re(r"(?s)^([a-z]): (.*)$")?;
    let only_re = re(r#"<span class="only">([\w ,]+?) only</span>"#)?;
    for c in row.captures_iter(src) {
        let id = c.get(1).map(|m| m.as_str()).unwrap_or_default().to_string();
        let rev = c
            .get(2)
            .and_then(|m| m.as_str().parse::<u32>().ok())
            .unwrap_or(1);
        let cell = c.get(3).map(|m| m.as_str()).unwrap_or_default();
        let twins_cell = c.get(4).map(|m| m.as_str()).unwrap_or_default();
        let (make, how) = match cell.split_once(r#"<span class="how">"#) {
            Some((m, h)) => (m, h.strip_suffix("</span>").unwrap_or(h)),
            None => (cell, ""),
        };
        let how = how.strip_prefix("How: ").unwrap_or(how);
        const PRIO: &str = r#"<span class="prio">High priority</span>"#;
        let priority = make.contains(PRIO);
        let only = only_re
            .captures(make)
            .and_then(|c| c.get(1))
            .map(|m| m.as_str().to_string());
        let make = only_re.replace_all(&make.replace(PRIO, ""), "").to_string();
        let figs_in = |text: &str| {
            let mut figs = Vec::new();
            for f in fig_ref.captures_iter(text) {
                for g in [f.get(1), f.get(2)].into_iter().flatten() {
                    if let Ok(n) = g.as_str().parse::<u32>() {
                        if !figs.contains(&n) {
                            figs.push(n);
                        }
                    }
                }
            }
            figs
        };
        let figs = figs_in(cell);
        let mut twins = Vec::new();
        if twins_cell.trim() != "none" {
            for part in twins_cell.split(" · ") {
                if let Some(t) = twin_re.captures(part.trim()) {
                    let letter = t
                        .get(1)
                        .and_then(|m| m.as_str().chars().next())
                        .unwrap_or('?');
                    let html = t.get(2).map(|m| m.as_str().to_string()).unwrap_or_default();
                    let figs = figs_in(&html);
                    twins.push(Twin {
                        letter,
                        html,
                        figs,
                        skipped: Vec::new(),
                    });
                }
            }
        }
        let group = id.chars().next().unwrap_or('?');
        b.recipes.push(Recipe {
            id,
            group,
            make_html: make.trim().to_string(),
            how_html: how.trim().to_string(),
            twins,
            figs,
            priority,
            rev,
            only,
            skipped_a: Vec::new(),
        });
    }
    if b.recipes.is_empty() {
        return Err("no recipe rows found in the booklet".into());
    }

    let fig = re(r"(?s)<figure>.*?</figure>")?;
    let fig_n = re(r"Fig\. (\d+) ·")?;
    for m in fig.find_iter(src) {
        if let Some(n) = fig_n
            .captures(m.as_str())
            .and_then(|c| c.get(1))
            .and_then(|g| g.as_str().parse::<u32>().ok())
        {
            b.figures.insert(n, m.as_str().to_string());
        }
    }
    b.fig_defs = re(r#"(?s)(<svg id="figdefs".*?</svg>)"#)?
        .captures(src)
        .and_then(|c| c.get(1))
        .map(|m| m.as_str().to_string())
        .unwrap_or_default();

    b.rules_html = re(r#"(?s)(<div class="rules">.*?</div>\s*</div>)"#)?
        .captures(src)
        .and_then(|c| c.get(1))
        .map(|m| m.as_str().to_string())
        .unwrap_or_default();
    b.coords_html = first(
        &re(r#"(?s)<div class="note"><b>Coordinates\.</b>(.*?)</div>"#)?,
        src,
    );
    b.inventor_intro = first(
        &re(r#"(?s)<h2 id="inventor">Inventor</h2>\s*<p>(.*?)</p>"#)?,
        src,
    );
    b.fusion_intro = first(
        &re(r#"(?s)<h2 id="fusion">Fusion</h2>\s*<p>(.*?)</p>"#)?,
        src,
    );
    b.sheet_intro = first(&re(r#"(?s)<h3>Sheet metal</h3>\s*<p>(.*?)</p>"#)?, src);
    b.history_intro = first(&re(r#"(?s)<h3>Feature history</h3>\s*<p>(.*?)</p>"#)?, src);
    b.fusion_history_intro = first(
        &re(r#"(?s)<h3 id="fusion-history">Feature history</h3>\s*<p>(.*?)</p>"#)?,
        src,
    );
    b.asm_intro = first(&re(r#"(?s)<h3>Assemblies</h3>\s*<p>(.*?)</p>"#)?, src);
    b.drawings_intro = first(
        &re(r#"(?s)<h2 id="drawings">Drawings</h2>\s*<p>(.*?)</p>"#)?,
        src,
    );
    b.sw_intro = first(
        &re(r#"(?s)<h2 id="solidworks">SolidWorks</h2>\s*<p>(.*?)</p>"#)?,
        src,
    );
    b.sw_table = re(r#"(?s)<h2 id="solidworks">.*?(<div class="tbl"><table>.*?</table></div>)"#)?
        .captures(src)
        .and_then(|c| c.get(1))
        .map(|m| m.as_str().to_string())
        .unwrap_or_default();
    b.creo_intro = first(&re(r#"(?s)<h2 id="creo">Creo</h2>\s*<p>(.*?)</p>"#)?, src);
    b.creo_table = re(r#"(?s)<h2 id="creo">.*?(<div class="tbl"><table>.*?</table></div>)"#)?
        .captures(src)
        .and_then(|c| c.get(1))
        .map(|m| m.as_str().to_string())
        .unwrap_or_default();
    b.catia_intro = first(&re(r#"(?s)<h2 id="catia">CATIA</h2>\s*<p>(.*?)</p>"#)?, src);
    b.catia_table = re(r#"(?s)<h2 id="catia">.*?(<div class="tbl"><table>.*?</table></div>)"#)?
        .captures(src)
        .and_then(|c| c.get(1))
        .map(|m| m.as_str().to_string())
        .unwrap_or_default();
    b.nx_intro = first(&re(r#"(?s)<h2 id="nx">NX</h2>\s*<p>(.*?)</p>"#)?, src);
    b.nx_table = re(r#"(?s)<h2 id="nx">.*?(<div class="tbl"><table>.*?</table></div>)"#)?
        .captures(src)
        .and_then(|c| c.get(1))
        .map(|m| m.as_str().to_string())
        .unwrap_or_default();
    b.solidedge_intro = first(
        &re(r#"(?s)<h2 id="solidedge">Solid Edge</h2>\s*<p>(.*?)</p>"#)?,
        src,
    );
    b.solidedge_table =
        re(r#"(?s)<h2 id="solidedge">.*?(<div class="tbl"><table>.*?</table></div>)"#)?
            .captures(src)
            .and_then(|c| c.get(1))
            .map(|m| m.as_str().to_string())
            .unwrap_or_default();
    b.alibre_intro = first(
        &re(r#"(?s)<h2 id="alibre">Alibre Design</h2>\s*<p>(.*?)</p>"#)?,
        src,
    );
    b.alibre_table = re(r#"(?s)<h2 id="alibre">.*?(<div class="tbl"><table>.*?</table></div>)"#)?
        .captures(src)
        .and_then(|c| c.get(1))
        .map(|m| m.as_str().to_string())
        .unwrap_or_default();
    b.onshape_intro = first(
        &re(r#"(?s)<h2 id="onshape">Onshape</h2>\s*<p>(.*?)</p>"#)?,
        src,
    );
    for (id, intro, table) in [
        (
            "fusion-common",
            &mut b.fusion_common_intro,
            &mut b.fusion_common_table,
        ),
        (
            "onshape-common",
            &mut b.onshape_common_intro,
            &mut b.onshape_common_table,
        ),
    ] {
        *intro = first(
            &re(&format!(r#"(?s)<h3 id="{id}">[^<]*</h3>\s*<p>(.*?)</p>"#))?,
            src,
        );
        *table = re(&format!(
            r#"(?s)<h3 id="{id}">.*?(<div class="tbl"><table>.*?</table></div>)"#
        ))?
        .captures(src)
        .and_then(|c| c.get(1))
        .map(|m| m.as_str().to_string())
        .unwrap_or_default();
    }
    b.cam_intro = first(&re(r#"(?s)<h2 id="cam">CAM</h2>\s*<p>(.*?)</p>"#)?, src);
    // A program's "skip it" lines: `<span class="skip" data-app="solidworks" data-ids="S02i, S04c">`.
    let skip = re(r#"(?s)<span class="skip" data-app="([a-z]+)" data-ids="([^"]*)">(.*?)</span>"#)?;
    for c in skip.captures_iter(src) {
        let app = c[1].to_string();
        let note = crate::html::strip_tags(&c[3])
            .split_whitespace()
            .collect::<Vec<_>>()
            .join(" ");
        for id in c[2].split(',').map(str::trim) {
            if !note.is_empty() {
                b.skip_notes
                    .entry((app.clone(), id.to_string()))
                    .or_insert_with(|| note.clone());
            }
            let (Some(letter), Some(recipe)) =
                (id.chars().last(), id.get(..id.len().saturating_sub(1)))
            else {
                continue;
            };
            if letter == 'a' {
                for r in b.recipes.iter_mut().filter(|r| r.id == recipe) {
                    if !r.skipped_a.contains(&app) {
                        r.skipped_a.push(app.clone());
                    }
                }
                continue;
            }
            let twin = b
                .recipes
                .iter_mut()
                .filter(|r| r.id == recipe)
                .flat_map(|r| r.twins.iter_mut())
                .find(|t| t.letter == letter);
            if let Some(t) = twin {
                if !t.skipped.contains(&app) {
                    t.skipped.push(app.clone());
                }
            }
        }
    }
    Ok(b)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn typed_zero_is_only_a_published_onshape_variant() {
        let b = parse(include_str!("../../recipes.html")).unwrap();
        for (input, expected) in [("001a", "O01a"), ("O01a", "O01a"),
            ("001z", "001z"), ("P01a", "P01a"), ("S01a", "S01a"),
            ("0O1a", "0O1a"), ("001A", "001A"), ("001", "001")] {
            assert_eq!(b.typed_id(input), expected);
        }
    }

    #[test]
    fn parses_the_real_booklet() {
        let path = concat!(env!("CARGO_MANIFEST_DIR"), "/../recipes.html");
        let src = std::fs::read_to_string(path).expect("booklet");
        let b = parse(&src).expect("parse");
        assert!(b.recipe("P01").is_some());
        assert!(b.recipe("F11").is_some());
        let p04 = b.recipe("P04").expect("P04");
        assert_eq!(
            p04.twins.iter().map(|t| t.letter).collect::<String>(),
            "bcdefgh"
        );
        assert!(p04.figs.contains(&1));
        let s02 = b.recipe("S02").expect("S02");
        assert_eq!(s02.twins.len(), 9);
        assert!(s02.figs.contains(&3) && s02.figs.contains(&4));
        let twin_figs: Vec<Vec<u32>> = s02.twins.iter().map(|t| t.figs.clone()).collect();
        assert_eq!(
            twin_figs,
            [
                vec![],
                vec![],
                vec![3],
                vec![4],
                vec![],
                vec![],
                vec![],
                vec![],
                vec![]
            ]
        );
        // S02j is SolidWorks only: every other program skips it.
        assert!(s02.twins.iter().any(|t| t.letter == 'j'
            && !t.skipped.iter().any(|a| a == "solidworks")
            && t.skipped.len() == 8));
        assert_eq!(b.figures.len(), 7);
        assert!(b.fig_defs.contains("lshape"));
        assert!(b.sw_table.contains("Hole Wizard"));
        assert!(
            b.creo_table.contains("Hole: place on the face")
                && !b.creo_table.contains("Hole Wizard")
        );
        assert!(b.creo_intro.contains(".prt"));
        // The version is the booklet's own; check its shape, so a new booklet row does not break this test.
        assert!(b.version.split('.').count() == 2 && b.version.split('.').all(|p| !p.is_empty() && p.bytes().all(|c| c.is_ascii_digit())), "{}", b.version);
        // The skip marks in the tool tables, per recipe twin.
        let skipped = |id: &str, letter: char| {
            b.recipe(id)
                .and_then(|r| r.twins.iter().find(|t| t.letter == letter))
                .map(|t| t.skipped.clone())
                .expect("twin")
        };
        let a_skipped_early = |id: &str, letter: char| {
            b.recipe(id)
                .and_then(|r| r.twins.iter().find(|t| t.letter == letter))
                .map(|t| t.skipped.clone())
                .unwrap_or_default()
        };
        assert_eq!(skipped("S02", 'i'), ["solidworks", "solidedge"]);
        assert_eq!(skipped("S04", 'c'), ["solidworks", "onshape"]);
        assert_eq!(skipped("S03", 'f'), ["solidedge"]);
        assert_eq!(skipped("S02", 'h'), ["onshape"]);
        assert_eq!(b.recipe("A04").map(|r| r.skipped_a.clone()).unwrap_or_default(), ["onshape"]);
        assert_eq!(a_skipped_early("A04", 'b'), ["onshape"]);
        assert_eq!(skipped("P17", 'b'), ["inventor"]);
        assert_eq!(skipped("P17", 'd'), ["inventor"]);
        assert_eq!(
            b.recipes
                .iter()
                .flat_map(|r| &r.twins)
                .filter(|t| !t.skipped.is_empty())
                .count(),
            14 // P17b/d add two cosmetic-only Inventor skips; Onshape adds S02h and A04b (A04a is in skipped_a).
        );
        assert!(skipped("S02", 'j').len() == 8 && !skipped("S02", 'j').contains(&"solidworks".to_string()));
        assert!(b.sw_table.contains("S04c: SolidWorks has no Double hem type"));
        // The assembly recipes A11 to A26 and the skip marks in their tool tables (v1.80).
        let a_skipped = |id: &str, letter: char| {
            b.recipe(id)
                .and_then(|r| r.twins.iter().find(|t| t.letter == letter))
                .map(|t| t.skipped.clone())
                .unwrap_or_default()
        };
        assert!(b.recipe("A11").is_some() && b.recipe("A26").is_some());
        assert_eq!(a_skipped("A19", 'c'), ["fusion", "creo"]);
        assert!(a_skipped("A20", 'c').is_empty() && a_skipped("A20", 'a').is_empty());
        assert_eq!(a_skipped("A21", 'b'), ["alibre"]);
        assert_eq!(a_skipped("A24", 'b'), ["fusion", "freecad", "alibre"]);
        assert_eq!(a_skipped("A23", 'b'), ["inventor", "creo", "solidedge", "alibre", "onshape"]);
        assert!(b.recipe("A24").and_then(|r| r.only.clone()).is_some_and(|o| o.contains("Alibre Design")));
        assert!(a_skipped("A26", 'a').is_empty());
        let base = |id: &str| b.recipe(id).map(|r| r.skipped_a.clone()).unwrap_or_default();
        // Fusion's A23 and A26 limits are the builder account's, not the program's: no skip marks.
        assert!(base("A26").is_empty() && base("A23").is_empty());
        assert!(!a_skipped("A23", 'b').contains(&"fusion".to_string()));
        assert_eq!(base("A24"), ["fusion", "freecad", "alibre"]);
        assert!(base("A11").is_empty());
        assert!(a_skipped("A11", 'a').is_empty());
        // Every recipe PR moves the booklet date, so check its shape rather than pin a day.
        assert!(b.date.len() == 10 && b.date.chars().enumerate().all(|(i, c)| if i == 4 || i == 7 { c == '-' } else { c.is_ascii_digit() }), "{}", b.date);
        let (intro, table) = b.mapping(crate::steps::Kind::Catia).unwrap();
        assert!(intro.contains("3DEXPERIENCE") && intro.contains("V5-6R2024"));
        assert!(table.contains("Part Design") && table.contains("Wall On Edge"));
        assert!(table.contains("Assembly Design") && !table.contains("Hole Wizard"));
        let (intro, table) = b.mapping(crate::steps::Kind::Nx).unwrap();
        assert!(intro.contains(".prt") && intro.contains("NX 2412"));
        assert!(intro.contains("A09") && intro.contains("Arrangements"));
        assert!(table.contains("Through Curves") && table.contains("Contour Flange"));
        assert!(table.contains("Assembly Constraints") && !table.contains("Hole Wizard"));
        for (kind, extension, variable, modeling) in [
            (
                crate::steps::Kind::SolidEdge,
                ".psm",
                "Variable Table",
                "ordered (history)",
            ),
            (
                crate::steps::Kind::Alibre,
                ".AD_SMP",
                "Equation Editor",
                "A09",
            ),
        ] {
            let (intro, table) = b.mapping(kind).unwrap();
            assert!(intro.contains(extension) && intro.contains(modeling));
            for term in [
                variable,
                "Contour Flange",
                "Hem",
                "Flat Pattern",
                "Tangent",
                "Pattern",
                "Sweep",
                "Loft",
            ] {
                assert!(table.contains(term), "{term} in {}", kind.label());
            }
        }
        assert!(!b.sheet_intro.is_empty() && !b.asm_intro.is_empty());
        assert!(b.recipe("P16").map(|r| r.twins.is_empty()).unwrap_or(false));
        assert!(!b.history_intro.is_empty());
        let s08 = b.recipe("S08").expect("S08");
        assert!(
            s08.only.as_deref() == Some("Inventor, FreeCAD and Solid Edge")
                && s08.priority
                && !s08.make_html.contains("only")
        );
        assert!(b
            .recipe("X02")
            .is_some_and(|r| r.group == 'X' && r.twins.len() == 2));
        assert!(b.recipe("E01").is_some_and(|r| r.twins.len() == 5));
        assert!(b.recipe("E03").is_some_and(|r| r.twins.len() == 4));
        assert!(b.recipe("S07").expect("S07").only.is_none());
        let w01 = b.recipe("W01").expect("W01");
        assert!(
            w01.group == 'W'
                && w01.only.as_deref() == Some("SolidWorks")
                && w01.priority
                && w01.twins.iter().map(|t| t.letter).collect::<String>() == "bcdefgh"
        );
        assert!(b.sw_table.contains("Hole Wizard") && !b.sw_table.contains("W01"));
        assert!(!b.fusion_history_intro.is_empty());
        let f17 = b.recipe("F17").expect("F17");
        assert!(f17.only.as_deref() == Some("Fusion") && f17.priority && f17.twins.len() == 6);
        let d01 = b.recipe("D01").expect("D01");
        assert!(
            d01.group == 'D'
                && d01.only.as_deref() == Some("Fusion, FreeCAD and Solid Edge")
                && d01.twins.len() == 7
        );
        let d05 = b.recipe("D05").expect("D05");
        assert_eq!(
            d05.only.as_deref(),
            Some("Inventor, SolidWorks, FreeCAD and Solid Edge")
        );
        assert!(!b.drawings_intro.is_empty() && b.sw_table.contains("D05a.slddrw"));
        let cam: Vec<_> = b.recipes.iter().filter(|r| r.group == 'M').collect();
        assert_eq!(cam.len(), 11);
        assert!(cam.iter().all(|r| r.only.as_deref() == Some("Fusion")));
        assert!(b.cam_intro.contains("Manufacture"));
        assert_eq!(b.recipe("M02").unwrap().twins[0].letter, 'b');
        assert!(b.recipe("M10").unwrap().twins.is_empty());
        let onshape: Vec<_> = b.recipes.iter().filter(|r| r.group == 'O').collect();
        assert_eq!(onshape.len(), 9);
        let html = std::fs::read_to_string("../recipes.html")
            .or_else(|_| std::fs::read_to_string("recipes.html")).unwrap();
        assert!(html.contains("Our builder makes all the Onshape fixtures"));
        assert!(html.contains("CAD Lifeboat can also make the bundle"));
        assert!(html.contains("Your keys stay on your computer"));
        assert!(onshape
            .iter()
            .all(|r| r.only.as_deref() == Some("Onshape") && r.twins.is_empty()));
        assert!(
            b.onshape_intro.contains("Part Studio")
                && b.mapping(crate::steps::Kind::Onshape).is_some()
        );
        for (kind, tool) in [
            (crate::steps::Kind::Fusion, "Sweep"),
            (crate::steps::Kind::Onshape, "Helix"),
        ] {
            let (intro, table) = b.mapping(kind).unwrap();
            assert!(intro.contains("P, S, A, X, and E"), "{}", kind.label());
            for term in [tool, "Loft", "Flat Pattern", "Coil", "Split", "plate_w"] {
                assert!(
                    table.to_lowercase().contains(&term.to_lowercase()),
                    "{term} in {}",
                    kind.label()
                );
            }
        }
        let (_, se) = b.mapping(crate::steps::Kind::SolidEdge).unwrap();
        assert!(se.contains("X10") && se.contains("E03"));
    }

    #[test]
    fn cam_recipe_data_covers_booklet_numbers_and_twins() {
        let source = include_str!("../../recipes.html");
        let booklet = parse(source).unwrap();
        let data: serde_json::Value =
            serde_json::from_str(include_str!("../cam-recipes.json")).unwrap();
        let recipes = data["recipes"].as_array().unwrap();
        let ids = regex::Regex::new(r"M\d\d[a-z]?").unwrap();
        let numbers = regex::Regex::new(r"\d+(?:\.\d+)?").unwrap();
        let tags = regex::Regex::new(r"<[^>]*>").unwrap();
        assert_eq!(recipes.len(), 11);
        for recipe in booklet.recipes.iter().filter(|r| r.group == 'M') {
            let entry = recipes
                .iter()
                .find(|v| v["id"] == recipe.id)
                .unwrap_or_else(|| panic!("{} missing", recipe.id));
            for key in [
                "title",
                "part",
                "setup",
                "tools",
                "operations",
                "depends_on",
                "twins",
                "files",
            ] {
                assert!(!entry[key].is_null(), "{} missing {key}", recipe.id);
            }
            for twin in &recipe.twins {
                assert!(
                    entry["twins"]
                        .as_array()
                        .unwrap()
                        .iter()
                        .any(|t| t["id"] == format!("{}{}", recipe.id, twin.letter)),
                    "{} twin {} missing",
                    recipe.id,
                    twin.letter
                );
            }
            let compact = |text: &str| {
                crate::html::strip_tags(text)
                    .chars()
                    .filter(|c| !c.is_whitespace())
                    .collect::<String>()
            };
            for twin in &recipe.twins {
                assert!(
                    compact(entry["twin_instructions"].as_str().unwrap())
                        .contains(&compact(&twin.html)),
                    "{} twin {} instructions drifted",
                    recipe.id,
                    twin.letter
                );
            }
            assert_eq!(entry["app"], "Fusion");
            assert_eq!(entry["priority"], "high");
            let files = entry["files"].as_object().unwrap();
            let expected: std::collections::HashSet<_> = std::iter::once(format!("{}a", recipe.id))
                .chain(
                    recipe
                        .twins
                        .iter()
                        .map(|t| format!("{}{}", recipe.id, t.letter)),
                )
                .collect();
            assert_eq!(
                files
                    .keys()
                    .cloned()
                    .collect::<std::collections::HashSet<_>>(),
                expected
            );
            for twin in entry["twins"].as_array().unwrap() {
                let id = twin["id"].as_str().unwrap();
                assert!(files.contains_key(id), "{id} needs a files entry");
                assert!(entry["twin_instructions"]
                    .as_str()
                    .unwrap()
                    .contains(&format!("{}:", &id[3..])));
                assert!(files[id]["required"][0]["one_of"]
                    .as_array()
                    .unwrap()
                    .contains(&serde_json::json!(format!("{id}.f3d"))));
            }
            let instructions = entry["instructions"].as_str().unwrap();
            assert!(!instructions.contains("onlyHigh") && !instructions.contains("priorityThe"));
            if let Some(drawing) = booklet.drawings.get(&format!("{}a", recipe.id)) {
                let links = regex::Regex::new(r#"href="([^"]+)""#).unwrap();
                let urls = entry["reference_drawings"].as_array().unwrap();
                for link in links.captures_iter(drawing) {
                    let url = format!("https://fixtures.dutchmancad.xyz{}", &link[1]);
                    assert!(urls.contains(&serde_json::json!(url)));
                }
                assert_eq!(urls.len(), 2);
            }
            // Check the structured fields, excluding the supplemental prose instructions.
            let mut structured = entry.clone();
            structured.as_object_mut().unwrap().remove("instructions");
            structured
                .as_object_mut()
                .unwrap()
                .remove("twin_instructions");
            let serialized = serde_json::to_string(&structured).unwrap();
            let text = format!(
                "{} {} {}",
                recipe.make_html,
                recipe.how_html,
                recipe
                    .twins
                    .iter()
                    .map(|t| t.html.as_str())
                    .collect::<Vec<_>>()
                    .join(" ")
            );
            let plain = tags.replace_all(&text, " ");
            let plain = ids.replace_all(&plain, "");
            let present: std::collections::HashSet<_> =
                numbers.find_iter(&serialized).map(|m| m.as_str()).collect();
            for n in numbers.find_iter(&plain) {
                assert!(
                    present.contains(n.as_str()),
                    "{} missing number {}",
                    recipe.id,
                    n.as_str()
                );
            }
        }
    }
}
