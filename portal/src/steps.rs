//! The ordered list of files a volunteer makes, per app.

use crate::booklet::{Booklet, Recipe};

/// The CAD application.
#[derive(Clone, Copy, Debug, PartialEq, Eq, Hash)]
pub enum Kind {
    Inventor,
    Fusion,
    SolidWorks,
    Creo,
    Catia,
    Nx,
    SolidEdge,
    Alibre,
    Onshape,
}

impl Kind {
    pub const ALL: [Kind; 9] = [
        Kind::Inventor,
        Kind::Fusion,
        Kind::SolidWorks,
        Kind::Creo,
        Kind::Catia,
        Kind::Nx,
        Kind::SolidEdge,
        Kind::Alibre,
        Kind::Onshape,
    ];

    pub fn key(self) -> &'static str {
        match self {
            Kind::Inventor => "inventor",
            Kind::Fusion => "fusion",
            Kind::SolidWorks => "solidworks",
            Kind::Creo => "creo",
            Kind::Catia => "catia",
            Kind::Nx => "nx",
            Kind::SolidEdge => "solidedge",
            Kind::Alibre => "alibre",
            Kind::Onshape => "onshape",
        }
    }

    pub fn label(self) -> &'static str {
        match self {
            Kind::Inventor => "Inventor",
            Kind::Fusion => "Fusion",
            Kind::SolidWorks => "SolidWorks",
            Kind::Creo => "Creo",
            Kind::Catia => "CATIA",
            Kind::Nx => "NX",
            Kind::SolidEdge => "Solid Edge",
            Kind::Alibre => "Alibre Design",
            Kind::Onshape => "Onshape",
        }
    }

    pub fn from_key(k: &str) -> Option<Kind> {
        Kind::ALL.into_iter().find(|a| a.key() == k)
    }

    /// Years we offer, newest first. Fusion and Onshape have none: they update themselves. Creo numbers its
    /// releases (Creo 4.0 … Creo 13) instead of naming a year; the number takes the year's place.
    pub fn years(self) -> Vec<u16> {
        match self {
            Kind::Inventor => (2017..=2027).rev().collect(),
            Kind::SolidWorks => (2016..=2027).rev().collect(),
            Kind::Creo => (4..=13).rev().collect(),
            Kind::Catia => (2012..=2026).rev().collect(),
            Kind::Nx => vec![
                2506, 2412, 2406, 2312, 2306, 2212, 2206, 2007, 1980, 1953, 1926, 1899, 1872, 1847,
                12,
            ],
            Kind::SolidEdge => (2019..=2026).rev().collect(),
            Kind::Alibre => (23..=29).rev().collect(),
            Kind::Fusion | Kind::Onshape => vec![],
        }
    }

    /// What one of `years()` is called: "year", or "release" for Creo, CATIA, NX, and Alibre.
    pub fn year_word(self) -> &'static str {
        match self {
            Kind::Creo | Kind::Catia | Kind::Nx | Kind::Alibre => "release",
            _ => "year",
        }
    }

    /// The year a numbered release came out, to help pick a spread: Creo 10 is 2023.
    pub fn release_year(self, n: u16) -> Option<u16> {
        match (self, n) {
            (Kind::Catia, 2012..=2026) => Some(n),
            (Kind::Nx, 12) => Some(2017),
            (Kind::Nx, 1847..=2506) if self.years().contains(&n) => Some(2000 + n / 100),
            (Kind::Creo, 4) => Some(2017),
            (Kind::Creo, 5..=13) => Some(2013 + n),
            _ => None,
        }
    }

    /// Made from the booklet's Inventor recipes through a table of matching tools, and
    /// checked by hand (no reader for its files yet).
    pub fn mapped(self) -> bool {
        matches!(
            self,
            Kind::SolidWorks | Kind::Creo | Kind::Catia | Kind::Nx | Kind::SolidEdge | Kind::Alibre
        )
    }

    /// Where a recipe group sits in this app's flow, before the booklet's own order. Fusion keeps its
    /// F recipes first (a volunteer's progress started there), then the common families in booklet
    /// order, then D, then M last. Every other app follows the booklet order (rank 0 throughout).
    pub fn flow_rank(self, group: char) -> usize {
        if self != Kind::Fusion {
            return 0;
        }
        match group {
            'F' => 0,
            'P' => 1,
            'X' => 2,
            'E' => 3,
            'S' => 4,
            'A' => 5,
            'D' => 6,
            _ => 7,
        }
    }

    fn groups(self) -> &'static [char] {
        match self {
            Kind::Inventor => &['P', 'X', 'E', 'S', 'A', 'D'],
            Kind::SolidWorks => &['P', 'S', 'A', 'D', 'W'],
            Kind::SolidEdge => &['P', 'S', 'A', 'X', 'E', 'D'],
            Kind::Creo | Kind::Catia | Kind::Nx | Kind::Alibre => &['P', 'S', 'A'],
            // The booklet gives Fusion and Onshape tool tables for the common P, S, A, X, E recipes
            // (`Booklet::mapping`). Fusion's flow holds them too, so a volunteer's builder results
            // for them have a step to attach to. Onshape's flow is its own O recipes and the P files its
            // builder makes, P and X (`ONSHAPE_BUILDER`; some recipes only have some twins built).
            // The order a Fusion flow is shown in is `Kind::flow_rank`, not this list.
            Kind::Fusion => &['F', 'P', 'X', 'E', 'S', 'A', 'D', 'M'],
            Kind::Onshape => &['P', 'X', 'O'],
        }
    }
}

/// One flow of files: an application and, for those with yearly releases, the year. A
/// volunteer with Inventor 2022 and 2025 has two flows, each with its own files and progress.
#[derive(Clone, Copy, Debug, PartialEq, Eq, Hash)]
pub struct App {
    pub kind: Kind,
    pub year: Option<u16>,
}

impl App {
    /// "inventor-2025", or "fusion" (and "inventor" for files from before years were kept).
    pub fn key(self) -> String {
        match self.year {
            Some(y) if self.kind == Kind::Catia => format!("catia-r{y}"),
            Some(y) => format!("{}-{y}", self.kind.key()),
            None => self.kind.key().to_string(),
        }
    }

    /// "Inventor 2025", "Fusion".
    pub fn label(self) -> String {
        match self.year {
            Some(y) if self.kind == Kind::Catia => format!("CATIA V5-6R{y}"),
            Some(y) => format!("{} {y}", self.kind.label()),
            None => self.kind.label().to_string(),
        }
    }

    pub fn from_key(k: &str) -> Option<App> {
        match k.split_once('-') {
            Some((kind, year)) => {
                let kind = Kind::from_key(kind)?;
                let year = if kind == Kind::Catia {
                    year.strip_prefix('r')?
                } else {
                    year
                };
                let year: u16 = year.parse().ok()?;
                kind.years().contains(&year).then_some(App {
                    kind,
                    year: Some(year),
                })
            }
            None => Kind::from_key(k).map(|kind| App { kind, year: None }),
        }
    }

    pub fn groups(self) -> &'static [char] {
        self.kind.groups()
    }

    /// True if this app makes the recipe: its group, and not marked for another app only. Solid
    /// Edge also makes every recipe its builder makes (`SOLIDEDGE_BUILDER`), whatever the
    /// booklet marks it for, except drawings, which it has by the booklet's marks like every app.
    /// Onshape makes its O recipes and the P recipes its builder makes (`has_file` says which twins).
    pub fn makes(self, r: &Recipe) -> bool {
        let built = self.kind == Kind::SolidEdge
            && !recipe_is_drawing(&r.id)
            && SOLIDEDGE_BUILDER.split_whitespace().any(|id| id == r.id);
        built
            || self.groups().contains(&r.group)
                && (self.kind != Kind::Onshape
                    || !matches!(r.group, 'P' | 'X')
                    || ONSHAPE_BUILDER
                        .split_whitespace()
                        .any(|f| f.get(..3) == Some(r.id.as_str())))
                && r.only.as_deref().is_none_or(|o| {
                    o.split(',')
                        .flat_map(|part| part.split(" and "))
                        .any(|x| x.trim() == self.kind.label())
                })
                && !(matches!(self.kind, Kind::Nx | Kind::Alibre) && r.id == "A09")
                && !(self.kind == Kind::Catia && matches!(r.id.as_str(), "P14" | "A08" | "A09"))
    }
}

impl App {
    /// True if this app has the file: every twin of a recipe it makes, except the twins the
    /// booklet tells this app to skip (`Twin::skipped`), and that Onshape's P recipes have only
    /// the twins its builder makes (P04 a to c, P05 a to d).
    pub fn has_file(self, r: &Recipe, file_id: &str) -> bool {
        let skipped = file_id.chars().last().is_some_and(|letter| {
            if letter == 'a' {
                return r.skipped_a.iter().any(|a| a == self.kind.key());
            }
            r.twins
                .iter()
                .any(|t| t.letter == letter && t.skipped.iter().any(|a| a == self.kind.key()))
        });
        !skipped
            && (self.kind != Kind::Onshape
            || !matches!(r.group, 'P' | 'X')
            || ONSHAPE_BUILDER.split_whitespace().any(|f| f == file_id))
    }
}

#[derive(Clone, Debug)]
pub struct Step {
    pub app: App,
    /// e.g. "P04"
    pub recipe: String,
    /// 'a' for the base file, otherwise the twin letter.
    pub variant: char,
}

/// The recipe ids the Solid Edge builder makes, one per line. Generated from the builder's spec by
/// `python3 builders/gen/solidedge_recipes.py`; a test keeps it in step with the spec.
const SOLIDEDGE_BUILDER: &str = include_str!("solidedge-recipes.txt");

/// The P files the Onshape builder makes, one per line. Generated from the builder's spec by
/// `python3 builders/gen/onshape_recipes.py`; a test keeps it in step with the spec.
const ONSHAPE_BUILDER: &str = include_str!("onshape-files.txt");

/// D recipes are drawings, except D04 and D06 (a part and its drawing's model).
fn recipe_is_drawing(id: &str) -> bool {
    id.starts_with('D') && !matches!(id, "D04" | "D06")
}

pub type Companion = (&'static str, &'static [&'static str], bool);

const PDF_EXPORT: Companion = ("pdf", &["pdf"], false);
const DRAWING_DXF: Companion = ("dxf", &["dxf", "zip"], true);
const FLAT_DXF: Companion = ("dxf", &["dxf"], true);
const TOOL_LIBRARY: Companion = ("tools", &["tools"], true);
const NC_PROGRAM: Companion = ("nc", &["nc", "tap", "txt"], false);
const COMPANIONS: &[Companion] = &[PDF_EXPORT, DRAWING_DXF, FLAT_DXF, TOOL_LIBRARY, NC_PROGRAM];

impl Step {
    /// The recipe group in this flow ("fusion:F10"): its files build on each other.
    pub fn group(&self) -> String {
        format!("{}:{}", self.app.key(), self.recipe)
    }

    /// The file id, e.g. "P04c".
    pub fn file_id(&self) -> String {
        format!("{}{}", self.recipe, self.variant)
    }

    /// The step key used in URLs and the database, e.g. "inventor:P04c".
    pub fn key(&self) -> String {
        format!("{}:{}", self.app.key(), self.file_id())
    }

    pub fn is_assembly(&self) -> bool {
        self.recipe.starts_with('A')
            || matches!(self.recipe.as_str(), "F10" | "F12" | "F28" | "F30")
    }

    /// A 2D drawing (every D recipe but the parts the drawings show: D04 and D06): sent with
    /// exports of its sheets, and checked by hand.
    pub fn is_drawing(&self) -> bool {
        recipe_is_drawing(&self.recipe)
    }

    pub fn is_cam(&self) -> bool {
        self.recipe.starts_with('M')
    }

    /// Whether this companion must be sent with the design.
    pub fn companion_required(field: &str) -> bool {
        COMPANIONS
            .iter()
            .find(|c| c.0 == field)
            .is_some_and(|c| c.2)
    }

    /// Companion form fields, accepted extensions, and whether each is required.
    pub fn companions(&self) -> &'static [Companion] {
        if self.is_drawing() {
            &[PDF_EXPORT, DRAWING_DXF]
        } else if self.recipe == "F41" {
            &[FLAT_DXF]
        } else if self.recipe == "M02" && self.variant == 'a' {
            // The library is exported once; the twin only changes the Face stepover.
            &[TOOL_LIBRARY, NC_PROGRAM]
        } else if self.is_cam() {
            &[NC_PROGRAM]
        } else {
            &[]
        }
    }

    /// Accepted file extensions (lower case). `file_name` uses canonical spelling.
    pub fn extensions(&self) -> &'static [&'static str] {
        match self.app.kind {
            Kind::Inventor if self.is_drawing() => &["idw"],
            // Solid Edge's drawings are Draft documents.
            Kind::SolidEdge if self.is_drawing() => &["dft"],
            // Fusion keeps drawings online; its Fusion Archive export of one is an .f3z.
            Kind::Fusion if self.is_drawing() => &["f3z"],
            Kind::SolidWorks if self.is_drawing() => &["slddrw"],
            Kind::Inventor if self.is_assembly() => &["iam"],
            Kind::Inventor => &["ipt"],
            Kind::Fusion if self.is_cam() => &["f3d", "f3z"],
            Kind::Fusion if self.is_assembly() => &["f3z", "f3d"],
            Kind::Fusion => &["f3d"],
            Kind::SolidWorks if self.is_assembly() => &["sldasm"],
            Kind::SolidWorks => &["sldprt"],
            Kind::Creo if self.is_assembly() => &["asm"],
            Kind::Creo => &["prt"],
            Kind::Catia if self.is_assembly() => &["catproduct"],
            Kind::Catia => &["catpart"],
            Kind::Nx => &["prt"],
            Kind::SolidEdge if self.is_assembly() => &["asm"],
            Kind::SolidEdge if self.recipe.starts_with('S') => &["psm"],
            Kind::SolidEdge => &["par"],
            Kind::Alibre if self.is_assembly() => &["ad_asm"],
            Kind::Alibre if self.recipe.starts_with('S') => &["ad_smp"],
            Kind::Alibre => &["ad_prt"],
            // Onshape keeps documents online; Dutchman fetches a Part Studio into this bundle.
            Kind::Onshape => &["onshape-bundle"],
        }
    }

    /// The file id with its redo version: "P04c" for the first, "P04c-v2" after one redo.
    pub fn versioned_id(&self, version: i64) -> String {
        if version > 1 {
            format!("{}-v{version}", self.file_id())
        } else {
            self.file_id()
        }
    }

    /// The file name to save, e.g. "P04c.ipt" or, after a redo, "P04c-v2.ipt".
    pub fn file_name(&self, version: i64) -> String {
        format!(
            "{}.{}",
            self.versioned_id(version),
            match self.app.kind {
                Kind::Catia if self.is_assembly() => "CATProduct",
                Kind::Catia => "CATPart",
                Kind::Alibre if self.is_assembly() => "AD_ASM",
                Kind::Alibre if self.recipe.starts_with('S') => "AD_SMP",
                Kind::Alibre => "AD_PRT",
                _ => self.extensions().first().copied().unwrap_or("bin"),
            }
        )
    }

    pub fn parse(key: &str) -> Option<Step> {
        let (app, fid) = key.split_once(':')?;
        let app = App::from_key(app)?;
        if fid.len() != 4 || !fid.is_ascii() {
            return None;
        }
        let (recipe, v) = fid.split_at(3);
        let variant = v.chars().next()?;
        Some(Step {
            app,
            recipe: recipe.to_string(),
            variant,
        })
    }
}

/// A CAM batch member, parsed without guessing a recipe or post processor.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum CamName {
    Design(String),
    Library,
    Program { id: String, post: String },
    Post(String),
}

pub fn cam_name(name: &str) -> Option<CamName> {
    fn slug(s: &str) -> bool {
        !s.is_empty()
            && s.bytes()
                .all(|b| b.is_ascii_lowercase() || b.is_ascii_digit() || b == b'-')
    }
    if let Some(post) = name
        .strip_prefix("posts/")
        .and_then(|s| s.strip_suffix(".cps"))
    {
        return slug(post).then(|| CamName::Post(post.into()));
    }
    if name.contains(['/', '\\', ':']) {
        return None;
    }
    let (stem, ext) = name.rsplit_once('.')?;
    let (id, post) = stem
        .split_once("__")
        .map_or((stem, None), |(id, post)| (id, Some(post)));
    if id.len() != 4 || !id.is_ascii() {
        return None;
    }
    let id = format!(
        "{}{}",
        id[..3].to_ascii_uppercase(),
        id[3..].to_ascii_lowercase()
    );
    if !id.starts_with('M')
        || !id.as_bytes()[1..3].iter().all(u8::is_ascii_digit)
        || !id.as_bytes()[3].is_ascii_lowercase()
    {
        return None;
    }
    match (ext.to_ascii_lowercase().as_str(), post) {
        ("f3d" | "f3z", None) => Some(CamName::Design(id)),
        ("tools", None) if id == "M02a" => Some(CamName::Library),
        ("nc" | "tap" | "txt", Some(post)) if slug(post) => Some(CamName::Program {
            id,
            post: post.into(),
        }),
        _ => None,
    }
}

fn steps_for_recipe(app: App, r: &Recipe) -> impl Iterator<Item = Step> + '_ {
    std::iter::once('a')
        .chain(r.twins.iter().map(|t| t.letter))
        .map(move |v| Step {
            app,
            recipe: r.id.clone(),
            variant: v,
        })
        .filter(move |s| app.has_file(r, &s.file_id()))
}

pub fn steps_for(b: &Booklet, apps: &[App]) -> Vec<Step> {
    let mut out = Vec::new();
    for &app in apps {
        for g in app.groups() {
            for r in b.recipes.iter().filter(|r| r.group == *g && app.makes(r)) {
                out.extend(steps_for_recipe(app, r));
            }
        }
    }
    out
}

/// True if this step exists in the booklet.
pub fn is_valid(b: &Booklet, s: &Step) -> bool {
    let Some(r) = b.recipe(&s.recipe) else {
        return false;
    };
    if !s.app.makes(r) {
        return false;
    }
    (s.variant == 'a' || r.twins.iter().any(|t| t.letter == s.variant))
        && s.app.has_file(r, &s.file_id())
}

/// A short name for each recipe set, in our own words, for the table of contents.
pub fn title(recipe: &str) -> &'static str {
    match recipe {
        "P01" => "Block",
        "P02" => "Revolved ring",
        "P03" => "Hole",
        "P04" => "Fillet",
        "P05" => "Chamfer",
        "P06" => "Shell",
        "P07" => "Rectangular pattern",
        "P08" => "Circular pattern",
        "P09" => "Mirror",
        "P10" => "Sweep",
        "P11" => "Loft",
        "P12" => "User parameter",
        "P13" => "Offset work plane",
        "P14" => "3D sketch sweep",
        "P15" => "Appearance",
        "P16" => "Pin",
        "P17" => "Inch thread from the thread table",
        "P18" => "Pattern a cut on an earlier body",
        "P19" => "Cut up to the opposite end face",
        "P20" => "Through-all cut with a body scope",
        "P21" => "Fillet isolation",
        "P22" => "Chamfer isolation",
        "P23" => "Coil isolation",
        "P24" => "Extrusion isolation",
        "P25" => "Rectangular Pattern isolation",
        "P26" => "Revolution isolation",
        "P27" => "Shell isolation",
        "P28" => "Circular Pattern isolation",
        "P29" => "Mirror isolation",
        "P30" => "Split isolation",
        "P31" => "Sweep isolation",
        "P32" => "Loft isolation",
        "P33" => "Split face",
        "P34" => "Round edge counts",
        "P35" => "Chamfer edge counts",
        "P36" => "Hole counts",
        "P37" => "Round after upstream depth edit",
        "P38" => "Hole pattern kinds",
        "S01" => "Sheet face",
        "S02" => "Flange",
        "S03" => "Two-edge flange corner",
        "S04" => "Hem",
        "S05" => "Flat pattern",
        "S06" => "Bend relief",
        "S07" => "Corner round",
        "S08" => "Contour flange",
        "S09" => "Contour flange on an edge",
        "S10" => "Bend between faces",
        "S11" => "Unfold and refold",
        "S12" => "Cut across a bend",
        "S13" => "Holes, pattern, and mirror",
        "S14" => "Mirrored flange",
        "S15" => "Corner round, then a cut",
        "S16" => "Face isolation",
        "S17" => "Contour Flange isolation",
        "X01" => "Two profiles, one extrude",
        "X02" => "Profile with an island",
        "X03" => "Overlapping regions",
        "X04" => "Profile closed by a projected edge",
        "X05" => "Shared sketch",
        "X06" => "Arc profile",
        "X07" => "Construction line",
        "X08" => "Sketch fillet",
        "X09" => "Spline profile",
        "X10" => "Coil",
        "X11" => "Extrude to a face",
        "X12" => "Rectangular pattern directions",
        "X13" => "Revolve direction",
        "X14" => "Mirror with a fillet",
        "X15" => "Fillet after a chamfer",
        "E01" => "Extents",
        "E02" => "Operations",
        "E03" => "Split",
        "A01" => "Two parts placed",
        "A02" => "Mate",
        "A03" => "Flush",
        "A04" => "Angle",
        "A05" => "Insert",
        "A06" => "Tangent",
        "A07" => "Component pattern",
        "A08" => "Model state",
        "A09" => "View representation",
        "A10" => "Color override",
        "A11" => "Same part twice",
        "A12" => "Nested subassembly, 2 levels",
        "A13" => "Nested subassembly, 3 levels",
        "A14" => "Rigid joint",
        "A15" => "Turning motion with limits",
        "A16" => "Sliding motion with limits",
        "A17" => "Slide and turn about one axis",
        "A18" => "Motion on a plane",
        "A19" => "Turning about a point",
        "A20" => "Mirrored component",
        "A21" => "Linear pattern of a subassembly",
        "A22" => "Circular pattern of a subassembly",
        "A23" => "Linked part",
        "A24" => "Flexible subassembly",
        "A25" => "Suppressed components",
        "A26" => "Configuration switched in the assembly",
        "A27" => "Nested subassembly placements",
        "A28" => "Block angles",
        "F01" => "Block",
        "F02" => "User parameter",
        "F03" => "Fillet",
        "F04" => "Hole",
        "F05" => "Rectangular pattern",
        "F06" => "Revolved ring",
        "F07" => "Sheet metal flange",
        "F08" => "Edge flange",
        "F09" => "Flat pattern",
        "F10" => "Joints",
        "F15" => "Revolve, one side",
        "F16" => "Construction planes",
        "F17" => "Cosmetic thread",
        "F18" => "Joint origins",
        "F19" => "Base feature",
        "F20" => "Extrude, two sides",
        "F21" => "Emboss",
        "F22" => "Second body",
        "F23" => "Hole, then pattern",
        "F24" => "Body pattern",
        "F25" => "Two-distance chamfer",
        "F26" => "Sketches in components",
        "F28" => "Two components, no joints",
        "F11" => "Appearance",
        "F12" => "Joint motion and limits",
        "F13" => "Coil handedness",
        "F14" => "Box and cylinder primitives",
        "F27" => "Fillet tangency weight",
        "F29" => "Overlapping circle regions",
        "F30" => "Inserted part below two components",
        "F32" => "Flanged box, fillets, and chamfer",
        "F33" => "Plate and walls from one sketch",
        "F34" => "X-braced window cut",
        "F35" => "Countersinks at four points",
        "F36" => "Fillet with two radius groups",
        "F37" => "Extrude from another component's face",
        "F38" => "Flanges at two angles",
        "F39" => "Flange from an open sketch",
        "F40" => "Hem",
        "F41" => "Flat pattern DXF",
        "F42" => "Split face with a dependent pocket",
        "F43" => "Nested external placements",
        "F44" => "Sheet-metal Face, material side",
        "F45" => "Extrude up to another body",
        "F46" => "Body attributes after three features",
        "F47" => "Assembly constraints on existing parts",
        "F48" => "Revolve one of two touching regions",
        "F49" => "Split body, then chamfer one half",
        "F50" => "Sketches with and without a timeline entry",
        "F51" => "Two-sided extrude through all, tapered",
        "F52" => "Sheet-metal face from an L profile",
        "F53" => "Edge flange height datum",
        "F54" => "Edge flange bend position and width",
        "F55" => "Edge flange on several edges",
        "F56" => "Unfold and refold a bend",
        "F57" => "Bend from a sketch line",
        "F58" => "Flat pattern of a two-flange part",
        "F59" => "Sheet-metal rule with its own K-factor",
        "F60" => "Flange corner relief and closure",
        "F61" => "Hem on a flange edge",
        "F62" => "Contour flange from an open sketch",
        "F63" => "Closed circular thin wall extent and wall-side twins",
        "F64" => "Open-line thin wall extent and wall-side twins",
        "F65" => "Revolve unequal sides, symmetric and to plane",
        "F66" => "Extrude to cylindrical face, vertex and body",
        "F67" => "Through All cut, join and new body",
        "F68" => "Move body translate, rotate, both and after cut",
        "F69" => "Remove one of two bodies",
        "F70" => "Extrude a projected-edge profile",
        "D01" => "Block drawing",
        "D02" => "Two sheets",
        "D03" => "Section view",
        "D04" => "Bracket",
        "D05" => "Bracket drawing",
        "D06" => "Plate with a sloped corner",
        "D07" => "Two sheets, scales, and dimensions",
        "D08" => "Assembly drawing with a parts list",
        "D09" => "Drawing after a model change",
        "D10" => "Drawing companion: block with a hole",
        "D11" => "Drawing companion: bracket",
        "D12" => "Drawing companion: plate with a sloped corner",
        "D13" => "Drawing companion: block with a plain hole",
        "D14" => "Drawing companion: block with a counterbored hole",
        "D15" => "Drawing companion: plate with six holes",
        "D16" => "Drawing companion: disc with six holes",
        "D17" => "Drawing companion: open box, 1.5 mm walls",
        "D18" => "Drawing companion: open box, 2 mm walls",
        "D19" => "Drawing companion: block and pin assembly",
        "D20" => "One dimension: diameter, radius or angle",
        "D21" => "View edge display",
        "D22" => "Dimension text position",
        "N01" => "Full ellipse",
        "N02" => "Elliptical segment",
        "N03" => "Open B-spline",
        "N04" => "Periodic B-spline",
        "N05" => "Hyperbolic segment",
        "N06" => "Parabolic segment",
        "N07" => "Ellipse and lines",
        "N08" => "Full circle",
        "N09" => "Circular segment",
        "N10" => "Expression length",
        "N11" => "Spreadsheet width",
        "N12" => "Placed Part container",
        "N13" => "Group of Bodies",
        "N14" => "Body link instance",
        "N15" => "Two Part containers",
        "N16" => "Mirrored feature",
        "N17" => "Multiple transforms",
        "N18" => "Hidden shape reference",
        "N30" => "Lines and positional constraints",
        "N31" => "Signed coordinate distances",
        "N32" => "Directed line angles",
        "N33" => "Arc tangency and equality",
        "N34" => "Symmetry about a line",
        "N35" => "Radius, diameter, and driven dimensions",
        "N36" => "Block and pad direction",
        "N37" => "Signed SnellsLaw ratio",
        "N38" => "B-spline weights",
        "N39" => "Ellipse internal alignment",
        "N40" => "Symmetry about a point",
        "M01" => "CAM plate and setup",
        "M02" => "Tool library and Face",
        "M03" => "2D Adaptive",
        "M04" => "2D Pocket",
        "M05" => "2D Contour",
        "M06" => "Drilling",
        "M07" => "CAM dome and 3D Adaptive",
        "M08" => "Parallel",
        "M09" => "Scallop",
        "M10" => "Two setups",
        "M11" => "Post processor",
        "W01" => "Tube along a helix or spiral",
        "W02" => "Pattern seed pairs",
        "W03" => "Chamfer forms",
        "W04" => "Wrap",
        "W05" => "Insert Part",
        "W06" => "Sketch visibility",
        "W07" => "Construction line, circle and arc in one sketch",
        "R01" => "Sketch on a generated datum plane",
        "R02" => "Sketch on a default datum plane",
        "O01" => "Sketch curves",
        "O02" => "Extrude and cuts",
        "O03" => "Extrude up to a face and to the next",
        "O04" => "Full and partial revolve",
        "O05" => "Fillets and chamfer",
        "O06" => "Four hole types",
        "O07" => "Variables",
        "O08" => "Shell and loft",
        "O09" => "L-bracket",
        _ => "",
    }
}

/// The table-of-contents section a recipe belongs to.
pub fn section(recipe: &str) -> &'static str {
    match recipe.chars().next() {
        Some('S') => "Sheet metal",
        Some('A') => "Assemblies",
        Some('D') => "Drawings",
        Some('N') => "FreeCAD",
        Some('O') => "Onshape",
        Some('W') if matches!(recipe, "W02" | "W03" | "W04" | "W05" | "W06" | "W07") => "Feature history",
        Some('W') => "Curves",
        Some('M') => "CAM",
        Some('X' | 'E') => "Feature history",
        Some('F')
            if matches!(
                recipe,
                "F07" | "F08" | "F09" | "F38" | "F39" | "F40" | "F41"
            ) =>
        {
            "Sheet metal"
        }
        Some('F') if matches!(recipe, "F10" | "F12" | "F28" | "F30") => "Assemblies",
        Some('F') if fusion_history(recipe) => "Feature history",
        _ => "Parts",
    }
}

/// Fusion's feature-history set: F15 onward, one feature per file.
pub fn fusion_history(recipe: &str) -> bool {
    recipe
        .strip_prefix('F')
        .and_then(|n| n.parse::<u32>().ok())
        .is_some_and(|n| n >= 15)
}

/// The files this one starts from, in the same app: a twin needs its `a`; a recipe that names
/// another file ("Copy of P01a", "S01a + Flange", "Place P01a and P02a", "P03a + P16") needs those.
pub fn deps(b: &Booklet, s: &Step) -> Vec<Step> {
    let Some(r) = b.recipe(&s.recipe) else {
        return vec![];
    };
    if s.variant != 'a' {
        if twin_is_fresh(r, s.variant) {
            return vec![];
        }
        return vec![Step {
            app: s.app,
            recipe: s.recipe.clone(),
            variant: twin_base(r, s.variant),
        }];
    }
    let Ok(re) = regex::Regex::new(r"\b([PSAFXEDM]\d\d)([a-z])?\b") else {
        return vec![];
    };
    let text = crate::html::strip_tags(&r.make_html);
    let mut out: Vec<Step> = Vec::new();
    for c in re.captures_iter(&text) {
        let Some(id) = c.get(1).map(|m| m.as_str().to_string()) else {
            continue;
        };
        let variant = c
            .get(2)
            .and_then(|m| m.as_str().chars().next())
            .unwrap_or('a');
        let d = Step {
            app: s.app,
            recipe: id,
            variant,
        };
        if d.recipe != s.recipe && is_valid(b, &d) && !out.iter().any(|x| x.key() == d.key()) {
            out.push(d);
        }
    }
    out
}

/// The file a twin starts from: its `a`, unless the booklet says "from <b>c</b>" (F10f starts
/// from the slider in F10c).
pub fn twin_base(r: &Recipe, letter: char) -> char {
    r.twins
        .iter()
        .find(|t| t.letter == letter)
        .and_then(|t| t.html.strip_prefix("from <b>"))
        .and_then(|rest| rest.chars().next())
        .filter(|c| {
            c.is_ascii_lowercase()
                && *c != letter
                && (*c == 'a' || r.twins.iter().any(|t| t.letter == *c))
        })
        .unwrap_or('a')
}

/// A twin made in a new design rather than from a file (the booklet writes "new design: …"),
/// e.g. a primitive placed on a sketch point.
pub fn twin_is_fresh(r: &Recipe, letter: char) -> bool {
    r.twins
        .iter()
        .find(|t| t.letter == letter)
        .is_some_and(|t| t.html.starts_with("new design"))
}

pub fn parse_apps(csv: &str) -> Vec<App> {
    csv.split(',')
        .filter_map(|k| App::from_key(k.trim()))
        .collect()
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn every_booklet_recipe_has_a_title() {
        let b = crate::booklet::parse(include_str!("../../recipes.html")).unwrap();
        let missing: Vec<&str> = b
            .recipes
            .iter()
            .filter(|r| title(&r.id).is_empty())
            .map(|r| r.id.as_str())
            .collect();
        assert!(
            missing.is_empty(),
            "{} recipe(s) have no label in steps::title: {}",
            missing.len(),
            missing.join(", ")
        );
    }

    #[test]
    fn cam_names_match_only_the_published_rule() {
        for (name, expected) in [
            ("M03a.f3d", CamName::Design("M03a".into())),
            ("m03A.F3Z", CamName::Design("M03a".into())),
            ("m02A.TOOLS", CamName::Library),
            (
                "M03a__siemens-840d.nc",
                CamName::Program {
                    id: "M03a".into(),
                    post: "siemens-840d".into(),
                },
            ),
            (
                "m01C__fanuc.TAP",
                CamName::Program {
                    id: "M01c".into(),
                    post: "fanuc".into(),
                },
            ),
            (
                "M11b__haas.txt",
                CamName::Program {
                    id: "M11b".into(),
                    post: "haas".into(),
                },
            ),
            (
                "posts/siemens-840d.cps",
                CamName::Post("siemens-840d".into()),
            ),
        ] {
            assert_eq!(cam_name(name), Some(expected), "{name}");
        }
        for name in [
            "M03a.nc",
            "M03a__Fanuc.nc",
            "M03a__fanuc_1.nc",
            "M03a__.nc",
            "M02b.tools",
            "M01a.tools",
            "M03a__fanuc.f3d",
            "folder/M03a.f3d",
            "../M03a.f3d",
            "posts/../fanuc.cps",
            "posts/Fanuc.cps",
            "fanuc.cps",
            "M03aa.f3d",
            "M03a.exe",
            "P03a.f3d",
            "M03a__fanuc__haas.nc",
        ] {
            assert_eq!(cam_name(name), None, "{name}");
        }
    }

    #[test]
    fn cam_belongs_to_fusion_and_has_companions_and_dependencies() {
        let b =
            crate::booklet::parse(&std::fs::read_to_string("../recipes.html").unwrap()).unwrap();
        for kind in Kind::ALL {
            let app = App { kind, year: None };
            let cam = steps_for(&b, &[app])
                .into_iter()
                .filter(|s| s.is_cam())
                .count();
            assert_eq!(cam, if kind == Kind::Fusion { 25 } else { 0 });
        }
        let m02 = Step::parse("fusion:M02b").unwrap();
        assert_eq!(m02.file_name(1), "M02b.f3d");
        assert_eq!(m02.extensions(), ["f3d", "f3z"]);
        assert_eq!(m02.companions(), &[NC_PROGRAM]);
        let m02a = Step::parse("fusion:M02a").unwrap();
        assert_eq!(m02a.companions(), &[TOOL_LIBRARY, NC_PROGRAM]);
        assert!(Step::companion_required("tools"));
        assert!(!Step::companion_required("nc"));
        assert!(!Step::companion_required("pdf"));
        assert_eq!(section("M01"), "CAM");
        for (key, expected) in [
            ("fusion:M02a", "fusion:M01a"),
            ("fusion:M08a", "fusion:M07a"),
            ("fusion:M10a", "fusion:M04a"),
            ("fusion:M11b", "fusion:M11a"),
        ] {
            assert_eq!(deps(&b, &Step::parse(key).unwrap())[0].key(), expected);
        }
    }

    #[test]
    fn dependencies_come_from_the_booklet() {
        let path = concat!(env!("CARGO_MANIFEST_DIR"), "/../recipes.html");
        let src = std::fs::read_to_string(path).expect("booklet");
        let b = crate::booklet::parse(&src).expect("parse");
        let keys = |k: &str| {
            deps(&b, &Step::parse(k).expect("step"))
                .iter()
                .map(|s| s.key())
                .collect::<Vec<_>>()
        };
        assert_eq!(keys("inventor:P01b"), ["inventor:P01a"]);
        assert_eq!(keys("inventor:P04c"), ["inventor:P04a"]);
        assert_eq!(keys("inventor:P04d"), ["inventor:P04a"]);
        assert_eq!(keys("inventor:P04e"), ["inventor:P04d"]);
        assert_eq!(keys("fusion:F03c"), ["fusion:F03a"]);
        assert_eq!(keys("fusion:F03d"), ["fusion:F03c"]);
        assert!(keys("inventor:P01a").is_empty());
        assert!(keys("inventor:P02a").is_empty());
        assert_eq!(keys("inventor:P03a"), ["inventor:P01a"]);
        assert_eq!(keys("inventor:S02a"), ["inventor:S01a"]);
        assert_eq!(keys("inventor:A01a"), ["inventor:P01a", "inventor:P02a"]);
        assert_eq!(keys("inventor:A05a"), ["inventor:P03a", "inventor:P16a"]);
        assert_eq!(keys("fusion:F09a"), ["fusion:F08c"]);
        assert_eq!(keys("fusion:F12a"), ["fusion:F10a"]);
        assert_eq!(keys("fusion:F12l"), ["fusion:F12a"]);
        assert_eq!(keys("fusion:F10f"), ["fusion:F10c"]);
        assert_eq!(keys("fusion:F10g"), ["fusion:F10b"]);
        assert_eq!(keys("fusion:F08c"), ["fusion:F08a"]);
        assert_eq!(keys("fusion:F13b"), ["fusion:F13a"]);
        assert!(keys("fusion:F14b").is_empty() && keys("fusion:F14d").is_empty());
        assert!(b.recipe("F12").is_some_and(|r| r.priority
            && r.twins.len() == 11
            && r.make_html.starts_with("Copy of F10a")));
        assert!(Step::parse("fusion:F12l").is_some_and(|s| s.file_name(1) == "F12l.f3z"));
        assert_eq!(keys("solidworks:P09a"), ["solidworks:P01a"]);
        assert_eq!(keys("inventor-2025:X04a"), ["inventor-2025:P01a"]);
        assert_eq!(keys("inventor-2025:S12a"), ["inventor-2025:S11a"]);
        assert_eq!(keys("inventor-2025:S13a"), ["inventor-2025:S01a"]);
        assert_eq!(keys("inventor-2025:S13d"), ["inventor-2025:S13c"]);
        assert!(keys("inventor-2025:X02a").is_empty());
        // Inventor only: SolidWorks gets neither the feature-history sets nor the new sheet metal.
        let sw = App::from_key("solidworks-2024").expect("app");
        let inv = App::from_key("inventor-2025").expect("app");
        let has = |app: App, id: &str| steps_for(&b, &[app]).iter().any(|s| s.recipe == id);
        assert!(has(inv, "X02") && has(inv, "E01") && has(inv, "S08") && has(inv, "S07"));
        assert!(!has(sw, "X02") && !has(sw, "S08") && has(sw, "S07"));
        // The booklet's skip marks: a twin an app cannot make is not one of its steps, but the other
        // apps still get it.
        let se = App::from_key("solidedge-2026").expect("app");
        let file = |app: App, id: &str| steps_for(&b, &[app]).iter().any(|s| s.file_id() == id);
        assert!(!file(sw, "S02i") && !file(se, "S02i"));
        // S02j (the flange's own bend radius and K-factor) is SolidWorks only.
        assert!(file(sw, "S02j") && !file(se, "S02j") && !file(inv, "S02j"));
        assert!(!file(sw, "S04c") && file(se, "S04c") && !file(se, "S03f"));
        assert!(file(sw, "S03f") && file(sw, "S02h") && file(se, "S02h"));
        assert!(file(inv, "S02i") && file(inv, "S04c") && file(inv, "S03f"));
        assert!(!is_valid(&b, &Step::parse("solidworks-2024:S04c").expect("step")));
        assert!(!is_valid(&b, &Step::parse("solidedge-2026:S03f").expect("step")));
        assert!(is_valid(&b, &Step::parse("creo-13:S02i").expect("step")));
        // W01 (helix and spiral) is SolidWorks only.
        assert!(has(sw, "W01") && !has(inv, "W01"));
        assert_eq!(section("W01"), "Curves");
        assert_eq!(section("W02"), "Feature history");
        assert_eq!(section("W03"), "Feature history");
        assert_eq!(section("W04"), "Feature history");
        assert_eq!(section("W05"), "Feature history");
        assert_eq!(section("W06"), "Feature history");
        assert_eq!(section("W07"), "Feature history");
        assert!(!is_valid(
            &b,
            &Step::parse("solidworks-2024:S11a").expect("step")
        ));
        // Fusion's feature history: twins of a copy start from it; fresh ones need nothing.
        assert_eq!(keys("fusion:F16a"), ["fusion:F01a"]);
        assert_eq!(keys("fusion:F16d"), ["fusion:F16a"]);
        assert!(keys("fusion:F16f").is_empty() && keys("fusion:F15e").is_empty());
        assert_eq!(keys("fusion:F22a"), ["fusion:F01a"]);
        assert_eq!(section("F17"), "Feature history");
        assert_eq!(section("F14"), "Parts");
        // Creo makes what SolidWorks makes, saved as .prt and .asm.
        let creo = App::from_key("creo-13").expect("app");
        assert_eq!(creo.label(), "Creo 13");
        assert!(has(creo, "S07") && has(creo, "A02") && !has(creo, "S08") && !has(creo, "F01"));
        assert_eq!(keys("creo-13:P09a"), ["creo-13:P01a"]);
        assert!(Step::parse("creo-13:A02a").is_some_and(|s| s.file_name(2) == "A02a-v2.asm"));
        assert!(Step::parse("creo-12:P01a").is_some_and(|s| s.file_name(1) == "P01a.prt"));
        assert!(App::from_key("creo-14").is_none() && App::from_key("creo").is_some());
        assert_eq!(Kind::Creo.release_year(10), Some(2023));
        assert_eq!(Kind::Inventor.release_year(2025), None);
        let fu = App::from_key("fusion").expect("app");
        assert!(has(fu, "F20") && !has(inv, "F20") && !has(sw, "F20"));
    }

    #[test]
    fn catia_flows_use_the_target_v5_release_and_canonical_file_names() {
        let b = crate::booklet::parse(include_str!("../../recipes.html")).unwrap();
        let app = App::from_key("catia-r2024").unwrap();
        assert_eq!(app.label(), "CATIA V5-6R2024");
        assert_eq!(app.key(), "catia-r2024");
        assert_eq!(app.year, Some(2024));
        assert_eq!(Kind::Catia.years(), (2012..=2026).rev().collect::<Vec<_>>());
        assert_eq!(Kind::Catia.year_word(), "release");
        assert_eq!(Kind::Catia.release_year(2024), Some(2024));
        assert!(Kind::Catia.mapped());
        for key in ["catia-r2011", "catia-r2027", "catia-2024"] {
            assert!(App::from_key(key).is_none());
        }
        for (id, name, ext) in [
            ("P01a", "P01a.CATPart", "catpart"),
            ("S01a", "S01a.CATPart", "catpart"),
            ("A02a", "A02a.CATProduct", "catproduct"),
        ] {
            let step = Step::parse(&format!("catia-r2024:{id}")).unwrap();
            assert!(is_valid(&b, &step));
            assert_eq!(step.file_name(1), name);
            assert_eq!(step.extensions(), [ext]);
        }
        assert_eq!(
            Step::parse("catia-r2024:A02a").unwrap().file_name(2),
            "A02a-v2.CATProduct"
        );
        for id in ["P14a", "A08a", "A09a", "S08a", "X01a", "F01a"] {
            assert!(!is_valid(
                &b,
                &Step::parse(&format!("catia-r2024:{id}")).unwrap()
            ));
        }
        assert_eq!(
            deps(&b, &Step::parse("catia-r2024:A05a").unwrap())
                .iter()
                .map(Step::key)
                .collect::<Vec<_>>(),
            ["catia-r2024:P03a", "catia-r2024:P16a"]
        );
    }

    #[test]
    fn drawings_come_with_their_exports() {
        let b = crate::booklet::parse(include_str!("../../recipes.html")).unwrap();
        let keys = |k: &str| {
            deps(&b, &Step::parse(k).unwrap())
                .iter()
                .map(Step::key)
                .collect::<Vec<_>>()
        };
        assert_eq!(keys("fusion:D01a"), ["fusion:F01a"]);
        assert_eq!(keys("fusion:D01h"), ["fusion:D01a"]);
        assert_eq!(keys("fusion:D02a"), ["fusion:D01a"]);
        assert_eq!(keys("fusion:D03a"), ["fusion:F04a"]);
        assert_eq!(keys("solidworks-2024:D05a"), ["solidworks-2024:D04a"]);
        let d = Step::parse("fusion:D01b").unwrap();
        assert!(d.is_drawing() && d.file_name(1) == "D01b.f3z");
        assert_eq!(d.companions().len(), 2);
        let inv = Step::parse("inventor-2025:D05a").unwrap();
        assert_eq!(
            (inv.file_name(2), inv.companions().len()),
            ("D05a-v2.idw".into(), 2)
        );
        assert_eq!(
            Step::parse("solidworks-2024:D05a").unwrap().file_name(1),
            "D05a.slddrw"
        );
        let bracket = Step::parse("inventor-2025:D04a").unwrap();
        assert!(!bracket.is_drawing() && bracket.companions().is_empty());
        // Fusion makes D01 to D03 and, with the bracket (D04) and the plate (D06), its builder's parts;
        // Inventor and SolidWorks the bracket; Creo and CATIA none.
        let has = |app: &str, id: &str| {
            steps_for(&b, &[App::from_key(app).unwrap()])
                .iter()
                .any(|s| s.recipe == id)
        };
        assert!(has("fusion", "D01") && has("fusion", "D03") && has("fusion", "D04"));
        // D04 and D06 are parts, not drawings, so Fusion asks for D04a and D06a as .f3d files and
        // not for the D05 and D07 drawings of them.
        assert!(has("fusion", "D06") && !has("fusion", "D05") && !has("fusion", "D07"));
        for id in ["D04a", "D06a"] {
            let s = Step::parse(&format!("fusion:{id}")).unwrap();
            assert!(!s.is_drawing() && s.companions().is_empty());
            assert!(is_valid(&b, &s), "{id}");
            assert_eq!(s.file_name(1), format!("{id}.f3d"));
        }
        // The flow is in booklet order and each file is tracked by its own ID, so the two new
        // steps sit between D03 and D08 and nobody's done files move.
        let ids = steps_for(&b, &[App::from_key("fusion").unwrap()])
            .iter()
            .map(|s| s.file_id())
            .collect::<Vec<_>>();
        let at = |id: &str| ids.iter().position(|x| x == id).unwrap();
        assert!(at("D03a") < at("D04a") && at("D04a") < at("D06a") && at("D06a") < at("D08a"));
        assert!(has("inventor-2025", "D05") && !has("inventor-2025", "D01"));
        assert!(has("solidworks-2024", "D04") && !has("solidworks-2024", "D02"));
        assert!(!has("creo-13", "D04") && !has("catia-r2024", "D05"));
        // D06 and D07, Inventor only: a part and its two-sheet drawing.
        assert!(has("inventor-2025", "D07") && !has("solidworks-2024", "D06"));
        assert!(!Step::parse("inventor-2025:D06a").unwrap().is_drawing());
        assert_eq!(keys("inventor-2025:D07a"), ["inventor-2025:D06a"]);
        assert_eq!(
            Step::parse("inventor-2025:D07a").unwrap().file_name(1),
            "D07a.idw"
        );
        assert_eq!(section("D03"), "Drawings");
    }

    #[test]
    fn nx_flows_use_each_release_and_prt_for_parts_and_assemblies() {
        let b = crate::booklet::parse(include_str!("../../recipes.html")).unwrap();
        let releases = [
            2506, 2412, 2406, 2312, 2306, 2212, 2206, 2007, 1980, 1953, 1926, 1899, 1872, 1847, 12,
        ];
        assert_eq!(Kind::Nx.years(), releases);
        assert_eq!(Kind::Nx.year_word(), "release");
        assert!(Kind::Nx.mapped());
        for (n, year) in [
            (2506, 2025),
            (2412, 2024),
            (2007, 2020),
            (1847, 2018),
            (12, 2017),
        ] {
            assert_eq!(Kind::Nx.release_year(n), Some(year));
        }
        for n in releases {
            let key = format!("nx-{n}");
            let app = App::from_key(&key).unwrap();
            assert_eq!(app.key(), key);
            assert_eq!(app.label(), format!("NX {n}"));
            for id in ["P01a", "P14a", "P14b", "S01a", "A02a", "A08a", "A08b"] {
                let step = Step::parse(&format!("{key}:{id}")).unwrap();
                assert!(is_valid(&b, &step));
                assert_eq!(step.extensions(), ["prt"]);
                assert_eq!(step.file_name(1), format!("{id}.prt"));
                assert_eq!(step.file_name(2), format!("{id}-v2.prt"));
            }
            for id in ["A09a", "S08a", "X01a", "F01a", "D01a"] {
                assert!(!is_valid(&b, &Step::parse(&format!("{key}:{id}")).unwrap()));
            }
        }
        for key in ["nx-13", "nx-2024", "nx-2512", "nx-r2412"] {
            assert!(App::from_key(key).is_none());
        }
        assert_eq!(Kind::Nx.release_year(2024), None);
        assert_eq!(
            deps(&b, &Step::parse("nx-2412:A05a").unwrap())
                .iter()
                .map(Step::key)
                .collect::<Vec<_>>(),
            ["nx-2412:P03a", "nx-2412:P16a"]
        );
    }

    #[test]
    fn solidedge_and_alibre_flows_use_their_own_formats_and_omissions() {
        let b = crate::booklet::parse(include_str!("../../recipes.html")).unwrap();
        for (kind, releases, word, label, exts, omitted) in [
            (
                Kind::SolidEdge,
                (2019..=2026).rev().collect::<Vec<_>>(),
                "year",
                "Solid Edge",
                ["par", "psm", "asm"],
                false,
            ),
            (
                Kind::Alibre,
                (23..=29).rev().collect::<Vec<_>>(),
                "release",
                "Alibre Design",
                ["AD_PRT", "AD_SMP", "AD_ASM"],
                true,
            ),
        ] {
            assert_eq!(kind.years(), releases);
            assert_eq!(kind.year_word(), word);
            assert!(kind.mapped());
            for n in releases {
                let key = format!("{}-{n}", kind.key());
                let app = App::from_key(&key).unwrap();
                assert_eq!(app.key(), key);
                assert_eq!(app.label(), format!("{label} {n}"));
                for (id, ext) in ["P01a", "S01a", "A02a"].into_iter().zip(exts) {
                    let step = Step::parse(&format!("{key}:{id}")).unwrap();
                    assert!(is_valid(&b, &step));
                    assert_eq!(step.extensions(), [ext.to_ascii_lowercase()]);
                    assert_eq!(step.file_name(1), format!("{id}.{ext}"));
                    assert_eq!(step.file_name(2), format!("{id}-v2.{ext}"));
                }
                for id in ["P14a", "P14b", "S07a", "A08a", "A08b"] {
                    assert!(is_valid(&b, &Step::parse(&format!("{key}:{id}")).unwrap()));
                }
                for id in ["A09a", "A09b"] {
                    assert_eq!(
                        is_valid(&b, &Step::parse(&format!("{key}:{id}")).unwrap()),
                        !omitted
                    );
                }
                for id in ["S08a", "X01a", "F01a", "D01a"] {
                    // Solid Edge makes the X and E recipes too, and S08 (marked for other apps in the
                    // booklet) because its builder does, the F01/F04/F10 drawing models, and the
                    // drawings the booklet marks for it.
                    let valid = key.starts_with("solidedge")
                        && matches!(id, "X01a" | "S08a" | "F01a" | "D01a");
                    assert_eq!(
                        is_valid(&b, &Step::parse(&format!("{key}:{id}")).unwrap()),
                        valid,
                        "{key}:{id}"
                    );
                }
                assert_eq!(
                    deps(&b, &Step::parse(&format!("{key}:A05a")).unwrap())
                        .iter()
                        .map(Step::key)
                        .collect::<Vec<_>>(),
                    [format!("{key}:P03a"), format!("{key}:P16a")]
                );
            }
        }
        for key in [
            "solidedge-2018",
            "solidedge-2027",
            "alibre-22",
            "alibre-30",
            "alibre-r28",
        ] {
            assert!(App::from_key(key).is_none());
        }
    }

    #[test]
    fn onshape_is_one_flow_of_its_own_recipes_sent_as_bundles() {
        let b = crate::booklet::parse(include_str!("../../recipes.html")).unwrap();
        assert_eq!(Kind::from_key("onshape"), Some(Kind::Onshape));
        assert!(Kind::Onshape.years().is_empty() && !Kind::Onshape.mapped());
        let app = App::from_key("onshape").unwrap();
        assert_eq!(
            (app.key().as_str(), app.label().as_str()),
            ("onshape", "Onshape")
        );
        assert!(App::from_key("onshape-2026").is_none());
        let ids: Vec<String> = steps_for(&b, &[app]).iter().map(Step::file_id).collect();
        // The P and X files its builder makes (portal/src/onshape-files.txt, generated from the builder), in booklet
        // order, then its own O recipes.
        let listed: Vec<&str> = include_str!("onshape-files.txt").lines().map(str::trim).filter(|l| !l.is_empty()).collect();
        let want: Vec<String> = ids.iter().filter(|id| !id.starts_with('O')).cloned().collect();
        assert!(!want.is_empty() && want.iter().all(|id| listed.contains(&id.as_str())), "{want:?}");
        assert_eq!(ids.iter().filter(|id| id.starts_with('O')).cloned().collect::<Vec<_>>(), (1..=9).map(|n| format!("O0{n}a")).collect::<Vec<_>>());
        let step = Step::parse("onshape:O09a").unwrap();
        assert!(is_valid(&b, &step) && deps(&b, &step).is_empty());
        assert_eq!(step.extensions(), ["onshape-bundle"]);
        assert_eq!(step.file_name(2), "O09a-v2.onshape-bundle");
        assert_eq!(section("O05"), "Onshape");
        // Not in its builder's list (P17f), not an Onshape group (F01a), or not a twin (O01b).
        for key in ["onshape:P17f", "onshape:F01a", "onshape:O01b"] {
            assert!(!is_valid(&b, &Step::parse(key).unwrap()), "{key}");
        }
        for key in [
            "onshape:P01a",
            "onshape:P04c",
            "onshape:P05d",
            "onshape:P16a",
            "onshape:X09a",
        ] {
            assert!(is_valid(&b, &Step::parse(key).unwrap()), "{key}");
        }
        for kind in Kind::ALL.into_iter().filter(|k| *k != Kind::Onshape) {
            let other = App {
                kind,
                year: kind.years().first().copied(),
            };
            assert!(steps_for(&b, &[other])
                .iter()
                .all(|s| !s.recipe.starts_with('O')));
        }
    }

    #[test]
    fn keys_round_trip() {
        let s = Step {
            app: App {
                kind: Kind::Fusion,
                year: None,
            },
            recipe: "F10".into(),
            variant: 'e',
        };
        assert_eq!(s.key(), "fusion:F10e");
        let p = Step::parse("fusion:F10e").expect("parse");
        assert_eq!(p.file_name(1), "F10e.f3z");
        assert_eq!(p.file_name(2), "F10e-v2.f3z");
        assert!(Step::parse("fusion:F10").is_none());
        assert!(Step::parse("cad:P01a").is_none());
        assert!(Step::parse("inventor:P0éa").is_none());
        // A year is part of the flow: Inventor 2022 and 2025 are separate sets of files.
        let a = Step::parse("inventor-2025:P04c").expect("parse");
        assert_eq!(
            (a.app.kind, a.app.year, a.app.label()),
            (Kind::Inventor, Some(2025), "Inventor 2025".to_string())
        );
        assert_eq!(a.key(), "inventor-2025:P04c");
        assert_ne!(
            a.key(),
            Step::parse("inventor-2022:P04c").expect("parse").key()
        );
        assert!(
            Step::parse("inventor-1999:P04c").is_none()
                && Step::parse("fusion-2025:F01a").is_none()
        );
        assert_eq!(parse_apps("inventor-2025, inventor-2022,fusion").len(), 3);
    }
}
