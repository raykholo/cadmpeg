//! The ordered list of files a volunteer makes, per app.

use crate::booklet::{Booklet, Recipe};

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum App {
    Inventor,
    Fusion,
    SolidWorks,
}

impl App {
    pub const ALL: [App; 3] = [App::Inventor, App::Fusion, App::SolidWorks];

    pub fn key(self) -> &'static str {
        match self {
            App::Inventor => "inventor",
            App::Fusion => "fusion",
            App::SolidWorks => "solidworks",
        }
    }

    pub fn label(self) -> &'static str {
        match self {
            App::Inventor => "Inventor",
            App::Fusion => "Fusion",
            App::SolidWorks => "SolidWorks",
        }
    }

    pub fn from_key(k: &str) -> Option<App> {
        App::ALL.into_iter().find(|a| a.key() == k)
    }

    fn groups(self) -> &'static [char] {
        match self {
            App::Inventor | App::SolidWorks => &['P', 'S', 'A'],
            App::Fusion => &['F'],
        }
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

impl Step {
    /// The file id, e.g. "P04c".
    pub fn file_id(&self) -> String {
        format!("{}{}", self.recipe, self.variant)
    }

    /// The step key used in URLs and the database, e.g. "inventor:P04c".
    pub fn key(&self) -> String {
        format!("{}:{}", self.app.key(), self.file_id())
    }

    pub fn is_assembly(&self) -> bool {
        self.recipe.starts_with('A') || self.recipe == "F10"
    }

    /// Accepted file extensions (lower case), the first one is what we ask for.
    pub fn extensions(&self) -> &'static [&'static str] {
        match self.app {
            App::Inventor if self.is_assembly() => &["iam"],
            App::Inventor => &["ipt"],
            App::Fusion if self.is_assembly() => &["f3z", "f3d"],
            App::Fusion => &["f3d"],
            App::SolidWorks if self.is_assembly() => &["sldasm"],
            App::SolidWorks => &["sldprt"],
        }
    }

    pub fn file_name(&self) -> String {
        format!("{}.{}", self.file_id(), self.extensions().first().copied().unwrap_or("bin"))
    }

    pub fn parse(key: &str) -> Option<Step> {
        let (app, fid) = key.split_once(':')?;
        let app = App::from_key(app)?;
        if fid.len() != 4 || !fid.is_ascii() {
            return None;
        }
        let (recipe, v) = fid.split_at(3);
        let variant = v.chars().next()?;
        Some(Step { app, recipe: recipe.to_string(), variant })
    }
}

fn steps_for_recipe(app: App, r: &Recipe) -> impl Iterator<Item = Step> + '_ {
    std::iter::once('a')
        .chain(r.twins.iter().map(|t| t.letter))
        .map(move |v| Step { app, recipe: r.id.clone(), variant: v })
}

pub fn steps_for(b: &Booklet, apps: &[App]) -> Vec<Step> {
    let mut out = Vec::new();
    for &app in apps {
        for g in app.groups() {
            for r in b.recipes.iter().filter(|r| r.group == *g) {
                out.extend(steps_for_recipe(app, r));
            }
        }
    }
    out
}

/// True if this step exists in the booklet.
pub fn is_valid(b: &Booklet, s: &Step) -> bool {
    let Some(r) = b.recipe(&s.recipe) else { return false };
    if !s.app.groups().contains(&r.group) {
        return false;
    }
    s.variant == 'a' || r.twins.iter().any(|t| t.letter == s.variant)
}

pub fn parse_apps(csv: &str) -> Vec<App> {
    csv.split(',').filter_map(|k| App::from_key(k.trim())).collect()
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn keys_round_trip() {
        let s = Step { app: App::Fusion, recipe: "F10".into(), variant: 'e' };
        assert_eq!(s.key(), "fusion:F10e");
        let p = Step::parse("fusion:F10e").expect("parse");
        assert_eq!(p.file_name(), "F10e.f3z");
        assert!(Step::parse("fusion:F10").is_none());
        assert!(Step::parse("cad:P01a").is_none());
        assert!(Step::parse("inventor:P0éa").is_none());
    }
}
