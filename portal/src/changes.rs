//! Each recipe's own revisions, and what they mean for files made from an earlier one.
//!
//! A recipe starts at r1 (as of booklet v1.2, the oldest anyone made files from, or as first
//! published) and moves up one revision per change; the booklet shows "r2" under its ID. A
//! revision is `wording` (clearer text; a file made before it is still right), `remake` (the
//! recipe now asks for a different file) or `added` (new twins; existing files unaffected).
//!
//! Every stored file keeps the revision it was made from, so it stays a data point: it is judged
//! by the recipe as that revision gave it, and a remake only turns into a redo suggestion when the
//! file doesn't also meet today's recipe. A change to one recipe never dates the others.
//!
//! The history lives in `expect.json` under `revisions`, next to the answer key it amends.

use crate::check::{self, Expect, Measured, Verdict};
use serde::Deserialize;
use std::collections::BTreeMap;

#[derive(Clone, Copy, Debug, PartialEq, Eq, Deserialize)]
#[serde(rename_all = "snake_case")]
pub enum Kind {
    Wording,
    Remake,
    Added,
}

impl Kind {
    pub fn label(self) -> &'static str {
        match self {
            Kind::Wording => "wording only",
            Kind::Remake => "new file",
            Kind::Added => "new twins",
        }
    }
}

#[derive(Clone, Debug, Deserialize)]
pub struct Revision {
    pub rev: u32,
    /// The booklet version it shipped in, e.g. "1.6".
    pub booklet: String,
    pub kind: Kind,
    /// One line on what changed; volunteers see it next to a file made before it.
    pub what: String,
    /// For a remake: file id → what it means for that file.
    #[serde(default)]
    pub files: BTreeMap<String, FileChange>,
}

#[derive(Clone, Debug, Default, Deserialize)]
pub struct FileChange {
    /// Answers that were also right for a file made from an earlier revision (its wording allowed
    /// them). Today's answer stays right too.
    #[serde(default)]
    pub also: Vec<Expect>,
    /// The earlier revision left a value open, so files made from it are checked by hand.
    #[serde(default)]
    pub unchecked_before: bool,
    /// For a remake: what the volunteer is asked to do, shown to them.
    pub redo: Option<String>,
    /// For a remake of a base file: ask for its twins again too.
    #[serde(default)]
    pub twins: bool,
}

/// Recipe id ("P04") → its revisions after r1, oldest first.
pub type History = BTreeMap<String, Vec<Revision>>;

/// "1.12" → [1, 12], so 1.12 sorts after 1.2. Anything unparsable is empty (oldest).
pub fn ver(s: &str) -> Vec<u32> {
    s.trim()
        .trim_start_matches('v')
        .split('.')
        .map(|p| p.parse().unwrap_or(0))
        .collect()
}

/// The recipe's revision now.
pub fn current(h: &History, recipe: &str) -> u32 {
    h.get(recipe)
        .and_then(|r| r.last())
        .map(|r| r.rev)
        .unwrap_or(1)
}

/// The revision a file made from booklet `booklet` was made from.
pub fn rev_at(h: &History, recipe: &str, booklet: &str) -> u32 {
    let b = ver(booklet);
    h.get(recipe)
        .into_iter()
        .flatten()
        .filter(|r| ver(&r.booklet) <= b)
        .map(|r| r.rev)
        .max()
        .unwrap_or(1)
}

/// The recipe's revisions after `made`, oldest first.
pub fn after<'a>(h: &'a History, recipe: &str, made: u32) -> Vec<&'a Revision> {
    h.get(recipe)
        .into_iter()
        .flatten()
        .filter(|r| r.rev > made)
        .collect()
}

/// The revisions after `made` that say something about `file_id`, oldest first.
pub fn touching<'a>(
    h: &'a History,
    recipe: &str,
    file_id: &str,
    made: u32,
) -> Vec<(&'a Revision, &'a FileChange)> {
    after(h, recipe, made)
        .into_iter()
        .filter_map(|r| r.files.get(file_id).map(|f| (r, f)))
        .collect()
}

/// Problems with the history: gaps in the numbering, a booklet row whose r-number disagrees, an
/// unknown file id, a remake with nothing to ask.
pub fn validate(
    h: &History,
    booklet_rev: &dyn Fn(&str) -> Option<u32>,
    known_file: &dyn Fn(&str) -> bool,
) -> Result<(), String> {
    for (recipe, revs) in h {
        let Some(shown) = booklet_rev(recipe) else {
            return Err(format!("revisions: no recipe {recipe} in the booklet"));
        };
        let mut last = (1, Vec::new());
        for r in revs {
            if r.rev != last.0 + 1 {
                return Err(format!("{recipe}: r{} follows r{}", r.rev, last.0));
            }
            if ver(&r.booklet) < last.1 || ver(&r.booklet).iter().all(|n| *n == 0) {
                return Err(format!("{recipe} r{}: booklet version out of order", r.rev));
            }
            for (id, f) in &r.files {
                if !id.starts_with(recipe.as_str()) || !known_file(id) {
                    return Err(format!("{recipe} r{}: no file {id}", r.rev));
                }
                if r.kind == Kind::Remake && f.redo.as_deref().unwrap_or("").trim().is_empty() {
                    return Err(format!(
                        "{recipe} r{}: remake of {id} needs a redo text",
                        r.rev
                    ));
                }
            }
            last = (r.rev, ver(&r.booklet));
        }
        if shown != last.0 {
            return Err(format!(
                "{recipe}: the booklet shows r{shown}, the history ends at r{}",
                last.0
            ));
        }
    }
    Ok(())
}

/// [`check::judge`] for a file made from revision `made` of its recipe: today's recipe first, then
/// what the revision it was made from allowed.
#[allow(clippy::too_many_arguments)]
pub fn judge_at(
    file_id: &str,
    m: &Measured,
    expect: Option<&Expect>,
    siblings: &[(String, Expect)],
    own_base: Option<(&str, &Measured)>,
    recipe: &str,
    made: u32,
    h: &History,
) -> (Verdict, String, Vec<String>) {
    let later = touching(h, recipe, file_id, made);
    if later.iter().any(|(_, f)| f.unchecked_before) {
        return (
            Verdict::Unchecked,
            format!(
                "Got it, and it opens fine. Revision r{made} of {recipe} left part of it open, so we check it by hand."
            ),
            vec![],
        );
    }
    let now = check::judge(file_id, m, expect, siblings, own_base);
    if now.0 != Verdict::Mismatch {
        return now;
    }
    for (_, f) in &later {
        for alt in &f.also {
            if check::judge(file_id, m, Some(alt), &[], None).0 == Verdict::Match {
                return (
                    Verdict::Match,
                    format!("{file_id} matches the recipe as r{made} gave it."),
                    vec![],
                );
            }
        }
    }
    now
}

#[cfg(test)]
mod tests {
    use super::*;

    fn block(v: f64) -> Expect {
        Expect {
            volume: Some(v),
            bbox: Some([
                [Some(-10.0), Some(-15.0), Some(0.0)],
                [Some(10.0), Some(15.0), Some(10.0)],
            ]),
            ..Default::default()
        }
    }

    fn history() -> History {
        serde_json::from_str(
            r#"{
              "P04": [
                {"rev": 2, "booklet": "1.3", "kind": "remake", "what": "twins start from a",
                 "files": {"P04c": {"also": [{"volume": 5961.36}], "redo": "Start from P04a."}}},
                {"rev": 3, "booklet": "1.12", "kind": "wording", "what": "clearer"}
              ],
              "F13": [
                {"rev": 2, "booklet": "1.11", "kind": "remake", "what": "wire 2 mm",
                 "files": {"F13a": {"unchecked_before": true, "redo": "Section Size 2."}}}
              ]
            }"#,
        )
        .unwrap()
    }

    #[test]
    fn revisions_follow_the_booklet_they_shipped_in() {
        let h = history();
        assert!(ver("1.12") > ver("1.2"));
        assert_eq!(rev_at(&h, "P04", "1.2"), 1);
        assert_eq!(rev_at(&h, "P04", "1.6"), 2);
        assert_eq!(rev_at(&h, "P04", "1.13"), 3);
        assert_eq!(rev_at(&h, "P01", "1.2"), 1, "an unchanged recipe stays r1");
        assert_eq!(current(&h, "P04"), 3);
        assert_eq!(after(&h, "P04", 1).len(), 2);
        assert_eq!(touching(&h, "P04", "P04b", 1).len(), 0);
    }

    #[test]
    fn an_old_file_is_judged_by_the_revision_it_was_made_from() {
        let h = history();
        let from_b = Measured {
            volume: 5961.36,
            bbox: [[-10.0, -15.0, 0.0], [10.0, 15.0, 10.0]],
            bodies: 1,
            faces: 10,
        };
        let e = block(5982.83);
        let old = judge_at("P04c", &from_b, Some(&e), &[], None, "P04", 1, &h);
        assert_eq!(old.0, Verdict::Match);
        assert!(old.1.contains("as r1 gave it"));
        let new = judge_at("P04c", &from_b, Some(&e), &[], None, "P04", 2, &h);
        assert_eq!(new.0, Verdict::Mismatch, "r2 asks for it from a");
        let coil = judge_at("F13a", &from_b, Some(&e), &[], None, "F13", 1, &h);
        assert_eq!(coil.0, Verdict::Unchecked);
    }

    #[test]
    fn the_history_must_match_the_booklet() {
        let h = history();
        let shown = |r: &str| match r {
            "P04" => Some(3),
            "F13" => Some(2),
            _ => None,
        };
        assert!(validate(&h, &shown, &|_| true).is_ok());
        let stale = |r: &str| shown(r).map(|n| if r == "P04" { 2 } else { n });
        assert!(validate(&h, &stale, &|_| true).is_err());
        assert!(validate(&h, &shown, &|id| id != "F13a").is_err());
    }
}
