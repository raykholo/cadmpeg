//! What each booklet revision means for files already made from an older one.
//!
//! A change is either `wording` (clearer text; a file made before it is still right) or `remake`
//! (the recipe now asks for a different file). Every stored file keeps the booklet version it was
//! made from, so it stays a data point: it is judged by the recipe as that booklet gave it, and a
//! remake only turns into a redo suggestion when the file doesn't also meet today's recipe.
//!
//! The record lives in `expect.json` under `changes`, next to the answer key it amends.

use crate::check::{self, Expect, Measured, Verdict};
use serde::Deserialize;
use std::collections::BTreeMap;

#[derive(Clone, Copy, Debug, PartialEq, Eq, Deserialize)]
#[serde(rename_all = "snake_case")]
pub enum Kind {
    Wording,
    Remake,
}

#[derive(Clone, Debug, Deserialize)]
pub struct Change {
    /// The booklet version that made the change, e.g. "1.6".
    pub booklet: String,
    pub kind: Kind,
    /// One line on what changed, for us.
    pub what: String,
    /// File id → what the change means for that file.
    pub files: BTreeMap<String, FileChange>,
}

#[derive(Clone, Debug, Default, Deserialize)]
pub struct FileChange {
    /// Answers that were also right for a file made from an older booklet (its wording allowed
    /// them). Today's answer stays right too.
    #[serde(default)]
    pub also: Vec<Expect>,
    /// The older booklet left a value open, so files made from it are checked by hand.
    #[serde(default)]
    pub unchecked_before: bool,
    /// For a remake: what the volunteer is asked to do, shown to them.
    pub redo: Option<String>,
    /// For a remake of a base file: ask for its twins again too.
    #[serde(default)]
    pub twins: bool,
}

/// "1.12" → [1, 12], so 1.12 sorts after 1.2. Anything unparsable is empty (oldest).
pub fn ver(s: &str) -> Vec<u32> {
    s.trim()
        .trim_start_matches('v')
        .split('.')
        .map(|p| p.parse().unwrap_or(0))
        .collect()
}

/// Every change made after `booklet` that touches `file_id`, oldest first. A file with no
/// booklet version (made before versions were recorded) is taken as current.
pub fn since<'a>(
    changes: &'a [Change],
    file_id: &str,
    booklet: Option<&str>,
) -> Vec<(&'a Change, &'a FileChange)> {
    let Some(b) = booklet.map(ver) else {
        return vec![];
    };
    let mut out: Vec<_> = changes
        .iter()
        .filter(|c| ver(&c.booklet) > b)
        .filter_map(|c| c.files.get(file_id).map(|f| (c, f)))
        .collect();
    out.sort_by_key(|(c, _)| ver(&c.booklet));
    out
}

/// Problems with the record: unknown versions or file ids, a remake with nothing to ask.
pub fn validate(changes: &[Change], known: &dyn Fn(&str) -> bool) -> Result<(), String> {
    for c in changes {
        if ver(&c.booklet).iter().all(|n| *n == 0) {
            return Err(format!("change \"{}\": no booklet version", c.what));
        }
        for (id, f) in &c.files {
            if !known(id) {
                return Err(format!("change {}: no file {id} in the booklet", c.booklet));
            }
            if c.kind == Kind::Remake && f.redo.as_deref().unwrap_or("").trim().is_empty() {
                return Err(format!(
                    "change {}: remake of {id} needs a redo text",
                    c.booklet
                ));
            }
        }
    }
    Ok(())
}

/// [`check::judge`] for a file made from `booklet`: today's recipe first, then what the booklet
/// it was made from allowed.
pub fn judge_at(
    file_id: &str,
    m: &Measured,
    expect: Option<&Expect>,
    siblings: &[(String, Expect)],
    own_base: Option<(&str, &Measured)>,
    booklet: Option<&str>,
    changes: &[Change],
) -> (Verdict, String, Vec<String>) {
    let later = since(changes, file_id, booklet);
    let b = booklet.unwrap_or("");
    if later.iter().any(|(_, f)| f.unchecked_before) {
        return (
            Verdict::Unchecked,
            format!(
                "Got it, and it opens fine. Booklet v{b} left part of this recipe open, so we check it by hand."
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
                    format!("{file_id} matches the recipe as booklet v{b} gave it."),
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

    fn record() -> Vec<Change> {
        serde_json::from_str(
            r#"[
              {"booklet": "1.3", "kind": "remake", "what": "twins start from a",
               "files": {"P04c": {"also": [{"volume": 5961.36}], "redo": "Start from P04a."}}},
              {"booklet": "1.11", "kind": "remake", "what": "wire 2 mm",
               "files": {"F13a": {"unchecked_before": true, "redo": "Section Size 2."}}},
              {"booklet": "1.12", "kind": "wording", "what": "clearer", "files": {"P04c": {}}}
            ]"#,
        )
        .unwrap()
    }

    #[test]
    fn versions_sort_as_numbers() {
        assert!(ver("1.12") > ver("1.2"));
        assert!(ver("v1.3") < ver("1.10"));
    }

    #[test]
    fn an_old_file_is_judged_by_the_booklet_it_was_made_from() {
        let ch = record();
        let from_b = Measured {
            volume: 5961.36,
            bbox: [[-10.0, -15.0, 0.0], [10.0, 15.0, 10.0]],
            bodies: 1,
            faces: 10,
        };
        let e = block(5982.83);
        let old = judge_at("P04c", &from_b, Some(&e), &[], None, Some("1.2"), &ch);
        assert_eq!(old.0, Verdict::Match);
        assert!(old.1.contains("as booklet v1.2 gave it"));
        let new = judge_at("P04c", &from_b, Some(&e), &[], None, Some("1.3"), &ch);
        assert_eq!(new.0, Verdict::Mismatch, "1.3 asks for it from a");
        assert_eq!(since(&ch, "P04c", Some("1.2")).len(), 2);
        assert!(since(&ch, "P04c", None).is_empty());
        let coil = judge_at("F13a", &from_b, Some(&e), &[], None, Some("1.10"), &ch);
        assert_eq!(coil.0, Verdict::Unchecked);
    }

    #[test]
    fn the_record_is_checked() {
        let ch = record();
        assert!(validate(&ch, &|id| id != "F13a").is_err());
        assert!(validate(&ch, &|_| true).is_ok());
    }
}
