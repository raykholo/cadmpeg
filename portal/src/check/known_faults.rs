//! Advice only: a known builder fault never changes the geometry verdict.
use super::Outcome;
use serde::Deserialize;
use std::collections::BTreeMap;
use std::sync::OnceLock;

#[derive(Deserialize)]
struct Fault {
    app: String,
    builder_before: String,
    app_years: Vec<u32>,
    uncut_volumes_mm3: BTreeMap<String, f64>,
    sentence: String,
}

fn version(value: &str) -> Option<[u32; 4]> {
    let parts = value
        .split('.')
        .map(str::parse)
        .collect::<Result<Vec<u32>, _>>()
        .ok()?;
    parts.try_into().ok()
}

/// Builder intake records the explicit version, or the version read from the zip's
/// results.json, in this note. Unrecognized notes and versions produce no advice.
pub fn notice(
    app: &str,
    recipe: &str,
    note: Option<&str>,
    app_version: Option<&str>,
    outcome: &Outcome,
) -> Option<String> {
    let builder = note?.strip_prefix("Fixture Builder ")?.split_once(',')?.0;
    let builder = version(builder)?;
    let year = app_version?
        .split(|c: char| !c.is_ascii_digit())
        .find(|s| !s.is_empty())?
        .parse::<u32>()
        .ok()?;
    let measured = outcome.measured.as_ref()?;
    static FAULTS: OnceLock<Vec<Fault>> = OnceLock::new();
    let faults = FAULTS.get_or_init(|| {
        serde_json::from_str(include_str!("../../known-builder-faults.json"))
            .expect("known builder faults")
    });
    for fault in faults {
        if fault.app != app
            || builder >= version(&fault.builder_before)?
            || !fault.app_years.contains(&year)
        {
            continue;
        }
        let Some(uncut) = fault.uncut_volumes_mm3.get(recipe) else {
            continue;
        };
        // A tight absolute tolerance accommodates rounded reader output without
        // confusing a small real hole with the untouched plate or disc.
        if measured.volume.is_finite() && (measured.volume - uncut).abs() <= 0.1 {
            return Some(format!(
                "{} Please rebuild this recipe with the current builder and upload it again.",
                fault.sentence
            ));
        }
    }
    None
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::check::{Measured, Verdict};

    fn outcome(volume: f64) -> Outcome {
        Outcome {
            verdict: Verdict::Mismatch,
            summary: String::new(),
            notes: vec![],
            measured: Some(Measured {
                volume,
                ..Measured::default()
            }),
            solidworks: None,
            internal: String::new(),
        }
    }

    #[test]
    fn hit_preserves_verdict() {
        let mut o = outcome(6000.0);
        for verdict in [Verdict::Mismatch, Verdict::Match] {
            o.verdict = verdict;
            assert!(notice(
                "Inventor",
                "P03a",
                Some("Fixture Builder 2026.12.14.1, Inventor version 2025"),
                Some("2025 build 1"),
                &o
            )
            .unwrap()
            .contains("current builder"));
            assert_eq!(o.verdict, verdict);
        }
    }

    #[test]
    fn correct_part_is_quiet() {
        assert!(notice(
            "Inventor",
            "P03a",
            Some("Fixture Builder 2026.12.14.1, Inventor"),
            Some("2026"),
            &outcome(5803.65)
        )
        .is_none());
    }

    #[test]
    fn unknown_and_fixed_versions_are_quiet() {
        for note in [
            None,
            Some("Fixture Builder unknown, Inventor"),
            Some("Fixture Builder 2026.12.15.1, Inventor"),
            Some("Fixture Builder garbage, Inventor"),
        ] {
            assert!(notice("Inventor", "P03a", note, Some("2026"), &outcome(6000.0)).is_none());
        }
    }

    #[test]
    fn scope_and_disc_volume() {
        let note = Some("Fixture Builder 2026.12.14.1, Inventor");
        for (app, recipe, year, volume, hit) in [
            ("Inventor", "P08a", "2026", 14137.17, true),
            ("Inventor", "P08a", "2026", 18000.0, false),
            ("Inventor", "P03a", "2024", 6000.0, false),
            ("Fusion", "P03a", "2026", 6000.0, false),
            ("Inventor", "P01a", "2026", 6000.0, false),
        ] {
            assert_eq!(
                notice(app, recipe, note, Some(year), &outcome(volume)).is_some(),
                hit
            );
        }
    }
}
