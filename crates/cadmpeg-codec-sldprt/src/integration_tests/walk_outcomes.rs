// SPDX-License-Identifier: Apache-2.0

use std::path::{Path, PathBuf};

use crate::loss::SldprtLossCode;

use super::decode;

/// One row per corpus part: `path | outcome`. The outcome is `ends` where
/// no feature-input archive walk stopped, else the `; `-separated stops in
/// report order, each `section: class`.
///
/// To update the table after an intended change to a walk outcome, run
/// `WALK_OUTCOMES_PRINT=1 cargo test -p cadmpeg-codec-sldprt walk_outcomes --
/// --nocapture`, review the printed rows against the diff of this table, and
/// replace the changed rows. A row that moves from a stop to `ends` is the
/// expected result of a reader fix.
const OUTCOMES: &str = "\
corpus/nist-pmi/sldprt/nist_ftc_06_asme1_rd_sw1802.SLDPRT | Contents/Config-0-ResolvedFeatures: Bad message: moDetailFolder_c: folder u32 0
corpus/nist-pmi/sldprt/nist_ftc_08_asme1_rc_sw1802.SLDPRT | ends
corpus/sldprt/Pair1/plane_front_blind.SLDPRT | ends
corpus/sldprt/Pair1/plane_front_flip.SLDPRT | ends
corpus/sldprt/Pair1/plane_right_blind.SLDPRT | ends
corpus/sldprt/Pair1/plane_top_blind.SLDPRT | ends
corpus/sldprt/Pair2/extrude_start_offset_flip.SLDPRT | Contents/Config-0-ResolvedFeatures: Unknown class name \"\"
corpus/sldprt/Pair2/extrude_start_offset_pos.SLDPRT | Contents/Config-0-ResolvedFeatures: Unknown class name \"\"
corpus/sldprt/Pair3/sketch_concentric_one_dim.SLDPRT | ends
corpus/sldprt/Pair3/sketch_concentric_ring.SLDPRT | ends
corpus/sldprt/Pair4/sketch_arcs_cw_ccw.SLDPRT | ends
corpus/sldprt/Pair4/sketch_ellipse.SLDPRT | ends
corpus/sldprt/Pair4/sketch_parabola.SLDPRT | Contents/Config-0-ResolvedFeatures: Unknown class name \"sgParabolaHandle\"
corpus/sldprt/Pair5/revolve_90_default.SLDPRT | ends
corpus/sldprt/Pair5/revolve_90_flipped.SLDPRT | ends
corpus/sldprt/cut_blind_default.SLDPRT | ends
corpus/sldprt/cut_blind_flip.SLDPRT | ends
corpus/sldprt/cut_two_dir_unequal.SLDPRT | ends
corpus/sldprt/extrude_two_dir_through_all.SLDPRT | ends
corpus/sldprt/extrude_two_dir_unequal.SLDPRT | ends
corpus/sldprt/extrude_up_to_vertex_high.SLDPRT | ends
corpus/sldprt/extrude_up_to_vertex_low.SLDPRT | ends
";

/// The `Config-N` section and stop class of each archive-walk stop message.
fn stop_class(message: &str) -> String {
    let rest = message
        .split_once("it stopped in ")
        .map_or(message, |(_, rest)| rest);
    let (section, reason) = rest.split_once(" on ").unwrap_or(("", rest));
    let class = if let Some((_, class)) = reason.split_once("no rule for class ") {
        format!("Unknown class name {class:?}")
    } else if let Some((_, text)) = reason.split_once("a rule refused it: ") {
        format!("Bad message: {text}")
    } else if reason.contains("past the end of the stream") {
        "End of stream".to_owned()
    } else {
        format!("Other {reason}")
    };
    format!("{section}: {class}")
}

fn corpus_parts(dir: &Path, found: &mut Vec<PathBuf>) {
    for entry in std::fs::read_dir(dir).unwrap() {
        let path = entry.unwrap().path();
        if path.is_dir() {
            corpus_parts(&path, found);
        } else if path
            .extension()
            .is_some_and(|ext| ext.eq_ignore_ascii_case("sldprt"))
        {
            found.push(path);
        }
    }
}

/// Where the archive walk of every corpus part ends or stops, and the class
/// of each stop. Any change to a walk outcome shows as a diff of the table.
#[test]
fn walk_outcomes_of_the_corpus_match_the_pinned_table() {
    let root = Path::new(env!("CARGO_MANIFEST_DIR")).join("../../");
    let mut parts = Vec::new();
    corpus_parts(&root.join("corpus"), &mut parts);
    parts.sort();
    assert!(!parts.is_empty());
    let code = SldprtLossCode::FeatureInputArchiveWalkStopped.kind();
    let rows: Vec<String> = parts
        .iter()
        .map(|part| {
            let decoded = decode(std::fs::read(part).unwrap());
            let stops: Vec<String> = decoded
                .report()
                .losses
                .iter()
                .filter(|loss| loss.code == code)
                .map(|loss| stop_class(&loss.message))
                .collect();
            let outcome = if stops.is_empty() {
                "ends".to_owned()
            } else {
                stops.join("; ")
            };
            let name = part
                .strip_prefix(&root)
                .unwrap()
                .to_string_lossy()
                .replace('\\', "/");
            format!("{name} | {outcome}")
        })
        .collect();
    let actual = rows.join("\n");
    if std::env::var_os("WALK_OUTCOMES_PRINT").is_some() {
        println!("{actual}");
    }
    let expected: Vec<&str> = OUTCOMES.lines().collect();
    assert_eq!(
        rows.iter().map(String::as_str).collect::<Vec<_>>(),
        expected,
        "walk outcome table changed"
    );
}
