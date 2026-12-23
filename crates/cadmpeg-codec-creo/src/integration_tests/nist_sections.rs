// SPDX-License-Identifier: Apache-2.0
//! The placed sections and the extrusion depths of the NIST CTC-01 Creo part.

use crate::test_support::test_design as design;
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::ops::shared::{Limit, Span};

/// The blind depth of an extrude that starts on its sketch plane.
fn blind_depth_mm(ir: &cadmpeg_ir::CadIr, feature_id: u32) -> f64 {
    let extrude = design::extrude(design::feature(ir, feature_id));
    let Some(Span::Between { start, end }) = &extrude.span else {
        panic!("feature {feature_id} is blind: {:#?}", extrude.span);
    };
    assert_eq!(**start, Limit::AtOrigin);
    let Limit::Amount(Dimension::Literal(length)) = &**end else {
        panic!("feature {feature_id} states a depth: {end:#?}");
    };
    length.get()
}

/// The caps of extrude 103 are at `z = 0` and `z = -100`, although some sides
/// of its profile arcs are 50 mm long. The caps of cut 3646 are at `x = 400`
/// and `x = 398`.
pub(super) fn nist_ctc_01_extrusions_reach_their_cap_planes(ir: &cadmpeg_ir::CadIr) {
    const EPS_DEPTH: f64 = 1.0e-9;
    for (feature_id, depth) in [(103, 100.0), (3646, 2.0)] {
        let stated = blind_depth_mm(ir, feature_id);
        assert!(
            (stated - depth).abs() <= EPS_DEPTH,
            "feature {feature_id}: {stated}"
        );
    }
}

/// Each `NONAME` placement closes its frame with four null fields. The frames
/// are on the top face, the lower face and the end face of the plate, and one
/// looks down from the top face.
pub(super) fn nist_ctc_01_nameless_sections_state_their_frames(ir: &cadmpeg_ir::CadIr) {
    let native = ir
        .native
        .namespace_any("creo")
        .expect("native Creo records");
    let transforms = native
        .arenas()
        .get("feature_section_transforms")
        .expect("section transforms");
    for (section, origin, normal) in [
        ("917:405276", [0.0, 0.0, 0.0], [0.0, 0.0, 1.0]),
        ("917:409356", [0.0, 0.0, 0.0], [0.0, 0.0, 1.0]),
        ("1232:411195", [0.0, 0.0, 0.0], [0.0, 0.0, -1.0]),
        ("916:422071", [0.0, 0.0, -100.0], [0.0, 0.0, 1.0]),
        ("916:432878", [400.0, 0.0, 0.0], [1.0, 0.0, 0.0]),
    ] {
        let identity = format!("creo:feature:section_transform#{section}");
        let fields = transforms
            .iter()
            .find(|record| record.id() == identity)
            .unwrap_or_else(|| panic!("section {section} states a frame"))
            .fields()
            .expect("fields");
        let vector = |name: &str| {
            fields[name]
                .as_array()
                .expect("vector")
                .iter()
                .map(|value| value.as_f64().expect("coordinate"))
                .collect::<Vec<_>>()
        };
        assert_eq!(vector("origin"), origin, "{section}");
        assert_eq!(vector("normal"), normal, "{section}");
    }
}
