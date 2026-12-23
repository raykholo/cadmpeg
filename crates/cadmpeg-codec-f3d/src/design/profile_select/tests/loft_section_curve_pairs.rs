// SPDX-License-Identifier: Apache-2.0
//! The reason of a Loft section whose curve selections name no region.

use super::super::unresolved_curves_reason;
use crate::record_ids::neutral_sketch_id;
use crate::records::sketch_placement::DesignSketchPlacement;
use crate::records::topology::entity_selection::{
    DesignProfileCurveEntry, DesignProfileCurveLoop, DesignProfileCurveSelection,
    DesignProfileRegionGroup,
};
use crate::test_support::stream_sketch_curve;
use cadmpeg_ir::design::ids::SketchId;

/// The entity suffix of the Sketch that the selection names.
const OWNER: u32 = 172;

fn sketch() -> SketchId {
    neutral_sketch_id(&DesignSketchPlacement {
        display_name: None,
        frame: crate::records::sketch_placement::DesignSketchFrame::new(
            0,
            crate::records::sketch_placement::DesignSketchFrameForm::ScopeCompact,
        )
        .unwrap(),
        id: "stream:placement#20".to_owned(),
        scope_record_index: Some(7),
        entity_id: crate::records::identity::DesignEntityId::try_from(format!("0_{OWNER}"))
            .unwrap(),
        visibility: None,
        class_tag: crate::records::references::DesignClassTag::try_from("277".to_owned()).unwrap(),
        record_index: 20,
        paired_class_tag: crate::records::references::DesignClassTag::try_from("277".to_owned())
            .unwrap(),
    })
}

/// A selection of one ring that names `pairs` in the Sketch of [`OWNER`].
fn selection(pairs: &[(u64, u64)]) -> DesignProfileCurveSelection {
    DesignProfileCurveSelection {
        id: "stream:selection#100".to_owned(),
        scope_record_index: 7,
        group_record_index: 9,
        group_member_ordinal: 0,
        record_index: 100,
        byte_offset: 0,
        owner_text: OWNER.to_string(),
        owner_text_offset: 0,
        sketch_scope_record_index: 7,
        sketch_scope_offset: 0,
        scope_sketch_containers: Vec::new(),
        identity_record_offset: 0,
        identity_end_offset: 0,
        lost_reference_records: Vec::new(),
        groups: vec![DesignProfileRegionGroup {
            region: vec![DesignProfileCurveLoop {
                entries: pairs
                    .iter()
                    .map(|&(primary_id, secondary_id)| DesignProfileCurveEntry {
                        primary_id,
                        secondary_id,
                        ..DesignProfileCurveEntry::default()
                    })
                    .collect(),
                outer: true,
            }],
            further: Vec::new(),
        }],
    }
}

#[test]
fn the_reason_names_the_curve_pairs_that_the_sketch_does_not_hold() {
    let mut held = stream_sketch_curve(31, 1, 101);
    held.owner_reference = Some(OWNER);
    let mut other_sketch = stream_sketch_curve(32, 2, 102);
    other_sketch.owner_reference = Some(OWNER + 1);
    let curves = [held, other_sketch];
    let reason = |pairs: &[(u64, u64)]| {
        unresolved_curves_reason("stream", &[&selection(pairs)], &sketch(), &curves)
    };
    // A zero secondary identity names the curve by its primary identity.
    for pairs in [[(1, 101)], [(1, 0)]] {
        assert!(reason(&pairs).contains("bound no unique region"));
    }
    let absent = reason(&[(1, 101), (77, 0), (1, 5), (2, 102), (77, 0)]);
    assert!(
        absent.contains("curve identity pairs [(1, 5), (2, 102), (77, 0)]"),
        "{absent}"
    );
}
