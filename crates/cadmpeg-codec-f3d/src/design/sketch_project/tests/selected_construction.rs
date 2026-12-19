// SPDX-License-Identifier: Apache-2.0

use super::*;
use crate::design::sketch_project::release_named_construction;
use crate::records::references::DesignClassTag;
use crate::records::topology::sketch_profile::{
    DesignRegionIncidence, DesignSketchProfileOperand, DesignSketchProfileOperandDraft,
    DesignSketchProfileRegion, DesignSketchProfileRegionMember, DesignSketchProfileRegionSelection,
};

const STREAM: &str = "f3d:Design/BulkStream.dat";

fn tag(text: &str) -> DesignClassTag {
    DesignClassTag::try_from(text.to_owned()).unwrap()
}

fn member(primary: u32) -> DesignSketchProfileRegionMember {
    DesignSketchProfileRegionMember {
        kind: 3,
        kind_offset: 0,
        curve_primary_id: std::num::NonZeroU32::new(primary).unwrap(),
        curve_primary_id_offset: 0,
        curve_secondary_id: None,
        incidence_flag: false,
        incidence_values: [DesignRegionIncidence::try_from(1).unwrap(); 2],
        incidence_words_offset: 0,
    }
}

fn operand(owner: u32, named: &[u32]) -> DesignSketchProfileOperand {
    DesignSketchProfileOperand::try_new(DesignSketchProfileOperandDraft {
        sketch_absent: false,
        scope_reference_ordinal: 0,
        record_index: 10,
        byte_offset: 0,
        class_tag: tag("300"),
        asset_id: crate::records::mesh::DesignRelaxedGuidText::try_from(
            "0a1b2c3d-4e5f-4a6b-8c7d-9e0f1a2b3c4d".to_owned(),
        )
        .unwrap(),
        asset_id_offset: 32,
        entity_id: format!("Sketch_{owner}").try_into().unwrap(),
        entity_reference_offset: 80,
        compact_tail_flags: None,
        region_selection: Some(DesignSketchProfileRegionSelection {
            atomic_regions: Vec::new(),
            record_index: 13,
            byte_offset: 0,
            class_tag: tag("303"),
            region_count_offset: 0,
            regions: vec![DesignSketchProfileRegion {
                member_count_offset: 0,
                region_ordinal: 0,
                hole: false,
                members: named.iter().map(|primary| member(*primary)).collect(),
            }],
            companion_class_tag: tag("304"),
            companion_byte_offset: 0,
        }),
        paired_class_tag: tag("301"),
        paired_byte_offset: 160,
    })
    .unwrap()
}

fn curve(owner: u32, primary: u64, construction: Option<bool>) -> SketchCurveIdentity {
    let record_index = u32::try_from(primary).unwrap() + 100;
    SketchCurveIdentity {
        planar_z_noise: None,
        tail_marker: None,
        construction,
        id: format!("{STREAM}:curve#{record_index}"),
        record_index,
        owner_reference: Some(owner),
        geometry_group: None,
        class_tag: tag("308"),
        byte_offset: u64::from(record_index),
        geometry_offset: 133,
        entity_genesis: None,
        primary_id: primary.try_into().unwrap(),
        secondary_id: 0,
        geometry: None,
        fixed: None,
    }
}

#[test]
fn a_curve_named_by_a_region_selection_is_not_construction() {
    let operand = operand(42, &[1, 2]);
    let mut curves = vec![
        curve(42, 1, Some(true)),
        curve(42, 2, Some(false)),
        curve(42, 3, Some(true)),
        curve(43, 1, Some(true)),
        curve(42, 4, None),
    ];
    let released = release_named_construction(&mut curves, [(Some(STREAM), &operand)].into_iter());
    assert_eq!(released, 1);
    let state: Vec<_> = curves.iter().map(|curve| curve.construction).collect();
    assert_eq!(
        state,
        [Some(false), Some(false), Some(true), Some(true), None]
    );
}

#[test]
fn a_selection_of_another_stream_releases_no_curve() {
    let operand = operand(42, &[1]);
    let mut curves = vec![curve(42, 1, Some(true))];
    let released = release_named_construction(
        &mut curves,
        [(Some("f3d:Other/BulkStream.dat"), &operand)].into_iter(),
    );
    assert_eq!(released, 0);
    assert_eq!(curves[0].construction, Some(true));
}
