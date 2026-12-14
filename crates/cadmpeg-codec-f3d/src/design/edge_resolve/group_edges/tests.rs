// SPDX-License-Identifier: Apache-2.0

use super::member_slots;
use cadmpeg_core::serde_erase::json;

#[test]
fn a_member_keeps_the_selected_edge_that_it_states() {
    assert_eq!(
        member_slots(&[Some(7), Some(9)], &[7, 8], true),
        [Some(7), None]
    );
}

/// The order of the members does not give the edges that are left over.
#[test]
fn an_edge_that_no_member_states_belongs_to_the_set() {
    assert_eq!(
        member_slots(&[Some(7), None, None], &[7, 8], true),
        [Some(7), None, None]
    );
    assert_eq!(
        member_slots(&[None, None, None, None], &[7, 9, 8], true),
        [None, None, None, None]
    );
}

#[test]
fn one_member_takes_one_selected_edge() {
    assert_eq!(member_slots(&[None], &[8], true), [Some(8)]);
    assert_eq!(member_slots(&[None], &[8, 9], true), [None]);
    assert_eq!(member_slots(&[None], &[8], false), [None]);
}

#[test]
fn equal_radius_blend_edges_fill_only_the_unresolved_member_positions() {
    assert_eq!(
        super::blend_member_slots(&[None, Some(7), None, Some(3)], &[9, 3, 5, 7]),
        Some(vec![Some(5), Some(7), Some(9), Some(3)])
    );
}

#[test]
fn blend_member_order_requires_a_bijection_with_the_edge_set() {
    for (members, slots) in [
        (vec![Some(3), None, None], vec![3, 5]),
        (vec![Some(3), None], vec![3, 5, 7]),
        (vec![Some(3), Some(3), None], vec![3, 5, 7]),
        (vec![Some(3), None], vec![3, 3]),
        (vec![Some(9), None], vec![3, 5]),
        (vec![Some(3), Some(5)], vec![3, 5]),
    ] {
        assert_eq!(super::blend_member_slots(&members, &slots), None);
    }
}

#[test]
fn only_a_blend_proven_group_assumes_member_order_and_charges_a_loss() {
    use super::{bind, GroupEdges};
    use crate::records::topology::construction::DesignConstructionOperandGroup;
    let group: DesignConstructionOperandGroup = json::from_value(cadmpeg_core::json!({
        "id": "f3d:test:group-2",
        "scope_record_index": 1, "scope_reference_ordinal": 0,
        "record_index": 2, "byte_offset": 0, "class_tag": "300",
        "members": [10, 11], "member_offsets": [0, 11],
        "frame": {
            "layout": "counted", "member_count_offset": 0,
            "identity_record_index": 9, "identity_record_offset": 0,
            "opaque_index": 1, "opaque_index_offset": 18,
            "opaque_scalar": 1.0, "opaque_scalar_offset": 22, "variant": false
        },
        "role": 0x10_0000_0000u64, "role_offset": 0,
        "paired_class_tag": "258", "paired_byte_offset": 0
    }))
    .expect("synthetic group");
    let selected = [(group.id.clone(), GroupEdges::state(4, [7, 5]))].into();
    for eligible in [false, true] {
        let allowed = if eligible {
            [group.id.clone()].into()
        } else {
            std::collections::HashSet::new()
        };
        let mut groups = [group.clone()];
        let mut losses = Vec::new();
        bind(&mut groups, &selected, &[], &[], &allowed, &mut losses);
        let bound = groups[0].selected.as_ref().expect("selection");
        assert_eq!(bound.slots, [7, 5]);
        if eligible {
            assert_eq!(bound.member_slots, [Some(5), Some(7)]);
            assert!(bound.inferred);
            assert_eq!(losses.len(), 1);
            assert_eq!(
                losses[0].code.local_code(),
                "feature.fillet-member-edge-order-assumed"
            );
        } else {
            assert_eq!(bound.member_slots, [None, None]);
            assert!(!bound.inferred);
            assert!(losses.is_empty());
        }
    }
}

#[test]
fn historical_member_evidence_distinguishes_aliases_and_failures() {
    use crate::records::topology::construction::{
        DesignMemberEvidence as E, DesignMemberUnresolved as R,
    };
    let mut selected = std::collections::HashMap::new();
    let mut resolve = |candidates, conflict, foreign, ordinal| {
        super::member_evidence(
            candidates,
            true,
            conflict,
            foreign,
            &[7, 8],
            ordinal,
            &mut selected,
        )
    };
    let evidence = vec![
        resolve(vec![7], false, false, 0),
        resolve(vec![7], false, false, 1),
        resolve(vec![], false, false, 2),
        resolve(vec![7, 8], true, false, 3),
        resolve(vec![7, 8], false, false, 4),
        resolve(vec![7], false, true, 5),
        resolve(vec![9], false, false, 6),
    ];
    assert_eq!(
        evidence,
        vec![
            E::Edge { slot: 7 },
            E::Alias { slot: 7, member: 0 },
            E::Unresolved {
                reason: R::MissingIdentity,
                candidates: vec![]
            },
            E::Unresolved {
                reason: R::ConflictingIdentities,
                candidates: vec![7, 8]
            },
            E::Unresolved {
                reason: R::MultipleCandidates,
                candidates: vec![7, 8]
            },
            E::Unresolved {
                reason: R::DifferentInputState,
                candidates: vec![7]
            },
            E::Unresolved {
                reason: R::NotSelected,
                candidates: vec![9]
            },
        ]
    );
    let wire = json::to_value(&evidence).expect("serialize evidence");
    let restored: Vec<E> = json::from_value(wire).expect("deserialize evidence");
    assert_eq!(restored, evidence);
}

#[test]
fn an_unproven_candidate_is_not_an_alias_of_a_seed() {
    use crate::records::topology::construction::{
        DesignMemberEvidence as E, DesignMemberUnresolved as R,
    };
    let mut selected = [(7, 0)].into();
    assert_eq!(
        super::member_evidence(vec![7], false, false, false, &[7, 8], 1, &mut selected),
        E::Unresolved {
            reason: R::MissingIdentity,
            candidates: vec![7]
        }
    );
}
