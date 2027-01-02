// SPDX-License-Identifier: Apache-2.0
//! Clean-room unit tests for long/spaced library occurrence keys and attributed
//! occurrence frame variants (issue #6588).

use super::{
    attributed, attributed_component_occurrence, common, empty_attribute_frame,
    exact_component_occurrence, plain_fixed_frame, push_ascii, COMPONENT, OCCURRENCE,
};
use crate::test_support::{indexed_header, lp_utf16};
use cadmpeg_core::serde_erase::json;
use cadmpeg_f3d_native::records::feature::assembly_features::{
    DesignComponentOccurrence, DesignOccurrenceAttributeValue,
};
use cadmpeg_f3d_native::records::mesh::DesignOccurrenceKey;

const STREAM: &str = "f3d:Design/BulkStream.dat";
const LONG_KEY: &str = "Connector-JST-XH|20165666|B2B-XH-H|21520415|21520416X4";
const SPACED_KEY: &str =
    "Wurth_Connectors_WR-TBL Wire Protector|24746875|691101710002|24746886|24746888J1";

fn decode_attributed(bytes: &[u8]) -> Option<DesignComponentOccurrence> {
    crate::test_support::with_decode_context(|ctx| {
        super::super::attributed_component_occurrence_frame(ctx, bytes, 0, bytes.len(), STREAM)
    })
}

fn fixed_frame_with_key(
    empty_attributes: bool,
    matrix: bool,
    key: &str,
    instance_name: &str,
) -> Vec<u8> {
    let mut frame = if empty_attributes {
        empty_attribute_frame(matrix)
    } else {
        plain_fixed_frame(matrix)
    };
    let shift = if empty_attributes { 4 } else { 0 };
    let key_at = 120 + shift;
    let name_at = 209 + shift + if matrix { 128 } else { 0 };
    let mut name_bytes = Vec::new();
    lp_utf16(&mut name_bytes, instance_name);
    frame.splice(name_at..name_at + 4, name_bytes);
    let mut key_bytes = Vec::new();
    lp_utf16(&mut key_bytes, key);
    frame.splice(key_at..key_at + 4 + 36 * 2, key_bytes);
    frame
}

#[test]
fn fixed_and_empty_attribute_frames_admit_long_and_spaced_library_keys() {
    let max_len_key = format!("lib|1|{}|2|U1", "P".repeat(245));
    assert_eq!(max_len_key.len(), 256);
    for key in [LONG_KEY, SPACED_KEY, max_len_key.as_str()] {
        for empty_attributes in [false, true] {
            for matrix in [false, true] {
                for name in ["", "JST:X4"] {
                    let frame = fixed_frame_with_key(empty_attributes, matrix, key, name);
                    let record =
                        exact_component_occurrence(&frame, 0, STREAM).unwrap_or_else(|| {
                            panic!("key={key} empty={empty_attributes} matrix={matrix} name={name}")
                        });
                    assert_eq!(record.occurrence_guid.as_str(), key);
                    assert_eq!(record.instance_name().unwrap_or_default(), name);
                    assert_eq!(record.transform().is_some(), matrix);
                    let expected_shift = u64::try_from(key.len() - 36).unwrap() * 2;
                    let base_owner = if matrix { 347 } else { 219 }
                        + if empty_attributes { 4 } else { 0 }
                        + u64::try_from(name.encode_utf16().count()).unwrap() * 2;
                    let wire = json::to_value(&record).unwrap();
                    assert_eq!(
                        wire["owner_entity_offset"].as_u64().unwrap(),
                        base_owner + expected_shift
                    );
                    if matrix {
                        let base_transform = 209 + if empty_attributes { 4 } else { 0 };
                        assert_eq!(
                            wire["transform_offset"].as_u64().unwrap(),
                            base_transform + expected_shift
                        );
                    }
                    let restored: DesignComponentOccurrence = json::from_value(wire).unwrap();
                    assert_eq!(restored, record);
                    let id =
                        crate::record_ids::neutral_component_occurrence_id(&record.occurrence_guid);
                    assert!(cadmpeg_ir::ids::is_valid_identity(id.as_str()));
                }
            }
        }
    }
    let too_long = format!("lib|1|{}|2|U1", "P".repeat(246));
    assert_eq!(too_long.len(), 257);
    let over = fixed_frame_with_key(false, true, &too_long, "");
    assert!(exact_component_occurrence(&over, 0, STREAM).is_none());
}

#[test]
fn spaced_and_delimited_library_keys_encode_injectively_while_preserving_raw_matching() {
    let raw_keys = [
        "a b|1|fp|2|R1",
        "a_b|1|fp|2|R1",
        "a%20b|1|fp|2|R1",
        "a:b|1|fp|2|R1",
        "a#b|1|fp|2|R1",
        "a@b|1|fp|2|R1",
        SPACED_KEY,
    ];
    let mut ids = std::collections::BTreeSet::new();
    let parent = cadmpeg_ir::ids::OccurrenceId::mint("f3d:model:occurrence#root-parent").unwrap();
    for raw in raw_keys {
        let key = DesignOccurrenceKey::try_from(raw.to_owned()).expect(raw);
        assert_eq!(key.as_str(), raw);
        let id = crate::record_ids::neutral_component_occurrence_id(&key);
        assert!(cadmpeg_ir::ids::is_valid_identity(id.as_str()), "{id}");
        assert!(ids.insert(id.as_str().to_owned()), "collision for {raw}");
        let nested = cadmpeg_f3d_native::ids::nested_occurrence_id(&parent, &id);
        assert!(cadmpeg_ir::ids::is_valid_identity(nested.as_str()));
        assert_eq!(
            crate::tree::identity_segment(&nested),
            cadmpeg_ir::ids::Identity::from(id).key_str(),
            "nested segment must not split on delimiters in {raw}"
        );
    }
    // Case folding still matches raw keys case-insensitively.
    let upper = DesignOccurrenceKey::try_from(SPACED_KEY.to_ascii_uppercase()).unwrap();
    let lower = DesignOccurrenceKey::try_from(SPACED_KEY.to_ascii_lowercase()).unwrap();
    assert_eq!(
        crate::record_ids::neutral_component_occurrence_id(&upper),
        crate::record_ids::neutral_component_occurrence_id(&lower)
    );
}

#[test]
fn attributed_frame_with_thermalloss_and_zero_byte_ordinal_prefix_decodes() {
    let build = |matrix: bool, use_double: bool| {
        let mut bytes = Vec::new();
        indexed_header(&mut bytes, *b"373", 20);
        bytes.extend_from_slice(&[0; 8]);
        bytes.push(1);
        bytes.extend_from_slice(&1_u32.to_le_bytes());
        bytes.push(1);
        bytes.extend_from_slice(&187_u64.to_le_bytes());
        bytes.extend_from_slice(&[0; 2]);
        bytes.extend_from_slice(&1_u32.to_le_bytes());
        bytes.push(1);
        bytes.extend_from_slice(&1_u32.to_le_bytes());
        push_ascii(&mut bytes, "THERMALLOSS");
        if use_double {
            push_ascii(&mut bytes, "IntrinsicMetaTypedouble");
            bytes.extend_from_slice(&0.25_f64.to_le_bytes());
        } else {
            push_ascii(&mut bytes, "IntrinsicMetaTypeHString");
            push_ascii(&mut bytes, "0.25");
        }
        // Zero-byte ordinal prefix: ordinal immediately follows the attribute run.
        bytes.extend_from_slice(&1_u32.to_le_bytes());
        lp_utf16(&mut bytes, COMPONENT);
        lp_utf16(&mut bytes, LONG_KEY);
        bytes.push(0);
        bytes.push(1);
        bytes.extend_from_slice(&187_u64.to_le_bytes());
        bytes.extend_from_slice(&[0; 2]);
        bytes.push(u8::from(!matrix));
        if matrix {
            for value in [
                1.0_f64, 0.0, 0.0, 5.0, 0.0, 1.0, 0.0, 6.0, 0.0, 0.0, 1.0, 7.0, 0.0, 0.0, 0.0, 1.0,
            ] {
                bytes.extend_from_slice(&value.to_le_bytes());
            }
        }
        bytes.extend_from_slice(&[0; 9]);
        bytes.push(1);
        bytes.extend_from_slice(&6_u64.to_le_bytes());
        bytes.extend_from_slice(&[0; 2]);
        bytes
    };
    for matrix in [false, true] {
        for use_double in [false, true] {
            let bytes = build(matrix, use_double);
            let occurrence = decode_attributed(&bytes).expect("THERMALLOSS 0-byte prefix");
            assert_eq!(occurrence.occurrence_guid.as_str(), LONG_KEY);
            assert_eq!(occurrence.occurrence_ordinal(), 1);
            assert_eq!(occurrence.transform().is_some(), matrix);
            assert!(!occurrence.lacks_attribute_run());
            let wire = json::to_value(&occurrence).unwrap();
            assert_eq!(wire["attributed"]["ordinal_prefix_bytes"], 0);
            assert_eq!(wire["attributed"]["ordinal_prefix"], 0);
            assert_eq!(wire["attributed"]["attributes"][0]["name"], "THERMALLOSS");
            if use_double {
                assert_eq!(
                    wire["attributed"]["attributes"][0]["value"],
                    json::to_value(DesignOccurrenceAttributeValue::Real(
                        cadmpeg_ir::scalar::FiniteReal::new(0.25).unwrap()
                    ))
                    .unwrap()
                );
            } else {
                assert_eq!(
                    wire["attributed"]["attributes"][0]["value"],
                    json::to_value(DesignOccurrenceAttributeValue::Text("0.25".to_owned()))
                        .unwrap()
                );
            }
            let restored: DesignComponentOccurrence = json::from_value(wire).unwrap();
            assert_eq!(restored, occurrence);
            for cut in 0..bytes.len() {
                assert!(decode_attributed(&bytes[..cut]).is_none(), "cut={cut}");
            }
            let mut trailing = bytes.clone();
            trailing.push(0x99);
            assert!(decode_attributed(&trailing).is_none());
        }
    }
}

fn prelude_payload(leading_cross_segment: bool, map: Option<u64>) -> Vec<u8> {
    let mut prelude = Vec::new();
    if leading_cross_segment {
        prelude.push(1);
        prelude.extend_from_slice(&5_u64.to_le_bytes());
        prelude.extend_from_slice(&[0, 1]);
        prelude.extend_from_slice(&1_u32.to_le_bytes());
    } else {
        prelude.push(0);
    }
    let names = ["Appearance", "Geometry", "Transform"];
    prelude.extend_from_slice(&u32::try_from(names.len()).unwrap().to_le_bytes());
    for name in names {
        push_ascii(&mut prelude, name);
    }
    prelude.push(u8::from(leading_cross_segment));
    for reference in [Some(20_u64), map, Some(187_u64)] {
        match reference {
            None => prelude.push(0),
            Some(target) => {
                prelude.push(1);
                prelude.extend_from_slice(&target.to_le_bytes());
                prelude.extend_from_slice(&[0; 2]);
            }
        }
    }
    lp_utf16(&mut prelude, "1_20");
    prelude
}

#[test]
fn property_list_without_attribute_marker_decodes_with_any_ordinal_prefix() {
    for leading_zero_terminator in [true, false] {
        for leading_cross_segment in [false, true] {
            for ordinal_prefix in [&[][..], &[0], &[1], &[0, 0], &[1, 0]] {
                let mut bytes = Vec::new();
                indexed_header(&mut bytes, *b"373", 20);
                bytes.extend_from_slice(&[0; 8]);
                bytes.push(1);
                bytes.extend_from_slice(&1_u32.to_le_bytes());
                bytes.push(1);
                bytes.extend_from_slice(&187_u64.to_le_bytes());
                bytes.extend_from_slice(&[0; 2]);
                bytes.extend_from_slice(&0_u32.to_le_bytes());
                if leading_zero_terminator {
                    bytes.push(0);
                }
                bytes.extend_from_slice(&prelude_payload(leading_cross_segment, Some(21)));
                bytes.extend_from_slice(ordinal_prefix);
                bytes.extend_from_slice(&2_u32.to_le_bytes());
                lp_utf16(&mut bytes, COMPONENT);
                lp_utf16(&mut bytes, SPACED_KEY);
                bytes.push(0);
                bytes.push(1);
                bytes.extend_from_slice(&187_u64.to_le_bytes());
                bytes.extend_from_slice(&[0; 2]);
                bytes.push(1);
                bytes.extend_from_slice(&[0; 9]);
                bytes.push(1);
                bytes.extend_from_slice(&6_u64.to_le_bytes());
                bytes.extend_from_slice(&[0; 2]);

                let occurrence = decode_attributed(&bytes).unwrap_or_else(|| {
                    panic!(
                        "term={leading_zero_terminator} cross={leading_cross_segment} prefix={ordinal_prefix:?}"
                    )
                });
                assert_eq!(occurrence.occurrence_guid.as_str(), SPACED_KEY);
                assert_eq!(occurrence.occurrence_ordinal(), 2);
                assert!(!occurrence.lacks_attribute_run());
                let wire = json::to_value(&occurrence).unwrap();
                assert_eq!(
                    wire["attributed"]["property_names"],
                    cadmpeg_core::json!(["Appearance", "Geometry", "Transform"])
                );
                assert_eq!(wire["attributed"]["property_map_record_index"], 21);
                assert_eq!(wire["attributed"]["persistent_key"], "1_20");
                assert_eq!(
                    wire["attributed"]["ordinal_prefix_bytes"],
                    ordinal_prefix.len()
                );
                let restored: DesignComponentOccurrence = json::from_value(wire).unwrap();
                assert_eq!(restored, occurrence);
                for cut in 0..bytes.len() {
                    assert!(decode_attributed(&bytes[..cut]).is_none(), "cut={cut}");
                }
            }
        }
    }
}

#[test]
fn unmarked_frame_with_two_byte_ordinal_prefix_decodes_and_keeps_grounding() {
    for grounded in [false, true] {
        for guid_marker in [None, Some(1_u8)] {
            let mut bytes = common(357, 2);
            for (i, value) in [
                1.0_f64, 0.0, 0.0, 2.0, 0.0, 1.0, 0.0, 3.0, 0.0, 0.0, 1.0, 4.0, 0.0, 0.0, 0.0, 1.0,
            ]
            .into_iter()
            .enumerate()
            {
                bytes[209 + i * 8..217 + i * 8].copy_from_slice(&value.to_le_bytes());
            }
            bytes[346] = 1;
            bytes[347..355].copy_from_slice(&7_u64.to_le_bytes());
            // Insert two-byte ordinal prefix at offset 40 (right after terminator byte 0 at 39).
            bytes.splice(40..40, [u8::from(grounded), 0]);
            if let Some(marker) = guid_marker {
                bytes.insert(46, marker);
            }
            let occurrence = decode_attributed(&bytes).expect("unmarked 2-byte prefix");
            assert!(occurrence.lacks_attribute_run());
            assert_eq!(occurrence.grounded_to_parent(), Some(grounded));
            assert_eq!(occurrence.occurrence_ordinal(), 2);
            assert_eq!(occurrence.owner_entity, 7);
            assert_eq!(occurrence.transform().unwrap().value.rows()[0][3], 2.0);
            let wire = json::to_value(&occurrence).unwrap();
            assert_eq!(wire["attributed"]["ordinal_prefix_bytes"], 2);
            assert_eq!(wire["attributed"]["ordinal_prefix"], u16::from(grounded));
            let restored: DesignComponentOccurrence = json::from_value(wire).unwrap();
            assert_eq!(restored, occurrence);
            let mut bad = bytes.clone();
            bad.push(0x01);
            assert!(decode_attributed(&bad).is_none());
        }
    }
}

#[test]
fn plain_local_reference_after_key_decodes_in_all_admitted_forms() {
    let base = attributed(LONG_KEY, 1, 2);
    let comp_ref = {
        let mut ref_bytes = vec![1];
        ref_bytes.extend_from_slice(&187_u64.to_le_bytes());
        ref_bytes.extend_from_slice(&[0; 2]);
        ref_bytes
    };
    let first_comp = base
        .windows(comp_ref.len())
        .position(|w| w == comp_ref.as_slice())
        .unwrap();
    let repeat_comp = base[first_comp + 1..]
        .windows(comp_ref.len())
        .position(|w| w == comp_ref.as_slice())
        .unwrap()
        + first_comp
        + 1;
    // The 15-byte cross-segment ref + 1-byte zero separator sits immediately before repeat_comp.
    let after_key = repeat_comp - 16;
    let local_ref = |target: u64| {
        let mut r = vec![1];
        r.extend_from_slice(&target.to_le_bytes());
        r.extend_from_slice(&[0; 2]);
        r
    };

    // 1. Plain local reference + zero separator + repeated component reference.
    let mut with_sep = base[..after_key].to_vec();
    with_sep.extend_from_slice(&local_ref(512));
    with_sep.push(0);
    with_sep.extend_from_slice(&base[repeat_comp..]);
    let occ_sep = attributed_component_occurrence(&with_sep, 0, STREAM).expect("local + 0");
    let wire_sep = json::to_value(&occ_sep).unwrap();
    assert_eq!(wire_sep["attributed"]["key_record_index"], 512);
    assert_eq!(wire_sep["attributed"]["key_segment_index"], 0);
    assert!(wire_sep["attributed"].get("source_record_index").is_none());
    assert_eq!(
        json::from_value::<DesignComponentOccurrence>(wire_sep).unwrap(),
        occ_sep
    );

    // 2. Plain local reference directly followed by repeated component reference.
    let mut direct = base[..after_key].to_vec();
    direct.extend_from_slice(&local_ref(513));
    direct.extend_from_slice(&base[repeat_comp..]);
    let occ_direct = attributed_component_occurrence(&direct, 0, STREAM).expect("local direct");
    let wire_direct = json::to_value(&occ_direct).unwrap();
    assert_eq!(wire_direct["attributed"]["key_record_index"], 513);
    assert_eq!(wire_direct["attributed"]["key_segment_index"], 0);
    assert!(wire_direct["attributed"]
        .get("source_record_index")
        .is_none());
    assert_eq!(
        json::from_value::<DesignComponentOccurrence>(wire_direct).unwrap(),
        occ_direct
    );

    // 3. Plain local reference + local source reference + repeated component reference.
    let mut with_source = base[..after_key].to_vec();
    with_source.extend_from_slice(&local_ref(514));
    with_source.extend_from_slice(&local_ref(90));
    with_source.extend_from_slice(&base[repeat_comp..]);
    let occ_source =
        attributed_component_occurrence(&with_source, 0, STREAM).expect("local + local source");
    let wire_source = json::to_value(&occ_source).unwrap();
    assert_eq!(wire_source["attributed"]["key_record_index"], 514);
    assert_eq!(wire_source["attributed"]["key_segment_index"], 0);
    assert_eq!(wire_source["attributed"]["source_record_index"], 90);
    assert_eq!(
        json::from_value::<DesignComponentOccurrence>(wire_source).unwrap(),
        occ_source
    );

    // Negative: zero target local reference must fail closed.
    let mut zero_target = base[..after_key].to_vec();
    zero_target.extend_from_slice(&local_ref(0));
    zero_target.push(0);
    zero_target.extend_from_slice(&base[repeat_comp..]);
    assert!(attributed_component_occurrence(&zero_target, 0, STREAM).is_none());

    // Negative: inline-typed local reference after key must fail closed.
    let mut typed_local = base[..after_key].to_vec();
    typed_local.push(1);
    typed_local.extend_from_slice(&512_u64.to_le_bytes());
    push_ascii(&mut typed_local, COMPONENT);
    typed_local.extend_from_slice(&[0; 2]);
    typed_local.push(0);
    typed_local.extend_from_slice(&base[repeat_comp..]);
    assert!(attributed_component_occurrence(&typed_local, 0, STREAM).is_none());

    // Negative: unknown separator byte after local reference must fail closed.
    let mut bad_sep = base[..after_key].to_vec();
    bad_sep.extend_from_slice(&local_ref(512));
    bad_sep.push(2);
    bad_sep.extend_from_slice(&base[repeat_comp..]);
    assert!(attributed_component_occurrence(&bad_sep, 0, STREAM).is_none());
}

#[test]
fn class_256_ordinal_one_fixed_matrix_remains_rejected_by_both_readers() {
    let mut frame = common(357, 1);
    for (i, value) in [
        1.0_f64, 0.0, 0.0, 2.0, 0.0, 1.0, 0.0, 3.0, 0.0, 0.0, 1.0, 4.0, 0.0, 0.0, 0.0, 1.0,
    ]
    .into_iter()
    .enumerate()
    {
        frame[209 + i * 8..217 + i * 8].copy_from_slice(&value.to_le_bytes());
    }
    frame[346] = 1;
    let end = frame.len();
    indexed_header(&mut frame, *b"333", 21);
    assert!(exact_component_occurrence(&frame, 0, STREAM).is_none());
    assert!(decode_attributed(&frame[..end]).is_none());
    assert_eq!(OCCURRENCE.len(), 36);
}
