// SPDX-License-Identifier: Apache-2.0
use crate::records::feature::assembly_features::{
    DERIVED_INSTANCE_RELATION_TYPE_GUID, OCCURRENCE_PLACEMENT_TYPE_GUID,
};

const COMPONENT_INSERT_TYPE_GUID: &str = "428B5C6E-8F2C-42D7-83B7-2C09BD91F83E";
const COMPANION_TYPE_GUID: &str = "6CCF41D5-40BE-48ED-A834-18F3EAED6C57";
const NULL_GUID: &str = "00000000-0000-0000-0000-000000000000";

fn header(bytes: &mut Vec<u8>, class_tag: [u8; 3], record_index: u32) {
    bytes.extend_from_slice(&3_u32.to_le_bytes());
    bytes.extend_from_slice(&class_tag);
    bytes.extend_from_slice(&record_index.to_le_bytes());
}

fn typed_reference(bytes: &mut Vec<u8>, target: u32, type_guid: &str) {
    bytes.push(1);
    bytes.extend_from_slice(&u64::from(target).to_le_bytes());
    bytes.extend_from_slice(&36_u32.to_le_bytes());
    bytes.extend_from_slice(type_guid.as_bytes());
    bytes.extend_from_slice(&[0, 0]);
}

/// The 290-byte typed scope prefix through its null GUID.
fn typed_scope_prefix(relation: u32, identity: u64, matrix: [[f64; 4]; 4]) -> Vec<u8> {
    let mut bytes = Vec::new();
    header(&mut bytes, *b"289", 30);
    bytes.extend_from_slice(&[0; 10]);
    bytes.extend_from_slice(&identity.to_le_bytes());
    bytes.extend_from_slice(&[0; 4]);
    typed_reference(&mut bytes, relation, DERIVED_INSTANCE_RELATION_TYPE_GUID);
    bytes.extend_from_slice(&[1, 0]);
    for value in matrix.into_iter().flatten() {
        bytes.extend_from_slice(&value.to_le_bytes());
    }
    bytes.extend(crate::bytes::lp_utf16_bytes(NULL_GUID).unwrap());
    bytes
}

/// A typed 177-byte relation, its paired header, and the scope header.
fn typed_relation(carrier_type: &str, scope_type: &str, scope: u32) -> Vec<u8> {
    let mut bytes = Vec::new();
    header(&mut bytes, *b"351", 20);
    bytes.extend_from_slice(&[0; 10]);
    typed_reference(&mut bytes, 10, carrier_type);
    bytes.extend_from_slice(&[0, 0]);
    typed_reference(&mut bytes, 21, COMPANION_TYPE_GUID);
    bytes.push(0);
    typed_reference(&mut bytes, scope, scope_type);
    header(&mut bytes, *b"266", 20);
    bytes
}

#[test]
fn typed_insert_scope_reads_identity_relation_and_transform() {
    let matrix = [
        [0.0, 0.0, 1.0, 2.5],
        [0.0, 1.0, 0.0, 0.0],
        [-1.0, 0.0, 0.0, -3.5],
        [0.0, 0.0, 0.0, 1.0],
    ];
    let bytes = typed_scope_prefix(20, 17, matrix);
    assert_eq!(bytes.len(), 290);
    assert_eq!(
        super::super::exact_typed_matrix_insert_scope(&bytes, 0, 20),
        Some((matrix.try_into().unwrap(), 86, 17))
    );
    assert!(super::super::exact_typed_matrix_insert_scope(&bytes, 0, 21).is_none());
    for offset in [11, 29, 33, 42, 82, 84, 85, 214] {
        let mut changed = bytes.clone();
        changed[offset] ^= 2;
        assert!(
            super::super::exact_typed_matrix_insert_scope(&changed, 0, 20).is_none(),
            "byte {offset}"
        );
    }
    let mut other_type = bytes.clone();
    other_type[46..82].copy_from_slice(COMPANION_TYPE_GUID.as_bytes());
    assert!(super::super::exact_typed_matrix_insert_scope(&other_type, 0, 20).is_none());
    for end in 0..bytes.len() {
        assert!(super::super::exact_typed_matrix_insert_scope(&bytes[..end], 0, 20).is_none());
    }
}

#[test]
fn typed_insert_relation_names_the_carrier_and_the_scope() {
    let relation = typed_relation(
        OCCURRENCE_PLACEMENT_TYPE_GUID,
        COMPONENT_INSERT_TYPE_GUID,
        30,
    );
    let scope_at = 177 + 11;
    assert_eq!(relation.len(), scope_at);
    let mut bytes = relation.clone();
    header(&mut bytes, *b"289", 30);
    assert_eq!(
        super::super::typed_component_insert_relation(&bytes, 0, scope_at, 30),
        Some(10)
    );
    assert!(super::super::typed_component_insert_relation(&bytes, 0, scope_at, 31).is_none());
    assert!(super::super::typed_component_insert_relation(&bytes, scope_at, 0, 30).is_none());
    for offset in [11, 72, 73, 125] {
        let mut changed = bytes.clone();
        changed[offset] = 1;
        assert!(
            super::super::typed_component_insert_relation(&changed, 0, scope_at, 30).is_none(),
            "byte {offset}"
        );
    }
    for (carrier_type, scope_type) in [
        (COMPANION_TYPE_GUID, COMPONENT_INSERT_TYPE_GUID),
        (OCCURRENCE_PLACEMENT_TYPE_GUID, COMPANION_TYPE_GUID),
    ] {
        let mut other = typed_relation(carrier_type, scope_type, 30);
        header(&mut other, *b"289", 30);
        assert!(super::super::typed_component_insert_relation(&other, 0, scope_at, 30).is_none());
    }
}

#[test]
fn typed_insert_placements_survive_missing_source_bindings() {
    use crate::records::feature::scope::{DesignFeatureKind, DesignParameterScope};
    use crate::records::identity::ReferenceRun;

    let matrix: [[f64; 4]; 4] = [
        [0.0, -1.0, 0.0, 2.5],
        [1.0, 0.0, 0.0, -4.0],
        [0.0, 0.0, 1.0, 7.0],
        [0.0, 0.0, 0.0, 1.0],
    ];
    for frame in [456_usize, 460, 584, 588] {
        for name in ["Component Insert", "Komponente einfügen"] {
            let explicit = frame >= 584;
            let shift = usize::from(matches!(frame, 460 | 588)) * 4;
            let mut bytes = Vec::new();
            header(&mut bytes, *b"289", 30);
            if shift == 0 {
                bytes.extend_from_slice(&[0; 10]);
            } else {
                bytes.extend_from_slice(&[0; 9]);
                bytes.extend_from_slice(&[1, 0, 0, 0, 0]);
            }
            bytes.extend_from_slice(&19_u64.to_le_bytes());
            bytes.extend_from_slice(&[0; 4]);
            typed_reference(&mut bytes, 20, DERIVED_INSTANCE_RELATION_TYPE_GUID);
            bytes.extend_from_slice(&[1, u8::from(!explicit)]);
            if explicit {
                for value in matrix.into_iter().flatten() {
                    bytes.extend_from_slice(&value.to_le_bytes());
                }
            }
            bytes.extend(crate::bytes::lp_utf16_bytes(NULL_GUID).unwrap());
            bytes.extend_from_slice(&[0; 3]);
            let table = bytes.len();
            bytes.extend_from_slice(&1_u32.to_le_bytes());
            typed_reference(&mut bytes, 20, DERIVED_INSTANCE_RELATION_TYPE_GUID);
            bytes.extend_from_slice(&u32::MAX.to_le_bytes());
            bytes.extend(crate::bytes::lp_utf16_bytes(name).unwrap());
            let ordinal = bytes.len();
            let stored = frame + 2 * name.encode_utf16().count() - 32;
            bytes.resize(stored, 0);
            header(&mut bytes, *b"266", 30);
            let mut scope = DesignParameterScope::empty(
                "f3d:Design/BulkStream.dat:design-parameter-scope#30",
                DesignFeatureKind::ComponentInsert,
                30,
            );
            scope
                .try_edit(|draft| {
                    draft.byte_offset = 0;
                    draft.frame_length = u64::try_from(stored).unwrap();
                    draft.paired_byte_offset = u64::try_from(stored).unwrap();
                    draft.class_tag = "289".to_owned().try_into().unwrap();
                    draft.paired_class_tag = "266".to_owned().try_into().unwrap();
                    draft.reference_count_offset = u64::try_from(table).unwrap();
                    draft.reference_members = ReferenceRun::from_columns(
                        vec![20],
                        vec![u64::try_from(table + 5).unwrap()],
                        "reference_members",
                    )
                    .unwrap();
                    draft.kind_offset = u64::try_from(table + 63).unwrap();
                    draft.feature_ordinal_offset = u64::try_from(ordinal).unwrap();
                })
                .unwrap();
            scope.source_kind = (name != "Component Insert").then(|| name.to_owned());
            let read =
                |data: &[u8]| super::super::unresolved_component_insert_placement(data, &scope);
            let placement = read(&bytes).unwrap();
            assert_eq!(placement.occurrence_identity, 19);
            if explicit {
                assert_eq!(
                    placement.matrix.as_ref().unwrap().offset,
                    u64::try_from(86 + shift).unwrap()
                );
                assert_eq!(placement.transform().rows(), matrix);
            } else {
                assert!(placement.matrix.is_none());
                assert_eq!(
                    placement.transform().rows(),
                    [
                        [1.0, 0.0, 0.0, 0.0],
                        [0.0, 1.0, 0.0, 0.0],
                        [0.0, 0.0, 1.0, 0.0],
                        [0.0, 0.0, 0.0, 1.0]
                    ]
                );
            }
            for offset in [
                11,
                29 + shift,
                33 + shift,
                46 + shift,
                84 + shift,
                85 + shift,
                table - 1,
            ] {
                let mut changed = bytes.clone();
                changed[offset] ^= 2;
                assert!(read(&changed).is_none(), "frame {frame}, offset {offset}");
            }
            let guid = if explicit { 214 + shift } else { 86 + shift };
            let mut changed = bytes.clone();
            changed[guid + 4] = b'1';
            assert!(read(&changed).is_none());
            assert!(read(&bytes[..stored - 1]).is_none());
        }
    }
}
