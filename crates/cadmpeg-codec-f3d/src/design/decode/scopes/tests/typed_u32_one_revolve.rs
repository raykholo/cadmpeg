// SPDX-License-Identifier: Apache-2.0

use super::super::parameter_scope::parse_parameter_scope_with_type_guid;
use super::super::path_feature::exact_path_feature_construction;
use crate::records::feature::extrude::DesignExtrudeOperation;
use crate::records::feature::path_features::{
    DesignPathFeatureConstruction, DesignRevolveConstruction,
};
use crate::records::parameters::DesignParameterOwner;
use crate::records::references::DesignClassTag;
use crate::test_support::{indexed_header, lp_utf16};
use cadmpeg_core::serde_erase::json;

const REVOLVE_TYPE_GUID: &str = "E3849A15-2FC6-42A0-AF3A-2F1D7273B406";
const TYPE_GUID: &str = "D91D429C-1BB5-4640-B49F-69AF14F463E9";
const SCOPE: u32 = 70;
const ANGLE: u32 = 95;
const STREAM: &str = "f3d:Design/BulkStream.dat";

#[derive(Clone)]
struct Fixture {
    references: usize,
    operation: u32,
    extent_kind: u32,
    direction_kind: u8,
    u32_one: u32,
    angle_reference: u32,
    typed: bool,
}

impl Fixture {
    fn new(references: usize) -> Self {
        Self {
            references,
            operation: 4,
            extent_kind: 2,
            direction_kind: 0,
            u32_one: 1,
            angle_reference: ANGLE,
            typed: true,
        }
    }

    fn bytes(&self) -> Vec<u8> {
        fn marked(bytes: &mut Vec<u8>, record: u32) {
            bytes.push(1);
            bytes.extend_from_slice(&record.to_le_bytes());
            bytes.extend_from_slice(&[0; 6]);
        }
        let mut bytes = Vec::new();
        indexed_header(&mut bytes, *b"331", SCOPE);
        bytes.extend_from_slice(&[0; 10]);
        bytes.extend_from_slice(&self.operation.to_le_bytes());
        bytes.extend_from_slice(&self.extent_kind.to_le_bytes());
        bytes.push(self.direction_kind);
        bytes.extend_from_slice(&self.u32_one.to_le_bytes());
        if self.typed {
            bytes.push(1);
            bytes.extend_from_slice(&u64::from(self.angle_reference).to_le_bytes());
            bytes.extend_from_slice(&36_u32.to_le_bytes());
            bytes.extend_from_slice(TYPE_GUID.as_bytes());
            bytes.extend_from_slice(&[0; 2]);
        } else {
            marked(&mut bytes, self.angle_reference);
        }
        let table = [79_u32, 80, 81, 82, 91, 92, 93, 94, ANGLE, 96];
        let table = &table[table.len() - self.references..];
        let padding = 400 - bytes.len() - 90 - 11 * table.len();
        bytes.extend(std::iter::repeat_n(0, padding));
        bytes.extend_from_slice(&u32::try_from(table.len()).unwrap().to_le_bytes());
        for &record in table {
            marked(&mut bytes, record);
        }
        bytes.extend_from_slice(&17_u32.to_le_bytes());
        lp_utf16(&mut bytes, "Révolution");
        let mut tail = vec![0; 78];
        tail[0..4].copy_from_slice(&2_u32.to_le_bytes());
        tail[31..35].copy_from_slice(&16_u32.to_le_bytes());
        bytes.extend_from_slice(&tail);
        indexed_header(&mut bytes, *b"258", SCOPE);
        bytes
    }

    fn decode(&self) -> Option<DesignRevolveConstruction> {
        let bytes = self.bytes();
        let records = crate::design::test_support::indexed_record_offsets_for_test(&bytes);
        let class_tag = DesignClassTag::try_from("331".to_owned()).unwrap();
        let mut scope = parse_parameter_scope_with_type_guid(
            &bytes,
            &records,
            SCOPE,
            &class_tag,
            0,
            Some(REVOLVE_TYPE_GUID),
        )
        .unwrap()
        .expect("Revolve scope");
        scope.id = format!("{STREAM}:design-parameter-scope#0");
        let owner: DesignParameterOwner = json::from_value(cadmpeg_core::json!({
            "id": format!("{STREAM}:design-parameter-owner#{ANGLE}"),
            "byte_offset": 2000,
            "frame_length": 104,
            "class_tag": "351",
            "record_index": ANGLE,
            "scope_record_index": SCOPE,
            "local_ordinal": 0,
            "evaluated_value": 1.5,
            "evaluated_value_offset": 2040,
            "parameter_record_index": ANGLE + 1,
            "owned_ordinal": 1,
            "variant": 0,
            "companion_record_index": ANGLE + 2,
        }))
        .unwrap();
        match exact_path_feature_construction(&bytes, &records, &scope, &[owner]) {
            Some(DesignPathFeatureConstruction::Revolve(construction)) => Some(construction),
            _ => None,
        }
    }
}

#[test]
fn a_typed_angle_reference_reads_the_unmarked_u32_one_form_at_any_frame_length() {
    for references in [6, 8] {
        for (operation, expected) in [
            (1, DesignExtrudeOperation::Join),
            (4, DesignExtrudeOperation::NewBody),
        ] {
            let mut fixture = Fixture::new(references);
            fixture.operation = operation;
            let construction = fixture.decode().expect("typed revolve");
            assert_eq!(construction.operation, expected);
            assert_eq!(construction.angle_record_index, ANGLE);
            assert_eq!(construction.solid, None);
            assert!(!construction.reversed);
        }
    }
}

#[test]
fn the_typed_form_refuses_a_frame_that_breaks_a_fixed_field() {
    let refusals: [fn(&mut Fixture); 6] = [
        |f| f.operation = 5,
        |f| f.extent_kind = 1,
        |f| f.direction_kind = 1,
        |f| f.u32_one = 0,
        |f| f.angle_reference = 96,
        |f| f.references = 7,
    ];
    for refuse in refusals {
        let mut fixture = Fixture::new(8);
        refuse(&mut fixture);
        assert!(fixture.decode().is_none());
    }
    let mut plain = Fixture::new(8);
    plain.typed = false;
    assert!(plain.decode().is_none());
}
