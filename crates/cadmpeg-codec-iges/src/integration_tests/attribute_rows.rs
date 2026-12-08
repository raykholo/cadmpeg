// SPDX-License-Identifier: Apache-2.0

use super::*;
use crate::test_support::test_owned::owned_test_file_with_structures;

#[test]
fn decode_retains_partial_attribute_rows_and_names_the_assumption() {
    let entities = [
        OwnedTestEntity {
            entity_type: 322,
            form: 0,
            label: "DEF".into(),
            status: "00000000",
            parameters: "322,4HMETA,1,1,10,1,2;".into(),
        },
        OwnedTestEntity {
            entity_type: 422,
            form: 1,
            label: "TABLE".into(),
            status: "00000000",
            parameters: "422,3,7,8,9;".into(),
        },
    ];
    let bytes = owned_test_file_with_structures(&entities, &[(3, -1)]);
    let result = IgesCodec
        .decode(&mut Cursor::new(bytes), &DecodeOptions::default())
        .unwrap();
    let native = result.ir().native.namespace("iges").unwrap();
    let fields = native.arenas()["attribute_table_instances"][0]
        .fields()
        .unwrap();
    assert_eq!(fields["declared_row_count"], 3);
    let rows = fields["rows"].as_array().unwrap();
    assert_eq!(rows.len(), 2);
    assert_eq!(rows[0].as_array().unwrap().len(), 2);
    assert_eq!(rows[1].as_array().unwrap().len(), 1);
    assert_eq!(
        rows[1][0],
        cadmpeg_core::json!({"kind": "integer", "value": 9})
    );
    assert_eq!(
        crate::test_support::code_count(
            result.report(),
            IgesLossCode::AttributeTableAvailableValuesAssumed
        ),
        1
    );
}
