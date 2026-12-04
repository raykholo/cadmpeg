// SPDX-License-Identifier: Apache-2.0
use super::{hex, is_control};

#[test]
fn native_control_classes_keep_all_established_relief_forms_and_hem_chains() {
    for name in [
        "moOneCornerRelief_c",
        "moCircularCornerReliefParameters_c",
        "moRectangularCornerReliefParameters_c",
        "moTearCornerReliefParameters_c",
        "moHemEdgeChainData_c",
        "moHemEdgeChain_c",
        "moHemEdgeChainElement_c",
    ] {
        assert!(is_control(name));
    }
    assert!(!is_control("moTemplateSheetMetal_c"));
    assert!(!is_control("moUnknownCornerReliefParameters_c"));
}

#[test]
fn native_control_bytes_keep_zeroes_and_high_bits() {
    assert_eq!(hex(&[0, 1, 0x80, 0xff]), "000180ff");
    assert_eq!(hex(&[]), "");
}

#[test]
fn control_bytes_stop_at_the_next_declaration_and_feature_boundary() {
    let lane: crate::records::FeatureInputLane =
        cadmpeg_core::serde_erase::json::from_value(cadmpeg_core::json!({
            "id": "lane",
            "native_payload": "000180ff02030405",
            "classes": [
                {"id":"a", "parent":"lane", "ordinal":0, "offset":1,
                 "name":"moCircularCornerReliefParameters_c"},
                {"id":"b", "parent":"lane", "ordinal":1, "offset":4,
                 "name":"moHemEdgeChain_c"},
                {"id":"c", "parent":"lane", "ordinal":2, "offset":7,
                 "name":"moHemEdgeChainElement_c"}
            ]
        }))
        .unwrap();
    let found = super::controls(&lane, 1, 6);
    assert_eq!(found["0.Record"], "0180ff");
    assert_eq!(found["1.Record"], "0203");
    assert!(!found.contains_key("2.Record"));
    assert!(super::controls(&lane, 8, 9).is_empty());
}
