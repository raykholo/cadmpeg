// SPDX-License-Identifier: Apache-2.0

use std::io::Cursor;

use cadmpeg_ir::codec::{Codec, DecodeOptions};
use cadmpeg_ir::design::feature::FeatureOperation;

use crate::loss::SldprtLossCode;
use crate::test_support::history::sldprt_with_keyword_classes;
use crate::SldprtCodec;

#[test]
fn weld_bead_native_operands_are_named_and_round_trip() {
    let source = sldprt_with_keyword_classes(
        br#"<Keywords><Feature Name="Bead" Type="Localized" id="11"/></Keywords>"#,
        &[("moWeldBeadFeat_c", "Bead", 11)],
    );
    let result = SldprtCodec
        .decode(&mut Cursor::new(source), &DecodeOptions::default())
        .unwrap();
    let feature = result
        .ir()
        .design
        .features
        .iter()
        .find(|feature| feature.name.as_deref() == Some("Bead"))
        .unwrap();
    let FeatureOperation::Native { kind, .. } = &feature.definition.operation else {
        panic!("native weld bead");
    };
    assert_eq!(kind.as_str(), "sldprt:moWeldBeadFeat_c");
    let losses = result
        .report()
        .losses
        .iter()
        .filter(|loss| loss.code == SldprtLossCode::FeatureWeldBeadOperandsUnread.kind())
        .collect::<Vec<_>>();
    let [loss] = losses.as_slice() else {
        panic!("one weld bead operands loss");
    };
    assert!(loss.message.contains(feature.id.as_str()));
    for operand in [
        "bead type",
        "leg length",
        "path selections",
        "length and pitch",
        "sides",
    ] {
        assert!(loss.message.contains(operand));
    }
    let encoded = serde_json::to_vec(&feature.definition.operation).unwrap();
    let restored: FeatureOperation = serde_json::from_slice(&encoded).unwrap();
    assert_eq!(restored, feature.definition.operation);
}

#[test]
fn a_weldment_folder_is_not_a_weld_bead() {
    let source = sldprt_with_keyword_classes(
        br#"<Keywords><Feature Name="Folder" Type="Weldment" id="11"/></Keywords>"#,
        &[("moWeldmentFeature_c", "Folder", 11)],
    );
    let result = SldprtCodec
        .decode(&mut Cursor::new(source), &DecodeOptions::default())
        .unwrap();
    assert!(!result
        .report()
        .losses
        .iter()
        .any(|loss| loss.code == SldprtLossCode::FeatureWeldBeadOperandsUnread.kind()));
}
