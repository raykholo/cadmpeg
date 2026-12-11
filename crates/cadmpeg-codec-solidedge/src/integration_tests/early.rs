// SPDX-License-Identifier: Apache-2.0
use crate::{test_support, SolidEdgeCodec};
use cadmpeg_ir::codec::{Codec, DecodeOptions};
use std::io::Cursor;

#[test]
fn early_extrusion_projects_dimension_depth_and_assumption() {
    use cadmpeg_ir::design::dimension::Dimension;
    use cadmpeg_ir::design::feature::FeatureOperation;
    use cadmpeg_ir::design::ops::shared::{Limit, Span};
    for (compact, function) in [
        (false, "JMProtrusionFunction"),
        (true, "JMCutoutFunction"),
        (false, "JMExtrudedSurfaceAssocFunc"),
    ] {
        let bytes = test_support::early::extrusion_document(0.025, compact, function);
        let result = SolidEdgeCodec
            .decode(&mut Cursor::new(bytes), &DecodeOptions::default())
            .unwrap();
        let FeatureOperation::Extrude(extrude) =
            &result.ir().design.features[0].definition.operation
        else {
            panic!("expected extrusion")
        };
        let Some(Span::Between { end, .. }) = &extrude.span else {
            panic!("expected finite span")
        };
        let Limit::Amount(Dimension::Literal(depth)) = end.as_ref() else {
            panic!("expected literal depth")
        };
        assert!((depth.get() - 25.0).abs() < 1e-9);
        assert!(result
            .report()
            .losses
            .iter()
            .any(|loss| loss.code.local_code() == "feature.early-operands-assumed"));
    }
}

#[test]
fn early_base_tab_reads_its_short_operand_slots() {
    use cadmpeg_ir::design::dimension::Dimension;
    use cadmpeg_ir::design::feature::FeatureOperation;
    use cadmpeg_ir::design::ops::sheet_metal::SheetMetalKind;
    let bytes = test_support::early::extrusion_document(0.025, false, "JMBaseTabFunction");
    let result = SolidEdgeCodec
        .decode(&mut Cursor::new(bytes), &DecodeOptions::default())
        .unwrap();
    let FeatureOperation::SheetMetal(sheet) = &result.ir().design.features[0].definition.operation
    else {
        panic!("expected sheet metal")
    };
    let SheetMetalKind::Wall {
        thickness: Some(Dimension::Literal(thickness)),
        ..
    } = &sheet.kind
    else {
        panic!("expected wall thickness")
    };
    assert!((thickness.get() - 25.0).abs() < 1e-9);
    assert!(!result
        .report()
        .losses
        .iter()
        .any(|loss| loss.code.local_code() == "sheet-metal.base-tab-unread"));
}

#[test]
fn early_contour_flanges_retain_their_thickness_and_profile() {
    use cadmpeg_ir::design::dimension::Dimension;
    use cadmpeg_ir::design::feature::FeatureOperation;
    use cadmpeg_ir::design::ops::sheet_metal::SheetMetalKind;
    use cadmpeg_ir::design::options::NativeOption;
    for function in ["JMBaseContourFlangeFunction", "JMContourFlangeFunction"] {
        let bytes = test_support::early::extrusion_document(0.025, false, function);
        let result = SolidEdgeCodec
            .decode(&mut Cursor::new(bytes), &DecodeOptions::default())
            .unwrap();
        let FeatureOperation::SheetMetal(sheet) =
            &result.ir().design.features[0].definition.operation
        else {
            panic!("expected sheet metal")
        };
        assert!(matches!(sheet.kind, SheetMetalKind::ContourFlange { .. }));
        assert!(sheet.native_options.iter().any(|(key, value)| key.as_str() == "solidedge:thickness"
            && matches!(value, NativeOption::Length(Dimension::Literal(thickness)) if (thickness.get() - 25.0).abs() < 1e-9)));
        assert!(result
            .report()
            .losses
            .iter()
            .any(|loss| loss.code.local_code() == "sheet-metal.contour-flange-field-unread"));
        assert_eq!(result.ir().design.sketches.len(), 1);
    }
}
