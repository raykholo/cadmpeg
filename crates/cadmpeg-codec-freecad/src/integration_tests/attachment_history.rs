// SPDX-License-Identifier: Apache-2.0

use std::io::Cursor;

use cadmpeg_ir::design::construction::InputReference;
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::names::NativeNameValue;
use cadmpeg_ir::design::selection::{Anchor, PickTarget, Picks};
use cadmpeg_ir::{Codec, DecodeOptions};

use crate::loss::FreecadLossCode;
use crate::test_support::test_archive::assert_valid_document;
use crate::FcstdCodec;

#[test]
fn later_attachment_support_keeps_the_primitive_and_native_operand() {
    let fixtures: [(&[u8], &str, &str); 4] = [
        (
            include_bytes!("../../../../corpus/freecad_fcstd/fixtures/recipe-0.21.2-F14b.FCStd"),
            "AdditiveBox",
            "SketchDatumPoint.Vertex1",
        ),
        (
            include_bytes!("../../../../corpus/freecad_fcstd/fixtures/recipe-1.0.2-F14b.FCStd"),
            "AdditiveBox",
            "Sketch.Vertex1",
        ),
        (
            include_bytes!("../../../../corpus/freecad_fcstd/fixtures/recipe-1.1.4-F14b.FCStd"),
            "AdditiveBox",
            "Sketch.Vertex1",
        ),
        (
            include_bytes!("../../../../corpus/freecad_fcstd/fixtures/recipe-0.21.2-F14d.FCStd"),
            "AdditiveCylinder",
            "SketchDatumPoint.Vertex1",
        ),
    ];
    for (bytes, name, path) in fixtures {
        let decoded = FcstdCodec
            .decode(&mut Cursor::new(bytes), &DecodeOptions::default())
            .unwrap();
        let ir = decoded.ir();
        assert_valid_document(ir);
        let feature = ir
            .design
            .features
            .iter()
            .find(|feature| feature.name.as_deref() == Some(name))
            .unwrap();
        let FeatureOperation::Primitive(primitive) = &feature.definition.operation else {
            panic!("{name}: primitive operation");
        };
        let placement = primitive.placement.as_ref().unwrap();
        let [input] = placement.inputs.as_slice() else {
            panic!("{name}: one attachment reference");
        };
        assert!(input.role.is_none());
        let Some(InputReference::Picks(selection)) = &input.reference else {
            panic!("{name}: retained support selection");
        };
        assert_eq!(selection.at, Anchor::Input);
        let Picks::Named(picks) = &selection.picks else {
            panic!("{name}: named support");
        };
        let [picked] = picks.as_slice() else {
            panic!("{name}: one native path");
        };
        assert!(matches!(picked.target, PickTarget::Native { within: None }));
        assert!(matches!(
            &picked.native.as_ref().unwrap().value,
            NativeNameValue::Text(value) if value.as_str() == path
        ));
        assert!(placement.resolved.is_some());
        let code = FreecadLossCode::FeatureOperandNotTransferred.note("").code;
        assert_eq!(
            decoded
                .report()
                .losses
                .iter()
                .filter(|loss| loss.code == code)
                .count(),
            1,
            "{name}"
        );
    }
}
