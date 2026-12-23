// SPDX-License-Identifier: Apache-2.0
#![allow(clippy::unwrap_used)]

use std::io::Cursor;

use cadmpeg_ir::codec::{Codec, DecodeOptions};
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::options::{Boolean, Targets};

use crate::features::{feature_id, Kind, Listed};
use crate::test_support::{extent_document, Member2d, ProfileFrame, Slot, Slots};
use crate::SolidEdgeCodec;

#[test]
fn join_and_cut_targets_use_the_shared_input_body_proof() {
    for cut in [false, true] {
        let function = if cut {
            "JMCutoutFunction"
        } else {
            "JMProtrusionFunction"
        };
        let bytes = extent_document(
            function,
            &ProfileFrame {
                origin: [0.0; 3],
                normal: [0.0, 0.0, 1.0],
                x_axis: [1.0, 0.0, 0.0],
            },
            &[
                Member2d::Line([0.0, 0.0, 0.01, 0.0]),
                Member2d::Line([0.01, 0.0, 0.01, 0.01]),
                Member2d::Line([0.01, 0.01, 0.0, 0.01]),
                Member2d::Line([0.0, 0.01, 0.0, 0.0]),
            ],
            Slots {
                kind: Slot::Double(13.0),
                side: Slot::Double(1.0),
                third: Slot::Double(0.01),
                angle: Slot::Empty,
            },
        );
        let decoded = SolidEdgeCodec
            .decode(&mut Cursor::new(bytes), &DecodeOptions::default())
            .unwrap();
        let mut ir = decoded.ir().clone();
        let feature = &mut ir.design.features[0];
        feature.id = feature_id(1);
        let FeatureOperation::Extrude(op) = &mut feature.definition.operation else {
            panic!("expected extrusion");
        };
        op.output = crate::extents::output(cut);
        let listed = [
            Listed {
                object: 0,
                kind: Kind::Function(Some("JMProtrusionFunction".to_owned())),
                suppressed: Some(false),
            },
            Listed {
                object: 1,
                kind: Kind::Function(Some(function.to_owned())),
                suppressed: Some(false),
            },
        ];
        crate::body_targets::project(&listed, &mut ir);
        let FeatureOperation::Extrude(op) = &ir.design.features[0].definition.operation else {
            panic!("expected extrusion");
        };
        assert!(matches!(
            op.output.boolean,
            Some(Boolean::Apply {
                targets: Some(Targets::All),
                ..
            })
        ));
    }
}

#[test]
fn a_target_after_an_active_construction_stays_unread() {
    let bytes = extent_document(
        "JMCutoutFunction",
        &ProfileFrame {
            origin: [0.0; 3],
            normal: [0.0, 0.0, 1.0],
            x_axis: [1.0, 0.0, 0.0],
        },
        &[
            Member2d::Line([0.0, 0.0, 0.01, 0.0]),
            Member2d::Line([0.01, 0.0, 0.01, 0.01]),
            Member2d::Line([0.01, 0.01, 0.0, 0.0]),
        ],
        Slots {
            kind: Slot::Double(13.0),
            side: Slot::Double(1.0),
            third: Slot::Double(0.01),
            angle: Slot::Empty,
        },
    );
    let decoded = SolidEdgeCodec
        .decode(&mut Cursor::new(bytes), &DecodeOptions::default())
        .unwrap();
    for (suppressed, all) in [(false, false), (true, true)] {
        let mut ir = decoded.ir().clone();
        let feature = &mut ir.design.features[0];
        feature.id = feature_id(2);
        let FeatureOperation::Extrude(op) = &mut feature.definition.operation else {
            panic!("expected extrusion");
        };
        op.output = crate::extents::output(true);
        let entry = |object, kind, suppressed| Listed {
            object,
            kind,
            suppressed: Some(suppressed),
        };
        let listed = [
            entry(
                0,
                Kind::Function(Some("JMProtrusionFunction".to_owned())),
                false,
            ),
            entry(
                1,
                Kind::Construction(Some("JMOffsetSurfaceAssocFunc".to_owned())),
                suppressed,
            ),
            entry(
                2,
                Kind::Function(Some("JMCutoutFunction".to_owned())),
                false,
            ),
        ];
        crate::body_targets::project(&listed, &mut ir);
        let FeatureOperation::Extrude(op) = &ir.design.features[0].definition.operation else {
            panic!("expected extrusion");
        };
        let Some(Boolean::Apply { targets, .. }) = &op.output.boolean else {
            panic!("expected a combination");
        };
        assert_eq!(matches!(targets, Some(Targets::All)), all);
    }
}
