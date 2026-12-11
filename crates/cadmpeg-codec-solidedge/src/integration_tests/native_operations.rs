// SPDX-License-Identifier: Apache-2.0
#![allow(clippy::unwrap_used)]
use crate::{features::feature_id, test_support::native_operations, SolidEdgeCodec};
use cadmpeg_ir::codec::{Codec, DecodeOptions};
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::ops::body::{Kept, SplitMode, SplitTool};
use cadmpeg_ir::design::ops::sketch::{EntityDefinition, SpatialCurve};
use cadmpeg_ir::design::selection::{NativeOwner, PickTarget, Picks};
use std::io::Cursor;

#[test]
fn spatial_construction_extraction_and_sweep_retain_every_segment() {
    let result = SolidEdgeCodec
        .decode(
            &mut Cursor::new(native_operations::construction_sweep_document()),
            &DecodeOptions::default(),
        )
        .unwrap();
    let design = &result.ir().design;
    assert_eq!(design.features.len(), 3);
    assert!(matches!(
        design.features[0].definition.operation,
        FeatureOperation::SpatialSketch(_)
    ));
    assert_eq!(design.spatial_sketch_entities.len(), 2);
    for (entity, expected) in design.spatial_sketch_entities.iter().zip([10.0, 20.0]) {
        let EntityDefinition::Free(SpatialCurve::Bounded(curve)) = &entity.definition else {
            panic!("expected a bounded spatial line");
        };
        assert!((curve.range.unwrap().upper() - expected).abs() < 1e-9);
        assert_eq!(entity.native_options.len(), 1);
    }
    let FeatureOperation::Extract(extract) = &design.features[1].definition.operation else {
        panic!("expected derived curves");
    };
    let Picks::Named(edges) = &extract.source.picks else {
        panic!("expected selected edges");
    };
    assert_eq!(edges.as_slice().len(), 2);
    let FeatureOperation::Sweep(sweep) = &design.features[2].definition.operation else {
        panic!("expected a sweep");
    };
    let Picks::Named(path) = &sweep.path.picks else {
        panic!("expected a complete trace");
    };
    assert_eq!(path.as_slice().len(), 2);
    for edge in path.as_slice() {
        assert_eq!(
            edge.target,
            PickTarget::Native {
                within: Some(NativeOwner::Feature(feature_id(20)))
            }
        );
        assert!(edge.witness.as_ref().unwrap().endpoints.is_some());
    }
    assert!(!result.report().losses.iter().any(|loss| matches!(
        loss.code.local_code(),
        "feature.operands-pending"
            | "feature.kind-unknown"
            | "feature.construction-unread"
            | "sketch.unread"
    )));
    assert_eq!(
        result
            .report()
            .losses
            .iter()
            .filter(|loss| loss.code.local_code() == "feature.construction-assumed")
            .count(),
        2
    );
    assert_eq!(
        result
            .report()
            .losses
            .iter()
            .filter(|loss| loss.code.local_code() == "feature.sweep-trace-assumed")
            .count(),
        1
    );
}

#[test]
fn plane_boolean_reads_target_tool_and_each_kept_side() {
    for (code, opposite) in [(1.0, false), (2.0, true)] {
        let result = SolidEdgeCodec
            .decode(
                &mut Cursor::new(native_operations::plane_boolean_document(code)),
                &DecodeOptions::default(),
            )
            .unwrap();
        let FeatureOperation::Split(split) = &result.ir().design.features[1].definition.operation
        else {
            panic!("expected a plane split");
        };
        let SplitMode::ByTools {
            targets: Some(targets),
            tools: SplitTool::Plane(plane),
            kept: Some(Kept::Side { side }),
            ..
        } = &split.mode
        else {
            panic!("expected a target and a plane tool");
        };
        let Picks::Named(targets) = &targets.picks else {
            panic!("expected a named target");
        };
        assert_eq!(
            targets.as_slice()[0].target,
            PickTarget::FeatureResult(feature_id(10))
        );
        assert_eq!(*side, Dimension::Literal(opposite));
        assert!((plane.resolved.as_ref().unwrap().origin.get().z - 10.0).abs() < 1e-9);
        assert!(!result
            .report()
            .losses
            .iter()
            .any(|loss| loss.code.local_code() == "feature.operands-pending"));
        assert_eq!(
            result
                .report()
                .losses
                .iter()
                .filter(|loss| loss.code.local_code() == "feature.boolean-assumed")
                .count(),
            1
        );
    }
}

#[test]
fn an_unread_boolean_side_keeps_the_operation_pending() {
    let result = SolidEdgeCodec
        .decode(
            &mut Cursor::new(native_operations::plane_boolean_document(3.0)),
            &DecodeOptions::default(),
        )
        .unwrap();
    assert!(matches!(
        result.ir().design.features[1].definition.operation,
        FeatureOperation::Unresolved { .. }
    ));
    assert!(result
        .report()
        .losses
        .iter()
        .any(|loss| loss.code.local_code() == "feature.boolean-unread"));
    assert!(result
        .report()
        .losses
        .iter()
        .any(|loss| loss.code.local_code() == "feature.operands-pending"));
}
