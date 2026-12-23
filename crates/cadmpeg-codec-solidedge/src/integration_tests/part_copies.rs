// SPDX-License-Identifier: Apache-2.0

use crate::{test_support, SolidEdgeCodec};
use cadmpeg_ir::codec::{Codec, DecodeOptions};
use std::io::Cursor;

#[test]
fn part_copy_linked_stored_and_wrong_class() {
    use cadmpeg_ir::design::feature::{FeatureOperation, StoredOrigin};
    for (plane, valid_source, linked) in [
        (1, true, false),
        (0, true, false),
        (1, false, false),
        (1, true, true),
    ] {
        let bytes = test_support::feature_document(&[test_support::Feature::PartCopy {
            plane: test_support::CopyPlane::Slot(plane),
            scale: 1.0,
            valid_source,
            linked,
            suppressed: false,
            older_classes: false,
        }]);
        let result = SolidEdgeCodec
            .decode(&mut Cursor::new(bytes), &DecodeOptions::default())
            .unwrap();
        let feature = &result.ir().design.features[0];
        if valid_source {
            let FeatureOperation::Stored {
                bodies,
                origin: StoredOrigin::Linked(link),
                native_options,
                ..
            } = &feature.definition.operation
            else {
                panic!("expected linked stored body")
            };
            assert!(bodies.is_none());
            assert!(link.source.is_none());
            assert_eq!(link.document.is_some(), linked);
            assert_eq!(link.scale.unwrap().get(), 1.0);
            let codes: Vec<_> = result
                .report()
                .losses
                .iter()
                .map(|loss| loss.code.local_code())
                .collect();
            assert!(codes.contains(&"feature.part-copy-assumed"));
            assert!(codes.contains(&"feature.part-copy-unread"));
            assert!(!codes.contains(&"feature.kind-unknown"));
            assert_eq!(native_options.len(), 4);
        } else {
            assert!(matches!(
                feature.definition.operation,
                FeatureOperation::Native { .. }
            ));
        }
        assert!(feature.unstated.is_some());
        let mut ir = result.ir().clone();
        ir.source = None;
        let report = cadmpeg_ir::validate::validate_neutral(&ir).unwrap();
        assert!(
            report
                .findings
                .iter()
                .all(|f| f.severity < cadmpeg_ir::report::Severity::Error),
            "{:?}",
            report.findings
        );
    }
}

#[test]
fn part_copy_result_body_needs_one_design_body_and_no_other_body_feature() {
    use cadmpeg_ir::design::feature::FeatureOperation;
    let copy_from = |linked, suppressed| test_support::Feature::PartCopy {
        plane: test_support::CopyPlane::Slot(0),
        scale: 1.0,
        valid_source: true,
        linked,
        suppressed,
        older_classes: false,
    };
    let copy_state = |suppressed| copy_from(false, suppressed);
    let copy = || copy_state(false);
    let change = || test_support::Feature::Part("JMProtrusionFunction");
    let cut = || test_support::Feature::Part("JMCutoutFunction");
    let (count, state) = ("does not store one design body", "final state only");
    let (built, source) = ("rolled back", "source of the copied body");
    let design = "SE 7.0.0.1 Type86";
    let suppressed_change = || test_support::Feature::PartState("JMProtrusionFunction", 0x10);
    // The features, the last built feature, the body roles and the reason of an
    // unresolved result.
    for (features, last, roles, unresolved) in [
        (vec![copy()], None, vec![design], None),
        (vec![copy()], None, vec![design, design], Some(count)),
        (vec![copy()], None, vec!["SE 7.0.0.1 Type96"], Some(count)),
        (vec![copy(), copy()], None, vec![design], Some(state)),
        (vec![copy(), change()], None, vec![design], Some(state)),
        (vec![copy(), cut()], None, vec![design], Some(state)),
        (
            vec![copy_from(true, false), cut()],
            None,
            vec![design],
            Some(source),
        ),
        (vec![change(), copy()], None, vec![design], Some(state)),
        (
            vec![copy_state(true)],
            None,
            vec![design],
            Some("suppressed"),
        ),
        (vec![copy(), suppressed_change()], None, vec![design], None),
        (vec![suppressed_change(), copy()], None, vec![design], None),
        (
            vec![suppressed_change(), copy()],
            Some(10),
            vec![design],
            Some(built),
        ),
    ] {
        let streams = ["PARASOLID/STREAM0.P_B", "PARASOLID/STREAM1.P_B"]
            .into_iter()
            .zip(roles)
            .map(|(name, role)| {
                (
                    name,
                    test_support::role_partition_with_identifier(
                        "MONIKER/BODY_ID_ATTRIB",
                        role,
                        Some(1.0),
                    ),
                )
            })
            .collect::<Vec<_>>();
        let bytes = test_support::feature_document_streams(&features, last, &[], &streams);
        let result = SolidEdgeCodec
            .decode(&mut Cursor::new(bytes), &DecodeOptions::default())
            .unwrap();
        let ir = result.ir();
        let stated = ir
            .design
            .features
            .iter()
            .filter_map(|feature| match &feature.definition.operation {
                FeatureOperation::Stored { bodies, .. } => bodies.as_deref(),
                _ => None,
            })
            .collect::<Vec<_>>();
        if let Some(reason) = unresolved {
            assert!(stated.is_empty());
            assert!(result.report().losses.iter().any(|loss| {
                loss.code.local_code() == "feature.part-copy-unread"
                    && loss.message.contains("result body")
                    && loss.message.contains(reason)
            }));
        } else {
            assert_eq!(stated, [std::slice::from_ref(&ir.geometry.bodies[0].id)]);
        }
    }
}

#[test]
fn part_copy_placement_follows_the_mirror_slot() {
    use cadmpeg_ir::design::feature::{FeatureOperation, StoredOrigin};
    use test_support::CopyPlane::{At, Slot};
    let (y, tilted) = ([0.0, 1.0, 0.0], [0.6, 0.0, 0.8]);
    let identity = [
        [1.0, 0.0, 0.0, 0.0],
        [0.0, 1.0, 0.0, 0.0],
        [0.0, 0.0, 1.0, 0.0],
    ];
    let mirrored = [
        [1.0, 0.0, 0.0, 0.0],
        [0.0, -1.0, 0.0, 0.0],
        [0.0, 0.0, 1.0, 0.0],
    ];
    let mirrored_off_origin = [
        [1.0, 0.0, 0.0, 0.0],
        [0.0, -1.0, 0.0, 50.0],
        [0.0, 0.0, 1.0, 0.0],
    ];
    // The plane holds (0.03, 0, 0.04) m, 50 mm from the origin.
    let mirrored_tilted = [
        [0.28, 0.0, -0.96, 60.0],
        [0.0, 1.0, 0.0, 0.0],
        [-0.96, 0.0, -0.28, 80.0],
    ];
    // The mirror slot, the scale factor and the map from the source to the
    // copy.
    for (plane, scale, expected) in [
        (Slot(0), 1.0, Some(identity)),
        (Slot(0), 2.0, Some(identity)),
        (At([0.0; 3], y), 1.0, Some(mirrored)),
        (At([0.0; 3], y), 2.0, Some(mirrored)),
        (At([0.01, 0.025, 0.0], y), 1.0, Some(mirrored_off_origin)),
        (At([0.03, 0.0, 0.04], tilted), 1.0, Some(mirrored_tilted)),
        // The order of the scale and the reflection is not stated.
        (At([0.0, 0.025, 0.0], y), 2.0, None),
        // No scale factor is stated.
        (Slot(0), -1.0, None),
        // A normal that is not a unit vector, an object of another class and
        // an absent object.
        (At([0.0; 3], [0.0, 2.0, 0.0]), 1.0, None),
        (Slot(1100), 1.0, None),
        (Slot(999), 1.0, None),
    ] {
        let bytes = test_support::feature_document(&[test_support::Feature::PartCopy {
            plane,
            scale,
            valid_source: true,
            linked: true,
            suppressed: false,
            older_classes: false,
        }]);
        let result = SolidEdgeCodec
            .decode(&mut Cursor::new(bytes), &DecodeOptions::default())
            .unwrap();
        let FeatureOperation::Stored {
            origin: StoredOrigin::Linked(link),
            ..
        } = &result.ir().design.features[0].definition.operation
        else {
            panic!("expected linked stored body")
        };
        assert_eq!(link.transform.is_some(), expected.is_some());
        if let (Some(actual), Some(expected)) = (link.transform, expected) {
            for (actual, expected) in actual
                .affine_rows()
                .iter()
                .flatten()
                .zip(expected.iter().flatten())
            {
                assert!((actual - expected).abs() < 1e-12, "{actual} {expected}");
            }
        }
        assert!(link.associative.is_none());
        assert!(link.state.is_none());
        let message = |code: &str| {
            result
                .report()
                .losses
                .iter()
                .filter(|loss| loss.code.local_code() == code)
                .map(|loss| loss.message.as_str())
                .collect::<String>()
        };
        let assumed = message("feature.part-copy-assumed");
        assert_eq!(
            message("feature.part-copy-unread").contains("placement"),
            expected.is_none()
        );
        assert_eq!(
            assumed.contains("reflected about the plane"),
            expected.is_some_and(|rows| rows != identity)
        );
        assert_eq!(
            assumed.contains("keep the source coordinates"),
            expected == Some(identity)
        );
    }
}

#[test]
fn part_copy_document_reads_under_both_class_names_and_needs_a_whole_link() {
    use cadmpeg_ir::design::feature::{FeatureOperation, StoredOrigin};
    let whole = test_support::link_stream(["source.par", "source.par"], [None, None]);
    let header = crate::layout::link_stream_header::LEN;
    for older_classes in [false, true] {
        for (stream, stated) in [
            (whole.clone(), true),
            (whole[..header + 4].to_vec(), false),
            (Vec::new(), false),
        ] {
            let features = [test_support::Feature::PartCopy {
                plane: test_support::CopyPlane::Slot(0),
                scale: 1.0,
                valid_source: true,
                linked: true,
                suppressed: false,
                older_classes,
            }];
            let bytes = test_support::feature_document_streams(
                &features,
                None,
                &[],
                &[("JSite4000/\u{1}Ole", stream)],
            );
            let result = SolidEdgeCodec
                .decode(&mut Cursor::new(bytes), &DecodeOptions::default())
                .unwrap();
            let FeatureOperation::Stored {
                origin: StoredOrigin::Linked(link),
                ..
            } = &result.ir().design.features[0].definition.operation
            else {
                panic!("expected linked stored body")
            };
            assert_eq!(link.document.is_some(), stated, "{older_classes}");
            assert_eq!(
                result.report().losses.iter().any(|loss| {
                    loss.code.local_code() == "feature.part-copy-unread"
                        && loss.message.contains("external document")
                }),
                !stated
            );
        }
    }
}

#[test]
fn part_copy_result_body_reads_the_design_role_of_an_older_entry() {
    use cadmpeg_ir::design::feature::FeatureOperation;
    for (kind, resolved) in [(1, true), (2, false)] {
        let bytes = test_support::feature_document_streams(
            &[test_support::Feature::PartCopy {
                plane: test_support::CopyPlane::Slot(0),
                scale: 1.0,
                valid_source: true,
                linked: false,
                suppressed: false,
                older_classes: true,
            }],
            None,
            &[],
            &[
                (
                    "PARASOLID/STREAM0.P_B",
                    test_support::role_partition_with_identifier(
                        "MONIKER/BODY_ID_ATTRIB",
                        "SE 7.0.0.1",
                        Some(7.0),
                    ),
                ),
                (
                    "PartsLiteData",
                    test_support::older_body_entry(0x0800, kind, 7),
                ),
            ],
        );
        let result = SolidEdgeCodec
            .decode(&mut Cursor::new(bytes), &DecodeOptions::default())
            .unwrap();
        let ir = result.ir();
        let FeatureOperation::Stored { bodies, .. } = &ir.design.features[0].definition.operation
        else {
            panic!("expected linked stored body")
        };
        let expected = resolved.then(|| vec![ir.geometry.bodies[0].id.clone()]);
        assert_eq!(*bodies, expected, "{kind}");
    }
}

#[test]
fn part_copy_body_record_states_the_result_that_no_later_feature_changed() {
    use cadmpeg_ir::design::feature::FeatureOperation;
    use cadmpeg_ir::design::options::NativeOption;
    let copy = || test_support::Feature::PartCopy {
        plane: test_support::CopyPlane::Slot(0),
        scale: 1.0,
        valid_source: true,
        linked: false,
        suppressed: false,
        older_classes: false,
    };
    // Objects 10, 11 and 12: a protrusion, the copy and a cut. The record of
    // the protrusion body, then the record of the copied body.
    for (protrusion_list, copy_list, body, unstated) in [
        (vec![10, 12], vec![11], 1, None),
        (
            vec![10],
            vec![11, 12],
            1,
            Some("a later feature changes it"),
        ),
        (vec![10], vec![11], 1, Some("a later feature changes it")),
        (vec![10, 12], vec![11], 9, Some("names no saved body")),
    ] {
        let features = [
            test_support::Feature::Part("JMProtrusionFunction"),
            copy(),
            test_support::Feature::Part("JMCutoutFunction"),
        ];
        let owner = test_support::part_owner_bodies(
            2,
            &[
                test_support::body_record(1, 0x0c, 10, &protrusion_list, ""),
                test_support::part_copy_body_record(body, "11+1", &copy_list),
            ],
        )
        .split_off(8);
        let bytes = test_support::feature_document_owned(
            &features,
            None,
            &[],
            &[(
                "PARASOLID/STREAM0.P_B",
                test_support::role_partition_with_identifier(
                    "MONIKER/BODY_ID_ATTRIB",
                    "SE 7.0.0.1 Type86",
                    Some(1.0),
                ),
            )],
            owner,
        );
        let result = SolidEdgeCodec
            .decode(&mut Cursor::new(bytes), &DecodeOptions::default())
            .unwrap();
        let ir = result.ir();
        let FeatureOperation::Stored {
            bodies,
            native_options,
            ..
        } = &ir.design.features[1].definition.operation
        else {
            panic!("expected linked stored body")
        };
        let expected = unstated
            .is_none()
            .then(|| vec![ir.geometry.bodies[0].id.clone()]);
        assert_eq!(*bodies, expected);
        let named = native_options
            .values()
            .any(|option| matches!(option, NativeOption::Selection(_)));
        assert_eq!(named, unstated.is_some());
        let (code, reason) = unstated.map_or(
            ("feature.part-copy-assumed", "names the part copy"),
            |reason| ("feature.part-copy-unread", reason),
        );
        assert!(result
            .report()
            .losses
            .iter()
            .any(|loss| loss.code.local_code() == code && loss.message.contains(reason)));
    }
}
