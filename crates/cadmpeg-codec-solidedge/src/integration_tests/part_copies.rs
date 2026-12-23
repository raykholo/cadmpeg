// SPDX-License-Identifier: Apache-2.0

use crate::test_support;

const YZ_PLANE: [[f64; 3]; 2] = [[0.0; 3], [1.0, 0.0, 0.0]];

#[test]
fn part_copy_linked_stored_and_wrong_class() {
    use cadmpeg_ir::design::feature::{FeatureOperation, StoredOrigin};
    for (plane, valid_source, linked) in [
        (Some(YZ_PLANE), true, false),
        (None, true, false),
        (Some(YZ_PLANE), false, false),
        (Some(YZ_PLANE), true, true),
    ] {
        let bytes = test_support::feature_document(&[test_support::Feature::PartCopy {
            plane,
            option: 44.0,
            status: None,
            valid_source,
            linked,
            suppressed: false,
            older_classes: false,
        }]);
        let result = test_support::decode(bytes);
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
    let copy_state = |suppressed| test_support::Feature::PartCopy {
        plane: None,
        option: 44.0,
        status: None,
        valid_source: true,
        linked: false,
        suppressed,
        older_classes: false,
    };
    let copy = || copy_state(false);
    let change = || test_support::Feature::Part("JMProtrusionFunction");
    let design = "SE 7.0.0.1 Type86";
    let suppressed_change = || test_support::Feature::PartState("JMProtrusionFunction", 0x10);
    // The features, the last built feature, the body roles and the result.
    for (features, last, roles, resolved) in [
        (vec![copy()], None, vec![design], true),
        (vec![copy()], None, vec![design, design], false),
        (vec![copy()], None, vec!["SE 7.0.0.1 Type96"], false),
        (vec![copy(), copy()], None, vec![design], false),
        (vec![copy(), change()], None, vec![design], false),
        (vec![change(), copy()], None, vec![design], false),
        (vec![copy_state(true)], None, vec![design], false),
        (vec![copy(), suppressed_change()], None, vec![design], true),
        (vec![suppressed_change(), copy()], None, vec![design], true),
        (
            vec![suppressed_change(), copy()],
            Some(10),
            vec![design],
            false,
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
        let result = test_support::decode(bytes);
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
        if resolved {
            assert_eq!(stated, [std::slice::from_ref(&ir.geometry.bodies[0].id)]);
        } else {
            assert!(stated.is_empty());
            assert!(result.report().losses.iter().any(|loss| {
                loss.code.local_code() == "feature.part-copy-unread"
                    && loss.message.contains("result body")
            }));
        }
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
                plane: None,
                option: 44.0,
                status: None,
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
            let result = test_support::decode(bytes);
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
                plane: None,
                option: 44.0,
                status: None,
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
        let result = test_support::decode(bytes);
        let ir = result.ir();
        let FeatureOperation::Stored { bodies, .. } = &ir.design.features[0].definition.operation
        else {
            panic!("expected linked stored body")
        };
        let expected = resolved.then(|| vec![ir.geometry.bodies[0].id.clone()]);
        assert_eq!(*bodies, expected, "{kind}");
    }
}

/// The link and the messages of `feature.part-copy-unread` of one part copy.
fn linked_copy(
    plane: Option<[[f64; 3]; 2]>,
    option: f64,
    status: Option<u32>,
) -> (cadmpeg_ir::design::feature::Link, String) {
    use cadmpeg_ir::design::feature::{FeatureOperation, StoredOrigin};
    let result = test_support::decode(test_support::feature_document(&[
        test_support::Feature::PartCopy {
            plane,
            option,
            status,
            valid_source: true,
            linked: true,
            suppressed: false,
            older_classes: false,
        },
    ]));
    let FeatureOperation::Stored {
        origin: StoredOrigin::Linked(link),
        ..
    } = &result.ir().design.features[0].definition.operation
    else {
        panic!("expected linked stored body")
    };
    let unread = result
        .report()
        .losses
        .iter()
        .filter(|loss| loss.code.local_code() == "feature.part-copy-unread")
        .map(|loss| loss.message.as_str())
        .collect::<Vec<_>>()
        .join("; ");
    ((**link).clone(), unread)
}

#[test]
fn part_copy_mirror_plane_states_a_reflection_in_millimetres() {
    // The plane x = 0.01 m maps x to 20 mm - x.
    let offset = [[0.01, 0.5, 0.25], [1.0, 0.0, 0.0]];
    // The plane with the normal (0.6, 0.8, 0) through (0.01, 0, 0) m is 6 mm
    // from the origin: I - 2 n n^T and 2 * 6 * n.
    let oblique = [[0.01, 0.0, 0.0], [0.6, 0.8, 0.0]];
    for (plane, expected) in [
        (
            YZ_PLANE,
            [
                [-1.0, 0.0, 0.0, 0.0],
                [0.0, 1.0, 0.0, 0.0],
                [0.0, 0.0, 1.0, 0.0],
            ],
        ),
        (
            offset,
            [
                [-1.0, 0.0, 0.0, 20.0],
                [0.0, 1.0, 0.0, 0.0],
                [0.0, 0.0, 1.0, 0.0],
            ],
        ),
        (
            oblique,
            [
                [0.28, -0.96, 0.0, 7.2],
                [-0.96, -0.28, 0.0, 9.6],
                [0.0, 0.0, 1.0, 0.0],
            ],
        ),
    ] {
        let (link, unread) = linked_copy(Some(plane), 44.0, Some(0));
        let rows = link.transform.expect("a mirror").affine_rows();
        for (row, wanted) in rows.iter().flatten().zip(expected.iter().flatten()) {
            assert!((row - wanted).abs() < 1e-12, "{rows:?}");
        }
        assert!(unread.contains("mirror-plane association"));
    }
    let (link, unread) = linked_copy(None, 44.0, Some(0));
    assert!(link.transform.is_none());
    assert!(!unread.contains("mirror"));
    // Another option value does not establish the role of the plane.
    let (link, unread) = linked_copy(Some(YZ_PLANE), 45.0, Some(0));
    assert!(link.transform.is_none());
    assert!(unread.contains("mirror plane"));
}

#[test]
fn part_copy_status_states_the_link_state() {
    use cadmpeg_ir::design::feature::LinkState;
    for (status, state) in [
        (Some(0), Some(LinkState::Current)),
        (Some(0x88), Some(LinkState::OutOfDate)),
        (Some(1), None),
        (None, None),
    ] {
        let (link, unread) = linked_copy(None, 44.0, status);
        assert_eq!(link.state, state);
        assert_eq!(link.associative, Some(true));
        assert_eq!(unread.contains("link state"), state.is_none());
        assert!(!unread.contains("associativity"));
    }
}

#[test]
fn part_copy_with_a_broken_link_is_a_stored_body_without_a_link() {
    use cadmpeg_ir::design::feature::{FeatureOperation, StoredOrigin};
    let bytes = test_support::feature_document_streams(
        &[test_support::Feature::Part("JMBodyFeatureAssocFunc")],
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
    );
    let result = test_support::decode(bytes);
    let ir = result.ir();
    let FeatureOperation::Stored {
        bodies,
        origin: StoredOrigin::Base {},
        ..
    } = &ir.design.features[0].definition.operation
    else {
        panic!("expected a stored body")
    };
    assert_eq!(*bodies, Some(vec![ir.geometry.bodies[0].id.clone()]));
    let codes = result
        .report()
        .losses
        .iter()
        .map(|loss| loss.code.local_code())
        .collect::<Vec<_>>();
    assert!(codes.contains(&"feature.part-copy-assumed"));
    assert!(!codes.contains(&"feature.kind-unknown"));
}
