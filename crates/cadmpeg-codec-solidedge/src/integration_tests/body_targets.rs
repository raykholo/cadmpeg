// SPDX-License-Identifier: Apache-2.0
#![allow(clippy::unwrap_used)]

use std::io::Cursor;

use cadmpeg_ir::codec::{Codec, DecodeOptions};
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::options::{Boolean, Targets};

use crate::body_records::DesignBody;
use crate::features::{feature_id, Kind, Listed};
use crate::test_support::{extent_document, Member2d, ProfileFrame, Slot, Slots};
use crate::test_support::{mirror_document, MirrorSpec};
use crate::SolidEdgeCodec;
use cadmpeg_ir::design::names::{CodecName, NameKind, TopoName};
use cadmpeg_ir::design::selection::{PickTarget, Picks};
use cadmpeg_ir::document::CadIr;
use cadmpeg_ir::report::loss::LossNote;
use std::collections::BTreeMap;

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
        crate::body_targets::project(&listed, None, &mut ir, &mut Vec::new());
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

/// Whether the cutout that is object 2 of `listed` takes all input bodies, and
/// the number of losses that this reading charges.
fn cut_target(listed: &[Listed], record: Option<&DesignBody>) -> (bool, usize) {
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
    feature.id = feature_id(2);
    let FeatureOperation::Extrude(op) = &mut feature.definition.operation else {
        panic!("expected extrusion");
    };
    op.output = crate::extents::output(true);
    let mut losses = Vec::new();
    crate::body_targets::project(listed, record, &mut ir, &mut losses);
    let FeatureOperation::Extrude(op) = &ir.design.features[0].definition.operation else {
        panic!("expected extrusion");
    };
    let stated = matches!(
        op.output.boolean,
        Some(Boolean::Apply {
            targets: Some(Targets::All),
            ..
        })
    );
    (stated, losses.len())
}

fn entry(object: u32, kind: Kind) -> Listed {
    Listed {
        object,
        kind,
        suppressed: Some(false),
    }
}

fn function(name: &str) -> Kind {
    Kind::Function(Some(name.to_owned()))
}

fn record(creator: u32, features: &[u32]) -> DesignBody {
    DesignBody {
        creator: Some(creator),
        features: features.iter().copied().collect(),
    }
}

#[test]
fn the_sole_body_record_states_the_target_of_a_listed_cut_between_patterns() {
    let listed = [
        entry(0, function("JMProtrusionFunction")),
        entry(1, Kind::Group),
        entry(2, function("JMCutoutFunction")),
        entry(3, Kind::Group),
    ];
    let created_by = |name: &str| {
        let mut listed = listed.to_vec();
        listed[0] = entry(0, function(name));
        listed
    };
    let tab = created_by("JMBaseTabFunction");
    let second_tab = [&tab[..], &[entry(4, function("JMBaseTabFunction"))]].concat();
    for (record, listed, stated) in [
        (Some(record(0, &[0, 2])), listed.to_vec(), true),
        (Some(record(0, &[0, 2])), tab.clone(), true),
        (
            Some(record(0, &[0, 2])),
            created_by("JMBaseContourFlangeFunction"),
            true,
        ),
        (Some(record(1, &[0, 2])), tab, false),
        (Some(record(0, &[0, 2])), second_tab, false),
        (None, listed.to_vec(), false),
        (Some(record(0, &[0])), listed.to_vec(), false),
        (Some(record(1, &[0, 2])), listed.to_vec(), false),
        (
            Some(record(0, &[0, 2])),
            [
                &listed[..],
                &[entry(4, function("JMBodyStateToggleAssocFunction"))],
            ]
            .concat(),
            false,
        ),
    ] {
        assert_eq!(
            cut_target(&listed, record.as_ref()),
            (stated, usize::from(stated))
        );
    }
}

#[test]
fn a_cut_after_a_part_copy_takes_the_body_that_the_record_or_the_final_state_proves() {
    let copy = |object| entry(object, function(COPY));
    let cut = || entry(2, function(CUT));
    let join = |object| entry(object, function(JOIN));
    let own = || Some(record(0, &[0, 2]));
    for (listed, record, expected) in [
        (vec![copy(0), cut()], own(), (true, 0)),
        // The final state proves the target without a body record.
        (vec![copy(0), cut()], None, (true, 0)),
        (vec![copy(0), cut()], Some(record(1, &[2])), (true, 0)),
        (vec![copy(0), join(1), cut()], own(), (true, 0)),
        // A later join hides the count, so that only the record states it.
        (vec![copy(0), cut(), join(3)], own(), (true, 1)),
        (vec![copy(0), cut(), join(3)], None, (false, 0)),
        (
            vec![copy(0), cut(), join(3)],
            Some(record(1, &[2])),
            (false, 0),
        ),
        (vec![copy(0), copy(1), cut()], own(), (true, 0)),
        (vec![copy(0), copy(1), cut(), join(3)], own(), (false, 0)),
        // The copy stands between ordinary features.
        (vec![join(0), copy(1), cut()], own(), (true, 0)),
        (vec![join(0), copy(1), cut(), join(3)], own(), (false, 0)),
    ] {
        assert_eq!(cut_target(&listed, record.as_ref()), expected);
    }
}

#[test]
fn a_mirror_of_a_cut_keeps_the_target_of_the_next_cut_without_an_assumption() {
    let decode = |bytes| {
        SolidEdgeCodec
            .decode(&mut Cursor::new(bytes), &DecodeOptions::default())
            .unwrap()
            .ir()
            .clone()
    };
    let cut_only = decode(extent_document(
        "JMCutoutFunction",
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
    ));
    let mut cut = cut_only.design.features[0].clone();
    cut.id = feature_id(2);
    let FeatureOperation::Extrude(op) = &mut cut.definition.operation else {
        panic!("expected extrusion");
    };
    op.output = crate::extents::output(true);
    let plane = Some(([0.02, 0.0, 0.0], [1.0, 0.0, 0.0]));
    // The mirror is object 11 and its seed is object 10.
    for (seed, plane, stated) in [
        ("JMCutoutFunction", plane, true),
        ("JMProtrusionFunction", plane, false),
        ("JMCutoutFunction", None, false),
    ] {
        let mut ir = decode(mirror_document(&MirrorSpec {
            count: 1,
            seeds: &[10],
            plane,
        }));
        ir.design.features.push(cut.clone());
        let listed = [
            entry(0, function(JOIN)),
            entry(10, function(seed)),
            entry(11, Kind::Group),
            entry(2, function(CUT)),
            entry(3, function(JOIN)),
        ];
        let mut losses = Vec::new();
        crate::body_targets::project(&listed, None, &mut ir, &mut losses);
        let operation = &ir
            .design
            .features
            .iter()
            .find(|feature| feature.id == feature_id(2))
            .unwrap()
            .definition
            .operation;
        let FeatureOperation::Extrude(op) = operation else {
            panic!("expected extrusion");
        };
        assert_eq!(
            matches!(
                op.output.boolean,
                Some(Boolean::Apply {
                    targets: Some(Targets::All),
                    ..
                })
            ),
            stated
        );
        assert!(losses.is_empty());
    }
}

type Applied = (Vec<Option<Vec<u32>>>, Vec<Option<Boolean>>, Vec<String>);

/// The Boolean that each listed feature states, and the loss codes, after the
/// records of `bodies` apply. A target reads as the objects that created the
/// target bodies. `None` is a target that stays unread.
fn recorded(names: &[&str], bodies: &[(u32, &[u32])]) -> Applied {
    let bodies = bodies
        .iter()
        .map(|(creator, features)| (Some(*creator), *features))
        .collect::<Vec<_>>();
    applied(names, false, &bodies)
}

/// As [`recorded`], for bodies whose creator can be text. `one_design_body`
/// states that the body entries prove one design body. A construction has no
/// feature in the result.
fn applied(names: &[&str], one_design_body: bool, bodies: &[(Option<u32>, &[u32])]) -> Applied {
    let bodies = bodies
        .iter()
        .map(|(creator, features)| DesignBody {
            creator: *creator,
            features: features.iter().copied().collect(),
        })
        .collect::<Vec<_>>();
    stated_by(names, |listed, ir, losses| {
        crate::body_targets::state(listed, one_design_body, &bodies, ir, losses);
    })
}

/// As [`applied`], for the targets that `state` states.
fn stated_by(
    names: &[&str],
    state: impl FnOnce(&[Listed], &mut CadIr, &mut Vec<LossNote>),
) -> Applied {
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
    let base = ir.design.features[0].clone();
    ir.design.features.clear();
    let mut listed = Vec::new();
    for (object, name) in (0_u32..).zip(names) {
        if *name == OFFSET {
            listed.push(Listed {
                object,
                kind: Kind::Construction(Some((*name).to_owned())),
                suppressed: Some(false),
            });
            continue;
        }
        let mut feature = base.clone();
        feature.id = feature_id(object);
        if *name == COPY {
            feature.definition.operation = FeatureOperation::Native {
                kind: CodecName::new(&cadmpeg_ir::codec_id!("solidedge"), COPY).unwrap(),
                marker: None,
                native_options: BTreeMap::new(),
                source_settings: BTreeMap::new(),
            };
        } else {
            let FeatureOperation::Extrude(op) = &mut feature.definition.operation else {
                panic!("expected extrusion");
            };
            op.output = crate::extents::output(*name == CUT);
        }
        ir.design.features.push(feature);
        listed.push(Listed {
            object,
            kind: Kind::Function(Some((*name).to_owned())),
            suppressed: Some(false),
        });
    }
    let mut losses = Vec::new();
    state(&listed, &mut ir, &mut losses);
    let booleans = ir
        .design
        .features
        .iter()
        .map(|feature| match &feature.definition.operation {
            FeatureOperation::Extrude(op) => op.output.boolean.clone(),
            _ => None,
        })
        .collect::<Vec<_>>();
    let targets = booleans
        .iter()
        .map(|boolean| {
            let Some(Boolean::Apply {
                targets: Some(Targets::Selected(selection)),
                ..
            }) = boolean
            else {
                return None;
            };
            let Picks::Named(picks) = &selection.picks else {
                return None;
            };
            Some(
                (0_u32..)
                    .take(names.len())
                    .filter(|object| {
                        picks.as_slice().iter().any(|pick| {
                            matches!(
                                &pick.target,
                                PickTarget::Entity(TopoName::Generated {
                                    kind: NameKind::Body,
                                    feature,
                                    ..
                                }) if *feature == feature_id(*object)
                            )
                        })
                    })
                    .collect(),
            )
        })
        .collect();
    let codes = losses.iter().map(|loss| loss.code.to_string()).collect();
    (targets, booleans, codes)
}

const JOIN: &str = "JMProtrusionFunction";
const CUT: &str = "JMCutoutFunction";
const OFFSET: &str = "JMOffsetSurfaceAssocFunc";
const COPY: &str = "JMPartCopyFunction";
const ASSUMED: &str = "feature.boolean-target-assumed";
const UNREAD: &str = "feature.boolean-target-unread";

#[test]
fn each_cut_takes_the_body_whose_record_lists_it() {
    let (targets, booleans, codes) =
        recorded(&[JOIN, JOIN, CUT, CUT], &[(0, &[0, 2]), (1, &[1, 3])]);
    assert_eq!(targets, [None, None, Some(vec![0]), Some(vec![1])]);
    assert_eq!(booleans[0], Some(Boolean::NewBody));
    assert_eq!(booleans[1], Some(Boolean::NewBody));
    assert_eq!(codes.len(), 1);
    assert!(codes[0].contains(ASSUMED));
}

#[test]
fn one_design_body_keeps_its_proof_before_a_construction() {
    let (targets, booleans, codes) =
        applied(&[JOIN, CUT, OFFSET, CUT], true, &[(Some(0), &[0, 1, 3])]);
    assert!(matches!(
        booleans[1],
        Some(Boolean::Apply {
            targets: Some(Targets::All),
            ..
        })
    ));
    assert_eq!(targets[2], Some(vec![0]));
    assert!(codes.iter().any(|code| code.contains(ASSUMED)));
    assert!(!codes.iter().any(|code| code.contains(UNREAD)));
}

#[test]
fn a_construction_keeps_the_targets_that_the_records_state() {
    let (targets, _, codes) = recorded(&[JOIN, JOIN, OFFSET, CUT], &[(0, &[0, 3]), (1, &[1])]);
    assert_eq!(targets, [None, None, Some(vec![0])]);
    assert!(!codes.iter().any(|code| code.contains(UNREAD)));
}

#[test]
fn a_body_with_a_named_creator_leaves_only_its_own_features_unread() {
    let (targets, _, codes) = applied(
        &[JOIN, JOIN, CUT, CUT],
        false,
        &[(Some(0), &[0, 2]), (Some(1), &[1]), (None, &[3])],
    );
    assert_eq!(targets, [None, None, Some(vec![0]), None]);
    assert!(codes.iter().any(|code| code.contains(UNREAD)));
}

#[test]
fn a_cut_that_two_records_list_takes_both_bodies() {
    let (targets, _, _) = recorded(&[JOIN, JOIN, CUT], &[(0, &[0, 2]), (1, &[1, 2])]);
    assert_eq!(targets[2], Some(vec![0, 1]));
}

#[test]
fn a_cut_that_splits_a_body_takes_the_body_that_it_split() {
    // The cut 1 creates the second body; the cut 2 changes both parts.
    let (targets, booleans, _) = recorded(&[JOIN, CUT, CUT], &[(0, &[0, 1, 2]), (1, &[0, 1, 2])]);
    assert_eq!(targets, [None, Some(vec![0]), Some(vec![0, 1])]);
    assert_eq!(booleans[0], Some(Boolean::NewBody));
}

#[test]
fn a_cut_without_a_proved_record_stays_unread_with_a_loss() {
    for (names, bodies) in [
        // No record lists the cut.
        (&[JOIN, JOIN, CUT][..], &[(0, &[0][..]), (1, &[1][..])][..]),
        // The feature that created the listed body is not in the order.
        (&[JOIN, JOIN, CUT][..], &[(0, &[0][..]), (9, &[2][..])][..]),
        // A feature with an unread effect follows.
        (
            &[JOIN, JOIN, CUT, "JMBodyStateToggleAssocFunction"][..],
            &[(0, &[0, 2][..]), (1, &[1][..])][..],
        ),
    ] {
        let (targets, _, codes) = recorded(names, bodies);
        assert_eq!(targets[2], None);
        assert!(codes.iter().any(|code| code.contains(UNREAD)));
    }
}

#[test]
fn a_protrusion_that_created_a_body_makes_a_new_body_before_an_unread_effect() {
    let (_, booleans, _) = recorded(
        &[JOIN, JOIN, "JMMultibodyBooleanFunction"],
        &[(0, &[0, 2]), (1, &[1])],
    );
    assert_eq!(booleans[1], Some(Boolean::NewBody));
}

#[test]
fn a_base_tab_that_created_a_recorded_body_has_a_known_effect() {
    const TAB: &str = "JMBaseTabFunction";
    let (targets, _, _) = recorded(&[TAB, JOIN, CUT], &[(0, &[0, 2]), (1, &[1, 2])]);
    assert_eq!(targets[2], Some(vec![0, 1]));
    let (targets, _, _) = recorded(&[JOIN, TAB, CUT], &[(0, &[0, 2])]);
    assert_eq!(targets[2], None);
}

/// Which features take all bodies in a document that stores no body record.
fn unrecorded(names: &[&str]) -> (Vec<bool>, Vec<String>) {
    let (_, booleans, codes) = stated_by(names, crate::body_targets::unrecorded::state);
    let all = booleans
        .iter()
        .map(|boolean| {
            matches!(
                boolean,
                Some(Boolean::Apply {
                    targets: Some(Targets::All),
                    ..
                })
            )
        })
        .collect();
    (all, codes)
}

#[test]
fn an_older_part_without_records_joins_and_cuts_its_one_body_by_assumption() {
    let (all, codes) = unrecorded(&["JMBaseContourFlangeFunction", CUT, JOIN, JOIN, CUT]);
    assert_eq!(all, [false, true, true, true, true]);
    assert_eq!(codes.len(), 1);
    assert!(codes[0].contains(ASSUMED));
}

#[test]
fn an_older_part_without_records_keeps_unproved_targets_unread() {
    for names in [
        // A feature with an unread effect.
        &[JOIN, JOIN, CUT, "JMBodyStateToggleAssocFunction"][..],
        // The first feature that can change a body creates none.
        &[CUT, JOIN, CUT][..],
    ] {
        let (all, codes) = unrecorded(names);
        assert!(all.iter().all(|all| !all));
        assert!(codes.is_empty());
    }
    let (all, _) = unrecorded(&[JOIN, JOIN, OFFSET, CUT]);
    assert_eq!(all, [false, true, false]);
}

#[test]
fn a_part_copy_that_a_record_names_creates_a_body_for_the_records_of_several_bodies() {
    // The copy and the protrusion each create a body, and each cut changes one.
    let (targets, booleans, codes) =
        recorded(&[COPY, JOIN, CUT, CUT], &[(0, &[0, 2]), (1, &[1, 3])]);
    assert_eq!(targets, [None, None, Some(vec![0]), Some(vec![1])]);
    assert_eq!(booleans[1], Some(Boolean::NewBody));
    assert_eq!(codes.len(), 1);
    assert!(codes[0].contains(ASSUMED));

    // Two copies create two bodies.
    let (targets, _, codes) = recorded(&[COPY, COPY, CUT], &[(0, &[0, 2]), (1, &[1, 2])]);
    assert_eq!(targets, [None, None, Some(vec![0, 1])]);
    assert_eq!(codes.len(), 1);

    // The copy stands between ordinary features.
    let (targets, _, codes) = recorded(&[JOIN, COPY, CUT], &[(0, &[0]), (1, &[1, 2])]);
    assert_eq!(targets, [None, None, Some(vec![1])]);
    assert_eq!(codes.len(), 1);
}

#[test]
fn a_part_copy_that_no_record_names_keeps_each_target_unread() {
    for names in [&[COPY, JOIN, CUT, JOIN][..], &[JOIN, COPY, CUT, JOIN][..]] {
        let creator = u32::from(names[0] != JOIN);
        let (targets, _, codes) = recorded(names, &[(creator, &[creator, 2]), (3, &[3])]);
        assert_eq!(targets[2], None);
        assert!(codes.iter().any(|code| code.contains(UNREAD)));
    }
    // Two bodies of one copy have no separate names.
    let (targets, _, codes) = recorded(&[COPY, CUT], &[(0, &[0, 1]), (0, &[0, 1])]);
    assert_eq!(targets[1], None);
    assert!(codes.iter().any(|code| code.contains(UNREAD)));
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
        crate::body_targets::project(&listed, None, &mut ir, &mut Vec::new());
        let FeatureOperation::Extrude(op) = &ir.design.features[0].definition.operation else {
            panic!("expected extrusion");
        };
        let Some(Boolean::Apply { targets, .. }) = &op.output.boolean else {
            panic!("expected a combination");
        };
        assert_eq!(matches!(targets, Some(Targets::All)), all);
    }
}
