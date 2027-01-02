// SPDX-License-Identifier: Apache-2.0
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::names::{NameKind, NativeNameValue, TopoName};
use cadmpeg_ir::design::ops::dressup::HolePositions;
use cadmpeg_ir::design::selection::{PickTarget, Picks};
use cadmpeg_ir::math::Vector3;

#[test]
fn nist_ctc_01_definition_frames_reach_the_written_hole_positions() {
    let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../corpus/nist-pmi/creo/nist_ctc_01_asme1_rd_cr10030.prt.5");
    let bytes = std::fs::read(path).expect("read corpus part");
    let result = super::decode(bytes);
    for (key, expected, direction) in [
        (333, [-160., 45., 0.], [0., 0., -1.]),
        (406, [-160., -45., 0.], [0., 0., -1.]),
        (407, [160., -45., 0.], [0., 0., -1.]),
        (408, [160., 45., 0.], [0., 0., -1.]),
        (2078, [-30., -125., -25.], [0., 1., 0.]),
        (2108, [30., -125., -25.], [0., 1., 0.]),
    ] {
        let id = format!("creo:model:feature#{key}");
        let feature = result
            .ir()
            .design
            .features
            .iter()
            .find(|feature| feature.id.as_str() == id)
            .expect("hole in the model");
        let FeatureOperation::Hole(hole) = &feature.definition.operation else {
            panic!("hole operation");
        };
        let HolePositions::Placed(positions) = &hole.positions else {
            panic!("placed hole");
        };
        let [position] = positions.as_slice() else {
            panic!("one hole position");
        };
        let found: [f64; 3] = position.resolved.expect("stored start").get().into();
        assert!(found
            .into_iter()
            .zip(expected)
            .all(|(a, b)| (a - b).abs() <= 1.0e-9));
        let found: [f64; 3] = Vector3::from(
            hole.direction
                .as_ref()
                .and_then(|direction| direction.resolved)
                .expect("stored sense"),
        )
        .into();
        assert!(found
            .into_iter()
            .zip(direction)
            .all(|(a, b)| (a - b).abs() <= 1.0e-9));
    }
    assert!(!result
        .report()
        .losses
        .iter()
        .any(|loss| loss.code == crate::loss::CreoLossCode::FeatureHoleDirectionAssumed.kind()));
}

#[test]
fn nist_ctc_01_holes_name_the_plane_and_the_face_that_they_start_on() {
    let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../corpus/nist-pmi/creo/nist_ctc_01_asme1_rd_cr10030.prt.5");
    let result = super::decode(std::fs::read(path).expect("read corpus part"));
    let step = |key: u32| super::design::feature(result.ir(), key).id.clone();
    let plane = PickTarget::Datum {
        feature: step(334),
        part: None,
    };
    let face = PickTarget::Entity(TopoName::Generated {
        kind: NameKind::Face,
        feature: step(103),
        role: None,
        generator: None,
        index: None,
    });
    for (key, geometry, target) in [
        (333, 335, &plane),
        (406, 335, &plane),
        (407, 335, &plane),
        (408, 335, &plane),
        (2078, 240, &face),
        (2108, 240, &face),
    ] {
        let feature = super::design::feature(result.ir(), key);
        let FeatureOperation::Hole(hole) = &feature.definition.operation else {
            panic!("hole operation");
        };
        let Some(Picks::Named(picks)) = hole.start.as_ref().map(|start| &start.picks) else {
            panic!("hole {key} names its start");
        };
        let [pick] = picks.as_slice() else {
            panic!("hole {key} has one start");
        };
        assert_eq!(&pick.target, target, "hole {key}");
        assert_eq!(
            pick.native.as_ref().map(|native| &native.value),
            Some(&NativeNameValue::Integers(vec![geometry])),
            "hole {key}"
        );
    }
}
