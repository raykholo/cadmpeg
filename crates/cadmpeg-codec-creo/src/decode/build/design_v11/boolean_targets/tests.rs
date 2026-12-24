// SPDX-License-Identifier: Apache-2.0
use cadmpeg_ir::design::selection::Picks;
use cadmpeg_ir::products::ProductDefinitionKind;
use cadmpeg_ir::scalar::NonZeroLength;

use super::super::{project, root_definition};
use super::*;
use crate::decode::feature_record::FeatureRecord;
use crate::decode::operation::{Effect, Extrude, ExtrudeExtent, Operation, Profile, Travel};
use crate::decode::source_carriers::SourceUnitCarriers;
use crate::feature::input_bodies::FeatureInputBody;
use crate::surface::{BoundaryType, SurfaceKind, SurfaceRow};

fn feature(number: u32) -> FeatureId {
    FeatureId::mint(format!("{FEATURE}{number}")).expect("feature id")
}

/// The design of extrusions with the numbers and effects `extrusions`, and the
/// notes on inferred targets. Extrusion 10 generates surface 6, and extrusion
/// 20 generates surface 7.
fn projected(
    extrusions: &[(u32, Effect)],
    input_bodies: Vec<FeatureInputBody>,
) -> (CadIr, Vec<String>) {
    let mut carriers = SourceUnitCarriers::default();
    for &(number, effect) in extrusions {
        let extrude = Operation::Extrude(Extrude {
            measured_from_section: true,
            profile: Profile::Unread,
            travel: Travel::Unread,
            extent: NonZeroLength::new(10.0).map(ExtrudeExtent::OneSided),
            effect,
            solid: Some(true),
        });
        carriers
            .admit_feature(FeatureRecord::new(feature(number), extrude))
            .expect("feature");
    }
    let mut scan = crate::test_support::empty_container_scan();
    scan.surfaces.rows = [(6, 10), (7, 20)]
        .map(|(id, feature_id)| SurfaceRow {
            id,
            kind: SurfaceKind::Plane,
            feature_id,
            reversed: false,
            boundary_type: BoundaryType::Code00,
            next_surface: 0,
            offset: 0,
        })
        .to_vec();
    scan.features.input_bodies = input_bodies;
    let mut ir = CadIr::empty();
    let definition = crate::decode::with_service_context(|ctx| {
        root_definition(ctx, &mut ir, ProductDefinitionKind::Part)
    })
    .expect("root definition");
    let mut losses = Vec::new();
    crate::decode::with_service_context(|ctx| {
        project(ctx, &scan, &carriers, &mut ir, &definition, &mut losses)
    })
    .expect("projection");
    let kind = crate::loss::CreoLossCode::FeatureBooleanTargetInferred.kind();
    let notes = losses
        .into_iter()
        .filter(|loss| loss.code == kind)
        .map(|loss| loss.message)
        .collect();
    (ir, notes)
}

fn input(feature_id: u32, first_geometry: Option<u32>) -> FeatureInputBody {
    FeatureInputBody {
        feature_id,
        first_geometry,
    }
}

/// The features whose results `holder` changes. `None` where they are unread.
fn targets(ir: &CadIr, holder: u32) -> Option<Vec<FeatureId>> {
    let holder = feature(holder);
    let changed = ir
        .design
        .features
        .iter()
        .find(|feature| feature.id == holder)
        .expect("holder");
    let Some(Boolean::Apply {
        targets: Some(Targets::Selected(selection)),
        ..
    }) = &output(&changed.definition.operation)
        .expect("output")
        .boolean
    else {
        panic!("no selected targets: {changed:#?}");
    };
    assert_eq!(selection.at, Anchor::Input);
    let Picks::Named(picks) = &selection.picks else {
        return None;
    };
    Some(
        picks
            .as_slice()
            .iter()
            .map(|pick| match &pick.target {
                PickTarget::FeatureResult(feature) => feature.clone(),
                other => panic!("not a feature result: {other:?}"),
            })
            .collect(),
    )
}

#[test]
fn a_feature_after_the_one_stored_body_changes_that_body() {
    let (ir, notes) = projected(
        &[
            (10, Effect::NewBody),
            (30, Effect::Join),
            (40, Effect::Cut),
        ],
        vec![input(10, None), input(30, Some(6)), input(40, Some(6))],
    );
    assert_eq!(targets(&ir, 30), Some(vec![feature(10)]));
    assert_eq!(targets(&ir, 40), Some(vec![feature(10)]));
    assert_eq!(notes.len(), 1);
    assert!(
        notes[0].ends_with(": creo:model:feature#30, creo:model:feature#40"),
        "{}",
        notes[0]
    );
}

#[test]
fn a_body_that_the_records_do_not_settle_leaves_the_target_unread() {
    let one = [(10, Effect::NewBody), (30, Effect::Cut)];
    let two = [
        (10, Effect::NewBody),
        (20, Effect::NewBody),
        (30, Effect::Cut),
    ];
    let later = [(30, Effect::Cut), (10, Effect::NewBody)];
    for (case, extrusions, bodies) in [
        ("no stored body", &one[..], vec![]),
        ("a body without geometry", &one[..], vec![input(30, None)]),
        ("geometry without an owner", &one[..], vec![input(30, Some(9))]),
        (
            "two records",
            &one[..],
            vec![input(30, Some(6)), input(30, Some(6))],
        ),
        ("two makers", &two[..], vec![input(30, Some(6))]),
        ("a later maker", &later[..], vec![input(30, Some(6))]),
    ] {
        let (ir, notes) = projected(extrusions, bodies);
        assert_eq!(targets(&ir, 30), None, "{case}");
        assert!(notes.is_empty(), "{case}");
    }
}
