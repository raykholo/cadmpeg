// SPDX-License-Identifier: Apache-2.0
use super::{apply, with_stored_placement};
use crate::container::ContainerScan;
use crate::decode::feature_record::FeatureRecord;
use crate::decode::operation::{Faces, Hole, HoleForm, HolePlacement, Operation};
use crate::decode::source_carriers::SourceUnitCarriers;
use crate::feature::hole_places::{hole_places, HolePlace, HoleStart};
use crate::feature::schema::SchemaClass;
use crate::loss::CreoLossCode;
use cadmpeg_ir::math::{Point3, Vector3};
use cadmpeg_ir::scalar::{FinitePoint3, NonZeroLength, NonzeroVector3};

fn stored() -> HolePlace {
    let mut bytes = b"#FeatDefs\n\xe0\x00feat_defs_911\0\xf2\xf8\x01\xf7\x02\xfb\xe3\xf7\x03\x2a\xf6\x02\xe1\xe3".to_vec();
    bytes.extend([0x0f, 0x18, 0xe5, 0x0f, 0x18, 0xe5, 0x0f, 0x18, 0xe5]);
    bytes.extend([0xf6, 0, 0xf8, 1, 0xf7, 4, 0xfb, 0xe3, 0xf7, 5]);
    bytes.extend([
        0x93, 0xf0, 0x2f, 0x10, 0, 0xf6, 0xf6, 0xf6, 0xf6, 0, 0, 0, 0xe6, 0xf6,
    ]);
    bytes.extend([0xf2, 0xf7, 8, 0xf8, 1, 0xf7, 8, 0xfb, 0xe3]);
    let places = hole_places(&bytes);
    *places.first().expect("stored placement")
}

fn directed(position: [f64; 3], direction: [f64; 3]) -> HolePlacement {
    HolePlacement::Directed {
        position: FinitePoint3::new(Point3::from(position)).unwrap(),
        direction: NonzeroVector3::new(Vector3::from(direction)).unwrap(),
    }
}

fn hole(placements: Vec<HolePlacement>) -> Hole {
    Hole {
        entry: Some(Faces::Native("creo:visibgeom:surface#7".into())),
        placements,
        direction_from_axis: true,
        form: HoleForm::Simple,
        diameter: None,
        depth: NonZeroLength::new(10.),
        flat_bottom: true,
        extent: crate::decode::operation::HoleExtent::Stored,
    }
}

fn face(id: u32) -> Faces {
    Faces::Native(format!("creo:visibgeom:surface#{id}"))
}

fn placed(scan: &ContainerScan<'_>, carriers: &SourceUnitCarriers, hole: Hole) -> Hole {
    with_stored_placement(scan, carriers, 42, hole, |id| Ok(face(id))).expect("placed hole")
}

#[test]
fn feat_defs_places_a_hole_without_a_geometric_position_and_keeps_its_depth() {
    let mut found = hole(vec![]);
    let before = found.clone();
    assert_eq!(apply(&mut found, &stored(), None), None);
    assert_eq!(found.placements, vec![directed([0.; 3], [0., 0., 1.])]);
    assert!(!found.direction_from_axis);
    assert_eq!(found.depth, before.depth);
    assert_eq!(found.depth_loss(), None);
    assert_eq!(found.entry, before.entry);
}

#[test]
fn feat_defs_disagreement_keeps_the_geometry_and_its_assumption() {
    for placement in [
        directed([1., 0., 0.], [0., 0., 1.]),
        directed([0.; 3], [1., 0., 0.]),
    ] {
        let mut found = hole(vec![placement]);
        let before = found.clone();
        assert_eq!(
            apply(&mut found, &stored(), None),
            Some(CreoLossCode::FeatureHolePlacementConflict)
        );
        assert_eq!(found, before);
    }
}

#[test]
fn feat_defs_start_at_the_other_end_keeps_the_depth_and_drops_the_entry_face() {
    let mut found = hole(vec![directed([0., 0., 10.], [0., 0., -1.])]);
    assert_eq!(
        apply(&mut found, &stored(), None),
        Some(CreoLossCode::FeatureHoleStartOperandsUnread)
    );
    assert_eq!(found.placements, vec![directed([0.; 3], [0., 0., 1.])]);
    assert_eq!(found.depth, NonZeroLength::new(10.));
    assert_eq!(found.entry, None);
    assert!(!found.direction_from_axis);
}

#[test]
fn feat_defs_start_before_the_bore_measures_the_depth_to_its_far_end() {
    for placement in [
        directed([0., 0., 2.], [0., 0., 1.]),
        directed([0., 0., 12.], [0., 0., -1.]),
    ] {
        let mut found = hole(vec![placement]);
        assert_eq!(
            apply(&mut found, &stored(), None),
            Some(CreoLossCode::FeatureHoleStartOperandsUnread)
        );
        assert_eq!(found.depth, NonZeroLength::new(12.));
        assert_eq!(
            found.depth_loss(),
            Some(CreoLossCode::FeatureHoleDepthComputed)
        );
        assert_eq!(found.entry, None);
    }
}

#[test]
fn feat_defs_agreement_keeps_the_supported_depth_and_entry_face() {
    let mut found = hole(vec![directed([0.; 3], [0., 0., 1.])]);
    let before = found.clone();
    assert_eq!(apply(&mut found, &stored(), None), None);
    assert_eq!(found.depth, before.depth);
    assert_eq!(found.depth_loss(), None);
    assert_eq!(found.entry, before.entry);
    assert!(!found.direction_from_axis);
    // The bore lies behind the start, so no depth is left along the stored sense.
    let mut reversed = hole(vec![directed([0.; 3], [0., 0., -1.])]);
    assert_eq!(
        apply(&mut reversed, &stored(), None),
        Some(CreoLossCode::FeatureHoleStartOperandsUnread)
    );
    assert_eq!(reversed.depth, None);
    assert_eq!(reversed.entry, before.entry);
}

#[test]
fn feat_defs_places_an_unoriented_axis_but_refuses_multiple_axes() {
    let mut found = hole(vec![HolePlacement::Axis {
        origin: FinitePoint3::new(Point3::new(0., 0., 10.)).unwrap(),
        axis: NonzeroVector3::new(Vector3::new(0., 0., -2.)).unwrap(),
    }]);
    assert_eq!(apply(&mut found, &stored(), None), None);
    assert_eq!(found.placements, vec![directed([0.; 3], [0., 0., 1.])]);
    assert_eq!(found.depth, NonZeroLength::new(10.));
    let mut several = hole(vec![directed([0.; 3], [0., 0., 1.]); 2]);
    let before = several.clone();
    assert_eq!(
        apply(&mut several, &stored(), None),
        Some(CreoLossCode::FeatureHolePlacementConflict)
    );
    assert_eq!(several, before);
}

#[test]
fn only_a_present_hole_with_visible_geometry_gets_a_stored_place() {
    let mut scan = crate::test_support::one_surface_feature_scan(
        42,
        SchemaClass::Hole,
        crate::surface::SurfaceKind::Cylinder,
    );
    scan.features.ids.push(42);
    scan.features.hole_places.push(stored());
    let carriers = SourceUnitCarriers::default();
    let found = hole(vec![directed([0.; 3], [0., 0., 1.])]);
    assert!(!placed(&scan, &carriers, found.clone()).direction_from_axis);
    scan.features.ids.clear();
    assert_eq!(placed(&scan, &carriers, found.clone()), found);
    scan.features.ids.push(42);
    scan.surfaces.nonvisible_rows = std::mem::take(&mut scan.surfaces.rows);
    assert_eq!(placed(&scan, &carriers, found.clone()), found);
    scan.surfaces.rows = std::mem::take(&mut scan.surfaces.nonvisible_rows);
    scan.features.operation_states = crate::feature::operations::operation_states(b"Hole id 42\0");
    assert!(!scan.features.operation_states.is_empty());
    assert_eq!(placed(&scan, &carriers, found.clone()), found);
    scan.features.operation_states.clear();
    scan.features.hole_places.clear();
    assert_eq!(placed(&scan, &carriers, found.clone()), found);
    assert!(carriers.take_losses().is_empty());
}

#[test]
fn feat_defs_conflict_is_reported_for_the_hole_that_keeps_its_geometry() {
    let mut scan = crate::test_support::one_surface_feature_scan(
        42,
        SchemaClass::Hole,
        crate::surface::SurfaceKind::Cylinder,
    );
    scan.features.ids.push(42);
    scan.features.hole_places.push(stored());
    let carriers = SourceUnitCarriers::default();
    let found = hole(vec![directed([1., 0., 0.], [0., 0., 1.])]);
    assert_eq!(placed(&scan, &carriers, found.clone()), found);
    let losses = carriers.take_losses();
    let [loss] = losses.as_slice() else {
        panic!("one conflict loss");
    };
    assert_eq!(loss.code, CreoLossCode::FeatureHolePlacementConflict.kind());
    assert_eq!(loss.entity.as_deref(), Some("creo:model:feature#42"));
}

#[test]
fn a_changed_start_keeps_the_dimensions_of_the_counterbore() {
    use cadmpeg_ir::scalar::PositiveLength;
    let mut found = hole(vec![directed([0., 0., 10.], [0., 0., -1.])]);
    found.form = HoleForm::Counterbore {
        diameter: PositiveLength::new(8.),
        depth: PositiveLength::new(2.),
    };
    let form = found.form;
    apply(&mut found, &stored(), None);
    assert_eq!(found.form, form);
}

#[test]
fn a_through_all_extent_survives_a_numeric_start_adjustment_without_a_depth_note() {
    let mut found = hole(vec![directed([0., 0., 2.], [0., 0., 1.])]);
    found.extent = crate::decode::operation::HoleExtent::ThroughAll;
    assert_eq!(
        apply(&mut found, &stored(), None),
        Some(CreoLossCode::FeatureHoleStartOperandsUnread)
    );
    assert_eq!(found.depth, NonZeroLength::new(12.));
    assert_eq!(
        found.extent,
        crate::decode::operation::HoleExtent::ThroughAll
    );
    assert_eq!(found.depth_loss(), None);
}

#[test]
fn the_named_start_fills_only_a_missing_entry_face() {
    let mut found = Hole {
        entry: None,
        ..hole(vec![])
    };
    assert_eq!(apply(&mut found, &stored(), Some(face(9))), None);
    assert_eq!(found.entry, Some(face(9)));

    let mut kept = hole(vec![directed([0.; 3], [0., 0., 1.])]);
    assert_eq!(apply(&mut kept, &stored(), Some(face(9))), None);
    assert_eq!(kept.entry, Some(face(7)));

    let mut replaced = hole(vec![directed([0., 0., 10.], [0., 0., -1.])]);
    assert_eq!(apply(&mut replaced, &stored(), Some(face(9))), None);
    assert_eq!(replaced.entry, Some(face(9)));

    let mut conflicting = Hole {
        entry: None,
        ..hole(vec![directed([1., 0., 0.], [0., 0., 1.])])
    };
    assert_eq!(
        apply(&mut conflicting, &stored(), Some(face(9))),
        Some(CreoLossCode::FeatureHolePlacementConflict)
    );
    assert_eq!(conflicting.entry, None);
}

#[test]
fn an_unconfirmed_start_is_unread_only_in_a_placed_hole_without_an_entry_face() {
    let mut scan = crate::test_support::one_surface_feature_scan(
        42,
        SchemaClass::Hole,
        crate::surface::SurfaceKind::Cylinder,
    );
    scan.features.ids.push(42);
    scan.features.hole_places.push(HolePlace {
        start_unconfirmed: true,
        ..stored()
    });
    for (entry, origin, found, conflicts) in [
        (Some(face(7)), [0.; 3], Some(face(7)), 0),
        (None, [0.; 3], Some(Faces::Unread), 0),
        // The stored placement of a hole on another axis is not used.
        (None, [1., 0., 0.], None, 1),
    ] {
        let carriers = SourceUnitCarriers::default();
        let hole = Hole {
            entry,
            ..hole(vec![directed(origin, [0., 0., 1.])])
        };
        assert_eq!(placed(&scan, &carriers, hole).entry, found);
        // The note of an unread start is written for the finished hole step.
        assert_eq!(carriers.take_losses().len(), conflicts);
    }
}

#[test]
fn a_start_outside_the_visible_rows_names_only_an_earlier_datum_plane_step() {
    use crate::surface::SurfaceKind;
    let step = |id: u32| {
        cadmpeg_ir::design::ids::FeatureId::mint(format!("creo:model:feature#{id}"))
            .expect("feature id")
    };
    let start = |start, owners: &[u32], operation: Option<Operation>| {
        let mut scan = crate::test_support::one_surface_feature_scan(
            42,
            SchemaClass::Hole,
            SurfaceKind::Cylinder,
        );
        scan.features.ids.push(42);
        scan.features.hole_places.push(HolePlace {
            start: Some(start),
            ..stored()
        });
        scan.surfaces.nonvisible_rows.extend(
            owners
                .iter()
                .map(|owner| crate::test_support::surface_row(9, SurfaceKind::Plane, *owner, 0)),
        );
        let mut carriers = SourceUnitCarriers::default();
        if let Some(operation) = operation {
            carriers.admit_feature(FeatureRecord::new(step(8), operation));
        }
        let hole = Hole {
            entry: None,
            ..hole(vec![])
        };
        placed(&scan, &carriers, hole).entry
    };
    let hidden = |id, datum| {
        Some(Faces::Hidden {
            id,
            datum,
            native: format!("creo:featdefs:hole_start#42:{id}"),
        })
    };
    let datum = || Some(Operation::DatumPlane(None));
    assert_eq!(start(HoleStart::Face(7), &[], None), Some(face(7)));
    assert_eq!(start(HoleStart::Face(9), &[], None), hidden(9, None));
    for named in [HoleStart::Face(9), HoleStart::DatumPlane(9)] {
        assert_eq!(start(named, &[8], datum()), hidden(9, Some(step(8))));
        assert_eq!(start(named, &[8], None), hidden(9, None));
        assert_eq!(
            start(named, &[8], Some(Operation::StoredGeometry)),
            hidden(9, None)
        );
        assert_eq!(start(named, &[8, 6], datum()), hidden(9, None));
    }
    // A visible surface can have the number of a datum plane.
    assert_eq!(start(HoleStart::DatumPlane(7), &[], None), hidden(7, None));
}
