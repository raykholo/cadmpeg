// SPDX-License-Identifier: Apache-2.0
//! The sweep path from the stored chain spline, and the section plane at its
//! start.

use cadmpeg_core::json;
use cadmpeg_ir::design::container::{Container, OrderedKind};
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::ids::{ContainerId, FeatureId};
use cadmpeg_ir::design::ops::sketch::{
    EntityDefinition, EntityForm, PlanarCurve, SketchEntity, SketchPlane,
};
use cadmpeg_ir::design::ops::swept::{SpineLimits, Sweep, SweepControls, SweepSection};
use cadmpeg_ir::design::options::{NativeOptions, SolidOutput};
use cadmpeg_ir::design::refs::Member;
use cadmpeg_ir::design::selection::Picks;
use cadmpeg_ir::document::CadIr;
use cadmpeg_ir::math::Point2;
use cadmpeg_ir::scalar::PositiveLength;
use cadmpeg_ir::units::FinitePoint2;
use serde_json::Value;

use super::super::operations::selections;
use super::super::sketches::section_holder;
use super::{
    apply, place_section, section_circle, state_circle, state_path, trajectory, Trajectory,
};
use crate::decode::feature_record::FeatureRecord;
use crate::decode::operation::{Effect, Operation, Profile, Sweep as SweepOperation};
use crate::decode::sweep::nurbs::interpolation_nurbs_curve;
use crate::feature::definitions::{
    FeatureCircleSegment, FeatureDefinition, FeatureSavedCircle, FeatureSavedEntity,
    FeatureSavedSection, FeatureSegmentTable,
};
use crate::feature::entity::FeatureEntityTable;
use crate::feature::segment_rows::SegmentRow;
use crate::surface::fillet::FilletSurfaceCarrier;
use crate::surface::{
    InlineType26MinorRadius, SurfaceBodyBoundary, SurfaceKind, SurfaceParameterCarrier,
    SurfaceParameterRecord, SurfaceRow,
};
use crate::test_support::test_design::unplaced_sketch;
use crate::test_support::{
    blank_definition, chain_payload, feature_entity_table, surface_row, table_entry,
};

fn definition(owner: u32, body: Vec<u8>) -> FeatureDefinition {
    FeatureDefinition {
        body,
        ..blank_definition(917, Some(owner))
    }
}

fn table(sides: &[u32]) -> FeatureEntityTable {
    let entries = sides
        .iter()
        .map(|&id| table_entry(id, 200, Some(11)))
        .collect();
    feature_entity_table(7, 29, entries)
}

fn row(id: u32, kind: SurfaceKind, feature_id: u32) -> SurfaceRow {
    surface_row(id, kind, feature_id, 0)
}

/// A tube of radius 1 about the straight chain spline.
fn carrier() -> FilletSurfaceCarrier {
    let along = |y: f64| vec![[0.0, y, 0.0], [10.0, y, 0.0], [20.0, y, 0.0]];
    FilletSurfaceCarrier {
        u_bounds: [0.0, std::f64::consts::PI],
        v_bounds: [0.0, 1.0],
        params: vec![0.0, 10.0, 20.0],
        pnt_points: along(1.0),
        ctr_points: along(0.0),
        tan_points: vec![[1.0, 0.0, 0.0]; 3],
        pnt_end_tangents: [[1.0, 0.0, 0.0]; 2],
        ctr_end_tangents: [[1.0, 0.0, 0.0]; 2],
        tan_end_tangents: [[0.0; 3]; 2],
        par_v: [0.0, 20.0],
    }
}

fn parameter(surface_id: u32, carrier: FilletSurfaceCarrier) -> SurfaceParameterRecord {
    SurfaceParameterRecord {
        surface_id,
        body: Vec::new(),
        scalar_tokens: Vec::new(),
        opaque_spans: Vec::new(),
        scalar_frames: Vec::new(),
        carrier: SurfaceParameterCarrier::ResolvedFillet(Box::new(carrier)),
        type26_minor_radius: InlineType26MinorRadius::Absent,
        boundary: SurfaceBodyBoundary::NextRow,
        offset: 0,
        body_offset: 0,
    }
}

fn read(
    definitions: &[FeatureDefinition],
    tables: &[FeatureEntityTable],
    rows: &[SurfaceRow],
    parameters: &[SurfaceParameterRecord],
) -> Option<Trajectory> {
    crate::decode::with_service_context(|ctx| {
        trajectory(ctx, definitions, tables, rows, parameters, 7)
    })
    .expect("bounded read")
}

fn rows() -> [SurfaceRow; 2] {
    [
        row(5, SurfaceKind::Fillet, 7),
        row(6, SurfaceKind::Fillet, 7),
    ]
}

#[test]
fn side_faces_about_the_stored_spline_state_the_path() {
    let path = read(
        &[definition(7, chain_payload())],
        &[table(&[5, 6])],
        &rows(),
        &[parameter(5, carrier()), parameter(6, carrier())],
    )
    .expect("confirmed path");
    assert_eq!(path.spline.points, [[0.0; 3], [20.0, 0.0, 0.0]]);
    assert_eq!(path.radial, [0.0, 1.0, 0.0]);
}

#[test]
fn a_path_needs_one_read_chain_of_the_sweep() {
    let tables = [table(&[5])];
    let parameters = [parameter(5, carrier())];
    let mut unread = chain_payload();
    unread.pop();
    for definitions in [
        vec![],
        vec![definition(7, b"no chain".to_vec())],
        vec![definition(8, chain_payload())],
        vec![definition(7, unread)],
        vec![
            definition(7, chain_payload()),
            definition(7, chain_payload()),
        ],
    ] {
        assert_eq!(read(&definitions, &tables, &rows(), &parameters), None);
    }
}

#[test]
fn every_side_face_needs_a_carrier_about_the_spline() {
    let definitions = [definition(7, chain_payload())];
    let with = |change: fn(&mut FilletSurfaceCarrier)| {
        let mut other = carrier();
        change(&mut other);
        read(
            &definitions,
            &[table(&[5, 6])],
            &rows(),
            &[parameter(5, carrier()), parameter(6, other)],
        )
    };
    // A section off the path: the centres are not on the spline.
    assert_eq!(with(|c| c.ctr_points = vec![[0.0, 2.0, 0.0]; 3]), None);
    // A station that leaves the curve between its points.
    assert_eq!(with(|c| c.ctr_points[1] = [10.0, 0.5, 0.0]), None);
    // A path that goes on past the spline.
    assert_eq!(
        with(|c| {
            c.params.push(30.0);
            c.ctr_points.push([30.0, 0.0, 0.0]);
        }),
        None
    );
    assert_eq!(with(|c| c.ctr_end_tangents[1] = [0.0, 1.0, 0.0]), None);
    // A spline point that no station holds.
    assert_eq!(with(|c| c.params[2] = 19.0), None);
    let one = [parameter(5, carrier())];
    assert_eq!(read(&definitions, &[table(&[5, 6])], &rows(), &one), None);
    assert_eq!(read(&definitions, &[table(&[])], &rows(), &one), None);
    assert_eq!(read(&definitions, &[], &rows(), &one), None);
    for bad in [
        row(5, SurfaceKind::Plane, 7),
        row(5, SurfaceKind::Fillet, 8),
    ] {
        assert_eq!(read(&definitions, &[table(&[5])], &[bad], &one), None);
    }
}

fn item<T: serde::de::DeserializeOwned>(value: &Value) -> T {
    cadmpeg_core::serde_erase::json::from_value(value.clone()).expect("record")
}

fn sweep_id() -> FeatureId {
    item(&json!("creo:model:feature#7"))
}

/// A model whose timeline is one sweep with an unread path.
fn model() -> CadIr {
    let mut ir = CadIr::empty();
    let operation = FeatureOperation::Sweep(Box::new(Sweep {
        section: SweepSection::Profile(selections::unread()),
        path: selections::unread(),
        controls: SweepControls {
            orientation: None,
            twist: None,
            scaling: None,
        },
        guides: Vec::new(),
        extent: None,
        placement: None,
        limits: SpineLimits {
            start: None,
            end: None,
        },
        transition: None,
        output: SolidOutput {
            body: None,
            boolean: None,
        },
        native_options: NativeOptions::new(),
        source_settings: NativeOptions::new(),
    }));
    ir.design
        .features
        .push(super::super::feature(sweep_id(), operation, None));
    ir.design.containers.push(Container::Ordered {
        name: None,
        id: item::<ContainerId>(&json!("creo:model:timeline#root")),
        kind: OrderedKind::Timeline,
        members: vec![Member::Feature(sweep_id())],
        folders: Vec::new(),
        rollback: None,
        placement: None,
    });
    ir
}

#[test]
fn the_path_is_a_spatial_sketch_before_the_sweep() {
    let mut ir = model();
    let stated = crate::decode::with_service_context(|ctx| {
        let curve = interpolation_nurbs_curve(
            ctx,
            &[[0.0; 3], [20.0, 0.0, 0.0]],
            &[0.0, 20.0],
            [[1.0, 0.0, 0.0]; 2],
        )?
        .expect("curve");
        state_path(ctx, &mut ir, &sweep_id(), 7, curve)
    })
    .expect("bounded projection");
    assert!(stated);
    let Some(Container::Ordered { members, .. }) = ir.design.containers.first() else {
        panic!("timeline");
    };
    assert_eq!(members.len(), 2);
    assert_eq!(members.last(), Some(&Member::Feature(sweep_id())));
    assert_eq!(ir.design.spatial_sketches.len(), 1);
    assert_eq!(ir.design.spatial_sketch_entities.len(), 1);
    let Some(FeatureOperation::Sweep(sweep)) = ir
        .design
        .features
        .first()
        .map(|feature| &feature.definition.operation)
    else {
        panic!("sweep");
    };
    assert!(matches!(sweep.path.picks, Picks::Named(_)));
}

fn circle_sketch(ir: &mut CadIr, radius: f64) {
    let sketch = unplaced_sketch(1, 7);
    ir.design.sketch_entities.push(SketchEntity {
        id: item(&json!("creo:model:sketch_entity#1")),
        sketch: sketch.id.clone(),
        definition: EntityDefinition::Free(PlanarCurve::Circle {
            center: FinitePoint2::new(Point2::new(2.0, 0.0)).expect("center"),
            radius: PositiveLength::new(radius).expect("radius"),
        }),
        roles: Vec::new(),
        construction: Some(false),
        centerline: None,
        native: None,
        native_options: NativeOptions::new(),
        source_settings: NativeOptions::new(),
        native_ref: None,
    });
    ir.design.sketches.push(sketch);
}

fn placed(ir: &mut CadIr) -> bool {
    place_section(ir, &sweep_id(), [0.0; 3], [3.0, 0.0, 0.0], [0.0, 1.0, 0.0])
}

#[test]
fn the_circle_of_the_tube_radius_is_centred_on_the_path_start() {
    let mut ir = model();
    circle_sketch(&mut ir, 1.0);
    assert!(placed(&mut ir));
    let Some(FeatureOperation::Sweep(sweep)) = ir
        .design
        .features
        .first()
        .map(|feature| &feature.definition.operation)
    else {
        panic!("sweep");
    };
    let SweepSection::Profile(section) = &sweep.section else {
        panic!("profile section");
    };
    assert!(matches!(section.picks, Picks::Named(_)));
    let Some(SketchPlane::Placed(placement)) = ir.design.sketches.first().map(|s| &s.plane) else {
        panic!("placed sketch");
    };
    let frame = placement.resolved.as_ref().expect("frame");
    let origin = frame.origin.get();
    assert_eq!([origin.x, origin.y, origin.z], [0.0, -2.0, 0.0]);
    // A second placement does not move it.
    assert!(!placed(&mut ir));
}

#[test]
fn another_section_is_not_placed() {
    let mut other_radius = model();
    circle_sketch(&mut other_radius, 2.0);
    assert!(!placed(&mut other_radius));
    let mut two_curves = model();
    circle_sketch(&mut two_curves, 1.0);
    let mut second = two_curves.design.sketch_entities[0].clone();
    second.id = item(&json!("creo:model:sketch_entity#2"));
    two_curves.design.sketch_entities.push(second);
    assert!(!placed(&mut two_curves));
    assert!(!placed(&mut model()));
}

/// A section of one circle segment 11 and one saved circle of `radius`.
fn circle_section(radius: f64) -> FeatureDefinition {
    let mut section = definition(7, Vec::new());
    let circle = SegmentRow::Circle(FeatureCircleSegment {
        center_id: 0,
        radius_ref: 0,
        external_id: 11,
        offset: 0,
    });
    section.segments = Some(FeatureSegmentTable {
        declared_count: 1,
        has_elided_prototype: false,
        entity_ref: None,
        rows: [circle].into_iter().collect(),
        offset: 0,
    });
    section.saved_section = Some(FeatureSavedSection {
        entities: vec![FeatureSavedEntity::Circle(FeatureSavedCircle {
            entity_id: 2,
            center: [Some(0.0), Some(0.0), Some(0.0)],
            radius: Some(radius),
            body: Vec::new(),
            offset: 0,
        })],
        offset: 0,
    });
    section
}

#[test]
fn the_saved_circle_of_the_tube_radius_states_the_section_circle() {
    let definitions = [definition(7, chain_payload()), circle_section(1.0)];
    let found = section_circle(&definitions, &[table(&[5, 6])], 7, 1.0).expect("section circle");
    assert_eq!((found.segment, found.radius), (11, 1.0));
    assert_eq!(
        section_circle(&definitions, &[table(&[5, 6])], 7, 2.0),
        None
    );
    assert_eq!(section_circle(&definitions, &[table(&[])], 7, 1.0), None);
    let refused = |change: fn(&mut FeatureDefinition)| {
        let mut section = circle_section(1.0);
        change(&mut section);
        section_circle(&[section], &[table(&[5, 6])], 7, 1.0).is_none()
    };
    assert!(!refused(|_| ()));
    assert!(refused(|section| {
        section.order_table = Some(crate::test_support::order_table(Vec::new()));
    }));
    assert!(refused(|section| {
        if let Some(saved) = &mut section.saved_section {
            saved.entities.extend(saved.entities.clone());
        }
    }));
    let other_source = feature_entity_table(7, 29, vec![table_entry(5, 200, Some(12))]);
    assert_eq!(section_circle(&definitions, &[other_source], 7, 1.0), None);
}

#[test]
fn an_unsolved_circle_takes_the_saved_geometry() {
    let mut ir = model();
    circle_sketch(&mut ir, 1.0);
    let mut entity = ir.design.sketch_entities[0].clone();
    entity.definition = EntityDefinition::Defined {
        form: Box::new(EntityForm::Native(
            cadmpeg_core::text::NonBlankString::new("creo:circle").expect("kind"),
        )),
        solved: None,
    };
    entity.construction = None;
    ir.design.sketch_entities[0] = entity.clone();
    let state =
        |ir: &mut CadIr| state_circle(ir, &sweep_id(), &entity.sketch, &entity.id, [2.0, 0.0], 1.0);
    let mut beside_another = ir.clone();
    let mut other = entity.clone();
    other.id = item(&json!("creo:model:sketch_entity#2"));
    beside_another.design.sketch_entities.push(other);
    assert!(!state(&mut beside_another));
    assert!(state(&mut ir));
    assert!(matches!(
        ir.design.sketch_entities[0].definition,
        EntityDefinition::Free(PlanarCurve::Circle { .. })
    ));
    assert!(placed(&mut ir));
}

#[test]
fn a_solved_sketch_entity_keeps_its_geometry() {
    let mut ir = model();
    circle_sketch(&mut ir, 1.0);
    let entity = ir.design.sketch_entities[0].clone();
    assert!(!state_circle(
        &mut ir,
        &sweep_id(),
        &entity.sketch,
        &entity.id,
        [0.0; 2],
        2.0
    ));
}

#[test]
fn a_trajectory_chain_holds_no_section_of_its_feature() {
    assert_eq!(section_holder(&definition(7, chain_payload())), None);
    assert_eq!(
        section_holder(&definition(7, b"no chain".to_vec())),
        Some(7)
    );
}

#[test]
fn a_stored_path_and_its_section_frame_are_charged() {
    let mut scan = crate::test_support::empty_container_scan();
    scan.features.definitions = vec![definition(7, chain_payload()), circle_section(1.0)];
    scan.features.entity_tables = vec![table(&[5, 6])];
    scan.surfaces.rows = rows().to_vec();
    scan.surfaces.parameters = vec![parameter(5, carrier()), parameter(6, carrier())];
    let record = FeatureRecord::new(
        sweep_id(),
        Operation::Sweep(SweepOperation {
            profile: Profile::Unread,
            path: None,
            effect: Effect::Unread,
            solid: None,
            witnessed: true,
        }),
    );
    for sketched in [false, true] {
        let mut ir = model();
        if sketched {
            circle_sketch(&mut ir, 1.0);
        }
        let mut losses = Vec::new();
        crate::decode::with_service_context(|ctx| {
            apply(ctx, &scan, None, &mut ir, &[&record], &mut losses)
        })
        .expect("projection");
        let charged = |code: crate::loss::CreoLossCode| {
            losses
                .iter()
                .filter(|loss| loss.code == code.kind())
                .count()
        };
        assert_eq!(
            charged(crate::loss::CreoLossCode::FeatureSweepPathInferred),
            1
        );
        assert_eq!(
            charged(crate::loss::CreoLossCode::FeatureSweepSectionFrameInferred),
            usize::from(sketched)
        );
    }
}
