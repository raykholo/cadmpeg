// SPDX-License-Identifier: Apache-2.0
//! The section plane of a sweep, from its stored frame and section cap face.

use std::collections::{BTreeMap, BTreeSet};

use cadmpeg_core::json;
use cadmpeg_ir::design::construction::FrameValue;
use cadmpeg_ir::design::ids::FeatureId;
use cadmpeg_ir::design::ops::sketch::{Sketch, SketchOrigin, SketchPlane};
use cadmpeg_ir::document::Topology;
use serde_json::Value;

use super::{path_frame, place, record_frame, resolve, section_cap};
use crate::datum::{DatumPlane, DatumPlaneRecord};
use crate::decode::surfaces::prototypes::PrototypeLocalFrame;
use crate::feature::definitions::{
    DefinitionIdentity, FeatureDefinition, FeatureParameterFrame, FeatureParameterFrameKind,
    FeatureParameterFrameOwner, FeatureSection3d, FeatureSectionOrientation, ReferencePlanes,
};
use crate::feature::entity::{
    EntryPayload, FeatureEntityTable, FeatureEntityTableEntry, PlainClass,
};
use crate::surface::{BoundaryType, SurfaceKind, SurfaceRow};

fn item<T: serde::de::DeserializeOwned>(value: &Value) -> T {
    serde_json::from_str(&value.to_string()).expect("record")
}

fn row(id: u32, kind: SurfaceKind, feature_id: u32) -> SurfaceRow {
    SurfaceRow {
        id,
        kind,
        feature_id,
        reversed: false,
        boundary_type: BoundaryType::Code00,
        next_surface: 0,
        offset: 0,
    }
}

fn table(feature: u32, caps: &[(u32, u32)]) -> FeatureEntityTable {
    let entries = caps
        .iter()
        .map(|&(class, entity_id)| FeatureEntityTableEntry {
            entity_id,
            payload: EntryPayload::Plain {
                class: PlainClass::new(class).expect("plain class"),
            },
            prefixed: false,
            offset: 0,
            end_offset: 0,
        })
        .collect();
    FeatureEntityTable::new(feature, 29, entries, &BTreeSet::new(), 0)
}

fn body() -> Topology {
    let mut geometry = Topology::default();
    geometry.surfaces.push(item(&json!({
        "id": "creo:visibgeom:surface#5",
        "geometry": {"kind": "solved", "value": {"kind": "plane",
            "origin": {"x": 3.0, "y": 4.0, "z": 5.0},
            "normal": {"x": 1.0, "y": 0.0, "z": 0.0},
            "u_axis": {"x": 0.0, "y": 0.0, "z": -1.0}}},
    })));
    geometry
}

fn sketch() -> Sketch {
    item(&json!({
        "id": "creo:model:sketch#1",
        "owner": "creo:model:feature#7",
        "plane": {"kind": "placed",
            "inputs": [{"reference": {"kind": "picks", "value": {
                "at": {"kind": "input"}, "picks": {"kind": "unread"}}}}],
            "after": [], "resolved_in": {}},
        "solve": {"status": "current"},
        "loops": [], "native_options": {}, "source_settings": {},
    }))
}

/// The frame of a section on the plane of the cap, with its u axis along -Z.
fn stored(x: f64) -> FrameValue {
    item(&json!({
        "origin": {"x": x, "y": 0.0, "z": 0.0},
        "x_axis": {"x": 0.0, "y": 0.0, "z": -1.0},
        "y_axis": {"x": 0.0, "y": 1.0, "z": 0.0},
        "z_axis": {"x": 1.0, "y": 0.0, "z": 0.0},
    }))
}

fn run(geometry: &Topology, sketches: &mut [Sketch], frame: FrameValue) {
    place(
        geometry,
        sketches,
        &[table(7, &[(204, 5), (203, 6)])],
        &[row(5, SurfaceKind::Plane, 7)],
        &item::<FeatureId>(&json!("creo:model:feature#7")),
        frame,
    );
}

fn definition(frames: &[FeatureParameterFrame]) -> FeatureDefinition {
    FeatureDefinition {
        identity: DefinitionIdentity::Parsed {
            schema_id: std::num::NonZeroU32::new(917),
            owner_feature_id: Some(7),
        },
        body: Vec::new(),
        parameter_frames: frames.to_vec(),
        outlines: Vec::new(),
        variables: None,
        segments: None,
        trim_entities: None,
        trim_vertices: None,
        order_table: None,
        section_3d: None,
        dimensions: None,
        relations: None,
        saved_section: None,
        offset: 0,
    }
}

fn frame(kind: FeatureParameterFrameKind) -> FeatureParameterFrame {
    FeatureParameterFrame {
        kind,
        owner: FeatureParameterFrameOwner::SectionLocation,
        decoded_values: cadmpeg_ir::units::FiniteVector::new([
            0.0, 0.0, -1.0, 0.0, 1.0, 0.0, 1.0, 0.0, 0.0, 2.0, 0.0, 0.0,
        ]),
        body: Vec::new(),
        offset: 0,
    }
}

#[test]
fn the_stored_frame_is_the_one_section_record_frame_in_millimetres() {
    let one = definition(&[frame(FeatureParameterFrameKind::SectionRecord)]);
    let inch = cadmpeg_ir::scalar::PositiveReal::new(25.4);
    assert_eq!(record_frame(&one, None), Some(stored(2.0)));
    assert_eq!(record_frame(&one, inch), Some(stored(2.0 * 25.4)));
    for frames in [
        vec![],
        vec![frame(FeatureParameterFrameKind::LocalSystem)],
        vec![
            frame(FeatureParameterFrameKind::SectionRecord),
            frame(FeatureParameterFrameKind::SectionRecord),
        ],
    ] {
        assert_eq!(record_frame(&definition(&frames), None), None);
    }
}

#[test]
fn the_section_cap_is_the_one_plane_of_the_feature_with_entry_class_204() {
    let rows = [row(5, SurfaceKind::Plane, 7)];
    assert_eq!(section_cap(&[table(7, &[(204, 5)])], &rows, 7), Some(5));
    for tables in [
        vec![],
        vec![table(8, &[(204, 5)])],
        vec![table(7, &[(203, 5)])],
        vec![table(7, &[(204, 5), (204, 6)])],
        vec![table(7, &[(204, 5)]), table(7, &[(204, 5)])],
    ] {
        assert_eq!(section_cap(&tables, &rows, 7), None);
    }
    let tables = [table(7, &[(204, 5)])];
    for rows in [
        vec![],
        vec![row(5, SurfaceKind::Cylinder, 7)],
        vec![row(5, SurfaceKind::Plane, 8)],
    ] {
        assert_eq!(section_cap(&tables, &rows, 7), None);
    }
}

#[test]
fn the_sweep_sketch_takes_the_stored_frame_that_the_cap_confirms() {
    let mut sketches = [sketch()];
    run(&body(), &mut sketches, stored(3.0));
    let SketchPlane::Placed(placement) = &sketches[0].plane else {
        panic!("placed sketch");
    };
    assert!(placement.inputs.is_empty());
    assert_eq!(placement.resolved, Some(stored(3.0)));
    assert_eq!(sketches[0].origin, Some(SketchOrigin::Stored));
}

#[test]
fn the_frame_stays_unread_without_one_sketch_and_a_cap_in_its_plane() {
    // No solved cap face.
    let mut none = [sketch()];
    run(&Topology::default(), &mut none, stored(3.0));
    assert_eq!(none[0], sketch());

    // A copy keeps its source's frame: the cap lies in another plane.
    let mut moved = [sketch()];
    run(&body(), &mut moved, stored(-3.0));
    assert_eq!(moved[0], sketch());

    let mut two = [sketch(), sketch()];
    run(&body(), &mut two, stored(3.0));
    assert_eq!(two, [sketch(), sketch()]);
}

/// A path sketch definition whose section names plane 69.
fn path_definition(frames: &[FeatureParameterFrame]) -> FeatureDefinition {
    let mut definition = definition(frames);
    definition.section_3d = Some(FeatureSection3d {
        sketch_plane_entity_id: Some(69),
        sketch_plane_flip: None,
        reference_planes: ReferencePlanes::Named(Vec::new()),
        reference_plane_datum_geometry_id: None,
        orientation: FeatureSectionOrientation::default(),
        dimension_ids: Vec::new(),
        offset: 0,
    });
    definition
}

fn owned(
    kind: FeatureParameterFrameKind,
    owner: FeatureParameterFrameOwner,
) -> FeatureParameterFrame {
    FeatureParameterFrame {
        owner,
        ..frame(kind)
    }
}

/// Plane row 69, at this `x` with its normal along X.
fn plane_row(x: f64) -> BTreeMap<u32, PrototypeLocalFrame> {
    BTreeMap::from([(69, ([x, 0.0, 0.0], [1.0, 0.0, 0.0], [0.0, 1.0, 0.0]))])
}

#[test]
fn a_framed_frame_places_a_path_that_the_named_plane_confirms() {
    use FeatureParameterFrameKind::{FramedLocalSystem, LocalSystem, SectionRecord};
    use FeatureParameterFrameOwner::{Other, SectionLocation};
    let framed = owned(FramedLocalSystem, SectionLocation);
    let beside_another_record = path_definition(&[owned(LocalSystem, Other), framed.clone()]);
    let read = |definition: &FeatureDefinition, rows| path_frame(definition, &[], &rows, None);

    assert_eq!(
        read(&beside_another_record, plane_row(2.0)),
        Some(stored(2.0))
    );
    let datum = DatumPlaneRecord::new(
        69,
        68,
        DatumPlane::new(crate::axis::Axis::X, 2.0).expect("plane"),
        2.0,
        [[Some(0.0); 2]; 2],
        0,
    )
    .expect("datum");
    assert_eq!(
        path_frame(
            &beside_another_record,
            std::slice::from_ref(&datum),
            &BTreeMap::new(),
            None
        ),
        Some(stored(2.0))
    );
    // No plane of that identifier, or a plane elsewhere.
    assert_eq!(read(&beside_another_record, BTreeMap::new()), None);
    assert_eq!(read(&beside_another_record, plane_row(3.0)), None);
    for frames in [
        // The framed frame belongs to another record.
        vec![owned(FramedLocalSystem, Other)],
        // A second section-location frame of any kind.
        vec![framed.clone(), owned(LocalSystem, SectionLocation)],
        vec![framed.clone(), owned(SectionRecord, SectionLocation)],
        vec![framed.clone(), framed.clone()],
        vec![owned(LocalSystem, SectionLocation)],
    ] {
        assert_eq!(read(&path_definition(&frames), plane_row(2.0)), None);
    }
}

#[test]
fn a_path_plane_that_is_already_resolved_stays() {
    let mut placed = sketch();
    resolve(&mut placed, stored(3.0));
    resolve(&mut placed, stored(2.0));
    let SketchPlane::Placed(placement) = &placed.plane else {
        panic!("placed sketch");
    };
    assert_eq!(placement.resolved, Some(stored(3.0)));
}
