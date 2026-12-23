// SPDX-License-Identifier: Apache-2.0

use cadmpeg_core::serde_erase::json;
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::ops::shared::RadialDimension;
use cadmpeg_ir::design::ops::swept::{Primitive, PrimitiveShape};
use cadmpeg_ir::design::options::{Boolean, BooleanOp, Targets};
use cadmpeg_ir::design::selection::{Anchor, Picks};
use cadmpeg_ir::math::{Point3, Vector3};
use cadmpeg_ir::scalar::PositiveLength;

use crate::design_v11::body::tests::{names, reference, scope, Document, Stated};
use crate::records::feature::extrude::DesignExtrudeOperation;
use crate::records::feature::primitives::{
    DesignBoxPrimitive, DesignCylinderConstruction, DesignCylinderPrimitive, DesignSpherePrimitive,
    DesignTorusPrimitive,
};
use crate::records::feature::scope::{DesignFeatureKind, DesignScopePayloadMut};
use crate::records::identity::Located;
use crate::records::sketch_placement::SketchPlacementMatrix;

/// A frame with its z axis along -y and its origin at (10, 20, 30) mm.
fn matrix() -> SketchPlacementMatrix {
    [
        [1.0, 0.0, 0.0, 1.0],
        [0.0, 0.0, -1.0, 2.0],
        [0.0, 1.0, 0.0, 3.0],
        [0.0, 0.0, 0.0, 1.0],
    ]
    .try_into()
    .unwrap()
}

fn stated(kind: DesignFeatureKind, set: impl FnOnce(DesignScopePayloadMut<'_>)) -> Stated {
    let mut scope = scope(kind);
    set(scope.payload_mut());
    Document::new([scope]).stated()
}

fn primitive(stated: &Stated) -> &Primitive {
    let FeatureOperation::Primitive(primitive) = &stated.operation else {
        panic!("expected a primitive")
    };
    primitive
}

fn length(value: f64) -> Option<Dimension<PositiveLength>> {
    PositiveLength::new(value).map(Dimension::Literal)
}

fn diameter(value: f64) -> Option<RadialDimension<PositiveLength>> {
    length(value).map(RadialDimension::Diameter)
}

fn origin(stated: &Stated) -> Option<Point3> {
    let placement = primitive(stated).placement.as_ref().unwrap();
    placement.resolved.as_ref().map(|frame| frame.origin.get())
}

fn cylinder(
    height: f64,
    construction: Option<DesignCylinderConstruction>,
    transform: Option<SketchPlacementMatrix>,
) -> Stated {
    stated(DesignFeatureKind::CylinderPrimitive, |payload| {
        if let DesignScopePayloadMut::CylinderPrimitive(slot) = payload {
            *slot = Some(DesignCylinderPrimitive {
                height: cadmpeg_ir::scalar::NonZeroReal::new(height).unwrap(),
                height_record_index: 41,
                height_offset: 0,
                diameter: cadmpeg_ir::scalar::PositiveReal::new(1.0).unwrap(),
                diameter_record_index: 42,
                diameter_offset: 0,
                construction,
                support_selection: None,
                transform: transform.map(|value| Located { value, offset: 72 }),
                operation: DesignExtrudeOperation::Cut,
                operation_offset: 22,
            });
        }
    })
}

#[test]
fn a_cylinder_states_its_sizes_and_its_stored_frame() {
    let stated = cylinder(2.0, None, Some(matrix()));
    assert!(stated.complete());
    assert_eq!(
        primitive(&stated).shape,
        PrimitiveShape::Cylinder {
            radius: diameter(10.0),
            height: length(20.0),
            angle: None,
        }
    );
    assert_eq!(origin(&stated), Some(Point3::new(10.0, 20.0, 30.0)));
    assert_eq!(
        primitive(&stated).output.boolean,
        Some(Boolean::Apply {
            op: BooleanOp::Cut,
            targets: Some(Targets::unread(Anchor::Input)),
        })
    );
}

#[test]
fn a_negative_height_turns_the_axis_of_the_frame() {
    let stated = cylinder(-2.0, None, Some(matrix()));
    assert!(stated.complete());
    let primitive = primitive(&stated);
    assert!(matches!(
        &primitive.shape,
        PrimitiveShape::Cylinder { height, .. } if *height == length(20.0)
    ));
    let placement = primitive.placement.as_ref().unwrap();
    let axis = placement.resolved.as_ref().unwrap().z_axis;
    assert_eq!(Vector3::from(axis), Vector3::new(0.0, 1.0, 0.0));
}

#[test]
fn a_cylinder_without_a_frame_names_its_placement_record_or_loses_it() {
    let construction = DesignCylinderConstruction {
        placement_record_index: 44,
        reference: Located {
            value: 45,
            offset: 0,
        },
        local_frame: None,
    };
    let stated = cylinder(2.0, Some(construction), None);
    assert!(stated.complete());
    let placement = primitive(&stated).placement.as_ref().unwrap();
    assert_eq!(placement.resolved, None);
    assert_eq!(names(reference(&placement.inputs[0])), [44]);

    let stated = cylinder(2.0, None, None);
    assert!(stated.lost("the placement"));
    let placement = primitive(&stated).placement.as_ref().unwrap();
    assert_eq!(reference(&placement.inputs[0]).picks, Picks::Unread);
}

#[test]
fn a_cylinder_at_the_origin_without_a_placement_record_has_no_placement() {
    let identity = [
        [1.0, 0.0, 0.0, 0.0],
        [0.0, 1.0, 0.0, 0.0],
        [0.0, 0.0, 1.0, 0.0],
        [0.0, 0.0, 0.0, 1.0],
    ]
    .try_into()
    .unwrap();
    let stated = cylinder(2.0, None, Some(identity));
    assert!(stated.complete());
    assert_eq!(primitive(&stated).placement, None);
}

#[test]
fn a_box_states_its_sizes_along_the_axes_of_its_frame() {
    let stored: DesignBoxPrimitive = json::from_value(cadmpeg_core::json!({
        "length":2.0,"length_record_index":61,"length_offset":0,
        "width":3.0,"width_record_index":62,"width_offset":0,
        "height":4.0,"height_record_index":63,"height_offset":0,
        "offset_x":-1.0,"offset_x_record_index":64,"offset_x_offset":0,
        "offset_y":2.0,"offset_y_record_index":65,"offset_y_offset":0,
        "operation":"new_body","operation_offset":0
    }))
    .unwrap();
    let stated = stated(DesignFeatureKind::BoxPrimitive, |payload| {
        if let DesignScopePayloadMut::BoxPrimitive(slot) = payload {
            *slot = Some(stored);
        }
    });
    assert!(stated.complete());
    assert_eq!(
        primitive(&stated).shape,
        PrimitiveShape::Box {
            size: [length(20.0), length(30.0), length(40.0)],
        }
    );
    assert_eq!(origin(&stated), Some(Point3::new(-10.0, 20.0, 0.0)));
    assert_eq!(primitive(&stated).output.boolean, Some(Boolean::NewBody));
}

#[test]
fn a_sphere_and_a_torus_state_their_diameters() {
    let positive = |value| cadmpeg_ir::scalar::PositiveReal::new(value).unwrap();
    let sphere = stated(DesignFeatureKind::SpherePrimitive, |payload| {
        if let DesignScopePayloadMut::SpherePrimitive(slot) = payload {
            *slot = Some(DesignSpherePrimitive {
                diameter: positive(1.0),
                diameter_record_index: 41,
                diameter_offset: 0,
                transform: matrix(),
                transform_offset: Some(72),
                support_transform: None,
                prefix_framing_assumed: false,
                diameter_owner_assumed: false,
                diameter_source_assumed: false,
                local_frame_assumption: None,
                placement_record_index: Some(43),
                operation: DesignExtrudeOperation::NewBody,
                operation_offset: 22,
            });
        }
    });
    assert!(sphere.complete());
    assert_eq!(
        primitive(&sphere).shape,
        PrimitiveShape::Sphere {
            radius: diameter(10.0),
            latitudes: None,
            longitude: None,
        }
    );
    assert_eq!(origin(&sphere), Some(Point3::new(10.0, 20.0, 30.0)));
    let placement = primitive(&sphere).placement.as_ref().unwrap();
    assert_eq!(names(reference(&placement.inputs[0])), [43]);

    let torus = stated(DesignFeatureKind::TorusPrimitive, |payload| {
        if let DesignScopePayloadMut::TorusPrimitive(slot) = payload {
            *slot = Some(DesignTorusPrimitive {
                major_diameter: positive(4.0),
                major_diameter_record_index: 41,
                major_diameter_offset: 0,
                minor_diameter: positive(1.0),
                minor_diameter_record_index: 42,
                minor_diameter_offset: 0,
                transform: matrix(),
                transform_offset: 72,
                operation: DesignExtrudeOperation::NewBody,
                operation_offset: 22,
            });
        }
    });
    assert!(torus.complete());
    assert_eq!(
        primitive(&torus).shape,
        PrimitiveShape::Torus {
            radii: [diameter(40.0), diameter(10.0)],
            latitudes: None,
            longitude: None,
        }
    );
    assert_eq!(origin(&torus), Some(Point3::new(10.0, 20.0, 30.0)));
}

#[test]
fn a_box_reads_its_placement_before_its_owners_whatever_the_target_group_position() {
    let mut stored: DesignBoxPrimitive = json::from_value(cadmpeg_core::json!({
        "length":2.0,"length_record_index":61,"length_offset":0,
        "width":3.0,"width_record_index":62,"width_offset":0,
        "height":4.0,"height_record_index":63,"height_offset":0,
        "offset_x":0.0,"offset_x_record_index":64,"offset_x_offset":0,
        "offset_y":0.0,"offset_y_record_index":65,"offset_y_offset":0,
        "operation":"join","operation_offset":0
    }))
    .unwrap();
    stored.transform = Some(matrix());
    // The owner members need not follow the box fields: the length owner
    // is the third of them here.
    let box_members = [10, 11, 62, 64, 61, 63, 65, 66];
    let mut leading = vec![70, 71];
    leading.extend(box_members);
    let mut trailing = box_members.to_vec();
    trailing.extend([70, 71]);
    for members in [leading, trailing] {
        let mut box_scope = scope(DesignFeatureKind::BoxPrimitive);
        if let DesignScopePayloadMut::BoxPrimitive(slot) = box_scope.payload_mut() {
            *slot = Some(stored.clone());
        }
        box_scope
            .try_edit(|draft| {
                draft.reference_members =
                    crate::records::identity::ReferenceRun::unlocated(members.clone());
                draft.layout_fixture_references();
                draft.paired_byte_offset = draft.paired_byte_offset.max(draft.kind_offset + 96);
                draft.frame_length = draft.paired_byte_offset - draft.byte_offset;
                draft.layout_fixture_tail();
            })
            .unwrap();
        let stated = Document::new([box_scope]).stated();
        let placement = primitive(&stated).placement.as_ref().unwrap();
        assert_eq!(names(reference(&placement.inputs[0])), [11], "{members:?}");
    }
}

#[test]
fn a_box_of_negative_height_runs_against_the_z_axis_of_its_frame() {
    let stored: DesignBoxPrimitive = json::from_value(cadmpeg_core::json!({
        "length":2.0,"length_record_index":61,"length_offset":0,
        "width":3.0,"width_record_index":62,"width_offset":0,
        "height":-4.0,"height_record_index":63,"height_offset":0,
        "offset_x":0.0,"offset_x_record_index":64,"offset_x_offset":0,
        "offset_y":0.0,"offset_y_record_index":65,"offset_y_offset":0,
        "operation":"new_body","operation_offset":0
    }))
    .unwrap();
    let stated = stated(DesignFeatureKind::BoxPrimitive, |payload| {
        if let DesignScopePayloadMut::BoxPrimitive(slot) = payload {
            *slot = Some(stored);
        }
    });
    assert!(stated.complete());
    assert_eq!(
        primitive(&stated).shape,
        PrimitiveShape::Box {
            size: [length(20.0), length(30.0), length(40.0)],
        }
    );
    assert_eq!(origin(&stated), Some(Point3::new(0.0, 0.0, -40.0)));
}

mod support {
    use super::*;
    use crate::design_v11::body::tests::{datum, picks, work_plane};
    use crate::records::feature::scope::{DesignParameterScope, DesignWorkPlaneInputSelection};
    use crate::records::placement_construction::DesignPlacementConstruction;
    use crate::test_support::origin_types::{component_row, origin_design_types};
    use cadmpeg_ir::design::container::{Container, OrderedKind, Rollback};
    use cadmpeg_ir::design::ids::ContainerId;
    use cadmpeg_ir::design::refs::Member;
    use cadmpeg_ir::design::selection::{PickTarget, PrincipalEntity};

    const META_STREAM: &str = "f3d:Design/MetaStream.dat";
    const SELECTION: u32 = 100;
    const PLACEMENT: u32 = 104;
    /// The first of the six origin entities: three axes, then XY, XZ and YZ.
    const ORIGIN: u64 = 40;
    const NATIVE: PickTarget = PickTarget::Native { within: None };

    /// The frame of the XZ plane with its origin at (10, `y`, 30) mm.
    fn on_xz(y: f64) -> SketchPlacementMatrix {
        [
            [0.0, 1.0, 0.0, 1.0],
            [0.0, 0.0, 1.0, y / 10.0],
            [1.0, 0.0, 0.0, 3.0],
            [0.0, 0.0, 0.0, 1.0],
        ]
        .try_into()
        .unwrap()
    }

    fn placement(frame: SketchPlacementMatrix) -> DesignPlacementConstruction {
        let mut placement = crate::test_support::work_plane::placements().remove(0);
        placement.record_index = u64::from(PLACEMENT);
        placement.fields.matrix.as_mut().unwrap().value = frame;
        placement
    }

    /// A cylinder on a placement that is built on the entity `identity`, in a
    /// stream with one component.
    fn document(
        identity: u64,
        frame: SketchPlacementMatrix,
        planes: impl IntoIterator<Item = DesignParameterScope>,
    ) -> Document {
        let mut cylinder = scope(DesignFeatureKind::CylinderPrimitive);
        if let DesignScopePayloadMut::CylinderPrimitive(slot) = cylinder.payload_mut() {
            *slot = Some(DesignCylinderPrimitive {
                height: cadmpeg_ir::scalar::NonZeroReal::new(2.0).unwrap(),
                height_record_index: 41,
                height_offset: 0,
                diameter: cadmpeg_ir::scalar::PositiveReal::new(1.0).unwrap(),
                diameter_record_index: 42,
                diameter_offset: 0,
                construction: Some(DesignCylinderConstruction {
                    placement_record_index: PLACEMENT,
                    reference: Located {
                        value: 45,
                        offset: 0,
                    },
                    local_frame: None,
                }),
                support_selection: Some(DesignWorkPlaneInputSelection {
                    record_index: SELECTION,
                    primary_identity: identity,
                    primary_identity_offset: 0,
                }),
                transform: Some(Located {
                    value: frame,
                    offset: 72,
                }),
                operation: DesignExtrudeOperation::NewBody,
                operation_offset: 22,
            });
        }
        let mut scopes = vec![cylinder];
        scopes.extend(planes);
        let mut document = Document::new(scopes);
        document
            .records
            .design_placement_constructions
            .push(placement(frame));
        document.records.design_types = origin_design_types(META_STREAM, ORIGIN);
        document
            .records
            .design_types
            .push(component_row(META_STREAM, [1]));
        document
    }

    /// The target of the one placement pick, and the record that it names.
    fn support(document: &Document) -> (PickTarget, i64) {
        let stated = document.stated();
        let placement = primitive(&stated).placement.as_ref().unwrap();
        assert!(placement.resolved.is_some());
        let selection = reference(&placement.inputs[0]);
        let [pick] = picks(selection) else {
            panic!("expected one pick")
        };
        (pick.target.clone(), names(selection)[0])
    }

    #[test]
    fn a_cylinder_names_the_origin_plane_that_its_placement_lies_in() {
        assert_eq!(
            support(&document(ORIGIN + 4, on_xz(0.0), [])),
            (
                PickTarget::Principal {
                    entity: PrincipalEntity::XzPlane,
                    container: None,
                },
                i64::from(SELECTION)
            )
        );
        // An origin axis, an unregistered entity, a plane with another
        // normal, and a frame off the plane.
        for (identity, y) in [
            (ORIGIN + 1, 0.0),
            (999, 0.0),
            (ORIGIN + 3, 0.0),
            (ORIGIN + 4, 5.0),
        ] {
            assert_eq!(
                support(&document(identity, on_xz(y), [])),
                (NATIVE, i64::from(SELECTION)),
                "identity={identity} y={y}"
            );
        }
    }

    #[test]
    fn a_support_with_two_equal_placement_records_stays_native() {
        let mut document = document(ORIGIN + 4, on_xz(0.0), []);
        document
            .records
            .design_placement_constructions
            .push(placement(on_xz(0.0)));
        assert_eq!(support(&document), (NATIVE, i64::from(SELECTION)));
    }

    #[test]
    fn a_support_counts_in_the_state_before_the_cylinder() {
        const PLANE: u32 = 60;
        let plane = work_plane(PLANE);
        let feature = crate::record_ids::neutral_feature_id(&plane);
        let level: SketchPlacementMatrix = [
            [1.0, 0.0, 0.0, 0.0],
            [0.0, 1.0, 0.0, 0.0],
            [0.0, 0.0, 1.0, 0.0],
            [0.0, 0.0, 0.0, 1.0],
        ]
        .try_into()
        .unwrap();
        // The identity of a work plane is the record before its scope.
        let mut document = document(u64::from(PLANE - 1), level, [plane.clone()]);
        let cylinder =
            crate::record_ids::neutral_feature_id(&scope(DesignFeatureKind::CylinderPrimitive));
        for (members, expected) in [
            ([&feature, &cylinder], (datum(&plane), i64::from(PLANE))),
            ([&cylinder, &feature], (NATIVE, i64::from(SELECTION))),
        ] {
            document.ir.design.containers = vec![Container::Ordered {
                id: ContainerId::mint("f3d:design:timeline#root").unwrap(),
                kind: OrderedKind::Timeline,
                members: members.map(|id| Member::Feature(id.clone())).to_vec(),
                folders: Vec::new(),
                rollback: Some(Rollback::End),
                name: None,
                placement: None,
            }];
            assert_eq!(support(&document), expected);
        }
    }
}
