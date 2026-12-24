// SPDX-License-Identifier: Apache-2.0

use super::*;
use crate::design::sketches::SpatialSketchGeometry;
use std::f64::consts::{FRAC_PI_2, TAU};

/// A placement whose sketch axes are the model y and z axes and whose origin
/// is (10, 20, 30) mm.
fn placement() -> DesignSketchPlacement {
    DesignSketchPlacement {
        frame: crate::records::sketch_placement::DesignSketchFrame::new(
            100,
            crate::records::sketch_placement::DesignSketchFrameForm::ScopeExplicit(
                crate::records::sketch_placement::SketchPlacementMatrix::try_from([
                    [0.0, 0.0, 1.0, 1.0],
                    [1.0, 0.0, 0.0, 2.0],
                    [0.0, 1.0, 0.0, 3.0],
                    [0.0, 0.0, 0.0, 1.0],
                ])
                .unwrap(),
            ),
        )
        .unwrap(),
        id: "f3d:Design/BulkStream.dat:placement#100".into(),
        scope_record_index: None,
        entity_id: crate::records::identity::DesignEntityId::try_from("Sketch_42".to_owned())
            .unwrap(),
        visibility: None,
        display_name: None,
        class_tag: crate::records::references::DesignClassTag::try_from("300".to_owned()).unwrap(),
        record_index: 100,
        paired_class_tag: crate::records::references::DesignClassTag::try_from("259".to_owned())
            .unwrap(),
    }
}

fn curve(record_index: u32, geometry: SketchCurveGeometry) -> SketchCurveIdentity {
    SketchCurveIdentity {
        id: format!("f3d:Design/BulkStream.dat:curve#{record_index}"),
        record_index,
        owner_reference: Some(42),
        geometry_group: None,
        class_tag: crate::records::references::DesignClassTag::try_from("301".to_owned()).unwrap(),
        byte_offset: u64::from(record_index),
        geometry_offset: 133,
        entity_genesis: None,
        primary_id: std::num::NonZeroU64::new(u64::from(record_index)).unwrap(),
        secondary_id: 0,
        geometry: Some(geometry),
        planar_z_noise: None,
        tail_marker: None,
        construction: Some(false),
        fixed: None,
    }
}

/// An ellipse about (1, 2, 3) mm with radii 4 and 2 mm along the sketch x and
/// y axes.
fn ellipse(range: [f64; 2]) -> SketchCurveGeometry {
    SketchCurveGeometry::ellipse(
        Point3::new(1.0, 2.0, 3.0),
        [Vector3::new(1.0, 0.0, 0.0), Vector3::new(0.0, 1.0, 0.0)],
        [4.0, 2.0],
        range,
    )
    .unwrap()
}

fn project(curves: &[SketchCurveIdentity]) -> SpatialSketchDesign {
    crate::test_support::with_decode_context(|ctx| {
        project_spatial_sketch_design(
            ctx,
            (&[placement()], &std::collections::BTreeSet::new()),
            &[],
            curves,
            &[],
            &[],
            SpatialProfileSearch {
                linear_tolerance: 1.0e-6,
                work: SPATIAL_PROFILE_SEARCH_WORK,
            },
        )
    })
    .unwrap()
}

#[test]
fn a_full_ellipse_projects_in_model_space_and_is_a_profile() {
    let design = project(&[curve(101, ellipse([0.0, TAU]))]);
    assert!(design.losses.is_empty(), "{:?}", design.losses);
    let [entity] = design.entities.as_slice() else {
        panic!("one ellipse: {:?}", design.entities);
    };
    let SpatialSketchGeometry::Ellipse { curve, range } = &entity.geometry else {
        panic!("an ellipse: {:?}", entity.geometry);
    };
    assert_eq!(curve.center().get(), Point3::new(13.0, 21.0, 32.0));
    assert_eq!(
        *curve.frame().reference().as_raw(),
        Vector3::new(0.0, 1.0, 0.0)
    );
    assert_eq!(*curve.frame().axis().as_raw(), Vector3::new(1.0, 0.0, 0.0));
    assert_eq!(curve.major_radius().get(), 4.0);
    assert_eq!(curve.minor_radius().get(), 2.0);
    assert!(range.is_none());
    let [profile] = design.sketches[0].profiles.as_slice() else {
        panic!("one profile: {:?}", design.sketches);
    };
    assert_eq!(&profile.boundary[0].entity, entity.id());
}

#[test]
fn an_elliptical_arc_keeps_its_parameter_range() {
    let design = project(&[curve(101, ellipse([0.25, FRAC_PI_2]))]);
    let SpatialSketchGeometry::Ellipse {
        range: Some(range), ..
    } = &design.entities[0].geometry
    else {
        panic!("an elliptical arc: {:?}", design.entities);
    };
    assert_eq!(range.endpoints(), [0.25, FRAC_PI_2]);
    assert!(design.sketches[0].profiles.is_empty());
}

/// The arc from `pi/2` down to 0 is the arc from `-pi/2` to 0 of the ellipse
/// with the opposite minor direction.
#[test]
fn an_elliptical_arc_that_runs_down_takes_the_opposite_normal() {
    let design = project(&[curve(101, ellipse([FRAC_PI_2, 0.0]))]);
    let SpatialSketchGeometry::Ellipse {
        curve,
        range: Some(range),
    } = &design.entities[0].geometry
    else {
        panic!("an elliptical arc: {:?}", design.entities);
    };
    assert_eq!(range.endpoints(), [-FRAC_PI_2, 0.0]);
    assert_eq!(*curve.frame().axis().as_raw(), Vector3::new(-1.0, 0.0, 0.0));
}

/// A line of no length is no curve: the sketch omits it, and the loss names the
/// record and its sketch.
#[test]
fn a_spatial_line_of_no_length_is_omitted_with_a_loss() {
    let at = Point3::new(1.0, 2.0, 3.0);
    let line = SketchCurveGeometry::line(
        at,
        Point3::new(1.0, 2.0, 3.0 + 1.0e-13),
        Vector3::new(0.0, 0.0, 1.0),
        Vector3::new(1.0, 0.0, 0.0),
    )
    .unwrap();
    let design = project(&[curve(101, ellipse([0.0, TAU])), curve(102, line)]);
    assert_eq!(design.entities.len(), 1);
    let [loss] = design.losses.as_slice() else {
        panic!("one loss: {:?}", design.losses);
    };
    assert_eq!(
        loss.code,
        crate::loss::F3dLossCode::SketchSpatialCurveDegenerate.kind()
    );
    assert!(loss
        .message
        .contains("record 102 of spatial sketch Sketch_42"));
}
