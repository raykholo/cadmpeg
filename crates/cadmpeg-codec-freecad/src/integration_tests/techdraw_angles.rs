// SPDX-License-Identifier: Apache-2.0
//! Angle and arc dimensions of a document that `FreeCAD` wrote.

use super::decode;
use crate::test_support::test_archive::{assert_valid_document, rewrite_entry};
use crate::test_support::{dimension, presentation, value_and_anchors};
use cadmpeg_ir::pmi::{
    AngleSelection, PmiDimensionKind, PmiTarget, PresentationForm, ViewElementRef,
};
use cadmpeg_ir::CadIr;

const FIXTURE: &[u8] =
    include_bytes!("../../../../corpus/freecad_fcstd/fixtures/techdraw-angles.FCStd");

const TOLERANCE: f64 = 1.0e-9;

fn apex(ir: &CadIr, name: &str) -> Option<[f64; 2]> {
    let (_, shown) = presentation(ir, name);
    let Some(PresentationForm::Dimension(display)) = &shown.form else {
        panic!("{name} is not shown as a dimension")
    };
    display.apex.map(cadmpeg_ir::units::FiniteVector::get)
}

fn elements(ir: &CadIr, name: &str) -> Vec<String> {
    let (semantic, _) = dimension(ir, name);
    semantic
        .targets
        .iter()
        .map(|target| match &target.entity {
            PmiTarget::ViewElement {
                element: Some(ViewElementRef::Native(native)),
                ..
            } => match &native.value {
                cadmpeg_ir::design::names::NativeNameValue::Text(text) => text.as_str().to_owned(),
                other => panic!("{other:?}"),
            },
            other => panic!("{name} measures {other:?}"),
        })
        .collect()
}

fn assert_near(actual: &[[f64; 2]], expected: &[[f64; 2]], name: &str) {
    assert_eq!(actual.len(), expected.len(), "{name}: {actual:?}");
    for (actual, expected) in actual.iter().zip(expected) {
        assert!(
            (actual[0] - expected[0]).hypot(actual[1] - expected[1]) < TOLERANCE,
            "{name}: {actual:?}, expected {expected:?}"
        );
    }
}

fn assert_value(ir: &CadIr, name: &str, expected: f64) {
    let value = value_and_anchors(ir, name)
        .0
        .unwrap_or_else(|| panic!("{name} states no value"));
    assert!(
        (value - expected).abs() < TOLERANCE,
        "{name}: {value}, expected {expected}"
    );
}

#[test]
fn two_line_and_three_point_angles_state_their_value_references_and_vertex() {
    let result = decode(FIXTURE.to_vec());
    assert_valid_document(result.ir());
    let ir = result.ir();
    // The triangle (0, 0), (40, 0), (10, 20) about the middle of its view.
    let [left, right, top] = [[-20.0, -10.0], [20.0, -10.0], [-10.0, 10.0]];
    let at_left = 20.0_f64.atan2(10.0);
    for (name, references, value, anchors, vertex) in [
        (
            "TwoLines",
            &["Edge0", "Edge1"][..],
            20.0_f64.atan2(30.0),
            [left, top],
            right,
        ),
        (
            "ThreePoints",
            &["Vertex1", "Vertex0", "Vertex2"][..],
            at_left,
            [right, top],
            left,
        ),
        (
            "Rest",
            &["Vertex1", "Vertex0", "Vertex2"][..],
            std::f64::consts::TAU - at_left,
            [right, top],
            left,
        ),
        // Two segments apart, whose lines meet between them.
        (
            "Apart135",
            &["Edge0", "Edge1"][..],
            135.0_f64.to_radians(),
            [[-15.0, -7.5], [15.0, 7.5]],
            [0.0, -7.5],
        ),
    ] {
        let (_, angle) = dimension(ir, name);
        assert_eq!(angle.dimension, PmiDimensionKind::Angular, "{name}");
        assert_eq!(
            angle.angle_selection,
            Some(if name == "Rest" {
                AngleSelection::Large
            } else {
                AngleSelection::Small
            }),
            "{name}"
        );
        assert_eq!(elements(ir, name), references, "{name}");
        assert_value(ir, name, value);
        assert_near(&value_and_anchors(ir, name).1, &anchors, name);
        assert_near(&[apex(ir, name).unwrap()], &[vertex], name);
        let (_, shown) = presentation(ir, name);
        assert!(shown.placement.is_some(), "{name}");
    }
}

#[test]
fn arc_dimensions_state_the_radius_and_anchors_on_the_arc() {
    let result = decode(FIXTURE.to_vec());
    assert_valid_document(result.ir());
    let ir = result.ir();
    let on_circle = |center: [f64; 2], degrees: f64| {
        let (sine, cosine) = degrees.to_radians().sin_cos();
        [center[0] + 10.0 * cosine, center[1] + 10.0 * sine]
    };
    // Each view is centered on the box of its sector, which the arc's own
    // extent bounds: the circle's center is (5, 7) in the model.
    let cosine = |degrees: f64| degrees.to_radians().cos();
    let under = [-(10.0 * cosine(200.0) + 10.0 * cosine(330.0)) / 2.0, 5.0];
    // A circle about -z starts toward -x, so its arc from 10 to 100 degrees
    // runs from 170 to 80 degrees about +z.
    let turned = [10.0 * (cosine(10.0) + cosine(100.0)) / 2.0, -5.0];
    for (name, center, middle, value) in [
        ("ArcRadius", under, 265.0, 10.0),
        ("TurnedRadius", turned, 125.0, 10.0),
    ] {
        assert_value(ir, name, value);
        assert_near(
            &value_and_anchors(ir, name).1,
            &[center, on_circle(center, middle)],
            name,
        );
        assert_eq!(apex(ir, name), None, "{name}");
    }
    assert_value(ir, "ArcDiameter", 20.0);
    assert_near(
        &value_and_anchors(ir, "ArcDiameter").1,
        &[on_circle(under, 85.0), on_circle(under, 265.0)],
        "ArcDiameter",
    );
}

#[test]
fn a_turned_view_states_its_dimensions_before_the_turn() {
    let result = decode(FIXTURE.to_vec());
    assert_valid_document(result.ir());
    let ir = result.ir();
    // The square of side 10 seen from the front, about the middle of its view.
    // The view is turned a quarter, and twice its size on the page.
    let [first, second, third] = [[-5.0, -5.0], [5.0, -5.0], [5.0, 5.0]];
    assert_value(ir, "QuarterSides", std::f64::consts::FRAC_PI_2);
    assert_near(
        &value_and_anchors(ir, "QuarterSides").1,
        &[first, third],
        "QuarterSides",
    );
    assert_near(
        &[apex(ir, "QuarterSides").unwrap()],
        &[second],
        "QuarterSides",
    );
    assert_value(ir, "QuarterCorner", std::f64::consts::FRAC_PI_4);
    assert_near(
        &value_and_anchors(ir, "QuarterCorner").1,
        &[second, third],
        "QuarterCorner",
    );
    assert_near(
        &[apex(ir, "QuarterCorner").unwrap()],
        &[first],
        "QuarterCorner",
    );
    assert_value(ir, "QuarterLength", 10.0);
    assert_near(
        &value_and_anchors(ir, "QuarterLength").1,
        &[second, third],
        "QuarterLength",
    );
    // The application measures an axis distance across the turned view.
    assert_eq!(value_and_anchors(ir, "QuarterWidth").0, None);
    assert!(
        says(
            &result,
            "QuarterWidth",
            "no horizontal or vertical distance"
        ),
        "{:?}",
        result.report().losses
    );
    assert_near(
        &value_and_anchors(ir, "QuarterWidth").1,
        &[first, second],
        "QuarterWidth",
    );
    // The sector turned 30 degrees states what it states unturned.
    for (turned, level) in [
        ("TiltedRadius", "ArcRadius"),
        ("TiltedDiameter", "ArcDiameter"),
    ] {
        let (value, anchors) = value_and_anchors(ir, level);
        assert_value(ir, turned, value.unwrap());
        assert_near(&value_and_anchors(ir, turned).1, &anchors, turned);
    }
}

fn says(result: &cadmpeg_ir::codec::DecodeResult, name: &str, words: &str) -> bool {
    result
        .report()
        .losses
        .iter()
        .any(|loss| loss.message.contains(&format!("#{name}:")) && loss.message.contains(words))
}

#[test]
fn a_turned_view_of_a_release_before_1_0_states_no_anchors() {
    let bytes = rewrite_entry(FIXTURE, "Document.xml", |bytes| {
        let source = std::str::from_utf8(bytes).unwrap();
        let attribute = "ProgramVersion=\"";
        let start = source.find(attribute).unwrap() + attribute.len();
        let end = start + source[start..].find('"').unwrap();
        format!("{}0.21R33693{}", &source[..start], &source[end..]).into_bytes()
    });
    let result = decode(bytes);
    assert_valid_document(result.ir());
    let ir = result.ir();
    for name in [
        "QuarterSides",
        "QuarterCorner",
        "QuarterLength",
        "TiltedRadius",
    ] {
        assert!(value_and_anchors(ir, name).0.is_some(), "{name}");
        assert_eq!(
            value_and_anchors(ir, name).1,
            Vec::<[f64; 2]>::new(),
            "{name}"
        );
        assert_eq!(apex(ir, name), None, "{name}");
        assert!(says(&result, name, "no anchors are stated"), "{name}");
    }
    // A view that is not turned states them as before.
    assert_eq!(value_and_anchors(ir, "TwoLines").1.len(), 2);
    assert!(apex(ir, "TwoLines").is_some());
}

#[test]
fn a_segment_from_the_middle_of_another_states_no_angle_and_says_why() {
    let result = decode(FIXTURE.to_vec());
    assert_valid_document(result.ir());
    assert_eq!(
        value_and_anchors(result.ir(), "TeeAngle"),
        (None, Vec::new())
    );
    assert_eq!(apex(result.ir(), "TeeAngle"), None);
    assert!(
        result.report().losses.iter().any(|loss| {
            loss.message.contains("#TeeAngle:") && loss.message.contains("equally far")
        }),
        "{:?}",
        result.report().losses
    );
}

#[test]
fn saved_geometry_that_leaves_the_model_states_nothing_and_reports_it() {
    for (entry, name, from, to) in [
        // A point that no edge of the view ends at.
        (
            "ThreePoints.SavedGeometry.0.brp",
            "ThreePoints",
            "20.000000000000000 9.999999999999998",
            "19.000000000000000 9.999999999999998",
        ),
        // A line that is no edge of the view.
        (
            "TwoLines.SavedGeometry.0.brp",
            "TwoLines",
            "40.000000000000000",
            "39.000000000000000",
        ),
        // An arc that runs past the model's arc.
        (
            "ArcRadius.SavedGeometry.0.brp",
            "ArcRadius",
            "5.759586531581287",
            "5.859586531581287",
        ),
    ] {
        let bytes = rewrite_entry(FIXTURE, entry, |bytes| {
            let source = std::str::from_utf8(bytes).unwrap();
            assert!(source.contains(from), "{entry}: {source}");
            source.replace(from, to).into_bytes()
        });
        let result = decode(bytes);
        assert_valid_document(result.ir());
        assert_eq!(
            value_and_anchors(result.ir(), name),
            (None, Vec::new()),
            "{name}"
        );
        assert_eq!(apex(result.ir(), name), None, "{name}");
        assert!(
            result.report().losses.iter().any(|loss| {
                loss.message.contains(&format!("#{name}"))
                    && loss.message.contains("states no value and no anchors")
            }),
            "{name}: {:?}",
            result.report().losses
        );
    }
}
