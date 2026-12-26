// SPDX-License-Identifier: Apache-2.0

use super::super::reference_axes;
use crate::records::{Feature, FeatureInputLane, FeatureInputName, FeatureSource, ObjectId};
use crate::resolved_features::datums::{Axis, AxisDefinition, PlaneFrame};
use crate::test_support::history::{bare_lane, history};
use crate::test_support::name_record;
use crate::test_support::records::{history_feature, input_class};
use cadmpeg_ir::math::{Point3, Vector3};
use std::collections::HashMap;

const FIRST: [f64; 3] = [0.04, -0.02, -0.015];
const SECOND: [f64; 3] = [0.04, 0.03, -0.015];
const DIRECTION: [f64; 3] = [0.0, 1.0, 0.0];

struct Part {
    lane: FeatureInputLane,
    frame: usize,
}

impl Part {
    fn new(class: &str) -> Self {
        let mut part = Self {
            lane: bare_lane("lane"),
            frame: 0,
        };
        part.lane.native_payload = name_record("Axis1").into();
        part.lane.names.push(FeatureInputName {
            id: "axis-name".into(),
            parent: "lane".into(),
            ordinal: 0,
            offset: 0,
            object_id: ObjectId::from_value(50),
            value: "Axis1".into(),
        });
        part.declare(class);
        part.frame = part.lane.native_payload.len();
        part.values(&FIRST);
        part.values(&SECOND);
        part.values(&[-0.02, 0.03]);
        part.values(&DIRECTION);
        part.values(&[0.0; 3]);
        part
    }

    fn declare(&mut self, class: &str) {
        let at = self.lane.native_payload.len();
        self.lane.classes.push(input_class(
            &format!("class-{at}"),
            "lane",
            u64::try_from(at).unwrap(),
            class,
        ));
        self.lane.native_payload.extend([0xff, 0xff, 1, 0]);
        self.lane
            .native_payload
            .extend(u16::try_from(class.len()).unwrap().to_le_bytes());
        self.lane.native_payload.extend(class.bytes());
    }

    fn values(&mut self, values: &[f64]) {
        for value in values {
            self.lane.native_payload.extend(value.to_le_bytes());
        }
    }

    fn reference(&mut self, class: &str) {
        self.declare(class);
        self.lane.native_payload.extend(7_u64.to_le_bytes());
        self.lane
            .native_payload
            .extend([0xc7, 0xcf, 0xff, 0xff, 0xc7, 0xcf, 0xff, 0xff]);
        self.lane.native_payload.extend([0; 4]);
        self.lane.native_payload.extend(19000_u32.to_le_bytes());
        self.lane.native_payload.extend([0; 8]);
    }

    fn point(&mut self, point: [f64; 3]) {
        self.reference("moPointRef_w");
        self.values(&point);
    }

    fn plane(&mut self, class: &str, origin: [f64; 3], normal: [f64; 3]) {
        self.reference(class);
        self.values(&[-0.1, -0.1, 0.1, 0.1]);
        self.values(&origin);
        self.values(&normal);
        self.lane.native_payload.push(0);
        self.values(&[1.0, 0.0, 0.0, 1.0]);
        self.lane.native_payload.extend([0; 25]);
    }

    fn source(&mut self, source: u32) {
        let mut record = [0; 38];
        record[..4].copy_from_slice(&source.to_le_bytes());
        record[14] = 1;
        record[22] = 7;
        self.lane.native_payload.extend(record);
        self.lane
            .native_payload
            .extend([0xc7, 0xcf, 0xff, 0xff, 0xc7, 0xcf, 0xff, 0xff]);
    }

    fn read(self) -> Axis {
        self.read_with(HashMap::new())
    }

    fn read_with(mut self, planes: HashMap<(usize, u32), PlaneFrame>) -> Axis {
        self.declare("moProfileFeature_c");
        let histories = [history(vec![
            Feature {
                source_id: FeatureSource::from_value(2),
                ..history_feature("plane-a", "PlaneA", "RefPlane", Some("moRefPlane_c"))
            },
            Feature {
                source_id: FeatureSource::from_value(3),
                ..history_feature("plane-b", "PlaneB", "RefPlane", Some("moRefPlane_c"))
            },
            Feature {
                source_id: FeatureSource::from_value(50),
                ..history_feature("axis", "Axis1", "RefAxis", Some("moRefAxis_c"))
            },
        ])];
        reference_axes(&histories, &[self.lane], &planes)
            .remove("axis")
            .unwrap_or_default()
    }
}

fn assert_line(axis: &Axis) {
    let (point, direction) = axis.line.expect("the references determine a line");
    assert!((point.x - 40.0).abs() <= 1e-8);
    assert!((point.z + 15.0).abs() <= 1e-8);
    assert!(direction.dot(Vector3::new(0.0, 1.0, 0.0)).abs() >= 1.0 - 1e-9);
}

#[test]
fn plane_point_axis_reads_an_opposed_stored_direction() {
    for class in ["moPlaneRef_w", "moSingleFaceRef_w"] {
        let mut part = Part::new("moPlanePtAxisData_c");
        let at = part.frame;
        for (index, value) in SECOND.into_iter().chain(FIRST).enumerate() {
            part.lane.native_payload[at + index * 8..at + index * 8 + 8]
                .copy_from_slice(&value.to_le_bytes());
        }
        part.plane(class, [0.0, 0.005, 0.0], DIRECTION);
        part.point([0.04, 0.012, -0.015]);
        let axis = part.read();
        assert_eq!(axis.definition, Some(AxisDefinition::PlanePoint));
        assert_line(&axis);
    }
}

#[test]
fn two_point_axis_reads_its_two_positions_and_refuses_coincident_points() {
    for second in [SECOND, FIRST] {
        let mut part = Part::new("moTwoPtsAxisData_c");
        if second != FIRST {
            part.lane.native_payload[part.frame..part.frame + 88].fill(0);
        }
        part.point(FIRST);
        part.point(second);
        let axis = part.read();
        assert_eq!(axis.definition, Some(AxisDefinition::TwoPoints));
        if second == FIRST {
            assert_eq!(axis.line, None);
            assert!(axis.unresolved);
        } else {
            assert_line(&axis);
        }
    }
}

#[test]
fn two_plane_axis_reads_the_intersection_and_refuses_parallel_planes() {
    for normal in [[0.0, 0.0, 1.0], [1.0, 0.0, 0.0]] {
        let mut part = Part::new("moPlaneInterAxisData_c");
        if normal[2] == 1.0 {
            part.lane.native_payload[part.frame..part.frame + 88].fill(0);
        }
        part.plane("moPlaneRef_w", FIRST, [1.0, 0.0, 0.0]);
        part.plane("moPlaneRef_w", FIRST, normal);
        let axis = part.read();
        assert_eq!(axis.definition, Some(AxisDefinition::PlaneIntersection));
        if normal[0] == 1.0 {
            assert_eq!(axis.line, None);
            assert!(axis.unresolved);
        } else {
            assert_line(&axis);
        }
    }
}

#[test]
fn line_axis_reads_the_backed_up_line() {
    let mut part = Part::new("moLineAxisData_c");
    part.lane.native_payload[part.frame..part.frame + 88].fill(0);
    part.reference("moLineRef_w");
    part.values(&[-0.02, 0.03]);
    part.values(&FIRST);
    part.values(&DIRECTION);
    part.lane.native_payload.push(0);
    let axis = part.read();
    assert_eq!(axis.definition, Some(AxisDefinition::Line));
    assert_line(&axis);
}

#[test]
fn round_face_axis_keeps_its_stored_line() {
    let axis = Part::new("moSurfaceAxisData_c").read();
    assert_eq!(axis.definition, Some(AxisDefinition::Surface));
    assert_line(&axis);
}

#[test]
fn stored_and_constructed_axes_must_agree_in_position_and_direction() {
    for (point, normal) in [
        ([0.041, 0.012, -0.015], DIRECTION),
        (FIRST, [0.0, 0.6, 0.8]),
    ] {
        let mut part = Part::new("moPlanePtAxisData_c");
        part.plane("moPlaneRef_w", FIRST, normal);
        part.point(point);
        let axis = part.read();
        assert_eq!(axis.line, None);
        assert!(axis.unresolved);
    }
}

#[test]
fn missing_or_ambiguous_plane_point_references_state_no_line() {
    let missing = Part::new("moPlanePtAxisData_c").read();
    assert_eq!(missing.line, None);
    assert!(missing.unresolved);
    let mut ambiguous = Part::new("moPlanePtAxisData_c");
    ambiguous.plane("moPlaneRef_w", FIRST, DIRECTION);
    ambiguous.point(FIRST);
    ambiguous.point(SECOND);
    assert_eq!(ambiguous.read().line, None);
}

#[test]
fn another_axis_class_still_refuses_an_opposed_direction() {
    for class in [
        "moLineAxisData_c",
        "moPlaneInterAxisData_c",
        "moSurfaceAxisData_c",
        "moTwoPtsAxisData_c",
    ] {
        let mut part = Part::new(class);
        part.lane.native_payload[part.frame + 72..part.frame + 80]
            .copy_from_slice(&(-1.0_f64).to_le_bytes());
        assert_eq!(part.read().line, None);
    }
}

#[test]
fn a_construction_can_supply_a_missing_axis_frame() {
    let mut part = Part::new("moPlanePtAxisData_c");
    part.lane.native_payload[part.frame..part.frame + 88].fill(0);
    part.plane("moPlaneRef_w", FIRST, DIRECTION);
    part.point(SECOND);
    let axis = part.read();
    assert_line(&axis);
    assert_eq!(axis.line.unwrap().0, Point3::new(40.0, 30.0, -15.0));
}

#[test]
fn a_stored_line_keeps_its_two_plane_sources_and_must_match_their_intersection() {
    for (x, second_normal) in [
        (40.0, [0.0, 0.0, 1.0]),
        (41.0, [0.0, 0.0, 1.0]),
        (40.0, [1.0, 0.0, 0.0]),
    ] {
        let mut part = Part::new("moPlaneInterAxisData_c");
        part.source(2);
        part.source(3);
        let frame = |normal: [f64; 3]| {
            (
                Point3::new(x, 0.0, -15.0),
                Vector3::from(normal),
                Vector3::new(0.0, 1.0, 0.0),
            )
        };
        let axis = part.read_with(
            [
                ((0, 2), frame([1.0, 0.0, 0.0])),
                ((0, 3), frame(second_normal)),
            ]
            .into(),
        );
        assert_eq!(axis.planes, Some([2, 3]));
        if x == 40.0 && second_normal[2] == 1.0 {
            assert_line(&axis);
        } else {
            assert_eq!(axis.line, None);
            assert!(axis.unresolved);
        }
    }
}
