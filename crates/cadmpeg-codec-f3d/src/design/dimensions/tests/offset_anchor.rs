// SPDX-License-Identifier: Apache-2.0
//! The result of a single-source offset frame that several curves match.

use crate::design::decode::parameters::parse_design_parameter_record;
use crate::design::dimensions::annotation_offset_dimension_definition;
use crate::design::sketches::{SketchConstraintDefinition, SketchEntity, SketchGeometry};
use crate::design::test_support::parameter_record;
use crate::layout::dimension_annotation_genesis_metadata as genesis;
use crate::layout::sketch_item_dimension_frame_linear as linear;
use crate::records::dimensions::{
    DesignDimensionAnnotationFrame, DesignDimensionAnnotationFrameDraft,
    DesignDimensionAnnotationOperand,
};
use crate::records::identity::Located;
use crate::records::sketch_geometry::SketchCurveIdentity;
use cadmpeg_core::decode::u64_from_index;
use cadmpeg_ir::design::ids::{ParameterId, SketchEntityId, SketchId};
use cadmpeg_ir::math::Point2;
use cadmpeg_ir::scalar::{Angle, Length};
use std::collections::HashMap;
use std::num::{NonZeroU32, NonZeroU64};

const STREAM: &str = "f3d:Design/BulkStream.dat";
const SOURCE: u32 = 10;
const OFFSET_KIND: u64 = 0x10_0000_0000;

/// The measurement and kind mask of an offset frame, with lengths in
/// centimetres.
#[derive(Clone, Copy)]
struct Measurement {
    first: [f64; 3],
    second: [f64; 3],
    value: f64,
    flag: u8,
    mask: u64,
}

impl Measurement {
    /// The offset of 2 mm from `first` to `second`.
    fn between(first: [f64; 2], second: [f64; 2]) -> Self {
        Self {
            first: [first[0], first[1], 0.0],
            second: [second[0], second[1], 0.0],
            value: 0.2,
            flag: 1,
            mask: OFFSET_KIND,
        }
    }

    fn bytes(self) -> Vec<u8> {
        let mut bytes = vec![0; linear::LEN];
        let mut put = |at: usize, value: f64| {
            bytes[at..at + 8].copy_from_slice(&value.to_le_bytes());
        };
        for (at, point) in [
            (linear::FIRST_ANCHOR, self.first),
            (linear::SECOND_ANCHOR, self.second),
        ] {
            for (ordinal, value) in point.into_iter().enumerate() {
                put(at + 8 * ordinal, value);
            }
        }
        put(linear::VALUE, self.value);
        bytes[linear::OFFSET_FLAG] = self.flag;
        bytes.extend_from_slice(&self.mask.to_le_bytes());
        bytes
    }
}

/// A frame that names the null locus, if `null_locus`, and the source curve.
fn frame(annotation_bytes: Vec<u8>, null_locus: bool) -> DesignDimensionAnnotationFrame {
    let records = if null_locus {
        vec![0, SOURCE]
    } else {
        vec![SOURCE]
    };
    let annotation_at = 24 + 15 * u64_from_index(records.len()) + u64_from_index(genesis::LEN);
    let owner_at = annotation_at + u64_from_index(annotation_bytes.len()) + 1;
    DesignDimensionAnnotationFrame::try_new(DesignDimensionAnnotationFrameDraft {
        id: format!("{STREAM}:design-dimension-annotation-frame#0"),
        companion_record_index: None,
        governing_companion_record_index: 15,
        byte_offset: 0,
        class_tag: "256".to_owned().try_into().unwrap(),
        record_index: 14,
        frame_length: 400,
        operands: records
            .iter()
            .zip((0..).map(|ordinal: u64| 24 + 15 * ordinal))
            .map(|(record, at)| DesignDimensionAnnotationOperand {
                geometry_record_index: NonZeroU32::new(*record),
                geometry_reference_offset: at + 1,
                role: 6,
                role_offset: at + 11,
            })
            .collect(),
        entity_genesis: Some(0),
        metadata_absent: false,
        annotation_bytes,
        annotation_byte_offset: annotation_at,
        governing_owner_record_index: 13,
        governing_owner_reference_offset: owner_at,
        return_members: vec![Located {
            value: NonZeroU32::new(SOURCE).unwrap(),
            offset: owner_at + 15,
        }],
        paired_class_tag: "257".to_owned().try_into().unwrap(),
        paired_byte_offset: 400,
        owner_reference: 100,
        owner_reference_offset: 420,
    })
    .unwrap()
}

/// The record index of the result that `frame` states for the first geometry,
/// with the other geometries as generated curves `11`, `12`, and so on.
fn result_of(
    frame: &DesignDimensionAnnotationFrame,
    geometries: &[SketchGeometry],
    governed_by_offset_group: bool,
) -> Option<u32> {
    let parameter = parse_design_parameter_record(&parameter_record(
        Some(44),
        "2 mm",
        "Linear Dimension-2",
        Some("mm"),
        "d1",
        0.2,
    ))
    .expect("generated dimension parameter is canonical");
    let parameter_id = ParameterId::mint("generated:test:parameter#0").unwrap();
    let records = (SOURCE..).zip(geometries).collect::<Vec<_>>();
    let entity_id =
        |record: u32| SketchEntityId::mint(format!("generated:test:curve#{record}")).unwrap();
    let curves = records
        .iter()
        .map(|(record, _)| SketchCurveIdentity {
            id: format!("{STREAM}:sketch-curve#{record}"),
            record_index: *record,
            owner_reference: Some(100),
            geometry_group: None,
            class_tag: "262".to_owned().try_into().unwrap(),
            byte_offset: 0,
            geometry_offset: 0,
            entity_genesis: None,
            primary_id: NonZeroU64::new(u64::from(*record)).unwrap(),
            secondary_id: if *record == SOURCE {
                0
            } else {
                u64::from(*record)
            },
            geometry: None,
            planar_z_noise: None,
            tail_marker: None,
            construction: None,
            fixed: None,
        })
        .collect::<Vec<_>>();
    let entities = records
        .iter()
        .map(|(record, geometry)| {
            SketchEntity::new(
                entity_id(*record),
                SketchId::mint("generated:test:sketch#0").unwrap(),
                (*geometry).clone(),
            )
        })
        .collect::<Vec<_>>();
    let projected = (SOURCE..)
        .zip(&entities)
        .map(|(record, entity)| ((STREAM, record), entity))
        .collect::<HashMap<_, _>>();
    let definition = annotation_offset_dimension_definition(
        frame,
        (&parameter, &parameter_id),
        STREAM,
        &curves,
        &projected,
        super::EPS_DIMENSION_PROJECTION_LINEAR,
        governed_by_offset_group,
    )?;
    let SketchConstraintDefinition::Offset {
        pairs,
        distance,
        parameter: Some(stated),
    } = definition
    else {
        panic!("a parameterized offset: {definition:?}");
    };
    let [pair] = pairs.as_slice() else {
        panic!("one offset pair: {pairs:?}");
    };
    assert_eq!(pair.source, entity_id(SOURCE));
    assert!((distance.get() - 2.0).abs() <= 1.0e-9);
    assert_eq!(stated.id, parameter_id);
    records
        .iter()
        .map(|(record, _)| *record)
        .find(|record| pair.result == entity_id(*record))
}

fn line(start: [f64; 2], end: [f64; 2]) -> SketchGeometry {
    SketchGeometry::line(Point2::new(start[0], start[1]), Point2::new(end[0], end[1])).unwrap()
}

/// A source line, its result `11`, a collinear result `12` that starts at the
/// end of `11`, and a result `13` on the other side.
fn lines() -> [SketchGeometry; 4] {
    [
        line([0.0, 0.0], [10.0, 0.0]),
        line([0.0, 2.0], [10.0, 2.0]),
        line([10.0, 2.0], [30.0, 2.0]),
        line([0.0, -2.0], [10.0, -2.0]),
    ]
}

#[test]
fn the_second_anchor_selects_one_of_several_offset_lines() {
    for (second, expected) in [([0.4, 0.2], 11), ([0.4, -0.2], 13)] {
        let measurement = Measurement::between([0.4, 0.0], second);
        assert_eq!(
            result_of(&frame(measurement.bytes(), true), &lines(), false),
            Some(expected)
        );
    }
}

#[test]
fn the_second_anchor_selects_one_of_several_offset_arcs() {
    let arc = |radius: f64, start: f64, end: f64| {
        SketchGeometry::arc(
            Point2::new(0.0, 0.0),
            Length::new(radius).unwrap(),
            Angle::new(start).unwrap(),
            Angle::new(end).unwrap(),
        )
        .unwrap()
    };
    let arcs = [arc(10.0, 0.0, 1.5), arc(12.0, 0.0, 1.0), arc(8.0, 0.0, 1.5)];
    for (radius, expected) in [(1.2, 11), (0.8, 12)] {
        let (v, u) = 0.5_f64.sin_cos();
        let measurement = Measurement::between([u, v], [radius * u, radius * v]);
        assert_eq!(
            result_of(&frame(measurement.bytes(), true), &arcs, false),
            Some(expected)
        );
    }
}

#[test]
fn an_offset_measurement_that_does_not_select_one_result_is_refused() {
    let good = Measurement::between([0.4, 0.0], [0.4, 0.2]);
    for (case, measurement) in [
        (
            "kind mask",
            Measurement {
                mask: 0x4000,
                ..good
            },
        ),
        ("offset flag", Measurement { flag: 0, ..good }),
        ("measured value", Measurement { value: 0.3, ..good }),
        (
            "anchor distance",
            Measurement {
                second: [0.5, 0.2, 0.0],
                ..good
            },
        ),
        (
            "first anchor beyond the source",
            Measurement::between([2.0, 0.0], [2.0, 0.2]),
        ),
        (
            "second anchor on two results",
            Measurement::between([1.0, 0.0], [1.0, 0.2]),
        ),
        (
            "anchor that is not finite",
            Measurement {
                first: [0.4, 0.0, f64::NAN],
                ..good
            },
        ),
    ] {
        assert_eq!(
            result_of(&frame(measurement.bytes(), true), &lines(), false),
            None,
            "{case}"
        );
    }
    let mut short = good.bytes();
    short.drain(..linear::LEN - linear::VALUE);
    short[linear::OFFSET_FLAG] = 1;
    assert_eq!(result_of(&frame(short, true), &lines(), false), None);
}

#[test]
fn a_second_anchor_on_no_result_is_refused() {
    let [source, _, beyond, opposite] = lines();
    let measurement = Measurement::between([0.4, 0.0], [0.4, 0.2]);
    assert_eq!(
        result_of(
            &frame(measurement.bytes(), true),
            &[source, beyond, opposite],
            false
        ),
        None
    );
}

#[test]
fn the_anchors_select_no_result_for_a_group_or_a_frame_without_a_null_locus() {
    let bytes = Measurement::between([0.4, 0.0], [0.4, 0.2]).bytes();
    assert_eq!(result_of(&frame(bytes.clone(), true), &lines(), true), None);
    assert_eq!(result_of(&frame(bytes, false), &lines(), false), None);
}

#[test]
fn a_unique_offset_result_needs_no_anchor_on_the_source() {
    let [source, result, ..] = lines();
    let measurement = Measurement::between([0.4, 5.0], [0.4, 5.2]);
    assert_eq!(
        result_of(&frame(measurement.bytes(), true), &[source, result], false),
        Some(11)
    );
}
