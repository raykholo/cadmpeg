// SPDX-License-Identifier: Apache-2.0
use super::{
    parameter_record, parse_design_parameter_record, Point2, SketchConstraintDefinition,
    SketchEntity, SketchEntityId, SketchGeometry, SketchId,
};
use crate::design::dimensions::{frame_readings, governing_presentation_definition};
use crate::records::dimensions::{
    DesignDimensionPresentationFrame, DesignDimensionPresentationOperand,
};

fn frame(id: &str, operands: [u32; 2]) -> DesignDimensionPresentationFrame {
    DesignDimensionPresentationFrame {
        id: format!("stream:presentation#{id}"),
        byte_offset: 0,
        class_tag: crate::records::references::DesignClassTag::try_from("289".to_owned()).unwrap(),
        record_index: 0,
        frame_length: 0,
        operands: operands
            .into_iter()
            .map(|record_index| DesignDimensionPresentationOperand {
                geometry_record_index: std::num::NonZeroU32::new(record_index).unwrap(),
                geometry_reference_offset: 0,
                role: 0,
                role_offset: 0,
            })
            .collect(),
        presentation_bytes: Vec::new().into(),
        presentation_byte_offset: 0,
        paired_class_tag: crate::records::references::DesignClassTag::try_from("291".to_owned())
            .unwrap(),
        paired_byte_offset: 0,
        owner_reference: 0,
        owner_reference_offset: 0,
        governing_owner_record_index: 7,
        governing_parameter_record_index: 0,
        governing_companion_record_index: 0,
    }
}

#[test]
fn owner_with_several_frames_takes_the_one_that_measures_its_parameter() {
    let sketch = SketchId::mint("generated:test:sketch#frames").unwrap();
    let point = |record_index: u32, u, v| {
        SketchEntity::new(
            SketchEntityId::mint(format!("generated:test:entity#{record_index}")).unwrap(),
            sketch.clone(),
            SketchGeometry::point(Point2::new(u, v)).unwrap(),
        )
    };
    let entities = [
        point(11, 0.0, 0.0),
        point(12, 0.0, 51.75),
        point(21, 0.0, 0.0),
        point(22, 916.75, 0.0),
    ];
    let projected = entities
        .iter()
        .map(|entity| {
            let record_index = entity
                .id()
                .as_str()
                .rsplit_once('#')
                .and_then(|(_, index)| index.parse::<u32>().ok())
                .unwrap();
            (("stream", record_index), entity)
        })
        .collect::<std::collections::HashMap<_, _>>();
    let parameter = parse_design_parameter_record(&parameter_record(
        Some(7),
        "5.175",
        "Linear Dimension-6",
        Some("cm"),
        "d55",
        5.175,
    ))
    .unwrap();
    let parameter_id =
        cadmpeg_ir::design::ids::ParameterId::mint("synthetic:test:id#parameter:d55")
            .expect("identity grammar");
    let measuring = frame("measuring", [11, 12]);
    let stale = frame("stale", [21, 22]);
    let resolve = |frames: &[&DesignDimensionPresentationFrame]| {
        governing_presentation_definition(
            frames.iter().copied(),
            "stream",
            &projected,
            &parameter,
            &parameter_id,
            1.0e-6,
        )
    };
    for frames in [[&stale, &measuring], [&measuring, &stale]] {
        assert!(matches!(
            resolve(&frames),
            Some(SketchConstraintDefinition::VerticalDistance { first, second, .. })
                if first == crate::design::sketches::SketchLocus::Entity(entities[0].id().clone())
                    && second == crate::design::sketches::SketchLocus::Entity(entities[1].id().clone())
        ));
    }
    assert!(resolve(&[&stale]).is_none());
    assert!(resolve(&[&measuring, &measuring]).is_none());
}

#[test]
fn presentation_frame_with_the_driven_text_style_states_its_parameter_driven() {
    let parameter = parse_design_parameter_record(&parameter_record(
        Some(7),
        "5.175",
        "Linear Dimension-6",
        Some("cm"),
        "d55",
        5.175,
    ))
    .unwrap();
    let stream = crate::ids::native_stream(&parameter.id).unwrap();
    let parameters =
        std::collections::HashMap::from([((stream, parameter.record_index), &parameter)]);
    // The property block, the 129-byte linear measurement, then the text
    // frame's style byte, four style values, its byte and its zero byte.
    let driven = |properties: &[u8], style: u8, marker: u8, governing: u32| {
        let mut bytes = properties.to_vec();
        bytes.extend([0; 129]);
        bytes.push(style);
        bytes.extend([0; 16]);
        bytes.extend([marker, 0]);
        let mut presented = frame("driven", [11, 12]);
        presented.id = format!("{stream}:presentation#driven");
        presented.governing_parameter_record_index = governing;
        presented.presentation_bytes = bytes.into();
        frame_readings(&[presented], &[], &[], &parameters)
            .get(&(stream, parameter.record_index))
            .is_some_and(|reading| reading.driven)
    };
    let index = parameter.record_index;
    let mut genesis = vec![1, 1, 0, 0, 0];
    genesis.resize(57, 0);
    for properties in [&[0][..], &[1, 0, 0, 0, 0][..], &genesis[..]] {
        assert!(driven(properties, 1, 1, index), "{properties:?}");
        assert!(!driven(properties, 0, 1, index), "{properties:?}");
    }
    assert!(!driven(&[0], 1, 2, index));
    assert!(!driven(&[2], 1, 1, index));
    assert!(!driven(&[1, 2, 0, 0, 0], 1, 1, index));
    assert!(!driven(&[0], 1, 1, index + 1));
}

#[test]
fn full_linear_frames_use_the_mask_and_semantic_order() {
    use crate::design::dimensions::presentation_dimension_definition;
    use crate::design::sketches::SketchLocus;
    let sketch = SketchId::mint("synthetic:test:sketch#linear").unwrap();
    let entities = [(11, 0.0, 0.0), (12, 5.0, 12.0)].map(|(index, u, v)| {
        SketchEntity::new(
            SketchEntityId::mint(format!("synthetic:test:entity#{index}")).unwrap(),
            sketch.clone(),
            SketchGeometry::point(Point2::new(u, v)).unwrap(),
        )
    });
    let projected = std::collections::HashMap::from([
        (("stream", 11), &entities[0]),
        (("stream", 12), &entities[1]),
    ]);
    let parameter_id =
        cadmpeg_ir::design::ids::ParameterId::mint("synthetic:test:parameter#length").unwrap();
    for (mask, cm) in [(0x400000u64, 0.5), (0x800000, 1.2), (0x4000, 1.3)] {
        let parameter = parse_design_parameter_record(&parameter_record(
            Some(7),
            &format!("{cm} cm"),
            "Linear Dimension-2",
            Some("cm"),
            "length",
            cm,
        ))
        .unwrap();
        let mut frame = frame("full", [11, 12]);
        let mut leading = frame.operands[0].clone();
        leading.geometry_record_index = std::num::NonZeroU32::new(97).unwrap();
        frame.operands.insert(0, leading);
        let mut bytes = vec![0; 1 + 129 + 91];
        bytes.extend_from_slice(&0u32.to_le_bytes());
        bytes.extend_from_slice(&0u32.to_le_bytes());
        bytes.extend_from_slice(&[0; 24]);
        bytes.extend_from_slice(&2u32.to_le_bytes());
        bytes.extend_from_slice(&[0; 16]);
        bytes.extend_from_slice(&mask.to_le_bytes());
        bytes.push(1);
        bytes.extend_from_slice(&7u32.to_le_bytes());
        bytes.extend_from_slice(&[0; 6]);
        bytes.extend_from_slice(&2u32.to_le_bytes());
        for member in [12u32, 11] {
            bytes.push(1);
            bytes.extend_from_slice(&member.to_le_bytes());
            bytes.extend_from_slice(&[0; 6]);
        }
        bytes.push(0);
        frame.presentation_bytes = bytes.into();
        let expected_first = SketchLocus::Entity(entities[1].id().clone());
        let expected_second = SketchLocus::Entity(entities[0].id().clone());
        let resolved = presentation_dimension_definition(
            "stream",
            &frame,
            &projected,
            &parameter,
            &parameter_id,
            1.0e-6,
        )
        .unwrap();
        let original = resolved.clone();
        let (first, second, actual_parameter) = match resolved {
            SketchConstraintDefinition::HorizontalDistance {
                first,
                second,
                parameter,
            } if mask == 0x400000 => (first, second, parameter),
            SketchConstraintDefinition::VerticalDistance {
                first,
                second,
                parameter,
            } if mask == 0x800000 => (first, second, parameter),
            SketchConstraintDefinition::DistanceLoci {
                first,
                second,
                parameter,
            } if mask == 0x4000 => (first, second, parameter),
            other => panic!("wrong linear relation: {other:?}"),
        };
        assert_eq!((first, second), (expected_first, expected_second));
        assert_eq!(actual_parameter, parameter_id);
        let mut moved = frame.presentation_bytes.to_vec();
        let text_position = 1 + 129 + 91 + 8;
        moved[text_position..text_position + 8].copy_from_slice(&9.0f64.to_le_bytes());
        moved[1 + 97..1 + 105].copy_from_slice(&cm.to_le_bytes());
        frame.governing_parameter_record_index = parameter.record_index;
        for style in [0u8, 1] {
            moved[1 + 129] = style;
            for (ordinal, value) in [
                if style == 1 { 0.25f32 } else { 0.0 },
                if style == 1 { 0.25 } else { 0.0 },
                if style == 1 { 0.25 } else { 0.0 },
                1.0,
            ]
            .into_iter()
            .enumerate()
            {
                let at = 1 + 129 + 1 + ordinal * 4;
                moved[at..at + 4].copy_from_slice(&value.to_le_bytes());
            }
            frame.presentation_bytes = moved.clone().into();
            assert_eq!(
                presentation_dimension_definition(
                    "stream",
                    &frame,
                    &projected,
                    &parameter,
                    &parameter_id,
                    1.0e-6
                ),
                Some(original.clone())
            );
            let readings = frame_readings(
                std::slice::from_ref(&frame),
                &[],
                &[],
                &std::collections::HashMap::from([(
                    ("stream", parameter.record_index),
                    &parameter,
                )]),
            );
            let reading = &readings[&("stream", parameter.record_index)];
            assert_eq!(reading.driven, style == 1);
            let expected = match mask {
                0x400000 => 5.0,
                0x800000 => 12.0,
                _ => 13.0,
            };
            assert!((reading.measured.unwrap() - expected).abs() < 1.0e-12);
        }
        frame.governing_owner_record_index = 8;
        assert!(presentation_dimension_definition(
            "stream",
            &frame,
            &projected,
            &parameter,
            &parameter_id,
            1.0e-6
        )
        .is_none());
    }
}
