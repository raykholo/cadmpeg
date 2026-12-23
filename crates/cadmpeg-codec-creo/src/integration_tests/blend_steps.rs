// SPDX-License-Identifier: Apache-2.0
//! Blend steps from the bytes of a part to their design.

use super::sweep_steps::{line, owned_sketches, section_entities, targets};
use super::{assert_valid, decode};
use crate::test_support::{build_prt, test_design as design};
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::ops::sketch::SketchPlane;
use cadmpeg_ir::design::ops::swept::SectionForm;
use cadmpeg_ir::design::options::Boolean;
use cadmpeg_ir::design::selection::PickTarget;
use cadmpeg_ir::math::Vector3;

const TOLERANCE: f64 = 1e-9;

fn assert_near(stated: [f64; 3], expected: [f64; 3]) {
    assert!(
        stated
            .iter()
            .zip(expected)
            .all(|(stated, expected)| (stated - expected).abs() <= TOLERANCE),
        "{stated:?} is not {expected:?}"
    );
}

/// A part whose feature 42 is a blend (form 8) of `sections` triangles. The
/// first stores its frame. The others lie on plane 119, at `z = 20`, and refer
/// to the datum planes 2 and 4 as the first does.
fn blended_part(sections: usize) -> Vec<u8> {
    let datum = |id: u8, axis: usize| {
        let mut slots: [&[u8]; 6] = [b"\x46\x08\0\0\0\0\0\0"; 6];
        for slot in slots.iter_mut().skip(3) {
            *slot = b"\x2d\x08\0\0\0\0\0\0";
        }
        for offset in [axis, axis + 3] {
            slots[offset] = b"\x18";
        }
        let mut plane = b"\xe0\x01geom_id\0".to_vec();
        plane.push(id);
        plane.extend_from_slice(b"\xe0\x01feat_id\0");
        plane.push(id - 1);
        plane.extend_from_slice(b"outline\0\xf9\x02\x03");
        plane.extend(slots.concat());
        plane
    };
    let identity = b"\x0f\x18\xe4\x18\x0f\x18\x18\x18\x0f";
    let mut plane = b"srf_array\0\xf8\x01\x77\x22\x03\x01\xf6\x00\x18\xe3".to_vec();
    plane.extend_from_slice(identity);
    plane.extend_from_slice(b"\x18\x18\x2f\x34\x00\xe1\xe3");
    // A positional segment table whose first row fills the prototype frame.
    let mut segments = b"\xe3S2D0001\0\xf8\x03\xf7\x4d\xfb\xe2\xf7\x4e".to_vec();
    segments.extend(line([1, 2, 5]));
    segments.extend_from_slice(b"\xf1\xf7\x58\xe3\xe2\x00\xf6\xf2\xf7\x4d\xe2");
    segments.extend(line([2, 3, 6]));
    segments.extend_from_slice(b"\xe3\xe2\x00\xf6\xe2");
    segments.extend(line([3, 1, 7]));
    segments.extend_from_slice(b"\xe3\xe2\x00\xf6");
    let placement = |name: &[u8], sketch_plane: u8| {
        let mut record = vec![7];
        record.extend_from_slice(name);
        record.extend_from_slice(&[0, 0, 0xf6, 0xe1, 0xf6, sketch_plane, 0]);
        record.extend_from_slice(b"\xf8\x02\xf7\x80\x91\xfb\xe2\xf7\x80\x92");
        record.extend_from_slice(&[2, 5, 0xf6, 0, 0xf6, 0, 0xf2, 0xf7, 0x80, 0x91, 0xe2]);
        record.extend_from_slice(&[4, 5, 0xf6, 1, 0xf6, 0, 0xe3]);
        record
    };
    let instance = b"\xe0\x01feat_id\0\x2a\xe0\x00ref_model_info\0";
    let mut definitions = b"feat_defs_917\0template\0".to_vec();
    for section in 0..sections {
        definitions.extend_from_slice(instance);
        definitions.extend_from_slice(&segments);
        if section == 0 {
            definitions.extend(placement(b"NONAME", 6));
            definitions.extend_from_slice(b"\xf7\x80\x93");
            definitions.extend_from_slice(identity);
            definitions.extend_from_slice(b"\x18\x18\x18\xe1\xe3\xe1\xe3");
        } else {
            definitions.extend(placement(b"S2D0004", 0x77));
        }
    }
    build_prt(
        "c",
        &[
            ("ActDatums", datum(2, 0)),
            ("ActDatums", datum(4, 1)),
            ("ActDatums", datum(6, 2)),
            ("NovisGeom", plane),
            (
                "AllFeatur",
                vec![42, 0xeb, 0x04, 0xe3, 0xf6, 0x83, 0x95, 0xe1, 8],
            ),
            ("FeatDefs", definitions),
            ("MdlStatus", b"Protrusion id 42\0".to_vec()),
        ],
    )
}

#[test]
fn a_blend_states_its_two_placed_sections() {
    let result = decode(blended_part(2));
    let ir = result.ir();
    let FeatureOperation::Loft(loft) = &design::feature(ir, 42).definition.operation else {
        panic!("a loft: {:#?}", design::feature(ir, 42));
    };
    let sketches = owned_sketches(ir, 42);
    assert_eq!(sketches.len(), 2);
    assert_eq!(loft.sections.len(), 2);
    for ((section, sketch), height) in loft.sections.iter().zip(sketches).zip([0.0, 20.0]) {
        let SectionForm::Profile(profile) = &section.form else {
            panic!("a profile: {:#?}", section.form);
        };
        assert_eq!(
            targets(&profile.picks),
            [&PickTarget::Sketch(sketch.id.clone())]
        );
        assert_eq!(section_entities(ir, sketch), [5, 6, 7]);
        let SketchPlane::Placed(plane) = &sketch.plane else {
            panic!("a sketch plane: {:#?}", sketch.plane);
        };
        let frame = plane.resolved.as_ref().expect("section frame");
        let origin = *frame.origin.as_raw();
        assert_near([origin.x, origin.y, origin.z], [0.0, 0.0, height]);
        let normal = Vector3::from(frame.z_axis);
        assert_near([normal.x, normal.y, normal.z.abs()], [0.0, 0.0, 1.0]);
    }
    assert_eq!(loft.output.boolean, Some(Boolean::NewBody));
    assert_valid(&result);
}

#[test]
fn a_blend_of_one_or_three_sections_stays_native() {
    for sections in [1, 3] {
        let result = decode(blended_part(sections));
        let feature = design::feature(result.ir(), 42);
        assert_eq!(design::native_kind(feature), "creo:917", "{sections}");
    }
}
