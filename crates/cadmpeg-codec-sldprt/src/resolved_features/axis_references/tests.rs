// SPDX-License-Identifier: Apache-2.0

use std::collections::{HashMap, HashSet};

use cadmpeg_ir::math::{Point3, Vector3};

use super::{is_face, references_in, AxisReference, AxisTarget, Sources, HANDLE};
use crate::layout::identity_reference_header::MARKER_VALUE;
use crate::records::FeatureInputLane;
use crate::test_support::hops::EdgeLane;

const SKETCH: u32 = 5;
const AXIS: u32 = 6;

/// The map index of the class of an identity reference written by its tag.
const REFERENCE_TAG: u16 = 0x0123;

fn sources() -> Sources {
    Sources {
        sketches: HashSet::from([SKETCH]),
        axes: HashSet::from([AXIS]),
    }
}

/// The unit component that opens a component reference: u16 `2` and 41 zero
/// bytes.
fn unit_component() -> Vec<u8> {
    let mut bytes = vec![0; 43];
    bytes[0] = 2;
    bytes
}

/// The source cell of line `line` of the sketch `source`, up to the handles.
fn line_cell(source: u32, line: u16) -> Vec<u8> {
    let mut cell = Vec::new();
    cell.extend(source.to_le_bytes());
    cell.extend(1_u32.to_le_bytes());
    cell.extend(0x8001_u16.to_le_bytes());
    cell.extend(line.to_le_bytes());
    cell.extend([0xff; 4]);
    cell.resize(48, 0);
    cell
}

/// The component cell of the reference axis `source`, up to the handles.
fn datum_cell(source: u32) -> Vec<u8> {
    let mut cell = Vec::new();
    cell.extend(source.to_le_bytes());
    cell.extend(1_500_000_000_u32.to_le_bytes());
    cell.extend([0, 0, 1, 0, 0, 0, 0, 0, 0, 0]);
    cell.extend(40_u32.to_le_bytes());
    cell.resize(34, 0);
    cell
}

/// The header of an identity reference whose class `opening` writes, up to the
/// handles.
fn vector(opening: &[u8]) -> Vec<u8> {
    let mut vector = opening.to_vec();
    for word in [1_u32, 0, 1, 0x200, 0] {
        vector.extend(word.to_le_bytes());
    }
    vector.extend(MARKER_VALUE);
    vector.resize(vector.len() + 100, 0);
    vector
}

/// The class declaration of `name`.
fn declaration(name: &str) -> Vec<u8> {
    let mut bytes = vec![0xff, 0xff, 1, 0];
    bytes.extend(u16::try_from(name.len()).unwrap().to_le_bytes());
    bytes.extend(name.bytes());
    bytes
}

/// The handles and the tail of an axis through `(1, 2, 3)` mm along z.
fn tail() -> Vec<u8> {
    let mut bytes = [HANDLE, HANDLE].concat();
    bytes.extend(0_u32.to_le_bytes());
    bytes.extend(1_u32.to_le_bytes());
    for value in [0.02_f64, 0.001, 0.002, 0.003, 0.0, 0.0, 1.0] {
        bytes.extend(value.to_le_bytes());
    }
    bytes.push(0);
    bytes.extend(0x8002_u16.to_le_bytes());
    bytes
}

/// The lane of `parts` end to end.
fn lane(parts: &[Vec<u8>]) -> FeatureInputLane {
    let mut lane = EdgeLane::new();
    lane.append_bytes(&parts.concat());
    lane.lane()
}

fn read(lane: &FeatureInputLane, start: usize) -> Vec<AxisReference> {
    let end = lane.native_payload.len();
    references_in(lane, start, end, None, &sources())
}

/// The target of the one reference of `parts`.
fn target(parts: &[Vec<u8>]) -> AxisTarget {
    let read = read(&lane(parts), 0);
    let [reference] = read.as_slice() else {
        panic!("one reference: {read:?}");
    };
    reference.target.clone()
}

#[test]
fn a_line_reference_names_its_sketch_its_line_and_its_axis() {
    let lane = lane(&[unit_component(), line_cell(SKETCH, 3), tail()]);
    let read = read(&lane, 0);
    let [reference] = read.as_slice() else {
        panic!("one reference: {read:?}");
    };
    assert_eq!(
        reference.target,
        AxisTarget::SketchLine {
            source: SKETCH,
            line: 3
        }
    );
    assert_eq!(reference.offset, 91);
    assert_eq!(reference.axis.origin.get(), Point3::new(1.0, 2.0, 3.0));
    assert_eq!(
        *reference.axis.direction.as_raw(),
        Vector3::new(0.0, 0.0, 1.0)
    );
}

#[test]
fn an_axis_component_names_its_reference_axis() {
    assert_eq!(
        target(&[unit_component(), datum_cell(AXIS), tail()]),
        AxisTarget::Datum { source: AXIS }
    );
}

/// A source of another class, a source of no record, and a component that no
/// unit component opens name nothing.
#[test]
fn a_component_that_names_no_sketch_and_no_reference_axis_is_unread() {
    for parts in [
        [unit_component(), line_cell(AXIS, 3), tail()],
        [unit_component(), line_cell(99, 3), tail()],
        [vec![0x11; 43], line_cell(SKETCH, 3), tail()],
        [unit_component(), datum_cell(SKETCH), tail()],
        [unit_component(), datum_cell(99), tail()],
        [vec![0x11; 43], datum_cell(AXIS), tail()],
    ] {
        assert_eq!(target(&parts), AxisTarget::Unread);
    }
}

#[test]
fn each_reference_of_an_object_is_read_and_the_object_before_it_is_not() {
    let first = [unit_component(), line_cell(SKETCH, 3), tail()].concat();
    let second = [unit_component(), datum_cell(AXIS), tail()].concat();
    let start = first.len();
    let lane = lane(&[first, second]);
    let targets = |start| {
        read(&lane, start)
            .into_iter()
            .map(|reference| reference.target)
            .collect::<Vec<_>>()
    };
    let datum = AxisTarget::Datum { source: AXIS };
    let line = AxisTarget::SketchLine {
        source: SKETCH,
        line: 3,
    };
    assert_eq!(targets(0), [line, datum.clone()]);
    assert_eq!(targets(start), [datum]);
}

/// A vector before another handle word belongs to that reference.
#[test]
fn a_vector_before_the_handles_is_the_reference_and_an_earlier_one_is_not() {
    let marked = [declaration("moFaceRef_c"), Vec::new()].concat();
    let marker = u64::try_from(marked.len() + 20).unwrap();
    assert_eq!(
        target(&[vector(&marked), tail()]),
        AxisTarget::Vector { marker }
    );
    assert_eq!(
        target(&[vector(&marked), HANDLE.to_vec(), vec![0; 40], tail()]),
        AxisTarget::Unread
    );
}

/// The class of an identity reference is its declaration, else what the walk
/// or the component around it says of its tag. A tag that none of them states
/// is no face.
#[test]
fn only_a_reference_whose_class_is_stated_as_a_face_is_a_face() {
    let tag = (REFERENCE_TAG | 0x8000).to_le_bytes().to_vec();
    let marker_of = |opening: &[u8]| u64::try_from(opening.len() + 20).unwrap();
    for (class, face) in [("moFaceRef_c", true), ("moEdgeRef_c", false)] {
        let opening = declaration(class);
        let declared = lane(&[vector(&opening), tail()]);
        assert_eq!(is_face(&declared, marker_of(&opening), None), face);

        let tagged = lane(&[vector(&tag), tail()]);
        let known = HashMap::from([(REFERENCE_TAG, class.to_owned())]);
        assert_eq!(is_face(&tagged, marker_of(&tag), Some(&known)), face);
        assert!(!is_face(&tagged, marker_of(&tag), None));
    }
    for (class, face) in [("moCompFace_c", true), ("moCompEdge_c", false)] {
        let mut held = EdgeLane::new();
        held.declare(class);
        held.append_bytes(&[0; 8]);
        let at = held.stream_len();
        held.append_bytes(&vector(&tag)).append_bytes(&tail());
        let marker = u64::try_from(at).unwrap() + marker_of(&tag);
        assert_eq!(is_face(&held.lane(), marker, None), face);
    }
}
