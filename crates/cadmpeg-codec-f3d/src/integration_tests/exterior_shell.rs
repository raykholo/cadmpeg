// SPDX-License-Identifier: Apache-2.0
//! The exterior shell of a solid with voids whose stored shell chain starts at
//! a void, across a source-less F3D write round trip and a STEP write round
//! trip.

use std::io::Cursor;

use cadmpeg_codec_step::StepCodec;
use cadmpeg_ir::codec::write::{EncodeInput, Encoder};
use cadmpeg_ir::codec::{Codec, DecodeOptions};
use cadmpeg_ir::ids::ShellId;
use cadmpeg_ir::CadIr;
use cadmpeg_measure::test_support::round_trip::measured;
use cadmpeg_measure::value::Quantity;
use cadmpeg_test_support::box_voids::{box_shells, BoxShell};

use crate::F3dCodec;

const OUTER: BoxShell = BoxShell {
    min: [0.0; 3],
    max: [10.0; 3],
    void: false,
};

const fn void(min: [f64; 3], max: [f64; 3]) -> BoxShell {
    BoxShell {
        min,
        max,
        void: true,
    }
}

/// `ir` written by `codec` with no source image and decoded again.
fn round_tripped<C: Codec + Encoder>(codec: &C, ir: &CadIr) -> CadIr {
    let mut encoded = Vec::new();
    codec
        .plan(EncodeInput::new(ir, None))
        .and_then(|plan| plan.write_to(&mut encoded))
        .expect("source-less encode");
    codec
        .decode(&mut Cursor::new(encoded), &DecodeOptions::default())
        .expect("decode the written document")
        .ir()
        .clone()
}

/// The box of the vertices of one shell.
fn shell_box(ir: &CadIr, shell: &ShellId) -> ([f64; 3], [f64; 3]) {
    let geometry = &ir.geometry;
    let mut min = [f64::INFINITY; 3];
    let mut max = [f64::NEG_INFINITY; 3];
    for face in geometry.faces.iter().filter(|face| face.shell == *shell) {
        for loop_ in geometry.loops.iter().filter(|loop_| loop_.face == face.id) {
            for use_ in loop_.coedges() {
                let coedge = geometry
                    .coedges
                    .iter()
                    .find(|coedge| coedge.id == *use_)
                    .expect("coedge");
                let edge = geometry
                    .edges
                    .iter()
                    .find(|edge| edge.id == coedge.edge)
                    .expect("edge");
                for vertex in edge.vertices() {
                    let vertex = geometry
                        .vertices
                        .iter()
                        .find(|candidate| candidate.id == *vertex)
                        .expect("vertex");
                    let point = geometry
                        .points
                        .iter()
                        .find(|point| point.id == vertex.point)
                        .expect("point")
                        .position()
                        .get();
                    for (axis, value) in [point.x, point.y, point.z].into_iter().enumerate() {
                        min[axis] = min[axis].min(value);
                        max[axis] = max[axis].max(value);
                    }
                }
            }
        }
    }
    (min, max)
}

/// `ir` lists the box of `OUTER` first, then the boxes of `voids`, and
/// encloses `volume`.
fn assert_shells(label: &str, ir: &CadIr, voids: &[BoxShell], volume: f64) {
    let [region] = ir.geometry.regions.as_slice() else {
        panic!("{label}: one region");
    };
    let boxes: Vec<_> = region
        .stated_shells()
        .map(|shell| shell_box(ir, shell))
        .collect();
    let expected: Vec<_> = std::iter::once(&OUTER)
        .chain(voids)
        .map(|shell| (shell.min, shell.max))
        .collect();
    assert_eq!(boxes.len(), expected.len(), "{label}");
    for ((min, max), (expected_min, expected_max)) in boxes.iter().zip(&expected) {
        for axis in 0..3 {
            assert!((min[axis] - expected_min[axis]).abs() < 1.0e-9, "{label}");
            assert!((max[axis] - expected_max[axis]).abs() < 1.0e-9, "{label}");
        }
    }
    let report = measured(label, ir).expect("the document is measured");
    let [body] = report.bodies().as_slice() else {
        panic!("{label}: one body row");
    };
    let measured = body
        .volume()
        .as_ref()
        .and_then(Quantity::measured)
        .expect("measured volume");
    let allowed = measured.numeric_error().get() + 1.0e-9 * volume;
    assert!(
        (measured.value().value.get() - volume).abs() <= allowed,
        "{label}: volume {}",
        measured.value().value.get()
    );
}

/// Write `stored` as F3D, decode it, and write and decode the result as STEP.
fn assert_round_trips(stored: &[BoxShell], voids: &[BoxShell], volume: f64) {
    let decoded = round_tripped(&F3dCodec, &box_shells(stored));
    assert_shells("F3D", &decoded, voids, volume);
    let step = round_tripped(&StepCodec::default(), &decoded);
    assert_shells("STEP", &step, voids, volume);
}

#[test]
fn a_cavity_stored_first_is_a_void() {
    let cavity = void([2.0, 3.0, 1.0], [4.0, 6.0, 5.0]);
    assert_round_trips(&[cavity, OUTER], &[cavity], 1000.0 - 24.0);
}

#[test]
fn a_cavity_stored_last_stays_a_void() {
    let cavity = void([2.0, 3.0, 1.0], [4.0, 6.0, 5.0]);
    assert_round_trips(&[OUTER, cavity], &[cavity], 1000.0 - 24.0);
}

#[test]
fn two_cavities_stored_first_are_voids() {
    let first = void([1.0; 3], [3.0; 3]);
    let second = void([5.0; 3], [8.0; 3]);
    assert_round_trips(
        &[first, second, OUTER],
        &[first, second],
        1000.0 - 8.0 - 27.0,
    );
}
