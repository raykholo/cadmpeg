// SPDX-License-Identifier: Apache-2.0
//! Both sides of a face inside the material, on a tetrahedron with one
//! triangle that hangs on an edge.

use cadmpeg_ir::topology::{BodyKind, Sense};

use super::is_opposite_face;
use crate::brep::records::FaceContainment;
use crate::brep::{AsmBrep, DecodePurpose};
use crate::test_support::polyhedron::{decode_text, sat_text};

const POINTS: [[i32; 3]; 5] = [[0, 0, 0], [10, 0, 0], [0, 10, 0], [0, 0, 10], [3, 2, 2]];
/// The tetrahedron's faces, then the triangle on the edge of points 0 and 1.
const FACES: [[usize; 3]; 5] = [[0, 2, 1], [0, 1, 3], [0, 3, 2], [1, 2, 3], [0, 1, 4]];

fn decode(sides: &'static str, purpose: DecodePurpose) -> AsmBrep {
    let text = sat_text(
        &POINTS,
        &FACES,
        |face| if face == 4 { sides } else { "single" },
    );
    decode_text(&text, purpose)
}

#[test]
fn a_face_inside_the_material_bounds_it_from_both_sides() {
    for purpose in [DecodePurpose::Model, DecodePurpose::Neutral] {
        let brep = decode("double in", purpose);
        assert_eq!(brep.bodies[0].kind, BodyKind::Solid);
        assert_eq!(brep.faces.len(), 6);
        let sidedness = &brep.face_sidedness;
        if purpose == DecodePurpose::Model {
            let inside = sidedness
                .iter()
                .filter(|row| row.containment == Some(FaceContainment::In));
            assert_eq!(inside.count(), 1);
        } else {
            assert!(sidedness.is_empty());
        }
        let second = brep
            .faces
            .iter()
            .find(|face| is_opposite_face(&face.id))
            .expect("the second side");
        let first = brep
            .faces
            .iter()
            .find(|face| face.id.as_str().ends_with(":entity#7"));
        let first = first.expect("the stored side");
        assert_eq!(
            (first.sense, second.sense),
            (Sense::Forward, Sense::Reversed)
        );
        assert_eq!(first.surface, second.surface);

        for edge in &brep.edges {
            let uses = brep
                .coedges
                .iter()
                .filter(|coedge| coedge.edge == edge.id)
                .collect::<Vec<_>>();
            let forward = uses.iter().filter(|coedge| coedge.sense == Sense::Forward);
            assert_eq!(2 * forward.count(), uses.len(), "{}", edge.id.as_str());
            let mut visited = vec![&uses[0].id];
            let mut at = &uses[0].radial_next;
            while at != visited[0] {
                assert!(!visited.contains(&at));
                visited.push(at);
                let next = uses.iter().find(|coedge| coedge.id == *at);
                at = &next.expect("a ring stays on its edge").radial_next;
            }
            assert_eq!(visited.len(), uses.len());
        }

        let corners = |face: &cadmpeg_ir::topology::Face| {
            let owner = face.loops.stated().next().unwrap();
            let row = brep.loops.iter().find(|row| row.id == *owner).unwrap();
            assert_eq!(row.face, face.id);
            let starts = row.coedges().iter().map(|id| {
                let coedge = brep.coedges.iter().find(|coedge| coedge.id == *id).unwrap();
                assert_eq!(coedge.owner_loop, row.id);
                let edge = brep
                    .edges
                    .iter()
                    .find(|edge| edge.id == coedge.edge)
                    .unwrap();
                let ends = edge.ends.as_ref().unwrap();
                match coedge.sense {
                    Sense::Forward => (ends.start.clone(), ends.end.clone()),
                    Sense::Reversed => (ends.end.clone(), ends.start.clone()),
                }
            });
            starts.collect::<Vec<_>>()
        };
        let mut reversed = corners(second);
        reversed.reverse();
        let reversed = reversed.into_iter().map(|(from, to)| (to, from));
        assert_eq!(corners(first), reversed.collect::<Vec<_>>());
    }
}

#[test]
fn a_face_outside_the_material_leaves_the_body_open() {
    for sides in ["double out", "single"] {
        let brep = decode(sides, DecodePurpose::Model);
        assert_eq!(brep.faces.len(), 5, "{sides}");
        assert_eq!(brep.bodies[0].kind, BodyKind::Sheet, "{sides}");
    }
}

#[test]
fn an_ordinary_closed_body_has_no_second_side() {
    let brep = decode_text(
        &sat_text(&POINTS[..4], &FACES[..4], |_| "single"),
        DecodePurpose::Model,
    );
    assert_eq!(brep.bodies[0].kind, BodyKind::Solid);
    assert_eq!(brep.faces.len(), 4);
    assert!(super::bodies_with_opposite_sides(&brep).is_empty());
    assert!(super::one_sided_inner_faces(&brep).is_empty());
}

#[test]
fn a_stored_state_states_both_sides_and_keeps_the_native_sidedness() {
    let text = sat_text(&POINTS, &FACES, |face| {
        if face == 4 {
            "double in"
        } else {
            "single"
        }
    });
    let state = crate::test_support::with_service_context(text.as_bytes(), |ctx| {
        let records = crate::sat::parse(ctx, text.as_bytes()).unwrap().records;
        let table = crate::nurbs::toks::SubtypeTable::from_records(&records);
        let carriers = crate::brep::carriers::StreamCarriers::new(&table);
        crate::brep::decode_with_carriers(
            ctx,
            &records,
            text.as_bytes(),
            None,
            &carriers,
            "stream",
            crate::asm_format!("f3d"),
        )
    })
    .unwrap()
    .unwrap();
    let model = decode_text(&text, DecodePurpose::Model);
    assert_eq!(state.faces, model.faces);
    assert_eq!(state.loops, model.loops);
    assert_eq!(state.coedges, model.coedges);
    assert_eq!(state.bodies[0].kind, BodyKind::Solid);
}

#[test]
fn stating_the_opposite_sides_twice_keeps_each_radial_ring() {
    let mut brep = decode("double in", DecodePurpose::Model);
    let counts = (brep.faces.len(), brep.loops.len(), brep.coedges.len());
    let coedges = brep.coedges.clone();
    super::state_opposite_sides(&mut brep, crate::asm_format!("f3d"));
    assert_eq!(
        (brep.faces.len(), brep.loops.len(), brep.coedges.len()),
        counts
    );
    assert_eq!(brep.coedges, coedges);
}

#[test]
fn an_inner_face_with_an_unstated_loop_names_the_body_and_the_gap() {
    let text = sat_text(&POINTS, &FACES, |face| {
        if face == 4 {
            "double in"
        } else {
            "single"
        }
    });
    let text = crate::test_support::polyhedron::with_token(&text, 7, 5, "$-1");
    for purpose in [DecodePurpose::Model, DecodePurpose::Neutral] {
        let brep = decode_text(&text, purpose);
        let [gap] = brep.nearly_closed_bodies.as_slice() else {
            panic!("one body gap expected")
        };
        assert_eq!(gap.body, brep.bodies[0].id);
        assert_eq!(gap.one_sided_inner_faces, 1);
        assert_eq!(gap.gap, crate::brep::open_bodies::Gap::LeftOut);
        assert!(brep.faces.iter().all(|face| !is_opposite_face(&face.id)));
    }
}

#[test]
fn the_second_side_reverses_pcurves_and_retains_the_local_carrier() {
    use cadmpeg_ir::ids::PcurveId;
    use cadmpeg_ir::scalar::ParameterInterval;
    use cadmpeg_ir::topology::{CoedgeUseCurve, PcurveUse};

    let mut brep = decode("single", DecodePurpose::Model);
    let face = brep
        .faces
        .iter()
        .find(|face| face.id.as_str().ends_with(":entity#7"))
        .unwrap()
        .id
        .clone();
    brep.face_sidedness
        .iter_mut()
        .find(|row| row.face == face)
        .unwrap()
        .containment = Some(FaceContainment::In);
    let owner = brep
        .faces
        .iter()
        .find(|row| row.id == face)
        .unwrap()
        .loops
        .stated()
        .next()
        .unwrap();
    let coedge = brep
        .coedges
        .iter_mut()
        .find(|coedge| &coedge.owner_loop == owner)
        .unwrap();
    let source = coedge.id.clone();
    let edge = brep
        .edges
        .iter()
        .find(|edge| edge.id == coedge.edge)
        .unwrap();
    let curve = edge.curve().unwrap().clone();
    let pcurves = [
        PcurveId::mint("f3d:brep:pcurve#1").unwrap(),
        PcurveId::mint("f3d:brep:pcurve#2").unwrap(),
    ];
    coedge.pcurves = pcurves
        .iter()
        .map(|pcurve| PcurveUse::over(pcurve.clone(), [2.0, 5.0], false).unwrap())
        .collect();
    coedge.use_curve = Some(CoedgeUseCurve {
        curve: curve.clone(),
        parameter_range: ParameterInterval::new([3.0, 7.0]).unwrap(),
    });
    super::state_opposite_sides(&mut brep, crate::asm_format!("f3d"));
    let original = brep
        .coedges
        .iter()
        .find(|coedge| coedge.id == source)
        .unwrap();
    let second = brep
        .coedges
        .iter()
        .find(|coedge| coedge.id == original.radial_next)
        .unwrap();
    assert_eq!(
        second
            .pcurves
            .iter()
            .map(|use_| &use_.pcurve)
            .collect::<Vec<_>>(),
        pcurves.iter().rev().collect::<Vec<_>>()
    );
    assert!(second
        .pcurves
        .iter()
        .all(|use_| use_.parameter_range.unwrap().endpoints() == [5.0, 2.0]));
    let local = second.use_curve.as_ref().unwrap();
    assert_ne!(local.curve, curve);
    assert_eq!(local.parameter_range.endpoints(), [-7.0, -3.0]);
    let original = brep.curves.iter().find(|row| row.id == curve).unwrap();
    let reversed = brep
        .curves
        .iter()
        .find(|row| row.id == local.curve)
        .unwrap();
    let mut geometry = reversed.geometry.clone();
    let cadmpeg_ir::geometry::CurveGeometry::Solved(shape) = &mut geometry else {
        panic!("solved carrier expected")
    };
    shape.reverse_parameterization().unwrap();
    assert_eq!(geometry, original.geometry);
}

#[test]
fn the_second_side_runs_against_an_interval_that_only_the_pcurve_states() {
    use cadmpeg_ir::geometry::pcurve::{LinePcurve, Pcurve, PcurveGeometry, PcurveMetadata};
    use cadmpeg_ir::ids::{CoedgeId, PcurveId};
    use cadmpeg_ir::scalar::FiniteVector;
    use cadmpeg_ir::topology::PcurveUse;

    for (sense, expected) in [(Sense::Forward, [5.0, 2.0]), (Sense::Reversed, [2.0, 5.0])] {
        let mut brep = decode("single", DecodePurpose::Model);
        let face = brep
            .faces
            .iter()
            .find(|face| face.id.as_str().ends_with(":entity#7"))
            .unwrap();
        let owner = face.loops.stated().next().unwrap().clone();
        let face = face.id.clone();
        brep.face_sidedness
            .iter_mut()
            .find(|row| row.face == face)
            .unwrap()
            .containment = Some(FaceContainment::In);
        let pcurve = PcurveId::mint("f3d:brep:pcurve#1").unwrap();
        brep.pcurves.push(Pcurve {
            id: pcurve.clone(),
            geometry: PcurveGeometry::Line(LinePcurve::U_AXIS),
            metadata: PcurveMetadata::general(None, FiniteVector::new([2.0, 5.0]), None),
        });
        let coedge = brep
            .coedges
            .iter_mut()
            .find(|coedge| coedge.owner_loop == owner)
            .unwrap();
        coedge.sense = sense;
        coedge.pcurves = vec![PcurveUse::new(pcurve.clone())];
        let source = coedge.id.clone();
        super::state_opposite_sides(&mut brep, crate::asm_format!("f3d"));
        let find = |id: &CoedgeId| brep.coedges.iter().find(|coedge| coedge.id == *id).unwrap();
        let stored = find(&source);
        assert!(stored.pcurves[0].parameter_range.is_none());
        let second = find(&stored.radial_next);
        assert_eq!(second.sense, sense.reversed());
        let [use_] = second.pcurves.as_slice() else {
            panic!("one pcurve use expected")
        };
        assert_eq!(use_.pcurve, pcurve);
        assert_eq!(use_.parameter_range.unwrap().endpoints(), expected);
    }
}
