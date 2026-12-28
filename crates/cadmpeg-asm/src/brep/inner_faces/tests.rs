// SPDX-License-Identifier: Apache-2.0
//! Both sides of a face inside the material, on a tetrahedron with one
//! triangle that hangs on an edge.

use cadmpeg_ir::topology::{BodyKind, Sense};

use super::{is_opposite_face, one_sided_inner_faces};
use crate::brep::open_bodies::Gap;
use crate::brep::{AsmBrep, DecodePurpose};
use crate::test_support::polyhedron::{decode_text, sat_text, with_token};

const POINTS: [[i32; 3]; 5] = [[0, 0, 0], [10, 0, 0], [0, 10, 0], [0, 0, 10], [3, 2, 2]];
/// The tetrahedron's faces, then the triangle on the edge of points 0 and 1.
const FACES: [[usize; 3]; 5] = [[0, 2, 1], [0, 1, 3], [0, 3, 2], [1, 2, 3], [0, 1, 4]];

fn text(sides: &'static str) -> String {
    sat_text(
        &POINTS,
        &FACES,
        |face| if face == 4 { sides } else { "single" },
    )
}

fn decode(sides: &'static str, purpose: DecodePurpose) -> AsmBrep {
    decode_text(&text(sides), purpose)
}

#[test]
fn a_stored_state_states_both_sides_as_the_model_does() {
    use crate::brep::carriers::StreamCarriers;
    use crate::brep::units::{Source, StreamUnits, TableDelta};
    use crate::nurbs::toks::SubtypeTable;

    let model = decode("double in", DecodePurpose::Model);
    let text = text("double in");
    let state = crate::test_support::with_service_context(text.as_bytes(), |ctx| {
        let records = crate::sat::parse(ctx, text.as_bytes()).unwrap().records;
        let table = SubtypeTable::from_records(&records);
        let carriers = StreamCarriers::new(&table);
        let source = Source {
            bytes: text.as_bytes(),
            header: None,
            carriers: &carriers,
            stream: "stream",
            format: crate::asm_format!("f3d"),
        };
        let mut units = StreamUnits::new();
        let whole = units.decode(ctx, &records, source).unwrap();
        units.keep(whole.graph);
        // A second table with the hanging face in another revision: the unit
        // decodes again and its rows keep their order.
        let mut next = records.clone();
        next[7].offset += 1;
        let delta = TableDelta::Changed { slots: &[7] };
        let again = units.decode_delta(ctx, &next, delta, source).unwrap();
        let whole = StreamUnits::new().decode(ctx, &records, source).unwrap();
        [whole.graph, again.graph]
    })
    .unwrap();
    for state in state {
        assert_eq!(state.bodies[0].kind, BodyKind::Solid);
        assert_eq!(state.faces, model.faces);
        assert_eq!(state.loops, model.loops);
        assert_eq!(state.coedges, model.coedges);
        assert!(one_sided_inner_faces(&state).is_empty());
    }
}

#[test]
fn a_body_is_named_where_the_second_side_cannot_be_stated() {
    // Record 7 is the hanging face. Its token 5 names its loop.
    let text = with_token(&text("double in"), 7, 5, "$-1");
    let brep = decode_text(&text, DecodePurpose::Model);
    assert!(brep.faces.iter().all(|face| !is_opposite_face(&face.id)));
    assert_eq!(one_sided_inner_faces(&brep), [&brep.bodies[0].id]);
    let [open] = brep.nearly_closed_bodies.as_slice() else {
        panic!("{:?}", brep.nearly_closed_bodies)
    };
    assert_eq!(open.body, brep.bodies[0].id);
    assert_eq!((open.one_sided_inner_faces, open.gap), (1, Gap::LeftOut));
}

#[test]
fn a_face_inside_the_material_bounds_it_from_both_sides() {
    for purpose in [DecodePurpose::Model, DecodePurpose::Neutral] {
        let brep = decode("double in", purpose);
        assert_eq!(brep.bodies[0].kind, BodyKind::Solid);
        assert_eq!(brep.faces.len(), 6);
        let sidedness = &brep.face_sidedness;
        assert!(sidedness.iter().all(|row| row.containment.is_none()));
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

        // Every edge has as many forward as reversed uses, and each radial
        // ring visits all uses of its edge.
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

        // The second side runs through the corners in the opposite order.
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
