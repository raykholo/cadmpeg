// SPDX-License-Identifier: Apache-2.0
//! A double pyramid over a twelve-sided ring, closed and with missing faces.

use cadmpeg_ir::topology::BodyKind;

use super::Gap;
use crate::brep::{AsmBrep, DecodePurpose};
use crate::test_support::polyhedron::{decode_text, sat_text, with_token};

const RING: [[i32; 3]; 12] = [
    [20, 0, 0],
    [17, 10, 0],
    [10, 17, 0],
    [0, 20, 0],
    [-10, 17, 0],
    [-17, 10, 0],
    [-20, 0, 0],
    [-17, -10, 0],
    [-10, -17, 0],
    [0, -20, 0],
    [10, -17, 0],
    [17, -10, 0],
];

/// The double pyramid without `missing` of the upper faces, no two of them
/// adjacent.
fn pyramid(missing: usize, sides: &'static str) -> AsmBrep {
    decode_text(&pyramid_text(missing, |_| sides), DecodePurpose::Model)
}

fn pyramid_text(missing: usize, sides: impl Fn(usize) -> &'static str) -> String {
    let mut points = RING.to_vec();
    points.extend([[0, 0, 30], [0, 0, -30]]);
    let mut faces = Vec::new();
    for at in 0..RING.len() {
        let next = (at + 1) % RING.len();
        faces.push([at, next, 12]);
        faces.push([next, at, 13]);
    }
    let mut at = 0..faces.len();
    faces.retain(|_| at.next().is_none_or(|at| at % 4 != 0 || at / 4 >= missing));
    sat_text(&points, &faces, sides)
}

#[test]
fn a_solid_with_one_face_missing_is_named_with_its_open_edges() {
    let brep = pyramid(1, "single");
    assert_eq!(brep.bodies[0].kind, BodyKind::Sheet);
    let [open] = brep.nearly_closed_bodies.as_slice() else {
        panic!("{:?}", brep.nearly_closed_bodies)
    };
    assert_eq!(open.body, brep.bodies[0].id);
    assert_eq!((open.faces, open.open_edges, open.edges), (23, 3, 36));
    assert_eq!((open.one_sided_inner_faces, open.gap), (0, Gap::Stored));
}

#[test]
fn a_double_sided_face_does_not_hide_an_open_body() {
    let text = pyramid_text(1, |face| if face == 5 { "double out" } else { "single" });
    let brep = decode_text(&text, DecodePurpose::Model);
    let [open] = brep.nearly_closed_bodies.as_slice() else {
        panic!("{:?}", brep.nearly_closed_bodies)
    };
    assert_eq!((open.faces, open.open_edges), (23, 3));
    assert_eq!(open.gap, Gap::Stored);
}

#[test]
fn a_face_that_the_decode_leaves_out_is_told_from_one_the_source_lacks() {
    let text = with_token(&pyramid_text(0, |_| "single"), 3, 8, "$9999");
    for purpose in [DecodePurpose::Model, DecodePurpose::Neutral] {
        let brep = decode_text(&text, purpose);
        let [open] = brep.nearly_closed_bodies.as_slice() else {
            panic!("{:?}", brep.nearly_closed_bodies)
        };
        assert_eq!((open.faces, open.open_edges), (23, 3));
        assert_eq!(open.gap, Gap::LeftOut);
    }
}

#[test]
fn a_closed_body_and_a_sheet_are_not_named() {
    let closed = pyramid(0, "single");
    assert_eq!(closed.bodies[0].kind, BodyKind::Solid);
    assert!(closed.nearly_closed_bodies.is_empty());
    let wide = pyramid(6, "single");
    assert_eq!(wide.bodies[0].kind, BodyKind::Sheet);
    assert!(wide.nearly_closed_bodies.is_empty());
    let stated = pyramid(1, "double out");
    assert_eq!(stated.bodies[0].kind, BodyKind::Sheet);
    assert!(stated.nearly_closed_bodies.is_empty());
}

#[test]
fn unit_gaps_request_the_complete_state_and_the_state_names_the_body() {
    use crate::brep::incremental::{
        AsmIncrementalEngine, AsmSlotChange, AsmStepError, AsmStepInput, SlotRecord,
    };
    use std::sync::Arc;
    let text = pyramid_text(1, |_| "single");
    crate::test_support::with_service_context(text.as_bytes(), |ctx| {
        let records = crate::sat::parse(ctx, text.as_bytes()).unwrap().records;
        let table = crate::nurbs::toks::SubtypeTable::from_records(&records);
        let mut engine = AsmIncrementalEngine::new(crate::asm_format!("f3d"), None);
        let result = engine.apply_step(
            ctx,
            &AsmStepInput {
                changes: records
                    .iter()
                    .map(|record| AsmSlotChange::Upsert {
                        slot: i64::try_from(record.index).unwrap(),
                        record: SlotRecord::from_record(Arc::new(record.clone())),
                    })
                    .collect(),
                bulletin_duplicates: Vec::new(),
                bytes: text.as_bytes(),
                header: None,
                token_table: &table,
                shared: None,
                stream: "stream",
                subtype_defs_mutated: false,
                force_whole_decode: None,
            },
            1,
        );
        assert!(matches!(
            result,
            Err(AsmStepError::Codec(
                cadmpeg_core::CodecError::NotImplemented(_)
            ))
        ));
        let carriers = crate::brep::carriers::StreamCarriers::new(&table);
        let state = crate::brep::decode_with_carriers(
            ctx,
            &records,
            text.as_bytes(),
            None,
            &carriers,
            "stream",
            crate::asm_format!("f3d"),
        )
        .unwrap();
        let [gap] = state.nearly_closed_bodies.as_slice() else {
            panic!("one gap expected")
        };
        assert_eq!(gap.body, state.bodies[0].id);
        assert_eq!((gap.open_edges, gap.edges, gap.gap), (3, 36, Gap::Stored));
    })
    .unwrap();
}

#[test]
fn each_body_gap_survives_qualification_and_append() {
    let text = pyramid_text(1, |_| "single");
    crate::test_support::with_service_context(text.as_bytes(), |ctx| {
        let first =
            crate::brep::identity_rewrite::Qualifier::new(crate::asm_format!("f3d"), "first")
                .qualify(ctx, pyramid(1, "single"))
                .unwrap();
        let second =
            crate::brep::identity_rewrite::Qualifier::new(crate::asm_format!("f3d"), "second")
                .qualify(ctx, pyramid(1, "single"))
                .unwrap();
        let mut joined = first;
        joined.append(second);
        assert_eq!(joined.nearly_closed_bodies.len(), 2);
        assert_eq!(
            joined
                .nearly_closed_bodies
                .iter()
                .map(|gap| &gap.body)
                .collect::<Vec<_>>(),
            joined
                .bodies
                .iter()
                .map(|body| &body.id)
                .collect::<Vec<_>>()
        );
        assert_ne!(
            joined.nearly_closed_bodies[0].body,
            joined.nearly_closed_bodies[1].body
        );
        let gaps = joined
            .losses()
            .into_iter()
            .filter(|loss| matches!(loss, crate::brep::loss::AsmLoss::BodyGap(_)))
            .count();
        assert_eq!(gaps, 2);
    })
    .unwrap();
}
