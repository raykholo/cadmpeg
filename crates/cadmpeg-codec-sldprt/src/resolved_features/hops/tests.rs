// SPDX-License-Identifier: Apache-2.0

use super::selection_hops;
use crate::records::{
    FeatureInputLane, FeatureInputSurfaceSelection, FeatureInputSurfaceSelectionKind,
};
use crate::test_support::hops::Class::{Declared, Tag};
use crate::test_support::hops::{EdgeLane, Hop};

const SIDE: &str = "moFromSktEntSurfIdRep_c";
const END: &str = "moEndFaceSurfIdRep_c";
const FILLET: &str = "moFilletSurfIdRep_c";

/// The hops of each vector of `lane`, in stream order.
fn hops(
    lane: &FeatureInputLane,
    declared: &[&str],
    faces: &[&[u32]],
) -> Vec<Option<Vec<Vec<u32>>>> {
    let mut read = selection_hops(lane, declared.iter().copied(), faces.iter().copied()).hops;
    lane.edge_selections
        .iter()
        .map(|vector| read.remove(&vector.offset))
        .collect()
}

fn lane(vectors: &[&[Option<Hop<'_>>]]) -> FeatureInputLane {
    let mut lane = EdgeLane::new();
    for hops in vectors {
        lane.vector("record", None, &[1], hops);
    }
    lane.lane()
}

/// The lane whose one vector, of a face, holds `hops`.
fn face_lane(hops: &[Option<Hop<'_>>]) -> FeatureInputLane {
    let mut lane = lane(&[hops]);
    let vector = lane.edge_selections.remove(0);
    lane.surface_selections = vec![FeatureInputSurfaceSelection {
        id: vector.id,
        parent: vector.parent,
        ordinal: vector.ordinal,
        offset: vector.offset,
        selector: 0,
        kind: FeatureInputSurfaceSelectionKind::Component,
        object_name_ref: vector.object_name_ref,
        feature_ref: vector.feature_ref,
        producer_feature_refs: Vec::new(),
        terminal_feature_ref: None,
        components: Vec::new(),
    }];
    lane
}

#[test]
fn a_hop_is_the_list_of_the_face_it_names() {
    let lane = lane(&[&[
        Some((Declared(SIDE), [9, 100], &[4])),
        Some((Declared(END), [9, 100], &[1, 0])),
    ]]);
    assert_eq!(
        hops(&lane, &[], &[]),
        [Some(vec![
            vec![74, 9, 100, 0, 4],
            vec![40, 9, 100, 0, 1, 0]
        ])]
    );
}

#[test]
fn a_tag_names_the_one_class_the_declaration_order_gives_it() {
    let vectors: [&[Option<Hop<'_>>]; 2] = [
        &[
            Some((Declared(SIDE), [9, 100], &[4])),
            Some((Declared(END), [9, 100], &[1, 0])),
        ],
        &[
            Some((Tag(0x150), [9, 100], &[0, 0])),
            Some((Tag(0x140), [9, 100], &[2])),
        ],
    ];
    assert_eq!(
        hops(&lane(&vectors), &[], &[])[1],
        Some(vec![vec![40, 9, 100, 0, 0, 0], vec![74, 9, 100, 0, 2]])
    );
    // A class that `Config-N` declares precedes both, so one of the tags can
    // name it.
    assert_eq!(hops(&lane(&vectors), &[FILLET], &[])[1], None);
}

#[test]
fn a_face_with_the_words_of_a_hop_names_its_class() {
    let lane = lane(&[&[
        Some((Tag(0x140), [9, 100], &[2])),
        Some((Tag(0x150), [9, 100], &[0, 0])),
    ]]);
    let declared = [SIDE, FILLET, END];
    assert_eq!(hops(&lane, &declared, &[]), [None]);
    let side: &[u32] = &[74, 9, 100, 0, 2];
    let end: &[u32] = &[40, 9, 100, 0, 0, 0];
    assert_eq!(
        hops(&lane, &declared, &[side, end]),
        [Some(vec![side.to_vec(), end.to_vec()])]
    );
    // The first tag names the class before that of the second, so the join
    // of the second leaves it two classes.
    assert_eq!(hops(&lane, &declared, &[end]), [None]);
    // A face of another time stamp names no class.
    assert_eq!(hops(&lane, &declared, &[&[74, 9, 101, 0, 2], end]), [None]);
}

#[test]
fn faces_that_a_hop_equals_in_two_classes_limit_its_tag_to_those_classes() {
    // The end face's words begin with the one word of a side face, so its
    // hop equals the lists of both classes. The other tag is a side face by
    // its join alone, and the end-face tag precedes it.
    let vectors: [&[Option<Hop<'_>>]; 2] = [
        &[
            Some((Declared(END), [9, 100], &[1, 0])),
            Some((Declared(SIDE), [9, 100], &[4])),
        ],
        &[
            Some((Tag(0x118), [9, 100], &[1, 0])),
            Some((Tag(0x11b), [9, 100], &[4])),
        ],
    ];
    let end: &[u32] = &[40, 9, 100, 0, 1, 0];
    let side: &[u32] = &[74, 9, 100, 0, 4];
    let first: &[u32] = &[74, 9, 100, 0, 1];
    assert_eq!(
        hops(&lane(&vectors), &[FILLET], &[end, side, first])[1],
        Some(vec![end.to_vec(), side.to_vec()])
    );
    // A class that no list of the tag's hops has is not its class: with the
    // end face gone, the hop equals the side face alone, and both tags then
    // name the side class, which only one of them can have.
    assert_eq!(hops(&lane(&vectors), &[FILLET], &[side, first])[1], None);
}

#[test]
fn faces_that_give_a_tag_two_classes_name_none() {
    let lane = lane(&[&[Some((Tag(0x140), [9, 100], &[2]))]]);
    assert_eq!(
        hops(
            &lane,
            &[SIDE, FILLET],
            &[&[74, 9, 100, 0, 2], &[72, 9, 100, 0, 2]]
        ),
        [None]
    );
}

#[test]
fn a_class_declared_after_the_first_use_of_a_tag_is_not_its_class() {
    let mut lane = EdgeLane::new();
    lane.vector("record", None, &[1], &[Some((Tag(0x140), [9, 100], &[2]))])
        .declare(FILLET);
    assert_eq!(
        hops(&lane.lane(), &[SIDE], &[]),
        [Some(vec![vec![74, 9, 100, 0, 2]])]
    );
}

#[test]
fn a_vector_with_a_null_or_a_wrapping_hop_is_not_read() {
    let side = Some((Declared(SIDE), [9, 100], &[4][..]));
    let wrapping = Some((Declared("moMirPatternSurfIdRep_c"), [9, 100], &[][..]));
    assert_eq!(hops(&lane(&[&[side, None]]), &[], &[]), [None]);
    assert_eq!(hops(&lane(&[&[wrapping, side]]), &[], &[]), [None]);
}

#[test]
fn a_vector_that_its_hops_do_not_fill_is_not_read() {
    let lane = lane(&[&[
        Some((Declared(SIDE), [9, 100], &[4, 1])),
        Some((Declared(END), [9, 100], &[1, 0])),
    ]]);
    assert_eq!(hops(&lane, &[], &[]), [None]);
}

#[test]
fn the_first_hop_of_a_face_is_the_face() {
    let side = Some((Declared(SIDE), [9, 100], &[4][..]));
    let wrapping = Some((Declared("moMirPatternSurfIdRep_c"), [9, 100], &[][..]));
    let face = |hops: &[Option<Hop<'_>>]| {
        let lane = face_lane(hops);
        let offset = lane.surface_selections[0].offset;
        selection_hops(&lane, std::iter::empty(), std::iter::empty())
            .hops
            .remove(&offset)
    };
    for beside in [side, wrapping, None] {
        assert_eq!(face(&[side, beside]), Some(vec![vec![74, 9, 100, 0, 4]]));
    }
    assert_eq!(face(&[wrapping, side]), None);
    assert_eq!(face(&[None, side]), None);
}

#[test]
fn declaration_order_survives_an_impossible_candidate_join() {
    let third = "moFromSktEnt3IntSurfIdRep_c";
    let lane = lane(&[
        &[Some((Tag(0x140), [9, 100], &[2]))],
        &[Some((Tag(0x150), [9, 100], &[2, 0]))],
        &[Some((Tag(0x160), [9, 100], &[2, 0, 3]))],
    ]);
    let faces: &[&[u32]] = &[&[74, 9, 100, 0, 2], &[40, 9, 100, 0, 2, 0]];
    let read = selection_hops(&lane, [SIDE, END, third].into_iter(), faces.iter().copied());
    assert_eq!(read.contradicted, [0x160]);
    assert_eq!(read.classes.get(&0x140), Some(&SIDE));
    assert_eq!(read.classes.get(&0x150), Some(&END));
    assert_eq!(read.classes.get(&0x160), None);
    let read = read.hops;
    let expected = [
        vec![74, 9, 100, 0, 2],
        vec![40, 9, 100, 0, 2, 0],
        vec![83, 9, 100, 0, 2, 0, 3],
    ];
    for (vector, list) in lane.edge_selections.iter().zip(expected) {
        assert_eq!(read.get(&vector.offset), Some(&vec![list]));
    }
}

#[test]
fn face_id_list_builds_persistent_words_and_checks_own_width() {
    assert_eq!(
        super::face_id_list("moSurfaceIdRep_c", 47, 0x6523_4178, &[]),
        Some(vec![36, 47, 0x6523_4178, 0])
    );
    assert_eq!(
        super::face_id_list("moSimpleSurfIdRep_c", 20, 0x520f_b216, &[16, 0, 0, 0]),
        Some(vec![77, 20, 0x520f_b216, 0, 16])
    );
    assert_eq!(
        super::face_id_list("moSimpleSurfIdRep_c", 20, 0x520f_b216, &[]),
        None
    );
    assert_eq!(super::face_id_list("moUnknown_c", 20, 1, &[]), None);
}

#[test]
fn a_wrapper_list_holds_its_own_words_before_the_wrapped_list() {
    let inner = [36, 47, 5, 0];
    let list = |class, words: &[u32]| super::wrapper_list(class, 20, 9, words, &inner);
    let copy = |head: &[u32]| Some([head, &inner].concat());
    assert_eq!(list("moShellSurfIdRep_c", &[]), copy(&[65, 20, 9, 0]));
    // A word that the lane leaves out is zero, and a zero word past the own words is none.
    let short = list("moCirPatternSurfIdRep2_c", &[3]);
    assert_eq!(short, copy(&[124, 20, 9, 0, 3, 0]));
    let long = list("moCirPatternSurfIdRep_c", &[3, 0]);
    assert_eq!(long, copy(&[52, 20, 9, 0, 3]));
    assert_eq!(list("moCirPatternSurfIdRep_c", &[3, 1]), None);
    assert_eq!(list("moDerivedSurfIdRep_c", &[1]), None);
}

#[test]
fn inline_fr_declaration_and_extra_surface_offsets_resolve_hops() {
    let mut lane = EdgeLane::new().lane();
    let mut payload = Vec::new();
    let marker = payload.len() + 20;
    payload.extend_from_slice(&[1, 0, 0, 0, 0, 0, 0, 0, 1, 0, 0, 0, 0, 2, 0, 0, 0, 0, 0, 0]);
    payload.extend_from_slice(&crate::layout::identity_reference_header::MARKER_VALUE);
    payload.extend_from_slice(&[0, 0]);
    let hop_class = b"moSimpleSurfIdRep_c";
    let hop_class_off = u64::try_from(payload.len()).unwrap();
    payload.extend_from_slice(&[0xff, 0xff, 0x01, 0x00]);
    payload.extend_from_slice(&u16::try_from(hop_class.len()).unwrap().to_le_bytes());
    payload.extend_from_slice(hop_class);
    payload.extend_from_slice(&[0, 0]);
    payload.extend_from_slice(&[0xff, 0xff, 0x01, 0x00, 0x06, 0x00]);
    payload.extend_from_slice(b"moFR_c");
    payload.extend_from_slice(&290_u16.to_le_bytes());
    payload.extend_from_slice(&55_u32.to_le_bytes());
    payload.extend_from_slice(&0x520f_b216_u32.to_le_bytes());
    payload.extend_from_slice(&9_u32.to_le_bytes());
    lane.native_payload = payload.into();
    lane.classes.push(crate::records::FeatureInputClass {
        id: "cls-hop".into(),
        parent: lane.id.clone(),
        ordinal: 0,
        offset: hop_class_off,
        name: "moSimpleSurfIdRep_c".into(),
    });
    let offset = u64::try_from(marker).unwrap();
    let faces: &[&[u32]] = &[&[77, 55, 0x520f_b216, 0, 9]];
    let read =
        super::selection_hops_with(&lane, std::iter::empty(), faces.iter().copied(), &[offset]);
    assert_eq!(
        read.hops.get(&offset),
        Some(&vec![vec![77, 55, 0x520f_b216, 0, 9]])
    );
}

#[test]
fn a_class_with_more_words_than_a_hop_of_the_tag_holds_is_not_its_class() {
    // The last side-face hop is followed by the vector's zero trailer, so its
    // id and the trailer equal the words of an end face. The other hop of
    // the tag holds one word before the next hop, which an end face cannot.
    let vectors: [&[Option<Hop<'_>>]; 2] = [
        &[
            Some((Declared(END), [9, 100], &[1, 0])),
            Some((Declared(SIDE), [9, 100], &[4])),
        ],
        &[
            Some((Tag(0x118), [9, 100], &[0, 0])),
            Some((Tag(0x11b), [9, 100], &[2])),
            Some((Tag(0x11b), [9, 100], &[1])),
        ],
    ];
    let end: &[u32] = &[40, 9, 100, 0, 1, 0];
    assert_eq!(
        hops(&lane(&vectors), &[], &[end])[1],
        Some(vec![
            vec![40, 9, 100, 0, 0, 0],
            vec![74, 9, 100, 0, 2],
            vec![74, 9, 100, 0, 1],
        ])
    );
}

#[test]
fn tags_that_join_only_the_same_class_take_their_declaration_order() {
    // The end-face hop's first word equals the one word of a side face, and
    // no end face of its words survives, so both tags join the side class.
    // One class takes one tag, so the declarations pair them.
    let vectors: [&[Option<Hop<'_>>]; 2] = [
        &[
            Some((Declared(END), [9, 100], &[1, 0])),
            Some((Declared(SIDE), [9, 100], &[4])),
        ],
        &[
            Some((Tag(0x118), [9, 100], &[1, 100_000])),
            Some((Tag(0x11b), [9, 100], &[11])),
        ],
    ];
    let first: &[u32] = &[74, 9, 100, 0, 1];
    let side: &[u32] = &[74, 9, 100, 0, 11];
    assert_eq!(
        hops(&lane(&vectors), &[], &[first, side])[1],
        Some(vec![vec![40, 9, 100, 0, 1, 100_000], side.to_vec()])
    );
}

/// The own-word counts of the classes the table holds, and none for a class
/// that wraps another hop.
#[test]
fn own_words_states_the_count_of_a_class_that_wraps_nothing() {
    assert_eq!(super::own_words(SIDE), Some(1));
    assert_eq!(super::own_words(END), Some(2));
    assert_eq!(super::own_words("moMirPatternSurfIdRep_c"), None);
}

/// A run of `FACE_ID_2001` lists ends at the first word that no class of
/// established own-word count delimits: `face_list_prefix` keeps the lists
/// before it, and `face_lists` states the run only when they fill it.
#[test]
fn a_face_list_prefix_ends_at_a_class_whose_own_words_the_table_does_not_hold() {
    let side: &[i64] = &[74, 9, 100, 0, 4];
    let end: &[i64] = &[40, 9, 100, 0, 1, 0];
    let wrapping: &[i64] = &[59, 9, 100, 0, 7, 8];
    let known = [side, end].concat();
    let with_wrapping = [side, end, wrapping].concat();
    let prefix = super::face_list_prefix(&with_wrapping);
    assert_eq!(prefix, vec![side, end]);
    assert_eq!(super::face_list_prefix(&known), vec![side, end]);
    assert_eq!(super::face_lists(&known), Some(vec![side, end]));
    assert_eq!(super::face_lists(&with_wrapping), None);
}

/// What the reference vectors of `lane` at `markers` name in a file of `version`.
fn operands(
    lane: &EdgeLane,
    markers: &[u64],
    version: Option<u32>,
) -> std::collections::HashMap<u64, super::OperandHops> {
    super::operand_hops(
        &lane.lane(),
        std::iter::empty(),
        std::iter::empty(),
        markers,
        version,
    )
}

#[test]
fn a_listed_operand_names_its_face_and_the_one_producer_of_its_hops() {
    const OWN: &[u32] = &[4];
    let hop = |producer| Some((Declared(SIDE), [producer, 100], OWN));
    for (hops, producer) in [
        (vec![hop(9)], Some(9)),
        (vec![hop(9), hop(9)], Some(9)),
        (vec![hop(9), None, None], Some(9)),
        (vec![hop(9), hop(8)], None),
    ] {
        let mut lane = EdgeLane::new();
        let marker = lane.face_operand(&hops);
        let read = operands(&lane, &[marker], None);
        let expected = super::OperandHops {
            face: Some(vec![74, 9, 100, 0, 4]),
            producer,
        };
        assert_eq!(read.get(&marker), Some(&expected));
    }
}

/// The first reference of a stream to a document writes the document in place, and the bytes
/// after its configuration name go by the version of the file.
#[test]
fn a_first_hop_can_write_its_document_in_place() {
    use crate::layout::identity_reference_header::MARKER_VALUE;

    fn text(lane: &mut EdgeLane, text: &str) {
        lane.append_bytes(&[0xff, 0xfe, 0xff, u8::try_from(text.len()).unwrap()]);
        for unit in text.encode_utf16() {
            lane.append_bytes(&unit.to_le_bytes());
        }
    }
    let read = |tail: usize, version| {
        let mut lane = EdgeLane::new();
        lane.append_words(&[1, 0, 1, 0x0204, 7]);
        let marker = u64::try_from(lane.stream_len()).unwrap();
        lane.append_bytes(&MARKER_VALUE)
            .append_bytes(&[0; 2])
            .declare(SIDE)
            .append_bytes(&[0, 0, 0x23, 0x81]);
        // The document: its class, two handles, the form, five bytes, and its texts.
        lane.append_bytes(&[0x31, 0x81, 0x32, 0x81]);
        text(&mut lane, "a");
        lane.append_bytes(&[5, 0, 2, 0]).append_bytes(&[0; 5]);
        text(&mut lane, "part");
        lane.append_bytes(&[0; 17]);
        text(&mut lane, "Default");
        lane.append_bytes(&vec![0; tail])
            .append_words(&[9, 100, 4, 0, 0]);
        operands(&lane, &[marker], version).remove(&marker)
    };
    let expected = Some(super::OperandHops {
        face: Some(vec![74, 9, 100, 0, 4]),
        producer: Some(9),
    });
    assert_eq!(read(12, Some(16000)), expected);
    assert_eq!(read(16, Some(18000)), expected);
    assert_eq!(read(12, Some(8000)), None);
    assert_eq!(read(12, None), None);
}
