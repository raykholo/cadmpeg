// SPDX-License-Identifier: Apache-2.0

use std::collections::BTreeMap;

use cadmpeg_core::decode::{DecodeArena, DecodeContext, DecodePolicy, View};
use cadmpeg_ir::ids::{FaceId, SurfaceId};

use super::{
    color_rows, element_rows, field, plan, triple, Channel, ColorRow, ElementRow, Field, Plan,
    COLOR_TABLE, ELEMENT_COLORS,
};
use crate::test_support::appearance::{color_table, element_colors, BLUE, RED};

const CHANNEL_TOLERANCE: f64 = 1.0e-12;

fn read_colors(bytes: &[u8]) -> Option<Vec<ColorRow>> {
    let arena = DecodeArena::new();
    let policy = DecodePolicy::service();
    let (ctx, _) = DecodeContext::from_root_bytes(&[], &arena, &policy).expect("empty root");
    match field(View::over_retained(bytes), COLOR_TABLE) {
        Field::Rows(table) => color_rows(&ctx, table).expect("within limits"),
        Field::Absent | Field::Null | Field::Unread => None,
    }
}

fn read_elements(bytes: &[u8]) -> Option<Vec<ElementRow>> {
    let arena = DecodeArena::new();
    let policy = DecodePolicy::service();
    let (ctx, _) = DecodeContext::from_root_bytes(&[], &arena, &policy).expect("empty root");
    match field(View::over_retained(bytes), ELEMENT_COLORS) {
        Field::Rows(table) => element_rows(&ctx, table).expect("within limits"),
        Field::Absent | Field::Null | Field::Unread => None,
    }
}

fn assert_color(row: &ColorRow, expected: [f64; 3], expected_inferred: bool) {
    let (channels, inferred) = row.color().expect("a color");
    for (channel, expected) in channels.into_iter().zip(expected) {
        assert!((channel - expected).abs() <= CHANNEL_TOLERANCE);
    }
    assert_eq!(inferred, expected_inferred);
}

#[test]
fn color_rows_read_the_labelled_row_and_each_later_row() {
    let rows = read_colors(&color_table(&[RED, BLUE, RED])).expect("three rows");
    assert_eq!(rows.len(), 3);
    for row in [&rows[0], &rows[2]] {
        assert_color(row, [0.85, 0.55, 0.55], false);
    }
    assert_color(&rows[1], [0.0, 0.25, 1.0], true);
    for row in &rows {
        assert!(row.components_stated());
        let transmission = row.components[super::TRANSMISSION].expect("transmission");
        assert!(transmission.abs() <= CHANNEL_TOLERANCE);
    }
}

#[test]
fn color_table_of_another_form_is_unread() {
    let table = color_table(&[RED, BLUE]);
    assert!(read_colors(&table[..table.len() - 1]).is_none());
    let mut texture = table.clone();
    *texture.last_mut().expect("texture body") = 0xe3;
    assert!(read_colors(&texture).is_none());
    let mut repeated = table.clone();
    repeated.extend_from_slice(&table);
    assert!(read_colors(&repeated).is_none());
}

#[test]
fn channel_repeats_need_a_predecessor_and_fit_the_triple() {
    let read = |bytes: &[u8]| triple(&mut View::over_retained(bytes));
    assert_eq!(read(b"\x0f\xe5"), Some([Channel::Stored(1.0); 3]));
    assert_eq!(
        read(b"\x18\x0f\xe4"),
        Some([
            Channel::Constant(0.0),
            Channel::Stored(1.0),
            Channel::Stored(1.0)
        ])
    );
    assert_eq!(read(b"\xe5"), None);
    assert_eq!(read(b"\x0f\x0f\xe5"), None);
    assert_eq!(read(b"\x0f\x0f"), None);
    // `10` is minus one in the lane, which is no channel value.
    assert_eq!(
        read(b"\x10\x0f\x0f").map(|channels| channels[0]),
        Some(Channel::Unread)
    );
}

#[test]
fn black_needs_one_stored_channel() {
    let row = |rgb| ColorRow {
        offset: 0,
        rgb,
        components: [None; 6],
    };
    assert_eq!(row([Channel::Constant(0.0); 3]).color(), None);
    assert_eq!(
        row([Channel::Stored(0.0); 3]).color(),
        Some(([0.0; 3], false))
    );
    assert_eq!(
        row([Channel::Stored(1.0), Channel::Unread, Channel::Stored(1.0)]).color(),
        None
    );
}

#[test]
fn element_rows_read_ids_and_ordered_side_slots() {
    let bytes = element_colors(&[(2906, b"\x00\xf6"), (7, b"\xe4\x02"), (2945, b"\xf6\x01")]);
    let rows = read_elements(&bytes).expect("three rows");
    let stated: Vec<_> = rows.iter().map(|row| (row.element, row.colors)).collect();
    assert_eq!(
        stated,
        [
            (2906, [Some(0), None]),
            (7, [Some(1), Some(2)]),
            (2945, [None, Some(1)]),
        ]
    );
}

#[test]
fn element_row_with_a_surface_property_is_unread() {
    let mut bytes = element_colors(&[(1, b"\x00\xf6"), (2, b"\x00\xf6")]);
    *bytes.last_mut().expect("second property") = 0xe3;
    assert!(read_elements(&bytes).is_none());
}

#[test]
fn a_null_or_absent_table_states_nothing() {
    assert!(matches!(
        field(View::over_retained(b""), ELEMENT_COLORS),
        Field::Absent
    ));
    let null = [ELEMENT_COLORS, b"\xe1"].concat();
    assert!(matches!(
        field(View::over_retained(&null), ELEMENT_COLORS),
        Field::Null
    ));
}

/// The plan of `elements` over surfaces 1 to 3, where surface 3 has two
/// faces, with a red row and an unread row.
fn planned(elements: &[(u32, [Option<u32>; 2])]) -> Plan {
    let surfaces = [1, 2, 3].map(|id| {
        crate::identity::compose_checked::<SurfaceId>(&crate::identity::VISIBGEOM_SURFACE, id)
            .expect("surface id")
    });
    let faces = ["1", "2", "3:region:8:0", "3:region:9:0"].map(|key| {
        crate::identity::compose_checked::<FaceId>(&crate::identity::VISIBGEOM_FACE, key)
            .expect("face id")
    });
    let index = BTreeMap::from([
        (&surfaces[0], vec![&faces[0]]),
        (&surfaces[1], vec![&faces[1]]),
        (&surfaces[2], vec![&faces[2], &faces[3]]),
    ]);
    let colors = [
        [
            Channel::Stored(1.0),
            Channel::Stored(0.0),
            Channel::Stored(0.0),
        ],
        [Channel::Unread; 3],
    ]
    .map(|rgb| ColorRow {
        offset: 0,
        rgb,
        components: [Some(0.0); 6],
    });
    let rows: Vec<_> = elements
        .iter()
        .map(|(element, colors)| ElementRow {
            offset: 0,
            element: *element,
            colors: *colors,
        })
        .collect();
    plan(&rows, &colors, &index).expect("plan")
}

#[test]
fn equal_side_slots_color_a_face_and_one_slot_is_reported() {
    let plan = planned(&[(1, [Some(0), Some(0)]), (2, [Some(0), None])]);
    let colored: Vec<_> = plan.faces.iter().map(|face| face.element).collect();
    assert_eq!(colored, [1, 2]);
    assert_eq!(plan.one_sided, [2]);
    assert!(plan.conflicting.is_empty());
}

#[test]
fn a_surface_with_several_faces_colors_each_of_them() {
    let plan = planned(&[(3, [None, Some(0)])]);
    assert_eq!(plan.faces.len(), 1);
    assert_eq!(plan.faces[0].faces.len(), 2);
    assert_eq!(plan.split, [3]);
}

#[test]
fn records_without_one_readable_color_color_no_face() {
    let plan = planned(&[
        (1, [Some(0), Some(1)]),
        (2, [Some(1), None]),
        (3, [Some(2), None]),
        (9, [Some(0), None]),
    ]);
    assert!(plan.faces.is_empty());
    assert_eq!(plan.conflicting, [1]);
    assert_eq!(plan.unresolved, [2]);
    assert_eq!(plan.invalid, [3]);
    assert_eq!(plan.unmatched, [9]);
}

#[test]
fn repeated_records_of_one_element_must_agree() {
    let agreed = planned(&[(1, [Some(0), None]), (1, [Some(0), None])]);
    assert_eq!(agreed.faces.len(), 1);
    let differ = planned(&[(1, [Some(0), None]), (1, [Some(1), None])]);
    assert!(differ.faces.is_empty());
    assert_eq!(differ.conflicting, [1]);
}

#[test]
fn undefined_side_slots_state_no_color_and_no_loss() {
    let plan = planned(&[(1, [None, None])]);
    assert!(plan.faces.is_empty());
    assert!(plan.conflicting.is_empty() && plan.unmatched.is_empty());
}
