// SPDX-License-Identifier: Apache-2.0

use std::io::Cursor;

use cadmpeg_ir::codec::{Codec, DecodeFailure, DecodeOptions};
use cadmpeg_ir::products::Storage;
use cadmpeg_ir::report::loss::LossKind;
use cadmpeg_ir::unknown::part::{record_undecoded_kind, record_unreadable_kind};
use cadmpeg_test_support::EditableDecodeResult;

use crate::loss::CreoLossCode;
use crate::test_support::{
    build_asm, build_asm_sections, build_asm_with, build_prt_raw, members_table, neu_asm_payload,
};
use crate::CreoCodec;

fn decode(bytes: Vec<u8>) -> EditableDecodeResult {
    EditableDecodeResult::from(
        CreoCodec
            .decode(&mut Cursor::new(bytes), &DecodeOptions::default())
            .expect("synthesized Creo assembly should decode"),
    )
}

/// The record each `record.unreadable` names, as its message's second token.
fn unreadable_records(result: &EditableDecodeResult) -> Vec<String> {
    result
        .report()
        .losses
        .iter()
        .filter(|loss| loss.code == record_unreadable_kind())
        .filter_map(|loss| loss.message.split_whitespace().nth(1).map(str::to_owned))
        .collect()
}

fn loss_messages(result: &EditableDecodeResult, code: CreoLossCode) -> Vec<String> {
    result
        .report()
        .losses
        .iter()
        .filter(|loss| loss.code == code.kind())
        .map(|loss| loss.message.clone())
        .collect()
}

#[test]
fn component_rows_place_external_children_under_the_root() {
    let result = decode(build_asm());
    let model = &result.ir().model;
    // The root and one external definition per distinct child file.
    assert_eq!(model.product_definitions.len(), 3);
    let root = model
        .product_definitions
        .iter()
        .find(|definition| definition.is_root())
        .expect("root definition");
    assert_eq!(root.label.as_deref(), Some("TOP_ASSY"));
    let placed = root
        .occurrences
        .iter()
        .enumerate()
        .map(|(ordinal, id)| {
            let occurrence = model
                .occurrences
                .iter()
                .find(|occurrence| &occurrence.id == id)
                .expect("owned occurrence");
            let prototype = model
                .product_definitions
                .iter()
                .find(|definition| definition.id == occurrence.prototype)
                .expect("prototype");
            let Storage::External(document) = &prototype.storage else {
                panic!("external prototype: {:?}", prototype.storage);
            };
            assert!(document.path.is_none());
            (
                ordinal,
                document
                    .object
                    .as_ref()
                    .expect("model name")
                    .as_str()
                    .to_owned(),
                occurrence.transform.unwrap().affine_rows(),
                occurrence.id.as_str().to_owned(),
            )
        })
        .collect::<Vec<_>>();
    assert_eq!(
        placed,
        [
            (
                0,
                "SUBASM".to_owned(),
                [
                    [1.0, 0.0, 0.0, 0.0],
                    [0.0, 1.0, 0.0, 0.0],
                    [0.0, 0.0, 1.0, 0.0]
                ],
                "creo:model:occurrence#member-42".to_owned(),
            ),
            (
                1,
                "BRACKET".to_owned(),
                [
                    [1.0, 0.0, 0.0, 340.0],
                    [0.0, 0.0, -1.0, 408.0],
                    [0.0, 1.0, 0.0, 0.0]
                ],
                "creo:model:occurrence#member-2575".to_owned(),
            ),
            (
                2,
                "BRACKET".to_owned(),
                [
                    [0.0, -1.0, 0.0, -355.0],
                    [1.0, 0.0, 0.0, 2.5],
                    [0.0, 0.0, 1.0, 619.0]
                ],
                "creo:model:occurrence#member-2576".to_owned(),
            ),
        ]
    );
    assert_eq!(
        loss_messages(&result, CreoLossCode::AssemblyComponentsExternal),
        [
            "3 component occurrence(s) reference 2 external model file(s); \
          the referenced files are not opened"
        ]
    );
    assert_eq!(
        loss_messages(&result, CreoLossCode::AssemblyConstraintsNotTransferred).len(),
        1
    );
    assert!(loss_messages(&result, CreoLossCode::AssemblyMemberTableIncomplete).is_empty());
    let validation = cadmpeg_ir::validate_neutral(result.ir()).expect("validate the neutral model");
    assert!(validation.is_ok(), "{validation:#?}");
}

#[test]
fn an_assembly_header_without_a_component_table_reports_the_drop() {
    let part = build_prt_raw(
        "test",
        &[("BasBasData", b"\xe0\x0amodel_name\0TOP_ASSY\0".to_vec())],
    );
    let header_end = part
        .iter()
        .position(|&byte| byte == b'\n')
        .expect("header line");
    let mut assembly = b"#UGC:2 ASSEMBLY 2562 2120".to_vec();
    assembly.extend_from_slice(&part[header_end..]);
    let result = decode(assembly);
    assert!(result.ir().model.occurrences.is_empty());
    assert_eq!(
        loss_messages(&result, CreoLossCode::AssemblyMemberTableUnread).len(),
        1
    );
    assert!(loss_messages(&result, CreoLossCode::AssemblyMemberTableIncomplete).is_empty());
    assert!(loss_messages(&result, CreoLossCode::AssemblyComponentsExternal).is_empty());
}

#[test]
fn a_pinned_decode_refuses_a_table_with_another_row_count() {
    let mut table = members_table();
    table[b"\xe0\x00members\0\xf1\xf8".len()] = 0x04;
    let result = decode(build_asm_with(table.clone()));
    assert_eq!(result.ir().model.occurrences.len(), 3);
    assert_eq!(
        loss_messages(&result, CreoLossCode::AssemblyMemberTableIncomplete).len(),
        1
    );
    let mut options = DecodeOptions::default();
    options.strictness.pinned = true;
    let failure = CreoCodec
        .decode(&mut Cursor::new(build_asm_with(table)), &options)
        .expect_err("a pinned decode refuses a table that breaks its row count");
    let DecodeFailure::StrictRejected { rejection } = &failure else {
        panic!("expected a strict rejection, got {failure:?}");
    };
    assert_eq!(
        rejection.loss().code,
        CreoLossCode::AssemblyMemberTableIncomplete.kind()
    );
}

#[test]
fn a_part_without_a_component_table_reports_no_assembly_loss() {
    let result = decode(build_prt_raw(
        "test",
        &[("BasBasData", b"\xe0\x0amodel_name\0PART_A\0".to_vec())],
    ));
    assert!(result
        .report()
        .losses
        .iter()
        .all(|loss| !loss.code.local_code().starts_with("assembly.")));
}

#[test]
fn the_golden_fixture_is_the_synthetic_assembly() {
    let fixture = std::fs::read(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/tests/golden/fixtures/assembly_member_table.prt"
    ))
    .expect("read the golden fixture");
    assert_eq!(fixture, build_asm());
}

/// Replace the first `from` in `bytes` with `to` (any lengths).
fn replace_bytes(bytes: &mut Vec<u8>, from: &[u8], to: &[u8]) {
    let at = bytes
        .windows(from.len())
        .position(|window| window == from)
        .expect("pattern in the component table");
    bytes.splice(at..at + from.len(), to.iter().copied());
}

/// Each placed occurrence of the root: its child model name and affine rows.
fn placements(result: &EditableDecodeResult) -> Vec<(Option<String>, [[f64; 4]; 3])> {
    let model = &result.ir().model;
    let root = model
        .product_definitions
        .iter()
        .find(|definition| definition.is_root())
        .expect("root definition");
    root.occurrences
        .iter()
        .map(|id| {
            let occurrence = model
                .occurrences
                .iter()
                .find(|occurrence| &occurrence.id == id)
                .expect("owned occurrence");
            let prototype = model
                .product_definitions
                .iter()
                .find(|definition| definition.id == occurrence.prototype)
                .expect("prototype");
            let child = match &prototype.storage {
                Storage::External(document) => document
                    .object
                    .as_ref()
                    .map(|name| name.as_str().to_owned()),
                other => panic!("external prototype: {other:?}"),
            };
            (
                child,
                occurrence.transform.expect("placed frame").affine_rows(),
            )
        })
        .collect()
}

#[test]
fn saved_rows_without_tha_ref_or_element_repeat_place_the_same_components() {
    // The saved form: no named `tha_ref`, no null reference in positional
    // rows, and the element repeat on a positional row instead of the first.
    let mut saved = members_table();
    replace_bytes(&mut saved, b"\xe0\x00tha_ref\0\xe1", b"");
    replace_bytes(&mut saved, b"\xf1\xf7\x44\xe3", b"\xe3");
    replace_bytes(&mut saved, b"BRACKET\0BRACKET\0\xe1", b"BRACKET\0BRACKET\0");
    replace_bytes(&mut saved, b"BRACKET\0BRACKET\0\xe1", b"BRACKET\0BRACKET\0");
    replace_bytes(
        &mut saved,
        b"\x2f\x79\x80\x18\xe3",
        b"\x2f\x79\x80\x18\xf1\xf7\x44\xe3",
    );
    let saved = decode(build_asm_with(saved));
    assert_eq!(saved.ir().model.occurrences.len(), 3);
    assert!(loss_messages(&saved, CreoLossCode::AssemblyMemberTableIncomplete).is_empty());
    assert_eq!(placements(&saved), placements(&decode(build_asm())));
}

fn replace_once(bytes: &mut [u8], from: &[u8], to: &[u8]) {
    assert_eq!(from.len(), to.len());
    let at = bytes
        .windows(from.len())
        .position(|window| window == from)
        .expect("pattern in the component table");
    bytes[at..at + to.len()].copy_from_slice(to);
}

#[test]
fn a_repeated_component_identifier_keeps_both_occurrences() {
    let mut table = members_table();
    replace_once(&mut table, b"\x8a\x10\x02", b"\x8a\x0f\x02");
    let result = decode(build_asm_with(table));
    let ids = result
        .ir()
        .model
        .occurrences
        .iter()
        .map(|occurrence| occurrence.id.as_str())
        .collect::<Vec<_>>();
    let [first, repeated, other] = ids[..] else {
        panic!("three occurrences: {ids:?}");
    };
    assert_eq!(first, "creo:model:occurrence#member-2575");
    assert!(
        repeated.starts_with("creo:model:occurrence#member-2575@"),
        "{ids:?}"
    );
    assert_eq!(other, "creo:model:occurrence#member-42");
}

#[test]
fn a_frame_that_is_not_rigid_drops_its_occurrence() {
    let mut table = members_table();
    replace_once(&mut table, b"\x18\x10\x18\x2d", b"\x18\x0f\x18\x2d");
    let result = decode(build_asm_with(table));
    // The root definition owns the two component rows that stay.
    assert_eq!(result.ir().model.occurrences.len(), 2);
    let dropped = "creo:model:occurrence#member-2575";
    assert_eq!(unreadable_records(&result), [dropped.to_owned()]);
    let charges = result
        .report()
        .losses
        .iter()
        .filter(|loss| loss.message.contains("proper rigid placement"))
        .collect::<Vec<_>>();
    assert_eq!(charges.len(), 1, "one entry states the drop: {charges:#?}");
    assert_eq!(charges[0].code, record_unreadable_kind());
    assert!(result
        .ir()
        .model
        .occurrences
        .iter()
        .all(|occurrence| occurrence.id.as_str() != dropped));
}

#[test]
fn a_pinned_decode_refuses_a_frame_that_is_not_rigid() {
    let mut table = members_table();
    replace_once(&mut table, b"\x18\x10\x18\x2d", b"\x18\x0f\x18\x2d");
    let mut options = DecodeOptions::default();
    options.strictness.pinned = true;
    let failure = CreoCodec
        .decode(&mut Cursor::new(build_asm_with(table)), &options)
        .expect_err("a pinned decode refuses a dropped component row");
    let DecodeFailure::StrictRejected { rejection } = &failure else {
        panic!("expected a strict rejection, got {failure:?}");
    };
    assert_eq!(rejection.loss().code, record_unreadable_kind());
    assert!(rejection
        .loss()
        .message
        .split_whitespace()
        .any(|token| token == "creo:model:occurrence#member-2575"));
}

/// Decodes the component table after `damage` changes the second row, which
/// starts with `8a 0f 02`, and returns the single row give-up's message after
/// checking that it covers that row through the end of the section.
fn given_up_rows(damage: impl FnOnce(&mut [u8], usize), cause: &LossKind) -> String {
    let mut table = members_table();
    let in_table = table
        .windows(3)
        .position(|window| window == b"\x8a\x0f\x02")
        .expect("the second row");
    damage(&mut table, in_table);
    let bytes = build_asm_with(table);
    let row = bytes
        .windows(3)
        .position(|window| window == b"\x8a\x0f\x02")
        .expect("the unread row");
    let end = crate::container::scan_bytes_ok(bytes.clone())
        .framing
        .sections
        .iter()
        .find(|section| section.name() == "NeuAsmSld")
        .expect("the component section")
        .end();
    let result = decode(bytes.clone());
    assert_eq!(result.ir().model.occurrences.len(), 1);
    assert!(loss_messages(&result, CreoLossCode::AssemblyMemberTableIncomplete).is_empty());
    assert!(loss_messages(&result, CreoLossCode::AssemblyMemberTableUnread).is_empty());
    let charges = result
        .report()
        .losses
        .iter()
        .filter(|loss| {
            loss.code == record_unreadable_kind() || loss.code == record_undecoded_kind()
        })
        .collect::<Vec<_>>();
    assert_eq!(charges.len(), 1, "{charges:#?}");
    assert_eq!(&charges[0].code, cause);
    let message = charges[0].message.clone();
    assert!(
        message.starts_with(&format!(
            "part component-rows stream=\"\" offset={row} length={} record=creo:source:part#",
            end - row
        )),
        "{message}"
    );
    let stub = result
        .ir()
        .native_unknowns("creo")
        .expect("native unknowns")
        .into_iter()
        .find(|record| message.contains(&format!(" record={}: ", record.id)))
        .expect("the charge names its part stub");
    assert!(stub.links.is_empty());
    assert_eq!(
        result
            .source_fidelity()
            .retained_record(stub.id.as_str())
            .and_then(|record| record.data()),
        Some(&bytes[row..end])
    );
    message
}

/// The offset of the second row's `tha_ref` byte from its start.
const THA_REF: usize = b"\x8a\x0f\x02BRACKET\0BRACKET\0".len();

#[test]
fn a_component_row_that_breaks_the_grammar_is_given_up_as_unreadable() {
    let message = given_up_rows(
        |table, row| table[row + THA_REF + 1] = 0xe4,
        &record_unreadable_kind(),
    );
    assert!(
        message.contains("does not match the component row grammar"),
        "{message}"
    );
}

#[test]
fn a_component_row_with_an_unread_value_form_is_given_up_as_undecoded() {
    let message = given_up_rows(
        |table, row| {
            assert_eq!(table[row + THA_REF], 0xe1);
            table[row + THA_REF] = 0xe2;
        },
        &record_undecoded_kind(),
    );
    assert!(
        message.contains("holds a value form the row grammar does not read"),
        "{message}"
    );
    let message = given_up_rows(
        |table, row| table[row + THA_REF + 1] = 0xa4,
        &record_undecoded_kind(),
    );
    assert!(
        message.contains("holds a value form the row grammar does not read"),
        "{message}"
    );
}

#[test]
fn a_family_instance_row_has_an_unresolved_prototype() {
    let mut table = members_table();
    replace_once(
        &mut table,
        b"\x8a\x10\x02BRACKET\0BRACKET\0",
        b"\x8a\x10\x02BRACKET\0BRACKEX\0",
    );
    let result = decode(build_asm_with(table));
    let unresolved = result
        .ir()
        .model
        .occurrences
        .iter()
        .filter(|occurrence| {
            result
                .ir()
                .model
                .product_definitions
                .iter()
                .any(|definition| {
                    definition.id == occurrence.prototype
                        && matches!(&definition.storage, Storage::External(document)
                            if document.object.as_ref().is_some_and(|name| name.as_str() == "BRACKET"))
                        && definition.unstated == Some(cadmpeg_ir::topology::Unstated::Members)
                })
        })
        .count();
    assert_eq!(unresolved, 1);
    assert_eq!(
        loss_messages(&result, CreoLossCode::AssemblyMemberReferenceUnresolved).len(),
        1
    );
}

/// The `record.undecoded` messages, in report order.
fn charges(result: &EditableDecodeResult) -> Vec<String> {
    result
        .report()
        .losses
        .iter()
        .filter(|loss| loss.code == record_undecoded_kind())
        .map(|loss| loss.message.clone())
        .collect()
}

/// The start and end of each `NeuAsmSld` section of `bytes`.
fn component_sections(bytes: &[u8]) -> Vec<(usize, usize)> {
    crate::container::scan_bytes_ok(bytes.to_vec())
        .framing
        .sections
        .iter()
        .filter(|section| section.name() == "NeuAsmSld")
        .map(|section| (section.offset(), section.end()))
        .collect()
}

/// The offset of each `members` field in `bytes`.
fn member_fields(bytes: &[u8]) -> Vec<usize> {
    let field = b"\xe0\x00members\0";
    bytes
        .windows(field.len())
        .enumerate()
        .filter(|(_, window)| window == field)
        .map(|(offset, _)| offset)
        .collect()
}

/// Asserts that `charge` gives up `bytes[start..end]` as a `component-table`
/// part for `reason`, and that the decode retains those bytes on its stub.
fn assert_table_given_up(
    result: &EditableDecodeResult,
    charge: &str,
    bytes: &[u8],
    (start, end): (usize, usize),
    reason: &str,
) {
    assert!(
        charge.starts_with(&format!(
            "part component-table stream=\"\" offset={start} length={} record=creo:source:part#",
            end - start
        )),
        "{charge}"
    );
    assert!(
        charge.ends_with(&format!("{reason}; dropped=[]")),
        "{charge}"
    );
    let stub = result
        .ir()
        .native_unknowns("creo")
        .expect("native unknowns")
        .into_iter()
        .find(|record| charge.contains(&format!(" record={}: ", record.id)))
        .expect("the charge names its part stub");
    assert_eq!(
        result
            .source_fidelity()
            .retained_record(stub.id.as_str())
            .and_then(|record| record.data()),
        Some(&bytes[start..end])
    );
}

/// A component table whose array header does not frame a table.
fn unframed_table() -> Vec<u8> {
    let mut table = members_table();
    replace_once(&mut table, b"members\0\xf1\xf8", b"members\0\xf1\xf9");
    table
}

#[test]
fn a_component_table_the_reader_cannot_frame_is_given_up() {
    let bytes = build_asm_with(unframed_table());
    let [field] = member_fields(&bytes)[..] else {
        panic!("one members field");
    };
    let [(_, end)] = component_sections(&bytes)[..] else {
        panic!("one component section");
    };
    let result = decode(bytes.clone());
    assert!(result.ir().model.occurrences.is_empty());
    for code in [
        CreoLossCode::AssemblyMemberTableIncomplete,
        CreoLossCode::AssemblyMemberTableUnread,
    ] {
        assert!(loss_messages(&result, code).is_empty());
    }
    assert!(unreadable_records(&result).is_empty());
    let charges = charges(&result);
    assert_eq!(charges.len(), 1, "{charges:#?}");
    assert_table_given_up(
        &result,
        &charges[0],
        &bytes,
        (field, end),
        "the members field header is not the table array form the reader reads",
    );
}

#[test]
fn a_pinned_decode_keeps_a_component_table_the_reader_cannot_frame() {
    let mut options = DecodeOptions::default();
    options.strictness.pinned = true;
    let result = EditableDecodeResult::from(
        CreoCodec
            .decode(&mut Cursor::new(build_asm_with(unframed_table())), &options)
            .expect("a pinned decode keeps a table form it does not decode"),
    );
    let charges = charges(&result);
    assert_eq!(charges.len(), 1, "{charges:#?}");
    assert!(
        charges[0].starts_with("part component-table "),
        "{}",
        charges[0]
    );
}

#[test]
fn a_section_with_two_members_fields_is_given_up_from_the_first() {
    let mut tables = members_table();
    tables.extend(members_table());
    let bytes = build_asm_with(tables);
    let fields = member_fields(&bytes);
    assert_eq!(fields.len(), 2);
    let [(_, end)] = component_sections(&bytes)[..] else {
        panic!("one component section");
    };
    let result = decode(bytes.clone());
    assert!(result.ir().model.occurrences.is_empty());
    let charges = charges(&result);
    assert_eq!(charges.len(), 1, "{charges:#?}");
    assert_table_given_up(
        &result,
        &charges[0],
        &bytes,
        (fields[0], end),
        "the section holds more than one members field",
    );
}

#[test]
fn component_tables_in_two_sections_are_each_given_up() {
    let bytes = build_asm_sections(&[
        ("NeuAsmSld", neu_asm_payload(members_table())),
        ("NeuAsmSld", neu_asm_payload(members_table())),
    ]);
    let fields = member_fields(&bytes);
    let sections = component_sections(&bytes);
    assert_eq!((fields.len(), sections.len()), (2, 2));
    let result = decode(bytes.clone());
    assert!(result.ir().model.occurrences.is_empty());
    let charges = charges(&result);
    assert_eq!(charges.len(), 2, "{charges:#?}");
    for (charge, (field, (_, end))) in charges.iter().zip(fields.into_iter().zip(sections)) {
        assert_table_given_up(
            &result,
            charge,
            &bytes,
            (field, end),
            "another NeuAsmSld section also holds a component table",
        );
    }
}

#[test]
fn an_unframed_table_beside_the_transferred_one_is_given_up() {
    let bytes = build_asm_sections(&[
        ("NeuAsmSld", neu_asm_payload(members_table())),
        ("NeuAsmSld", neu_asm_payload(unframed_table())),
    ]);
    let fields = member_fields(&bytes);
    let sections = component_sections(&bytes);
    assert_eq!((fields.len(), sections.len()), (2, 2));
    let result = decode(bytes.clone());
    assert_eq!(result.ir().model.occurrences.len(), 3);
    let charges = charges(&result);
    assert_eq!(charges.len(), 1, "{charges:#?}");
    assert_table_given_up(
        &result,
        &charges[0],
        &bytes,
        (fields[1], sections[1].1),
        "the members field header is not the table array form the reader reads",
    );
}

#[test]
fn a_table_whose_next_row_would_start_at_the_section_end_gives_up_nothing() {
    // The last row's terminator says another row follows, and the section
    // ends there: no row bytes are left unread.
    let mut table = members_table();
    let last = table.len() - 1;
    assert_eq!(table[last], 0xf4);
    table[last] = 0xe3;
    let mut payload = b"\xe0\x00Sld_NeutAssem\0\xe3".to_vec();
    payload.extend(table);
    let bytes = build_asm_sections(&[("NeuAsmSld", payload)]);
    let [(_, end)] = component_sections(&bytes)[..] else {
        panic!("one component section");
    };
    assert_eq!(end, bytes.len());
    let result = decode(bytes);
    assert_eq!(result.ir().model.occurrences.len(), 3);
    let notes = loss_messages(&result, CreoLossCode::AssemblyMemberTableIncomplete);
    assert_eq!(notes.len(), 1, "{notes:#?}");
    assert!(
        notes[0].contains(&format!("before offset {end}:")),
        "{}",
        notes[0]
    );
    assert!(charges(&result).is_empty(), "{:#?}", charges(&result));
}

/// The messages of the losses that name `component <number>`.
fn component_notes(result: &EditableDecodeResult, number: u32) -> Vec<String> {
    result
        .report()
        .losses
        .iter()
        .filter(|loss| loss.message.contains(&format!("component {number} (")))
        .map(|loss| loss.message.clone())
        .collect()
}

/// The component table with the names of the second row replaced by `names`,
/// each with its NUL.
fn table_with_second_names(names: &[u8]) -> Vec<u8> {
    let mut table = members_table();
    replace_bytes(
        &mut table,
        b"\x8a\x0f\x02BRACKET\0BRACKET\0",
        &[b"\x8a\x0f\x02".as_slice(), names].concat(),
    );
    table
}

/// The external document and name of the occurrence `member-<number>`.
fn reference(
    result: &EditableDecodeResult,
    number: u32,
) -> (Option<String>, Option<String>, Option<String>) {
    let model = &result.ir().model;
    let id = format!("creo:model:occurrence#member-{number}");
    let occurrence = model
        .occurrences
        .iter()
        .find(|occurrence| occurrence.id.as_str() == id)
        .expect("placed occurrence");
    let prototype = model
        .product_definitions
        .iter()
        .find(|definition| definition.id == occurrence.prototype)
        .expect("prototype");
    let Storage::External(document) = &prototype.storage else {
        panic!("external prototype: {:?}", prototype.storage);
    };
    (
        occurrence.name.clone(),
        document
            .object
            .as_ref()
            .map(|name| name.as_str().to_owned()),
        document
            .version
            .as_ref()
            .map(|version| version.as_str().to_owned()),
    )
}

#[test]
fn a_refused_placement_names_its_component() {
    let mut table = table_with_second_names(b"PLATE\0PLATE\0");
    replace_once(&mut table, b"\x18\x10\x18\x2d", b"\x18\x0f\x18\x2d");
    let notes = component_notes(&decode(build_asm_with(table)), 2575);
    assert_eq!(notes.len(), 1, "{notes:#?}");
    assert!(
        notes[0].contains(
            "given up: component 2575 (\"PLATE\") stores a frame that is not a proper rigid \
             placement; the occurrence does not transfer"
        ),
        "{}",
        notes[0]
    );
}

#[test]
fn a_family_instance_names_the_instance_and_its_generic() {
    let result = decode(build_asm_with(table_with_second_names(b"BOLT_M6\0BOLT\0")));
    assert_eq!(
        loss_messages(&result, CreoLossCode::AssemblyMemberReferenceUnresolved),
        [
            "component 2575 (instance \"BOLT_M6\", generic \"BOLT\") is an instance of a family \
             table; its occurrence has an unresolved prototype"
        ]
    );
}

#[test]
fn a_component_of_another_type_states_the_type() {
    let mut table = members_table();
    replace_once(&mut table, b"\x8a\x0f\x02BRACKET", b"\x8a\x0f\x03BRACKET");
    assert_eq!(
        loss_messages(
            &decode(build_asm_with(table)),
            CreoLossCode::AssemblyMemberReferenceUnresolved
        ),
        [
            "component 2575 (\"BRACKET\") has the unrecognized type 3; its occurrence has an \
             unresolved prototype"
        ]
    );
}

#[test]
fn unread_rows_state_the_declared_and_read_counts_and_the_component() {
    let message = given_up_rows(
        |table, row| table[row + THA_REF] = 0xe2,
        &record_undecoded_kind(),
    );
    assert!(message.contains(" declares 3 row(s); 1 row(s) read before offset "));
    assert!(
        message.contains(
            "; 2 declared row(s) not read; the row at that offset is component 2575 (\"BRACKET\")"
        ),
        "{message}"
    );
}

#[test]
fn an_unread_row_without_a_name_states_that_none_is_stored() {
    let cases: [(&[u8], &str); 3] = [
        (b"\0BRACKET\0", "(no name stored)"),
        (b"A\x07B\0BRACKET\0", "(the stored name does not read)"),
        (b"BRACKET\0\0", "(\"BRACKET\")"),
    ];
    for (names, text) in cases {
        let result = decode(build_asm_with(table_with_second_names(names)));
        assert_eq!(result.ir().model.occurrences.len(), 1);
        let notes = component_notes(&result, 2575);
        assert_eq!(notes.len(), 1, "{notes:#?}");
        assert!(
            notes[0].contains(&format!(
                "2 declared row(s) not read; the row at that offset is component 2575 {text}"
            )),
            "{}",
            notes[0]
        );
    }
}

#[test]
fn a_table_with_another_row_count_states_the_difference() {
    for (declared, difference) in [
        (0x05, "; 2 declared row(s) not read"),
        (0x02, "; 1 row(s) more than declared"),
    ] {
        let mut table = members_table();
        table[b"\xe0\x00members\0\xf1\xf8".len()] = declared;
        let notes = loss_messages(
            &decode(build_asm_with(table)),
            CreoLossCode::AssemblyMemberTableIncomplete,
        );
        assert_eq!(notes.len(), 1, "{notes:#?}");
        assert!(
            notes[0].contains(&format!(
                " declares {declared} row(s); 3 row(s) read before offset "
            )),
            "{}",
            notes[0]
        );
        assert!(notes[0].ends_with(difference), "{}", notes[0]);
    }
}

#[test]
fn a_table_that_does_not_transfer_states_its_declared_rows() {
    let mut twice = members_table();
    twice.extend(members_table());
    for (table, text) in [
        (twice, ": 6 row(s) declared, 0 row(s) read: "),
        (
            unframed_table(),
            ": the declared row count does not read, 0 row(s) read: ",
        ),
    ] {
        let charges = charges(&decode(build_asm_with(table)));
        assert_eq!(charges.len(), 1, "{charges:#?}");
        assert!(charges[0].contains(text), "{}", charges[0]);
    }
}

#[test]
fn a_stated_save_number_is_the_version_of_the_reference() {
    let plate = Some("PLATE".to_owned());
    for names in [
        b"PLATE.PRT.12\0PLATE.PRT.12\0".as_slice(),
        b"PLATE.prt.12\0PLATE\0",
        b"PLATE\0PLATE.prt.12\0",
    ] {
        let result = decode(build_asm_with(table_with_second_names(names)));
        assert_eq!(
            reference(&result, 2575),
            (plate.clone(), plate.clone(), Some("12".to_owned()))
        );
        assert!(loss_messages(&result, CreoLossCode::AssemblyMemberReferenceUnresolved).is_empty());
        let notes = loss_messages(&result, CreoLossCode::AssemblyMemberSaveNumberInferred);
        assert_eq!(notes.len(), 1, "{notes:#?}");
        assert!(
            notes[0].starts_with(
                "component 2575 (\"PLATE\"): the file ending of the stored name \"PLATE."
            ) && notes[0].ends_with(".12\" is read as save number 12"),
            "{}",
            notes[0]
        );
    }
}

#[test]
fn a_reference_without_a_save_number_states_no_version() {
    let result = decode(build_asm());
    let bracket = Some("BRACKET".to_owned());
    assert_eq!(reference(&result, 2575), (bracket.clone(), bracket, None));
    assert!(loss_messages(&result, CreoLossCode::AssemblyMemberSaveNumberInferred).is_empty());
    // No positive number, no number in range, no model name, and the file
    // extension of another type.
    for name in [
        "PLATE.PRT",
        "PLATE.PRT.",
        "PLATE.PRT.0",
        "PLATE.PRT.012",
        "PLATE.PRT.+1",
        "PLATE.PRT.4294967296",
        "PLATE.12",
        ".PRT.12",
        "PLATE.ASM.12",
    ] {
        let names = format!("{name}\0{name}\0");
        let result = decode(build_asm_with(table_with_second_names(names.as_bytes())));
        let stored = Some(name.to_owned());
        assert_eq!(reference(&result, 2575), (stored.clone(), stored, None));
        assert!(loss_messages(&result, CreoLossCode::AssemblyMemberSaveNumberInferred).is_empty());
    }
}

#[test]
fn names_with_different_save_numbers_stay_as_stored() {
    let result = decode(build_asm_with(table_with_second_names(
        b"PLATE.PRT.1\0PLATE.PRT.2\0",
    )));
    let stored = Some("PLATE.PRT.1".to_owned());
    assert_eq!(reference(&result, 2575), (stored.clone(), stored, None));
}

#[test]
fn references_to_two_saves_of_a_model_have_two_definitions() {
    let mut table = table_with_second_names(b"PLATE.PRT.1\0PLATE.PRT.1\0");
    replace_bytes(
        &mut table,
        b"\x8a\x10\x02BRACKET\0BRACKET\0",
        b"\x8a\x10\x02PLATE.PRT.2\0PLATE.PRT.2\0",
    );
    let result = decode(build_asm_with(table));
    assert_eq!(reference(&result, 2575).2.as_deref(), Some("1"));
    assert_eq!(reference(&result, 2576).2.as_deref(), Some("2"));
    assert_eq!(result.ir().model.product_definitions.len(), 4);
}

#[test]
fn a_long_component_name_is_cut_in_the_note() {
    let name = "N".repeat(400);
    let names = format!("{name}\0G\0");
    let result = decode(build_asm_with(table_with_second_names(names.as_bytes())));
    let notes = loss_messages(&result, CreoLossCode::AssemblyMemberReferenceUnresolved);
    assert_eq!(notes.len(), 1, "{notes:#?}");
    assert!(
        notes[0].starts_with(&format!(
            "component 2575 (instance \"{}\", cut from 400 characters, generic \"G\") ",
            "N".repeat(128)
        )),
        "{}",
        notes[0]
    );
}
