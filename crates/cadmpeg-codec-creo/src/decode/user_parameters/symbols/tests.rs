// SPDX-License-Identifier: Apache-2.0
use super::{symbol_sets, Reading, Stored, Symbol, SymbolSet};
use cadmpeg_core::decode::View;

/// Stored forms of a set `id`, `type` and `name`.
pub(in crate::decode::user_parameters) const NONE: &[u8] = b"\xf6";
pub(in crate::decode::user_parameters) const PART: &[u8] = b"\x02";
pub(in crate::decode::user_parameters) const FEATURE: &[u8] = b"\x03";
pub(in crate::decode::user_parameters) const MATERIAL: &[u8] = b"\xeb\x00\x00\x42\x69";
pub(in crate::decode::user_parameters) const UNNAMED: &[u8] = b"\xe1";

/// The stored scalar 0.5.
const HALF: &[u8] = b"\x0e";

/// One symbol row: the bytes of its name and of its value.
#[derive(Clone, Copy)]
pub(in crate::decode::user_parameters) struct Row<'a> {
    name: &'a [u8],
    kind: u8,
    value: &'a [u8],
    unit: Option<u8>,
    description: &'a [u8],
}

pub(in crate::decode::user_parameters) const fn row<'a>(
    name: &'a [u8],
    kind: u8,
    value: &'a [u8],
) -> Row<'a> {
    Row {
        name,
        kind,
        value,
        unit: None,
        description: UNNAMED,
    }
}

impl<'a> Row<'a> {
    pub(in crate::decode::user_parameters) const fn unit(mut self, unit: u8) -> Self {
        self.unit = Some(unit);
        self
    }

    /// The row with the stored `description`.
    pub(in crate::decode::user_parameters) const fn described(
        mut self,
        description: &'a [u8],
    ) -> Self {
        self.description = description;
        self
    }
}

/// One set: its `id`, `type` and `name` as stored, and its two tables.
#[derive(Clone, Copy)]
pub(in crate::decode::user_parameters) struct Set<'a> {
    pub(in crate::decode::user_parameters) id: &'a [u8],
    pub(in crate::decode::user_parameters) kind: &'a [u8],
    pub(in crate::decode::user_parameters) name: &'a [u8],
    pub(in crate::decode::user_parameters) symbols: &'a [Row<'a>],
    pub(in crate::decode::user_parameters) alternate: &'a [Row<'a>],
}

/// The set of the part.
pub(in crate::decode::user_parameters) const fn part<'a>(symbols: &'a [Row<'a>]) -> Set<'a> {
    Set {
        id: NONE,
        kind: PART,
        name: UNNAMED,
        symbols,
        alternate: &[],
    }
}

/// A section under construction. The first value of a field has its label, and
/// each later one its number.
#[derive(Default)]
struct Section {
    bytes: Vec<u8>,
    fields: Vec<&'static str>,
}

impl Section {
    /// Adds a value of the field `path`, whose label is the last part of it.
    fn field(&mut self, path: &'static str, kind: u8, value: &[u8]) {
        if let Some(place) = self.fields.iter().position(|field| *field == path) {
            self.bytes.push(0xf7);
            self.bytes.push(number(place + 1));
        } else {
            self.fields.push(path);
            self.bytes.extend_from_slice(&[0xe0, kind]);
            let label = path.rsplit('.').next().expect("a label");
            self.bytes.extend_from_slice(label.as_bytes());
            self.bytes.push(0);
        }
        self.bytes.extend_from_slice(value);
    }

    fn table(&mut self, path: &'static str, rows: &[Row<'_>]) {
        self.field(path, 0x00, &[0xf8, number(rows.len())]);
        let place = self
            .fields
            .iter()
            .position(|field| *field == path)
            .expect("the field of the table");
        self.bytes.extend_from_slice(&[0xf7, number(place + 1), 0xfb]);
        for row in rows {
            self.field(path, 0x00, b"\xe3");
            self.row(row);
        }
    }

    fn row(&mut self, row: &Row<'_>) {
        self.field("row.name", 0x0a, &terminated(row.name));
        self.field("row.sym_class", 0x01, b"\x27");
        self.field("row.attr", 0x01, b"\x00");
        self.field("row.value", 0x00, b"\xe3");
        self.field("row.type", 0x01, &[row.kind]);
        match row.kind {
            0x32 => self.field("row.value(d_val)", 0x02, row.value),
            0x33 => self.field("row.value(s_val)", 0x0a, row.value),
            0x34 => self.field("row.value(i_val)", 0x01, row.value),
            0x35 => self.field("row.value(l_val)", 0x05, row.value),
            0x3a => self.field("row.value(NO_val)", 0x00, row.value),
            _ => self.field("row.value(x_val)", 0x01, row.value),
        }
        // The backup copy differs from the current value.
        self.field("row.bak_val", 0x00, b"\xe3");
        self.field("row.type", 0x01, b"\x33");
        self.field("row.value(s_val)", 0x0a, b"BACKUP\0");
        self.field("row.description", 0x0a, row.description);
        match row.unit {
            Some(unit) => {
                self.field("row.sym_rstr", 0x00, b"\xe3");
                self.field("row.unit_id", 0x01, &[unit]);
            }
            None => self.field("row.sym_rstr", 0x00, b"\xe1"),
        }
        self.field("row.sym_bak_rstr", 0x00, b"\xe1");
    }

    fn sets(&mut self, count: usize, sets: &[Set<'_>]) {
        self.field("rsd_main_tbl", 0x00, b"\xe3");
        self.field("size", 0x09, &[number(count)]);
        for set in sets {
            self.field("p_set", 0x00, b"\xe3");
            self.field("set.id", 0x01, set.id);
            self.field("set.type", 0x01, set.kind);
            self.field("set.name", 0x0a, set.name);
            self.field("set.ui_order_fixed", 0x09, b"\x00");
            self.table("symtbl", set.symbols);
            if !set.alternate.is_empty() {
                self.table("alt_symtbl", set.alternate);
            }
        }
        self.field("rsd_shared_tbl", 0x00, b"\xe1");
    }
}

fn number(value: usize) -> u8 {
    u8::try_from(value)
        .ok()
        .filter(|value| *value < 0x80)
        .expect("a one-byte number")
}

fn terminated(text: &[u8]) -> Vec<u8> {
    let mut bytes = text.to_vec();
    bytes.push(0);
    bytes
}

/// The payload of a `LargeText` section with `sets`.
pub(in crate::decode::user_parameters) fn payload(sets: &[Set<'_>]) -> Vec<u8> {
    let mut section = Section::default();
    section.sets(sets.len(), sets);
    section.bytes
}

fn read(bytes: &[u8]) -> Vec<SymbolSet<'_>> {
    match symbol_sets(View::over_retained(bytes)) {
        Reading::Sets(sets) => sets,
        other => panic!("no symbol sets: {other:?}"),
    }
}

fn refused(bytes: &[u8]) {
    assert_eq!(
        symbol_sets(View::over_retained(bytes)),
        Reading::Unread,
        "{}",
        bytes.escape_ascii()
    );
}

/// The one value of a part that has it.
fn current(kind: u8, value: &[u8]) -> Stored<'static> {
    let bytes = payload(&[part(&[row(b"A", kind, value)])]);
    let sets = read(&bytes);
    let [Symbol { value, .. }] = sets[0].symbols[..] else {
        panic!("one symbol: {sets:?}");
    };
    match value {
        Stored::Unset => Stored::Unset,
        Stored::Real(value) => Stored::Real(value),
        Stored::Integer(value) => Stored::Integer(value),
        Stored::Logical(value) => Stored::Logical(value),
        Stored::Unread => Stored::Unread,
        Stored::Text(text) => panic!("text: {}", text.escape_ascii()),
    }
}

#[test]
fn a_section_without_a_main_table_has_no_sets() {
    assert_eq!(
        symbol_sets(View::over_retained(b"\xe0\x00relsymdata\0\xe1")),
        Reading::Absent
    );
}

#[test]
fn a_text_is_the_current_value_and_not_its_backup() {
    let bytes = payload(&[part(&[row(b"REVISION", 0x33, b"D\0")])]);
    let sets = read(&bytes);
    assert_eq!((sets[0].id, sets[0].kind, sets[0].name), (None, Some(2), None));
    assert_eq!(sets[0].symbols[0].name, b"REVISION");
    assert_eq!(sets[0].symbols[0].value, Stored::Text(b"D"));
}

#[test]
fn each_value_type_reads() {
    let values: [(u8, &[u8], Stored<'_>); 8] = [
        (0x32, HALF, Stored::Real(0.5)),
        (0x34, b"\x09", Stored::Integer(9)),
        (0x34, b"\x81\x02", Stored::Integer(258)),
        (0x34, b"\xea\x01\x00\x02", Stored::Integer(65_538)),
        (0x34, b"\xeb\x01\x00\x00\x02", Stored::Integer(16_777_218)),
        (0x34, b"\xf5\x07", Stored::Integer(-7)),
        (0x35, b"\x00", Stored::Logical(false)),
        (0x35, b"\x01", Stored::Logical(true)),
    ];
    for (kind, value, expected) in values {
        assert_eq!(current(kind, value), expected, "{}", value.escape_ascii());
    }
}

#[test]
fn a_value_that_the_record_does_not_state_is_unset() {
    for (kind, value) in [(0x3a, b"\xe3"), (0x33, b"\xe1"), (0x34, b"\xf6")] {
        assert_eq!(current(kind, value), Stored::Unset, "type {kind:#x}");
    }
}

#[test]
fn a_value_of_another_type_is_unread_and_keeps_its_row() {
    assert_eq!(current(0x36, b"\x01"), Stored::Unread);
    assert_eq!(current(0x35, b"\x02"), Stored::Unread);
}

#[test]
fn each_set_keeps_its_owner_and_its_two_tables() {
    let rows = [row(b"A", 0x34, b"\x01")];
    let system = [row(b"PTC_A", 0x34, b"\x02").unit(12)];
    let bytes = payload(&[
        Set {
            alternate: &system,
            ..part(&rows)
        },
        Set {
            id: b"\x28",
            kind: FEATURE,
            name: UNNAMED,
            symbols: &[],
            alternate: &rows,
        },
        Set {
            id: b"\xf5\x05",
            kind: MATERIAL,
            name: b"STEEL\0",
            symbols: &rows,
            alternate: &[],
        },
    ]);
    let sets = read(&bytes);
    assert_eq!(
        sets.iter()
            .map(|set| (set.id, set.kind, set.name))
            .collect::<Vec<_>>(),
        [
            (None, Some(2), None),
            (Some(40), Some(3), None),
            (Some(-5), Some(17_001), Some(&b"STEEL"[..])),
        ]
    );
    let tables = |set: usize| {
        sets[set]
            .symbols
            .iter()
            .map(|symbol| (symbol.name, symbol.alternate, symbol.unit))
            .collect::<Vec<_>>()
    };
    assert_eq!(
        tables(0),
        [(&b"A"[..], false, None), (&b"PTC_A"[..], true, Some(12))]
    );
    assert_eq!(tables(1), [(&b"A"[..], true, None)]);
    assert_eq!(tables(2), [(&b"A"[..], false, None)]);
}

/// The labels of the row fields are in the first row, which can be a row of
/// `alt_symtbl`.
#[test]
fn a_first_row_in_the_second_table_reads() {
    let rows = [row(b"PTC_A", 0x34, b"\x02")];
    let bytes = payload(&[
        Set {
            alternate: &rows,
            ..part(&[])
        },
        part(&[row(b"A", 0x33, b"one\0")]),
    ]);
    let sets = read(&bytes);
    assert_eq!(sets[0].symbols[0].value, Stored::Integer(2));
    assert!(sets[0].symbols[0].alternate);
    assert_eq!(sets[1].symbols[0].value, Stored::Text(b"one"));
}

/// The second row states no field numbers, so each of its values is of the
/// field that followed the last time. The table ends with a null slot.
#[test]
fn a_positional_row_takes_the_fields_of_the_first() {
    let bytes = b"\xe0\x00rsd_main_tbl\0\xe3\xe0\x09size\0\x01\xe0\x00p_set\0\xe3\
\xe0\x01id\0\xf6\xe0\x01type\0\x02\xe0\x0aname\0\xe1\xe0\x09ui_order_fixed\0\x00\
\xe0\x00symtbl\0\xf8\x03\xf7\x08\xfb\xe3\xe0\x0aname\0A\0\xe0\x01sym_class\0\x27\
\xe0\x01attr\0\x00\xe0\x00value\0\xe3\xe0\x01type\0\x33\xe0\x0avalue(s_val)\0one\0\
\xe0\x00bak_val\0\xf1\xe1\xf1\xf7\x08\xe3B\0\x27\x00\xe3\x33two\0\xe1\
\xf1\xf7\x08\xe1\xe0\x00rsd_shared_tbl\0\xe1";
    let sets = read(bytes);
    assert_eq!(
        sets[0]
            .symbols
            .iter()
            .map(|symbol| (symbol.name, symbol.value))
            .collect::<Vec<_>>(),
        [
            (&b"A"[..], Stored::Text(b"one")),
            (&b"B"[..], Stored::Text(b"two")),
        ]
    );
}

/// `e5` and `e7 <count>` repeat a number of an array, and a later array of the
/// field has no count.
#[test]
fn arrays_of_numbers_before_the_table_are_passed_over() {
    let mut section = Section::default();
    section.field("head", 0x00, b"\xe3");
    section.field("points", 0x02, b"\xf8\x04\x0e\xe5\x0e");
    section.field("points", 0x02, b"\x0e\xe7\x03");
    section.sets(1, &[part(&[row(b"A", 0x34, b"\x01")])]);
    assert_eq!(read(&section.bytes)[0].symbols[0].value, Stored::Integer(1));

    let mut section = Section::default();
    section.field("head", 0x00, b"\xe3");
    section.field("points", 0x02, b"\xf8\x04\x0e\xe7\x04");
    section.sets(1, &[part(&[row(b"A", 0x34, b"\x01")])]);
    refused(&section.bytes);
}

/// The table is complete only where a label of a later field follows it.
#[test]
fn a_cut_section_has_no_sets() {
    let bytes = payload(&[part(&[
        row(b"A", 0x33, b"one\0"),
        row(b"B", 0x32, HALF).unit(12),
    ])]);
    let main = b"\xe0\x00rsd_main_tbl\0".len();
    for end in main..bytes.len() {
        refused(&bytes[..end]);
    }
}

#[test]
fn a_set_count_that_differs_leaves_the_table_unread() {
    let mut section = Section::default();
    section.sets(2, &[part(&[row(b"A", 0x34, b"\x01")])]);
    refused(&section.bytes);
}

#[test]
fn a_table_with_fewer_rows_than_its_count_is_unread() {
    let mut bytes = payload(&[part(&[row(b"A", 0x34, b"\x01")])]);
    let label = b"\xe0\x00symtbl\0\xf8";
    let count = bytes
        .windows(label.len())
        .position(|window| window == label)
        .expect("the table")
        + label.len();
    assert_eq!(bytes[count], 1);
    bytes[count] = 2;
    refused(&bytes);
}

#[test]
fn a_field_number_past_the_last_label_is_refused() {
    refused(b"\xe0\x00rsd_main_tbl\0\xe3\xf7\x09\x01");
}
