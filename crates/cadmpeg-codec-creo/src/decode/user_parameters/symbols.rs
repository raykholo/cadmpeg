// SPDX-License-Identifier: Apache-2.0
//! The symbol sets of `LargeText` `relsymdata.rsd_main_tbl`
//! ([spec §8.13](https://github.com/cadmpeg/cadmpeg/blob/main/docs/formats/creo_prt.md)).
//!
//! The section numbers its field labels from one, in stored order. A value is
//! that of the field a label or an `f7 <number>` names, and else of the field
//! that followed the preceding value's field the last time. A reader thus knows
//! the field of each value without a list of record layouts, and one byte
//! outside the grammar leaves the whole table unread.

use cadmpeg_core::bytes::{contains, find};
use cadmpeg_core::decode::View;

use crate::decode::pmi::attributes::{self, Value};

const MAIN_TABLE: &[u8] = b"\xe0\x00rsd_main_tbl\x00";

/// Types of a field label.
const OBJECT: u8 = 0x00;
const REAL: u8 = 0x02;
const TEXT: u8 = 0x0a;
const INTEGERS: [u8; 3] = [0x01, 0x05, 0x09];
/// The largest type byte of a label. A greater byte after `e0` is text.
const LAST_LABEL_TYPE: u8 = 0x12;

/// Types of a symbol's value.
const REAL_VALUE: i64 = 0x32;
const TEXT_VALUE: i64 = 0x33;
const INTEGER_VALUE: i64 = 0x34;
const LOGICAL_VALUE: i64 = 0x35;
const NO_VALUE: i64 = 0x3a;

/// Bytes of one field label.
// resource-cap: MAX_LABEL = 1
const MAX_LABEL: usize = 128;

/// The value of a symbol.
#[derive(Debug, Clone, Copy, PartialEq)]
pub(super) enum Stored<'a> {
    /// The record states that the symbol has no value.
    Unset,
    Text(&'a [u8]),
    Real(f64),
    Integer(i64),
    Logical(bool),
    /// A value of a type, or in a form, that the decoder does not read.
    Unread,
}

/// One symbol of a set.
#[derive(Debug, Clone, Copy, PartialEq)]
pub(super) struct Symbol<'a> {
    pub(super) name: &'a [u8],
    pub(super) value: Stored<'a>,
    /// The stored unit identifier.
    pub(super) unit: Option<i64>,
    /// Whether the row has a description that is not empty.
    pub(super) described: bool,
    /// Whether `alt_symtbl` holds the symbol, and not `symtbl`.
    pub(super) alternate: bool,
    pub(super) offset: usize,
}

/// The symbols of one owner.
#[derive(Debug, Clone, PartialEq)]
pub(super) struct SymbolSet<'a> {
    pub(super) id: Option<i64>,
    pub(super) kind: Option<i64>,
    pub(super) name: Option<&'a [u8]>,
    pub(super) symbols: Vec<Symbol<'a>>,
}

/// What a `LargeText` section states about its symbol sets.
#[derive(Debug, Clone, PartialEq)]
pub(super) enum Reading<'a> {
    /// The section has no main table.
    Absent,
    /// The table holds a form that is not read.
    Unread,
    Sets(Vec<SymbolSet<'a>>),
}

/// The symbol sets of `section`.
pub(super) fn symbol_sets(section: View<'_>) -> Reading<'_> {
    if !contains(section.window(), MAIN_TABLE) {
        return Reading::Absent;
    }
    read(section).map_or(Reading::Unread, Reading::Sets)
}

fn read(mut section: View<'_>) -> Option<Vec<SymbolSet<'_>>> {
    // The section header is text, so the first label opens the payload.
    let payload = find(section.window(), b"\xe0\x00")?;
    section.skip(payload)?;
    let mut walker = Walker {
        view: section,
        fields: Vec::new(),
        current: None,
    };
    let mut sets = Sets::default();
    loop {
        let event = walker.event()?;
        if event.labeled {
            match walker.name(event.field)? {
                // The fields that follow the main table.
                b"rsd_shared_tbl" | b"rsd_nosync_tbl" | b"restrict_table" => {
                    return sets.finish();
                }
                _ => sets.label(event.field, &walker)?,
            }
        }
        sets.take(&event, walker.name(event.field)?)?;
    }
}

/// One labeled field of the section.
struct Field<'a> {
    name: &'a [u8],
    kind: u8,
    /// The field that followed this one the last time.
    next: Option<usize>,
    /// The element count of an array of values. A later array of the field
    /// states no count.
    count: Option<usize>,
}

#[derive(Debug, Clone, Copy, PartialEq)]
enum Token<'a> {
    Null,
    Open,
    /// The header of an array of objects.
    Array(usize),
    /// An array of values, passed over.
    Values,
    Integer(Option<i64>),
    Real(Option<f64>),
    Text(Option<&'a [u8]>),
}

/// One value and its field.
struct Event<'a> {
    field: usize,
    labeled: bool,
    offset: usize,
    token: Token<'a>,
}

struct Walker<'a> {
    view: View<'a>,
    fields: Vec<Field<'a>>,
    current: Option<usize>,
}

impl<'a> Walker<'a> {
    fn name(&self, field: usize) -> Option<&'a [u8]> {
        self.fields.get(field).map(|field| field.name)
    }

    /// Whether the fields after `base` have `names`, in that order.
    fn follow(&self, base: usize, names: &[&[u8]]) -> bool {
        self.fields
            .iter()
            .skip(base)
            .skip(1)
            .map(|field| field.name)
            .take(names.len())
            .eq(names.iter().copied())
    }

    fn peek(&self) -> Option<u8> {
        self.view.unread().first().copied()
    }

    /// The next value. Each value takes at least one byte.
    fn event(&mut self) -> Option<Event<'a>> {
        let offset = self.view.position();
        self.levels()?;
        let labeled = matches!(self.view.unread(), [0xe0, kind, ..] if *kind <= LAST_LABEL_TYPE);
        let field = if labeled {
            self.label()?
        } else if self.peek()? == 0xf7 {
            self.view.skip(1)?;
            self.number()?
        } else {
            self.fields.get(self.current?)?.next?
        };
        self.levels()?;
        if let Some(previous) = self.current {
            self.fields.get_mut(previous)?.next = Some(field);
        }
        self.current = Some(field);
        let token = self.value(field)?;
        (self.view.position() > offset).then_some(Event {
            field,
            labeled,
            offset,
            token,
        })
    }

    /// Passes over the markers `f0..f3` and `f4 <count>`, which close levels
    /// of the record tree.
    fn levels(&mut self) -> Option<()> {
        while let Some(marker @ 0xf0..=0xf4) = self.peek() {
            self.view.skip(1)?;
            if marker == 0xf4 {
                self.size()?;
            }
        }
        Some(())
    }

    /// A label `e0 <type> <name> 00`, which defines the next field.
    fn label(&mut self) -> Option<usize> {
        self.view.skip(1)?;
        let kind = self.view.u8()?;
        let length = self
            .view
            .unread()
            .iter()
            .take(MAX_LABEL + 1)
            .position(|&byte| byte == 0)?;
        let name = self.view.take(length)?;
        self.view.skip(1)?;
        let plain = |byte: &u8| byte.is_ascii_alphanumeric() || b"_()".contains(byte);
        (!name.is_empty() && name.iter().all(plain)).then_some(())?;
        self.fields.push(Field {
            name,
            kind,
            next: None,
            count: None,
        });
        self.fields.len().checked_sub(1)
    }

    /// A field number, as an index of `fields`.
    fn number(&mut self) -> Option<usize> {
        let field = self.size()?.checked_sub(1)?;
        (field < self.fields.len()).then_some(field)
    }

    fn size(&mut self) -> Option<usize> {
        usize::try_from(integer(&mut self.view)??).ok()
    }

    fn value(&mut self, field: usize) -> Option<Token<'a>> {
        let kind = self.fields.get(field)?.kind;
        if kind == OBJECT {
            return self.object(field);
        }
        if self.peek() == Some(0xf8) {
            self.view.skip(1)?;
            let count = self.size()?;
            self.fields.get_mut(field)?.count = Some(count);
        }
        match self.fields.get(field)?.count {
            Some(count) => self.values(kind, count),
            None => self.scalar(kind),
        }
    }

    fn object(&mut self, field: usize) -> Option<Token<'a>> {
        match self.view.u8()? {
            0xe1 => Some(Token::Null),
            0xe2 | 0xe3 => Some(Token::Open),
            0xf8 => {
                let count = self.size()?;
                if self.peek() == Some(0xf0) {
                    self.view.skip(1)?;
                }
                attributes::expect(&mut self.view, &[0xf7])?;
                (self.number()? == field).then_some(())?;
                attributes::expect(&mut self.view, &[0xfb])?;
                // The elements of the array are values of its own field.
                self.fields.get_mut(field)?.next = Some(field);
                Some(Token::Array(count))
            }
            _ => None,
        }
    }

    /// `count` values. `e4`, `e5` and `e6` repeat the preceding number one, two
    /// and three times, and `e7 <count>` repeats it `count` times.
    fn values(&mut self, kind: u8, count: usize) -> Option<Token<'a>> {
        let mut read = 0usize;
        while read < count {
            let repeats = match self.peek()? {
                head @ 0xe4..=0xe7 if read != 0 && kind != TEXT => {
                    self.view.skip(1)?;
                    if head == 0xe7 {
                        self.size()?
                    } else {
                        usize::from(head - 0xe3)
                    }
                }
                _ => {
                    self.scalar(kind)?;
                    1
                }
            };
            read = read.checked_add(repeats)?;
        }
        (read == count).then_some(Token::Values)
    }

    fn scalar(&mut self, kind: u8) -> Option<Token<'a>> {
        match kind {
            TEXT => text(&mut self.view).map(Token::Text),
            REAL => match attributes::real(&mut self.view)? {
                Value::Real(value) => Some(Token::Real(value)),
                _ => None,
            },
            _ if INTEGERS.contains(&kind) => integer(&mut self.view).map(Token::Integer),
            _ => None,
        }
    }
}

/// An integer: `f6` is none, `f5` before a magnitude is its negative sign, and
/// `ea` and `eb` open a magnitude of three and of four bytes.
fn integer(view: &mut View<'_>) -> Option<Option<i64>> {
    if view.unread().first() == Some(&0xf6) {
        view.skip(1)?;
        return Some(None);
    }
    let negative = view.unread().first() == Some(&0xf5);
    if negative {
        view.skip(1)?;
    }
    let magnitude = match view.unread().first()? {
        0xea => {
            view.skip(1)?;
            let [a, b, c] = view.array()?;
            (i64::from(a) << 16) | (i64::from(b) << 8) | i64::from(c)
        }
        0xeb => {
            view.skip(1)?;
            let [a, b, c, d] = view.array()?;
            (i64::from(a) << 24) | (i64::from(b) << 16) | (i64::from(c) << 8) | i64::from(d)
        }
        _ => {
            let (value, length) = crate::psb::packed_compact_int(view.unread(), 0)?;
            view.skip(length)?;
            i64::from(value)
        }
    };
    Some(Some(if negative { -magnitude } else { magnitude }))
}

/// NUL-terminated bytes, or `e1` for no text.
fn text<'a>(view: &mut View<'a>) -> Option<Option<&'a [u8]>> {
    if view.unread().first() == Some(&0xe1) {
        view.skip(1)?;
        return Some(None);
    }
    let length = view.unread().iter().position(|&byte| byte == 0)?;
    let bytes = view.take(length)?;
    view.skip(1)?;
    Some(Some(bytes))
}

/// What the preceding value opened.
#[derive(Default)]
enum Held {
    #[default]
    Other,
    /// The `value` object of a symbol.
    Value,
    /// Its type.
    Kind(i64),
}

/// The symbol sets, as the values of the main table state them.
#[derive(Default)]
struct Sets<'a> {
    /// The field of the set count.
    count_field: Option<usize>,
    /// The field of a set. Its `id`, `type`, `name` and `ui_order_fixed` follow.
    set: Option<usize>,
    symbols: Option<usize>,
    alternate: Option<usize>,
    /// The table whose first row has the labels of the row fields, which follow
    /// it.
    first: Option<usize>,
    backup: Option<usize>,
    description: Option<usize>,
    restriction: Option<usize>,
    unit: Option<usize>,
    count: Option<i64>,
    sets: Vec<SymbolSet<'a>>,
    /// The slots of the current table that did not follow yet.
    remaining: usize,
    held: Held,
    /// Whether the current values are those of the row's `sym_rstr`.
    restricted: bool,
}

impl<'a> Sets<'a> {
    /// Assigns `field`, which its label defines, to the part it has in a set.
    fn label(&mut self, field: usize, walker: &Walker<'_>) -> Option<()> {
        match walker.name(field)? {
            b"size" if self.set.is_none() => {
                self.count_field.get_or_insert(field);
            }
            b"p_set" => {
                self.set.get_or_insert(field);
            }
            name @ (b"symtbl" | b"alt_symtbl") => {
                if self.first.is_none() {
                    let set = self.set?;
                    (field == set.checked_add(5)?
                        && walker.follow(set, &[b"id", b"type", b"name", b"ui_order_fixed"]))
                    .then_some(())?;
                    self.first = Some(field);
                }
                let table = if name == b"symtbl" {
                    &mut self.symbols
                } else {
                    &mut self.alternate
                };
                table.get_or_insert(field);
            }
            b"bak_val" if self.backup.is_none() => {
                let first = self.first?;
                (field == first.checked_add(7)?
                    && walker.follow(first, &[b"name", b"sym_class", b"attr", b"value", b"type"]))
                .then_some(())?;
                self.backup = Some(field);
            }
            b"description" if self.backup.is_some() => {
                self.description.get_or_insert(field);
            }
            b"sym_rstr" => {
                self.restriction.get_or_insert(field);
            }
            b"unit_id" if self.restriction.is_some() => {
                self.unit.get_or_insert(field);
            }
            _ => {}
        }
        Some(())
    }

    /// Adds the value of `event`, whose field has `name`.
    fn take(&mut self, event: &Event<'a>, name: &[u8]) -> Option<()> {
        let held = std::mem::take(&mut self.held);
        let field = Some(event.field);
        if field == self.count_field {
            if let (None, Token::Integer(count)) = (self.count, event.token) {
                self.count = count;
            }
            return Some(());
        }
        if field == self.set {
            if event.token == Token::Open {
                (self.remaining == 0).then_some(())?;
                self.sets.push(SymbolSet {
                    id: None,
                    kind: None,
                    name: None,
                    symbols: Vec::new(),
                });
            }
            return Some(());
        }
        let Some(set) = self.sets.last_mut() else {
            return Some(());
        };
        if field == self.symbols || field == self.alternate {
            self.restricted = false;
            match event.token {
                Token::Array(count) => {
                    (self.remaining == 0).then_some(())?;
                    self.remaining = count;
                }
                // A null slot, or a table that is null.
                Token::Null => self.remaining = self.remaining.saturating_sub(1),
                Token::Open => {
                    self.remaining = self.remaining.checked_sub(1)?;
                    if self.backup.is_none() {
                        self.first = field;
                    }
                    set.symbols.push(Symbol {
                        name: &[],
                        value: Stored::Unread,
                        unit: None,
                        described: false,
                        alternate: field == self.alternate,
                        offset: event.offset,
                    });
                }
                _ => return None,
            }
            return Some(());
        }
        let place = |base: Option<usize>| event.field.checked_sub(base?);
        match (place(self.set), event.token) {
            (Some(1), Token::Integer(id)) => set.id = id,
            (Some(2), Token::Integer(kind)) => set.kind = kind,
            (Some(3), Token::Text(name)) => set.name = name,
            _ => {}
        }
        let Some(symbol) = set.symbols.last_mut() else {
            return Some(());
        };
        if field == self.description {
            symbol.described = matches!(event.token, Token::Text(Some(text)) if !text.is_empty());
        } else if field == self.restriction {
            self.restricted = event.token == Token::Open;
        } else if name == b"sym_bak_rstr" {
            self.restricted = false;
        } else if let (true, true, Token::Integer(unit)) =
            (self.restricted, field == self.unit, event.token)
        {
            symbol.unit = unit;
        }
        match (place(self.first), event.token, held) {
            (Some(1), Token::Text(name), _) => symbol.name = name.unwrap_or_default(),
            (Some(4), Token::Open, _) => self.held = Held::Value,
            (Some(5), Token::Integer(Some(kind)), Held::Value) => self.held = Held::Kind(kind),
            (_, token, Held::Kind(kind)) if name.starts_with(b"value(") => {
                symbol.value = stored(kind, token);
            }
            _ => {}
        }
        Some(())
    }

    /// The sets of a main table that is complete.
    fn finish(self) -> Option<Vec<SymbolSet<'a>>> {
        let rows = self.sets.iter().any(|set| !set.symbols.is_empty());
        let count = usize::try_from(self.count.unwrap_or(0)).ok()?;
        (self.remaining == 0 && count == self.sets.len() && (!rows || self.backup.is_some()))
            .then_some(self.sets)
    }
}

/// The value `token` of the type `kind`.
fn stored(kind: i64, token: Token<'_>) -> Stored<'_> {
    match (kind, token) {
        (NO_VALUE, _) | (TEXT_VALUE, Token::Text(None)) | (INTEGER_VALUE, Token::Integer(None)) => {
            Stored::Unset
        }
        (TEXT_VALUE, Token::Text(Some(text))) => Stored::Text(text),
        (REAL_VALUE, Token::Real(Some(value))) => Stored::Real(value),
        (INTEGER_VALUE, Token::Integer(Some(value))) => Stored::Integer(value),
        (LOGICAL_VALUE, Token::Integer(Some(0))) => Stored::Logical(false),
        (LOGICAL_VALUE, Token::Integer(Some(1))) => Stored::Logical(true),
        _ => Stored::Unread,
    }
}

#[cfg(test)]
pub(super) mod tests;
