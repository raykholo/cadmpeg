// SPDX-License-Identifier: Apache-2.0
//! Model relations of `LargeText` `relsymdata`: the symbol tables and the
//! relation code tree ([spec §8.12](https://github.com/cadmpeg/cadmpeg/blob/main/docs/formats/creo_prt.md)).
//!
//! A relation names its operands by symbol set and symbol index, so a relation
//! joins its parameters and dimensions by identifier, never by value.

use cadmpeg_core::bytes::{find_from, find_iter};
use cadmpeg_core::decode::View;

use crate::feature::dimensions::ModelDimension;
use crate::psb::complete_compact_int;

const SET_ARRAY: &[u8] = b"\xe0\x00relsym_set_arr\x00";
const SYMBOL_TABLE: &[u8] = b"\xe0\x00symtbl\x00";
const ALTERNATE_TABLE: &[u8] = b"\xe0\x00alt_symtbl\x00";
const RESTRICT_TABLE: &[u8] = b"\xe0\x00restrict_table\x00";
const CODE_TREE: &[u8] = b"\xe0\x00relset_code_tree\x00";
const BACKUP_TREE: &[u8] = b"\xe0\x00relset_bak_code_tree\x00";
/// Opener of the dimension symbol set: null `id`, `type` 8, null `name`,
/// `ui_order_fixed` 0.
const DIMENSION_SET: &[u8] = b"\xe3\xf6\x08\xe1\x00";
/// The `type` field of set 0.
const PARAMETER_SET_FIELD: &[u8] = b"\xe0\x01type\x00\x02";
const PROTOTYPE_NAME: &[u8] = b"\xe0\x0aname\x00";
const VALUE_LABEL: &[u8] = b"\xe0\x02value(d_val)\x00";

const PARAMETER_SET_TYPE: u32 = 2;
const DIMENSION_SET_TYPE: u32 = 8;
const REAL_VALUE: u8 = 0x32;
const DIMENSION_SYMBOL_CLASS: u8 = 0x22;

/// Operator codes of `op_code` with their operand word.
const ASSIGN: (u32, &[u8], u8) = (0x3f0, b"=", 3);
const MULTIPLY: (u32, &[u8], u8) = (0x02, b"*", 2);
const DIVIDE: (u32, &[u8], u8) = (0x03, b"/", 2);
const NEGATE: (u32, &[u8], u8) = (0x3f9, b"-", 2);

/// Terms of one statement. It bounds the depth of the expression.
// resource-cap: MAX_TERMS = 2
const MAX_TERMS: usize = 64;
/// Bytes of one real constant's scalar.
// resource-cap: MAX_SCALAR = 1
const MAX_SCALAR: usize = 16;
/// Bytes of one real constant's source text.
// resource-cap: MAX_TEXT = 1
const MAX_TEXT: usize = 32;
/// Bytes of one symbol name. It bounds the search for the name's NUL from
/// each byte that can open a row.
// resource-cap: MAX_NAME = 1
const MAX_NAME: usize = 128;

/// A user parameter of the model symbol set.
#[derive(Debug, Clone, PartialEq)]
pub(crate) struct UserParameter {
    pub(crate) name: String,
    /// The stored real value. `None` is another value type.
    pub(crate) value: Option<f64>,
}

/// A symbol of the dimension symbol set.
#[derive(Debug, Clone, PartialEq)]
pub(crate) struct DimensionSymbol {
    /// The dimension identifier that a name `D<id>` states. `None` is a
    /// symbol of another name.
    pub(crate) id: Option<u32>,
    /// The stored value, in the model's length unit or in degrees.
    pub(crate) value: Option<f64>,
}

/// A reference of a relation to a symbol, by index in its set.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum Symbol {
    Parameter(usize),
    Dimension(usize),
}

/// The value expression of one relation.
#[derive(Debug, Clone, PartialEq)]
pub(crate) enum Term {
    Symbol(Symbol),
    Number(f64),
    /// The system function `SMT_THICKNESS`, the sheet thickness.
    SheetThickness,
    Negate(Box<Term>),
    Multiply(Box<Term>, Box<Term>),
    Divide(Box<Term>, Box<Term>),
}

/// One assignment statement.
#[derive(Debug, Clone, PartialEq)]
pub(crate) struct Relation {
    pub(crate) target: Symbol,
    pub(crate) value: Term,
}

/// The relations of the model and the symbols they name.
#[derive(Debug, Clone, Default, PartialEq)]
pub(crate) struct ModelRelations {
    /// The model symbol set by symbol index. `None` is an index whose row is
    /// not read.
    pub(crate) parameters: Vec<UserParameter>,
    /// The dimension symbol set by symbol index.
    pub(crate) dimensions: Vec<DimensionSymbol>,
    /// The statements in stored order. `None` is a code tree or a symbol
    /// table with a form the decoder does not read.
    pub(crate) statements: Option<Vec<Relation>>,
    /// The `dim_array` elements by dimension identifier, for the dimensions
    /// that no section table holds.
    pub(crate) model_dimensions: Vec<(u32, ModelDimension)>,
}

/// The relations of a `LargeText` payload, or `None` when it stores no code
/// tree.
pub(crate) fn model_relations(payload: &[u8]) -> Option<ModelRelations> {
    find_iter(payload, CODE_TREE).next()?;
    let parameters = parameter_symbols(payload);
    let dimensions = dimension_symbols(payload);
    let statements = code_tree(payload).filter(|statements| {
        statements.iter().all(|statement| {
            let mut symbols = vec![statement.target];
            symbols_of(&statement.value, &mut symbols);
            symbols.into_iter().all(|symbol| match symbol {
                Symbol::Parameter(index) => {
                    parameters.as_ref().is_some_and(|rows| index < rows.len())
                }
                Symbol::Dimension(index) => {
                    dimensions.as_ref().is_some_and(|rows| index < rows.len())
                }
            })
        })
    });
    if statements.as_ref().is_some_and(Vec::is_empty) {
        return None;
    }
    Some(ModelRelations {
        parameters: parameters.unwrap_or_default(),
        dimensions: dimensions.unwrap_or_default(),
        statements,
        model_dimensions: Vec::new(),
    })
}

fn symbols_of(term: &Term, symbols: &mut Vec<Symbol>) {
    match term {
        Term::Symbol(symbol) => symbols.push(*symbol),
        Term::Number(_) | Term::SheetThickness => {}
        Term::Negate(operand) => symbols_of(operand, symbols),
        Term::Multiply(left, right) | Term::Divide(left, right) => {
            symbols_of(left, symbols);
            symbols_of(right, symbols);
        }
    }
}

/// The only occurrence of `needle`.
fn unique(payload: &[u8], needle: &[u8]) -> Option<usize> {
    let mut found = find_iter(payload, needle);
    match (found.next(), found.next()) {
        (Some(at), None) => Some(at),
        _ => None,
    }
}

fn compact(view: &mut View<'_>) -> Option<u32> {
    let (value, end) = complete_compact_int(view.window(), view.position())?;
    view.seek(end)?;
    Some(value)
}

fn expect(view: &mut View<'_>, bytes: &[u8]) -> Option<()> {
    (view.take(bytes.len())? == bytes).then_some(())
}

fn class_reference(view: &mut View<'_>) -> Option<()> {
    if view.unread().first() == Some(&0xf7) {
        view.skip(1)?;
        compact(view)?;
    }
    Some(())
}

/// A NUL-terminated symbol name of letters, digits and `_`, possibly empty.
fn name(view: &mut View<'_>) -> Option<String> {
    let length = view
        .unread()
        .iter()
        .take(MAX_NAME + 1)
        .position(|&byte| byte == 0)?;
    let bytes = view.take(length)?;
    view.skip(1)?;
    bytes
        .iter()
        .all(|byte| byte.is_ascii_alphanumeric() || *byte == b'_')
        .then(|| bytes.iter().map(|&byte| char::from(byte)).collect())
}

/// The `f8 <count> f7 <class> fb` array opener.
fn array(view: &mut View<'_>) -> Option<usize> {
    expect(view, &[0xf8])?;
    let count = usize::try_from(compact(view)?).ok()?;
    expect(view, &[0xf7])?;
    compact(view)?;
    expect(view, &[0xfb])?;
    Some(count)
}

/// A positional symbol row from its `e3` to the `e3` of its `value`.
fn row_head(view: &mut View<'_>) -> Option<(String, u8)> {
    expect(view, &[0xe3])?;
    class_reference(view)?;
    let name = name(view)?;
    let class = view.u8().filter(|class| *class < 0x80)?;
    match view.u8()? {
        0x88 => view.skip(1)?,
        0xeb => view.skip(4)?,
        _ => return None,
    }
    expect(view, &[0xe3])?;
    Some((name, class))
}

/// A real value after its row's `e3`.
fn real_value(view: &mut View<'_>) -> Option<f64> {
    expect(view, &[REAL_VALUE])?;
    if view.unread().starts_with(VALUE_LABEL) {
        view.skip(VALUE_LABEL.len())?;
    } else {
        class_reference(view)?;
    }
    let head = view.u8()?;
    crate::assembly::frame_scalar(head, view).filter(|value| value.is_finite())
}

/// The rows of the model symbol set, `relsym_set_arr` element 0. The row
/// count includes the labeled prototype and the null slots after the last row.
/// A null slot between rows leaves fewer rows than the count and reads none.
fn parameter_symbols(payload: &[u8]) -> Option<Vec<UserParameter>> {
    let sets = unique(payload, SET_ARRAY)?;
    let table = find_from(payload, SYMBOL_TABLE, sets)?;
    let header = payload.get(sets..table)?;
    find_iter(header, PARAMETER_SET_FIELD).next()?;
    let mut view = View::over_retained(payload);
    view.seek(table.checked_add(SYMBOL_TABLE.len())?)?;
    let count = array(&mut view)?;
    let start = view.position();
    let end = find_from(payload, ALTERNATE_TABLE, start)?;
    let region = payload.get(..end)?;

    let prototype = find_from(region, PROTOTYPE_NAME, start)?;
    let mut view = View::over_retained(region);
    view.seek(prototype.checked_add(PROTOTYPE_NAME.len())?)?;
    let mut rows = vec![UserParameter {
        name: name(&mut view)?,
        value: None,
    }];
    let mut at = view.position();
    while let Some(next) = find_from(region, b"\xe3", at) {
        let mut view = View::over_retained(region);
        view.seek(next)?;
        at = next.checked_add(1)?;
        let Some((name, _)) = row_head(&mut view) else {
            continue;
        };
        let value = real_value(&mut view);
        rows.push(UserParameter { name, value });
    }
    // A null slot after the last row follows its `kind_of_val` and
    // `kind_of_bak_val`.
    let mut tail = region;
    let mut nulls = 0usize;
    while let Some(rest) = tail.strip_suffix(b"\xe1") {
        nulls = nulls.checked_add(1)?;
        tail = rest;
    }
    if !tail.ends_with(b"\x01\x01") {
        nulls = 0;
    }
    (rows.len().checked_add(nulls)? == count).then_some(rows)
}

/// The rows of the dimension symbol set.
fn dimension_symbols(payload: &[u8]) -> Option<Vec<DimensionSymbol>> {
    let set = unique(payload, DIMENSION_SET)?;
    let mut view = View::over_retained(payload);
    view.seek(set.checked_add(DIMENSION_SET.len())?)?;
    let count = array(&mut view)?;
    let start = view.position();
    let end = find_from(payload, RESTRICT_TABLE, start).unwrap_or(payload.len());
    let region = payload.get(..end)?;
    let mut rows = Vec::new();
    let mut at = start;
    while let Some(next) = find_from(region, b"\xe3", at) {
        let mut view = View::over_retained(region);
        view.seek(next)?;
        at = next.checked_add(1)?;
        let Some((name, DIMENSION_SYMBOL_CLASS)) = row_head(&mut view) else {
            continue;
        };
        let id = name
            .strip_prefix('D')
            .filter(|digits| digits.bytes().all(|byte| byte.is_ascii_digit()))
            .and_then(|digits| digits.parse().ok());
        rows.push(DimensionSymbol {
            id,
            value: real_value(&mut view),
        });
    }
    (rows.len() == count).then_some(rows)
}

/// The statements of the one current code tree. A byte outside the read
/// productions reads none.
fn code_tree(payload: &[u8]) -> Option<Vec<Relation>> {
    let open = unique(payload, CODE_TREE)?.checked_add(CODE_TREE.len())?;
    let close = find_from(payload, BACKUP_TREE, open)?;
    let tree = unlabeled(payload.get(open..close)?);
    let mut view = View::over_retained(&tree);
    let mut statements = Vec::new();
    let mut terms = Vec::new();
    let mut dimension_set = None;
    while let Some(&first) = view.unread().first() {
        let node = matches!(view.unread(), [0xe3, 0x04 | 0x08 | 0x20 | 0xeb, ..]);
        if view.unread().starts_with(b"\xe3\x97\xcf") {
            view.skip(3)?;
            compact(&mut view)?;
            expect(&mut view, &[0xe1])?;
            statements.push(statement(std::mem::take(&mut terms))?);
        } else if node {
            if terms.len() == MAX_TERMS {
                return None;
            }
            terms.push(tree_node(&mut view, &mut dimension_set)?);
        } else {
            match first {
                0x00..=0x02 | 0xe1..=0xe3 | 0xf1 | 0xf2 => view.skip(1)?,
                0xf7 => class_reference(&mut view)?,
                _ => return None,
            }
        }
    }
    terms.is_empty().then_some(statements)
}

/// `tree` without the field labels `e0 <type> <name> 00` of its prototype
/// records and the `f1..f3` framing byte after a label.
fn unlabeled(tree: &[u8]) -> Vec<u8> {
    let mut out = Vec::with_capacity(tree.len());
    let mut rest = tree;
    while let Some((&first, tail)) = rest.split_first() {
        if let [0xe0, 0x00..=0x12, label @ ..] = rest {
            let length = label
                .iter()
                .position(|byte| !(byte.is_ascii_alphanumeric() || b"_()".contains(byte)))
                .filter(|length| *length != 0);
            if let Some(after) = length
                .and_then(|length| label.get(length..))
                .and_then(|end| end.strip_prefix(b"\x00"))
            {
                rest = match after {
                    [0xf1..=0xf3, after @ ..] => after,
                    after => after,
                };
                continue;
            }
        }
        out.push(first);
        rest = tail;
    }
    out
}

enum Node {
    Term(Term),
    Operator(u32),
}

/// One `e3 <data type>` node.
fn tree_node(view: &mut View<'_>, dimension_set: &mut Option<u32>) -> Option<Node> {
    expect(view, &[0xe3])?;
    match view.u8()? {
        // `loc_handler`: null `own_id`, set type, set index, symbol index.
        0x08 => {
            class_reference(view)?;
            expect(view, &[0xe3])?;
            class_reference(view)?;
            expect(view, &[0xf6])?;
            let set_type = compact(view)?;
            let set = compact(view)?;
            let index = usize::try_from(compact(view)?).ok()?;
            expect(view, b"\x00\xf6\xf6\xe1?")?;
            let source = name_with_spaces(view)?;
            source
                .bytes()
                .all(|byte| byte.is_ascii_digit() || byte == b' ')
                .then_some(())?;
            let symbol = match set_type {
                PARAMETER_SET_TYPE if set == 0 => Symbol::Parameter(index),
                DIMENSION_SET_TYPE if set != 0 && *dimension_set.get_or_insert(set) == set => {
                    Symbol::Dimension(index)
                }
                _ => return None,
            };
            Some(Node::Term(Term::Symbol(symbol)))
        }
        // `const_val`: value type, value, source text.
        0x04 => {
            class_reference(view)?;
            expect(view, &[0xe3])?;
            class_reference(view)?;
            let text = match view.u8()? {
                0x34 => {
                    class_reference(view)?;
                    compact(view)?;
                    if view.unread().first() == Some(&0xf1) {
                        view.skip(1)?;
                    }
                    class_reference(view)?;
                    name_with_spaces(view)?
                }
                REAL_VALUE => {
                    class_reference(view)?;
                    real_text(view)?
                }
                _ => return None,
            };
            let number = text
                .parse::<f64>()
                .ok()
                .filter(|number| number.is_finite())?;
            Some(Node::Term(Term::Number(number)))
        }
        // `op_code`: code, symbol, operand word.
        0x20 => {
            class_reference(view)?;
            let code = compact(view)?;
            class_reference(view)?;
            let symbol = name_with_spaces(view)?;
            expect(view, &[0xe1])?;
            let word = view.u8()?;
            [ASSIGN, MULTIPLY, DIVIDE, NEGATE]
                .contains(&(code, symbol.trim_end().as_bytes(), word))
                .then_some(Node::Operator(code))
        }
        // `func_call`: `code` 0x76, `ext_func_id` 1, null `postfix_id`, name.
        0xeb => {
            expect(view, b"\x01\x00\x00\x10")?;
            class_reference(view)?;
            expect(view, &[0xe3])?;
            class_reference(view)?;
            expect(view, b"\x76\x01\xf6")?;
            if view.unread().first() == Some(&0xf1) {
                view.skip(1)?;
            }
            class_reference(view)?;
            (name_with_spaces(view)?.trim_end() == "SMT_THICKNESS")
                .then_some(Node::Term(Term::SheetThickness))
        }
        _ => None,
    }
}

/// NUL-terminated printable ASCII.
fn name_with_spaces(view: &mut View<'_>) -> Option<String> {
    let length = view.unread().iter().position(|&byte| byte == 0)?;
    let bytes = view.take(length)?;
    view.skip(1)?;
    bytes
        .iter()
        .all(|byte| byte.is_ascii_graphic() || *byte == b' ')
        .then(|| bytes.iter().map(|&byte| char::from(byte)).collect())
}

/// The source text of a real constant: the longest run of digits and `.` that
/// ends at the first NUL which closes the node, after at least one scalar byte.
fn real_text(view: &mut View<'_>) -> Option<String> {
    let bytes = view.unread();
    let numeric = |byte: &u8| byte.is_ascii_digit() || *byte == b'.';
    for start in 1..=MAX_SCALAR {
        let tail = bytes.get(start..)?;
        let length = tail.iter().take(MAX_TEXT).position(|byte| !numeric(byte));
        let Some(length) = length.filter(|length| *length != 0) else {
            continue;
        };
        if matches!(tail.get(length..), Some([0x00, 0xe1 | 0xe3, ..])) {
            view.skip(start)?;
            return name_with_spaces(view);
        }
    }
    None
}

/// The assignment of one statement's postfix nodes: the target symbol, the
/// value, and `=`.
fn statement(nodes: Vec<Node>) -> Option<Relation> {
    let mut nodes = nodes.into_iter();
    let Node::Term(Term::Symbol(target)) = nodes.next()? else {
        return None;
    };
    let mut stack = Vec::new();
    while let Some(node) = nodes.next() {
        match node {
            Node::Term(term) => stack.push(term),
            Node::Operator(code) if code == ASSIGN.0 => {
                let value = stack.pop()?;
                return (stack.is_empty() && nodes.next().is_none())
                    .then_some(Relation { target, value });
            }
            Node::Operator(code) if code == NEGATE.0 => {
                let operand = stack.pop()?;
                stack.push(Term::Negate(Box::new(operand)));
            }
            Node::Operator(code) => {
                let right = Box::new(stack.pop()?);
                let left = Box::new(stack.pop()?);
                stack.push(if code == MULTIPLY.0 {
                    Term::Multiply(left, right)
                } else {
                    Term::Divide(left, right)
                });
            }
        }
    }
    None
}

#[cfg(test)]
pub(crate) mod tests;
