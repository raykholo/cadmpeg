// SPDX-License-Identifier: Apache-2.0
use super::{model_relations, DimensionSymbol, Relation, Symbol, Term, UserParameter};

/// `d7=WIDTH`, the labeled prototype statement.
const FIRST: &[u8] = b"\xe3\xe0\x00relcode_tree_child\x00\xe3\xf7\x31\xe3\xe3\xe1\
\xe0\x01node_type\x00\x01\xe0\x00node_data(simple_data)\x00\xe3\xe0\x01type\x00\x08\
\xe0\x00node_val(loc_handler)\x00\xe3\xf7\x32\xf6\x08\x01\x00\x00\xf6\xf6\xe1\
\xe0\x0asrc\x00\xf1?1\x00\
\xe0\x00relcode_tree_next\x00\xf2\xe3\xf7\x31\xe1\x01\xe3\x08\xe3\xf6\x02\x00\x01\x00\xf6\xf6\xe1?1\x00\xe1\
\xf7\x33\x02\xe3\x20\xe0\x01node_val(op_code)\x00\x83\xf0\xf7\x34=\x00\xe1\x03\
\xe0\x00node_data(line_data)\x00\xe3\xe0\x01code\x00\x97\xcf\xe0\x01line_no\x00\x01\
\xe0\x0asrc\x00\xe1\xf2";

/// `d5=WIDTH/2`, a positional statement.
pub(crate) const HALF: &[u8] =
    b"\xf7\x35\xe3\x08\xf7\x36\xe3\xf6\x08\x01\x01\x00\xf6\xf6\xe1?1\x00\
\xe3\xe1\x01\xe3\x08\xe3\xf6\x02\x00\x01\x00\xf6\xf6\xe1?1\x00\
\xe3\xe1\x01\xe3\x04\xf7\x37\xe3\x34\x02\x32\x00\xe1\
\xf7\x33\x02\xe3\x20\x03/\x00\xe1\x02\
\xe3\x20\x83\xf0=\x00\xe1\x03\
\xf7\x38\xe3\x97\xcf\x02\xe1\xe1\x00\xe3\x00\x00\xe1\xe1";

/// A `LargeText` payload with the user parameter `WIDTH`, whose stored scalar
/// is `width`, the dimensions `d7` of value 20 and `d5` of value 10, and the
/// code tree `FIRST` with `rest`. `rows` is the model symbol row count.
pub(crate) fn large_text(width: &[u8], rows: u8, rest: &[u8]) -> Vec<u8> {
    let mut payload = b"\xe0\x00relsym_set_arr\x00\xf8\x02\xf7\x08\xfb\xe3\
\xe0\x01id\x00\xf6\xe0\x01type\x00\x02\xe0\x0aname\x00\xe1\xe0\x00symtbl\x00\xf8"
        .to_vec();
    payload.push(rows);
    payload.extend_from_slice(
        b"\xf7\x0d\xfb\xe3\xe0\x0aname\x00\x00\xe0\x01sym_class\x00'\x01\x01\
\xe3WIDTH\x00'\x88\x00\xe3\x32\xf7\x20",
    );
    payload.extend_from_slice(width);
    payload.extend_from_slice(b"\x01\x01\xe0\x00alt_symtbl\x00\xe0\x00relset_code_tree\x00");
    payload.extend_from_slice(FIRST);
    payload.extend_from_slice(rest);
    payload.extend_from_slice(
        b"\xe0\x00relset_bak_code_tree\x00\xe3\xf6\x08\xe1\x00\xf8\x02\xf7\x0d\xfb\
\xe3\xf7\x0eD7\x00\"\x88\x00\xe3\x32\xf7\x20\x2f\x34\x00\
\xe3D5\x00\"\x88\x00\xe3\x32\x2f\x24\x00\
\xe0\x00restrict_table\x00",
    );
    payload
}

/// The stored scalar 20.
pub(crate) const TWENTY: &[u8] = b"\x2f\x34\x00";

fn parameter(index: usize) -> Term {
    Term::Symbol(Symbol::Parameter(index))
}

#[test]
fn a_code_tree_reads_its_statements_and_symbols() {
    let relations = model_relations(&large_text(TWENTY, 2, HALF)).expect("relations");
    assert_eq!(
        relations.parameters.get(1),
        Some(&UserParameter {
            name: "WIDTH".to_owned(),
            value: Some(20.0),
        })
    );
    assert_eq!(
        relations.dimensions,
        [
            DimensionSymbol {
                id: Some(7),
                value: Some(20.0),
            },
            DimensionSymbol {
                id: Some(5),
                value: Some(10.0),
            },
        ]
    );
    assert_eq!(
        relations.statements,
        Some(vec![
            Relation {
                target: Symbol::Dimension(0),
                value: parameter(1),
            },
            Relation {
                target: Symbol::Dimension(1),
                value: Term::Divide(Box::new(parameter(1)), Box::new(Term::Number(2.0))),
            },
        ])
    );
}

#[test]
fn a_negated_sheet_thickness_and_a_real_constant_read() {
    // `d5=-SMT_THICKNESS*0.5`
    let rest: &[u8] = b"\xf7\x35\xe3\x08\xf7\x36\xe3\xf6\x08\x01\x01\x00\xf6\xf6\xe1?1\x00\
\xe3\xe1\x02\xe3\xeb\x01\x00\x00\x10\xf7\x39\xe3\x76\x01\xf6SMT_THICKNESS\x00\xe1\
\xf7\x33\x02\xe3\x20\x83\xf9-\x00\xe1\x02\
\xe3\xe1\x01\xe3\x04\xf7\x37\xe3\x32\xf7\x20\x0e0.5\x00\xe1\
\xf7\x33\x02\xe3\x20\x02*\x00\xe1\x02\
\xe3\x20\x83\xf0=\x00\xe1\x03\
\xf7\x38\xe3\x97\xcf\x02\xe1\xe1\x00\xe3\x00\x00\xe1\xe1";
    let relations = model_relations(&large_text(TWENTY, 2, rest)).expect("relations");
    let statements = relations.statements.expect("statements");
    assert_eq!(
        statements.get(1).map(|statement| &statement.value),
        Some(&Term::Multiply(
            Box::new(Term::Negate(Box::new(Term::SheetThickness))),
            Box::new(Term::Number(0.5)),
        ))
    );
}

#[test]
fn an_unread_node_or_operator_reads_no_statement() {
    let text_constant = HALF
        .windows(4)
        .position(|window| window == b"\xe3\x34\x02\x32")
        .expect("constant");
    let mut unknown_type = HALF.to_vec();
    unknown_type[text_constant + 1] = 0x33;
    let slash = HALF
        .iter()
        .position(|&byte| byte == b'/')
        .expect("operator");
    let mut unknown_operator = HALF.to_vec();
    unknown_operator[slash] = b'^';
    for rest in [unknown_type, unknown_operator] {
        let relations = model_relations(&large_text(TWENTY, 2, &rest)).expect("relations");
        assert_eq!(relations.statements, None);
    }
}

#[test]
fn a_symbol_row_count_that_the_rows_do_not_give_reads_no_statement() {
    let relations = model_relations(&large_text(TWENTY, 3, HALF)).expect("relations");
    assert_eq!(relations.statements, None);
}

#[test]
fn a_long_run_of_row_openers_without_a_nul_adds_no_row() {
    let mut scalar = TWENTY.to_vec();
    scalar.extend(std::iter::repeat_n(0xe3, 1 << 16));
    assert_eq!(
        model_relations(&large_text(&scalar, 2, HALF)),
        model_relations(&large_text(TWENTY, 2, HALF))
    );
}

#[test]
fn a_payload_without_a_code_tree_has_no_relations() {
    assert_eq!(model_relations(b"\xe0\x00relsym_set_arr\x00"), None);
}
