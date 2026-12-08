// SPDX-License-Identifier: Apache-2.0

use crate::native::attribute_table_rows;
use crate::parameter::{ParameterRecord, Token, TokenValue};

fn record(values: &[TokenValue]) -> ParameterRecord {
    ParameterRecord::from_test_tokens(
        1,
        1..2,
        Vec::new(),
        values.len(),
        values
            .iter()
            .cloned()
            .map(|value| Token { value, span: 0..0 })
            .collect(),
        Vec::new(),
    )
}

#[test]
fn available_values_recover_invalid_counts_and_partial_rows() {
    let definition = record(&[
        TokenValue::Integer(322),
        TokenValue::Omitted,
        TokenValue::Integer(1),
        TokenValue::Integer(1),
        TokenValue::Integer(10),
        TokenValue::Integer(1),
        TokenValue::Integer(2),
    ]);
    for count in [
        TokenValue::Omitted,
        TokenValue::Integer(-1),
        TokenValue::real(1.5),
        TokenValue::String(b"bad".to_vec().into()),
        TokenValue::Integer(i64::MAX),
    ] {
        let instance = record(&[
            TokenValue::Integer(422),
            count,
            TokenValue::Integer(7),
            TokenValue::Integer(8),
            TokenValue::Integer(9),
        ]);
        let grid = attribute_table_rows(1, &instance, 5, Some((&definition, 3, 7)), 2)
            .unwrap()
            .unwrap();
        assert!(grid.recovered);
        assert_eq!(grid.values.len(), 3);
        assert_eq!(grid.values_per_row.get(), 2);
    }
}

#[test]
fn complete_grids_respect_counts_and_primary_end() {
    let definition = record(&[
        TokenValue::Integer(322),
        TokenValue::Omitted,
        TokenValue::Integer(1),
        TokenValue::Integer(1),
        TokenValue::Integer(10),
        TokenValue::Integer(1),
        TokenValue::Integer(2),
    ]);
    for (form, values, end, start, length, recovered) in [
        (
            0,
            vec![TokenValue::Integer(422), TokenValue::Integer(7)],
            2,
            1,
            1,
            true,
        ),
        (
            0,
            vec![
                TokenValue::Integer(422),
                TokenValue::Integer(7),
                TokenValue::Integer(8),
                TokenValue::Integer(9),
            ],
            3,
            1,
            2,
            false,
        ),
        (
            1,
            vec![
                TokenValue::Integer(422),
                TokenValue::Integer(0),
                TokenValue::Integer(7),
            ],
            3,
            2,
            0,
            false,
        ),
        (
            1,
            vec![
                TokenValue::Integer(422),
                TokenValue::Integer(1),
                TokenValue::Integer(7),
                TokenValue::Integer(8),
                TokenValue::Integer(9),
            ],
            4,
            2,
            2,
            false,
        ),
        (
            1,
            vec![TokenValue::Integer(422), TokenValue::Integer(2)],
            2,
            2,
            0,
            true,
        ),
    ] {
        let instance = record(&values);
        let grid = attribute_table_rows(form, &instance, end, Some((&definition, 3, 7)), start)
            .unwrap()
            .unwrap();
        assert_eq!(grid.values.len(), length);
        assert_eq!(grid.recovered, recovered);
    }
}
