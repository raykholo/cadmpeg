// SPDX-License-Identifier: Apache-2.0
//! The zero bytes that a revolve's axis reference leaves before its seven f64.

#![cfg_attr(not(test), deny(clippy::arithmetic_side_effects))]

use super::{axis, isclass, Reader, Res};
use crate::layout::revolution_line_reference_record_tail as record_tail;

/// The zero bytes that end the handle block of a `moCompRefAxis_c` and that its reader leaves
/// unread before the axis.
const HANDLE_REST: usize = 4;

/// Whether the reader stands at the last four zero bytes of a handle block, and the axis (its
/// seven f64 and the zero byte) and the `moRevEndSpec_c` follow them.
fn handle_rest_at(reader: &Reader<'_>) -> Res<bool> {
    let Some(values) = reader.p.checked_add(HANDLE_REST) else {
        return Ok(false);
    };
    let Some(end) = values.checked_add(record_tail::LEN) else {
        return Ok(false);
    };
    Ok(reader.zeros(reader.p, HANDLE_REST)
        && axis::tail_at(reader, values)
        && isclass(reader, end, &["moRevEndSpec_c"])?)
}

/// Reads the last four zero bytes of the handle block of a reference axis, where they stand
/// before a revolve's axis.
pub(super) fn handle_rest(reader: &mut Reader<'_>) -> Res<()> {
    if handle_rest_at(reader)? {
        reader.expect_zeros(HANDLE_REST, "revolve axis handle block end")?;
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use crate::carchive::reader::Stop;
    use crate::test_support::carchive::read_with_classes;
    use cadmpeg_test_support::bytes::push_fields;
    use std::collections::HashMap;

    /// The bytes left after the axis of a revolve that starts with `lead`, in `version`.
    fn left(version: u32, lead: &str, direction: &str) -> Result<usize, Stop> {
        let mut bytes = Vec::new();
        push_fields(
            &mut bytes,
            &format!("{lead} f64:0.5 f64:1 f64:2 f64:3 {direction} 00 01 80 11*8"),
        );
        let classes = HashMap::from([(1, "moRevEndSpec_c".into())]);
        read_with_classes(&bytes, classes, 9, Some(version), |reader| {
            super::super::revolve_axis_tail(reader).map(|()| bytes.len() - reader.p)
        })
    }

    /// The class tag of the `moRevEndSpec_c` and eight bytes.
    const END: usize = 10;
    const UNIT: &str = "f64:0 f64:-1 f64:0";

    #[test]
    fn an_early_revolve_axis_can_follow_the_rest_of_its_handle_block() {
        assert_eq!(left(9_000, "00*4", UNIT), Ok(END));
        assert_eq!(left(9_000, "", UNIT), Ok(END));
        assert_eq!(left(17_000, "00*4", UNIT), Ok(END));
    }

    #[test]
    fn other_bytes_before_an_early_revolve_axis_are_no_handle_block_end() {
        for (lead, direction) in [
            ("00*3 01", UNIT),
            ("00*5", UNIT),
            ("00*4", "f64:0 f64:-2 f64:0"),
        ] {
            assert_ne!(left(9_000, lead, direction), Ok(END), "{lead} {direction}");
        }
    }
}
