// SPDX-License-Identifier: Apache-2.0
//! `0x2a` `ruled_srf` rows whose two rails are interpolation splines.

use super::fillet::{
    read_named_field_prefix, read_named_spline_block, read_positional_spline_block,
    read_scalars_with, skip_optional_ref, AngularLiterals, InterpolationSpline,
};
use crate::psb;

/// Scalars of the envelope: two chart corners and two box corners.
const ENVELOPE_SCALARS: usize = 10;
/// The `local_sys` of a surface whose rails are in model coordinates.
const MODEL_FRAME: [f64; 12] = [1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0];
/// The token that ends a curve compound without a next curve.
const CURVE_END: u8 = 0xf2;
/// The null token.
const NULL: u8 = 0xf1;

/// The two rails of a ruled surface. The surface point at `(u, v)` is
/// `(1 - v) first(u) + v second(u)`.
#[derive(Debug, Clone, PartialEq)]
pub(crate) struct RuledSplineCarrier {
    /// The rail at `v = 0`.
    pub(crate) first: InterpolationSpline,
    /// The rail at `v = 1`.
    pub(crate) second: InterpolationSpline,
}

/// A decoded row body with the point count that the next spline inherits.
pub(super) struct RuledSplineBody {
    pub(super) carrier: RuledSplineCarrier,
    pub(super) point_count: usize,
    /// Offset of the `e3` that closes the surface compound.
    pub(super) close: usize,
    pub(super) named: bool,
}

/// Read a spline-rail body from its envelope. `inherited_count` is the point
/// count of the last spline before the row; a spline without a stored count
/// has it.
pub(super) fn decode(body: &[u8], inherited_count: Option<usize>) -> Option<RuledSplineBody> {
    let literals = AngularLiterals::RuledSpline;
    let (_, envelope_end) = read_scalars_with(body, 0, ENVELOPE_SCALARS, literals)?;
    let cursor = skip_optional_ref(body, envelope_end)?;
    let named = body.get(cursor) == Some(&psb::token::NAMED_RECORD);
    let field = |cursor: usize, name: &str| {
        if named {
            read_named_field_prefix(body, cursor, name).map(|(_, end)| end)
        } else {
            Some(cursor)
        }
    };
    let cursor = open(body, field(cursor, "srf_prim_ptr(ruled_srf)")?)?;
    let mut cursor = field(cursor, "local_sys")?;
    if named {
        (body.get(cursor..cursor.checked_add(3)?) == Some(&[0xf9, 0x04, 0x03])).then_some(())?;
        cursor += 3;
    }
    let (frame, cursor) = read_scalars_with(body, cursor, MODEL_FRAME.len(), literals)?;
    (frame == MODEL_FRAME).then_some(())?;
    let (height, cursor) = read_scalars_with(body, field(cursor, "height")?, 1, literals)?;
    (height == [0.0]).then_some(())?;
    let cursor = open(body, field(cursor, "curve_1(spline)")?)?;
    let (first, cursor) = if named {
        read_named_spline_block(body, cursor, literals)?
    } else {
        read_positional_spline_block(body, cursor, inherited_count, false, literals)?
    };
    let mut cursor = field(cursor, "curve_2(spline)")?;
    (body.get(cursor) == Some(&NULL)).then_some(())?;
    cursor += 1;
    // The named form opens the compound before its entity reference, the
    // positional form after it.
    let cursor = if named {
        skip_optional_ref(body, open(body, cursor)?)?
    } else {
        open(body, skip_optional_ref(body, cursor)?)?
    };
    let (second, cursor) =
        read_positional_spline_block(body, cursor, Some(first.params.len()), false, literals)?;
    (body.get(cursor) == Some(&CURVE_END)).then_some(())?;
    let close = skip_optional_ref(body, cursor + 1)?;
    (body.get(close) == Some(&psb::token::COMPOUND_CLOSE)).then_some(())?;
    (ascending(&first.params) && ascending(&second.params)).then_some(())?;
    (first.params.first() == second.params.first() && first.params.last() == second.params.last())
        .then_some(())?;
    Some(RuledSplineBody {
        point_count: second.params.len(),
        carrier: RuledSplineCarrier { first, second },
        close,
        named,
    })
}

fn open(body: &[u8], cursor: usize) -> Option<usize> {
    (body.get(cursor) == Some(&psb::token::COMPOUND_CLOSE)).then_some(cursor + 1)
}

fn ascending(params: &[f64]) -> bool {
    params.windows(2).all(|pair| pair[0] < pair[1])
}
