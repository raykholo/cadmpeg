// SPDX-License-Identifier: Apache-2.0
//! The miter and the bend method of a base contour flange
//! (`docs/formats/solidedge.md` §15.5), as native options.

use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::options::{NativeOption, NativeOptions};
use cadmpeg_ir::scalar::Angle;

use crate::extents::{double_slot, is, optional_double_slot};
use crate::layout::contour_slots;
use crate::psm::{Cluster, Object, TypeTable};
use crate::sheet_metal::{
    code_of, millimetres, option_key, METHOD_BEND_ALLOWANCE, METHOD_BEND_DEDUCTION,
    METHOD_NEUTRAL_FACTOR,
};

/// The miter positions.
const MITER_NONE: i64 = 44;
const MITER_START: i64 = 29;
const MITER_END: i64 = 30;
const MITER_BOTH: i64 = 6;
/// The miter types, the miter sides, the kinds of the miter value and the
/// types of the miter cut.
const TYPES: [i64; 2] = [76, 77];
const SIDES: [i64; 2] = [1, 2];
pub(super) const VALUE_KINDS: [i64; 2] = [78, 79];
pub(super) const CUT_TYPES: [i64; 4] = [76, 77, 80, 81];

/// The slots of one feature.
pub(super) struct Slots<'a, 'b> {
    pub(super) cluster: &'a Cluster<'b>,
    pub(super) types: &'a TypeTable,
    pub(super) object: &'a Object<'b>,
    pub(super) end: usize,
}

impl Slots<'_, '_> {
    pub(super) fn double(&self, after: usize, what: &str) -> Result<f64, String> {
        double_slot(self.cluster, self.types, self.object, self.end, after, what)
    }

    /// A whole-number code, kept as the native option `name`.
    fn code(
        &self,
        after: usize,
        name: &str,
        what: &str,
        options: &mut NativeOptions,
    ) -> Result<i64, String> {
        let value = self.double(after, what)?;
        let code = code_of(value).ok_or_else(|| format!("the {what} {value} is not a code"))?;
        if let Some(key) = option_key(name) {
            options.insert(key, NativeOption::Integer(Dimension::Literal(code)));
        }
        Ok(code)
    }
}

/// What a flange states of its miter.
pub(super) struct Miter {
    /// The miter position reads and is that of a flange with a miter.
    pub(super) present: bool,
    /// The fields that the typed operation does not state.
    pub(super) unread: Vec<String>,
}

/// The miter of the flange. The type, side, value and cut slots describe a
/// mitred end, so they are options only where the position names one.
pub(super) fn miter(slots: &Slots<'_, '_>, options: &mut NativeOptions) -> Miter {
    let position = slots.code(
        contour_slots::MITER_POSITION,
        "miter_position",
        "miter position",
        options,
    );
    let ends = match position {
        Ok(MITER_NONE) => {
            return Miter {
                present: false,
                unread: Vec::new(),
            }
        }
        Err(reason) => {
            return Miter {
                present: false,
                unread: vec![reason],
            }
        }
        Ok(MITER_START) => "the start of the flange has a miter".to_owned(),
        Ok(MITER_END) => "the end of the flange has a miter".to_owned(),
        Ok(MITER_BOTH) => "the start and the end of the flange have a miter".to_owned(),
        Ok(other) => format!("the miter position {other} is not a position of §15.5"),
    };
    let mut unread = vec![format!("{ends}; CadIr has no miter for a contour flange")];
    for (after, name, what, known) in [
        (
            contour_slots::MITER_TYPE_1,
            "miter_type_1",
            "first miter type",
            &TYPES[..],
        ),
        (
            contour_slots::MITER_TYPE_2,
            "miter_type_2",
            "second miter type",
            &TYPES[..],
        ),
        (
            contour_slots::MITER_SIDE_1,
            "miter_side_1",
            "first miter side",
            &SIDES[..],
        ),
        (
            contour_slots::MITER_SIDE_2,
            "miter_side_2",
            "second miter side",
            &SIDES[..],
        ),
        (
            contour_slots::MITER_CUT_TYPE,
            "miter_cut_type",
            "miter cut type",
            &CUT_TYPES[..],
        ),
    ] {
        match slots.code(after, name, what, options) {
            Ok(code) if known.contains(&code) => {}
            Ok(code) => unread.push(format!("the {what} {code} is not a type of §15.5")),
            Err(reason) => unread.push(reason),
        }
    }
    for (kind_at, kind_name, angle_at, angle_name, what) in [
        (
            contour_slots::MITER_VALUE_KIND_1,
            "miter_value_kind_1",
            contour_slots::MITER_ANGLE_1,
            "miter_angle_1",
            "first miter angle",
        ),
        (
            contour_slots::MITER_VALUE_KIND_2,
            "miter_value_kind_2",
            contour_slots::MITER_ANGLE_2,
            "miter_angle_2",
            "second miter angle",
        ),
    ] {
        let angle = slots
            .code(kind_at, kind_name, &format!("kind of the {what}"), options)
            .and_then(|kind| {
                if VALUE_KINDS.contains(&kind) {
                    slots.double(angle_at, what)
                } else {
                    Err(format!("the kind {kind} of the {what} is not 78 or 79"))
                }
            })
            .and_then(|value| {
                Angle::new(value).ok_or_else(|| format!("the {what} {value} is not finite"))
            });
        match angle {
            Ok(angle) => {
                if let Some(key) = option_key(angle_name) {
                    options.insert(key, NativeOption::Angle(Dimension::Literal(angle)));
                }
            }
            Err(reason) => unread.push(reason),
        }
    }
    Miter {
        present: true,
        unread,
    }
}

/// The bend method of the flange, with the bend deduction or the bend
/// allowance where the method selects one. `Ok(Some(_))` names the value that
/// governs in place of the neutral factor. A flange that names no object for
/// the method states none.
pub(super) fn bend_method(
    slots: &Slots<'_, '_>,
    options: &mut NativeOptions,
) -> Result<Option<&'static str>, String> {
    let Some(stored) = optional_double_slot(
        slots.cluster,
        slots.types,
        slots.object,
        slots.end,
        contour_slots::BEND_METHOD,
        "bend method",
    )?
    else {
        return Ok(None);
    };
    let (code, value) = if is(stored, METHOD_NEUTRAL_FACTOR) {
        (0, None)
    } else if is(stored, METHOD_BEND_DEDUCTION) {
        (
            1,
            Some((
                contour_slots::BEND_DEDUCTION,
                "bend_deduction",
                "bend deduction",
            )),
        )
    } else if is(stored, METHOD_BEND_ALLOWANCE) {
        (
            2,
            Some((
                contour_slots::BEND_ALLOWANCE,
                "bend_allowance",
                "bend allowance",
            )),
        )
    } else {
        return Err(format!("the bend method {stored} is not a method of §15.1"));
    };
    if let Some(key) = option_key("bend_method") {
        options.insert(key, NativeOption::Integer(Dimension::Literal(code)));
    }
    let Some((after, name, what)) = value else {
        return Ok(None);
    };
    let metres = slots.double(after, what)?;
    let length = millimetres(metres).ok_or_else(|| format!("the {what} {metres} is not finite"))?;
    if let Some(key) = option_key(name) {
        options.insert(key, NativeOption::Length(Dimension::Literal(length)));
    }
    Ok(Some(what))
}
