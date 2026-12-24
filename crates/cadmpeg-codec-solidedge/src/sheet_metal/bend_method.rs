// SPDX-License-Identifier: Apache-2.0
//! The bend method of a feature (`docs/formats/solidedge.md` §15.3): the slot
//! of the method, the slots of the three values and the relations that bind
//! them to the document variables (§15.1). The flange, the base contour flange
//! and the attached contour flange store the same objects at different offsets.

use std::collections::BTreeSet;

use cadmpeg_core::decode::View;
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::ops::sheet_metal::SheetMetalRule;
use cadmpeg_ir::design::options::{NativeOption, NativeOptions};
use cadmpeg_ir::report::loss::LossNote;
use cadmpeg_ir::scalar::FiniteReal;

use super::{
    millimetres, option_key, METHOD_BEND_ALLOWANCE, METHOD_BEND_DEDUCTION, METHOD_CODE_MAX,
    METHOD_NEUTRAL_FACTOR,
};
use crate::extents::{double_slot, is, slot};
use crate::layout::standard_relation;
use crate::loss::SolidEdgeLossCode;
use crate::psm::{Cluster, Object, TypeTable};

/// The class of the object that binds a feature value to a document variable.
const RELATION_CLASS: &str = "Assoc subsystem Standard Relation implementation";

/// The feature object identifier and the variable object identifier of each
/// relation (§15.3).
pub(super) fn relations(cluster: &Cluster<'_>, types: &TypeTable) -> BTreeSet<(u32, u32)> {
    cluster
        .objects()
        .filter(|object| {
            object.bytes.len() == standard_relation::LEN
                && types.class_name(object.form, object.flags) == Some(RELATION_CLASS)
        })
        .filter_map(|object| {
            let own = View::u32_le_at(object.bytes, standard_relation::OWN_OBJECT)?;
            let variable = View::u32_le_at(object.bytes, standard_relation::VARIABLE_OBJECT)?;
            (variable != 0).then_some((own, variable))
        })
        .collect()
}

/// The feature object identifiers that a relation binds to a document
/// variable.
pub(super) fn bound_objects(relations: &BTreeSet<(u32, u32)>) -> BTreeSet<u32> {
    relations.iter().map(|(own, _)| *own).collect()
}

/// The slots of one feature, by their distance from the end of the function
/// name.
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

    /// Whether a relation binds the object in the slot to a document variable.
    pub(super) fn bound(&self, after: usize, bound: &BTreeSet<u32>) -> Result<bool, String> {
        Ok(bound.contains(&slot(self.object, self.end, after)?))
    }
}

/// The distances of the method slot and of the three value slots.
pub(super) struct MethodSlots {
    pub(super) method: usize,
    pub(super) neutral_factor: usize,
    pub(super) bend_deduction: usize,
    pub(super) bend_allowance: usize,
    /// Whether the method slot of a feature can name no object without a loss
    /// where the document states no rule.
    pub(super) optional: bool,
}

/// The rule of the document, and whether the feature names it.
#[derive(Clone, Copy)]
pub(super) struct Governing<'a> {
    pub(super) rule: Option<&'a SheetMetalRule>,
    pub(super) named: bool,
}

impl Governing<'_> {
    /// Whether the document states a rule without a bend method (§15.1).
    fn lacks_method(&self) -> bool {
        self.rule.is_some_and(|rule| {
            option_key("bend_method").is_some_and(|key| !rule.source_settings.contains_key(&key))
        })
    }
}

/// What the slots of a feature state about its bend method.
#[derive(Default)]
pub(super) struct BendMethod {
    pub(super) options: NativeOptions,
    /// The loss for a method or a value that only the options state.
    pub(super) native: Option<LossNote>,
    /// Why a stated field does not read.
    pub(super) unread: Vec<String>,
}

/// The bend method of feature object `object` and the value it selects, as
/// native options. A feature whose method and value follow the document
/// variables of the rule it names states no option. Where the method slot does
/// not read, the options state the neutral factor without a method.
pub(super) fn read(
    slots: &Slots<'_, '_>,
    at: &MethodSlots,
    object: u32,
    bound: &BTreeSet<u32>,
    governing: Governing<'_>,
) -> BendMethod {
    let mut found = BendMethod::default();
    let neutral_factor = ("neutral_factor", "neutral factor", at.neutral_factor);
    let (code, (name, what, value_at)) = match slots.double(at.method, "bend method") {
        Ok(code) if is(code, METHOD_NEUTRAL_FACTOR) => (Some(code), neutral_factor),
        Ok(code) if is(code, METHOD_BEND_DEDUCTION) => (
            Some(code),
            ("bend_deduction", "bend deduction", at.bend_deduction),
        ),
        Ok(code) if is(code, METHOD_BEND_ALLOWANCE) => (
            Some(code),
            ("bend_allowance", "bend allowance", at.bend_allowance),
        ),
        Ok(code) => {
            found
                .unread
                .push(format!("the bend method {code} is not a method of §15.1"));
            (None, neutral_factor)
        }
        Err(reason) => {
            let empty = governing.rule.is_none()
                && at.optional
                && !slot(slots.object, slots.end, at.method).is_ok_and(|id| id != 0);
            if !governing.lacks_method() && !empty {
                found.unread.push(reason);
            }
            (None, neutral_factor)
        }
    };
    let follows = |after: usize| matches!(slots.bound(after, bound), Ok(true));
    let own = !follows(value_at) || (code.is_some() && !follows(at.method));
    let stated_rule = governing.rule.is_some();
    if code.is_some() && stated_rule && governing.named && !own {
        return found;
    }
    if let (Some(key), Some(code)) = (
        option_key("bend_method"),
        code.and_then(|code| (0..=METHOD_CODE_MAX).find(|n| is(code, f64::from(*n)))),
    ) {
        found.options.insert(
            key,
            NativeOption::Integer(Dimension::Literal(i64::from(code))),
        );
    }
    let value = slots.double(value_at, what).and_then(|value| {
        let option = if value_at == at.neutral_factor {
            FiniteReal::new(value).map(|value| NativeOption::Real(Dimension::Literal(value)))
        } else {
            millimetres(value).map(|value| NativeOption::Length(Dimension::Literal(value)))
        };
        option.ok_or_else(|| format!("the {what} is not finite"))
    });
    match value {
        Ok(value) => {
            if let Some(key) = option_key(name) {
                found.options.insert(key, value);
            }
        }
        Err(reason) => found.unread.push(reason),
    }
    if code.is_none() && !(own && stated_rule) {
        return found;
    }
    let source = if own {
        "the flange sets its own bend method or value, which governs in place of the rule allowance"
    } else if stated_rule {
        "the feature names no rule for the bend method that it follows"
    } else {
        "the document states no rule for the bend method of the flange"
    };
    found.native = Some(SolidEdgeLossCode::SheetMetalBendValueUnstated.note(format!(
        "{source}; feature object {object:#x} states the {what} method only as native options"
    )));
    found
}
