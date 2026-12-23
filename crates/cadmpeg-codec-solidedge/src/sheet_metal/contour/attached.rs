// SPDX-License-Identifier: Apache-2.0
//! Contour flanges on an edge (`docs/formats/solidedge.md` §15.8): a
//! `JMContourFlangeFunction` feature keeps its native operation, which holds
//! the thickness, the bend and the relief of the flange as native options.
//!
//! The edge selection, the extent and the thickness side have no settled
//! reading, so the feature adds `sheet-metal.contour-flange-unread`. Stored
//! lengths are metres; the design states millimetres.

use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::options::{NativeOption, NativeOptions};
use cadmpeg_ir::document::CadIr;
use cadmpeg_ir::report::loss::LossNote;
use cadmpeg_ir::scalar::FiniteReal;

use super::unread;
use crate::extents::optional_double_slot;
use crate::features::{feature_id, Listed};
use crate::layout::attached_contour_slots as slots;
use crate::loss::SolidEdgeLossCode;
use crate::psm::{Cluster, TypeTable};
use crate::sheet_metal::{code_of, features_of, millimetres, option_key};

/// The function of a contour flange on an edge.
const FUNCTION: &str = "JMContourFlangeFunction";

/// How a slot value is stated.
#[derive(Clone, Copy)]
enum Form {
    /// A length greater than zero.
    Positive,
    /// A length of zero or more.
    Length,
    Real,
    Code,
}

/// The settled slots: offset, native option and form.
const SETTLED: [(usize, &str, Form); 4] = [
    (slots::THICKNESS, "thickness", Form::Positive),
    (slots::EXTENT_KIND, "extent_kind", Form::Code),
    (slots::RADIUS, "inside_bend_radius", Form::Positive),
    (slots::NEUTRAL_FACTOR, "neutral_factor", Form::Real),
];
/// The relief slots, which are read by assumption.
const RELIEF: [(usize, &str, Form); 4] = [
    (slots::RELIEF_TYPE, "relief_type", Form::Code),
    (slots::RELIEF_WIDTH, "relief_width", Form::Length),
    (slots::RELIEF_LENGTH, "relief_length", Form::Length),
    (slots::CORNER_RELIEF, "corner_relief", Form::Code),
];

fn stated(value: f64, form: Form) -> Option<NativeOption> {
    match form {
        Form::Positive if value <= 0.0 => None,
        Form::Length if value < 0.0 => None,
        Form::Positive | Form::Length => {
            millimetres(value).map(|length| NativeOption::Length(Dimension::Literal(length)))
        }
        Form::Real => {
            FiniteReal::new(value).map(|real| NativeOption::Real(Dimension::Literal(real)))
        }
        Form::Code => code_of(value).map(|code| NativeOption::Integer(Dimension::Literal(code))),
    }
}

/// State the readable slots of each contour flange on an edge as native
/// options. A slot that does not read adds `sheet-metal.contour-flange-unread`.
pub(crate) fn project(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    listed: &[Listed],
    ir: &mut CadIr,
    losses: &mut Vec<LossNote>,
) {
    for (entry, object, end) in features_of(cluster, types, listed, FUNCTION) {
        let read = |table: &[(usize, &str, Form)], losses: &mut Vec<LossNote>| {
            let mut options = NativeOptions::new();
            for &(after, name, form) in table {
                let value = optional_double_slot(cluster, types, &object, end, after, name)
                    .and_then(|value| value.ok_or_else(|| format!("the {name} slot is empty")))
                    .and_then(|value| {
                        stated(value, form)
                            .ok_or_else(|| format!("the {name} {value} is not a value of its slot"))
                    });
                match value {
                    Ok(value) => {
                        if let Some(key) = option_key(name) {
                            options.insert(key, value);
                        }
                    }
                    Err(reason) => unread(losses, entry, &reason),
                }
            }
            options
        };
        let mut options = read(&SETTLED, losses);
        let relief = read(&RELIEF, losses);
        if !relief.is_empty() {
            losses.push(
                SolidEdgeLossCode::SheetMetalContourReliefAssumed.note(format!(
                    "the relief slots of the contour flange of feature object {entry:#x} are assumed \
                     to be relief type, relief width, relief length and corner relief, in this \
                     order; the values are native options"
                )),
            );
        }
        options.extend(relief);
        losses.push(
            SolidEdgeLossCode::SheetMetalContourFlangeUnread.note(format!(
                "the contour flange of feature object {entry:#x} stays a native operation: its \
                 edges, extent and thickness side are not stated"
            )),
        );
        let id = feature_id(entry);
        if let Some(feature) = ir.design.features.iter_mut().find(|f| f.id == id) {
            if let FeatureOperation::Native { native_options, .. } =
                &mut feature.definition.operation
            {
                native_options.extend(options);
            }
            feature.unstated = Some(cadmpeg_ir::topology::Unstated::Members);
        }
    }
}

#[cfg(test)]
mod tests;
