// SPDX-License-Identifier: Apache-2.0
//! The result that an older feature stores of an open protrusion: the faces
//! that it created and the box of the body (`docs/formats/solidedge.md` §6.7).

use cadmpeg_core::text::NonBlankString;
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::ids::SketchId;
use cadmpeg_ir::design::ops::shared::{Limit, Span};
use cadmpeg_ir::design::ops::sketch::{EntityDefinition, PlanarCurve};
use cadmpeg_ir::design::options::{NativeOption, NativeOptions};
use cadmpeg_ir::document::CadIr;
use cadmpeg_ir::math::{Point3, Vector3};
use cadmpeg_ir::report::loss::LossNote;
use cadmpeg_ir::scalar::{Angle, Length};
use cadmpeg_ir::units::FinitePoint3;

use super::{vector, Object, ProfileRun, EPS_FULL_TURN, MM_PER_M};
use crate::layout::{older_body_box_long as long, older_body_box_short as short};
use crate::loss::SolidEdgeLossCode;

/// The open-profile closure that adds no face of its own.
const EARLIER_FACES: &str = "earlier-faces";
/// The end faces of a finite extrusion or of a partial turn.
const END_FACES: usize = 2;

/// The number of end faces of an extrusion over `span`. `None` where the span
/// has no stored depth.
pub(super) fn extrusion_ends(span: Option<&Span<Length>>) -> Option<usize> {
    amount(span?).map(|_| END_FACES)
}

/// The number of end faces of a revolution over `span`.
pub(super) fn revolution_ends(span: Option<&Span<Angle>>) -> Option<usize> {
    let angle = amount(span?)?.get().abs();
    Some(if angle >= std::f64::consts::TAU - EPS_FULL_TURN {
        0
    } else {
        END_FACES
    })
}

/// The stored amount of a finite span.
fn amount<T>(span: &Span<T>) -> Option<&T> {
    let value = match span {
        Span::Symmetric { amount, .. } => amount.as_ref()?,
        Span::Between { end, .. } => match end.as_ref() {
            Limit::Amount(value) => value,
            _ => return None,
        },
    };
    match value {
        Dimension::Literal(value) => Some(value),
        _ => None,
    }
}

/// The number of curves that the sketch `id` states.
fn curves(ir: &CadIr, id: &SketchId) -> usize {
    ir.design
        .sketch_entities
        .iter()
        .filter(|entity| &entity.sketch == id)
        .filter(|entity| {
            matches!(
                entity.definition,
                EntityDefinition::Free(
                    PlanarCurve::Line { .. }
                        | PlanarCurve::Circle { .. }
                        | PlanarCurve::Arc { .. }
                        | PlanarCurve::Ellipse { .. }
                        | PlanarCurve::Nurbs(_)
                )
            )
        })
        .count()
}

/// State the result that the older protrusion `object` with an open profile
/// stores, on its native options `target`, and charge its reading. `ends` is
/// the number of its end faces.
pub(super) fn state(
    ir: &CadIr,
    object: &Object<'_>,
    run: &ProfileRun<'_>,
    ends: Option<usize>,
    target: &mut NativeOptions,
    losses: &mut Vec<LossNote>,
) {
    let sides: usize = run.sketches.iter().map(|id| curves(ir, id)).sum();
    let created = ends.and_then(|ends| sides.checked_add(ends));
    if created.is_some() && created == crate::proxy::listed_faces(object.bytes) {
        if let Some(token) = NonBlankString::new(EARLIER_FACES.to_owned()) {
            target.insert(
                cadmpeg_ir::codec_name!("solidedge:open-profile-closure"),
                NativeOption::Text(Dimension::Literal(token)),
            );
            losses.push(SolidEdgeLossCode::FeatureOpenProfileClosureAssumed.note(format!(
                "feature object {:#x}: the feature lists one face for each profile curve and end; faces of the earlier body are assumed to close the open profile",
                object.id
            )));
        }
    }
    if let Some([low, high]) = corners(object) {
        target.insert(
            cadmpeg_ir::codec_name!("solidedge:body-box-min"),
            NativeOption::Point(low),
        );
        target.insert(
            cadmpeg_ir::codec_name!("solidedge:body-box-max"),
            NativeOption::Point(high),
        );
        losses.push(SolidEdgeLossCode::FeatureBodyBoxAssumed.note(format!(
            "feature object {:#x}: the box at the end of the object is assumed to enclose the body after the feature",
            object.id
        )));
    }
}

/// The low and the high corner of the box, in millimetres.
fn corners(object: &Object<'_>) -> Option<[FinitePoint3; 2]> {
    let bytes = object.bytes;
    let framed = |len: usize, before: &[u8], after: &[u8]| {
        let start = bytes.len().checked_sub(len)?;
        let block = bytes.get(start..)?;
        (block.starts_with(before) && block.ends_with(after)).then_some(start)
    };
    let (low, high) =
        if let Some(start) = framed(long::LEN, &long::PREFIX_VALUE, &long::SUFFIX_VALUE) {
            (start + long::LOW, start + long::HIGH)
        } else {
            let start = framed(short::LEN, &short::PREFIX_VALUE, &short::SUFFIX_VALUE)?;
            (start + short::LOW, start + short::HIGH)
        };
    let (low, high) = (vector(object, low).ok()?, vector(object, high).ok()?);
    if low.x >= high.x || low.y >= high.y || low.z >= high.z {
        return None;
    }
    let point =
        |v: Vector3| FinitePoint3::new(Point3::new(v.x * MM_PER_M, v.y * MM_PER_M, v.z * MM_PER_M));
    Some([point(low)?, point(high)?])
}

#[cfg(test)]
mod tests;
