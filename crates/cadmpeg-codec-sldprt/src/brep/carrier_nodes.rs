// SPDX-License-Identifier: Apache-2.0
//! Compact analytic carriers read from the node sequence of a partition or
//! plain stream (`parasolid.md` §2, `sldprt.md` §7.1).

use super::{
    decode_carrier_values, tag, valid_carrier_frame, valid_carrier_scalars, Carrier,
    MARKER_AGAINST_UNLINKED_EDGES, MARKER_REVERSED,
};
use crate::loss::SldprtLossCode;
use cadmpeg_ir::geometry::analytic::ConeSurface;
use cadmpeg_ir::geometry::{SolvedSurfaceGeometry, SurfaceGeometry};
use cadmpeg_ir::report::loss::LossNote;
use cadmpeg_ir::scalar::{Angle, FiniteReal};
use cadmpeg_parasolid::geometry::{cone_half_angle, Refusal};
use cadmpeg_parasolid::records::{NodeFields, PrimaryRecords};
use std::collections::HashSet;

/// One analytic value field: a vector of three reals or one real.
#[derive(Clone, Copy)]
enum Value {
    Vector(&'static str),
    Real(&'static str),
}

/// The value fields of each analytic node type, in base-schema order after
/// `sense`.
fn value_fields(kind: u8) -> Option<&'static [Value]> {
    use Value::{Real, Vector};
    Some(match kind {
        tag::LINE => &[Vector("pvec"), Vector("direction")],
        tag::CIRCLE => &[
            Vector("centre"),
            Vector("normal"),
            Vector("x_axis"),
            Real("radius"),
        ],
        tag::ELLIPSE => &[
            Vector("centre"),
            Vector("normal"),
            Vector("x_axis"),
            Real("major_radius"),
            Real("minor_radius"),
        ],
        tag::PLANE => &[Vector("pvec"), Vector("normal"), Vector("x_axis")],
        tag::CYLINDER => &[
            Vector("pvec"),
            Vector("axis"),
            Real("radius"),
            Vector("x_axis"),
        ],
        tag::CONE => &[
            Vector("pvec"),
            Vector("axis"),
            Real("radius"),
            Real("sin_half_angle"),
            Real("cos_half_angle"),
            Vector("x_axis"),
        ],
        tag::SPHERE => &[
            Vector("centre"),
            Real("radius"),
            Vector("axis"),
            Vector("x_axis"),
        ],
        tag::TORUS => &[
            Vector("centre"),
            Vector("axis"),
            Real("major_radius"),
            Real("minor_radius"),
            Vector("x_axis"),
        ],
        _ => return None,
    })
}

/// The compact analytic carriers of a node sequence whose body starts at
/// `body_offset`, when every analytic node carries its base fields and no two
/// analytic nodes share an index. Offsets are body-relative. A node whose
/// values fail the frame or scalar checks of its compact form is omitted,
/// except a CONE node that [`signed_cone`] reads. When the carriers are
/// returned, `refusals` receives one loss for each such CONE node and for each
/// omitted CONE node whose half-angle identity alone fails.
pub(super) fn analytic(
    records: &PrimaryRecords<'_>,
    body_offset: usize,
    refusals: &mut Vec<LossNote>,
) -> Option<Vec<Carrier>> {
    analytic_of(&records.nodes().collect::<Vec<_>>(), body_offset, refusals)
}

/// [`analytic`] over any node instances, in stream order.
pub(super) fn analytic_of<N: NodeFields>(
    nodes: &[N],
    body_offset: usize,
    refusals: &mut Vec<LossNote>,
) -> Option<Vec<Carrier>> {
    let mut carriers = Vec::new();
    let mut cone_losses = Vec::new();
    let mut indices = HashSet::new();
    for node in nodes {
        let Ok(kind) = u8::try_from(node.kind()) else {
            continue;
        };
        let Some(fields) = value_fields(kind) else {
            continue;
        };
        indices.insert(node.index()).then_some(())?;
        let mut values = Vec::new();
        for field in fields {
            match field {
                Value::Vector(name) => values.extend(node.vector(name)?),
                Value::Real(name) => values.push(node.real(name)?),
            }
        }
        let reversed = match node.char("sense")? {
            MARKER_REVERSED => true,
            MARKER_AGAINST_UNLINKED_EDGES => false,
            _ => continue,
        };
        if values.iter().any(|value| !value.is_finite()) || !valid_carrier_frame(kind, &values) {
            continue;
        }
        let range = node.range();
        let span = || {
            Some((
                range.start.checked_sub(body_offset)?,
                range.end.checked_sub(body_offset)?,
            ))
        };
        if valid_carrier_scalars(kind, &values) {
            carriers.extend(decode_carrier_values(
                kind,
                &values,
                node.index(),
                span()?,
                Some(reversed),
            ));
        } else if let Some(cone) =
            span().and_then(|span| signed_cone(kind, &values, node.index(), span, reversed))
        {
            let index = node.index();
            let cause = format!(
                "CONE node {index} stores a negative half-angle sine or cosine; the surface is \
                 read as the cone whose radius changes by sin / cos per unit length along the \
                 stored axis, with the stored frame."
            );
            carriers.push(cone);
            cone_losses.push(SldprtLossCode::GeometryConeHalfAngleSignAssumed.note(cause));
        } else {
            cone_losses.extend(cone_refusal(kind, &values, node.index()));
        }
    }
    refusals.append(&mut cone_losses);
    Some(carriers)
}

/// The cone of a CONE node with valid frame and radius whose half-angle
/// fields fail only for a negative sine or cosine (`sldprt.md` §7.1). The
/// cone keeps the stored frame and radius, and its half-angle is
/// `atan2(sin · sgn(cos), |cos|)`, whose tangent is `sin / cos`.
fn signed_cone(
    kind: u8,
    values: &[f64],
    index: u32,
    span: (usize, usize),
    reversed: bool,
) -> Option<Carrier> {
    (kind == tag::CONE).then_some(())?;
    let (sine, cosine) = (values[7], values[8]);
    (cone_half_angle(sine, cosine) == Err(Refusal::ConeHalfAngleSign)).then_some(())?;
    let mut magnitudes = values.to_vec();
    magnitudes[7] = sine.abs();
    magnitudes[8] = cosine.abs();
    valid_carrier_scalars(kind, &magnitudes).then_some(())?;
    let Carrier::Surface(mut carrier) =
        decode_carrier_values(kind, &magnitudes, index, span, Some(reversed))?
    else {
        return None;
    };
    let SurfaceGeometry::Solved(SolvedSurfaceGeometry::Cone(cone)) = &carrier.geometry else {
        return None;
    };
    let half_angle = FiniteReal::new((sine * cosine.signum()).atan2(cosine.abs()))?;
    carrier.geometry = SurfaceGeometry::Solved(SolvedSurfaceGeometry::Cone(ConeSurface::new(
        cone.origin(),
        *cone.frame(),
        cone.radius(),
        cone.ratio(),
        Angle::from_assigned_real(half_angle),
    )));
    Some(Carrier::Surface(carrier))
}

/// The loss for a CONE node with valid frame and radius whose half-angle
/// sine and cosine break the unit identity.
fn cone_refusal(kind: u8, values: &[f64], index: u32) -> Option<LossNote> {
    (kind == tag::CONE && values[6] >= 0.0).then_some(())?;
    (cone_half_angle(values[7], values[8]) == Err(Refusal::ConeHalfAngleIdentity)).then_some(())?;
    Some(
        SldprtLossCode::GeometryConeHalfAngleIdentityRefused.note(format!(
            "CONE node {index} stores a half-angle sine and cosine whose squared sum differs from \
         one by more than 1e-9; the surface is not emitted and the faces on it fall back to an \
         untyped support."
        )),
    )
}

#[cfg(test)]
mod tests;
