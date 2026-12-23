// SPDX-License-Identifier: Apache-2.0
//! Wraps (`moEmboss_c`): a sketch that a face raises, sinks, or carries as an imprint.

use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::ops::dressup::{Emboss, EmbossEffect, EmbossMapping};
use cadmpeg_ir::design::options::NativeOptions;
use cadmpeg_ir::geometry::SolvedSurfaceGeometry;
use cadmpeg_ir::math::{Point3, Vector3};
use cadmpeg_ir::scalar::PositiveLength;
use cadmpeg_ir::topology::Sense;
use cadmpeg_parasolid::xt::emitted::carrier::LINEAR_RESOLUTION_MM;

use super::super::names::class;
use super::super::read::selections::StoredOperand;
use super::sizes::{Value, LENGTH};
use super::Reader;

/// The dimension that holds the depth.
const DEPTH: &str = "D1";

pub(super) fn wrap(mut reader: Reader<'_>) -> FeatureOperation {
    let sketch = reader.context.read.wrap_sketch(reader.record);
    let profile = sketch
        .and_then(|sketch| reader.sketch(&sketch.id))
        .unwrap_or_else(|| reader.unread_picks("the sketch of a wrap"));
    let face = reader.operand_faces("the face of a wrap");
    let effect = solid_effect(&mut reader);
    if effect.is_some() {
        reader.inferred("definition.operation.value.effect");
    } else {
        reader.unread("the effect and the depth of a wrap");
    }
    reader.unread("the method of a wrap");
    FeatureOperation::Emboss(Box::new(Emboss {
        profile,
        effect: effect.unwrap_or(EmbossEffect::Native(cadmpeg_core::nonblank_literal!(
            "sldprt:wrap"
        ))),
        face: Some(face),
        mapping: Some(EmbossMapping::Wrap),
        direction: None,
        targets: None,
        native_options: NativeOptions::new(),
        source_settings: NativeOptions::new(),
    }))
}

/// The effect that the stored solid shows: the caps that the wrap made lie at the stored depth
/// from the picked face, outside the material of that face or inside it.
fn solid_effect(reader: &mut Reader<'_>) -> Option<EmbossEffect> {
    let depth = reader.context.read.wrap_depth(reader.record)?;
    let travel = cap_travel(reader)?;
    if (travel.abs() - depth).abs() > LINEAR_RESOLUTION_MM {
        return None;
    }
    let depth = PositiveLength::new(depth)?;
    // The sketch can have a `D1` of its own, and the record then holds the value of either.
    let held = match reader.value(DEPTH, &LENGTH, PositiveLength::new) {
        Some(Value(Some(held))) => (held.get() - depth.get()).abs() <= LINEAR_RESOLUTION_MM,
        Some(Value(None)) | None => false,
    };
    let depth = if held {
        reader.bind(DEPTH, &LENGTH, Some(depth))
    } else {
        Some(Dimension::Literal(depth))
    };
    Some(if travel > 0.0 {
        EmbossEffect::Emboss { depth }
    } else {
        EmbossEffect::Engrave { depth }
    })
}

/// The one distance from the picked face to each cap that the wrap made, positive away from the
/// material of the face.
fn cap_travel(reader: &Reader<'_>) -> Option<f64> {
    let context = reader.context;
    let [StoredOperand::Face(Some(picked))] = context.read.operands(reader.record) else {
        return None;
    };
    let source = reader.record.source_value()?;
    let carriers = |of: &dyn Fn(&[u32]) -> bool| {
        context
            .names
            .identities()
            .iter()
            .filter(|identity| of(&identity.values))
            .map(|identity| {
                let mut faces = context.faces.iter();
                let face = faces.find(|face| face.id == identity.target)?;
                let mut surfaces = context.surfaces.iter();
                let surface = surfaces.find(|surface| surface.id == face.surface)?;
                Some((surface.geometry.solved()?, face.sense))
            })
            .collect::<Option<Vec<_>>>()
    };
    let bases = carriers(&|list| list == picked.as_slice())?;
    let caps = carriers(
        &|list| matches!(list, [class::END_FACE | class::END_FACE_3INT, producer, ..] if *producer == source),
    )?;
    let mut travels = bases.iter().flat_map(|&(base, sense)| {
        caps.iter()
            .map(move |&(cap, _)| surface_travel(base, sense, cap, context.read.angular))
    });
    let first = travels.next()??;
    travels
        .all(|other| other.is_some_and(|other| (other - first).abs() <= LINEAR_RESOLUTION_MM))
        .then_some(first)
}

/// The distance from `base` to the parallel surface `cap`, positive on the side that a face of
/// `base` with the sense `sense` faces. `None` where they are not parallel planes, coaxial
/// cylinders, or concentric spheres.
fn surface_travel(
    base: &SolvedSurfaceGeometry,
    sense: Sense,
    cap: &SolvedSurfaceGeometry,
    angular: f64,
) -> Option<f64> {
    let along = match (base, cap) {
        (SolvedSurfaceGeometry::Plane(base), SolvedSurfaceGeometry::Plane(cap)) => {
            let normal = *base.frame().axis().as_raw();
            let parallel = normal.cross(*cap.frame().axis().as_raw()).norm() <= angular;
            parallel.then(|| between(base.origin().get(), cap.origin().get()).dot(normal))?
        }
        (SolvedSurfaceGeometry::Cylinder(base), SolvedSurfaceGeometry::Cylinder(cap)) => {
            let axis = *base.frame().axis().as_raw();
            let offset = between(base.origin().get(), cap.origin().get());
            let coaxial = axis.cross(*cap.frame().axis().as_raw()).norm() <= angular
                && axis.cross(offset).norm() <= LINEAR_RESOLUTION_MM;
            coaxial.then(|| cap.radius().get() - base.radius().get())?
        }
        (SolvedSurfaceGeometry::Sphere(base), SolvedSurfaceGeometry::Sphere(cap)) => {
            let concentric =
                between(base.center().get(), cap.center().get()).norm() <= LINEAR_RESOLUTION_MM;
            // The normal of a sphere of negative radius points to its center.
            let (from, to) = (base.radius().get(), cap.radius().get());
            concentric.then(|| (to.abs() - from.abs()) * from.signum())?
        }
        _ => return None,
    };
    Some(match sense {
        Sense::Forward => along,
        Sense::Reversed => -along,
    })
}

fn between(from: Point3, to: Point3) -> Vector3 {
    Vector3::new(to.x - from.x, to.y - from.y, to.z - from.z)
}

#[cfg(test)]
mod tests;
