// SPDX-License-Identifier: Apache-2.0
//! Closest points on analytic supports and oriented planar offsets.

use super::*;

pub(crate) fn project(surface: &SolvedSurfaceGeometry, point: Point3) -> Option<FinitePoint3> {
    let result = match surface {
        SolvedSurfaceGeometry::Plane(plane) => {
            let normal = *plane.frame().axis().as_raw();
            point.translated(normal, -point.vector_from(plane.origin().get()).dot(normal))
        }
        SolvedSurfaceGeometry::Sphere(sphere) => {
            let radial = point.vector_from(sphere.center().get());
            let direction = FiniteVector3::new(radial)?.unit_nonzero()?;
            sphere
                .center()
                .get()
                .translated(*direction.as_raw(), sphere.radius().get().abs())
        }
        SolvedSurfaceGeometry::Cylinder(cylinder) => {
            let axis = *cylinder.frame().axis().as_raw();
            let delta = point.vector_from(cylinder.origin().get());
            let height = delta.dot(axis);
            let radial = delta - scale_vector(axis, height);
            let direction = FiniteVector3::new(radial)?.unit_nonzero()?;
            cylinder
                .origin()
                .get()
                .translated(axis, height)
                .translated(*direction.as_raw(), cylinder.radius().get())
        }
        SolvedSurfaceGeometry::Cone(cone) if cone.ratio().get() == 1.0 => {
            let axis = *cone.frame().axis().as_raw();
            let delta = point.vector_from(cone.origin().get());
            let height = delta.dot(axis);
            let radial = delta - scale_vector(axis, height);
            let radius = radial.norm();
            let direction = FiniteVector3::new(radial)?.unit_nonzero()?;
            let slope = cone.half_angle().get().portable_tan();
            if slope != 0.0 && slope * (height + cone.radius().get() / slope) < 0.0 {
                return None;
            }
            let projected_height =
                (height + slope * (radius - cone.radius().get())) / (1.0 + slope * slope);
            let projected_radius = cone.radius().get() + slope * projected_height;
            if projected_radius <= 0.0 {
                return None;
            }
            cone.origin()
                .get()
                .translated(axis, projected_height)
                .translated(*direction.as_raw(), projected_radius)
        }
        _ => return None,
    };
    FinitePoint3::new(result)
}

pub(crate) fn offset(
    point: Point3,
    tangent: Vector3,
    normal: Vector3,
    distance: f64,
) -> Option<FinitePoint3> {
    let tangent = FiniteVector3::new(tangent)?.unit_nonzero()?;
    let side = FiniteVector3::new(normal.cross(*tangent.as_raw()))?.unit_nonzero()?;
    FinitePoint3::new(point.translated(*side.as_raw(), distance))
}

#[cfg(test)]
mod tests;
