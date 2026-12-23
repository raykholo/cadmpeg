// SPDX-License-Identifier: Apache-2.0
//! The planes, cylinders, and stored lengths that one flange owns.

use crate::container::ContainerScan;
use crate::decode::analytic::equations::PlaneEquation;
use crate::decode::feature_history::round::placed_cylinder;
use crate::decode::source_carriers::SourceUnitCarriers;
use crate::decode::sweep::planes::feature_plane_equations;
use crate::vecmath::{cross, dot, sub, unit_length};
use cadmpeg_ir::document::CadIr;
use cadmpeg_ir::scalar::PositiveLength;

/// `dim_type` of a linear dimension between two entities of the wall.
const LENGTH_DIMENSION_TYPE: u32 = 9;
/// Deviation of a unit-vector product from the value for parallel or
/// perpendicular directions.
const EPS_DIRECTION: f64 = 1.0e-10;
/// Relative distance within which two stations of the body are the same.
const EPS_STATION: f64 = 1.0e-6;

/// The own cylinders of the flange around one line.
pub(super) struct CoaxialCylinders {
    pub(super) point: [f64; 3],
    /// Unit direction of the line.
    pub(super) axis: [f64; 3],
    /// The different radii, ascending.
    pub(super) radii: Vec<f64>,
}

/// The faces and the stored lengths of one flange, in the unit of the file.
pub(super) struct FlangeBody {
    pub(super) planes: Vec<PlaneEquation>,
    pub(super) cylinders: Vec<CoaxialCylinders>,
    lengths: Vec<PositiveLength>,
    reach: f64,
}

pub(super) fn parallel(left: [f64; 3], right: [f64; 3]) -> bool {
    (dot(left, right).abs() - 1.0).abs() <= EPS_DIRECTION
}

pub(super) fn perpendicular(left: [f64; 3], right: [f64; 3]) -> bool {
    dot(left, right).abs() <= EPS_DIRECTION
}

/// Distance of `point` from the line through `on` along the unit `axis`.
pub(super) fn line_distance(point: [f64; 3], on: [f64; 3], axis: [f64; 3]) -> f64 {
    let normal = cross(sub(point, on), axis);
    dot(normal, normal).sqrt()
}

impl FlangeBody {
    /// The body of the flange, or `None` when one of its planes or cylinders
    /// is unread: that face could end a wall or bound a relief.
    pub(super) fn read(
        scan: &ContainerScan,
        ir: &CadIr,
        carriers: &SourceUnitCarriers,
        feature_id: u32,
    ) -> Option<Self> {
        let planes = feature_plane_equations(scan, ir, carriers, feature_id)?;
        let mut placed = Vec::new();
        for row in scan.surfaces.rows.iter().filter(|row| {
            row.feature_id == feature_id && row.kind == crate::surface::SurfaceKind::Cylinder
        }) {
            let cylinder = placed_cylinder(ir, row, carriers)?;
            let origin = cylinder.origin().get();
            placed.push((
                [origin.x, origin.y, origin.z],
                unit_length(*cylinder.frame().axis()),
                cylinder.radius().get(),
            ));
        }
        let reach = planes
            .iter()
            .flat_map(|plane| plane.origin)
            .chain(
                placed
                    .iter()
                    .flat_map(|(point, _, radius)| point.iter().copied().chain([*radius])),
            )
            .map(f64::abs)
            .fold(1.0, f64::max);
        let mut body = Self {
            planes,
            cylinders: Vec::new(),
            lengths: scan
                .features
                .dimensions
                .iter()
                .filter(|row| {
                    row.feature_id == Some(feature_id) && row.dim_type == LENGTH_DIMENSION_TYPE
                })
                .filter_map(|row| row.value.and_then(PositiveLength::new))
                .collect(),
            reach,
        };
        for (point, axis, radius) in placed {
            let known = body.cylinders.iter().position(|known| {
                parallel(known.axis, axis)
                    && body.same(line_distance(point, known.point, known.axis), 0.0)
            });
            match known {
                Some(index) => body.cylinders.get_mut(index)?.radii.push(radius),
                None => body.cylinders.push(CoaxialCylinders {
                    point,
                    axis,
                    radii: vec![radius],
                }),
            }
        }
        let cylinders = std::mem::take(&mut body.cylinders);
        body.cylinders = cylinders
            .into_iter()
            .map(|cylinder| CoaxialCylinders {
                radii: body.distinct(cylinder.radii),
                ..cylinder
            })
            .collect();
        Some(body)
    }

    /// Whether two stations of the body are the same.
    pub(super) fn same(&self, left: f64, right: f64) -> bool {
        (left - right).abs() <= EPS_STATION * self.reach
    }

    /// The different values, ascending.
    fn distinct(&self, mut values: Vec<f64>) -> Vec<f64> {
        values.sort_by(f64::total_cmp);
        values.dedup_by(|next, kept| self.same(*next, *kept));
        values
    }

    /// The different signed distances from `point` along the unit `axis` of
    /// those `planes` that are normal to it, ascending.
    pub(super) fn stations(
        &self,
        planes: &[PlaneEquation],
        point: [f64; 3],
        axis: [f64; 3],
    ) -> Vec<f64> {
        self.distinct(
            planes
                .iter()
                .filter(|plane| parallel(plane.normal, axis))
                .map(|plane| dot(sub(plane.origin, point), axis))
                .collect(),
        )
    }

    /// The stored length that the measured one agrees with, when `elements`
    /// dimensions state it and no dimension states another length that fits.
    pub(super) fn stored(&self, measured: f64, elements: usize) -> Option<PositiveLength> {
        let mut fitting = self
            .lengths
            .iter()
            .copied()
            .filter(|length| self.same(length.get(), measured));
        let value = fitting.next()?;
        let mut count = 1_usize;
        for other in fitting {
            if other != value {
                return None;
            }
            count += 1;
        }
        (count >= elements).then_some(value)
    }
}
