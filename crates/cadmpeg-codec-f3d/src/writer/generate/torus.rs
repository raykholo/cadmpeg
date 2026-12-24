// SPDX-License-Identifier: Apache-2.0
//! The native form of torus carriers and of the support carriers that hold one
//! ([spec §6.2](https://github.com/cadmpeg/cadmpeg/blob/main/docs/formats/asm.md#62-analytic-surface-byte-layouts)).

use std::f64::consts::PI;

use cadmpeg_asm::nurbs::reader::LEN_TO_MM;
use cadmpeg_ir::document::Topology;
use cadmpeg_ir::geometry::analytic::TorusSurface;
use cadmpeg_ir::geometry::procedural_surfaces::ProceduralSurfaceDefinition;
use cadmpeg_ir::geometry::torus_sheet::{is_spindle, Sheet};
use cadmpeg_ir::geometry::{SolvedSurfaceGeometry, Surface, SurfaceGeometry};
use cadmpeg_ir::math::Point2;

use super::native_bytes::{native_f64, native_point, native_vector};
use super::native_geometry::native_optional_f64;

/// A torus carrier as a native record states it. The record holds the standard
/// parameter frame, and a negative major radius selects the inner sheet of a
/// self-intersecting torus.
#[derive(Clone, Copy, Debug)]
pub(in crate::writer) struct NativeTorus<'a> {
    torus: &'a TorusSurface,
    inner: bool,
}

impl<'a> NativeTorus<'a> {
    /// A torus with one sheet ignores `sheet`.
    pub(in crate::writer) fn new(torus: &'a TorusSurface, sheet: Option<Sheet>) -> Self {
        Self {
            torus,
            inner: sheet == Some(Sheet::Inner) && is_spindle(torus),
        }
    }

    pub(in crate::writer) fn carrier(self) -> &'a TorusSurface {
        self.torus
    }

    /// The signed major radius of the record, in millimetres.
    pub(in crate::writer) fn major_radius(self) -> f64 {
        let major = self.torus.major_radius().get();
        if self.inner {
            -major
        } else {
            major
        }
    }

    /// Whether the normal of the record opposes `Su × Sv` of the carrier.
    pub(in crate::writer) fn normal_reversed(self) -> bool {
        (self.torus.minor_radius().get() < 0.0) ^ self.inner ^ self.torus.parameter_frame_reversed()
    }

    /// The longitude and latitude in the native frame of the point at
    /// `neutral` of the carrier's chart.
    pub(in crate::writer) fn frame_point(self, neutral: Point2) -> Point2 {
        let (mut u, mut v) = (neutral.u, neutral.v);
        // A reversed parameter frame places `(u, v)` at `(u + π, π − v)` of the
        // standard frame.
        if self.torus.parameter_frame_reversed() {
            (u, v) = (u + PI, PI - v);
        }
        // The native latitude is about the magnitude of the minor radius.
        if self.torus.minor_radius().get() < 0.0 {
            v -= PI;
        }
        // The negative major radius places each tube center on the far side of
        // the axis.
        if self.inner {
            (u, v) = (u - PI, PI - v);
        }
        Point2::new(u, v)
    }

    /// Append the record fields from the center through the four parameter
    /// bounds.
    pub(in crate::writer) fn write_fields(self, bytes: &mut Vec<u8>, bounds: &[Option<f64>; 4]) {
        let center = self.torus.center().get();
        let axis = self.torus.frame().axis().as_raw();
        let reference = self.torus.frame().reference().as_raw();
        native_point(
            bytes,
            [
                center.x / LEN_TO_MM,
                center.y / LEN_TO_MM,
                center.z / LEN_TO_MM,
            ],
        );
        native_vector(bytes, [axis.x, axis.y, axis.z]);
        native_f64(bytes, self.major_radius() / LEN_TO_MM);
        native_f64(bytes, self.torus.minor_radius().get() / LEN_TO_MM);
        native_vector(bytes, [reference.x, reference.y, reference.z]);
        bytes.push(0x0b);
        for bound in bounds {
            native_optional_f64(bytes, *bound);
        }
    }
}

/// Whether the record of `torus` states `definition`: the sheet of a
/// self-intersecting torus.
pub(super) fn torus_record_states(
    torus: &TorusSurface,
    definition: &ProceduralSurfaceDefinition,
) -> bool {
    is_spindle(torus) && Sheet::stated(definition).is_some()
}

/// A surface that carries a face, a pcurve, or a construction, with the sheet
/// its degenerate-torus construction states.
#[derive(Clone, Copy, Debug)]
pub(in crate::writer) struct NativeSupport<'a> {
    geometry: &'a SurfaceGeometry,
    sheet: Option<Sheet>,
}

impl<'a> NativeSupport<'a> {
    pub(in crate::writer) fn of(topology: &Topology, surface: &'a Surface) -> Self {
        let sheet = match surface.geometry.solved_cache() {
            Some(SolvedSurfaceGeometry::Torus(_)) => surface
                .geometry
                .procedural_construction()
                .and_then(|id| {
                    topology
                        .procedural_surfaces
                        .iter()
                        .find(|procedural| procedural.id == *id)
                })
                .and_then(|procedural| Sheet::stated(procedural.definition())),
            _ => None,
        };
        Self::on_sheet(&surface.geometry, sheet)
    }

    pub(in crate::writer) fn on_sheet(geometry: &'a SurfaceGeometry, sheet: Option<Sheet>) -> Self {
        Self { geometry, sheet }
    }

    pub(in crate::writer) fn geometry(self) -> &'a SurfaceGeometry {
        self.geometry
    }

    pub(in crate::writer) fn torus(self) -> Option<NativeTorus<'a>> {
        match self.geometry.solved() {
            Some(SolvedSurfaceGeometry::Torus(torus)) => Some(NativeTorus::new(torus, self.sheet)),
            _ => None,
        }
    }
}

#[cfg(test)]
mod tests;
