// SPDX-License-Identifier: Apache-2.0

use cadmpeg_ir::report::loss::LossNote;

use super::index::IndexedCurve;
use crate::loss::SldprtLossCode;

const SUPPORT_PROJECTION_WORK: usize = 1_000_000;

#[derive(Default)]
struct SupportDeviation {
    maximum: f64,
    complete: bool,
}

#[derive(Clone, Default)]
struct Count {
    count: usize,
    largest: f64,
}

impl Count {
    fn add(&mut self, tolerance: f64) {
        self.count += 1;
        self.largest = self.largest.max(tolerance);
    }
}

#[derive(Clone, Default)]
pub(crate) struct ApproximationCounts {
    intersection: Count,
    surface_curve: Count,
    blend: Count,
    inverse_boundary: Count,
    absent_tolerance: usize,
    support_deviation: Count,
    support_projection_unresolved: usize,
}

impl ApproximationCounts {
    pub(super) fn intersection(&mut self, curve: &IndexedCurve) {
        if let IndexedCurve::Derived(chart) = curve {
            match chart.support_data.fit_tolerance_mm {
                Some(tolerance) if tolerance > 0.0 => self.intersection.add(tolerance),
                Some(_) => {}
                None => self.absent_tolerance += 1,
            }
        }
    }

    pub(super) fn intersection_supports(
        &mut self,
        curve: &IndexedCurve,
        carriers: &super::index::CarrierIndex,
    ) -> Result<(), cadmpeg_core::CodecError> {
        let IndexedCurve::Derived(chart) = curve else {
            return Ok(());
        };
        let mut maximum: f64 = 0.0;
        let mut complete = true;
        for attr in chart.support_data.supports {
            let measured = match carriers.surface(attr) {
                Some(surface) => support_deviation(&chart.carrier.geometry, &surface.geometry)?,
                None => SupportDeviation::default(),
            };
            maximum = maximum.max(measured.maximum);
            complete &= measured.complete;
        }
        if maximum > 1.0e-4 {
            self.support_deviation.add(maximum);
        }
        if !complete {
            self.support_projection_unresolved += 1;
        }
        Ok(())
    }

    pub(super) fn surface_curve(&mut self, tolerance: f64) {
        self.surface_curve.add(tolerance);
    }

    pub(super) fn blend(&mut self, tolerance: f64) {
        self.blend.add(tolerance);
    }

    pub(super) fn inverse_boundary(&mut self, distance: f64) {
        self.inverse_boundary.add(distance);
    }

    pub(super) fn take_notes(&mut self) -> Vec<LossNote> {
        let counts = std::mem::take(self);
        let mut notes = Vec::new();
        for (count, kind, size) in [
            (
                counts.intersection,
                "intersection chart curve(s)",
                "fit tolerance",
            ),
            (
                counts.surface_curve,
                "fitted surface-parameter curve(s)",
                "sampled fit tolerance",
            ),
            (counts.blend, "fitted blend surface(s)", "fit tolerance"),
            (
                counts.inverse_boundary,
                "inverse NURBS boundary cache(s)",
                "sampled maximum distance",
            ),
        ] {
            if count.count > 0 {
                notes.push(SldprtLossCode::GeometryCarrierApproximated.note(format!(
                    "{} {kind} use approximate carriers; largest {size} {} mm.",
                    count.count, count.largest,
                )));
            }
        }
        if counts.support_deviation.count > 0 {
            notes.push(SldprtLossCode::GeometryCarrierApproximated.note(format!(
                "{} intersection chart curve(s) have sampled support projection distances above 0.0001 mm; largest sampled deviation {} mm; the stored support surfaces are retained.",
                counts.support_deviation.count, counts.support_deviation.largest,
            )));
        }
        if counts.support_projection_unresolved > 0 {
            notes.push(SldprtLossCode::GeometryCarrierApproximated.note(format!(
                "{} intersection chart curve(s) have unresolved support projections; their complete support deviation is not measured.",
                counts.support_projection_unresolved,
            )));
        }
        if counts.absent_tolerance > 0 {
            notes.push(SldprtLossCode::GeometryCarrierApproximated.note(format!(
                "{} intersection chart curve(s) use approximate carriers with absent source tolerance; largest fit tolerance unavailable.",
                counts.absent_tolerance,
            )));
        }
        notes
    }
}

fn support_deviation(
    curve: &cadmpeg_ir::geometry::CurveGeometry,
    surface: &cadmpeg_ir::geometry::SurfaceGeometry,
) -> Result<SupportDeviation, cadmpeg_core::decode::ResourceLimit> {
    use cadmpeg_ir::eval::{self, admission::EvaluationAdmission, EvaluationFailure};
    use cadmpeg_ir::geometry::{SolvedCurveGeometry, SolvedSurfaceGeometry};
    let Some(SolvedCurveGeometry::Nurbs(curve)) = curve.solved() else {
        return Ok(SupportDeviation::default());
    };
    let Some(domain) = eval::nurbs_curve_parameter_domain(curve) else {
        return Ok(SupportDeviation::default());
    };
    let [low, high] = domain.endpoints();
    let budget = cadmpeg_core::decode::WorkBudget::new(SUPPORT_PROJECTION_WORK);
    let mut measured = SupportDeviation::default();
    let result = EvaluationAdmission::Standard.within_work_slice(&budget, |admission| {
        for sample in 0..33 {
            let parameter = low + (high - low) * f64::from(sample) / 32.0;
            let point = eval::decode::nurbs_curve_point_at(admission, curve, parameter)?;
            let uv = match surface.solved() {
                Some(SolvedSurfaceGeometry::Nurbs(nurbs)) => {
                    eval::nurbs_surface_parameter_near_point(admission, nurbs, point.get(), None)
                        .map_err(EvaluationFailure::ResourceLimit)?
                }
                _ => eval::analytic_surface_parameters(surface, point.get()),
            }
            .ok_or(EvaluationFailure::NoValue)?
            .get();
            let image = eval::decode::surface_point(admission, surface, uv.u, uv.v)?;
            let distance = point.get().distance(image.get());
            if !distance.is_finite() {
                return Err(EvaluationFailure::NoValue);
            }
            measured.maximum = measured.maximum.max(distance);
        }
        Ok(())
    });
    measured.complete = eval::finite_or_refusal(result)?.is_some();
    Ok(measured)
}

#[cfg(test)]
mod tests;
