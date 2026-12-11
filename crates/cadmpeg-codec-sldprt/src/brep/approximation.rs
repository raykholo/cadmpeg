// SPDX-License-Identifier: Apache-2.0

use std::collections::BTreeMap;

use cadmpeg_ir::report::loss::LossNote;
use cadmpeg_parasolid::records::node_type::BLEND_SURF;

use super::index::IndexedCurve;
use crate::loss::SldprtLossCode;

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

#[derive(Clone, Copy, PartialEq, Eq, PartialOrd, Ord)]
enum SurfaceClasses {
    One(Option<u16>),
    Pair([Option<u16>; 2]),
}

impl SurfaceClasses {
    fn pair(mut classes: [Option<u16>; 2]) -> Self {
        classes.sort_unstable();
        Self::Pair(classes)
    }

    fn label(self) -> String {
        let label = |kind: Option<u16>| {
            kind.map(super::record_kind_tag)
                .unwrap_or_else(|| "unresolved".to_owned())
        };
        match self {
            Self::One(kind) => label(kind),
            Self::Pair([first, second]) => format!("{}, {}", label(first), label(second)),
        }
    }
}

type Groups = BTreeMap<SurfaceClasses, Count>;

fn add(groups: &mut Groups, classes: SurfaceClasses, tolerance: f64) {
    groups.entry(classes).or_default().add(tolerance);
}

pub(super) fn record_kind_from_tag(tag: &str) -> Option<u16> {
    let (first, second) = tag.split_once('_')?;
    if first.len() != 2 || second.len() != 2 {
        return None;
    }
    u16::from_str_radix(&format!("{first}{second}"), 16).ok()
}

#[derive(Clone, Default)]
pub(crate) struct ApproximationCounts {
    intersection: Groups,
    surface_curve: Groups,
    blend: Groups,
    inverse_boundary: Groups,
    absent_tolerance: Groups,
}

impl ApproximationCounts {
    pub(super) fn intersection(&mut self, curve: &IndexedCurve, classes: [Option<u16>; 2]) {
        if let IndexedCurve::Derived(chart) = curve {
            let classes = SurfaceClasses::pair(classes);
            match chart.support_data.fit_tolerance_mm {
                Some(tolerance) if tolerance > 0.0 => {
                    add(&mut self.intersection, classes, tolerance)
                }
                Some(_) => {}
                None => add(&mut self.absent_tolerance, classes, 0.0),
            }
        }
    }

    pub(super) fn surface_curve(&mut self, tolerance: f64, class: Option<u16>) {
        add(
            &mut self.surface_curve,
            SurfaceClasses::One(class),
            tolerance,
        );
    }

    pub(super) fn blend(&mut self, tolerance: f64) {
        add(
            &mut self.blend,
            SurfaceClasses::One(Some(BLEND_SURF)),
            tolerance,
        );
    }

    pub(super) fn inverse_boundary(&mut self, distance: f64, class: Option<u16>) {
        add(
            &mut self.inverse_boundary,
            SurfaceClasses::One(class),
            distance,
        );
    }

    pub(super) fn take_notes(&mut self) -> Vec<LossNote> {
        let counts = std::mem::take(self);
        let mut notes = Vec::new();
        for (groups, kind, size) in [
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
            for (classes, count) in groups {
                notes.push(SldprtLossCode::GeometryCarrierApproximated.note(format!(
                    "{} {kind} use approximate carriers; largest {size} {} mm. Source surface record classes: [{}].",
                    count.count, count.largest, classes.label(),
                )));
            }
        }
        for (classes, count) in counts.absent_tolerance {
            notes.push(SldprtLossCode::GeometryCarrierApproximated.note(format!(
                "{} intersection chart curve(s) use approximate carriers with absent source tolerance; largest fit tolerance unavailable. Source surface record classes: [{}].",
                count.count, classes.label(),
            )));
        }
        notes
    }
}

#[cfg(test)]
mod tests;
