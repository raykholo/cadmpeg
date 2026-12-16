// SPDX-License-Identifier: Apache-2.0
use super::{
    distance, Arrangement, BoundaryUse, Bounds, Curve, PlanarCurve, Point2, Portable,
    PositiveLength, Projected, SketchEntityId, TrimmedUse, EPS_RING_AREA_MM2, EPS_RING_GAP_MM,
    EPS_USE_END_MM, TAU, UNREAD_CURVE,
};

#[derive(Debug, Clone, Copy)]
pub(super) struct Ellipse {
    center: Point2,
    major: [f64; 2],
    radii: [f64; 2],
    range: Option<[f64; 2]>,
}

impl Ellipse {
    pub(super) fn of(curve: &PlanarCurve) -> Option<Self> {
        let PlanarCurve::Ellipse {
            center,
            major,
            radii,
            range,
        } = curve
        else {
            return None;
        };
        Some(Self {
            center: center.get(),
            major: major.get(),
            radii: radii.map(PositiveLength::get),
            range: range.map(|range| range.map(crate::scalar::Angle::get)),
        })
    }

    fn bounds(self) -> Bounds {
        let [a, b] = self.radii;
        let [c, s] = self.major;
        Bounds::about(
            self.center,
            (a * c).portable_hypot(b * s),
            (a * s).portable_hypot(b * c),
        )
    }

    fn point(self, t: f64) -> Point2 {
        let [cos, sin] = self.major;
        let x = self.radii[0] * t.portable_cos();
        let y = self.radii[1] * t.portable_sin();
        Point2::new(
            self.center.u + cos * x - sin * y,
            self.center.v + sin * x + cos * y,
        )
    }

    fn separated(self, other: Self) -> bool {
        if !self.bounds().meets(other.bounds(), EPS_USE_END_MM) {
            return true;
        }
        if self.center != other.center || self.major != other.major {
            return false;
        }
        let inside = |inner: [f64; 2], outer: [f64; 2]| {
            inner.iter().zip(outer).all(|(a, b)| b - a > EPS_USE_END_MM)
        };
        inside(self.radii, other.radii) || inside(other.radii, self.radii)
    }

    fn matches_interval(self, interval: [f64; 2], expected: [f64; 2]) -> bool {
        let scale = self.radii[0].max(self.radii[1]);
        interval
            .iter()
            .zip(expected)
            .all(|(a, b)| (a - b).abs() * scale <= EPS_USE_END_MM)
    }
}

impl Arrangement {
    fn ellipse_clear(
        &self,
        id: &SketchEntityId,
        ellipse: Ellipse,
        chord: Option<usize>,
    ) -> Projected<()> {
        let bounds = ellipse.bounds();
        for (index, curve) in self.curves.iter().enumerate() {
            if Some(index) != chord && bounds.meets(curve.bounds(), EPS_USE_END_MM) {
                return Err(UNREAD_CURVE);
            }
        }
        for (other_id, (_, other)) in &self.ellipses {
            if other_id != id && !ellipse.separated(*other) {
                return Err(UNREAD_CURVE);
            }
        }
        for (index, unread) in self.unread.iter().enumerate() {
            if self.ellipses.values().any(|(at, _)| *at == index) {
                continue;
            }
            if unread
                .bounds
                .is_none_or(|other| bounds.meets(other, EPS_USE_END_MM))
            {
                return Err(UNREAD_CURVE);
            }
        }
        Ok(())
    }

    pub(super) fn ellipse_ring(
        &self,
        ring: &[TrimmedUse<'_>],
        hole: bool,
    ) -> Projected<Vec<BoundaryUse>> {
        let usage = ring
            .iter()
            .find(|usage| self.ellipses.contains_key(usage.entity))
            .ok_or(UNREAD_CURVE)?;
        let (_, ellipse) = self.ellipses.get(usage.entity).ok_or(UNREAD_CURVE)?;
        if ellipse.range.is_none() {
            if ring.len() != 1
                || !ellipse.matches_interval(
                    [0.0, (usage.interval[1] - usage.interval[0]).abs()],
                    [0.0, TAU],
                )
            {
                return Err(UNREAD_CURVE);
            }
            self.ellipse_clear(usage.entity, *ellipse, None)?;
            return Ok(vec![BoundaryUse::whole(usage.entity.clone())]);
        }
        let [from, to] = ellipse.range.ok_or(UNREAD_CURVE)?;
        let interval = [
            usage.interval[0].min(usage.interval[1]),
            usage.interval[0].max(usage.interval[1]),
        ];
        if ring.len() != 2
            || to <= from
            || to - from >= TAU
            || !ellipse.matches_interval(interval, [from, to])
        {
            return Err(UNREAD_CURVE);
        }
        let sweep = to - from;
        if ellipse.radii[0] * ellipse.radii[1] * (sweep - sweep.portable_sin())
            <= 2.0 * EPS_RING_AREA_MM2
        {
            return Err("a trimmed boundary ring encloses no area");
        }
        let chord_use = ring
            .iter()
            .find(|other| other.entity != usage.entity)
            .ok_or(UNREAD_CURVE)?;
        let chord = self.slot(chord_use.entity)?;
        let Curve::Line { start, end } = self.curves[chord] else {
            return Err(UNREAD_CURVE);
        };
        let chord_interval = [
            chord_use.interval[0].min(chord_use.interval[1]),
            chord_use.interval[0].max(chord_use.interval[1]),
        ];
        let length = distance(start, end);
        if chord_interval[0].abs() * length > EPS_USE_END_MM
            || (chord_interval[1] - 1.0).abs() * length > EPS_USE_END_MM
        {
            return Err(UNREAD_CURVE);
        }
        let (a, b) = (ellipse.point(from), ellipse.point(to));
        if distance(a, b) <= EPS_RING_GAP_MM {
            return Err(UNREAD_CURVE);
        }
        let (arc_start, arc_end) = if usage.reversed { (b, a) } else { (a, b) };
        let (line_start, line_end) = if chord_use.reversed {
            (end, start)
        } else {
            (start, end)
        };
        if distance(arc_end, line_start) > EPS_USE_END_MM
            || distance(line_end, arc_start) > EPS_USE_END_MM
        {
            return Err(UNREAD_CURVE);
        }
        self.ellipse_clear(usage.entity, *ellipse, Some(chord))?;
        if !self.find_cuts(chord).read.is_empty() {
            return Err(UNREAD_CURVE);
        }
        let own_unread = self.ellipses.get(usage.entity).ok_or(UNREAD_CURVE)?.0;
        if self.unread.iter().enumerate().any(|(index, unread)| {
            index != own_unread
                && unread
                    .bounds
                    .is_none_or(|bounds| bounds.meets(self.curves[chord].bounds(), EPS_USE_END_MM))
        }) {
            return Err(UNREAD_CURVE);
        }
        let chord_reversed = distance(start, b) > EPS_USE_END_MM;
        let mut result = vec![
            BoundaryUse {
                entity: usage.entity.clone(),
                fragment: None,
                reversed: Some(hole),
            },
            BoundaryUse {
                entity: chord_use.entity.clone(),
                fragment: None,
                reversed: Some(chord_reversed != hole),
            },
        ];
        if hole {
            result.reverse();
        }
        Ok(result)
    }
}
