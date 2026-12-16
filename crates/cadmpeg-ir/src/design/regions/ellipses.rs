// SPDX-License-Identifier: Apache-2.0
use std::collections::BTreeSet;

use super::{
    distance, Arrangement, BTreeMap, BoundaryUse, Bounds, Curve, OnceCell, PlanarCurve, Point2,
    Portable, PositiveLength, Projected, SketchEntityId, Slot, TrimmedUse, EPS_CUT_MM,
    EPS_RING_AREA_MM2, EPS_RING_GAP_MM, EPS_USE_END_MM, TAU, UNREAD_CURVE,
};

#[derive(Debug, Clone, Copy, PartialEq)]
pub(super) struct Ellipse {
    pub(super) center: Point2,
    pub(super) major: [f64; 2],
    pub(super) radii: [f64; 2],
    pub(super) range: Option<[f64; 2]>,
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

    pub(super) fn bounds(self) -> Bounds {
        let [major_radius, minor_radius] = self.radii;
        let [cos, sin] = self.major;
        Bounds::about(
            self.center,
            (major_radius * cos).portable_hypot(minor_radius * sin),
            (major_radius * sin).portable_hypot(minor_radius * cos),
        )
    }

    pub(super) fn point(self, parameter: f64) -> Point2 {
        let [cos, sin] = self.major;
        let major_offset = self.radii[0] * parameter.portable_cos();
        let minor_offset = self.radii[1] * parameter.portable_sin();
        Point2::new(
            self.center.u + cos * major_offset - sin * minor_offset,
            self.center.v + sin * major_offset + cos * minor_offset,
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

impl Ellipse {
    fn unit(self, point: Point2) -> Point2 {
        let [cos, sin] = self.major;
        let (offset_u, offset_v) = (point.u - self.center.u, point.v - self.center.v);
        Point2::new(
            (cos * offset_u + sin * offset_v) / self.radii[0],
            (-sin * offset_u + cos * offset_v) / self.radii[1],
        )
    }

    pub(super) fn parameter(self, point: Point2) -> Option<f64> {
        let unit = self.unit(point);
        let t = unit.v.portable_atan2(unit.u).rem_euclid(TAU);
        if !t.is_finite() || distance(point, self.point(t)) > EPS_CUT_MM {
            return None;
        }
        let scale = self.radii[0].max(self.radii[1]);
        match self.range {
            None => Some(if (TAU - t) * scale <= EPS_USE_END_MM {
                0.0
            } else {
                t
            }),
            Some([from, to]) => {
                let offset = (t - from).rem_euclid(TAU);
                let offset = if (TAU - offset) * scale <= EPS_CUT_MM {
                    0.0
                } else {
                    offset
                };
                (offset <= to - from + EPS_CUT_MM / scale).then(|| from + offset.min(to - from))
            }
        }
    }

    pub(super) fn line_points(self, start: Point2, end: Point2) -> Vec<Point2> {
        let a = self.unit(start);
        let b = self.unit(end);
        let (dx, dy) = (b.u - a.u, b.v - a.v);
        let squared = dx * dx + dy * dy;
        let foot = -(a.u * dx + a.v * dy) / squared;
        let nearest = Point2::new(foot.mul_add(dx, a.u), foot.mul_add(dy, a.v));
        let gap = nearest.u.portable_hypot(nearest.v);
        let scale = self.radii[0].max(self.radii[1]);
        let at = |t: f64| {
            Point2::new(
                t.mul_add(end.u - start.u, start.u),
                t.mul_add(end.v - start.v, start.v),
            )
        };
        if gap > 1.0 {
            if (gap - 1.0) * scale <= EPS_CUT_MM {
                return vec![at(foot)];
            }
            return Vec::new();
        }
        if (1.0 - gap) * scale <= EPS_CUT_MM {
            return vec![at(foot)];
        }
        let half = ((1.0 - gap * gap) / squared).sqrt();
        vec![at(foot - half), at(foot + half)]
    }

    pub(super) fn doubled_area(self, from: f64, to: f64, about: Point2) -> f64 {
        let start = self.point(from);
        let end = self.point(to);
        let offset_u = self.center.u - about.u;
        let offset_v = self.center.v - about.v;
        self.radii[0] * self.radii[1] * (to - from) + offset_u * (end.v - start.v)
            - offset_v * (end.u - start.u)
    }
}

impl Curve {
    pub(super) fn supports_pair(self, other: Self) -> bool {
        match (self, other) {
            (Self::Ellipse(a), Self::Ellipse(b)) => a.separated(b),
            (Self::Ellipse(e), Self::Arc { .. } | Self::Circle { .. }) => {
                !e.bounds().meets(other.bounds(), EPS_USE_END_MM)
            }
            (Self::Arc { .. } | Self::Circle { .. }, Self::Ellipse(_)) => other.supports_pair(self),
            _ => true,
        }
    }
}

impl Arrangement {
    pub(super) fn with_cut_ellipses(&self) -> &Self {
        self.cut_ellipses
            .get_or_init(|| Box::new(self.read_ellipses()))
    }

    /// An ellipse whose stored interval is not an ascending part of one turn
    /// stays unread.
    fn read_ellipses(&self) -> Self {
        let mut curves = self.curves.clone();
        let mut entities = self.entities.clone();
        let mut slots = self.slots.clone();
        let mut read = BTreeSet::new();
        for (id, (at, ellipse)) in &self.ellipses {
            if ellipse
                .range
                .is_some_and(|[from, to]| to <= from || to - from >= TAU)
            {
                continue;
            }
            slots.insert(id.clone(), Slot::Curve(curves.len()));
            curves.push(Curve::Ellipse(*ellipse));
            entities.push(id.clone());
            read.insert(*at);
        }
        let unread = self
            .unread
            .iter()
            .enumerate()
            .filter(|(at, _)| !read.contains(at))
            .map(|(_, unread)| *unread)
            .collect();
        Self {
            sketch: self.sketch.clone(),
            cuts: curves.iter().map(|_| OnceCell::new()).collect(),
            curves,
            entities,
            slots,
            unread,
            ellipses: BTreeMap::new(),
            cut_ellipses: OnceCell::new(),
            faces: OnceCell::new(),
        }
    }
}
