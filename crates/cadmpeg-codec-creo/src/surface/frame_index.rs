// SPDX-License-Identifier: Apache-2.0
//! Offset lookups over `srf_array` frames, rows, and prototypes.

use super::{SurfaceArrayFrame, SurfacePrototypeFamily, SurfacePrototypeRecord, SurfaceRow};

/// The items whose offset lies in `start..end`. The items ascend by offset.
pub(super) fn in_range<T>(
    items: &[T],
    start: usize,
    end: usize,
    offset: impl Fn(&T) -> usize,
) -> &[T] {
    let first = items.partition_point(|item| offset(item) < start);
    let last = items.partition_point(|item| offset(item) < end);
    items.get(first..last).unwrap_or_default()
}

/// The frame that holds `offset`. The frames are disjoint and ascend.
pub(super) fn frame_at(frames: &[SurfaceArrayFrame], offset: usize) -> Option<&SurfaceArrayFrame> {
    let after = frames.partition_point(|frame| frame.start <= offset);
    frames
        .get(after.checked_sub(1)?)
        .filter(|frame| offset < frame.end)
}

/// The byte bounds that hold `offset`. The bounds are disjoint and ascend.
pub(super) fn bounds_at(bounds: &[(usize, usize)], offset: usize) -> Option<(usize, usize)> {
    let after = bounds.partition_point(|(start, _)| *start <= offset);
    bounds
        .get(after.checked_sub(1)?)
        .copied()
        .filter(|(_, end)| offset < *end)
}

/// The union of byte spans that can overlap.
pub(super) struct SpanUnion(Vec<(usize, usize)>);

impl SpanUnion {
    pub(super) fn new(mut spans: Vec<(usize, usize)>) -> Self {
        spans.retain(|(start, end)| start < end);
        spans.sort_unstable();
        let mut union = Vec::<(usize, usize)>::new();
        for (start, end) in spans {
            match union.last_mut() {
                Some((_, last_end)) if start <= *last_end => *last_end = end.max(*last_end),
                _ => union.push((start, end)),
            }
        }
        Self(union)
    }

    pub(super) fn is_empty(&self) -> bool {
        self.0.is_empty()
    }

    pub(super) fn contains(&self, offset: usize) -> bool {
        bounds_at(&self.0, offset).is_some()
    }
}

/// The rows and named cylinder prototypes of complete counted frames.
pub(crate) struct FrameIndex<'a> {
    bounds: &'a [(usize, usize)],
    row_offsets: Vec<usize>,
    cylinders: Vec<&'a SurfacePrototypeRecord>,
}

impl<'a> FrameIndex<'a> {
    /// `bounds` are the bounds that `complete_surface_array_bounds` returns.
    pub(crate) fn new(
        bounds: &'a [(usize, usize)],
        rows: &[SurfaceRow],
        prototypes: &'a [SurfacePrototypeRecord],
    ) -> Self {
        let mut row_offsets = rows.iter().map(|row| row.offset).collect::<Vec<_>>();
        row_offsets.sort_unstable();
        let mut cylinders = prototypes
            .iter()
            .filter(|prototype| prototype.family == SurfacePrototypeFamily::Cylinder)
            .collect::<Vec<_>>();
        cylinders.sort_by_key(|prototype| prototype.offset);
        Self {
            bounds,
            row_offsets,
            cylinders,
        }
    }

    /// The start of the frame that holds the row at `offset`, and the end of
    /// the row: the next row of the frame, or the end of the frame.
    pub(super) fn row_extent(&self, offset: usize) -> Option<(usize, usize)> {
        let (frame_start, frame_end) = bounds_at(self.bounds, offset)?;
        let next = self.row_offsets.partition_point(|row| *row <= offset);
        let row_end = self
            .row_offsets
            .get(next)
            .copied()
            .filter(|next| *next < frame_end)
            .unwrap_or(frame_end);
        Some((frame_start, row_end))
    }

    /// The named cylinder prototypes in `start..end`.
    pub(super) fn cylinders(&self, start: usize, end: usize) -> &[&'a SurfacePrototypeRecord] {
        in_range(&self.cylinders, start, end, |prototype| prototype.offset)
    }
}

#[cfg(test)]
mod tests {
    use super::{bounds_at, frame_at, in_range, FrameIndex, SpanUnion};
    use crate::surface::{
        BoundaryType, SurfaceArrayFrame, SurfaceKind, SurfacePrototypeFamily,
        SurfacePrototypeRecord, SurfaceRow,
    };

    const BOUNDS: [(usize, usize); 3] = [(4, 9), (9, 12), (20, 30)];

    fn row(offset: usize) -> SurfaceRow {
        SurfaceRow {
            id: 7,
            kind: SurfaceKind::Cylinder,
            feature_id: 4,
            reversed: false,
            boundary_type: BoundaryType::Code00,
            next_surface: 0,
            offset,
        }
    }

    fn prototype(family: SurfacePrototypeFamily, offset: usize) -> SurfacePrototypeRecord {
        SurfacePrototypeRecord {
            family,
            parameters: Vec::new(),
            offset,
        }
    }

    #[test]
    fn a_frame_lookup_matches_the_frame_scan() {
        let frames = BOUNDS.map(|(start, end)| SurfaceArrayFrame {
            start,
            end,
            count: 1,
        });
        for offset in 0..32 {
            let scanned = BOUNDS
                .into_iter()
                .find(|(start, end)| offset >= *start && offset < *end);
            assert_eq!(bounds_at(&BOUNDS, offset), scanned, "{offset}");
            assert_eq!(
                frame_at(&frames, offset).map(|frame| (frame.start, frame.end)),
                scanned,
                "{offset}"
            );
        }
        // A count that holds the first byte of the next label starts its frame
        // after its end.
        let inverted = [SurfaceArrayFrame {
            start: 6,
            end: 5,
            count: 1,
        }];
        assert!((0..8).all(|offset| frame_at(&inverted, offset).is_none()));
    }

    #[test]
    fn a_range_lookup_matches_the_offset_scan() {
        let offsets = [2, 5, 5, 8, 13];
        for start in 0..15 {
            for end in 0..15 {
                let scanned = offsets
                    .into_iter()
                    .filter(|offset| *offset >= start && *offset < end)
                    .collect::<Vec<_>>();
                assert_eq!(in_range(&offsets, start, end, |offset| *offset), scanned);
            }
        }
    }

    #[test]
    fn a_span_union_holds_the_offsets_of_its_spans() {
        let spans = vec![(9, 12), (2, 5), (3, 4), (4, 7), (8, 8), (15, 14)];
        let union = SpanUnion::new(spans.clone());
        for offset in 0..18 {
            assert_eq!(
                union.contains(offset),
                spans
                    .iter()
                    .any(|(start, end)| offset >= *start && offset < *end),
                "{offset}"
            );
        }
        assert!(SpanUnion::new(vec![(8, 8)]).is_empty());
    }

    #[test]
    fn a_row_ends_at_the_next_row_of_its_frame() {
        let rows = [row(21), row(5), row(7), row(26)];
        let prototypes = [
            prototype(SurfacePrototypeFamily::Cylinder, 24),
            prototype(SurfacePrototypeFamily::Plane, 23),
            prototype(SurfacePrototypeFamily::Cylinder, 6),
        ];
        let index = FrameIndex::new(&BOUNDS, &rows, &prototypes);

        assert_eq!(index.row_extent(5), Some((4, 7)));
        assert_eq!(index.row_extent(7), Some((4, 9)));
        assert_eq!(index.row_extent(21), Some((20, 26)));
        assert_eq!(index.row_extent(26), Some((20, 30)));
        assert_eq!(index.row_extent(15), None);
        let offsets = |start, end| {
            index
                .cylinders(start, end)
                .iter()
                .map(|prototype| prototype.offset)
                .collect::<Vec<_>>()
        };
        assert_eq!(offsets(22, 26), [24]);
        assert_eq!(offsets(0, 30), [6, 24]);
        assert!(offsets(25, 30).is_empty());
    }
}
