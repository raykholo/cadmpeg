// SPDX-License-Identifier: Apache-2.0
//! Plane rows whose outline is one point.

use super::cylinder_frame_readers::bounded_rotation_envelope;
use super::PositionalFrame;
use crate::scalar::revolution_frames;
use crate::{psb, scalar};

/// The frame of a plane row that stores four increasing parameter limits, two
/// equal outline corners and a complete rotation frame.
///
/// `row` starts at the first parameter byte of the row and can extend past the
/// row. The outline states no extent, so the terminal marker `e1`, an optional
/// reference, and `e3` must close the frame.
pub(crate) fn plane_frame(row: &[u8], cache: &scalar::ScalarCache) -> Option<PositionalFrame> {
    let (_, corners, close) = bounded_rotation_envelope(row, cache)?;
    let [x0, y0, z0, x1, y1, z1] = corners;
    ([x0, y0, z0] == [x1, y1, z1]).then_some(())?;
    (row.get(close) == Some(&psb::token::COMPOUND_CLOSE)).then_some(())?;
    let start = close.checked_add(1)?;
    let (slots, length) = revolution_frames::cylinder_prefix(row.get(start..)?, cache)?.ok()?;
    let marker = start.checked_add(length)?;
    (row.get(marker) == Some(&0xe1)).then_some(())?;
    let mut end = marker.checked_add(1)?;
    if row.get(end) == Some(&psb::token::ENTITY_REF) {
        end = psb::reference_id(row, end.checked_add(1)?).ok()?.1;
    }
    (row.get(end) == Some(&psb::token::COMPOUND_CLOSE)).then_some(())?;
    let [ux, _, nx, uy, _, ny, uz, _, nz, x, y, z] = slots.get();
    PositionalFrame::new([x, y, z], [nx, ny, nz], [ux, uy, uz])
}

#[cfg(test)]
mod tests {
    use super::plane_frame;
    use crate::scalar::ScalarCache;

    /// The point `(-7, -8, -2.5)`.
    const POINT: [u8; 9] = [0x48, 0x1c, 0, 0x48, 0x20, 0, 0x48, 0x04, 0];
    /// Columns `-X`, `-Z`, `-Y` and the origin `(8, -6, -2)`.
    const FRAME: [u8; 16] = [
        0x10, 0x18, 0xe6, 0x10, 0x18, 0x10, 0x18, 0x2f, 0x20, 0, 0x48, 0x18, 0, 0x48, 0, 0,
    ];

    /// A row with the limits -4, 2, 4 and 6.
    fn row(second: [u8; 9], trailer: &[u8]) -> Vec<u8> {
        let mut row = vec![0x48, 0x10, 0, 0x2f, 0, 0, 0x2f, 0x10, 0, 0x2f, 0x18, 0];
        row.extend(POINT);
        row.extend(second);
        row.extend([0xf7, 0x0c, 0xe3]);
        row.extend(FRAME);
        row.extend(trailer);
        row
    }

    #[test]
    fn one_point_outline_keeps_the_stored_plane_frame() {
        let cache = ScalarCache::default();
        for trailer in [&[0xe1, 0xe3, 9][..], &[0xe1, 0xf7, 0x0f, 0xe3][..]] {
            let frame = plane_frame(&row(POINT, trailer), &cache).expect("stored plane frame");
            assert_eq!(frame.origin(), [8.0, -6.0, -2.0]);
            assert_eq!(frame.axis(), [0.0, -1.0, 0.0]);
            assert_eq!(frame.ref_direction(), [-1.0, 0.0, 0.0]);
        }
    }

    #[test]
    fn plane_frame_refuses_an_extent_and_an_open_row() {
        let cache = ScalarCache::default();
        let mut second = POINT;
        second[1] = 0x18;
        assert!(plane_frame(&row(second, &[0xe1, 0xe3]), &cache).is_none());
        for trailer in [&[0u8; 0][..], &[0xe3], &[0xe1], &[0xe1, 0x18, 0xe3]] {
            assert!(plane_frame(&row(POINT, trailer), &cache).is_none());
        }
    }
}
