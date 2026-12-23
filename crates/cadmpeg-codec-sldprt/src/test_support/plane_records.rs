// SPDX-License-Identifier: Apache-2.0
//! Synthetic `moCompRefPlane_c` plane records (`sldprt.md` §2).

/// The second frame of a test record.
#[derive(Clone, Copy, Debug)]
pub(crate) enum Second {
    /// No second frame: the trailer follows the scale.
    None,
    /// The flag byte `0`, a zero translation and the scale `1`.
    Translation,
    /// The flag byte `1`, this row-major rotation, a zero translation and the
    /// scale `1`.
    Rotation([f64; 9]),
}

/// A principal-plane component record with the feature number `3`, the
/// selector `selector`, the row-major matrix `matrix`, a zero translation and
/// the scale `1`, then `second`, the trailer kind `4` and the sentinel, and
/// eight zero bytes.
pub(crate) fn principal_record_bytes(selector: u32, matrix: [f64; 9], second: Second) -> Vec<u8> {
    use crate::layout::compact_principal_plane_component as layout;
    let mut record = vec![0u8; layout::TRAILER_RESERVED];
    record[layout::SOURCE..layout::SOURCE + 4].copy_from_slice(&3u32.to_le_bytes());
    record[layout::SELECTOR..layout::SELECTOR + 4].copy_from_slice(&selector.to_le_bytes());
    record[layout::MATRIX_PRESENT] = 1;
    for (index, value) in matrix.into_iter().chain([0.0, 0.0, 0.0, 1.0]).enumerate() {
        let offset = layout::BASIS + index * 8;
        record[offset..offset + 8].copy_from_slice(&value.to_le_bytes());
    }
    match second {
        Second::None => record.extend([0; 3]),
        Second::Translation => {
            record.extend([0, 1, 0, 0]);
            for value in [0.0f64, 0.0, 0.0, 1.0] {
                record.extend(value.to_le_bytes());
            }
            record.push(0);
        }
        Second::Rotation(rotation) => {
            record.extend([0, 1, 0, 1]);
            for value in rotation.into_iter().chain([0.0, 0.0, 0.0, 1.0]) {
                record.extend(value.to_le_bytes());
            }
            record.push(0);
        }
    }
    record.extend(4u32.to_le_bytes());
    record.extend([0xff; 4]);
    record.extend([0; 8]);
    record
}

/// Top turned a quarter turn: u = (0,0,-1), v = (-1,0,0), n = (0,1,0).
pub(crate) const TOP_TURNED: [f64; 9] = [0.0, -1.0, 0.0, 0.0, 0.0, 1.0, -1.0, 0.0, 0.0];
/// A quarter turn about the third axis.
pub(crate) const QUARTER_TURN: [f64; 9] = [0.0, -1.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0];
/// Front turned a quarter turn: u = (0,1,0), v = (-1,0,0), n = (0,0,1).
pub(crate) const FRONT_TURNED: [f64; 9] = QUARTER_TURN;
/// A half turn about the second axis.
pub(crate) const HALF_TURN_ABOUT_V: [f64; 9] = [-1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, -1.0];

/// A matrix-free component record with a rotated second frame: fifteen zero
/// bytes, the translation `translation` and the scale `1`, the row-major
/// second rotation `rotation` with a zero translation and the scale `1`, then
/// the trailer kind `kind` and the sentinel, and eight zero bytes.
pub(crate) fn front_rotation_record_bytes(
    translation: [f64; 3],
    rotation: [f64; 9],
    kind: u32,
) -> Vec<u8> {
    let mut record = vec![0u8; 15];
    for value in translation.into_iter().chain([1.0]) {
        record.extend(value.to_le_bytes());
    }
    record.extend([0, 1, 0, 1]);
    for value in rotation.into_iter().chain([0.0, 0.0, 0.0, 1.0]) {
        record.extend(value.to_le_bytes());
    }
    record.push(0);
    record.extend(kind.to_le_bytes());
    record.extend([0xff; 4]);
    record.extend([0; 8]);
    record
}
