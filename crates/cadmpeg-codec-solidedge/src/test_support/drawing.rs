// SPDX-License-Identifier: Apache-2.0
//! Synthetic drawing text objects.

use super::Object;

pub(crate) fn drawing_text(id: u32, balloon: bool, text: &str) -> Object {
    let (offset, width) = if balloon { (57, 2) } else { (16, 4) };
    let mut units: Vec<_> = text.encode_utf16().collect();
    if balloon {
        units.push(0);
    }
    let mut body = vec![0; offset];
    if !balloon {
        body[..8].copy_from_slice(&0.03_f64.to_le_bytes());
        body[8..16].copy_from_slice(&0.07_f64.to_le_bytes());
    }
    body.extend_from_slice(&u32::try_from(units.len()).unwrap().to_le_bytes()[..width]);
    for unit in units {
        body.extend_from_slice(&unit.to_le_bytes());
    }
    Object {
        id,
        form: 0,
        flags: 0,
        body,
    }
}
