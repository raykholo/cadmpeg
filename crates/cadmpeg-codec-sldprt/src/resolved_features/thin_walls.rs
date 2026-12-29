// SPDX-License-Identifier: Apache-2.0
//! Where the wall of a thin extrusion lies about its profile.

use std::collections::{HashMap, HashSet};

use cadmpeg_core::decode::View;

use super::is_class_token;
use super::terminations::history_object_offsets;
use crate::records::{FeatureHistory, FeatureInputLane};

/// The declaration of the object that states the wall of a thin extrusion.
const DECLARATION: &[u8] = b"\xff\xff\x01\x00\x0c\x00moThinSpec_c";
/// The bytes of a dimension display object right after its class.
const DISPLAY: [u8; 33] = [
    0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0xff, 0xff, 0, 0, 3, 0xff, 0xff, 0xff, 0xff, 0,
    0, 0, 0, 0, 0, 0x80, 0xbf,
];
/// The classes a dimension display object declares.
const DISPLAY_CLASSES: [&str; 4] = [
    "moDisplayDistanceDim_c",
    "moDisplayRadialDim_c",
    "moDisplayAngularDim_c",
    "moDisplayDiameterDim_c",
];
/// The length of the values between the second and the third dimension display
/// object of the wall: a u32, two f64, the wall type, and a zero u32.
const VALUES: usize = 28;
/// The offset of the wall type in those values.
const WALL_TYPE: usize = 20;
/// The wall type of a wall split equally on both sides of the profile.
const MID_PLANE: u32 = 2;

/// The wall type that the one wall object of `object` states.
fn wall_type(object: &[u8]) -> Option<u32> {
    let mut declared = memchr::memmem::find_iter(object, DECLARATION);
    let body = declared.next()?.checked_add(DECLARATION.len())?;
    if declared.next().is_some() {
        return None;
    }
    let wall = object.get(body..)?;
    // The displays of the thickness of either side, then the one of the caps.
    let head = memchr::memmem::find_iter(wall, &DISPLAY).nth(2)?;
    let before = wall.get(..head)?;
    let named = DISPLAY_CLASSES.iter().find_map(|class| {
        let start = before
            .strip_suffix(class.as_bytes())?
            .strip_suffix(&u16::try_from(class.len()).ok()?.to_le_bytes())?
            .strip_suffix(&[0xff, 0xff, 1, 0])?;
        Some(start.len())
    });
    let end = named.or_else(|| {
        let token = head.checked_sub(2)?;
        View::u16_le_at(before, token)
            .is_some_and(is_class_token)
            .then_some(token)
    })?;
    let values = before.get(end.checked_sub(VALUES)?..end)?;
    (View::u32_le_at(values, 0)? == 0 && View::u32_le_at(values, WALL_TYPE + 4)? == 0)
        .then(|| View::u32_le_at(values, WALL_TYPE))
        .flatten()
}

/// The thin extrusions whose wall every lane that holds them splits equally
/// on both sides of the profile, by record id.
pub(crate) fn centered(
    histories: &[FeatureHistory],
    lanes: &[FeatureInputLane],
) -> HashSet<String> {
    let thin = histories
        .iter()
        .flat_map(|history| &history.features)
        .filter(|record| {
            matches!(
                record.input_class.as_deref(),
                Some("moBossThin_c" | "moCutThin_c")
            )
        })
        .map(|record| record.id.as_str())
        .collect::<HashSet<_>>();
    let mut stated = HashMap::<String, bool>::new();
    if thin.is_empty() {
        return HashSet::new();
    }
    for lane in lanes {
        let objects = history_object_offsets(histories, lane);
        for (index, (start, record)) in objects.iter().enumerate() {
            if !thin.contains(record.as_str()) {
                continue;
            }
            let end = objects
                .get(index + 1)
                .and_then(|(end, _)| usize::try_from(*end).ok())
                .unwrap_or(lane.native_payload.len());
            let centered = usize::try_from(*start)
                .ok()
                .and_then(|start| lane.native_payload.get(start..end))
                .and_then(wall_type)
                == Some(MID_PLANE);
            let all = stated.entry(record.clone()).or_insert(true);
            *all = *all && centered;
        }
    }
    stated
        .into_iter()
        .filter_map(|(record, centered)| centered.then_some(record))
        .collect()
}

#[cfg(test)]
pub(crate) mod tests {
    use super::*;

    /// A wall object of the type `kind`, with the displays of its three
    /// dimensions, the last of which declares its class where `named`.
    pub(crate) fn wall(kind: u32, named: bool) -> Vec<u8> {
        let mut bytes = DECLARATION.to_vec();
        for _ in 0..2 {
            bytes.extend_from_slice(&[0x0b, 0x81]);
            bytes.extend_from_slice(&DISPLAY);
            bytes.extend_from_slice(&[7; 40]);
        }
        bytes.extend_from_slice(&0u32.to_le_bytes());
        bytes.extend_from_slice(&0.0f64.to_le_bytes());
        bytes.extend_from_slice(&(-2.0f64).to_le_bytes());
        bytes.extend_from_slice(&kind.to_le_bytes());
        bytes.extend_from_slice(&0u32.to_le_bytes());
        if named {
            let class = "moDisplayRadialDim_c";
            bytes.extend_from_slice(&[0xff, 0xff, 1, 0]);
            bytes.extend_from_slice(&u16::try_from(class.len()).unwrap().to_le_bytes());
            bytes.extend_from_slice(class.as_bytes());
        } else {
            bytes.extend_from_slice(&[0x31, 0x81]);
        }
        bytes.extend_from_slice(&DISPLAY);
        bytes.extend_from_slice(&[7; 40]);
        bytes
    }

    #[test]
    fn the_wall_type_stands_before_the_third_dimension_display() {
        for named in [false, true] {
            for kind in [0, 1, MID_PLANE, 3] {
                assert_eq!(wall_type(&wall(kind, named)), Some(kind));
            }
        }
    }

    #[test]
    fn an_object_of_another_form_states_no_wall_type() {
        let whole = wall(MID_PLANE, false);
        // Without the third display, or with two walls.
        assert_eq!(wall_type(&whole[..whole.len() - 80]), None);
        assert_eq!(wall_type(&[whole.clone(), whole.clone()].concat()), None);
        // Another word after the type.
        let mut other = whole;
        let after = other.len() - 40 - DISPLAY.len() - 2 - 4;
        other[after] = 1;
        assert_eq!(wall_type(&other), None);
    }
}
