// SPDX-License-Identifier: Apache-2.0
//! The value of a `CLSID_JDim` object (`docs/formats/solidedge.md` §7.1).

use cadmpeg_core::decode::View;

use crate::layout::{
    dimension, dimension_compact, dimension_short, dimension_short_extended, dimension_short_padded,
};

/// The offsets of one dimension layout: marker, target, repeated target and
/// value.
struct Form {
    marker: usize,
    marker_value: u32,
    target: usize,
    target_repeat: usize,
    value: usize,
}

/// Dimension layouts in descending target-offset order.
const FORMS: [Form; 5] = [
    Form {
        marker: dimension::MARKER,
        marker_value: dimension::MARKER_VALUE,
        target: dimension::TARGET,
        target_repeat: dimension::TARGET_REPEAT,
        value: dimension::VALUE,
    },
    Form {
        marker: dimension_compact::MARKER,
        marker_value: dimension_compact::MARKER_VALUE,
        target: dimension_compact::TARGET,
        target_repeat: dimension_compact::TARGET_REPEAT,
        value: dimension_compact::VALUE,
    },
    Form {
        marker: dimension_short_padded::MARKER,
        marker_value: dimension_short_padded::MARKER_VALUE,
        target: dimension_short_padded::TARGET,
        target_repeat: dimension_short_padded::TARGET_REPEAT,
        value: dimension_short_padded::VALUE,
    },
    Form {
        marker: dimension_short_extended::MARKER,
        marker_value: dimension_short_extended::MARKER_VALUE,
        target: dimension_short_extended::TARGET,
        target_repeat: dimension_short_extended::TARGET_REPEAT,
        value: dimension_short_extended::VALUE,
    },
    Form {
        marker: dimension_short::MARKER,
        marker_value: dimension_short::MARKER_VALUE,
        target: dimension_short::TARGET,
        target_repeat: dimension_short::TARGET_REPEAT,
        value: dimension_short::VALUE,
    },
];

fn read(bytes: &[u8], form: &Form) -> Option<f64> {
    if View::u32_le_at(bytes, form.marker)? != form.marker_value {
        return None;
    }
    let target = View::u32_le_at(bytes, form.target)?;
    if target == 0 || View::u32_le_at(bytes, form.target_repeat)? != target {
        return None;
    }
    View::f64_le_at(bytes, form.value).filter(|value| value.is_finite())
}

/// The value of a dimension object, when a stored layout reads.
pub(crate) fn value(bytes: &[u8]) -> Option<f64> {
    FORMS.iter().find_map(|form| read(bytes, form))
}

/// The short dimension form, with an assumed scalar interpretation.
pub(crate) fn assumed_value(bytes: &[u8]) -> Option<f64> {
    if bytes.len() != dimension_short::LEN {
        return None;
    }
    read(bytes, &FORMS[FORMS.len() - 1])
}

pub(crate) fn early_value(bytes: &[u8]) -> Option<f64> {
    use crate::layout::{
        early_dimension, early_dimension_compact, early_dimension_short,
        early_dimension_short_compact,
    };
    let at = match bytes.len() {
        early_dimension::LEN => early_dimension::VALUE,
        early_dimension_compact::LEN => early_dimension_compact::VALUE,
        early_dimension_short::LEN => early_dimension_short::VALUE,
        early_dimension_short_compact::LEN => early_dimension_short_compact::VALUE,
        _ => return None,
    };
    View::f64_le_at(bytes, at).filter(|value| value.is_finite())
}

#[cfg(test)]
mod tests {
    use super::value;

    #[test]
    fn short_extent_dimension_requires_matching_targets() {
        let mut bytes = vec![0; 402];
        bytes[112..116].copy_from_slice(&1u32.to_le_bytes());
        bytes[116..120].copy_from_slice(&7u32.to_le_bytes());
        bytes[166..170].copy_from_slice(&7u32.to_le_bytes());
        bytes[170..178].copy_from_slice(&0.025f64.to_le_bytes());
        assert_eq!(super::assumed_value(&bytes), Some(0.025));
        assert_eq!(super::value(&bytes), Some(0.025));
        bytes[166..170].copy_from_slice(&8u32.to_le_bytes());
        assert_eq!(super::assumed_value(&bytes), None);
        assert_eq!(super::assumed_value(&bytes[..178]), None);
    }

    #[test]
    fn dimension_layouts_read_the_repeated_target_value() {
        for target_at in [116, 124, 128, 144, 148] {
            let mut bytes = vec![0; target_at + 62];
            bytes[target_at - 4..target_at].copy_from_slice(&1_u32.to_le_bytes());
            bytes[target_at..target_at + 4].copy_from_slice(&42_u32.to_le_bytes());
            bytes[target_at + 50..target_at + 54].copy_from_slice(&42_u32.to_le_bytes());
            bytes[target_at + 54..target_at + 62].copy_from_slice(&0.025_f64.to_le_bytes());
            assert_eq!(value(&bytes), Some(0.025));
            bytes[target_at + 50..target_at + 54].copy_from_slice(&43_u32.to_le_bytes());
            assert_eq!(value(&bytes), None);
            bytes[target_at + 50..target_at + 54].copy_from_slice(&42_u32.to_le_bytes());
            bytes[target_at + 54..target_at + 62].copy_from_slice(&f64::NAN.to_le_bytes());
            assert_eq!(value(&bytes), None);
        }
    }

    #[test]
    fn early_dimension_admits_each_declared_form() {
        for (len, at) in [(332, 142), (296, 130), (325, 142), (289, 130)] {
            let mut bytes = vec![0; len];
            bytes[at..at + 8].copy_from_slice(&0.025_f64.to_le_bytes());
            assert_eq!(super::early_value(&bytes), Some(0.025));
            assert!(super::early_value(&bytes[..len - 1]).is_none());
            bytes[at..at + 8].copy_from_slice(&f64::NAN.to_le_bytes());
            assert!(super::early_value(&bytes).is_none());
        }
    }
}
