// SPDX-License-Identifier: Apache-2.0
//! Shell controls and direction assumptions.

use cadmpeg_core::decode::{DecodeContext, View};
use cadmpeg_core::CodecError;

use super::{
    parse_enumeration, slot_property, PmDcFeature, PmDcFeatureEnumFamily, PmDcFeaturePropertyKind,
    PmDcFeaturePropertyPayload, ProjectionIndex, PropertyParser,
};

/// The class of the control stored in slot 0 of the eleven-slot Shell.
pub(super) const CONTROL_0_TYPE: [u8; 16] = [
    0xe4, 0x69, 0xa1, 0xb3, 0xd1, 0x11, 0x38, 0x29, 0x60, 0x00, 0x8c, 0xb8, 0x01, 0xf3, 0x1b, 0xb0,
];
/// The class of the control stored in slot 10 of the eleven-slot Shell.
pub(super) const CONTROL_10_TYPE: [u8; 16] = [
    0x07, 0x89, 0x76, 0x74, 0x52, 0x4b, 0x33, 0xe8, 0x84, 0xa5, 0x6d, 0xbe, 0xcb, 0xf7, 0x67, 0x5c,
];

/// The slot count of the Shell that stores two construction controls.
pub(super) const CONTROLLED_SLOTS: usize = 11;

pub(super) fn property_parser(type_id: [u8; 16]) -> Option<PropertyParser> {
    match type_id {
        CONTROL_0_TYPE => Some(parse_control_0),
        CONTROL_10_TYPE => Some(parse_control_10),
        _ => None,
    }
}

fn parse_control_0(
    _: &DecodeContext<'_>,
    source: View<'_>,
    version: u8,
) -> Result<PmDcFeaturePropertyPayload, CodecError> {
    parse_enumeration(source, version, PmDcFeatureEnumFamily::ShellControl0)
}

fn parse_control_10(
    _: &DecodeContext<'_>,
    source: View<'_>,
    version: u8,
) -> Result<PmDcFeaturePropertyPayload, CodecError> {
    parse_enumeration(source, version, PmDcFeatureEnumFamily::ShellControl10)
}

pub(crate) fn property_kind_matches_class(type_id: &str, kind: &PmDcFeaturePropertyKind) -> bool {
    let family = |expected| {
        matches!(
            kind,
            PmDcFeaturePropertyKind::Enumeration { family, .. } if *family == expected
        )
    };
    match type_id {
        "e469a1b3d111382960008cb801f31bb0" => family(PmDcFeatureEnumFamily::ShellControl0),
        "07897674524b33e884a56dbecbf7675c" => family(PmDcFeatureEnumFamily::ShellControl10),
        _ => !matches!(
            kind,
            PmDcFeaturePropertyKind::Enumeration {
                family: PmDcFeatureEnumFamily::ShellControl0
                    | PmDcFeatureEnumFamily::ShellControl10,
                ..
            }
        ),
    }
}

pub(super) fn inward_controls(source: &PmDcFeature, index: &ProjectionIndex<'_>) -> bool {
    [
        (0, PmDcFeatureEnumFamily::ShellControl0, 2, 0),
        (7, PmDcFeatureEnumFamily::ThickenControl13, 3, 3),
        (8, PmDcFeatureEnumFamily::ThickenControl14, 1, 0),
        (10, PmDcFeatureEnumFamily::ShellControl10, 1, 0),
    ]
    .into_iter()
    .all(|(slot, expected, expected_type, expected_value)| {
        matches!(
            slot_property(source, slot, index).map(|property| &property.kind),
            Some(PmDcFeaturePropertyKind::Enumeration { family, type_value, value })
                if *family == expected
                    && *type_value == expected_type
                    && *value == expected_value
        )
    })
}

use super::operation::Operation;
use crate::loss::InventorLossCode;
use cadmpeg_ir::report::loss::LossNote;

/// The loss for Shell operations whose direction enumeration is read.
///
/// Values 0 and 1 read as inside and outside. Value 2 reads as both sides with
/// a total wall thickness that each side shares in equal halves.
pub(crate) fn direction_losses<'a>(
    operations: impl IntoIterator<Item = &'a Operation>,
) -> Vec<LossNote> {
    let (mut one_sided, mut both_sides) = (0usize, 0usize);
    for operation in operations {
        if let Operation::Shell { direction, .. } = operation {
            match direction {
                Some(0 | 1) => one_sided += 1,
                Some(2) => both_sides += 1,
                _ => {}
            }
        }
    }
    if one_sided + both_sides == 0 {
        return Vec::new();
    }
    vec![InventorLossCode::FeatureShellDirectionAssumed.note(format!(
        "Read {one_sided} one-sided Inventor shell direction(s) with value 0 as inside and value 1 as outside, and {both_sides} both-sides direction(s) with value 2 as a total wall thickness that each side shares in equal halves; saved outside and both-direction shells have not established either reading."
    ))]
}

#[cfg(test)]
mod tests;
