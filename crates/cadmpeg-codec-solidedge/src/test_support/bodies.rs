// SPDX-License-Identifier: Apache-2.0
#![allow(clippy::unwrap_used)]

use super::{
    extent_document_in_form, legacy, topology_proxy, ExtentForm, Member2d, ProfileFrame, Slot,
    Slots, EXTENT_CLASSES,
};

/// A topology proxy object, frame included, that picks the whole `bodies`: one
/// of entity kind `15`, or a counted list of entity kind `8` (§7.6).
pub(crate) fn body_proxy(bodies: &[u32]) -> Vec<u8> {
    if let [body] = bodies {
        return topology_proxy(15, *body, 0, &[]);
    }
    let mut bytes = vec![0_u8; 25];
    bytes[16] = 0xc8;
    bytes[17] = 8;
    bytes.extend(u32::try_from(bodies.len()).unwrap().to_le_bytes());
    for body in bodies {
        bytes.extend([15, 0, 0, 0]);
        bytes.extend(body.to_le_bytes());
        bytes.extend([0; 9]);
    }
    bytes
}

/// [`extent_document`] with the part owner object `owner`, frame included.
pub(crate) fn extent_document_with_owner(
    function: &str,
    frame: &ProfileFrame,
    members: &[Member2d],
    slots: Slots,
    owner: &[u8],
) -> Vec<u8> {
    let form = ExtentForm {
        first_member: 200,
        profile_side: Slot::Empty,
        classes: &EXTENT_CLASSES,
        profile: legacy::ProfileForm::Current,
        owner: Some(owner),
    };
    extent_document_in_form(function, frame, members, slots, &[], &form)
}
