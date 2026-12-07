// SPDX-License-Identifier: Apache-2.0
//! Complete edge operands for attached sheet metal.

use super::super::Projected;
use cadmpeg_ir::design::feature::Feature;
use cadmpeg_ir::design::selection::{NativeOwner, OrderedSelection, PickTarget, Picks};

pub(super) fn edges(value: &OrderedSelection, features: &[Feature]) -> Projected<OrderedSelection> {
    let Picks::Named(items) = &value.picks else {
        return Err("the attachment edges are unresolved");
    };
    if items.as_slice().is_empty() {
        return Err("the attachment edges are empty");
    }
    for item in items.as_slice() {
        if let PickTarget::Native {
            within: Some(NativeOwner::Feature(id)),
        } = &item.target
        {
            if !features.iter().any(|feature| &feature.id == id) {
                return Err("the attachment producer is absent");
            }
        }
    }
    Ok(value.clone())
}
