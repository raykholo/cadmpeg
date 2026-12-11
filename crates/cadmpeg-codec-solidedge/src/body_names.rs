// SPDX-License-Identifier: Apache-2.0
use crate::layout::proxy_design_body_name;
use cadmpeg_core::decode::View;
use cadmpeg_ir::design::names::{NativeName, NativeNameValue};

pub(crate) fn native_name(identifier: u32) -> NativeName {
    NativeName {
        codec: cadmpeg_ir::codec_id!("solidedge"),
        value: NativeNameValue::Integers(vec![i64::from(identifier)]),
    }
}

pub(crate) fn proxy_identifier(bytes: &[u8]) -> Option<u32> {
    if crate::proxy::has_geometry(bytes) {
        return None;
    }
    View::u32_le_at(bytes, proxy_design_body_name::IDENTIFIER)
}

#[cfg(test)]
mod tests;
