// SPDX-License-Identifier: Apache-2.0
//! Stored input-edge references of rounds and chamfers.

use std::collections::BTreeSet;

use cadmpeg_core::bytes::find_iter;
use cadmpeg_core::decode::View;

use crate::psb::{array_header, compact, expect};

const LABEL: &[u8] = b"\xe0\x00edge_refs\0";

fn reference(view: &mut View<'_>) -> Option<u32> {
    expect(view, b"\xf7")?;
    identifier(view)
}

fn identifier(view: &mut View<'_>) -> Option<u32> {
    let start = view.position();
    let value = compact(view)?;
    let width = view.position().checked_sub(start)?;
    let canonical = match width {
        1 => value < 0x80,
        2 => (0x80..0x4000).contains(&value),
        3 => value >= 0x4000,
        _ => false,
    };
    canonical.then_some(value)
}

fn field(view: &mut View<'_>) -> Option<()> {
    if view.unread().starts_with(LABEL) {
        view.skip(LABEL.len())?;
        if matches!(view.unread().first(), Some(0xf1..=0xf3)) {
            view.skip(1)?;
        }
    }
    Some(())
}

fn labelled_class(payload: &[u8]) -> Option<u32> {
    let mut classes = find_iter(payload, LABEL).map(|offset| {
        let mut view = View::over_retained(payload);
        view.seek(offset)?;
        field(&mut view)?;
        Some(array_header(&mut view, identifier)?.class)
    });
    let first = classes.next()??;
    classes.all(|class| class == Some(first)).then_some(first)
}

fn entries(view: &mut View<'_>, class: u32) -> Option<Vec<u32>> {
    let header = array_header(view, identifier)?;
    (header.class == class).then_some(())?;
    expect(view, b"\xe2")?;
    reference(view)?;
    let mut ids = Vec::new();
    let mut distinct = BTreeSet::new();
    for index in 0..header.count {
        if index == 1 {
            expect(view, b"\xf1")?;
            (reference(view)? == class).then_some(())?;
        }
        if index != 0 {
            expect(view, b"\xe2")?;
        }
        let id = identifier(view)?;
        expect(view, b"\x01")?;
        distinct.insert(id).then_some(())?;
        ids.push(id);
    }
    if header.count > 1 {
        expect(view, b"\xf3")?;
        reference(view)?;
    }
    (!ids.is_empty() && matches!(view.unread().first(), Some(0xe1 | 0xe3))).then_some(ids)
}

pub(crate) fn read(payload: &[u8], body: &[u8]) -> Option<Vec<u32>> {
    let class = labelled_class(payload)?;
    let mut candidates = find_iter(body, b"\xf8").filter_map(|offset| {
        let mut view = View::over_retained(body);
        view.seek(offset)?;
        let header = array_header(&mut view, identifier)?;
        (header.class == class).then_some(())?;
        view.seek(offset)?;
        Some(entries(&mut view, class))
    });
    let ids = candidates.next()??;
    candidates.next().is_none().then_some(ids)
}

#[cfg(test)]
mod tests;
