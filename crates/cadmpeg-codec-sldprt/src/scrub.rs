// SPDX-License-Identifier: Apache-2.0
//! Conservative compound property-value scrubbing.

use cadmpeg_container::compound::{CompoundEntry, CompoundSnapshot};
use cadmpeg_core::decode::{DecodeArena, DecodeContext, DecodePolicy, View};
use cadmpeg_core::CodecError;
use serde::Serialize;

/// An audit that deliberately excludes source values.
#[derive(Debug, Serialize)]
pub struct ScrubReport {
    /// True only when no unchecked content remains.
    pub clean: bool,
    /// Changed field addresses.
    pub changed: Vec<String>,
    /// Content that was not checked for identifying data.
    pub unchecked: Vec<String>,
}

/// Patch supported property values without reallocating model streams.
pub fn scrub(bytes: &[u8]) -> Result<(Vec<u8>, ScrubReport), CodecError> {
    let arena = DecodeArena::new();
    let policy = DecodePolicy::service();
    let (ctx, root) = DecodeContext::from_root_bytes(bytes, &arena, &policy)?;
    let snapshot = CompoundSnapshot::new(&ctx, root)?;
    snapshot.require_canonical()?;
    let mut output = bytes.to_vec();
    let mut report = ScrubReport {
        clean: false,
        changed: Vec::new(),
        unchecked: vec!["container headers, directory, slack and free sectors".into()],
    };
    for entry in snapshot.entries() {
        let CompoundEntry::Stream(stream) = entry else {
            continue;
        };
        let name = stream.path();
        if xml_carrier(name) {
            let original = snapshot.open(&ctx, stream)?;
            let mut patched = original.window().to_vec();
            xml_properties(&ctx, &mut patched, name, &mut report);
            let mut offset = 0;
            for chunk in snapshot.stream_chunks(stream)? {
                let end = offset + chunk.window().len();
                output[chunk.start()..chunk.end()].copy_from_slice(&patched[offset..end]);
                offset = end;
            }
            continue;
        }
        if !matches!(name.trim_start_matches('\u{5}'), "SummaryInformation" | "DocumentSummaryInformation") {
            report.unchecked.push(format!("{name}: opaque carrier; reference paths and preview format not proven safe"));
            continue;
        }
        let original = snapshot.open(&ctx, stream)?;
        let mut patched = original.window().to_vec();
        let start = report.changed.len();
        if properties(&mut patched, name, &mut report).is_none() {
            report.changed.truncate(start);
            report.unchecked.push(format!("{name}: malformed property set"));
            continue;
        }
        let mut offset = 0;
        for chunk in snapshot.stream_chunks(stream)? {
            let end = offset + chunk.window().len();
            output[chunk.start()..chunk.end()].copy_from_slice(&patched[offset..end]);
            offset = end;
        }
        report.unchecked.push(format!("{name}: header and unused bytes"));
    }
    report.clean = report.unchecked.is_empty();
    Ok((output, report))
}

fn word(bytes: &[u8], offset: usize) -> Option<usize> {
    let mut view = View::over_retained(bytes);
    view.skip(offset)?;
    usize::try_from(view.u32_le()?).ok()
}

fn properties(bytes: &mut [u8], name: &str, report: &mut ScrubReport) -> Option<()> {
    if bytes.get(..2)? != [0xfe, 0xff] || word(bytes, 0)? >> 16 > 1 {
        return None;
    }
    let sections = word(bytes, 24)?;
    if !(1..=2).contains(&sections) { return None; }
    let mut previous_end = 28 + sections * 20;
    for section in 0..sections {
        let descriptor = 28 + section * 20;
        let guid = bytes.get(descriptor..descriptor + 16)?;
        let known = guid == [0xe0,0x85,0x9f,0xf2,0xf9,0x4f,0x68,0x10,0xab,0x91,0x08,0x00,0x2b,0x27,0xb3,0xd9]
            || guid == [0x02,0xd5,0xcd,0xd5,0x9c,0x2e,0x1b,0x10,0x93,0x97,0x08,0x00,0x2b,0x2c,0xf9,0xae]
            || guid == [0x05,0xd5,0xcd,0xd5,0x9c,0x2e,0x1b,0x10,0x93,0x97,0x08,0x00,0x2b,0x2c,0xf9,0xae];
        let base = word(bytes, descriptor + 16)?;
        let size = word(bytes, base)?;
        let end = base.checked_add(size)?;
        if base < previous_end || end > bytes.len() || size < 8 { return None; }
        previous_end = end;
        if !known {
            report.unchecked.push(format!("{name}: section {section}: unknown FMTID"));
            continue;
        }
        let set = bytes.get_mut(base..end)?;
        let count = word(set, 4)?;
        View::over_retained(set).counted(count as u64, 8)?;
        let directory_end = 8usize.checked_add(count.checked_mul(8)?)?;
        let mut previous = directory_end;
        for index in 0..count {
            let pid = word(set, 8 + index * 8)?;
            let offset = word(set, 12 + index * 8)?;
            let next = if index + 1 == count { size } else { word(set, 20 + index * 8)? };
            if offset < previous || offset % 4 != 0 || next <= offset || next > size { return None; }
            previous = next;
            let value = set.get_mut(offset..next)?;
            let field = format!("{name}: section {section}: PID {pid}");
            if pid == 0 {
                report.unchecked.push(format!("{field}: dictionary; design name dependencies not proven absent"));
                continue;
            }
            if pid == 1 {
                report.unchecked.push(format!("{field}: codepage control retained"));
                continue;
            }
            let kind = word(value, 0)?;
            let length = match kind {
                0 | 1 => continue,
                2 | 11 => 2,
                3 | 4 | 19 => 4,
                5 | 7 | 20 | 21 | 64 => 8,
                30 | 31 => {
                    let count = word(value, 4)?;
                    let width = if kind == 31 { 2 } else { 1 };
                    let length = count.checked_mul(width)?;
                    if count == 0 { return None; }
                    let data = value.get_mut(8..8usize.checked_add(length)?)?;
                    let before = data.to_vec();
                    for character in data.chunks_exact_mut(width) {
                        character.fill(0);
                        character[0] = b' ';
                    }
                    data[length-width..].fill(0);
                    if data != before { report.changed.push(field); }
                    continue;
                }
                _ => {
                    report.unchecked.push(format!("{field}: unsupported type"));
                    continue;
                }
            };
            let payload = value.get_mut(4..4 + length)?;
            if payload.iter().any(|byte| *byte != 0) {
                payload.fill(0);
                report.changed.push(field);
            }
        }
    }
    Some(())
}

fn xml_carrier(name: &str) -> bool {
    matches!(name, "ISolidWorksInformation" | "docProps/ISolidWorksInformation.xml"
        | "docProps/custom.xml" | "Contents/CusProps")
        || name.strip_prefix("docProps/").unwrap_or(name)
            .strip_prefix("Config-")
            .and_then(|name| name.strip_suffix("-Properties.xml").or_else(|| name.strip_suffix("-Properties")))
            .is_some_and(|number| !number.is_empty() && number.bytes().all(|byte| byte.is_ascii_digit()))
}

fn xml_properties(ctx: &DecodeContext<'_>, bytes: &mut [u8], name: &str, report: &mut ScrubReport) {
    let Ok(text) = std::str::from_utf8(bytes) else {
        report.unchecked.push(format!("{name}: unsupported XML encoding"));
        return;
    };
    let Ok(document) = ctx.parse_xml(text, "scrub property XML") else {
        report.unchecked.push(format!("{name}: malformed XML"));
        return;
    };
    let root = document.root_element();
    if !matches!(root.tag_name().name(), "Properties" | "ConfigProperties") {
        report.unchecked.push(format!("{name}: unsupported XML root"));
        return;
    }
    let mut ranges = Vec::new();
    for property in document.descendants().filter(|node| node.is_element() && node.tag_name().name() == "property") {
        let mut values = property.children().filter(roxmltree::Node::is_element);
        let value = values.next();
        let equation = property.attributes().any(|attribute| {
            !matches!(attribute.name(), "name" | "pid" | "fmtid" | "IsEquation")
                || (attribute.name() == "IsEquation" && attribute.value() != "False")
        });
        let Some(value) = value.filter(|_| !equation && values.next().is_none()) else {
            report.unchecked.push(format!("{name}: XML formula or unsupported property"));
            continue;
        };
        if value.tag_name().namespace() != Some("http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes")
            || !matches!(value.tag_name().name(), "lpstr" | "lpwstr" | "bstr")
            || value.attributes().len() != 0
            || value.children().any(|node| !node.is_text())
        {
            report.unchecked.push(format!("{name}: unsupported XML value"));
            continue;
        }
        for node in value.children() {
            let range = node.range();
            if text[range.clone()].contains(['<', '>']) {
                report.unchecked.push(format!("{name}: XML CDATA retained"));
            } else {
                ranges.push(range);
            }
        }
    }
    drop(document);
    for range in ranges {
        if bytes[range.clone()].iter().any(|byte| *byte != b' ') {
            bytes[range].fill(b' ');
            report.changed.push(format!("{name}: XML string value"));
        }
    }
    report.unchecked.push(format!("{name}: XML names, dependencies and other content"));
}

#[cfg(test)]
mod tests;
