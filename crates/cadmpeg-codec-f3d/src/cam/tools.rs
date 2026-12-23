// SPDX-License-Identifier: Apache-2.0

use super::{owned, xml, Index, XmlNode};
use crate::records::cam::ManufacturingParameter;
use cadmpeg_core::decode::DecodeContext;
use cadmpeg_core::CodecError;
use std::collections::BTreeSet;

/// Elements of a tool record whose attributes the format documents: `nc`
/// (tool number and post settings), `body` (cutter dimensions), `motion`
/// (feed and spindle settings), and `holder` (holder dimensions).
const ATTRIBUTE_ELEMENTS: [&str; 4] = ["nc", "body", "motion", "holder"];

/// Children of a tool record whose attributes are read only there.
const CHILD_ATTRIBUTE_ELEMENTS: [&str; 2] = ["material", "coolant"];

/// Children of a tool record whose value is their text.
const TEXT_ELEMENTS: [&str; 4] = ["description", "manufacturer", "product-id", "product-link"];

/// The source text of the element's start tag.
fn start_tag(node: XmlNode<'_>) -> &str {
    let text = xml(node);
    let mut quote = None;
    for (offset, byte) in text.bytes().enumerate() {
        match (quote, byte) {
            (None, b'"' | b'\'') => quote = Some(byte),
            (Some(open), close) if open == close => quote = None,
            (None, b'>') => return &text[..=offset],
            _ => {}
        }
    }
    text
}

/// Whether a `Parameter` element is the tool's or its holder's own: a child of
/// either, or of its `Parameters`.
fn own_parameter(tool: XmlNode<'_>, parameter: XmlNode<'_>) -> bool {
    let above = |node: XmlNode<'_>, name: &str| node.tag_name().name() == name;
    let Some(mut owner) = parameter.parent() else {
        return false;
    };
    if above(owner, "Parameters") {
        let Some(parent) = owner.parent() else {
            return false;
        };
        owner = parent;
    }
    owner == tool || (above(owner, "holder") && owner.parent() == Some(tool))
}

/// The `Parameter` elements of a tool, then the attributes of the tool
/// element and of its `nc`, `body`, `motion`, `holder`, `material`, and
/// `coolant` elements, named `element.attribute`, then the text of its
/// `description`, `manufacturer`, `product-id`, and `product-link` elements,
/// named `tool.element`.
pub(super) fn parameters<'a>(
    ctx: &DecodeContext<'_>,
    index: &Index<'a>,
    node: XmlNode<'a>,
    losses: &mut Vec<cadmpeg_ir::report::loss::LossNote>,
) -> Result<Vec<ManufacturingParameter>, CodecError> {
    let mut parameters =
        super::parameters_where(ctx, index, node, losses, |child| own_parameter(node, child))?;
    let documented = node.children().filter(|child| {
        let name = child.tag_name().name();
        ATTRIBUTE_ELEMENTS.contains(&name) || CHILD_ATTRIBUTE_ELEMENTS.contains(&name)
    });
    for child in std::iter::once(node).chain(documented) {
        for attribute in child.attributes() {
            parameters.push(ManufacturingParameter {
                name: owned(
                    ctx,
                    &format!("{}.{}", child.tag_name().name(), attribute.name()),
                )?,
                value: owned(ctx, attribute.value())?,
                unit: None,
                kind: None,
                native_xml: owned(ctx, start_tag(child))?,
            });
        }
    }
    for child in node.children().filter(|child| child.is_element()) {
        let name = child.tag_name().name();
        let text = child.text().map_or("", str::trim);
        if TEXT_ELEMENTS.contains(&name) && !text.is_empty() {
            parameters.push(ManufacturingParameter {
                name: owned(ctx, &format!("tool.{name}"))?,
                value: owned(ctx, text)?,
                unit: None,
                kind: None,
                native_xml: owned(ctx, xml(child))?,
            });
        }
    }
    Ok(parameters)
}

/// The `length` and `diameter` texts of the `section` elements of a tool's
/// `holder`, in source order.
pub(super) fn holder_sections<'a>(node: XmlNode<'a>) -> Vec<(&'a str, &'a str)> {
    node.children()
        .filter(|child| child.tag_name().name() == "holder")
        .flat_map(|holder| holder.children())
        .filter(|child| child.tag_name().name() == "section")
        .map(|section| {
            (
                section.attribute("length").unwrap_or(""),
                section.attribute("diameter").unwrap_or(""),
            )
        })
        .collect()
}

/// The names of the elements below a tool that no rule reads. An element
/// inside an unread element is covered by that element's name.
pub(super) fn unread_elements<'a>(node: XmlNode<'a>) -> BTreeSet<&'a str> {
    let mut unread = BTreeSet::new();
    let mut pending = vec![node];
    while let Some(parent) = pending.pop() {
        for child in parent.children().filter(|child| child.is_element()) {
            let name = child.tag_name().name();
            let above = parent.tag_name().name();
            let read = match name {
                "Parameter" => true,
                "Parameters" => parent == node || above == "holder",
                "section" => above == "holder" && parent.parent() == Some(node),
                _ => {
                    parent == node
                        && (ATTRIBUTE_ELEMENTS.contains(&name)
                            || CHILD_ATTRIBUTE_ELEMENTS.contains(&name)
                            || TEXT_ELEMENTS.contains(&name))
                }
            };
            if !read {
                unread.insert(name);
            } else if name != "Parameter" {
                pending.push(child);
            }
        }
    }
    unread
}
