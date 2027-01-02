// SPDX-License-Identifier: Apache-2.0
//! Bounded XML DOM builder with in-place `<include file="..."/>` expansion
//! for multi-file `MuJoCo` MJCF models.
#![cfg_attr(
    not(test),
    deny(
        clippy::arithmetic_side_effects,
        clippy::disallowed_methods,
        clippy::indexing_slicing
    )
)]

use cadmpeg_core::decode::{CompanionLoad, DecodeContext};
use cadmpeg_core::CodecError;
use cadmpeg_ir::report::loss::LossNote;
use roxmltree::Node;

use crate::loss::MjcfLossCode;
use crate::stl;

// resource-cap: MAX_INCLUDE_DEPTH = 2
const MAX_INCLUDE_DEPTH: usize = 32;
// resource-cap: MAX_INCLUDE_FILES = 2
const MAX_INCLUDE_FILES: usize = 256;
// resource-cap: MAX_INCLUDE_TOTAL_BYTES = 2
const MAX_INCLUDE_TOTAL_BYTES: usize = 32 * 1024 * 1024;
// resource-cap: MAX_XML_NODES = 4
const MAX_XML_NODES: usize = 100_000;
// resource-cap: MAX_XML_DEPTH = 4
const MAX_XML_DEPTH: usize = 512;

/// Owned XML element after `<include file="..."/>` splicing.
#[derive(Debug, Clone)]
pub(crate) struct XmlElement {
    pub(crate) tag: String,
    pub(crate) attrs: Vec<(String, String)>,
    pub(crate) children: Vec<XmlElement>,
}

impl XmlElement {
    pub(crate) fn tag_name(&self) -> &str {
        &self.tag
    }

    pub(crate) fn has_tag_name(&self, name: &str) -> bool {
        self.tag == name
    }

    pub(crate) fn attribute(&self, name: &str) -> Option<&str> {
        self.attrs
            .iter()
            .find(|(k, _)| k == name)
            .map(|(_, v)| v.as_str())
    }

    pub(crate) fn attributes(&self) -> impl Iterator<Item = (&str, &str)> {
        self.attrs.iter().map(|(k, v)| (k.as_str(), v.as_str()))
    }

    pub(crate) fn children(&self) -> std::slice::Iter<'_, Self> {
        self.children.iter()
    }

    pub(crate) fn count_descendants(&self, tag: &str) -> usize {
        let mut count: usize = 0;
        let mut stack = vec![self];
        while let Some(elem) = stack.pop() {
            if elem.tag == tag {
                count = count.checked_add(1).unwrap_or(count);
            }
            for child in &elem.children {
                stack.push(child);
            }
        }
        count
    }
}

/// Parses the root MJCF document and expands `<include file="..."/>` in place
/// through the caller's companion file source.
pub(crate) fn load_expanded_tree(
    ctx: &DecodeContext<'_>,
    bytes: &[u8],
    losses: &mut Vec<LossNote>,
) -> Result<XmlElement, CodecError> {
    if !matches!(cadmpeg_core::xml::root_tag(bytes), Some((b"mujoco", _))) {
        return Err(CodecError::WrongFormat(
            "input is not a model in MJCF: its root element is not <mujoco>".to_owned(),
        ));
    }
    let text = std::str::from_utf8(bytes)
        .map_err(|_| CodecError::malformed("the MJCF model is not UTF-8"))?;
    let text = text.strip_prefix('\u{feff}').unwrap_or(text);
    let doc = ctx.parse_xml(text, "MJCF")?;
    let root = doc.root_element();
    if !root.has_tag_name("mujoco") {
        return Err(CodecError::WrongFormat(
            "input is not a model in MJCF: its root element is not <mujoco>".to_owned(),
        ));
    }

    let mut active_ids = Vec::new();
    if let Some(root_id) = ctx.root_companion_id() {
        active_ids.push(root_id);
    }
    let mut expander = Expander {
        total_nodes: 0,
        include_count: 0,
        include_bytes: 0,
        active_ids,
        active_logical: vec![String::new()],
        losses,
    };

    let attrs = collect_attrs(root);
    let children = expander.expand_children(ctx, root, None, &[], 0, 1)?;
    Ok(XmlElement {
        tag: root.tag_name().name().to_owned(),
        attrs,
        children,
    })
}

fn collect_attrs(node: Node<'_, '_>) -> Vec<(String, String)> {
    node.attributes()
        .map(|attr| (attr.name().to_owned(), attr.value().to_owned()))
        .collect()
}

struct BuildFrame<'a> {
    element: XmlElement,
    children: roxmltree::Children<'a, 'a>,
    xml_depth: usize,
}

struct Expander<'l> {
    total_nodes: usize,
    include_count: usize,
    include_bytes: usize,
    active_ids: Vec<String>,
    active_logical: Vec<String>,
    losses: &'l mut Vec<LossNote>,
}

impl Expander<'_> {
    fn tick_node(&mut self) -> Result<(), CodecError> {
        let next = self
            .total_nodes
            .checked_add(1)
            .ok_or_else(|| CodecError::malformed("MJCF XML element count overflowed"))?;
        if next > MAX_XML_NODES {
            return Err(CodecError::malformed(format!(
                "MJCF model exceeds maximum element count of {MAX_XML_NODES}"
            )));
        }
        self.total_nodes = next;
        Ok(())
    }

    /// Iteratively converts all element children of `parent` into `XmlElement`s,
    /// splicing `<include file="..."/>` children in place.
    fn expand_children(
        &mut self,
        ctx: &DecodeContext<'_>,
        parent: Node<'_, '_>,
        anchor: Option<&str>,
        rel_dir: &[String],
        include_depth: usize,
        base_xml_depth: usize,
    ) -> Result<Vec<XmlElement>, CodecError> {
        let mut out = Vec::new();
        let mut stack: Vec<BuildFrame<'_>> = Vec::new();
        let mut top_iter = parent.children();

        loop {
            let next_node = if let Some(frame) = stack.last_mut() {
                match frame.children.next() {
                    Some(node) => Some((node, frame.xml_depth)),
                    None => {
                        let Some(done) = stack.pop() else {
                            break;
                        };
                        if let Some(parent_frame) = stack.last_mut() {
                            parent_frame.element.children.push(done.element);
                        } else {
                            out.push(done.element);
                        }
                        continue;
                    }
                }
            } else {
                top_iter.next().map(|node| (node, base_xml_depth))
            };

            let Some((node, xml_depth)) = next_node else {
                break;
            };
            if !node.is_element() {
                continue;
            }
            self.tick_node()?;

            if node.has_tag_name("include") {
                if !ctx.container_only() {
                    let spliced =
                        self.expand_include(ctx, node, anchor, rel_dir, include_depth, xml_depth)?;
                    if let Some(parent_frame) = stack.last_mut() {
                        parent_frame.element.children.extend(spliced);
                    } else {
                        out.extend(spliced);
                    }
                }
                continue;
            }

            let next_xml_depth = xml_depth
                .checked_add(1)
                .ok_or_else(|| CodecError::malformed("MJCF XML depth overflowed"))?;
            if next_xml_depth > MAX_XML_DEPTH {
                return Err(CodecError::malformed(format!(
                    "MJCF XML nesting exceeds maximum depth of {MAX_XML_DEPTH}"
                )));
            }

            let element = XmlElement {
                tag: node.tag_name().name().to_owned(),
                attrs: collect_attrs(node),
                children: Vec::new(),
            };
            stack.push(BuildFrame {
                element,
                children: node.children(),
                xml_depth: next_xml_depth,
            });
        }

        Ok(out)
    }

    fn expand_include(
        &mut self,
        ctx: &DecodeContext<'_>,
        node: Node<'_, '_>,
        anchor: Option<&str>,
        rel_dir: &[String],
        include_depth: usize,
        xml_depth: usize,
    ) -> Result<Vec<XmlElement>, CodecError> {
        let Some(file) = node
            .attribute("file")
            .map(str::trim)
            .filter(|s| !s.is_empty())
        else {
            self.losses.push(
                MjcfLossCode::IncludeNotFollowed
                    .note("external <include/> is missing a non-empty file attribute"),
            );
            return Ok(Vec::new());
        };

        if include_depth >= MAX_INCLUDE_DEPTH {
            self.losses
                .push(MjcfLossCode::IncludeNotFollowed.note(format!(
                    "external <include file=\"{file}\"/> exceeds maximum include depth of {MAX_INCLUDE_DEPTH}"
                )));
            return Ok(Vec::new());
        }
        if self.include_count >= MAX_INCLUDE_FILES {
            self.losses
                .push(MjcfLossCode::IncludeNotFollowed.note(format!(
                    "external <include file=\"{file}\"/> exceeds maximum included file count of {MAX_INCLUDE_FILES}"
                )));
            return Ok(Vec::new());
        }

        let segments = match stl::validate_jailed_relative(rel_dir, file, "model folder") {
            Ok(segments) => segments,
            Err(reason) => {
                self.losses
                    .push(MjcfLossCode::IncludeNotFollowed.note(format!(
                        "external <include file=\"{file}\"/> was refused: {reason}"
                    )));
                return Ok(Vec::new());
            }
        };
        let logical_path = segments.join("/");
        if self.active_logical.contains(&logical_path) {
            self.losses
                .push(MjcfLossCode::IncludeNotFollowed.note(format!(
                    "external <include file=\"{file}\"/> forms an include cycle"
                )));
            return Ok(Vec::new());
        }

        let (id, view) = match ctx.open_companion(anchor, file)? {
            CompanionLoad::Loaded { id, view } => (id, view),
            CompanionLoad::Unavailable(err) => {
                self.losses
                    .push(MjcfLossCode::IncludeNotFollowed.note(format!(
                        "external <include file=\"{file}\"/> was not read: {err}"
                    )));
                return Ok(Vec::new());
            }
        };

        if self.active_ids.contains(&id) {
            self.losses
                .push(MjcfLossCode::IncludeNotFollowed.note(format!(
                    "external <include file=\"{file}\"/> forms an include cycle"
                )));
            return Ok(Vec::new());
        }

        let Some(next_bytes) = self.include_bytes.checked_add(view.window().len()) else {
            self.losses
                .push(MjcfLossCode::IncludeNotFollowed.note(format!(
                    "external <include file=\"{file}\"/> exceeds maximum included byte limit"
                )));
            return Ok(Vec::new());
        };
        if next_bytes > MAX_INCLUDE_TOTAL_BYTES {
            self.losses
                .push(MjcfLossCode::IncludeNotFollowed.note(format!(
                    "external <include file=\"{file}\"/> exceeds maximum included byte limit of {MAX_INCLUDE_TOTAL_BYTES}"
                )));
            return Ok(Vec::new());
        }

        let Ok(raw_text) = std::str::from_utf8(view.window()) else {
            self.losses
                .push(MjcfLossCode::IncludeNotFollowed.note(format!(
                    "external <include file=\"{file}\"/> is not valid UTF-8"
                )));
            return Ok(Vec::new());
        };
        let inc_text = raw_text.strip_prefix('\u{feff}').unwrap_or(raw_text);
        let inc_doc = match ctx.parse_xml(inc_text, "MJCF include") {
            Ok(doc) => doc,
            Err(error @ CodecError::ResourceLimit(_)) => return Err(error),
            Err(error) => {
                self.losses
                    .push(MjcfLossCode::IncludeNotFollowed.note(format!(
                        "external <include file=\"{file}\"/> is malformed XML: {error}"
                    )));
                return Ok(Vec::new());
            }
        };

        let inc_root = inc_doc.root_element();
        let root_tag = inc_root.tag_name().name();
        if root_tag != "mujocoinclude" && root_tag != "mujoco" {
            self.losses
                .push(MjcfLossCode::IncludeNotFollowed.note(format!(
                    "external <include file=\"{file}\"/> root element <{root_tag}> is not <mujocoinclude> or <mujoco>"
                )));
            return Ok(Vec::new());
        }

        self.include_count = self
            .include_count
            .checked_add(1)
            .ok_or_else(|| CodecError::malformed("MJCF include count overflowed"))?;
        self.include_bytes = next_bytes;

        let next_include_depth = include_depth
            .checked_add(1)
            .ok_or_else(|| CodecError::malformed("MJCF include depth overflowed"))?;
        let child_dir = segments.split_last().map_or(&[][..], |(_, dir)| dir);

        let _guard = ctx.enter_nested("MJCF include")?;
        self.active_ids.push(id.clone());
        self.active_logical.push(logical_path);
        let result = self.expand_children(
            ctx,
            inc_root,
            Some(&id),
            child_dir,
            next_include_depth,
            xml_depth,
        );
        self.active_logical.pop();
        self.active_ids.pop();
        result
    }
}
