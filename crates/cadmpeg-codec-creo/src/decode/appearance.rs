// SPDX-License-Identifier: Apache-2.0
//! Face colors from the color and element-color tables of `NeuPrtSld`.

use std::collections::{BTreeMap, BTreeSet};

use cadmpeg_core::bytes::find_iter;
use cadmpeg_core::decode::{BoundedCount, DecodeContext, View};
use cadmpeg_core::text::NonBlankString;
use cadmpeg_core::CodecError;
use cadmpeg_ir::appearance::{Appearance, AppearanceBinding, AppearanceTarget};
use cadmpeg_ir::document::CadIr;
use cadmpeg_ir::ids::{AppearanceBindingId, AppearanceId, FaceId, SurfaceId};
use cadmpeg_ir::report::loss::LossNote;
use cadmpeg_ir::scalar::FiniteReal;
use cadmpeg_ir::topology::Color;
use cadmpeg_ir::{AnnotationBuilder, Exactness};

use crate::container::ContainerScan;
use crate::loss::{CreoLossCode, NAMED_INSTANCES_PER_NOTE};

use super::native::annotate;
use super::pmi::attributes::{expect, real, Value};

const SECTION: &str = "NeuPrtSld";
const COLOR_TABLE: &[u8] = b"\xe0\x00color_tab\0";
const ELEMENT_COLORS: &[u8] = b"\xe0\x00element_colors\0";
const COMPONENTS: [&str; 6] = [
    "ambient",
    "diffuse",
    "specular",
    "spec_coef",
    "transmission",
    "reflection",
];
const TRANSMISSION: usize = 4;

/// One channel of a stored RGB triple.
#[derive(Debug, Clone, Copy, PartialEq)]
enum Channel {
    /// The token has its value in the color field.
    Stored(f64),
    /// The token has its value in the attribute real lane only.
    Constant(f64),
    Unread,
}

#[derive(Debug, Clone, Copy, PartialEq)]
struct ColorRow {
    offset: usize,
    rgb: [Channel; 3],
    /// The established values of [`COMPONENTS`].
    components: [Option<f64>; 6],
}

impl ColorRow {
    /// The channel values, and whether one of them is inferred. Black that
    /// rests on inferred constants only gives no color.
    fn color(&self) -> Option<([f64; 3], bool)> {
        let mut values = [0.0; 3];
        let mut inferred = false;
        let mut only_inferred_black = true;
        for (value, channel) in values.iter_mut().zip(self.rgb) {
            match channel {
                Channel::Stored(stored) => {
                    *value = stored;
                    only_inferred_black = false;
                }
                Channel::Constant(constant) => {
                    *value = constant;
                    inferred = true;
                    only_inferred_black &= constant <= 0.0;
                }
                Channel::Unread => return None,
            }
        }
        (!only_inferred_black).then_some((values, inferred))
    }

    /// Whether each component has a value and the color is opaque.
    fn components_stated(&self) -> bool {
        self.components.iter().all(Option::is_some)
            && self.components[TRANSMISSION].is_some_and(|value| value <= 0.0)
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
struct ElementRow {
    offset: usize,
    element: u32,
    /// The two side slots in stored order.
    colors: [Option<u32>; 2],
}

/// The rows of one object array, up to the first of them.
#[derive(Clone, Copy)]
struct Table<'a> {
    view: View<'a>,
    count: BoundedCount,
    class: u32,
}

enum Field<'a> {
    Absent,
    /// The field stores the null body `e1`.
    Null,
    Rows(Table<'a>),
    Unread,
}

fn field<'a>(section: View<'a>, label: &[u8]) -> Field<'a> {
    let mut hits = find_iter(section.window(), label);
    match (hits.next(), hits.next()) {
        (None, _) => Field::Absent,
        (Some(offset), None) => open(section, offset, label.len()).unwrap_or(Field::Unread),
        (Some(_), Some(_)) => Field::Unread,
    }
}

fn open(mut view: View<'_>, offset: usize, label: usize) -> Option<Field<'_>> {
    let position = view.start().checked_add(offset)?.checked_add(label)?;
    view.seek(position)?;
    if view.unread().first() == Some(&0xe1) {
        return Some(Field::Null);
    }
    if view.unread().first() == Some(&0xf2) {
        view.skip(1)?;
    }
    expect(&mut view, b"\xf8")?;
    let count = integer(&mut view)?;
    let count = view.counted(u64::from(count), 1)?;
    expect(&mut view, b"\xf7")?;
    let class = integer(&mut view)?;
    expect(&mut view, b"\xfb")?;
    Some(Field::Rows(Table { view, count, class }))
}

fn integer(view: &mut View<'_>) -> Option<u32> {
    let (value, end) = crate::psb::packed_compact_int(view.unread(), 0)?;
    view.skip(end)?;
    Some(value)
}

fn class_reference(view: &mut View<'_>, class: u32) -> Option<()> {
    expect(view, b"\xf7")?;
    (integer(view)? == class).then_some(())
}

fn color_rows(
    ctx: &DecodeContext<'_>,
    table: Table<'_>,
) -> Result<Option<Vec<ColorRow>>, CodecError> {
    let empty = ColorRow {
        offset: 0,
        rgb: [Channel::Unread; 3],
        components: [None; 6],
    };
    let mut rows = ctx.alloc_filled_bounded(table.count, empty, "Creo color table rows")?;
    let mut view = table.view;
    for (index, slot) in rows.iter_mut().enumerate() {
        let Some(row) = color_row(&mut view, index, table.class) else {
            return Ok(None);
        };
        *slot = row;
    }
    Ok(Some(rows))
}

/// One color row. The first row labels its fields, and the second row starts
/// with the class of the array.
fn color_row(view: &mut View<'_>, index: usize, class: u32) -> Option<ColorRow> {
    let named = index == 0;
    if index == 1 {
        expect(view, b"\xf1")?;
        class_reference(view, class)?;
    }
    let offset = view.position();
    expect(view, b"\xe2")?;
    if named {
        expect(view, b"\xe0\x02color_rgb\0\xf8\x03")?;
    }
    let rgb = triple(view)?;
    let mut components = [None; 6];
    for (position, (slot, name)) in components.iter_mut().zip(COMPONENTS).enumerate() {
        if position == TRANSMISSION + 1 {
            if named {
                expect(view, b"\xe0\x02highlight\0\xf8\x03")?;
            }
            triple(view)?;
        }
        if named {
            expect(view, b"\xe0\x02")?;
            expect(view, name.as_bytes())?;
            expect(view, b"\0")?;
        }
        component(view, name, slot)?;
    }
    for label in [b"\xe0\x00bump\0".as_slice(), b"\xe0\x00decal\0", b"\xe0\x00texture\0"] {
        if named {
            expect(view, label)?;
        }
        expect(view, b"\xe1")?;
    }
    Some(ColorRow {
        offset,
        rgb,
        components,
    })
}

/// Three logical channels. `e4` and `e5` repeat the preceding channel once
/// and twice.
fn triple(view: &mut View<'_>) -> Option<[Channel; 3]> {
    let mut channels = [Channel::Unread; 3];
    let mut filled = 0_usize;
    while filled < channels.len() {
        let (value, copies) = match *view.unread().first()? {
            head @ (0xe4 | 0xe5) => {
                view.skip(1)?;
                let previous = *channels.get(filled.checked_sub(1)?)?;
                (previous, usize::from(head - 0xe3))
            }
            _ => (channel(view)?, 1),
        };
        let end = filled.checked_add(copies)?;
        channels.get_mut(filled..end)?.fill(value);
        filled = end;
    }
    Some(channels)
}

fn channel(view: &mut View<'_>) -> Option<Channel> {
    let (head, value) = scalar(view)?;
    Some(match value.filter(|value| (0.0..=1.0).contains(value)) {
        Some(value) if matches!(head, 0x0f | 0x29 | 0x2a) => Channel::Stored(value),
        Some(value) => Channel::Constant(value),
        None => Channel::Unread,
    })
}

/// Read one component token, and its value where the token has one in this
/// field.
fn component(view: &mut View<'_>, name: &str, slot: &mut Option<f64>) -> Option<()> {
    let (head, value) = scalar(view)?;
    let established = matches!(
        (head, name),
        (0x29 | 0x2a, _) | (0x0f, "diffuse") | (0x18, "transmission")
    );
    *slot = value.filter(|_| established);
    Some(())
}

fn scalar(view: &mut View<'_>) -> Option<(u8, Option<f64>)> {
    let head = *view.unread().first()?;
    match real(view)? {
        Value::Real(value) => Some((head, value)),
        _ => None,
    }
}

fn element_rows(
    ctx: &DecodeContext<'_>,
    table: Table<'_>,
) -> Result<Option<Vec<ElementRow>>, CodecError> {
    let empty = ElementRow {
        offset: 0,
        element: 0,
        colors: [None; 2],
    };
    let mut rows = ctx.alloc_filled_bounded(table.count, empty, "Creo element-color rows")?;
    let mut view = table.view;
    for (index, slot) in rows.iter_mut().enumerate() {
        let Some(row) = element_row(&mut view, index, table.class) else {
            return Ok(None);
        };
        *slot = row;
    }
    Ok(Some(rows))
}

/// One element row with two empty surface properties. The first row labels
/// its fields, and each later row starts with the class of the array.
fn element_row(view: &mut View<'_>, index: usize, class: u32) -> Option<ElementRow> {
    let named = index == 0;
    if !named {
        expect(view, b"\xf3")?;
        class_reference(view, class)?;
    }
    let offset = view.position();
    expect(view, b"\xe2")?;
    if named {
        expect(view, b"\xe0\x01element_id\0")?;
    }
    let element = integer(view)?;
    if named {
        expect(view, b"\xe0\x01color_inds\0\xf8\x02")?;
    }
    let mut colors = [None; 2];
    for slot in &mut colors {
        color_index(view, slot)?;
    }
    if named {
        expect(view, b"\xe0\x00surf_pl\0")?;
    }
    expect(view, b"\xf8\x02\xf7")?;
    let property = integer(view)?;
    expect(view, b"\xfb\xe2")?;
    if named {
        expect(view, b"\xe0\x00surfprop_ptr\0")?;
    } else {
        expect(view, b"\xf7")?;
        integer(view)?;
    }
    expect(view, b"\xe1\xf1")?;
    class_reference(view, property)?;
    expect(view, b"\xe2\xe1")?;
    Some(ElementRow {
        offset,
        element,
        colors,
    })
}

/// Read one index slot: `f6` is undefined and `e4` is one.
fn color_index(view: &mut View<'_>, slot: &mut Option<u32>) -> Option<()> {
    *slot = match *view.unread().first()? {
        0xf6 => {
            view.skip(1)?;
            None
        }
        0xe4 => {
            view.skip(1)?;
            Some(1)
        }
        _ => Some(integer(view)?),
    };
    Some(())
}

/// The face colors to state, and the elements that each loss names.
#[derive(Debug, Default)]
struct Plan {
    faces: Vec<FaceColor>,
    unmatched: Vec<u32>,
    unresolved: Vec<u32>,
    invalid: Vec<u32>,
    conflicting: Vec<u32>,
    one_sided: Vec<u32>,
    split: Vec<u32>,
}

impl Plan {
    /// The color table rows that a face takes, in table order.
    fn used_rows<'a>(&self, colors: &'a [ColorRow]) -> Vec<(usize, &'a ColorRow)> {
        let rows: BTreeSet<_> = self.faces.iter().map(|face| face.row).collect();
        rows.into_iter()
            .filter_map(|index| Some((index, colors.get(index)?)))
            .collect()
    }
}

#[derive(Debug, PartialEq)]
struct FaceColor {
    element: u32,
    offset: usize,
    row: usize,
    faces: Vec<FaceId>,
}

fn plan(
    elements: &[ElementRow],
    colors: &[ColorRow],
    faces: &BTreeMap<&SurfaceId, Vec<&FaceId>>,
) -> Result<Plan, CodecError> {
    let mut stated = BTreeMap::<u32, (usize, Option<[Option<u32>; 2]>)>::new();
    for row in elements {
        stated
            .entry(row.element)
            .and_modify(|(_, colors)| *colors = colors.filter(|colors| *colors == row.colors))
            .or_insert((row.offset, Some(row.colors)));
    }
    let mut plan = Plan::default();
    for (element, (offset, slots)) in stated {
        let surface = crate::identity::compose_checked::<SurfaceId>(
            &crate::identity::VISIBGEOM_SURFACE,
            element,
        )?;
        let Some(faces) = faces.get(&surface) else {
            plan.unmatched.push(element);
            continue;
        };
        let (index, one_sided) = match slots {
            Some([None, None]) => continue,
            Some([Some(first), Some(second)]) if first == second => (first, false),
            Some([Some(index), None] | [None, Some(index)]) => (index, true),
            Some([Some(_), Some(_)]) | None => {
                plan.conflicting.push(element);
                continue;
            }
        };
        let found = usize::try_from(index)
            .ok()
            .and_then(|row| Some((row, colors.get(row)?)));
        let Some((row, color)) = found else {
            plan.invalid.push(element);
            continue;
        };
        if color.color().is_none() {
            plan.unresolved.push(element);
            continue;
        }
        if one_sided {
            plan.one_sided.push(element);
        }
        if faces.len() > 1 {
            plan.split.push(element);
        }
        plan.faces.push(FaceColor {
            element,
            offset,
            row,
            faces: faces.iter().copied().cloned().collect(),
        });
    }
    Ok(plan)
}

/// State the colors that the element-color table of `NeuPrtSld` gives to the
/// faces of the model.
pub(super) fn transfer(
    ctx: &DecodeContext<'_>,
    scan: &ContainerScan<'_>,
    ir: &mut CadIr,
    annotations: &mut AnnotationBuilder,
    losses: &mut Vec<LossNote>,
) -> Result<(), CodecError> {
    let Some(section) = super::pmi::section(scan, SECTION) else {
        return Ok(());
    };
    let elements = match field(section, ELEMENT_COLORS) {
        Field::Absent | Field::Null => return Ok(()),
        Field::Rows(table) => element_rows(ctx, table)?,
        Field::Unread => None,
    };
    let Some(elements) = elements else {
        losses.push(unread_table("element_colors"));
        return Ok(());
    };
    if elements.is_empty() {
        return Ok(());
    }
    let colors = match field(section, COLOR_TABLE) {
        Field::Rows(table) => color_rows(ctx, table)?,
        Field::Absent | Field::Null | Field::Unread => None,
    };
    let Some(colors) = colors else {
        losses.push(unread_table("color_tab"));
        return Ok(());
    };
    let mut faces = BTreeMap::<_, Vec<_>>::new();
    for face in &ir.geometry.faces {
        faces.entry(&face.surface).or_default().push(&face.id);
    }
    let plan = plan(&elements, &colors, &faces)?;
    note_plan(&plan, &colors, losses);
    let mut stated = BTreeMap::new();
    for (index, row) in plan.used_rows(&colors) {
        if let Some(id) = state_appearance(ctx, ir, annotations, index, row)? {
            stated.insert(index, id);
        }
    }
    for face_color in &plan.faces {
        if let Some(appearance) = stated.get(&face_color.row) {
            bind_faces(ctx, ir, annotations, appearance, face_color)?;
        }
    }
    Ok(())
}

fn state_appearance(
    ctx: &DecodeContext<'_>,
    ir: &mut CadIr,
    annotations: &mut AnnotationBuilder,
    index: usize,
    row: &ColorRow,
) -> Result<Option<AppearanceId>, CodecError> {
    let Some(([red, green, blue], inferred)) = row.color() else {
        return Ok(None);
    };
    let Some(color) = Color::new(red, green, blue, 1.0) else {
        return Ok(None);
    };
    let id: AppearanceId = crate::identity::compose_checked(
        &cadmpeg_ir::identity_namespace!("creo", "appearance", "color"),
        index,
    )?;
    let properties = COMPONENTS
        .into_iter()
        .zip(row.components)
        .filter_map(|(name, value)| Some((NonBlankString::new(name)?, FiniteReal::new(value?)?)))
        .collect();
    ctx.charge_entities(1, "admit Creo appearance")?;
    annotate(
        annotations,
        &id,
        SECTION,
        cadmpeg_core::decode::u64_from_index(row.offset),
        "color_table_row",
        if inferred {
            Exactness::Inferred
        } else {
            Exactness::Derived
        },
    )?;
    ir.model.appearances.push(Appearance {
        id: id.clone(),
        name: None,
        asset_guid: None,
        library_id: None,
        visual_guid: None,
        physical_token: None,
        schema: None,
        category: None,
        base_color: Some(color),
        properties,
        textures: Vec::new(),
    });
    Ok(Some(id))
}

fn bind_faces(
    ctx: &DecodeContext<'_>,
    ir: &mut CadIr,
    annotations: &mut AnnotationBuilder,
    appearance: &AppearanceId,
    face_color: &FaceColor,
) -> Result<(), CodecError> {
    let element = face_color.element;
    for (ordinal, face) in face_color.faces.iter().enumerate() {
        let id: AppearanceBindingId = crate::identity::compose_checked(
            &cadmpeg_ir::identity_namespace!("creo", "appearance", "element"),
            format_args!("{element}:{ordinal}"),
        )?;
        ctx.charge_entities(1, "admit Creo appearance binding")?;
        annotate(
            annotations,
            &id,
            SECTION,
            cadmpeg_core::decode::u64_from_index(face_color.offset),
            "element_color_row",
            Exactness::Derived,
        )?;
        ir.model.appearance_bindings.push(AppearanceBinding {
            id,
            target: AppearanceTarget::Face(face.clone()).into(),
            appearance: appearance.clone(),
            precedence: None,
            source_entity_id: Some(element.to_string()),
            visible: None,
            channels: BTreeMap::new(),
            native_ref: None,
        });
    }
    Ok(())
}

fn unread_table(name: &str) -> LossNote {
    CreoLossCode::AppearanceTableUnread.note(format!(
        "The `{name}` table of `{SECTION}` has a form without a reading; its face colors are not stated."
    ))
}

fn note_plan(plan: &Plan, colors: &[ColorRow], losses: &mut Vec<LossNote>) {
    let used = plan.used_rows(colors);
    let colored: Vec<_> = plan.faces.iter().map(|face| face.element).collect();
    let inferred: Vec<_> = used
        .iter()
        .filter(|(_, row)| row.color().is_some_and(|(_, inferred)| inferred))
        .map(|(index, _)| *index)
        .collect();
    let components: Vec<_> = used
        .iter()
        .filter(|(_, row)| !row.components_stated())
        .map(|(index, _)| *index)
        .collect();
    for (code, ids, text) in [
        (
            CreoLossCode::AppearanceElementUnresolved,
            &plan.unmatched,
            "element-color record(s) name no face of the model; their colors are not stated",
        ),
        (
            CreoLossCode::AppearanceColorUnresolved,
            &plan.unresolved,
            "element-color record(s) select a color with an unread channel, or a black that only inferred constants state; the faces have no color",
        ),
        (
            CreoLossCode::AppearanceColorIndexInvalid,
            &plan.invalid,
            "element-color record(s) state an index outside the color table; the faces have no color",
        ),
        (
            CreoLossCode::AppearanceColorIndexBaseAssumed,
            &colored,
            "face color(s) read their index as a zero-based row of the color table",
        ),
        (
            CreoLossCode::AppearanceSideAssumed,
            &plan.one_sided,
            "element-color record(s) state a color for one side slot; the color is stated on the whole face",
        ),
        (
            CreoLossCode::AppearanceSideUnresolved,
            &plan.conflicting,
            "element(s) have stored colors that differ; the faces have no color",
        ),
        (
            CreoLossCode::AppearanceSplitSurfaceAssumed,
            &plan.split,
            "colored surface(s) have several bounded faces; each face takes the color",
        ),
    ] {
        note_instances(losses, code, ids, text);
    }
    note_instances(
        losses,
        CreoLossCode::AppearanceColorConstantInferred,
        &inferred,
        "color table row(s) have channels whose tokens take their values from the attribute real lane",
    );
    note_instances(
        losses,
        CreoLossCode::AppearanceComponentUnresolved,
        &components,
        "color table row(s) have a shading component without an established value or a transparency; the color is stated as opaque",
    );
}

/// Charge `code` once for `ids`, and name the first of them.
fn note_instances(
    losses: &mut Vec<LossNote>,
    code: CreoLossCode,
    ids: &[impl std::fmt::Display],
    text: &str,
) {
    if ids.is_empty() {
        return;
    }
    let named: Vec<_> = ids
        .iter()
        .take(NAMED_INSTANCES_PER_NOTE)
        .map(ToString::to_string)
        .collect();
    let more = if ids.len() > named.len() { ", ..." } else { "" };
    losses.push(code.note(format!(
        "{} {text}: {}{more}.",
        ids.len(),
        named.join(", ")
    )));
}

#[cfg(test)]
mod tests;
