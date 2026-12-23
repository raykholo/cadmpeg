// SPDX-License-Identifier: Apache-2.0
//! Colours of the part and its bodies
//! (`docs/formats/solidedge.md` §12.4).

use std::collections::{BTreeMap, BTreeSet};

use cadmpeg_core::decode::DecodeContext;
use cadmpeg_core::text::NonBlankString;
use cadmpeg_core::CodecError;
use cadmpeg_ir::appearance::{Appearance, AppearanceBinding, AppearanceTarget};
use cadmpeg_ir::ids::{
    AppearanceBindingId, AppearanceId, BodyId, IdentityKey, ProductDefinitionId,
};
use cadmpeg_ir::report::loss::LossNote;
use cadmpeg_ir::scalar::FiniteReal;
use cadmpeg_ir::topology::Color;
use cadmpeg_ir::CadIr;

use crate::body_records::styles::{body_styles, BodyStyle};
use crate::container::DocStreams;
use crate::embedded::Store;
use crate::loss::SolidEdgeLossCode;
use crate::settings::{base_style, PropertySet};
use crate::styles::{Material, StyleTable};

/// The setting that names the base style of design bodies.
const PART_STYLE: &str = "PartStyle";
/// The setting that names the base style of construction bodies.
const CONSTRUCTION_STYLE: &str = "ConstructionStyle";

/// What the settings and the partitions of a document state about styles.
#[derive(Default)]
pub(crate) struct Stored {
    /// The document property sets.
    pub(crate) settings: Vec<PropertySet>,
    /// The bodies of the embedded documents, whose styles are in a style table
    /// of their own.
    pub(crate) embedded: BTreeSet<BodyId>,
    /// The bodies by body identifier.
    keys: BTreeMap<u32, Vec<BodyId>>,
    /// The bodies with the construction role.
    construction: BTreeSet<BodyId>,
}

impl Stored {
    /// Add the bodies of one partition of the document.
    pub(crate) fn add(&mut self, keys: &BTreeMap<u32, BodyId>, construction: &[BodyId]) {
        for (key, body) in keys {
            self.keys.entry(*key).or_default().push(body.clone());
        }
        self.construction.extend(construction.iter().cloned());
    }
}

/// State the colours of the part and its bodies.
pub(crate) fn project<'a>(
    ctx: &DecodeContext<'a>,
    member: &DocStreams<'_, 'a>,
    definition: &ProductDefinitionId,
    stored: &Stored,
    ir: &mut CadIr,
    losses: &mut Vec<LossNote>,
) -> Result<(), CodecError> {
    if !ir.model.occurrences.is_empty() {
        losses.push(
            SolidEdgeLossCode::AttributesPending
                .note("the colours of occurrences and of embedded bodies remain undecoded"),
        );
        return Ok(());
    }
    let store = Store::open(ctx, member)?;
    let read = store.as_ref().and_then(Store::objects).and_then(|objects| {
        let table = StyleTable::read(ctx, &objects.cluster, objects.types)?;
        Some((table, body_styles(&objects.cluster, objects.types)))
    });
    let Some((table, bodies)) = read else {
        losses.push(SolidEdgeLossCode::AttributesPending.note(
            "the style table of the document does not read; its colours are not transferred",
        ));
        return Ok(());
    };
    let words = Words {
        part: base_style(&stored.settings, PART_STYLE),
        construction: base_style(&stored.settings, CONSTRUCTION_STYLE),
        bodies,
    };
    let mut painter = Painter {
        ctx,
        table: &table,
        ir,
        losses,
        used: BTreeMap::new(),
    };
    paint_bodies(&mut painter, definition, stored, words)
}

/// The style words that the document storage states.
struct Words {
    part: Option<u32>,
    construction: Option<u32>,
    bodies: Option<Vec<BodyStyle>>,
}

/// Adds appearances and their bindings to a document.
struct Painter<'a, 'ctx> {
    ctx: &'a DecodeContext<'ctx>,
    table: &'a StyleTable,
    ir: &'a mut CadIr,
    losses: &'a mut Vec<LossNote>,
    used: BTreeMap<u32, (AppearanceId, Color)>,
}

impl Painter<'_, '_> {
    /// Charge the use of the base style `setting` for the bodies of `role`.
    fn assume(&mut self, setting: &str, role: &str) {
        self.losses
            .push(SolidEdgeLossCode::AppearancePartStyleAssumed.note(format!(
                "the {setting} setting is read as the style of each {role} body without its own \
                 style"
            )));
    }

    /// Bind the style of `word` to `target`, named `key` in the binding
    /// identity. A word that names no material charges a loss.
    fn paint(
        &mut self,
        word: u32,
        target: AppearanceTarget,
        key: &str,
    ) -> Result<Option<Color>, CodecError> {
        let Some((appearance, color)) = self.appearance(word)? else {
            self.losses
                .push(SolidEdgeLossCode::AppearanceStyleUnresolved.note(format!(
                    "style word {word:#010x} of {key} names no style with a material"
                )));
            return Ok(None);
        };
        self.ctx
            .charge_entities(1, "admit Solid Edge appearance binding")?;
        self.ir.model.appearance_bindings.push(AppearanceBinding {
            id: AppearanceBindingId::compose(
                &cadmpeg_ir::identity_namespace!("solidedge", "style", "appearance-binding"),
                IdentityKey::encode_key_text(key),
            ),
            target: target.into(),
            appearance,
            precedence: None,
            source_entity_id: None,
            visible: None,
            channels: BTreeMap::new(),
            native_ref: None,
        });
        Ok(Some(color))
    }

    /// The appearance of the style that `word` names, added at its first use.
    fn appearance(&mut self, word: u32) -> Result<Option<(AppearanceId, Color)>, CodecError> {
        let Some(material) = self.table.material(word) else {
            return Ok(None);
        };
        if let Some(used) = self.used.get(&material.index) {
            return Ok(Some(used.clone()));
        }
        let [r, g, b] = material.diffuse.map(f64::from);
        let Some(color) = Color::new(r, g, b, f64::from(material.opacity)) else {
            return Ok(None);
        };
        let id = AppearanceId::compose(
            &cadmpeg_ir::identity_namespace!("solidedge", "style", "appearance"),
            material.index,
        );
        self.ctx.charge_entities(1, "admit Solid Edge appearance")?;
        self.ir.model.appearances.push(Appearance {
            id: id.clone(),
            name: Some(material.name.clone()).filter(|name| !name.trim().is_empty()),
            asset_guid: None,
            library_id: None,
            visual_guid: None,
            physical_token: None,
            schema: None,
            category: None,
            base_color: Some(color),
            properties: properties(material),
            textures: Vec::new(),
        });
        self.used.insert(material.index, (id.clone(), color));
        Ok(Some((id, color)))
    }
}

/// The shader scalars of a material beside its diffuse colour and opacity.
fn properties(material: &Material) -> BTreeMap<NonBlankString, FiniteReal> {
    let mut properties = BTreeMap::new();
    let mut add = |name: String, value: f32| {
        if let (Some(name), Some(value)) =
            (NonBlankString::new(name), FiniteReal::new(f64::from(value)))
        {
            properties.insert(name, value);
        }
    };
    add("shininess".to_owned(), material.shininess);
    for (name, colour) in [
        ("specular", material.specular),
        ("ambient", material.ambient),
        ("emission", material.emission),
    ] {
        for (channel, value) in ["red", "green", "blue"].into_iter().zip(colour) {
            add(format!("{name}_{channel}"), value);
        }
    }
    properties
}

/// The body style wins over the base style of the part.
fn paint_bodies(
    painter: &mut Painter<'_, '_>,
    definition: &ProductDefinitionId,
    stored: &Stored,
    words: Words,
) -> Result<(), CodecError> {
    let part = match words.part {
        Some(word) => {
            painter.assume(PART_STYLE, "design");
            painter.paint(
                word,
                AppearanceTarget::Definition(definition.clone()),
                definition.as_str(),
            )?
        }
        None => None,
    };
    let bodies: Vec<BodyId> = painter
        .ir
        .geometry
        .bodies
        .iter()
        .map(|body| body.id.clone())
        .collect();
    if bodies.is_empty() {
        return Ok(());
    }
    if words.bodies.is_none() {
        painter
            .losses
            .push(SolidEdgeLossCode::AppearanceBodyStyleUnread.note(
                "no body record of a part owner reads; a body style, if one is stored, is not \
                 transferred",
            ));
    }
    let mut own = BTreeMap::new();
    for BodyStyle { body, style } in words.bodies.unwrap_or_default() {
        if style == 0 {
            continue;
        }
        match stored.keys.get(&body).map(Vec::as_slice) {
            Some([id]) if !own.contains_key(id) => {
                own.insert(id.clone(), style);
            }
            _ => painter
                .losses
                .push(SolidEdgeLossCode::AppearanceBodyStyleUnread.note(format!(
                    "style word {style:#010x} of a body record has no single body"
                ))),
        }
    }
    let mut colors = BTreeMap::new();
    let mut unpainted = 0_usize;
    let mut construction_assumed = false;
    for id in bodies {
        let construction = stored.construction.contains(&id);
        let base = words.construction.filter(|_| construction);
        let color = if stored.embedded.contains(&id) {
            None
        } else if let Some(word) = own.get(&id).copied().or(base) {
            construction_assumed |= !own.contains_key(&id);
            painter.paint(word, AppearanceTarget::Body(id.clone()), id.as_str())?
        } else {
            part.filter(|_| !construction)
        };
        match color {
            Some(color) => {
                colors.insert(id, color);
            }
            None => unpainted += 1,
        }
    }
    if construction_assumed {
        painter.assume(CONSTRUCTION_STYLE, "construction");
    }
    if unpainted > 0 {
        painter
            .losses
            .push(SolidEdgeLossCode::AttributesPending.note(format!(
            "{unpainted} body(ies) have no style that resolves; their colours are not transferred"
        )));
    }
    painter
        .losses
        .push(SolidEdgeLossCode::AttributesPending.note("the colours of faces remain undecoded"));
    for body in &mut painter.ir.geometry.bodies {
        body.color = colors.get(&body.id).copied();
    }
    Ok(())
}
