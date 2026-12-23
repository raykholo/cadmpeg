// SPDX-License-Identifier: Apache-2.0
//! Colours of the part, of its bodies and of the occurrences of an assembly
//! (`docs/formats/solidedge.md` §12.4).

use std::collections::{BTreeMap, BTreeSet};

use cadmpeg_core::decode::DecodeContext;
use cadmpeg_core::text::NonBlankString;
use cadmpeg_core::CodecError;
use cadmpeg_ir::appearance::{
    Appearance, AppearanceBinding, AppearancePrecedence, AppearanceTarget,
};
use cadmpeg_ir::ids::{
    AppearanceBindingId, AppearanceId, BodyId, IdentityKey, OccurrenceId, ProductDefinitionId,
};
use cadmpeg_ir::report::loss::LossNote;
use cadmpeg_ir::scalar::FiniteReal;
use cadmpeg_ir::topology::Color;
use cadmpeg_ir::CadIr;

use crate::assembly::{occurrence_id, styles as occurrence_styles};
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

/// A document that an assembly embeds, with the bodies that it holds.
pub(crate) struct EmbeddedDocument<'s, 'a> {
    /// The site whose storage holds the document.
    pub(crate) site: u32,
    pub(crate) streams: DocStreams<'s, 'a>,
    pub(crate) bodies: Vec<BodyId>,
    /// The bodies by role and identifier; the document states its own
    /// settings.
    pub(crate) stored: Stored,
}

/// State the colours of the document `member`, of its bodies and occurrences,
/// and of the bodies of the documents that it embeds.
pub(crate) fn project<'a>(
    ctx: &DecodeContext<'a>,
    member: &DocStreams<'_, 'a>,
    definition: &ProductDefinitionId,
    stored: &Stored,
    embedded: &[EmbeddedDocument<'_, 'a>],
    ir: &mut CadIr,
    losses: &mut Vec<LossNote>,
) -> Result<(), CodecError> {
    let held: BTreeSet<&BodyId> = embedded
        .iter()
        .flat_map(|document| &document.bodies)
        .collect();
    let bodies: Vec<BodyId> = ir
        .geometry
        .bodies
        .iter()
        .map(|body| body.id.clone())
        .filter(|id| !held.contains(id))
        .collect();
    let assembly = !ir.model.occurrences.is_empty();
    let mut colors = BTreeMap::new();
    let document = Document {
        site: None,
        definition: (!assembly).then_some(definition),
        occurrences: assembly,
        bodies: &bodies,
        stored,
    };
    paint_document(ctx, member, &document, &mut colors, ir, losses)?;
    for held in embedded.iter().filter(|held| !held.bodies.is_empty()) {
        let document = Document {
            site: Some(held.site),
            definition: None,
            occurrences: false,
            bodies: &held.bodies,
            stored: &held.stored,
        };
        paint_document(ctx, &held.streams, &document, &mut colors, ir, losses)?;
    }
    for body in &mut ir.geometry.bodies {
        body.color = colors.get(&body.id).copied();
    }
    Ok(())
}

/// One document with a style table.
struct Document<'d> {
    /// The site that embeds the document, or `None` for the decoded document.
    site: Option<u32>,
    /// The definition that the base part style colours. `None` binds that
    /// style to each body.
    definition: Option<&'d ProductDefinitionId>,
    /// Whether the document places occurrences.
    occurrences: bool,
    bodies: &'d [BodyId],
    stored: &'d Stored,
}

/// State the colours that the style table of `document` gives, and add the
/// colours of its bodies to `colors`.
fn paint_document<'a>(
    ctx: &DecodeContext<'a>,
    streams: &DocStreams<'_, 'a>,
    document: &Document<'_>,
    colors: &mut BTreeMap<BodyId, Color>,
    ir: &mut CadIr,
    losses: &mut Vec<LossNote>,
) -> Result<(), CodecError> {
    let store = Store::open(ctx, streams)?;
    let objects = store.as_ref().and_then(Store::objects);
    let Some((store, objects, table)) = store.as_ref().zip(objects).and_then(|(store, objects)| {
        let table = StyleTable::read(ctx, &objects.cluster, objects.types)?;
        Some((store, objects, table))
    }) else {
        let name = document.site.map_or_else(
            || "the document".to_owned(),
            |site| format!("the embedded document JSite{site}"),
        );
        losses.push(SolidEdgeLossCode::AttributesPending.note(format!(
            "the style table of {name} does not read; its colours are not transferred"
        )));
        return Ok(());
    };
    let mut painter = Painter {
        ctx,
        table: &table,
        site: document.site,
        ir,
        losses,
        used: BTreeMap::new(),
    };
    if document.occurrences {
        let styles = occurrence_styles::read(ctx, streams, &objects)?;
        paint_occurrences(&mut painter, &styles)?;
        if document.bodies.is_empty() {
            return Ok(());
        }
    }
    let embedded_settings;
    let settings = if document.site.is_some() {
        embedded_settings = store.settings(ctx);
        &embedded_settings
    } else {
        &document.stored.settings
    };
    let words = Words {
        part: base_style(settings, PART_STYLE),
        construction: base_style(settings, CONSTRUCTION_STYLE),
        bodies: body_styles(&objects.cluster, objects.types),
    };
    paint_bodies(&mut painter, document, words, colors)
}

/// The style words that the document storage states.
struct Words {
    part: Option<u32>,
    construction: Option<u32>,
    bodies: Option<Vec<BodyStyle>>,
}

/// Bind the style of each occurrence that has one of its own. An occurrence
/// without one shows the colours of its referenced document.
fn paint_occurrences(
    painter: &mut Painter<'_, '_>,
    styles: &occurrence_styles::OccurrenceStyles,
) -> Result<(), CodecError> {
    let placed: BTreeSet<OccurrenceId> = painter
        .ir
        .model
        .occurrences
        .iter()
        .map(|occurrence| occurrence.id.clone())
        .collect();
    let mut painted = 0_usize;
    let mut unplaced = 0_usize;
    for (object, word) in &styles.words {
        let id = occurrence_id(*object);
        if !placed.contains(&id) {
            unplaced += 1;
            continue;
        }
        let key = id.as_str().to_owned();
        let color = painter.paint(*word, AppearanceTarget::Occurrence(id), &key)?;
        painted += usize::from(color.is_some());
    }
    if painted > 0 {
        let form = styles.assumed_form.map_or_else(String::new, |form| {
            format!("; the display states have form {form} and are read as form 2")
        });
        painter.losses.push(
            SolidEdgeLossCode::AppearanceOccurrenceStyleAssumed.note(format!(
                "the style word of {painted} occurrence(s) is read as a style that covers every \
                 colour of the referenced document{form}"
            )),
        );
    }
    if styles.unread {
        painter
            .losses
            .push(SolidEdgeLossCode::AttributesPending.note(
                "the display states of the occurrences do not read; a style that they state is \
                 not transferred",
            ));
    }
    for (count, what) in [
        (
            unplaced,
            "object(s) that are no transferred occurrence state a style",
        ),
        (
            styles.second,
            "occurrence(s) state a second style whose use is not known",
        ),
        (
            styles.nested,
            "object(s) of referenced documents state a style in this assembly",
        ),
    ] {
        if count > 0 {
            painter.losses.push(
                SolidEdgeLossCode::AttributesPending
                    .note(format!("{count} {what}; the style is not transferred")),
            );
        }
    }
    Ok(())
}

/// Adds appearances and their bindings to a document.
struct Painter<'a, 'ctx> {
    ctx: &'a DecodeContext<'ctx>,
    table: &'a StyleTable,
    /// The site that embeds the document of the table, when one does.
    site: Option<u32>,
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
        let precedence = matches!(target, AppearanceTarget::Occurrence(_))
            .then_some(AppearancePrecedence::Outer);
        self.ir.model.appearance_bindings.push(AppearanceBinding {
            id: AppearanceBindingId::compose(
                &cadmpeg_ir::identity_namespace!("solidedge", "style", "appearance-binding"),
                IdentityKey::encode_key_text(key),
            ),
            target: target.into(),
            appearance,
            precedence,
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
        let id = match self.site {
            None => AppearanceId::compose(
                &cadmpeg_ir::identity_namespace!("solidedge", "style", "appearance"),
                material.index,
            ),
            Some(site) => AppearanceId::compose(
                &cadmpeg_ir::identity_namespace!("solidedge", "embedded-style", "appearance"),
                IdentityKey::encode_key_text(&format!("{site}-{}", material.index)),
            ),
        };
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
    document: &Document<'_>,
    words: Words,
    colors: &mut BTreeMap<BodyId, Color>,
) -> Result<(), CodecError> {
    let Document { bodies, stored, .. } = *document;
    let part = match (words.part, document.definition) {
        (Some(word), Some(definition)) => {
            painter.assume(PART_STYLE, "design");
            painter.paint(
                word,
                AppearanceTarget::Definition(definition.clone()),
                definition.as_str(),
            )?
        }
        _ => None,
    };
    // Without a definition to bind, the base part style is bound to each body.
    let part_word = words.part.filter(|_| document.definition.is_none());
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
    let mut unpainted = 0_usize;
    let mut construction_assumed = false;
    let mut part_assumed = false;
    for id in bodies {
        let construction = stored.construction.contains(id);
        let base = if construction {
            words.construction
        } else {
            part_word
        };
        let color = if let Some(word) = own.get(id).copied().or(base) {
            let assumed = !own.contains_key(id);
            construction_assumed |= assumed && construction;
            part_assumed |= assumed && !construction;
            painter.paint(word, AppearanceTarget::Body(id.clone()), id.as_str())?
        } else {
            part.filter(|_| !construction)
        };
        match color {
            Some(color) => {
                colors.insert(id.clone(), color);
            }
            None => unpainted += 1,
        }
    }
    if part_assumed {
        painter.assume(PART_STYLE, "design");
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
    Ok(())
}
