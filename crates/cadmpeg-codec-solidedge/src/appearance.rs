// SPDX-License-Identifier: Apache-2.0
//! Colours of the part, its bodies and its faces
//! (`docs/formats/solidedge.md` §12.4).

use std::collections::{BTreeMap, BTreeSet};

use cadmpeg_core::decode::{DecodeContext, View};
use cadmpeg_core::text::NonBlankString;
use cadmpeg_core::CodecError;
use cadmpeg_ir::appearance::{Appearance, AppearanceBinding, AppearanceTarget};
use cadmpeg_ir::ids::{
    AppearanceBindingId, AppearanceId, BodyId, FaceId, IdentityKey, ProductDefinitionId,
};
use cadmpeg_ir::report::loss::LossNote;
use cadmpeg_ir::scalar::FiniteReal;
use cadmpeg_ir::topology::Color;
use cadmpeg_ir::CadIr;

use crate::body_records::styles::{body_styles, owner_styles, BodyStyle};
use crate::brep::StoredStyle;
use crate::container::DocStreams;
use crate::loss::SolidEdgeLossCode;
use crate::psm::{Cluster, SpaceMap, TypeTable, SPACE_MAP_STREAM, TYPE_TABLE_STREAM};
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
    pub(crate) keys: BTreeMap<u32, BodyId>,
    /// The bodies with the design role.
    pub(crate) design: Vec<BodyId>,
    /// The bodies with the construction role.
    pub(crate) construction: Vec<BodyId>,
    /// The style attributes of the partitions.
    pub(crate) styles: Vec<StoredStyle>,
}

/// State the colours of the part, the bodies and the faces.
pub(crate) fn project(
    ctx: &DecodeContext<'_>,
    snapshot: &DocStreams<'_, '_>,
    cluster: View<'_>,
    definition: &ProductDefinitionId,
    stored: &Stored,
    ir: &mut CadIr,
    losses: &mut Vec<LossNote>,
) -> Result<(), CodecError> {
    if !ir.model.occurrences.is_empty() {
        losses
            .push(SolidEdgeLossCode::AttributesPending.note("occurrence colours remain undecoded"));
        return Ok(());
    }
    let pending = |losses: &mut Vec<LossNote>| {
        losses.push(SolidEdgeLossCode::AttributesPending.note(
            "the style table of the document does not read; its colours are not transferred",
        ));
    };
    let (Some(map), Some(types)) = (
        snapshot.stream(SPACE_MAP_STREAM),
        snapshot.stream(TYPE_TABLE_STREAM),
    ) else {
        pending(losses);
        return Ok(());
    };
    let (map, types) = match (snapshot.open(ctx, map), snapshot.open(ctx, types)) {
        (Ok(map), Ok(types)) => (map, types),
        (Err(error @ CodecError::ResourceLimit(_)), _)
        | (_, Err(error @ CodecError::ResourceLimit(_))) => return Err(error),
        _ => {
            pending(losses);
            return Ok(());
        }
    };
    let (Some(map), Some(types)) = (
        SpaceMap::parse(map.window()),
        TypeTable::parse(types.window()),
    ) else {
        pending(losses);
        return Ok(());
    };
    let Some(cluster) = Cluster::parse(cluster.window(), &map) else {
        pending(losses);
        return Ok(());
    };
    let Some(table) = StyleTable::read(ctx, &cluster, &types) else {
        pending(losses);
        return Ok(());
    };
    let words = Words {
        part: part_word(
            &table,
            &stored.settings,
            &owner_styles(&cluster, &types),
            losses,
        ),
        construction: base_style(&stored.settings, CONSTRUCTION_STYLE),
        bodies: body_styles(&cluster, &types),
    };
    let mut painter = Painter {
        ctx,
        table: &table,
        ir,
        losses,
        used: BTreeMap::new(),
    };
    paint_bodies(&mut painter, definition, stored, words)?;
    paint_faces(&mut painter, &stored.styles)
}

/// The style words that the document storage states.
struct Words {
    part: Option<u32>,
    construction: Option<u32>,
    bodies: Option<Vec<BodyStyle>>,
}

/// The word of the part style: the setting, or else the one style with a
/// material that a part owner names.
fn part_word(
    table: &StyleTable,
    settings: &[PropertySet],
    owners: &[u32],
    losses: &mut Vec<LossNote>,
) -> Option<u32> {
    let (word, source) = if let Some(word) = base_style(settings, PART_STYLE) {
        (word, "the PartStyle setting")
    } else {
        let named: BTreeSet<u32> = owners
            .iter()
            .copied()
            .filter(|word| table.material(*word).is_some())
            .collect();
        let [word] = <[u32; 1]>::try_from(named.into_iter().collect::<Vec<_>>()).ok()?;
        (word, "the style of the part owner")
    };
    losses.push(SolidEdgeLossCode::AppearancePartStyleAssumed.note(format!(
        "{source} is read as the style of each design body without its own style"
    )));
    Some(word)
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
        Some(word) => painter.paint(
            word,
            AppearanceTarget::Definition(definition.clone()),
            definition.as_str(),
        )?,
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
        let target = match (body, stored.design.as_slice()) {
            (Some(identifier), _) => stored.keys.get(&identifier),
            (None, [sole]) => Some(sole),
            (None, _) => None,
        };
        match target {
            Some(id) if !own.contains_key(id) => {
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
    for id in bodies {
        let word = own.get(&id).copied().or_else(|| {
            words
                .construction
                .filter(|_| stored.construction.contains(&id))
        });
        let color = match word {
            Some(word) => {
                let key = id.as_str().to_owned();
                painter.paint(word, AppearanceTarget::Body(id.clone()), &key)?
            }
            None if stored.construction.contains(&id) => None,
            None => part,
        };
        match color {
            Some(color) => {
                colors.insert(id, color);
            }
            None => unpainted += 1,
        }
    }
    if unpainted > 0 {
        painter
            .losses
            .push(SolidEdgeLossCode::AttributesPending.note(format!(
            "{unpainted} body(ies) have no style that resolves; their colours are not transferred"
        )));
    }
    for body in &mut painter.ir.geometry.bodies {
        body.color = colors.get(&body.id).copied();
    }
    Ok(())
}

/// The style of a face wins over the style of the feature that made it, and
/// each wins over the style of the body.
fn paint_faces(painter: &mut Painter<'_, '_>, styles: &[StoredStyle]) -> Result<(), CodecError> {
    let faces: BTreeSet<FaceId> = painter
        .ir
        .geometry
        .faces
        .iter()
        .map(|face| face.id.clone())
        .collect();
    let mut colors = BTreeMap::new();
    let (mut both, mut unowned, mut unread) = (0_usize, 0_usize, 0_usize);
    for StoredStyle { face, words } in styles {
        let [_, own, feature, rest @ ..] = words.as_slice() else {
            unread += 1;
            continue;
        };
        if rest.iter().any(|word| *word != 0) {
            unread += 1;
        }
        let word = if *own == 0 { *feature } else { *own };
        if word == 0 {
            continue;
        }
        let Some(face) = face.as_ref().filter(|face| faces.contains(*face)) else {
            unowned += 1;
            continue;
        };
        if *own != 0 && *feature != 0 {
            both += 1;
        }
        let target = AppearanceTarget::Face(face.clone());
        if let Some(color) = painter.paint(word, target, face.as_str())? {
            colors.insert(face.clone(), color);
        }
    }
    for (count, code, text) in [
        (
            both,
            SolidEdgeLossCode::AppearanceFacePrecedenceAssumed,
            "face(s) state a face style and a feature style; the face style is used",
        ),
        (
            unowned,
            SolidEdgeLossCode::AppearanceOwnerUnread,
            "style attribute(s) have an owner that is not a transferred face",
        ),
        (
            unread,
            SolidEdgeLossCode::AppearanceStyleUnresolved,
            "style attribute(s) have values that are not read",
        ),
    ] {
        if count > 0 {
            painter.losses.push(code.note(format!("{count} {text}")));
        }
    }
    for face in &mut painter.ir.geometry.faces {
        if let Some(color) = colors.get(&face.id) {
            face.color = Some(*color);
        }
    }
    Ok(())
}
