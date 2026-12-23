// SPDX-License-Identifier: Apache-2.0
//! Feature-state recipes, operation names, and model reference names.

#[cfg(test)]
use std::borrow::Cow;
use std::collections::{BTreeMap, BTreeSet};

use super::schema::SchemaClass;
use crate::psb;

/// Exact procedural recipe stored in a feature-state record.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum FeatureRecipe {
    /// Additive linear section sweep named `protextrude`.
    ProtrudeExtrude,
    /// Subtractive linear section sweep named `cutextrude`.
    CutExtrude,
    /// Additive rotational section sweep named `protrevolve`.
    ProtrudeRevolve,
    /// Subtractive rotational section sweep named `cutrevolve`.
    CutRevolve,
}

/// Geometry family selected by a procedural feature recipe.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum FeatureRecipeKind {
    /// Linear section sweep.
    Extrude,
    /// Rotational section sweep.
    Revolve,
}

/// Boolean effect selected by a procedural feature recipe.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum FeatureRecipeEffect {
    /// Material-adding operation.
    Protrude,
    /// Material-removing operation.
    Cut,
}

impl FeatureRecipe {
    /// Exact stored recipe name without its NUL terminator.
    pub(crate) const fn name(self) -> &'static str {
        match self {
            Self::ProtrudeExtrude => "protextrude",
            Self::CutExtrude => "cutextrude",
            Self::ProtrudeRevolve => "protrevolve",
            Self::CutRevolve => "cutrevolve",
        }
    }

    /// Section-sweep geometry family.
    pub(crate) const fn kind(self) -> FeatureRecipeKind {
        match self {
            Self::ProtrudeExtrude | Self::CutExtrude => FeatureRecipeKind::Extrude,
            Self::ProtrudeRevolve | Self::CutRevolve => FeatureRecipeKind::Revolve,
        }
    }

    /// Boolean effect of the section sweep.
    pub(crate) const fn effect(self) -> FeatureRecipeEffect {
        match self {
            Self::ProtrudeExtrude | Self::ProtrudeRevolve => FeatureRecipeEffect::Protrude,
            Self::CutExtrude | Self::CutRevolve => FeatureRecipeEffect::Cut,
        }
    }
}

const FEATURE_RECIPES: &[(&[u8], FeatureRecipe)] = &[
    (b"protextrude\0", FeatureRecipe::ProtrudeExtrude),
    (b"cutextrude\0", FeatureRecipe::CutExtrude),
    (b"protrevolve\0", FeatureRecipe::ProtrudeRevolve),
    (b"cutrevolve\0", FeatureRecipe::CutRevolve),
];

/// Stored identifier keyword, preserving `id` versus `ID`.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum IdKeyword {
    /// Lowercase `id`.
    Id,
    /// Uppercase `ID`.
    ID,
}

impl IdKeyword {
    fn from_bytes(bytes: &[u8]) -> Option<Self> {
        match bytes {
            b"id" => Some(Self::Id),
            b"ID" => Some(Self::ID),
            _ => None,
        }
    }

    fn as_str(self) -> &'static str {
        match self {
            Self::Id => "id",
            Self::ID => "ID",
        }
    }
}

/// Source of a feature-operation display name.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) enum OperationName {
    /// Stored `<Kind> id <N>` display name.
    Stored {
        /// Exact stored operation-name bytes excluding the NUL terminator.
        bytes: Vec<u8>,
        /// Stored identifier keyword.
        keyword: IdKeyword,
    },
    /// Derived operation name with no stored display name.
    Derived,
}

impl OperationName {
    pub(crate) fn display_name_stored(&self) -> bool {
        matches!(self, Self::Stored { .. })
    }

    #[cfg(test)]
    pub(crate) fn stored_name(&self) -> Option<String> {
        self.stored_name_bytes()
            .map(|bytes| String::from_utf8_lossy(bytes).into_owned())
    }

    pub(crate) fn stored_name_bytes(&self) -> Option<&[u8]> {
        match self {
            Self::Stored { bytes, .. } => Some(bytes),
            Self::Derived => None,
        }
    }

    pub(crate) fn identifier_keyword(&self) -> Option<&str> {
        match self {
            Self::Stored { keyword, .. } => Some(keyword.as_str()),
            Self::Derived => None,
        }
    }
}

/// Operation-family kind named by a feature-state record.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) enum OperationKind {
    /// Family name taken from a stored display name.
    Stored(String),
    /// Linear section-sweep family.
    Extrude,
    /// Rotational section-sweep family.
    Revolve,
    /// Consensus or conflict fallback.
    Native,
}

impl OperationKind {
    pub(crate) fn as_str(&self) -> &str {
        match self {
            Self::Stored(value) => value,
            Self::Extrude => "Extrude",
            Self::Revolve => "Revolve",
            Self::Native => "Native Feature",
        }
    }

    fn from_recipe(recipe: FeatureRecipe) -> Self {
        match recipe.kind() {
            FeatureRecipeKind::Extrude => Self::Extrude,
            FeatureRecipeKind::Revolve => Self::Revolve,
        }
    }
}

/// DEPDB recipe prefix pairing a schema class with a parent feature.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) struct DepdbPrefix {
    /// Root feature-definition schema class.
    pub(crate) schema: SchemaClass,
    /// Previous or parent feature identifier.
    pub(crate) parent: u32,
}

/// Resolution of a feature's procedural recipe in one stored source state.
///
/// A source state that competes with another may still name the recipe it
/// stored; that candidate is source evidence, not a resolution.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum RecipeState {
    /// No recipe is stored.
    None,
    /// One recipe is resolved.
    Resolved(FeatureRecipe),
    /// Competing recipes prevent resolution.
    Conflicting {
        /// Candidate retained by this source state.
        candidate: Option<FeatureRecipe>,
    },
}

impl RecipeState {
    /// Resolved recipe available to geometry consumers.
    #[cfg(test)]
    pub(super) fn resolved(self) -> Option<FeatureRecipe> {
        match self {
            Self::Resolved(recipe) => Some(recipe),
            Self::None | Self::Conflicting { .. } => None,
        }
    }

    /// Stored recipe candidate retained for source records.
    pub(crate) fn candidate(self) -> Option<FeatureRecipe> {
        match self {
            Self::Resolved(recipe) => Some(recipe),
            Self::Conflicting { candidate } => candidate,
            Self::None => None,
        }
    }

    /// Whether competing recipes prevent resolution.
    pub(crate) fn is_conflicting(self) -> bool {
        matches!(self, Self::Conflicting { .. })
    }
}

impl From<Option<FeatureRecipe>> for RecipeState {
    fn from(recipe: Option<FeatureRecipe>) -> Self {
        recipe.map_or(Self::None, Self::Resolved)
    }
}

/// Resolution of a feature's procedural recipe across its stored states.
///
/// The projection selects one state per feature, so competing recipes leave
/// no candidate to carry.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum RecipeResolution {
    /// No recipe is stored.
    None,
    /// One recipe is resolved.
    Resolved(FeatureRecipe),
    /// Competing recipes prevent resolution.
    Conflicting,
}

impl RecipeResolution {
    /// Resolved recipe available to geometry consumers.
    pub(crate) fn resolved(self) -> Option<FeatureRecipe> {
        match self {
            Self::Resolved(recipe) => Some(recipe),
            Self::None | Self::Conflicting => None,
        }
    }

    /// Whether competing recipes prevent resolution.
    pub(crate) fn is_conflicting(self) -> bool {
        matches!(self, Self::Conflicting)
    }
}

impl From<Option<FeatureRecipe>> for RecipeResolution {
    fn from(recipe: Option<FeatureRecipe>) -> Self {
        recipe.map_or(Self::None, Self::Resolved)
    }
}

impl From<RecipeState> for RecipeResolution {
    fn from(state: RecipeState) -> Self {
        match state {
            RecipeState::None => Self::None,
            RecipeState::Resolved(recipe) => Self::Resolved(recipe),
            RecipeState::Conflicting { .. } => Self::Conflicting,
        }
    }
}

mod sealed {
    /// Closed set of procedural recipe forms.
    pub(crate) trait Sealed {}

    impl Sealed for super::RecipeState {}
    impl Sealed for super::RecipeResolution {}
}

/// Stored or resolved procedural recipe form.
pub(crate) trait RecipeForm: sealed::Sealed {}

impl RecipeForm for RecipeState {}
impl RecipeForm for RecipeResolution {}

/// One stored feature-state record, before current-state selection.
pub(crate) type FeatureOperationState = FeatureOperation<RecipeState>;

/// Feature-operation family named by a feature-state record.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct FeatureOperation<R: RecipeForm = RecipeResolution> {
    /// Numeric feature identifier following `id` in the stored name.
    pub(crate) feature_id: u32,
    /// Operation-family kind.
    pub(crate) kind: OperationKind,
    /// Display-name source.
    pub(crate) name: OperationName,
    /// Procedural recipe resolution for this state.
    pub(crate) recipe: R,
    /// Multiple stored display states prevent a unique current-state selection.
    pub(crate) display_state_conflict: bool,
    /// DEPDB recipe prefix, when present.
    pub(crate) depdb: Option<DepdbPrefix>,
    /// Byte offset of the operation name in the original stream.
    pub(crate) offset: usize,
}

impl FeatureOperationState {
    /// Project one selected source state onto the current-state operation.
    fn project(&self) -> FeatureOperation {
        FeatureOperation {
            feature_id: self.feature_id,
            kind: self.kind.clone(),
            name: self.name.clone(),
            recipe: self.recipe.into(),
            display_state_conflict: self.display_state_conflict,
            depdb: self.depdb,
            offset: self.offset,
        }
    }
}

impl<R: RecipeForm> FeatureOperation<R> {
    pub(crate) fn display_name_stored(&self) -> bool {
        self.name.display_name_stored()
    }

    #[cfg(test)]
    pub(crate) fn stored_name(&self) -> Option<String> {
        self.name.stored_name()
    }

    pub(crate) fn root_schema_class(&self) -> Option<SchemaClass> {
        self.depdb.map(|prefix| prefix.schema)
    }

    pub(crate) fn parent_feature_id(&self) -> Option<u32> {
        self.depdb.map(|prefix| prefix.parent)
    }
}

/// Feature name joined to its model feature identifier by `mdl_feat_ref_info_new`.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct FeatureReferenceName {
    /// Numeric model feature identifier.
    pub(crate) feature_id: u32,
    /// Exact stored feature-name bytes excluding the NUL terminator.
    pub(crate) name_bytes: Vec<u8>,
    /// Reference-database object identifier.
    pub(crate) own_reference_id: u32,
    /// Stored reference type.
    pub(crate) reference_type: u32,
    /// Byte offset of the `f7 0x71` entry header.
    pub(crate) offset: usize,
}

#[cfg(test)]
impl FeatureReferenceName {
    /// Stored name decoded with replacement for invalid UTF-8 sequences.
    pub(crate) fn name(&self) -> Cow<'_, str> {
        String::from_utf8_lossy(&self.name_bytes)
    }
}

/// One curve-chain entry in the reference list of a feature.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct CurveChainReference {
    /// Feature that owns the reference list.
    pub(crate) referencing_feature_id: u32,
    /// Feature that the entry names.
    pub(crate) feature_id: u32,
    /// Stored reference type.
    pub(crate) reference_type: u32,
    /// Exact stored feature-name bytes excluding the NUL terminator.
    pub(crate) name_bytes: Vec<u8>,
    /// Curves of the chain.
    pub(crate) member_ids: Vec<u32>,
    /// Byte offset of the entry.
    pub(crate) offset: usize,
}

/// Head of the reference list of one feature.
struct ReferenceListHead {
    feature_id: u32,
    count: u32,
    start: usize,
    entries: usize,
}

/// `<feature-id> f6 [f7 <class>] f8 <count> f7 <array> fb e3 f7 <array + 1>`
fn reference_list_head(payload: &[u8], marker: usize) -> Option<ReferenceListHead> {
    (payload.get(marker) == Some(&0xf6)).then_some(())?;
    let wide = marker
        .checked_sub(2)
        .filter(|&start| matches!(payload.get(start), Some(0x80..=0xbf)));
    let start = match wide {
        Some(start) => start,
        None => marker.checked_sub(1)?,
    };
    let (feature_id, _) = psb::compact_int(payload, start);
    let mut cursor = marker + 1;
    if payload.get(cursor) == Some(&psb::token::ENTITY_REF) {
        cursor = psb::reference_id(payload, cursor + 1).ok()?.1;
    }
    (payload.get(cursor) == Some(&psb::token::ARRAY_OPEN)).then_some(())?;
    let (count, after_count) = psb::compact_int(payload, cursor + 1);
    (payload.get(after_count) == Some(&psb::token::ENTITY_REF)).then_some(())?;
    let (array, after_array) = psb::reference_id(payload, after_count + 1).ok()?;
    (payload.get(after_array..after_array + 3) == Some(&[0xfb, 0xe3, psb::token::ENTITY_REF]))
        .then_some(())?;
    let (entry_class, entries) = psb::reference_id(payload, after_array + 3).ok()?;
    (array.checked_add(1) == Some(entry_class)).then_some(())?;
    Some(ReferenceListHead {
        feature_id,
        count,
        start,
        entries,
    })
}

/// The reference type of a feature reference to a curve chain.
pub(crate) const CURVE_CHAIN_REFERENCE: u32 = 3;

/// Decode the reference-list entries that carry a curve chain: a name entry, one
/// attribute byte, then `f8 <count>` and the curve identifiers. A list ends at
/// the next list head, or after its declared number of name entries.
pub(crate) fn curve_chain_references(payload: &[u8]) -> Vec<CurveChainReference> {
    let heads = (0..payload.len())
        .filter_map(|marker| reference_list_head(payload, marker))
        .collect::<Vec<_>>();
    let mut chains = Vec::new();
    for (index, head) in heads.iter().enumerate() {
        let end = heads
            .get(index + 1)
            .map_or(payload.len(), |next| next.start);
        let mut cursor = head.entries;
        let mut read = 0;
        while cursor < end && read < head.count {
            let Some((name, after)) = name_entry(payload, cursor) else {
                cursor += 1;
                continue;
            };
            read += 1;
            cursor = after;
            let Some(member_ids) = chain_members(payload, after) else {
                continue;
            };
            chains.push(CurveChainReference {
                referencing_feature_id: head.feature_id,
                feature_id: name.feature_id,
                reference_type: name.reference_type,
                name_bytes: name.name_bytes,
                member_ids,
                offset: name.offset,
            });
        }
    }
    chains
}

/// The `f8 <count> <ids>` array one attribute byte after a name entry.
fn chain_members(payload: &[u8], attribute: usize) -> Option<Vec<u32>> {
    let open = attribute.checked_add(1)?;
    (payload.get(open) == Some(&psb::token::ARRAY_OPEN)).then_some(())?;
    let (count, mut cursor) = psb::compact_int(payload, open + 1);
    let mut members = Vec::new();
    for _ in 0..count {
        let (member, next) = psb::reference_id(payload, cursor).ok()?;
        members.push(member);
        cursor = next;
    }
    (!members.is_empty()).then_some(members)
}

/// Read `<own-ref-id> <reference-type> <feature-id> <name> 00 <own-ref-id>
/// <own-ref-id>` at `start`, and the offset after it. The entry offset is
/// `start`.
fn name_entry(payload: &[u8], start: usize) -> Option<(FeatureReferenceName, usize)> {
    let (own_reference_id, after_reference) = psb::compact_int(payload, start);
    let (reference_type, after_type) = psb::compact_int(payload, after_reference);
    let (feature_id, name_start) = psb::compact_int(payload, after_type);
    if after_reference == start
        || after_type == after_reference
        || name_start == after_type
        || feature_id == 0
    {
        return None;
    }
    let name_end = payload
        .get(name_start..)?
        .iter()
        .take(256)
        .position(|byte| *byte == 0)
        .map(|relative| name_start + relative)?;
    let name_bytes = &payload[name_start..name_end];
    if name_bytes.is_empty() || name_bytes.iter().any(u8::is_ascii_control) {
        return None;
    }
    let (first_close, after_first_close) = psb::compact_int(payload, name_end + 1);
    let (second_close, after_second_close) = psb::compact_int(payload, after_first_close);
    if after_first_close == name_end + 1
        || after_second_close == after_first_close
        || first_close != own_reference_id
        || second_close != own_reference_id
    {
        return None;
    }
    let entry = FeatureReferenceName {
        feature_id,
        name_bytes: name_bytes.to_vec(),
        own_reference_id,
        reference_type,
        offset: start,
    };
    Some((entry, after_second_close))
}

/// Decode structurally closed feature-name entries from model reference data.
pub(crate) fn reference_names(payload: &[u8]) -> Vec<FeatureReferenceName> {
    let mut names = Vec::new();
    let Some(last) = payload.len().checked_sub(2) else {
        return names;
    };
    for offset in 0..last {
        if payload.get(offset..offset + 2) != Some(&[psb::token::ENTITY_REF, 0x71]) {
            continue;
        }
        if let Some((mut entry, _)) = name_entry(payload, offset + 2) {
            entry.offset = offset;
            names.push(entry);
        }
    }
    names
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
struct FeatureRecipeBinding {
    recipe: FeatureRecipe,
    root_schema_class: SchemaClass,
    parent_feature_id: u32,
    offset: usize,
}

/// Longest recipe name that a feature name record is read with.
const RECIPE_NAME_MAX_BYTES: usize = 64;

/// One feature name record of a protrusion or cut: the display name and the
/// recipe name that follow the feature identifier, root schema class, and
/// parent feature.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct FeatureNameRecord {
    /// Numeric feature identifier.
    pub(crate) feature_id: u32,
    /// Root feature-definition schema class, 916 or 917.
    pub(crate) schema: SchemaClass,
    /// Previous or parent feature identifier.
    pub(crate) parent: u32,
    /// Stored recipe name without its NUL terminator, not limited to the
    /// recipes that [`FeatureRecipe`] admits.
    pub(crate) recipe_name: Vec<u8>,
    /// Byte offset of the record in the original stream.
    pub(crate) offset: usize,
}

/// Decode every complete feature name record of one feature-state namespace, in
/// byte order.
pub(crate) fn name_records(payload: &[u8]) -> Vec<FeatureNameRecord> {
    let mut records = Vec::new();
    for marker in 0..payload.len() {
        if payload.get(marker) != Some(&psb::token::ENTITY_REF) {
            continue;
        }
        let Ok((_, after_marker)) = psb::reference_id(payload, marker + 1) else {
            continue;
        };
        let (feature_id, after_feature) = psb::compact_int(payload, after_marker);
        let (schema_class, after_schema) = psb::compact_int(payload, after_feature);
        if after_feature == after_marker
            || after_schema == after_feature
            || !matches!(schema_class, 916 | 917)
            || payload.get(after_schema) != Some(&0xf6)
        {
            continue;
        }
        let (parent_feature_id, display_start) = psb::compact_int(payload, after_schema + 1);
        let Some(display_end) = payload
            .get(display_start..)
            .and_then(|bytes| bytes.iter().take(96).position(|byte| *byte == 0))
            .map(|relative| display_start + relative)
        else {
            continue;
        };
        let recipe_start = display_end + 3;
        if display_end == display_start
            || payload.get(display_end + 1..recipe_start) != Some(&[0xf6, 0x00])
        {
            continue;
        }
        let Some(tail) = payload.get(recipe_start..) else {
            continue;
        };
        let Some(length) = tail
            .iter()
            .take(RECIPE_NAME_MAX_BYTES + 1)
            .position(|byte| *byte == 0)
        else {
            continue;
        };
        let Some(recipe_name) = tail
            .get(..length)
            .filter(|name| !name.is_empty() && name.iter().all(u8::is_ascii_graphic))
        else {
            continue;
        };
        records.push(FeatureNameRecord {
            feature_id,
            schema: SchemaClass::from(schema_class),
            parent: parent_feature_id,
            recipe_name: recipe_name.to_vec(),
            offset: marker,
        });
    }
    records
}

fn recipe_bindings(payload: &[u8]) -> Vec<(u32, FeatureRecipeBinding)> {
    name_records(payload)
        .into_iter()
        .filter_map(|record| {
            let (_, recipe) = FEATURE_RECIPES.iter().find(|(name, _)| {
                name.strip_suffix(b"\0".as_slice()) == Some(record.recipe_name.as_slice())
            })?;
            Some((
                record.feature_id,
                FeatureRecipeBinding {
                    recipe: *recipe,
                    root_schema_class: record.schema,
                    parent_feature_id: record.parent,
                    offset: record.offset,
                },
            ))
        })
        .collect()
}

fn agreeing_recipe_binding(bindings: &[FeatureRecipeBinding]) -> Option<FeatureRecipeBinding> {
    let first = *bindings.first()?;
    bindings
        .iter()
        .all(|binding| {
            binding.recipe == first.recipe
                && binding.root_schema_class == first.root_schema_class
                && binding.parent_feature_id == first.parent_feature_id
        })
        .then_some(first)
}

fn inline_recipe_resolution(record: &[u8]) -> RecipeState {
    let mut found = None;
    for (name, recipe) in FEATURE_RECIPES {
        let Some(first) = cadmpeg_core::bytes::find(record, name) else {
            continue;
        };
        if found.is_some() || cadmpeg_core::bytes::find_from(record, name, first + 1).is_some() {
            return RecipeState::Conflicting { candidate: None };
        }
        found = Some(*recipe);
    }
    found.into()
}

fn conflicting_recipe_features(bindings: &[(u32, FeatureRecipeBinding)]) -> BTreeSet<u32> {
    let mut by_feature = BTreeMap::<u32, Vec<FeatureRecipeBinding>>::new();
    for (feature_id, binding) in bindings {
        match by_feature.entry(*feature_id) {
            std::collections::btree_map::Entry::Vacant(entry) => {
                let values = vec![*binding];
                entry.insert(values);
            }
            std::collections::btree_map::Entry::Occupied(mut entry) => {
                let values = entry.get_mut();
                values.push(*binding);
            }
        }
    }
    let mut conflicting = BTreeSet::new();
    for (feature_id, bindings) in by_feature {
        if agreeing_recipe_binding(&bindings).is_none() {
            conflicting.insert(feature_id);
        }
    }
    conflicting
}

/// Value ranges of `tm_sec`, `tm_min`, `tm_hour`, `tm_mday`, and `tm_mon`.
const TIMESTAMP_FIELD_RANGES: [std::ops::RangeInclusive<u32>; 5] =
    [0..=60, 0..=59, 0..=23, 1..=31, 0..=11];
/// Compact `tm_year` occupies one or two bytes.
const TIMESTAMP_YEAR_MAX_BYTES: usize = 2;

/// Whether a complete compact `modif_time` compound
/// `e2 <tm_sec> <tm_min> <tm_hour> <tm_mday> <tm_mon> <tm_year>` ends at `end`.
fn timestamp_ends_at(payload: &[u8], end: usize) -> bool {
    let shortest = 1 + TIMESTAMP_FIELD_RANGES.len() + 1;
    (shortest..shortest + TIMESTAMP_YEAR_MAX_BYTES).any(|length| {
        let Some(start) = end.checked_sub(length) else {
            return false;
        };
        if payload.get(start) != Some(&0xe2) {
            return false;
        }
        let mut cursor = start + 1;
        for range in &TIMESTAMP_FIELD_RANGES {
            match psb::complete_compact_int(payload, cursor) {
                Some((value, next)) if range.contains(&value) => cursor = next,
                _ => return false,
            }
        }
        psb::complete_compact_int(payload, cursor).is_some_and(|(_, next)| next == end)
    })
}

/// Start of an `item_name` that follows its compact `modif_time` compound.
/// `family_start` is the first byte of the backward family-byte run; only the
/// compact `tm_year` can join that run.
fn item_name_after_timestamp(
    payload: &[u8],
    family_start: usize,
    separator: usize,
) -> Option<usize> {
    let mut ends = (family_start..=separator)
        .take(TIMESTAMP_YEAR_MAX_BYTES + 1)
        .filter(|end| timestamp_ends_at(payload, *end));
    let end = ends.next()?;
    ends.next().is_none().then_some(end)
}

/// Start of an `item_name` that follows `f7 <class> <feature-id>`. The marker,
/// class and identifier bytes can join the family-byte run; the identifier must
/// be the one the name itself states.
fn item_name_after_reference(
    payload: &[u8],
    family_start: usize,
    separator: usize,
    feature_id: u32,
) -> Option<usize> {
    let from = family_start.checked_sub(1).unwrap_or(family_start);
    let marker = from
        + payload
            .get(from..separator)?
            .iter()
            .rposition(|byte| *byte == psb::token::ENTITY_REF)?;
    let (_, after_class) = psb::reference_id(payload, marker + 1).ok()?;
    let (stated, name_start) = psb::complete_compact_int(payload, after_class)?;
    (stated == feature_id && name_start < separator).then_some(name_start)
}

/// Decode every NUL-terminated `<Kind> id <N>` operation state and bounded
/// procedural-recipe record from one feature-state namespace, in byte order.
pub(crate) fn operation_states(payload: &[u8]) -> Vec<FeatureOperationState> {
    const SEPARATORS: &[&[u8]] = &[b" id ", b" ID "];
    let family_byte = |byte: u8| {
        byte.is_ascii_alphanumeric()
            || byte >= 0x80
            || matches!(byte, b' ' | b'_' | b'-' | b'/' | b'(' | b')')
    };
    let bound_recipes = recipe_bindings(payload);
    let conflicting_features = conflicting_recipe_features(&bound_recipes);
    let mut first_bindings = BTreeMap::new();
    let mut repeated = BTreeSet::new();
    for &(feature_id, binding) in &bound_recipes {
        if first_bindings.contains_key(&feature_id) {
            repeated.insert(feature_id);
        }
        first_bindings.entry(feature_id).or_insert(binding);
    }
    let mut displayed = BTreeSet::new();
    let mut result = Vec::new();
    let Some(last) = payload.len().checked_sub(4) else {
        return result;
    };
    for separator in 0..last {
        let Some(separator_bytes) = SEPARATORS.iter().find(|candidate| {
            payload.get(separator..separator + candidate.len()) == Some(**candidate)
        }) else {
            continue;
        };
        let digits = &payload[separator + separator_bytes.len()..];
        let Some(end) = digits.iter().position(|byte| *byte == 0) else {
            continue;
        };
        if end == 0 || !digits[..end].iter().all(u8::is_ascii_digit) {
            continue;
        }
        let Some(feature_id) = std::str::from_utf8(&digits[..end])
            .ok()
            .and_then(|digits| digits.parse::<u32>().ok())
        else {
            continue;
        };
        let mut offset = separator;
        while offset > 0 && family_byte(payload[offset - 1]) {
            offset -= 1;
        }
        if let Some(name_start) = item_name_after_timestamp(payload, offset, separator) {
            offset = name_start;
        }
        if let Some(name_start) = item_name_after_reference(payload, offset, separator, feature_id)
        {
            offset = name_start;
        }
        while offset < separator && std::str::from_utf8(&payload[offset..separator]).is_err() {
            offset += 1;
        }
        let family = &payload[offset..separator];
        if family.is_empty() || family.first() == Some(&b' ') || family.last() == Some(&b' ') {
            continue;
        }
        let record_start = payload[..offset]
            .iter()
            .rposition(|byte| *byte == 0xe3)
            .map_or(0, |position| position + 1);
        let record = &payload[record_start..offset];
        let first_binding = first_bindings.get(&feature_id).copied();
        let bound_recipe = first_binding.filter(|_| !conflicting_features.contains(&feature_id));
        displayed.insert(feature_id);
        let recipe = if first_binding.is_none() {
            inline_recipe_resolution(record)
        } else {
            bound_recipe.map_or(RecipeState::Conflicting { candidate: None }, |binding| {
                RecipeState::Resolved(binding.recipe)
            })
        };
        let kind = String::from_utf8_lossy(family).into_owned();
        let name_bytes = payload[offset..separator + separator_bytes.len() + end].to_vec();
        result.push(FeatureOperation {
            feature_id,
            kind: OperationKind::Stored(kind),
            name: OperationName::Stored {
                bytes: name_bytes,
                keyword: IdKeyword::from_bytes(&separator_bytes[1..separator_bytes.len() - 1])
                    .unwrap_or(IdKeyword::Id),
            },
            recipe,
            display_state_conflict: false,
            depdb: bound_recipe.map(|binding| DepdbPrefix {
                schema: binding.root_schema_class,
                parent: binding.parent_feature_id,
            }),
            offset,
        });
    }
    for (feature_id, binding) in bound_recipes {
        if !repeated.contains(&feature_id) && displayed.contains(&feature_id) {
            continue;
        }
        result.push(FeatureOperation {
            feature_id,
            kind: OperationKind::from_recipe(binding.recipe),
            name: OperationName::Derived,
            recipe: if conflicting_features.contains(&feature_id) {
                RecipeState::Conflicting {
                    candidate: Some(binding.recipe),
                }
            } else {
                RecipeState::Resolved(binding.recipe)
            },
            display_state_conflict: false,
            depdb: Some(DepdbPrefix {
                schema: binding.root_schema_class,
                parent: binding.parent_feature_id,
            }),
            offset: binding.offset,
        });
    }
    result.as_mut_slice().sort_by_key(|left| left.offset);
    let mut display_counts = BTreeMap::<u32, usize>::new();
    for operation in result
        .iter()
        .filter(|operation| operation.display_name_stored())
    {
        match display_counts.entry(operation.feature_id) {
            std::collections::btree_map::Entry::Vacant(entry) => {
                entry.insert(1);
            }
            std::collections::btree_map::Entry::Occupied(mut entry) => *entry.get_mut() += 1,
        }
    }
    let mut conflicting_display_features = BTreeSet::new();
    for (feature_id, count) in display_counts {
        if count > 1 {
            conflicting_display_features.insert(feature_id);
        }
    }
    for operation in &mut result {
        operation.display_state_conflict =
            conflicting_display_features.contains(&operation.feature_id);
    }
    result
}

/// Audit action of an `MdlStatus` record that creates a feature.
const AUDIT_FEATURE_CREATE: u32 = 0x14b8;
/// Audit action of an `MdlStatus` record that deletes a feature.
const AUDIT_FEATURE_DELETE: u32 = 0x14b7;

/// One creation or deletion of a feature in the `MdlStatus` modification audit
/// trail.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) struct FeatureAuditEvent {
    /// Byte position of the record's `e3` opener.
    pub(crate) offset: usize,
    /// The feature the record acts on.
    pub(crate) feature_id: u32,
    /// The feature type the record states, a schema class code.
    pub(crate) feature_type: Option<u32>,
    /// Whether the record deletes the feature. Otherwise it creates it.
    pub(crate) deletes: bool,
}

/// Decode the feature creation and deletion records of one `MdlStatus`
/// namespace, in byte order.
///
/// A record is `e3 <action> e2 03 <feature-type> <feature-id> f6`. The type is
/// a compact integer or `f6`.
pub(crate) fn audit_events(payload: &[u8]) -> Vec<FeatureAuditEvent> {
    let event = |offset: usize| {
        let (&opener, record) = payload.get(offset..)?.split_first()?;
        if opener != psb::token::COMPOUND_CLOSE {
            return None;
        }
        let (action, cursor) = psb::complete_compact_int(record, 0)?;
        let deletes = match action {
            AUDIT_FEATURE_CREATE => false,
            AUDIT_FEATURE_DELETE => true,
            _ => return None,
        };
        let object = record.get(cursor..)?.strip_prefix(&[0xe2, 0x03])?;
        let (feature_type, cursor) = match object.first()? {
            0xf6 => (None, 1),
            _ => {
                let (feature_type, cursor) = psb::complete_compact_int(object, 0)?;
                (Some(feature_type), cursor)
            }
        };
        let (feature_id, cursor) = psb::complete_compact_int(object, cursor)?;
        (object.get(cursor) == Some(&0xf6)).then_some(FeatureAuditEvent {
            offset,
            feature_id,
            feature_type,
            deletes,
        })
    };
    (0..payload.len()).filter_map(event).collect()
}

/// For each feature whose creation records state two or more types, the type
/// that the last of them states. The events are in byte order.
pub(crate) fn audit_replaced_types(events: &[FeatureAuditEvent]) -> BTreeMap<u32, u32> {
    let mut last = BTreeMap::new();
    let mut replaced = BTreeSet::new();
    for event in events.iter().filter(|event| !event.deletes) {
        let Some(feature_type) = event.feature_type else {
            continue;
        };
        if last
            .insert(event.feature_id, feature_type)
            .is_some_and(|previous| previous != feature_type)
        {
            replaced.insert(event.feature_id);
        }
    }
    last.retain(|feature_id, _| replaced.contains(feature_id));
    last
}

/// The features whose last creation or deletion record deletes them. The events
/// are in byte order.
pub(crate) fn audit_deleted_features(events: &[FeatureAuditEvent]) -> BTreeSet<u32> {
    let mut deleted = BTreeSet::new();
    for event in events {
        if event.deletes {
            deleted.insert(event.feature_id);
        } else {
            deleted.remove(&event.feature_id);
        }
    }
    deleted
}

/// Decode one unambiguous or consensus operation projection per feature identifier.
pub(crate) fn operations(payload: &[u8]) -> Vec<FeatureOperation> {
    project_states(&operation_states(payload))
}

pub(crate) fn project_states(states: &[FeatureOperationState]) -> Vec<FeatureOperation> {
    let mut by_feature = BTreeMap::<u32, Vec<&FeatureOperationState>>::new();
    for state in states {
        by_feature.entry(state.feature_id).or_default().push(state);
    }
    let mut projections = Vec::new();
    for states in by_feature.into_values() {
        let Some(first) = states.first() else {
            continue;
        };
        if !states.iter().all(|state| {
            state.kind == first.kind && state.recipe == first.recipe && state.depdb == first.depdb
        }) {
            continue;
        }
        let repeated = states.len() > 1;
        if let Some(state) = states.into_iter().next() {
            let mut projection = state.project();
            if repeated {
                projection.name = OperationName::Derived;
                projection.display_state_conflict = true;
            }
            projections.push(projection);
        }
    }
    projections.sort_by_key(|state| state.offset);
    projections
}

#[cfg(test)]
mod tests {
    mod current_operations;
    mod item_names;

    use super::reference_names;
    use std::borrow::Cow;

    #[test]
    fn a_name_after_a_reference_to_its_own_feature_starts_after_the_identifier() {
        let family = |payload: &[u8]| {
            super::operation_states(payload)
                .into_iter()
                .map(|state| state.kind)
                .collect::<Vec<_>>()
        };
        let stored = |name: &str| vec![super::OperationKind::Stored(name.to_owned())];
        // `f7 5a` then identifier 66, the letter `B`.
        assert_eq!(
            family(b"\x08\xf3\xf7ZBDatum Point id 66\0"),
            stored("Datum Point")
        );
        // Another identifier leaves the bytes in the name.
        assert_eq!(
            family(b"\x08\xf3\xf7ZDDatum Point id 66\0"),
            stored("ZDDatum Point")
        );
    }

    #[test]
    fn audit_events_read_complete_creation_and_deletion_records() {
        use super::{audit_deleted_features, audit_events, FeatureAuditEvent};
        let created = b"\xe3\x94\xb8\xe2\x03\x83\x95\x28\xf6";
        let deleted = b"\xe3\x94\xb7\xe2\x03\xf6\x28\xf6";
        let data = [created.as_slice(), deleted].concat();
        let events = audit_events(&data);
        assert_eq!(
            events,
            [
                FeatureAuditEvent {
                    offset: 0,
                    feature_id: 40,
                    feature_type: Some(917),
                    deletes: false
                },
                FeatureAuditEvent {
                    offset: created.len(),
                    feature_id: 40,
                    feature_type: None,
                    deletes: true
                },
            ]
        );
        assert!(audit_deleted_features(&events).contains(&40));
    }

    #[test]
    fn replaced_types_keep_the_last_of_two_creation_types() {
        use super::{audit_replaced_types, FeatureAuditEvent};
        let event = |feature_id, feature_type, deletes| FeatureAuditEvent {
            offset: 0,
            feature_id,
            feature_type,
            deletes,
        };
        let events = [
            event(4, Some(928), false),
            event(5, Some(914), false),
            event(5, Some(914), false),
            event(6, Some(914), false),
            event(6, None, false),
            event(6, Some(913), true),
            event(4, Some(914), false),
        ];
        assert_eq!(
            audit_replaced_types(&events),
            std::collections::BTreeMap::from([(4, 914)])
        );
    }

    #[test]
    fn audit_events_refuse_other_actions_and_incomplete_records() {
        use super::audit_events;
        for data in [
            // Another action.
            b"\xe3\x94\xb4\xe2\x03\x83\x95\x28\xf6".as_slice(),
            // Another object type.
            b"\xe3\x94\xb7\xe2\x08\x83\x95\x28\xf6",
            // No closing null after the identifier.
            b"\xe3\x94\xb7\xe2\x03\x83\x95\x28\x00",
            // Truncated.
            b"\xe3\x94\xb7\xe2\x03\x83",
            b"\xe3\x94",
        ] {
            assert!(audit_events(data).is_empty(), "{data:02x?}");
        }
    }

    #[test]
    fn name_records_read_any_complete_recipe_name() {
        use super::name_records;
        let data = b"\xf7\x01\x04\x83\x95\xf6\x02Sweep 1\0\xf6\x00featvarswp\0";
        let records = name_records(data);
        let [record] = records.as_slice() else {
            panic!("one name record: {records:?}");
        };
        assert_eq!(record.feature_id, 4);
        assert_eq!(record.parent, 2);
        assert_eq!(record.recipe_name, b"featvarswp");
    }

    #[test]
    fn name_records_refuse_incomplete_and_unbounded_recipe_names() {
        use super::name_records;
        let prefix = b"\xf7\x01\x04\x83\x95\xf6\x02Sweep 1\0\xf6\x00".as_slice();
        for tail in [
            // No terminator.
            b"featvarswp".to_vec(),
            // Empty.
            b"\0".to_vec(),
            // A control byte.
            b"feat\x01\0".to_vec(),
            // Longer than the bound.
            [vec![b'a'; super::RECIPE_NAME_MAX_BYTES + 1], vec![0]].concat(),
        ] {
            let data = [prefix, &tail].concat();
            assert!(name_records(&data).is_empty(), "{data:02x?}");
        }
    }

    #[test]
    fn reference_names_read_one_entry() {
        let data = b"\xf7\x71\x01\x05\x02Name\0\x01\x01";
        assert_eq!(reference_names(data).len(), 1);
    }

    #[test]
    fn reference_name_text_follows_stored_bytes() {
        let data = b"\xf7\x71\x01\x05\x02N\xff\0\x01\x01";
        let mut names = reference_names(data);
        let [record] = names.as_mut_slice() else {
            panic!("one closed reference name");
        };
        assert_eq!(record.name_bytes, b"N\xff");
        assert_eq!(record.name(), "N\u{fffd}");
        assert!(matches!(record.name(), Cow::Owned(_)));
        record.name_bytes = b"Renamed".to_vec();
        assert_eq!(record.name(), Cow::Borrowed("Renamed"));
    }
}

#[cfg(test)]
mod curve_chain_tests {
    use super::curve_chain_references;

    const LIST: &[u8] = b"\xe3\x07\xf6\xf8\x02\xf7\x20\xfb\xe3\xf7\x21\
        \x05\x03\x05Path\0\x05\x05\x00\xf8\x02\x0b\x0c\xe3\
        \x06\x05\x06Plane\0\x06\x06\x40\x06\xe3";

    #[test]
    fn a_chain_entry_states_its_list_owner_and_curves() {
        let chains = curve_chain_references(LIST);
        assert_eq!(chains.len(), 1);
        assert_eq!(chains[0].referencing_feature_id, 7);
        assert_eq!(chains[0].feature_id, 5);
        assert_eq!(chains[0].reference_type, 3);
        assert_eq!(chains[0].name_bytes, b"Path");
        assert_eq!(chains[0].member_ids, [11, 12]);
    }

    #[test]
    fn a_truncated_or_unheaded_chain_is_not_read() {
        assert!(curve_chain_references(&LIST[..24]).is_empty());
        assert!(curve_chain_references(&LIST[3..]).is_empty());
    }
}
