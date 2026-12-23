// SPDX-License-Identifier: Apache-2.0
//! The bodies of the document that an assembly embeds for its assembly
//! features (`docs/formats/solidedge.md` §9.17).
//!
//! The embedded document holds a copy of the body of each occurrence that an
//! assembly feature can change, in the coordinates of the assembly. A body
//! whose link to its occurrence reads becomes an instance body of that
//! occurrence, unless each feature that changes the body is suppressed. The
//! other bodies belong to an embedded definition that no occurrence places.

use std::collections::{BTreeMap, BTreeSet};

use cadmpeg_core::decode::{DecodeContext, View};
use cadmpeg_core::CodecError;
use cadmpeg_ir::design::selection::{OccurrencePath, PathStep, StepRef};
use cadmpeg_ir::document::CadIr;
use cadmpeg_ir::ids::{BodyId, OccurrenceId, ProductDefinitionId};
use cadmpeg_ir::products::{InstanceBodies, ProductDefinition, Storage};
use cadmpeg_ir::report::loss::LossNote;
use cadmpeg_ir::transform::Transform;

use crate::assembly::{occurrence_id, placement, REFERENCE_CLASSES, SITE_CLASSES};
use crate::container::DocStreams;
use crate::features::{counted_name_end, function_span, part_predecessor, part_suppressed};
use crate::layout::{
    external_reference, inter_part_node, occurrence_embassy, reference_engine, weld_part_tail,
};
use crate::loss::SolidEdgeLossCode;
use crate::psm::{Cluster, Object, SpaceMap, TypeTable, SPACE_MAP_STREAM, TYPE_TABLE_STREAM};
use crate::settings::CLUSTER_STREAM;

/// The class of the object that names the site of the embedded document.
const ENGINE_CLASS: &str = "CLSID_JReferenceEngine";
/// The class that links an external reference to an occurrence.
const NODE_CLASS: &str = "CLSID_JInterPartNode";
/// The class of a reference of the embedded document into the assembly.
const EXTERNAL_CLASS: &str = "CLSID_JExtRefObject";
/// The class of a reference of the embedded document that names the occurrence.
const EMBASSY_CLASS: &str = "CLSID_JMembassy";
/// The class of the feature that creates the copy of an occurrence body.
const PART_CLASS: &str = "CLSID_JMPart";
/// The function name of that feature.
const PART_FUNCTION: &[u8] = b"JMWeldMPartAssocFunction\0";
/// The function name of the part that cuts a copy.
const CUTOUT_FUNCTION: &str = "JMCutoutFunction";

/// What the features of the embedded document state about a copy.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum CopyState {
    /// A cutout that is not suppressed changes the copy.
    Cut,
    /// Each feature that changes the copy is suppressed.
    Suppressed,
    /// The features do not state which body the occurrence shows.
    Unstated,
}

/// The occurrence whose body a body of the embedded document copies.
struct Link {
    occurrence: OccurrenceId,
    /// The map from the assembly to the referenced document.
    to_prototype: Transform,
    state: CopyState,
}

/// One embedded document of an assembly.
pub(crate) struct Embedded<'s, 'a> {
    site: u32,
    /// The streams of the embedded document.
    pub(crate) streams: DocStreams<'s, 'a>,
    /// The links by body identifier.
    links: BTreeMap<u32, Link>,
}

/// The parsed streams of an object store, which a [`Cluster`] borrows.
struct Store<'a> {
    cluster: View<'a>,
    map: SpaceMap,
    types: TypeTable,
}

impl<'a> Store<'a> {
    /// The object store of `streams`, or `None` where a stream is absent or
    /// does not read.
    fn open(
        ctx: &DecodeContext<'a>,
        streams: &DocStreams<'_, 'a>,
    ) -> Result<Option<Self>, CodecError> {
        let mut views = Vec::new();
        for path in [CLUSTER_STREAM, SPACE_MAP_STREAM, TYPE_TABLE_STREAM] {
            let Some(entry) = streams.stream(path) else {
                return Ok(None);
            };
            match streams.open(ctx, entry) {
                Ok(view) => views.push(view),
                Err(error @ CodecError::ResourceLimit(_)) => return Err(error),
                Err(_) => return Ok(None),
            }
        }
        let [cluster, map, types] = views[..] else {
            return Ok(None);
        };
        Ok(SpaceMap::parse(map.window())
            .zip(TypeTable::parse(types.window()))
            .map(|(map, types)| Self {
                cluster,
                map,
                types,
            }))
    }

    fn objects(&self) -> Option<Objects<'_>> {
        Some(Objects {
            cluster: Cluster::parse(self.cluster.window(), &self.map)?,
            types: &self.types,
        })
    }
}

/// The objects of a store with their classes.
struct Objects<'o> {
    cluster: Cluster<'o>,
    types: &'o TypeTable,
}

impl<'o> Objects<'o> {
    /// The bytes of the object `id`, when its class is one of `classes`.
    fn of_class(&self, id: u32, classes: &[&str]) -> Option<&'o [u8]> {
        let object = self.cluster.object(id)?;
        self.types
            .class_name(object.form, object.flags)
            .is_some_and(|name| classes.contains(&name))
            .then_some(object.bytes)
    }

    /// Every object of class `class`.
    fn all<'q>(&'q self, class: &'q str) -> impl Iterator<Item = Object<'o>> + 'q {
        self.cluster
            .objects()
            .filter(move |object| self.types.class_name(object.form, object.flags) == Some(class))
    }
}

/// The embedded documents that the reference engines of the assembly `member`
/// name, each once.
pub(crate) fn documents<'s, 'a>(
    ctx: &DecodeContext<'a>,
    member: &DocStreams<'s, 'a>,
) -> Result<Vec<Embedded<'s, 'a>>, CodecError> {
    let Some(store) = Store::open(ctx, member)? else {
        return Ok(Vec::new());
    };
    let Some(assembly) = store.objects() else {
        return Ok(Vec::new());
    };
    let sites: BTreeSet<u32> = assembly
        .all(ENGINE_CLASS)
        .filter_map(|engine| View::u32_le_at(engine.bytes, reference_engine::SITE))
        .filter(|site| assembly.of_class(*site, &SITE_CLASSES).is_some())
        .collect();
    let mut found = Vec::new();
    for site in sites {
        let Some(streams) = member.embedded(site) else {
            continue;
        };
        let embedded = Store::open(ctx, &streams)?;
        let links = embedded
            .as_ref()
            .and_then(Store::objects)
            .map(|objects| links(&assembly, &objects))
            .unwrap_or_default();
        found.push(Embedded {
            site,
            streams,
            links,
        });
    }
    Ok(found)
}

/// The link of each occurrence body copy of the embedded document `embedded`,
/// by body identifier.
fn links(assembly: &Objects<'_>, embedded: &Objects<'_>) -> BTreeMap<u32, Link> {
    copy_states(embedded)
        .into_iter()
        .filter_map(|(id, state)| {
            let part = embedded.of_class(id, &[PART_CLASS])?;
            let (occurrence, placed) = link(assembly, embedded, part)?;
            assembly.of_class(occurrence, &REFERENCE_CLASSES)?;
            let to_prototype = placed
                .try_inverse_affine()
                .ok()
                .filter(Transform::is_proper_rigid)?;
            Some((
                id,
                Link {
                    occurrence: occurrence_id(occurrence),
                    to_prototype,
                    state,
                },
            ))
        })
        .collect()
}

/// The state of each body copy of `embedded`, by the identifier of the part
/// that creates it. A part changes the copy at the start of its predecessor
/// chain.
fn copy_states(embedded: &Objects<'_>) -> BTreeMap<u32, CopyState> {
    let (copies, features): (Vec<_>, Vec<_>) = embedded
        .all(PART_CLASS)
        .partition(|part| counted_name_end(part.bytes, PART_FUNCTION).is_some());
    let previous: BTreeMap<u32, Option<u32>> = features
        .iter()
        .map(|part| (part.id, part_predecessor(part)))
        .collect();
    // The copy at the start of the chain of each part. A chain that is not
    // complete has no copy.
    let mut starts: BTreeMap<u32, Option<u32>> =
        copies.iter().map(|copy| (copy.id, Some(copy.id))).collect();
    for part in &features {
        let mut path = Vec::new();
        let mut at = Some(part.id);
        let start = loop {
            let Some(id) = at else { break None };
            if let Some(start) = starts.get(&id) {
                break *start;
            }
            starts.insert(id, None);
            path.push(id);
            at = previous.get(&id).copied().flatten();
        };
        starts.extend(path.into_iter().map(|id| (id, start)));
    }
    let complete = features
        .iter()
        .all(|part| starts.get(&part.id).copied().flatten().is_some());
    let mut changes: BTreeMap<u32, Vec<&Object<'_>>> = BTreeMap::new();
    for part in &features {
        if let Some(copy) = starts.get(&part.id).copied().flatten() {
            changes.entry(copy).or_default().push(part);
        }
    }
    copies
        .iter()
        .map(|copy| {
            let changes = changes.get(&copy.id).map_or(&[][..], Vec::as_slice);
            let cuts = |part: &&Object<'_>| {
                part_suppressed(part.bytes) == Some(false)
                    && function_span(part).is_some_and(|(name, _)| name == CUTOUT_FUNCTION)
            };
            let state = if changes.iter().any(cuts) {
                CopyState::Cut
            } else if complete
                && !changes.is_empty()
                && changes
                    .iter()
                    .all(|part| part_suppressed(part.bytes) == Some(true))
            {
                CopyState::Suppressed
            } else {
                CopyState::Unstated
            };
            (copy.id, state)
        })
        .collect()
}

/// The occurrence object and the placement of the body that the part feature
/// `part` creates.
fn link(assembly: &Objects<'_>, embedded: &Objects<'_>, part: &[u8]) -> Option<(u32, Transform)> {
    let tail = counted_name_end(part, PART_FUNCTION)?;
    let reference = View::u32_le_at(part, tail.checked_add(weld_part_tail::REFERENCE)?)?;
    match embedded.of_class(reference, &[EMBASSY_CLASS]) {
        Some(embassy) => embassy_link(embassy),
        None => external_link(assembly, embedded, reference),
    }
}

/// The occurrence and the placement that an embassy states. The occurrence
/// follows two counted UTF-16LE texts and four bytes.
fn embassy_link(embassy: &[u8]) -> Option<(u32, Transform)> {
    let mut at = occurrence_embassy::NAME_COUNT;
    for _ in 0..2 {
        let units = usize::try_from(View::u32_le_at(embassy, at)?).ok()?;
        at = at.checked_add(4)?.checked_add(units.checked_mul(2)?)?;
    }
    let occurrence = View::u32_le_at(embassy, at.checked_add(4)?)?;
    let placed = placement(
        embassy,
        occurrence_embassy::ROTATION,
        occurrence_embassy::TRANSLATION,
        occurrence_embassy::UNIT,
    )
    .ok()?;
    Some((occurrence, placed))
}

/// The occurrence and the placement of an external reference. The external
/// reference and the node of the assembly name each other.
fn external_link(
    assembly: &Objects<'_>,
    embedded: &Objects<'_>,
    external_id: u32,
) -> Option<(u32, Transform)> {
    let external = embedded.of_class(external_id, &[EXTERNAL_CLASS])?;
    let node = assembly.of_class(
        View::u32_le_at(external, external_reference::NODE)?,
        &[NODE_CLASS],
    )?;
    if View::u32_le_at(node, inter_part_node::REFERENCE)? != external_id {
        return None;
    }
    let occurrence = View::u32_le_at(node, inter_part_node::OCCURRENCE)?;
    let placed = placement(
        external,
        external_reference::ROTATION,
        external_reference::TRANSLATION,
        external_reference::UNIT,
    )
    .ok()?;
    Some((occurrence, placed))
}

impl Embedded<'_, '_> {
    /// State the admitted `bodies` of the embedded document on `ir`. `keys`
    /// maps the body identifiers of its partitions to the bodies.
    pub(crate) fn state(
        &self,
        ctx: &DecodeContext<'_>,
        keys: &BTreeMap<u32, BodyId>,
        bodies: &[BodyId],
        ir: &mut CadIr,
        losses: &mut Vec<LossNote>,
    ) -> Result<(), CodecError> {
        let Some(root) = ir
            .model
            .product_definitions
            .iter_mut()
            .find(|definition| definition.is_root())
        else {
            return Ok(());
        };
        let mut shown: BTreeMap<&OccurrenceId, Vec<BodyId>> = BTreeMap::new();
        let mut transforms = BTreeMap::new();
        let mut replaced = BTreeSet::new();
        let mut assumed = 0_usize;
        for (identifier, body) in keys {
            let Some(link) = self.links.get(identifier) else {
                continue;
            };
            if root.occurrences.contains(&link.occurrence) {
                if link.state == CopyState::Suppressed {
                    replaced.insert(body);
                    continue;
                }
                assumed += usize::from(link.state == CopyState::Unstated);
                shown
                    .entry(&link.occurrence)
                    .or_default()
                    .push(body.clone());
                transforms.insert(body.clone(), link.to_prototype);
            }
        }
        for (occurrence, bodies) in shown {
            ctx.charge_entities(1, "project Solid Edge instance bodies")?;
            root.instance_bodies.push(InstanceBodies {
                occurrence: OccurrencePath(vec![PathStep {
                    occurrence: StepRef::Occurrence(occurrence.clone()),
                    configuration: None,
                }]),
                bodies,
            });
        }
        for body in &mut ir.geometry.bodies {
            if let Some(transform) = transforms.get(&body.id) {
                body.transform = Some(*transform);
            }
        }
        if assumed > 0 {
            losses.push(SolidEdgeLossCode::AssemblyInstanceBodyAssumed.note(format!(
                "{assumed} body(ies) of the embedded document JSite{} copy the bodies of \
                 occurrences; the decoder assumes that each occurrence shows its copy in place of \
                 the body of the referenced document",
                self.site
            )));
        }
        if !replaced.is_empty() {
            losses.push(SolidEdgeLossCode::AssemblyInstanceBodyAssumed.note(format!(
                "each feature that changes {} body copy(ies) of the embedded document JSite{} is \
                 suppressed; the decoder assumes that each occurrence shows the body of the \
                 referenced document, and the copies belong to an embedded definition that no \
                 occurrence places",
                replaced.len(),
                self.site
            )));
        }
        let unplaced: Vec<BodyId> = bodies
            .iter()
            .filter(|body| !transforms.contains_key(*body))
            .cloned()
            .collect();
        if unplaced.is_empty() {
            return Ok(());
        }
        let unlinked = unplaced
            .iter()
            .filter(|body| !replaced.contains(*body))
            .count();
        if unlinked > 0 {
            losses.push(
                SolidEdgeLossCode::AssemblyEmbeddedBodyUnlinked.note(format!(
                    "{unlinked} body(ies) of the embedded document JSite{} name no transferred \
                     occurrence; they belong to an embedded definition that no occurrence places",
                    self.site
                )),
            );
        }
        ctx.charge_entities(1, "project Solid Edge embedded document")?;
        let mut definition =
            ProductDefinition::new(embedded_definition(self.site), Storage::Embedded);
        definition.bodies = unplaced;
        ir.model.product_definitions.push(definition);
        Ok(())
    }
}

fn embedded_definition(site: u32) -> ProductDefinitionId {
    ProductDefinitionId::compose(
        &cadmpeg_ir::identity_namespace!("solidedge", "model", "embedded-document"),
        site,
    )
}
