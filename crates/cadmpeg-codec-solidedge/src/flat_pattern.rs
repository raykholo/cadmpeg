// SPDX-License-Identifier: Apache-2.0
//! The flat pattern of a sheet-metal part (`docs/formats/solidedge.md` §10):
//! a stored state of a root timeline of its own, never a body of the design.

use std::collections::BTreeMap;

use cadmpeg_container::compound::{CompoundSnapshot, CompoundStreamEntry};
use cadmpeg_core::decode::{u64_from_index, DecodeContext};
use cadmpeg_core::CodecError;
use cadmpeg_ir::design::container::{Container, OrderedKind, Rollback};
use cadmpeg_ir::design::evaluation::{
    Evaluation, EvaluationStatus, StateBase, StateContent, StateDelta,
};
use cadmpeg_ir::design::feature::{Feature, FeatureDefinition, FeatureOperation};
use cadmpeg_ir::design::ids::{ConfigurationId, ContainerId, EvaluationId, FeatureId};
use cadmpeg_ir::design::ops::sheet_metal::{SheetMetal, SheetMetalKind};
use cadmpeg_ir::design::refs::{Evaluated, Member, Position};
use cadmpeg_ir::document::{CadIr, Topology};
use cadmpeg_ir::ids::{Identity, ProductDefinitionId};
use cadmpeg_ir::report::loss::LossNote;
use cadmpeg_ir::topology::BodyKind;
use cadmpeg_parasolid::records::PrimaryRecords;
use cadmpeg_parasolid::{Carrier, OwnedSchemaToken};

use crate::loss::SolidEdgeLossCode;
use crate::{brep, decode, partition};

/// A flat-pattern partition of the document.
pub(crate) struct Stream<'s> {
    /// The index of the stream in the container, which scopes its identities.
    pub(crate) ordinal: usize,
    pub(crate) entry: &'s CompoundStreamEntry,
    /// The path in the storage of the document.
    pub(crate) path: &'s str,
}

/// The one body of a flat-pattern partition, with what its reading charges.
pub(crate) struct FlatPattern {
    geometry: Topology,
    configuration: Option<ConfigurationId>,
    /// The kernel schema of the partition and the stream that declares it.
    pub(crate) kernel: (OwnedSchemaToken, Carrier),
    losses: Vec<LossNote>,
}

/// Read the flat pattern of `definition`. The error states why the document's
/// flat-pattern partitions are not transferred.
pub(crate) fn read<'a>(
    ctx: &DecodeContext<'a>,
    snapshot: &CompoundSnapshot<'a>,
    streams: &[Stream<'_>],
    definition: &ProductDefinitionId,
    ir: &CadIr,
) -> Result<Result<FlatPattern, String>, CodecError> {
    let [stream] = streams else {
        return Ok(Err(format!(
            "the document stores {} flat patterns and the one in use is not known",
            streams.len()
        )));
    };
    let Some(scope) = ir
        .design
        .scopes
        .iter()
        .find(|scope| scope.definition == *definition && !scope.roots.is_empty())
    else {
        return Ok(Err(
            "the document has no decoded feature timeline beside which a flat pattern can stand"
                .into(),
        ));
    };
    let configuration = scope.active_configuration.clone();
    if configuration.is_none()
        && ir
            .design
            .configurations
            .iter()
            .any(|configuration| configuration.scope == *definition)
    {
        return Ok(Err(
            "the configuration that the flat pattern belongs to is not known".into(),
        ));
    }
    let read = ctx.run_part(|| body(ctx, snapshot, stream))?;
    Ok(read
        .map(|(geometry, kernel, losses)| FlatPattern {
            geometry,
            configuration,
            kernel,
            losses,
        })
        .map_err(|error| error.to_string()))
}

/// The geometry of the partition `stream`, when it is one whole solid body.
fn body<'a>(
    ctx: &DecodeContext<'a>,
    snapshot: &CompoundSnapshot<'a>,
    stream: &Stream<'_>,
) -> Result<(Topology, (OwnedSchemaToken, Carrier), Vec<LossNote>), CodecError> {
    let malformed = |message: &str| CodecError::Malformed(message.into());
    let source = snapshot.open(ctx, stream.entry)?;
    let payload = partition::payload(source).map_err(CodecError::from)?;
    let offset = payload
        .start()
        .checked_sub(source.start())
        .ok_or_else(|| malformed("the Parasolid payload lies before its stream"))?;
    let origin = brep::Origin::new(
        cadmpeg_ir::stream_name!("solidedge:").with_suffix(stream.entry.path()),
        u64_from_index(offset),
    );
    let records = PrimaryRecords::read(payload.window())?
        .ok_or_else(|| malformed("its Parasolid partition header is not supported"))?;
    if !records.is_terminated() {
        return Err(malformed("its node framing stops before the terminator"));
    }
    let kernel = (
        partition::schema(payload).map_err(CodecError::from)?,
        Carrier::new(stream.entry.path().to_owned()),
    );
    let mut losses = Vec::new();
    losses.extend(decode::assumed_schema(&records));
    let ordinal =
        u32::try_from(stream.ordinal).map_err(|_| malformed("too many partition streams"))?;
    // A body identifier is local to its partition, so the PartsLiteData
    // entries of the design bodies do not describe the flat body.
    let (mut candidate, _) = brep::project(
        ctx,
        &records,
        ordinal,
        &origin,
        &BTreeMap::new(),
        brep::ROLE_FLAT,
        &mut losses,
    )?;
    decode::validate_partition(ctx, &mut candidate)?;
    match candidate.geometry.bodies.as_slice() {
        [body] if body.kind == BodyKind::Solid => {}
        [_] => return Err(malformed("its body is not a solid")),
        bodies => {
            return Err(CodecError::Malformed(format!(
                "it holds {} bodies in place of one",
                bodies.len()
            )))
        }
    }
    Ok((candidate.geometry, kernel, losses))
}

/// State `flat` on the scope of `definition`: a root timeline that holds one
/// flat-pattern operation, and the stored state after it.
pub(crate) fn state(
    ctx: &DecodeContext<'_>,
    flat: FlatPattern,
    definition: &ProductDefinitionId,
    ir: &mut CadIr,
    losses: &mut Vec<LossNote>,
) -> Result<(), CodecError> {
    let Some(scope) = ir
        .design
        .scopes
        .iter_mut()
        .find(|scope| scope.definition == *definition)
    else {
        return Ok(());
    };
    ctx.charge_entities(
        u64_from_index(flat.geometry.entity_count()),
        "admit Solid Edge flat pattern entities",
    )?;
    let container = container_id();
    let feature = feature_id();
    let member = Member::Feature(feature.clone());
    scope.roots.push(container.clone());
    ir.design.containers.push(Container::Ordered {
        id: container,
        name: None,
        kind: OrderedKind::Timeline,
        members: vec![member.clone()],
        folders: Vec::new(),
        rollback: Some(Rollback::End),
        placement: None,
    });
    ir.design.features.push(Feature {
        id: feature,
        name: None,
        suppressed: None,
        definition: FeatureDefinition {
            operation: FeatureOperation::SheetMetal(Box::new(SheetMetal {
                kind: SheetMetalKind::FlatPattern { fixed: None },
                native_options: BTreeMap::new(),
                source_settings: BTreeMap::new(),
            })),
            assembly: None,
            refine: None,
            fuzzy_tolerance: None,
        },
        placement: None,
        component: None,
        driven_by: None,
        unstated: None,
        native_ref: None,
    });
    ir.design.evaluations.push(Evaluation {
        id: EvaluationId::from(Identity::compose(
            &cadmpeg_ir::identity_namespace!("solidedge", "model", "evaluation"),
            cadmpeg_ir::identity_key!("flat-pattern"),
        )),
        scope: definition.clone(),
        configuration: flat.configuration,
        of: Evaluated::State(Position::After(member)),
        status: EvaluationStatus::Current,
        content: Some(StateContent {
            base: StateBase::Empty,
            delta: StateDelta {
                records: flat.geometry,
                ..StateDelta::default()
            },
        }),
        native_ref: None,
    });
    losses.extend(flat.losses);
    losses.push(SolidEdgeLossCode::PartitionFlatAssumed.note(
        "the body of the flat-pattern partition is read as the up-to-date flat state of the \
         part; the folded body it belongs to, its fixed face and its out-of-date mark are not read",
    ));
    Ok(())
}

pub(crate) fn container_id() -> ContainerId {
    ContainerId::from(Identity::compose(
        &cadmpeg_ir::identity_namespace!("solidedge", "model", "container"),
        cadmpeg_ir::identity_key!("flat-pattern"),
    ))
}

pub(crate) fn feature_id() -> FeatureId {
    FeatureId::from(Identity::compose(
        &cadmpeg_ir::identity_namespace!("solidedge", "model", "feature"),
        cadmpeg_ir::identity_key!("flat-pattern"),
    ))
}
