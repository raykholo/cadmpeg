// SPDX-License-Identifier: Apache-2.0
use std::collections::BTreeMap;

use cadmpeg_core::decode::DecodeContext;
use cadmpeg_core::CodecError;
use cadmpeg_ir::design::construction::Construction;
use cadmpeg_ir::design::evaluation::EvaluationStatus;
use cadmpeg_ir::design::ids::{FeatureId, SketchConstraintId, SketchId};
use cadmpeg_ir::design::ops::sketch::{
    Derivation, DerivationMode, EntityDefinition, EntityForm, Planar, Sketch, SketchEntity,
    SketchPlane, SketchSolve,
};
use cadmpeg_ir::CadIr;

use super::super::sketch::{FaceEdge, SolvedSketch};
use super::super::{topology, Mapping};
use super::constraints;

/// What the sketch projection leaves to the notes.
#[derive(Default)]
pub(super) struct Outcome {
    /// The constraints the reader read that the design states `Native`, with
    /// the reason.
    pub(super) native: Vec<(SketchConstraintId, String)>,
    /// The sketches without a stored constraint of theirs.
    pub(super) unread: Vec<FeatureId>,
}

/// Project every sketch of `ir`, with its constraints.
pub(super) fn project(
    ctx: &DecodeContext<'_>,
    ir: &mut CadIr,
    inputs: &topology::Inputs<'_>,
    sources: &super::Sources<'_>,
) -> Result<Outcome, CodecError> {
    let mut outcome = Outcome::default();
    for source in inputs.sketches.borrow().iter() {
        let owner = FeatureId::mint(source.owner.as_str())
            .map_err(|_| CodecError::malformed("the sketch feature id is not an id"))?;
        let support = sources
            .features
            .iter()
            .find(|feature| feature.id == source.owner)
            .map(|feature| super::operation::picks::support(feature, "sketchPlane"))
            .transpose()
            .map_err(CodecError::malformed)?
            .unwrap_or_default();
        let (sketch, entities) =
            sketch_records(source, &owner, support).map_err(CodecError::malformed)?;
        let constraints = constraints::project(source, &entities);
        ctx.charge_entities(
            cadmpeg_core::decode::u64_from_index(
                entities.len() + constraints.points.len() + constraints.relations.len(),
            ) + 1,
            "Onshape design sketch",
        )?;
        reserve(&mut ir.design.sketches, 1)?;
        reserve(
            &mut ir.design.sketch_entities,
            entities.len() + constraints.points.len(),
        )?;
        reserve(
            &mut ir.design.sketch_constraints,
            constraints.relations.len(),
        )?;
        ir.design.sketches.push(sketch);
        ir.design.sketch_entities.extend(entities);
        ir.design.sketch_entities.extend(constraints.points);
        ir.design.sketch_constraints.extend(constraints.relations);
        outcome.native.extend(constraints.native);
        if source.unread {
            outcome.unread.push(owner);
        }
    }
    inputs.sketches_stated.set(true);
    Ok(outcome)
}

fn reserve<T>(rows: &mut Vec<T>, count: usize) -> Result<(), CodecError> {
    rows.try_reserve(count)
        .map_err(|_| CodecError::malformed("Onshape design allocation failed"))
}

/// The design sketch of `source`, owned by `owner`, and its entities.
fn sketch_records(
    source: &SolvedSketch,
    owner: &FeatureId,
    support: Vec<cadmpeg_ir::design::construction::ConstructionInput>,
) -> Mapping<(Sketch, Vec<SketchEntity<Planar>>)> {
    let sketch = Sketch {
        loops: Vec::new(),
        id: source.id.clone(),
        owner: owner.clone(),
        name: source.name.clone(),
        plane: SketchPlane::Placed(Box::new(Construction {
            resolved: Some(source.frame.value()?),
            inputs: support,
            after: Vec::new(),
            solution: None,
            mode: None,
            resolved_in: BTreeMap::new(),
        })),
        origin: None,
        solve: SketchSolve {
            state: None,
            status: EvaluationStatus::Current,
        },
        native_options: BTreeMap::new(),
        source_settings: BTreeMap::new(),
        native_ref: None,
    };
    let mut entities = source
        .all_entities()
        .map(|entity| {
            Ok(SketchEntity {
                id: entity.id.clone(),
                sketch: source.id.clone(),
                definition: entity.geometry.design()?,
                roles: Vec::new(),
                construction: Some(entity.construction),
                centerline: None,
                native: None,
                native_options: BTreeMap::new(),
                source_settings: BTreeMap::new(),
                native_ref: None,
            })
        })
        .collect::<Mapping<Vec<_>>>()?;
    for edge in source.region_face_edges() {
        entities.push(face_edge(edge, &source.id)?);
    }
    for entity in source.all_entities() {
        if let super::super::sketch::SolvedGeometry::Text { anchor, .. } = &entity.geometry {
            use cadmpeg_ir::design::ops::sketch::{DefiningRole, EntityRole, PlanarCurve};
            let mut point = entities
                .iter()
                .find(|row| row.id == entity.id)
                .ok_or("the sketch text entity is missing")?
                .clone();
            point.id = cadmpeg_ir::design::ids::SketchEntityId::mint(format!(
                "{}.anchor",
                entity.id.as_str()
            ))
            .map_err(|_| "the sketch text anchor id is invalid")?;
            point.definition = EntityDefinition::Free(PlanarCurve::Point(
                cadmpeg_ir::units::FinitePoint2::new(*anchor)
                    .ok_or("the sketch text anchor is invalid")?,
            ));
            point.roles = vec![EntityRole {
                of: entity.id.clone(),
                role: DefiningRole::Anchor,
            }];
            point.construction = Some(true);
            entities.push(point);
        }
    }
    Ok((sketch, entities))
}

/// The projection of a body edge into the sketch that lies on a face with that edge.
fn face_edge(edge: &FaceEdge, sketch: &SketchId) -> Mapping<SketchEntity<Planar>> {
    let EntityDefinition::Free(solved) = edge.curve.geometry.design()? else {
        return Err("a face edge has no planar curve".into());
    };
    Ok(SketchEntity {
        id: edge.curve.id.clone(),
        sketch: sketch.clone(),
        definition: EntityDefinition::Defined {
            form: Box::new(EntityForm::Derived(Box::new(Derivation {
                mode: DerivationMode::Project,
                source: super::operation::picks::body_edge(&edge.sample)?,
                piece: None,
                link: None,
            }))),
            solved: Some(solved),
        },
        roles: Vec::new(),
        construction: Some(false),
        centerline: None,
        native: None,
        native_options: BTreeMap::new(),
        source_settings: BTreeMap::new(),
        native_ref: None,
    })
}
