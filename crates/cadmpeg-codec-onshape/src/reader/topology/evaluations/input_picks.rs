// SPDX-License-Identifier: Apache-2.0
//! The entity of a feature's input state that each pick of the feature names.

use std::collections::BTreeMap;

use cadmpeg_core::CodecError;
use cadmpeg_ir::design::construction::{
    AnyConstruction, Construction, ConstructionInput, ConstructionKind, InputReference, Relation,
};
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::ids::FeatureId;
use cadmpeg_ir::design::names::{NameEntry, NativeNameValue};
use cadmpeg_ir::design::ops::body::{PatternSeeds, SplitMethod, SplitMode, SplitTool};
use cadmpeg_ir::design::ops::datum::DatumElement;
use cadmpeg_ir::design::ops::dressup::{
    Along, BlendControls, FilletSet, FilletSize, OffsetResult, StationAt,
};
use cadmpeg_ir::design::ops::shared::{Limit, PatternLayout, Span};
use cadmpeg_ir::design::ops::sheet_metal::SheetMetalKind;
use cadmpeg_ir::design::ops::sketch::SketchPlane;
use cadmpeg_ir::design::ops::swept::{ExtrudeOrigin, SweepOrientation};
use cadmpeg_ir::design::options::{Boolean, NativeOption, ProjectionDirection, Targets};
use cadmpeg_ir::design::refs::EntityRef;
use cadmpeg_ir::design::selection::{
    Anchor, MemberOrder, Members, Picked, Picks, RuleTerm, Selection,
};
use cadmpeg_ir::ids::{BodyId, EdgeId, FaceId, VertexId};
use cadmpeg_ir::CadIr;

use crate::reader::id;

/// A kind of entity that an operand takes.
#[derive(Clone, Copy)]
enum Kind {
    Body,
    Face,
    Edge,
    Vertex,
}

impl Kind {
    /// The entity of this kind in the input state that the source names `native`.
    fn entity(self, native: &str) -> Option<EntityRef> {
        match self {
            Self::Body => BodyId::mint(id("body", native)).ok().map(EntityRef::Body),
            Self::Face => FaceId::mint(id("face", native)).ok().map(EntityRef::Face),
            Self::Edge => EdgeId::mint(id("edge", native)).ok().map(EntityRef::Edge),
            Self::Vertex => VertexId::mint(id("vertex", native))
                .ok()
                .map(EntityRef::Vertex),
        }
    }
}

const BODY: &[Kind] = &[Kind::Body];
const FACE: &[Kind] = &[Kind::Face];
const EDGE: &[Kind] = &[Kind::Edge];
/// The seeds of a fillet: an edge, or a face for the edges around it.
const EDGE_OR_FACE: &[Kind] = &[Kind::Edge, Kind::Face];
const VERTEX: &[Kind] = &[Kind::Vertex];
/// An operand that gives a direction or an axis.
const DIRECTION: &[Kind] = &[Kind::Edge, Kind::Face];
/// An operand that takes bodies or faces.
const BODY_OR_FACE: &[Kind] = &[Kind::Body, Kind::Face];

/// States the entity of the feature's input state on each pick of the feature
/// whose native id names exactly one entity of the kind that the operand takes.
pub(super) fn resolve(
    ir: &mut CadIr,
    feature: &FeatureId,
    names: &BTreeMap<EntityRef, NameEntry>,
) -> Result<(), CodecError> {
    let design = &mut ir.design;
    let Some(feature) = design.features.iter_mut().find(|f| f.id == *feature) else {
        return Ok(());
    };
    let input = Input { names };
    if let FeatureOperation::Sketch(sketch) = &feature.definition.operation {
        let plane = design
            .sketches
            .iter_mut()
            .find(|row| row.id == *sketch)
            .map(|row| &mut row.plane);
        return match plane {
            Some(SketchPlane::Placed(plane)) => input.construction(plane, |_| FACE),
            _ => Ok(()),
        };
    }
    input.operation(&mut feature.definition.operation)
}

struct Input<'a> {
    names: &'a BTreeMap<EntityRef, NameEntry>,
}

impl Input<'_> {
    fn operation(&self, operation: &mut FeatureOperation) -> Result<(), CodecError> {
        match operation {
            FeatureOperation::Datum(datum) => match &mut datum.element {
                DatumElement::Plane(plane) => self.construction(plane, plane_operand),
                _ => Ok(()),
            },
            FeatureOperation::Extrude(extrude) => {
                self.selection(&mut extrude.profile, FACE)?;
                if let Some(ExtrudeOrigin::Faces { faces, .. }) = &mut extrude.origin {
                    self.selection(faces, FACE)?;
                }
                self.span(&mut extrude.span, BODY)?;
                self.boolean(&mut extrude.output.boolean)
            }
            FeatureOperation::Revolve(revolve) => {
                self.selection(&mut revolve.profile, FACE)?;
                if let Some(axis) = &mut revolve.axis {
                    self.construction(axis, |_| DIRECTION)?;
                }
                self.span(&mut revolve.span, BODY_OR_FACE)?;
                self.boolean(&mut revolve.output.boolean)
            }
            FeatureOperation::Sweep(sweep) => {
                match &mut sweep.controls.orientation {
                    Some(SweepOrientation::Surface(faces)) => self.selection(faces, FACE)?,
                    Some(SweepOrientation::Direction(direction)) => {
                        self.construction(direction, |_| DIRECTION)?;
                    }
                    _ => {}
                }
                self.boolean(&mut sweep.output.boolean)
            }
            FeatureOperation::HelicalSweep(sweep) => self.boolean(&mut sweep.output.boolean),
            FeatureOperation::Loft(loft) => self.boolean(&mut loft.output.boolean),
            FeatureOperation::Fillet(fillet) => {
                for set in &mut fillet.sets {
                    self.fillet_set(set)?;
                }
                self.controls(&mut fillet.controls)
            }
            FeatureOperation::Chamfer(chamfer) => {
                for set in &mut chamfer.sets {
                    self.selection(&mut set.edges, EDGE)?;
                }
                if let Some(NativeOption::OrderedSelection(seeds)) = chamfer
                    .native_options
                    .get_mut(&cadmpeg_ir::codec_name!("onshape:chamfer_seed_order"))
                {
                    self.selection(seeds, EDGE)?;
                }
                self.controls(&mut chamfer.controls)
            }
            FeatureOperation::Shell(shell) => {
                if let Some(bodies) = &mut shell.bodies {
                    self.selection(bodies, BODY)?;
                }
                self.selection(&mut shell.removed, FACE)
            }
            FeatureOperation::Thicken(thicken) => {
                self.selection(&mut thicken.faces, FACE)?;
                self.boolean(&mut thicken.boolean)
            }
            FeatureOperation::Offset(offset) => {
                for set in &mut offset.sets {
                    self.selection(&mut set.faces, FACE)?;
                }
                match &mut offset.result {
                    OffsetResult::Copy(output) => self.boolean(&mut output.boolean),
                    OffsetResult::Move {} => Ok(()),
                }
            }
            FeatureOperation::Extend(extend) => {
                self.selection(&mut extend.edges, EDGE)?;
                match &mut extend.output {
                    Some(output) => self.boolean(&mut output.boolean),
                    None => Ok(()),
                }
            }
            FeatureOperation::Hole(hole) => {
                if let Some(start) = &mut hole.start {
                    self.selection(start, FACE)?;
                }
                self.targets(&mut hole.targets)
            }
            FeatureOperation::Pattern(pattern) => {
                match &mut pattern.seeds {
                    PatternSeeds::Faces(faces) => self.selection(faces, FACE)?,
                    PatternSeeds::Bodies { bodies, .. } => self.selection(bodies, BODY)?,
                    PatternSeeds::Features { .. } => {}
                }
                match &mut pattern.layout {
                    PatternLayout::Linear(layout) => {
                        self.construction(&mut layout.first.direction, |_| DIRECTION)?;
                        match &mut layout.second {
                            Some(run) => self.construction(&mut run.direction, |_| DIRECTION),
                            None => Ok(()),
                        }
                    }
                    PatternLayout::Circular(layout) => {
                        self.construction(&mut layout.axis, |_| DIRECTION)
                    }
                    PatternLayout::Mirror(layout) => self.construction(&mut layout.plane, |_| FACE),
                    _ => Ok(()),
                }
            }
            FeatureOperation::Combine(combine) => {
                if let Some(target) = &mut combine.target {
                    self.selection(target, BODY)?;
                }
                self.selection(&mut combine.tools, BODY)
            }
            FeatureOperation::Split(split) => self.split(&mut split.mode),
            FeatureOperation::DeleteBodies(delete) => self.selection(&mut delete.bodies, BODY),
            FeatureOperation::TransformBodies(transform) => {
                self.selection(&mut transform.bodies, BODY)
            }
            FeatureOperation::MoveFaces(motion) => self.selection(&mut motion.faces, FACE),
            FeatureOperation::DeleteFaces(delete) => self.selection(&mut delete.faces, FACE),
            FeatureOperation::SheetMetal(sheet) => self.sheet_metal(&mut sheet.kind),
            _ => Ok(()),
        }
    }

    /// Resolves the limits of `span`. `plain` are the kinds of a limit that states no `extend`.
    fn span<Q>(&self, span: &mut Option<Span<Q>>, plain: &[Kind]) -> Result<(), CodecError> {
        let limits = match span {
            Some(Span::Between { start, end }) => [Some(start), Some(end)],
            Some(Span::Symmetric { limit, .. }) => [limit.as_mut(), None],
            None => [None, None],
        };
        for limit in limits.into_iter().flatten() {
            if let Limit::ToGeometry { target, extend, .. } = &mut **limit {
                // Only a limit that selects faces states `extend`.
                self.selection(target, if extend.is_some() { FACE } else { plain })?;
            }
        }
        Ok(())
    }

    fn fillet_set(&self, set: &mut FilletSet) -> Result<(), CodecError> {
        let FilletSet::Edges { edges, section, .. } = set else {
            return Ok(());
        };
        self.selection(edges, EDGE_OR_FACE)?;
        if let Some(FilletSize::Variable(stations)) = &mut section.size {
            for station in &mut stations.points {
                if let StationAt::Parameter {
                    along: Along::Edge(edge),
                    ..
                } = &mut station.at
                {
                    self.selection(edge, EDGE)?;
                }
            }
        }
        Ok(())
    }

    fn controls(&self, controls: &mut BlendControls) -> Result<(), CodecError> {
        match &mut controls.keep {
            Some(keep) => self.selection(keep, EDGE),
            None => Ok(()),
        }
    }

    fn split(&self, mode: &mut SplitMode) -> Result<(), CodecError> {
        let SplitMode::ByTools {
            targets,
            tools,
            method,
            ..
        } = mode
        else {
            return Ok(());
        };
        if let Some(targets) = targets {
            self.selection(targets, BODY_OR_FACE)?;
        }
        if let SplitTool::Geometry { tools, .. } = tools {
            self.selection(tools, BODY_OR_FACE)?;
        }
        if let Some(SplitMethod::Project(direction)) = method {
            if let ProjectionDirection::Along(direction) = &mut **direction {
                self.construction(direction, |_| DIRECTION)?;
            }
        }
        Ok(())
    }

    fn sheet_metal(&self, kind: &mut SheetMetalKind) -> Result<(), CodecError> {
        match kind {
            SheetMetalKind::Convert(convert) => {
                self.selection(&mut convert.body, BODY)?;
                self.selection(&mut convert.fixed, FACE)
            }
            SheetMetalKind::Flange(flange) => self.selection(&mut flange.edges, EDGE),
            SheetMetalKind::Hem(hem) => self.selection(&mut hem.edges, EDGE),
            SheetMetalKind::BreakCorner { corners, .. } => self.selection(corners, EDGE),
            SheetMetalKind::Unfold {
                fixed: Some(fixed), ..
            } => self.selection(fixed, FACE),
            // A refold takes bends that are flat in its input state, and CADIR
            // admits no planar face as a resolved bend.
            _ => Ok(()),
        }
    }

    fn boolean(&self, boolean: &mut Option<Boolean>) -> Result<(), CodecError> {
        match boolean {
            Some(Boolean::Apply { targets, .. }) => self.targets(targets),
            _ => Ok(()),
        }
    }

    fn targets(&self, targets: &mut Option<Targets>) -> Result<(), CodecError> {
        match targets {
            Some(Targets::Selected(bodies)) => self.selection(bodies, BODY),
            _ => Ok(()),
        }
    }

    fn construction<K: ConstructionKind>(
        &self,
        construction: &mut Construction<K>,
        kinds: fn(&ConstructionInput) -> &'static [Kind],
    ) -> Result<(), CodecError> {
        for input in &mut construction.inputs {
            let admitted = kinds(input);
            match &mut input.reference {
                Some(InputReference::Picks(selection)) => self.selection(selection, admitted)?,
                Some(InputReference::Built(built)) => {
                    if let AnyConstruction::Plane(plane) = &mut **built {
                        for support in &mut plane.inputs {
                            if let Some(InputReference::Picks(selection)) = &mut support.reference {
                                self.selection(selection, FACE)?;
                            }
                        }
                    }
                }
                None => {}
            }
        }
        Ok(())
    }

    fn selection<O: MemberOrder>(
        &self,
        selection: &mut Selection<O>,
        kinds: &[Kind],
    ) -> Result<(), CodecError> {
        if selection.at != Anchor::Input {
            return Ok(());
        }
        match &mut selection.picks {
            Picks::Unread => Ok(()),
            Picks::Named(members) => self.members(members, kinds),
            Picks::Rule {
                terms, excluded, ..
            } => terms
                .iter_mut()
                .chain(excluded)
                .try_for_each(|RuleTerm { seeds, .. }| self.members(seeds, kinds)),
        }
    }

    fn members<O: MemberOrder>(
        &self,
        members: &mut Members<Picked, O>,
        kinds: &[Kind],
    ) -> Result<(), CodecError> {
        let mut picks = members.as_slice().to_vec();
        for picked in &mut picks {
            self.pick(picked, kinds);
        }
        *members = Members::new(picks).map_err(CodecError::malformed)?;
        Ok(())
    }

    fn pick(&self, picked: &mut Picked, kinds: &[Kind]) {
        let Some(name) = &picked.native else {
            return;
        };
        let NativeNameValue::Text(native) = &name.value else {
            return;
        };
        let mut found = kinds
            .iter()
            .filter_map(|kind| kind.entity(native.as_str()))
            .filter(|entity| {
                self.names
                    .get(entity)
                    .is_some_and(|entry| entry.native.as_ref() == Some(name))
            });
        if let (Some(entity), None) = (found.next(), found.next()) {
            picked.resolved = Some(vec![entity]);
        }
    }
}

/// The kind of entity that an input of a construction plane takes.
fn plane_operand(input: &ConstructionInput) -> &'static [Kind] {
    match input.role.as_ref().map(|role| &role.relation) {
        Some(Relation::Coincident) => VERTEX,
        Some(Relation::Perpendicular) => EDGE,
        _ => FACE,
    }
}

#[cfg(test)]
mod tests {
    use std::collections::BTreeMap;

    use cadmpeg_core::text::NonBlankString;
    use cadmpeg_ir::design::names::{NameEntry, NativeName};
    use cadmpeg_ir::design::refs::EntityRef;

    use super::Input;

    #[test]
    fn a_pick_in_a_revolve_limit_resolves() {
        use cadmpeg_ir::design::feature::{Feature, FeatureDefinition, FeatureOperation};
        use cadmpeg_ir::design::ids::FeatureId;
        use cadmpeg_ir::design::ops::shared::{Limit, Span};
        use cadmpeg_ir::design::ops::swept::Revolve;
        use cadmpeg_ir::design::options::SolidOutput;
        use cadmpeg_ir::design::selection::{Anchor, PickTarget, Picked, Selection};
        use cadmpeg_ir::ids::FaceId;

        let codec = cadmpeg_ir::codec_id!(crate::dialect::registry_ids::FORMAT);
        let face_id = FaceId::mint("onshape:model:face#stop").unwrap();
        let face_ref = EntityRef::Face(face_id.clone());
        let native = NonBlankString::new("stop").unwrap();
        let names = BTreeMap::from([(
            face_ref.clone(),
            NameEntry {
                native: Some(NativeName::text(codec.clone(), native.clone())),
                ..NameEntry::new()
            },
        )]);
        let mut target_pick = Picked::new(PickTarget::Native { within: None });
        target_pick.native = Some(NativeName::text(codec, native));
        let mut feature = Feature::new(
            FeatureId::mint("onshape:model:feature#rev").unwrap(),
            FeatureDefinition::new(FeatureOperation::Revolve(Box::new(Revolve {
                span: Some(Span::between(
                    Limit::AtOrigin,
                    Limit::ToGeometry {
                        target: Selection::named(Anchor::Input, vec![target_pick]).unwrap(),
                        offset: None,
                        extend: None,
                        far: None,
                    },
                )),
                ..Revolve::new(
                    Selection::new(Anchor::Input, cadmpeg_ir::design::selection::Picks::Unread),
                    SolidOutput::new(),
                )
            }))),
        );
        Input { names: &names }
            .operation(&mut feature.definition.operation)
            .unwrap();
        let FeatureOperation::Revolve(revolve) = &feature.definition.operation else {
            panic!("expected revolve");
        };
        let Some(Span::Between { end, .. }) = &revolve.span else {
            panic!("expected span");
        };
        let Limit::ToGeometry { target, .. } = end.as_ref() else {
            panic!("expected to_geometry");
        };
        let cadmpeg_ir::design::selection::Picks::Named(members) = &target.picks else {
            panic!("expected named picks");
        };
        assert_eq!(
            members.as_slice()[0].resolved.as_deref(),
            Some(&[face_ref][..])
        );
    }
}
