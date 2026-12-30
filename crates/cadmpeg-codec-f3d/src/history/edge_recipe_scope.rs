// SPDX-License-Identifier: Apache-2.0

use super::brep_source::{faces_match_source, historical_brep_source, sole_history, FaceMatch};
use cadmpeg_f3d_native::history_records::fast_map::FastMap;
use cadmpeg_f3d_native::history_records::AsmHistory;
use cadmpeg_f3d_native::records::{
    feature::scope::DesignParameterScope, recipes::ConstructionRecipe,
    sketch_links::PersistentSubentityTag, topology::edge_identity::DesignEdgeOperand,
};
use cadmpeg_ir::{attributes::AttributeTarget, ids::FaceId};
use std::collections::HashSet;

#[derive(Clone, Copy, Default)]
pub(crate) struct Sources<'a> {
    pub(crate) operands: &'a [DesignEdgeOperand],
    pub(crate) recipes: &'a [ConstructionRecipe],
    pub(crate) tags: &'a [PersistentSubentityTag],
    pub(crate) primary_brep: Option<&'a str>,
}

type TaggedFace<'a> = (&'a PersistentSubentityTag, &'a FaceId);

#[derive(Default)]
pub(super) struct Index<'a> {
    operands: FastMap<(Option<&'a str>, u32), Vec<&'a DesignEdgeOperand>>,
    recipes: FastMap<&'a str, Option<i64>>,
    tags: FastMap<(Option<&'a str>, i64), Vec<TaggedFace<'a>>>,
    discriminated: HashSet<&'a str>,
    past: HashSet<&'a str>,
    primary_brep: Option<&'a str>,
}

impl<'a> Index<'a> {
    pub(super) fn new(sources: Sources<'a>) -> Self {
        let mut index = Self {
            discriminated: cadmpeg_f3d_native::records::sketch_links::discriminated_attributes(
                sources.tags,
            ),
            past: cadmpeg_f3d_native::records::sketch_links::past_faces(sources.tags),
            primary_brep: sources.primary_brep,
            ..Self::default()
        };
        for operand in sources.operands {
            index
                .operands
                .entry((
                    cadmpeg_f3d_native::ids::native_stream(&operand.id),
                    operand.scope_record_index,
                ))
                .or_default()
                .push(operand);
        }
        for recipe in sources.recipes {
            index.recipes.entry(&recipe.id).or_insert_with(|| {
                recipe
                    .record_index
                    .map(|index| i64::from(index.value))
                    .filter(|&value| value >= 0)
            });
        }
        for tag in sources.tags {
            if let AttributeTarget::Face(face) = &tag.target {
                let member = cadmpeg_f3d_native::ids::member_key(&tag.id);
                for &reference in &tag.design_references {
                    index
                        .tags
                        .entry((member, reference))
                        .or_default()
                        .push((tag, face));
                }
            }
        }
        index
    }

    fn joined(&self, member: Option<&'a str>, reference: Option<i64>) -> &[TaggedFace<'a>] {
        reference
            .and_then(|reference| self.tags.get(&(member, reference)))
            .map_or(&[], Vec::as_slice)
    }

    fn is_discriminated(
        &self,
        member: Option<&'a str>,
        reference: Option<i64>,
        face: &FaceId,
    ) -> bool {
        if self.discriminated.is_empty() {
            return false;
        }
        let mut tags = self
            .joined(member, reference)
            .iter()
            .filter(|(_, tagged)| *tagged == face)
            .peekable();
        tags.peek().is_some()
            && tags.all(|(tag, _)| self.discriminated.contains(tag.attribute_id()))
    }

    /// The faces that carry one name: of `faces`, those that state their BREP
    /// blob, each with whether only discriminated attributes tag it.
    fn located(
        &self,
        member: Option<&'a str>,
        reference: Option<i64>,
        faces: impl Iterator<Item = &'a FaceId>,
    ) -> Vec<(&'a FaceId, bool)> {
        faces
            .filter(|face| {
                face.as_str().starts_with("f3d:brep/")
                    || (self.primary_brep.is_some()
                        && face.as_str().starts_with("f3d:brep:entity#"))
            })
            .map(|face| (face, self.is_discriminated(member, reference, face)))
            .collect()
    }

    /// The faces of each edge-recipe name of the scope. Copied components
    /// repeat Design references, so one name can be on faces of several blobs.
    fn qualified_names(&self, scope: &DesignParameterScope) -> Vec<Vec<&'a FaceId>> {
        let mut names = Vec::new();
        let key = (
            cadmpeg_f3d_native::ids::native_stream(&scope.id),
            scope.record_index,
        );
        for operand in self.operands.get(&key).into_iter().flatten() {
            let member = cadmpeg_f3d_native::ids::member_key(&operand.id);
            let recipe = self
                .recipes
                .get(operand.recipe_id.as_str())
                .copied()
                .flatten();
            let tagged = self.joined(member, recipe).iter().map(|&(_, face)| face);
            names.push(self.located(member, recipe, operand.candidate_faces.iter().chain(tagged)));
            for reference in &operand.recipe_references {
                let id = Some(reference.design_reference);
                let tagged = self
                    .joined(member, id)
                    .iter()
                    .filter(|(tag, _)| {
                        tag.token.as_str() == reference.token
                            && tag.discriminator == reference.discriminator
                            && tag.selector == reference.selector
                    })
                    .map(|&(_, face)| face);
                names.push(self.located(
                    member,
                    id,
                    reference.candidate_faces.iter().chain(tagged),
                ));
            }
        }
        let all_discriminated = names
            .iter()
            .flatten()
            .all(|&(_, discriminated)| discriminated);
        names
            .into_iter()
            .map(|faces| {
                faces
                    .into_iter()
                    .filter(|&(_, discriminated)| all_discriminated || !discriminated)
                    .map(|(face, _)| face)
                    .collect()
            })
            .collect()
    }

    /// The one candidate history whose blob holds a face of the scope's names,
    /// where it holds a face of every name.
    pub(super) fn select<'h>(
        &self,
        scope: &DesignParameterScope,
        histories: &[&'h AsmHistory],
    ) -> Option<&'h AsmHistory> {
        scope.previous_history_state_id()?;
        let mut names = self.qualified_names(scope);
        let is_past = |face: &FaceId| self.past.contains(face.as_str());
        if names.iter().flatten().any(|face| !is_past(face)) {
            for faces in &mut names {
                faces.retain(|face| !is_past(face));
            }
        }
        names.retain(|faces| !faces.is_empty());
        let holds = |faces: &[&FaceId], source: &str| {
            faces_match_source(faces, source, FaceMatch::Any, self.primary_brep)
        };
        let history = sole_history(histories.iter().copied(), |source| {
            names.iter().any(|faces| holds(faces, source))
        })?;
        let source = historical_brep_source(&history.id)?;
        names
            .iter()
            .all(|faces| holds(faces, source))
            .then_some(history)
    }
}
