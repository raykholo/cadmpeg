// SPDX-License-Identifier: Apache-2.0
//! What the features of a Part Studio state for the features after them.

use std::collections::{BTreeMap, BTreeSet};

use cadmpeg_ir::scalar::Length;

use super::parameter::{Kind, Parameter};
use super::planes::Assumed;
use super::sketch::{SketchFrame, SolvedSketch};
use super::topology::Inputs;
use super::{id, Mapping};

/// A plane at a distance from its support, along the support's normal.
#[derive(Debug, Clone, Copy)]
pub(super) struct OffsetPlane {
    pub(super) support: SketchFrame,
    pub(super) distance: Length,
    /// The part of the frame that the stored data does not prove.
    pub(super) assumed: Option<Assumed>,
    /// The plane normal, which `support` holds, is opposite to the outward normal of the
    /// support face.
    pub(super) reversed: bool,
}

impl OffsetPlane {
    pub(super) fn sense_assumed(&self) -> bool {
        self.assumed == Some(Assumed::Frame)
    }
}

/// The bodies a feature makes, by the identities of the stored states.
pub(super) struct ResultBodies {
    pub(super) feature: String,
    pub(super) bodies: Vec<String>,
}

/// The records of the features read so far.
#[derive(Default)]
pub(super) struct History {
    pub(super) parameters: Vec<Parameter>,
    /// The variables whose latest binding is not read.
    pub(super) unresolved: BTreeSet<String>,
    /// Whether the configuration of the Part Studio states a quantity.
    pub(super) configured: bool,
    /// The configuration parameters whose stored value is no quantity.
    pub(super) unstated: BTreeSet<String>,
    /// Whether a sketch so far has stored geometry that is not proven for
    /// the configuration of the Part Studio.
    pub(super) unproven_sketch: bool,
    /// The values that the captured variable table states for the variables
    /// that one feature assigns.
    pub(super) tabled: BTreeMap<String, (super::expression::Dimension, f64)>,
    pub(super) results: Vec<ResultBodies>,
    /// The stated features, with the plane each one makes.
    pub(super) features: BTreeMap<String, Option<OffsetPlane>>,
}

impl History {
    /// The variables in force.
    pub(super) fn variables(&self) -> impl Iterator<Item = &Parameter> {
        let mut names = BTreeSet::new();
        self.parameters
            .iter()
            .rev()
            .filter(|parameter| parameter.is_active_variable())
            .filter(move |parameter| names.insert(parameter.name.as_str()))
    }

    /// The value of the captured variable table for the variable `name`.
    pub(super) fn tabled(
        &self,
        name: &str,
        dimension: super::expression::Dimension,
    ) -> Option<f64> {
        self.tabled
            .get(name)
            .filter(|(actual, _)| *actual == dimension)
            .map(|(_, value)| *value)
    }

    /// Leaves every variable in force without a read binding.
    pub(super) fn obscure_variables(&mut self) {
        let names: Vec<_> = self.variables().map(|p| p.name.clone()).collect();
        self.unresolved.extend(names);
    }

    /// The frame of the plane the feature `native` makes.
    pub(super) fn plane(&self, native: &str) -> Mapping<SketchFrame> {
        let plane = self
            .features
            .get(&id("feature", native))
            .ok_or("the selected datum plane is unresolved")?
            .ok_or("the selected feature has no resolved datum plane frame")?;
        Ok(plane.support.offset(plane.distance.get()))
    }

    /// Whether the normal sense of the plane that the feature `native` makes is assumed.
    pub(super) fn sense_assumed(&self, native: &str) -> bool {
        self.features
            .get(&id("feature", native))
            .copied()
            .flatten()
            .is_some_and(|plane| plane.sense_assumed())
    }

    pub(super) fn display_unit(parameter: &Parameter) -> Option<&str> {
        match &parameter.kind {
            Kind::Variable { display_unit, .. } => display_unit.as_deref(),
            Kind::Quantity(_) | Kind::SketchDimension => None,
        }
    }
}

/// The records of one feature. They join the history when the whole feature
/// is read.
#[derive(Default)]
pub(super) struct Staged {
    pub(super) parameters: Vec<Parameter>,
    pub(super) sketch: Option<SolvedSketch>,
    pub(super) plane: Option<OffsetPlane>,
    /// Whether the geometry of `sketch` is not proven for the configuration.
    pub(super) unproven_sketch: bool,
}

impl Staged {
    /// Joins the records to the history, and gives the plane the feature makes.
    pub(super) fn commit(self, history: &mut History, inputs: &Inputs<'_>) -> Option<OffsetPlane> {
        history.parameters.extend(self.parameters);
        history.unproven_sketch |= self.unproven_sketch;
        inputs.sketches.borrow_mut().extend(self.sketch);
        self.plane
    }
}
