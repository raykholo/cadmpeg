// SPDX-License-Identifier: Apache-2.0
//! Model relations that drive a dimension, stated as expressions over the
//! parameters they name.
//!
//! A relation names a dimension `d<id>`. A section dimension table states that
//! identifier in its section's `dim_id_tab`; any other dimension is the
//! `dim_array` element of that identifier. Both joins are by identifier. The
//! stored values only refute a reading: a join whose row or element holds
//! another value than the dimension symbol is not taken, and a relation whose
//! value does not give its dimension's stored value is not stated.

use std::collections::btree_map::Entry;
use std::collections::{BTreeMap, BTreeSet};

use cadmpeg_core::text::NonBlankString;
use cadmpeg_ir::design::dimension::{ParameterRef, RefTarget};
use cadmpeg_ir::design::expr::{Expression, MulOp, Neutral, Node, UnaryOp};
use cadmpeg_ir::design::ids::ParameterId;
use cadmpeg_ir::design::parameter::{
    DesignParameter, ParameterDefinition, ParameterOwner, ParameterValue,
};
use cadmpeg_ir::design::units::{Quantity, Unit, UnitFactor, UnitSymbol, ValueKind};
use cadmpeg_ir::document::CadIr;
use cadmpeg_ir::ids::ProductDefinitionId;
use cadmpeg_ir::report::loss::LossNote;
use cadmpeg_ir::scalar::{FiniteReal, NonNegativeReal, PositiveReal};

use super::parameters::{canonical_factor, FIRST_POWER};
use super::sketches::Owners;
use crate::container::ContainerScan;
use crate::decode::parameter::{ParameterReading, ParameterSource};
use crate::decode::source_carriers::SourceUnitCarriers;
use crate::feature::definitions::DimensionUnit;
use crate::feature::dimensions::ANGULAR_DIMENSION_TYPE;
use crate::feature::relations::{ModelRelations, Relation, Symbol, Term};
use crate::loss::{CreoLossCode, NAMED_INSTANCES_PER_NOTE};

/// Relative agreement a relation's value needs with the stored value.
const VALUE_AGREEMENT: f64 = 1e-9;

/// `dim_type` values of a `dim_array` element that measure a length: linear,
/// radius, chamfer distance, depth and shell wall.
const LENGTH_DIMENSION_TYPES: [u32; 5] = [1, 3, 9, 62, 209];

/// Terms one expression nests, through the definitions of the parameters it
/// reads.
// resource-cap: MAX_DEPTH = 2
const MAX_DEPTH: usize = 256;
/// Terms read into expressions over all the relations of one model.
// resource-cap: MAX_NODES = 4
const MAX_NODES: usize = 65_536;

/// The quantity of a dimension or of an expression.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
struct Powers {
    length: i8,
    angle: i8,
}

const REAL: Powers = Powers {
    length: 0,
    angle: 0,
};
const LENGTH: Powers = Powers {
    length: 1,
    angle: 0,
};
const ANGLE: Powers = Powers {
    length: 0,
    angle: 1,
};

/// The parameter of one dimension identifier.
struct Dimension {
    id: ParameterId,
    powers: Powers,
    /// The value of the joined row or element, in canonical units.
    value: f64,
    /// The parameter to add, for a dimension no section table holds.
    added: Option<DesignParameter>,
}

/// A user parameter, built once.
struct UserDefinition {
    parameter: DesignParameter,
    /// Terms its definition nests, through the parameters it reads.
    depth: usize,
    /// The symbol indices of the parameters its definition reads.
    reads: Vec<usize>,
}

/// What one expression reads.
#[derive(Default)]
struct Reads {
    /// Symbol indices of user parameters.
    parameters: Vec<usize>,
    /// Parameters of the dimensions that no section table holds.
    dimensions: Vec<DesignParameter>,
}

struct Projection<'a, 's, 'o> {
    scan: &'a ContainerScan<'s>,
    carriers: &'a SourceUnitCarriers,
    relations: &'a ModelRelations,
    statements: &'a [Relation],
    owners: &'a Owners<'o>,
    scope: &'a ProductDefinitionId,
    length_unit: UnitSymbol,
    /// The statements that drive each user parameter, by symbol index.
    drivers: BTreeMap<usize, Vec<usize>>,
    /// The user parameters built, by symbol index. `None` is one that is not
    /// stated.
    users: BTreeMap<usize, Option<UserDefinition>>,
    /// Terms read so far, against [`MAX_NODES`].
    nodes: usize,
    /// Parameters the relations add, by identity.
    added: BTreeMap<ParameterId, DesignParameter>,
}

/// Replaces the definition of each dimension parameter a relation drives with
/// the relation, adds the user parameters and the dimensions it names, and
/// adds to `losses` the note naming the relations not stated.
pub(super) fn project(
    scan: &ContainerScan,
    carriers: &SourceUnitCarriers,
    ir: &mut CadIr,
    owners: &Owners<'_>,
    length_unit: UnitSymbol,
    scope: &ProductDefinitionId,
    losses: &mut Vec<LossNote>,
) {
    let Some(relations) = &scan.features.relations else {
        return;
    };
    let Some(statements) = &relations.statements else {
        losses.push(CreoLossCode::DesignRelationUnresolved.note(
            "The model relations hold a form that is not read; no dimension states its relation."
                .to_owned(),
        ));
        return;
    };
    let mut projection = Projection {
        scan,
        carriers,
        relations,
        statements,
        owners,
        scope,
        length_unit,
        drivers: BTreeMap::new(),
        users: BTreeMap::new(),
        nodes: 0,
        added: BTreeMap::new(),
    };
    projection.define_driven();
    // The statements that drive each dimension identifier.
    let targets = statements
        .iter()
        .enumerate()
        .filter_map(|(index, statement)| Some((projection.identifier(statement.target)?, index)))
        .fold(
            BTreeMap::<u32, Vec<usize>>::new(),
            |mut targets, (id, index)| {
                targets.entry(id).or_default().push(index);
                targets
            },
        );
    let mut driven = BTreeMap::new();
    let mut unresolved = BTreeSet::new();
    for (index, statement) in statements.iter().enumerate() {
        let Symbol::Dimension(symbol) = statement.target else {
            continue;
        };
        let Some(id) = projection.identifier(statement.target) else {
            unresolved.insert(format!("dimension symbol {symbol}"));
            continue;
        };
        let stated = (targets.get(&id).map(Vec::len) == Some(1))
            .then(|| projection.state(statement, symbol, index, &targets))
            .flatten();
        match stated {
            Some((parameter, expression)) => {
                driven.insert(parameter, expression);
            }
            None => {
                unresolved.insert(format!("d{id}"));
            }
        }
    }
    for (id, mut parameter) in projection.added {
        if let Some(expression) = driven.remove(&id) {
            parameter.definition = ParameterDefinition::Expression(expression);
        }
        ir.design.parameters.push(parameter);
    }
    for parameter in &mut ir.design.parameters {
        if let Some(expression) = driven.remove(&parameter.id) {
            parameter.definition = ParameterDefinition::Expression(expression);
        }
    }
    let unresolved = unresolved.into_iter().collect::<Vec<_>>();
    for names in unresolved.chunks(NAMED_INSTANCES_PER_NOTE) {
        losses.push(CreoLossCode::DesignRelationUnresolved.note(format!(
            "Relations that drive these dimensions are not stated; their parameters keep their stored values: {}",
            names.join(", ")
        )));
    }
}

impl Projection<'_, '_, '_> {
    fn identifier(&self, symbol: Symbol) -> Option<u32> {
        match symbol {
            Symbol::Dimension(index) => self.relations.dimensions.get(index)?.id,
            Symbol::Parameter(_) => None,
        }
    }

    fn stored(&self, symbol: Symbol) -> Option<f64> {
        match symbol {
            Symbol::Dimension(index) => self.relations.dimensions.get(index)?.value,
            Symbol::Parameter(index) => self.relations.parameters.get(index)?.value,
        }
    }

    /// The value of `term` over the stored values, in model units.
    fn evaluate(&self, term: &Term) -> Option<f64> {
        let value = match term {
            Term::Symbol(symbol) => self.stored(*symbol)?,
            Term::Number(number) => *number,
            Term::SheetThickness => return None,
            Term::Negate(operand) => -self.evaluate(operand)?,
            Term::Multiply(left, right) => self.evaluate(left)? * self.evaluate(right)?,
            Term::Divide(left, right) => self.evaluate(left)? / self.evaluate(right)?,
        };
        value.is_finite().then_some(value)
    }

    /// Whether the stored values give the statement.
    fn agrees(&self, statement: &Relation) -> Option<bool> {
        let stored = self.stored(statement.target)?;
        let value = self.evaluate(&statement.value)?;
        Some(same_value(value, stored))
    }

    /// The parameter a statement drives and its expression.
    fn state(
        &mut self,
        statement: &Relation,
        symbol: usize,
        index: usize,
        targets: &BTreeMap<u32, Vec<usize>>,
    ) -> Option<(ParameterId, Expression)> {
        if !self.agrees(statement)? {
            return None;
        }
        // A dimension read before its own statement holds an earlier value.
        if !self.reads_earlier(&statement.value, index, targets) {
            return None;
        }
        let target = self.dimension(symbol)?;
        let mut reads = Reads::default();
        let (mut node, powers, _) = self.node(&statement.value, index, &mut reads)?;
        if powers == REAL {
            // A plain number drives a dimension in the model's unit.
            let (factor, unit) = self.model_unit(target.powers);
            node = product(
                node,
                MulOp::Multiply,
                Node::Number {
                    value: NonNegativeReal::new(factor)?,
                    unit,
                },
            );
        } else if powers != target.powers {
            return None;
        }
        reads.dimensions.extend(target.added);
        self.keep(reads);
        Some((target.id, Expression::Neutral(Neutral(node))))
    }

    /// Adds the parameters of `reads`, with all that their definitions read.
    fn keep(&mut self, reads: Reads) {
        let mut pending = reads.parameters;
        while let Some(index) = pending.pop() {
            let Some(Some(user)) = self.users.get(&index) else {
                continue;
            };
            if let Entry::Vacant(entry) = self.added.entry(user.parameter.id.clone()) {
                entry.insert(user.parameter.clone());
                pending.extend_from_slice(&user.reads);
            }
        }
        for parameter in reads.dimensions {
            self.added.entry(parameter.id.clone()).or_insert(parameter);
        }
    }

    fn reads_earlier(
        &self,
        term: &Term,
        index: usize,
        targets: &BTreeMap<u32, Vec<usize>>,
    ) -> bool {
        match term {
            Term::Symbol(symbol) => self.identifier(*symbol).is_none_or(|id| {
                targets
                    .get(&id)
                    .is_none_or(|drivers| drivers.iter().all(|&driver| driver < index))
            }),
            Term::Number(_) | Term::SheetThickness => true,
            Term::Negate(operand) => self.reads_earlier(operand, index, targets),
            Term::Multiply(left, right) | Term::Divide(left, right) => {
                self.reads_earlier(left, index, targets)
                    && self.reads_earlier(right, index, targets)
            }
        }
    }

    /// Model length units in millimetres.
    fn length_scale(&self) -> f64 {
        self.carriers
            .length_scale_mm()
            .map_or(1.0, PositiveReal::get)
    }

    /// The unit of one model unit of `powers`.
    fn model_unit(&self, powers: Powers) -> (f64, Unit) {
        if powers == ANGLE {
            return (1.0, unit(UnitSymbol::Deg));
        }
        let scale = self.length_scale();
        if canonical_factor(self.length_unit) == Some(scale) {
            (1.0, unit(self.length_unit))
        } else {
            (scale, unit(UnitSymbol::Mm))
        }
    }

    /// The expression of `term`, which statement `before` reads, its quantity
    /// and the terms it nests. What it reads is added to `reads`.
    fn node(
        &mut self,
        term: &Term,
        before: usize,
        reads: &mut Reads,
    ) -> Option<(Node<ParameterRef>, Powers, usize)> {
        self.nodes = self.nodes.checked_add(1)?;
        if self.nodes > MAX_NODES {
            return None;
        }
        let (node, powers, depth) = match term {
            Term::Symbol(Symbol::Parameter(index)) => {
                let (id, depth) = self.user_parameter(*index, before)?;
                reads.parameters.push(*index);
                (reference(id), REAL, depth.checked_add(1)?)
            }
            Term::Symbol(Symbol::Dimension(index)) => {
                let dimension = self.dimension(*index)?;
                reads.dimensions.extend(dimension.added);
                (reference(dimension.id), dimension.powers, 1)
            }
            Term::Number(number) => (literal(*number)?, REAL, 1),
            Term::SheetThickness => return None,
            Term::Negate(operand) => {
                let (operand, powers, depth) = self.node(operand, before, reads)?;
                (negate(operand), powers, depth.checked_add(1)?)
            }
            Term::Multiply(left, right) => {
                let (left, a, first) = self.node(left, before, reads)?;
                let (right, b, second) = self.node(right, before, reads)?;
                let powers = Powers {
                    length: a.length.checked_add(b.length)?,
                    angle: a.angle.checked_add(b.angle)?,
                };
                let node = product(left, MulOp::Multiply, right);
                (node, powers, first.max(second).checked_add(1)?)
            }
            Term::Divide(left, right) => {
                let (left, a, first) = self.node(left, before, reads)?;
                let (right, b, second) = self.node(right, before, reads)?;
                let powers = Powers {
                    length: a.length.checked_sub(b.length)?,
                    angle: a.angle.checked_sub(b.angle)?,
                };
                let node = product(left, MulOp::Divide, right);
                (node, powers, first.max(second).checked_add(1)?)
            }
        };
        (depth <= MAX_DEPTH).then_some((node, powers, depth))
    }

    /// Builds the user parameters that one statement drives, in statement
    /// order. A statement reads only parameters of earlier statements, so no
    /// definition is built while another is.
    fn define_driven(&mut self) {
        let statements = self.statements;
        for (index, statement) in statements.iter().enumerate() {
            if let Symbol::Parameter(parameter) = statement.target {
                self.drivers.entry(parameter).or_default().push(index);
            }
        }
        for (index, statement) in statements.iter().enumerate() {
            let Symbol::Parameter(parameter) = statement.target else {
                continue;
            };
            if self.drivers.get(&parameter).map(Vec::len) == Some(1) {
                let user = self.define(parameter, Some((index, statement)));
                self.users.insert(parameter, user);
            }
        }
    }

    /// The identity and depth of the user parameter at `index`, as statement
    /// `before` reads it.
    fn user_parameter(&mut self, index: usize, before: usize) -> Option<(ParameterId, usize)> {
        match self.drivers.get(&index).map(Vec::as_slice) {
            None if !self.users.contains_key(&index) => {
                let user = self.define(index, None);
                self.users.insert(index, user);
            }
            None => {}
            Some(&[driver]) if driver < before => {}
            Some(_) => return None,
        }
        let user = self.users.get(&index)?.as_ref()?;
        Some((user.parameter.id.clone(), user.depth))
    }

    /// The user parameter of the model symbol at `index`, a real with no unit,
    /// defined by `driver`, its statement and that statement's place, or else
    /// by its value.
    fn define(
        &mut self,
        index: usize,
        driver: Option<(usize, &Relation)>,
    ) -> Option<UserDefinition> {
        let symbol = Symbol::Parameter(index);
        let value = self.stored(symbol)?;
        let name = NonBlankString::new(self.relations.parameters.get(index)?.name.clone())?;
        let id = ParameterId::try_from(format!("creo:relsym:parameter#{index}")).ok()?;
        let mut reads = Reads::default();
        let (definition, depth) = match driver {
            None => (literal(value)?, 1),
            Some((place, statement)) => {
                // The order of a dimension read here is not checked, so a
                // parameter statement reads none.
                if !self.agrees(statement)? || reads_dimension(&statement.value) {
                    return None;
                }
                let (node, powers, depth) = self.node(&statement.value, place, &mut reads)?;
                (powers == REAL).then_some((node, depth))?
            }
        };
        let parameter = DesignParameter {
            id,
            scope: self.scope.clone(),
            owner: None,
            position: None,
            name: Some(name),
            kind: Some(ValueKind::Quantity(Quantity::REAL)),
            unit: None,
            definition: ParameterDefinition::Expression(Expression::Neutral(Neutral(definition))),
            value: FiniteReal::new(value).map(ParameterValue::Number),
            display: None,
            tolerance: None,
            decimals: None,
            comment: None,
            native_options: BTreeMap::new(),
            source_settings: BTreeMap::new(),
            native_ref: None,
        };
        Some(UserDefinition {
            parameter,
            depth,
            reads: reads.parameters,
        })
    }

    /// The parameter of the dimension symbol at `index`: the section table
    /// row that `dim_id_tab` states for its identifier, or else the
    /// `dim_array` element of that identifier. The joined value must be the
    /// symbol's.
    fn dimension(&self, index: usize) -> Option<Dimension> {
        let symbol = self.relations.dimensions.get(index)?;
        let (id, stored) = (symbol.id?, symbol.value?);
        let definitions = &self.scan.features.definitions;
        let mut listings = definitions.iter().flat_map(|definition| {
            definition
                .section_3d
                .iter()
                .flat_map(|section| section.dimension_ids.iter().enumerate())
                .filter(move |(_, listed)| **listed == id)
                .map(move |(row, _)| (definition, row))
        });
        let dimension = match (listings.next(), listings.next()) {
            (Some((definition, row)), None) => self.section_dimension(definition, row),
            (None, _) => self.model_dimension(id),
            (Some(_), Some(_)) => None,
        }?;
        let expected = if dimension.powers == ANGLE {
            stored.to_radians()
        } else {
            stored * self.length_scale()
        };
        same_value(dimension.value, expected).then_some(dimension)
    }

    fn section_dimension(
        &self,
        definition: &crate::feature::definitions::FeatureDefinition,
        row: usize,
    ) -> Option<Dimension> {
        let table = definition.dimensions.as_ref()?;
        let listed = &definition.section_3d.as_ref()?.dimension_ids;
        // The list is read by row only where the row and the external
        // identifier give the same order.
        let ordered = table
            .rows
            .iter()
            .enumerate()
            .all(|(ordinal, row)| usize::try_from(row.external_id).ok() == Some(ordinal));
        if !ordered
            || listed.len() != table.rows.len()
            || usize::try_from(table.declared_count).ok() != Some(table.rows.len())
        {
            return None;
        }
        let powers = match table.rows.get(row)?.unit() {
            DimensionUnit::Millimeters => LENGTH,
            DimensionUnit::Radians => ANGLE,
            DimensionUnit::SchemaDefined => return None,
        };
        let number = definition.identity.id();
        let mut parameters = self.carriers.parameters().iter().filter(|parameter| {
            matches!(
                &parameter.source,
                ParameterSource::Dimension { definition, row: source, .. }
                    if *definition == number && *source == row
            )
        });
        match (parameters.next(), parameters.next()) {
            (Some(parameter), None) => Some(Dimension {
                id: parameter.id.clone(),
                powers,
                value: match parameter.reading.as_ref()? {
                    ParameterReading::Length(length) => length.get(),
                    ParameterReading::Angle(angle) => angle.get(),
                    ParameterReading::Real(_)
                    | ParameterReading::Text(_)
                    | ParameterReading::Quantity(_) => return None,
                },
                added: None,
            }),
            _ => None,
        }
    }

    fn model_dimension(&self, id: u32) -> Option<Dimension> {
        let mut elements = self
            .relations
            .model_dimensions
            .iter()
            .filter(|(slot, _)| *slot == id);
        let (Some((_, element)), None) = (elements.next(), elements.next()) else {
            return None;
        };
        let owner = format!("creo:model:feature#{}", element.feature_id?);
        let feature = self
            .carriers
            .features()
            .iter()
            .find(|record| record.id.as_str() == owner)?;
        let feature = self.owners.stated(&feature.id);
        // A section of this feature without its identifier list can hold the
        // dimension under another parameter.
        let unlisted_section = self.carriers.parameters().iter().any(|parameter| {
            let ParameterSource::Dimension { definition, .. } = &parameter.source else {
                return false;
            };
            self.owners.stated(&parameter.owner) == feature
                && !self.scan.features.definitions.iter().any(|candidate| {
                    candidate.identity.id() == *definition
                        && candidate
                            .section_3d
                            .as_ref()
                            .is_some_and(|section| !section.dimension_ids.is_empty())
                })
        });
        if unlisted_section {
            return None;
        }
        let name = format!("d{id}");
        if self.carriers.parameters().iter().any(|parameter| {
            // Sections that share an identifier have names other than `d<id>`.
            let same_dimension = matches!(
                &parameter.source,
                ParameterSource::Dimension { dimension, .. } if dimension.external_id == id
            );
            self.owners.stated(&parameter.owner) == feature
                && (same_dimension || parameter.name == name)
        }) {
            return None;
        }
        let stored = element.value?;
        let (powers, quantity, canonical) = if element.dim_type == ANGULAR_DIMENSION_TYPE {
            (ANGLE, Quantity::ANGLE, stored.to_radians())
        } else if LENGTH_DIMENSION_TYPES.contains(&element.dim_type) {
            (LENGTH, Quantity::LENGTH, stored * self.length_scale())
        } else {
            return None;
        };
        let parameter_id = ParameterId::try_from(format!("creo:relsym:dimension#{id}")).ok()?;
        Some(Dimension {
            id: parameter_id.clone(),
            powers,
            value: canonical,
            added: Some(DesignParameter {
                id: parameter_id,
                scope: self.scope.clone(),
                owner: Some(ParameterOwner::Feature(feature.clone())),
                position: None,
                name: NonBlankString::new(name),
                kind: Some(ValueKind::Quantity(quantity)),
                unit: None,
                // The relation that drives it replaces this literal.
                definition: ParameterDefinition::Expression(Expression::Neutral(Neutral(
                    signed_literal(stored, self.model_unit(powers))?,
                ))),
                value: FiniteReal::new(canonical).map(ParameterValue::Number),
                display: None,
                tolerance: None,
                decimals: None,
                comment: None,
                native_options: BTreeMap::new(),
                source_settings: BTreeMap::new(),
                native_ref: None,
            }),
        })
    }
}

/// Whether two stored values agree.
fn same_value(first: f64, second: f64) -> bool {
    (first - second).abs() <= VALUE_AGREEMENT * first.abs().max(second.abs())
}

fn reads_dimension(term: &Term) -> bool {
    match term {
        Term::Symbol(symbol) => matches!(symbol, Symbol::Dimension(_)),
        Term::Number(_) | Term::SheetThickness => false,
        Term::Negate(operand) => reads_dimension(operand),
        Term::Multiply(left, right) | Term::Divide(left, right) => {
            reads_dimension(left) || reads_dimension(right)
        }
    }
}

fn unit(symbol: UnitSymbol) -> Unit {
    Unit(vec![UnitFactor {
        symbol,
        power: FIRST_POWER,
    }])
}

fn reference(id: ParameterId) -> Node<ParameterRef> {
    Node::Reference(ParameterRef {
        target: RefTarget::Parameter(id),
        through: None,
    })
}

fn negate(operand: Node<ParameterRef>) -> Node<ParameterRef> {
    Node::Unary {
        op: UnaryOp::Negate,
        operand: Box::new(operand),
    }
}

/// A dimensionless literal.
fn literal(value: f64) -> Option<Node<ParameterRef>> {
    signed_literal(value, (1.0, Unit(Vec::new())))
}

/// `value` of the unit that is `factor` of `unit`, as a literal.
fn signed_literal(value: f64, (factor, unit): (f64, Unit)) -> Option<Node<ParameterRef>> {
    let number = Node::Number {
        value: NonNegativeReal::new(value.abs() * factor)?,
        unit,
    };
    Some(if value < 0.0 { negate(number) } else { number })
}

/// `left` times or over `right`, as one left-to-right run.
fn product(
    mut left: Node<ParameterRef>,
    op: MulOp,
    right: Node<ParameterRef>,
) -> Node<ParameterRef> {
    if let Node::Product { rest, .. } = &mut left {
        rest.push((op, right));
        return left;
    }
    Node::Product {
        first: Box::new(left),
        rest: vec![(op, right)],
    }
}

#[cfg(test)]
mod tests;
