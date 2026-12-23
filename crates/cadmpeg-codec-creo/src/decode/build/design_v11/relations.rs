// SPDX-License-Identifier: Apache-2.0
//! Model relations that drive a dimension, stated as expressions over the
//! parameters they name.
//!
//! A relation names a dimension `d<id>`. A section dimension table states that
//! identifier in its section's `dim_id_tab`; any other dimension is the
//! `dim_array` element of that identifier. Both joins are by identifier. The
//! stored values only refute a reading: a relation whose value does not give
//! its dimension's stored value is not stated.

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
use crate::decode::parameter::ParameterSource;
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

/// Model parameter statements one expression reads through.
// resource-cap: MAX_CHAIN = 2
const MAX_CHAIN: usize = 64;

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
    /// The parameter to add, for a dimension no section table holds.
    added: Option<DesignParameter>,
}

struct Projection<'a, 's, 'o> {
    scan: &'a ContainerScan<'s>,
    carriers: &'a SourceUnitCarriers,
    relations: &'a ModelRelations,
    statements: &'a [Relation],
    owners: &'a Owners<'o>,
    scope: &'a ProductDefinitionId,
    length_unit: UnitSymbol,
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
        added: BTreeMap::new(),
    };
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
            .then(|| projection.state(statement, index, &targets))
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
        Some((value - stored).abs() <= VALUE_AGREEMENT * value.abs().max(stored.abs()))
    }

    /// The parameter a statement drives and its expression.
    fn state(
        &mut self,
        statement: &Relation,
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
        let target = self.dimension(self.identifier(statement.target)?)?;
        let mut read = Vec::new();
        let (mut node, powers) = self.node(&statement.value, index, 0, &mut read)?;
        if powers == REAL {
            // A plain number drives a dimension in the model's unit.
            let (factor, unit) = self.model_unit(target.powers)?;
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
        for parameter in read.into_iter().chain(target.added) {
            self.added.entry(parameter.id.clone()).or_insert(parameter);
        }
        Some((target.id, Expression::Neutral(Neutral(node))))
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

    /// The unit of one model unit of `powers`.
    fn model_unit(&self, powers: Powers) -> Option<(f64, Unit)> {
        if powers == ANGLE {
            return Some((1.0, unit(UnitSymbol::Deg)));
        }
        let scale = self
            .carriers
            .length_scale_mm()
            .map_or(1.0, PositiveReal::get);
        Some(if canonical_factor(self.length_unit) == Some(scale) {
            (1.0, unit(self.length_unit))
        } else {
            (scale, unit(UnitSymbol::Mm))
        })
    }

    /// The expression of `term`, which statement `before` reads, and the
    /// parameters it adds to `read`.
    fn node(
        &self,
        term: &Term,
        before: usize,
        chain: usize,
        read: &mut Vec<DesignParameter>,
    ) -> Option<(Node<ParameterRef>, Powers)> {
        Some(match term {
            Term::Symbol(Symbol::Parameter(index)) => {
                let id = self.user_parameter(*index, before, chain, read)?;
                (reference(id), REAL)
            }
            Term::Symbol(symbol @ Symbol::Dimension(_)) => {
                let dimension = self.dimension(self.identifier(*symbol)?)?;
                read.extend(dimension.added);
                (reference(dimension.id), dimension.powers)
            }
            Term::Number(number) => (literal(*number)?, REAL),
            Term::SheetThickness => return None,
            Term::Negate(operand) => {
                let (operand, powers) = self.node(operand, before, chain, read)?;
                (negate(operand), powers)
            }
            Term::Multiply(left, right) => {
                let (left, a) = self.node(left, before, chain, read)?;
                let (right, b) = self.node(right, before, chain, read)?;
                let powers = Powers {
                    length: a.length.checked_add(b.length)?,
                    angle: a.angle.checked_add(b.angle)?,
                };
                (product(left, MulOp::Multiply, right), powers)
            }
            Term::Divide(left, right) => {
                let (left, a) = self.node(left, before, chain, read)?;
                let (right, b) = self.node(right, before, chain, read)?;
                let powers = Powers {
                    length: a.length.checked_sub(b.length)?,
                    angle: a.angle.checked_sub(b.angle)?,
                };
                (product(left, MulOp::Divide, right), powers)
            }
        })
    }

    /// The user parameter of the model symbol at `index`, a real with no unit,
    /// defined by its own statement before `before` or else by its value.
    fn user_parameter(
        &self,
        index: usize,
        before: usize,
        chain: usize,
        read: &mut Vec<DesignParameter>,
    ) -> Option<ParameterId> {
        let symbol = Symbol::Parameter(index);
        let value = self.stored(symbol)?;
        let name = NonBlankString::new(self.relations.parameters.get(index)?.name.clone())?;
        let id = ParameterId::try_from(format!("creo:relsym:parameter#{index}")).ok()?;
        let mut drivers = self
            .statements
            .iter()
            .enumerate()
            .filter(|(_, statement)| statement.target == symbol);
        let definition = match (drivers.next(), drivers.next()) {
            (None, _) => literal(value)?,
            (Some((driver, statement)), None) if driver < before && chain < MAX_CHAIN => {
                // The order of a dimension read here is not checked, so a
                // parameter statement reads none.
                if !self.agrees(statement)? || reads_dimension(&statement.value) {
                    return None;
                }
                let (node, powers) =
                    self.node(&statement.value, driver, chain.checked_add(1)?, read)?;
                (powers == REAL).then_some(node)?
            }
            _ => return None,
        };
        read.push(DesignParameter {
            id: id.clone(),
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
        });
        Some(id)
    }

    /// The parameter of dimension `id`: the section table row that
    /// `dim_id_tab` states for it, or else its `dim_array` element.
    fn dimension(&self, id: u32) -> Option<Dimension> {
        let definitions = &self.scan.features.definitions;
        let mut listings = definitions.iter().flat_map(|definition| {
            definition
                .section_3d
                .iter()
                .flat_map(|section| section.dimension_ids.iter().enumerate())
                .filter(move |(_, listed)| **listed == id)
                .map(move |(row, _)| (definition, row))
        });
        match (listings.next(), listings.next()) {
            (Some((definition, row)), None) => self.section_dimension(definition, row),
            (None, _) => self.model_dimension(id),
            (Some(_), Some(_)) => None,
        }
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
            self.owners.stated(&parameter.owner) == feature && parameter.name == name
        }) {
            return None;
        }
        let stored = element.value?;
        let (powers, quantity, canonical) = if element.dim_type == ANGULAR_DIMENSION_TYPE {
            (ANGLE, Quantity::ANGLE, stored.to_radians())
        } else if LENGTH_DIMENSION_TYPES.contains(&element.dim_type) {
            let scale = self
                .carriers
                .length_scale_mm()
                .map_or(1.0, PositiveReal::get);
            (LENGTH, Quantity::LENGTH, stored * scale)
        } else {
            return None;
        };
        let parameter_id = ParameterId::try_from(format!("creo:relsym:dimension#{id}")).ok()?;
        Some(Dimension {
            id: parameter_id.clone(),
            powers,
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
                    signed_literal(stored, self.model_unit(powers)?)?,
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
fn product(left: Node<ParameterRef>, op: MulOp, right: Node<ParameterRef>) -> Node<ParameterRef> {
    match left {
        Node::Product { first, mut rest } => {
            rest.push((op, right));
            Node::Product { first, rest }
        }
        first => Node::Product {
            first: Box::new(first),
            rest: vec![(op, right)],
        },
    }
}

#[cfg(test)]
mod tests;
