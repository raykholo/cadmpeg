// SPDX-License-Identifier: Apache-2.0
//! Document variables (`docs/formats/solidedge.md` §3.4 and §3.5): the name
//! table of the cluster, the value objects that it names, and the relations
//! that set one value from others.
//!
//! Each named value is a design parameter. A dimension that a member step
//! names becomes a reference to its parameter. A variable whose formula does not
//! read, or does not give the stored value, keeps the stored value and adds a
//! loss.

mod bind;
mod formula;

use std::collections::{BTreeMap, BTreeSet};

use cadmpeg_core::decode::{u64_from_index, DecodeContext, View};
use cadmpeg_core::text::NonBlankString;
use cadmpeg_core::CodecError;
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::expr::{Expression, ExpressionDialect, ExpressionToken, Neutral};
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::ids::{FeatureId, ParameterId};
use cadmpeg_ir::design::names::CodecName;
use cadmpeg_ir::design::ops::dressup::ChamferSize;
use cadmpeg_ir::design::options::{NativeOption, NativeOptions};
use cadmpeg_ir::design::parameter::{
    DesignParameter, ParameterDefinition, ParameterOwner, ParameterValue,
};
use cadmpeg_ir::design::units::{Quantity, ValueKind};
use cadmpeg_ir::document::CadIr;
use cadmpeg_ir::ids::ProductDefinitionId;
use cadmpeg_ir::report::loss::LossNote;
use cadmpeg_ir::scalar::FiniteReal;

use crate::container::DocStreams;
use crate::extents::{DIMENSION_CLASS, DOUBLE_CLASS};
use crate::features::feature_id;
use crate::layout::{
    member_step, name_entry, name_table_header, relation_header, relation_operand, variable_value,
};
use crate::loss::SolidEdgeLossCode;
use crate::psm::{Cluster, Object, SpaceMap, TypeTable, SPACE_MAP_STREAM, TYPE_TABLE_STREAM};

/// The classes of the name table.
const TABLE_CLASSES: [&str; 2] = ["Name Manager object", "CLSID_JNameMgr"];
/// The class of a stored number in an assembly.
const ASSEMBLY_DOUBLE_CLASS: &str = "CLSID_JDoubleValue";
/// The class of a relation between values.
const RELATION_CLASS: &str = "Assoc subsystem Standard Relation implementation";

/// The member codes that name a value (§3.4).
mod member {
    pub(super) const DEPTH: u32 = 3;
    pub(super) const WALL_THICKNESS: u32 = 6;
    pub(super) const ANGLE: u32 = 12;
    pub(super) const COUNTERBORE_DEPTH: u32 = 14;
    pub(super) const RADIUS: u32 = 34;
    pub(super) const SETBACK_1: u32 = 39;
    pub(super) const SETBACK_2: u32 = 40;
    pub(super) const FLANGE_ANGLE: u32 = 79;
    pub(super) const PLANE_DISTANCE: u32 = 123;
    pub(super) const VERTEX_RADIUS: u32 = 149;
    pub(super) const FLANGE_OFFSET: u32 = 220;
    pub(super) const HOLE_DIAMETER: u32 = 246;
    pub(super) const COUNTERBORE_DIAMETER: u32 = 247;
    pub(super) const CURVE_FRACTION: u32 = 333;
    pub(super) const CORNER_GAP: u32 = 356;
    pub(super) const CUT_SIZE_X: u32 = 607;
    pub(super) const CUT_SIZE_Y: u32 = 608;
    pub(super) const FLANGE_HEIGHT: u32 = 690;
}

/// The kinds of a member step (§3.4).
const STEP_OBJECT: u32 = 1;
const STEP_MEMBER: u32 = 2;
const STEP_SHEET_METAL: u32 = 4;
const STEP_INDEX: u32 = 6;
const STEP_PHYSICAL_RESULT: u32 = 7;

/// The role word of an input operand of a relation (§3.5).
const INPUT_ROLE: u32 = 0x8000_0000;

/// The relative difference within which two stored values agree.
const EPS_AGREE: f64 = 1e-9;

/// Whether two values are the same number.
fn agrees(a: f64, b: f64) -> bool {
    (a - b).abs() <= EPS_AGREE * a.abs().max(b.abs())
}

/// One step of the path from the document to a named value.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
struct Step {
    kind: u32,
    code: u32,
}

/// One entry of the name table.
#[derive(Debug, Clone, PartialEq, Eq)]
struct Entry {
    object: u32,
    name: String,
    path: Vec<Step>,
}

impl Entry {
    /// The object of the feature that the path starts at.
    fn owner(&self) -> Option<u32> {
        self.path
            .first()
            .filter(|step| step.kind == STEP_OBJECT)
            .map(|step| step.code)
    }

    /// The last member code of the path.
    fn member(&self) -> Option<u32> {
        self.path
            .iter()
            .rev()
            .find(|step| step.kind == STEP_MEMBER)
            .map(|step| step.code)
    }

    /// Whether the member is one of the feature and not of an object that the
    /// feature names.
    fn is_direct(&self) -> bool {
        self.path
            .iter()
            .filter(|step| step.kind == STEP_MEMBER)
            .count()
            == 1
    }

    fn index(&self) -> Option<u32> {
        self.path
            .last()
            .filter(|step| step.kind == STEP_INDEX)
            .map(|step| step.code)
    }

    /// Whether the document computes the value from its geometry.
    fn is_result(&self) -> bool {
        match self.path.first() {
            Some(step) if step.kind == STEP_PHYSICAL_RESULT => true,
            Some(step) if step.kind == STEP_MEMBER => {
                matches!(step.code, member::CUT_SIZE_X | member::CUT_SIZE_Y)
            }
            _ => false,
        }
    }
}

/// A forward reader over the bytes of one object.
struct Fields<'a> {
    bytes: &'a [u8],
    at: usize,
}

impl<'a> Fields<'a> {
    fn take(&mut self, length: usize) -> Option<&'a [u8]> {
        let end = self.at.checked_add(length)?;
        let taken = self.bytes.get(self.at..end)?;
        self.at = end;
        Some(taken)
    }

    /// `count` records of `size` bytes, when the object holds them.
    fn records(&mut self, count: u32, size: usize) -> Option<std::slice::ChunksExact<'a, u8>> {
        let length = usize::try_from(count).ok()?.checked_mul(size)?;
        Some(self.take(length)?.chunks_exact(size))
    }

    fn word(&mut self) -> Option<u32> {
        View::u32_le_at(self.take(4)?, 0)
    }

    fn text(&mut self, ctx: &DecodeContext<'_>, units: u32) -> Option<String> {
        let units = usize::try_from(units).ok()?;
        let raw = self.take(units.checked_mul(2)?)?;
        ctx.utf16le_text(raw, units, false, "Solid Edge variable text")
            .ok()
    }
}

/// The entries of a name table whose entries hold member paths (`paths`) or
/// end at the name. `None` where the entries do not end at the object end.
fn entries(ctx: &DecodeContext<'_>, bytes: &[u8], paths: bool) -> Option<Vec<Entry>> {
    let count = View::u32_le_at(bytes, name_table_header::COUNT)?;
    let mut fields = Fields {
        bytes,
        at: name_table_header::LEN,
    };
    let mut found = Vec::new();
    for _ in 0..count {
        let head = fields.take(name_entry::LEN)?;
        let object = View::u32_le_at(head, name_entry::OBJECT)?;
        let units = View::u32_le_at(head, name_entry::UNITS)?;
        let name = fields.text(ctx, units)?;
        let mut path = Vec::new();
        if paths {
            let steps = fields.word()?;
            for step in fields.records(steps, member_step::LEN)? {
                path.push(Step {
                    kind: View::u32_le_at(step, member_step::KIND)?,
                    code: View::u32_le_at(step, member_step::CODE)?,
                });
            }
            fields.take(1)?;
        }
        found.push(Entry { object, name, path });
    }
    (fields.at == bytes.len()).then_some(found)
}

/// A relation: operand 0 takes the value that the text gives from the others.
struct Relation {
    output: u32,
    inputs: Vec<u32>,
    text: String,
}

/// The relations of the cluster.
struct Relations {
    by_output: BTreeMap<u32, Relation>,
    /// The inputs that are no value object of the document.
    external: BTreeSet<u32>,
    /// The count of relations that do not read or that set an object which
    /// another relation also sets.
    unread: usize,
}

fn relation(ctx: &DecodeContext<'_>, bytes: &[u8]) -> Option<Relation> {
    let count = View::u32_le_at(bytes, relation_header::OPERAND_COUNT)?;
    let mut fields = Fields {
        bytes,
        at: relation_header::LEN,
    };
    let mut objects = Vec::new();
    for (index, operand) in fields.records(count, relation_operand::LEN)?.enumerate() {
        let role = if index == 0 {
            relation_operand::ROLE_VALUE
        } else {
            INPUT_ROLE
        };
        if View::u32_le_at(operand, relation_operand::LEAD)? != relation_operand::LEAD_VALUE
            || View::u32_le_at(operand, relation_operand::ROLE)? != role
        {
            return None;
        }
        objects.push(View::u32_le_at(operand, relation_operand::OBJECT)?);
    }
    let units = fields.word()?.checked_sub(1)?;
    let text = fields.text(ctx, units)?;
    let ended = fields.take(2)? == [0, 0] && fields.at == bytes.len();
    let (&output, inputs) = objects.split_first()?;
    ended.then(|| Relation {
        output,
        inputs: inputs.to_vec(),
        text,
    })
}

/// The quantity of a unit type (§3.4), in metres, kilograms and radians.
fn unit_quantity(code: u16) -> Option<Quantity> {
    Some(match code {
        1 => Quantity::LENGTH,
        2 => Quantity::ANGLE,
        3 => Quantity::of(0, 1, 0, 0),
        13 => Quantity::AREA,
        16 => Quantity::of(-3, 1, 0, 0),
        43 => Quantity::of(2, 1, 0, 0),
        56 => Quantity::of(3, 0, 0, 0),
        58 => Quantity::REAL,
        _ => return None,
    })
}

/// The quantity of a dimension object, which states none of its own: the
/// member code of the variable selects it.
fn member_quantity(ir: &CadIr, entry: &Entry) -> Option<Quantity> {
    Some(match entry.member()? {
        member::DEPTH
        | member::WALL_THICKNESS
        | member::COUNTERBORE_DEPTH
        | member::RADIUS
        | member::SETBACK_1
        | member::PLANE_DISTANCE
        | member::VERTEX_RADIUS
        | member::FLANGE_OFFSET
        | member::HOLE_DIAMETER
        | member::COUNTERBORE_DIAMETER
        | member::CORNER_GAP
        | member::CUT_SIZE_X
        | member::CUT_SIZE_Y
        | member::FLANGE_HEIGHT => Quantity::LENGTH,
        member::ANGLE | member::FLANGE_ANGLE => Quantity::ANGLE,
        member::CURVE_FRACTION => Quantity::REAL,
        member::SETBACK_2 => {
            let id = feature_id(entry.owner()?);
            let feature = ir.design.features.iter().find(|f| f.id == id)?;
            let FeatureOperation::Chamfer(chamfer) = &feature.definition.operation else {
                return None;
            };
            match chamfer.sets.first()?.size {
                Some(ChamferSize::Distances { .. }) => Quantity::LENGTH,
                Some(ChamferSize::DistanceAngle { .. }) => Quantity::ANGLE,
                _ => return None,
            }
        }
        _ => return None,
    })
}

fn is_value_class(class: &str) -> bool {
    matches!(
        class,
        DOUBLE_CLASS | ASSEMBLY_DOUBLE_CLASS | DIMENSION_CLASS
    )
}

/// The stored value of a value object and its quantity.
fn stored(
    ir: &CadIr,
    types: &TypeTable,
    object: &Object<'_>,
    entry: &Entry,
) -> Option<(f64, Option<Quantity>)> {
    let (value, quantity) = match types.class_name(object.form, object.flags)? {
        DOUBLE_CLASS | ASSEMBLY_DOUBLE_CLASS => (
            View::f64_le_at(object.bytes, variable_value::VALUE)?,
            View::u16_le_at(object.bytes, variable_value::UNIT).and_then(unit_quantity),
        ),
        DIMENSION_CLASS => (
            crate::dimension::value(object.bytes)?,
            member_quantity(ir, entry),
        ),
        _ => return None,
    };
    value.is_finite().then_some((value, quantity))
}

/// An entry whose value object reads.
struct Variable {
    entry: Entry,
    name: NonBlankString,
    /// Whether the value object is a dimension, which states no quantity.
    dimension: bool,
    operand: formula::Operand,
}

fn parameter_id(object: u32) -> ParameterId {
    ParameterId::compose(
        &cadmpeg_ir::identity_namespace!("solidedge", "design", "parameter"),
        object,
    )
}

/// The definition of a stored value. A value with no known quantity is source
/// text, because its unit is not known.
fn constant(operand: &formula::Operand) -> Expression {
    operand
        .quantity
        .and_then(|quantity| formula::literal(operand.value, quantity))
        .map_or_else(
            || Expression::Source {
                dialect: ExpressionDialect::Native(cadmpeg_core::nonblank_literal!("solidedge")),
                tokens: vec![ExpressionToken::Text(operand.value.to_string())],
                unplaced: Vec::new(),
            },
            |node| Expression::Neutral(Neutral(node)),
        )
}

/// The place of a relation output in the walk of [`evaluation_order`].
struct Visit {
    index: usize,
    /// The least index that the output reaches among the open outputs.
    low: usize,
    open: bool,
}

/// The relation outputs, each after the outputs that its value depends on, and
/// the outputs whose value depends on itself. The strongly connected
/// components of the relations, by the algorithm of Tarjan.
fn evaluation_order(relations: &BTreeMap<u32, Relation>) -> (Vec<u32>, BTreeSet<u32>) {
    let mut order = Vec::new();
    let mut cyclic = BTreeSet::new();
    let mut visits: BTreeMap<u32, Visit> = BTreeMap::new();
    let mut open = Vec::new();
    for &root in relations.keys() {
        let mut calls = Vec::new();
        let mut enter = (!visits.contains_key(&root)).then_some(root);
        loop {
            if let Some(output) = enter.take() {
                let index = visits.len();
                visits.insert(
                    output,
                    Visit {
                        index,
                        low: index,
                        open: true,
                    },
                );
                open.push(output);
                let inputs = relations
                    .get(&output)
                    .map(|relation| relation.inputs.iter());
                calls.push((output, inputs.into_iter().flatten()));
            }
            let Some((output, inputs)) = calls.last_mut() else {
                break;
            };
            let output = *output;
            if let Some(&input) = inputs.next() {
                if input == output {
                    cyclic.insert(output);
                }
                match visits.get(&input) {
                    Some(visit) if visit.open => {
                        let index = visit.index;
                        lower(&mut visits, output, index);
                    }
                    Some(_) => {}
                    None => enter = relations.contains_key(&input).then_some(input),
                }
                continue;
            }
            calls.pop();
            let Some(&Visit { index, low, .. }) = visits.get(&output) else {
                break;
            };
            if let Some((caller, _)) = calls.last() {
                lower(&mut visits, *caller, low);
            }
            if low < index {
                continue;
            }
            let mut component = Vec::new();
            while let Some(member) = open.pop() {
                if let Some(visit) = visits.get_mut(&member) {
                    visit.open = false;
                }
                component.push(member);
                if member == output {
                    break;
                }
            }
            if component.len() > 1 {
                cyclic.extend(component.iter().copied());
            }
            order.append(&mut component);
        }
    }
    (order, cyclic)
}

fn lower(visits: &mut BTreeMap<u32, Visit>, output: u32, low: usize) {
    if let Some(visit) = visits.get_mut(&output) {
        visit.low = visit.low.min(low);
    }
}

/// The relations of the cluster.
fn relations(ctx: &DecodeContext<'_>, cluster: &Cluster<'_>, types: &TypeTable) -> Relations {
    let mut found = Relations {
        by_output: BTreeMap::new(),
        external: BTreeSet::new(),
        unread: 0,
    };
    for object in cluster.objects() {
        if types.class_name(object.form, object.flags) != Some(RELATION_CLASS) {
            continue;
        }
        match relation(ctx, object.bytes) {
            Some(read) if !found.by_output.contains_key(&read.output) => {
                found.external.extend(read.inputs.iter().filter(|&&input| {
                    !cluster
                        .object(input)
                        .and_then(|value| types.class_name(value.form, value.flags))
                        .is_some_and(is_value_class)
                }));
                found.by_output.insert(read.output, read);
            }
            _ => found.unread += 1,
        }
    }
    found
}

/// The variables of the name tables, with a loss for each table and each
/// entry that does not read.
fn variables(
    ctx: &DecodeContext<'_>,
    cluster: &Cluster<'_>,
    types: &TypeTable,
    ir: &CadIr,
    losses: &mut Vec<LossNote>,
) -> Vec<Variable> {
    let mut found = Vec::new();
    let mut objects = BTreeSet::new();
    let mut names = BTreeSet::new();
    let mut unread = 0_usize;
    for object in cluster.objects() {
        if !types
            .class_name(object.form, object.flags)
            .is_some_and(|class| TABLE_CLASSES.contains(&class))
        {
            continue;
        }
        let Some(table) =
            entries(ctx, object.bytes, true).or_else(|| entries(ctx, object.bytes, false))
        else {
            losses.push(SolidEdgeLossCode::DesignVariableTableUnread.note(format!(
                "the name table object {:#x} does not read; its variables are not stated",
                object.id
            )));
            continue;
        };
        for entry in table {
            let value = cluster
                .object(entry.object)
                .and_then(|object| stored(ir, types, &object, &entry));
            match (value, NonBlankString::new(entry.name.clone())) {
                (Some((value, quantity)), Some(name))
                    if !objects.contains(&entry.object) && names.insert(entry.name.clone()) =>
                {
                    objects.insert(entry.object);
                    found.push(Variable {
                        name,
                        dimension: cluster.object(entry.object).is_some_and(|object| {
                            types.class_name(object.form, object.flags) == Some(DIMENSION_CLASS)
                        }),
                        operand: formula::Operand {
                            id: parameter_id(entry.object),
                            value,
                            quantity,
                        },
                        entry,
                    });
                }
                _ => unread += 1,
            }
        }
    }
    if unread > 0 {
        losses.push(SolidEdgeLossCode::DesignVariableUnread.note(format!(
            "{unread} entry(s) of the name table name no value that reads; they are not stated"
        )));
    }
    found
}

/// State the variables of the document as design parameters and let them
/// drive the dimensions that their member paths name.
pub(crate) fn project<'a>(
    ctx: &DecodeContext<'a>,
    snapshot: &DocStreams<'_, 'a>,
    cluster: View<'a>,
    definition: &ProductDefinitionId,
    ir: &mut CadIr,
    losses: &mut Vec<LossNote>,
) -> Result<(), CodecError> {
    let mut opened = Vec::new();
    for name in [SPACE_MAP_STREAM, TYPE_TABLE_STREAM] {
        let Some(entry) = snapshot.stream(name) else {
            return Ok(());
        };
        match snapshot.open(ctx, entry) {
            Ok(stream) => opened.push(stream.window()),
            Err(error @ CodecError::ResourceLimit(_)) => return Err(error),
            Err(_) => return Ok(()),
        }
    }
    let [map, types] = opened.as_slice() else {
        return Ok(());
    };
    let (Some(map), Some(types)) = (SpaceMap::parse(map), TypeTable::parse(types)) else {
        return Ok(());
    };
    let Some(cluster) = Cluster::parse(cluster.window(), &map) else {
        return Ok(());
    };
    let mut variables = variables(ctx, &cluster, &types, ir, losses);
    ctx.charge_entities(
        u64_from_index(variables.len()),
        "project Solid Edge document variables",
    )?;
    let relations = relations(ctx, &cluster, &types);
    let formulas = formulas(&mut variables, &relations, losses);
    if variables.is_empty() {
        return Ok(());
    }
    state(&variables, &relations, formulas, definition, ir, losses);
    Ok(())
}

/// The formula of each variable that a relation sets, where it gives the
/// stored value, with a loss for each other relation. A dimension with no
/// known quantity takes that of its formula.
fn formulas(
    variables: &mut [Variable],
    relations: &Relations,
    losses: &mut Vec<LossNote>,
) -> BTreeMap<u32, Expression> {
    let places: BTreeMap<u32, usize> = variables
        .iter()
        .enumerate()
        .map(|(place, variable)| (variable.entry.object, place))
        .collect();
    let (order, cyclic) = evaluation_order(&relations.by_output);
    let mut found = BTreeMap::new();
    let mut unnamed = 0_usize;
    let mut assumed = 0_usize;
    for output in order {
        let Some(relation) = relations.by_output.get(&output) else {
            continue;
        };
        let Some(result) = places.get(&output).and_then(|&at| variables.get(at)) else {
            unnamed += 1;
            continue;
        };
        let inputs: Vec<formula::Input<'_>> = relation
            .inputs
            .iter()
            .map(|input| {
                if let Some(variable) = places.get(input).and_then(|&at| variables.get(at)) {
                    formula::Input::Variable(&variable.operand)
                } else if relations.external.contains(input) {
                    formula::Input::External
                } else {
                    formula::Input::Unnamed
                }
            })
            .collect();
        let read = if cyclic.contains(&output) {
            Err(formula::Refusal {
                code: SolidEdgeLossCode::DesignVariableFormulaCyclic,
                reason: "its value depends on itself".to_owned(),
            })
        } else {
            formula::read(&relation.text, &inputs, &result.operand, result.dimension)
        };
        match read {
            Ok(read) => {
                assumed += usize::from(read.assumed);
                if let Some(result) = places.get(&output).and_then(|&at| variables.get_mut(at)) {
                    result.operand.quantity = Some(read.quantity);
                }
                found.insert(output, Expression::Neutral(Neutral(read.node)));
            }
            Err(refusal) => losses.push(refusal.code.note(format!(
                "the formula of variable object {output:#x} is not stated: {}; the variable \
                 keeps its stored value",
                refusal.reason
            ))),
        }
    }
    if relations.unread + unnamed > 0 {
        losses.push(SolidEdgeLossCode::DesignVariableFormulaUnread.note(format!(
            "{} relation object(s) do not read and {unnamed} set a value that no variable \
             names; the values stay without a formula",
            relations.unread
        )));
    }
    if assumed > 0 {
        losses.push(
            SolidEdgeLossCode::DesignVariableFormulaAssumed.note(format!(
                "{assumed} formula(s) hold more than one input divided by a number; the \
             reading of their operands, operators and functions is assumed and gives the stored \
             value"
            )),
        );
    }
    found
}

/// State `variables`, each with its formula of `formulas`, and let them drive
/// the dimensions that they name.
fn state(
    variables: &[Variable],
    relations: &Relations,
    mut formulas: BTreeMap<u32, Expression>,
    definition: &ProductDefinitionId,
    ir: &mut CadIr,
    losses: &mut Vec<LossNote>,
) {
    let features: BTreeSet<FeatureId> = ir
        .design
        .features
        .iter()
        .map(|feature| feature.id.clone())
        .collect();
    let mut unknown_units = 0_usize;
    for (position, variable) in variables.iter().enumerate() {
        let Variable {
            entry,
            name,
            operand,
            ..
        } = variable;
        let value = operand.quantity.map_or(operand.value, |quantity| {
            operand.value * formula::canonical_factor(quantity)
        });
        unknown_units += usize::from(operand.quantity.is_none());
        let owner = entry
            .owner()
            .map(feature_id)
            .filter(|feature| features.contains(feature));
        let formula = formulas.remove(&entry.object);
        let native_options = if formula.is_some() {
            NativeOptions::new()
        } else {
            unstated_formula(relations, entry.object)
        };
        ir.design.parameters.push(DesignParameter {
            id: operand.id.clone(),
            scope: definition.clone(),
            owner: owner.map(ParameterOwner::Feature),
            position: u32::try_from(position).ok(),
            name: Some(name.clone()),
            kind: operand.quantity.map(ValueKind::Quantity),
            unit: None,
            definition: match formula {
                Some(formula) => ParameterDefinition::Expression(formula),
                None if entry.is_result() => ParameterDefinition::Driven,
                None => ParameterDefinition::Expression(constant(operand)),
            },
            value: FiniteReal::new(value).map(ParameterValue::Number),
            display: None,
            tolerance: None,
            decimals: None,
            comment: None,
            native_options,
            source_settings: NativeOptions::new(),
            native_ref: None,
        });
    }
    if unknown_units > 0 {
        losses.push(SolidEdgeLossCode::DesignVariableUnitUnread.note(format!(
            "{unknown_units} variable(s) have a unit type or a member that is not read; each \
             states its stored number without a quantity"
        )));
    }
    for variable in variables {
        drive(variable, ir);
    }
}

/// The formula text of the relation that sets `object`, as a native option.
fn unstated_formula(relations: &Relations, object: u32) -> NativeOptions {
    relations
        .by_output
        .get(&object)
        .and_then(|relation| NonBlankString::new(relation.text.clone()))
        .zip(CodecName::new(
            &cadmpeg_ir::codec_id!("solidedge"),
            "formula",
        ))
        .map(|(text, key)| (key, NativeOption::Text(Dimension::Literal(text))))
        .into_iter()
        .collect()
}

/// Let `variable` drive the dimension that its member path names.
fn drive(variable: &Variable, ir: &mut CadIr) {
    let Variable { entry, operand, .. } = variable;
    let Some(quantity) = operand.quantity else {
        return;
    };
    let driver = bind::Driver {
        id: &operand.id,
        value: operand.value * formula::canonical_factor(quantity),
    };
    if let [Step {
        kind: STEP_SHEET_METAL,
        code,
    }] = entry.path.as_slice()
    {
        driver.rule(ir, *code);
        return;
    }
    let (Some(owner), Some(code), true) = (entry.owner(), entry.member(), entry.is_direct()) else {
        return;
    };
    let id = feature_id(owner);
    if let Some(feature) = ir.design.features.iter_mut().find(|f| f.id == id) {
        driver.feature(&mut feature.definition.operation, code, entry.index());
    }
}

#[cfg(test)]
mod tests;
