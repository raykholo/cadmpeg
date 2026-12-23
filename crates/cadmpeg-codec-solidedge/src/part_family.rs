// SPDX-License-Identifier: Apache-2.0
//! The family of a part or sheet-metal document (`docs/formats/solidedge.md`
//! §4.4): the members, the values and suppressed features each one states,
//! and the member that the stored document shows.

use std::collections::{BTreeMap, BTreeSet};
use std::num::NonZeroI8;

use cadmpeg_core::decode::{DecodeContext, View};
use cadmpeg_core::text::NonBlankString;
use cadmpeg_core::CodecError;
use cadmpeg_ir::design::configuration::{
    DesignConfiguration, FeatureStateOverride, Overrides, ParameterOverride,
};
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::expr::{Expression, Neutral, Node};
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::ids::{ConfigurationId, ParameterId};
use cadmpeg_ir::design::ops::shared::{Limit, Span};
use cadmpeg_ir::design::parameter::{
    DesignParameter, ParameterDefinition, ParameterOwner, ParameterValue,
};
use cadmpeg_ir::design::units::{Quantity, Unit, UnitFactor, UnitSymbol, ValueKind};
use cadmpeg_ir::document::CadIr;
use cadmpeg_ir::ids::ProductDefinitionId;
use cadmpeg_ir::report::loss::LossNote;
use cadmpeg_ir::scalar::{FiniteReal, Length, NonNegativeReal};
use cadmpeg_ir::topology::Unstated;

use crate::container::DocStreams;
use crate::extents::{
    depth_object, dimension_value, named, real_at, DIMENSION_CLASS, DOUBLE_CLASS, MM_PER_M,
};
use crate::features::{container_id, feature_id, Listed};
use crate::layout::{
    double_value, part_family_head as head, part_family_reference as reference,
    part_family_state as state_block, part_family_tail as tail, part_family_variable as variable,
    part_members_entry as entry, part_members_header as header,
};
use crate::loss::SolidEdgeLossCode;
use crate::psm::{Cluster, TypeTable};

/// The stream that lists the members.
const STREAM: &str = "FamilyMembers";
/// The class of a member object.
const MEMBER_CLASS: &str = "CLSID_JMFamilyOfPartsMember";
/// The class of the object that names the variables.
const NAMES_CLASS: &str = "Name Manager object";
/// The GUID before the time block of a member object, in stored byte order.
const OPENING_GUID: [u8; 16] = [
    0xC0, 0x63, 0x7E, 0x2E, 0xC2, 0xB3, 0xCE, 0x11, 0xBC, 0x4D, 0x08, 0x00, 0x36, 0x4E, 0x0C, 0x02,
];
/// The GUID after the variable list of a member object, in stored byte order.
const CLOSING_GUID: [u8; 16] = [
    0xFD, 0x51, 0xAC, 0xC5, 0x3F, 0x63, 0xA9, 0x45, 0x8E, 0x78, 0x86, 0x77, 0xF8, 0x28, 0xA0, 0xFB,
];
/// The components of a suppressed-feature path.
const PATH_COMPONENTS: usize = 3;
/// The most UTF-16 code units of a variable name.
const NAME_UNITS_MAX: usize = 256;

/// A little-endian reader that advances over the bytes it returns.
struct Reader<'a> {
    bytes: &'a [u8],
    at: usize,
}

impl<'a> Reader<'a> {
    fn take(&mut self, count: usize) -> Option<&'a [u8]> {
        let end = self.at.checked_add(count)?;
        let taken = self.bytes.get(self.at..end)?;
        self.at = end;
        Some(taken)
    }

    fn word(&mut self) -> Option<u32> {
        View::u32_le_at(self.take(4)?, 0)
    }

    fn count(&mut self) -> Option<usize> {
        usize::try_from(self.word()?).ok()
    }

    fn expect(&mut self, value: u32) -> Option<()> {
        (self.word()? == value).then_some(())
    }
}

/// UTF-16LE text that fills `bytes`.
fn text(bytes: &[u8]) -> Option<String> {
    if bytes.len() % 2 != 0 {
        return None;
    }
    let units = (0..bytes.len() / 2)
        .map(|unit| View::u16_le_at(bytes, unit * 2))
        .collect::<Option<Vec<u16>>>()?;
    let name = String::from_utf16(&units).ok()?;
    (!name.chars().any(char::is_control)).then_some(name)
}

/// One entry of the member list.
#[derive(Debug, PartialEq)]
struct Member {
    object: u32,
    name: NonBlankString,
}

/// The members that the `FamilyMembers` stream lists. The list fills the
/// stream.
fn members(bytes: &[u8]) -> Option<Vec<Member>> {
    let mut reader = Reader { bytes, at: 0 };
    let start = reader.take(header::LEN)?;
    (View::u32_le_at(start, header::VERSION)? == header::VERSION_VALUE).then_some(())?;
    let count = View::u32_le_at(start, header::COUNT)?;
    let mut members = Vec::new();
    for _ in 0..count {
        let fixed = reader.take(entry::LEN)?;
        (View::u32_le_at(fixed, entry::MARKER)? == entry::MARKER_VALUE
            && View::u32_le_at(fixed, entry::OBJECT_BYTES)? == entry::OBJECT_BYTES_VALUE)
            .then_some(())?;
        let length = usize::try_from(View::u32_le_at(fixed, entry::NAME_BYTES)?).ok()?;
        members.push(Member {
            object: View::u32_le_at(fixed, entry::OBJECT)?,
            name: NonBlankString::new(text(reader.take(length)?)?)?,
        });
        reader.word()?;
    }
    (reader.at == bytes.len()).then_some(members)
}

/// What a member object states.
#[derive(Debug, Default, PartialEq)]
struct State {
    /// The feature objects that the member suppresses.
    suppressed: BTreeSet<u32>,
    /// The stored value of each listed variable object.
    values: BTreeMap<u32, f64>,
}

/// The state in the bytes of a member object.
fn state(bytes: &[u8]) -> Option<State> {
    let mut state = State::default();
    let mut reader = Reader { bytes, at: 0 };
    let start = reader.take(head::LEN)?;
    (View::u32_le_at(start, head::FORM)? == head::FORM_VALUE).then_some(())?;
    for _ in 0..View::u32_le_at(start, head::SUPPRESSED)? {
        (reader.count()? == PATH_COMPONENTS).then_some(())?;
        let mut last: &[u8] = &[];
        for _ in 0..PATH_COMPONENTS {
            let length = reader.count()?;
            last = reader.take(length)?;
        }
        (last.len() == reference::LEN).then_some(())?;
        state
            .suppressed
            .insert(View::u32_le_at(last, reference::FEATURE)?)
            .then_some(())?;
    }
    let block = reader.take(state_block::LEN)?;
    (block.get(state_block::GUID..state_block::GUID + OPENING_GUID.len())? == OPENING_GUID)
        .then_some(())?;
    for _ in 0..2 {
        let units = reader.count()?;
        reader.take(units.checked_mul(2)?)?;
    }
    let count = View::u32_le_at(reader.take(tail::LEN)?, tail::VARIABLES)?;
    for _ in 0..count {
        let record = reader.take(variable::LEN)?;
        let value =
            View::f64_le_at(record, variable::VALUE).filter(|value: &f64| value.is_finite())?;
        let object = View::u32_le_at(record, variable::OBJECT)?;
        state.values.insert(object, value).is_none().then_some(())?;
    }
    reader.expect(0)?;
    reader.expect(1)?;
    (reader.take(CLOSING_GUID.len())? == CLOSING_GUID).then_some(state)
}

/// The value that the document stores for the variable object `id`.
fn stored_value(cluster: &Cluster<'_>, types: &TypeTable, id: u32) -> Result<f64, String> {
    const WHAT: &str = "family variable";
    let (object, class) = named(cluster, types, id, WHAT)?;
    match class {
        DOUBLE_CLASS => real_at(&object, double_value::VALUE, WHAT),
        DIMENSION_CLASS => dimension_value(&object, WHAT),
        other => Err(format!("the {WHAT} object is of class {other}")),
    }
}

/// The name of the variable object `id`: the one text that follows the
/// identifier and a code-unit count in the name manager.
fn variable_name(cluster: &Cluster<'_>, types: &TypeTable, id: u32) -> Option<NonBlankString> {
    let mut found = None;
    for object in cluster
        .objects()
        .filter(|object| types.class_name(object.form, object.flags) == Some(NAMES_CLASS))
    {
        for at in 0..object.bytes.len() {
            if View::u32_le_at(object.bytes, at) != Some(id) {
                continue;
            }
            let mut reader = Reader {
                bytes: object.bytes,
                at: at + 4,
            };
            let Some(name) = reader
                .count()
                .filter(|units| (1..=NAME_UNITS_MAX).contains(units))
                .and_then(|units| reader.take(units * 2))
                .and_then(text)
                .and_then(NonBlankString::new)
            else {
                continue;
            };
            if found.as_ref().is_some_and(|known| *known != name) {
                return None;
            }
            found = Some(name);
        }
    }
    found
}

/// The literal depth of an extrusion that states one finite amount.
fn depth_mut(operation: &mut FeatureOperation) -> Option<&mut Dimension<Length>> {
    let FeatureOperation::Extrude(extrude) = operation else {
        return None;
    };
    let amount = match extrude.span.as_mut()? {
        Span::Symmetric { amount, .. } => amount.as_mut()?,
        Span::Between { end, .. } => match end.as_mut() {
            Limit::Amount(amount) => amount,
            _ => return None,
        },
    };
    matches!(amount, Dimension::Literal(_)).then_some(amount)
}

/// A length literal in metres, the unit in which the document stores it, and
/// its value in millimetres.
fn length_literal(metres: f64) -> Option<(Expression, ParameterValue)> {
    let node = Node::Number {
        value: NonNegativeReal::new(metres)?,
        unit: Unit(vec![UnitFactor {
            symbol: UnitSymbol::M,
            power: NonZeroI8::new(1)?,
        }]),
    };
    Some((
        Expression::Neutral(Neutral(node)),
        ParameterValue::Number(FiniteReal::new(metres * MM_PER_M)?),
    ))
}

/// Bind the depths that name the variable `id` to one length parameter.
/// `None` where no depth that is a stated literal names the variable.
fn bind_depth(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    listed: &[Listed],
    scope: &ProductDefinitionId,
    id: u32,
    ir: &mut CadIr,
) -> Option<ParameterId> {
    let stored = stored_value(cluster, types, id).ok()?;
    let name = variable_name(cluster, types, id)?;
    let (expression, value) = length_literal(stored)?;
    let features: Vec<_> = listed
        .iter()
        .filter(|entry| {
            cluster
                .object(entry.object)
                .is_some_and(|object| depth_object(cluster, types, &object) == Some(id))
        })
        .map(|entry| feature_id(entry.object))
        .collect();
    let parameter = ParameterId::compose(
        &cadmpeg_ir::identity_namespace!("solidedge", "model", "parameter"),
        id,
    );
    let mut owner = None;
    for feature in &mut ir.design.features {
        if !features.contains(&feature.id) {
            continue;
        }
        let Some(depth) = depth_mut(&mut feature.definition.operation) else {
            continue;
        };
        *depth = Dimension::Parameter(parameter.clone());
        if owner.is_none() {
            owner = Some(feature.id.clone());
        }
    }
    ir.design.parameters.push(DesignParameter {
        id: parameter.clone(),
        scope: scope.clone(),
        owner: Some(ParameterOwner::Feature(owner?)),
        position: None,
        name: Some(name),
        kind: Some(ValueKind::Quantity(Quantity::LENGTH)),
        unit: None,
        definition: ParameterDefinition::Expression(expression),
        value: Some(value),
        display: None,
        tolerance: None,
        decimals: None,
        comment: None,
        native_options: BTreeMap::new(),
        source_settings: BTreeMap::new(),
        native_ref: None,
    });
    Some(parameter)
}

/// The members with their states, and the index of the member that the
/// document shows: the first one whose values and suppressed features equal
/// those of the document.
fn read(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    base: &BTreeSet<u32>,
    features: &BTreeSet<u32>,
    list: Vec<Member>,
) -> Result<(Vec<(Member, State)>, usize), String> {
    let mut read = Vec::new();
    for member in list {
        let (object, class) = named(cluster, types, member.object, "family member")?;
        if class != MEMBER_CLASS {
            return Err(format!("the family member object is of class {class}"));
        }
        let state = state(object.bytes)
            .ok_or_else(|| format!("the family member object {:#x} does not read", object.id))?;
        if let Some(id) = state.suppressed.difference(features).next() {
            return Err(format!(
                "a family member suppresses object {id:#x}, which is not a listed feature"
            ));
        }
        read.push((member, state));
    }
    let mut active = None;
    for (index, (_, state)) in read.iter().enumerate() {
        let mut shown = state.suppressed == *base;
        for (&id, value) in &state.values {
            shown &= stored_value(cluster, types, id)?.to_bits() == value.to_bits();
        }
        if shown && active.is_none() {
            active = Some(index);
        }
    }
    let active = active.ok_or(
        "no family member has the values and the suppressed features that the document stores",
    )?;
    Ok((read, active))
}

/// State the family of the document as configurations of its scope. The
/// configuration that the document shows is the base and states no override;
/// each other one states its differences.
pub(crate) fn project<'a>(
    ctx: &DecodeContext<'a>,
    snapshot: &DocStreams<'_, 'a>,
    cluster: &Cluster<'_>,
    types: &TypeTable,
    listed: &[Listed],
    ir: &mut CadIr,
    losses: &mut Vec<LossNote>,
) -> Result<(), CodecError> {
    let Some(stream) = snapshot.stream(STREAM) else {
        return Ok(());
    };
    let mut unread = |reason: &str| {
        losses.push(SolidEdgeLossCode::FamilyMemberUnread.note(format!(
            "{reason}; the family members are not transferred and the document keeps its stored \
             state"
        )));
    };
    let list = match snapshot.open(ctx, stream) {
        Ok(stream) => members(stream.window()),
        Err(error @ CodecError::ResourceLimit(_)) => return Err(error),
        Err(_) => None,
    };
    let Some(list) = list else {
        unread("the family member list does not read");
        return Ok(());
    };
    if list.is_empty() {
        return Ok(());
    }
    let features: BTreeSet<u32> = listed
        .iter()
        .map(|entry| entry.object)
        .filter(|&object| {
            let id = feature_id(object);
            ir.design.features.iter().any(|feature| feature.id == id)
        })
        .collect();
    let base: BTreeSet<u32> = listed
        .iter()
        .filter(|entry| entry.suppressed == Some(true) && features.contains(&entry.object))
        .map(|entry| entry.object)
        .collect();
    let (members, active) = match read(cluster, types, &base, &features, list) {
        Ok(read) => read,
        Err(reason) => {
            unread(&reason);
            return Ok(());
        }
    };
    let timeline = container_id();
    let Some(scope) = ir
        .design
        .scopes
        .iter()
        .position(|scope| scope.roots.contains(&timeline))
    else {
        unread("the document states no design scope");
        return Ok(());
    };
    let definition = ir.design.scopes[scope].definition.clone();
    losses.push(SolidEdgeLossCode::FamilyActiveAssumed.note(format!(
        "the document shows the family member \"{}\": it is the first one whose values and \
         suppressed features equal those that the document stores; the stored selector is not \
         read",
        members[active].0.name.as_str()
    )));
    let mut bound: BTreeMap<u32, Option<ParameterId>> = BTreeMap::new();
    for (index, (member, state)) in members.into_iter().enumerate() {
        let id = ConfigurationId::compose(
            &cadmpeg_ir::identity_namespace!("solidedge", "model", "configuration"),
            member.object,
        );
        let mut overrides = Overrides::default();
        let mut unbound = 0_usize;
        if index == active {
            ir.design.scopes[scope].active_configuration = Some(id.clone());
        } else {
            for &object in state.suppressed.symmetric_difference(&base) {
                overrides.features.insert(
                    feature_id(object),
                    FeatureStateOverride {
                        suppressed: Some(state.suppressed.contains(&object)),
                        definition: None,
                    },
                );
            }
            for (&object, &value) in &state.values {
                if stored_value(cluster, types, object)
                    .is_ok_and(|stored| stored.to_bits() == value.to_bits())
                {
                    continue;
                }
                let literal = (value > 0.0).then(|| length_literal(value)).flatten();
                let parameter = bound
                    .entry(object)
                    .or_insert_with(|| bind_depth(cluster, types, listed, &definition, object, ir));
                if let (Some((expression, value)), Some(parameter)) = (literal, parameter) {
                    overrides.parameters.insert(
                        parameter.clone(),
                        ParameterOverride {
                            expression: Some(expression),
                            value: Some(value),
                        },
                    );
                } else {
                    unbound += 1;
                }
            }
        }
        if unbound > 0 {
            losses.push(SolidEdgeLossCode::FamilyVariableUnread.note(format!(
                "the family member \"{}\" has {unbound} value(s) of its own for variables whose \
                 use is not read; its configuration does not state them",
                member.name.as_str()
            )));
        }
        ir.design.configurations.push(DesignConfiguration {
            id,
            scope: definition.clone(),
            name: Some(member.name),
            position: u32::try_from(index).ok(),
            parent: None,
            comment: None,
            overrides,
            active_arrangements: BTreeSet::new(),
            materials: Vec::new(),
            unstated: (unbound > 0).then_some(Unstated::Members),
            native_ref: None,
        });
    }
    Ok(())
}

#[cfg(test)]
mod tests;
