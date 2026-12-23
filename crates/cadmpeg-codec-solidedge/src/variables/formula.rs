// SPDX-License-Identifier: Apache-2.0
//! The formula text of a relation object (`docs/formats/solidedge.md` §3.5):
//! `0E`, an optional `=`, and an expression over numbers and the input
//! operands `$1`, `$2`, ….
//!
//! Numbers in the text are in the stored units: metres, radians and kilograms.

use std::collections::BTreeMap;
use std::num::NonZeroI8;

use cadmpeg_ir::design::dimension::{ParameterRef, RefTarget};
use cadmpeg_ir::design::edit::{evaluate, Value};
use cadmpeg_ir::design::expr::{AddOp, Function, MulOp, Node, UnaryOp};
use cadmpeg_ir::design::ids::ParameterId;
use cadmpeg_ir::design::units::{Quantity, Unit, UnitFactor, UnitSymbol};
use cadmpeg_ir::scalar::{FiniteReal, NonNegativeReal};

use super::agrees;
use crate::loss::SolidEdgeLossCode;

/// The text that names operand 0 as the result.
const RESULT: &str = "0E";
/// The deepest nesting of parentheses, signs and calls that the reader follows.
// resource-cap: MAX_NESTING = 2
const MAX_NESTING: usize = 64;

/// A variable that a formula names.
#[derive(Clone)]
pub(super) struct Operand {
    pub(super) id: ParameterId,
    /// The value in stored units.
    pub(super) value: f64,
    /// `None` where the quantity is not known.
    pub(super) quantity: Option<Quantity>,
}

/// What an input operand of a relation names.
pub(super) enum Input<'a> {
    Variable(&'a Operand),
    /// A value object of the document that no variable names.
    Unnamed,
    /// No value object of the document.
    External,
}

/// Why a formula is not stated.
#[derive(Debug)]
pub(super) struct Refusal {
    pub(super) code: SolidEdgeLossCode,
    pub(super) reason: String,
}

fn unread(reason: impl Into<String>) -> Refusal {
    Refusal {
        code: SolidEdgeLossCode::DesignVariableFormulaUnread,
        reason: reason.into(),
    }
}

/// A formula that gives the stored value of its result.
pub(super) struct Formula {
    pub(super) node: Node<ParameterRef>,
    pub(super) quantity: Quantity,
    /// Whether the text holds more than one input, or a term other than the
    /// one input and a division by a number (§3.5).
    pub(super) assumed: bool,
}

/// The factor from the stored unit of `quantity` to its canonical unit.
pub(super) fn canonical_factor(quantity: Quantity) -> f64 {
    quantity.factor(crate::extents::MM_PER_M, 1.0, 1.0, 1.0)
}

/// The canonical unit of `quantity`.
fn canonical_unit(quantity: Quantity) -> Unit {
    let factors = [
        (UnitSymbol::Kg, quantity.mass),
        (UnitSymbol::Mm, quantity.length),
        (UnitSymbol::Rad, quantity.angle),
    ];
    Unit(
        factors
            .into_iter()
            .filter_map(|(symbol, power)| {
                NonZeroI8::new(power).map(|power| UnitFactor { symbol, power })
            })
            .collect(),
    )
}

/// The literal of a value in stored units, in the canonical unit of
/// `quantity`. `None` where the value is out of range.
pub(super) fn literal(value: f64, quantity: Quantity) -> Option<Node<ParameterRef>> {
    let number = Node::Number {
        value: NonNegativeReal::new((value * canonical_factor(quantity)).abs())?,
        unit: canonical_unit(quantity),
    };
    Some(if value < 0.0 { negated(number) } else { number })
}

fn negated(node: Node<ParameterRef>) -> Node<ParameterRef> {
    Node::Unary {
        op: UnaryOp::Negate,
        operand: Box::new(node),
    }
}

/// A part of a formula.
struct Term {
    node: Node<ParameterRef>,
    quantity: Quantity,
    /// The value of a term of numbers only, whose unit follows from its use.
    bare: Option<f64>,
}

impl Term {
    /// The term as a `quantity`: a bare number takes the stored unit.
    fn into_quantity(self, quantity: Quantity) -> Result<Self, Refusal> {
        if self.quantity == quantity {
            return Ok(self);
        }
        let value = self
            .bare
            .ok_or_else(|| unread("its terms are of different quantities"))?;
        Ok(Self {
            node: literal(value, quantity).ok_or_else(|| unread("a number is out of range"))?,
            quantity,
            bare: None,
        })
    }

    fn sum(self, op: AddOp, right: Self) -> Result<Self, Refusal> {
        let quantity = if self.bare.is_some() {
            right.quantity
        } else {
            self.quantity
        };
        let bare = self.bare.zip(right.bare).map(|(a, b)| match op {
            AddOp::Add => a + b,
            AddOp::Subtract => a - b,
        });
        let (left, right) = (
            self.into_quantity(quantity)?,
            right.into_quantity(quantity)?,
        );
        Ok(Self {
            node: Node::add(left.node, op, right.node),
            quantity,
            bare,
        })
    }

    fn product(self, op: MulOp, right: Self) -> Result<Self, Refusal> {
        let (a, b) = (self.quantity, right.quantity);
        let combine = |a: i8, b: i8| match op {
            MulOp::Multiply => a.checked_add(b),
            MulOp::Divide => a.checked_sub(b),
        };
        let quantity = combine(a.length, b.length)
            .zip(combine(a.mass, b.mass))
            .zip(combine(a.angle, b.angle))
            .zip(combine(a.time, b.time))
            .map(|(((length, mass), angle), time)| Quantity::of(length, mass, angle, time))
            .ok_or_else(|| unread("the exponents of a product overflow"))?;
        Ok(Self {
            bare: self.bare.zip(right.bare).map(|(a, b)| match op {
                MulOp::Multiply => a * b,
                MulOp::Divide => a / b,
            }),
            node: Node::mul(self.node, op, right.node),
            quantity,
        })
    }
}

/// The length of the ASCII digits that start `text`.
fn digits(text: &str) -> usize {
    text.bytes().take_while(u8::is_ascii_digit).count()
}

/// The length of the unsigned number that starts `text`, or 0.
fn number_length(text: &str) -> usize {
    let mut length = digits(text);
    let after = |length: usize| text.get(length..).unwrap_or_default();
    if let Some(fraction) = after(length).strip_prefix('.') {
        length += 1 + digits(fraction);
    }
    if let Some(exponent) = after(length).strip_prefix(['e', 'E']) {
        let unsigned = exponent.strip_prefix(['+', '-']).unwrap_or(exponent);
        let count = digits(unsigned);
        if count > 0 {
            length += 1 + (exponent.len() - unsigned.len()) + count;
        }
    }
    length
}

struct Reader<'t, 'o> {
    rest: &'t str,
    inputs: &'o [Input<'o>],
    /// The value of each input variable in the canonical unit.
    values: BTreeMap<&'o ParameterId, Value>,
    assumed: bool,
}

impl<'t> Reader<'t, '_> {
    fn take(&mut self, mark: char) -> bool {
        self.rest = self.rest.trim_start();
        let rest = self.rest.strip_prefix(mark);
        self.rest = rest.unwrap_or(self.rest);
        rest.is_some()
    }

    fn split(&mut self, at: usize) -> &'t str {
        let (taken, rest) = self.rest.split_at(at);
        self.rest = rest;
        taken
    }

    fn expression(&mut self, depth: usize) -> Result<Term, Refusal> {
        let mut left = self.term(depth)?;
        loop {
            let op = if self.take('+') {
                AddOp::Add
            } else if self.take('-') {
                AddOp::Subtract
            } else {
                return Ok(left);
            };
            self.assumed = true;
            left = left.sum(op, self.term(depth)?)?;
        }
    }

    fn term(&mut self, depth: usize) -> Result<Term, Refusal> {
        let mut left = self.factor(depth)?;
        loop {
            let op = if self.take('*') {
                MulOp::Multiply
            } else if self.take('/') {
                MulOp::Divide
            } else {
                return Ok(left);
            };
            let right = self.factor(depth)?;
            self.assumed |= op == MulOp::Multiply || right.bare.is_none();
            left = left.product(op, right)?;
        }
    }

    fn factor(&mut self, depth: usize) -> Result<Term, Refusal> {
        let deeper = depth
            .checked_add(1)
            .filter(|depth| *depth <= MAX_NESTING)
            .ok_or_else(|| unread("it nests too deeply"))?;
        if self.take('$') {
            return self.operand();
        }
        if number_length(self.rest) > 0 {
            return self.number();
        }
        self.assumed = true;
        if self.take('-') {
            let inner = self.factor(deeper)?;
            return Ok(Term {
                node: negated(inner.node),
                bare: inner.bare.map(|value| -value),
                ..inner
            });
        }
        if self.take('(') {
            let inner = self.expression(deeper)?;
            return self.close().map(|()| inner);
        }
        self.call(deeper)
    }

    fn close(&mut self) -> Result<(), Refusal> {
        if self.take(')') {
            Ok(())
        } else {
            Err(unread("a parenthesis is not closed"))
        }
    }

    fn operand(&mut self) -> Result<Term, Refusal> {
        let length = digits(self.rest);
        let ordinal: usize = self
            .split(length)
            .parse()
            .map_err(|_| unread("an operand has no number"))?;
        let input = ordinal
            .checked_sub(1)
            .and_then(|index| self.inputs.get(index))
            .ok_or_else(|| unread(format!("operand {ordinal} is not stored")))?;
        let operand = match input {
            Input::Variable(operand) => operand,
            Input::Unnamed => {
                return Err(unread(format!(
                    "operand {ordinal} is a value without a name"
                )))
            }
            Input::External => {
                return Err(Refusal {
                    code: SolidEdgeLossCode::DesignVariableFormulaExternal,
                    reason: format!("operand {ordinal} names no value of this document"),
                })
            }
        };
        Ok(Term {
            node: Node::Reference(ParameterRef {
                target: RefTarget::Parameter(operand.id.clone()),
                through: None,
            }),
            quantity: operand
                .quantity
                .ok_or_else(|| unread(format!("the quantity of operand {ordinal} is unread")))?,
            bare: None,
        })
    }

    fn number(&mut self) -> Result<Term, Refusal> {
        let length = number_length(self.rest);
        let value: f64 = self
            .split(length)
            .parse()
            .map_err(|_| unread("a number does not read"))?;
        Ok(Term {
            node: literal(value, Quantity::REAL)
                .ok_or_else(|| unread("a number is out of range"))?,
            quantity: Quantity::REAL,
            bare: Some(value),
        })
    }

    /// A call of a function that the expression tree has.
    fn call(&mut self, depth: usize) -> Result<Term, Refusal> {
        let length = self
            .rest
            .bytes()
            .take_while(u8::is_ascii_alphanumeric)
            .count();
        let name = self.split(length);
        if name.is_empty() || !self.take('(') {
            return Err(unread("it holds a term that is not read"));
        }
        let function = Function::ALL
            .iter()
            .copied()
            .find(|function| function.name().eq_ignore_ascii_case(name))
            .ok_or_else(|| Refusal {
                code: SolidEdgeLossCode::DesignVariableFormulaFunctionUnread,
                reason: "it calls a function that an expression cannot state".to_owned(),
            })?;
        let mut terms = vec![self.expression(depth)?];
        while self.take(',') {
            terms.push(self.expression(depth)?);
        }
        self.close()?;
        let argument = match function {
            Function::Sin | Function::Cos | Function::Tan => Quantity::ANGLE,
            _ => terms
                .iter()
                .find(|term| term.bare.is_none())
                .map_or(Quantity::REAL, |term| term.quantity),
        };
        let args = terms
            .into_iter()
            .map(|term| term.into_quantity(argument).map(|term| term.node))
            .collect::<Result<_, _>>()?;
        let node = Node::Call { function, args };
        let (_, quantity) = self.value(&node)?;
        Ok(Term {
            node,
            quantity,
            bare: None,
        })
    }

    /// The value of `node` in the canonical unit of its quantity.
    fn value(&self, node: &Node<ParameterRef>) -> Result<(f64, Quantity), Refusal> {
        let mut known = |reference: &ParameterRef| match &reference.target {
            RefTarget::Parameter(id) => self.values.get(id).cloned(),
            RefTarget::External { .. } => None,
        };
        match evaluate(node, &mut known) {
            Ok(Value::Number { value, quantity }) => Ok((value.get(), quantity)),
            Ok(_) => Err(unread("it does not give a number")),
            Err(error) => Err(Refusal {
                code: SolidEdgeLossCode::DesignVariableFormulaValueDiffers,
                reason: format!("it has no value: {error}"),
            }),
        }
    }
}

/// The formula that `text` gives to `result`, where its value is the stored
/// value of `result`. A result with no known quantity takes that of the
/// formula where `adopts`: a dimension is a length or an angle.
pub(super) fn read(
    text: &str,
    inputs: &[Input<'_>],
    result: &Operand,
    adopts: bool,
) -> Result<Formula, Refusal> {
    let rest = text
        .strip_prefix(RESULT)
        .ok_or_else(|| unread("it does not set operand 0"))?;
    let values = inputs.iter().filter_map(|input| {
        let Input::Variable(operand) = input else {
            return None;
        };
        let quantity = operand.quantity?;
        let value = FiniteReal::new(operand.value * canonical_factor(quantity))?;
        Some((&operand.id, Value::Number { value, quantity }))
    });
    let mut reader = Reader {
        rest: rest.strip_prefix('=').unwrap_or(rest),
        inputs,
        values: values.collect(),
        assumed: inputs.len() > 1,
    };
    let term = reader.expression(0)?;
    if !reader.rest.trim().is_empty() {
        return Err(unread("it holds an operator that is not read"));
    }
    let quantity = result
        .quantity
        .or_else(|| {
            Some(term.quantity)
                .filter(|quantity| adopts && [Quantity::LENGTH, Quantity::ANGLE].contains(quantity))
        })
        .ok_or_else(|| unread("the quantity of its result is unread"))?;
    let assumed = reader.assumed || term.bare.is_some();
    let node = term.into_quantity(quantity)?.node;
    let (value, _) = reader.value(&node)?;
    if !agrees(value, result.value * canonical_factor(quantity)) {
        return Err(Refusal {
            code: SolidEdgeLossCode::DesignVariableFormulaValueDiffers,
            reason: "it does not give the stored value".to_owned(),
        });
    }
    Ok(Formula {
        node,
        quantity,
        assumed,
    })
}
