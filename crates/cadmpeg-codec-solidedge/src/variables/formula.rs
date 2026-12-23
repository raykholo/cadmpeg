// SPDX-License-Identifier: Apache-2.0
//! The formula text of a relation object (`docs/formats/solidedge.md` §3.5):
//! `0E`, an optional `=`, and an arithmetic expression over numbers and the
//! input operands `$1`, `$2`, ….
//!
//! A formula counts an angle in degrees, and `sin`, `cos` and `tan` take
//! their argument in radians. The neutral expression holds the conversion.
//! A number that takes the unit of a length is in millimetres or in inches;
//! the text does not say which. [`read`] takes the unit from its caller.

use std::f64::consts::PI;
use std::num::NonZeroI8;

use cadmpeg_ir::design::dimension::{ParameterRef, RefTarget};
use cadmpeg_ir::design::expr::{AddOp, ExpressionToken, Function, MulOp, Node, UnaryOp};
use cadmpeg_ir::design::ids::ParameterId;
use cadmpeg_ir::design::units::{Quantity, Unit, UnitFactor, UnitSymbol};
use cadmpeg_ir::math::portable::Portable;
use cadmpeg_ir::scalar::NonNegativeReal;

/// The text that names operand 0 as the result.
const RESULT: &str = "0E";
/// The deepest nesting of parentheses and signs that the reader follows.
// resource-cap: MAX_NESTING = 1
const MAX_NESTING: usize = 64;
/// The units that a number in the place of a length can have.
pub(super) const LENGTH_UNITS: [UnitSymbol; 2] = [UnitSymbol::Mm, UnitSymbol::In];
/// Millimetres in an inch.
const MM_PER_INCH: f64 = 25.4;
/// Radians in a degree.
const RAD_PER_DEG: f64 = PI / 180.0;

/// A variable that a formula names.
#[derive(Clone)]
pub(super) struct Operand {
    pub(super) id: ParameterId,
    /// The value in stored units.
    pub(super) value: f64,
    /// `None` where the quantity is not known.
    pub(super) quantity: Option<Quantity>,
}

/// An expression with its value in canonical units.
pub(super) struct Evaluated {
    pub(super) node: Node<ParameterRef>,
    pub(super) value: f64,
    pub(super) quantity: Quantity,
    /// A number of the text, whose unit follows from its use.
    bare: bool,
}

/// The factor from the stored unit of `quantity` to its canonical unit.
pub(super) fn canonical_factor(quantity: Quantity) -> f64 {
    quantity.factor(crate::extents::MM_PER_M, 1.0, 1.0, 1.0)
}

/// The unit of `quantity` over kilograms, `length` and `angle`.
fn unit(quantity: Quantity, length: UnitSymbol, angle: UnitSymbol) -> Unit {
    let factors = [
        (UnitSymbol::Kg, quantity.mass),
        (length, quantity.length),
        (angle, quantity.angle),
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

/// `value` as a literal in `unit`, with a negation for a negative value.
/// `None` where the value is out of range.
fn signed(value: f64, unit: Unit) -> Option<Node<ParameterRef>> {
    let number = Node::Number {
        value: NonNegativeReal::new(value.abs())?,
        unit,
    };
    Some(if value < 0.0 {
        Node::Unary {
            op: UnaryOp::Negate,
            operand: Box::new(number),
        }
    } else {
        number
    })
}

/// The literal of a value in stored units, in the canonical unit of
/// `quantity`. `None` where the value is out of range.
pub(super) fn literal(value: f64, quantity: Quantity) -> Option<Node<ParameterRef>> {
    signed(
        value * canonical_factor(quantity),
        unit(quantity, UnitSymbol::Mm, UnitSymbol::Rad),
    )
}

/// One of the unit `symbol` of `quantity`.
fn one(quantity: Quantity, symbol: UnitSymbol) -> Result<Node<ParameterRef>, String> {
    signed(1.0, unit(quantity, symbol, symbol)).ok_or_else(|| "one is out of range".to_owned())
}

pub(super) fn reference(id: &ParameterId) -> ParameterRef {
    ParameterRef {
        target: RefTarget::Parameter(id.clone()),
        through: None,
    }
}

impl Evaluated {
    /// The expression as a `quantity`: a bare number takes the unit of the
    /// formula, with lengths in `length`.
    pub(super) fn into_quantity(
        self,
        quantity: Quantity,
        length: UnitSymbol,
    ) -> Result<Self, String> {
        if self.quantity == quantity {
            return Ok(self);
        }
        if !self.bare {
            return Err("its terms are of different quantities".to_owned());
        }
        let millimetres = if length == UnitSymbol::In {
            MM_PER_INCH
        } else {
            1.0
        };
        Ok(Self {
            node: signed(self.value, unit(quantity, length, UnitSymbol::Deg))
                .ok_or("a number is out of range")?,
            value: self.value * quantity.factor(millimetres, 1.0, RAD_PER_DEG, 1.0),
            quantity,
            ..self
        })
    }

    fn sum(self, op: AddOp, right: Self, length: UnitSymbol) -> Result<Self, String> {
        let (left, right) = if self.bare {
            (self.into_quantity(right.quantity, length)?, right)
        } else {
            let quantity = self.quantity;
            (self, right.into_quantity(quantity, length)?)
        };
        Ok(Self {
            value: match op {
                AddOp::Add => left.value + right.value,
                AddOp::Subtract => left.value - right.value,
            },
            quantity: left.quantity,
            bare: false,
            node: Node::add(left.node, op, right.node),
        })
    }

    fn product(self, op: MulOp, right: Self) -> Result<Self, String> {
        let combine = |a: i8, b: i8| match op {
            MulOp::Multiply => a.checked_add(b),
            MulOp::Divide => a.checked_sub(b),
        };
        let (a, b) = (self.quantity, right.quantity);
        let quantity = (|| {
            Some(Quantity::of(
                combine(a.length, b.length)?,
                combine(a.mass, b.mass)?,
                combine(a.angle, b.angle)?,
                combine(a.time, b.time)?,
            ))
        })()
        .ok_or("the exponents of a product overflow")?;
        Ok(Self {
            value: match op {
                MulOp::Multiply => self.value * right.value,
                MulOp::Divide => self.value / right.value,
            },
            quantity,
            bare: false,
            node: Node::mul(self.node, op, right.node),
        })
    }
}

/// The length of the ASCII digits that start `text`.
fn digits(text: &str) -> usize {
    text.bytes().take_while(u8::is_ascii_digit).count()
}

struct Reader<'t, 'o> {
    rest: &'t str,
    /// The input operands; `None` for an object that no variable names.
    inputs: &'o [Option<Operand>],
    /// The unit of a number in the place of a length.
    length: UnitSymbol,
}

impl Reader<'_, '_> {
    fn take(&mut self, mark: char) -> bool {
        self.rest = self.rest.trim_start();
        match self.rest.strip_prefix(mark) {
            Some(rest) => {
                self.rest = rest;
                true
            }
            None => false,
        }
    }

    fn split(&mut self, at: usize) -> &str {
        let (taken, rest) = self.rest.split_at(at);
        self.rest = rest;
        taken
    }

    fn expression(&mut self, depth: usize) -> Result<Evaluated, String> {
        let mut left = self.term(depth)?;
        loop {
            let op = if self.take('+') {
                AddOp::Add
            } else if self.take('-') {
                AddOp::Subtract
            } else {
                return Ok(left);
            };
            left = left.sum(op, self.term(depth)?, self.length)?;
        }
    }

    fn term(&mut self, depth: usize) -> Result<Evaluated, String> {
        let mut left = self.factor(depth)?;
        loop {
            let op = if self.take('*') {
                MulOp::Multiply
            } else if self.take('/') {
                MulOp::Divide
            } else {
                return Ok(left);
            };
            left = left.product(op, self.factor(depth)?)?;
        }
    }

    fn factor(&mut self, depth: usize) -> Result<Evaluated, String> {
        let deeper = depth
            .checked_add(1)
            .filter(|depth| *depth <= MAX_NESTING)
            .ok_or("it nests too deeply")?;
        if self.take('-') {
            let inner = self.factor(deeper)?;
            return Ok(Evaluated {
                node: Node::Unary {
                    op: UnaryOp::Negate,
                    operand: Box::new(inner.node),
                },
                value: -inner.value,
                ..inner
            });
        }
        if self.take('(') {
            let inner = self.expression(deeper)?;
            if !self.take(')') {
                return Err("a parenthesis is not closed".to_owned());
            }
            return Ok(inner);
        }
        if self.take('$') {
            let length = digits(self.rest);
            let ordinal: usize = self
                .split(length)
                .parse()
                .map_err(|_| "an operand has no number")?;
            let operand = ordinal
                .checked_sub(1)
                .and_then(|index| self.inputs.get(index))
                .ok_or_else(|| format!("operand {ordinal} is not stored"))?
                .as_ref()
                .ok_or_else(|| format!("operand {ordinal} is no variable with a value"))?;
            let quantity = operand
                .quantity
                .ok_or_else(|| format!("the quantity of operand {ordinal} is unread"))?;
            return Ok(Evaluated {
                node: Node::Reference(reference(&operand.id)),
                value: operand.value * canonical_factor(quantity),
                quantity,
                bare: false,
            });
        }
        if self.rest.starts_with(|c: char| c.is_ascii_alphabetic()) {
            return self.call(deeper);
        }
        self.number()
    }

    /// `sin`, `cos` or `tan` of a number or of an angle. The argument is in
    /// radians, and an angle counts in degrees: `sin` of a 30 degree variable
    /// is the sine of 30 radians.
    fn call(&mut self, depth: usize) -> Result<Evaluated, String> {
        let length = self
            .rest
            .bytes()
            .take_while(u8::is_ascii_alphabetic)
            .count();
        let name = self.split(length).to_ascii_lowercase();
        let function = [Function::Sin, Function::Cos, Function::Tan]
            .into_iter()
            .find(|function| function.name() == name)
            .ok_or("it calls a function that is not read")?;
        if !self.take('(') {
            return Err("a function has no argument".to_owned());
        }
        let argument = self.expression(depth)?;
        if !self.take(')') {
            return Err("a parenthesis is not closed".to_owned());
        }
        let (number, node) = if argument.quantity == Quantity::REAL {
            (argument.value, argument.node)
        } else if argument.quantity == Quantity::ANGLE {
            let degree = one(Quantity::ANGLE, UnitSymbol::Deg)?;
            (
                argument.value / RAD_PER_DEG,
                Node::mul(argument.node, MulOp::Divide, degree),
            )
        } else {
            return Err("the argument of a function has a unit".to_owned());
        };
        let radian = one(Quantity::ANGLE, UnitSymbol::Rad)?;
        let value = match function {
            Function::Sin => number.portable_sin(),
            Function::Cos => number.portable_cos(),
            _ => number.portable_tan(),
        };
        Ok(Evaluated {
            node: Node::Call {
                function,
                args: vec![Node::mul(node, MulOp::Multiply, radian)],
            },
            value,
            quantity: Quantity::REAL,
            bare: false,
        })
    }

    fn number(&mut self) -> Result<Evaluated, String> {
        let whole = digits(self.rest);
        let mut length = whole;
        if let Some(fraction) = self.rest[whole..].strip_prefix('.') {
            length += 1 + digits(fraction);
        }
        let value: f64 = self
            .split(length)
            .parse()
            .map_err(|_| "it holds a term that is not read")?;
        Ok(Evaluated {
            node: signed(value, Unit(Vec::new())).ok_or("a number is out of range")?,
            value,
            quantity: Quantity::REAL,
            bare: true,
        })
    }
}

/// The expression that `text` gives to operand 0, with a number in the place
/// of a length in `length`.
pub(super) fn read(
    text: &str,
    inputs: &[Option<Operand>],
    length: UnitSymbol,
) -> Result<Evaluated, String> {
    let rest = text
        .strip_prefix(RESULT)
        .ok_or("it does not set operand 0")?;
    let mut reader = Reader {
        rest: rest.strip_prefix('=').unwrap_or(rest),
        inputs,
        length,
    };
    let read = reader.expression(0)?;
    if reader.rest.trim().is_empty() {
        Ok(read)
    } else {
        Err("it holds an operator or a function that is not read".to_owned())
    }
}

/// The tokens of `text`, with each operand that names a variable as a
/// reference.
pub(super) fn tokens(text: &str, inputs: &[Option<Operand>]) -> Vec<ExpressionToken<ParameterRef>> {
    let mut tokens = Vec::new();
    let mut plain = String::new();
    let mut rest = text;
    while let Some(at) = rest.find('$') {
        let (before, operand) = rest.split_at(at);
        let end = 1 + digits(&operand[1..]);
        let (name, after) = operand.split_at(end);
        plain.push_str(before);
        let named = name[1..]
            .parse::<usize>()
            .ok()
            .and_then(|ordinal| inputs.get(ordinal.checked_sub(1)?)?.as_ref());
        match named {
            Some(operand) => {
                if !plain.is_empty() {
                    tokens.push(ExpressionToken::Text(std::mem::take(&mut plain)));
                }
                tokens.push(ExpressionToken::Reference(reference(&operand.id)));
            }
            None => plain.push_str(name),
        }
        rest = after;
    }
    plain.push_str(rest);
    if !plain.is_empty() {
        tokens.push(ExpressionToken::Text(plain));
    }
    tokens
}
