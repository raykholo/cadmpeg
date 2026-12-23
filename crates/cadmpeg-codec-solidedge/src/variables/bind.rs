// SPDX-License-Identifier: Apache-2.0
//! The dimensions that a variable drives (`docs/formats/solidedge.md` §3.4):
//! a member step names the value of a feature or of the sheet-metal rule, and
//! the dimension that holds the same value becomes a reference to the
//! variable.

use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::ids::ParameterId;
use cadmpeg_ir::design::ops::dressup::{
    ChamferSize, FilletSection, FilletSet, FilletSize, HoleHead, HoleShape,
};
use cadmpeg_ir::design::ops::shared::{Limit, Span};
use cadmpeg_ir::design::ops::sheet_metal::{BendAllowance, SheetMetalKind};
use cadmpeg_ir::design::options::{NativeOption, Thickness};
use cadmpeg_ir::design::units::Quantity;
use cadmpeg_ir::document::CadIr;
use cadmpeg_ir::scalar::{Angle, FiniteReal, Length, NonNegativeLength, PositiveLength};

use super::{agrees, member};

/// The members of the sheet-metal rule (§3.4).
const RULE_THICKNESS: u32 = 0;
const RULE_BEND_RADIUS: u32 = 1;
const RULE_RELIEF_WIDTH: u32 = 2;
const RULE_RELIEF_LENGTH: u32 = 3;
const RULE_NEUTRAL_FACTOR: u32 = 4;

/// The number a dimension holds, in its canonical unit.
pub(super) trait Held: Copy {
    const QUANTITY: Quantity;
    fn held(self) -> f64;
}

macro_rules! held {
    ($quantity:ident: $($name:ident),+) => {
        $(impl Held for $name {
            const QUANTITY: Quantity = Quantity::$quantity;
            fn held(self) -> f64 {
                self.get()
            }
        })+
    };
}

held!(ANGLE: Angle);
held!(LENGTH: Length, NonNegativeLength, PositiveLength);
held!(REAL: FiniteReal);

/// A variable with its value in canonical units.
pub(super) struct Driver<'a> {
    pub(super) id: &'a ParameterId,
    pub(super) quantity: Quantity,
    pub(super) value: f64,
}

impl Driver<'_> {
    /// Let the variable drive `dimension`, when its literal holds the quantity
    /// and the value of the variable, or the opposite value.
    pub(super) fn drive<T: Held>(&self, dimension: &mut Dimension<T>) {
        let literal = match dimension {
            Dimension::Literal(literal) if T::QUANTITY == self.quantity => literal.held(),
            _ => return,
        };
        if agrees(literal, self.value) {
            *dimension = Dimension::Parameter(self.id.clone());
        } else if agrees(-literal, self.value) {
            *dimension = Dimension::Negated(self.id.clone());
        }
    }

    fn drive_some<T: Held>(&self, dimension: &mut Option<Dimension<T>>) {
        if let Some(dimension) = dimension {
            self.drive(dimension);
        }
    }

    fn drive_span<T: Held>(&self, span: &mut Option<Span<T>>) {
        match span {
            Some(Span::Between { end, .. }) => {
                if let Limit::Amount(amount) = end.as_mut() {
                    self.drive(amount);
                }
            }
            Some(Span::Symmetric { amount, .. }) => self.drive_some(amount),
            None => {}
        }
    }

    /// Let the variable of member `code` drive the operand it names. `index`
    /// is the one-based number of the edge set.
    pub(super) fn feature(&self, operation: &mut FeatureOperation, code: u32, index: Option<u32>) {
        match (operation, code) {
            (FeatureOperation::Extrude(extrude), member::DEPTH) => {
                self.drive_span(&mut extrude.span);
            }
            (FeatureOperation::Revolve(revolve), member::ANGLE) => {
                self.drive_span(&mut revolve.span);
            }
            (FeatureOperation::Hole(hole), member::DEPTH) => {
                if let Some(Limit::Amount(amount)) = &mut hole.extent {
                    self.drive(amount);
                }
            }
            (FeatureOperation::Hole(hole), code) => {
                let HoleShape::Bore(bore) = &mut hole.shape else {
                    return;
                };
                match (code, &mut bore.head) {
                    (member::HOLE_DIAMETER, _) => self.drive_some(&mut bore.diameter),
                    (
                        member::COUNTERBORE_DIAMETER,
                        Some(HoleHead::Counterbore { diameter, .. }),
                    ) => self.drive_some(diameter),
                    (member::COUNTERBORE_DEPTH, Some(HoleHead::Counterbore { depth, .. })) => {
                        self.drive_some(depth);
                    }
                    _ => {}
                }
            }
            (FeatureOperation::Fillet(fillet), member::RADIUS) => {
                let set = index
                    .and_then(|index| usize::try_from(index).ok()?.checked_sub(1))
                    .and_then(|index| fillet.sets.get_mut(index));
                if let Some(FilletSet::Edges {
                    section:
                        FilletSection {
                            size: Some(FilletSize::Radius(radius)),
                            ..
                        },
                    ..
                }) = set
                {
                    self.drive(radius);
                }
            }
            (FeatureOperation::Chamfer(chamfer), code) => {
                let [set] = chamfer.sets.as_mut_slice() else {
                    return;
                };
                match (code, &mut set.size) {
                    (member::SETBACK_1, Some(ChamferSize::Distance(distance))) => {
                        self.drive(distance);
                    }
                    (
                        member::SETBACK_1,
                        Some(
                            ChamferSize::Distances {
                                first: distance, ..
                            }
                            | ChamferSize::DistanceAngle { distance, .. },
                        ),
                    )
                    | (
                        member::SETBACK_2,
                        Some(ChamferSize::Distances {
                            second: distance, ..
                        }),
                    ) => self.drive_some(distance),
                    _ => {}
                }
            }
            (FeatureOperation::Shell(shell), member::WALL_THICKNESS) => {
                if let Some(Thickness::OneSide { value, .. }) = &mut shell.thickness {
                    self.drive_some(value);
                }
            }
            _ => {}
        }
    }

    /// Let the document variable of member `code` drive the sheet-metal rule,
    /// and the material thickness the walls that hold it.
    pub(super) fn rule(&self, ir: &mut CadIr, code: u32) {
        for rule in &mut ir.design.sheet_metal_rules {
            match code {
                RULE_THICKNESS => self.drive_some(&mut rule.thickness),
                RULE_BEND_RADIUS => self.drive_some(&mut rule.bend.radius),
                RULE_RELIEF_WIDTH | RULE_RELIEF_LENGTH => {
                    if let Some(relief) = &mut rule.bend.relief {
                        self.drive_some(if code == RULE_RELIEF_WIDTH {
                            &mut relief.width
                        } else {
                            &mut relief.depth
                        });
                    }
                }
                RULE_NEUTRAL_FACTOR => {
                    if let Some(BendAllowance::KFactor(factor)) = &mut rule.allowance {
                        self.drive(factor);
                    }
                }
                _ => {
                    let key = match code {
                        13 => "solidedge:minimum_arc_length",
                        14 => "solidedge:deviational_tolerance",
                        19 => "solidedge:bend_deduction",
                        20 => "solidedge:bend_allowance",
                        _ => continue,
                    };
                    for (name, option) in &mut rule.native_options {
                        if let (true, NativeOption::Length(length)) = (name.as_str() == key, option)
                        {
                            self.drive(length);
                        }
                    }
                }
            }
        }
        if code != RULE_THICKNESS {
            return;
        }
        for feature in &mut ir.design.features {
            if let FeatureOperation::SheetMetal(sheet) = &mut feature.definition.operation {
                if let SheetMetalKind::Wall { thickness, .. } = &mut sheet.kind {
                    self.drive_some(thickness);
                }
            }
        }
    }
}
