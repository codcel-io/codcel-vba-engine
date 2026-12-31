// SPDX-FileCopyrightText: Copyright (c) 2026 Codcel
// SPDX-License-Identifier: MIT OR Apache-2.0
//
// This file is part of Codcel (https://codcel.io).
// See LICENSE-MIT and LICENSE-APACHE in the project root.

//! Arithmetic on Singles, Doubles and Dates that are declared so. VBA works these out with 64 bits of precision and
//! rounds only what is stored, compared or passed on, so `Int(120 * 0.825)` is 98 and `n = 0.425 * 140` gives a Long 59,
//! where Doubles alone would give 99 and 60. (Measured in 64-bit Excel. Variants are rounded after every operator.)

use super::{fit, operand, result_kind, Kind, Op, Operand, Promote};
use crate::convert::VbaType;
use crate::error::{VbaError, VbaResult};
use crate::extended::Extended;
use crate::variant::{Currency, Variant};

/// What an operator gives another one, before it is rounded to its type.
#[derive(Debug, Clone, PartialEq)]
pub struct Wide(Held);

#[derive(Debug, Clone, PartialEq)]
enum Held {
    Float(Kind, Extended),
    /// A type that isn't rounded.
    Exact(Variant),
}

/// A value, or the result of another operator.
pub trait WideOperand {
    fn wide(&self) -> Wide;
}

impl WideOperand for Variant {
    fn wide(&self) -> Wide {
        Wide(Held::Exact(self.default_value()))
    }
}

impl WideOperand for Wide {
    fn wide(&self) -> Wide {
        self.clone()
    }
}

fn no_room() -> VbaError {
    VbaError::overflow()
}

impl Wide {
    fn kind(&self) -> VbaResult<Option<Kind>> {
        Ok(match &self.0 {
            Held::Float(kind, _) => Some(*kind),
            Held::Exact(value) => match operand(value)? {
                Operand::Null => None,
                Operand::Number(kind, ..) => Some(kind),
            },
        })
    }

    fn number(&self) -> VbaResult<Extended> {
        let value = match &self.0 {
            Held::Float(_, x) => return Ok(*x),
            Held::Exact(value) => value,
        };
        Ok(match value {
            Variant::LongLong(n) => Extended::from_i64(*n),
            Variant::Currency(c) => Extended::from_i64(c.0).over(Extended::from_i64(Currency::SCALE)).ok_or_else(no_room)?,
            other => match operand(other)? {
                Operand::Null => return Err(VbaError::invalid_use_of_null()),
                Operand::Number(_, x, _) => Extended::from_f64(x).ok_or_else(no_room)?,
            },
        })
    }

    /// Rounded to its type, as a Variant has it.
    pub fn value(self) -> VbaResult<Variant> {
        match self.0 {
            Held::Exact(value) => Ok(value),
            Held::Float(Kind::Single, x) => x.to_f32().map(Variant::Single).ok_or_else(no_room),
            Held::Float(kind, x) => fit(kind, x.to_f64().ok_or_else(no_room)?, Promote::No),
        }
    }

    /// Given to a variable of a type, or to a conversion like `CLng`: rounded once, to that type.
    pub fn assign(self, ty: VbaType) -> VbaResult<Variant> {
        let Held::Float(_, x) = &self.0 else { return ty.assign(&self.value()?) };
        let whole = |least: i64, most: i64| x.to_i64().filter(|n| (least..=most).contains(n)).ok_or_else(no_room);
        Ok(match ty {
            VbaType::Double => Variant::Double(x.to_f64().ok_or_else(no_room)?),
            VbaType::Single => Variant::Single(x.to_f32().ok_or_else(no_room)?),
            VbaType::Byte => Variant::Byte(whole(0, 255)? as u8),
            VbaType::Integer => Variant::Integer(whole(i64::from(i16::MIN), i64::from(i16::MAX))? as i16),
            VbaType::Long => Variant::Long(whole(i64::from(i32::MIN), i64::from(i32::MAX))? as i32),
            VbaType::LongLong => Variant::LongLong(whole(i64::MIN, i64::MAX)?),
            VbaType::Currency => {
                let scaled = x.times(Extended::from_i64(Currency::SCALE)).and_then(Extended::to_i64);
                Variant::Currency(Currency(scaled.ok_or_else(no_room)?))
            }
            other => return other.assign(&self.value()?),
        })
    }

    /// An operand of `\` or `Mod`: the nearest whole number.
    pub fn whole(self) -> VbaResult<Variant> {
        match &self.0 {
            Held::Float(_, x) => Ok(Variant::Double(x.round().to_f64().ok_or_else(no_room)?)),
            Held::Exact(_) => self.value(),
        }
    }

    fn map(self, float: fn(Extended) -> Extended, exact: fn(&Variant) -> VbaResult<Variant>) -> VbaResult<Wide> {
        Ok(Wide(match self.0 {
            Held::Float(kind, x) => Held::Float(kind, float(x)),
            Held::Exact(value) => Held::Exact(exact(&value)?),
        }))
    }
}

fn by(a: &impl WideOperand, b: &impl WideOperand, op: Op, float: fn(Extended, Extended) -> Option<Extended>) -> VbaResult<Wide> {
    let (a, b) = (a.wide(), b.wide());
    let kind = a.kind()?.zip(b.kind()?).map(|(a, b)| result_kind(a, b, op));
    match kind {
        // Its days are checked at every step.
        Some(Kind::Date) => {
            let x = float(a.number()?, b.number()?).ok_or_else(no_room)?;
            fit(Kind::Date, x.to_f64().ok_or_else(no_room)?, Promote::No)?;
            Ok(Wide(Held::Float(Kind::Date, x)))
        }
        Some(Kind::Currency) => {
            let money = |x: Wide| if matches!(x.0, Held::Float(..)) { x.assign(VbaType::Currency) } else { x.value() };
            let (a, b) = (money(a)?, money(b)?);
            super::arithmetic(&a, &b, op, Promote::No).map(|value| Wide(Held::Exact(value)))
        }
        Some(kind @ (Kind::Single | Kind::Double)) => float(a.number()?, b.number()?).map(|x| Wide(Held::Float(kind, x))).ok_or_else(no_room),
        _ => super::arithmetic(&a.value()?, &b.value()?, op, Promote::No).map(|value| Wide(Held::Exact(value))),
    }
}

/// `a + b`, which aren't both texts.
pub fn wide_add(a: &impl WideOperand, b: &impl WideOperand) -> VbaResult<Wide> {
    by(a, b, Op::Add, Extended::plus)
}

/// `a - b`.
pub fn wide_sub(a: &impl WideOperand, b: &impl WideOperand) -> VbaResult<Wide> {
    by(a, b, Op::Sub, Extended::minus)
}

/// `a * b`.
pub fn wide_mul(a: &impl WideOperand, b: &impl WideOperand) -> VbaResult<Wide> {
    by(a, b, Op::Mul, Extended::times)
}

/// `a / b`.
pub fn wide_div(a: &impl WideOperand, b: &impl WideOperand) -> VbaResult<Wide> {
    let (a, b) = (a.wide(), b.wide());
    let (Some(ka), Some(kb)) = (a.kind()?, b.kind()?) else { return Ok(Wide(Held::Exact(Variant::Null))) };
    if ka == Kind::Decimal || kb == Kind::Decimal || b.number()?.is_zero() {
        return super::div(&a.value()?, &b.value()?).map(|value| Wide(Held::Exact(value)));
    }
    let small = |k: Kind| matches!(k, Kind::Byte | Kind::Integer | Kind::Single);
    let kind = if (ka == Kind::Single || kb == Kind::Single) && small(ka) && small(kb) { Kind::Single } else { Kind::Double };
    a.number()?.over(b.number()?).map(|x| Wide(Held::Float(kind, x))).ok_or_else(no_room)
}

/// `-a`.
pub fn wide_neg(a: &impl WideOperand) -> VbaResult<Wide> {
    a.wide().map(Extended::negated, |value| super::neg(value, Promote::No))
}

/// `Int(a)`.
pub fn wide_int(a: &impl WideOperand) -> VbaResult<Wide> {
    a.wide().map(Extended::floor, crate::math::int)
}

/// `Fix(a)`.
pub fn wide_fix(a: &impl WideOperand) -> VbaResult<Wide> {
    a.wide().map(Extended::trunc, crate::math::fix)
}

/// `Abs(a)`.
pub fn wide_abs(a: &impl WideOperand) -> VbaResult<Wide> {
    a.wide().map(Extended::abs, crate::math::abs)
}

#[cfg(test)]
mod tests {
    use super::*;

    fn d(x: f64) -> Variant {
        Variant::Double(x)
    }

    /// Measured in 64-bit Excel.
    #[test]
    fn declared_numbers_are_rounded_when_they_are_stored() {
        let product = |a: f64, b: f64| wide_mul(&d(a), &d(b)).unwrap();
        assert_eq!(product(0.425, 140.0).assign(VbaType::Long), Ok(Variant::Long(59)));
        assert_eq!(product(0.425, 140.0).value(), Ok(d(59.5)));
        assert_eq!(product(0.425, 140.0).whole(), Ok(d(59.0)));
        assert_eq!(wide_int(&product(120.0, 0.825)).unwrap().value(), Ok(d(98.0)));
        assert_eq!(wide_div(&product(1e308, 10.0), &d(10.0)).unwrap().value(), Ok(d(1e308)));
        assert_eq!(product(1e308, 10.0).value().unwrap_err().number, 6);
        assert_eq!(wide_div(&d(1.0), &d(0.0)).unwrap_err().number, 11);
        assert_eq!(wide_div(&d(0.0), &d(0.0)).unwrap_err().number, 6);
        // Money.
        let of_money = |c: i64, rate: f64, money: i64| {
            assert_eq!(wide_mul(&Variant::Currency(Currency(c)), &d(rate)).unwrap().assign(VbaType::Currency), Ok(Variant::Currency(Currency(money))), "{c} * {rate}");
        };
        of_money(8_755_000, 0.0589, 515_670);
        of_money(2_653_000, 0.3205, 850_287);
        of_money(8_193_400, 0.2175, 1_782_064);
        assert_eq!(product(819.34, 0.2175).assign(VbaType::Currency), Ok(Variant::Currency(Currency(1_782_065))));
    }

    #[test]
    fn singles_keep_their_type_and_their_digits() {
        let cut = Variant::Single(0.175);
        let rest = || wide_sub(&Variant::Integer(1), &cut).unwrap();
        assert_eq!(rest().value(), Ok(Variant::Single(0.825)));
        assert_eq!(rest().assign(VbaType::Double), Ok(d(0.825_000_002_980_232_2)));
        assert_eq!(wide_mul(&rest(), &d(1.0)).unwrap().value(), Ok(d(0.825_000_002_980_232_2)));
        let large = wide_mul(&Variant::Single(3e38), &Variant::Integer(10)).unwrap();
        assert_eq!(large.clone().value().unwrap_err().number, 6);
        assert!(large.assign(VbaType::Double).is_ok());
    }

    #[test]
    fn other_types_stay_exact() {
        let sum = wide_add(&Variant::Currency(Currency(3)), &d(0.5)).unwrap();
        assert_eq!(sum.value(), Ok(Variant::Currency(Currency(5_003))));
        assert_eq!(wide_mul(&Variant::Integer(300), &Variant::Integer(300)).unwrap_err().number, 6);
        assert_eq!(wide_neg(&Variant::Long(5)).unwrap().value(), Ok(Variant::Long(-5)));
    }
}
