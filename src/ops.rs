//! VBA operators: `+ - * / \ Mod ^`, unary `-`, `&`, and the logical
//! operators `Not And Or Xor Eqv Imp`.
//!
//! The result type follows the operands' subtypes (MS-VBAL 5.6.9.3): two
//! Integers give an Integer, Integer and Single a Single, Long and Single a
//! Double, anything with Currency a Currency (but a Double for `*` with a Single, Double or text), a Date plus a number a Date;
//! `+ - * /` with a Decimal always give a Decimal.
//! A Boolean or Empty operand counts as an Integer, a String as a Double
//! (error 13 if it isn't a number), Null makes the result Null.
//!
//! When the result doesn't fit its type, [`Promote`] says what happens:
//! an operation with an operand declared as Variant promotes (Integer → Long
//! → Double); one whose operands are all typed (`Dim i As Integer`) raises
//! error 6 (MS-VBAL: an operator with a Variant operand is a Variant operator). The converter knows the
//! declared types and passes the right one.

mod wide;

pub use wide::{wide_abs, wide_add, wide_div, wide_fix, wide_int, wide_mul, wide_neg, wide_sub, Wide, WideOperand};

use crate::convert::number;
use crate::decimal::Decimal;
use crate::error::{VbaError, VbaResult};
use crate::variant::{Currency, Variant};

/// What an operation whose result overflows its type does.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Promote {
    /// An operand is declared Variant: widen the result (Byte → Integer →
    /// Long → Double).
    Yes,
    /// Every operand has a declared type: error 6.
    No,
}

/// The numeric types, narrowest first.
#[derive(Debug, Clone, Copy, PartialEq, Eq, PartialOrd, Ord)]
enum Kind {
    Byte,
    Integer,
    Long,
    LongLong,
    Single,
    Double,
    Currency,
    Date,
    /// Its `+ - * /` are [`decimal`]'s.
    Decimal,
}

/// An arithmetic operand: Null, or a number and the type it counts as.
enum Operand {
    Null,
    Number(Kind, f64, Option<Currency>),
}

fn operand(value: &Variant) -> VbaResult<Operand> {
    let value = value.default_value();
    Ok(match &value {
        Variant::Null => Operand::Null,
        Variant::Empty => Operand::Number(Kind::Integer, 0.0, None),
        Variant::Boolean(b) => Operand::Number(Kind::Integer, if *b { -1.0 } else { 0.0 }, None),
        Variant::Byte(n) => Operand::Number(Kind::Byte, f64::from(*n), None),
        Variant::Integer(n) => Operand::Number(Kind::Integer, f64::from(*n), None),
        Variant::Long(n) => Operand::Number(Kind::Long, f64::from(*n), None),
        Variant::LongLong(n) => Operand::Number(Kind::LongLong, *n as f64, None),
        Variant::Single(n) => Operand::Number(Kind::Single, f64::from(*n), None),
        Variant::Double(n) => Operand::Number(Kind::Double, *n, None),
        Variant::Currency(c) => Operand::Number(Kind::Currency, c.to_f64(), Some(*c)),
        Variant::Date(d) => Operand::Number(Kind::Date, *d, None),
        Variant::Decimal(d) => Operand::Number(Kind::Decimal, d.to_f64(), None),
        Variant::String(_) => Operand::Number(Kind::Double, number(&value, false)?, None),
        _ => return Err(value.not_a_value()),
    })
}

/// The exact value of an operand of a LongLong operation: a whole number.
fn whole(value: &Variant) -> i64 {
    match value.default_value() {
        Variant::Boolean(b) => -i64::from(b),
        Variant::Byte(n) => i64::from(n),
        Variant::Integer(n) => i64::from(n),
        Variant::Long(n) => i64::from(n),
        Variant::LongLong(n) => n,
        _ => 0,
    }
}

/// The result of a LongLong operation, `exact` when it fits: else a Double
/// (`x`) when it may widen, error 6 when not.
fn long_long(exact: Option<i64>, x: f64, promote: Promote) -> VbaResult<Variant> {
    match (exact, promote) {
        (Some(n), _) => Ok(Variant::LongLong(n)),
        (None, Promote::Yes) => Ok(Variant::Double(x)),
        (None, Promote::No) => Err(VbaError::overflow()),
    }
}

/// Fits `x` into `kind`, widening or raising error 6 when it doesn't fit.
fn fit(kind: Kind, x: f64, promote: Promote) -> VbaResult<Variant> {
    let overflow = |wider: Kind| match promote {
        Promote::Yes => fit(wider, x, promote),
        Promote::No => Err(VbaError::overflow()),
    };
    match kind {
        Kind::Byte if (0.0..=255.0).contains(&x) => Ok(Variant::Byte(x as u8)),
        Kind::Byte => overflow(Kind::Integer),
        Kind::Integer if (f64::from(i16::MIN)..=f64::from(i16::MAX)).contains(&x) => Ok(Variant::Integer(x as i16)),
        Kind::Integer => overflow(Kind::Long),
        Kind::Long if (f64::from(i32::MIN)..=f64::from(i32::MAX)).contains(&x) => Ok(Variant::Long(x as i32)),
        Kind::Long => overflow(Kind::Double),
        // Made exactly by the callers (`long_long`); here only for completeness.
        Kind::LongLong if (-9_223_372_036_854_775_808.0..9_223_372_036_854_775_808.0).contains(&x) => Ok(Variant::LongLong(x as i64)),
        Kind::LongLong => overflow(Kind::Double),
        Kind::Single if x.is_finite() && x.abs() <= f64::from(f32::MAX) => Ok(Variant::Single(x as f32)),
        Kind::Single => overflow(Kind::Double),
        Kind::Double if x.is_finite() => Ok(Variant::Double(x)),
        Kind::Date if x.is_finite() && (-657_434.0..2_958_466.0).contains(&x) => Ok(Variant::Date(x)),
        Kind::Currency => Currency::from_f64(x).map(Variant::Currency),
        Kind::Decimal => Decimal::from_f64(x).map(Variant::Decimal),
        Kind::Double | Kind::Date => Err(VbaError::overflow()),
    }
}

#[derive(Clone, Copy, PartialEq, Eq)]
enum Op {
    Add,
    Sub,
    Mul,
}

fn result_kind(a: Kind, b: Kind, op: Op) -> Kind {
    if a == Kind::Date || b == Kind::Date {
        return match op {
            Op::Add => Kind::Date,
            Op::Sub if a == Kind::Date && b == Kind::Date => Kind::Double,
            Op::Sub => Kind::Date,
            Op::Mul => Kind::Double,
        };
    }
    let (low, high) = if a <= b { (a, b) } else { (b, a) };
    // Currency times a number with decimals, or a text, is a Double.
    let has_decimals = |kind: Kind| matches!(kind, Kind::Single | Kind::Double);
    if op == Op::Mul && (a == Kind::Currency && has_decimals(b) || b == Kind::Currency && has_decimals(a)) {
        return Kind::Double;
    }
    match high {
        Kind::Single if matches!(low, Kind::Long | Kind::LongLong) => Kind::Double,
        _ => high,
    }
}

fn currency_of(x: f64, exact: Option<Currency>) -> VbaResult<Currency> {
    match exact {
        Some(c) => Ok(c),
        None => Currency::from_f64(x),
    }
}

/// `f` of both operands as Decimals, when either is one; the result is one too.
fn decimal(a: &Variant, b: &Variant, f: fn(Decimal, Decimal) -> VbaResult<Decimal>) -> Option<VbaResult<Variant>> {
    let (a, b) = (a.default_value(), b.default_value());
    if !matches!(a, Variant::Decimal(_)) && !matches!(b, Variant::Decimal(_)) {
        return None;
    }
    if a.is_null() || b.is_null() {
        return Some(Ok(Variant::Null));
    }
    Some(Decimal::of(&a).and_then(|a| f(a, Decimal::of(&b)?)).map(Variant::Decimal))
}

fn arithmetic(a: &Variant, b: &Variant, op: Op, promote: Promote) -> VbaResult<Variant> {
    let exact = match op {
        Op::Add => Decimal::plus,
        Op::Sub => Decimal::minus,
        Op::Mul => Decimal::times,
    };
    if let Some(result) = decimal(a, b, exact) {
        return result;
    }
    let (Operand::Number(ka, x, ca), Operand::Number(kb, y, cb)) = (operand(a)?, operand(b)?) else {
        return Ok(Variant::Null);
    };
    let kind = result_kind(ka, kb, op);
    if kind == Kind::LongLong {
        let (p, q) = (whole(a), whole(b));
        return match op {
            Op::Add => long_long(p.checked_add(q), x + y, promote),
            Op::Sub => long_long(p.checked_sub(q), x - y, promote),
            Op::Mul => long_long(p.checked_mul(q), x * y, promote),
        };
    }
    if kind == Kind::Currency {
        let (p, q) = (currency_of(x, ca)?.0, currency_of(y, cb)?.0);
        let scaled = match op {
            Op::Add => i128::from(p) + i128::from(q),
            Op::Sub => i128::from(p) - i128::from(q),
            Op::Mul => {
                let product = i128::from(p) * i128::from(q);
                let (quotient, remainder) = (product / 10_000, product % 10_000);
                // Half to even on the dropped digits.
                let twice = remainder.abs() * 2;
                let away = twice > 10_000 || (twice == 10_000 && quotient % 2 != 0);
                if away { quotient + product.signum() } else { quotient }
            }
        };
        return i64::try_from(scaled).map(|c| Variant::Currency(Currency(c))).map_err(|_| VbaError::overflow());
    }
    let r = match (op, kind) {
        (Op::Add, Kind::Single) => f64::from(x as f32 + y as f32),
        (Op::Sub, Kind::Single) => f64::from(x as f32 - y as f32),
        (Op::Mul, Kind::Single) => f64::from(x as f32 * y as f32),
        (Op::Add, _) => x + y,
        (Op::Sub, _) => x - y,
        (Op::Mul, _) => x * y,
    };
    fit(kind, r, promote)
}

/// `a + b`. Two Strings (or a String and Empty) concatenate; otherwise the
/// operands add as numbers.
pub fn add(a: &Variant, b: &Variant, promote: Promote) -> VbaResult<Variant> {
    let (a, b) = (a.default_value(), b.default_value());
    match (&a, &b) {
        (Variant::Null, _) | (_, Variant::Null) => Ok(Variant::Null),
        (Variant::String(x), Variant::String(y)) => Ok(Variant::String(x.concat(y))),
        (Variant::String(s), Variant::Empty) | (Variant::Empty, Variant::String(s)) => Ok(Variant::String(s.clone())),
        _ => arithmetic(&a, &b, Op::Add, promote),
    }
}

/// `a - b`.
pub fn sub(a: &Variant, b: &Variant, promote: Promote) -> VbaResult<Variant> {
    arithmetic(a, b, Op::Sub, promote)
}

/// `a * b`.
pub fn mul(a: &Variant, b: &Variant, promote: Promote) -> VbaResult<Variant> {
    arithmetic(a, b, Op::Mul, promote)
}

/// `a / b`: a Double (a Single for Singles with Bytes or Integers). Error 11
/// dividing by zero, error 6 for `0 / 0` and a result past the Double range. A 0 that can have decimals
/// divided by Empty is error 11.
pub fn div(a: &Variant, b: &Variant) -> VbaResult<Variant> {
    if let Some(result) = decimal(a, b, Decimal::over) {
        return result;
    }
    let (Operand::Number(ka, x, _), Operand::Number(kb, y, _)) = (operand(a)?, operand(b)?) else {
        return Ok(Variant::Null);
    };
    if y == 0.0 {
        let by_empty = matches!(b.default_value(), Variant::Empty) && matches!(ka, Kind::Single | Kind::Double | Kind::Date);
        return Err(if x == 0.0 && !by_empty { VbaError::overflow() } else { VbaError::division_by_zero() });
    }
    let small = |k: Kind| matches!(k, Kind::Byte | Kind::Integer | Kind::Single);
    if (ka == Kind::Single || kb == Kind::Single) && small(ka) && small(kb) {
        return fit(Kind::Single, f64::from(x as f32 / y as f32), Promote::No);
    }
    fit(Kind::Double, x / y, Promote::No)
}

/// An operand of `\`, `Mod` and the logical operators: Byte and Integer keep
/// their type (a Boolean or Empty is an Integer), anything else is rounded
/// half to even to a Long (error 6 outside the Long range).
/// Next to a LongLong (`wide`) it is rounded to a LongLong instead.
fn integral(value: &Variant, wide: bool) -> VbaResult<Option<(Kind, i64)>> {
    let value = value.default_value();
    Ok(Some(match &value {
        Variant::Null => return Ok(None),
        Variant::Empty => (Kind::Integer, 0),
        Variant::Boolean(b) => (Kind::Integer, if *b { -1 } else { 0 }),
        Variant::Byte(n) => (Kind::Byte, i64::from(*n)),
        Variant::Integer(n) => (Kind::Integer, i64::from(*n)),
        Variant::Long(n) => (Kind::Long, i64::from(*n)),
        Variant::LongLong(n) => (Kind::LongLong, *n),
        Variant::Error(_) | Variant::Missing | Variant::Array(_) | Variant::Object(_) => {
            return Err(value.not_a_value())
        }
        other if wide => {
            number(other, false)?;
            (Kind::LongLong, crate::convert::c_lng_lng(other)?)
        }
        other => {
            let rounded = number(other, false)?.round_ties_even();
            if !(f64::from(i32::MIN)..=f64::from(i32::MAX)).contains(&rounded) {
                return Err(VbaError::overflow());
            }
            (Kind::Long, rounded as i64)
        }
    }))
}

/// Whether either operand is a LongLong.
fn wide(a: &Variant, b: &Variant) -> bool {
    matches!(a.default_value(), Variant::LongLong(_)) || matches!(b.default_value(), Variant::LongLong(_))
}

/// `a \ b`: both rounded to whole numbers first, then divided, truncating.
/// Error 11 dividing by zero.
pub fn int_div(a: &Variant, b: &Variant, promote: Promote) -> VbaResult<Variant> {
    let wide = wide(a, b);
    let (Some((ka, x)), Some((kb, y))) = (integral(a, wide)?, integral(b, wide)?) else { return Ok(Variant::Null) };
    if y == 0 {
        return Err(VbaError::division_by_zero());
    }
    match ka.max(kb) {
        Kind::LongLong => long_long(x.checked_div(y), x as f64 / y as f64, promote),
        kind => fit(kind, (x / y) as f64, promote),
    }
}

/// `a Mod b`: both rounded to whole numbers first; the result has the sign of
/// `a`. Error 11 for `Mod 0`.
pub fn modulo(a: &Variant, b: &Variant, promote: Promote) -> VbaResult<Variant> {
    let wide = wide(a, b);
    let (Some((ka, x)), Some((kb, y))) = (integral(a, wide)?, integral(b, wide)?) else { return Ok(Variant::Null) };
    if y == 0 {
        return Err(VbaError::division_by_zero());
    }
    match ka.max(kb) {
        Kind::LongLong => Ok(Variant::LongLong(x.checked_rem(y).unwrap_or(0))),
        kind => fit(kind, (x % y) as f64, promote),
    }
}

/// `a ^ b`, always a Double. Error 5 for a negative base with a fractional
/// exponent and for `0 ^` a negative number; error 6 past the Double range.
pub fn pow(a: &Variant, b: &Variant) -> VbaResult<Variant> {
    let (Operand::Number(_, x, _), Operand::Number(_, y, _)) = (operand(a)?, operand(b)?) else {
        return Ok(Variant::Null);
    };
    if (x < 0.0 && y.fract() != 0.0) || (x == 0.0 && y < 0.0) {
        return Err(VbaError::invalid_call());
    }
    fit(Kind::Double, x.powf(y), Promote::No)
}

/// Unary `-a`. Empty is Integer 0, a Boolean an Integer, a String a Double.
pub fn neg(a: &Variant, promote: Promote) -> VbaResult<Variant> {
    let value = a.default_value();
    match &value {
        Variant::Decimal(d) => Ok(Variant::Decimal(d.negated())),
        Variant::Currency(c) => c.0.checked_neg().map(|n| Variant::Currency(Currency(n))).ok_or_else(VbaError::overflow),
        Variant::LongLong(n) => long_long(n.checked_neg(), -(*n as f64), promote),
        _ => match operand(&value)? {
            Operand::Null => Ok(Variant::Null),
            Operand::Number(Kind::Byte, x, _) => fit(Kind::Integer, -x, promote),
            Operand::Number(kind, x, _) => fit(kind, -x, promote),
        },
    }
}

/// `a & b`: both as text; Null counts as "" unless both are Null.
pub fn concat(a: &Variant, b: &Variant) -> VbaResult<Variant> {
    let (a, b) = (a.default_value(), b.default_value());
    if a.is_null() && b.is_null() {
        return Ok(Variant::Null);
    }
    let text = |v: &Variant| if v.is_null() { Ok(crate::vba_string::VbaString::new()) } else { crate::convert::to_text(v) };
    Ok(Variant::String(text(&a)?.concat(&text(&b)?)))
}

/// A logical operand: Null, a Boolean, or whole number and its type.
enum Logic {
    Null,
    Bool(bool),
    Bits(Kind, i64),
}

fn logic(value: &Variant, wide: bool) -> VbaResult<Logic> {
    Ok(match value.default_value() {
        Variant::Boolean(b) => Logic::Bool(b),
        other => match integral(&other, wide)? {
            None => Logic::Null,
            Some((kind, n)) => Logic::Bits(kind, n),
        },
    })
}

fn bits(l: &Logic) -> Option<(Kind, i64)> {
    match l {
        Logic::Null => None,
        Logic::Bool(b) => Some((Kind::Integer, if *b { -1 } else { 0 })),
        Logic::Bits(kind, n) => Some((*kind, *n)),
    }
}

/// The bit pattern `n` as a value of `kind` (Byte, Integer, Long or LongLong).
fn of_kind(kind: Kind, n: i64) -> Variant {
    match kind {
        Kind::Byte => Variant::Byte(n as u8),
        Kind::Integer => Variant::Integer(n as i16),
        Kind::LongLong => Variant::LongLong(n),
        _ => Variant::Long(n as i32),
    }
}

#[derive(Clone, Copy)]
enum LogicOp {
    And,
    Or,
    Xor,
    Eqv,
    Imp,
}

fn apply(op: LogicOp, x: i64, y: i64) -> i64 {
    match op {
        LogicOp::And => x & y,
        LogicOp::Or => x | y,
        LogicOp::Xor => x ^ y,
        LogicOp::Eqv => !(x ^ y),
        LogicOp::Imp => !x | y,
    }
}

fn is_false(l: &Logic) -> bool {
    matches!(l, Logic::Bool(false) | Logic::Bits(_, 0))
}

/// Any number but 0 decides `n Or Null` (Excel: `7 Or Null` is 7).
fn is_true(l: &Logic) -> bool {
    matches!(l, Logic::Bool(true)) || matches!(l, Logic::Bits(_, n) if *n != 0)
}

fn as_variant(l: &Logic) -> Variant {
    match l {
        Logic::Null => Variant::Null,
        Logic::Bool(b) => Variant::Boolean(*b),
        Logic::Bits(kind, n) => of_kind(*kind, *n),
    }
}

fn logical(a: &Variant, b: &Variant, op: LogicOp) -> VbaResult<Variant> {
    let wide = wide(a, b);
    let (x, y) = (logic(a, wide)?, logic(b, wide)?);
    // Null is "unknown": the result is known only when the other side decides it.
    match (&x, &y) {
        (Logic::Null, Logic::Null) => return Ok(Variant::Null),
        (Logic::Null, other) | (other, Logic::Null) => {
            let null_first = matches!(x, Logic::Null);
            return Ok(match op {
                LogicOp::And if is_false(other) => as_variant(other),
                LogicOp::Or if is_true(other) => as_variant(other),
                LogicOp::Imp if null_first && is_true(other) => as_variant(other),
                // `n Imp Null` is `(Not n) Or Null`.
                LogicOp::Imp if !null_first => match other {
                    Logic::Bool(false) => Variant::Boolean(true),
                    Logic::Bits(kind, n) if *n != -1 => of_kind(*kind, !n),
                    _ => Variant::Null,
                },
                _ => Variant::Null,
            });
        }
        _ => {}
    }
    if let (Logic::Bool(p), Logic::Bool(q)) = (&x, &y) {
        let r = apply(op, if *p { -1 } else { 0 }, if *q { -1 } else { 0 });
        return Ok(Variant::Boolean(r & 1 != 0));
    }
    let (Some((ka, p)), Some((kb, q))) = (bits(&x), bits(&y)) else { return Ok(Variant::Null) };
    Ok(of_kind(ka.max(kb), apply(op, p, q)))
}

/// `a And b`.
pub fn and(a: &Variant, b: &Variant) -> VbaResult<Variant> {
    logical(a, b, LogicOp::And)
}

/// `a Or b`.
pub fn or(a: &Variant, b: &Variant) -> VbaResult<Variant> {
    logical(a, b, LogicOp::Or)
}

/// `a Xor b`.
pub fn xor(a: &Variant, b: &Variant) -> VbaResult<Variant> {
    logical(a, b, LogicOp::Xor)
}

/// `a Eqv b`.
pub fn eqv(a: &Variant, b: &Variant) -> VbaResult<Variant> {
    logical(a, b, LogicOp::Eqv)
}

/// `a Imp b`.
pub fn imp(a: &Variant, b: &Variant) -> VbaResult<Variant> {
    logical(a, b, LogicOp::Imp)
}

/// `Not a`: a Boolean negated, a number's bits inverted.
pub fn not(a: &Variant) -> VbaResult<Variant> {
    Ok(match logic(a, false)? {
        Logic::Null => Variant::Null,
        Logic::Bool(b) => Variant::Boolean(!b),
        Logic::Bits(kind, n) => of_kind(kind, !n),
    })
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn variant_integers_promote_typed_ones_overflow() {
        let (a, b) = (Variant::Integer(200), Variant::Integer(200));
        assert_eq!(mul(&a, &b, Promote::Yes), Ok(Variant::Long(40000)));
        assert_eq!(mul(&a, &b, Promote::No), Err(VbaError::overflow()));
        let max = Variant::Long(i32::MAX);
        assert_eq!(add(&max, &Variant::Long(1), Promote::Yes), Ok(Variant::Double(2147483648.0)));
    }

    #[test]
    fn result_types() {
        let t = |a: Variant, b: Variant| add(&a, &b, Promote::Yes).map(|v| v.type_name()).unwrap_or_default();
        assert_eq!(t(Variant::Integer(3), Variant::Single(2.0)), "Single");
        assert_eq!(t(Variant::Long(3), Variant::Single(2.0)), "Double");
        assert_eq!(t(Variant::Currency(Currency(30000)), Variant::Double(2.0)), "Currency");
        assert_eq!(t(Variant::Date(3.0), Variant::Date(2.0)), "Date");
        assert_eq!(t(Variant::Boolean(true), Variant::Byte(2)), "Integer");
        assert_eq!(t(Variant::Empty, Variant::Empty), "Integer");
        assert_eq!(sub(&Variant::Date(3.0), &Variant::Date(2.0), Promote::Yes).map(|v| v.type_name()), Ok("Double".to_string()));
    }

    #[test]
    fn division() {
        assert_eq!(div(&1.0.into(), &0.0.into()), Err(VbaError::division_by_zero()));
        assert_eq!(div(&0.0.into(), &0.0.into()), Err(VbaError::overflow()));
        assert_eq!(int_div(&Variant::Double(7.5), &Variant::Double(2.0), Promote::Yes), Ok(Variant::Long(4)));
        assert_eq!(modulo(&Variant::Double(-7.0), &Variant::Double(2.0), Promote::Yes), Ok(Variant::Long(-1)));
    }

    #[test]
    fn logic_on_numbers_is_bitwise() {
        assert_eq!(and(&Variant::Boolean(true), &Variant::Double(5.0)), Ok(Variant::Long(5)));
        assert_eq!(not(&Variant::Double(2.5)), Ok(Variant::Long(-3)));
        assert_eq!(and(&Variant::Null, &Variant::Boolean(false)), Ok(Variant::Boolean(false)));
        assert_eq!(or(&Variant::Null, &Variant::Boolean(true)), Ok(Variant::Boolean(true)));
        assert_eq!(xor(&Variant::Null, &Variant::Boolean(true)), Ok(Variant::Null));
    }
}
