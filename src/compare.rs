//! Comparison operators `= <> < <= > >=` (MS-VBAL 5.6.9.5).
//!
//! How a number and a String compare depends on how each side was declared:
//! - both Variant: a number is less than any String ("10" < "9" is a string
//!   compare, `10 < "9"` is True, `1 = "1"` is False);
//! - a String in a Variant, a typed number (`x = 1` with `x` a Variant holding
//!   "1"): the String is read as a number if it is one, otherwise the number is
//!   less;
//! - a number in a Variant, a typed String (`Range("A1").Value < "9"`): both
//!   compare as text, so 10 is less than "9" and 0.5 isn't ".5";
//! - both typed (`d = s` with `d As Double`, `s As String`): the String is
//!   read as a number, error 13 if it isn't one.
//!
//! Empty is 0 next to a number and "" next to a String. Null makes the
//! result Null. Two error values compare by number; an error value and
//! anything else is error 13.

use crate::convert::{c_str, number};
use crate::decimal::Decimal;
use crate::error::{VbaError, VbaResult};
use crate::variant::{Currency, Variant};
use crate::vba_string::VbaString;
use std::cmp::Ordering;

/// `Option Compare Binary` (the default) or `Option Compare Text`.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum CompareMode {
    #[default]
    Binary,
    Text,
}

/// How an operand was declared: as a Variant, or with a type (a typed
/// variable, a literal, a function with a typed result).
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Declared {
    Variant,
    Typed,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Comparison {
    Eq,
    Ne,
    Lt,
    Le,
    Gt,
    Ge,
}

impl Comparison {
    fn holds(self, ordering: Ordering) -> bool {
        match self {
            Comparison::Eq => ordering == Ordering::Equal,
            Comparison::Ne => ordering != Ordering::Equal,
            Comparison::Lt => ordering == Ordering::Less,
            Comparison::Le => ordering != Ordering::Greater,
            Comparison::Gt => ordering == Ordering::Greater,
            Comparison::Ge => ordering != Ordering::Less,
        }
    }
}

/// `a <op> b`: a Boolean, or Null when either side is Null.
pub fn compare(
    op: Comparison, a: &Variant, declared_a: Declared, b: &Variant, declared_b: Declared, mode: CompareMode,
) -> VbaResult<Variant> {
    Ok(match order(a, declared_a, b, declared_b, mode)? {
        None => Variant::Null,
        Some(ordering) => Variant::Boolean(op.holds(ordering)),
    })
}

/// `Case b` of a `Select Case a` whose value is declared as other than a
/// Variant: next to a Double, a Single isn't compared as a Single here.
pub fn compare_case(
    op: Comparison, a: &Variant, declared_a: Declared, b: &Variant, declared_b: Declared, mode: CompareMode,
) -> VbaResult<Variant> {
    match (a, declared_a, b.default_value()) {
        (Variant::Double(_), Declared::Typed, Variant::Single(x)) => compare(op, a, declared_a, &Variant::Double(f64::from(x)), declared_b, mode),
        _ => compare(op, a, declared_a, b, declared_b, mode),
    }
}

/// The ordering of `a` and `b`; None when either is Null.
pub fn order(
    a: &Variant, declared_a: Declared, b: &Variant, declared_b: Declared, mode: CompareMode,
) -> VbaResult<Option<Ordering>> {
    let (a, b) = (a.default_value(), b.default_value());
    match (&a, &b) {
        (Variant::Null, _) | (_, Variant::Null) => return Ok(None),
        (Variant::Error(x), Variant::Error(y)) => return Ok(Some(x.cmp(y))),
        (Variant::Error(_) | Variant::Missing, _) | (_, Variant::Error(_) | Variant::Missing) => {
            return Err(VbaError::type_mismatch())
        }
        (Variant::Array(_) | Variant::Object(_), _) => return Err(a.not_a_value()),
        (_, Variant::Array(_) | Variant::Object(_)) => return Err(b.not_a_value()),
        (Variant::String(x), Variant::String(y)) => return Ok(Some(compare_text(x, y, mode))),
        (Variant::String(x), Variant::Empty) => return Ok(Some(compare_text(x, &VbaString::new(), mode))),
        (Variant::Empty, Variant::String(y)) => return Ok(Some(compare_text(&VbaString::new(), y, mode))),
        _ => {}
    }
    let a_text = matches!(a, Variant::String(_));
    let b_text = matches!(b, Variant::String(_));
    if a_text || b_text {
        let (text_declared, other_declared) = if a_text { (declared_a, declared_b) } else { (declared_b, declared_a) };
        let ordering = match (text_declared, other_declared) {
            // Both Variant: numbers sort before strings.
            (Declared::Variant, Declared::Variant) if a_text => Ordering::Greater,
            (Declared::Variant, Declared::Variant) => Ordering::Less,
            (Declared::Typed, Declared::Typed) => numeric(&a, &b, true)?,
            (Declared::Typed, Declared::Variant) => compare_text(&c_str(&a)?, &c_str(&b)?, mode),
            (Declared::Variant, Declared::Typed) => match numeric(&a, &b, false) {
                Ok(ordering) => ordering,
                Err(_) if a_text => Ordering::Greater,
                Err(_) => Ordering::Less,
            },
        };
        return Ok(Some(ordering));
    }
    numeric(&a, &b, declared_a == Declared::Typed && declared_b == Declared::Typed).map(Some)
}

/// A Single next to `other`, when that isn't a Single: both are compared as
/// Singles (`CSng(0.1) = 0.1`), or as Currency next to a Currency. None for
/// whole numbers, Decimals, and Dates when both are declared so.
fn single(x: f32, other: &Variant, typed: bool) -> VbaResult<Option<Ordering>> {
    let y = match other {
        Variant::Currency(c) => return Ok(Currency::from_f64(f64::from(x)).ok().map(|x| x.0.cmp(&c.0))),
        Variant::Date(_) if typed => return Ok(None),
        Variant::Double(_) | Variant::Date(_) | Variant::String(_) => number(other, false)?,
        _ => return Ok(None),
    };
    Ok(x.partial_cmp(&(y as f32)))
}

fn numeric(a: &Variant, b: &Variant, typed: bool) -> VbaResult<Ordering> {
    let as_singles = match (a, b) {
        (Variant::Single(x), _) => single(*x, b, typed)?,
        (_, Variant::Single(y)) => single(*y, a, typed)?.map(Ordering::reverse),
        _ => None,
    };
    if let Some(ordering) = as_singles {
        return Ok(ordering);
    }
    if matches!(a, Variant::Decimal(_)) || matches!(b, Variant::Decimal(_)) {
        // A Single as the Double it is: `CDec(0.1) = CSng(0.1)` is False.
        let decimal = |v: &Variant| match v {
            Variant::Single(x) => Decimal::from_f64(f64::from(*x)),
            v => Decimal::of(v),
        };
        match (decimal(a), decimal(b)) {
            (Ok(x), Ok(y)) => return Ok(x.cmp(&y)),
            // One too big for a Decimal: compared as Doubles, below.
            (Err(e), _) | (_, Err(e)) if e != VbaError::overflow() => return Err(e),
            _ => {}
        }
    }
    if let (Some(x), Some(y)) = (exact(a), exact(b)) {
        return Ok(x.cmp(&y));
    }
    let (x, y) = (number(a, false)?, number(b, false)?);
    Ok(x.partial_cmp(&y).unwrap_or(Ordering::Equal))
}

/// The value of a LongLong or a narrower whole number: LongLongs past 2^53
/// differ where the same Doubles don't.
fn exact(value: &Variant) -> Option<i64> {
    match value {
        Variant::Byte(n) => Some(i64::from(*n)),
        Variant::Integer(n) => Some(i64::from(*n)),
        Variant::Long(n) => Some(i64::from(*n)),
        Variant::LongLong(n) => Some(*n),
        _ => None,
    }
}

/// Strings compared as VBA does: by UTF-16 code unit (`Binary`), or ignoring
/// case (`Text`).
pub fn compare_text(a: &VbaString, b: &VbaString, mode: CompareMode) -> Ordering {
    match mode {
        CompareMode::Binary => a.cmp(b),
        CompareMode::Text => a.to_lower().cmp(&b.to_lower()),
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use Declared::{Typed, Variant as V};

    fn eq(a: Variant, da: Declared, b: Variant, db: Declared) -> VbaResult<Variant> {
        compare(Comparison::Eq, &a, da, &b, db, CompareMode::Binary)
    }

    #[test]
    fn variants_number_against_string() {
        assert_eq!(eq(1.0.into(), V, "1".into(), V), Ok(Variant::Boolean(false)));
        let lt = |a: Variant, b: Variant| compare(Comparison::Lt, &a, V, &b, V, CompareMode::Binary);
        assert_eq!(lt(10.0.into(), "9".into()), Ok(Variant::Boolean(true)));
        assert_eq!(lt("9".into(), 10.0.into()), Ok(Variant::Boolean(false)));
        assert_eq!(lt("10".into(), "9".into()), Ok(Variant::Boolean(true)));
        assert_eq!(lt(Variant::Empty, "a".into()), Ok(Variant::Boolean(true)));
    }

    #[test]
    fn typed_sides_convert_the_string() {
        assert_eq!(eq("1".into(), V, Variant::Integer(1), Typed), Ok(Variant::Boolean(true)));
        assert_eq!(eq("x".into(), V, Variant::Integer(1), Typed), Ok(Variant::Boolean(false)));
        assert_eq!(eq(1.0.into(), Typed, "1.0".into(), Typed), Ok(Variant::Boolean(true)));
        assert_eq!(eq(1.0.into(), Typed, "x".into(), Typed), Err(VbaError::type_mismatch()));
    }

    /// Measured in Excel.
    #[test]
    fn a_number_in_a_variant_is_text_next_to_a_typed_string() {
        let order = |a: Variant, da, b: Variant, db| order(&a, da, &b, db, CompareMode::Binary).unwrap().unwrap();
        assert_eq!(order(10.0.into(), V, "9".into(), Typed), Ordering::Less);
        assert_eq!(order("9".into(), Typed, 10.0.into(), V), Ordering::Greater);
        assert_eq!(order(10.0.into(), V, "10".into(), Typed), Ordering::Equal);
        assert_eq!(order(0.5.into(), V, ".5".into(), Typed), Ordering::Greater);
        assert_eq!(order(Variant::Boolean(true), V, "True".into(), Typed), Ordering::Equal);
        assert_eq!(order(10.0.into(), Typed, "9".into(), Typed), Ordering::Greater);
        // The other way round it is a number, and less than any other text.
        assert_eq!(order("9".into(), V, 10.0.into(), Typed), Ordering::Less);
        assert_eq!(order("!".into(), V, Variant::Double(-3.0), Typed), Ordering::Greater);
    }

    #[test]
    fn errors_and_null() {
        assert_eq!(eq(Variant::Error(2042), V, Variant::Error(2042), V), Ok(Variant::Boolean(true)));
        assert_eq!(eq(Variant::Error(2042), V, 1.0.into(), V), Err(VbaError::type_mismatch()));
        assert_eq!(eq(Variant::Null, V, 1.0.into(), V), Ok(Variant::Null));
    }

    #[test]
    fn text_mode_ignores_case() {
        let t = |a: &str, b: &str, mode| compare_text(&a.into(), &b.into(), mode);
        assert_eq!(t("a", "B", CompareMode::Binary), Ordering::Greater);
        assert_eq!(t("a", "B", CompareMode::Text), Ordering::Less);
        assert_eq!(t("abc", "ABC", CompareMode::Text), Ordering::Equal);
    }
}
