//! VBA's numeric functions: `Round`, `Int`, `Fix`, `Abs`, `Sgn`, `Sqr`,
//! `Exp`, `Log`, `Atn`, `Sin`, `Cos`, `Tan`, `Rnd`, `Randomize`, `Hex`, `Oct`.
//!
//! `Round` rounds half to even on the Double product `x * 10^digits`, which
//! is why `Round(2.675, 2)` is 2.68 (the product is exactly 267.5) but
//! `Round(1.005, 2)` is 1 (the product is 100.49999999999999). Excel's
//! `ROUND` (`WorksheetFunction.Round`, in [`crate::worksheet`]) rounds half
//! away from zero and corrects for binary error, so it gives 1.01.

use crate::convert::{c_int, number};
use crate::decimal::Decimal;
use crate::error::{VbaError, VbaResult};
use crate::variant::{Currency, Variant};

/// The value a numeric function works on, keeping the types it returns
/// unchanged: Integer for a Boolean or Empty, Double for text.
fn numeric(value: &Variant) -> VbaResult<Variant> {
    Ok(match value.default_value() {
        Variant::Empty => Variant::Integer(0),
        Variant::Boolean(b) => Variant::Integer(if b { -1 } else { 0 }),
        v @ (Variant::Null
        | Variant::Byte(_)
        | Variant::Integer(_)
        | Variant::LongLong(_)
        | Variant::Long(_)
        | Variant::Single(_)
        | Variant::Double(_)
        | Variant::Currency(_)
        | Variant::Decimal(_)
        | Variant::Date(_)) => v,
        other => Variant::Double(number(&other, false)?),
    })
}

/// `Round(x[, digits])`: half to even; `digits` 0 to 22 (error 5 otherwise).
/// The result keeps the type of `x` (Double for text, Integer for a Boolean).
pub fn round(value: &Variant, digits: Option<&Variant>) -> VbaResult<Variant> {
    let digits = match digits.filter(|d| !matches!(d, Variant::Missing)) {
        None => 0,
        Some(d) => c_int(d)?,
    };
    if !(0..=22).contains(&digits) {
        return Err(VbaError::invalid_call());
    }
    let scale = 10f64.powi(i32::from(digits));
    let round_f64 = |x: f64| {
        let product = x * scale;
        if product.is_finite() {
            product.round_ties_even() / scale
        } else {
            x
        }
    };
    Ok(match numeric(value)? {
        Variant::Single(x) => Variant::Single(round_f64(f64::from(x)) as f32),
        Variant::Double(x) => Variant::Double(round_f64(x)),
        Variant::Date(x) => Variant::Date(round_f64(x)),
        Variant::Decimal(d) => Variant::Decimal(d.round(digits as u32)),
        Variant::Currency(Currency(c)) if digits < 4 => {
            let unit = 10i64.pow((4 - digits) as u32);
            let (q, r) = (c.div_euclid(unit), c.rem_euclid(unit));
            let up = r * 2 > unit || (r * 2 == unit && q % 2 != 0);
            Variant::Currency(Currency((q + i64::from(up)) * unit))
        }
        other => other,
    })
}

fn whole(value: &Variant, f: fn(f64) -> f64, exact: fn(Decimal) -> Decimal) -> VbaResult<Variant> {
    Ok(match numeric(value)? {
        Variant::Decimal(d) => Variant::Decimal(exact(d)),
        Variant::Single(x) => Variant::Single(f(f64::from(x)) as f32),
        Variant::Double(x) => Variant::Double(f(x)),
        Variant::Date(x) => Variant::Date(f(x)),
        Variant::Currency(c) => Variant::Currency(Currency::from_f64(f(c.to_f64()))?),
        other => other,
    })
}

/// `Int(x)`: rounds toward minus infinity (`Int(-2.5)` is -3), keeping the type.
pub fn int(value: &Variant) -> VbaResult<Variant> {
    whole(value, f64::floor, Decimal::floor)
}

/// `Fix(x)`: truncates toward zero (`Fix(-2.5)` is -2), keeping the type.
pub fn fix(value: &Variant) -> VbaResult<Variant> {
    whole(value, f64::trunc, Decimal::trunc)
}

/// `Abs(x)`, keeping the type (`Abs(-32768)` of an Integer is error 6).
pub fn abs(value: &Variant) -> VbaResult<Variant> {
    Ok(match numeric(value)? {
        Variant::Integer(n) => Variant::Integer(n.checked_abs().ok_or_else(VbaError::overflow)?),
        Variant::Long(n) => Variant::Long(n.checked_abs().ok_or_else(VbaError::overflow)?),
        Variant::LongLong(n) => Variant::LongLong(n.checked_abs().ok_or_else(VbaError::overflow)?),
        Variant::Single(x) => Variant::Single(x.abs()),
        Variant::Double(x) => Variant::Double(x.abs()),
        Variant::Date(x) => Variant::Date(x.abs()),
        Variant::Decimal(d) => Variant::Decimal(d.abs()),
        Variant::Currency(c) => Variant::Currency(Currency(c.0.checked_abs().ok_or_else(VbaError::overflow)?)),
        other => other,
    })
}

/// `Sgn(x)`: -1, 0 or 1 as an Integer.
pub fn sgn(value: &Variant) -> VbaResult<Variant> {
    let value = numeric(value)?;
    if value.is_null() {
        return Ok(Variant::Null);
    }
    let x = number(&value, false)?;
    Ok(Variant::Integer(if x > 0.0 {
        1
    } else if x < 0.0 {
        -1
    } else {
        0
    }))
}

/// A Double function of a number: Null gives Null; `valid` false is error 5,
/// a result that isn't finite error 6.
fn real(value: &Variant, valid: fn(f64) -> bool, f: fn(f64) -> f64) -> VbaResult<Variant> {
    let value = numeric(value)?;
    if value.is_null() {
        return Ok(Variant::Null);
    }
    let x = number(&value, false)?;
    if !valid(x) {
        return Err(VbaError::invalid_call());
    }
    let y = f(x);
    if y.is_finite() {
        Ok(Variant::Double(y))
    } else {
        Err(VbaError::overflow())
    }
}

/// `Sqr(x)`: error 5 for a negative number.
pub fn sqr(value: &Variant) -> VbaResult<Variant> {
    real(value, |x| x >= 0.0, f64::sqrt)
}

/// `Exp(x)`: error 6 when the result is too large.
pub fn exp(value: &Variant) -> VbaResult<Variant> {
    real(value, |_| true, f64::exp)
}

/// `Log(x)`, the natural logarithm: error 5 unless `x` > 0.
pub fn log(value: &Variant) -> VbaResult<Variant> {
    real(value, |x| x > 0.0, f64::ln)
}

/// `Atn(x)`.
pub fn atn(value: &Variant) -> VbaResult<Variant> {
    real(value, |_| true, f64::atan)
}

/// `Sin(x)`.
pub fn sin(value: &Variant) -> VbaResult<Variant> {
    real(value, |_| true, f64::sin)
}

/// `Cos(x)`.
pub fn cos(value: &Variant) -> VbaResult<Variant> {
    real(value, |_| true, f64::cos)
}

/// `Tan(x)`.
pub fn tan(value: &Variant) -> VbaResult<Variant> {
    real(value, |_| true, f64::tan)
}

// VBA's random-number generator: a 24-bit linear congruential generator.
// Its starting seed is VBA's, so without `Randomize` the sequence is VBA's
// (0.7055475, 0.533424, …). One per thread: a converted function runs on one
// thread from start to end, so calculations running at the same time each
// get their own sequence (`Rnd(-1)` then `Rnd` gives the same numbers in
// each), where one shared generator would interleave them.
thread_local! {
    static RND_SEED: std::cell::Cell<u32> = const { std::cell::Cell::new(0x0005_0000) };
}

fn with_seed<T>(f: impl FnOnce(&mut u32) -> T) -> T {
    RND_SEED.with(|cell| {
        let mut seed = cell.get();
        let result = f(&mut seed);
        cell.set(seed);
        result
    })
}

fn step(seed: u32) -> u32 {
    (seed.wrapping_mul(0x43FD_43FD).wrapping_add(0x00C3_9EC3)) & 0x00FF_FFFF
}

/// `Rnd[(x)]`, a Single in [0, 1): the next number; `Rnd(0)` the last one
/// again; `Rnd(x < 0)` a number fixed by `x` (the seed becomes `x`'s bits).
pub fn rnd(x: Option<&Variant>) -> VbaResult<Variant> {
    let x = match x.filter(|v| !matches!(v, Variant::Missing)) {
        None => 1.0,
        Some(v) => number(&numeric(v)?, false)?,
    };
    let value = with_seed(|seed| {
        if x < 0.0 {
            let bits = (x as f32).to_bits();
            *seed = step((bits.wrapping_add(bits >> 24)) & 0x00FF_FFFF);
        } else if x > 0.0 {
            *seed = step(*seed);
        }
        *seed
    });
    Ok(Variant::Single(value as f32 / 16_777_216.0))
}

/// `Randomize [n]`: mixes `n` (or the time, when left out) into the seed.
pub fn randomize(n: Option<&Variant>) -> VbaResult<Variant> {
    let n = match n.filter(|v| !matches!(v, Variant::Missing)) {
        Some(v) => number(&numeric(v)?, false)?,
        None => match crate::dates::timer() {
            Variant::Single(t) => f64::from(t),
            _ => 0.0,
        },
    };
    let high = (n.to_bits() >> 32) as u32;
    let mixed = ((high ^ (high >> 16)) & 0xFFFF) << 8;
    with_seed(|seed| *seed = (*seed & 0xFF00_00FF) | mixed);
    Ok(Variant::Empty)
}

/// `Hex(x)`: the number in hexadecimal, as VBA's 64-bit Office writes it.
/// A negative number is in two's complement at the width of its type: 16
/// bits for an Integer or Boolean (`Hex(-1)` of the literal is "FFFF"), 32
/// bits for a Long, and 64 bits (a LongLong) for any other type, a Double,
/// text or a Date rounded half to even (`Hex(-1#)` is "FFFFFFFFFFFFFFFF").
/// Null gives Null, Empty "0"; beyond a LongLong is error 6.
pub fn hex(value: &Variant) -> VbaResult<Variant> {
    radix(value, 16)
}

/// `Oct(x)`: the number in octal, with the widths of [`hex`].
pub fn oct(value: &Variant) -> VbaResult<Variant> {
    radix(value, 8)
}

fn radix(value: &Variant, base: u32) -> VbaResult<Variant> {
    let bits: u64 = match value.default_value() {
        Variant::Null => return Ok(Variant::Null),
        Variant::Empty => 0,
        Variant::Boolean(b) => u64::from(if b { 0xFFFF_u16 } else { 0 }),
        Variant::Byte(n) => u64::from(n),
        Variant::Integer(n) => u64::from(n as u16),
        Variant::Long(n) => u64::from(n as u32),
        Variant::LongLong(n) => n as u64,
        other => {
            let x = number(&other, false)?.round_ties_even();
            if x.is_nan() || !(-9_223_372_036_854_775_808.0..9_223_372_036_854_775_808.0).contains(&x) {
                return Err(VbaError::overflow());
            }
            x as i64 as u64
        }
    };
    let text = if base == 16 { format!("{bits:X}") } else { format!("{bits:o}") };
    Ok(Variant::from(text.as_str()))
}

/// `RGB(red, green, blue)`: a part above 255 is 255; a negative one is error 5.
pub fn rgb(red: &Variant, green: &Variant, blue: &Variant) -> VbaResult<Variant> {
    let mut colour = 0;
    for part in [blue, green, red] {
        let part = i32::from(crate::convert::c_int(part)?);
        if part < 0 {
            return Err(VbaError::invalid_call());
        }
        colour = colour * 256 + part.min(255);
    }
    Ok(Variant::Long(colour))
}

/// `QBColor(n)`: one of QuickBASIC's 16 colours; error 5 for another number.
pub fn qb_color(number: &Variant) -> VbaResult<Variant> {
    const COLOURS: [i32; 16] = [
        0, 0x80_0000, 0x8000, 0x80_8000, 0x80, 0x80_0080, 0x8080, 0xC0_C0C0, 0x80_8080, 0xFF_0000, 0xFF00, 0xFF_FF00, 0xFF,
        0xFF_00FF, 0xFFFF, 0xFF_FFFF,
    ];
    let n = usize::try_from(crate::convert::c_int(number)?).ok();
    n.and_then(|n| COLOURS.get(n)).map(|c| Variant::Long(*c)).ok_or_else(VbaError::invalid_call)
}

#[cfg(test)]
mod tests {
    use super::*;

    fn r(x: f64, d: i16) -> VbaResult<Variant> {
        round(&Variant::Double(x), Some(&Variant::Integer(d)))
    }

    #[test]
    fn round_is_half_even_on_the_product() {
        assert_eq!(r(2.675, 2), Ok(Variant::Double(2.68)));
        assert_eq!(r(1.005, 2), Ok(Variant::Double(1.0)));
        assert_eq!(r(0.125, 2), Ok(Variant::Double(0.12)));
        assert_eq!(r(0.35, 1), Ok(Variant::Double(0.4)));
        assert_eq!(r(1.0, -1), Err(VbaError::invalid_call()));
        assert_eq!(round(&Variant::Boolean(true), None), Ok(Variant::Integer(-1)));
        let c = Variant::Currency(Currency(1250)); // 0.125
        assert_eq!(round(&c, Some(&Variant::Integer(2))), Ok(Variant::Currency(Currency(1200))));
    }

    #[test]
    fn rnd_follows_vbas_generator() {
        // Rnd(-1) always gives the same number in VBA.
        let first = rnd(Some(&Variant::Integer(-1)));
        assert_eq!(first, Ok(Variant::Single(0.224_007_01)));
        assert_eq!(rnd(Some(&Variant::Integer(0))), first);
    }

    #[test]
    fn int_and_fix() {
        assert_eq!(int(&Variant::Double(-2.5)), Ok(Variant::Double(-3.0)));
        assert_eq!(fix(&Variant::Double(-2.5)), Ok(Variant::Double(-2.0)));
        assert_eq!(int(&Variant::Empty), Ok(Variant::Integer(0)));
        assert_eq!(int(&"-2.5".into()), Ok(Variant::Double(-3.0)));
    }

    #[test]
    fn hex_and_oct_widths() {
        let h = |v: Variant| hex(&v);
        assert_eq!(h(Variant::Integer(-1)), Ok(Variant::from("FFFF")));
        assert_eq!(h(Variant::Long(-1)), Ok(Variant::from("FFFFFFFF")));
        assert_eq!(h(Variant::Double(-1.0)), Ok(Variant::from("FFFFFFFFFFFFFFFF")));
        assert_eq!(h(Variant::Double(2.5)), Ok(Variant::from("2")));
        assert_eq!(h(Variant::Double(4_294_967_296.0)), Ok(Variant::from("100000000")));
        assert_eq!(h(Variant::Double(-2_147_483_649.0)), Ok(Variant::from("FFFFFFFF7FFFFFFF")));
        assert_eq!(h(Variant::Boolean(true)), Ok(Variant::from("FFFF")));
        assert_eq!(h(Variant::Empty), Ok(Variant::from("0")));
        assert_eq!(hex(&Variant::Null), Ok(Variant::Null));
        assert_eq!(h(Variant::Double(1e19)), Err(VbaError::overflow()));
        assert_eq!(h("abc".into()), Err(VbaError::type_mismatch()));
        assert_eq!(oct(&Variant::Integer(-1)), Ok(Variant::from("177777")));
        assert_eq!(oct(&Variant::Double(8.0)), Ok(Variant::from("10")));
    }
}
