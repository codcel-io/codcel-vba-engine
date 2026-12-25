//! VBA's `Decimal`, the subtype `CDec` makes: a whole number of up to 96 bits
//! (79,228,162,514,264,337,593,543,950,335) with 0 to 28 decimals.
//!
//! `+ - * /` with a Decimal give a Decimal, whatever the other operand is, a
//! Double or a Date too. A result with more digits than fit loses decimals,
//! rounded half to even; one whose whole part doesn't fit is error 6. Checked
//! against Excel in `codcel-tests/vba/semantics/decimal`.

use crate::regional::Locales;
use crate::error::{VbaError, VbaResult};
use crate::text;
use crate::variant::Variant;
use std::cmp::Ordering;

/// The largest whole number, 2^96 - 1.
const MAX: u128 = (1 << 96) - 1;
/// The most decimals.
const MAX_SCALE: i32 = 28;

/// A Decimal. Kept without trailing zeros, which VBA never shows.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub struct Decimal {
    negative: bool,
    digits: u128,
    scale: u8,
}

/// A whole number of 256 bits, for products and for operands brought to the
/// same number of decimals: 32 bits each, lowest first.
#[derive(Clone, Copy, PartialEq, Eq)]
struct Wide([u32; 8]);

impl Wide {
    fn new(n: u128) -> Wide {
        Wide([n as u32, (n >> 32) as u32, (n >> 64) as u32, (n >> 96) as u32, 0, 0, 0, 0])
    }

    /// `self * n`. The callers' values are below 2^190, so nothing is lost.
    fn times(self, n: u32) -> Wide {
        let mut out = self.0;
        let mut carry = 0u64;
        for part in &mut out {
            let product = u64::from(*part) * u64::from(n) + carry;
            *part = product as u32;
            carry = product >> 32;
        }
        Wide(out)
    }

    fn times_power_of_ten(self, power: i32) -> Wide {
        (0..power).fold(self, |n, _| n.times(10))
    }

    fn plus(self, other: Wide) -> Wide {
        let mut out = self.0;
        let mut carry = 0u64;
        for (part, b) in out.iter_mut().zip(other.0) {
            let sum = u64::from(*part) + u64::from(b) + carry;
            *part = sum as u32;
            carry = sum >> 32;
        }
        Wide(out)
    }

    /// `self - other`, which must not be larger.
    fn minus(self, other: Wide) -> Wide {
        let mut out = self.0;
        let mut borrow = 0i64;
        for (part, b) in out.iter_mut().zip(other.0) {
            let difference = i64::from(*part) - i64::from(b) - borrow;
            *part = difference as u32;
            borrow = i64::from(difference < 0);
        }
        Wide(out)
    }

    fn product(a: u128, b: u128) -> Wide {
        (0..3).fold(Wide([0; 8]), |sum, i| {
            let mut row = Wide::new(a).times((b >> (32 * i)) as u32);
            row.0.rotate_right(i);
            sum.plus(row)
        })
    }

    /// `(self / 10, self % 10)`.
    fn without_last_digit(self) -> (Wide, u32) {
        let mut out = self.0;
        let mut rest = 0u64;
        for part in out.iter_mut().rev() {
            let n = (rest << 32) | u64::from(*part);
            *part = (n / 10) as u32;
            rest = n % 10;
        }
        (Wide(out), rest as u32)
    }

    fn cmp(&self, other: &Wide) -> Ordering {
        self.0.iter().rev().cmp(other.0.iter().rev())
    }

    /// The number, when it fits in a Decimal.
    fn fits(&self) -> Option<u128> {
        let [a, b, c, rest @ ..] = self.0;
        (rest == [0; 5]).then(|| u128::from(a) | (u128::from(b) << 32) | (u128::from(c) << 64))
    }
}

impl Decimal {
    pub const ZERO: Decimal = Decimal { negative: false, digits: 0, scale: 0 };

    /// `digits` with `scale` decimals (which `digits` has room for), without
    /// its trailing zeros.
    fn new(negative: bool, mut digits: u128, mut scale: i32) -> Decimal {
        while scale > 0 && digits.is_multiple_of(10) {
            digits /= 10;
            scale -= 1;
        }
        Decimal { negative: negative && digits != 0, digits, scale: scale as u8 }
    }

    /// `digits` with `scale` decimals (more than 28 or below 0 too), with as
    /// many decimals as fit, rounded half to even: error 6 when it is too big.
    fn rounded(negative: bool, mut digits: Wide, mut scale: i32) -> VbaResult<Decimal> {
        // Leaves nothing to round: at most 28 digits are added before it's too big.
        while scale < 0 {
            if digits.fits().is_none() {
                return Err(VbaError::overflow());
            }
            digits = digits.times(10);
            scale += 1;
            if digits.fits() == Some(0) {
                return Ok(Decimal::ZERO);
            }
        }
        let (mut last, mut sticky) = (0, false);
        loop {
            while scale > MAX_SCALE || digits.fits().is_none() {
                if scale == 0 {
                    return Err(VbaError::overflow());
                }
                sticky |= last != 0;
                (digits, last) = digits.without_last_digit();
                scale -= 1;
            }
            let whole = digits.fits().unwrap_or(0);
            let up = last > 5 || (last == 5 && (sticky || whole % 2 == 1));
            if !up {
                return Ok(Decimal::new(negative, whole, scale));
            }
            // One more can be one too many digits again.
            digits = digits.plus(Wide::new(1));
            (last, sticky) = (0, false);
        }
    }

    pub fn from_i64(n: i64) -> Decimal {
        Decimal { negative: n < 0, digits: u128::from(n.unsigned_abs()), scale: 0 }
    }

    /// A Double, as its 15 significant digits (`CDec(1 / 3)` is
    /// 0.333333333333333).
    pub fn from_f64(x: f64) -> VbaResult<Decimal> {
        Decimal::from_number_text(&format!("{x:.14e}"))
    }

    /// A Single, as its 7 significant digits.
    pub fn from_f32(x: f32) -> VbaResult<Decimal> {
        Decimal::from_number_text(&format!("{x:.6e}"))
    }

    /// `-1234.5e-6`: error 13 for anything else, error 6 when it is too big.
    fn from_number_text(text: &str) -> VbaResult<Decimal> {
        let (mantissa, exponent) = text.split_once('e').unwrap_or((text, "0"));
        let exponent: i32 = exponent.parse().map_err(|_| VbaError::type_mismatch())?;
        let (negative, mantissa) = mantissa.strip_prefix('-').map_or((false, mantissa), |rest| (true, rest));
        let (int, fraction) = mantissa.split_once('.').unwrap_or((mantissa, ""));
        if !int.bytes().chain(fraction.bytes()).all(|b| b.is_ascii_digit()) {
            return Err(VbaError::type_mismatch());
        }
        // 40 digits decide the result; of the rest, whether any isn't 0 does.
        let all = || int.bytes().chain(fraction.bytes()).skip_while(|b| *b == b'0');
        let count = all().count() as i32;
        let mut digits = all().take(40).fold(Wide::new(0), |n, b| n.times(10).plus(Wide::new(u128::from(b - b'0'))));
        let mut scale = (fraction.len() as i32 - (count - 40).max(0)).saturating_sub(exponent);
        if all().skip(40).any(|b| b != b'0') {
            digits = digits.times(10).plus(Wide::new(1));
            scale = scale.saturating_add(1);
        }
        // Far too small, or 0 whatever its exponent.
        if count == 0 || scale > 80 {
            return Ok(Decimal::ZERO);
        }
        Decimal::rounded(negative, digits, scale)
    }

    /// `CDec(x)`: error 13 for text that isn't a number and for an error value.
    pub fn of(value: &Variant) -> VbaResult<Decimal> {
        let value = &value.default_value();
        match value {
            Variant::Decimal(d) => Ok(*d),
            Variant::LongLong(n) => Ok(Decimal::from_i64(*n)),
            Variant::Currency(c) => Ok(Decimal::new(c.0 < 0, u128::from(c.0.unsigned_abs()), 4)),
            Variant::Single(x) => Decimal::from_f32(*x),
            Variant::String(s) => {
                let text = text::number_text(&s.to_string_lossy(), &Locales::current().vba);
                Decimal::from_number_text(&text.ok_or_else(VbaError::type_mismatch)?)
            }
            other => Decimal::from_f64(crate::convert::number(other, false)?),
        }
    }

    /// The nearest Double.
    pub fn to_f64(self) -> f64 {
        let x = if self.digits < 1 << 53 && self.scale <= 22 {
            self.digits as f64 / 10f64.powi(i32::from(self.scale))
        } else {
            return self.to_string().parse().unwrap_or(0.0);
        };
        if self.negative { -x } else { x }
    }

    pub fn negated(self) -> Decimal {
        Decimal { negative: !self.negative && self.digits != 0, ..self }
    }

    pub fn abs(self) -> Decimal {
        Decimal { negative: false, ..self }
    }

    /// Both numbers' digits with the same number of decimals, and how many.
    fn aligned(self, other: Decimal) -> (Wide, Wide, i32) {
        let (a, b) = (i32::from(self.scale), i32::from(other.scale));
        let scale = a.max(b);
        (Wide::new(self.digits).times_power_of_ten(scale - a), Wide::new(other.digits).times_power_of_ten(scale - b), scale)
    }

    pub fn plus(self, other: Decimal) -> VbaResult<Decimal> {
        let (a, b, scale) = self.aligned(other);
        if self.negative == other.negative {
            return Decimal::rounded(self.negative, a.plus(b), scale);
        }
        match a.cmp(&b) {
            Ordering::Less => Decimal::rounded(other.negative, b.minus(a), scale),
            _ => Decimal::rounded(self.negative, a.minus(b), scale),
        }
    }

    pub fn minus(self, other: Decimal) -> VbaResult<Decimal> {
        self.plus(other.negated())
    }

    pub fn times(self, other: Decimal) -> VbaResult<Decimal> {
        let scale = i32::from(self.scale) + i32::from(other.scale);
        Decimal::rounded(self.negative != other.negative, Wide::product(self.digits, other.digits), scale)
    }

    /// Error 11 dividing by zero, `0 / 0` too.
    pub fn over(self, other: Decimal) -> VbaResult<Decimal> {
        if other.digits == 0 {
            return Err(VbaError::division_by_zero());
        }
        // Long division: one more decimal while there is a remainder and room.
        let (mut quotient, mut rest) = (self.digits / other.digits, self.digits % other.digits);
        let mut scale = i32::from(self.scale) - i32::from(other.scale);
        while scale < 0 || (rest != 0 && scale < MAX_SCALE) {
            let next = quotient * 10 + rest * 10 / other.digits;
            if next > MAX {
                if scale < 0 {
                    return Err(VbaError::overflow());
                }
                break;
            }
            quotient = next;
            rest = rest * 10 % other.digits;
            scale += 1;
        }
        let up = match (rest * 2).cmp(&other.digits) {
            Ordering::Less => false,
            Ordering::Equal => quotient % 2 == 1,
            Ordering::Greater => true,
        };
        Decimal::rounded(self.negative != other.negative, Wide::new(quotient + u128::from(up)), scale)
    }

    /// `Round(x, decimals)`: half to even.
    pub fn round(self, decimals: u32) -> Decimal {
        let drop = u32::from(self.scale).saturating_sub(decimals);
        if drop == 0 {
            return self;
        }
        let unit = 10u128.pow(drop);
        let (whole, rest) = (self.digits / unit, self.digits % unit);
        let up = rest * 2 > unit || (rest * 2 == unit && whole % 2 == 1);
        Decimal::new(self.negative, whole + u128::from(up), i32::from(self.scale) - drop as i32)
    }

    /// `Fix(x)`: toward zero.
    pub fn trunc(self) -> Decimal {
        Decimal::new(self.negative, self.digits / 10u128.pow(u32::from(self.scale)), 0)
    }

    /// `Int(x)`: down.
    pub fn floor(self) -> Decimal {
        let whole = self.trunc();
        // One with decimals is below 10^28, so 1 more fits.
        let down = u128::from(self.negative && self.scale > 0);
        Decimal::new(self.negative, whole.digits + down, 0)
    }

    /// `x * 10^decimals` as a whole number, rounded half to even: error 6 when
    /// it doesn't fit in 64 bits (`CLngLng`, and `CCur` with 4).
    pub fn to_i64(self, decimals: u32) -> VbaResult<i64> {
        let rounded = self.round(decimals);
        let n = Wide::new(rounded.digits).times_power_of_ten(decimals as i32 - i32::from(rounded.scale)).fits();
        let n = n.and_then(|n| i128::try_from(n).ok()).ok_or_else(VbaError::overflow)?;
        i64::try_from(if self.negative { -n } else { n }).map_err(|_| VbaError::overflow())
    }
}

impl PartialOrd for Decimal {
    fn partial_cmp(&self, other: &Decimal) -> Option<Ordering> {
        Some(Ord::cmp(self, other))
    }
}

impl Ord for Decimal {
    fn cmp(&self, other: &Decimal) -> Ordering {
        let (a, b, _) = self.aligned(*other);
        match (self.negative, other.negative) {
            (false, false) => a.cmp(&b),
            (true, true) => b.cmp(&a),
            (true, false) => Ordering::Less,
            (false, true) => Ordering::Greater,
        }
    }
}

/// All its digits, with `.`: `CStr` puts in the locale's separator.
impl std::fmt::Display for Decimal {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        let scale = usize::from(self.scale);
        let digits = format!("{:0>width$}", self.digits, width = scale + 1);
        let (int, fraction) = digits.split_at(digits.len() - scale);
        let (sign, point) = (if self.negative { "-" } else { "" }, if scale > 0 { "." } else { "" });
        write!(f, "{sign}{int}{point}{fraction}")
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn d(text: &str) -> Decimal {
        Decimal::from_number_text(text).unwrap()
    }

    const LARGEST: &str = "79228162514264337593543950335";

    #[test]
    fn text_is_rounded_half_to_even_to_what_fits() {
        for (text, shown) in [
            ("1.500", "1.5"),
            ("-0", "0"),
            (LARGEST, LARGEST),
            ("1.5e-3", "0.0015"),
            ("0.00000000000000000000000000005", "0"),
            ("0.00000000000000000000000000015", "0.0000000000000000000000000002"),
            ("0.000000000000000000000000000050000000000000000000000000000000000000000001", "0.0000000000000000000000000001"),
            ("1.23456789012345678901234567890", "1.2345678901234567890123456789"),
            ("0e999", "0"),
            ("1e-999999", "0"),
        ] {
            assert_eq!(d(text).to_string(), shown, "{text}");
        }
        for text in ["79228162514264337593543950336", "79228162514264337593543950335.5", "1e29", "1e999999"] {
            assert_eq!(Decimal::from_number_text(text), Err(VbaError::overflow()), "{text}");
        }
    }

    #[test]
    fn arithmetic_is_exact_or_rounded_half_to_even() {
        let max = d(LARGEST);
        assert_eq!(d("0.1").plus(d("0.2")), Ok(d("0.3")));
        assert_eq!(max.plus(d("0.1")), Ok(max));
        assert_eq!(max.plus(d("0.5")), Err(VbaError::overflow()));
        assert_eq!(max.minus(max), Ok(Decimal::ZERO));
        assert_eq!(d("1.5").minus(d("4")), Ok(d("-2.5")));
        assert_eq!(max.times(d("0.1")), Ok(d("7922816251426433759354395033.5")));
        assert_eq!(max.times(max), Err(VbaError::overflow()));
        assert_eq!(d("4294967296.5").times(d("-1844674407370955161")), Ok(d("-7922816252348770960462892236.5")));
        assert_eq!(d("2").over(d("3")), Ok(d("0.6666666666666666666666666667")));
        assert_eq!(max.over(d("0.1")), Err(VbaError::overflow()));
        assert_eq!(max.over(max), Ok(d("1")));
        assert_eq!(d("0").over(d("0")), Err(VbaError::division_by_zero()));
    }

    #[test]
    fn rounding_and_order() {
        assert_eq!(d("2.125").round(2), d("2.12"));
        assert_eq!(d("-2.5").floor(), d("-3"));
        assert_eq!(d("-2.5").trunc(), d("-2"));
        assert_eq!(d("1.00005").to_i64(4), Ok(10_000));
        assert_eq!(d("9223372036854775807").to_i64(0), Ok(i64::MAX));
        assert_eq!(d("-9223372036854775808").to_i64(0), Ok(i64::MIN));
        assert_eq!(d(LARGEST).to_i64(4), Err(VbaError::overflow()));
        assert!(d("-2") < d("-1.9999999999999999999999999999"));
        assert!(d(LARGEST) > d("0.0000000000000000000000000001"));
    }
}
