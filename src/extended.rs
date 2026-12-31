// SPDX-FileCopyrightText: Copyright (c) 2026 Codcel
// SPDX-License-Identifier: MIT OR Apache-2.0
//
// This file is part of Codcel (https://codcel.io).
// See LICENSE-MIT and LICENSE-APACHE in the project root.

//! A floating-point number with 64 bits of precision, as the floating-point unit VBA works in has them. Rust has no
//! such type. Every operation is rounded half to even.

use std::cmp::Ordering;

/// `±digits × 2^exponent`, whose highest bit is set unless it is 0.
#[derive(Debug, Clone, Copy, PartialEq)]
pub(crate) struct Extended {
    negative: bool,
    digits: u64,
    exponent: i32,
}

/// The exponents past which the unit has no numbers. (Its smallest ones have fewer digits, which isn't followed.)
const LARGEST: i32 = 16_383 - 63;
const SMALLEST: i32 = -16_445;

/// `digits` without its lowest `bits`, rounded half to even; `more` says that something below them isn't 0.
fn rounded_off(digits: u128, bits: u32, more: bool) -> u128 {
    match bits {
        0 => digits,
        129.. => 0,
        _ => {
            let kept = if bits == 128 { 0 } else { digits >> bits };
            let rest = digits - if bits == 128 { 0 } else { kept << bits };
            let half = 1u128 << (bits - 1);
            let is_up = match rest.cmp(&half) {
                Ordering::Greater => true,
                Ordering::Equal => more || kept & 1 == 1,
                Ordering::Less => false,
            };
            kept + u128::from(is_up)
        }
    }
}

impl Extended {
    pub(crate) const ZERO: Extended = Extended { negative: false, digits: 0, exponent: 0 };

    /// None where it is too large.
    fn of(negative: bool, digits: u128, exponent: i32, more: bool) -> Option<Extended> {
        if digits == 0 {
            return Some(Extended::ZERO);
        }
        let used = 128 - digits.leading_zeros();
        let (mut kept, mut exponent) = if used > 64 {
            (rounded_off(digits, used - 64, more), exponent + (used - 64) as i32)
        } else {
            (digits << (64 - used), exponent - (64 - used) as i32)
        };
        if kept >> 64 != 0 {
            (kept, exponent) = (kept >> 1, exponent + 1);
        }
        match exponent {
            _ if exponent > LARGEST => None,
            _ if exponent < SMALLEST => Some(Extended::ZERO),
            _ => Some(Extended { negative, digits: kept as u64, exponent }),
        }
    }

    /// Exactly; None for an infinity and for what isn't a number.
    pub(crate) fn from_f64(x: f64) -> Option<Extended> {
        if !x.is_finite() {
            return None;
        }
        let bits = x.to_bits();
        let (power, fraction) = ((bits >> 52 & 0x7ff) as i32, bits & ((1 << 52) - 1));
        let digits = if power == 0 { fraction } else { fraction | 1 << 52 };
        Extended::of(x < 0.0, u128::from(digits), power.max(1) - 1075, false)
    }

    /// Exactly.
    pub(crate) fn from_i64(n: i64) -> Extended {
        Extended::of(n < 0, u128::from(n.unsigned_abs()), 0, false).unwrap_or(Extended::ZERO)
    }

    pub(crate) fn is_zero(self) -> bool {
        self.digits == 0
    }

    pub(crate) fn negated(self) -> Extended {
        Extended { negative: !self.negative && self.digits != 0, ..self }
    }

    pub(crate) fn abs(self) -> Extended {
        Extended { negative: false, ..self }
    }

    pub(crate) fn plus(self, other: Extended) -> Option<Extended> {
        if self.is_zero() || other.is_zero() {
            return Some(if self.is_zero() { other } else { self });
        }
        let (large, small) = if (self.exponent, self.digits) >= (other.exponent, other.digits) { (self, other) } else { (other, self) };
        let apart = (large.exponent - small.exponent) as u32;
        // 62 more bits than there are digits: what is below them only says which way to round.
        let (a, b) = (u128::from(large.digits) << 62, u128::from(small.digits) << 62);
        let (b, below) = if apart >= 126 { (0, true) } else { (b >> apart, apart > 62 && b & ((1 << apart) - 1) != 0) };
        let exponent = large.exponent - 62;
        if large.negative == small.negative {
            Extended::of(large.negative, a + b, exponent, below)
        } else {
            Extended::of(large.negative, a - b - u128::from(below), exponent, below)
        }
    }

    pub(crate) fn minus(self, other: Extended) -> Option<Extended> {
        self.plus(other.negated())
    }

    pub(crate) fn times(self, other: Extended) -> Option<Extended> {
        let digits = u128::from(self.digits) * u128::from(other.digits);
        Extended::of(self.negative != other.negative, digits, self.exponent + other.exponent, false)
    }

    /// `other` isn't 0.
    pub(crate) fn over(self, other: Extended) -> Option<Extended> {
        let (a, b) = (u128::from(self.digits) << 64, u128::from(other.digits));
        let (first, rest) = (a / b, a % b);
        // Two more bits, so that the rest is below half of the last.
        let (more, rest) = ((rest << 2) / b, (rest << 2) % b);
        let digits = first << 2 | more;
        Extended::of(self.negative != other.negative, digits, self.exponent - other.exponent - 66, rest != 0)
    }

    /// The number with `precision` bits, of which the lowest isn't below `2^least`: its digits and exponent.
    fn with_precision(self, precision: u32, least: i32) -> (u64, i32) {
        let cut = (64 - precision as i32).max(least - self.exponent);
        let digits = rounded_off(u128::from(self.digits), cut.clamp(0, 129) as u32, false) as u64;
        (digits, self.exponent + cut)
    }

    /// The nearest Double; None where it is too large.
    pub(crate) fn to_f64(self) -> Option<f64> {
        let (digits, exponent) = self.with_precision(53, -1074);
        if digits == 0 {
            return Some(0.0);
        }
        // `digits` has at most 53 bits, and both factors are exact.
        let scaled = if exponent < -1000 {
            digits as f64 * 2f64.powi(-1000) * 2f64.powi(exponent + 1000)
        } else if exponent > 971 {
            return None;
        } else {
            digits as f64 * 2f64.powi(exponent)
        };
        Some(if self.negative { -scaled } else { scaled }).filter(|x| x.is_finite())
    }

    /// The nearest Single; None where it is too large.
    pub(crate) fn to_f32(self) -> Option<f32> {
        let (digits, exponent) = self.with_precision(24, -149);
        if digits == 0 {
            return Some(0.0);
        }
        let near = if exponent > 128 { return None } else { digits as f64 * 2f64.powi(exponent) };
        Some(if self.negative { -near } else { near } as f32).filter(|x| x.is_finite())
    }

    /// The digits above the point, and whether what is below it is nothing, less than half, half or more.
    fn split(self) -> (u64, Option<Ordering>) {
        match self.exponent {
            0.. => (self.digits, None),
            -63..=-1 => {
                let bits = -self.exponent as u32;
                let (whole, rest) = (self.digits >> bits, self.digits & ((1 << bits) - 1));
                (whole, (rest != 0).then(|| rest.cmp(&(1 << (bits - 1)))))
            }
            -64 => (0, (self.digits != 0).then(|| self.digits.cmp(&(1 << 63)))),
            _ => (0, (self.digits != 0).then_some(Ordering::Less)),
        }
    }

    /// A whole number instead of it, `up` from the digits above the point when it has others.
    fn whole(self, up: impl Fn(u64, Ordering) -> bool) -> Extended {
        let (whole, rest) = self.split();
        let Some(rest) = rest else { return self };
        let digits = u128::from(whole) + u128::from(up(whole, rest));
        Extended::of(self.negative, digits, 0, false).unwrap_or(Extended::ZERO)
    }

    pub(crate) fn trunc(self) -> Extended {
        self.whole(|_, _| false)
    }

    pub(crate) fn floor(self) -> Extended {
        self.whole(|_, _| self.negative)
    }

    /// The nearest whole number, halves to even.
    pub(crate) fn round(self) -> Extended {
        self.whole(|whole, rest| rest == Ordering::Greater || rest == Ordering::Equal && whole & 1 == 1)
    }

    /// The nearest whole number, if it is one of these.
    pub(crate) fn to_i64(self) -> Option<i64> {
        let round = self.round();
        if round.is_zero() {
            return Some(0);
        }
        let digits = if round.exponent > 0 { return None } else { round.digits >> -round.exponent };
        i64::try_from(if round.negative { -i128::from(digits) } else { i128::from(digits) }).ok()
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn e(x: f64) -> Extended {
        Extended::from_f64(x).unwrap()
    }

    #[test]
    fn doubles_and_singles_come_back() {
        for x in [0.0, 1.0, -1.5, 0.1, 1e308, f64::MAX, f64::MIN_POSITIVE, 5e-324, -3.3e-310, 123_456_789.123] {
            assert_eq!(e(x).to_f64(), Some(x));
        }
        for x in [0.1f32, f32::MAX, 1e-45, -2.5e-40, 16_777_217.0] {
            assert_eq!(e(f64::from(x)).to_f32(), Some(x));
        }
        // Below half of the smallest there is nothing.
        assert_eq!(e(1e-46).to_f32(), Some(0.0));
        assert_eq!(e(1e39).to_f32(), None);
        assert_eq!(e(f64::MAX).times(e(2.0)).unwrap().to_f64(), None);
        assert_eq!(e(f64::MAX).times(e(10.0)).unwrap().over(e(10.0)).unwrap().to_f64(), Some(f64::MAX));
    }

    /// What VBA gives for expressions of Doubles (measured in 64-bit Excel).
    #[test]
    fn results_are_vbas() {
        let shown = |x: Option<Extended>| x.unwrap().to_f64().unwrap();
        assert_eq!(shown(e(120.0).times(e(0.825)).unwrap().minus(e(99.0))), -5.329_070_518_200_751e-15);
        assert_eq!(shown(e(1.0).plus(e(1e-17)).unwrap().minus(e(1.0))), 9.974_659_986_866_641e-18);
        assert_eq!(shown(e(1.0).plus(e(5e-20)).unwrap().minus(e(1.0))), 0.0);
        assert_eq!(shown(e(1.0).plus(e(6e-20)).unwrap().minus(e(1.0))), 1.084_202_172_485_504_4e-19);
        assert_eq!(shown(e(1.0).over(e(3.0)).unwrap().times(e(3.0)).unwrap().minus(e(1.0))), 0.0);
        assert_eq!(shown(e(120.0).over(e(0.7)).unwrap().times(e(0.7)).unwrap().minus(e(120.0))), -6.938_893_903_907_228e-18);
        for (r, n, whole) in [(0.425, 140.0, 59), (0.94, 25.0, 23), (0.05, 330.0, 17), (0.34, 25.0, 9), (0.684, 375.0, 257)] {
            assert_eq!(e(r).times(e(n)).unwrap().to_i64(), Some(whole), "{r} * {n}");
        }
        assert_eq!(e(120.0).times(e(0.825)).unwrap().floor().to_f64(), Some(98.0));
    }

    #[test]
    fn whole_numbers_are_rounded_as_doubles_are() {
        for x in [0.0, 0.4, 0.5, 0.6, 1.0, 1.5, 2.5, -0.5, -1.5, -2.4, -2.6, 1e18, 4_503_599_627_370_497.5, -7.0, 1e-30] {
            assert_eq!(e(x).floor().to_f64(), Some(x.floor()), "{x}");
            assert_eq!(e(x).trunc().to_f64(), Some(x.trunc()), "{x}");
            assert_eq!(e(x).round().to_f64(), Some(x.round_ties_even()), "{x}");
        }
        assert_eq!(Extended::from_i64(i64::MIN).to_i64(), Some(i64::MIN));
        assert_eq!(Extended::from_i64(i64::MAX).to_i64(), Some(i64::MAX));
        assert_eq!(e(9.3e18).to_i64(), None);
    }

    /// Sums, products and quotients with few enough digits are exact, so those of whole numbers can be compared.
    #[test]
    fn operations_agree_with_whole_numbers() {
        let mut seed = 12_345u64;
        let mut next = || {
            seed ^= seed << 13;
            seed ^= seed >> 7;
            seed ^= seed << 17;
            seed
        };
        for _ in 0..20_000 {
            let (a, b) = ((next() >> 2) as i64 - (1 << 61), (next() >> (3 + next() % 50)) as i64 - 77);
            let (x, y) = (Extended::from_i64(a), Extended::from_i64(b));
            assert_eq!(x.plus(y).unwrap().to_i64(), Some(a + b));
            assert_eq!(x.minus(y).unwrap().to_i64(), Some(a - b));
            let (small, factor) = (a >> 32, b >> 32);
            assert_eq!(Extended::from_i64(small).times(Extended::from_i64(factor)).unwrap().to_i64(), Some(small * factor));
            if factor != 0 {
                assert_eq!(Extended::from_i64(small * factor).over(Extended::from_i64(factor)).unwrap().to_i64(), Some(small));
            }
        }
    }
}
