//! VBA's financial functions: `Pmt`, `PV`, `FV`, `NPer`, `Rate`, `IPmt`,
//! `PPmt`, `NPV`, `IRR`, `MIRR`, `DDB`, `SLN`, `SYD`.
//!
//! The arithmetic is the calculation engine's (the same as Excel's `PMT` and
//! the others). What VBA adds:
//! - The arguments are Doubles, converted as `CDbl` converts them: Empty is 0,
//!   text must read as a number (error 13), Null is error 94, an error value
//!   error 13.
//! - The optional arguments (`FV`, `Due`, `Guess`, `Factor`) are Variants, so
//!   a left-out `Optional` Variant passed on counts as left out.
//! - `Due` is rounded to a whole number (half to even, so 0.5 is 0): 0 is
//!   the end of the period, anything else the beginning.
//! - Where Excel gives `#NUM!` or `#DIV/0!`, VBA raises error 5 (invalid
//!   procedure call), and a result too big for a Double is error 6.
//! - `NPV`, `IRR` and `MIRR` take an array of Doubles (`Dim cash(4) As
//!   Double`); passing a Variant is a compile error in VBA, and is error 13
//!   here.
//!
//! Where VBA's own arithmetic differs from Excel's (Excel for Windows,
//! corpus area `financial`):
//! - `Pmt` computes with `(1 + rate) ^ -nper`, so its last digits differ from
//!   `PMT`'s, and a rate of -1 gives 0, not an error.
//! - `IRR` is Newton's method from the guess (0.1), at most 20 tries, as
//!   VBA's documentation says: a guess it can't get to the answer from (5
//!   for a 9% IRR) is error 5. VBA stops a little sooner, so `IRR` and `Rate`
//!   agree with VBA to about 1E-10, not to the last digit.
//! - `Rate` can't find a rate of 0 (error 5).
//! - `MIRR` with a rate of -1 is error 5.
//! - `DDB` with the salvage above the cost depreciates by the difference
//!   (negative) in the first period.

use codcel_calculation_engine::financial::{
    codcel_ddb::codcel_ddb, codcel_fv::codcel_fv, codcel_i_pmt::codcel_i_pmt,
    codcel_m_irr::codcel_m_irr, codcel_n_per::codcel_n_per, codcel_npv::codcel_npv, codcel_p_pmt::codcel_p_pmt,
    codcel_pmt::codcel_pmt, codcel_pv::codcel_pv, codcel_rate::codcel_rate, codcel_sln::codcel_sln,
    codcel_syd::codcel_syd,
};
use crate::convert::{number, VbaType};
use crate::error::{VbaError, VbaResult};
use crate::variant::Variant;
use std::error::Error;

type EngineResult = Result<f64, Box<dyn Error + Send + Sync>>;

/// A Double argument.
fn dbl(value: &Variant) -> VbaResult<f64> {
    number(&value.default_value(), false)
}

/// An optional Variant argument: None when left out (or a missing Optional).
fn optional(value: Option<&Variant>) -> VbaResult<Option<f64>> {
    match value {
        None | Some(Variant::Missing) => Ok(None),
        Some(v) => dbl(v).map(Some),
    }
}

/// `Due`: 0 at the end of each period, any other number at the beginning.
fn due(value: Option<&Variant>) -> VbaResult<Option<i32>> {
    Ok(optional(value)?.map(|d| i32::from(d.round_ties_even() != 0.0)))
}

/// The engine's result as VBA returns it: a Double, error 5 for an argument
/// the function can't work with, error 6 for a result beyond a Double.
fn result(value: EngineResult) -> VbaResult<Variant> {
    match value {
        Ok(x) if x.is_finite() => Ok(Variant::Double(x)),
        Ok(_) => Err(VbaError::overflow()),
        Err(_) => Err(VbaError::invalid_call()),
    }
}

/// The cash flows of `NPV`, `IRR` and `MIRR`: an array of Doubles, in order.
fn cash_flows(value: &Variant) -> VbaResult<Vec<f64>> {
    match value {
        Variant::Array(array) if array.element == VbaType::Double => array.items.iter().map(dbl).collect(),
        _ => Err(VbaError::type_mismatch()),
    }
}

/// `Pmt(rate, nper, pv[, fv[, due]])`: the payment per period.
pub fn pmt(
    rate: &Variant, nper: &Variant, pv: &Variant, fv: Option<&Variant>, due_: Option<&Variant>,
) -> VbaResult<Variant> {
    let (rate, nper, pv, fv, due) = (dbl(rate)?, dbl(nper)?, dbl(pv)?, optional(fv)?, due(due_)?);
    if rate != 0.0 {
        // VBA's own formula, through (1 + rate) ^ -nper; the fv term is left
        // out when fv is 0, so a rate of -1 gives 0.
        let q = 1.0 / (1.0 + rate).powf(nper);
        let future = fv.unwrap_or(0.0);
        let future_term = if future == 0.0 { 0.0 } else { future * q };
        let begin = if due.unwrap_or(0) != 0 { rate } else { 0.0 };
        let payment = -(pv + future_term) * rate / ((1.0 - q) * (1.0 + begin));
        if payment.is_finite() {
            return Ok(Variant::Double(payment));
        }
    }
    result(codcel_pmt(rate, nper, pv, fv, due))
}

/// `PV(rate, nper, pmt[, fv[, due]])`: the present value.
pub fn pv(
    rate: &Variant, nper: &Variant, pmt: &Variant, fv: Option<&Variant>, due_: Option<&Variant>,
) -> VbaResult<Variant> {
    result(codcel_pv(dbl(rate)?, dbl(nper)?, dbl(pmt)?, optional(fv)?, due(due_)?))
}

/// `FV(rate, nper, pmt[, pv[, due]])`: the future value.
pub fn fv(
    rate: &Variant, nper: &Variant, pmt: &Variant, pv: Option<&Variant>, due_: Option<&Variant>,
) -> VbaResult<Variant> {
    result(codcel_fv(dbl(rate)?, dbl(nper)?, dbl(pmt)?, optional(pv)?, due(due_)?))
}

/// `NPer(rate, pmt, pv[, fv[, due]])`: the number of periods.
pub fn nper(
    rate: &Variant, pmt: &Variant, pv: &Variant, fv: Option<&Variant>, due_: Option<&Variant>,
) -> VbaResult<Variant> {
    result(codcel_n_per(dbl(rate)?, dbl(pmt)?, dbl(pv)?, optional(fv)?, due(due_)?))
}

/// `Rate(nper, pmt, pv[, fv[, due[, guess]]])`: the interest rate per period.
pub fn rate(
    nper: &Variant, pmt: &Variant, pv: &Variant, fv: Option<&Variant>, due_: Option<&Variant>, guess: Option<&Variant>,
) -> VbaResult<Variant> {
    match codcel_rate(dbl(nper)?, dbl(pmt)?, dbl(pv)?, optional(fv)?, due(due_)?, optional(guess)?) {
        // VBA's iteration can't reach 0 (its formula divides by the rate).
        Ok(0.0) => Err(VbaError::invalid_call()),
        other => result(other),
    }
}

/// `IPmt(rate, per, nper, pv[, fv[, due]])`: the interest part of payment `per`.
pub fn ipmt(
    rate: &Variant, per: &Variant, nper: &Variant, pv: &Variant, fv: Option<&Variant>, due_: Option<&Variant>,
) -> VbaResult<Variant> {
    result(codcel_i_pmt(dbl(rate)?, dbl(per)?, dbl(nper)?, dbl(pv)?, optional(fv)?, due(due_)?))
}

/// `PPmt(rate, per, nper, pv[, fv[, due]])`: the principal part of payment `per`.
pub fn ppmt(
    rate: &Variant, per: &Variant, nper: &Variant, pv: &Variant, fv: Option<&Variant>, due_: Option<&Variant>,
) -> VbaResult<Variant> {
    result(codcel_p_pmt(dbl(rate)?, dbl(per)?, dbl(nper)?, dbl(pv)?, optional(fv)?, due(due_)?))
}

/// `NPV(rate, values())`: the net present value, the first cash flow one
/// period from now.
pub fn npv(rate: &Variant, values: &Variant) -> VbaResult<Variant> {
    let flows = cash_flows(values)?;
    result(codcel_npv(dbl(rate)?, flows))
}

/// `IRR(values()[, guess])`: the internal rate of return. Error 5 without
/// both a positive and a negative cash flow, or when it doesn't converge.
pub fn irr(values: &Variant, guess: Option<&Variant>) -> VbaResult<Variant> {
    let flows = cash_flows(values)?;
    let mut rate = optional(guess)?.unwrap_or(0.1);
    for _ in 0..20 {
        if rate <= -1.0 {
            break;
        }
        let (mut value, mut slope) = (0.0, 0.0);
        for (i, flow) in flows.iter().enumerate() {
            let i = i as f64;
            value += flow / (1.0 + rate).powf(i);
            slope -= i * flow / (1.0 + rate).powf(i + 1.0);
        }
        let next = rate - value / slope;
        if !next.is_finite() {
            break;
        }
        if (next - rate).abs() < 1e-7 {
            return Ok(Variant::Double(next));
        }
        rate = next;
    }
    Err(VbaError::invalid_call())
}

/// `MIRR(values(), financeRate, reinvestRate)`: the modified internal rate of
/// return.
pub fn mirr(values: &Variant, finance_rate: &Variant, reinvest_rate: &Variant) -> VbaResult<Variant> {
    let flows = cash_flows(values)?;
    let (finance, reinvest) = (dbl(finance_rate)?, dbl(reinvest_rate)?);
    if finance == -1.0 || reinvest == -1.0 {
        return Err(VbaError::invalid_call());
    }
    result(codcel_m_irr(flows, finance, reinvest))
}

/// `DDB(cost, salvage, life, period[, factor])`: declining-balance
/// depreciation (double, unless `factor` says otherwise).
pub fn ddb(
    cost: &Variant, salvage: &Variant, life: &Variant, period: &Variant, factor: Option<&Variant>,
) -> VbaResult<Variant> {
    let (cost, salvage, life, period) = (dbl(cost)?, dbl(salvage)?, dbl(life)?, dbl(period)?);
    let depreciation = result(codcel_ddb(cost, salvage, life, period, optional(factor)?))?;
    if salvage > cost && period <= 1.0 {
        return Ok(Variant::Double(cost - salvage));
    }
    Ok(depreciation)
}

/// `SLN(cost, salvage, life)`: straight-line depreciation per period.
pub fn sln(cost: &Variant, salvage: &Variant, life: &Variant) -> VbaResult<Variant> {
    result(codcel_sln(dbl(cost)?, dbl(salvage)?, dbl(life)?))
}

/// `SYD(cost, salvage, life, period)`: sum-of-years' digits depreciation.
pub fn syd(cost: &Variant, salvage: &Variant, life: &Variant, period: &Variant) -> VbaResult<Variant> {
    result(codcel_syd(dbl(cost)?, dbl(salvage)?, dbl(life)?, dbl(period)?))
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::variant::Array;

    fn d(x: f64) -> Variant {
        Variant::Double(x)
    }

    fn doubles(items: &[f64]) -> Variant {
        let mut array = Array::from_items(0, items.iter().map(|x| d(*x)).collect());
        array.element = VbaType::Double;
        Variant::Array(Box::new(array))
    }

    fn close(v: VbaResult<Variant>, expected: f64) -> bool {
        matches!(v, Ok(Variant::Double(x)) if (x - expected).abs() < 1e-9 * expected.abs().max(1.0))
    }

    #[test]
    fn payments() {
        assert!(close(pmt(&d(0.05 / 12.0), &d(360.0), &d(200_000.0), None, None), -1_073.643_246_024_71));
        let begin = pmt(&d(0.05 / 12.0), &d(360.0), &d(200_000.0), Some(&Variant::Missing), Some(&d(2.0)));
        let one = pmt(&d(0.05 / 12.0), &d(360.0), &d(200_000.0), None, Some(&d(1.0)));
        assert_eq!(begin, one);
        // VBA: a rate of -1 is 0, not an error (Excel's PMT is #NUM!).
        assert_eq!(pmt(&d(-1.0), &d(360.0), &d(1.0), None, None), Ok(Variant::Double(-0.0)));
        // Due 0.5 rounds to 0: the end of the period.
        let half = pmt(&d(0.05 / 12.0), &d(360.0), &d(200_000.0), None, Some(&d(0.5)));
        assert_eq!(half, pmt(&d(0.05 / 12.0), &d(360.0), &d(200_000.0), None, None));
        assert_eq!(pmt(&Variant::Null, &d(1.0), &d(1.0), None, None), Err(VbaError::invalid_use_of_null()));
        assert_eq!(pmt(&"x".into(), &d(1.0), &d(1.0), None, None), Err(VbaError::type_mismatch()));
    }

    #[test]
    fn cash_flow_arrays() {
        let flows = doubles(&[-100.0, 30.0, 40.0, 50.0]);
        assert!(close(irr(&flows, None), 0.088_963_394_693_841_3));
        assert!(close(npv(&d(0.1), &doubles(&[100.0, 200.0])), 256.198_347_107_438));
        let variants = Variant::Array(Box::new(Array::from_items(0, vec![d(-100.0), d(110.0)])));
        assert_eq!(irr(&variants, None), Err(VbaError::type_mismatch()));
        assert_eq!(irr(&doubles(&[100.0, 110.0]), None), Err(VbaError::invalid_call()));
    }
}
