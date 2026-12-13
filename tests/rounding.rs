//! The VBA test module `rounding.bas`, translated as the converter
//! will translate it, checked against Excel's results in `tests/excel/rounding.tsv`.

#![allow(clippy::redundant_closure_call)]

mod common;

use codcel_vba_engine::convert::{c_int, c_lng};
use codcel_vba_engine::format::format;
use codcel_vba_engine::info::{is_missing, type_name};
use codcel_vba_engine::math::{fix, int, round};
use codcel_vba_engine::ops::{self, Promote};
use codcel_vba_engine::{worksheet, VbaResult, VbaType, Variant};
use common::{arg, cell, typed};

fn var(value: &Variant) -> VbaResult<Variant> {
    VbaType::Variant.assign(value)
}

// If IsMissing(digits) Then Round(x) Else Round(x, digits)
fn round_vba(a: &Variant, digits: &Variant) -> VbaResult<Variant> {
    let x = var(a)?;
    if is_missing(digits) {
        round(&x, None)
    } else {
        round(&x, Some(digits))
    }
}

// For k = 0 To n - 1: total = total + CInt(k + 0.5): Next k
fn round_sum_halves(n: &Variant) -> VbaResult<Variant> {
    let mut total = VbaType::Long.initial();
    let last = ops::sub(n, &Variant::Integer(1), Promote::No)?;
    let (from, to) = (c_lng(&Variant::Integer(0))?, c_lng(&last)?);
    for k in from..=to {
        let half = ops::add(&Variant::Long(k), &Variant::Double(0.5), Promote::No)?;
        total = VbaType::Long.assign(&ops::add(&total, &Variant::Integer(c_int(&half)?), Promote::No)?)?;
    }
    Ok(total)
}

#[test]
fn rounding_matches_excel() {
    common::check("rounding", |function, args| {
        let a = |i| var(&arg(args, i));
        Some(cell(match function {
            "RoundVba" => call!(round_vba(&arg(args, 0), &arg(args, 1))),
            "RoundVbaType" => call!(a(0).and_then(|x| round(&x, None)).map(|r| type_name(&r))),
            // Dim c As Currency: c = a: Round(c, digits)
            "RoundVbaCurrency" => call!({
                let digits = typed(args, 1, VbaType::Long)?;
                VbaType::Currency.assign(&arg(args, 0)).and_then(|c| round(&c, Some(&digits)))
            }),
            "RoundWs" => call!((|| worksheet::call("Round", &[a(0)?, a(1)?], worksheet::Form::WorksheetFunction))()),
            "RoundCInt" => call!(a(0).and_then(|x| c_int(&x)).map(Variant::Integer)),
            "RoundCLng" => call!(a(0).and_then(|x| c_lng(&x)).map(Variant::Long)),
            "RoundAssignInt" => call!(a(0).and_then(|x| VbaType::Integer.assign(&x))),
            "RoundAssignLong" => call!(a(0).and_then(|x| VbaType::Long.assign(&x))),
            "RoundAssignCurrency" => call!(a(0).and_then(|x| VbaType::Currency.assign(&x))),
            "RoundInt" => call!(a(0).and_then(|x| int(&x))),
            "RoundFix" => call!(a(0).and_then(|x| fix(&x))),
            // Int(x) & " " & Fix(x)
            "RoundIntFix" => call!((|| {
                let x = a(0)?;
                ops::concat(&ops::concat(&int(&x)?, &Variant::from(" "))?, &fix(&x)?)
            })()),
            "RoundFormat0" => call!(a(0).and_then(|x| format(&x, Some(&Variant::from("0"))))),
            "RoundSumHalves" => call!(round_sum_halves(&typed(args, 0, VbaType::Long)?)),
            _ => return None,
        }))
    });
}
