//! The VBA test module `dates.bas`, translated as the converter will
//! translate it, checked against Excel's results in `tests/excel/dates.tsv`.

#![allow(clippy::redundant_closure_call)]

mod common;

use codcel_vba_engine::compare::{compare, CompareMode, Comparison, Declared};
use codcel_vba_engine::convert::{c_bool, c_date, c_dbl, c_str};
use codcel_vba_engine::dates::{date_literal, date_serial, day, hour, minute, month, second, time_serial, weekday, year};
use codcel_vba_engine::info::type_name;
use codcel_vba_engine::ops::{self, Promote};
use codcel_vba_engine::{VbaResult, VbaType, Variant};
use common::{arg, cell, typed, typed_or};

const T: Declared = Declared::Typed;
const BINARY: CompareMode = CompareMode::Binary;

fn var(value: &Variant) -> VbaResult<Variant> {
    VbaType::Variant.assign(value)
}

fn s(text: &str) -> Variant {
    Variant::from(text)
}

/// `a & b & c …`
fn concat(parts: &[Variant]) -> VbaResult<Variant> {
    let mut out = s("");
    for part in parts {
        out = ops::concat(&out, part)?;
    }
    Ok(out)
}

/// `CDbl(x)` as a Variant.
fn cdbl(x: &Variant) -> VbaResult<Variant> {
    c_dbl(x).map(Variant::Double)
}

// Year(x) & "-" & Month(x) & "-" & Day(x)
fn ymd(x: &Variant) -> VbaResult<Variant> {
    concat(&[year(x)?, s("-"), month(x)?, s("-"), day(x)?])
}

// If d1 < d2 Then "<" ElseIf d1 = d2 Then "=" Else ">"
fn date_compare(a: &Variant, b: &Variant) -> VbaResult<Variant> {
    let d1 = VbaType::Date.assign(&Variant::Date(c_date(a)?))?;
    let d2 = VbaType::Date.assign(&Variant::Date(c_date(b)?))?;
    Ok(if c_bool(&compare(Comparison::Lt, &d1, T, &d2, T, BINARY)?)? {
        s("<")
    } else if c_bool(&compare(Comparison::Eq, &d1, T, &d2, T, BINARY)?)? {
        s("=")
    } else {
        s(">")
    })
}

#[test]
fn dates_match_excel() {
    common::check("dates", |function, args| {
        let a = |i| var(&arg(args, i));
        Some(cell(match function {
            // TypeName(x) & " " & CStr(CDbl(x))
            "DateArrives" => call!((|| {
                let x = a(0)?;
                concat(&[type_name(&x), s(" "), Variant::String(c_str(&cdbl(&x)?)?)])
            })()),
            "DateSerialNum" => call!((|| cdbl(&date_serial(&a(0)?, &a(1)?, &a(2)?)?))()),
            // Dim r As Date: r = DateSerial(yy, mm, dd): Year(r) & "-" & Month(r) & "-" & Day(r)
            "DateSerialYmd" => call!((|| {
                let r = VbaType::Date.assign(&date_serial(&a(0)?, &a(1)?, &a(2)?)?)?;
                ymd(&r)
            })()),
            "DateYmd" => call!(a(0).and_then(|x| ymd(&x))),
            "DateWeekday" => call!({
                let first = typed_or(args, 1, VbaType::Long, Variant::Long(1))?;
                a(0).and_then(|x| weekday(&x, Some(&first)))
            }),
            "DateTimeSerialNum" => call!((|| cdbl(&time_serial(&a(0)?, &a(1)?, &a(2)?)?))()),
            // Hour(x) & ":" & Minute(x) & ":" & Second(x)
            "DateHms" => call!((|| {
                let x = a(0)?;
                concat(&[hour(&x)?, s(":"), minute(&x)?, s(":"), second(&x)?])
            })()),
            // Dim d As Date: d = CDate(a): k = n: CDbl(d + k)
            "DateAddDays" => call!((|| {
                let d = VbaType::Date.assign(&Variant::Date(c_date(&arg(args, 0))?))?;
                let k = a(1)?;
                cdbl(&ops::add(&d, &k, Promote::No)?)
            })()),
            "DateAddDaysType" => call!((|| {
                let d = VbaType::Date.assign(&Variant::Date(c_date(&arg(args, 0))?))?;
                let k = a(1)?;
                Ok(type_name(&ops::add(&d, &k, Promote::No)?))
            })()),
            // r = d1 - d2: TypeName(r) & " " & CStr(r)
            "DateDiffDays" => call!((|| {
                let d1 = VbaType::Date.assign(&Variant::Date(c_date(&arg(args, 0))?))?;
                let d2 = VbaType::Date.assign(&Variant::Date(c_date(&arg(args, 1))?))?;
                let r = var(&ops::sub(&d1, &d2, Promote::No)?)?;
                concat(&[type_name(&r), s(" "), Variant::String(c_str(&r)?)])
            })()),
            "DateCompare" => call!(date_compare(&arg(args, 0), &arg(args, 1))),
            // Public Function DateReturn(ByVal y As Long, ByVal m As Long, ByVal d As Long) As Date
            "DateReturn" => call!({
                let (y, m, d) = (typed(args, 0, VbaType::Long)?, typed(args, 1, VbaType::Long)?, typed(args, 2, VbaType::Long)?);
                date_serial(&y, &m, &d).and_then(|r| VbaType::Date.assign(&r))
            }),
            // CDbl(#1/15/2024#) & " " & CDbl(#12/30/1899#) & " " & CDbl(#3/1/1900#)
            "DateLiteral" => call!((|| {
                let (x, y, z) = (date_literal("#1/15/2024#")?, date_literal("#12/30/1899#")?, date_literal("#3/1/1900#")?);
                concat(&[cdbl(&x)?, s(" "), cdbl(&y)?, s(" "), cdbl(&z)?])
            })()),
            // TypeName(DateSerial(2024, 1, 1)) & " " & TypeName(TimeSerial(1, 0, 0))
            "DateSerialType" => call!((|| {
                let i = |n: i16| Variant::Integer(n);
                concat(&[type_name(&date_serial(&i(2024), &i(1), &i(1))?), s(" "), type_name(&time_serial(&i(1), &i(0), &i(0))?)])
            })()),
            // Dim d As Date: d = a: CDbl(d)
            "DateAssign" => call!(VbaType::Date.assign(&arg(args, 0)).and_then(|d| cdbl(&d))),
            _ => return None,
        }))
    });
}
