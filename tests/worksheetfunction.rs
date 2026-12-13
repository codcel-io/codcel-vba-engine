//! The VBA test module `worksheetfunction.bas`, translated as the
//! converter will translate it, checked against Excel's results in
//! `tests/excel/worksheetfunction.tsv`.

#![allow(clippy::redundant_closure_call)]

mod common;

use codcel_vba_engine::arrays::array_of;
use codcel_vba_engine::info::{is_error, type_name};
use codcel_vba_engine::ops::{self, Promote};
use codcel_vba_engine::range::value;
use codcel_vba_engine::strings::trim;
use codcel_vba_engine::worksheet::{call as ws, Form};
use codcel_vba_engine::{VbaResult, VbaType, Variant};
use common::{arg, cell, typed};

const WF: Form = Form::WorksheetFunction;
const APP: Form = Form::Application;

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

// v = Application.VLookup(key.Value, r, 2, False): If IsError(v) Then fallback.Value Else v
fn vlookup_or(key: &Variant, r: &Variant, fallback: &Variant) -> VbaResult<Variant> {
    let v = VbaType::Variant.assign(&ws("VLookup", &[value(key)?, r.clone(), Variant::Integer(2), Variant::Boolean(false)], APP)?)?;
    if is_error(&v) {
        value(fallback)
    } else {
        Ok(v)
    }
}

#[test]
fn worksheetfunction_matches_excel() {
    common::check("worksheetfunction", |function, args| {
        let a = |k| arg(args, k);
        let lng = |k| typed(args, k, VbaType::Long);
        let dbl = |k| typed(args, k, VbaType::Double);
        let st = |k| typed(args, k, VbaType::String);
        let var = |k| VbaType::Variant.assign(&arg(args, k));
        Some(cell(match function {
            "WsfSum" => call!(ws("Sum", &[a(0)], WF)),
            "WsfAppSum" => call!(ws("Sum", &[a(0)], APP)),
            "WsfAppSumIsError" => call!(ws("Sum", &[a(0)], APP).map(|v| Variant::Boolean(is_error(&v)))),
            // x = a: y = b: Application.WorksheetFunction.Sum(x, y)
            "WsfSumValues" => call!((|| ws("Sum", &[var(0)?, var(1)?], WF))()),
            "WsfSumRefs" => call!(ws("Sum", &[a(0), a(1)], WF)),
            "WsfSumArray" => call!((|| ws("Sum", &[array_of(0, vec![value(&a(0))?, value(&a(1))?, value(&a(2))?])], WF))()),
            "WsfMax" => call!(ws("Max", &[a(0)], WF)),
            "WsfAppMax" => call!(ws("Max", &[a(0)], APP)),
            "WsfMaxArray" => call!(ws("Max", &[array_of(0, vec![dbl(0)?, dbl(1)?, dbl(2)?])], WF)),
            // VLookup(key.Value, r, col, Not exact)
            "WsfVLookup" | "WsfAppVLookup" => call!({
                let (col, exact) = (lng(2)?, typed(args, 3, VbaType::Boolean)?);
                let form = if function == "WsfVLookup" { WF } else { APP };
                (|| ws("VLookup", &[value(&a(0))?, a(1), col, ops::not(&exact)?], form))()
            }),
            "WsfVLookupOr" => call!(vlookup_or(&a(0), &a(1), &a(2))),
            "WsfMatch" | "WsfAppMatch" => call!({
                let kind = lng(2)?;
                let form = if function == "WsfMatch" { WF } else { APP };
                (|| ws("Match", &[value(&a(0))?, a(1), kind], form))()
            }),
            "WsfAppMatchType" => call!((|| Ok(type_name(&ws("Match", &[value(&a(0))?, a(1), Variant::Integer(0)], APP)?)))()),
            "WsfMatchArray" => call!((|| {
                ws("Match", &[value(&a(0))?, array_of(0, vec![s("a"), s("b"), s("c")]), Variant::Integer(0)], APP)
            })()),
            "WsfIndex" | "WsfAppIndex" => call!({
                let (i, j) = (lng(1)?, lng(2)?);
                let form = if function == "WsfIndex" { WF } else { APP };
                ws("Index", &[a(0), i, j], form)
            }),
            "WsfIndexArray" => call!({
                let i = lng(0)?;
                let items = vec![Variant::Integer(10), Variant::Integer(20), Variant::Integer(30)];
                ws("Index", &[array_of(0, items), i], WF)
            }),
            "WsfAverage" => call!(ws("Average", &[a(0)], WF)),
            "WsfAppAverage" => call!(ws("Average", &[a(0)], APP)),
            // Count(r) & " " & CountA(r)
            "WsfCounts" => call!((|| concat(&[ws("Count", &[a(0)], WF)?, s(" "), ws("CountA", &[a(0)], WF)?]))()),
            "WsfPower" | "WsfAppPower" => call!({
                let (x, y) = (dbl(0)?, dbl(1)?);
                let form = if function == "WsfPower" { WF } else { APP };
                ws("Power", &[x, y], form)
            }),
            "WsfProper" => call!(ws("Proper", &[st(0)?], WF)),
            // "[" & WorksheetFunction.Trim(s) & "]|[" & Trim(s) & "]"
            "WsfTrim" => call!({
                let text = st(0)?;
                (|| concat(&[s("["), ws("Trim", std::slice::from_ref(&text), WF)?, s("]|["), trim(&text)?, s("]")]))()
            }),
            // WorksheetFunction.Mod(a, b) & " " & (a Mod b)
            "WsfMod" => call!({
                let (x, y) = (dbl(0)?, dbl(1)?);
                (|| concat(&[ws("Mod", &[x.clone(), y.clone()], WF)?, s(" "), ops::modulo(&x, &y, Promote::No)?]))()
            }),
            _ => return None,
        }))
    });
}
