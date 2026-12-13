//! The VBA test module `coercion.bas`, translated as the converter
//! will translate it, checked against Excel's results in `tests/excel/coercion.tsv`.

#![allow(clippy::redundant_closure_call)]

mod common;

use codcel_calculation_engine::value::Value;
use codcel_vba_engine::boundary::to_value;
use codcel_vba_engine::compare::{compare, CompareMode, Comparison, Declared};
use codcel_vba_engine::convert::{c_bool, c_byte, c_cur, c_date, c_dbl, c_int, c_lng, c_sng, c_str, str, val};
use codcel_vba_engine::info::{is_empty, is_numeric, type_name, var_type};
use codcel_vba_engine::ops;
use codcel_vba_engine::{VbaResult, VbaType, Variant};
use common::arg;

const V: Declared = Declared::Variant;
const T: Declared = Declared::Typed;
const BINARY: CompareMode = CompareMode::Binary;

fn var(value: &Variant) -> VbaResult<Variant> {
    VbaType::Variant.assign(value)
}

fn text(s: &str) -> Variant {
    Variant::from(s)
}

/// `"[" & s & "]"`
fn bracketed(s: &Variant) -> VbaResult<Variant> {
    ops::concat(&ops::concat(&text("["), s)?, &text("]"))
}

fn coerce_one(function: &str, a: Variant) -> Option<VbaResult<Variant>> {
    let x = match var(&a) {
        Ok(x) => x,
        Err(e) => return Some(Err(e)),
    };
    let x = &x;
    Some(match function {
        "CoerceCStr" => c_str(x).map(Variant::String),
        "CoerceCDbl" => c_dbl(x).map(Variant::Double),
        "CoerceCLng" => c_lng(x).map(Variant::Long),
        "CoerceCInt" => c_int(x).map(Variant::Integer),
        "CoerceCByte" => c_byte(x).map(Variant::Byte),
        "CoerceCSng" => c_sng(x).and_then(|s| c_dbl(&Variant::Single(s))).map(Variant::Double),
        "CoerceCCur" => c_cur(x).map(Variant::Currency),
        "CoerceCBool" => c_bool(x).map(Variant::Boolean),
        "CoerceCDate" => c_date(x).and_then(|d| c_dbl(&Variant::Date(d))).map(Variant::Double),
        "CoerceVal" => val(x).map(Variant::Double),
        "CoerceStr" => str(x).and_then(|s| bracketed(&Variant::String(s))),
        "CoerceTypeName" => Ok(type_name(x)),
        "CoerceVarType" => Ok(var_type(x)),
        "CoerceIsNumeric" => Ok(Variant::Boolean(is_numeric(x))),
        "CoerceIsEmpty" => Ok(Variant::Boolean(is_empty(x))),
        // x = a: CoerceEqLiteral = (x = 1)
        "CoerceEqLiteral" => compare(Comparison::Eq, x, V, &Variant::Integer(1), T, BINARY),
        // Dim s As String: s = x: "[" & s & "]"
        "CoerceAssignString" => VbaType::String.assign(x).and_then(|s| bracketed(&s)),
        "CoerceAssignBool" => VbaType::Boolean.assign(x),
        "CoerceAssignDouble" => VbaType::Double.assign(x),
        _ => return None,
    })
}

fn coerce_two(function: &str, a: Variant, b: Variant) -> Option<VbaResult<Variant>> {
    let run = || -> Option<VbaResult<Variant>> {
        Some(match function {
            "CoerceEq" => (|| compare(Comparison::Eq, &var(&a)?, V, &var(&b)?, V, BINARY))(),
            "CoerceLess" => (|| compare(Comparison::Lt, &var(&a)?, V, &var(&b)?, V, BINARY))(),
            // Dim d As Double, s As String: d = a: s = b: (d = s)
            "CoerceEqDblStr" => (|| {
                let d = VbaType::Double.assign(&a)?;
                let s = VbaType::String.assign(&b)?;
                compare(Comparison::Eq, &d, T, &s, T, BINARY)
            })(),
            _ => return None,
        })
    };
    run()
}

/// The functions with typed parameters: Excel converts the cells before the
/// call, and a cell it can't convert is the cell's result.
fn coerce_typed(function: &str, args: &common::Args) -> Option<Value> {
    let get = |i: usize, t: VbaType| common::typed(args, i, t);
    Some(match function {
        // Public Function CoerceStrLess(ByVal a As String, ByVal b As String) As Variant
        "CoerceStrLess" => match (get(0, VbaType::String), get(1, VbaType::String)) {
            (Ok(a), Ok(b)) => to_value(compare(Comparison::Lt, &a, T, &b, T, BINARY)),
            (Err(e), _) | (_, Err(e)) => Value::Error(e),
        },
        // CoerceIntParam = TypeName(n) & " " & n
        "CoerceIntParam" => match get(0, VbaType::Integer) {
            Ok(n) => to_value((|| ops::concat(&ops::concat(&type_name(&n), &text(" "))?, &n))()),
            Err(e) => Value::Error(e),
        },
        "CoerceStrParam" => match get(0, VbaType::String) {
            Ok(s) => to_value(bracketed(&s)),
            Err(e) => Value::Error(e),
        },
        _ => return None,
    })
}

#[test]
fn coercion_matches_excel() {
    common::check("coercion", |function, args| {
        if let Some(value) = coerce_typed(function, args) {
            return Some(value);
        }
        let result = match args.len() {
            1 => coerce_one(function, arg(args, 0)),
            2 => coerce_two(function, arg(args, 0), arg(args, 1)),
            _ => None,
        }?;
        Some(to_value(result))
    });
}
