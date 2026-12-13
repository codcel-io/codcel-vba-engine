//! The VBA test module `ranges.bas`, translated as the converter will
//! translate it, checked against Excel's results in `tests/excel/ranges.tsv`.

#![allow(clippy::redundant_closure_call)]

mod common;

use codcel_vba_engine::arrays::{for_each, get, lbound, ubound};
use codcel_vba_engine::compare::{compare, Comparison, Declared};
use codcel_vba_engine::convert::{c_bool, c_lng, c_str};
use codcel_vba_engine::info::{is_array, is_empty, is_error, is_object, type_name, var_type};
use codcel_vba_engine::ops::{self, Promote};
use codcel_vba_engine::range::{cells, column, columns_count, count, item, row, rows_count, value, value2};
use codcel_vba_engine::strings::len;
use codcel_vba_engine::variant::var_type::DOUBLE;
use codcel_vba_engine::{CompareMode, VbaResult, VbaType, Variant};
use common::{arg, cell, typed};

const T: Declared = Declared::Typed;
const BINARY: CompareMode = CompareMode::Binary;

fn s(text: &str) -> Variant {
    Variant::from(text)
}

fn l(n: i32) -> Variant {
    Variant::Long(n)
}

/// `a & b & c …`
fn concat(parts: &[Variant]) -> VbaResult<Variant> {
    let mut out = s("");
    for part in parts {
        out = ops::concat(&out, part)?;
    }
    Ok(out)
}

fn is_true(test: VbaResult<Variant>) -> VbaResult<bool> {
    c_bool(&test?)
}

// Private Function Describe(ByVal v As Variant) As String
fn describe(v: &Variant) -> VbaResult<Variant> {
    let v = VbaType::Variant.assign(v)?;
    let r = if is_array(&v) { type_name(&v) } else { concat(&[type_name(&v), s(":"), Variant::String(c_str(&v)?)])? };
    VbaType::String.assign(&r)
}

/// `VarType(x) = vbDouble`
fn is_double(x: &Variant) -> VbaResult<bool> {
    is_true(compare(Comparison::Eq, &var_type(x), T, &Variant::Integer(DOUBLE as i16), T, BINARY))
}

fn rng_value_bounds(r: &Variant) -> VbaResult<Variant> {
    let v = VbaType::Variant.assign(&value(r)?)?;
    if is_array(&v) {
        let (one, two) = (Variant::Integer(1), Variant::Integer(2));
        concat(&[lbound(&v, Some(&one))?, s(".."), ubound(&v, Some(&one))?, s(","), lbound(&v, Some(&two))?, s(".."), ubound(&v, Some(&two))?])
    } else {
        Ok(s("scalar"))
    }
}

fn rng_for_each_order(r: &Variant) -> VbaResult<Variant> {
    let mut text = VbaType::String.initial();
    for c in for_each(r)? {
        if is_true(compare(Comparison::Gt, &len(&text)?, T, &Variant::Integer(0), T, BINARY))? {
            text = VbaType::String.assign(&ops::concat(&text, &s("|"))?)?;
        }
        let part = if is_error(&value(&c)?) {
            s("#ERR")
        } else if is_empty(&value(&c)?) {
            s("(empty)")
        } else {
            Variant::String(c_str(&value(&c)?)?)
        };
        text = VbaType::String.assign(&ops::concat(&text, &part)?)?;
    }
    Ok(text)
}

fn rng_sum_numbers(r: &Variant) -> VbaResult<Variant> {
    let mut total = VbaType::Double.initial();
    for c in for_each(r)? {
        if is_double(&value(&c)?)? {
            total = VbaType::Double.assign(&ops::add(&total, &value(&c)?, Promote::No)?)?;
        }
    }
    Ok(total)
}

fn rng_sum_plain(r: &Variant) -> VbaResult<Variant> {
    let mut total = VbaType::Variant.assign(&Variant::Integer(0))?;
    for c in for_each(r)? {
        total = VbaType::Variant.assign(&ops::add(&total, &value(&c)?, Promote::Yes)?)?;
    }
    Ok(total)
}

fn rng_count_empty(r: &Variant) -> VbaResult<Variant> {
    let mut n = VbaType::Long.initial();
    for c in for_each(r)? {
        if is_empty(&value(&c)?) {
            n = VbaType::Long.assign(&ops::add(&n, &Variant::Integer(1), Promote::No)?)?;
        }
    }
    Ok(n)
}

// For i = 1 To r.Rows.Count: For j = 1 To r.Columns.Count
//   v = r.Cells(i, j).Value: If VarType(v) = vbDouble Then total = total + v * (i * 10 + j)
fn rng_indexed_sum(r: &Variant) -> VbaResult<Variant> {
    let mut total = VbaType::Double.initial();
    for i in 1..=c_lng(&rows_count(r)?)? {
        for j in 1..=c_lng(&columns_count(r)?)? {
            let v = VbaType::Variant.assign(&value(&cells(r, &l(i), &l(j))?)?)?;
            if is_double(&v)? {
                let weight = ops::add(&ops::mul(&l(i), &Variant::Integer(10), Promote::No)?, &l(j), Promote::No)?;
                total = VbaType::Double.assign(&ops::add(&total, &ops::mul(&v, &weight, Promote::No)?, Promote::No)?)?;
            }
        }
    }
    Ok(total)
}

#[test]
fn ranges_match_excel() {
    common::check("ranges", |function, args| {
        let r = arg(args, 0);
        let lng = |k| typed(args, k, VbaType::Long);
        Some(cell(match function {
            "RngValueType" => call!(value(&r).map(|v| type_name(&v))),
            // TypeName(r.Value) & " / " & TypeName(r.Value2) & ":" & CStr(r.Value2)
            "RngValueVsValue2" => call!((|| {
                concat(&[type_name(&value(&r)?), s(" / "), type_name(&value2(&r)?), s(":"), Variant::String(c_str(&value2(&r)?)?)])
            })()),
            "RngCounts" => call!((|| {
                concat(&[count(&r)?, s(" "), rows_count(&r)?, s("x"), columns_count(&r)?, s(" "), count(&r)?])
            })()),
            "RngRowColumn" => call!((|| concat(&[row(&r)?, s(","), column(&r)?]))()),
            "RngCell" => call!({
                let (i, j) = (lng(1)?, lng(2)?);
                cells(&r, &i, &j).and_then(|c| value(&c)).and_then(|v| describe(&v))
            }),
            "RngItem" => call!({
                let i = lng(1)?;
                item(&r, &i, None).and_then(|c| value(&c)).and_then(|v| describe(&v))
            }),
            "RngItem2" => call!({
                let (i, j) = (lng(1)?, lng(2)?);
                item(&r, &i, Some(&j)).and_then(|c| value(&c)).and_then(|v| describe(&v))
            }),
            "RngValueBounds" => call!(rng_value_bounds(&r)),
            // v = r.Value: Describe(v(i, j))
            "RngValueAt" => call!({
                let (i, j) = (lng(1)?, lng(2)?);
                (|| {
                    let v = VbaType::Variant.assign(&value(&r)?)?;
                    describe(&get(&v, &[i, j])?)
                })()
            }),
            "RngForEachOrder" => call!(rng_for_each_order(&r)),
            "RngSumNumbers" => call!(rng_sum_numbers(&r)),
            "RngSumPlain" => call!(rng_sum_plain(&r)),
            "RngCountEmpty" => call!(rng_count_empty(&r)),
            // v = r: Describe(v)
            "RngImplicitValue" => call!(VbaType::Variant.assign(&r).and_then(|v| describe(&v))),
            "RngVariantParam" => call!(concat(&[Variant::Boolean(is_object(&r)), s(" "), type_name(&r)])),
            "RngVariantArith" => call!(ops::mul(&r, &Variant::Integer(2), Promote::No)),
            // With r: .Rows.Count * .Columns.Count & " " & Describe(.Cells(1, 1).Value)
            "RngWith" => call!((|| {
                let area = ops::mul(&rows_count(&r)?, &columns_count(&r)?, Promote::No)?;
                let first = describe(&value(&cells(&r, &Variant::Integer(1), &Variant::Integer(1))?)?)?;
                concat(&[area, s(" "), first])
            })()),
            "RngIndexedSum" => call!(rng_indexed_sum(&r)),
            // v = r.Value: Describe(v(1, 1))
            "RngSingleAsArray" => call!((|| {
                let v = VbaType::Variant.assign(&value(&r)?)?;
                describe(&get(&v, &[Variant::Integer(1), Variant::Integer(1)])?)
            })()),
            _ => return None,
        }))
    });
}
