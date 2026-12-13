//! The VBA test module `arrays.bas` (`Option Base 0`), translated as
//! the converter will translate it, checked against Excel's results in
//! `tests/excel/arrays.tsv`.

#![allow(clippy::redundant_closure_call)]

mod common;

use codcel_vba_engine::arrays::{array_of, dynamic, erase, fixed, for_each, get, lbound, redim, set, ubound};
use codcel_vba_engine::convert::c_lng;
use codcel_vba_engine::info::{is_array, type_name};
use codcel_vba_engine::ops::{self, Promote};
use codcel_vba_engine::range::value;
use codcel_vba_engine::strings::{join, split, trim};
use codcel_vba_engine::{CompareMode, VbaResult, VbaType, Variant};
use common::{arg, cell, typed};

const BINARY: CompareMode = CompareMode::Binary;

fn s(text: &str) -> Variant {
    Variant::from(text)
}

fn l(n: i32) -> Variant {
    Variant::Long(n)
}

fn i(n: i16) -> Variant {
    Variant::Integer(n)
}

fn var(v: &Variant) -> VbaResult<Variant> {
    VbaType::Variant.assign(v)
}

/// `a & b & c …`
fn concat(parts: &[Variant]) -> VbaResult<Variant> {
    let mut out = s("");
    for part in parts {
        out = ops::concat(&out, part)?;
    }
    Ok(out)
}

/// `LBound(a) & ".." & UBound(a)`
fn bounds_text(a: &Variant, dim: Option<&Variant>) -> VbaResult<Variant> {
    concat(&[lbound(a, dim)?, s(".."), ubound(a, dim)?])
}

/// `For i = from To to` over Long counters: the bounds are read once.
fn longs(from: &Variant, to: &Variant) -> VbaResult<std::ops::RangeInclusive<i32>> {
    Ok(c_lng(from)?..=c_lng(to)?)
}

fn arr_fixed_bounds() -> VbaResult<Variant> {
    let a = fixed(VbaType::Long, &[(i(0), i(5))])?;
    let b = fixed(VbaType::Long, &[(i(1), i(3))])?;
    let c = fixed(VbaType::Long, &[(i(-2), i(2))])?;
    concat(&[bounds_text(&a, None)?, s(" "), bounds_text(&b, None)?, s(" "), bounds_text(&c, None)?])
}

fn arr_bounds_2d(dimension: &Variant) -> VbaResult<Variant> {
    let a = fixed(VbaType::Double, &[(i(1), i(3)), (i(0), i(4))])?;
    bounds_text(&a, Some(dimension))
}

// n(1) & "|" & d(1) & "|[" & s(1) & "]|" & b(1) & "|" & TypeName(v(1))
fn arr_defaults() -> VbaResult<Variant> {
    let one = [i(1)];
    let n = fixed(VbaType::Long, &[(i(0), i(2))])?;
    let d = fixed(VbaType::Double, &[(i(0), i(2))])?;
    let st = fixed(VbaType::String, &[(i(0), i(2))])?;
    let b = fixed(VbaType::Boolean, &[(i(0), i(2))])?;
    let v = fixed(VbaType::Variant, &[(i(0), i(2))])?;
    concat(&[
        get(&n, &one)?,
        s("|"),
        get(&d, &one)?,
        s("|["),
        get(&st, &one)?,
        s("]|"),
        get(&b, &one)?,
        s("|"),
        type_name(&get(&v, &one)?),
    ])
}

fn arr_item(index: &Variant) -> VbaResult<Variant> {
    let mut a = fixed(VbaType::String, &[(i(1), i(3))])?;
    set(&mut a, &[i(1)], &s("one"))?;
    set(&mut a, &[i(2)], &s("two"))?;
    set(&mut a, &[i(3)], &s("three"))?;
    let idx = var(index)?;
    get(&a, &[idx])
}

fn arr_redim_preserve(upper: &Variant) -> VbaResult<Variant> {
    let mut a = dynamic(VbaType::Long);
    let mut r = VbaType::String.initial();
    redim(&mut a, VbaType::Long, &[(i(1), i(3))], false)?;
    for k in longs(&i(1), &i(3))? {
        set(&mut a, &[l(k)], &ops::mul(&l(k), &i(10), Promote::No)?)?;
    }
    redim(&mut a, VbaType::Long, &[(i(1), upper.clone())], true)?;
    for k in longs(&lbound(&a, None)?, &ubound(&a, None)?)? {
        r = VbaType::String.assign(&concat(&[r, s(" "), get(&a, &[l(k)])?])?)?;
    }
    concat(&[lbound(&a, None)?, s(".."), ubound(&a, None)?, s(":"), r])
}

fn arr_redim_preserve_lower(lower: &Variant) -> VbaResult<Variant> {
    let mut a = dynamic(VbaType::Long);
    redim(&mut a, VbaType::Long, &[(i(1), i(3))], false)?;
    set(&mut a, &[i(1)], &i(10))?;
    redim(&mut a, VbaType::Long, &[(lower.clone(), i(3))], true)?;
    concat(&[lbound(&a, None)?, s(".."), ubound(&a, None)?, s(":"), get(&a, &[i(3)])?])
}

fn arr_redim_preserve_2d(rows: &Variant, cols: &Variant) -> VbaResult<Variant> {
    let mut a = dynamic(VbaType::Long);
    redim(&mut a, VbaType::Long, &[(i(1), i(2)), (i(1), i(2))], false)?;
    set(&mut a, &[i(2), i(2)], &i(22))?;
    redim(&mut a, VbaType::Long, &[(i(1), rows.clone()), (i(1), cols.clone())], true)?;
    concat(&[ubound(&a, Some(&i(1)))?, s("x"), ubound(&a, Some(&i(2)))?, s(":"), get(&a, &[i(2), i(2)])?])
}

fn arr_redim_clears() -> VbaResult<Variant> {
    let mut a = dynamic(VbaType::Long);
    redim(&mut a, VbaType::Long, &[(i(1), i(3))], false)?;
    set(&mut a, &[i(2)], &i(5))?;
    redim(&mut a, VbaType::Long, &[(i(1), i(3))], false)?;
    get(&a, &[i(2)])
}

fn arr_redim_bounds(lower: &Variant, upper: &Variant) -> VbaResult<Variant> {
    let mut a = dynamic(VbaType::Long);
    redim(&mut a, VbaType::Long, &[(lower.clone(), upper.clone())], false)?;
    bounds_text(&a, None)
}

fn arr_array_item(index: &Variant) -> VbaResult<Variant> {
    let v = var(&array_of(0, vec![i(10), s("twenty"), Variant::Double(30.5)]))?;
    let idx = var(index)?;
    get(&v, &[idx])
}

fn arr_split_bounds(text: &Variant, delim: &Variant) -> VbaResult<Variant> {
    let parts = split(text, Some(delim), None, BINARY)?;
    bounds_text(&parts, None)
}

// TypeName(v) & " " & TypeName(n) & " " & TypeName(s) & " " & IsArray(v) & " " & IsArray(1)
fn arr_type_names() -> VbaResult<Variant> {
    let mut n = dynamic(VbaType::Long);
    let st = fixed(VbaType::String, &[(i(0), i(1))])?;
    redim(&mut n, VbaType::Long, &[(i(0), i(0))], false)?;
    let v = var(&array_of(0, vec![i(1), i(2)]))?;
    concat(&[
        type_name(&v),
        s(" "),
        type_name(&n),
        s(" "),
        type_name(&st),
        s(" "),
        Variant::Boolean(is_array(&v)),
        s(" "),
        Variant::Boolean(is_array(&i(1))),
    ])
}

fn arr_copy_on_assign(a: &Variant) -> VbaResult<Variant> {
    let mut src = dynamic(VbaType::Variant);
    redim(&mut src, VbaType::Variant, &[(i(0), i(1))], false)?;
    set(&mut src, &[i(0)], a)?;
    let mut dst = src.clone();
    set(&mut dst, &[i(0)], &s("changed"))?;
    concat(&[get(&src, &[i(0)])?, s("|"), get(&dst, &[i(0)])?])
}

fn arr_for_each_copy() -> VbaResult<Variant> {
    let mut a = fixed(VbaType::Long, &[(i(1), i(3))])?;
    let mut total = VbaType::Long.initial();
    for k in longs(&i(1), &i(3))? {
        set(&mut a, &[l(k)], &l(k))?;
    }
    for mut item in for_each(&a)? {
        item = ops::mul(&item, &i(100), Promote::No)?;
        let _ = item;
    }
    for k in longs(&i(1), &i(3))? {
        total = VbaType::Long.assign(&ops::add(&total, &get(&a, &[l(k)])?, Promote::No)?)?;
    }
    Ok(total)
}

fn arr_for_each_join(text: &Variant, delim: &Variant) -> VbaResult<Variant> {
    let mut r = VbaType::String.initial();
    for item in for_each(&split(text, Some(delim), None, BINARY)?)? {
        r = VbaType::String.assign(&concat(&[r, s("<"), item, s(">")])?)?;
    }
    Ok(r)
}

fn arr_for_each_2d() -> VbaResult<Variant> {
    let mut a = fixed(VbaType::String, &[(i(1), i(2)), (i(1), i(3))])?;
    let mut r = VbaType::String.initial();
    for x in longs(&i(1), &i(2))? {
        for y in longs(&i(1), &i(3))? {
            set(&mut a, &[l(x), l(y)], &ops::concat(&l(x), &l(y))?)?;
        }
    }
    for item in for_each(&a)? {
        r = VbaType::String.assign(&concat(&[r, s(" "), item])?)?;
    }
    trim(&r)
}

fn arr_join_mixed(a: &Variant) -> VbaResult<Variant> {
    let x = var(a)?;
    join(&array_of(0, vec![i(1), Variant::Double(2.5), Variant::Boolean(true), x]), Some(&s(",")))
}

fn arr_erase(is_dynamic: &Variant) -> VbaResult<Variant> {
    let mut d = dynamic(VbaType::Long);
    let mut f = fixed(VbaType::Long, &[(i(1), i(2))])?;
    redim(&mut d, VbaType::Long, &[(i(1), i(2))], false)?;
    set(&mut d, &[i(1)], &i(5))?;
    set(&mut f, &[i(1)], &i(5))?;
    if codcel_vba_engine::convert::c_bool(is_dynamic)? {
        erase(&mut d)?;
        ubound(&d, None)
    } else {
        erase(&mut f)?;
        get(&f, &[i(1)])
    }
}

// v = Array(a.Value, b.Value, 1): total = 0: For i = LBound(v) To UBound(v): total = total + v(i)
fn arr_sum_variant(a: &Variant, b: &Variant) -> VbaResult<Variant> {
    let v = var(&array_of(0, vec![value(a)?, value(b)?, i(1)]))?;
    let mut total = var(&i(0))?;
    for k in longs(&lbound(&v, None)?, &ubound(&v, None)?)? {
        total = var(&ops::add(&total, &get(&v, &[l(k)])?, Promote::Yes)?)?;
    }
    Ok(total)
}

fn arr_return_one(a: &Variant) -> VbaResult<Variant> {
    let mut r = fixed(VbaType::Variant, &[(i(0), i(0))])?;
    set(&mut r, &[i(0)], a)?;
    Ok(r)
}

fn arr_return_row(n: &Variant) -> VbaResult<Variant> {
    let mut r = dynamic(VbaType::Variant);
    let last = ops::sub(n, &i(1), Promote::No)?;
    redim(&mut r, VbaType::Variant, &[(i(0), last.clone())], false)?;
    for k in longs(&i(0), &last)? {
        let v = ops::mul(&ops::add(&l(k), &i(1), Promote::No)?, &i(10), Promote::No)?;
        set(&mut r, &[l(k)], &v)?;
    }
    Ok(r)
}

fn arr_return_column(n: &Variant) -> VbaResult<Variant> {
    let mut r = dynamic(VbaType::Variant);
    redim(&mut r, VbaType::Variant, &[(i(1), n.clone()), (i(1), i(1))], false)?;
    for k in longs(&i(1), n)? {
        set(&mut r, &[l(k), i(1)], &ops::concat(&s("row "), &l(k))?)?;
    }
    Ok(r)
}

#[test]
fn arrays_match_excel() {
    common::check("arrays", |function, args| {
        let lng = |k| typed(args, k, VbaType::Long);
        let st = |k| typed(args, k, VbaType::String);
        Some(cell(match function {
            "ArrFixedBounds" => call!(arr_fixed_bounds()),
            "ArrBounds2D" => call!(arr_bounds_2d(&lng(0)?)),
            "ArrDefaults" => call!(arr_defaults()),
            "ArrItem" => call!(arr_item(&arg(args, 0))),
            "ArrReDimPreserve" => call!(arr_redim_preserve(&lng(0)?)),
            "ArrReDimPreserveLower" => call!(arr_redim_preserve_lower(&lng(0)?)),
            "ArrReDimPreserve2D" => call!(arr_redim_preserve_2d(&lng(0)?, &lng(1)?)),
            "ArrReDimClears" => call!(arr_redim_clears()),
            "ArrReDimBounds" => call!(arr_redim_bounds(&lng(0)?, &lng(1)?)),
            "ArrArrayItem" => call!(arr_array_item(&arg(args, 0))),
            "ArrEmptyArray" => call!(bounds_text(&array_of(0, Vec::new()), None)),
            "ArrSplitBounds" => call!(arr_split_bounds(&st(0)?, &st(1)?)),
            "ArrTypeNames" => call!(arr_type_names()),
            "ArrCopyOnAssign" => call!(arr_copy_on_assign(&arg(args, 0))),
            "ArrForEachCopy" => call!(arr_for_each_copy()),
            "ArrForEachJoin" => call!(arr_for_each_join(&st(0)?, &st(1)?)),
            "ArrForEach2D" => call!(arr_for_each_2d()),
            "ArrJoinMixed" => call!(arr_join_mixed(&arg(args, 0))),
            "ArrErase" => call!(arr_erase(&typed(args, 0, VbaType::Boolean)?)),
            "ArrSumVariant" => call!(arr_sum_variant(&arg(args, 0), &arg(args, 1))),
            "ArrReturnOne" => call!(arr_return_one(&arg(args, 0))),
            "ArrReturnRow" => call!(arr_return_row(&lng(0)?)),
            "ArrReturnColumn" => call!(arr_return_column(&lng(0)?)),
            _ => return None,
        }))
    });
}
