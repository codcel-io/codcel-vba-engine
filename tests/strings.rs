//! The VBA test module `strings.bas`, translated as the converter
//! will translate it, checked against Excel's results in `tests/excel/strings.tsv`.

#![allow(clippy::redundant_closure_call)]

mod common;

use codcel_vba_engine::arrays::{get, ubound};
use codcel_vba_engine::compare::CompareMode;
use codcel_vba_engine::format::format;
use codcel_vba_engine::ops::{self, Promote};
use codcel_vba_engine::strings::{
    asc, asc_w, chr, chr_w, compare_arg, dollar, instr, instr_rev, join, lcase, left, len, like, ltrim, mid,
    mid_assign, replace, right, rtrim, space, split, str_comp, string_of, trim, ucase,
};
use codcel_vba_engine::{VbaResult, VbaType, Variant};
use common::{arg, cell, typed, typed_or};

/// The module's `Option Compare` (Binary, the default).
const MODULE: CompareMode = CompareMode::Binary;

fn s(text: &str) -> Variant {
    Variant::from(text)
}

fn var(value: &Variant) -> VbaResult<Variant> {
    VbaType::Variant.assign(value)
}

/// `"[" & x & "]"`
fn bracketed(x: VbaResult<Variant>) -> VbaResult<Variant> {
    ops::concat(&ops::concat(&s("["), &x?)?, &s("]"))
}

/// `a & b & c …`
fn concat(parts: &[Variant]) -> VbaResult<Variant> {
    let mut out = s("");
    for part in parts {
        out = ops::concat(&out, part)?;
    }
    Ok(out)
}

// If IsMissing(length) Then Mid(s, st) Else Mid(s, st, ln)
fn str_mid(text: &Variant, start: &Variant, length: &Variant) -> VbaResult<Variant> {
    let st = var(start)?;
    if codcel_vba_engine::info::is_missing(length) {
        bracketed(mid(text, &st, None))
    } else {
        let ln = var(length)?;
        bracketed(mid(text, &st, Some(&ln)))
    }
}

// parts = Split(s, delim, limit): (UBound(parts) + 1) & "|" & parts(UBound(parts))
fn str_split_limit(text: &Variant, delim: &Variant, limit: &Variant) -> VbaResult<Variant> {
    let parts = split(text, Some(delim), Some(limit), MODULE)?;
    let count = ops::add(&ubound(&parts, None)?, &Variant::Integer(1), Promote::No)?;
    let last = get(&parts, &[ubound(&parts, None)?])?;
    concat(&[count, s("|"), last])
}

// t = ChrW(code) & s & ChrW(code)
// "[" & Trim(t) & "][" & LTrim(t) & "][" & RTrim(t) & "]"
fn str_trims(text: &Variant, code: &Variant) -> VbaResult<Variant> {
    let t = VbaType::String.assign(&concat(&[chr_w(code)?, text.clone(), chr_w(code)?])?)?;
    concat(&[s("["), trim(&t)?, s("]["), ltrim(&t)?, s("]["), rtrim(&t)?, s("]")])
}

// part = Mid(s, start, length)
// For i = 1 To Len(part): If i > 1 Then r = r & ",": r = r & AscW(Mid(part, i, 1)): Next
fn str_mid_units(text: &Variant, start: &Variant, length: &Variant) -> VbaResult<Variant> {
    let part = VbaType::String.assign(&mid(text, start, Some(length))?)?;
    let mut r = VbaType::String.initial();
    let Variant::Long(n) = len(&part)? else { return Ok(Variant::Null) };
    for i in 1..=n {
        if i > 1 {
            r = VbaType::String.assign(&ops::concat(&r, &s(","))?)?;
        }
        let unit = asc_w(&mid(&part, &Variant::Long(i), Some(&Variant::Integer(1)))?)?;
        r = VbaType::String.assign(&ops::concat(&r, &unit)?)?;
    }
    bracketed(Ok(r))
}

// t = s: Mid(t, start) = repl: "[" & t & "]"
fn str_mid_statement(text: &Variant, start: &Variant, repl: &Variant) -> VbaResult<Variant> {
    let mut t = VbaType::String.assign(text)?;
    mid_assign(&mut t, start, None, repl)?;
    bracketed(Ok(t))
}

#[test]
fn strings_match_excel() {
    common::check("strings", |function, args| {
        let st = |i| typed(args, i, VbaType::String);
        let lng = |i| typed(args, i, VbaType::Long);
        let a = |i| var(&arg(args, i));
        Some(cell(match function {
            "StrLen" => call!(a(0).and_then(|x| len(&x))),
            "StrLeft" => call!({
                let s0 = st(0)?;
                a(1).and_then(|k| bracketed(left(&s0, &k)))
            }),
            "StrRight" => call!({
                let s0 = st(0)?;
                a(1).and_then(|k| bracketed(right(&s0, &k)))
            }),
            "StrMid" => call!(str_mid(&st(0)?, &arg(args, 1), &arg(args, 2))),
            // Left$(x, n)
            "StrLeftDollar" => call!({
                let n = lng(1)?;
                a(0).and_then(|x| bracketed(dollar(left(&x, &n))))
            }),
            "StrInStr" => call!(instr(None, &st(0)?, &st(1)?, MODULE)),
            "StrInStrFrom" => call!({
                let (start, s1, s2, c) = (lng(0)?, st(1)?, st(2)?, lng(3)?);
                compare_arg(Some(&c), MODULE).and_then(|m| instr(Some(&start), &s1, &s2, m))
            }),
            "StrInStrRev" => call!({
                let (s1, s2) = (st(0)?, st(1)?);
                let start = typed_or(args, 2, VbaType::Long, Variant::Long(-1))?;
                let c = typed_or(args, 3, VbaType::Long, Variant::Long(0))?;
                compare_arg(Some(&c), MODULE).and_then(|m| instr_rev(&s1, &s2, Some(&start), m))
            }),
            "StrReplace" => call!({
                let (s1, find, repl) = (st(0)?, st(1)?, st(2)?);
                let start = typed_or(args, 3, VbaType::Long, Variant::Long(1))?;
                let count = typed_or(args, 4, VbaType::Long, Variant::Long(-1))?;
                let c = typed_or(args, 5, VbaType::Long, Variant::Long(0))?;
                bracketed(compare_arg(Some(&c), MODULE).and_then(|m| replace(&s1, &find, &repl, Some(&start), Some(&count), m)))
            }),
            // "[" & Join(Split(s, delim), newDelim) & "]"
            "StrSplitJoin" => call!({
                let (s1, d, nd) = (st(0)?, st(1)?, st(2)?);
                bracketed(split(&s1, Some(&d), None, MODULE).and_then(|p| join(&p, Some(&nd))))
            }),
            "StrSplitLimit" => call!(str_split_limit(&st(0)?, &st(1)?, &lng(2)?)),
            // parts = Split(s): UBound(parts) + 1
            "StrSplitDefault" => call!({
                let s1 = st(0)?;
                split(&s1, None, None, MODULE)
                    .and_then(|p| ubound(&p, None))
                    .and_then(|u| ops::add(&u, &Variant::Integer(1), Promote::No))
            }),
            "StrStrComp" => call!({
                let c = lng(2)?;
                (|| str_comp(&a(0)?, &a(1)?, compare_arg(Some(&c), MODULE)?))()
            }),
            "StrTrims" => call!(str_trims(&st(0)?, &lng(1)?)),
            "StrTrim" => call!(bracketed(trim(&st(0)?))),
            // UCase(s) & "|" & LCase(s)
            "StrCase" => call!({
                let s1 = st(0)?;
                (|| concat(&[ucase(&s1)?, s("|"), lcase(&s1)?]))()
            }),
            "StrRepeat" => call!({
                let n = lng(0)?;
                bracketed(a(1).and_then(|c| string_of(&n, &c)))
            }),
            "StrSpace" => call!(bracketed(a(0).and_then(|k| space(&k)))),
            "StrChr" => call!(chr(&lng(0)?)),
            "StrAsc" => call!(asc(&st(0)?)),
            "StrChrW" => call!(chr_w(&lng(0)?)),
            "StrAscW" => call!(asc_w(&st(0)?)),
            "StrAscWChrW" => call!(chr_w(&lng(0)?).and_then(|c| asc_w(&c))),
            "StrLike" => call!(like(&st(0)?, &st(1)?, MODULE)),
            "StrFormat" => call!({
                let f = st(1)?;
                bracketed(a(0).and_then(|x| format(&x, Some(&f))))
            }),
            "StrFormatGeneral" => call!(bracketed(a(0).and_then(|x| format(&x, None)))),
            "StrMidUnits" => call!(str_mid_units(&st(0)?, &lng(1)?, &lng(2)?)),
            "StrMidStatement" => call!(str_mid_statement(&st(0)?, &lng(1)?, &st(2)?)),
            _ => return None,
        }))
    });
}
