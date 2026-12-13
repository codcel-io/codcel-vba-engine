//! The VBA test module `compare-text.bas` (`Option Compare Text`),
//! translated as the converter will translate it, checked against Excel's
//! results in `tests/excel/compare-text.tsv`.

#![allow(clippy::redundant_closure_call)]

mod common;

use codcel_vba_engine::arrays::{lbound, ubound};
use codcel_vba_engine::compare::{compare, CompareMode, Comparison, Declared};
use codcel_vba_engine::convert::c_bool;
use codcel_vba_engine::ops::{self, Promote};
use codcel_vba_engine::strings::{compare_arg, instr, instr_rev, like, replace, split, str_comp};
use codcel_vba_engine::{VbaResult, VbaType, Variant};
use common::{arg, cell, typed};

/// The module's `Option Compare Text`.
const MODULE: CompareMode = CompareMode::Text;
const V: Declared = Declared::Variant;
const T: Declared = Declared::Typed;

fn s(text: &str) -> Variant {
    Variant::from(text)
}

fn cmp(op: Comparison, a: &Variant, b: &Variant) -> VbaResult<Variant> {
    compare(op, a, T, b, T, MODULE)
}

// Select Case s / Case "yes", "y" / Case "a" To "m" / Case Is > "x" / Case Else
fn cmp_text_select(value: &Variant) -> VbaResult<Variant> {
    let case = |test: VbaResult<Variant>| test.and_then(|v| c_bool(&v));
    Ok(if case(cmp(Comparison::Eq, value, &s("yes")))? || case(cmp(Comparison::Eq, value, &s("y")))? {
        s("yes")
    } else if case(cmp(Comparison::Ge, value, &s("a")))? && case(cmp(Comparison::Le, value, &s("m")))? {
        s("a-m")
    } else if case(cmp(Comparison::Gt, value, &s("x")))? {
        s("after x")
    } else {
        s("other")
    })
}

#[test]
fn compare_text_matches_excel() {
    common::check("compare-text", |function, args| {
        let st = |i| typed(args, i, VbaType::String);
        Some(cell(match function {
            "CmpTextEq" => call!(cmp(Comparison::Eq, &st(0)?, &st(1)?)),
            "CmpTextLess" => call!(cmp(Comparison::Lt, &st(0)?, &st(1)?)),
            "CmpTextVariantEq" => call!((|| {
                let x = VbaType::Variant.assign(&arg(args, 0))?;
                let y = VbaType::Variant.assign(&arg(args, 1))?;
                compare(Comparison::Eq, &x, V, &y, V, MODULE)
            })()),
            "CmpTextInStr" => call!(instr(None, &st(0)?, &st(1)?, MODULE)),
            // InStr(1, s, find, vbBinaryCompare)
            "CmpTextInStrBinary" => call!({
                let (a, b) = (st(0)?, st(1)?);
                compare_arg(Some(&Variant::Integer(0)), MODULE).and_then(|m| instr(Some(&Variant::Integer(1)), &a, &b, m))
            }),
            "CmpTextInStrRev" => call!(instr_rev(&st(0)?, &st(1)?, None, MODULE)),
            "CmpTextStrComp" => call!(str_comp(&st(0)?, &st(1)?, MODULE)),
            "CmpTextLike" => call!(like(&st(0)?, &st(1)?, MODULE)),
            "CmpTextReplace" => call!(replace(&st(0)?, &st(1)?, &st(2)?, None, None, MODULE)),
            // parts = Split(s, delim): UBound(parts) - LBound(parts) + 1
            "CmpTextSplitCount" => call!({
                let (a, b) = (st(0)?, st(1)?);
                (|| {
                    let parts = split(&a, Some(&b), None, MODULE)?;
                    let n = ops::sub(&ubound(&parts, None)?, &lbound(&parts, None)?, Promote::No)?;
                    ops::add(&n, &Variant::Integer(1), Promote::No)
                })()
            }),
            "CmpTextSelect" => call!(cmp_text_select(&st(0)?)),
            _ => return None,
        }))
    });
}
