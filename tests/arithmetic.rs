//! The VBA test module `arithmetic.bas`, translated as the converter
//! will translate it, checked against Excel's results in `tests/excel/arithmetic.tsv`.

mod common;

use codcel_vba_engine::boundary::to_value;
use codcel_vba_engine::compare::{compare, CompareMode, Comparison, Declared};
use codcel_vba_engine::convert::{c_bool, c_byte, c_cur, c_date, c_dbl, c_int, c_lng, c_sng, c_str};
use codcel_vba_engine::info::type_name;
use codcel_vba_engine::ops::{self, Promote};
use codcel_vba_engine::{VbaError, VbaResult, VbaType, Variant};
use common::arg;

const T: Declared = Declared::Typed;
const BINARY: CompareMode = CompareMode::Binary;

fn var(value: &Variant) -> VbaResult<Variant> {
    VbaType::Variant.assign(value)
}

fn text(s: &str) -> Variant {
    Variant::from(s)
}

/// `Select Case s` / `Case "lit"`: equality of two Strings.
fn is(s: &Variant, literal: &str) -> VbaResult<bool> {
    c_bool(&compare(Comparison::Eq, s, T, &text(literal), T, BINARY)?)
}

// Public Function ArithAdd(ByVal a As Variant, ByVal b As Variant) As Variant
fn arith_add(a: Variant, b: Variant) -> VbaResult<Variant> {
    let x = var(&a)?;
    let y = var(&b)?;
    var(&ops::add(&x, &y, Promote::Yes)?)
}

fn arith_add_type(a: Variant, b: Variant) -> VbaResult<Variant> {
    let x = var(&a)?;
    let y = var(&b)?;
    var(&type_name(&ops::add(&x, &y, Promote::Yes)?))
}

fn arith_concat(a: Variant, b: Variant) -> VbaResult<Variant> {
    let x = var(&a)?;
    let y = var(&b)?;
    var(&ops::concat(&x, &y)?)
}

fn arith_sub(a: Variant, b: Variant) -> VbaResult<Variant> {
    ops::sub(&var(&a)?, &var(&b)?, Promote::Yes)
}

fn arith_mul(a: Variant, b: Variant) -> VbaResult<Variant> {
    ops::mul(&var(&a)?, &var(&b)?, Promote::Yes)
}

fn arith_div(a: Variant, b: Variant) -> VbaResult<Variant> {
    ops::div(&var(&a)?, &var(&b)?)
}

fn arith_int_div(a: Variant, b: Variant) -> VbaResult<Variant> {
    ops::int_div(&var(&a)?, &var(&b)?, Promote::Yes)
}

fn arith_mod(a: Variant, b: Variant) -> VbaResult<Variant> {
    ops::modulo(&var(&a)?, &var(&b)?, Promote::Yes)
}

fn arith_pow(a: Variant, b: Variant) -> VbaResult<Variant> {
    ops::pow(&var(&a)?, &var(&b)?)
}

// ArithNegPow = -x ^ 2
fn arith_neg_pow(a: Variant) -> VbaResult<Variant> {
    let x = var(&a)?;
    ops::neg(&ops::pow(&x, &Variant::Integer(2))?, Promote::No)
}

fn arith_neg(a: Variant) -> VbaResult<Variant> {
    ops::neg(&var(&a)?, Promote::Yes)
}

// Dim i As Integer, j As Integer: i = a: j = b: ArithIntMul = i * j
fn arith_int_mul(a: Variant, b: Variant) -> VbaResult<Variant> {
    let i = VbaType::Integer.assign(&a)?;
    let j = VbaType::Integer.assign(&b)?;
    var(&ops::mul(&i, &j, Promote::No)?)
}

fn arith_int_mul_to_long(a: Variant, b: Variant) -> VbaResult<Variant> {
    let i = VbaType::Integer.assign(&a)?;
    let j = VbaType::Integer.assign(&b)?;
    let r = VbaType::Long.assign(&ops::mul(&i, &j, Promote::No)?)?;
    var(&r)
}

fn arith_int_mul_clng(a: Variant, b: Variant) -> VbaResult<Variant> {
    let i = VbaType::Integer.assign(&a)?;
    let j = VbaType::Integer.assign(&b)?;
    var(&ops::mul(&Variant::Long(c_lng(&i)?), &j, Promote::No)?)
}

fn arith_int_add(a: Variant, b: Variant) -> VbaResult<Variant> {
    let i = VbaType::Integer.assign(&a)?;
    let j = VbaType::Integer.assign(&b)?;
    ops::add(&i, &j, Promote::No)
}

fn arith_long_mul(a: Variant, b: Variant) -> VbaResult<Variant> {
    let i = VbaType::Long.assign(&a)?;
    let j = VbaType::Long.assign(&b)?;
    ops::mul(&i, &j, Promote::No)
}

fn arith_long_add(a: Variant, b: Variant) -> VbaResult<Variant> {
    let i = VbaType::Long.assign(&a)?;
    let j = VbaType::Long.assign(&b)?;
    ops::add(&i, &j, Promote::No)
}

fn arith_byte_sub(a: Variant, b: Variant) -> VbaResult<Variant> {
    let i = VbaType::Byte.assign(&a)?;
    let j = VbaType::Byte.assign(&b)?;
    ops::sub(&i, &j, Promote::No)
}

// x = CInt(a): y = CInt(b): r = x * y: TypeName(r) & " " & CStr(r)
fn arith_var_int_mul(a: Variant, b: Variant) -> VbaResult<Variant> {
    let x = var(&Variant::Integer(c_int(&a)?))?;
    let y = var(&Variant::Integer(c_int(&b)?))?;
    let r = var(&ops::mul(&x, &y, Promote::Yes)?)?;
    ops::concat(&ops::concat(&type_name(&r), &text(" "))?, &Variant::String(c_str(&r)?))
}

fn arith_var_long_add(a: Variant, b: Variant) -> VbaResult<Variant> {
    let x = var(&Variant::Long(c_lng(&a)?))?;
    let y = var(&Variant::Long(c_lng(&b)?))?;
    let r = var(&ops::add(&x, &y, Promote::Yes)?)?;
    ops::concat(&ops::concat(&type_name(&r), &text(" "))?, &Variant::String(c_str(&r)?))
}

fn arith_result_type(op: Variant, ta: Variant, tb: Variant) -> VbaResult<Variant> {
    let op = VbaType::String.assign(&op)?;
    let ta = VbaType::String.assign(&ta)?;
    let tb = VbaType::String.assign(&tb)?;
    let x = var(&make_typed(&ta, &VbaType::Double.assign(&Variant::Integer(3))?)?)?;
    let y = var(&make_typed(&tb, &VbaType::Double.assign(&Variant::Integer(2))?)?)?;
    let r = if is(&op, "+")? {
        ops::add(&x, &y, Promote::Yes)?
    } else if is(&op, "-")? {
        ops::sub(&x, &y, Promote::Yes)?
    } else if is(&op, "*")? {
        ops::mul(&x, &y, Promote::Yes)?
    } else if is(&op, "/")? {
        ops::div(&x, &y)?
    } else if is(&op, "\\")? {
        ops::int_div(&x, &y, Promote::Yes)?
    } else if is(&op, "Mod")? {
        ops::modulo(&x, &y, Promote::Yes)?
    } else if is(&op, "^")? {
        ops::pow(&x, &y)?
    } else if is(&op, "&")? {
        ops::concat(&x, &y)?
    } else {
        return Err(VbaError::new(5));
    };
    var(&type_name(&r))
}

// Private Function MakeTyped(ByVal t As String, ByVal n As Double) As Variant
fn make_typed(t: &Variant, n: &Variant) -> VbaResult<Variant> {
    Ok(if is(t, "Byte")? {
        Variant::Byte(c_byte(n)?)
    } else if is(t, "Integer")? {
        Variant::Integer(c_int(n)?)
    } else if is(t, "Long")? {
        Variant::Long(c_lng(n)?)
    } else if is(t, "Single")? {
        Variant::Single(c_sng(n)?)
    } else if is(t, "Double")? {
        Variant::Double(c_dbl(n)?)
    } else if is(t, "Currency")? {
        Variant::Currency(c_cur(n)?)
    } else if is(t, "Date")? {
        Variant::Date(c_date(n)?)
    } else if is(t, "String")? {
        Variant::String(c_str(n)?)
    } else if is(t, "Boolean")? {
        Variant::Boolean(c_bool(n)?)
    } else if is(t, "Empty")? {
        Variant::Empty
    } else {
        return Err(VbaError::new(5));
    })
}

fn arith_logic(op: Variant, a: Variant, b: Variant) -> VbaResult<Variant> {
    let op = VbaType::String.assign(&op)?;
    let x = var(&a)?;
    let y = var(&b)?;
    if is(&op, "And")? {
        ops::and(&x, &y)
    } else if is(&op, "Or")? {
        ops::or(&x, &y)
    } else if is(&op, "Xor")? {
        ops::xor(&x, &y)
    } else if is(&op, "Eqv")? {
        ops::eqv(&x, &y)
    } else if is(&op, "Imp")? {
        ops::imp(&x, &y)
    } else if is(&op, "Not")? {
        ops::not(&x)
    } else {
        Err(VbaError::new(5))
    }
}

// Dim x As Double, y As Double, z As Double ... ArithSumEquals = (x + y = z)  [As Boolean]
fn arith_sum_equals(a: Variant, b: Variant, c: Variant) -> VbaResult<Variant> {
    let x = VbaType::Double.assign(&a)?;
    let y = VbaType::Double.assign(&b)?;
    let z = VbaType::Double.assign(&c)?;
    VbaType::Boolean.assign(&compare(Comparison::Eq, &ops::add(&x, &y, Promote::No)?, T, &z, T, BINARY)?)
}

fn arith_cur_sum_equals(a: Variant, b: Variant, c: Variant) -> VbaResult<Variant> {
    let x = VbaType::Currency.assign(&a)?;
    let y = VbaType::Currency.assign(&b)?;
    let z = VbaType::Currency.assign(&c)?;
    VbaType::Boolean.assign(&compare(Comparison::Eq, &ops::add(&x, &y, Promote::No)?, T, &z, T, BINARY)?)
}

// (x + y * z) & "|" & (x * y \ z) & "|" & (x Mod y \ z) & "|" & x + y & z
fn arith_precedence(a: Variant, b: Variant, c: Variant) -> VbaResult<Variant> {
    let (x, y, z) = (var(&a)?, var(&b)?, var(&c)?);
    let p = Promote::Yes;
    let first = ops::add(&x, &ops::mul(&y, &z, p)?, p)?;
    let second = ops::int_div(&ops::mul(&x, &y, p)?, &z, p)?;
    let third = ops::modulo(&x, &ops::int_div(&y, &z, p)?, p)?;
    let bar = text("|");
    let mut r = ops::concat(&first, &bar)?;
    r = ops::concat(&r, &second)?;
    r = ops::concat(&r, &bar)?;
    r = ops::concat(&r, &third)?;
    r = ops::concat(&r, &bar)?;
    r = ops::concat(&r, &ops::add(&x, &y, p)?)?;
    ops::concat(&r, &z)
}

#[test]
fn arithmetic_matches_excel() {
    common::check("arithmetic", |function, args| {
        let a = |i| arg(args, i);
        Some(to_value(match function {
            "ArithAdd" => arith_add(a(0), a(1)),
            "ArithAddType" => arith_add_type(a(0), a(1)),
            "ArithConcat" => arith_concat(a(0), a(1)),
            "ArithSub" => arith_sub(a(0), a(1)),
            "ArithMul" => arith_mul(a(0), a(1)),
            "ArithDiv" => arith_div(a(0), a(1)),
            "ArithIntDiv" => arith_int_div(a(0), a(1)),
            "ArithMod" => arith_mod(a(0), a(1)),
            "ArithPow" => arith_pow(a(0), a(1)),
            "ArithNegPow" => arith_neg_pow(a(0)),
            "ArithNeg" => arith_neg(a(0)),
            "ArithIntMul" => arith_int_mul(a(0), a(1)),
            "ArithIntMulToLong" => arith_int_mul_to_long(a(0), a(1)),
            "ArithIntMulCLng" => arith_int_mul_clng(a(0), a(1)),
            "ArithIntAdd" => arith_int_add(a(0), a(1)),
            "ArithLongMul" => arith_long_mul(a(0), a(1)),
            "ArithLongAdd" => arith_long_add(a(0), a(1)),
            "ArithByteSub" => arith_byte_sub(a(0), a(1)),
            "ArithVarIntMul" => arith_var_int_mul(a(0), a(1)),
            "ArithVarLongAdd" => arith_var_long_add(a(0), a(1)),
            "ArithResultType" => arith_result_type(a(0), a(1), a(2)),
            "ArithLogic" => arith_logic(a(0), a(1), a(2)),
            "ArithSumEquals" => arith_sum_equals(a(0), a(1), a(2)),
            "ArithCurSumEquals" => arith_cur_sum_equals(a(0), a(1), a(2)),
            "ArithPrecedence" => arith_precedence(a(0), a(1), a(2)),
            _ => return None,
        }))
    });
}
