//! `WorksheetFunction.X(…)` and `Application.X(…)`: Excel's own functions
//! called from VBA, computed by the calculation engine so VBA and the
//! worksheet agree.
//!
//! The two forms differ only when Excel's function fails: `WorksheetFunction`
//! raises run-time error 1004 (an unhandled one shows `#VALUE!`),
//! `Application` returns the error value, which `IsError` can test. A result
//! that is a cell holding an error (`Index` of a `#N/A` cell) is a value, not
//! a failure, in both forms. A function Excel's `WorksheetFunction` doesn't
//! have (`Mod`) is error 438.
//!
//! Which arguments count follows Excel: in a Range (a reference) or a VBA
//! array only numbers count and an error cell is the result; a single value
//! passed directly counts if it reads as a number (`"2"`, TRUE as 1, Empty as
//! 0) and is `#VALUE!` if it doesn't.

use crate::boundary::{error_number, excel_error, to_cell_value};
use crate::convert::c_lng;
use crate::error::{VbaError, VbaResult};
use crate::variant::{Object, Range, Variant};
use crate::worksheet_arrays as arrays;
use codcel_calculation_engine::condition_base;
use codcel_calculation_engine::excel_error::ExcelError;
use codcel_calculation_engine::lookup_and_reference::codcel_h_lookup::codcel_h_lookup;
use codcel_calculation_engine::lookup_and_reference::codcel_lookup::codcel_lookup;
use codcel_calculation_engine::lookup_and_reference::codcel_v_lookup::codcel_v_lookup;
use codcel_calculation_engine::lookup_and_reference::lookup_match::{approximate_order, approximate_position, LookupMatcher};
use codcel_calculation_engine::maths::codcel_power::codcel_power;
use codcel_calculation_engine::maths::codcel_round::codcel_round;
use codcel_calculation_engine::maths::codcel_sum::codcel_sum;
use codcel_calculation_engine::statistical::codcel_average::codcel_average;
use codcel_calculation_engine::statistical::codcel_max::codcel_max;
use codcel_calculation_engine::value::Value;
use std::error::Error;

/// How the function was called.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Form {
    /// `WorksheetFunction.X` / `Application.WorksheetFunction.X`: a failure raises 1004.
    WorksheetFunction,
    /// `Application.X`: a failure is returned as an error value.
    Application,
}

/// `WorksheetFunction.<name>(args)` or `Application.<name>(args)`.
pub fn call(name: &str, args: &[Variant], form: Form) -> VbaResult<Variant> {
    // Arguments left out at the end (a missing Optional passed on) are left out.
    let given = args.iter().rposition(|a| !matches!(a, Variant::Missing)).map_or(0, |i| i + 1);
    let args = &args[..given];
    let unread = |a: &Variant| matches!(a, Variant::Object(Object::Range(r)) if r.unread);
    if args.iter().any(unread) {
        let loaded: VbaResult<Vec<Variant>> = args
            .iter()
            .map(|a| match a {
                Variant::Object(Object::Range(r)) => Ok(Variant::Object(Object::Range(r.loaded()?.into_owned()))),
                other => Ok(other.clone()),
            })
            .collect();
        return call(name, &loaded?, form);
    }
    let passed = crate::worksheet_passed::as_passed(name, args, form == Form::WorksheetFunction)?;
    let args = passed.as_deref().unwrap_or(args);
    let several = |a: &Variant| matches!(a, Variant::Object(Object::Range(r)) if !r.more.is_empty());
    let evaluated = if args.iter().any(several) { evaluate_areas(name, args)? } else { evaluate(name, args)? };
    match evaluated {
        // The type of most members' result can't be an array.
        Ok(Variant::Array(_)) if form == Form::WorksheetFunction && !ANY_RESULT.contains(&name.to_ascii_lowercase().as_str()) => {
            Err(VbaError::type_mismatch())
        }
        // A whole column holds its cells only down to the sheet's last used
        // one: the rest are blank, which COUNTBLANK counts.
        Ok(Variant::Double(n)) if name.eq_ignore_ascii_case("CountBlank") => Ok(Variant::Double(n + unheld(args))),
        // So do COUNTIF and COUNTIFS when the criteria are true of a blank cell.
        Ok(Variant::Double(n)) if name.eq_ignore_ascii_case("CountIf") || name.eq_ignore_ascii_case("CountIfs") => {
            Ok(Variant::Double(n + unheld_counted(name, args)))
        }
        Ok(value) => Ok(value),
        Err(error) => match form {
            Form::WorksheetFunction => Err(unable_to_get(name)),
            Form::Application => Ok(Variant::Error(error_number(error))),
        },
    }
}

/// The members of Excel's `WorksheetFunction` that give a Variant; the others
/// give a number, text or a Boolean.
const ANY_RESULT: &[&str] = &[
    "choose", "dget", "encodeurl", "filter", "filterxml", "frequency", "growth", "hlookup", "iferror", "ifna",
    "index", "linest", "logest", "lookup", "minverse", "mmult", "mode_mult", "munit", "randarray", "rtd",
    "sequence", "single", "sort", "sortby", "stockhistory", "transpose", "trend", "unique", "vlookup",
    "webservice", "xlookup",
];

/// Functions that take any number of ranges: each area is one of them.
const EACH_AREA: &[&str] = &[
    "sum", "average", "min", "max", "count", "counta", "product", "var", "varp", "var_s", "var_p", "stdev", "stdevp",
    "stdev_s", "stdev_p", "devsq", "avedev", "sumsq", "geomean", "harmean", "skew", "skew_p", "kurt", "median", "mode",
    "mode_sngl", "and", "or", "xor", "npv", "subtotal", "aggregate",
];

/// Functions that read a list of numbers from one range: the areas' cells are
/// one list.
const ONE_LIST: &[&str] = &[
    "large", "small", "percentile", "percentile_inc", "percentile_exc", "quartile", "quartile_inc", "quartile_exc",
    "percentrank", "percentrank_inc", "percentrank_exc", "trimmean", "ztest", "z_test", "rank", "rank_eq", "rank_avg",
    "frequency", "irr",
];

/// [`evaluate`] for a call with a Range of several areas, which most
/// functions fail for.
fn evaluate_areas(name: &str, args: &[Variant]) -> VbaResult<Result<Variant, ExcelError>> {
    let lower = name.to_ascii_lowercase();
    let mut given: Vec<Variant> = Vec::with_capacity(args.len());
    // `Index(r, 2, 1, 2)`: of the second area.
    if lower == "index" {
        if let Some(Variant::Object(Object::Range(r))) = args.first() {
            let wanted = args.get(3).map_or(Ok(1), |n| crate::convert::c_lng(&n.default_value()))?;
            let areas = r.areas();
            let Some(area) = usize::try_from(wanted).ok().and_then(|n| areas.get(n.wrapping_sub(1))) else {
                return Ok(Err(ExcelError::Ref));
            };
            given.push(Variant::Object(Object::Range(area.clone())));
            given.extend(args.iter().skip(1).take(2).cloned());
            return evaluate(name, &given);
        }
    }
    for arg in args {
        match arg {
            Variant::Object(Object::Range(r)) if !r.more.is_empty() => {
                let areas = r.areas().iter().map(|a| a.loaded().map(|a| a.into_owned())).collect::<VbaResult<Vec<_>>>()?;
                if EACH_AREA.contains(&lower.as_str()) {
                    given.extend(areas.into_iter().map(|a| Variant::Object(Object::Range(a))));
                } else if ONE_LIST.contains(&lower.as_str()) {
                    let cells = areas.into_iter().flat_map(|a| a.values).flatten().map(|v| vec![v]).collect();
                    given.push(Variant::Object(Object::Range(Range::new(cells))));
                } else if matches!(lower.as_str(), "match" | "vlookup" | "hlookup" | "lookup" | "xmatch") {
                    return Ok(Err(ExcelError::Na));
                } else {
                    return Ok(Err(ExcelError::Value));
                }
            }
            other => given.push(other.clone()),
        }
    }
    evaluate(name, &given)
}

/// The cells of whole columns or rows among `args` that the Ranges don't
/// hold (past the sheet's last used cell, so blank).
fn unheld(args: &[Variant]) -> f64 {
    args.iter()
        .map(|arg| match arg {
            Variant::Object(Object::Range(range)) => {
                let held: usize = range.values.iter().map(Vec::len).sum();
                (range.rows() * range.columns()).saturating_sub(held) as f64
            }
            _ => 0.0,
        })
        .sum()
}

/// The cells the Ranges of COUNTIF or COUNTIFS don't hold, when a blank cell in each would be counted.
fn unheld_counted(name: &str, args: &[Variant]) -> f64 {
    let ranges = || args.iter().step_by(2);
    let missing = ranges().map(|range| unheld(std::slice::from_ref(range))).fold(f64::INFINITY, f64::min);
    if !(missing.is_finite() && missing > 0.0) {
        return 0.0;
    }
    let blank = crate::boundary::range(&[vec![Value::None]], (1, 1), None);
    let probe: Vec<Variant> = args.iter().enumerate().map(|(i, arg)| if i % 2 == 0 { blank.clone() } else { arg.clone() }).collect();
    match evaluate(name, &probe) {
        Ok(Ok(Variant::Double(1.0))) => missing,
        _ => 0.0,
    }
}

/// Run-time error 1004, what `WorksheetFunction.X` raises when Excel's
/// function fails.
pub fn unable_to_get(function: &str) -> VbaError {
    VbaError::with_description(1004, format!("Unable to get the {function} property of the WorksheetFunction class"))
}

/// The function's result, or the Excel error it fails with. The outer error
/// is a VBA error (438 for a function Excel doesn't have).
pub(crate) fn evaluate(name: &str, args: &[Variant]) -> VbaResult<Result<Variant, ExcelError>> {
    let lower = name.to_ascii_lowercase();
    // A blank criterion is 0, and doesn't count blank cells.
    let is_criterion = |i: usize| match lower.as_str() {
        "countif" | "sumif" | "averageif" => i == 1,
        "countifs" => i % 2 == 1,
        "sumifs" | "averageifs" | "maxifs" | "minifs" => i > 0 && i.is_multiple_of(2),
        _ => false,
    };
    let is_blank = |(i, arg): (usize, &Variant)| is_criterion(i) && size_of(args, i) == (1, 1) && single(arg) == Variant::Empty;
    let with_zeros: Vec<Variant>;
    let args = if args.iter().enumerate().any(is_blank) {
        with_zeros = args.iter().enumerate().map(|(i, arg)| if is_blank((i, arg)) { Variant::Double(0.0) } else { arg.clone() }).collect();
        &with_zeros[..]
    } else {
        args
    };
    let arg = |i: usize| args.get(i).cloned().unwrap_or(Variant::Missing);
    if let Some(result) = arrays::call(&lower, args) {
        return Ok(result);
    }
    if matches!(lower.as_str(), "trend" | "growth" | "linest" | "logest") {
        // As many known x values as y values, along the same line.
        if let (Some((rows, columns)), Some(x)) = (args.first().map(|_| size_of(args, 0)), given(args.get(1)).map(|_| size_of(args, 1))) {
            let fits = x == (rows, columns) || (columns == 1 && x.0 == rows) || (rows == 1 && x.1 == columns);
            if !fits {
                return Ok(Err(ExcelError::Ref));
            }
        }
    }
    let holidays = crate::worksheet_passed::holidays_read(&lower, args);
    let args = holidays.as_deref().unwrap_or(args);
    let one = |args: &[Variant]| evaluate(name, args).unwrap_or(Err(ExcelError::Value));
    if let Some(result) = arrays::for_each(&lower, args, one) {
        return Ok(result);
    }
    let result = match lower.as_str() {
        "sum" => numbers(args).and_then(|n| engine(codcel_sum(n))).map(Variant::Double),
        "max" => numbers(args).and_then(|n| engine(codcel_max(n))).map(Variant::Double),
        "min" => numbers(args).map(|n| Variant::Double(if n.is_empty() { 0.0 } else { n.into_iter().fold(f64::INFINITY, f64::min) })),
        "average" => numbers(args).and_then(|n| {
            if n.is_empty() {
                Err(ExcelError::Div0)
            } else {
                engine(codcel_average(n)).map(Variant::Double)
            }
        }),
        "count" => Ok(Variant::Double(count(args, is_number, |v| scalar(v).is_ok()) as f64)),
        // An array's blanks count, a sheet's don't.
        "counta" => {
            let arrays: usize = args.iter().map(|arg| if let Variant::Array(array) = arg { array.items.len() } else { 0 }).sum();
            let others: Vec<Variant> = args.iter().filter(|arg| !matches!(arg, Variant::Array(_))).cloned().collect();
            Ok(Variant::Double((arrays + count(&others, |v| !matches!(v, Variant::Empty), |_| true)) as f64))
        }
        "power" => power(&arg(0), &arg(1)),
        "round" => arrays::each(&arg(0), |x| {
            let x = scalar(x)?;
            let d = scalar(&arg(1))?.trunc();
            engine(codcel_round(x, d as i32)).map(Variant::Double)
        }),
        "vlookup" => arrays::each(&arg(0), |key| vlookup(key, &arg(1), &arg(2), args.get(3))),
        "match" => arrays::each(&arg(0), |key| lookup_position(key, &arg(1), args.get(2))),
        "hlookup" => arrays::each(&arg(0), |key| hlookup(key, &arg(1), &arg(2), args.get(3))),
        "lookup" if args.len() == 2 || !arrays::is_several(&arg(0)) => lookup(&arg(0), &arg(1), args.get(2)),
        "lookup" => arrays::each(&arg(0), |key| lookup(key, &arg(1), args.get(2))),
        "iserr" => Ok(Variant::Boolean(matches!(single(&arg(0)), Variant::Error(n) if n != NA))),
        "iserror" => Ok(Variant::Boolean(matches!(single(&arg(0)), Variant::Error(_)))),
        "isna" => Ok(Variant::Boolean(matches!(single(&arg(0)), Variant::Error(NA)))),
        "islogical" => Ok(Variant::Boolean(matches!(single(&arg(0)), Variant::Boolean(_)))),
        "istext" => Ok(Variant::Boolean(matches!(single(&arg(0)), Variant::String(_)))),
        "isnontext" => Ok(Variant::Boolean(!matches!(single(&arg(0)), Variant::String(_)))),
        "isnumber" => Ok(Variant::Boolean(is_number(&single(&arg(0))))),
        "iseven" | "isodd" => parity(&arg(0), name.eq_ignore_ascii_case("iseven")),
        "iferror" => arrays::each(&arg(0), |value| match value {
            Variant::Error(_) => Ok(excels(&single(&arg(1)))),
            value => Ok(excels(value)),
        }),
        "sumifs" | "countifs" | "averageifs" | "maxifs" | "minifs" => ifs(&lower, args),
        "ifna" => arrays::each(&arg(0), |value| match value {
            Variant::Error(NA) => Ok(excels(&single(&arg(1)))),
            value => Ok(excels(value)),
        }),
        "isformula" => crate::cells::is_formula(&arg(0)).map_err(|_| ExcelError::Value),
        // Bytes are characters outside the double-byte languages.
        bytes @ ("findb" | "searchb" | "replaceb") => match generated(&bytes[..bytes.len() - 1], args) {
            Some(result) => result,
            None => return Err(VbaError::new(438)),
        },
        total @ ("subtotal" | "aggregate") => match generated(total, &counted_cells(total, args)) {
            Some(result) => result,
            None => return Err(VbaError::new(438)),
        },
        other => match generated(other, args) {
            Some(result) => result,
            None => return Err(VbaError::new(438)),
        },
    };
    // `Trend` and `Growth` give a row for a row of new or known values. A list of results is a column here.
    let along_row = matches!(lower.as_str(), "trend" | "growth")
        && [2, 1, 0].iter().find_map(|i| given(args.get(*i))).is_some_and(|v| table(v).len() == 1);
    // A date these give is its number.
    let number = |value: Variant| match value {
        Variant::Date(serial) if matches!(lower.as_str(), "edate" | "eomonth" | "workday" | "workday_intl") => Variant::Double(serial),
        value => value,
    };
    Ok(result.map(number).map(|value| match value {
        Variant::Array(array) if along_row && matches!(array.bounds[..], [_, (first, last)] if first == last) => arrays::transposed(&Variant::Array(array)),
        Variant::Array(_) => value,
        value if arrays::ARRAYS.contains(&lower.as_str()) => arrays::rows_of(vec![vec![value]]),
        value => value,
    }))
}

/// The arguments of `Subtotal` or `Aggregate` without the cells Excel leaves
/// out of their Ranges, as far as the Ranges' sheets know them (see
/// [`crate::variant::LeftOut`]): hidden rows, and cells whose own formula is a
/// total. An array counts every value.
fn counted_cells(name: &str, args: &[Variant]) -> Vec<Variant> {
    let number = |i: usize| args.get(i).and_then(|v| scalar(&single(v)).ok()).map(|n| n.trunc() as i64);
    // Whether hidden rows are left out: always, or only on a sheet with a filter.
    let (hidden, filtered, totals, ranges) = if name == "subtotal" {
        (matches!(number(0), Some(101..=111)), matches!(number(0), Some(1..=11)), true, 1..args.len())
    } else {
        let option = number(1);
        // LARGE and those after it take one range and then a number.
        let end = if number(0).is_some_and(|function| function >= 14) { args.len().min(3) } else { args.len() };
        (matches!(option, Some(1 | 3 | 5 | 7)), false, matches!(option, Some(0..=3)), 2..end)
    };
    let counted = |range: &Range| {
        let (Some((top, left)), Some(sheet)) = (range.origin, range.sheet.as_ref()) else { return None };
        // A macro's sheet knows which rows are hidden and which cells have totals now.
        let left_out = match (sheet.left_out(), sheet.live()) {
            (_, Some(_)) => Default::default(),
            (Some(left_out), None) => left_out,
            (None, None) => return None,
        };
        let is_total = |row: u32, column: u32| match sheet.live() {
            Some(live) => live.is_total(row, column),
            None => left_out.is_total(row, column),
        };
        let is_hidden = |row: u32| match sheet.live() {
            Some(live) => (hidden || filtered) && live.leaves_out(row, hidden),
            None => (hidden || (filtered && left_out.filtered)) && left_out.is_hidden(row),
        };
        let mut cells = Vec::new();
        for (row, line) in (top..).zip(&range.values) {
            if is_hidden(row) {
                continue;
            }
            cells.extend((left..).zip(line).filter(|(column, _)| !(totals && is_total(row, *column))).map(|(_, cell)| cell.clone()));
        }
        Some(Variant::Object(Object::Range(Range::new(vec![cells]))))
    };
    args.iter()
        .enumerate()
        .map(|(i, arg)| match arg {
            Variant::Object(Object::Range(range)) if ranges.contains(&i) => counted(range).unwrap_or_else(|| arg.clone()),
            _ => arg.clone(),
        })
        .collect()
}

/// `#N/A`'s error number.
const NA: i32 = 2042;

/// A function of the generated table ([`crate::worksheet_table`]), with the
/// VBA's format and strictness.
fn generated(name: &str, args: &[Variant]) -> Option<Result<Variant, ExcelError>> {
    let result = crate::settings::current_vba_format(|vf, strict| crate::worksheet_table::call(name, args, vf, strict))?;
    let result = outcome(result);
    // `Dollar` and `Fixed` of a number, as the caller's locale writes them. Not `Text`: its
    // pattern is in the symbols of the VBA's locale.
    let written = matches!(name, "dollar" | "usdollar" | "fixed") && args.first().is_some_and(|a| is_number(&single(a)));
    match result {
        Ok(Variant::String(text)) if written && crate::regional::Locales::current().caller.is_some() => {
            let shown = crate::settings::current(|s| {
                crate::worksheet_table::call(name, args, &s.value_format, s.strict_type_conversion)
            });
            Some(Ok(Variant::String(match shown.map(outcome) {
                Some(Ok(Variant::String(shown))) => text.shown_as(&shown.to_string_lossy()),
                _ => text,
            })))
        }
        other => Some(other),
    }
}

/// The engine's own message when a function of the generated table fails
/// (for finding the engine code that fails while comparing with Excel).
#[doc(hidden)]
pub fn engine_message(name: &str, args: &[Variant]) -> Option<String> {
    let given = args.iter().rposition(|a| !matches!(a, Variant::Missing)).map_or(0, |i| i + 1);
    let result = crate::settings::current_vba_format(|vf, strict| {
        crate::worksheet_table::call(&name.to_ascii_lowercase(), &args[..given], vf, strict)
    })?;
    result.err().map(|e| e.to_string())
}

/// An engine result as the function's: an error value is a failure.
fn outcome(result: Result<Value, Box<dyn Error + Send + Sync>>) -> Result<Variant, ExcelError> {
    match engine(result) {
        Ok(Value::Error(e)) => Err(e),
        Ok(value) => Ok(from_engine(value)),
        Err(e) => Err(e),
    }
}

// The arguments packed as generated formula code packs them for the engine
// (`build_function_call_parameter_list` in the transpiler).

/// A single value: a one-cell Range is its value, a larger one or a VBA
/// array an area; left out is `Value::None`.
pub(crate) fn value_arg(args: &[Variant], i: usize) -> Value {
    match args.get(i) {
        None | Some(Variant::Missing) => Value::None,
        Some(Variant::Object(Object::Range(range))) if range.rows() == 1 && range.columns() == 1 => {
            to_cell_value(&range.values[0][0])
        }
        Some(v @ (Variant::Object(Object::Range(_)) | Variant::Array(_))) => Value::AreaValue(table(v)),
        Some(other) => to_cell_value(other),
    }
}

/// An array parameter: a Range or array as an area, a value as it is.
pub(crate) fn area_arg(args: &[Variant], i: usize) -> Value {
    match args.get(i) {
        None | Some(Variant::Missing) => Value::None,
        Some(v @ (Variant::Object(Object::Range(_)) | Variant::Array(_))) => Value::AreaValue(table(v)),
        Some(other) => to_cell_value(other),
    }
}

/// The last array parameter given several arguments (`NPV(rate, a, b, c)`):
/// one area, a row per value.
pub(crate) fn variadic_area(args: &[Variant], i: usize) -> Value {
    if args.len() <= i + 1 {
        return area_arg(args, i);
    }
    let mut rows = Vec::new();
    for arg in &args[i..] {
        match arg {
            Variant::Object(Object::Range(_)) | Variant::Array(_) => rows.extend(table(arg)),
            other => rows.push(vec![to_cell_value(other)]),
        }
    }
    Value::AreaValue(rows)
}

/// The arguments from `i` on, for a range parameter. A function that reads
/// references (`reads`) gets each Range or VBA array as a reference, whose
/// text is skipped; others get areas.
pub(crate) fn rest_args(args: &[Variant], i: usize, reads: bool) -> Vec<Value> {
    args.iter()
        .skip(i)
        .filter(|a| !matches!(a, Variant::Missing))
        .map(|arg| match arg {
            Variant::Object(Object::Range(_)) | Variant::Array(_) if reads => {
                Value::VecValue(table(arg).into_iter().flatten().collect())
            }
            Variant::Object(Object::Range(_)) | Variant::Array(_) => Value::AreaValue(table(arg)),
            other => to_cell_value(other),
        })
        .collect()
}

/// Every argument as an area, in one list (`SUMPRODUCT(a, b, …)`).
pub(crate) fn multiple_area(args: &[Variant]) -> Value {
    Value::VecValue(args.iter().map(|a| Value::AreaValue(table(a))).collect())
}

/// `SUMIFS`/`AVERAGEIFS(range, criteria_range1, criteria1, …)` and
/// `COUNTIFS(criteria_range1, criteria1, …)`: the criteria pairs as one list.
fn ifs(name: &str, args: &[Variant]) -> Result<Variant, ExcelError> {
    let first = if name == "countifs" { 0 } else { 1 };
    if args.len() < first + 2 || !(args.len() - first).is_multiple_of(2) {
        return Err(ExcelError::Value);
    }
    // Excel: ranges of different sizes are an error. Whole columns have the same size.
    let mut sizes = (0..first).chain((first..args.len()).step_by(2)).map(|i| size_of(args, i));
    let size = sizes.next();
    if sizes.any(|other| Some(other) != size) {
        return Err(ExcelError::Value);
    }
    let criteria: Vec<Value> = (first..args.len())
        .map(|i| if (i - first) % 2 == 0 { area_arg(args, i) } else { value_arg(args, i) })
        .collect();
    let criteria = Value::VecValue(criteria);
    outcome(crate::settings::current_vba_format(|vf, strict| match name {
        "sumifs" => condition_base::sum_ifs(area_arg(args, 0), criteria, strict, vf),
        "averageifs" => condition_base::average_ifs(area_arg(args, 0), criteria, strict, vf),
        "maxifs" => condition_base::max_ifs(area_arg(args, 0), criteria, strict, vf),
        "minifs" => condition_base::min_ifs(area_arg(args, 0), criteria, strict, vf),
        _ => condition_base::count_ifs(criteria, vf),
    }))
}

/// The rows and columns of a range parameter.
fn size_of(args: &[Variant], i: usize) -> (usize, usize) {
    if let Some(Variant::Object(Object::Range(range))) = args.get(i) {
        if let Some(size) = range.size {
            return size;
        }
    }
    let cells = args.get(i).map(table).unwrap_or_default();
    (cells.len(), cells.first().map_or(0, Vec::len))
}

/// A value argument: a Range's top-left cell, anything else as it is.
pub(crate) fn single(value: &Variant) -> Variant {
    match value {
        Variant::Object(Object::Range(range)) => range.values.first().and_then(|row| row.first()).cloned().unwrap_or(Variant::Empty),
        other => other.clone(),
    }
}

fn is_number(value: &Variant) -> bool {
    matches!(
        value,
        Variant::Byte(_) | Variant::Integer(_) | Variant::Long(_) | Variant::LongLong(_) | Variant::Single(_) | Variant::Double(_) | Variant::Currency(_) | Variant::Decimal(_) | Variant::Date(_)
    )
}

/// Excel's `ISEVEN`/`ISODD`: the number truncated; text that isn't a number is `#VALUE!`.
fn parity(value: &Variant, even: bool) -> Result<Variant, ExcelError> {
    let n = scalar(&single(value))?.trunc();
    Ok(Variant::Boolean((n % 2.0 == 0.0) == even))
}

/// Excel's `HLOOKUP(key, table, row[, approximate])`.
fn hlookup(key: &Variant, range: &Variant, row: &Variant, approximate: Option<&Variant>) -> Result<Variant, ExcelError> {
    let key = lookup_key(key);
    let approximate = match given(approximate) {
        None => None,
        Some(v) => Some(scalar(v)? != 0.0),
    };
    // Excel looks the key up before it checks the index: a key not found is #N/A. A found key
    // with a text or error index is #REF! (=VLOOKUP(3, T2:U6, "x", FALSE) and
    // =VLOOKUP(3, T2:U6, #N/A, FALSE) are #REF! in Excel), and with an index below 1 #VALUE!.
    let index = match whole(row) {
        Ok(index) if index >= 1 => index,
        index => {
            engine(codcel_h_lookup(key, searched(range), 1, approximate))?;
            return Err(if index.is_ok() { ExcelError::Value } else { ExcelError::Ref });
        }
    };
    engine(codcel_h_lookup(key, searched(range), index, approximate)).map(from_engine)
}

/// Excel's `LOOKUP(key, vector[, result])`.
fn lookup(key: &Variant, vector: &Variant, result: Option<&Variant>) -> Result<Variant, ExcelError> {
    let key = lookup_key(key);
    let flat = |v: &Variant| searched(v).into_iter().flatten().collect::<Vec<Value>>();
    engine(codcel_lookup(key, flat(vector), given(result).map(flat))).map(from_engine)
}

pub(crate) fn engine<T>(result: Result<T, Box<dyn Error + Send + Sync>>) -> Result<T, ExcelError> {
    result.map_err(|e| ExcelError::from_err(e.as_ref()))
}

/// The cells of a Range or the items of an array, or the value itself.
fn elements(value: &Variant) -> Vec<Variant> {
    match value {
        Variant::Object(Object::Range(range)) => range.values.iter().flatten().cloned().collect(),
        Variant::Array(array) => array.items.clone(),
        other => vec![other.clone()],
    }
}

/// The numbers of numeric aggregate arguments (`SUM`, `MAX`, `AVERAGE`).
fn numbers(args: &[Variant]) -> Result<Vec<f64>, ExcelError> {
    let mut out = Vec::new();
    for arg in args.iter().filter(|a| !matches!(a, Variant::Missing)) {
        match arg {
            Variant::Object(_) | Variant::Array(_) => {
                for item in elements(arg) {
                    match item {
                        Variant::Error(n) => return Err(excel_error(n)),
                        Variant::Double(x) | Variant::Date(x) => out.push(x),
                        Variant::Currency(c) => out.push(c.to_f64()),
                        Variant::Decimal(d) => out.push(d.to_f64()),
                        Variant::Integer(n) => out.push(f64::from(n)),
                        Variant::Long(n) => out.push(f64::from(n)),
                        Variant::LongLong(n) => out.push(n as f64),
                        Variant::Single(n) => out.push(f64::from(n)),
                        Variant::Byte(n) => out.push(f64::from(n)),
                        _ => {}
                    }
                }
            }
            single => out.push(scalar(single)?),
        }
    }
    Ok(out)
}

/// One value passed directly, as Excel reads a number: TRUE is 1, Empty 0,
/// text if it reads as a number; an error value is itself.
pub(crate) fn scalar(value: &Variant) -> Result<f64, ExcelError> {
    match value.default_value() {
        Variant::Error(n) => Err(excel_error(n)),
        Variant::Boolean(b) => Ok(if b { 1.0 } else { 0.0 }),
        Variant::Empty => Ok(0.0),
        Variant::String(s) => crate::convert::text_number(&s).ok_or(ExcelError::Value),
        other => crate::convert::c_dbl(&other).map_err(|_| ExcelError::Value),
    }
}

/// `COUNT` and `COUNTA` never fail: they count the cells and elements `counted` accepts, and the values passed directly
/// that `direct` does.
fn count(args: &[Variant], counted: impl Fn(&Variant) -> bool, direct: impl Fn(&Variant) -> bool) -> usize {
    args.iter()
        .map(|arg| match arg {
            Variant::Missing => 0,
            Variant::Object(_) | Variant::Array(_) => elements(arg).iter().filter(|v| counted(v)).count(),
            value => usize::from(direct(value)),
        })
        .sum()
}

/// Excel's `POWER`: `#DIV/0!` for 0 to a negative power, and `#NUM!` for a negative base with a fractional
/// exponent, unless that is an odd root: `Power(-8, 1 / 3)` is -2, unlike with VBA's `^`.
fn power(base: &Variant, exponent: &Variant) -> Result<Variant, ExcelError> {
    let (x, y) = (scalar(base)?, scalar(exponent)?);
    if x == 0.0 && y == 0.0 {
        return Err(ExcelError::Num);
    }
    if x == 0.0 && y < 0.0 {
        return Err(ExcelError::Div0);
    }
    let r = engine(codcel_power(x, y))?;
    if r.is_finite() {
        Ok(Variant::Double(r))
    } else {
        Err(ExcelError::Num)
    }
}

/// A table argument as rows of engine values: a Range's cells, a 2-D array's
/// rows, a 1-D array as one row.
pub(crate) fn table(value: &Variant) -> Vec<Vec<Value>> {
    match value {
        Variant::Object(Object::Range(range)) => {
            range.values.iter().map(|row| row.iter().map(to_cell_value).collect()).collect()
        }
        Variant::Array(array) => match array.bounds.as_slice() {
            [(rl, ru), (cl, cu)] => {
                let (rows, columns) = ((ru - rl + 1).max(0) as usize, (cu - cl + 1).max(0) as usize);
                (0..rows)
                    .map(|i| (0..columns).map(|j| array.items.get(i + j * rows).map_or(Value::None, to_cell_value)).collect())
                    .collect()
            }
            _ => vec![array.items.iter().map(to_cell_value).collect()],
        },
        single => vec![vec![to_cell_value(single)]],
    }
}

/// The cells a lookup searches. Excel halves a range to search it, so which cell it finds in one
/// that is not sorted depends on its length, and a whole column holds only its first cells (see
/// `Range::size`). It gets as many blank cells as it takes to find the same.
pub(crate) fn searched(value: &Variant) -> Vec<Vec<Value>> {
    let mut cells = table(value);
    let Variant::Object(Object::Range(range)) = value else { return cells };
    let Some((rows, columns)) = range.size else { return cells };
    let held = cells.first().map_or(0, Vec::len);
    let columns = searched_length(columns, held);
    cells.iter_mut().for_each(|row| row.resize(columns.max(row.len()), Value::None));
    cells.resize(searched_length(rows, cells.len()).max(cells.len()), vec![Value::None; columns]);
    cells
}

/// The length at which the middle of `length` cells is one of the first `held`, after halving the
/// blank ones away.
fn searched_length(mut length: usize, held: usize) -> usize {
    while held > 0 && length > held && (length - 1) / 2 >= held {
        length = (length - 1) / 2;
    }
    length
}

/// An engine value as a VBA result: a range of several cells is an array.
fn from_engine(value: Value) -> Variant {
    match value {
        Value::AreaValue(rows) if rows.len() == 1 && rows[0].len() == 1 => crate::boundary::from_value(&rows[0][0]),
        Value::AreaValue(rows) => {
            arrays::rows_of(rows.iter().map(|row| row.iter().map(crate::boundary::from_value).collect()).collect())
        }
        // A list (FREQUENCY, TREND, MODE.MULT) is one column, as the transpiler reads it.
        Value::VecValue(items) => from_engine(Value::AreaValue(items.into_iter().map(|v| vec![v]).collect())),
        other => crate::boundary::from_value(&other),
    }
}

fn whole(value: &Variant) -> Result<i32, ExcelError> {
    match &single(value) {
        Variant::Error(n) => Err(excel_error(*n)),
        other => c_lng(other).map_err(|_| ExcelError::Value),
    }
}

pub(crate) fn given(arg: Option<&Variant>) -> Option<&Variant> {
    arg.filter(|v| !matches!(v, Variant::Missing))
}

/// What `VLookup`, `HLookup`, `Match` and `Lookup` look for: 0 for a blank cell or `Empty`, as in formulas.
/// (`XLookup` and `XMatch` find a blank cell.)
fn lookup_key(key: &Variant) -> Value {
    codcel_calculation_engine::lookup_reference_base::blank_as_zero(to_cell_value(&key.default_value()))
}

/// Excel's `VLOOKUP(key, table, column[, approximate])`.
fn vlookup(key: &Variant, range: &Variant, column: &Variant, approximate: Option<&Variant>) -> Result<Variant, ExcelError> {
    let key = lookup_key(key);
    let approximate = match given(approximate) {
        None => None,
        Some(v) => Some(scalar(v)? != 0.0),
    };
    // Excel looks the key up before it checks the index: a key not found is #N/A. A found key
    // with a text or error index is #REF! (=VLOOKUP(3, T2:U6, "x", FALSE) and
    // =VLOOKUP(3, T2:U6, #N/A, FALSE) are #REF! in Excel), and with an index below 1 #VALUE!.
    let index = match whole(column) {
        Ok(index) if index >= 1 => index,
        index => {
            engine(codcel_v_lookup(key, searched(range), 1, approximate))?;
            return Err(if index.is_ok() { ExcelError::Value } else { ExcelError::Ref });
        }
    };
    engine(codcel_v_lookup(key, searched(range), index, approximate)).map(from_engine)
}

/// Excel's `MATCH(key, array[, type])`: the 1-based position (a Double), or
/// `#N/A`. Type 0 is an exact, case-insensitive match with wildcards; 1 the
/// last value at or below the key in an ascending list; -1 the last value at
/// or above it in a descending one.
fn lookup_position(key: &Variant, array: &Variant, match_type: Option<&Variant>) -> Result<Variant, ExcelError> {
    let key = lookup_key(key);
    let kind = match given(match_type) {
        None => 1,
        // A text or error type is #REF! (=MATCH(3, T2:T6, "x") and =MATCH(3, T2:T6, #N/A) are
        // #REF! in Excel).
        Some(v) => whole(v).map_err(|_| ExcelError::Ref)?.signum(),
    };
    let values: Vec<Value> = searched(array).into_iter().flatten().collect();
    let found = if kind == 0 {
        let matcher = engine(LookupMatcher::new(&key))?;
        values.iter().position(|v| matcher.matches(v))
    } else {
        approximate_position(values.len(), values.len(), kind < 0, |i| approximate_order(values.get(i)?, &key))
    };
    found.map(|i| Variant::Double((i + 1) as f64)).ok_or(ExcelError::Na)
}

/// A value that went through Excel, which has only Doubles for numbers.
fn excels(value: &Variant) -> Variant {
    match value {
        Variant::Byte(_) | Variant::Integer(_) | Variant::Long(_) | Variant::LongLong(_) | Variant::Single(_) | Variant::Decimal(_) => {
            crate::convert::c_dbl(value).map_or_else(|_| value.clone(), Variant::Double)
        }
        value => value.clone(),
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::variant::Range;

    fn range(values: Vec<Vec<Variant>>) -> Variant {
        Variant::Object(Object::Range(Range::new(values)))
    }

    #[test]
    fn references_skip_text_values_count_it() {
        let r = range(vec![vec![1.0.into()], vec!["2".into()], vec![Variant::Boolean(true)]]);
        assert_eq!(call("Sum", &[r], Form::WorksheetFunction), Ok(Variant::Double(1.0)));
        let direct = [Variant::from("2"), Variant::Boolean(true)];
        assert_eq!(call("Sum", &direct, Form::WorksheetFunction), Ok(Variant::Double(3.0)));
    }

    #[test]
    fn the_two_forms_fail_differently() {
        let r = range(vec![vec![1.0.into()], vec![Variant::Error(2042)]]);
        assert_eq!(call("Sum", std::slice::from_ref(&r), Form::Application), Ok(Variant::Error(2042)));
        assert_eq!(call("Sum", &[r], Form::WorksheetFunction).map_err(|e| e.number), Err(1004));
        assert_eq!(call("Mod", &[], Form::WorksheetFunction).map_err(|e| e.number), Err(438));
    }

    #[test]
    fn power_has_the_odd_roots_of_negative_numbers() {
        let power = |x: f64, y: f64| call("Power", &[x.into(), y.into()], Form::WorksheetFunction).map_err(|e| e.number);
        let root = power(-8.0, 1.0 / 3.0).unwrap();
        assert!(matches!(root, Variant::Double(root) if (root + 2.0).abs() < 1e-12), "{root:?}");
        assert_eq!(power(-4.0, 0.5), Err(1004));
        assert_eq!(power(0.0, -1.0), Err(1004));
    }

    #[test]
    fn an_empty_key_is_zero() {
        let table = |key: Variant| range(vec![vec![key, "x".into()], vec![Variant::Empty, "blank".into()]]);
        let look = |name: &str, table: Variant| call(name, &[Variant::Empty, table, 2.0.into(), false.into()], Form::Application).unwrap();
        assert_eq!(look("VLookup", table(0.0.into())), "x".into());
        assert_eq!(look("VLookup", table(5.0.into())), Variant::Error(2042));
        let across = |key: Variant| range(vec![vec![Variant::Empty, key], vec!["blank".into(), "x".into()]]);
        assert_eq!(look("HLookup", across(0.0.into())), "x".into());
        assert_eq!(look("HLookup", across("a".into())), Variant::Error(2042));
        let column = range(vec![vec![Variant::Empty], vec![0.0.into()]]);
        assert_eq!(call("Match", &[Variant::Empty, column, 0.0.into()], Form::Application), Ok(Variant::Double(2.0)));
    }

    /// Excel's results for `Range("B:B")` and the like (approximate-lookups).
    #[test]
    fn a_whole_column_is_searched_to_its_full_length() {
        let held = |rows: Vec<Vec<Variant>>, size| Variant::Object(Object::Range(Range { size: Some(size), ..Range::new(rows) }));
        let any = [40.0, 10.0, 20.0, 60.0, 5.0, 30.0, 80.0, 15.0, 25.0, 50.0];
        let column = |size| {
            let heading = vec!["Any".into(), "Row".into()];
            let rows = any.iter().zip(1..).map(|(n, i)| vec![(*n).into(), format!("r{i}").as_str().into()]);
            held(std::iter::once(heading).chain(rows).collect(), size)
        };
        let form = Form::WorksheetFunction;
        let keys: Vec<Vec<Variant>> = std::iter::once("Any".into()).chain(any.map(Variant::from)).map(|cell| vec![cell]).collect();
        let whole = held(keys.clone(), (1_048_576, 1));
        assert_eq!(call("Match", &[35.0.into(), whole], form), Ok(Variant::Double(7.0)));
        let used = call("Match", &[35.0.into(), range(keys)], form);
        assert_ne!(used, Ok(Variant::Double(7.0)), "the used cells alone give another row");
        let found = call("VLookup", &[35.0.into(), column((1_048_576, 2)), 2.0.into()], form);
        assert_eq!(found, Ok("r6".into()));
        let wide: Vec<Variant> = vec![40.0.into(), 10.0.into(), 60.0.into(), 5.0.into(), Variant::Empty, 30.0.into(), 80.0.into(), 20.0.into()];
        let row = held(vec![wide], (1, 16_384));
        assert_eq!(call("Match", &[35.0.into(), row], form), Ok(Variant::Double(8.0)));
    }

    #[test]
    fn a_searched_length_keeps_the_cells_that_are_held() {
        assert_eq!(searched_length(1_048_576, 11), 15);
        assert_eq!(searched_length(16_384, 8), 15);
        assert_eq!(searched_length(16_384, 7), 7);
        assert_eq!(searched_length(12, 11), 12);
        assert_eq!(searched_length(5, 0), 5);
    }

    #[test]
    fn match_is_case_insensitive_and_typed() {
        let letters = crate::arrays::array_of(0, vec!["a".into(), "b".into(), "c".into()]);
        assert_eq!(call("Match", &["C".into(), letters, Variant::Integer(0)], Form::Application), Ok(Variant::Double(3.0)));
        let numbers = range(vec![vec![3.0.into()], vec![4.0.into()]]);
        assert_eq!(call("Match", &["4".into(), numbers, Variant::Integer(0)], Form::Application), Ok(Variant::Error(2042)));
    }
}

#[cfg(test)]
mod table_tests {
    use super::*;
    use crate::variant::Range;

    fn range(values: Vec<Vec<Variant>>) -> Variant {
        Variant::Object(Object::Range(Range::new(values)))
    }

    fn column(values: &[Variant]) -> Variant {
        range(values.iter().map(|v| vec![v.clone()]).collect())
    }

    fn d(x: f64) -> Variant {
        Variant::Double(x)
    }

    fn number(result: VbaResult<Variant>) -> f64 {
        match result {
            Ok(Variant::Double(x)) => x,
            other => panic!("{other:?}"),
        }
    }

    #[test]
    fn every_implemented_member_dispatches() {
        for member in crate::worksheet_table::IMPLEMENTED {
            for n in 0..=4 {
                let args: Vec<Variant> = (0..n).map(|i| d(f64::from(i) + 1.0)).collect();
                let result = std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| call(member, &args, Form::Application)));
                match result {
                    Ok(Err(e)) => assert_ne!(e.number, 438, "{member} with {n} arguments"),
                    Ok(Ok(_)) => {}
                    Err(_) => panic!("{member} panicked with {n} arguments"),
                }
            }
        }
    }

    #[test]
    fn holidays_may_be_an_array_of_dates() {
        let days = crate::arrays::array_of(0, vec![Variant::Date(46_115.0), Variant::Date(46_118.0)]);
        let wf = Form::WorksheetFunction;
        assert_eq!(call("NetworkDays", &[Variant::Date(46_113.0), Variant::Date(46_122.0), days.clone()], wf), Ok(d(6.0)));
        assert_eq!(call("WorkDay", &[Variant::Date(46_113.0), Variant::Integer(5), days], wf), Ok(d(46_122.0)));
    }

    #[test]
    fn arguments_are_packed_as_formulas_pack_them() {
        let wf = Form::WorksheetFunction;
        // A single value per parameter.
        let pmt = number(call("Pmt", &[d(0.05 / 12.0), d(360.0), d(200_000.0)], wf));
        assert!((pmt + 1_073.643_246_7).abs() < 1e-6, "{pmt}");
        // A range and a criterion.
        let r = column(&[d(1.0), d(2.0), d(3.0), d(4.0)]);
        assert_eq!(number(call("CountIf", &[r.clone(), ">2".into()], wf)), 2.0);
        // Several areas in one list.
        let a = column(&[d(1.0), d(2.0)]);
        let b = column(&[d(3.0), d(4.0)]);
        assert_eq!(number(call("SumProduct", &[a.clone(), b.clone()], wf)), 11.0);
        // A rate, then values.
        let npv = number(call("Npv", &[d(0.1), d(100.0), d(200.0)], wf));
        assert!((npv - 256.198_347_1).abs() < 1e-6, "{npv}");
        // A reference's text is skipped (STDEV reads references).
        let s = column(&[d(2.0), d(4.0), "x".into(), d(4.0), d(4.0), d(5.0), d(5.0), d(7.0), d(9.0)]);
        let sd = number(call("StDev_P", &[s], wf));
        assert!((sd - 2.0).abs() < 1e-12, "{sd}");
        // Criteria pairs.
        assert_eq!(number(call("SumIfs", &[b.clone(), a.clone(), ">1".into()], wf)), 4.0);
        assert_eq!(number(call("CountIfs", &[r, ">1".into(), column(&[d(1.0), d(1.0), d(1.0), d(1.0)]), "1".into()], wf)), 3.0);
        assert_eq!(call("SumIfs", &[column(&[d(1.0)]), column(&[d(1.0), d(2.0)]), ">1".into()], wf).map_err(|e| e.number), Err(1004));
        let z = number(call("Norm_S_Inv", &[d(0.975)], wf));
        assert!((z - 1.959_963_985).abs() < 1e-8, "{z}");
    }

    #[test]
    fn a_failure_raises_or_returns_the_error() {
        // NORM.S.INV outside (0, 1) fails. (Excel's error is #NUM!; the
        // engine gives #VALUE!, for formulas too: an engine issue.)
        assert!(matches!(call("Norm_S_Inv", &[d(2.0)], Form::Application), Ok(Variant::Error(_))));
        assert_eq!(call("Norm_S_Inv", &[d(2.0)], Form::WorksheetFunction).map_err(|e| e.number), Err(1004));
    }

    #[test]
    fn totals_leave_out_hidden_rows_and_other_totals() {
        // B2:B7 is 1, 2, 4, 8, 16, 32. Rows 3 and 4 are hidden, and B6 is a total.
        let on = |left_out: crate::LeftOut| {
            let sheet = crate::boundary::with_left_out(crate::boundary::table_sheet("Data"), left_out);
            let values = (0..6).map(|i| vec![d(f64::from(1 << i))]).collect();
            Variant::Object(Object::Range(Range { origin: Some((2, 2)), sheet: Some(sheet), ..Range::new(values) }))
        };
        let by_hand = on(crate::LeftOut { hidden: &[(3, 4)], filtered: false, totals: &[(6, 2)] });
        let by_filter = on(crate::LeftOut { hidden: &[(3, 4)], filtered: true, totals: &[] });
        let sub = |code: f64, r: &Variant| number(call("Subtotal", &[d(code), r.clone()], Form::Application));
        assert_eq!([sub(9.0, &by_hand), sub(109.0, &by_hand), sub(9.0, &by_filter), sub(109.0, &by_filter)], [47.0, 41.0, 57.0, 57.0]);
        let sum = |option: i32| number(call("Aggregate", &[d(9.0), d(f64::from(option)), by_hand.clone()], Form::Application));
        assert_eq!((0..8).map(sum).collect::<Vec<_>>(), [47.0, 41.0, 47.0, 41.0, 63.0, 57.0, 63.0, 57.0]);
        // SMALL's k is a cell of a hidden row.
        let k = match call("Index", &[by_hand.clone(), d(2.0)], Form::Application) { Ok(v) => v, Err(e) => panic!("{e:?}") };
        assert_eq!(number(call("Aggregate", &[d(15.0), d(5.0), by_hand.clone(), k], Form::Application)), 8.0);
        // Nothing is left of a range with every row hidden.
        let none = on(crate::LeftOut { hidden: &[(2, 7)], filtered: false, totals: &[] });
        assert_eq!(sub(109.0, &none), 0.0);
        assert_eq!(call("Subtotal", &[d(101.0), none], Form::Application), Ok(Variant::Error(2007)));
        // Other functions count every cell.
        assert_eq!(number(call("Sum", &[by_hand], Form::Application)), 63.0);
    }

    #[test]
    fn lookup_index_errors_are_excels() {
        let app = Form::Application;
        let cell = |v: Variant| range(vec![vec![v]]);
        let t = range(vec![
            vec![1.0.into(), 2.0.into()],
            vec![2.0.into(), 4.0.into()],
            vec![3.0.into(), 6.0.into()],
        ]);
        let na = Variant::Error(NA);
        let err = |n: i32| Ok(Variant::Error(n));
        // =VLOOKUP(3, T2:U6, "x", FALSE) and =VLOOKUP(3, T2:U6, #N/A, FALSE) are #REF! in Excel
        assert_eq!(call("VLookup", &[3.0.into(), t.clone(), cell("x".into()), false.into()], app), err(2023));
        assert_eq!(call("VLookup", &[3.0.into(), t.clone(), cell(na.clone()), false.into()], app), err(2023));
        // =HLOOKUP(3, T2:W2, "x", FALSE) is #N/A in Excel (3 is not in the row)
        let row = range(vec![vec![1.0.into(), 2.0.into(), "a".into(), 1.0.into()]]);
        assert_eq!(call("HLookup", &[3.0.into(), row.clone(), cell("x".into()), false.into()], app), err(NA));
        assert_eq!(call("HLookup", &[3.0.into(), row, cell(na.clone()), false.into()], app), err(NA));
        // =INDEX(T2:U6, #N/A, 2) and =INDEX(T2:U6, 2, #N/A) are #N/A in Excel
        assert_eq!(call("Index", &[t.clone(), cell(na.clone()), 2.0.into()], app), err(NA));
        assert_eq!(call("Index", &[t.clone(), 2.0.into(), cell(na.clone())], app), err(NA));
        // =MATCH(3, T2:T6, "x") and =MATCH(3, T2:T6, #N/A) are #REF! in Excel
        assert_eq!(call("Match", &[3.0.into(), t.clone(), cell("x".into())], app), err(2023));
        assert_eq!(call("Match", &[3.0.into(), t, cell(na)], app), err(2023));
    }
}
