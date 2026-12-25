//! The members of `WorksheetFunction` that find, join or make lists of cells
//! (`XLookup`, `TextJoin`, `Sort`, …), and those that give back cells rather
//! than their values (`Index`, `Choose`, `XLookup`).
//!
//! Excel gives a result of one row as an array of one dimension, and any
//! other as rows and columns, both from 1.

use crate::boundary::{excel_error, from_value, to_cell_value};
use crate::convert::{c_lng, VbaType};
use crate::range;
use crate::variant::{Array, Object, Variant};
use crate::worksheet::{engine, given, scalar, searched, single, table, value_arg};
use codcel_calculation_engine::excel_error::ExcelError;
use codcel_calculation_engine::lookup_and_reference::codcel_index::codcel_index;
use codcel_calculation_engine::lookup_and_reference::codcel_x_match::codcel_x_match;
use codcel_calculation_engine::value::Value;
use codcel_calculation_engine::{arithmetic_base, array_base};

type Outcome = Result<Variant, ExcelError>;

/// The functions of this module; None for another name.
pub(crate) fn call(name: &str, args: &[Variant]) -> Option<Outcome> {
    let missing = Variant::Missing;
    let arg = |i: usize| args.get(i).unwrap_or(&missing);
    let too_many = |most: usize| args.len() > most;
    Some(match name {
        "index" => index(arg(0), arg(1), given(args.get(2))),
        "choose" => choose(args).map(as_given_by_excel),
        "single" if !too_many(1) => one(arg(0)).map(as_given_by_excel),
        "transpose" if args.len() == 1 => Ok(transposed(arg(0))),
        "xlookup" if !too_many(6) => x_lookup(args),
        "xmatch" if !too_many(4) => each(arg(0), |key| {
            x_match(key, arg(1), args.get(2), args.get(3)).map(|i| Variant::Double(i as f64 + 1.0))
        }),
        "concat" => concat(args),
        "textjoin" => text_join(args),
        "valuetotext" if !too_many(2) => strict(args.get(1)).and_then(|s| each(arg(0), |v| written(v, s).map(text))),
        "arraytotext" if !too_many(2) => array_to_text(arg(0), args.get(1)),
        "encodeurl" if !too_many(1) => each(arg(0), |v| written(v, false).map(|t| text(encoded(&t)))),
        "sort" if !too_many(4) => sort(args),
        "sortby" => sort_by(args),
        "unique" if !too_many(3) => made(crate::settings::current_vba_format(|vf, _| {
            array_base::unique(Value::AreaValue(table(arg(0))), value_arg(args, 1), value_arg(args, 2), vf)
        })),
        "filter" if !too_many(3) => filter(args),
        "sequence" if !too_many(4) => sequence(args),
        "randarray" if !too_many(5) => made(crate::settings::current_vba_format(|vf, _| {
            let size = |i: usize| match value_arg(args, i) {
                Value::None => Value::F64(1.0),
                size => size,
            };
            arithmetic_base::rand_array(size(0), size(1), value_arg(args, 2), value_arg(args, 3), value_arg(args, 4), vf)
        })),
        "single" | "xlookup" | "xmatch" | "valuetotext" | "arraytotext" | "encodeurl" | "sort" | "unique" | "filter"
        | "sequence" | "randarray" => Err(ExcelError::Value),
        _ => return None,
    })
}

/// The functions whose result is an array however few items it has.
pub(crate) const ARRAYS: &[&str] = &[
    "mmult", "munit", "minverse", "mode_mult", "linest", "logest", "trend", "growth", "frequency", "sort", "sortby",
    "unique", "sequence", "randarray",
];

fn text(text: String) -> Variant {
    Variant::from(text)
}

/// A value a function gives back as it was given: every number is a Double.
fn as_given_by_excel(value: Variant) -> Variant {
    match &value {
        Variant::Object(_) | Variant::Array(_) | Variant::Empty => value,
        _ => from_value(&to_cell_value(&value)),
    }
}

/// The parameters of one value that calls often give several for
/// (`Large(r, Array(1, 2, 3))`), by their place.
const ONE_VALUE: &[(&str, usize)] = &[
    ("large", 1), ("small", 1), ("sumif", 1), ("countif", 1), ("averageif", 1), ("percentile", 1), ("percentile_inc", 1),
    ("percentile_exc", 1), ("quartile", 1), ("quartile_inc", 1), ("quartile_exc", 1), ("percentrank", 1),
    ("percentrank_inc", 1), ("percentrank_exc", 1), ("rank", 0), ("rank_eq", 0), ("rank_avg", 0),
];

/// The parameters of one value that have several, for a function calculated
/// once for each.
fn several_given(name: &str, args: &[Variant]) -> Vec<usize> {
    let places: Vec<usize> = match name {
        "countifs" => (1..args.len()).step_by(2).collect(),
        "sumifs" | "averageifs" | "maxifs" | "minifs" => (2..args.len()).step_by(2).collect(),
        _ => ONE_VALUE.iter().filter(|(function, _)| *function == name).map(|(_, place)| *place).collect(),
    };
    places.into_iter().filter(|place| args.get(*place).is_some_and(is_several)).collect()
}

/// `function` calculated for each value of the parameters that have several,
/// side by side; None when none has.
pub(crate) fn for_each(name: &str, args: &[Variant], function: impl Fn(&[Variant]) -> Outcome) -> Option<Outcome> {
    let places = several_given(name, args);
    if places.is_empty() {
        return None;
    }
    let grids: Vec<Vec<Vec<Value>>> = places.iter().map(|place| table(&args[*place])).collect();
    let width_of = |grid: &Vec<Vec<Value>>| grid.first().map_or(0, Vec::len);
    let height = grids.iter().map(Vec::len).max().unwrap_or(0);
    let width = grids.iter().map(width_of).max().unwrap_or(0);
    let error = |error| Variant::Error(crate::boundary::error_number(error));
    let item = |row: usize, column: usize| {
        let mut args = args.to_vec();
        for (place, grid) in places.iter().zip(&grids) {
            // A single row or column goes with every one of the others.
            let row = if grid.len() == 1 { 0 } else { row };
            let column = if width_of(grid) == 1 { 0 } else { column };
            match grid.get(row).and_then(|line| line.get(column)) {
                Some(cell) => args[*place] = from_value_or_blank(cell),
                None => return error(ExcelError::Na),
            }
        }
        function(&args).unwrap_or_else(error)
    };
    Some(Ok(rows_of((0..height).map(|row| (0..width).map(|column| item(row, column)).collect()).collect())))
}

/// Rows as columns; a single cell is its value.
pub(crate) fn transposed(value: &Variant) -> Variant {
    if !is_several(value) {
        return as_given_by_excel(single(value));
    }
    let rows = table(value);
    let width = rows.first().map_or(0, Vec::len);
    let column = |column: usize| rows.iter().map(|row| row.get(column).map_or(Variant::Empty, from_value_or_blank)).collect();
    rows_of((0..width).map(column).collect())
}

/// Rows of values as Excel gives them to VBA.
pub(crate) fn rows_of(rows: Vec<Vec<Variant>>) -> Variant {
    if let [row] = rows.as_slice() {
        return Variant::Array(Box::new(Array::from_items(1, row.clone())));
    }
    let (height, width) = (rows.len(), rows.first().map_or(0, Vec::len));
    let mut items = Vec::with_capacity(height * width);
    for column in 0..width {
        items.extend(rows.iter().map(|row| row.get(column).cloned().unwrap_or_default()));
    }
    let bounds = vec![(1, height as i32), (1, width as i32)];
    Variant::Array(Box::new(Array { bounds, items, element: VbaType::Variant, fixed: false }))
}

/// An engine function's area as rows of values.
fn made(result: Result<Value, Box<dyn std::error::Error + Send + Sync>>) -> Outcome {
    match engine(result)? {
        Value::Error(error) => Err(error),
        Value::AreaValue(rows) if rows.iter().all(Vec::is_empty) => Err(ExcelError::Value),
        Value::AreaValue(rows) => Ok(rows_of(rows.iter().map(|row| row.iter().map(from_value).collect()).collect())),
        Value::VecValue(items) => Ok(rows_of(items.iter().map(|item| vec![from_value(item)]).collect())),
        value => Ok(rows_of(vec![vec![from_value(&value)]])),
    }
}

/// Whether an argument has several values, which a function of one value is
/// then calculated for, one by one.
pub(crate) fn is_several(value: &Variant) -> bool {
    match value {
        Variant::Object(Object::Range(range)) => range.rows() * range.columns() > 1,
        Variant::Array(_) => true,
        _ => false,
    }
}

/// `function` of a value, or of each value of an array or range.
pub(crate) fn each(value: &Variant, function: impl Fn(&Variant) -> Outcome) -> Outcome {
    if !is_several(value) {
        return function(&single(value));
    }
    let of = |cell: &Value| function(&from_value_or_blank(cell)).unwrap_or_else(|e| Variant::Error(crate::boundary::error_number(e)));
    Ok(rows_of(table(value).iter().map(|row| row.iter().map(of).collect()).collect()))
}

fn from_value_or_blank(cell: &Value) -> Variant {
    match cell {
        Value::None => Variant::Empty,
        cell => from_value(cell),
    }
}

fn whole(value: &Variant) -> Result<i32, ExcelError> {
    match single(value) {
        Variant::Error(n) => Err(excel_error(n)),
        value => c_lng(&value).map_err(|_| ExcelError::Value),
    }
}

/// A block of a range's cells, as a range: from `row` and `column`, 0 for all of them.
fn block(cells: &Variant, row: i32, column: i32) -> Outcome {
    let mut found = Ok(cells.clone());
    if row > 0 {
        found = range::rows(cells, Some(&Variant::Long(row)));
    }
    if column > 0 {
        found = found.and_then(|cells| range::columns(&cells, Some(&Variant::Long(column))));
    }
    found.and_then(|cells| range::all_cells(&cells)).map_err(|_| ExcelError::Ref)
}

/// Excel's `INDEX(array, row[, column])`: cells of a range, values of an array.
fn index(cells: &Variant, row: &Variant, column: Option<&Variant>) -> Outcome {
    let several = |v: Option<&Variant>| v.is_some_and(is_several);
    // `Index(v, 1, Array(1, 3, 5))`: one item for each.
    if several(column) || is_several(row) {
        let many = if several(column) { column.unwrap_or(row) } else { row };
        return each(many, |at| {
            let found = if several(column) { index(cells, row, Some(at)) } else { index(cells, at, column) }?;
            Ok(single(&found))
        });
    }
    let column = column.map(whole).transpose()?;
    let row = if matches!(row, Variant::Missing) { 0 } else { whole(row)? };
    if let Variant::Object(Object::Range(range)) = cells {
        let (height, width) = (range.rows() as i32, range.columns() as i32);
        // One number for a single row is a column.
        let (row, column) = match column {
            None if height == 1 => (1, row),
            None if width > 1 && row > 0 => return Err(ExcelError::Ref),
            column => (row, column.unwrap_or(0)),
        };
        if row < 0 || column < 0 {
            return Err(ExcelError::Value);
        }
        if row > height || column > width {
            return Err(ExcelError::Ref);
        }
        return block(cells, row, column);
    }
    match engine(codcel_index(table(cells), row, column))? {
        Value::Error(error) => Err(error),
        Value::AreaValue(rows) if !(rows.len() == 1 && rows[0].len() == 1) => made(Ok(Value::AreaValue(rows))),
        Value::AreaValue(rows) => Ok(from_value(&rows[0][0])),
        // One row, or one column.
        Value::VecValue(items) if row > 0 => made(Ok(Value::AreaValue(vec![items]))),
        Value::VecValue(items) => made(Ok(Value::VecValue(items))),
        value => Ok(from_value(&value)),
    }
}

/// Excel's `CHOOSE(index, a, b, …)`: what was given, cells as cells.
fn choose(args: &[Variant]) -> Outcome {
    let (at, values) = args.split_first().ok_or(ExcelError::Value)?;
    each(at, |at| {
        let at = scalar(at)?.trunc();
        let found = if at >= 1.0 { values.get(at as usize - 1) } else { None };
        found.filter(|v| !matches!(v, Variant::Missing)).cloned().ok_or(ExcelError::Value)
    })
}

/// `@`: the one cell of a range, or the first item of an array.
fn one(value: &Variant) -> Outcome {
    match value {
        Variant::Object(Object::Range(range)) if range.rows() * range.columns() == 1 => Ok(value.clone()),
        Variant::Object(Object::Range(_)) => Err(ExcelError::Value),
        Variant::Array(array) => array.items.first().cloned().ok_or(ExcelError::Value),
        other => Ok(other.clone()),
    }
}

/// The place, from 0, of `key` among the cells of one row or column.
fn x_match(key: &Variant, cells: &Variant, match_mode: Option<&Variant>, search_mode: Option<&Variant>) -> Result<usize, ExcelError> {
    if let Variant::Error(n) = key {
        return Err(excel_error(*n));
    }
    let rows = searched(cells);
    if rows.len() > 1 && rows.iter().any(|row| row.len() > 1) {
        return Err(ExcelError::Value);
    }
    let match_mode = given(match_mode).map(whole).transpose()?;
    let search_mode = given(search_mode).map(whole).transpose()?;
    if match_mode.is_some_and(|m| !(-1..=2).contains(&m)) || search_mode.is_some_and(|m| ![1, -1, 2, -2].contains(&m)) {
        return Err(ExcelError::Value);
    }
    let cells: Vec<Value> = rows.into_iter().flatten().collect();
    let found = codcel_x_match(to_cell_value(key), cells, match_mode, search_mode).map_err(|_| ExcelError::Na)?;
    usize::try_from(found - 1).map_err(|_| ExcelError::Na)
}

/// The rows and columns of a range or an array.
fn size(value: &Variant) -> (usize, usize) {
    if let Variant::Object(Object::Range(range)) = value {
        return (range.rows(), range.columns());
    }
    let rows = table(value);
    (rows.len(), rows.first().map_or(0, Vec::len))
}

/// Excel's `XLOOKUP(key, cells, results[, if not found[, match mode[, search mode]]])`.
fn x_lookup(args: &[Variant]) -> Outcome {
    let [key, cells, results, ..] = args else { return Err(ExcelError::Value) };
    let (height, width) = size(cells);
    let by_row = width == 1;
    let (rows, columns) = size(results);
    if (height > 1 && width > 1) || (if by_row { rows != height } else { columns != width }) {
        return Err(ExcelError::Value);
    }
    let find = |key: &Variant| -> Outcome {
        let at = match x_match(key, cells, args.get(4), args.get(5)) {
            Ok(at) => at as i32 + 1,
            Err(ExcelError::Na) => return given(args.get(3)).map(|v| as_given_by_excel(single(v))).ok_or(ExcelError::Na),
            Err(error) => return Err(error),
        };
        if matches!(results, Variant::Object(_)) {
            return if by_row { block(results, at, 0) } else { block(results, 0, at) };
        }
        index(results, &Variant::Long(if by_row { at } else { 0 }), Some(&Variant::Long(if by_row { 0 } else { at }))).map(|found| {
            match found {
                Variant::Array(array) if array.items.len() == 1 => array.items.into_iter().next().unwrap_or_default(),
                found => found,
            }
        })
    };
    // For several keys, the first result of each.
    if is_several(key) {
        return each(key, |key| find(key).map(|found| match found {
            Variant::Array(array) => array.items.into_iter().next().unwrap_or_default(),
            found => single(&found),
        }));
    }
    find(&single(key))
}

/// A cell's text as Excel's functions of text read it; quoted when `strict`
/// and text.
fn written(value: &Variant, strict: bool) -> Result<String, ExcelError> {
    if let Variant::Error(n) = value {
        return Ok(excel_error(*n).display().to_string());
    }
    match to_cell_value(value) {
        Value::None => Ok(String::new()),
        Value::Bool(b) => Ok(if b { "TRUE" } else { "FALSE" }.to_string()),
        Value::String(s) if strict => Ok(format!("\"{}\"", s.replace('"', "\"\""))),
        value => engine(crate::settings::current_vba_format(|vf, _| value.string(vf))),
    }
}

/// The text of every value of the arguments; an error among them is the result.
fn texts(args: &[Variant]) -> Result<Vec<String>, ExcelError> {
    let mut texts = Vec::new();
    for arg in args.iter().filter(|a| !matches!(a, Variant::Missing)) {
        for cell in table(arg).iter().flatten() {
            match from_value_or_blank(cell) {
                Variant::Error(n) => return Err(excel_error(n)),
                value => texts.push(written(&value, false)?),
            }
        }
    }
    Ok(texts)
}

/// The most characters a cell holds, and the longest text these functions give.
const LONGEST: usize = 32_767;

fn within(joined: String) -> Outcome {
    if joined.encode_utf16().count() > LONGEST { Err(ExcelError::Value) } else { Ok(text(joined)) }
}

fn concat(args: &[Variant]) -> Outcome {
    // The first is given to Excel as text, which writes a date as month, day and year.
    let first = match args.first() {
        Some(Variant::Date(date)) => {
            let format = if date.fract() == 0.0 { "m/d/yyyy" } else { "m/d/yyyy h:nn:ss AM/PM" };
            let shown = crate::format::format(&Variant::Date(*date), Some(&Variant::from(format))).map_err(|_| ExcelError::Value)?;
            let shown = crate::convert::c_str(&shown).map_err(|_| ExcelError::Value)?.to_string();
            vec![shown.replace(crate::regional::Locales::current().vba.date_separator.as_str(), "/")]
        }
        first => texts(first.map(std::slice::from_ref).unwrap_or_default())?,
    };
    within(first.concat() + &texts(args.get(1..).unwrap_or_default())?.concat())
}

fn text_join(args: &[Variant]) -> Outcome {
    let [delimiter, ignore, values @ ..] = args else { return Err(ExcelError::Value) };
    let delimiter = written(&single(delimiter), false)?;
    let ignore = scalar(&single(ignore))? != 0.0;
    let texts = texts(values)?;
    let kept: Vec<String> = texts.into_iter().filter(|t| !ignore || !t.is_empty()).collect();
    within(kept.join(&delimiter))
}

/// `ValueToText`'s and `ArrayToText`'s format: 0, or 1 for strict.
fn strict(format: Option<&Variant>) -> Result<bool, ExcelError> {
    match given(format).map(whole).transpose()? {
        None | Some(0) => Ok(false),
        Some(1) => Ok(true),
        Some(_) => Err(ExcelError::Value),
    }
}

fn array_to_text(cells: &Variant, format: Option<&Variant>) -> Outcome {
    let strict = strict(format)?;
    let rows = table(cells).iter()
        .map(|row| row.iter().map(|cell| written(&from_value_or_blank(cell), strict)).collect::<Result<Vec<_>, _>>())
        .collect::<Result<Vec<_>, _>>()?;
    let comma = crate::regional::Locales::current().vba.decimal == ",";
    if strict {
        // An array constant: where the comma is the decimal separator, columns are parted otherwise.
        let rows: Vec<String> = rows.iter().map(|row| row.join(if comma { "\\" } else { "," })).collect();
        return within(format!("{{{}}}", rows.join(";")));
    }
    within(rows.concat().join(if comma { "; " } else { ", " }))
}

/// `%20` for what a URL can't hold, byte by byte in UTF-8.
fn encoded(text: &str) -> String {
    let mut out = String::with_capacity(text.len());
    for byte in text.bytes() {
        if byte.is_ascii_alphanumeric() || matches!(byte, b'-' | b'_' | b'.') {
            out.push(char::from(byte));
        } else {
            out.push_str(&format!("%{byte:02X}"));
        }
    }
    out
}

/// The numbers of an argument that can be one or several: `{1, 3}`.
fn numbers(value: Option<&Variant>) -> Result<Vec<i32>, ExcelError> {
    match given(value) {
        None => Ok(vec![1]),
        Some(value) => table(value).iter().flatten().map(|cell| whole(&from_value_or_blank(cell))).collect(),
    }
}

/// `SORT(array[, index[, order[, by column]]])`.
fn sort(args: &[Variant]) -> Outcome {
    let rows = table(args.first().ok_or(ExcelError::Value)?);
    let by_column = given(args.get(3)).map(|v| scalar(&single(v))).transpose()?.is_some_and(|n| n != 0.0);
    let lines = if by_column { rows.len() } else { rows.first().map_or(0, Vec::len) };
    let (at, orders) = (numbers(args.get(1))?, numbers(args.get(2))?);
    if orders.len() != 1 && orders.len() != at.len() {
        return Err(ExcelError::Value);
    }
    let mut keys = Vec::with_capacity(at.len());
    for (i, index) in at.into_iter().enumerate() {
        let index = usize::try_from(index).ok().filter(|n| (1..=lines).contains(n)).ok_or(ExcelError::Value)? - 1;
        let key: Vec<Vec<Value>> = if by_column {
            vec![rows[index].clone()]
        } else {
            rows.iter().map(|row| vec![row.get(index).cloned().unwrap_or(Value::None)]).collect()
        };
        let order = orders.get(i).or(orders.first()).copied().unwrap_or(1);
        keys.push((key, Value::I32(order)));
    }
    // A single cell sorts by either.
    if by_column && rows.first().map_or(0, Vec::len) == 1 || !by_column && rows.len() == 1 {
        return made(Ok(Value::AreaValue(rows)));
    }
    sorted(rows, keys)
}

fn sorted(rows: Vec<Vec<Value>>, keys: Vec<(Vec<Vec<Value>>, Value)>) -> Outcome {
    let keys = keys.into_iter().map(|(key, order)| (Value::AreaValue(key), order)).collect();
    made(crate::settings::current_vba_format(|vf, _| array_base::sort_by(Value::AreaValue(rows), keys, vf)))
}

/// `SORTBY(array, by[, order], …)`.
fn sort_by(args: &[Variant]) -> Outcome {
    let (cells, by) = args.split_first().ok_or(ExcelError::Value)?;
    if by.is_empty() {
        return Err(ExcelError::Value);
    }
    let keys = by.chunks(2).map(|pair| {
        let order = given(pair.get(1)).map_or(Ok(1), whole)?;
        Ok((table(&pair[0]), Value::I32(order)))
    });
    sorted(table(cells), keys.collect::<Result<_, ExcelError>>()?)
}

/// `FILTER(array, include[, if empty])`.
fn filter(args: &[Variant]) -> Outcome {
    let [cells, include, ..] = args else { return Err(ExcelError::Value) };
    let (rows, include) = (table(cells), table(include));
    let (height, width) = (rows.len(), rows.first().map_or(0, Vec::len));
    let by_row = include.len() == height && include.iter().all(|row| row.len() == 1);
    if !by_row && !(include.len() == 1 && include[0].len() == width) {
        return Err(ExcelError::Value);
    }
    let kept: Vec<bool> = include
        .iter()
        .flatten()
        .map(|cell| match from_value_or_blank(cell) {
            Variant::String(_) => Err(ExcelError::Value),
            value => scalar(&value).map(|n| n != 0.0),
        })
        .collect::<Result<_, _>>()?;
    if !kept.contains(&true) {
        return given(args.get(2)).map(|v| as_given_by_excel(single(v))).ok_or(ExcelError::Value);
    }
    let rows: Vec<Vec<Value>> = if by_row {
        rows.into_iter().zip(&kept).filter(|(_, kept)| **kept).map(|(row, _)| row).collect()
    } else {
        rows.into_iter().map(|row| row.into_iter().zip(&kept).filter(|(_, kept)| **kept).map(|(cell, _)| cell).collect()).collect()
    };
    made(Ok(Value::AreaValue(rows)))
}

/// `SEQUENCE(rows[, columns[, start[, step]]])`.
fn sequence(args: &[Variant]) -> Outcome {
    let number = |i: usize| given(args.get(i)).map_or(Ok(1.0), |v| scalar(&single(v)));
    let (rows, columns, start, step) = (number(0)?.trunc(), number(1)?.trunc(), number(2)?, number(3)?);
    if rows < 1.0 || columns < 1.0 || rows * columns > 1_048_576.0 * 16.0 {
        return Err(ExcelError::Value);
    }
    let (rows, columns) = (rows as usize, columns as usize);
    let item = |row: usize, column: usize| Variant::Double(start + step * (row * columns + column) as f64);
    Ok(rows_of((0..rows).map(|row| (0..columns).map(|column| item(row, column)).collect()).collect()))
}
