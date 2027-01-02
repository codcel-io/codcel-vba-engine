//! Range members a worksheet function can read: `.Value`, `.Value2`,
//! `.Count`, `.Rows.Count`, `.Columns.Count`, `.Row`, `.Column`,
//! `.Cells(i, j)`, the default member `r(i)` / `r(i, j)`, `.Offset`,
//! `.Resize` and `.Address`. Cells outside the range are read from the
//! Range's sheet; without one they are error 1004.
//!
//! Each takes the Variant holding the Range; anything else is error 424
//! (object required).
//!
//! The workbook ([`crate::Workbook`], from the current settings): the calling
//! cell (`Application.Caller`), its sheet (`ActiveSheet`, and unqualified
//! `Range("B2")` and `Cells(i, j)`), and other sheets by name or number
//! (`Worksheets("Rates")`), with their `.Range`, `.Cells` and `.Name`.

use std::sync::Arc;

use crate::convert::c_lng;
use crate::error::{VbaError, VbaResult, OBJECT_REQUIRED, OBJECT_NOT_SET};
use crate::settings;
use crate::variant::{Array, Object, Range, RangeUnit, Sheet, Variant, Worksheet, MAX_COLUMNS, MAX_ROWS};
use crate::live::Followed;
use std::borrow::Cow;

/// Error 91 for a member of Nothing, 424 for a value that isn't an object.
pub(crate) fn not_a_range(value: &Variant) -> VbaError {
    VbaError::new(if matches!(value, Variant::Object(Object::Nothing)) { OBJECT_NOT_SET } else { OBJECT_REQUIRED })
}

fn range(value: &Variant) -> VbaResult<Cow<'_, Range>> {
    match value {
        Variant::Object(Object::Range(range)) => current(range),
        _ => Err(not_a_range(value)),
    }
}

/// The Range with the cells it has now: those of a variable follow when a macro deletes or inserts
/// cells. An error for one whose cells were deleted, which Excel no longer knows, or were cut.
pub(crate) fn current(range: &Range) -> VbaResult<Cow<'_, Range>> {
    let follow = |r: &Range| r.sheet.as_ref().and_then(|s| s.live()).map_or(Followed::Same, |live| live.followed(r));
    if range.cuts == 0 && range.more.is_empty() && matches!(follow(range), Followed::Same) {
        return Ok(Cow::Borrowed(range));
    }
    let (mut now, mut is_same) = (Vec::new(), true);
    for area in range.areas() {
        match follow(&area) {
            Followed::Same => now.push(area),
            Followed::To(to) => {
                is_same = false;
                now.push(area.at(to));
            }
            Followed::Deleted => is_same = false,
            Followed::Cut => return Err(VbaError::with_description(1004, "Codcel can't follow a Range to where its cells were cut to: use the cells there")),
        }
    }
    if is_same {
        return Ok(Cow::Borrowed(range));
    }
    Range::of_areas(now).map(Cow::Owned).ok_or_else(|| VbaError::new(OBJECT_REQUIRED))
}

/// A Range, or a worksheet as the Range of no cells at its A1, from which
/// `.Cells(i, j)` and `.Range("B2")` reach cells.
fn reach(value: &Variant) -> VbaResult<Cow<'_, Range>> {
    match value {
        Variant::Object(Object::Range(range)) => current(range),
        Variant::Object(Object::Worksheet(sheet)) => Ok(Cow::Owned(sheet.top_left())),
        _ => Err(not_a_range(value)),
    }
}

fn is_object(value: &Variant) -> bool {
    matches!(value, Variant::Object(object) if !matches!(object, Object::Nothing))
}

/// Error 438: a member the object doesn't have.
fn no_such_member() -> VbaError {
    VbaError::new(crate::objects::NO_SUCH_MEMBER)
}

fn object(range: Range) -> Variant {
    Variant::Object(Object::Range(range))
}

/// `r.Value`: one cell's value, or a 1-based 2-D array.
/// Also a RegExp match's `.Value`, when the variable may hold either.
pub fn value(r: &Variant) -> VbaResult<Variant> {
    if let Variant::Object(Object::Name(name)) = r {
        return Ok(name.refers_to());
    }
    if let Variant::Object(Object::Match(found)) = r {
        return Ok(found.value());
    }
    if let Variant::Object(Object::Shape(shape)) = r {
        return shape.call("value", vec![], vec![]);
    }
    if let Variant::Object(Object::Attached(attached)) = r {
        return attached.call("value");
    }
    let r = range(r)?;
    let r = r.loaded()?;
    r.value()
}

/// `r.Value2`: as `.Value`, but a Date or Currency cell is a Double.
pub fn value2(r: &Variant) -> VbaResult<Variant> {
    let plain = |v: Variant| match v {
        Variant::Date(d) => Variant::Double(d),
        Variant::Currency(c) => Variant::Double(c.to_f64()),
        other => other,
    };
    let r = range(r)?;
    let r = r.loaded()?;
    Ok(match r.raw_value() {
        Variant::Array(array) => {
            let Array { bounds, items, element, fixed } = *array;
            Variant::Array(Box::new(Array { bounds, items: items.into_iter().map(plain).collect(), element, fixed }))
        }
        single => plain(single),
    })
}

/// `r.Count` and `r.Cells.Count`: the number of cells, a Long.
pub fn count(r: &Variant) -> VbaResult<Variant> {
    i32::try_from(size(&*range(r)?)).map(Variant::Long).map_err(|_| VbaError::overflow())
}

/// `r.CountLarge`, a LongLong; a sheet's `ws.Cells.CountLarge` too.
pub fn count_large(r: &Variant) -> VbaResult<Variant> {
    Ok(Variant::LongLong(size(&*range(r)?) as i64))
}

/// The cells (rows, columns) of every area; one in two areas counts twice.
fn size(r: &Range) -> usize {
    let one = |r: &Range| match r.unit {
        RangeUnit::Cells => r.rows() * r.columns(),
        RangeUnit::Rows => r.rows(),
        RangeUnit::Columns => r.columns(),
    };
    one(r) + r.more.iter().map(one).sum::<usize>()
}

/// `r.Next`: the cell to the right of its top-left one.
pub fn next(r: &Variant) -> VbaResult<Variant> {
    match r {
        Variant::Object(Object::Worksheet(sheet)) => return Ok(neighbour(sheet, 1)),
        Variant::Object(Object::Attached(attached)) => return attached.call("next"),
        _ => {}
    }
    range(r)?.cell(1, 2).map(object)
}

/// `r.Previous`: the cell to the left.
pub fn previous(r: &Variant) -> VbaResult<Variant> {
    match r {
        Variant::Object(Object::Worksheet(sheet)) => return Ok(neighbour(sheet, -1)),
        Variant::Object(Object::Attached(attached)) => return attached.call("previous"),
        _ => {}
    }
    range(r)?.cell(1, 0).map(object)
}

/// `ws.Next`, `ws.Previous`: Nothing past the last and the first sheet.
fn neighbour(sheet: &Worksheet, by: isize) -> Variant {
    let sheets = sheets();
    let at = sheets.iter().position(|other| other.name() == sheet.name());
    let next = at.and_then(|at| at.checked_add_signed(by)).and_then(|at| sheets.get(at)).cloned();
    Variant::Object(next.map_or(Object::Nothing, |sheet| Object::Worksheet(Worksheet { sheet })))
}

/// `r.Rows.Count`; a sheet's is 1048576 (`ws.Rows.Count`).
pub fn rows_count(r: &Variant) -> VbaResult<Variant> {
    match r {
        Variant::Object(Object::Worksheet(_)) => Ok(Variant::Long(MAX_ROWS as i32)),
        _ => Ok(Variant::Long(range(r)?.rows() as i32)),
    }
}

/// `r.Columns.Count`; a sheet's is 16384.
pub fn columns_count(r: &Variant) -> VbaResult<Variant> {
    match r {
        Variant::Object(Object::Worksheet(_)) => Ok(Variant::Long(MAX_COLUMNS as i32)),
        _ => Ok(Variant::Long(range(r)?.columns() as i32)),
    }
}

fn origin(r: &Variant) -> VbaResult<(u32, u32)> {
    range(r)?.origin.ok_or_else(|| VbaError::with_description(1004, "The range's position is not known"))
}

/// `r.Row`: the sheet row of the top-left cell.
pub fn row(r: &Variant) -> VbaResult<Variant> {
    Ok(Variant::Long(origin(r)?.0 as i32))
}

/// `r.Column`: the sheet column of the top-left cell.
pub fn column(r: &Variant) -> VbaResult<Variant> {
    // A TextStream's place in its line, where the variable could hold either.
    if let Variant::Object(Object::TextStream(stream)) = r {
        return stream.call("column", Vec::new(), Vec::new());
    }
    Ok(Variant::Long(origin(r)?.1 as i32))
}

/// `r.Cells(i, j)`: the cell at row `i`, column `j` of the range, counted from
/// 1; it may lie outside the range. The column may be letters: `Cells(5, "B")`.
pub fn cells(r: &Variant, i: &Variant, j: &Variant) -> VbaResult<Variant> {
    let column = match j.default_value() {
        Variant::String(letters) => {
            let letters = letters.to_string();
            let valid = !letters.is_empty() && letters.len() <= 3 && letters.bytes().all(|b| b.is_ascii_alphabetic());
            if !valid {
                return Err(VbaError::type_mismatch());
            }
            letters.bytes().fold(0i64, |n, b| n * 26 + i64::from(b.to_ascii_uppercase() - b'A' + 1))
        }
        other => i64::from(c_lng(&other)?),
    };
    Ok(object(reach(r)?.cell(i64::from(c_lng(i)?), column)?))
}

/// `xlUp`, `xlDown`, `xlToLeft`, `xlToRight`.
const XL_UP: i32 = -4162;
const XL_DOWN: i32 = -4121;
const XL_TO_LEFT: i32 = -4159;
const XL_TO_RIGHT: i32 = -4161;

/// `r.End(direction)`: the cell Ctrl+arrow reaches from the range's top-left
/// cell. From a cell with something in it and its neighbour too, the last
/// filled cell before a blank one; otherwise the next filled cell; the edge
/// of the sheet when there is none. Its value is read when asked for, so
/// `.End(xlUp).Row` of a formula cell works.
pub fn end(r: &Variant, direction: &Variant) -> VbaResult<Variant> {
    let target = range(r)?;
    let (Some(sheet), Some((row, column))) = (target.sheet.clone(), target.origin) else {
        return Err(VbaError::with_description(1004, "The range's sheet is not known"));
    };
    let (step_row, step_column): (i64, i64) = match c_lng(direction)? {
        // `End(3)`: the numbers of Excel 4's macros are taken too.
        XL_UP | 3 => (-1, 0),
        XL_DOWN | 4 => (1, 0),
        XL_TO_LEFT | 1 => (0, -1),
        XL_TO_RIGHT | 2 => (0, 1),
        _ => return Err(application_error()),
    };
    crate::live::check_open(sheet.as_ref())?;
    let (last_row, last_column) = sheet.extent().unwrap_or((MAX_ROWS as u32, MAX_COLUMNS as u32));
    let is_line = |line: i64, most: i64| (1..=most).contains(&line);
    let on_sheet = |r: i64, c: i64| is_line(r, MAX_ROWS) && is_line(c, MAX_COLUMNS);
    // Past the last used row or column every cell is blank.
    let blank = |r: i64, c: i64| {
        r > i64::from(last_row) || c > i64::from(last_column) || sheet.is_blank(r as u32, c as u32)
    };
    // To Excel the rows and columns hidden aren't there.
    let hidden = |r: i64, c: i64| if step_row != 0 { crate::cells::is_hidden(sheet.as_ref(), true, r as u32) } else { crate::cells::is_hidden(sheet.as_ref(), false, c as u32) };
    let next = |r: i64, c: i64| {
        let (mut r, mut c) = (r + step_row, c + step_column);
        while on_sheet(r, c) && hidden(r, c) {
            (r, c) = (r + step_row, c + step_column);
        }
        (r, c)
    };
    let (mut r, mut c) = (i64::from(row), i64::from(column));
    let (nr, nc) = next(r, c);
    if !blank(r, c) && on_sheet(nr, nc) && !blank(nr, nc) {
        while on_sheet(next(r, c).0, next(r, c).1) && !blank(next(r, c).0, next(r, c).1) {
            (r, c) = next(r, c);
        }
    } else {
        // Where it stops when no cell that way is in use: the last one that shows.
        let past = |r: i64, c: i64| match (step_row, step_column) {
            (1, 0) => r > i64::from(last_row),
            (0, 1) => c > i64::from(last_column),
            _ => false,
        };
        loop {
            let (nr, nc) = next(r, c);
            if !on_sheet(nr, nc) {
                break;
            }
            if past(nr, nc) {
                // Every cell from here on is blank.
                (r, c) = if step_row != 0 { (MAX_ROWS, nc) } else { (nr, MAX_COLUMNS) };
                while hidden(r, c) {
                    (r, c) = (r - step_row, c - step_column);
                }
                break;
            }
            // Jump the blank stretch past the last used cell.
            let (jr, jc) = match (step_row, step_column) {
                (-1, 0) if nr > i64::from(last_row).max(1) => (i64::from(last_row).max(1), nc),
                (0, -1) if nc > i64::from(last_column).max(1) => (nr, i64::from(last_column).max(1)),
                _ => (nr, nc),
            };
            (r, c) = (jr, jc);
            if hidden(r, c) {
                // Up to the next that shows; with none, back to the last one there was.
                let (sr, sc) = next(r, c);
                if on_sheet(sr, sc) {
                    (r, c) = (sr, sc);
                } else {
                    while hidden(r, c) {
                        (r, c) = (r - step_row, c - step_column);
                    }
                    break;
                }
            }
            if !blank(r, c) {
                break;
            }
        }
    }
    // It goes no further than the first or last row or column of a table, whether blank or hidden.
    let edge = crate::tables::next_edge(sheet.name(), (row, column), (step_row, step_column));
    if let Some(edge) = edge.map(i64::from) {
        match (step_row, step_column) {
            (-1, 0) => r = r.max(edge),
            (1, 0) => r = r.min(edge),
            (0, -1) => c = c.max(edge),
            _ => c = c.min(edge),
        }
    }
    let origin = Some((r as u32, c as u32));
    // The value only if the sheet gives it (a formula cell's isn't needed for `.Row`).
    let cuts = sheet.live().map_or(0, crate::live::LiveSheet::cuts);
    let range = Range { origin, sheet: Some(sheet.clone()), cuts, ..Range::default() };
    if sheet.live().is_some() {
        return Ok(object(Range { size: Some((1, 1)), unread: true, ..range }));
    }
    Ok(object(match sheet.cell(r as u32, c as u32) {
        Ok(value) => Range { values: vec![vec![value]], ..range },
        Err(_) => Range { size: Some((1, 1)), unread: true, ..range },
    }))
}

/// `r(i)` / `r.Item(i)` / `r.Cells(i)`: the i-th cell counting row by row
/// across the range's width, past its end too; `r(i, j)` is `r.Cells(i, j)`.
pub fn item(r: &Variant, i: &Variant, j: Option<&Variant>) -> VbaResult<Variant> {
    let target = range(r)?;
    if let Some(j) = j.filter(|v| !matches!(v, Variant::Missing)) {
        // `r.Rows(2)(1, 2)`: rows have no second index.
        return if target.unit == RangeUnit::Cells { cells(r, i, j) } else { Err(application_error()) };
    }
    if target.unit != RangeUnit::Cells {
        return lines(&target, i, target.unit);
    }
    let width = target.columns().max(1) as i64;
    let index = i64::from(c_lng(i)?) - 1;
    // Excel splits the index by truncating: r(0) on a 2-column range is the
    // cell left of its first cell, not the last cell of the row above.
    Ok(object(target.cell(index / width + 1, index % width + 1)?))
}

pub(crate) fn application_error() -> VbaError {
    VbaError::with_description(1004, "Application-defined or object-defined error")
}

/// An optional whole-number argument: `default` when left out.
fn whole(value: Option<&Variant>, default: i64) -> VbaResult<i64> {
    match value {
        None | Some(Variant::Missing) => Ok(default),
        Some(v) => Ok(i64::from(c_lng(&v.default_value())?)),
    }
}

/// `r.Offset([rowOffset], [columnOffset])`: the range of the same size that
/// many rows down and columns right (up and left when negative).
pub fn offset(r: &Variant, rows: Option<&Variant>, columns: Option<&Variant>) -> VbaResult<Variant> {
    let target = range(r)?;
    let (down, right) = (whole(rows, 0)?, whole(columns, 0)?);
    let moved = target.each_area(|area| {
        let (height, width) = (area.rows().max(1) as i64, area.columns().max(1) as i64);
        if let Some((down, right)) = past_merged(area, (down, right)) {
            return Ok(Range { unit: area.unit, ..area.block(1 + down, 1 + right, 1, 1)? });
        }
        Ok(Range { unit: area.unit, ..area.block(1 + down, 1 + right, height, width)? })
    });
    moved.map(object)
}

/// How far `Offset` goes from merged cells, which it goes past. None for other cells.
fn past_merged(area: &Range, by: (i64, i64)) -> Option<(i64, i64)> {
    let ((top, left), sheet) = area.origin.zip(area.sheet.as_ref())?;
    let merged = crate::cells::merged_on(sheet.as_ref());
    let last = |first: u32, count: usize| first + count.max(1) as u32 - 1;
    crate::live::offset_from(&merged, (top, left, last(top, area.rows()), last(left, area.columns())), by)
}

/// `r.Resize([rowSize], [columnSize])`: the range from the same top-left
/// cell with that many rows and columns; below 1 is error 1004.
pub fn resize(r: &Variant, rows: Option<&Variant>, columns: Option<&Variant>) -> VbaResult<Variant> {
    let target = range(r)?;
    let height = whole(rows, target.rows().max(1) as i64)?;
    let width = whole(columns, target.columns().max(1) as i64)?;
    if height < 1 || width < 1 || !target.more.is_empty() {
        return Err(application_error());
    }
    Ok(object(Range { unit: target.unit, ..target.block(1, 1, height, width)? }))
}

/// A sheet as a Range of all its cells, or a Range as it is.
fn area(target: &Variant) -> VbaResult<Cow<'_, Range>> {
    match target {
        Variant::Object(Object::Worksheet(sheet)) => sheet.top_left().block_unread(1, 1, MAX_ROWS, MAX_COLUMNS).map(Cow::Owned),
        other => range(other),
    }
}

/// `ws.Cells`, `r.Cells`: every cell, also of `r.Rows(2)`.
pub fn all_cells(target: &Variant) -> VbaResult<Variant> {
    in_unit(&*area(target)?, RangeUnit::Cells)
}

fn in_unit(target: &Range, unit: RangeUnit) -> VbaResult<Variant> {
    target.each_area(|area| Ok(Range { unit, more: Vec::new(), is_selection: false, ..area.clone() })).map(object)
}

/// `r.Rows`, `r.Rows(2)`, `ws.Rows("2:3")`: a Range that counts and lists rows.
pub fn rows(target: &Variant, index: Option<&Variant>) -> VbaResult<Variant> {
    rows_or_columns(target, index, RangeUnit::Rows)
}

/// `r.Columns`, `r.Columns(2)`, `ws.Columns("B:C")`.
pub fn columns(target: &Variant, index: Option<&Variant>) -> VbaResult<Variant> {
    rows_or_columns(target, index, RangeUnit::Columns)
}

fn rows_or_columns(target: &Variant, index: Option<&Variant>, unit: RangeUnit) -> VbaResult<Variant> {
    let target = area(target)?;
    match index.filter(|v| !matches!(v, Variant::Missing)) {
        None => in_unit(&target, unit),
        Some(index) => lines(&target, index, unit),
    }
}

/// The row or column of `target` a number names, or those a text does
/// (`"2:3"`, `"B"`), counted from its first. Text of the other kind is error
/// 1004, any other text 13; the text of a cell must be a number, as in Excel.
fn lines(target: &Range, index: &Variant, unit: RangeUnit) -> VbaResult<Variant> {
    let by_row = unit == RangeUnit::Rows;
    let (first, last) = match index {
        Variant::String(text) => {
            let text = text.to_string().replace('$', "");
            let (a, b) = text.split_once(':').unwrap_or((&text, &text));
            match (line_number(a, by_row), line_number(b, by_row)) {
                (Some(a), Some(b)) => (a.min(b), a.max(b)),
                _ if line_number(&text, !by_row).is_some() || parse_address(&text).is_some() => return Err(application_error()),
                _ => return Err(VbaError::type_mismatch()),
            }
        }
        other => {
            let n = i64::from(c_lng(&other.default_value())?);
            (n, n)
        }
    };
    let (height, width) = (target.rows().max(1) as i64, target.columns().max(1) as i64);
    let (row, column, height, width) =
        if by_row { (first, 1, last - first + 1, width) } else { (1, first, height, last - first + 1) };
    // A whole row or column of the sheet is read when its values are used.
    let whole = height == MAX_ROWS || width == MAX_COLUMNS;
    let block = if whole && target.sheet.is_some() {
        target.block_unread(row, column, height, width)?
    } else {
        target.block(row, column, height, width)?
    };
    Ok(object(Range { unit, ..block }))
}

/// `"12"` as a row, `"AB"` as a column.
fn line_number(text: &str, row: bool) -> Option<i64> {
    let text = text.trim();
    if row {
        let digits = !text.is_empty() && text.bytes().all(|b| b.is_ascii_digit());
        return digits.then(|| text.parse().ok()).flatten().filter(|n| (1..=MAX_ROWS).contains(n));
    }
    let letters = !text.is_empty() && text.len() <= 3 && text.bytes().all(|b| b.is_ascii_alphabetic());
    letters
        .then(|| text.bytes().fold(0i64, |n, b| n * 26 + i64::from(b.to_ascii_uppercase() - b'A' + 1)))
        .filter(|n| (1..=MAX_COLUMNS).contains(n))
}

/// A block of the sheet by its absolute place.
fn absolute(target: &Range, (top, left, bottom, right): Corners, unread: bool) -> VbaResult<Range> {
    let (row, column) = target.origin.ok_or_else(place_unknown)?;
    let (row, column) = (top - i64::from(row) + 1, left - i64::from(column) + 1);
    let (height, width) = (bottom - top + 1, right - left + 1);
    if unread {
        target.block_unread(row, column, height, width)
    } else {
        target.block(row, column, height, width)
    }
}

/// First row and column, last row and column.
type Corners = (i64, i64, i64, i64);

fn place_unknown() -> VbaError {
    VbaError::with_description(1004, "The range's position is not known")
}

fn corners_of(target: &Range) -> VbaResult<Corners> {
    let (top, left) = target.origin.ok_or_else(place_unknown)?;
    let (top, left) = (i64::from(top), i64::from(left));
    Ok((top, left, top + target.rows().max(1) as i64 - 1, left + target.columns().max(1) as i64 - 1))
}

/// `r.EntireRow`, a Range of rows. Its cells are read when they are used.
pub fn entire_row(r: &Variant) -> VbaResult<Variant> {
    let target = range(r)?;
    let rows = target.each_area(|area| {
        let (top, _, bottom, _) = corners_of(area)?;
        Ok(Range { unit: RangeUnit::Rows, ..absolute(area, (top, 1, bottom, MAX_COLUMNS), true)? })
    });
    rows.map(object)
}

/// `r.EntireColumn`, a Range of columns.
pub fn entire_column(r: &Variant) -> VbaResult<Variant> {
    let target = range(r)?;
    let columns = target.each_area(|area| {
        let (_, left, _, right) = corners_of(area)?;
        Ok(Range { unit: RangeUnit::Columns, ..absolute(area, (1, left, MAX_ROWS, right), true)? })
    });
    columns.map(object)
}

/// `r.CurrentRegion` in a function called from a cell: the range itself, not
/// the block around it (Excel's answer; it finds the block only in a macro).
pub fn current_region(r: &Variant) -> VbaResult<Variant> {
    let target = range(r)?;
    if let (Some(sheet), Some(at)) = (target.sheet.as_ref().filter(|s| s.live().is_some_and(|l| !l.is_calculating())), target.origin) {
        crate::live::check_open(sheet.as_ref())?;
        sheet.live().map_or(Ok(()), |live| live.check_command())?;
        return area_of(sheet, crate::live::current_region(sheet.as_ref(), at));
    }
    all_cells(r)
}

/// `r.Areas.Count`.
pub fn areas_count(r: &Variant) -> VbaResult<Variant> {
    range(r).map(|r| Variant::Long(1 + r.more.len() as i32))
}

/// `r.Areas(1)`.
pub fn areas_item(r: &Variant, index: &Variant) -> VbaResult<Variant> {
    let areas = range(r)?.areas();
    let at = usize::try_from(c_lng(&index.default_value())?).ok().and_then(|n| n.checked_sub(1));
    let area = at.and_then(|at| areas.get(at)).ok_or_else(application_error)?;
    in_unit(area, RangeUnit::Cells)
}

/// `r.Areas`, for `For Each`.
pub fn areas(r: &Variant) -> VbaResult<Variant> {
    let areas = range(r)?.areas().iter().map(|a| in_unit(a, RangeUnit::Cells)).collect::<VbaResult<_>>()?;
    Ok(Variant::Array(Box::new(Array::from_items(1, areas))))
}

/// The Ranges `Intersect` and `Union` are given: on one sheet, else error 1004.
fn on_one_sheet(ranges: &[Variant]) -> VbaResult<Vec<Cow<'_, Range>>> {
    let ranges: Vec<Cow<'_, Range>> = ranges.iter().map(range).collect::<VbaResult<_>>()?;
    let sheet = |r: &Range| r.sheet.clone().map(|sheet| Worksheet { sheet });
    match ranges.split_first() {
        Some((first, rest)) if rest.iter().all(|r| sheet(r) == sheet(first)) => Ok(ranges),
        _ => Err(application_error()),
    }
}

/// `Intersect(a, b, …)`: the cells in all of them, Nothing when there are none.
pub fn intersect(ranges: &[Variant]) -> VbaResult<Variant> {
    let ranges = on_one_sheet(ranges)?;
    let mut ranges = ranges.into_iter();
    let mut found = ranges.next().ok_or_else(application_error)?.areas();
    for other in ranges {
        let others = other.areas();
        let mut both = Vec::new();
        for (a, b) in found.iter().flat_map(|a| others.iter().map(move |b| (a, b))) {
            both.extend(shared(a, b)?);
        }
        found = both;
    }
    Ok(Range::of_areas(found).map_or(Variant::Object(Object::Nothing), object))
}

/// The cells of two rectangles that are in both.
fn shared(a: &Range, b: &Range) -> VbaResult<Option<Range>> {
    let (x, y) = (corners_of(a)?, corners_of(b)?);
    let both = (x.0.max(y.0), x.1.max(y.1), x.2.min(y.2), x.3.min(y.3));
    if both.0 > both.2 || both.1 > both.3 {
        return Ok(None);
    }
    // The Range that has read its cells gives them without the sheet.
    rectangle(if a.unread { b } else { a }, both).map(Some)
}

/// A block by its absolute place; a whole row or column is read when used.
fn rectangle(source: &Range, corners: Corners) -> VbaResult<Range> {
    let whole = corners.2 - corners.0 + 1 == MAX_ROWS || corners.3 - corners.1 + 1 == MAX_COLUMNS;
    absolute(source, corners, whole)
}

/// `Union(a, b, …)`: the areas of all of them. As in Excel, two that make one
/// rectangle become one, and one inside another goes; others that overlap
/// stay as they are, and a cell in both counts twice.
pub fn union(ranges: &[Variant]) -> VbaResult<Variant> {
    let ranges = on_one_sheet(ranges)?;
    let mut found: Vec<Range> = Vec::new();
    for area in ranges.iter().flat_map(|r| r.areas()) {
        found.push(area);
        while let Some((first, second, corners)) = one_rectangle(&found)? {
            let gone = found.remove(second);
            let source = if found[first].unread { &gone } else { &found[first] };
            found[first] = rectangle(source, corners)?;
        }
    }
    Range::of_areas(found).map(object).ok_or_else(application_error)
}

/// The first two areas that together are one rectangle, and that rectangle.
fn one_rectangle(areas: &[Range]) -> VbaResult<Option<(usize, usize, Corners)>> {
    let corners: Vec<Corners> = areas.iter().map(corners_of).collect::<VbaResult<_>>()?;
    // Side by side or overlapping, between the same edges.
    let joined = |a: (i64, i64), b: (i64, i64)| a.0 <= b.1 + 1 && b.0 <= a.1 + 1;
    let inside = |a: Corners, b: Corners| a.0 >= b.0 && a.1 >= b.1 && a.2 <= b.2 && a.3 <= b.3;
    for (j, b) in corners.iter().enumerate() {
        for (i, a) in corners[..j].iter().enumerate() {
            let one = ((a.0, a.2) == (b.0, b.2) && joined((a.1, a.3), (b.1, b.3)))
                || ((a.1, a.3) == (b.1, b.3) && joined((a.0, a.2), (b.0, b.2)))
                || inside(*a, *b)
                || inside(*b, *a);
            if one {
                return Ok(Some((i, j, (a.0.min(b.0), a.1.min(b.1), a.2.max(b.2), a.3.max(b.3)))));
            }
        }
    }
    Ok(None)
}

/// The workbook's sheets, as they are now.
fn sheets() -> Vec<Arc<dyn Sheet>> {
    crate::live::sheets_now(&settings::current(|s| s.workbook.sheets.clone()))
}

/// `Worksheets.Count`.
pub fn sheets_count() -> Variant {
    Variant::Long(sheets().len() as i32)
}

/// The sheets, for `For Each ws In Worksheets`.
pub fn all_sheets() -> Variant {
    let sheets = sheets();
    let sheets = sheets.into_iter().map(|sheet| Variant::Object(Object::Worksheet(Worksheet { sheet }))).collect();
    Variant::Array(Box::new(Array::from_items(1, sheets)))
}

/// `ws.Index`: the sheet's place in the workbook, from 1.
pub fn sheet_index(target: &Variant) -> VbaResult<Variant> {
    if let Variant::Object(Object::List(list)) = target {
        return list.index();
    }
    if let Variant::Object(Object::Shape(shape)) = target {
        return shape.call("index", vec![], vec![]);
    }
    if let Variant::Object(Object::Name(name)) = target {
        return name.index();
    }
    let Variant::Object(Object::Worksheet(sheet)) = target else {
        return Err(if is_object(target) { no_such_member() } else { not_a_range(target) });
    };
    crate::live::check_there(sheet.sheet.as_ref())?;
    let at = sheets().iter().position(|other| other.name() == sheet.name());
    let at = at.ok_or_else(|| VbaError::with_description(1004, "The sheet's place in the workbook is not known"))?;
    Ok(Variant::Long(at as i32 + 1))
}

/// `ws.UsedRange`: as the workbook's file records it, formatted blank cells
/// included.
pub fn used_range(target: &Variant) -> VbaResult<Variant> {
    let Variant::Object(Object::Worksheet(sheet)) = target else {
        return Err(if is_object(target) { no_such_member() } else { not_a_range(target) });
    };
    let (top, left, bottom, right) = sheet.sheet.used_range().ok_or_else(|| {
        VbaError::with_description(1004, format!("The workbook doesn't say which cells of {} are used", sheet.name()))
    })?;
    let corners = (i64::from(top), i64::from(left), i64::from(bottom), i64::from(right));
    absolute(&sheet.top_left(), corners, true).map(object)
}

/// Column `n` (from 1) as letters: 1 is A, 27 is AA.
pub(crate) fn column_letters(mut n: u32) -> String {
    let mut letters = Vec::new();
    while n > 0 {
        let digit = (n - 1) % 26;
        letters.push(char::from(b'A' + digit as u8));
        n = (n - 1) / 26;
    }
    letters.iter().rev().collect()
}

/// `xlR1C1`.
const R1C1: i32 = -4150;

/// How `Address` writes a place.
struct Style {
    row_absolute: bool,
    column_absolute: bool,
    r1c1: bool,
    /// The cell a relative R1C1 address counts from.
    from: (i64, i64),
}

impl Style {
    fn row(&self, row: i64) -> String {
        match (self.r1c1, self.row_absolute) {
            (false, absolute) => format!("{}{row}", if absolute { "$" } else { "" }),
            (true, true) => format!("R{row}"),
            (true, false) => Style::relative('R', row - self.from.0),
        }
    }

    fn column(&self, column: i64) -> String {
        match (self.r1c1, self.column_absolute) {
            (false, absolute) => format!("{}{}", if absolute { "$" } else { "" }, column_letters(column as u32)),
            (true, true) => format!("C{column}"),
            (true, false) => Style::relative('C', column - self.from.1),
        }
    }

    fn relative(letter: char, by: i64) -> String {
        if by == 0 { letter.to_string() } else { format!("{letter}[{by}]") }
    }

    fn cell(&self, row: i64, column: i64) -> String {
        if self.r1c1 {
            format!("{}{}", self.row(row), self.column(column))
        } else {
            format!("{}{}", self.column(column), self.row(row))
        }
    }

    fn area(&self, (top, left, bottom, right): Corners) -> String {
        // Whole columns and rows: `$A:$C`, `$1:$3`; one is `C1` or `R1` in R1C1.
        let lines = |a: String, b: String| if self.r1c1 && a == b { a } else { format!("{a}:{b}") };
        if left == 1 && right == MAX_COLUMNS {
            lines(self.row(top), self.row(bottom))
        } else if top == 1 && bottom == MAX_ROWS {
            lines(self.column(left), self.column(right))
        } else if (top, left) == (bottom, right) {
            self.cell(top, left)
        } else {
            format!("{}:{}", self.cell(top, left), self.cell(bottom, right))
        }
    }
}

/// `r.Address([rowAbsolute], [columnAbsolute], [referenceStyle], [external],
/// [relativeTo])`: "$A$1", "$A$1:$B$3,$D$4", "A1" with both False, "R1C1" for
/// `xlR1C1`. A relative R1C1 address counts from `relativeTo`, or A1.
/// `External:=True` puts the workbook and sheet first: "[Rates.xlsm]Data!$A$1".
pub fn address(
    r: &Variant, row_absolute: Option<&Variant>, column_absolute: Option<&Variant>, style: Option<&Variant>,
    external: Option<&Variant>, relative_to: Option<&Variant>,
) -> VbaResult<Variant> {
    // A hyperlink's.
    if let Variant::Object(Object::Attached(attached)) = r {
        return attached.call("address");
    }
    let flag = |v: Option<&Variant>, default: bool| match v {
        None | Some(Variant::Missing) => Ok(default),
        Some(v) => crate::convert::c_bool(&v.default_value()),
    };
    let from = match relative_to {
        None | Some(Variant::Missing) => (1, 1),
        Some(cell) => origin(cell).map(|(row, column)| (i64::from(row), i64::from(column)))?,
    };
    let style = Style {
        row_absolute: flag(row_absolute, true)?,
        column_absolute: flag(column_absolute, true)?,
        r1c1: whole(style, 1)? == i64::from(R1C1),
        from,
    };
    let target = range(r)?;
    let place = if flag(external, false)? { external_place(&target)? } else { String::new() };
    let areas: Vec<String> =
        target.areas().iter().map(|area| corners_of(area).map(|c| style.area(c))).collect::<VbaResult<_>>()?;
    Ok(Variant::from(format!("{place}{}", areas.join(","))))
}

/// `[Rates.xlsm]Data!`, in quotes when a name needs them.
fn external_place(target: &Range) -> VbaResult<String> {
    let workbook = settings::current(|s| s.workbook.name.clone());
    let sheet = target.sheet.as_ref().map(|s| s.name().to_string()).unwrap_or_default();
    if workbook.is_empty() || sheet.is_empty() {
        return Err(VbaError::with_description(1004, "The workbook's or the sheet's name is not known"));
    }
    let plain = |name: &str| name.chars().all(|c| c.is_alphanumeric() || c == '_' || c == '.');
    let cell_like = parse_address(&sheet).is_some() || sheet.starts_with(|c: char| c.is_ascii_digit());
    let place = format!("[{workbook}]{sheet}");
    Ok(if plain(&workbook) && plain(&sheet) && !cell_like { format!("{place}!") } else { format!("'{}'!", place.replace('\'', "''")) })
}

/// `Application.Caller`: the cell whose formula calls the function. Its
/// `.Value` is Empty (Excel gives the value the cell had before); its place
/// and sheet are known, so `.Address`, `.Row` and `.Offset` work. Without a
/// calling cell (called from VBA) it is error value 2023, as in Excel. In a macro that a
/// button runs it is the button's name.
pub fn caller() -> VbaResult<Variant> {
    let caller = settings::current(|s| s.workbook.caller.clone());
    Ok(match caller {
        Some((sheet, row, column)) => {
            let values = vec![vec![Variant::Empty]];
            object(Range { values, origin: Some((row, column)), sheet: Some(sheet), ..Range::default() })
        }
        None => settings::current(|s| s.workbook.clicked.clone()).map_or(Variant::Error(2023), Variant::from),
    })
}

/// `ActiveSheet`: the calling cell's sheet. (In Excel it is the sheet active
/// when the calculation runs, usually the caller's.)
pub fn active_sheet() -> VbaResult<Variant> {
    match settings::current(|s| s.workbook.caller.as_ref().map(|(sheet, _, _)| sheet.clone()).or_else(|| {
        let first = s.workbook.active.as_ref()?;
        first.live().map_or_else(|| Some(first.clone()), |live| live.active())
    })) {
        Some(sheet) => Ok(Variant::Object(Object::Worksheet(Worksheet { sheet }))),
        None => Err(VbaError::with_description(1004, "No active sheet: the function isn't called from a cell")),
    }
}

/// `Worksheets(index)` / `Sheets(index)`: a sheet by name (ignoring case) or
/// by number in the workbook's order; error 9 for one the function wasn't
/// given (or that doesn't exist).
pub fn worksheet(index: &Variant) -> VbaResult<Variant> {
    let workbook = settings::current(|s| s.workbook.clone());
    let index = index.default_value();
    if crate::info::is_array(&index) {
        return crate::live::sheets_of(&index);
    }
    let sheet = match &index {
        Variant::String(name) => {
            let name = name.to_string().to_lowercase();
            let caller = workbook.caller.iter().map(|(sheet, _, _)| sheet);
            sheets().iter().chain(caller).find(|s| s.name().to_lowercase() == name).cloned()
        }
        other => {
            let n = c_lng(other)?;
            usize::try_from(n).ok().and_then(|n| n.checked_sub(1)).and_then(|n| sheets().get(n).cloned())
        }
    };
    match sheet {
        Some(sheet) => Ok(Variant::Object(Object::Worksheet(Worksheet { sheet }))),
        None => Err(VbaError::new(crate::error::SUBSCRIPT)),
    }
}

/// `Worksheets(index)` where `For Each` goes through it: `Worksheets(Array("A", "B"))` is several.
pub fn worksheets_in(index: &Variant) -> VbaResult<Variant> {
    let index = index.default_value();
    if !crate::info::is_array(&index) {
        return worksheet(&index);
    }
    let sheets: VbaResult<Vec<Variant>> = crate::arrays::for_each(&index)?.map(|one| worksheet(&one)).collect();
    Ok(crate::arrays::array_of(0, sheets?))
}

/// `ws.Name`: a worksheet's name.
pub fn name(target: &Variant) -> VbaResult<Variant> {
    match target {
        Variant::Object(Object::List(list)) => list.name(),
        Variant::Object(Object::Name(name)) => Ok(name.name()),
        Variant::Object(Object::Range(range)) => crate::facts::name_of(range),
        Variant::Object(Object::Workbook) if crate::settings::current(|s| !s.workbook.name.is_empty()) => Ok(crate::facts::workbook_name()),
        Variant::Object(Object::Workbook) => Err(crate::objects::member_of_workbook("Name")),
        Variant::Object(Object::Attached(attached)) => attached.call("name"),
        Variant::Object(Object::Shape(shape)) => shape.call("name", vec![], vec![]),
        Variant::Object(Object::Drawing(drawing)) => drawing.call("name", vec![], vec![]),
        Variant::Object(Object::Worksheet(sheet)) => {
            crate::live::check_there(sheet.sheet.as_ref())?;
            Ok(Variant::from(sheet.name()))
        }
        _ if is_object(target) => Err(no_such_member()),
        _ => Err(not_a_range(target)),
    }
}

/// `r.Worksheet` / `r.Parent`: the sheet a Range is on.
pub fn parent(target: &Variant) -> VbaResult<Variant> {
    match target {
        Variant::Object(Object::List(list)) => Ok(list.parent()),
        Variant::Object(Object::Name(name)) => name.parent(),
        Variant::Object(Object::Sort(sort)) => sort.call("parent", vec![], vec![]),
        Variant::Object(Object::Attached(attached)) => attached.call("parent"),
        Variant::Object(Object::Shape(shape)) => shape.call("parent", vec![], vec![]),
        Variant::Object(Object::Drawing(drawing)) => drawing.call("parent", vec![], vec![]),
        Variant::Object(Object::Range(range)) => match &range.sheet {
            Some(sheet) => Ok(Variant::Object(Object::Worksheet(Worksheet { sheet: sheet.clone() }))),
            None => Err(VbaError::with_description(1004, "The range's sheet is not known")),
        },
        Variant::Object(Object::Worksheet(_)) => Ok(Variant::Object(Object::Workbook)),
        _ if is_object(target) => Err(no_such_member()),
        _ => Err(not_a_range(target)),
    }
}

/// `ws.Range("B2")`, `ws.Range("B2:C5")`, `ws.Range(cell1, cell2)`; on a
/// Range, `r.Range("A1")` counts from its top-left cell, as in Excel. Whole
/// rows or columns (`A:A`) and names are error 1004.
///
/// A text may name the target's sheet (`ws.Range("Data!B2")`), and no other.
pub fn sheet_range(target: &Variant, first: &Variant, last: Option<&Variant>) -> VbaResult<Variant> {
    if let (Variant::String(text), None | Some(Variant::Missing)) = (first, last) {
        let text = text.to_string();
        if let Some(found) = of_named_sheet(target, &text, false) {
            return found;
        }
        let found = range_of(target, first, last)?;
        // A name of cells on another sheet.
        let is_of = |own: &str| !matches!(&found, Variant::Object(Object::Range(r)) if r.sheet.as_ref().is_some_and(|s| s.key() != own));
        return match target {
            Variant::Object(Object::Worksheet(w)) if !is_of(w.sheet.key()) => Err(no_range(target)),
            Variant::Object(Object::Range(r)) if r.sheet.as_ref().is_some_and(|s| !is_of(s.key())) => Err(application_error()),
            _ => Ok(found),
        };
    }
    range_of(target, first, last)
}

/// `Range("'My Lists'!A1:B2")`: the cells of the sheet the text names, or None where it names none. `target` is
/// the active sheet where `is_any`, and otherwise the sheet or Range the cells have to be of.
fn of_named_sheet(target: &Variant, text: &str, is_any: bool) -> Option<VbaResult<Variant>> {
    let trimmed = text.trim();
    let bare = trimmed.strip_prefix('=').unwrap_or(trimmed).replace("! ", "!");
    let (mut address, mut part, mut sheets) = (String::new(), String::new(), Vec::new());
    let (mut in_quotes, mut depth) = (false, 0u32);
    let mut is_named = false;
    for c in bare.chars().chain([',']) {
        match c {
            '\'' if depth == 0 => in_quotes = !in_quotes,
            '[' if !in_quotes => depth += 1,
            ']' if !in_quotes => depth = depth.saturating_sub(1),
            '!' if !in_quotes && depth == 0 => {
                sheets.push(Some(std::mem::take(&mut part)));
                is_named = true;
                continue;
            }
            ',' | ':' | ' ' if !in_quotes && depth == 0 => {
                if !is_named && !part.is_empty() {
                    sheets.push(None);
                }
                // The second corner of `Data!B2:C3` is of Data too.
                is_named = c == ':';
                address.push_str(&std::mem::take(&mut part));
                address.push(c);
                continue;
            }
            _ => {}
        }
        part.push(c);
    }
    address.pop();
    if sheets.iter().all(Option::is_none) {
        // `=B2` is B2.
        return trimmed.starts_with('=').then(|| {
            let bare = Variant::from(bare.as_str());
            if is_any { range_between(target, &bare, None) } else { sheet_range(target, &bare, None) }
        });
    }
    Some(cells_of_sheet(target, &sheets, &address, is_any))
}

/// The cells at `address` of the one sheet that `sheets` name, as written; those without a name are of the target's.
fn cells_of_sheet(target: &Variant, sheets: &[Option<String>], address: &str, is_any: bool) -> VbaResult<Variant> {
    let failed = || match target {
        _ if is_any => no_range_of("_Global"),
        Variant::Object(Object::Range(_)) => application_error(),
        _ => no_range(target),
    };
    let workbook = settings::current(|s| s.workbook.clone());
    let own = match target {
        Variant::Object(Object::Range(r)) => r.sheet.as_ref().map(|sheet| sheet.key().to_string()),
        Variant::Object(Object::Worksheet(w)) => Some(w.sheet.key().to_string()),
        _ => None,
    };
    let mut wanted = None;
    for sheet in sheets {
        let key = match sheet {
            None => own.clone(),
            Some(sheet) => {
                let plain = sheet.strip_prefix('\'').and_then(|s| s.strip_suffix('\'')).map_or(sheet.clone(), |s| s.replace("''", "'"));
                let name = match plain.strip_prefix('[').and_then(|s| s.split_once(']')) {
                    Some((book, name)) if book.eq_ignore_ascii_case(&workbook.name) => name.to_string(),
                    Some(_) => return Err(failed()),
                    None => plain,
                };
                match worksheet(&Variant::from(name.as_str())) {
                    Ok(Variant::Object(Object::Worksheet(w))) => Some(w.sheet.key().to_string()),
                    _ => return Err(failed()),
                }
            }
        };
        if key.is_none() || wanted.as_ref().is_some_and(|wanted| *wanted != key) {
            return Err(failed());
        }
        wanted = Some(key);
    }
    let wanted = wanted.flatten().ok_or_else(failed)?;
    if !is_any && own.as_ref() != Some(&wanted) {
        return Err(failed());
    }
    if address.trim().is_empty() {
        return Err(failed());
    }
    let sheet = if is_any { worksheet(&Variant::from(wanted.as_str()))? } else { target.clone() };
    // Of a sheet by its name, a name of the workbook may be of any: `Range("Data!Rates")`.
    let found = if is_any { range_of(&sheet, &Variant::from(address), None) } else { sheet_range(&sheet, &Variant::from(address), None) };
    found.map_err(|e| if e.number == 1004 { failed() } else { e })
}

fn range_of(target: &Variant, first: &Variant, last: Option<&Variant>) -> VbaResult<Variant> {
    // A table's row, column or whole: `row.Range(1, 2)` is a cell of its `Range`.
    if let Variant::Object(Object::List(list)) = target {
        return item(&list.range()?, first, last);
    }
    // One Range is the address its cell holds.
    if let (Variant::Object(Object::Range(r)), None | Some(Variant::Missing)) = (first, last) {
        let held = Variant::Object(Object::Range(r.clone())).default_value();
        let held = Some(held).filter(|v| matches!(v, Variant::String(_))).ok_or_else(|| no_range(target))?;
        return sheet_range(target, &held, None);
    }
    let base = reach(target)?;
    let sheet_of = |r: &Range| r.sheet.as_ref().map(|sheet| sheet.key().to_string());
    let own_sheet = sheet_of(&base);
    let corners = |v: &Variant| -> VbaResult<((i64, i64), (i64, i64))> {
        match v {
            Variant::Object(Object::Range(r)) => {
                let r = current(r)?;
                if sheet_of(&r).zip(own_sheet.clone()).is_some_and(|(sheet, own)| sheet != own) {
                    return Err(no_range(target));
                }
                let unknown = || VbaError::with_description(1004, "The range's position is not known");
                let (top, left) = r.origin.ok_or_else(unknown)?;
                let (top, left) = (i64::from(top), i64::from(left));
                let (rows, columns) = (r.rows().max(1) as i64, r.columns().max(1) as i64);
                Ok(((top, left), (top + rows - 1, left + columns - 1)))
            }
            other => {
                let text = crate::convert::c_str(other)?.to_string();
                parse_address(&text).ok_or_else(|| {
                    VbaError::with_description(1004, not_an_address(&text))
                })
            }
        }
    };
    // `Range("A1,C3:D4")`, `Range("A1:C3 B2:D4")`: several, or the cells in both.
    if let (Variant::String(text), None | Some(Variant::Missing)) = (first, last) {
        let text = text.to_string();
        if !text.contains('\'') || text.contains('[') {
            let parts = |by: char| crate::tables::split(&text, by).into_iter().map(str::trim).filter(|p| !p.is_empty()).map(Variant::from).collect::<Vec<_>>();
            let areas = parts(',');
            if areas.len() > 1 {
                let areas = areas.iter().map(|part| range_of(target, part, None)).collect::<VbaResult<Vec<_>>>()?;
                let areas = areas.iter().map(|a| range(a).map(|a| a.areas())).collect::<VbaResult<Vec<_>>>()?;
                return Range::of_areas(areas.into_iter().flatten()).map(object).ok_or_else(application_error);
            }
            let crossing = parts(' ');
            if crossing.len() > 1 && crossing.iter().all(|p| !matches!(p, Variant::String(s) if s.to_string().contains('!'))) {
                let both = crossing.iter().map(|part| range_of(target, part, None)).collect::<VbaResult<Vec<_>>>()?;
                return match intersect(&both)? {
                    Variant::Object(Object::Nothing) => Err(application_error()),
                    found => Ok(found),
                };
            }
        }
    }
    if let (Variant::Object(Object::Range(r)), Some(_)) = (first, last) {
        if !r.more.is_empty() {
            return Err(application_error());
        }
    }
    // A name of the workbook (`Range("Rates")`): its range, wherever it is.
    if let Some(named) = named_range(target, first, last)? {
        // Its address too counts from the first cell of a Range.
        let cells = range(&named)?;
        let is_own = own_sheet.is_some() && sheet_of(&cells) == own_sheet;
        return match (target, cells.origin) {
            (Variant::Object(Object::Range(_)), Some((top, left))) if is_own && cells.more.is_empty() => {
                Ok(object(base.block(i64::from(top), i64::from(left), cells.rows() as i64, cells.columns() as i64)?))
            }
            _ => Ok(named),
        };
    }
    let ((mut top, mut left), (mut bottom, mut right)) = corners(first)?;
    if let Some(last) = last.filter(|v| !matches!(v, Variant::Missing)) {
        let ((t, l), (b, r)) = corners(last)?;
        (top, left, bottom, right) = (top.min(t), left.min(l), bottom.max(b), right.max(r));
    }
    // Counted from the target's top-left cell (a sheet's is A1), also where the corners are Ranges:
    // `Range("B2:D9").Range(Range("A1"), Range("C3"))` is B2:D4.
    Ok(object(base.block(top, left, bottom - top + 1, right - left + 1)?))
}

/// `Range(first[, last])` of no sheet in particular: two Ranges of one sheet are cells of that sheet,
/// any other corners are of the `active` one. One text may name a sheet, or be a name of cells on any.
pub fn range_between(active: &Variant, first: &Variant, last: Option<&Variant>) -> VbaResult<Variant> {
    if let (Variant::Object(Object::Range(a)), Some(Variant::Object(Object::Range(b)))) = (first, last) {
        if let (Some(sheet), Some(other)) = (&a.sheet, &b.sheet) {
            if sheet.key() == other.key() {
                return sheet_range(&worksheet(&Variant::from(sheet.key()))?, first, last);
            }
            return Err(no_range_of("_Global"));
        }
    }
    if let (Variant::String(text), None | Some(Variant::Missing)) = (first, last) {
        return match of_named_sheet(active, &text.to_string(), true) {
            Some(found) => found,
            None => range_of(active, first, last),
        };
    }
    let of_sheet = no_range_of("_Worksheet").description;
    sheet_range(active, first, last).map_err(|e| if e.description == of_sheet { no_range_of("_Global") } else { e })
}

/// `Worksheets("Data").Range(…)`, a member Excel finds when it runs: what it says where there is no such range.
pub fn found_late(range: VbaResult<Variant>) -> VbaResult<Variant> {
    range.map_err(|e| if e.description == no_range_of("_Worksheet").description { application_error() } else { e })
}

/// `Range(…)` whose corners are on another sheet, or whose cell holds no address.
pub(crate) fn no_range(target: &Variant) -> VbaError {
    no_range_of(if matches!(target, Variant::Object(Object::Worksheet(_))) { "_Worksheet" } else { "Range" })
}

pub(crate) fn no_range_of(object: &str) -> VbaError {
    VbaError::with_description(1004, format!("Method 'Range' of object '{object}' failed"))
}

/// `B2` as its row and column; None for anything else.
pub(crate) fn cell_address(text: &str) -> Option<(u32, u32)> {
    let (first, last) = parse_address(text)?;
    (first == last).then(|| u32::try_from(first.0).ok().zip(u32::try_from(first.1).ok())).flatten()
}

fn not_an_address(text: &str) -> String {
    format!("Range(\"{text}\"): not a cell address (B2, B2:C5, A:A) or a name of the workbook")
}

/// `Range("Rates")` (`ws.Range("Rates")`): the range the workbook name refers
/// to, a name local to the sheet first. None when `first` is an address, a
/// Range or `last` is given.
fn named_range(target: &Variant, first: &Variant, last: Option<&Variant>) -> VbaResult<Option<Variant>> {
    if last.is_some_and(|v| !matches!(v, Variant::Missing)) || matches!(first, Variant::Object(_)) {
        return Ok(None);
    }
    let text = crate::convert::c_str(first)?.to_string();
    if parse_address(&text).is_some() {
        return Ok(None);
    }
    let workbook = settings::current(|s| s.workbook.clone());
    let own_sheet = match target {
        Variant::Object(Object::Worksheet(w)) => Some(w.sheet.key().to_string()),
        Variant::Object(Object::Range(r)) => r.sheet.as_ref().map(|s| s.key().to_string()),
        _ => None,
    };
    let of = match target {
        Variant::Object(Object::Worksheet(w)) => Some(&w.sheet),
        Variant::Object(Object::Range(r)) => r.sheet.as_ref(),
        _ => None,
    };
    // One of a copy that a macro made.
    if let Some((sheet, (_, area))) = of.and_then(|sheet| Some((sheet, sheet.live()?.own_name(&text)?))) {
        return area_of(sheet, area).map(Some);
    }
    let find = |wanted: &str| {
        let wanted = wanted.to_lowercase();
        workbook.names.iter().find(|(name, _, _)| name.to_lowercase() == wanted)
    };
    let local = own_sheet.as_ref().and_then(|sheet| find(&format!("{sheet}!{text}")));
    let named = local.or_else(|| find(&text));
    let live = workbook.sheets.iter().find_map(|sheet| sheet.live());
    if named.is_none() {
        // One a macro added.
        if let Some((sheet, area)) = live.and_then(|live| live.name_now(&text)) {
            return area_of(&sheet, area).map(Some);
        }
        if let Some((sheet, (top, left, bottom, right))) = crate::tables::referred(&text)? {
            // A table on a sheet that the macro made has the name the sheet has now.
            let made = live.and_then(|live| live.sheet_called(&sheet));
            let sheet = made.map_or_else(|| sheet_given(&workbook, &sheet, &text), Ok)?;
            return area_of(&sheet, (top, left, bottom, right)).map(Some);
        }
    }
    let Some((name, sheet_name, address)) = named else {
        return Err(VbaError::with_description(1004, not_an_address(&text)));
    };
    // A macro may have moved its cells.
    if let Some((sheet, area)) = live.and_then(|live| live.name_now(name)) {
        return area_of(&sheet, area).map(Some);
    }
    if live.is_some_and(|live| live.is_name_deleted(name)) {
        return Err(VbaError::with_description(1004, not_an_address(&text)));
    }
    let sheet = sheet_given(&workbook, sheet_name, &text)?;
    let ws = Variant::Object(Object::Worksheet(Worksheet { sheet }));
    sheet_range(&ws, &Variant::from(address.as_str()), None).map(Some)
}

/// The sheet `name`, which the name or table `text` is on.
fn sheet_given(workbook: &settings::Workbook, name: &str, text: &str) -> VbaResult<Arc<dyn Sheet>> {
    let caller = workbook.caller.iter().map(|(sheet, _, _)| sheet);
    let wanted = name.to_lowercase();
    workbook.sheets.iter().chain(caller).find(|s| s.key().to_lowercase() == wanted).cloned().ok_or_else(|| {
        let why = format!("The name {text} is on the sheet {name}, which the function wasn't given");
        VbaError::with_description(1004, why)
    })
}

/// The cells of `sheet` from the first row and column to the last, from 1.
pub(crate) fn area_of(sheet: &Arc<dyn Sheet>, (top, left, bottom, right): (u32, u32, u32, u32)) -> VbaResult<Variant> {
    let corners = (i64::from(top), i64::from(left), i64::from(bottom), i64::from(right));
    absolute(&Worksheet { sheet: sheet.clone() }.top_left(), corners, true).map(object)
}

/// `$B$2:$C$9`, `$A:$B`, `$2:$4` or `$B$2`.
pub(crate) fn absolute_address((top, left, bottom, right): (u32, u32, u32, u32)) -> String {
    let (first, last) = (column_letters(left), column_letters(right));
    match (i64::from(bottom - top) + 1 == MAX_ROWS, i64::from(right - left) + 1 == MAX_COLUMNS) {
        (true, _) => format!("${first}:${last}"),
        (_, true) => format!("${top}:${bottom}"),
        _ if (top, left) == (bottom, right) => format!("${first}${top}"),
        _ => format!("${first}${top}:${last}${bottom}"),
    }
}

/// The place of `$B$2:$C$9`; None for anything else.
pub(crate) fn area_in(text: &str) -> Option<(u32, u32, u32, u32)> {
    let ((top, left), (bottom, right)) = parse_address(text)?;
    let one = |n: i64| u32::try_from(n).ok();
    Some((one(top)?, one(left)?, one(bottom)?, one(right)?))
}

/// The row and column of a Range's first cell.
pub(crate) fn first_cell(target: &Variant) -> VbaResult<(u32, u32)> {
    range(target)?.origin.ok_or_else(place_unknown)
}

/// "B2", "$B$2", "B2:C5", whole columns "A:C" and whole rows "1:3" as
/// ((top, left), (bottom, right)); None for anything else.
fn parse_address(text: &str) -> Option<((i64, i64), (i64, i64))> {
    let text = text.replace('$', "");
    let text = text.trim();
    if let Some((a, b)) = text.split_once(':') {
        let letters = |s: &str| -> Option<i64> {
            (!s.is_empty() && s.len() <= 3 && s.bytes().all(|b| b.is_ascii_alphabetic()))
                .then(|| s.bytes().fold(0i64, |n, b| n * 26 + i64::from(b.to_ascii_uppercase() - b'A' + 1)))
                .filter(|c| (1..=MAX_COLUMNS).contains(c))
        };
        let digits = |s: &str| -> Option<i64> {
            (!s.is_empty() && s.bytes().all(|b| b.is_ascii_digit()))
                .then(|| s.parse().ok())
                .flatten()
                .filter(|r| (1..=MAX_ROWS).contains(r))
        };
        if let (Some(x), Some(y)) = (letters(a), letters(b)) {
            return Some(((1, x.min(y)), (MAX_ROWS, x.max(y))));
        }
        if let (Some(x), Some(y)) = (digits(a), digits(b)) {
            return Some(((x.min(y), 1), (x.max(y), MAX_COLUMNS)));
        }
    }
    let cell = |a1: &str| -> Option<(i64, i64)> {
        let a1 = a1.trim().replace('$', "");
        let letters: String = a1.chars().take_while(char::is_ascii_alphabetic).collect();
        let digits = &a1[letters.len()..];
        if letters.is_empty() || letters.len() > 3 || digits.is_empty() || !digits.bytes().all(|b| b.is_ascii_digit()) {
            return None;
        }
        let column = letters.bytes().fold(0i64, |n, b| n * 26 + i64::from(b.to_ascii_uppercase() - b'A' + 1));
        let row: i64 = digits.parse().ok()?;
        ((1..=MAX_ROWS).contains(&row) && (1..=MAX_COLUMNS).contains(&column)).then_some((row, column))
    };
    // `A1:B2:D3` is the block that holds all three.
    let cells: Vec<(i64, i64)> = text.split(':').map(cell).collect::<Option<_>>()?;
    let first = *cells.first()?;
    Some(cells.iter().fold((first, first), |(a, b), c| ((a.0.min(c.0), a.1.min(c.1)), (b.0.max(c.0), b.1.max(c.1)))))
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::variant::Sheet;
    use std::sync::Arc;

    /// A sheet whose every cell holds row * 100 + column.
    struct Numbers;

    impl Sheet for Numbers {
        fn cell(&self, row: u32, column: u32) -> VbaResult<Variant> {
            Ok(Variant::Double(f64::from(row * 100 + column)))
        }
    }

    /// [`Numbers`] with a name.
    struct Named(&'static str);

    impl Sheet for Named {
        fn cell(&self, row: u32, column: u32) -> VbaResult<Variant> {
            Numbers.cell(row, column)
        }

        fn name(&self) -> &str {
            self.0
        }
    }

    /// `f` called from Calc!C4, with the sheets Rates and Data.
    fn in_workbook<T>(f: impl FnOnce() -> T) -> T {
        let mut settings = crate::Settings::default();
        let sheet = |name| -> Arc<dyn Sheet> { Arc::new(Named(name)) };
        let caller = Some((sheet("Calc"), 4, 3));
        let names = vec![
            ("Rate".to_string(), "Rates".to_string(), "$B$2".to_string()),
            ("Data!Local".to_string(), "Data".to_string(), "C3:D4".to_string()),
            ("Column".to_string(), "Rates".to_string(), "$B:$B".to_string()),
        ];
        settings.workbook = crate::Workbook { name: "Rates 1.xlsm".to_string(), caller, sheets: vec![sheet("Rates"), sheet("Data")], names, ..Default::default() };
        settings::enter(&settings, f)
    }

    #[test]
    fn the_calling_cell_and_its_sheet() {
        in_workbook(|| {
            let caller = caller().unwrap_or_default();
            assert_eq!(address(&caller, None, None, None, None, None), Ok("$C$4".into()));
            let left = offset(&caller, None, Some(&Variant::Long(-1))).and_then(|c| value(&c));
            assert_eq!(left, Ok(Variant::Double(402.0)));
            let sheet = active_sheet().unwrap_or_default();
            assert_eq!(name(&sheet), Ok("Calc".into()));
            assert_eq!(parent(&caller).and_then(|s| name(&s)), Ok("Calc".into()));
        });
        assert_eq!(caller(), Ok(Variant::Error(2023)));
        assert_eq!(active_sheet().map(|_| ()).map_err(|e| e.number), Err(1004));
    }

    #[test]
    fn sheets_by_name_and_number() {
        in_workbook(|| {
            let rates = worksheet(&"rates".into()).unwrap_or_default();
            assert_eq!(name(&rates), Ok("Rates".into()));
            assert_eq!(worksheet(&Variant::Long(2)).and_then(|s| name(&s)), Ok("Data".into()));
            assert_eq!(worksheet(&"Calc".into()).and_then(|s| name(&s)), Ok("Calc".into()));
            assert_eq!(worksheet(&"Missing".into()), Err(VbaError::new(crate::error::SUBSCRIPT)));
            assert_eq!(worksheet(&Variant::Long(3)), Err(VbaError::new(crate::error::SUBSCRIPT)));
            let b2 = sheet_range(&rates, &"$B$2".into(), None).and_then(|c| value(&c));
            assert_eq!(b2, Ok(Variant::Double(202.0)));
            let block = sheet_range(&rates, &"b2:c3".into(), None).unwrap_or_default();
            assert_eq!(address(&block, None, None, None, None, None), Ok("$B$2:$C$3".into()));
            let a5 = cells(&rates, &Variant::Long(5), &Variant::Long(1)).and_then(|c| value(&c));
            assert_eq!(a5, Ok(Variant::Double(501.0)));
            // From two cells, and relative to a Range.
            let a = cells(&rates, &1.0.into(), &1.0.into()).unwrap_or_default();
            let b = cells(&rates, &3.0.into(), &2.0.into()).unwrap_or_default();
            let both = sheet_range(&rates, &a, Some(&b)).unwrap_or_default();
            assert_eq!(address(&both, None, None, None, None, None), Ok("$A$1:$B$3".into()));
            let inner = sheet_range(&block, &"B2".into(), None).unwrap_or_default();
            assert_eq!(address(&inner, None, None, None, None, None), Ok("$C$3".into()));
            assert_eq!(sheet_range(&rates, &"Rates".into(), None).map_err(|e| e.number), Err(1004));
            // No name refers to them.
            assert_eq!(name(&block).map_err(|e| e.number), Err(1004));
        });
    }

    /// Values in A1:C5 (row * 10 + column), a formula cell at A7, blank otherwise.
    struct Sparse;

    impl Sheet for Sparse {
        fn cell(&self, row: u32, column: u32) -> VbaResult<Variant> {
            match (row, column) {
                (1..=5, 1..=3) => Ok(Variant::Double(f64::from(row * 10 + column))),
                (7, 1) => Err(VbaError::with_description(1004, "A7 is calculated by a formula")),
                _ => Ok(Variant::Empty),
            }
        }

        fn name(&self) -> &str {
            "Sparse"
        }

        fn extent(&self) -> Option<(u32, u32)> {
            Some((7, 3))
        }

        fn is_blank(&self, row: u32, column: u32) -> bool {
            !matches!((row, column), (1..=5, 1..=3) | (7, 1))
        }
    }

    fn sparse() -> Variant {
        Variant::Object(Object::Worksheet(Worksheet { sheet: Arc::new(Sparse) }))
    }

    #[test]
    fn whole_columns_and_rows_hold_only_the_used_cells() {
        let ws = sparse();
        let b = sheet_range(&ws, &"$B:$B".into(), None).unwrap_or_default();
        assert_eq!(address(&b, None, None, None, None, None), Ok("$B:$B".into()));
        assert_eq!(rows_count(&b), Ok(Variant::Long(1_048_576)));
        assert_eq!(cells(&b, &Variant::Long(3), &Variant::Long(1)).and_then(|c| value(&c)), Ok(Variant::Double(32.0)));
        assert_eq!(cells(&b, &Variant::Long(900_000), &Variant::Long(1)).and_then(|c| value(&c)), Ok(Variant::Empty));
        let held = match &b {
            Variant::Object(Object::Range(held)) => held.values.len(),
            _ => 0,
        };
        assert_eq!(held, 7, "read to the last used row");
        let rows = sheet_range(&ws, &"2:3".into(), None).unwrap_or_default();
        assert_eq!(address(&rows, None, None, None, None, None), Ok("$2:$3".into()));
        assert_eq!(address(&rows, Some(&false.into()), None, None, None, None), Ok("2:3".into()));
        assert_eq!(address(&b, None, None, Some(&Variant::Long(R1C1)), None, None), Ok("C2".into()));
        assert_eq!(columns_count(&rows), Ok(Variant::Long(16_384)));
        // A column with a formula cell: reading it is the formula cell's error.
        assert_eq!(sheet_range(&ws, &"A:A".into(), None).map_err(|e| e.number), Err(1004));
        assert_eq!(rows_count(&ws), Ok(Variant::Long(1_048_576)));
    }

    #[test]
    fn end_finds_the_last_cell_like_ctrl_arrow() {
        let ws = sparse();
        let at = |r: i32, c: &str| cells(&ws, &Variant::Long(r), &c.into()).unwrap_or_default();
        let row_of = |v: VbaResult<Variant>| v.and_then(|c| row(&c));
        let column_of = |v: VbaResult<Variant>| v.and_then(|c| column(&c));
        let up = Variant::Long(XL_UP);
        assert_eq!(row_of(end(&at(1_048_576, "B"), &up)), Ok(Variant::Long(5)));
        // Column A's last cell is a formula: its row is known, its value isn't read.
        let last_a = end(&at(1_048_576, "A"), &up);
        assert_eq!(row_of(last_a.clone()), Ok(Variant::Long(7)));
        assert_eq!(last_a.and_then(|c| value(&c)).map_err(|e| e.number), Err(1004));
        assert_eq!(row_of(end(&at(1, "B"), &Variant::Long(XL_DOWN))), Ok(Variant::Long(5)));
        assert_eq!(row_of(end(&at(6, "B"), &Variant::Long(XL_DOWN))), Ok(Variant::Long(1_048_576)));
        assert_eq!(row_of(end(&at(5, "A"), &Variant::Long(XL_DOWN))), Ok(Variant::Long(7)));
        assert_eq!(column_of(end(&at(2, "A"), &Variant::Long(XL_TO_RIGHT))), Ok(Variant::Long(3)));
        assert_eq!(column_of(end(&at(2, "Z"), &Variant::Long(XL_TO_LEFT))), Ok(Variant::Long(3)));
        assert_eq!(row_of(end(&at(1, "B"), &up)), Ok(Variant::Long(1)));
        // `End(3)` is `End(xlUp)`: 1 to 4 are left, right, up and down.
        let short = |cell: &Variant, way: i16| end(cell, &Variant::Integer(way));
        assert_eq!(column_of(short(&at(2, "Z"), 1)), Ok(Variant::Long(3)));
        assert_eq!(column_of(short(&at(2, "A"), 2)), Ok(Variant::Long(3)));
        assert_eq!(row_of(short(&at(1_048_576, "B"), 3)), Ok(Variant::Long(5)));
        assert_eq!(row_of(short(&at(1, "B"), 4)), Ok(Variant::Long(5)));
        assert_eq!(short(&at(1, "B"), 5).map(|_| ()).map_err(|e| e.number), Err(1004));
        // A column given as text must be letters.
        assert_eq!(cells(&ws, &Variant::Long(1), &"1".into()).map(|_| ()).map_err(|e| e.number), Err(13));
    }

    #[test]
    fn names_refer_to_ranges_of_the_workbook() {
        in_workbook(|| {
            let rates = worksheet(&"Rates".into()).unwrap_or_default();
            let data = worksheet(&"Data".into()).unwrap_or_default();
            let rate = range_between(&data, &"rate".into(), None).and_then(|c| value(&c));
            assert_eq!(rate, Ok(Variant::Double(202.0)), "a workbook name, from any sheet");
            assert_eq!(sheet_range(&data, &"rate".into(), None).map_err(|e| e.number), Err(1004), "of a sheet, only its own");
            let named = |text: &str| range_between(&data, &text.into(), None).and_then(|c| address(&c, None, None, None, None, None));
            assert_eq!(named(" ='Rates'!B2:C3"), Ok("$B$2:$C$3".into()));
            assert_eq!(named("Rates!B2,Rates!C3"), Ok("$B$2,$C$3".into()));
            assert_eq!(named("Rates!B2,Data!C3").map_err(|e| e.description), Err(no_range_of("_Global").description));
            assert!(named("[Other.xlsx]Rates!B2").is_err() && named("Nope!B2").is_err() && named("Rates!").is_err());
            assert_eq!(sheet_range(&data, &"Rates!B2".into(), None).map_err(|e| e.number), Err(1004));
            let local = sheet_range(&data, &"Local".into(), None).unwrap_or_default();
            assert_eq!(address(&local, None, None, None, None, None), Ok("$C$3:$D$4".into()));
            assert_eq!(sheet_range(&rates, &"Local".into(), None).map_err(|e| e.number), Err(1004), "local to Data");
            let column = sheet_range(&rates, &"Column".into(), None).unwrap_or_default();
            assert_eq!(address(&column, None, None, None, None, None), Ok("$B:$B".into()));
            assert_eq!(sheet_range(&rates, &"Nope".into(), None).map_err(|e| e.number), Err(1004));
        });
    }

    fn block() -> Variant {
        let values = (2..=3).map(|r| (20..=22).map(|c| Variant::Double(f64::from(r * 100 + c))).collect()).collect();
        object(Range { values, origin: Some((2, 20)), sheet: Some(Arc::new(Numbers)), ..Range::default() })
    }

    #[test]
    fn cells_and_items_reach_outside_the_range() {
        let r = block();
        let value_of = |v: VbaResult<Variant>| v.and_then(|c| value(&c));
        assert_eq!(value_of(cells(&r, &1.0.into(), &1.0.into())), Ok(Variant::Double(220.0)));
        assert_eq!(value_of(cells(&r, &3.0.into(), &1.0.into())), Ok(Variant::Double(420.0)));
        assert_eq!(value_of(item(&r, &4.0.into(), None)), Ok(Variant::Double(320.0)));
        // As Excel: r(0) is the cell left of the first one.
        assert_eq!(value_of(item(&r, &0.0.into(), None)), Ok(Variant::Double(219.0)));
        assert_eq!(row(&r), Ok(Variant::Long(2)));
        assert_eq!(rows_count(&r), Ok(Variant::Long(2)));
    }

    #[test]
    fn offset_resize_and_address() {
        let r = block();
        let moved = offset(&r, Some(&Variant::Long(-1)), Some(&Variant::Long(1))).unwrap_or_default();
        assert_eq!(address(&moved, None, None, None, None, None), Ok("$U$1:$W$2".into()));
        assert_eq!(value(&moved).map(|v| arrays_first(&v)), Ok(Variant::Double(121.0)));
        let one = resize(&r, Some(&Variant::Long(1)), Some(&Variant::Long(1))).unwrap_or_default();
        assert_eq!(address(&one, Some(&false.into()), Some(&false.into()), None, None, None), Ok("T2".into()));
        assert_eq!(address(&one, None, None, Some(&Variant::Long(R1C1)), None, None), Ok("R2C20".into()));
        assert_eq!(offset(&r, Some(&Variant::Long(-2)), None), Err(application_error()));
        assert_eq!(resize(&r, Some(&Variant::Long(0)), None), Err(application_error()));
        assert_eq!(column_letters(16_384), "XFD");
        let alone = object(Range { values: vec![vec![1.0.into()]], origin: Some((1, 1)), sheet: None, ..Range::default() });
        assert_eq!(offset(&alone, Some(&Variant::Long(1)), None).map(|_| ()).map_err(|e| e.number), Err(1004));
    }

    fn arrays_first(v: &Variant) -> Variant {
        match v {
            Variant::Array(a) => a.items.first().cloned().unwrap_or_default(),
            other => other.clone(),
        }
    }
}
