//! What the workbook's file says of its cells besides their values, for
//! converted code: formulas (`r.Formula`), number formats (`r.Text`), colours
//! and fonts (`r.Interior`, `r.Font`), hidden rows and columns, merged cells,
//! comments and hyperlinks. All as the workbook was saved, except that a
//! constant's `Formula` and every `Text` are of the cell's current value.

use std::borrow::Cow;
use std::collections::HashMap;
use std::sync::Arc;

use crate::boundary::{excel_error, from_value, to_cell_value};
use crate::error::{VbaError, VbaResult};
use crate::objects::{self, NO_SUCH_MEMBER};
use crate::range;
use crate::settings;
use crate::variant::{Array, Object, Range, Sheet, Variant, Worksheet, MAX_COLUMNS, MAX_ROWS};
use codcel_calculation_engine::value::Value;

/// First row and column, last row and column, from 1.
type Area = (u32, u32, u32, u32);

const NONE: i32 = -4142;
const AUTOMATIC: i32 = -4105;

/// A colour as Excel gives it: None when automatic.
#[derive(Debug, Clone, Copy, PartialEq, Default)]
struct Color {
    /// `0xRRGGBB`.
    rgb: Option<u32>,
    theme: Option<i32>,
    tint: f64,
}

#[derive(Debug, Clone, PartialEq)]
struct Style {
    number_format: String,
    fill: Color,
    pattern: i32,
    font: Color,
    bold: bool,
    italic: bool,
    underline: i32,
    strikethrough: bool,
    size: f64,
    name: String,
    horizontal: i32,
    vertical: i32,
    wrap: bool,
    locked: bool,
    /// Typed after a `'`.
    quoted: bool,
}

impl Default for Style {
    fn default() -> Self {
        Style {
            number_format: "General".to_string(),
            fill: Color::default(),
            pattern: NONE,
            font: Color::default(),
            bold: false,
            italic: false,
            underline: NONE,
            strikethrough: false,
            size: 11.0,
            name: String::new(),
            horizontal: 1,
            vertical: -4107,
            wrap: false,
            locked: true,
            quoted: false,
        }
    }
}

#[derive(Debug, Clone, PartialEq, Default)]
struct Note {
    author: String,
    text: String,
}

#[derive(Debug, Clone, PartialEq, Default)]
struct Link {
    area: Area,
    address: String,
    place: String,
    tip: String,
}

#[derive(Debug, Clone, PartialEq, Default)]
struct SheetCells {
    name: String,
    visible: i32,
    formulas: HashMap<(u32, u32), String>,
    /// The areas one formula fills, and whether it spilled into them.
    arrays: Vec<(Area, bool)>,
    palette: Vec<u32>,
    styles: HashMap<u32, Style>,
    looks: Vec<(Area, u32)>,
    rows: Vec<(u32, u32, u32)>,
    columns: Vec<(u32, u32, u32)>,
    /// First and last column and their width; 0 and 0 for the others.
    widths: Vec<(u32, u32, f64)>,
    hidden_rows: Vec<(u32, u32)>,
    hidden_columns: Vec<(u32, u32)>,
    merged: Vec<Area>,
    notes: Vec<((u32, u32), Note)>,
    links: Vec<Link>,
    /// The last row and column anything here is said of.
    last: (u32, u32),
}

/// The cells of the workbook's sheets, besides their values.
#[derive(Debug, Clone, PartialEq, Default)]
pub struct CellFacts {
    sheets: Vec<Arc<SheetCells>>,
}

fn unescape(text: &str) -> String {
    let mut out = String::with_capacity(text.len());
    let mut chars = text.chars();
    while let Some(c) = chars.next() {
        match (c, if c == '\\' { chars.next() } else { None }) {
            ('\\', Some('t')) => out.push('\t'),
            ('\\', Some('n')) => out.push('\n'),
            ('\\', Some('r')) => out.push('\r'),
            ('\\', Some(other)) => out.push(other),
            (c, _) => out.push(c),
        }
    }
    out
}

impl CellFacts {
    /// Reads the lines `calamine::CellFacts::lines` writes, each sheet's after
    /// a line `sheet`, its name and its `Visible`.
    pub fn read(text: &str) -> CellFacts {
        let mut sheets: Vec<SheetCells> = Vec::new();
        for line in text.lines() {
            let fields: Vec<&str> = line.split('\t').collect();
            if fields[0] == "sheet" {
                let visible = fields.get(2).and_then(|v| v.parse().ok()).unwrap_or(-1);
                sheets.push(SheetCells { name: unescape(fields.get(1).unwrap_or(&"")), visible, ..SheetCells::default() });
            } else if let Some(sheet) = sheets.last_mut() {
                sheet.read(&fields);
            }
        }
        CellFacts { sheets: sheets.into_iter().map(Arc::new).collect() }
    }
}

impl CellFacts {
    /// The number format of a cell as saved; None for a sheet nothing is known of.
    pub(crate) fn number_format(&self, sheet: &str, row: u32, column: u32) -> Option<String> {
        let sheet = self.sheets.iter().find(|s| s.name.eq_ignore_ascii_case(sheet))?;
        Some(sheet.style(row, column).number_format)
    }

    /// The formula a cell was saved with, with its `=`; None for the cells one spilled into.
    pub(crate) fn formula_text(&self, sheet: &str, row: u32, column: u32) -> Option<String> {
        self.sheet(sheet)?.formula(row, column).map(|(formula, _)| format!("={formula}"))
    }

    /// Every formula, with its sheet.
    pub(crate) fn formulas(&self) -> impl Iterator<Item = (&str, &str)> {
        self.sheets.iter().flat_map(|s| s.formulas.values().map(|formula| (s.name.as_str(), formula.as_str())))
    }

    /// The text a cell shows with a value and a number format.
    pub(crate) fn text(&self, sheet: &str, at: (u32, u32), value: &Variant, format: &str) -> VbaResult<String> {
        let cells = self.sheet(sheet).ok_or_else(|| unknown(sheet))?;
        Ok(shown(value, format, cells.room(at.1)))
    }

    fn sheet(&self, name: &str) -> Option<&Arc<SheetCells>> {
        self.sheets.iter().find(|s| s.name.eq_ignore_ascii_case(name))
    }

    /// The formula a cell was saved with, in R1C1 form; None for that of an array too.
    pub(crate) fn r1c1(&self, sheet: &str, row: u32, column: u32) -> Option<String> {
        let sheet = self.sheet(sheet)?;
        if sheet.array_at(row, column).is_some() {
            return None;
        }
        sheet.formulas.get(&(row, column)).map(|formula| relative(formula, row, column))
    }

    /// Whether a cell was saved without a formula, its own or an array's.
    pub(crate) fn is_constant(&self, sheet: &str, row: u32, column: u32) -> bool {
        self.sheet(sheet).is_none_or(|s| s.array_at(row, column).is_none() && !s.formulas.contains_key(&(row, column)))
    }

    /// Whether what a cell was saved with was typed after a `'`.
    pub(crate) fn is_quoted(&self, sheet: &str, row: u32, column: u32) -> bool {
        self.sheet(sheet).is_some_and(|s| s.style(row, column).quoted)
    }

    /// Whether a column is hidden.
    pub(crate) fn hides_column(&self, sheet: &str, column: u32) -> bool {
        self.sheet(sheet).is_some_and(|s| s.hidden_columns.iter().any(|(a, b)| (*a..=*b).contains(&column)))
    }

    /// Whether one of the rows is hidden.
    pub(crate) fn hides_rows(&self, sheet: &str, first: u32, last: u32) -> bool {
        self.sheet(sheet).is_some_and(|s| s.hidden_rows.iter().any(|(a, b)| *a <= last && *b >= first))
    }
}

impl SheetCells {
    fn read(&mut self, fields: &[&str]) {
        let text = |i: usize| unescape(fields.get(i).copied().unwrap_or(""));
        let number = |i: usize| fields.get(i).and_then(|f| f.parse::<u32>().ok()).unwrap_or(0);
        let whole = |i: usize| fields.get(i).and_then(|f| f.parse::<i32>().ok()).unwrap_or(0);
        let real = |i: usize| fields.get(i).and_then(|f| f.parse::<f64>().ok()).unwrap_or(0.0);
        let is = |i: usize| fields.get(i) == Some(&"true");
        let rgb = |i: usize| fields.get(i).and_then(|f| u32::from_str_radix(f, 16).ok());
        let color = |i: usize| Color { rgb: rgb(i), theme: fields.get(i + 1).and_then(|f| f.parse().ok()), tint: real(i + 2) };
        let area = (number(1), number(2), number(3), number(4));
        let mut reached = (0, 0);
        match fields[0] {
            "formula" => {
                reached = (area.0, area.1);
                self.formulas.insert(reached, text(3));
            }
            "array" => {
                reached = (area.2, area.3);
                self.arrays.push((area, fields.get(5) == Some(&"dynamic")));
            }
            "palette" => self.palette = (1..fields.len()).filter_map(rgb).collect(),
            "style" => {
                let style = Style {
                    number_format: text(2),
                    fill: color(3),
                    pattern: whole(6),
                    font: color(7),
                    bold: is(10),
                    italic: is(11),
                    underline: whole(12),
                    strikethrough: is(13),
                    size: real(14),
                    name: text(15),
                    horizontal: whole(16),
                    vertical: whole(17),
                    wrap: is(18),
                    locked: is(19),
                    quoted: is(20),
                };
                self.styles.insert(number(1), style);
            }
            "cells" => {
                reached = (area.2, area.3);
                self.looks.push((area, number(5)));
            }
            "rows" => {
                reached = (number(2), 0);
                self.rows.push((number(1), number(2), number(3)));
            }
            "columns" => {
                reached = (0, number(2));
                self.columns.push((number(1), number(2), number(3)));
            }
            "width" => self.widths.push((number(1), number(2), real(3))),
            "hiddenrows" => self.hidden_rows.push((number(1), number(2))),
            "hiddencolumns" => self.hidden_columns.push((number(1), number(2))),
            "merged" => {
                reached = (area.2, area.3);
                self.merged.push(area);
            }
            "note" => self.notes.push(((area.0, area.1), Note { author: text(3), text: text(4) })),
            "link" => self.links.push(Link { area, address: text(5), place: text(6), tip: text(7) }),
            _ => {}
        }
        self.last = (self.last.0.max(reached.0), self.last.1.max(reached.1));
    }

    fn style(&self, row: u32, column: u32) -> Style {
        let holds = |a: &Area| a.0 <= row && row <= a.2 && a.1 <= column && column <= a.3;
        let line = |lines: &[(u32, u32, u32)], at: u32| {
            lines.iter().find(|(first, last, _)| (*first..=*last).contains(&at)).map(|(_, _, style)| *style)
        };
        let of_cell = self.looks.iter().find(|(area, _)| holds(area)).map(|(_, style)| *style);
        let number = of_cell.or_else(|| line(&self.rows, row)).or_else(|| line(&self.columns, column)).unwrap_or(0);
        self.styles.get(&number).cloned().unwrap_or_default()
    }

    /// How many characters a column has room for.
    fn room(&self, column: u32) -> usize {
        let width = |at: u32| self.widths.iter().find(|(first, last, _)| (*first..=*last).contains(&at)).map(|w| w.2);
        // All but the margin.
        (width(column).or_else(|| width(0)).unwrap_or(8.71) - 0.69).max(0.0) as usize
    }

    fn array_at(&self, row: u32, column: u32) -> Option<&(Area, bool)> {
        self.arrays.iter().find(|(a, _)| a.0 <= row && row <= a.2 && a.1 <= column && column <= a.3)
    }

    /// The formula of a cell, and whether it is one entered as an array.
    fn formula(&self, row: u32, column: u32) -> Option<(&str, bool)> {
        if let Some(formula) = self.formulas.get(&(row, column)) {
            let entered = self.array_at(row, column).is_some_and(|(_, dynamic)| !dynamic);
            return Some((formula, entered));
        }
        // The other cells of an array have its formula; those a formula spilled into have none.
        let (area, dynamic) = self.array_at(row, column)?;
        if *dynamic {
            return None;
        }
        self.formulas.get(&(area.0, area.1)).map(|f| (f.as_str(), true))
    }

    /// Excel's palette number (1 to 56) of the colour nearest to `rgb`.
    fn nearest(&self, rgb: u32) -> i32 {
        let palette = if self.palette.len() == 56 { &self.palette } else { &PALETTE.to_vec() };
        let parts = |c: u32| [c >> 16 & 255, c >> 8 & 255, c & 255];
        let far = |c: u32| parts(c).iter().zip(parts(rgb)).map(|(a, b)| a.abs_diff(b)).sum::<u32>();
        let nearest = (0..palette.len()).min_by_key(|i| far(palette[*i]));
        nearest.map_or(NONE, |i| i as i32 + 1)
    }
}

/// The colours of `ColorIndex` 1 to 56, as `0xRRGGBB`.
const PALETTE: [u32; 56] = [
    0x000000, 0xFFFFFF, 0xFF0000, 0x00FF00, 0x0000FF, 0xFFFF00, 0xFF00FF, 0x00FFFF, 0x800000, 0x008000, 0x000080,
    0x808000, 0x800080, 0x008080, 0xC0C0C0, 0x808080, 0x9999FF, 0x993366, 0xFFFFCC, 0xCCFFFF, 0x660066, 0xFF8080,
    0x0066CC, 0xCCCCFF, 0x000080, 0xFF00FF, 0xFFFF00, 0x00FFFF, 0x800080, 0x800000, 0x008080, 0x0000FF, 0x00CCFF,
    0xCCFFFF, 0xCCFFCC, 0xFFFF99, 0x99CCFF, 0xFF99CC, 0xCC99FF, 0xFFCC99, 0x3366FF, 0x33CCCC, 0x99CC00, 0xFFCC00,
    0xFF9900, 0xFF6600, 0x666699, 0x969696, 0x003366, 0x339966, 0x003300, 0x333300, 0x993300, 0x993366, 0x333399,
    0x333333,
];

/// A Range's first area, where it is, and what is known of its sheet.
struct Place<'a> {
    range: &'a Range,
    area: Area,
    sheet: Arc<dyn Sheet>,
    cells: Arc<SheetCells>,
}

fn known(sheet: &Arc<dyn Sheet>) -> VbaResult<Arc<SheetCells>> {
    let facts = settings::current(|s| s.workbook.facts.clone());
    let found = facts.cells.sheets.iter().find(|s| s.name.eq_ignore_ascii_case(sheet.name()));
    found.cloned().ok_or_else(|| unknown(sheet.name()))
}

fn unknown(sheet: &str) -> VbaError {
    VbaError::with_description(1004, format!("What the workbook says of the cells of {sheet} is not known"))
}

fn place(target: &Variant) -> VbaResult<Place<'_>> {
    let range = match target {
        Variant::Object(Object::Range(range)) => range,
        Variant::Object(object) if *object != Object::Nothing => return Err(VbaError::new(NO_SUCH_MEMBER)),
        other => return Err(range::not_a_range(other)),
    };
    range::check_moved(range)?;
    let (Some((top, left)), Some(sheet)) = (range.origin, range.sheet.clone()) else {
        return Err(VbaError::with_description(1004, "Where the Range's cells are is not known"));
    };
    let area = (top, left, top + range.rows().max(1) as u32 - 1, left + range.columns().max(1) as u32 - 1);
    Ok(Place { range, area, cells: known(&sheet)?, sheet })
}

/// [`place`], to read how its cells look, which a macro may have changed.
fn styled(target: &Variant) -> VbaResult<Place<'_>> {
    let place = place(target)?;
    if place.sheet.live().is_some_and(|live| live.is_restyled()) {
        return Err(VbaError::with_description(1004, "Codcel doesn't keep how cells look after a macro changes it"));
    }
    Ok(place)
}

impl Place<'_> {
    /// Whether a macro has changed the number format of one of the cells.
    fn is_reformatted(&self) -> bool {
        self.sheet.live().is_some_and(|live| self.each().iter().any(|(row, column)| live.is_reformatted(*row, *column)))
    }

    /// The formula of a cell, or the one a macro has written over it.
    fn formula(&self, row: u32, column: u32) -> Option<(Cow<'_, str>, bool)> {
        if let Some(new) = self.sheet.live().and_then(|live| live.new_formula(row, column, false)) {
            return Some((new.into(), false));
        }
        let gone = self.sheet.live().is_some_and(|live| live.is_overwritten(row, column));
        if gone { None } else { self.cells.formula(row, column).map(|(formula, entered)| (formula.into(), entered)) }
    }

    fn is_one(&self) -> bool {
        (self.area.0, self.area.1) == (self.area.2, self.area.3) && self.range.more.is_empty()
    }

    /// The Range's cells, all those past the last one with a fact standing as one.
    fn each(&self) -> Vec<(u32, u32)> {
        let areas = std::iter::once(self.area).chain(self.range.more.iter().filter_map(|r| {
            let (top, left) = r.origin?;
            Some((top, left, top + r.rows().max(1) as u32 - 1, left + r.columns().max(1) as u32 - 1))
        }));
        let mut cells = Vec::new();
        for (top, left, bottom, right) in areas {
            let bottom = bottom.min(top.max(self.cells.last.0 + 1));
            let right = right.min(left.max(self.cells.last.1 + 1));
            cells.extend((top..=bottom).flat_map(|row| (left..=right).map(move |column| (row, column))));
        }
        cells
    }

    /// What every cell gives; None when they differ.
    fn same<T: PartialEq>(&self, of: impl Fn(u32, u32) -> T) -> Option<T> {
        let mut cells = self.each().into_iter();
        let (row, column) = cells.next()?;
        let first = of(row, column);
        cells.all(|(row, column)| of(row, column) == first).then_some(first)
    }

    fn style<T: PartialEq + Into<Variant>>(&self, of: impl Fn(&Style) -> T) -> Variant {
        self.same(|row, column| of(&self.cells.style(row, column))).map_or(Variant::Null, Into::into)
    }

    /// A value for each cell, as `Value` gives them: one, or rows and columns.
    fn values(&self, of: impl Fn(u32, u32, &Variant) -> Variant) -> VbaResult<Variant> {
        let held = self.range.loaded()?;
        let blank = Variant::Empty;
        let (rows, columns) = (held.rows().max(1), held.columns().max(1));
        let value = |row: usize, column: usize| held.values.get(row).and_then(|r| r.get(column)).unwrap_or(&blank);
        let at = |row: usize, column: usize| of(self.area.0 + row as u32, self.area.1 + column as u32, value(row, column));
        if rows * columns == 1 {
            return Ok(at(0, 0));
        }
        let items = (0..columns).flat_map(|column| (0..rows).map(move |row| (row, column))).map(|(r, c)| at(r, c)).collect();
        let bounds = vec![(1, rows as i32), (1, columns as i32)];
        Ok(Variant::Array(Box::new(Array { bounds, items, element: crate::convert::VbaType::Variant, fixed: false })))
    }
}

/// A constant as `Formula` gives it, in the same way everywhere.
pub(crate) fn constant(value: &Variant) -> String {
    match value {
        Variant::Empty | Variant::Null | Variant::Missing => String::new(),
        Variant::Boolean(b) => if *b { "TRUE" } else { "FALSE" }.to_string(),
        Variant::Error(n) => excel_error(*n).display().to_string(),
        Variant::String(s) => s.to_string(),
        value => match crate::convert::c_dbl(value) {
            Ok(n) => number(n),
            Err(_) => String::new(),
        },
    }
}

/// A number with at most 15 digits, written out in full up to 21 characters.
fn number(n: f64) -> String {
    if n == 0.0 {
        return "0".to_string();
    }
    let short = format!("{:.14e}", n.abs());
    let (digits, exponent) = short.split_once('e').unwrap_or((&short, "0"));
    let exponent: i32 = exponent.parse().unwrap_or(0);
    let digits = digits.replace('.', "");
    let digits = digits.trim_end_matches('0');
    let sign = if n < 0.0 { "-" } else { "" };
    let full = if exponent < 0 {
        format!("0.{}{digits}", "0".repeat((-exponent - 1) as usize))
    } else if digits.len() as i32 <= exponent + 1 {
        format!("{digits}{}", "0".repeat((exponent + 1) as usize - digits.len()))
    } else {
        format!("{}.{}", &digits[..(exponent + 1) as usize], &digits[(exponent + 1) as usize..])
    };
    if full.len() <= 21 {
        return format!("{sign}{full}");
    }
    let (first, rest) = digits.split_at(1);
    let point = if rest.is_empty() { "" } else { "." };
    format!("{sign}{first}{point}{rest}E{}{:02}", if exponent < 0 { '-' } else { '+' }, exponent.abs())
}

/// `r.Formula`, `r.FormulaR1C1` (`r1c1`): a formula with its `=`, or the
/// constant as it would be typed.
pub fn formula(target: &Variant, r1c1: bool) -> VbaResult<Variant> {
    let place = place(target)?;
    place.values(|row, column, value| {
        Variant::from(match place.formula(row, column) {
            Some((formula, _)) if r1c1 => format!("={}", relative(&formula, row, column)),
            Some((formula, _)) => format!("={formula}"),
            None if place.cells.array_at(row, column).is_some() => String::new(),
            None => constant(value),
        })
    })
}

/// `r.HasFormula`; `r.HasArray` (`array`). Null when some cells do and some don't.
pub fn has_formula(target: &Variant, array: bool) -> VbaResult<Variant> {
    let place = place(target)?;
    let has = |row, column| place.formula(row, column).is_some_and(|(_, entered)| entered || !array);
    Ok(place.same(has).map_or(Variant::Null, Variant::Boolean))
}

/// `WorksheetFunction.IsFormula(r)`: of the first cell.
pub fn is_formula(target: &Variant) -> VbaResult<Variant> {
    let place = place(target)?;
    Ok(Variant::Boolean(place.formula(place.area.0, place.area.1).is_some()))
}

/// A formula's references written from the cell it is in: `A1` in B2 is `R[-1]C[-1]`.
pub(crate) fn relative(formula: &str, row: u32, column: u32) -> String {
    let chars: Vec<char> = formula.chars().collect();
    let mut out = String::with_capacity(formula.len() + 16);
    let mut at = 0;
    let part_of_name = |c: char| c.is_alphanumeric() || matches!(c, '_' | '.' | '\\' | '?');
    while at < chars.len() {
        let c = chars[at];
        if matches!(c, '"' | '\'') {
            let end = chars[at + 1..].iter().position(|d| *d == c).map_or(chars.len(), |n| at + 2 + n);
            out.extend(&chars[at..end]);
            at = end;
        } else if c == '[' {
            // A table's columns, or another workbook.
            let mut depth = 0;
            while at < chars.len() {
                depth += i32::from(chars[at] == '[') - i32::from(chars[at] == ']');
                out.push(chars[at]);
                at += 1;
                if depth == 0 {
                    break;
                }
            }
        } else if part_of_name(c) || c == '$' {
            let word_end = |from: usize| from + chars[from..].iter().take_while(|c| part_of_name(**c) || **c == '$').count();
            let end = word_end(at);
            let word: String = chars[at..end].iter().collect();
            let next = chars.get(end).copied();
            let after = if next == Some(':') { word_end(end + 1) } else { end };
            let second: String = chars.get(end + 1..after).unwrap_or_default().iter().collect();
            let called = |at: usize| matches!(chars.get(at), Some('(' | '!'));
            let (r, c) = (i64::from(row), i64::from(column));
            match (cell(&word), lines(&word, &second)) {
                (_, Some(whole)) if !called(after) => {
                    out.push_str(&whole.shown(r, c));
                    at = after;
                    continue;
                }
                (Some(cell), _) if !called(end) => out.push_str(&cell.shown(r, c)),
                _ => out.push_str(&word),
            }
            at = end;
        } else {
            out.push(c);
            at += 1;
        }
    }
    out
}

/// A row or column of a reference, and whether it has a `$`.
#[derive(Clone, Copy, PartialEq)]
struct Line(i64, bool);

impl Line {
    fn shown(self, letter: char, from: i64) -> String {
        match (self.1, self.0 - from) {
            (true, _) => format!("{letter}{}", self.0),
            (false, 0) => letter.to_string(),
            (false, by) => format!("{letter}[{by}]"),
        }
    }
}

struct CellPlace(Line, Line);

impl CellPlace {
    fn shown(&self, row: i64, column: i64) -> String {
        format!("{}{}", self.0.shown('R', row), self.1.shown('C', column))
    }
}

/// `$A` or `12`: a column or a row.
fn line(word: &str, column: bool) -> Option<Line> {
    let name = word.strip_prefix('$').unwrap_or(word);
    let number = if column {
        if name.is_empty() || name.len() > 3 || !name.bytes().all(|b| b.is_ascii_alphabetic()) {
            return None;
        }
        name.bytes().fold(0, |n, b| n * 26 + i64::from(b.to_ascii_uppercase() - b'A') + 1)
    } else {
        name.bytes().all(|b| b.is_ascii_digit()).then(|| name.parse().ok()).flatten()?
    };
    let most = if column { MAX_COLUMNS } else { MAX_ROWS };
    (1..=most).contains(&number).then_some(Line(number, word.starts_with('$')))
}

fn cell(word: &str) -> Option<CellPlace> {
    let digits = word.char_indices().skip(1).find(|(i, c)| c.is_ascii_digit() || (*c == '$' && *i > 0))?.0;
    let (column, row) = word.split_at(digits);
    Some(CellPlace(line(row, false)?, line(column, true)?))
}

/// `A:C` or `$2:$2`: whole columns or rows.
struct Lines(char, Line, Line);

impl Lines {
    fn shown(&self, row: i64, column: i64) -> String {
        let from = if self.0 == 'R' { row } else { column };
        let (first, last) = (self.1.shown(self.0, from), self.2.shown(self.0, from));
        if first == last { first } else { format!("{first}:{last}") }
    }
}

fn lines(first: &str, last: &str) -> Option<Lines> {
    if last.is_empty() {
        return None;
    }
    let of = |column: bool| Some((line(first, column)?, line(last, column)?));
    of(true).map(|(a, b)| Lines('C', a, b)).or_else(|| of(false).map(|(a, b)| Lines('R', a, b)))
}

/// `r.NumberFormat`: Null when the cells' differ.
pub fn number_format(target: &Variant) -> VbaResult<Variant> {
    let place = place(target)?;
    if place.is_reformatted() {
        let formats: Option<Vec<String>> = place.each().iter().map(|at| place.sheet.live().and_then(|live| live.format_of(*at))).collect();
        let formats = formats.ok_or_else(|| VbaError::with_description(1004, "Codcel doesn't know the number format a macro gave a cell"))?;
        let same = formats.windows(2).all(|pair| pair[0] == pair[1]);
        return Ok(formats.first().filter(|_| same).map_or(Variant::Null, |format| Variant::from(format.as_str())));
    }
    Ok(place.style(|s| s.number_format.clone()))
}

/// `r.HorizontalAlignment` and the like.
pub fn look(target: &Variant, member: &str) -> VbaResult<Variant> {
    let place = styled(target)?;
    Ok(match member {
        "horizontalalignment" => place.style(|s| s.horizontal),
        "verticalalignment" => place.style(|s| s.vertical),
        "wraptext" => place.style(|s| s.wrap),
        "locked" => place.style(|s| s.locked),
        _ => return Err(VbaError::new(NO_SUCH_MEMBER)),
    })
}

/// A value as its cell shows it. General rounds to the column's width; a value
/// too wide for it in another format is given whole, where Excel gives `####`.
fn shown(value: &Variant, format: &str, room: usize) -> String {
    let general = format.eq_ignore_ascii_case("general");
    match value {
        Variant::Empty | Variant::Null | Variant::Missing => return String::new(),
        Variant::Error(n) => return excel_error(*n).display().to_string(),
        Variant::Boolean(b) => return if *b { "TRUE" } else { "FALSE" }.to_string(),
        Variant::String(s) if general || !format.contains('@') || format == "@" => return s.to_string(),
        // Numbers and dates of a hidden column.
        value if room == 0 && !matches!(value, Variant::String(_)) => return String::new(),
        _ => {}
    }
    let value = match to_cell_value(value) {
        Value::String(s) => Value::String(s),
        other => match crate::convert::c_dbl(&from_value(&other)) {
            Ok(n) if general || format == "@" => return in_general(n, room),
            Ok(n) => Value::F64(n),
            Err(_) => return String::new(),
        },
    };
    let made = settings::current_vba_format(|vf, _| {
        codcel_calculation_engine::text_base::text(value, Value::String(format.to_string()), vf)
    });
    let one = |value: Value| match value {
        Value::AreaValue(mut rows) if rows.len() == 1 && rows[0].len() == 1 => rows.remove(0).remove(0),
        value => value,
    };
    match made.map(|v| from_value(&one(v))) {
        Ok(Variant::String(s)) => s.to_string(),
        Ok(Variant::Error(n)) => excel_error(n).display().to_string(),
        _ => String::new(),
    }
}

/// A number in the format General, in a cell with room for `room` characters.
fn in_general(n: f64, room: usize) -> String {
    let size = n.abs();
    let sign = if n < 0.0 { "-" } else { "" };
    // General never takes more than 11, the sign aside.
    let room = room.saturating_sub(sign.len()).min(11);
    let point = settings::locales().vba.decimal.clone();
    let trimmed = |text: String| {
        if text.contains('.') { text.trim_end_matches('0').trim_end_matches('.').to_string() } else { text }
    };
    let plain = number(size);
    let text = if plain.len() <= room && !plain.contains('E') {
        plain
    } else if size >= 1e-4 && format!("{size:.0}").len() <= room {
        let before = format!("{:.0}", size.trunc()).len();
        trimmed(format!("{size:.*}", room.saturating_sub(before + 1)))
    } else {
        let exponent = |text: &str| text.split_once('e').and_then(|(_, e)| e.parse::<i32>().ok()).unwrap_or(0);
        let digits = room.saturating_sub(if exponent(&format!("{size:e}")).abs() > 99 { 5 } else { 4 });
        let text = format!("{size:.*e}", digits.saturating_sub(2));
        let by = exponent(&text);
        let digits = trimmed(text.split('e').next().unwrap_or_default().to_string());
        format!("{digits}E{}{:02}", if by < 0 { '-' } else { '+' }, by.abs())
    };
    format!("{sign}{}", text.replace('.', &point))
}

/// `r.Text`: Null when the cells show different texts. A comment's text too.
pub fn text(target: &Variant) -> VbaResult<Variant> {
    if let Variant::Object(Object::Attached(attached)) = target {
        return attached.call("text");
    }
    let place = place(target)?;
    if place.is_reformatted() {
        return Err(VbaError::with_description(1004, "Codcel doesn't know the text of a cell whose number format a macro changed"));
    }
    let held = place.range.loaded()?;
    let mut texts = (0..held.rows().max(1).min(held.values.len() + 1)).flat_map(|row| {
        let (held, place) = (&held, &place);
        (0..held.columns().max(1)).map(move |column| {
            let value = held.values.get(row).and_then(|r| r.get(column)).unwrap_or(&Variant::Empty);
            let style = place.cells.style(place.area.0 + row as u32, place.area.1 + column as u32);
            shown(value, &style.number_format, place.cells.room(place.area.1 + column as u32))
        })
    });
    let first = texts.next().unwrap_or_default();
    Ok(if texts.all(|text| text == first) { Variant::from(first) } else { Variant::Null })
}

/// `r.EntireRow.Hidden`, `r.EntireColumn.Hidden`: of the first row or column.
/// Error 1004 for cells that aren't whole rows or columns.
pub fn hidden(target: &Variant) -> VbaResult<Variant> {
    let place = styled(target)?;
    let (rows, columns) = (place.range.rows() as i64, place.range.columns() as i64);
    let is = |lines: &[(u32, u32)], at: u32| lines.iter().any(|(first, last)| (*first..=*last).contains(&at));
    if columns == MAX_COLUMNS {
        Ok(Variant::Boolean(is(&place.cells.hidden_rows, place.area.0)))
    } else if rows == MAX_ROWS {
        Ok(Variant::Boolean(is(&place.cells.hidden_columns, place.area.1)))
    } else {
        Err(range::application_error())
    }
}

fn merged_at(cells: &SheetCells, row: u32, column: u32) -> Option<Area> {
    cells.merged.iter().find(|a| a.0 <= row && row <= a.2 && a.1 <= column && column <= a.3).copied()
}

/// [`place`], to read which cells are merged, which a macro may have changed.
fn merged(target: &Variant) -> VbaResult<Place<'_>> {
    let place = place(target)?;
    if place.sheet.live().is_some_and(|live| live.is_merged_since()) {
        return Err(VbaError::with_description(1004, "Codcel doesn't keep which cells are merged after a macro changes it"));
    }
    Ok(place)
}

/// `r.MergeCells`: Null when some cells are merged and some aren't.
pub fn merge_cells(target: &Variant) -> VbaResult<Variant> {
    let place = merged(target)?;
    let merged = place.same(|row, column| merged_at(&place.cells, row, column).is_some());
    Ok(merged.map_or(Variant::Null, Variant::Boolean))
}

/// `r.MergeArea`: the merged cells a cell is one of, or the cell.
pub fn merge_area(target: &Variant) -> VbaResult<Variant> {
    let place = merged(target)?;
    if !place.is_one() {
        return Err(range::application_error());
    }
    let area = merged_at(&place.cells, place.area.0, place.area.1).unwrap_or(place.area);
    range::area_of(&place.sheet, area)
}

/// `r.SpecialCells(…)`, `r.CurrentArray`, `r.Precedents`: in a function called
/// from a cell, Excel gives the Range itself.
pub fn itself(target: &Variant) -> VbaResult<Variant> {
    place(target).map(|_| target.clone())
}

/// `r.SpecialCells(kind, value)` in a macro, and as [`itself`] in a function called from a cell.
pub fn special(target: &Variant, kind: &Variant, value: Option<&Variant>) -> VbaResult<Variant> {
    let Variant::Object(Object::Range(range)) = target else { return itself(target) };
    range::check_moved(range)?;
    let Some(sheet) = range.sheet.as_ref().filter(|s| s.live().is_some_and(|live| !live.is_calculating())) else { return itself(target) };
    if crate::convert::c_lng(&kind.default_value())? == LAST_CELL {
        return last_cell(target);
    }
    let areas = sheet.live().map_or(Ok(Vec::new()), |live| live.special_cells(range, kind, value))?;
    crate::live::range_of(sheet, &areas)
}

/// `xlCellTypeLastCell`.
const LAST_CELL: i32 = 11;

/// `r.SpecialCells(xlLastCell)`: in a macro the last cell of the sheet's used
/// range, and as [`itself`] in a function called from a cell.
pub fn last_cell(target: &Variant) -> VbaResult<Variant> {
    if !place(target)?.sheet.live().is_some_and(|live| !live.is_calculating()) {
        return itself(target);
    }
    let Variant::Object(Object::Worksheet(on)) = range::parent(target)? else { return Err(range::application_error()) };
    let (_, _, row, column) = on.sheet.used_range().unwrap_or((1, 1, 1, 1));
    range::area_of(&on.sheet, (row, column, row, column))
}

/// `ws.Visible`.
pub fn visible(target: &Variant) -> VbaResult<Variant> {
    match target {
        Variant::Object(Object::Worksheet(sheet)) => Ok(Variant::Long(known(&sheet.sheet)?.visible)),
        Variant::Object(object) if *object != Object::Nothing => Err(VbaError::new(NO_SUCH_MEMBER)),
        other => Err(range::not_a_range(other)),
    }
}

/// An object that belongs to cells.
#[derive(Debug, Clone, PartialEq)]
pub enum Attached {
    /// `r.Interior`.
    Interior(Range),
    /// `r.Font`.
    Font(Range),
    /// A comment, and its cell.
    Comment(CommentAt),
    Hyperlink(LinkAt),
}

/// A comment, and the sheet it is on.
#[derive(Debug, Clone, PartialEq)]
pub struct CommentAt {
    sheet: Worksheet,
    cell: (u32, u32),
    note: Note,
}

/// A hyperlink, and the sheet it is on.
#[derive(Debug, Clone, PartialEq)]
pub struct LinkAt {
    sheet: Worksheet,
    link: Link,
}

fn attached(attached: Attached) -> Variant {
    Variant::Object(Object::Attached(Box::new(attached)))
}

/// `r.Interior`, `r.Font`.
pub fn part(target: &Variant, font: bool) -> VbaResult<Variant> {
    let range = place(target)?.range.clone();
    Ok(attached(if font { Attached::Font(range) } else { Attached::Interior(range) }))
}

fn listed(items: impl IntoIterator<Item = Attached>) -> VbaResult<Variant> {
    let list = objects::new_collection();
    for item in items {
        objects::call(&list, "Add", vec![attached(item)], Vec::new())?;
    }
    Ok(list)
}

/// `r.Comment`: Nothing for a cell without one, and for several cells.
pub fn comment(target: &Variant) -> VbaResult<Variant> {
    let place = styled(target)?;
    let cell = (place.area.0, place.area.1);
    let found = place.cells.notes.iter().find(|(at, _)| *at == cell && place.is_one());
    Ok(match found {
        Some((_, note)) => {
            attached(Attached::Comment(CommentAt { sheet: Worksheet { sheet: place.sheet.clone() }, cell, note: note.clone() }))
        }
        None => Variant::Object(Object::Nothing),
    })
}

/// `r.NoteText`: empty for a cell without a comment.
pub fn note_text(target: &Variant) -> VbaResult<Variant> {
    let place = styled(target)?;
    let note = place.cells.notes.iter().find(|(at, _)| *at == (place.area.0, place.area.1));
    Ok(Variant::from(note.map_or("", |(_, note)| note.text.as_str())))
}

/// `ws.Comments`: in the order of their cells.
pub fn comments(target: &Variant) -> VbaResult<Variant> {
    let Variant::Object(Object::Worksheet(sheet)) = target else {
        return Err(if matches!(target, Variant::Object(o) if *o != Object::Nothing) { VbaError::new(NO_SUCH_MEMBER) } else { range::not_a_range(target) });
    };
    let mut notes = known(&sheet.sheet)?.notes.clone();
    notes.sort_by_key(|(cell, _)| *cell);
    listed(notes.into_iter().map(|(cell, note)| Attached::Comment(CommentAt { sheet: sheet.clone(), cell, note })))
}

/// `ws.Comments(i)`, `r.Hyperlinks(i)`. Excel's errors for one that isn't
/// there: 1004 for a comment, 9 for a hyperlink.
pub fn nth(list: &Variant, index: &Variant, comment: bool) -> VbaResult<Variant> {
    let count = crate::convert::c_lng(&objects::call(list, "count", Vec::new(), Vec::new())?)?;
    if !(1..=count).contains(&crate::convert::c_lng(index)?) {
        return Err(if comment { range::application_error() } else { VbaError::new(9) });
    }
    crate::control::index(list, std::slice::from_ref(index))
}

/// `r.Hyperlinks`, `ws.Hyperlinks`.
pub fn hyperlinks(target: &Variant) -> VbaResult<Variant> {
    let on = |sheet: Worksheet, links: Vec<Link>| {
        listed(links.into_iter().map(|link| Attached::Hyperlink(LinkAt { sheet: sheet.clone(), link })))
    };
    if let Variant::Object(Object::Worksheet(sheet)) = target {
        return on(sheet.clone(), known(&sheet.sheet)?.links.clone());
    }
    let place = place(target)?;
    let (top, left, bottom, right) = place.area;
    let meets = |a: &Area| a.0 <= bottom && top <= a.2 && a.1 <= right && left <= a.3;
    let links = place.cells.links.iter().filter(|link| meets(&link.area)).cloned().collect();
    on(Worksheet { sheet: place.sheet.clone() }, links)
}

impl Attached {
    pub(crate) fn type_name(&self) -> &'static str {
        match self {
            Attached::Interior(_) => "Interior",
            Attached::Font(_) => "Font",
            Attached::Comment(_) => "Comment",
            Attached::Hyperlink(_) => "Hyperlink",
        }
    }

    /// Reads the property `member`, in lower case.
    pub(crate) fn call(&self, member: &str) -> VbaResult<Variant> {
        let no_such = || Err(VbaError::new(NO_SUCH_MEMBER));
        match self {
            Attached::Interior(range) | Attached::Font(range) => {
                let target = Variant::Object(Object::Range(range.clone()));
                let place = styled(&target)?;
                let font = matches!(self, Attached::Font(_));
                let of = |s: &Style| if font { s.font } else { s.fill };
                Ok(match member {
                    "parent" => target.clone(),
                    "color" => {
                        let blank = if font { 0 } else { 0xFFFFFF };
                        match place.same(|row, column| of(&place.cells.style(row, column)).rgb.unwrap_or(blank)) {
                            // VBA has red in the lowest byte.
                            Some(rgb) => Variant::Double(f64::from((rgb & 255) << 16 | rgb & 0xFF00 | rgb >> 16)),
                            None if font => Variant::Null,
                            None => Variant::Double(0.0),
                        }
                    }
                    "colorindex" => place.style(|s| match of(s).rgb {
                        Some(rgb) => place.cells.nearest(rgb),
                        None if font || s.pattern != NONE => AUTOMATIC,
                        None => NONE,
                    }),
                    "themecolor" if font && place.same(|row, column| place.cells.style(row, column).font.theme.is_some()) == Some(false) => {
                        return Err(VbaError::invalid_call());
                    }
                    "themecolor" => place.style(|s| match of(s) {
                        Color { theme: Some(theme), .. } => theme + 1,
                        Color { rgb: None, .. } if !font && s.pattern == NONE => NONE,
                        _ => 0,
                    }),
                    "tintandshade" => place.style(|s| of(s).tint),
                    "pattern" if !font => place.style(|s| s.pattern),
                    "bold" if font => place.style(|s| s.bold),
                    "italic" if font => place.style(|s| s.italic),
                    "underline" if font => place.style(|s| s.underline),
                    "strikethrough" if font => place.style(|s| s.strikethrough),
                    "size" if font => place.style(|s| s.size),
                    "name" if font => place.style(|s| s.name.clone()),
                    _ => return no_such(),
                })
            }
            Attached::Comment(CommentAt { sheet, cell: (row, column), note }) => match member {
                "text" => Ok(Variant::from(note.text.as_str())),
                "author" => Ok(Variant::from(note.author.as_str())),
                "parent" => range::area_of(&sheet.sheet, (*row, *column, *row, *column)),
                _ => no_such(),
            },
            Attached::Hyperlink(LinkAt { sheet, link }) => match member {
                "address" => Ok(Variant::from(link.address.as_str())),
                "subaddress" => Ok(Variant::from(link.place.as_str())),
                "name" => Ok(Variant::from(if link.address.is_empty() { link.place.as_str() } else { link.address.as_str() })),
                "screentip" => Ok(Variant::from(link.tip.as_str())),
                "range" | "parent" => range::area_of(&sheet.sheet, link.area),
                "texttodisplay" => {
                    let (row, column, ..) = link.area;
                    text(&range::area_of(&sheet.sheet, (row, column, row, column))?)
                }
                _ => no_such(),
            },
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_number_is_written_as_excel_types_it() {
        // Read from `Range.Formula` in Excel 16.
        for (n, expected) in [
            (1e14, "100000000000000"), (1e20, "100000000000000000000"), (1e21, "1E+21"), (1.5e21, "1.5E+21"),
            (123456789012345678.0, "123456789012346000"), (0.1, "0.1"), (0.0000123, "0.0000123"),
            (1.5e-15, "0.0000000000000015"), (1e-19, "0.0000000000000000001"), (1e-20, "1E-20"),
            (1.23456789012345e-7, "1.23456789012345E-07"), (1.0 / 3.0, "0.333333333333333"), (-1e20, "-100000000000000000000"),
            (12345.678901234567, "12345.6789012346"), (2.5e-300, "2.5E-300"), (0.0, "0"),
        ] {
            assert_eq!(number(n), expected);
        }
    }

    #[test]
    fn references_are_written_from_the_formulas_cell() {
        // Read from `Range.FormulaR1C1` in Excel 16, for A10.
        let formula = "$A$1+B10+A11+SUM(C:C,$2:$2,11:12)+Sheet1!$A9";
        assert_eq!(relative(formula, 10, 1), "R1C1+RC[1]+R[1]C+SUM(C[2],R2,R[1]:R[2])+Sheet1!R[-1]C1");
        assert_eq!(relative("LOG10(A1)&\"A1\"&Rates[A1]&'A1'!B2&RATE2024&x.A1", 1, 1), "LOG10(RC)&\"A1\"&Rates[A1]&'A1'!R[1]C[1]&RATE2024&x.A1");
        assert_eq!(relative("SUM(B2#)", 1, 4), "SUM(R[1]C[-2]#)");
    }
}
