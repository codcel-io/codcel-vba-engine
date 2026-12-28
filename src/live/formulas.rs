//! Formulas the workbook wasn't saved with, written by a macro whose code has their text.
//!
//! Codcel makes one calculation for each such text. In it a reference to cells is a reference to
//! `Formula: 3.2`, a sheet no workbook has, which stands for the second reference of the third
//! formula: [`Reader`] gives it the cells it means in the cell being calculated. So one
//! calculation serves every cell the macro fills, wherever they are, and copies of them.
//!
//! A formula written is recognised by its text without its references ([`Parsed::pattern`]).

use super::calculation::{Calculation, Key};
use super::moves::{failed, LAST_COLUMN, LAST_ROW};
use super::{AnyError, Area, LiveWorkbook, Look, Place};
use crate::error::{VbaError, VbaResult, ENDED};
use crate::range::column_letters;
use codcel_calculation_engine::excel_error::ExcelError;
use codcel_calculation_engine::input::{Input, LiveCells};
use codcel_calculation_engine::value::Value;
use std::any::Any;
use std::sync::{Arc, Mutex, PoisonError};

/// The sheet with the calculations of the formulas: the first is in row 1, column 1.
pub const WRITTEN: &str = "Evaluate: :written";
/// The start of the name of a sheet that stands for a reference.
const REFERENCE: &str = "Formula: ";

/// A formula in a macro's code.
#[derive(Debug, Clone, Copy)]
pub struct WrittenFormula {
    /// Its text without its references, as [`Parsed::pattern`]. What the macro puts in: `«n»` is a range of any
    /// size, whose first or last row it works out, `«number»` a number and `«text»` a text with its quotes.
    pub pattern: &'static str,
    /// Why Codcel can't calculate it; empty when it can.
    pub refused: &'static str,
    /// Its names and references to tables, in order, spelt as the workbook has them.
    pub words: &'static [&'static str],
    /// The cells its calculation leaves out of whole columns and rows: the number of the reference
    /// and the area in it.
    pub missed: &'static [(usize, Area)],
    /// The references whose cells must be as many rows and columns, by their numbers.
    pub paired: &'static [(usize, usize)],
    /// It counts cells of whole columns or rows, which can be the blank ones after those in use.
    pub counts: bool,
    pub format: Format,
}

/// The number format Excel gives a cell for its formula.
#[derive(Debug, Clone, Copy, PartialEq)]
pub enum Format {
    /// None of its own.
    Any,
    /// None, whatever it is added to: a product, or a date less a date.
    General,
    /// That of the first cell of a reference.
    Of(usize),
    Date,
    DateAndTime,
    Time,
    Money,
    Percent,
    /// Of a sum or a difference: the first one's that has any.
    First(&'static Format, &'static Format),
}

/// A row or a column of a reference: a number, or how far it is from the cell with the formula.
#[derive(Debug, Clone, Copy, PartialEq)]
struct Line {
    fixed: bool,
    at: i64,
}

impl Line {
    const HERE: Line = Line { fixed: false, at: 0 };

    fn of(self, own: u32, most: u32) -> Option<u32> {
        let at = if self.fixed { self.at } else { i64::from(own) + self.at };
        u32::try_from(at).ok().filter(|at| (1..=most).contains(at))
    }

    fn r1c1(self, letter: char) -> String {
        match self {
            Line { fixed: true, at } => format!("{letter}{at}"),
            Line { at: 0, .. } => letter.to_string(),
            Line { at, .. } => format!("{letter}[{at}]"),
        }
    }
}

type Lines = (Line, Line);

/// What a formula takes of a reference: its cells, or a number.
#[derive(Debug, Clone, Copy, PartialEq)]
enum Takes {
    Cells,
    Row,
    Column,
    Rows,
    Columns,
}

#[derive(Debug, Clone, PartialEq)]
struct Reference {
    /// None for the formula's own.
    sheet: Option<String>,
    takes: Takes,
    /// None for whole columns.
    rows: Option<Lines>,
    /// None for whole rows.
    columns: Option<Lines>,
    /// Written as one cell.
    one: bool,
}

impl Reference {
    /// `c` for a cell, `5x2` for cells of a fixed size, `v` for a size that depends on the cell with
    /// the formula, `:2` and `3:` for whole columns and rows.
    fn shape(&self) -> String {
        let size = |lines: Lines| (lines.0.fixed == lines.1.fixed).then(|| (lines.0.at - lines.1.at).abs() + 1);
        match (self.takes, self.rows, self.columns) {
            (Takes::Row, ..) => "row".to_string(),
            (Takes::Column, ..) => "column".to_string(),
            (Takes::Rows, ..) => "rows".to_string(),
            (Takes::Columns, ..) => "columns".to_string(),
            _ if self.one => "c".to_string(),
            (_, rows, columns) => match (rows.map(size), columns.map(size)) {
                (Some(Some(rows)), Some(Some(columns))) => format!("{rows}x{columns}"),
                (None, Some(Some(columns))) => format!(":{columns}"),
                (Some(Some(rows)), None) => format!("{rows}:"),
                (Some(_), Some(_)) => "v".to_string(),
                _ => "?".to_string(),
            },
        }
    }

    /// The cells it means in the cell `at`; None when they are outside a sheet.
    fn area(&self, at: Place) -> Option<Area> {
        let of = |lines: Option<Lines>, own: u32, most: u32| match lines {
            None => Some((1, most)),
            Some((a, b)) => a.of(own, most).zip(b.of(own, most)).map(|(a, b)| (a.min(b), a.max(b))),
        };
        let (rows, columns) = of(self.rows, at.0, LAST_ROW).zip(of(self.columns, at.1, LAST_COLUMN))?;
        Some((rows.0, columns.0, rows.1, columns.1))
    }

    /// As a formula of the cell `at` has it.
    fn written(&self, at: Place, r1c1: bool) -> String {
        // Excel turns a range that is the wrong way round, `B2:B1`.
        let ordered = |lines: Option<Lines>, own: u32, most: u32| {
            lines.map(|(a, b)| if a.of(own, most).zip(b.of(own, most)).is_some_and(|(first, last)| first > last) { (b, a) } else { (a, b) })
        };
        let (rows, columns) = (ordered(self.rows, at.0, LAST_ROW), ordered(self.columns, at.1, LAST_COLUMN));
        let ends = |f: &dyn Fn(Option<Line>, Option<Line>) -> String| {
            let first = f(rows.map(|r| r.0), columns.map(|c| c.0));
            let last = f(rows.map(|r| r.1), columns.map(|c| c.1));
            let whole = self.rows.is_none() || self.columns.is_none();
            if self.one || (r1c1 && whole && first == last) { first } else { format!("{first}:{last}") }
        };
        if r1c1 {
            return ends(&|row, column| {
                row.map_or(String::new(), |r| r.r1c1('R')) + &column.map_or(String::new(), |c| c.r1c1('C'))
            });
        }
        let line = |line: Line, own: u32, most: u32, shown: &dyn Fn(u32) -> String| {
            format!("{}{}", if line.fixed { "$" } else { "" }, line.of(own, most).map_or("#REF!".to_string(), shown))
        };
        ends(&|row, column| {
            let column = column.map_or(String::new(), |c| line(c, at.1, LAST_COLUMN, &column_letters));
            column + &row.map_or(String::new(), |r| line(r, at.0, LAST_ROW, &|n| n.to_string()))
        })
    }
}

#[derive(Debug, Clone, PartialEq)]
enum Part {
    Text(String),
    /// A name, or a table with its columns: its number.
    Word(usize),
    Reference(usize),
}

/// A formula in R1C1 form, without `=`, taken apart.
#[derive(Debug, Clone, PartialEq, Default)]
pub(super) struct Parsed {
    parts: Vec<Part>,
    references: Vec<Reference>,
    words: usize,
    /// The formula in capitals and without spaces, but for its texts, with `«c»` and the like
    /// ([`Reference::shape`]) for its references. Codcel writes the same for the text in the code.
    pattern: String,
}

fn is_word(c: char) -> bool {
    c.is_alphanumeric() || matches!(c, '_' | '.' | '\\' | '?')
}

struct Text<'a> {
    all: &'a str,
    at: usize,
}

impl<'a> Text<'a> {
    fn rest(&self) -> &'a str {
        &self.all[self.at..]
    }

    fn next(&self) -> Option<char> {
        self.rest().chars().next()
    }

    fn take(&mut self, length: usize) -> &'a str {
        let taken = &self.rest()[..length];
        self.at += length;
        taken
    }

    fn while_(&mut self, wanted: impl Fn(char) -> bool) -> &'a str {
        self.take(self.rest().find(|c| !wanted(c)).unwrap_or(self.rest().len()))
    }

    /// From a quote to the one that ends the text; those doubled are in it.
    fn quoted(&mut self, quote: char) -> &'a str {
        let from = self.at;
        self.at += 1;
        while let Some(c) = self.next() {
            self.at += c.len_utf8();
            if c == quote {
                if self.next() != Some(quote) {
                    break;
                }
                self.at += 1;
            }
        }
        &self.all[from..self.at]
    }

    /// `R`, `R5` or `R[-1]`, by its letter.
    fn line(&mut self, letter: char) -> Option<Line> {
        let from = self.at;
        if !self.next()?.eq_ignore_ascii_case(&letter) {
            return None;
        }
        self.at += 1;
        if self.next() == Some('[') {
            let inside = self.rest()[1..].split(']').next().unwrap_or_default();
            if let Ok(at) = inside.trim().parse() {
                self.at += inside.len() + 2;
                return Some(Line { fixed: false, at });
            }
            self.at = from;
            return None;
        }
        let digits = self.while_(|c| c.is_ascii_digit());
        Some(digits.parse().map_or(Line::HERE, |at| Line { fixed: true, at }))
    }

    /// `RC`, `R1C[2]`, `C3` or `R[1]`: a row, a column or both.
    fn cell(&mut self) -> Option<(Option<Line>, Option<Line>)> {
        let from = self.at;
        let found = (self.line('R'), self.line('C'));
        if found == (None, None) || self.next().is_some_and(|c| is_word(c) || matches!(c, '(' | '!' | '[')) {
            self.at = from;
            return None;
        }
        Some(found)
    }

    fn reference(&mut self, sheet: Option<String>) -> Option<Reference> {
        let first = self.cell()?;
        let from = self.at;
        let mut last = None;
        if self.next() == Some(':') {
            self.at += 1;
            last = self.cell().filter(|last| (last.0.is_some(), last.1.is_some()) == (first.0.is_some(), first.1.is_some()));
            if last.is_none() {
                self.at = from;
            }
        }
        let one = last.is_none() && first.0.is_some() && first.1.is_some();
        let last = last.unwrap_or(first);
        Some(Reference { sheet, takes: Takes::Cells, rows: first.0.zip(last.0), columns: first.1.zip(last.1), one })
    }

    fn spaces(&mut self) -> &'a str {
        self.while_(char::is_whitespace)
    }

    /// `'My sheet'!` or `Data!`: the sheet of the reference or name after it.
    fn sheet(&mut self) -> Option<String> {
        let from = self.at;
        let name = match self.next()? {
            '\'' => {
                let quoted = self.quoted('\'');
                quoted[1..].strip_suffix('\'').unwrap_or_default().replace("''", "'")
            }
            c if is_word(c) => self.while_(is_word).to_string(),
            _ => return None,
        };
        if self.next() != Some('!') {
            self.at = from;
            return None;
        }
        self.at += 1;
        Some(name)
    }

    /// `[Price]`, with the brackets in it.
    fn brackets(&mut self) -> &'a str {
        let mut depth = 0;
        let end = self.rest().char_indices().find(|(_, c)| {
            depth += i32::from(*c == '[') - i32::from(*c == ']');
            depth == 0
        });
        self.take(end.map_or(self.rest().len(), |(at, _)| at + 1))
    }

    /// What `ROW()`, `ROW(RC)`, `ROWS(R1C:RC)` and the same of columns give the number of, after
    /// their name: the reference, and whether it is written.
    fn number_of(&mut self, function: &str) -> Option<(Reference, bool)> {
        let from = self.at;
        self.at += 1;
        self.spaces();
        let sheet = self.sheet();
        let written = self.reference(sheet);
        self.spaces();
        let takes = match function {
            "ROW" => Takes::Row,
            "COLUMN" => Takes::Column,
            "ROWS" => Takes::Rows,
            _ => Takes::Columns,
        };
        let of_one = matches!(takes, Takes::Row | Takes::Column);
        let is_written = written.is_some();
        let here = || Reference { sheet: None, takes, rows: Some((Line::HERE, Line::HERE)), columns: Some((Line::HERE, Line::HERE)), one: true };
        let found = written.filter(|r| r.one || !of_one).or_else(|| (of_one && !is_written).then(here)).filter(|_| self.next() == Some(')'));
        self.at = if found.is_some() { self.at + 1 } else { from };
        found.map(|reference| (Reference { takes, ..reference }, is_written))
    }
}

impl Parsed {
    /// Takes `formula` apart. What isn't understood stays text, which no formula in the code has.
    pub(super) fn read(formula: &str) -> Parsed {
        let mut found = Parsed::default();
        let mut text = Text { all: formula, at: 0 };
        while let Some(c) = text.next() {
            match c {
                '"' => {
                    let quoted = text.quoted('"');
                    found.pattern.push_str(quoted);
                    found.show(quoted);
                }
                // `#REF!`
                '#' => found.add(text.while_(|c| c.is_ascii_alphanumeric() || matches!(c, '#' | '/' | '!' | '?'))),
                '[' => {
                    let inside = text.brackets();
                    found.pattern.push_str(&inside.to_uppercase());
                    found.show(inside);
                }
                c if c.is_ascii_digit() || c == '.' => match number_at(text.rest()) {
                    Some((length, number)) => {
                        found.pattern.push_str(&text.take(length).to_uppercase());
                        found.show(&number_shown(number));
                    }
                    None => found.word(&mut text),
                },
                c if is_word(c) || c == '\'' => {
                    let from = text.at;
                    let sheet = text.sheet();
                    match text.reference(sheet) {
                        Some(reference) => found.refer(reference, true),
                        // A name of a sheet, `Data!Rate`.
                        None if text.at > from => found.add(&formula[from..text.at]),
                        None if c == '\'' => found.add(text.take(1)),
                        None => found.word(&mut text),
                    }
                }
                c => found.add(text.take(c.len_utf8())),
            }
        }
        found
    }

    /// A function, a name, a number or a logical value.
    fn word(&mut self, text: &mut Text<'_>) {
        let word = text.while_(is_word);
        let capitals = word.to_uppercase();
        if text.next() != Some('(') {
            self.pattern.push_str(&capitals);
            if text.next() == Some('[') {
                self.pattern.push_str(&text.brackets().to_uppercase());
                self.name();
            } else if matches!(capitals.as_str(), "TRUE" | "FALSE") || word.starts_with(|c: char| c.is_ascii_digit() || c == '.') {
                self.show(&capitals);
            } else {
                self.name();
            }
            return;
        }
        let number = if matches!(capitals.as_str(), "ROW" | "COLUMN" | "ROWS" | "COLUMNS") { text.number_of(&capitals) } else { None };
        let Some((reference, is_written)) = number else { return self.add(&capitals) };
        self.show(&format!("{capitals}("));
        self.refer(reference, is_written);
        self.show(")");
    }

    fn add(&mut self, text: &str) {
        self.pattern.extend(text.chars().filter(|c| !c.is_whitespace()).flat_map(char::to_uppercase));
        self.show(text);
    }

    fn name(&mut self) {
        self.parts.push(Part::Word(self.words));
        self.words += 1;
    }

    fn show(&mut self, text: &str) {
        match self.parts.last_mut() {
            Some(Part::Text(last)) => last.push_str(text),
            _ => self.parts.push(Part::Text(text.to_string())),
        }
    }

    fn refer(&mut self, reference: Reference, is_written: bool) {
        self.pattern.push_str(&format!("«{}»", reference.shape()));
        if is_written {
            self.parts.push(Part::Reference(self.references.len()));
        }
        self.references.push(reference);
    }
}

/// A formula in a cell, as the macro wrote it.
#[derive(Debug, Clone, PartialEq)]
pub(super) struct NewFormula {
    /// In R1C1 form, without `=`.
    pub(super) text: String,
    parsed: Parsed,
    /// Which of the formulas in the code it is.
    which: usize,
    /// The numbers and texts the macro put in, in order.
    values: Vec<Value>,
}

/// What the formulas in the code are, and which of them have been looked for.
#[derive(Default)]
pub(super) struct Written {
    pub(super) known: &'static [WrittenFormula],
    asked: std::collections::HashMap<String, Option<Arc<NewFormula>>>,
}

/// The number at the start of `text` and its length, as Excel reads it: 15 digits of it.
fn number_at(text: &str) -> Option<(usize, f64)> {
    let digits = |from: usize| text[from..].bytes().take_while(u8::is_ascii_digit).count();
    let whole = digits(0);
    let has_point = text[whole..].starts_with('.');
    let decimals = if has_point { digits(whole + 1) } else { 0 };
    if whole + decimals == 0 {
        return None;
    }
    let mut length = whole + usize::from(has_point) + decimals;
    let mut kept = 0;
    let digit = |c: char| {
        kept += usize::from(c.is_ascii_digit() && (kept > 0 || c != '0'));
        if c != '.' && kept > 15 { '0' } else { c }
    };
    let mut number: String = text[..length].chars().map(digit).collect();
    if text[length..].starts_with(['e', 'E']) {
        let sign = usize::from(text[length + 1..].starts_with(['+', '-']));
        let exponent = digits(length + 1 + sign);
        if exponent > 0 {
            number.push_str(&text[length..length + 1 + sign + exponent]);
            length += 1 + sign + exponent;
        }
    }
    let is_whole = !text[length..].starts_with(|c| is_word(c) || matches!(c, '(' | '!' | '['));
    number.parse().ok().filter(|number: &f64| is_whole && number.is_finite()).map(|number| (length, number))
}

/// A number as Excel shows it in a formula: with an exponent when it is longer than 21 digits, or has
/// more than 19 after its point.
fn number_shown(number: f64) -> String {
    let plain = number.to_string();
    let is_long = match plain.split_once('.') {
        Some((_, decimals)) => decimals.len() > 19,
        None => plain.len() > 21,
    };
    if !is_long {
        return plain;
    }
    let shown = format!("{number:E}");
    let Some((digits, exponent)) = shown.split_once('E') else { return plain };
    let (sign, exponent) = exponent.strip_prefix('-').map_or(('+', exponent), |exponent| ('-', exponent));
    format!("{digits}E{sign}{exponent:0>2}")
}

/// Whether a formula with the pattern `found` is the one in the code with `known`: the numbers and texts
/// the macro put in, if so.
fn values_in(known: &str, found: &str) -> Option<Vec<Value>> {
    let (mut known, mut found) = (known, found);
    let mut values = Vec::new();
    let mut after_word = false;
    while let Some(c) = known.chars().next() {
        if let Some(rest) = known.strip_prefix("«number»") {
            let digits = found.strip_prefix('-').unwrap_or(found);
            let (length, number) = number_at(digits)?;
            values.push(Value::F64(if digits.len() < found.len() { -number } else { number }));
            (known, found) = (rest, &digits[length..]);
        } else if let Some(rest) = known.strip_prefix("«text»") {
            let quoted = if found.starts_with('"') { Text { all: found, at: 0 }.quoted('"') } else { return None };
            let text = quoted.get(1..)?.strip_suffix('"')?.replace("\"\"", "\"");
            // Excel takes no longer one.
            if text.encode_utf16().count() > 255 {
                return None;
            }
            values.push(Value::String(text));
            (known, found) = (rest, &found[quoted.len()..]);
        } else if let Some(rest) = known.strip_prefix("«n»") {
            let (shape, after) = found.strip_prefix('«')?.split_once('»')?;
            let is_size = |n: &str| n.parse::<u32>().is_ok();
            if shape != "v" && !shape.split_once('x').is_some_and(|(rows, columns)| is_size(rows) && is_size(columns)) {
                return None;
            }
            (known, found) = (rest, after);
        } else {
            // A text, a reference or a number is compared whole.
            let length = match c {
                '"' => Text { all: known, at: 0 }.quoted('"').len(),
                '«' => known.find('»')? + '»'.len_utf8(),
                _ => match number_at(known).filter(|_| !after_word) {
                    Some((length, number)) => {
                        let (other, same) = number_at(found)?;
                        if number != same {
                            return None;
                        }
                        (known, found) = (&known[length..], &found[other..]);
                        continue;
                    }
                    None => c.len_utf8(),
                },
            };
            found = found.strip_prefix(&known[..length])?;
            known = &known[length..];
        }
        after_word = is_word(c);
    }
    found.is_empty().then_some(values)
}

/// `Data` or `'My data'`, as a reference has it.
fn sheet_shown(name: &str) -> String {
    let is_plain = name.chars().all(|c| c.is_alphanumeric() || matches!(c, '_' | '.'))
        && !name.starts_with(|c: char| c.is_ascii_digit() || c == '.')
        && crate::range::cell_address(name).is_none()
        && Text { all: name, at: 0 }.cell().is_none();
    if is_plain { name.to_string() } else { format!("'{}'", name.replace('\'', "''")) }
}

impl LiveWorkbook {
    /// Gives the formulas in the macros' code.
    pub fn with_formulas(self: Arc<Self>, known: &'static [WrittenFormula]) -> Arc<Self> {
        self.state().written.known = known;
        self
    }

    /// The formula of the code that `text`, in R1C1 form, is.
    pub(super) fn known(&self, text: &str) -> Option<Arc<NewFormula>> {
        let mut state = self.state();
        let written = &mut state.written;
        if written.known.is_empty() {
            return None;
        }
        if let Some(asked) = written.asked.get(text) {
            return asked.clone();
        }
        let parsed = Parsed::read(text);
        let same = written.known.iter().position(|f| f.pattern == parsed.pattern && f.refused.is_empty()).map(|which| (which, Vec::new()));
        let like = |refused: bool| {
            let mut those = written.known.iter().enumerate().filter(|(_, f)| f.refused.is_empty() != refused);
            those.find_map(|(which, f)| Some((which, values_in(f.pattern, &parsed.pattern)?)))
        };
        let found = same.or_else(|| like(false)).or_else(|| like(true));
        let found = found.map(|(which, values)| Arc::new(NewFormula { text: text.to_string(), parsed, which, values }));
        written.asked.insert(text.to_string(), found.clone());
        found
    }

    /// Why a formula can't go in the cell `at`, if so.
    pub(super) fn why_not(&self, new: &NewFormula, sheet: usize, at: Place) -> Option<String> {
        let refused = self.state().written.known[new.which].refused;
        if !refused.is_empty() {
            return Some(refused.to_string());
        }
        for reference in &new.parsed.references {
            let on = match &reference.sheet {
                None => sheet,
                Some(name) => match self.position(name) {
                    Some(on) => on,
                    None => return Some(format!("there is no sheet {name}")),
                },
            };
            if let Err(e) = self.open(on) {
                return Some(e.description);
            }
            if reference.area(at).is_none() {
                return Some("it refers to cells outside the sheet".to_string());
            }
        }
        None
    }

    /// The formula the macro wrote in a cell.
    pub(super) fn new_in(&self, (sheet, at): Key) -> Option<Arc<NewFormula>> {
        self.state().sheets[sheet].new.get(&at).cloned()
    }

    /// Its text without `=`, as `Formula` or `FormulaR1C1` has it.
    pub(super) fn new_text(&self, new: &NewFormula, at: Place, r1c1: bool) -> String {
        let words = self.state().written.known[new.which].words;
        let written = |part: &Part| match part {
            Part::Text(text) => text.clone(),
            Part::Word(number) => words.get(*number).copied().unwrap_or_default().to_string(),
            Part::Reference(number) => {
                let reference = &new.parsed.references[*number];
                let sheet = reference.sheet.as_ref().map_or(String::new(), |name| {
                    let own = self.position(name).map_or(name.as_str(), |on| self.sheets[on].name);
                    format!("{}!", sheet_shown(own))
                });
                sheet + &reference.written(at, r1c1)
            }
        };
        new.parsed.parts.iter().map(written).collect()
    }

    /// The cells a new formula refers to, each with its sheet.
    pub(super) fn referred_by(&self, new: &NewFormula, sheet: usize, at: Place) -> Vec<(usize, Area)> {
        let cells = |r: &Reference| {
            let on = r.sheet.as_ref().map_or(Some(sheet), |name| self.position(name))?;
            Some((on, r.area(at)?))
        };
        new.parsed.references.iter().filter_map(cells).collect()
    }

    /// Gives `at` the number format Excel gives a cell for the formula it is about to get, and says
    /// which: that decides whether its value is a Date. Only for a cell without a format, or with
    /// one that values replace.
    pub(super) fn format_for(&self, new: &NewFormula, sheet: usize, at: Place) -> Option<(Look, Option<String>)> {
        let format = self.state().written.known[new.which].format;
        self.taken(format, &self.referred_by(new, sheet, at)).unwrap_or_default()
    }

    /// The format of a formula: Err for none, whatever it is added to.
    #[allow(clippy::type_complexity)]
    fn taken(&self, format: Format, cells: &[(usize, Area)]) -> Result<Option<(Look, Option<String>)>, ()> {
        let us = |look: Look, format: &str| Ok(Some((look, Some(format.to_string()))));
        match format {
            Format::Any => Ok(None),
            Format::General => Err(()),
            Format::Date => us(Look::Date, "m/d/yyyy"),
            Format::DateAndTime => us(Look::Date, "m/d/yyyy h:mm"),
            Format::Time => us(Look::Time, "h:mm AM/PM"),
            Format::Percent => us(Look::Percent, "0%"),
            // Which one follows the region.
            Format::Money => Ok(Some((Look::Currency, None))),
            Format::Of(number) => {
                let Some((sheet, area)) = cells.get(number) else { return Ok(None) };
                let at = (area.0, area.1);
                let look = self.look(&mut self.state().sheets[*sheet], *sheet, at);
                if look == Look::General {
                    return Ok(None);
                }
                let shown = self.sheet_at(*sheet).and_then(|s| s.live().and_then(|live| live.format_of(at)));
                Ok(Some((look, shown)))
            }
            Format::First(first, second) => {
                let (first, second) = (self.taken(*first, cells)?, self.taken(*second, cells)?);
                let is_date = |taken: &Option<(Look, _)>| taken.as_ref().is_some_and(|(look, _)| look.is_date());
                if is_date(&first) && is_date(&second) { Err(()) } else { Ok(first.or(second)) }
            }
        }
    }

    /// The error of a new formula stops the macro, whatever its `On Error`: Excel has no such error,
    /// and what depends on the cell would be wrong.
    pub(super) fn stop_for(&self, (sheet, at): Key, why: &str) -> VbaError {
        let place = format!("{}!{}{}", self.sheets[sheet].name, column_letters(at.1), at.0);
        let error = failed(&format!("Codcel can't calculate the formula the macro wrote in {place}: {why}"));
        self.state().stopped.get_or_insert(error);
        VbaError::new(ENDED)
    }

    /// Calculates every new formula, for the errors of those nothing has read.
    pub(super) fn calculate_new(&self) {
        let cells: Vec<Key> = {
            let state = self.state();
            state.sheets.iter().enumerate().flat_map(|(sheet, cells)| cells.new.keys().map(move |at| (sheet, *at))).collect()
        };
        let mut cells = cells;
        cells.sort_unstable();
        let now = self.now();
        for key in cells {
            if now.calculated(self, key).is_err() {
                return;
            }
        }
    }
}

/// How many formulas are calculated one inside another before those they need are done in order.
const DEEP: usize = 50;

impl Calculation {
    /// The value of a cell with a formula the macro wrote.
    pub(super) fn of_new(self: &Arc<Self>, book: &LiveWorkbook, key: Key, new: &NewFormula) -> VbaResult<Value> {
        let formula = book.state().written.known[new.which];
        let cells = book.referred_by(new, key.0, key.1);
        for (number, area) in formula.missed {
            let Some((sheet, whole)) = cells.get(*number) else { continue };
            // The area is counted from the reference's first cell.
            let missed = (whole.0 + area.0 - 1, whole.1 + area.1 - 1, whole.2, whole.3);
            if book.is_used_in(*sheet, missed) {
                return Err(book.stop_for(key, &format!("it refers to whole columns or rows, and there are cells beyond the {} it reads", if area.0 > 1 { format!("{} rows", area.0 - 1) } else { format!("{} columns", area.1 - 1) })));
            }
        }
        let size = |number: usize| cells.get(number).map(|(_, a)| (a.2 - a.0, a.3 - a.1));
        if formula.paired.iter().any(|(a, b)| size(*a) != size(*b)) {
            return Err(book.stop_for(key, "its ranges have different sizes"));
        }
        let is_whole = |a: &Area| (a.0, a.2) == (1, LAST_ROW) || (a.1, a.3) == (1, LAST_COLUMN);
        let used = cells.iter().filter(|(_, area)| is_whole(area)).map(|(sheet, _)| book.last(*sheet));
        let used = used.fold((1, 1), |last, used| (last.0.max(used.0), last.1.max(used.1)));
        let value = self.read_by(book, key, new, &cells, used)?;
        // Codcel gives the function the blank cells no further than the cells in use.
        if formula.counts && self.read_by(book, key, new, &cells, (used.0 + 1, used.1 + 1))? != value {
            return Err(book.stop_for(key, "it counts the blank cells of whole columns or rows"));
        }
        // `INDEX` past the rows read, which Excel finds blank.
        if !formula.missed.is_empty() && value == Value::Error(ExcelError::Ref) {
            return Err(book.stop_for(key, "it asks for a cell beyond those it reads of whole columns or rows"));
        }
        Ok(value)
    }

    /// The value of a new formula whose whole columns and rows end at the row and column `used`.
    fn read_by(self: &Arc<Self>, book: &LiveWorkbook, key: Key, new: &NewFormula, cells: &[(usize, Area)], used: Place) -> VbaResult<Value> {
        let reader = Arc::new_cyclic(|own: &std::sync::Weak<Reader>| {
            let mut input = Input::clone(&self.input());
            input.set_live(own.clone());
            let of = |(sheet, area): &(usize, Area), takes| Meant { sheet: *sheet, area: *area, takes };
            let cells = cells.iter().zip(&new.parsed.references).map(|(cells, r)| of(cells, r.takes)).collect();
            Reader { by: self.clone(), input, cells, values: new.values.clone(), used, failed: Mutex::default() }
        });
        let result = super::wait((book.calculate)(&reader.input, WRITTEN, new.which as u32 + 1, 1));
        let failed = reader.failed.lock().unwrap_or_else(PoisonError::into_inner).take();
        if let Some(why) = failed {
            return Err(book.stop_for(key, &why));
        }
        match super::plain(result.unwrap_or_else(|e| Value::Error(ExcelError::from_err(e.as_ref())))) {
            Value::AreaValue(rows) if rows.len() == 1 && rows[0].len() == 1 => Ok(rows[0][0].clone()),
            Value::VecValue(values) if values.len() == 1 => Ok(values[0].clone()),
            Value::AreaValue(_) | Value::VecValue(_) => Err(book.stop_for(key, "it gives more than one value")),
            value => Ok(value),
        }
    }

    /// Calculates the new formulas that `key` needs, those that need no other first, so that a
    /// long chain of them doesn't fill the stack.
    pub(super) fn prepare(self: &Arc<Self>, book: &LiveWorkbook, key: Key) -> VbaResult<()> {
        if self.depth() % DEEP != DEEP - 1 {
            return Ok(());
        }
        let needs = |(sheet, at): Key| -> Vec<Key> {
            let Some(new) = self.new_formula(book, (sheet, at)) else { return Vec::new() };
            let areas = book.referred_by(&new, sheet, at);
            let state = book.state();
            let mut needed = Vec::new();
            for (on, area) in areas {
                let new = &state.sheets[on].new;
                if u64::from(area.2 - area.0 + 1) * u64::from(area.3 - area.1 + 1) < new.len() as u64 {
                    let cells = (area.0..=area.2).flat_map(|row| (area.1..=area.3).map(move |column| (row, column)));
                    needed.extend(cells.filter(|at| new.contains_key(at)).map(|at| (on, at)));
                } else {
                    needed.extend(new.keys().filter(|at| super::within(&area, **at)).map(|at| (on, *at)));
                }
            }
            needed.retain(|key| !self.is_done(*key) && self.calculates(*key));
            needed
        };
        let mut open = std::collections::HashSet::from([key]);
        let mut waiting = vec![(key, needs(key))];
        while let Some((_, needed)) = waiting.last_mut() {
            match needed.pop() {
                Some(next) if self.is_done(next) || self.is_open(next) => {}
                // One that is waited for refers to itself: calculating it says so.
                Some(next) if open.insert(next) => waiting.push((next, needs(next))),
                Some(next) => drop(self.calculated(book, next)?),
                None => {
                    let Some((done, _)) = waiting.pop() else { break };
                    if done != key {
                        self.calculated(book, done)?;
                    }
                }
            }
        }
        Ok(())
    }
}

/// The cells a reference means.
struct Meant {
    sheet: usize,
    area: Area,
    takes: Takes,
}

/// The cells one calculation of a new formula reads.
struct Reader {
    by: Arc<Calculation>,
    input: Input,
    cells: Vec<Meant>,
    /// The numbers and texts in the formula.
    values: Vec<Value>,
    used: Place,
    /// Why a cell can't be read.
    failed: Mutex<Option<String>>,
}

impl Reader {
    /// `sheet` as the reference it stands for.
    fn meant(&self, sheet: &str) -> Option<&Meant> {
        let (_, number) = sheet.strip_prefix(REFERENCE)?.split_once('.')?;
        self.cells.get(number.parse::<usize>().ok()?.checked_sub(1)?)
    }

    /// The number or text `sheet` stands for: `Formula: 3.n1`, `Formula: 3.t2`.
    fn put_in(&self, sheet: &str) -> Option<&Value> {
        let (_, value) = sheet.strip_prefix(REFERENCE)?.split_once('.')?;
        self.values.get(value.strip_prefix(['n', 't'])?.parse::<usize>().ok()?.checked_sub(1)?)
    }

    fn value(&self, meant: &Meant, row: u32, column: u32) -> Value {
        let (top, left, bottom, right) = meant.area;
        let number = match meant.takes {
            Takes::Cells => {
                let at = (top + row - 1, left + column - 1);
                if at.0 > bottom || at.1 > right {
                    let why = "it reads cells outside a range it refers to".to_string();
                    self.failed.lock().unwrap_or_else(PoisonError::into_inner).get_or_insert(why);
                    return Value::Error(ExcelError::Value);
                }
                return self.by.value_of((meant.sheet, at)).unwrap_or_else(|e| {
                    self.failed.lock().unwrap_or_else(PoisonError::into_inner).get_or_insert(e.description);
                    Value::Error(ExcelError::Value)
                });
            }
            Takes::Row => top,
            Takes::Column => left,
            Takes::Rows => bottom - top + 1,
            Takes::Columns => right - left + 1,
        };
        Value::F64(f64::from(number))
    }
}

impl LiveCells for Reader {
    fn cell(&self, sheet: &str, row: u32, column: u32) -> Value {
        if let Some(value) = self.put_in(sheet) {
            return value.clone();
        }
        match self.meant(sheet) {
            Some(meant) => self.value(meant, row, column),
            None => self.by.cell(sheet, row, column),
        }
    }

    fn written(&self, sheet: &str, row: u32, column: u32) -> Option<Value> {
        // The formula being calculated has no cell of its own.
        if sheet == WRITTEN { None } else { self.by.written(sheet, row, column) }
    }

    fn as_any(self: Arc<Self>) -> Arc<dyn Any + Send + Sync> {
        self
    }
}

/// The calculation `input` belongs to.
pub(super) fn calculation_of(input: &Input) -> Result<Arc<Calculation>, AnyError> {
    let any = input.live()?.as_any();
    match any.downcast::<Calculation>() {
        Ok(calculation) => Ok(calculation),
        Err(any) => Ok(any.downcast::<Reader>().map_err(|_| "not a macro's workbook")?.by.clone()),
    }
}

/// The cells of a reference whose size depends on the cell with the formula (`$B$2:B2`), or of
/// whole columns or rows as far as they are in use, by its number from 1.
pub fn written_area(input: &Input, number: usize) -> Result<Value, AnyError> {
    let reader = input.live()?.as_any().downcast::<Reader>().map_err(|_| "not a formula of a macro")?;
    let meant = number.checked_sub(1).and_then(|at| reader.cells.get(at)).ok_or("no such reference")?;
    let (top, left, bottom, right) = meant.area;
    let bottom = if (top, bottom) == (1, LAST_ROW) { reader.used.0.min(LAST_ROW) } else { bottom };
    let right = if (left, right) == (1, LAST_COLUMN) { reader.used.1.min(LAST_COLUMN) } else { right };
    let mut rows: Vec<Vec<Value>> = (top..=bottom).map(|_| Vec::with_capacity((right - left + 1) as usize)).collect();
    for column in left..=right {
        // The same cells are often read for the next formula.
        let kept = reader.by.kept(meant.sheet, column, (top, bottom));
        let mut read = Vec::new();
        for ((row, cells), kept) in (top..).zip(&mut rows).zip(kept) {
            cells.push(kept.unwrap_or_else(|| {
                let value = reader.value(meant, row - top + 1, column - left + 1);
                read.push((row, value.clone()));
                value
            }));
        }
        reader.by.keep(meant.sheet, column, read);
    }
    Ok(Value::AreaValue(rows))
}

#[cfg(test)]
mod tests {
    use super::*;

    fn pattern(formula: &str) -> String {
        Parsed::read(formula).pattern
    }

    #[test]
    fn a_formula_is_known_by_its_text_without_its_references() {
        for (formula, expected) in [
            ("RC[-2]*RC[-1]", "«c»*«c»"),
            ("sum( R2C2:RC2 )", "SUM(«v»)"),
            ("SUM(R[-10]C:R[-1]C)", "SUM(«10x1»)"),
            ("VLOOKUP(RC[-6],Prices!C[-6]:C[-5],2,FALSE)", "VLOOKUP(«c»,«:2»,2,FALSE)"),
            ("SUM(C2)+SUM(R1:R3)", "SUM(«:1»)+SUM(«3:»)"),
            ("IF('My ''own'' data'!R1C1=\"R1 c1\",Rate,1.5E3)", "IF(«c»=\"R1 c1\",RATE,1.5E3)"),
            ("ROW()-ROW(R1C)+ROWS(R1C:RC)", "«row»-«row»+«rows»"),
            ("SUM(Rates[Net price])*Data!Rate", "SUM(RATES[NET PRICE])*DATA!RATE"),
            ("RATE(1,2,3)+R2D2+#REF!", "RATE(1,2,3)+R2D2+#REF!"),
        ] {
            assert_eq!(pattern(formula), expected, "{formula}");
        }
    }

    #[test]
    fn a_range_of_any_size_is_any_range_and_nothing_else() {
        let is = |found: &str| values_in("SUM(«n»)*«c»", &pattern(found)).is_some();
        assert!(is("SUM(R[-9]C:R[-1]C)*RC[1]"));
        assert!(is("SUM(R2C2:RC2)*R1C1"));
        assert!(!is("SUM(R2C2)*R1C1"));
        assert!(!is("SUM(C2)*R1C1"));
        assert!(!is("SUM(R2C2:R5C2)*R1C1:R2C1"));
        assert!(!is("SUM(R2C2:R5C2,R1C1)*R1C1"));
        assert!(!is("SUM(R2C2:R5C2)*2"));
        assert!(values_in("SUM(«c»)", "SUM(«9x1»)").is_none());
    }

    #[test]
    fn a_macros_numbers_and_texts_are_found_in_the_formula() {
        let of = |known: &str, found: &str| values_in(known, &pattern(found));
        let number = |x: f64| Some(vec![Value::F64(x)]);
        assert_eq!(of("«c»*«number»", "RC*1.25"), number(1.25));
        assert_eq!(of("«c»*«number»", "RC*-3"), number(-3.0));
        assert_eq!(of("«c»-«number»", "RC--3"), number(-3.0));
        assert_eq!(of("«c»*«number»", "RC* 4"), number(4.0));
        assert_eq!(of("«c»+«number»", "RC+1.5E-20"), number(1.5e-20));
        assert_eq!(of("«c»*«number»%", "RC*5%"), number(5.0));
        // More than a number, or none.
        for other in ["RC*5%", "RC*2+3", "RC*R1C1", "RC*RATE", "RC*1,5", "RC*TRUE", "RC*\"5\"", "RC*", "RC*1E400", "RC*5x"] {
            assert_eq!(of("«c»*«number»", other), None, "{other}");
        }
        let text = |text: &str| Some(vec![Value::String(text.into())]);
        assert_eq!(of("COUNTIF(«n»,«text»)", "COUNTIF(R2C2:RC2,\">5\")"), text(">5"));
        assert_eq!(of("«text»&«c»", "\"a \"\"b\"\" «c»\"&RC"), text("a \"b\" «c»"));
        assert_eq!(of("«text»", "\"\""), text(""));
        assert_eq!(of("«text»", "\"a\"&\"b\""), None);
        assert_eq!(of("«text»", &format!("\"{}\"", "a".repeat(256))), None);
        // A text of the code that has the marks is only itself.
        assert_eq!(of("\"«number»\"&«c»", "\"5\"&RC"), None);
        // The same number, written otherwise.
        assert_eq!(of("«c»*1.50", "RC*1.5"), Some(Vec::new()));
        assert_eq!(of("LOG10(«c»)", "LOG10(RC)"), Some(Vec::new()));
        assert_eq!(of("LOG10(«c»)", "LOG1(RC)"), None);
    }

    #[test]
    fn a_number_is_shown_as_excel_shows_it_in_a_formula() {
        // Measured in Excel.
        for (written, shown) in [
            ("1E-19", "0.0000000000000000001"), ("1E-20", "1E-20"), ("1.5E-18", "0.0000000000000000015"), ("1.5E-19", "1.5E-19"),
            ("1.23456789E-11", "0.0000000000123456789"), ("1.23456789E-12", "1.23456789E-12"), ("1.23456789012345E-6", "1.23456789012345E-06"),
            ("1.5E20", "150000000000000000000"), ("1.5E21", "1.5E+21"), ("1234567890123456789", "1234567890123450000"),
            ("0.12345678901234567", "0.123456789012345"), ("123456789012345.678", "123456789012345"), ("9.99E307", "9.99E+307"),
            ("00.5", "0.5"), ("5.", "5"), (".5", "0.5"), ("1e5", "100000"), ("0.0", "0"),
        ] {
            assert_eq!(number_at(written).map(|(length, number)| (length, number_shown(number))), Some((written.len(), shown.to_string())));
        }
    }

    #[test]
    fn a_range_the_wrong_way_round_is_turned() {
        let shown = |formula: &str, at: Place, r1c1: bool| Parsed::read(formula).references[0].written(at, r1c1);
        assert_eq!(shown("R2C2:R1C2", (5, 5), false), "$B$1:$B$2");
        assert_eq!(shown("R5C[2]:R[1]C2", (1, 2), false), "$B2:D$5");
        assert_eq!(shown("R4C:RC", (3, 2), true), "RC:R4C");
        assert_eq!(shown("R4C:RC", (6, 2), true), "R4C:RC");
    }

    #[test]
    fn a_reference_means_the_cells_from_its_own_cell() {
        let areas = |formula: &str, at: Place| Parsed::read(formula).references.iter().map(|r| r.area(at)).collect::<Vec<_>>();
        assert_eq!(areas("RC[-2]*R2C2", (5, 7)), [Some((5, 5, 5, 5)), Some((2, 2, 2, 2))]);
        assert_eq!(areas("SUM(R5C:R[-1]C)", (3, 7)), [Some((2, 7, 5, 7))]);
        assert_eq!(areas("SUM(C[-1])+R[-1]C", (1, 7)), [Some((1, 6, LAST_ROW, 6)), None]);
    }

    #[test]
    fn a_formula_is_written_in_both_forms() {
        let parsed = Parsed::read("SUM(R[-1]C2,R2C1:RC[-1],C3,R5,C[1]:C[2])");
        let shown = |r1c1: bool| parsed.references.iter().map(|r| r.written((6, 7), r1c1)).collect::<Vec<_>>();
        assert_eq!(shown(false), ["$B5", "$A$2:F6", "$C:$C", "$5:$5", "H:I"]);
        assert_eq!(shown(true), ["R[-1]C2", "R2C1:RC[-1]", "C3", "R5", "C[1]:C[2]"]);
        assert_eq!([sheet_shown("Data"), sheet_shown("My data"), sheet_shown("RC"), sheet_shown("A1")], ["Data", "'My data'", "'RC'", "'A1'"]);
    }

    const PLUS_ONE: WrittenFormula =
        WrittenFormula { pattern: "«c»+1", refused: "", words: &[], missed: &[], paired: &[], counts: false, format: Format::Of(0) };
    const KNOWN: &[WrittenFormula] = &[
        PLUS_ONE,
        WrittenFormula { pattern: "SUM(«v»)", ..PLUS_ONE },
        WrittenFormula { pattern: "COUNTIF(«:1»,0)", counts: true, format: Format::Any, ..PLUS_ONE },
        WrittenFormula { pattern: "OFFSET(«c»,1,0)", refused: "Codcel can't calculate OFFSET", ..PLUS_ONE },
        WrittenFormula { pattern: "«c»&{1,2}", ..PLUS_ONE },
        WrittenFormula { pattern: "SUMIF(«v»,1,«v»)", paired: &[(0, 1)], ..PLUS_ONE },
        WrittenFormula { pattern: "INDEX(«:1»,5)", missed: &[(0, (11, 1, LAST_ROW, 1))], ..PLUS_ONE },
        WrittenFormula { pattern: "COUNTIF(«:1»,\"\")", counts: true, ..PLUS_ONE },
    ];

    /// The formulas of `KNOWN`, as the generated code calculates them.
    fn calculated(input: &Input, row: u32) -> Result<Value, AnyError> {
        let area = |number| match written_area(input, number)? {
            Value::AreaValue(rows) => Ok::<_, AnyError>(rows.concat()),
            other => Err(format!("{other:?}").into()),
        };
        let numbers = |cells: Vec<Value>| cells.iter().map(|v| if let Value::F64(n) = v { *n } else { 0.0 }).collect::<Vec<_>>();
        Ok(match row {
            1 => match input.live_cell("Formula: 1.1", 1, 1)? {
                Value::F64(n) => Value::F64(n + 1.0),
                Value::None => Value::F64(1.0),
                other => other,
            },
            2 => Value::F64(numbers(area(1)?).iter().sum()),
            3 => Value::F64(area(1)?.iter().filter(|v| **v == Value::F64(0.0)).count() as f64),
            5 => Value::VecValue(vec![Value::F64(1.0), Value::F64(2.0)]),
            7 => Value::Error(ExcelError::Ref),
            8 => Value::F64(area(1)?.iter().filter(|v| **v == Value::None).count() as f64),
            _ => return Err("not calculated".into()),
        })
    }

    fn book() -> Arc<LiveWorkbook> {
        let all: &[Area] = &[(1, 1, LAST_ROW, LAST_COLUMN)];
        let sheets = vec![
            super::super::SavedSheet { name: "Data", live: all, ..Default::default() },
            super::super::SavedSheet { name: "My data", live: all, ..Default::default() },
            super::super::SavedSheet { name: "Rates", closed: "a table's sheet", ..Default::default() },
            super::super::SavedSheet { name: WRITTEN, ..Default::default() },
        ];
        let input = Input::new("Test", codcel_calculation_engine::value_format::ValueFormat::default());
        LiveWorkbook::new(sheets, Vec::new(), crate::cells::CellFacts::default(), input, Box::new(|input, _, row, _| Box::pin(std::future::ready(calculated(input, row))))).with_formulas(KNOWN)
    }

    fn put(book: &LiveWorkbook, address: &str, kind: &str, value: &str) -> Result<(), String> {
        book.apply(&[super::super::ChangedCell { sheet: "Data".into(), address: address.into(), kind: kind.into(), value: value.into() }])
    }

    fn stopped(book: &LiveWorkbook, at: Place) -> String {
        assert!(book.now().calculated(book, (0, at)).is_err());
        book.state().stopped.take().map(|e| e.description).unwrap_or_default()
    }

    #[test]
    fn a_formula_follows_its_cells() {
        let book = book();
        put(&book, "A1", "number", "4").unwrap();
        put(&book, "B1", "formula", "=A1+1").unwrap();
        put(&book, "C3", "formula", "=SUM($A$1:B2)").unwrap();
        assert_eq!(book.output("Data", 1, 2), Value::F64(5.0));
        assert_eq!(book.output("Data", 3, 3), Value::F64(9.0));
        put(&book, "A1", "number", "10").unwrap();
        assert_eq!(book.output("Data", 3, 3), Value::F64(21.0));
        let shown: Vec<_> = book.changes().into_iter().map(|c| (c.address, c.kind, c.value)).collect();
        assert!(shown.contains(&("C3".into(), "formula".into(), "=SUM($A$1:B2)".into())), "{shown:?}");
        put(&book, "B1", "number", "1").unwrap();
        assert_eq!(book.output("Data", 3, 3), Value::F64(11.0));
        assert!(book.new_in((0, (1, 2))).is_none());
    }

    #[test]
    fn a_long_chain_of_formulas_is_calculated_from_its_end() {
        let book = book();
        for row in 2..=20_000 {
            put(&book, &format!("A{row}"), "formula", &format!("=A{}+1", row - 1)).unwrap();
        }
        assert_eq!(book.output("Data", 20_000, 1), Value::F64(19_999.0));
    }

    #[test]
    fn a_formula_that_cannot_go_in_a_cell_is_refused() {
        let book = book();
        for (formula, why) in [
            ("=OFFSET(A2,1,0)", "Codcel can't calculate OFFSET"),
            ("=A1*5", "whose text Codcel finds by reading its code"),
            ("=Nowhere!A1+1", "there is no sheet Nowhere"),
            ("=Rates!A1+1", "a table's sheet"),
        ] {
            let error = put(&book, "C3", "formula", formula).unwrap_err();
            assert!(error.contains("in Data!C3: ") && error.contains(why), "{formula}: {error}");
        }
        assert!(book.changes().is_empty());
        let above = book.known("R[-3]C+1").unwrap();
        assert!(book.why_not(&above, 0, (3, 3)).unwrap().contains("outside the sheet"));
        assert_eq!(book.why_not(&above, 0, (4, 3)), None);
    }

    #[test]
    fn what_would_not_be_as_in_excel_stops_the_macro() {
        for (formula, why) in [
            ("=C3+1", "refers to itself"),
            ("=D3+1", "refers to itself"),
            ("=A1&{1,2}", "more than one value"),
            ("=SUMIF($A$1:A2,1,$B$1:B3)", "different sizes"),
            ("=INDEX(A:A,5)", "beyond those it reads"),
            ("=COUNTIF(A:A,\"\")", "counts the blank cells"),
        ] {
            let book = book();
            put(&book, "D3", "formula", "=C3+1").unwrap();
            put(&book, "C3", "formula", formula).unwrap();
            let stopped = stopped(&book, (3, 3));
            assert!(stopped.contains(why) && stopped.contains("in Data!"), "{formula}: {stopped}");
        }
        let book = book();
        put(&book, "C3", "formula", "=INDEX(A:A,5)").unwrap();
        put(&book, "A11", "number", "1").unwrap();
        assert!(stopped(&book, (3, 3)).contains("beyond the 10 rows it reads"));
    }

    #[test]
    fn whole_columns_are_read_as_far_as_they_are_used() {
        let book = book();
        put(&book, "A3000", "number", "0").unwrap();
        put(&book, "B1", "formula", "=COUNTIF(A:A,0)").unwrap();
        assert_eq!(book.output("Data", 1, 2), Value::F64(1.0));
    }

    #[test]
    fn a_cell_takes_the_format_of_its_formula() {
        let look = |book: &LiveWorkbook, format| book.taken(format, &[(0, (1, 1, 1, 1)), (0, (2, 1, 2, 1))]).map(|t| t.map(|(look, _)| look));
        let book = book();
        put(&book, "A1", "date", "2024-03-05").unwrap();
        put(&book, "A2", "currency", "2.5").unwrap();
        assert_eq!(look(&book, Format::Of(0)), Ok(Some(Look::Date)));
        assert_eq!(look(&book, Format::First(&Format::Of(1), &Format::Of(0))), Ok(Some(Look::Currency)));
        assert_eq!(look(&book, Format::First(&Format::Of(0), &Format::Date)), Err(()));
        assert_eq!(look(&book, Format::First(&Format::Of(0), &Format::General)), Err(()));
        assert_eq!(look(&book, Format::Any), Ok(None));
    }
}
