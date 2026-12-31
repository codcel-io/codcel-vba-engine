//! `Evaluate(text)` and `[text]` in a macro: cells, or the value of a formula that is in the code.

use super::formulas::NewFormula;
use super::moves::{areas, failed, LAST_COLUMN, LAST_ROW};
use super::{column_letters, LiveSheet};
use crate::boundary::from_value;
use crate::error::VbaResult;
use crate::range::{self, application_error};
use crate::variant::{Object, Variant, Worksheet};
use codcel_calculation_engine::value::Value;
use std::sync::Arc;

/// The most characters of a text that Excel evaluates.
const LONGEST: usize = 255;
/// `CVErr(xlErrValue)`, `CVErr(xlErrRef)` and `CVErr(xlErrName)`.
const VALUE: i32 = 2015;
const REF: i32 = 2023;
const NAME: i32 = 2029;

/// Whether `text` can only be cells or a name: `B2:C9`, `Data!B2`, `Rates[Price]`.
fn is_of_cells(text: &str) -> bool {
    let is_value = text.parse::<f64>().is_ok() || ["true", "false"].iter().any(|word| text.eq_ignore_ascii_case(word));
    // A sheet's name can have any character.
    let after = if text.starts_with('\'') { text.rsplit_once('!').map_or(text, |(_, after)| after) } else { text };
    !text.is_empty() && !is_value && !after.contains(['(', '*', '+', '-', '/', '&', '=', '<', '>', '^', '{', '"', '%', '#', ','])
}

/// The arguments of `INDEX(C2:C9,…)`, when the first is cells and nothing comes after it.
fn index_parts(text: &str) -> Option<Vec<&str>> {
    parts_of(text, "index(")
}

/// The arguments of a function whose name and bracket are `start`, as [`index_parts`].
fn parts_of<'t>(text: &'t str, start: &str) -> Option<Vec<&'t str>> {
    let inside = text.get(..start.len()).filter(|name| name.eq_ignore_ascii_case(start)).and(text.get(start.len()..))?;
    let (mut parts, mut depth, mut quote, mut from) = (Vec::new(), 0, None, 0);
    for (at, c) in inside.char_indices() {
        match (quote, c) {
            (Some(open), _) if open == c => quote = None,
            (Some(_), _) => {}
            (None, '"' | '\'') => quote = Some(c),
            (None, '(' | '[' | '{') => depth += 1,
            (None, ')') if depth == 0 => {
                parts.push(inside[from..at].trim());
                return (at + 1 == inside.len() && is_of_cells(parts[0])).then_some(parts);
            }
            (None, ')' | ']' | '}') => depth -= 1,
            (None, ',') if depth == 0 => {
                parts.push(inside[from..at].trim());
                from = at + 1;
            }
            _ => {}
        }
    }
    None
}

/// `target.Range("Rolling")` in a macro, a name whose cells the formula `refers_to` gives: the cells it has now, of any
/// sheet where `is_any`.
pub fn cells_of_name(target: &Variant, is_any: bool, name: &str, refers_to: &str) -> VbaResult<Variant> {
    let Variant::Object(Object::Worksheet(sheet)) = target else {
        return Err(failed("Codcel can't read a name whose cells a formula gives from a range or another object"));
    };
    let Some(live) = sheet.sheet.live().filter(|live| !live.is_calculating()) else {
        return Err(failed("Codcel can't tell which cells a name with a formula has while a formula is calculated"));
    };
    let found = live.cells_of_name(name, refers_to)?;
    // Without cells there, Excel has no such range.
    match &found {
        Variant::Object(Object::Range(range)) if is_any || range.sheet.as_ref().is_none_or(|on| on.key() == sheet.sheet.key()) => Ok(found),
        _ if is_any => Err(range::no_range_of("_Global")),
        _ => Err(range::no_range(target)),
    }
}

/// The two sides of `Data!$A$1:INDEX(…)`, or all of the text.
fn sides(text: &str) -> (&str, Option<&str>) {
    let (mut depth, mut quote) = (0, None);
    for (at, c) in text.char_indices() {
        match (quote, c) {
            (Some(open), _) if open == c => quote = None,
            (Some(_), _) => {}
            (None, '"' | '\'') => quote = Some(c),
            (None, '(') => depth += 1,
            (None, ')') => depth -= 1,
            (None, ':') if depth == 0 => return (text[..at].trim(), Some(text[at + 1..].trim())),
            _ => {}
        }
    }
    (text, None)
}

impl LiveSheet {
    fn cells_of_name(&self, name: &str, refers_to: &str) -> VbaResult<Variant> {
        // One a macro gave other cells.
        if let Some((sheet, area)) = self.name_now(name) {
            return range::area_of(&sheet, area);
        }
        if self.is_name_deleted(name) {
            return Err(application_error());
        }
        // Cells that move never change what it refers to: `LiveWorkbook::fixed` refuses those that would.
        let text = refers_to.trim().trim_start_matches('=').trim();
        let (first, last) = sides(text);
        let first = self.cells_given(first)?;
        let Some(last) = last else { return Ok(first) };
        let last = self.cells_given(last)?;
        let (Variant::Object(Object::Range(a)), Variant::Object(Object::Range(b))) = (&first, &last) else { return Ok(Variant::Error(REF)) };
        let (Some(sheet), [a], [b]) = (a.sheet.clone(), &areas(a)?[..], &areas(b)?[..]) else { return Ok(Variant::Error(REF)) };
        range::area_of(&sheet, (a.0.min(b.0), a.1.min(b.1), a.2.max(b.2), a.3.max(b.3)))
    }

    /// The value of a row, a column or a size in `INDEX(…)` or `OFFSET(…)`.
    fn argument(&self, text: &str) -> VbaResult<Variant> {
        if let Ok(number) = text.parse::<f64>() {
            return Ok(Variant::Double(number));
        }
        let value = self.evaluate(text)?;
        if matches!(value, Variant::Object(_)) { range::value(&value) } else { Ok(value) }
    }

    /// The cells of an address, `INDEX(…)` or `OFFSET(…)`, or an error value.
    fn cells_given(&self, text: &str) -> VbaResult<Variant> {
        if let Some(parts) = index_parts(text) {
            return self.index(text, &parts);
        }
        let Some(parts) = parts_of(text, "offset(") else { return self.cells_named(text) };
        let from = self.cells_named(parts[0])?;
        let Variant::Object(Object::Range(from)) = &from else { return Ok(from) };
        let (Some(sheet), [area]) = (from.sheet.clone(), &areas(from)?[..]) else { return Ok(Variant::Error(REF)) };
        let mut numbers = [0.0, 0.0, f64::from(area.2 - area.0 + 1), f64::from(area.3 - area.1 + 1)];
        for (number, part) in numbers.iter_mut().zip(&parts[1..]).filter(|(_, part)| !part.is_empty()) {
            let value = self.argument(part)?;
            match &value {
                Variant::Error(_) => return Ok(value),
                Variant::Array(_) => return Err(self.not_evaluated(text, "OFFSET has several rows or columns")),
                Variant::Empty => *number = 0.0,
                value => match crate::convert::c_dbl(value) {
                    Ok(given) => *number = given.trunc(),
                    Err(_) => return Ok(Variant::Error(VALUE)),
                },
            }
        }
        let [down, right, rows, columns] = numbers;
        // A size below 0 goes up or to the left.
        let line = |start: u32, by: f64, size: f64, last: u32| {
            let start = f64::from(start) + by;
            let (from, to) = if size < 0.0 { (start + size + 1.0, start) } else { (start, start + size - 1.0) };
            (size != 0.0 && from >= 1.0 && to <= f64::from(last)).then_some((from as u32, to as u32))
        };
        match (line(area.0, down, rows, LAST_ROW), line(area.1, right, columns, LAST_COLUMN)) {
            (Some((top, bottom)), Some((left, right))) => range::area_of(&sheet, (top, left, bottom, right)),
            _ => Ok(Variant::Error(REF)),
        }
    }

    /// `ws.Evaluate(text)`.
    pub(crate) fn evaluate(&self, text: &str) -> VbaResult<Variant> {
        // With its `=`.
        if text.encode_utf16().count() > LONGEST {
            return Ok(Variant::Error(VALUE));
        }
        let text = text.trim();
        let text = text.strip_prefix('=').unwrap_or(text).trim();
        let book = &self.book;
        let new = book.known_evaluated(&crate::cells::relative(text, 1, 1), self.at);
        if is_of_cells(text) {
            let found = self.cells_named(text)?;
            // A name can be of a value.
            if new.is_none() || found != Variant::Error(NAME) {
                let has_name = || book.workbook().names.iter().any(|(name, _)| name.eq_ignore_ascii_case(text));
                return if found == Variant::Error(NAME) && has_name() { Err(self.not_evaluated(text, "Codcel doesn't know what the name is")) } else { Ok(found) };
            }
        }
        if let Some(parts) = index_parts(text) {
            return self.index(text, &parts);
        }
        let Some(new) = new else {
            return Err(self.not_evaluated(text, "a macro can evaluate a text that Codcel finds by reading its code"));
        };
        if let Some(why) = book.why_not(&new, self.at, (1, 1)) {
            return Err(self.not_evaluated(text, &why));
        }
        Ok(match self.value_of(&new)? {
            Value::AreaValue(rows) => crate::worksheet_arrays::rows_of(rows.iter().map(|row| row.iter().map(value_in).collect()).collect()),
            Value::VecValue(_) => return Err(self.not_evaluated(text, "Codcel doesn't know the shape of what it gives")),
            value => value_in(&value),
        })
    }

    /// Stops the macro, whatever its `On Error`: Excel has no such error.
    fn not_evaluated(&self, text: &str, why: &str) -> crate::error::VbaError {
        self.book.stop(format!("Codcel can't evaluate {text}: {why}"))
    }

    fn value_of(&self, new: &Arc<NewFormula>) -> VbaResult<Value> {
        self.book.evaluated_now(self.at, new)
    }

    /// The cells `text` names, or the error value Excel gives.
    fn cells_named(&self, text: &str) -> VbaResult<Variant> {
        let (on, text) = match text.rsplit_once('!') {
            None => (self.at, text),
            Some((name, rest)) => {
                let name = name.strip_prefix('\'').and_then(|name| name.strip_suffix('\'')).map_or(name.to_string(), |name| name.replace("''", "'"));
                let Some(on) = self.book.position(&name) else { return Ok(Variant::Error(REF)) };
                (on, rest)
            }
        };
        let sheet = self.book.sheet_at(on).ok_or_else(|| failed("Application-defined or object-defined error"))?;
        let sheet = Variant::Object(Object::Worksheet(Worksheet { sheet }));
        crate::facts::range_or_error(range::sheet_range(&sheet, &text.into(), None))
    }

    /// `INDEX(cells, row, column)`, which gives a cell, a row or a column of them.
    fn index(&self, text: &str, parts: &[&str]) -> VbaResult<Variant> {
        let cells = self.cells_named(parts[0])?;
        let Variant::Object(Object::Range(found)) = &cells else { return Ok(cells) };
        let (origin, (rows, columns)) = (found.origin, (found.rows(), found.columns()));
        let (Some((top, left)), true, 2..=3) = (origin, found.more.is_empty(), parts.len()) else {
            return Err(self.not_evaluated(text, "Codcel can't read this use of INDEX"));
        };
        let mut wanted = Vec::new();
        for part in &parts[1..] {
            let value = if part.is_empty() { Variant::Double(0.0) } else { self.argument(part)? };
            match value {
                Variant::Error(_) => return Ok(value),
                Variant::Array(_) => return Err(self.not_evaluated(text, "INDEX has several rows or columns")),
                Variant::Empty => wanted.push(0.0),
                value => match crate::convert::c_dbl(&value) {
                    Ok(number) => wanted.push(number.trunc()),
                    _ => return Ok(Variant::Error(VALUE)),
                },
            }
        }
        // The one number for a row of cells is the column's.
        let (row, column) = match wanted[..] {
            [at] if rows == 1 => (1.0, at),
            [row] => (row, if columns == 1 { 1.0 } else { 0.0 }),
            _ => (wanted[0], wanted[1]),
        };
        if row < 0.0 || column < 0.0 {
            return Ok(Variant::Error(VALUE));
        }
        if row > rows as f64 || column > columns as f64 {
            return Ok(Variant::Error(REF));
        }
        let line = |at: f64, first: u32, count: usize| if at == 0.0 { (first, first + count as u32 - 1) } else { (first + at as u32 - 1, first + at as u32 - 1) };
        let ((first, last), (from, to)) = (line(row, top, rows), line(column, left, columns));
        let address = match () {
            () if (first, last) == (1, LAST_ROW) => format!("{}:{}", column_letters(from), column_letters(to)),
            () if (from, to) == (1, LAST_COLUMN) => format!("{first}:{last}"),
            () => format!("{}{first}:{}{last}", column_letters(from), column_letters(to)),
        };
        let sheet = found.sheet.clone().ok_or_else(|| failed("Application-defined or object-defined error"))?;
        range::sheet_range(&Variant::Object(Object::Worksheet(Worksheet { sheet })), &address.as_str().into(), None)
    }
}

/// A value of a formula, which has no dates and no blanks.
fn value_in(value: &Value) -> Variant {
    match from_value(value) {
        Variant::Empty => Variant::Double(0.0),
        Variant::Date(date) => Variant::Double(date),
        value => value,
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn index_of_cells_is_taken_apart() {
        assert_eq!(index_parts("INDEX(C2:C9,MATCH(1,(A2:A9=\"a,)\")*(B2:B9=3),0))"), Some(vec!["C2:C9", "MATCH(1,(A2:A9=\"a,)\")*(B2:B9=3),0)"]));
        assert_eq!(index_parts("index('My, own'!A1:C9,,2)"), Some(vec!["'My, own'!A1:C9", "", "2"]));
        assert_eq!(sides("Data!$A$1:INDEX(Data!$A:$A,COUNTA(Data!$A:$A))"), ("Data!$A$1", Some("INDEX(Data!$A:$A,COUNTA(Data!$A:$A))")));
        assert_eq!(sides("OFFSET('a:b'!$A:$A,0,1)"), ("OFFSET('a:b'!$A:$A,0,1)", None));
        assert_eq!(index_parts("INDEX(C2:C9*2,3)"), None);
        assert_eq!(index_parts("INDEX(C2:C9,3)+1"), None);
        assert!(is_of_cells("Rates[Net price]") && is_of_cells("2:5") && !is_of_cells("3") && !is_of_cells("TRUE") && !is_of_cells("A1+1"));
    }
}
