//! `Evaluate(text)` and `[text]` in a macro: cells, or the value of a formula that is in the code.

use super::formulas::NewFormula;
use super::moves::{failed, LAST_COLUMN, LAST_ROW};
use super::{column_letters, LiveSheet};
use crate::boundary::from_value;
use crate::error::VbaResult;
use crate::range;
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
    let inside = text.get(..6).filter(|start| start.eq_ignore_ascii_case("index(")).and(text.get(6..))?;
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

impl LiveSheet {
    /// `ws.Evaluate(text)`.
    pub(crate) fn evaluate(&self, text: &str) -> VbaResult<Variant> {
        // With its `=`.
        if text.encode_utf16().count() > LONGEST {
            return Ok(Variant::Error(VALUE));
        }
        let text = text.trim();
        let text = text.strip_prefix('=').unwrap_or(text).trim();
        let book = &self.book;
        let new = book.known_evaluated(&crate::cells::relative(text, 1, 1));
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
            let value = if part.is_empty() { Variant::Double(0.0) } else { self.evaluate(part)? };
            let value = if matches!(value, Variant::Object(_)) { range::value(&value)? } else { value };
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
        assert_eq!(index_parts("INDEX(C2:C9*2,3)"), None);
        assert_eq!(index_parts("INDEX(C2:C9,3)+1"), None);
        assert!(is_of_cells("Rates[Net price]") && is_of_cells("2:5") && !is_of_cells("3") && !is_of_cells("TRUE") && !is_of_cells("A1+1"));
    }
}
