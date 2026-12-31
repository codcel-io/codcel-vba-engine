//! `SUBTOTAL` and `AGGREGATE` in formulas once a macro has hidden or shown rows. The calculations
//! are made with the rows that were hidden when the workbook was saved, so a formula that is one
//! of these and nothing else is worked out here instead. One with more in it stops the macro.

use super::calculation::{Calculation, Key};
use super::moves::{areas, failed};
use super::{Area, LiveWorkbook, MOST_CELLS};
use crate::boundary::{from_value, to_cell_value};
use crate::error::{VbaError, VbaResult, ENDED};
use crate::range::column_letters;
use crate::variant::{Object, Range, Variant, Worksheet};
use codcel_calculation_engine::value::Value;
use std::collections::HashSet;
use std::ops::RangeInclusive;

const NAMES: [&str; 2] = ["SUBTOTAL(", "AGGREGATE("];

/// The rows a macro has hidden or shown since the workbook was saved.
#[derive(Debug, Clone, Copy, PartialEq, PartialOrd)]
enum Since {
    /// They are as saved.
    Same,
    /// Only by hand, which `SUBTOTAL(9, …)` doesn't mind.
    ByHand,
    ByFilter,
}

/// The text with its case folded, and blanks for what is between quotes.
fn plain(text: &str) -> String {
    let (mut quote, mut depth, mut escaped) = (None, 0, false);
    let hide = |c: char| {
        // In `[Net '[x']]` the `'` comes before a character of the name.
        if quote.is_none() && depth > 0 && (escaped || c == '\'') {
            escaped = !escaped;
            return " ".repeat(c.len_utf8());
        }
        if quote.is_none() {
            depth += i32::from(c == '[') - i32::from(c == ']');
        }
        let inside = quote.is_some();
        match quote {
            Some(q) if q == c => quote = None,
            None if c == '"' || c == '\'' => quote = Some(c),
            _ => {}
        }
        if inside || quote.is_some() { " ".repeat(c.len_utf8()) } else { c.to_ascii_uppercase().to_string() }
    };
    text.chars().map(hide).collect()
}

fn is_total(text: &str) -> bool {
    let plain = plain(text);
    NAMES.iter().any(|name| plain.contains(name))
}

/// Functions that give the error they are given.
const PASS_ON: [&str; 27] = [
    "", "SUM", "ROUND", "ROUNDUP", "ROUNDDOWN", "ABS", "INT", "MAX", "MIN", "PRODUCT", "AVERAGE", "SQRT", "MOD", "TEXT", "LEFT", "RIGHT", "MID", "LEN", "TRIM", "UPPER",
    "LOWER", "PROPER", "VALUE", "YEAR", "MONTH", "DAY", "DATE",
];

/// Whether a formula with an error in one of its references is that error whatever the rest is.
pub(super) fn passes_errors_on(text: &str) -> bool {
    let plain = plain(text);
    let word = |at: usize| plain[..at].rsplit(|c: char| !c.is_alphanumeric() && c != '.').next().unwrap_or_default();
    plain.match_indices('(').all(|(at, _)| PASS_ON.contains(&word(at)))
}

/// The arguments of `SUBTOTAL(…)`, when the formula is that and nothing else.
fn arguments(text: &str) -> Option<(&'static str, Vec<&str>)> {
    let text = text.trim();
    let plain = plain(text);
    let name = NAMES.iter().find(|name| plain.starts_with(*name))?;
    let (mut depth, mut start, mut found) = (0, name.len(), Vec::new());
    for (i, c) in plain.char_indices().skip(name.len()) {
        match c {
            '(' | '[' | '{' => depth += 1,
            ')' if depth == 0 => {
                found.push(text[start..i].trim());
                let name = if *name == NAMES[0] { "subtotal" } else { "aggregate" };
                return (i + 1 == text.len()).then_some((name, found));
            }
            ')' | ']' | '}' => depth -= 1,
            ',' if depth == 0 => {
                found.push(text[start..i].trim());
                start = i + 1;
            }
            _ => {}
        }
    }
    None
}

/// Whether every one of these in the formula is a `SUBTOTAL` that counts rows hidden by hand.
fn counts_hidden(text: &str) -> bool {
    let plain = plain(text);
    let number = |rest: &str| rest.split(',').next().and_then(|n| n.trim().parse::<i32>().ok());
    !plain.contains(NAMES[1]) && plain.split(NAMES[0]).skip(1).all(|rest| matches!(number(rest), Some(1..=11)))
}

impl LiveWorkbook {
    /// Whether a total that leaves out the rows hidden by hand has cells of a sheet.
    pub(super) fn leaves_out_hidden(&self, sheet: usize) -> bool {
        let is_of = |own: usize, text: &str| {
            let cells = super::references::references(text).cells;
            cells.iter().any(|(on, _)| on.as_ref().map_or(Some(own), |on| self.position(on)) == Some(sheet))
        };
        self.formula_texts().iter().any(|(own, _, text)| is_total(text) && !counts_hidden(text) && is_of(*own, text))
    }

    fn rows_since(&self) -> Since {
        let state = self.state();
        let since = |cells: &super::Cells| match cells.hidden.as_ref().map(|hidden| (hidden.is_as_saved(), hidden.was_filtered() || hidden.has_criteria())) {
            None | Some((true, _)) => Since::Same,
            Some((false, false)) => Since::ByHand,
            Some((false, true)) => Since::ByFilter,
        };
        state.sheets.iter().map(since).fold(Since::Same, |most, since| if since > most { since } else { most })
    }

    /// The formula of a cell, if it has a `SUBTOTAL` or an `AGGREGATE`.
    pub(super) fn total(&self, key: Key) -> Option<String> {
        if !self.state().sheets[key.0].formulas.contains(&key.1) {
            return None;
        }
        if let Some(new) = self.new_in(key) {
            return Some(self.new_text(&new, key.1, false)).filter(|text| is_total(text));
        }
        let saved = self.saved_totals.get_or_init(|| {
            let cells = self.facts.formula_cells().filter(|(_, _, text)| is_total(text));
            cells.filter_map(|(sheet, at, _)| Some((self.saved_position(sheet)?, at))).collect::<HashSet<Key>>()
        });
        if !saved.contains(&key) {
            return None;
        }
        self.facts.formula_text(self.sheets[key.0].name, key.1 .0, key.1 .1).map(|text| text.trim_start_matches('=').to_string())
    }

    /// The formula of a cell whose calculation has other rows hidden than there are.
    pub(super) fn total_since(&self, key: Key) -> Option<String> {
        let is_new = self.new_in(key).is_some();
        let since = if is_new { Since::ByFilter } else { self.rows_since() };
        if since == Since::Same {
            return None;
        }
        let text = self.total(key)?;
        // Of a new one the calculation knows no hidden rows and no totals.
        let same = if is_new { arguments(&text).is_none() && !self.hides_any_row() } else { since == Since::ByHand && counts_hidden(&text) };
        (!same).then_some(text)
    }

    fn hides_any_row(&self) -> bool {
        (0..self.sheets.len()).any(|sheet| self.has_hidden_rows(sheet, (1, 1, super::moves::LAST_ROW, 1)))
    }

    /// The sheet and address of the cells of `Rates[Price]`, or of a name, in a formula in the cell `at`.
    fn cells_named(&self, text: &str, (on, at): Key) -> Option<(String, String)> {
        let names = self.names();
        let (word, inside) = text.split_once('[').map_or((text, ""), |(word, rest)| (word, rest.strip_suffix(']').unwrap_or(rest)));
        if let Some(own) = names.tables.iter().find(|own| own.table.name.eq_ignore_ascii_case(word)) {
            let (rows, columns) = own.table.part(inside)?;
            let (first, last) = rows.unwrap_or((at.0, at.0));
            return Some((own.table.sheet.clone(), super::cut::place_of((first, columns.0, last, columns.1))));
        }
        let own = names.cells_from(on, &text.to_lowercase())?;
        Some((self.tab(own.sheet).to_string(), super::cut::place_of(own.area)))
    }

    /// The formula cells whose calculation has other rows hidden than there are.
    pub(super) fn totals_since(&self) -> Vec<Key> {
        if self.rows_since() == Since::Same {
            return Vec::new();
        }
        let cells = self.facts.formula_cells().filter(|(_, _, text)| is_total(text));
        let keys: Vec<Key> = cells.filter_map(|(sheet, at, _)| Some((self.saved_position(sheet)?, at))).collect();
        keys.into_iter().filter(|key| self.total_since(*key).is_some()).collect()
    }
}

impl Calculation {
    /// The value of a formula that is one `SUBTOTAL` or `AGGREGATE`, by the rows hidden now.
    pub(super) fn of_total(&self, book: &LiveWorkbook, key: Key, text: &str) -> VbaResult<Value> {
        let stop = |why: &str| {
            let place = format!("{}!{}{}", book.tab(key.0), column_letters(key.1 .1), key.1 .0);
            book.state().stopped.get_or_insert(failed(&format!("Codcel can't calculate {place} with the rows the macro has hidden or shown: {why}")));
            VbaError::new(ENDED)
        };
        if self.is_of_last() {
            return Err(stop("calculation is manual"));
        }
        let (name, given) = arguments(text).ok_or_else(|| stop("SUBTOTAL or AGGREGATE is only a part of its formula"))?;
        let number = |i: usize| given.get(i).and_then(|text| text.parse::<i32>().ok());
        let refused = || stop("its function number or options aren't written as numbers");
        let function = number(0).ok_or_else(refused)?;
        // Whether hidden rows are left out, only those of a filter, and the other totals.
        let (hidden, filtered, totals, ranges): (bool, bool, bool, RangeInclusive<usize>) = if name == "subtotal" {
            (matches!(function, 101..=111), matches!(function, 1..=11), true, 1..=given.len() - 1)
        } else {
            let option = number(1).ok_or_else(refused)?;
            (matches!(option, 1 | 3 | 5 | 7), false, matches!(option, 0..=3), 2..=if function >= 14 { 2 } else { given.len() - 1 })
        };
        let sheet = book.sheet_at(key.0).ok_or_else(|| stop("the macro has ended"))?;
        let mut args = Vec::with_capacity(given.len());
        for (i, text) in given.iter().enumerate() {
            if !ranges.contains(&i) {
                let number = text.parse::<f64>().map_err(|_| stop("one of its arguments isn't written as a number"))?;
                args.push(Variant::Double(number));
                continue;
            }
            // The cells of a table or a name are those it has now.
            let named = book.cells_named(text, key);
            // A cell of another sheet is asked of that sheet.
            let (name, cells) = match (&named, text.rsplit_once('!')) {
                (Some((sheet, cells)), _) => (Some(sheet.clone()), cells.as_str()),
                (None, Some((name, cells))) => (Some(name.trim_matches('\'').replace("''", "'")), cells),
                (None, None) => (None, *text),
            };
            let of = name.map_or_else(|| Some(sheet.clone()), |name| book.sheet(&name)).ok_or_else(|| stop("one of its sheets isn't known"))?;
            let of = Variant::Object(Object::Worksheet(Worksheet { sheet: of }));
            let Ok(Variant::Object(Object::Range(range))) = crate::range::sheet_range(&of, &Variant::from(cells), None) else {
                return Err(stop("one of its arguments isn't a range of cells"));
            };
            let on = range.sheet.as_ref().and_then(|sheet| book.position(sheet.name())).ok_or_else(|| stop("one of its sheets isn't known"))?;
            let mut cells = Vec::new();
            for area in areas(&range)? {
                self.counted(book, (on, area), (hidden, filtered, totals), &mut cells).map_err(|e| if e.number == ENDED { e } else { stop(&e.description) })?;
            }
            args.push(Variant::Object(Object::Range(Range::new(vec![cells]))));
        }
        Ok(match crate::worksheet::evaluate(name, &args)? {
            Ok(value) => to_cell_value(&value),
            Err(error) => Value::Error(error),
        })
    }

    /// The values of the cells of an area that are counted.
    fn counted(&self, book: &LiveWorkbook, (sheet, area): (usize, Area), (hidden, filtered, totals): (bool, bool, bool), cells: &mut Vec<Variant>) -> VbaResult<()> {
        let last = book.last(sheet);
        let (bottom, right) = (area.2.min(last.0), area.3.min(last.1));
        if area.0 > bottom || area.1 > right {
            return Ok(());
        }
        if u64::from(bottom - area.0 + 1) * u64::from(right - area.1 + 1) > MOST_CELLS {
            return Err(failed("it has too many cells"));
        }
        for row in area.0..=bottom {
            if (hidden || filtered) && book.hidden(sheet, |of| (hidden || of.has_criteria()) && of.rows.contains(row)) {
                continue;
            }
            for column in area.1..=right {
                let key = (sheet, (row, column));
                if !(totals && book.total(key).is_some()) {
                    cells.push(from_value(&self.value_of(key)?));
                }
            }
        }
        Ok(())
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_total_is_read_from_its_formula() {
        assert_eq!(arguments("SUBTOTAL(9,B2:B10)"), Some(("subtotal", vec!["9", "B2:B10"])));
        assert_eq!(arguments("SUBTOTAL(9,Sales[Net '[x']])"), Some(("subtotal", vec!["9", "Sales[Net '[x']]"])));
        assert_eq!(arguments("SUBTOTAL(9,Sales[It''s],'a[b'!B2)"), Some(("subtotal", vec!["9", "Sales[It''s]", "'a[b'!B2"])));
        assert_eq!(arguments("aggregate(14, 5, 'A, b)'!B2:B10, 2)"), Some(("aggregate", vec!["14", "5", "'A, b)'!B2:B10", "2"])));
        assert_eq!(arguments("SUBTOTAL(109,Table1[Net, (all)])"), Some(("subtotal", vec!["109", "Table1[Net, (all)]"])));
        assert_eq!(arguments("SUBTOTAL(9,B2:B10)*2"), None);
        assert_eq!(arguments("SUM(SUBTOTAL(9,B2:B10))"), None);
        assert!(is_total("1+subtotal(9,A1)") && !is_total("A1&\"SUBTOTAL(9,A1)\""));
        assert!(counts_hidden("SUBTOTAL(9,A1:A3)/SUBTOTAL(3,A1:A3)") && !counts_hidden("SUBTOTAL(9,A1)+SUBTOTAL(109,A1)") && !counts_hidden("SUBTOTAL(A1,A2)"));
    }
}
