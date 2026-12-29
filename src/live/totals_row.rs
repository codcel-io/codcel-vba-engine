//! The row of totals of a table: `ShowTotals` and `TotalsCalculation`. A row that is hidden keeps what it had, and one
//! that was never there gets `Total` and the total of the last column. What Excel does is in
//! `codcel-tests/vba/macros/macro-table-totals.bas`.

use super::columns::refused;
use super::events::Event;
use super::making::protected;
use super::moves::{same_formula, Content, Put, LAST_ROW};
use super::shift::Shift;
use super::sorting::formula_text;
use super::tables::LiveTable;
use super::{Area, LiveSheet, Look, Place};
use crate::error::{VbaError, VbaResult, INVALID_CALL};
use crate::tables::each_table;
use crate::variant::Variant;
use std::cell::Cell;
use std::collections::HashMap;

/// The first number of `SUBTOTAL` for each `XlTotalsCalculation`, from `xlTotalsCalculationSum` on.
const FUNCTIONS: [u32; 8] = [109, 101, 103, 102, 105, 104, 107, 110];
const NONE: i32 = 0;
const SUM: i32 = 1;
const COUNT: i32 = 3;
const COUNT_NUMBERS: i32 = 4;
const CUSTOM: i32 = 9;

/// What a column has in the row of totals.
#[derive(Debug, Clone, PartialEq)]
enum Total {
    Label(String),
    /// An `XlTotalsCalculation`.
    Of(i32),
    /// A formula of its own.
    Other,
}

/// What a table's row of totals has while it isn't shown.
#[derive(Debug, Clone, PartialEq, Default)]
pub(super) struct Kept {
    /// By the number of the column.
    totals: HashMap<u32, Total>,
    /// It has been there.
    was_shown: bool,
    /// The workbook was saved with a row that is hidden now, or an earlier run hid it: Codcel doesn't know what it had.
    pub(super) is_unknown: bool,
}

/// `SUBTOTAL(109,Sales[Units])`, as the file has it.
fn formula(table: &LiveTable, column: usize, calculation: i32) -> Option<String> {
    let function = FUNCTIONS.get(usize::try_from(calculation - 1).ok()?)?;
    let name = crate::tables::escaped(&table.table.columns[column]);
    Some(format!("SUBTOTAL({function},{}[{name}])", table.table.name))
}

impl LiveSheet {
    /// The table of this number to change the totals of, and which it is.
    fn table_to_total(&self, id: u32) -> VbaResult<(usize, LiveTable)> {
        self.check_columns_change()?;
        let found = self.table_by(id)?;
        Ok(found)
    }

    /// What a column has in the row of totals that is shown.
    fn total_in(&self, table: &LiveTable, column: usize) -> VbaResult<Option<Total>> {
        let at = (table.table.area.2, table.table.area.1 + column as u32);
        if let Some(text) = self.book.formula_in((self.at, at)) {
            let is_it = |calculation: &i32| formula(table, column, *calculation).is_some_and(|own| same_formula(&formula_text(&own, false, at), &text));
            return Ok(Some((SUM..CUSTOM).find(is_it).map_or(Total::Other, Total::Of)));
        }
        Ok(self.book.heading_in(table, at)?.map(Total::Label))
    }

    /// `ListColumn.TotalsCalculation`.
    pub(crate) fn totals_calculation(&self, table: u32, column: u32) -> VbaResult<i32> {
        let (_, table) = self.table_by(table)?;
        let at = table.column_at(column)?;
        let total = if table.table.totals {
            self.total_in(&table, at)?
        } else if table.kept.is_unknown {
            return Err(unknown(&table));
        } else {
            table.kept.totals.get(&column).cloned()
        };
        Ok(match total {
            Some(Total::Of(calculation)) => calculation,
            Some(Total::Other) => CUSTOM,
            Some(Total::Label(_)) | None => NONE,
        })
    }

    /// `ListColumn.TotalsCalculation = xlTotalsCalculationSum`: kept for later when the row isn't shown.
    pub(crate) fn set_totals_calculation(&self, table: u32, column: u32, value: &Variant) -> VbaResult<()> {
        let (which, table) = self.table_to_total(table)?;
        if self.book.is_protected(self.at) {
            return Err(protected(1004));
        }
        let calculation = crate::convert::c_lng(value)?;
        if !(NONE..=CUSTOM).contains(&calculation) {
            return Err(VbaError::new(INVALID_CALL));
        }
        if calculation == CUSTOM {
            return Err(refused("give a total xlTotalsCalculationCustom: write its formula in the cell"));
        }
        let at = table.column_at(column)?;
        if !table.table.totals {
            self.book.change_table(which, |table| {
                table.kept.totals.insert(column, Total::Of(calculation));
            });
            return Ok(());
        }
        let is_same = match self.total_in(&table, at)? {
            Some(Total::Of(own)) => own == calculation,
            None => calculation == NONE,
            _ => false,
        };
        if is_same {
            return Ok(());
        }
        self.book.state().copied = None;
        let cell = (table.table.area.2, table.table.area.1 + at as u32);
        let total = Total::Of(calculation);
        self.book.put(self.at, vec![Put { at: cell, content: Some(content(&table, at, &total, cell)?), look: None }])?;
        self.format_total(&table, cell, &total);
        self.book.raise(Event::Change, self.at, &[(cell.0, cell.1, cell.0, cell.1)])
    }

    /// `ListObject.ShowTotals = True`.
    pub(crate) fn set_show_totals(&self, id: u32, show: bool) -> VbaResult<()> {
        let (which, table) = self.table_to_total(id)?;
        if table.table.totals == show {
            return Ok(());
        }
        if self.book.is_protected(self.at) {
            // Excel raises the event of the row it then leaves, twice.
            let area = table.table.area;
            for _ in 0..if show { 0 } else { 2 } {
                self.book.raise(Event::Change, self.at, &[(area.2, area.1, area.2, area.3)])?;
            }
            return Err(protected(1004));
        }
        self.book.state().copied = None;
        if show { self.add_totals(which, table) } else { self.remove_totals(which, table) }
    }

    fn add_totals(&self, which: usize, table: LiveTable) -> VbaResult<()> {
        let area = table.table.area;
        if table.kept.is_unknown {
            return Err(unknown(&table));
        }
        if !table.table.headings || area.2 >= LAST_ROW {
            return Err(refused(&format!("show the totals of the table {}, which has no headings or is at the end of the sheet", table.table.name)));
        }
        let mut kept = table.kept.totals.clone();
        if !table.kept.was_shown {
            if let (Some(first), Some(last)) = (table.ids.first(), table.ids.last()) {
                kept.entry(*first).or_insert_with(|| Total::Label("Total".to_string()));
                kept.insert(*last, Total::Of(self.first_total(&table)?));
            }
        }
        if kept.values().any(|total| *total == Total::Other) {
            return Err(refused(&format!("show the totals of the table {} again, which had a formula of their own", table.table.name)));
        }
        let row = area.2 + 1;
        let cells = (row, area.1, row, area.3);
        // Excel moves the cells below, also when they are blank.
        self.book.shift(Shift::new(self.at, cells, true, true, false))?;
        let shown = || {
            let mut now = self.book.names().tables[which].clone();
            (now.table.area.2, now.table.totals, now.kept.was_shown) = (row, true, true);
            self.with_other_rows(which, &now, "show the totals of")?;
            let mut puts = Vec::new();
            for (at, id) in now.ids.iter().enumerate() {
                let cell = (row, area.1 + at as u32);
                let content = kept.get(id).map(|total| content(&now, at, total, cell)).transpose()?;
                puts.extend(content.filter(|content| *content != Content::Value(Variant::Empty)).map(|content| Put { at: cell, content: Some(content), look: None }));
            }
            let written: Vec<Area> = puts.iter().map(|put| (put.at.0, put.at.1, put.at.0, put.at.1)).collect();
            self.book.put(self.at, puts)?;
            for (at, id) in now.ids.iter().enumerate() {
                self.format_total(&now, (row, area.1 + at as u32), kept.get(id).unwrap_or(&Total::Of(NONE)));
            }
            Ok(written)
        };
        let written = shown().map_err(|error: VbaError| self.book.stop_table(&error.description))?;
        [cells].into_iter().chain(written).try_for_each(|cells| self.book.raise(Event::Change, self.at, &[cells]))
    }

    fn remove_totals(&self, which: usize, table: LiveTable) -> VbaResult<()> {
        let area = table.table.area;
        let row = (area.2, area.1, area.2, area.3);
        let has = |text: &str| {
            let found = Cell::new(false);
            each_table(text, |name, inside| {
                let is_it = name.is_empty() || name.eq_ignore_ascii_case(&table.table.name);
                found.set(found.get() || (is_it && inside.is_some_and(|inside| inside.to_lowercase().contains("#totals"))));
                None
            });
            found.get()
        };
        if let Some((on, at, _)) = self.book.formula_texts().into_iter().find(|(.., text)| has(text)) {
            let cell = format!("{}!{}{}", self.book.tab(on), crate::range::column_letters(at.1), at.0);
            return Err(refused(&format!("hide the totals of the table {}: the formula in {cell} would have #REF!", table.table.name)));
        }
        let mut kept = HashMap::new();
        for (at, id) in table.ids.iter().enumerate() {
            kept.extend(self.total_in(&table, at)?.map(|total| (*id, total)));
        }
        let hidden = || {
            let blank = |column: u32| Put { at: (area.2, column), content: Some(Content::Value(Variant::Empty)), look: None };
            self.book.put(self.at, (area.1..=area.3).map(blank).collect())?;
            let mut now = self.book.names().tables[which].clone();
            (now.table.area.2, now.table.totals) = (area.2 - 1, false);
            (now.kept.totals, now.kept.was_shown) = (kept, true);
            self.with_other_rows(which, &now, "hide the totals of")?;
            self.book.shift(Shift::new(self.at, row, true, false, false))
        };
        hidden().map_err(|error| self.book.stop_table(&error.description))?;
        self.book.raise(Event::Change, self.at, &[row])
    }

    /// Makes one of the tables what `now` is, with the formulas that have its name.
    fn with_other_rows(&self, which: usize, now: &LiveTable, what: &str) -> VbaResult<()> {
        let same = |on: usize, area: Area| Ok((on, area));
        self.book.with_tables(&same, &[(which, now)], |names| {
            let formulas = self.book.formulas_follow((what, &|_| false), &same, names)?;
            self.book.put_formulas(formulas)
        })
    }

    /// Gives a total the number format of its column, unless it counts.
    fn format_total(&self, table: &LiveTable, cell: Place, total: &Total) {
        let first = (table.body().0, cell.1);
        let is_of_column = matches!(total, Total::Of(calculation) if ![NONE, COUNT, COUNT_NUMBERS].contains(calculation));
        let look = if is_of_column { self.book.look(&mut self.book.state().sheets[self.at], self.at, first) } else { Look::General };
        let look = if look == Look::Text { Look::General } else { look };
        let own = self.book.look(&mut self.book.state().sheets[self.at], self.at, cell);
        let format = if look == Look::General { Some("General".to_string()) } else { self.format_of(first).filter(|format| Look::of(format) == look) };
        if own == look && format == self.format_of(cell) {
            return;
        }
        let area = (cell.0, cell.1, cell.0, cell.1);
        self.book.set_looks(self.at, area, look);
        if let Some(format) = format {
            self.book.note_format(self.at, area, &format);
        }
    }

    /// The total Excel gives the last column: a sum when all that is in it are numbers.
    fn first_total(&self, table: &LiveTable) -> VbaResult<i32> {
        let (body, last) = (table.body(), table.table.area.3);
        let rows = self.book.grid(self.at, (body.0, last, body.2, last))?;
        let mut used = rows.iter().flatten().filter(|value| **value != Variant::Empty).peekable();
        let is_sum = used.peek().is_some() && used.all(|value| matches!(value, Variant::Double(_) | Variant::Currency(_)));
        // Numbers that are shown as dates are none.
        let is_sum = is_sum && !(body.0..=body.2).any(|row| {
            let mut state = self.book.state();
            let cells = &mut state.sheets[self.at];
            cells.is_used((row, last)) && matches!(self.book.look(cells, self.at, (row, last)), Look::Date | Look::KeptDate | Look::Time)
        });
        Ok(if is_sum { SUM } else { COUNT })
    }
}

/// What a total is in its cell.
fn content(table: &LiveTable, column: usize, total: &Total, at: Place) -> VbaResult<Content> {
    Ok(match total {
        Total::Label(text) => Content::Value(Variant::from(text.as_str())),
        Total::Of(calculation) => match formula(table, column, *calculation) {
            Some(text) => Content::Formula(formula_text(&text, false, at), None),
            None => Content::Value(Variant::Empty),
        },
        Total::Other => return Err(refused("write a total again that had a formula of its own")),
    })
}

fn unknown(table: &LiveTable) -> VbaError {
    let name = &table.table.name;
    refused(&format!("tell which totals the table {name} had before its row of totals was hidden: save the workbook while it is shown"))
}
