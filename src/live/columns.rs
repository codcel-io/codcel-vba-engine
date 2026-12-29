//! Columns that tables get and lose, and their headings. `ListColumns.Add` and cells inserted in a table move the
//! cells after them; a value written just right of a table only makes it wider. Excel gives a new column a
//! heading, and a heading that is blank or taken another one, and changes the formulas that have the column's
//! name. What it does is in `codcel-tests/vba/macros/macro-table-columns.bas`.

use super::events::Event;
use super::moves::{failed, Content, Held, Put};
use super::shift::Shift;
use super::tables::{Calculated, LiveTable};
use super::{Area, LiveSheet, LiveWorkbook, Look, Place};
use crate::error::{VbaError, VbaResult, OBJECT_REQUIRED, SUBSCRIPT};
use crate::variant::Variant;
use std::collections::HashSet;

/// The most characters of a number that a cell shows as it is.
const SHOWN: usize = 10;

/// What a column's heading is made of.
#[derive(Debug, Clone, PartialEq)]
pub(super) enum Given {
    Text(String),
    /// Its heading was cleared.
    Cleared,
    /// It is new and has none.
    New,
}

/// The heading after `left`: `Q2` for `Q1`, and `Feb` for `Jan`. None when it isn't one of a series.
fn after(left: &str) -> Option<String> {
    let held = Held { content: Content::Value(Variant::from(left)), look: Look::General };
    let filled = super::series::extend(&[vec![held]], 0, 1, false).ok()?;
    match &filled.first()?.first()?.0 {
        Some(Content::Value(Variant::String(next))) => Some(next.to_string_lossy()).filter(|next| next != left),
        _ => None,
    }
}

/// The headings Excel makes of these: no two the same, and none blank.
pub(super) fn headings(given: &[Given]) -> Vec<String> {
    let texts: HashSet<String> = given.iter().filter_map(|given| if let Given::Text(text) = given { Some(text.to_lowercase()) } else { None }).collect();
    let mut found: Vec<String> = Vec::with_capacity(given.len());
    let mut used: HashSet<String> = HashSet::new();
    // The number that those Excel changes go on from, whatever their text.
    let mut next = 1;
    for given in given {
        let is_free = |text: &str| !used.contains(&text.to_lowercase()) && !texts.contains(&text.to_lowercase());
        let mut counted = |start: &str, least: u32| {
            let found = (next.max(least)..).map(|n| (n, format!("{start}{n}"))).find(|(_, text)| is_free(text)).unwrap_or_default();
            next = found.0 + 1;
            found.1
        };
        let numbered = |start: &str, first: u32| (first..).map(|n| format!("{start}{n}")).find(|text| is_free(text)).unwrap_or_default();
        let heading = match (given, found.last()) {
            (Given::Text(text), _) if !used.contains(&text.to_lowercase()) => text.clone(),
            (Given::Text(text), _) => counted(text, 2),
            (Given::New, Some(left)) => match after(left) {
                Some(next) if is_free(&next) => next,
                Some(_) => numbered(left, 2),
                None => numbered("Column", 1),
            },
            (Given::New | Given::Cleared, _) => counted("Column", 1),
        };
        used.insert(heading.to_lowercase());
        found.push(heading);
    }
    found
}

pub(super) fn refused(what: &str) -> VbaError {
    failed(&format!("Codcel can't {what}"))
}

impl LiveTable {
    /// The table with `count` new columns before the one at `at`, from 0, which get their headings.
    fn with_new_columns(&self, at: usize, count: usize) -> LiveTable {
        let mut now = self.clone();
        let mut given: Vec<Given> = self.table.columns.iter().cloned().map(Given::Text).collect();
        given.splice(at..at, vec![Given::New; count]);
        now.table.columns = headings(&given);
        now.columns.splice(at..at, vec![Calculated::None; count]);
        now.number_columns(at, count);
        now
    }

    fn number_columns(&mut self, at: usize, count: usize) {
        let next = self.ids.iter().max().map_or(0, |id| id + 1);
        self.ids.splice(at..at, next..next + count as u32);
    }

    pub(super) fn column_at(&self, id: u32) -> VbaResult<usize> {
        self.ids.iter().position(|own| *own == id).ok_or_else(|| VbaError::new(OBJECT_REQUIRED))
    }
}

/// A table whose columns a shift changes.
pub(super) struct Recolumned {
    pub(super) which: usize,
    pub(super) now: LiveTable,
    /// The columns of the sheet that are new, and the names of those deleted.
    new: Vec<u32>,
    gone: Vec<String>,
}

impl LiveWorkbook {
    /// The tables that get or lose columns by a shift that [`LiveWorkbook::shift_tables`] has checked.
    pub(super) fn recolumned(&self, shift: &Shift) -> VbaResult<Vec<Recolumned>> {
        let mut found = Vec::new();
        if shift.down {
            return Ok(found);
        }
        let (first, last) = shift.lines();
        let count = last - first + 1;
        for (which, table) in self.names().tables.iter().enumerate().filter(|(_, t)| t.on == shift.sheet) {
            let area = table.table.area;
            let band = shift.band();
            if band.0 > area.0 || band.1 < area.2 {
                continue;
            }
            let is_own = shift.adds == Some(area);
            if shift.is_insert() {
                if !is_own && !(area.1 < first && first <= area.3) {
                    continue;
                }
                let mut now = table.with_new_columns((first - area.1) as usize, count as usize);
                now.table.area.3 = area.3 + count;
                found.push(Recolumned { which, now, new: (first..=last).collect(), gone: Vec::new() });
                continue;
            }
            if last < area.1 || area.3 < first {
                continue;
            }
            let is_gone = |at: usize| (first..=last).contains(&(area.1 + at as u32));
            let mut now = table.clone();
            let mut keeps = (0..table.table.columns.len()).map(|at| !is_gone(at));
            now.table.columns.retain(|_| keeps.next().unwrap_or(true));
            let mut keeps = (0..table.columns.len()).map(|at| !is_gone(at));
            now.columns.retain(|_| keeps.next().unwrap_or(true));
            let mut keeps = (0..table.ids.len()).map(|at| !is_gone(at));
            now.ids.retain(|_| keeps.next().unwrap_or(true));
            now.table.area = shift.moved(area).ok_or_else(|| refused(&format!("delete all columns of the table {}", table.table.name)))?;
            let gone = table.table.columns.iter().enumerate().filter(|(at, _)| is_gone(*at)).map(|(_, name)| name.clone()).collect();
            found.push(Recolumned { which, now, new: Vec::new(), gone });
        }
        Ok(found)
    }

    /// An error for what doesn't follow the change of a table's columns: deleted ones that a formula names, which
    /// would get `#REF!`, and what isn't a formula in a cell.
    pub(super) fn check_recolumned(&self, change: &Recolumned, shift: &Shift) -> VbaResult<()> {
        let table = &change.now.table.name;
        self.check_columns(table, &change.gone)?;
        if change.gone.is_empty() {
            return Ok(());
        }
        for (on, at, text) in self.formula_texts() {
            let goes = on == shift.sheet && shift.moved((at.0, at.1, at.0, at.1)).is_none();
            if !goes && crate::tables::names_column(&text, table, &change.gone) {
                return Err(refused(&format!("delete a column of the table {table}: the formula in {}!{}{} would have #REF!", self.tab(on), crate::range::column_letters(at.1), at.0)));
            }
        }
        Ok(())
    }

    /// An error for a table whose columns can't change, as something else than a formula in a cell reads it or has
    /// the name of one of `others`, which gets another or goes.
    pub(super) fn check_columns(&self, table: &str, others: &[String]) -> VbaResult<()> {
        self.check_table(table, "change the columns of the table")?;
        let names = &self.workbook().names;
        match names.iter().find(|(_, text)| crate::tables::names_column(text, table, others)) {
            Some((name, _)) => Err(refused(&format!("change the columns of the table {table}: the name {name} refers to one of them"))),
            None => Ok(()),
        }
    }

    /// Puts the headings of new columns in their cells, and gives these.
    pub(super) fn put_headings(&self, changes: &[Recolumned]) -> VbaResult<Vec<Area>> {
        let mut cells = Vec::new();
        for change in changes {
            let (table, on) = (&change.now.table, change.now.on);
            let puts = change.new.iter().map(|column| {
                let text = &table.columns[(column - table.area.1) as usize];
                Put { at: (table.area.0, *column), content: Some(Content::Value(Variant::from(text.as_str()))), look: None }
            });
            self.put(on, puts.collect())?;
            cells.extend(change.new.iter().map(|column| (table.area.0, *column, table.area.0, *column)));
        }
        Ok(cells)
    }

    /// The text of a heading's cell; None when it is blank.
    pub(super) fn heading_in(&self, table: &LiveTable, at: Place) -> VbaResult<Option<String>> {
        let unknown = |what: &str| Err(refused(&format!("tell which text Excel makes of {what} in the table {}", table.table.name)));
        let (value, look, is_formula) = {
            let mut state = self.state();
            let cells = &mut state.sheets[table.on];
            let look = self.look(cells, table.on, at);
            (cells.values.get(&at).cloned().unwrap_or_default(), look, cells.formulas.contains(&at))
        };
        if is_formula {
            return unknown("a formula");
        }
        let text = |value: &Variant| Ok::<_, VbaError>(crate::convert::c_str(value)?.to_string_lossy());
        match &value {
            Variant::Empty => Ok(None),
            Variant::String(_) => match text(&value)? {
                text if text.is_empty() => Ok(None),
                text if text.encode_utf16().count() > 255 => unknown("so long a text"),
                text => Ok(Some(text)),
            },
            Variant::Boolean(_) => Ok(Some(text(&value)?.to_uppercase())),
            Variant::Error(_) | Variant::Date(_) => unknown("this value"),
            _ if !matches!(look, Look::General | Look::Text) => unknown("a number with a format"),
            _ => match text(&value)? {
                text if text.len() > SHOWN => unknown("so long a number"),
                text => Ok(Some(text)),
            },
        }
    }

    /// Once the headings in the columns `written` of the sheet, or cells just right of the table as far as the
    /// column `right`, have been written, `together` when each got a value of its own: the headings Excel makes of
    /// them, and the formulas with these names. Gives the cells of the headings that it changes itself.
    pub(super) fn headings_follow(&self, which: usize, written: (u32, u32), right: u32, together: bool) -> VbaResult<Vec<Area>> {
        let names = self.names();
        let table = &names.tables[which];
        let area = table.table.area;
        let more = right.saturating_sub(area.3);
        if more == 0 && !table.table.headings {
            return Ok(Vec::new());
        }
        if !table.table.headings {
            return Err(refused(&format!("add a column to the table {}, which has no headings", table.table.name)));
        }
        let cell = |column: u32| (area.0, column);
        let mut given = Vec::new();
        for (at, column) in (area.1..=right).enumerate() {
            let is_written = (written.0..=written.1).contains(&column);
            given.push(match table.table.columns.get(at) {
                Some(name) if !is_written => Given::Text(name.clone()),
                old => match self.heading_in(table, cell(column))? {
                    Some(text) => Given::Text(text),
                    None if old.is_some() && !(together && written.0 < written.1) => Given::Cleared,
                    None => Given::New,
                },
            });
        }
        let now = headings(&given);
        let renamed: Vec<(String, String)> = table.table.columns.iter().zip(&now).filter(|(was, is)| was != is).map(|(was, is)| (was.clone(), is.clone())).collect();
        if more > 0 || !renamed.is_empty() {
            let old: Vec<String> = renamed.iter().map(|(was, _)| was.clone()).collect();
            self.check_columns(&table.table.name, &old)?;
            let mut other = table.clone();
            other.number_columns(table.ids.len(), more as usize);
            other.columns.resize(now.len(), Calculated::None);
            other.table.columns = now.clone();
            other.table.area.3 = area.3 + more;
            let same = |on: usize, area: Area| Ok((on, area));
            self.with_tables(&same, &[(which, &other)], |names| {
                let mut formulas = self.formulas_follow(("change", &|_| false), &same, names)?;
                for (_, text) in formulas.iter_mut().flat_map(|(_, formulas)| formulas) {
                    *text = crate::tables::with_columns(text, &table.table.name, &renamed);
                }
                self.put_formulas(formulas)
            })?;
        }
        let mut puts = Vec::new();
        for (column, heading) in (area.1..=right).zip(&now) {
            let text = Variant::from(heading.as_str());
            if self.state().sheets[table.on].values.get(&cell(column)) != Some(&text) {
                puts.push(Put { at: cell(column), content: Some(Content::Value(text)), look: None });
            }
        }
        let cells = puts.iter().map(|put| (put.at.0, put.at.1, put.at.0, put.at.1)).collect();
        self.put(table.on, puts)?;
        Ok(cells)
    }

    /// A number or a logical value written in a table's row of totals becomes a text: gives the cells where one does.
    pub(super) fn totals_follow(&self, which: usize, area: Area) -> VbaResult<Vec<Area>> {
        let names = self.names();
        let table = &names.tables[which];
        let whole = table.table.area;
        if !table.table.totals || area.0 > whole.2 || area.2 < whole.2 {
            return Ok(Vec::new());
        }
        let mut puts = Vec::new();
        for at in (area.1.max(whole.1)..=area.3.min(whole.3)).map(|column| (whole.2, column)) {
            let held = {
                let state = self.state();
                let cells = &state.sheets[table.on];
                if cells.formulas.contains(&at) { None } else { cells.values.get(&at).cloned() }
            };
            if held.is_none_or(|value| matches!(value, Variant::Empty | Variant::String(_) | Variant::Error(_))) {
                continue;
            }
            if let Some(text) = self.heading_in(table, at)? {
                puts.push(Put { at, content: Some(Content::Value(Variant::from(text.as_str()))), look: None });
            }
        }
        let cells = puts.iter().map(|put| (put.at.0, put.at.1, put.at.0, put.at.1)).collect();
        self.put(table.on, puts)?;
        Ok(cells)
    }

    /// The table's columns as an earlier run left them: `heading` gives those among its changes.
    pub(super) fn columns_left(&self, table: &LiveTable, was: Area, heading: &dyn Fn(usize, Place) -> Option<String>) -> Vec<String> {
        let area = table.table.area;
        if !table.table.headings {
            return table.table.columns.clone();
        }
        let text = |(at, column): (usize, u32)| {
            let cell = (area.0, column);
            // A table that the earlier run made has no names yet: they are in its cells.
            let kept = || table.table.columns.get(at).filter(|name| !name.is_empty() && (was == area || (was.1, was.3) == (area.1, area.3))).cloned();
            let held = || self.heading_in(table, cell).ok().flatten();
            heading(table.on, cell).or_else(kept).or_else(held).unwrap_or_default()
        };
        (area.1..=area.3).enumerate().map(text).collect()
    }
}

impl LiveSheet {
    /// Which column each of a table's is: the numbers stay when others come and go.
    pub(crate) fn column_ids(&self, table: &str) -> Vec<u32> {
        self.book.names().tables.iter().find(|t| t.table.name == table).map(|t| t.ids.clone()).unwrap_or_default()
    }

    pub(super) fn check_columns_change(&self) -> VbaResult<()> {
        self.book.open(self.at)?;
        if self.is_calculating() {
            return Err(VbaError::new(crate::objects::NO_SUCH_MEMBER));
        }
        Ok(())
    }

    /// `ListColumns.Add`: gives the new column's number.
    pub(crate) fn add_table_column(&self, name: &str, before: Option<i32>) -> VbaResult<u32> {
        self.check_columns_change()?;
        self.check_table_rows()?;
        let (which, table) = self.table_named(name)?;
        let area = table.table.area;
        let columns = area.3 - area.1 + 1;
        let at = match before {
            None => columns,
            Some(n) => u32::try_from(n).ok().filter(|n| (1..=columns + 1).contains(n)).ok_or_else(|| VbaError::new(SUBSCRIPT))? - 1,
        };
        if !table.table.headings {
            return Err(refused(&format!("add a column to the table {name}, which has no headings")));
        }
        self.book.state().copied = None;
        let new = (area.0, area.1 + at, area.2, area.1 + at);
        let headings = self.book.shift(Shift::of_column(self.at, new, area))?;
        let id = self.book.names().tables[which].ids[at as usize];
        self.book.raise(Event::Change, self.at, &[new])?;
        headings.iter().try_for_each(|cell| self.book.raise(Event::Change, self.at, &[*cell]))?;
        Ok(id)
    }

    /// `ListColumns(2).Delete`.
    pub(crate) fn delete_table_column(&self, name: &str, id: u32) -> VbaResult<()> {
        self.check_columns_change()?;
        self.check_table_rows()?;
        let (_, table) = self.table_named(name)?;
        let area = table.table.area;
        let column = area.1 + table.column_at(id)? as u32;
        self.book.state().copied = None;
        let gone = (area.0, column, area.2, column);
        self.delete_columns(Shift::new(self.at, gone, false, false, false))?;
        self.book.raise(Event::Change, self.at, &[gone])
    }

    /// Deletes cells whose columns may be those of a table's filter: without one of its criteria it is applied again.
    pub(super) fn delete_columns(&self, shift: Shift) -> VbaResult<()> {
        let names: Vec<String> = self.book.recolumned(&shift)?.into_iter().map(|change| change.now.table.name).collect();
        let before: Vec<usize> = names.iter().map(|name| self.criteria_of(name)).collect();
        self.book.shift(shift)?;
        for (name, before) in names.iter().zip(before) {
            if self.criteria_of(name) < before {
                self.filter_again(name)?;
            }
        }
        Ok(())
    }

    /// `ListColumn.Name = "Tax"`. Excel does nothing when another column has the name, or the sheet is protected.
    pub(crate) fn rename_table_column(&self, name: &str, id: u32, heading: &Variant) -> VbaResult<()> {
        let text = crate::convert::c_str(heading)?.to_string_lossy();
        self.check_columns_change()?;
        let (which, table) = self.table_named(name)?;
        let at = table.column_at(id)?;
        let is_taken = table.table.columns.iter().any(|own| own.to_lowercase() == text.to_lowercase());
        if is_taken || self.book.is_protected(self.at) {
            return Ok(());
        }
        if !table.table.headings {
            return Err(refused(&format!("name a column of the table {name}, which has no headings")));
        }
        let column = table.table.area.1 + at as u32;
        let cell = (table.table.area.0, column);
        self.book.state().copied = None;
        self.write_cell(cell, heading, super::Written::default(), Some(cell), cell)?;
        let others = self.book.headings_follow(which, (column, column), table.table.area.3, false).map_err(|error| self.book.stop_table(&error.description))?;
        let own = (cell.0, cell.1, cell.0, cell.1);
        others.into_iter().chain([own]).try_for_each(|cell| self.book.raise(Event::Change, self.at, &[cell]))
    }

    /// Cells of a table that are deleted to the left take the whole of their columns in it.
    pub(super) fn whole_table_columns(&self, area: Area) -> Area {
        let is_part = |t: &Area| t.0 <= area.0 && area.2 <= t.2 && t.1 <= area.1 && area.3 <= t.3;
        let names = self.book.names();
        let table = names.tables.iter().find(|t| t.on == self.at && is_part(&t.table.area));
        table.map_or(area, |t| (t.table.area.0, area.1, t.table.area.2, area.3))
    }

    /// Whether columns are inserted at a table, from its first one to just after its last; the second, whether it gets
    /// new ones.
    pub(super) fn inserts_at_table(&self, area: Area) -> (bool, bool) {
        let names = self.book.names();
        let areas = || names.tables.iter().filter(|t| t.on == self.at).map(|t| t.table.area).filter(|t| area.0 <= t.0 && t.2 <= area.2);
        (areas().any(|t| t.1 <= area.1 && area.1 <= t.3 + 1), areas().any(|t| t.1 < area.1 && area.1 <= t.3))
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn headings_are_those_excel_gives() {
        let of = |given: &[&str]| {
            let read = |text: &&str| match *text {
                "" => Given::Cleared,
                "+" => Given::New,
                text => Given::Text(text.to_string()),
            };
            headings(&given.iter().map(read).collect::<Vec<_>>()).join("|")
        };
        for (given, expected) in [
            (&["Item", "price", "Price"][..], "Item|price|Price2"),
            (&["Price", "Price", "Price2"], "Price|Price3|Price2"),
            (&["Price", "Price", "Price3"], "Price|Price2|Price3"),
            (&["Units2", "Units2"], "Units2|Units22"),
            (&["Same", "Same", "Same", "Same"], "Same|Same2|Same3|Same4"),
            (&["", "", "Column3", ""], "Column1|Column2|Column3|Column4"),
            (&["Same", "same", "", "5"], "Same|same2|Column3|5"),
            (&["", "a", "a", ""], "Column1|a|a2|Column3"),
            (&["x", "X", "y", "Y", "", ""], "x|X2|y|Y3|Column4|Column5"),
            (&["a", "a2", "a", "", ""], "a|a2|a3|Column4|Column5"),
            (&["a", "", "", "a"], "a|Column1|Column2|a3"),
            (&["Column2", "column2", "", ""], "Column2|column22|Column3|Column4"),
            (&["Item", "+", "Units", "Column1", "Column2"], "Item|Column3|Units|Column1|Column2"),
            (&["Tax2", ""], "Tax2|Column1"),
            // A new one goes on with the one before it.
            (&["Tax2", "+"], "Tax2|Tax3"),
            (&["a", "a", "+", "a"], "a|a2|a3|a4"),
            (&["a", "a", "+", "b", "b", "+"], "a|a2|a3|b|b3|b4"),
            (&["a1", "+", "a1", "+"], "a1|a2|a12|a13"),
            (&["Tax3", "Tax2", "+"], "Tax3|Tax2|Tax22"),
            (&["Q3", "+", "+", "+"], "Q3|Q4|Q1|Q2"),
            (&["January", "+"], "January|February"),
            (&["Dec", "+"], "Dec|Jan"),
            (&["2025", "+"], "2025|2026"),
            (&["Week 9", "+"], "Week 9|Week 10"),
            (&["1st", "+"], "1st|2nd"),
            (&["v1.9", "+"], "v1.9|v1.10"),
            (&["2025-01", "+"], "2025-01|2025-02"),
            (&["-5", "+"], "-5|-6"),
            (&["1 of 3", "+"], "1 of 3|2 of 3"),
            (&["Net1 a", "+"], "Net1 a|Column1"),
            (&["+", "Total", "+"], "Column1|Total|Column2"),
        ] {
            assert_eq!(of(given), expected);
        }
    }
}
