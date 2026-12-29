//! Tables that a macro makes from cells, names, resizes, and turns back into cells. A table that gets another name
//! changes every formula that has it, and one that is no more leaves addresses in them. What Excel does is in
//! `codcel-tests/vba/macros/macro-table-making.bas`.

use super::columns::{refused, Given};
use super::events::Event;
use super::formulas::{sheet_shown, Names};
use super::moves::{areas, failed, Content, Put, LAST_COLUMN, LAST_ROW};
use super::select::whole;
use super::shift::{meet, Shift};
use super::sorting::GUESS;
use super::tables::{Calculated, LiveTable};
use super::{Area, LiveSheet, LiveWorkbook, Place};
use crate::error::{VbaError, VbaResult, OBJECT_REQUIRED};
use crate::tables::{each_table, Table};
use crate::variant::{Object, Variant};
use std::cell::Cell;
use std::collections::{HashMap, HashSet};

/// `xlSrcRange`.
const RANGE: i32 = 1;
const OVERLAPS: &str = "A table can't overlap another table. ";
const SEVERAL: &str = "Database or table range is not valid.";
const FILTERED: &str = "This will change a filtered range on your worksheet. To complete this task, please remove AutoFilters.";
const TOO_MANY_TABLES: &str = "Microsoft Excel can't complete this action because it affects cells inside and outside of a table or XML map.";

/// The error for a table on a protected sheet, which has another number for a new one.
pub(super) fn protected(number: i32) -> VbaError {
    VbaError::with_description(number, "Table features aren't available because the sheet is protected.")
}

fn row_of(area: Area, row: u32) -> Area {
    (row, area.1, row, area.3)
}

/// The formulas of a workbook that change, by sheet.
type Changed = Vec<(usize, Vec<(Place, String)>)>;

impl LiveWorkbook {
    /// The formulas that `other` gives another text, each with the cell it is in.
    fn formulas_changed(&self, other: &dyn Fn(usize, Place, &str) -> String) -> Changed {
        let mut found: Changed = Vec::new();
        for (on, at, text) in self.formula_texts() {
            let now = other(on, at, &text);
            if now == text {
                continue;
            }
            match found.last_mut() {
                Some((sheet, those)) if *sheet == on => those.push((at, now)),
                _ => found.push((on, vec![(at, now)])),
            }
        }
        found
    }

    /// Does `change` with these names and tables, of which those in `other`, in lower case, are others than before.
    /// When it can't be done they are as they were.
    fn with_other_tables(&self, now: Names, other: &[String], change: impl FnOnce() -> VbaResult<()>) -> VbaResult<()> {
        let before = {
            let state = self.state();
            (state.names.clone(), state.moved_names.clone())
        };
        self.set_names(now);
        self.state().moved_names.extend(other.iter().cloned());
        let done = change();
        if done.is_err() {
            let mut state = self.state();
            (state.names, state.moved_names) = before;
            state.written.forget();
        }
        done
    }

    /// Whether the workbook has a name or a table called this.
    fn is_taken(&self, name: &str) -> bool {
        let lower = name.to_lowercase();
        let names = self.names();
        let is_it = |saved: &str| saved.rsplit('!').next().is_some_and(|saved| saved.to_lowercase() == lower);
        names.contains_key(&lower) || names.tables.iter().any(|t| t.table.name.to_lowercase() == lower) || self.workbook().names.iter().any(|(saved, _)| is_it(saved) && !self.is_name_deleted(saved))
    }

    /// Whether the cells of a row are blank and no formula or name refers to one of them: Excel moves nothing below
    /// a new table then.
    fn is_free(&self, sheet: usize, row: Area) -> VbaResult<bool> {
        if self.is_used_in(sheet, row) || self.state().sheets[sheet].unreadable.iter().any(|at| super::within(&row, *at)) {
            return Ok(false);
        }
        let is_met = Cell::new(self.names().iter().any(|(_, name)| name.sheet == sheet && meet(&name.area, &row)));
        let note = |on: usize, area: Area| {
            is_met.set(is_met.get() || (on == sheet && meet(&area, &row)));
            Ok((on, area))
        };
        self.formulas_follow(("make a table of", &|_| false), &note, &HashSet::new())?;
        Ok(!is_met.get())
    }

    /// The formula of the columns `first..=last` of the rows `body`, where all cells have one.
    fn calculated_in(&self, sheet: usize, body: Area) -> Vec<Calculated> {
        let of = |column: u32| {
            let texts: Vec<Option<String>> = (body.0..=body.2).map(|row| self.formula_in((sheet, (row, column)))).collect();
            match self.formula_of_all(&texts) {
                Calculated::Unsure => Calculated::None,
                same => same,
            }
        };
        (body.1..=body.3).map(of).collect()
    }

    /// An error for cells that can't be a table's: `what` says what is done.
    fn check_cells_of_table(&self, sheet: usize, area: Area, what: &str) -> VbaResult<()> {
        let is_merged = self.state().sheets[sheet].merged || self.shown_facts(|facts| facts.merged(self.sheets[sheet].name)).iter().any(|merged| meet(merged, &area));
        if is_merged {
            return Err(refused(&format!("{what}: some of its cells are merged")));
        }
        if self.facts.array_areas().any(|(on, array, _)| self.saved_position(on) == Some(sheet) && meet(&array, &area)) {
            return Err(refused(&format!("{what}: some of its cells have an array formula")));
        }
        Ok(())
    }

    /// Gives a table the name `to`, in every formula that has it.
    pub(super) fn rename_table(&self, which: usize, to: &str) -> VbaResult<()> {
        let mut names = (*self.names()).clone();
        let (from, on) = (names.tables[which].table.name.clone(), names.tables[which].on);
        self.check_table(&from, "change the name of the table")?;
        let is_it = |name: &str| name.eq_ignore_ascii_case(&from) || name.to_lowercase() == from.to_lowercase();
        let renamed = |text: &str| {
            each_table(text, |name, inside| is_it(name).then(|| inside.map_or_else(|| to.to_string(), |inside| format!("{to}[{inside}]"))))
        };
        let changed = self.formulas_changed(&|_, _, text| renamed(text));
        names.tables[which].table.name = to.to_string();
        for column in names.tables.iter_mut().flat_map(|t| &mut t.columns) {
            if let Calculated::Formula(text) = column {
                *text = renamed(text);
            }
        }
        self.with_other_tables(names, &[from.to_lowercase(), to.to_lowercase()], || {
            // Its filter is found by its name.
            self.hidden(on, |hidden| hidden.rename_filter(&from, to));
            self.put_formulas(changed).inspect_err(|_| self.hidden(on, |hidden| hidden.rename_filter(to, &from)))
        })
    }

    /// Takes the table away, and puts addresses in the formulas that have its name.
    fn unlist(&self, which: usize) -> VbaResult<()> {
        let mut names = (*self.names()).clone();
        let gone = names.tables.remove(which);
        let (table, body) = (&gone.table, gone.body());
        self.check_table(&table.name, "turn into cells the table")?;
        let lost = Cell::new(None);
        let sheet = sheet_shown(self.tab(gone.on));
        let addresses = |row: Option<u32>, text: &str| {
            each_table(text, |name, inside| {
                if name.to_lowercase() != table.name.to_lowercase() {
                    return None;
                }
                let part = table.part(inside.unwrap_or_default());
                let is_known = match (&part, row) {
                    (Some((None, _)), Some(row)) => (body.0..=body.2).contains(&row),
                    (part, _) => part.is_some(),
                };
                if !is_known {
                    lost.set(row.or(Some(0)));
                    return None;
                }
                let (rows, (left, right)) = part?;
                let cell = |row: Option<u32>, column: u32| format!("R{}C{column}", row.map(|row| row.to_string()).unwrap_or_default());
                let (first, last) = (cell(rows.map(|rows| rows.0), left), cell(rows.map(|rows| rows.1), right));
                Some(if first == last { format!("{sheet}!{first}") } else { format!("{sheet}!{first}:{last}") })
            })
        };
        let changed = self.formulas_changed(&|_, at, text| addresses(Some(at.0), text));
        for column in names.tables.iter_mut().flat_map(|t| &mut t.columns) {
            if let Calculated::Formula(text) = column {
                *text = addresses(None, text);
            }
        }
        if lost.take().is_some() {
            return Err(refused(&format!("turn into cells the table {}: a formula outside its rows refers to the row it is in", table.name)));
        }
        self.with_other_tables(names, &[table.name.to_lowercase()], || self.put_formulas(changed))
    }
}

impl LiveSheet {
    pub(super) fn table_by(&self, id: u32) -> VbaResult<(usize, LiveTable)> {
        let names = self.book.names();
        let found = names.tables.iter().position(|t| t.id == id).map(|which| (which, names.tables[which].clone()));
        found.ok_or_else(|| VbaError::new(OBJECT_REQUIRED))
    }

    /// The tables of the workbook as they are, and which each is.
    pub(crate) fn tables_held(&self) -> Vec<(u32, Table)> {
        self.book.names().tables.iter().map(|t| (t.id, t.table.clone())).collect()
    }

    /// The cells that `ListObjects.Add` is given, or those around the active cell.
    fn cells_to_list(&self, source: Option<&Variant>) -> VbaResult<Area> {
        let range = match source {
            Some(Variant::Object(Object::Range(range))) => crate::range::current(range)?.into_owned(),
            Some(_) => return Err(refused("make a table of something else than a Range")),
            None => {
                if self.book.state().active != self.at {
                    return Err(refused("make a table on a sheet that isn't active without its Source"));
                }
                let cell = self.book.state().sheets[self.at].selected.cell;
                return Ok(super::current_region(self, cell));
            }
        };
        if range.sheet.as_ref().and_then(|sheet| sheet.live()).map(|live| live.at) != Some(self.at) {
            return Err(refused("make a table of the cells of another sheet"));
        }
        match areas(&range)?[..] {
            [area] => Ok(area),
            _ => Err(failed(SEVERAL)),
        }
    }

    /// `ListObjects.Add(SourceType, Source, LinkSource, XlListObjectHasHeaders, Destination, TableStyleName)`: gives
    /// the number of the new table.
    pub(crate) fn add_table(&self, slots: &[Option<Variant>]) -> VbaResult<u32> {
        self.check_columns_change()?;
        if self.book.is_protected(self.at) {
            return Err(protected(3000));
        }
        let given = |at: usize| slots[at].clone().filter(|value| *value != Variant::Missing);
        if whole(&given(0), RANGE)? != RANGE || given(2).is_some() {
            return Err(refused("make a table of anything but cells"));
        }
        let header = whole(&given(3), GUESS)?;
        let area = self.cells_to_list(given(1).as_ref())?;
        if (area.0, area.2) == (1, LAST_ROW) || (area.1, area.3) == (1, LAST_COLUMN) {
            return Err(refused("make a table of whole columns or rows"));
        }
        self.book.check_no_arrays(self.at, area).map_err(|_| refused("make a table of cells with an array formula"))?;
        let names = self.book.names();
        if names.tables.iter().any(|t| t.on == self.at && meet(&t.table.area, &area)) {
            return Err(failed(OVERLAPS));
        }
        self.book.check_cells_of_table(self.at, area, "make a table")?;
        if self.is_filtered() {
            return Err(refused("make a table on a sheet with a filter that is on"));
        }
        let filtered = if self.has_filter("") { Some(self.filter_area("")?) } else { None };
        let loses_filter = match filtered {
            Some(own) if own == area => true,
            Some(own) if meet(&own, &area) => return Err(failed(FILTERED)),
            _ => false,
        };
        let has_headings = self.has_headings_to_list(header, area)?;
        self.book.state().copied = None;
        let (area, empty, pushes) = if has_headings { self.room_below(area)? } else { self.room_above(area)? };
        let made = self.list_cells(area, empty, has_headings, loses_filter);
        let (id, changed) = made.map_err(|error| self.book.stop_table(&error.description))?;
        let pushed = (pushes && !has_headings).then(|| row_of(area, area.0));
        for cells in changed.into_iter().chain(pushed) {
            self.book.raise(Event::Change, self.at, &[cells])?;
        }
        self.book.raise(Event::SelectionChange, self.at, &[area])?;
        Ok(id)
    }

    fn has_headings_to_list(&self, header: i32, area: Area) -> VbaResult<bool> {
        let rows = self.book.grid(self.at, (area.0, area.1, area.2.min(area.0 + 1), area.3))?;
        // Of texts alone Excel takes none for headings.
        if header == GUESS && rows.iter().flatten().all(|value| matches!(value, Variant::String(_))) {
            return Ok(false);
        }
        if header == GUESS && rows.iter().flatten().all(|value| *value == Variant::Empty) {
            return Err(refused("tell whether blank cells have headings: give XlListObjectHasHeaders as xlYes or xlNo"));
        }
        LiveWorkbook::has_headings(header, &rows)
    }

    /// The cells of a table whose headings are the first row of `area`, with a blank row below when there is no other,
    /// whether that is so, and whether cells below moved.
    fn room_below(&self, area: Area) -> VbaResult<(Area, bool, bool)> {
        if area.0 < area.2 {
            return Ok((area, false, false));
        }
        let row = row_of(area, area.0 + 1);
        let is_free = self.book.is_free(self.at, row)?;
        if !is_free {
            self.book.shift(Shift::new(self.at, row, true, true, false))?;
        }
        Ok(((area.0, area.1, area.0 + 1, area.3), true, !is_free))
    }

    /// The same with a new row for its headings above `area`, whose cells move down.
    fn room_above(&self, area: Area) -> VbaResult<(Area, bool, bool)> {
        if area.2 >= LAST_ROW - 1 {
            return Err(refused("make a table of cells at the end of the sheet"));
        }
        let is_free = self.book.is_free(self.at, row_of(area, area.2 + 1))?;
        let inserted = self.book.shift(Shift::new(self.at, row_of(area, area.0), true, true, true));
        inserted.map_err(|error| if is_free { refused(&format!("make a table without headings here: {}", error.description)) } else { error })?;
        if is_free {
            // The cells below that row stay where they were.
            let blank = row_of(area, area.2 + 2);
            self.book.shift(Shift::new(self.at, blank, true, false, false)).map_err(|error| self.book.stop_table(&error.description))?;
        }
        Ok(((area.0, area.1, area.2 + 1, area.3), false, !is_free))
    }

    /// Makes the table of the cells `area`: gives its number, and the cells of the headings that Excel changes when the
    /// first row `has_headings`.
    fn list_cells(&self, area: Area, empty: bool, has_headings: bool, loses_filter: bool) -> VbaResult<(u32, Vec<Area>)> {
        let was_blank = !self.book.is_used_in(self.at, area);
        let mut given = Vec::new();
        for column in area.1..=area.3 {
            let at = (area.0, column);
            let text = if self.book.is_used(self.at, at) { self.shown_text(at)? } else { String::new() };
            if text.encode_utf16().count() > 255 {
                return Err(refused("make a table with so long a heading"));
            }
            given.push(if text.is_empty() { Given::Cleared } else { Given::Text(text) });
        }
        let columns = super::columns::headings(&given);
        let puts: Vec<Put> = (area.1..)
            .zip(&columns)
            .map(|(column, text)| ((area.0, column), Variant::from(text.as_str())))
            .filter(|(at, text)| self.book.state().sheets[self.at].values.get(at) != Some(text))
            .map(|(at, text)| Put { at, content: Some(Content::Value(text)), look: None })
            .collect();
        let changed = if has_headings && !was_blank { puts.iter().map(|put| (put.at.0, put.at.1, put.at.0, put.at.1)).collect() } else { Vec::new() };
        if loses_filter {
            self.no_filter("")?;
        }
        self.book.put(self.at, puts)?;

        let mut names = (*self.book.names()).clone();
        let id = names.next_number();
        let name = (id..).map(|n| format!("Table{n}")).find(|name| !self.book.is_taken(name)).unwrap_or_default();
        let body = (area.0 + 1, area.1, area.2, area.3);
        let calculated = self.book.calculated_in(self.at, body);
        let table = Table { name: name.clone(), sheet: self.book.tab(self.at).to_string(), area, headings: true, totals: false, empty, columns };
        names.tables.push(LiveTable { ids: (0..calculated.len() as u32).collect(), table, on: self.at, columns: calculated, id, was: None, kept: Default::default() });
        self.book.set_names(names);
        self.book.state().moved_names.insert(name.to_lowercase());
        self.book.hidden(self.at, |hidden| hidden.add_filter(&name, area));
        self.book.changed();
        Ok((id, changed))
    }

    /// `ListObject.Name = "Stock"`, and `DisplayName`.
    pub(crate) fn rename_table(&self, id: u32, name: &Variant) -> VbaResult<()> {
        self.check_columns_change()?;
        let (which, table) = self.table_by(id)?;
        let text = crate::convert::c_str(name)?.to_string_lossy();
        if text.is_empty() {
            return Err(crate::range::application_error());
        }
        self.check_table_rows()?;
        if text.to_lowercase() == table.table.name.to_lowercase() {
            return Ok(());
        }
        if !super::names::is_name(&text) || text.contains('?') || self.book.is_taken(&text) {
            // Excel takes it, and puts yet another name in the formulas.
            return Err(self.book.stop_table(&format!("Codcel can't give the table {} the name {text}, which is taken or isn't a name", table.table.name)));
        }
        self.book.rename_table(which, &text)
    }

    /// `ListObject.Unlist`, on a protected sheet too.
    pub(crate) fn unlist_table(&self, id: u32) -> VbaResult<()> {
        self.check_columns_change()?;
        let (which, table) = self.table_by(id)?;
        self.book.unlist(which)?;
        self.book.hidden(self.at, |hidden| hidden.drop_filter(&table.table.name, table.table.area));
        self.book.changed();
        Ok(())
    }

    /// `ListObject.Delete`: its cells are cleared, and those around them stay.
    pub(crate) fn delete_table(&self, id: u32) -> VbaResult<()> {
        self.check_columns_change()?;
        let (which, table) = self.table_by(id)?;
        if self.book.is_protected(self.at) {
            return Err(protected(1004));
        }
        let (name, area) = (&table.table.name, table.table.area);
        let what = format!("delete the table {name}");
        self.book.check_cells_of_table(self.at, area, &what)?;
        self.book.check_table(name, "delete the table")?;
        for (on, at, text) in self.book.formula_texts() {
            let is_in = on == self.at && super::within(&area, at);
            let has = Cell::new(false);
            each_table(&text, |own, _| {
                has.set(has.get() || own.to_lowercase() == name.to_lowercase());
                None
            });
            if !is_in && has.get() {
                return Err(refused(&format!("{what}: the formula in {}!{}{} would have #REF!", self.book.tab(on), crate::range::column_letters(at.1), at.0)));
            }
        }
        self.book.state().copied = None;
        let mut names = (*self.book.names()).clone();
        names.tables.remove(which);
        let Variant::Object(Object::Range(cells)) = super::select::range_of(&self.book.sheet_at(self.at).ok_or_else(crate::range::application_error)?, &[area])? else {
            return Err(crate::range::application_error());
        };
        self.book.with_other_tables(names, &[name.to_lowercase()], || {
            self.book.hidden(self.at, |hidden| hidden.drop_filter(name, area));
            self.clear(&cells, true, true).and_then(|()| self.cleared(&cells, true)).map_err(|error| self.book.stop_table(&error.description))
        })?;
        self.book.raise(Event::Change, self.at, &[area])
    }

    /// `ListObject.Resize`: only the address of the Range counts.
    pub(crate) fn resize_table(&self, id: u32, range: &Variant) -> VbaResult<()> {
        self.check_columns_change()?;
        let (which, table) = self.table_by(id)?;
        if self.book.is_protected(self.at) {
            return Err(protected(1004));
        }
        let Variant::Object(Object::Range(range)) = range else { return Err(crate::range::application_error()) };
        let [area] = areas(&*crate::range::current(range)?)?[..] else { return Err(crate::range::application_error()) };
        let (name, was) = (&table.table.name, table.table.area);
        if area == was {
            return Ok(());
        }
        let unable = |why: &str| Err(refused(&format!("resize the table {name}: {why}")));
        if !table.table.headings {
            return unable("it has no headings");
        }
        if area.0 != was.0 || area.2 <= area.0 || area.3 < was.1 || was.3 < area.1 {
            return Err(crate::range::application_error());
        }
        if (area.0, area.2) == (1, LAST_ROW) || (area.1, area.3) == (1, LAST_COLUMN) {
            return unable("to whole columns or rows");
        }
        let names = self.book.names();
        if names.tables.iter().enumerate().any(|(other, t)| other != which && t.on == self.at && meet(&t.table.area, &area)) {
            return Err(failed(TOO_MANY_TABLES));
        }
        let is_wider = (area.1, area.3) != (was.1, was.3);
        let loses = area.1 > was.1 || area.3 < was.3;
        let is_longer = area.2 != was.2;
        if table.table.totals && is_longer {
            return unable("it has a row of totals");
        }
        if self.is_filter_on(name) || self.has_filter("") && meet(&self.filter_area("")?, &area) {
            return unable("its rows are filtered, or other cells of it are");
        }
        if loses && is_longer {
            return unable("it would lose columns and have other rows");
        }
        self.book.check_cells_of_table(self.at, area, &format!("resize the table {name}"))?;
        let body = table.body();
        if table.table.empty && is_longer && table.columns.iter().any(|column| *column != Calculated::None) {
            return unable("it has no rows, and its columns have formulas");
        }
        self.book.state().copied = None;
        let headings = if is_wider { self.other_columns(which, &table, area)? } else { Vec::new() };
        let table = self.book.names().tables[which].clone();
        let last = body.0 - 1 + if table.table.empty { 0 } else { body.2 - body.0 + 1 };
        let resized = match area.2 {
            _ if !is_longer => Ok(()),
            now if now > last => self.book.grow(which, &table, now - last),
            now => self.book.shrink(&table, now - body.0 + 1),
        };
        resized.map_err(|error| if is_wider { self.book.stop_table(&error.description) } else { error })?;
        for cell in headings {
            self.book.raise(Event::Change, self.at, &[cell])?;
        }
        self.book.raise(Event::Change, self.at, &[area])
    }

    /// Gives a table the columns of `area`, with the rows it has: the cells of the headings that Excel writes.
    fn other_columns(&self, which: usize, table: &LiveTable, area: Area) -> VbaResult<Vec<Area>> {
        let (name, was, body) = (&table.table.name, table.table.area, table.body());
        let stays = |column: u32| (was.1..=was.3).contains(&column);
        let old = |column: u32| (column - was.1) as usize;
        let gone: Vec<String> = (was.1..=was.3).filter(|column| !(area.1..=area.3).contains(column)).map(|column| table.table.columns[old(column)].clone()).collect();
        self.book.check_columns(name, &gone)?;
        let names_one = |text: &str| crate::tables::names_column(text, name, &gone);
        if let Some((on, at, _)) = self.book.formula_texts().into_iter().find(|(.., text)| names_one(text)) {
            let cell = format!("{}!{}{}", self.book.tab(on), crate::range::column_letters(at.1), at.0);
            return Err(refused(&format!("resize the table {name}: the formula in {cell} would have #REF!")));
        }
        let mut given = Vec::new();
        for column in area.1..=area.3 {
            given.push(if stays(column) {
                Given::Text(table.table.columns[old(column)].clone())
            } else {
                self.book.heading_in(table, (area.0, column))?.map_or(Given::New, Given::Text)
            });
        }
        let columns = super::columns::headings(&given);
        let mut formulas = self.book.calculated_in(self.at, (body.0, area.1, body.2, area.3));
        let mut next = table.ids.iter().max().map_or(0, |id| id + 1);
        let mut ids = Vec::new();
        for (column, own) in (area.1..=area.3).zip(&mut formulas) {
            if stays(column) {
                *own = table.columns[old(column)].clone();
                ids.push(table.ids[old(column)]);
            } else {
                ids.push(next);
                next += 1;
            }
        }
        let mut now = table.clone();
        (now.table.columns, now.columns, now.ids) = (columns.clone(), formulas, ids);
        (now.table.area.1, now.table.area.3) = (area.1, area.3);
        now.table.empty &= !self.book.is_used_in(self.at, (body.0, area.1, body.2, area.3));
        let same = |on: usize, area: Area| Ok((on, area));
        self.book.with_tables(&same, &[(which, &now)], |names| {
            let formulas = self.book.formulas_follow(("resize", &|_| false), &same, names)?;
            self.book.put_formulas(formulas)
        })?;
        let mut puts = Vec::new();
        for (column, text) in (area.1..).zip(&columns).filter(|(column, _)| !stays(*column)) {
            let (at, text) = ((area.0, column), Variant::from(text.as_str()));
            if self.book.state().sheets[self.at].values.get(&at) != Some(&text) {
                puts.push(Put { at, content: Some(Content::Value(text)), look: None });
            }
        }
        let cells = puts.iter().map(|put| (put.at.0, put.at.1, put.at.0, put.at.1)).collect();
        self.book.put(self.at, puts).map_err(|error| self.book.stop_table(&error.description))?;
        Ok(cells)
    }
}

/// The saved tables that an earlier run left out: each with the name it has now, empty for one that is no more.
pub(super) type Gone = Vec<(String, String)>;

impl LiveWorkbook {
    /// The tables that aren't there under the name they were saved with, and their new names.
    pub(super) fn tables_gone(&self) -> Gone {
        let Some(names) = self.state().names.clone() else { return Vec::new() };
        let mut gone = Vec::new();
        for saved in &self.workbook().tables {
            match names.tables.iter().find(|t| t.was.as_deref() == Some(saved.name.as_str())) {
                Some(now) if now.table.name == saved.name => {}
                Some(now) => gone.push((saved.name.clone(), now.table.name.clone())),
                // Another that is just the same.
                None if names.tables.iter().any(|t| t.table == *saved) => {}
                None => gone.push((saved.name.clone(), String::new())),
            }
        }
        gone
    }

    /// Names tables, or takes them away, as an earlier run did. The formulas with their names come later.
    pub(super) fn apply_gone(&self, gone: &[(String, String)]) -> VbaResult<()> {
        if gone.is_empty() {
            return Ok(());
        }
        let mut names = (*self.names()).clone();
        let now: HashMap<String, &str> = gone.iter().map(|(old, new)| (old.to_lowercase(), new.as_str())).collect();
        for old in now.keys() {
            if !names.tables.iter().any(|t| t.table.name.to_lowercase() == *old) {
                return Err(failed(&format!("there is no table {old}")));
            }
        }
        let renamed = |text: &str| {
            each_table(text, |name, inside| {
                let new = now.get(&name.to_lowercase()).filter(|new| !new.is_empty())?;
                Some(inside.map_or_else(|| new.to_string(), |inside| format!("{new}[{inside}]")))
            })
        };
        let mut left = Vec::new();
        for mut table in std::mem::take(&mut names.tables) {
            for column in &mut table.columns {
                if let Calculated::Formula(text) = column {
                    *text = renamed(text);
                }
            }
            let old = table.table.name.clone();
            match now.get(&old.to_lowercase()) {
                Some(&"") => self.hidden(table.on, |hidden| hidden.drop_filter(&old, table.table.area)),
                Some(new) => {
                    self.hidden(table.on, |hidden| hidden.rename_filter(&old, new));
                    table.table.name = new.to_string();
                    left.push(table);
                }
                None => left.push(table),
            }
        }
        names.tables = left;
        self.set_names(names);
        self.state().moved_names.extend(gone.iter().flat_map(|(old, new)| [old.to_lowercase(), new.to_lowercase()]).filter(|name| !name.is_empty()));
        // `[@Units]` is the same text in a table with another name, and isn't among the changes.
        self.put_formulas(self.formulas_changed(&|_, _, text| renamed(text)))
    }

    /// The table that an earlier run made of the cells `area`; its columns come later.
    pub(super) fn made_before(&self, names: &mut Names, on: usize, area: Area, name: &str, totals: bool) {
        let columns = (area.3 - area.1 + 1) as usize;
        let table = Table { name: name.to_string(), sheet: self.tab(on).to_string(), area, headings: true, totals, empty: false, columns: vec![String::new(); columns] };
        let id = names.next_number();
        names.tables.push(LiveTable { table, on, columns: vec![Calculated::None; columns], ids: (0..columns as u32).collect(), id, was: None, kept: Default::default() });
        self.hidden(on, |hidden| hidden.add_filter(name, area));
        self.state().moved_names.insert(name.to_lowercase());
    }
}
