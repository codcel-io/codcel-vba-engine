//! `Delete` and `Insert` of cells, rows and columns: those after them move, and every formula that
//! refers to them changes. A formula gets the text Excel gives it, as if a macro wrote it.
//!
//! What can't follow is an error: a name used by something else than a formula in a cell, an array formula,
//! and a formula left with `#REF!`.

use super::cut::Change;
use super::events::Event;
use super::formulas::{has_name, Lost, Names, NewFormula, Parsed};
use super::moves::{areas, failed, is_one, Content, Paste, Put, LAST_COLUMN, LAST_ROW, NO_OPERATION, PASTE_ALL};
use super::references::references;
use super::select::whole;
use super::tables::LiveTable;
use super::{unreadable, within, Area, LiveSheet, LiveWorkbook, Place, State};
use crate::entry::Look;
use crate::error::VbaResult;
use crate::objects::bind;
use crate::range::column_letters;
use crate::settings;
use crate::variant::{Range, Variant};
use codcel_calculation_engine::value::Value;
use std::collections::{HashMap, HashSet};
use std::sync::{Arc, PoisonError};

const UP: i32 = -4162;
const TO_LEFT: i32 = -4159;
const DOWN: i32 = -4121;
const TO_RIGHT: i32 = -4161;

/// Cells deleted or inserted, and with them those after them moved.
#[derive(Debug, Clone, Copy, PartialEq)]
pub(crate) struct Shift {
    pub(super) sheet: usize,
    /// Cells move up or down, not left or right.
    pub(super) down: bool,
    /// The first row (or column) deleted or inserted, and how many.
    first: u32,
    count: u32,
    /// The columns (or rows) whose cells move.
    band: (u32, u32),
    insert: bool,
    /// The new cells look like those after them, not those before.
    from_after: bool,
    /// The rows of a table that gets the new rows, without its headings.
    pub(super) grows: Option<Area>,
    /// The cells of a table that gets the new columns wherever they are, also before its first or after its last.
    pub(super) adds: Option<Area>,
}

impl Shift {
    pub(super) fn new(sheet: usize, area: Area, down: bool, insert: bool, from_after: bool) -> Shift {
        let (first, left, last, right) = if down { area } else { (area.1, area.0, area.3, area.2) };
        Shift { sheet, down, first, count: last - first + 1, band: (left, right), insert, from_after, grows: None, adds: None }
    }

    /// A row added to a table, or deleted from it.
    pub(super) fn of_table(sheet: usize, row: Area, body: Area, insert: bool) -> Shift {
        Shift { grows: insert.then_some(body), ..Shift::new(sheet, row, true, insert, row.0 == body.0) }
    }

    /// A column added to the table with the cells `table`.
    pub(super) fn of_column(sheet: usize, column: Area, table: Area) -> Shift {
        Shift { adds: Some(table), ..Shift::new(sheet, column, false, true, column.1 == table.1) }
    }

    pub(super) fn is_insert(&self) -> bool {
        self.insert
    }

    /// The first and last row (or column) deleted or inserted, and the columns (or rows) whose cells move.
    pub(super) fn lines(&self) -> (u32, u32) {
        (self.first, self.end())
    }

    pub(super) fn band(&self) -> (u32, u32) {
        self.band
    }

    /// An area with the rows it moves along first: of rows as it is, of columns turned round.
    fn turned(&self, area: Area) -> Area {
        if self.down { area } else { (area.1, area.0, area.3, area.2) }
    }

    /// The last row (or column) of a sheet, and the last column (or row).
    fn most(&self) -> (u32, u32) {
        if self.down { (LAST_ROW, LAST_COLUMN) } else { (LAST_COLUMN, LAST_ROW) }
    }

    /// Whether whole rows (or columns) move.
    pub(crate) fn is_whole(&self) -> bool {
        self.band == (1, self.most().1)
    }

    pub(crate) fn is_of_rows(&self) -> bool {
        self.down
    }

    pub(super) fn is_from_after(&self) -> bool {
        self.from_after
    }

    /// The first and last row (or column) inserted.
    pub(super) fn inserted(&self) -> Option<(u32, u32)> {
        self.insert.then(|| (self.first, self.end()))
    }

    fn end(&self) -> u32 {
        self.first + self.count - 1
    }

    /// The new cells of an insertion.
    pub(crate) fn new_cells(&self) -> Option<Area> {
        self.insert.then(|| self.turned((self.first, self.band.0, self.end(), self.band.1)))
    }

    /// The cells deleted or moved.
    pub(super) fn zone(&self) -> Area {
        self.turned((self.first, self.band.0, self.most().0, self.band.1))
    }

    /// What Excel makes of a reference to `area`; None for `#REF!`.
    pub(super) fn area(&self, sheet: usize, area: Area) -> Option<Area> {
        if sheet != self.sheet {
            return Some(area);
        }
        // A table's new rows are in a reference to all of its rows.
        let grown = self.grows.map(|body| super::tables::grown((sheet, body), self.count, (sheet, area)));
        grown.filter(|now| *now != area).or_else(|| self.moved(area))
    }

    /// As [`Shift::area`], for cells of the sheet.
    pub(crate) fn moved(&self, area: Area) -> Option<Area> {
        let (mut top, mut left, mut bottom, mut right) = self.turned(area);
        let (last, side) = self.most();
        let is_all = !self.insert && self.count == last;
        if (top, bottom) == (1, last) && !is_all {
            return Some(area);
        }
        if left < self.band.0 || self.band.1 < right {
            // Only some of its cells move. Those deleted at one of its sides, all along it, leave it.
            if !self.insert && (left, right) != (1, side) && self.first <= top && bottom <= self.end() {
                if (self.band.0..=self.band.1).contains(&left) {
                    left = self.band.1 + 1;
                } else if (self.band.0..=self.band.1).contains(&right) {
                    right = self.band.0 - 1;
                }
            }
            return Some(self.turned((top, left, bottom, right)));
        }
        if self.insert {
            top += if top >= self.first { self.count } else { 0 };
            bottom += if bottom >= self.first { self.count } else { 0 };
            return (bottom <= last).then(|| self.turned((top, left, bottom, right)));
        }
        let gone = self.first..=self.end();
        top = if gone.contains(&top) { self.first } else if top > self.end() { top - self.count } else { top };
        bottom = if gone.contains(&bottom) { self.first - 1 } else if bottom > self.end() { bottom - self.count } else { bottom };
        (top <= bottom).then(|| self.turned((top, left, bottom, right)))
    }

    /// Where a cell goes; None for one deleted.
    fn cell(&self, at: Place) -> Option<Place> {
        self.moved((at.0, at.1, at.0, at.1)).map(|area| (area.0, area.1))
    }

    /// Where the cells of `area` are now, with the new ones that take after them.
    pub(crate) fn pieces(&self, area: Area) -> Vec<Area> {
        let (top, left, bottom, right) = self.turned(area);
        let last = self.most().0;
        let (from, to) = (left.max(self.band.0), right.min(self.band.1));
        let touched = if self.insert { bottom + 1 >= self.first } else { bottom >= self.first };
        if from > to || !touched || (top, bottom) == (1, last) {
            return vec![area];
        }
        let mut found = Vec::new();
        if left < from {
            found.push((top, left, bottom, from - 1));
        }
        if to < right {
            found.push((top, to + 1, bottom, right));
        }
        let mut add = |first: u32, end: u32| {
            if first <= end {
                found.push((first, from, end.min(last), to));
            }
        };
        if self.insert {
            // The new ones take after the ones before them, or after.
            let before = top < self.first && bottom + 1 >= self.first;
            let after = top <= self.first && bottom >= self.first;
            if top < self.first {
                add(top, if before && !self.from_after { self.end() } else { self.first - 1 });
            }
            let first = top.max(self.first);
            add(if after && self.from_after { self.first } else { first + self.count }, bottom.saturating_add(self.count));
        } else {
            if top < self.first {
                add(top, bottom.min(self.first - 1));
            }
            if bottom > self.end() {
                add(top.max(self.end() + 1) - self.count, bottom - self.count);
            }
        }
        found.into_iter().map(|area| self.turned(area)).collect()
    }
}

pub(super) fn meet(a: &Area, b: &Area) -> bool {
    a.0 <= b.2 && b.0 <= a.2 && a.1 <= b.3 && b.1 <= a.3
}

/// What the workbook has that doesn't follow cells that move.
pub(super) struct Fixed {
    /// What it is, its sheet and its cells.
    cells: Vec<(&'static str, usize, Area)>,
    /// The words in the definitions of names, which can be other names.
    defined: Vec<String>,
    /// The words in the definition of each name, and those in array formulas, in lower case.
    of_names: Vec<(String, Vec<String>)>,
    of_arrays: Vec<String>,
    /// Array formulas, no cell of which can move.
    whole: Vec<(&'static str, usize, Area)>,
    unknown: Option<String>,
}

impl Lost {
    /// The error for `place`, a formula or a name.
    pub(super) fn error(&self, what: &str, place: &str) -> crate::error::VbaError {
        failed(&match self {
            Lost::Cells => format!("Codcel can't {what} these cells: {place} would have #REF!"),
            Lost::Unknown(sheet) => format!("Codcel can't {what} these cells: {place} refers to {sheet}, which it doesn't know"),
            Lost::Unsure => format!("Codcel can't {what} these cells: {place} refers to only some of them and of those they are moved to"),
        })
    }
}

/// The text of a formula and the same taken apart.
type Text = Arc<(String, Parsed)>;

/// The formulas the sheets' cells were saved with, as they are asked for.
pub(super) type Texts = HashMap<(usize, Place), Option<Text>>;

impl LiveWorkbook {
    /// The names and array formulas, and the formulas of sheets whose cells aren't known.
    fn fixed(&self) -> Fixed {
        let mut fixed = Fixed { cells: Vec::new(), defined: Vec::new(), of_names: Vec::new(), of_arrays: Vec::new(), whole: Vec::new(), unknown: None };
        let (names, facts) = settings::current(|s| (s.workbook.names.clone(), s.workbook.facts.clone()));
        let following = self.names();
        let follows = |name: &str| following.contains_key(&name.to_lowercase());
        for (name, sheet, address) in names.iter().filter(|(name, ..)| !follows(name)) {
            let Some(at) = self.saved_position(sheet) else { continue };
            // Excel's own, `_xlnm.Print_Area`, are in no formula.
            if name.to_lowercase().contains("_xlnm.") {
                continue;
            }
            fixed.cells.extend(address.split(',').filter_map(crate::range::area_in).map(|area| ("a name", at, area)));
        }
        let of_names = facts.names.iter().filter(|(name, _)| !name.to_lowercase().contains("_xlnm.") && !follows(name)).map(|(_, text)| ("a name", None, text.clone()));
        let is_text_only = |sheet: &str, at: Place| {
            let on = self.saved_position(sheet);
            on.is_none_or(|on| !self.sheets[on].closed.is_empty()) || self.facts.r1c1(sheet, at.0, at.1).is_none()
        };
        let formulas = self.facts.formula_cells().filter(|(sheet, at, _)| is_text_only(sheet, *at));
        let of_formulas = formulas.map(|(sheet, _, text)| ("a formula", Some(sheet.to_string()), text.to_string()));
        for (what, own, text) in of_names.chain(of_formulas).collect::<Vec<_>>() {
            let found = references(&text);
            let words: Vec<String> = found.words.into_iter().map(|word| word.split('[').next().unwrap_or_default().to_lowercase()).collect();
            if own.is_some() {
                fixed.of_arrays.extend(words.iter().cloned());
            }
            fixed.defined.extend(words);
            for (sheet, area) in found.cells {
                let on = sheet.or_else(|| own.clone()).and_then(|name| self.saved_position(&name));
                fixed.cells.extend(on.map(|on| (what, on, area)));
            }
        }
        fixed.of_names = facts.names.iter().map(|(name, text)| (name.to_lowercase(), references(text).words.into_iter().map(|word| word.split('[').next().unwrap_or_default().to_lowercase()).collect())).collect();
        fixed.unknown = self.referred.get_or_init(|| self.all_referred()).unknown.clone();
        fixed
    }

    /// An error for cells that something else than a formula in a cell depends on.
    fn check_shift(&self, shift: &Shift, what: &str) -> VbaResult<()> {
        let refused = |why: String| Err(failed(&format!("Codcel can't {what} these cells: {why}")));
        let fixed = self.fixed.get_or_init(|| self.fixed());
        if let Some(word) = &fixed.unknown {
            return refused(format!("it doesn't know the cells of {word}, which a formula refers to"));
        }
        let shown = |sheet: usize, area: Area| format!("{}!{}", self.tab(sheet), super::cut::place_of(area));
        if let Some((what, sheet, area)) = fixed.cells.iter().find(|(_, sheet, area)| shift.area(*sheet, *area) != Some(*area)) {
            return refused(format!("Excel would change {what} that refers to {}", shown(*sheet, *area)));
        }
        self.check_names(fixed, what, &|on, area| shift.area(on, area).map(|area| (on, area)).ok_or(Lost::Cells))?;
        let zone = shift.zone();
        if let Some((what, sheet, area)) = fixed.whole.iter().find(|(_, sheet, area)| *sheet == shift.sheet && meet(area, &zone)) {
            return refused(format!("{what} in {} would move or change", shown(*sheet, *area)));
        }
        let state = self.state();
        let cells = &state.sheets[shift.sheet];
        let is_split = |area: &Area| {
            let (_, left, _, right) = shift.turned(*area);
            meet(area, &zone) && (left < shift.band.0 || right > shift.band.1)
        };
        if !shift.is_whole() && cells.merged.iter().any(is_split) {
            return refused("some of them are merged".to_string());
        }
        if let Some(at) = cells.unreadable.iter().find(|at| within(&zone, **at)) {
            return Err(unreadable(self.tab(shift.sheet), *at));
        }
        Ok(())
    }

    /// Whether another name or a formula in text only has the name, and whether an array formula does.
    pub(super) fn name_readers(&self, lower: &str) -> (bool, bool) {
        let fixed = self.fixed.get_or_init(|| self.fixed());
        let has = |words: &[String]| words.iter().any(|word| word == lower);
        let of_names = fixed.of_names.iter().any(|(_, words)| words.iter().any(|word| word == lower));
        (of_names || fixed.defined.iter().any(|word| word == lower), has(&fixed.of_arrays))
    }

    /// An error when a name would change that something else than a formula in a cell uses.
    fn check_names(&self, fixed: &Fixed, what: &str, area_of: &dyn Fn(usize, Area) -> Result<(usize, Area), Lost>) -> VbaResult<()> {
        let refused = |why: String| Err(failed(&format!("Codcel can't {what} these cells: {why}")));
        for (lower, cells) in self.names().iter() {
            let name = &cells.name;
            match area_of(cells.sheet, cells.area) {
                Err(lost) => return Err(lost.error(what, &format!("the name {name}"))),
                Ok(now) if now == (cells.sheet, cells.area) => continue,
                Ok(_) => {}
            }
            if fixed.defined.contains(lower) {
                return refused(format!("another name refers to {name}, which would change"));
            }
            if self.facts.reads_name(lower) {
                return refused(format!("a function of the workbook's VBA reads the name {name}, which would change"));
            }
        }
        for table in &self.names().tables {
            let name = &table.table.name;
            match area_of(table.on, table.table.area) {
                Err(lost) => return Err(lost.error(what, &format!("the table {name}"))),
                Ok(now) if now == (table.on, table.table.area) => continue,
                Ok(_) => {}
            }
            self.check_table(name, &format!("{what} these cells: they are of the table"))?;
        }
        Ok(())
    }

    /// An error when something else than a formula in a cell uses a table that would change. `what` is for the error.
    pub(super) fn check_table(&self, name: &str, what: &str) -> VbaResult<()> {
        let refused = |why: &str| Err(failed(&format!("Codcel can't {what} {name}: {why}")));
        let fixed = self.fixed.get_or_init(|| self.fixed());
        let lower = name.to_lowercase();
        if self.facts.reads_name(&lower) {
            return refused("a function of the workbook's VBA reads it");
        }
        if fixed.of_arrays.contains(&lower) {
            return refused("an array formula refers to it");
        }
        // A name for a table's column, `=Sales[Units]`, matters when a formula uses it.
        let of_it: HashSet<String> = fixed.of_names.iter().filter(|(_, words)| words.contains(&lower)).map(|(name, _)| name.clone()).collect();
        if of_it.is_empty() {
            return Ok(());
        }
        let is_used = |words: &Vec<String>| words.iter().any(|word| of_it.contains(word));
        if fixed.of_names.iter().any(|(_, words)| is_used(words)) || is_used(&fixed.of_arrays) || of_it.iter().any(|name| self.facts.reads_name(name)) || self.formula_texts().iter().any(|(.., text)| has_name(text, &of_it)) {
            return refused("a name that is used refers to it");
        }
        Ok(())
    }

    /// An error for a table that can't have more rows because something else than a formula in a cell needs it.
    pub(super) fn check_growth(&self, area_of: &dyn Fn(usize, Area) -> Result<(usize, Area), Lost>) -> VbaResult<()> {
        let fixed = self.fixed.get_or_init(|| self.fixed());
        if let Some(word) = &fixed.unknown {
            return Err(failed(&format!("Codcel can't change how many rows a table has: it doesn't know the cells of {word}, which a formula refers to")));
        }
        if let Some((what, ..)) = fixed.cells.iter().find(|(_, on, area)| !matches!(area_of(*on, *area), Ok(now) if now == (*on, *area))) {
            return Err(failed(&format!("Codcel can't change how many rows a table has: Excel would change {what} that refers to its rows")));
        }
        self.check_names(fixed, "extend", area_of)
    }

    /// Puts formulas that changed because cells they refer to moved in their cells: all or none.
    pub(super) fn put_formulas(&self, changed: Vec<(usize, Vec<(Place, String)>)>) -> VbaResult<()> {
        self.formula_puts(changed)?.into_iter().try_for_each(|(sheet, puts)| self.put(sheet, puts))
    }

    /// The same, checked but not done.
    pub(super) fn formula_puts(&self, changed: Vec<(usize, Vec<(Place, String)>)>) -> VbaResult<Vec<(usize, Vec<Put>)>> {
        let mut all = Vec::new();
        for (sheet, formulas) in changed {
            let mut puts = Vec::with_capacity(formulas.len());
            for (at, text) in formulas {
                self.check_formula(sheet, at, &text)?;
                self.check(sheet, at, false)?;
                let brings = if self.is_manual() { Some(self.shown((sheet, at))?) } else { None };
                puts.push(Put { at, content: Some(Content::Formula(text, brings)), look: None });
            }
            all.push((sheet, puts));
        }
        Ok(all)
    }

    /// An error for a cut of cells that something else than a formula in a cell depends on.
    pub(super) fn check_cut(&self, moved: &super::cut::Moved) -> VbaResult<()> {
        let refused = |why: String| Err(failed(&format!("Codcel can't cut these cells: {why}")));
        let fixed = self.fixed.get_or_init(|| self.fixed());
        if let Some(word) = &fixed.unknown {
            return refused(format!("it doesn't know the cells of {word}, which a formula refers to"));
        }
        let shown = |sheet: usize, area: Area| format!("{}!{}", self.tab(sheet), super::cut::place_of(area));
        for (what, sheet, area) in &fixed.cells {
            if !matches!(moved.area(*sheet, *area), Ok(now) if now == (*sheet, *area)) {
                return refused(format!("Excel would change {what} that refers to {}", shown(*sheet, *area)));
            }
        }
        for (what, sheet, area) in &fixed.whole {
            if [moved.from, moved.to].iter().any(|(on, cells)| on == sheet && meet(cells, area)) {
                return refused(format!("{what} in {} would change", shown(*sheet, *area)));
            }
        }
        if [moved.from, moved.to].iter().any(|(on, cells)| self.meets_table(*on, *cells)) {
            return refused("some of them are in a table".to_string());
        }
        self.check_names(fixed, "cut", &|on, area| moved.area(on, area))
    }

    /// Does what moves cells, with the names as they are after it. When it can't be done they are as they were.
    pub(super) fn with_names(
        &self, area_of: &dyn Fn(usize, Area) -> Result<(usize, Area), Lost>, change: impl FnOnce(&HashSet<String>) -> VbaResult<()>,
    ) -> VbaResult<()> {
        self.with_tables(area_of, &[], change)
    }

    /// The same, with tables that have other columns after it.
    pub(super) fn with_tables(
        &self, area_of: &dyn Fn(usize, Area) -> Result<(usize, Area), Lost>, tables: &[(usize, &LiveTable)], change: impl FnOnce(&HashSet<String>) -> VbaResult<()>,
    ) -> VbaResult<()> {
        let before = {
            let state = self.state();
            (state.names.clone(), state.moved_names.clone())
        };
        let names = self.move_names(area_of, tables);
        let done = change(&names);
        if done.is_err() && !names.is_empty() {
            let mut state = self.state();
            (state.names, state.moved_names) = before;
            state.written.forget();
        }
        done
    }

    /// The formulas of the workbook that change when cells go where `area_of` says, but for those in cells that
    /// `leaves_out` says, by sheet: where each is and its new text. `what` is for the error.
    #[allow(clippy::type_complexity)]
    pub(super) fn formulas_follow(
        &self, (what, leaves_out): (&str, &dyn Fn((usize, Place)) -> bool), area_of: &dyn Fn(usize, Area) -> Result<(usize, Area), Lost>, names: &HashSet<String>,
    ) -> VbaResult<Vec<(usize, Vec<(Place, String)>)>> {
        let is_known_sheet = |on: usize| !self.is_deleted(on) && !self.sheets[on].name.starts_with(crate::facts::EVALUATED) && self.sheets[on].closed.is_empty();
        let formulas: Vec<(usize, Place, Option<Arc<NewFormula>>)> = {
            let state = self.state();
            let sheets = state.sheets.iter().enumerate().filter(|(on, _)| is_known_sheet(*on));
            sheets.flat_map(|(on, cells)| cells.formulas.iter().map(move |at| (on, *at, cells.new.get(at).cloned()))).collect()
        };
        let mut found: Vec<(usize, Vec<(Place, String)>)> = Vec::new();
        for (on, at, new) in formulas {
            if leaves_out((on, at)) {
                continue;
            }
            let Some(changed) = self.formula_moved((on, at), (on, at), new, (what, area_of))? else { continue };
            if changed.1 || (!names.is_empty() && has_name(&changed.0, names)) {
                match found.last_mut() {
                    Some((sheet, those)) if *sheet == on => those.push((at, changed.0)),
                    _ => found.push((on, vec![(at, changed.0)])),
                }
            }
        }
        Ok(found)
    }

    /// The text of the formula of a cell that goes to `to`, and the cells it refers to where `area_of` says, and
    /// whether it is another one; None for a typed error, and for the formula of an array.
    #[allow(clippy::type_complexity)]
    pub(super) fn formula_moved(
        &self, (on, at): (usize, Place), to: (usize, Place), new: Option<Arc<NewFormula>>, (what, area_of): (&str, &dyn Fn(usize, Area) -> Result<(usize, Area), Lost>),
    ) -> VbaResult<Option<(String, bool)>> {
        let name = self.sheets[on].name;
        if new.is_none() && self.facts.is_constant(name, at.0, at.1) {
            return Ok(None);
        }
        let saved = if new.is_none() { self.saved_text((on, at)) } else { None };
        let (text, parsed) = match (&new, &saved) {
            (Some(new), _) => (new.text.as_str(), &new.parsed),
            (None, Some(saved)) => (saved.0.as_str(), &saved.1),
            (None, None) => return Ok(None),
        };
        let place = || format!("the formula in {name}!{}{}", column_letters(at.1), at.0);
        let changed = self.text_moved((text, parsed), (on, at), to, area_of).map_err(|lost| lost.error(what, &place()))?;
        let is_other = changed != text;
        Ok(Some((changed, is_other)))
    }

    /// The formulas of the cells as they are now, in R1C1 form, but for those of arrays and of sheets whose
    /// cells aren't known.
    pub(super) fn saved_parsed(&self, key: (usize, Place)) -> Option<Parsed> {
        self.saved_text(key).map(|text| text.1.clone())
    }

    pub(super) fn formula_texts(&self) -> Vec<(usize, Place, String)> {
        let is_known_sheet = |on: usize| !self.is_deleted(on) && !self.sheets[on].name.starts_with(crate::facts::EVALUATED) && self.sheets[on].closed.is_empty();
        let formulas: Vec<(usize, Place, Option<Arc<NewFormula>>)> = {
            let state = self.state();
            let sheets = state.sheets.iter().enumerate().filter(|(on, _)| is_known_sheet(*on));
            sheets.flat_map(|(on, cells)| cells.formulas.iter().map(move |at| (on, *at, cells.new.get(at).cloned()))).collect()
        };
        let text = |(on, at, new): (usize, Place, Option<Arc<NewFormula>>)| {
            let text = match new {
                Some(new) => new.text.clone(),
                None => self.saved_text((on, at))?.0.clone(),
            };
            Some((on, at, text))
        };
        formulas.into_iter().filter_map(text).collect()
    }

    /// Whether a new formula is the one its cell was saved with, calculated again because it has a name.
    pub(super) fn is_as_saved(&self, key: (usize, Place), new: &NewFormula) -> bool {
        self.has_moved_name(&new.text) && self.saved_text(key).is_some_and(|saved| self.is_shown_as(&new.text, &saved.0, key))
    }

    /// Whether a formula has a name whose cells aren't those it had when the workbook was saved.
    pub(super) fn has_moved_name(&self, formula: &str) -> bool {
        let state = self.state();
        !state.moved_names.is_empty() && has_name(formula, &state.moved_names)
    }

    /// Gives the names the cells that `area_of` makes of theirs, and says which names that changes. `tables` are
    /// those that become others.
    fn move_names(&self, area_of: &dyn Fn(usize, Area) -> Result<(usize, Area), Lost>, tables: &[(usize, &LiveTable)]) -> HashSet<String> {
        let names = self.names();
        let mut changed = HashSet::new();
        let mut now: Names = (*names).clone();
        for (name, cells) in now.iter_mut() {
            let (sheet, area) = area_of(cells.sheet, cells.area).unwrap_or((cells.sheet, cells.area));
            if (sheet, area) != (cells.sheet, cells.area) {
                cells.go(sheet, self.tab(sheet), area);
                changed.insert(name.rsplit('!').next().unwrap_or(name).to_string());
            }
        }
        for table in &mut now.tables {
            if let Ok((sheet, area)) = area_of(table.on, table.table.area) {
                if sheet == table.on && area != table.table.area {
                    table.table.area = area;
                    changed.insert(table.table.name.to_lowercase());
                }
            }
        }
        for (which, table) in tables {
            now.tables[*which] = LiveTable::clone(table);
            changed.insert(table.table.name.to_lowercase());
        }
        if !changed.is_empty() {
            self.set_names(now);
            self.state().moved_names.extend(changed.iter().cloned());
        }
        changed
    }

    /// The formula a cell was saved with, taken apart; None for one that spills.
    fn saved_text(&self, key: (usize, Place)) -> Option<Text> {
        if let Some(text) = self.state().texts.get(&key) {
            return text.clone();
        }
        let (sheet, at) = key;
        let text = self.facts.r1c1(self.sheets[sheet].name, at.0, at.1).map(|text| {
            let parsed = Parsed::read(&super::arrays::split(&text).1);
            Arc::new((text, parsed))
        });
        self.state().texts.insert(key, text.clone());
        text
    }

    /// Moves the cells and changes the formulas and names, or nothing when one of them can't be. Gives the cells of
    /// the headings that new columns of tables get.
    pub(super) fn shift(&self, shift: Shift) -> VbaResult<Vec<Area>> {
        let what = if shift.insert { "insert" } else { "delete" };
        self.open(shift.sheet)?;
        // The table that gets new rows, and which.
        let mut shift = shift;
        let mut grows = self.shift_tables(&shift)?;
        match (&grows, shift.grows) {
            (Some((which, _)), None) => shift.grows = Some(self.names().tables[*which].body()),
            (None, Some(body)) => {
                let which = self.names().tables.iter().position(|t| t.on == shift.sheet && t.body() == body);
                grows = which.map(|which| (which, (shift.first..=shift.end()).collect()));
            }
            _ => {}
        }
        self.check_shift(&shift, what)?;
        // The new texts are looked for with the names as they will be.
        let area_of = |on: usize, area: Area| shift.area(on, area).map(|area| (on, area)).ok_or(Lost::Cells);
        let recolumned = self.recolumned(&shift)?;
        recolumned.iter().try_for_each(|change| self.check_recolumned(change, &shift))?;
        let tables: Vec<(usize, &LiveTable)> = recolumned.iter().map(|change| (change.which, &change.now)).collect();
        self.with_tables(&area_of, &tables, |names| self.shift_with(shift, what, names))?;
        let new = self.put_headings(&recolumned).and_then(|new| grows.map_or(Ok(()), |grows| self.rows_inserted(grows)).map(|()| new));
        new.map_err(|error| {
            self.state().stopped.get_or_insert(error);
            crate::error::VbaError::new(crate::error::ENDED)
        })
    }

    fn shift_with(&self, shift: Shift, what: &str, names: &HashSet<String>) -> VbaResult<()> {
        let sheet = shift.sheet;
        self.check_moving_spills()?;
        let area_of = |on: usize, area: Area| shift.area(on, area).map(|area| (on, area)).ok_or(Lost::Cells);
        let zone = shift.zone();
        // The cells of an array stay together, or all go.
        for array in self.arrays_in(sheet, &[zone]) {
            let goes = |at: Place| if within(&zone, at) { shift.cell(at) } else { Some(at) };
            let by = |at: Place| goes(at).map(|to| (i64::from(to.0) - i64::from(at.0), i64::from(to.1) - i64::from(at.1)));
            let first = by((array.0, array.1));
            if super::arrays::cells_of(array).any(|at| by(at) != first) {
                return Err(super::arrays::part_of_an_array());
            }
        }
        let is_new_sheet = |on: usize| !self.is_deleted(on) && !self.sheets[on].name.starts_with(crate::facts::EVALUATED) && self.sheets[on].closed.is_empty();

        // Values, and the formulas with their texts as they will be.
        let (mut values, mut formulas) = (Vec::new(), Vec::new());
        {
            let state = self.state();
            let within_zone = state.sheets[sheet].values.iter().filter(|(at, _)| within(&zone, **at));
            values.extend(within_zone.map(|(at, value)| (*at, value.clone())));
            for (on, cells) in state.sheets.iter().enumerate().filter(|(on, _)| is_new_sheet(*on)) {
                formulas.extend(cells.formulas.iter().map(|at| (on, *at, cells.new.get(at).cloned())));
            }
        }
        type Written = (usize, Place, Option<Place>, Option<Arc<NewFormula>>);
        let mut written: Vec<Written> = Vec::new();
        let mut brought: Vec<((usize, Place), Value)> = Vec::new();
        for (on, at, new) in formulas {
            let moves = on == sheet && within(&zone, at);
            let to = if moves { shift.cell(at) } else { Some(at) };
            let name = self.sheets[on].name;
            if new.is_none() && self.facts.is_constant(name, at.0, at.1) {
                // An error typed into the cell.
                if moves {
                    values.push((at, self.held(on, at, false).map(|held| if let Content::Value(value) = held.content { value } else { Variant::Empty })?));
                }
                continue;
            }
            let Some(to) = to else {
                self.check(on, at, true)?;
                written.push((on, at, None, None));
                continue;
            };
            if at != to {
                self.check(on, at, true)?;
            }
            let saved = if new.is_none() { self.saved_text((on, at)) } else { None };
            let (text, parsed) = match (&new, &saved) {
                (Some(new), _) => (new.text.as_str(), &new.parsed),
                (None, Some(saved)) => (saved.0.as_str(), &saved.1),
                // Of an array, which is checked already.
                (None, None) => continue,
            };
            let place = || format!("the formula in {name}!{}{}", column_letters(at.1), at.0);
            let changed = self.text_moved((text, parsed), (on, at), (on, to), &area_of).map_err(|lost| lost.error(what, &place()))?;
            if at == to && changed == text && (names.is_empty() || !has_name(text, names)) {
                continue;
            }
            if self.is_manual() {
                brought.push(((on, to), self.shown((on, at))?));
            }
            let new = self.check_formula(on, to, &changed)?;
            self.check(on, to, false)?;
            written.push((on, at, Some(to), new));
        }
        let last = shift.most().0;
        for (at, _) in &values {
            if shift.insert && shift.turned((at.0, at.1, at.0, at.1)).0 + shift.count > last {
                return Err(failed("Excel can't insert the cells: those at the end of the sheet would go off it"));
            }
            self.check(sheet, *at, true)?;
            if let Some(to) = shift.cell(*at) {
                self.check(sheet, to, false)?;
            }
        }

        self.make(&shift, values, written);
        self.changed();
        self.give(brought);
        Ok(())
    }

    /// Makes the changes, which are checked: the cells with a value that move, and the formulas that
    /// move, go (None) or change.
    #[allow(clippy::type_complexity)]
    fn make(&self, shift: &Shift, values: Vec<(Place, Variant)>, formulas: Vec<(usize, Place, Option<Place>, Option<Arc<NewFormula>>)>) {
        let sheet = shift.sheet;
        // Before the facts it starts from move too.
        self.hidden(sheet, |hidden| hidden.shift(shift));
        let mut state = self.state();
        state.sheets.iter_mut().for_each(super::Cells::forget_spills);
        // What each cell was before.
        let mut touched: HashSet<(usize, Place)> = HashSet::new();
        touched.extend(values.iter().flat_map(|(at, _)| [Some(*at), shift.cell(*at)]).flatten().map(|at| (sheet, at)));
        touched.extend(formulas.iter().flat_map(|(on, at, to, _)| [Some((*on, *at)), to.map(|to| (*on, to))]).flatten());
        for (on, at) in touched {
            let State { sheets, manual, .. } = &mut *state;
            let cells = &mut sheets[on];
            let held = if cells.formulas.contains(&at) {
                None
            } else {
                let look = self.look(cells, on, at);
                Some((cells.values.get(&at).cloned().unwrap_or_default(), look))
            };
            if let Some(manual) = manual {
                manual.note((on, at), held.clone(), true, cells.new.get(&at));
            }
            cells.before.entry(at).or_insert(held);
        }
        for (at, _) in &values {
            let cells = &mut state.sheets[sheet];
            // One of the formula cells holds an error that was typed.
            let was = cells.values.remove(at).is_some() | cells.formulas.remove(at);
            if was {
                cells.count(*at, false);
            }
        }
        for (on, at, ..) in &formulas {
            let cells = &mut state.sheets[*on];
            cells.new.remove(at);
            if cells.formulas.remove(at) {
                cells.count(*at, false);
            }
        }
        for (at, value) in values {
            if let Some(to) = shift.cell(at) {
                let cells = &mut state.sheets[sheet];
                cells.values.insert(to, value);
                cells.count(to, true);
            }
        }
        for (on, _, to, new) in formulas {
            let Some(to) = to else { continue };
            let cells = &mut state.sheets[on];
            cells.formulas.insert(to);
            cells.has_arrays |= new.as_ref().is_some_and(|new| new.part.is_some());
            cells.has_dynamic |= new.as_ref().is_some_and(|new| new.spills);
            cells.new.extend(new.map(|new| (to, new)));
            cells.count(to, true);
        }

        let merged = std::mem::take(&mut state.sheets[sheet].merged);
        state.sheets[sheet].merged = merged.into_iter().filter_map(|area| shift.moved(area)).filter(|area| !super::moves::is_one(*area)).collect();

        // How they look.
        let zone = shift.zone();
        let name = self.sheets[sheet].name;
        let looks = self.shown_facts(|facts| facts.shifted(name, shift));
        *self.shown.write().unwrap_or_else(PoisonError::into_inner) = Some(looks);
        let used = self.used_now(&state, sheet);
        let cells = &mut state.sheets[sheet];
        let follow = |at: Place| shift.pieces((at.0, at.1, at.0, at.1));
        let places = |area: Area| (area.0..=area.2).flat_map(move |row| (area.1..=area.3).map(move |column| (row, column)));
        let old: Vec<(Place, Look)> = cells.looks.drain().collect();
        cells.looks = old.into_iter().flat_map(|(at, look)| follow(at).into_iter().flat_map(places).map(move |at| (at, look))).collect();
        let old: Vec<Place> = cells.unsure.drain().collect();
        cells.unsure = old.into_iter().flat_map(|at| follow(at).into_iter().flat_map(places)).collect();
        cells.locks = cells.locks.iter().flat_map(|(area, locked)| shift.pieces(*area).into_iter().map(move |area| (area, *locked))).collect();
        cells.broad_looks = cells.broad_looks.iter().flat_map(|(area, look)| shift.pieces(*area).into_iter().map(move |area| (area, *look))).collect();
        cells.formats = cells.formats.iter().flat_map(|(area, format)| shift.pieces(*area).into_iter().map(move |area| (area, format.clone()))).collect();
        cells.faces.shift(shift);
        if shift.is_whole() {
            cells.widths = cells.widths.iter().flat_map(|(area, width)| shift.pieces(*area).into_iter().map(move |area| (area, *width))).collect();
        }
        // The cells in use: Excel looks for the last ones again when some are deleted.
        let mut used = used.and_then(|area| shift.moved(area));
        if let (false, Some(area)) = (shift.insert, used) {
            used = self.trimmed(&state, sheet, area);
        }
        let cells = &mut state.sheets[sheet];
        cells.reached = None;
        cells.used = Some(used);
        cells.shapes.sorted.push(zone);
        cells.sorting.moved(|area| shift.moved(area));
        cells.bound_sorting.values_mut().for_each(|sorting| sorting.moved(|area| shift.moved(area)));
        state.cuts.push(Change::Shifted(*shift));
    }

    /// `UsedRange` as it is.
    pub(super) fn used_now(&self, state: &State, sheet: usize) -> Option<Area> {
        let cells = &state.sheets[sheet];
        match (cells.used.unwrap_or(self.sheets[sheet].used), cells.reached) {
            (Some(a), Some(b)) => Some((a.0.min(b.0), a.1.min(b.1), a.2.max(b.2), a.3.max(b.3))),
            (used, reached) => used.or(reached).or(super::is_new(self.sheets[sheet].name).then_some((1, 1, 1, 1))),
        }
    }

    /// `area` without the rows and columns at its sides that have no cell in use or with a format.
    fn trimmed(&self, state: &State, sheet: usize, area: Area) -> Option<Area> {
        let cells = &state.sheets[sheet];
        let ends = |lines: &std::collections::BTreeMap<u32, usize>| Some((*lines.first_key_value()?.0, *lines.last_key_value()?.0));
        let held = ends(&cells.rows).zip(ends(&cells.columns)).map(|(rows, columns)| (rows.0, columns.0, rows.1, columns.1));
        let styled = self.shown_facts(|facts| facts.styled(self.sheets[sheet].name));
        let given = cells.broad_looks.iter().filter(|(_, look)| *look != Look::General).map(|(area, _)| *area);
        let is_part = |a: &Area| (a.0, a.2) != (1, LAST_ROW) && (a.1, a.3) != (1, LAST_COLUMN);
        let all = held.into_iter().chain(styled).chain(given).filter(is_part);
        let used = all.reduce(|a, b| (a.0.min(b.0), a.1.min(b.1), a.2.max(b.2), a.3.max(b.3)))?;
        if state.restyled {
            return Some(area);
        }
        let trimmed = (area.0.max(used.0), area.1.max(used.1), area.2.min(used.2), area.3.min(used.3));
        (trimmed.0 <= trimmed.2 && trimmed.1 <= trimmed.3).then_some(trimmed)
    }
}

/// Which way cells move: `Shift:=`, or by the shape of the area, as Excel does. Of whole rows and
/// columns there is one way only.
fn is_down(area: Area, way: i32, insert: bool) -> VbaResult<bool> {
    if (area.1, area.3) == (1, LAST_COLUMN) {
        return Ok(true);
    }
    if (area.0, area.2) == (1, LAST_ROW) {
        return Ok(false);
    }
    match way {
        0 => Ok(area.2 - area.0 <= area.3 - area.1),
        UP | DOWN if insert == (way == DOWN) => Ok(true),
        TO_LEFT | TO_RIGHT if insert == (way == TO_RIGHT) => Ok(false),
        _ => Err(failed(&format!("{} method of Range class failed", if insert { "Insert" } else { "Delete" }))),
    }
}

/// The areas without what they share, for whole rows (or columns); an error for others that meet.
fn apart(mut areas: Vec<Area>, down: bool) -> VbaResult<Vec<Area>> {
    let lines = |a: &Area| if down { (a.0, a.2) } else { (a.1, a.3) };
    let is_whole = |a: &Area| if down { (a.1, a.3) == (1, LAST_COLUMN) } else { (a.0, a.2) == (1, LAST_ROW) };
    areas.sort_unstable_by_key(lines);
    if areas.iter().all(is_whole) {
        let mut found: Vec<Area> = Vec::new();
        for area in areas {
            match found.last_mut() {
                Some(last) if lines(&area).0 <= lines(last).1 => (last.2, last.3) = (last.2.max(area.2), last.3.max(area.3)),
                _ => found.push(area),
            }
        }
        return Ok(found);
    }
    let shares = |i: usize| areas[i + 1..].iter().any(|other| meet(&areas[i], other));
    if (0..areas.len()).any(shares) {
        return Err(failed("Codcel can't delete or insert areas that share cells"));
    }
    Ok(areas)
}

impl LiveSheet {
    /// `r.Delete Shift:=…`.
    pub(super) fn delete(&self, range: &Range, args: Vec<Variant>, named: Vec<(&str, Variant)>) -> VbaResult<()> {
        let slots = bind(&["shift"], args, named)?;
        let mut places = areas(range)?;
        let mut way = whole(&slots[0], 0)?;
        let is_of_columns = places.iter().all(|a| (a.0, a.2) == (1, LAST_ROW));
        if self.is_rows_apart(&places) {
            return Err(failed("Delete method of Range class failed"));
        }
        if self.is_filtered() && !is_of_columns {
            places = self.book.showing(self.at, places);
            if way == 0 {
                // Excel deletes the whole rows then.
                places = places.iter().map(|a| (a.0, 1, a.2, LAST_COLUMN)).collect();
                way = UP;
            }
        }
        let down = self.way(&places, way, false)?;
        if !down {
            places = places.into_iter().map(|area| self.whole_table_columns(area)).collect();
        }
        let places = apart(places, down)?;
        if let Some(which) = places.iter().find_map(|area| self.book.emptied(self.at, *area)) {
            if places.len() > 1 {
                return Err(failed("Codcel can't delete all rows of a table with other cells"));
            }
            self.book.state().copied = None;
            return self.empty_table(which, places[0]);
        }
        let filtered_by = self.filtered_by();
        for area in places.iter().rev() {
            let shift = Shift::new(self.at, *area, down, false, false);
            if self.book.hidden(self.at, |hidden| hidden.may_lose_criteria(&shift)) {
                return Err(failed("Codcel doesn't know which columns the workbook was saved filtered by, so it can't delete one of the filter"));
            }
            self.delete_columns(shift)?;
        }
        // Without one of its columns the filter is applied again.
        if self.has_filter("") && self.filtered_by() < filtered_by {
            self.filter_again("")?;
        }
        self.book.state().copied = None;
        // The last ones first, as Excel deletes them.
        self.book.raise(Event::Change, self.at, &places.into_iter().rev().collect::<Vec<_>>())
    }

    /// `SpecialCells` raises `SelectionChange` for the cells it finds unless they are those it was
    /// given, though nothing is selected; twice for the last cell.
    pub(crate) fn looked_at(&self, given: &Range, found: &[Area], times: usize) -> VbaResult<()> {
        let sorted = |mut of: Vec<Area>| {
            of.sort_unstable();
            of
        };
        if sorted(areas(given)?) == sorted(found.to_vec()) {
            return Ok(());
        }
        (0..times).try_for_each(|_| self.book.raise(Event::SelectionChange, self.at, found))
    }

    fn way(&self, places: &[Area], way: i32, insert: bool) -> VbaResult<bool> {
        // Rows of a table go up and down only.
        let of_table = |area: Area| way == 0 && self.book.names().tables.iter().any(|t| t.on == self.at && t.is_of_rows(area));
        let ways = places.iter().map(|area| if of_table(*area) { Ok(true) } else { is_down(*area, way, insert) }).collect::<VbaResult<Vec<_>>>()?;
        if ways.iter().any(|way| *way != ways[0]) {
            return Err(failed("Codcel can't delete or insert areas whose cells go different ways: give Shift"));
        }
        Ok(ways[0])
    }

    /// Whether these are whole rows in several areas, some of a table, which Excel neither deletes nor inserts.
    fn is_rows_apart(&self, places: &[Area]) -> bool {
        places.len() > 1 && places.iter().all(|a| (a.1, a.3) == (1, LAST_COLUMN)) && places.iter().any(|a| self.book.meets_table(self.at, *a))
    }

    /// `r.Insert Shift:=…, CopyOrigin:=…`, with the cells copied when there are any.
    pub(super) fn insert(&self, range: &Range, args: Vec<Variant>, named: Vec<(&str, Variant)>) -> VbaResult<()> {
        let slots = bind(&["shift", "copyorigin"], args, named)?;
        let (way, from_after) = (whole(&slots[0], 0)?, whole(&slots[1], 0)? == 1);
        let mut places = areas(range)?;
        let copied = {
            let state = self.book.state();
            state.copied.clone().map(|copied| (copied, state.cutting))
        };
        if let Some(((source, from), true)) = &copied {
            return self.insert_cut((*source, from), &places);
        }
        let copied = copied.map(|(copied, _)| copied);
        if self.is_rows_apart(&places) {
            return Err(failed("Insert method of Range class failed"));
        }
        if copied.as_ref().is_some_and(|(source, from)| from.iter().any(|area| self.book.has_whole_table(*source, *area))) {
            return Err(failed("Codcel can't insert a copy of all of a table, which makes a new table"));
        }
        let is_whole = |a: &Area| (a.1, a.3) == (1, LAST_COLUMN) || (a.0, a.2) == (1, LAST_ROW);
        if self.is_filtered() && !places.iter().all(is_whole) {
            return Err(failed("Insert method of Range class failed"));
        }
        let Some((source, from)) = copied else {
            let down = self.way(&places, way, true)?;
            places = apart(places, down)?;
            let of_tables: Vec<(bool, bool)> = places.iter().map(|area| if down { (false, false) } else { self.inserts_at_table(*area) }).collect();
            if places.len() > 1 && of_tables.iter().any(|(_, widens)| *widens) {
                return Err(failed("Codcel can't insert several columns apart in a table"));
            }
            let mut headings = Vec::new();
            for area in places.iter().rev() {
                headings.extend(self.book.shift(Shift::new(self.at, *area, down, true, from_after))?);
            }
            // Each area has its own event once all are there, where it is then.
            let mut now = Vec::new();
            let mut before = 0;
            for area in &places {
                let (rows, columns) = if down { (before, 0) } else { (0, before) };
                now.push((area.0 + rows, area.1 + columns, area.2 + rows, area.3 + columns));
                before += if down { area.2 - area.0 } else { area.3 - area.1 } + 1;
            }
            now.iter().rev().chain(&headings).try_for_each(|area| self.book.raise(Event::Change, self.at, &[*area]))?;
            return if of_tables.iter().any(|(moves, _)| *moves) { self.raise_active() } else { Ok(()) };
        };
        let ([from], [to]) = (&from[..], &places[..]) else { return Err(failed("Codcel can't insert cells copied from, or to, more than one area")) };
        let (from, to) = (*from, *to);
        let size = |a: Area| (a.2 - a.0, a.3 - a.1);
        let is_line = |a: Area| (a.1, a.3) == (1, LAST_COLUMN) && a.0 == a.2 || (a.0, a.2) == (1, LAST_ROW) && a.1 == a.3;
        let whole_of = |a: Area| ((a.1, a.3) == (1, LAST_COLUMN), (a.0, a.2) == (1, LAST_ROW));
        let fits = size(from) == size(to) || (whole_of(from) == (false, false) && is_one(to)) || (is_line(to) && whole_of(from) == whole_of(to));
        if !fits {
            return Err(failed("Codcel can insert copied cells only at one cell, row or column, or at as many as were copied"));
        }
        let own = (to.0, to.1, to.0 + size(from).0, to.1 + size(from).1);
        if way == 0 && whole_of(own) == (false, false) {
            return Err(failed("Codcel can't tell which way Excel moves the cells: give Shift"));
        }
        let shift = Shift::new(self.at, own, is_down(own, way, true)?, true, false);
        if !shift.down && self.inserts_at_table(own).1 {
            self.raise_active()?;
            return Err(failed("Insert method of Range class failed"));
        }
        let source_now = shift.area(source, from).filter(|now| size(*now) == size(from));
        let source_now = source_now.ok_or_else(|| failed("Codcel can't insert copied cells among themselves"))?;
        self.book.shift(shift)?;
        self.book.state().copied = Some((source, vec![source_now]));
        let how = Paste { kind: PASTE_ALL, operation: NO_OPERATION, skip_blanks: false, transpose: false, special: false };
        self.book.paste((source, &[source_now]), (self.at, own), &how)?;
        if whole_of(own).0 && own.0 == own.2 {
            // One row that is hidden is so where it is inserted too, though not where it is pasted.
            let hidden = self.book.hidden(source, |of| of.rows.contains(source_now.0));
            self.book.hidden(self.at, |of| of.hide(true, (own.0, own.2), hidden));
        }
        // One for the cells inserted and one for what is in them, both at the end.
        self.book.raise(Event::Change, self.at, &[own])?;
        self.book.raise(Event::Change, self.at, &[own])
    }
}

impl LiveSheet {
    /// `SelectionChange` for the active cell, which Excel raises once columns are inserted at a table.
    fn raise_active(&self) -> VbaResult<()> {
        let (row, column) = self.book.state().sheets[self.at].selected.cell;
        self.book.raise(Event::SelectionChange, self.at, &[(row, column, row, column)])
    }

    /// `Rows(2).Cut`, then `Rows(6).Insert`: the rows (or columns) go there, and those between move up.
    fn insert_cut(&self, (source, from): (usize, &[Area]), to: &[Area]) -> VbaResult<()> {
        let ([from], [to]) = (from, to) else { return Err(failed("Codcel can't insert cells cut from, or to, more than one area")) };
        let is_rows = |a: &Area| (a.1, a.3) == (1, LAST_COLUMN);
        let is_columns = |a: &Area| (a.0, a.2) == (1, LAST_ROW);
        let down = is_rows(from) && is_rows(to);
        if source != self.at || !(down || (is_columns(from) && is_columns(to))) {
            return Err(failed("Codcel can insert whole rows or columns that were cut, on the same sheet only"));
        }
        if self.has_filter("") {
            return Err(failed("Codcel can't insert cells that were cut while the sheet has a filter"));
        }
        let lines = |a: &Area| if down { (a.0, a.2) } else { (a.1, a.3) };
        let area = |(first, last): (u32, u32)| if down { (first, 1, last, LAST_COLUMN) } else { (1, first, LAST_ROW, last) };
        let ((first, last), at) = (lines(from), lines(to).0);
        let count = last - first + 1;
        if (first..=last).contains(&at) || !matches!(lines(to).1 - at + 1, n if n == 1 || n == count) {
            return Err(failed("This selection isn't valid. Make sure the copy and paste areas don't overlap unless they are the same size and shape."));
        }
        let ends = area((first.min(at), last.max(at)));
        if self.book.meets_table(self.at, ends) {
            return Err(failed("Codcel can't move rows or columns of a table"));
        }
        let own = if at > last { area((at - count, at - 1)) } else { area((at, at + count - 1)) };
        if at != last + 1 {
            self.check_order((first, last), at, down)?;
            let hidden: Vec<bool> = (first..=last).map(|line| self.book.hidden(self.at, |of| if down { of.rows.contains(line) } else { of.columns.contains(line) })).collect();
            let blank = Shift::new(self.at, area((at, at + count - 1)), down, true, false);
            self.book.shift(blank)?;
            // From here on the workbook isn't as Excel has it until all is done: no `On Error` goes on.
            let go = || {
                let now = blank.moved(*from).ok_or_else(|| failed("Codcel can't insert the cells"))?;
                self.book.cut((self.at, now), (self.at, area((at, at))))?;
                self.book.shift(Shift::new(self.at, now, down, false, false)).map(|_| ())
            };
            go().map_err(|error| {
                self.book.state().stopped.get_or_insert(error);
                crate::error::VbaError::new(crate::error::ENDED)
            })?;
            let start = lines(&own).0;
            self.book.hidden(self.at, |of| (start..).zip(hidden).for_each(|(line, hidden)| of.hide(down, (line, line), hidden)));
        }
        let mut state = self.book.state();
        state.copied = None;
        drop(state);
        self.book.raise(Event::Change, self.at, &[own])
    }

    /// An error when a formula or a name refers to cells from the middle of several rows to go to beyond them: Excel
    /// keeps its end with that row.
    fn check_order(&self, (first, last): (u32, u32), at: u32, down: bool) -> VbaResult<()> {
        if first == last {
            return Ok(());
        }
        let is_apart = |on: usize, area: Area| {
            let (top, bottom) = if down { (area.0, area.2) } else { (area.1, area.3) };
            let (starts, ends) = ((first + 1..=last).contains(&top) && bottom > last, (first..last).contains(&bottom) && top < first);
            if on == self.at && (starts || ends) && at > 0 { Err(Lost::Unsure) } else { Ok((on, area)) }
        };
        for cells in self.book.names().values() {
            is_apart(cells.sheet, cells.area).map_err(|lost| lost.error("insert", &format!("the name {}", cells.name)))?;
        }
        self.book.each_formula(&is_apart)
    }
}

impl LiveWorkbook {
    /// The first error of `area_of` for what the formulas refer to.
    fn each_formula(&self, area_of: &dyn Fn(usize, Area) -> Result<(usize, Area), Lost>) -> VbaResult<()> {
        let formulas: Vec<(usize, Place, Option<Arc<NewFormula>>)> = {
            let state = self.state();
            state.sheets.iter().enumerate().flat_map(|(on, cells)| cells.formulas.iter().map(move |at| (on, *at, cells.new.get(at).cloned()))).collect()
        };
        for (on, at, new) in formulas {
            let place = || format!("the formula in {}!{}{}", self.tab(on), column_letters(at.1), at.0);
            let saved = if new.is_none() { self.saved_text((on, at)) } else { None };
            let of = match (&new, &saved) {
                (Some(new), _) => (new.text.as_str(), &new.parsed),
                (None, Some(saved)) => (saved.0.as_str(), &saved.1),
                (None, None) => continue,
            };
            self.text_moved(of, (on, at), (on, at), area_of).map_err(|lost| lost.error("insert", &place()))?;
        }
        Ok(())
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    /// What Excel made of references on another sheet.
    #[test]
    fn references_change_as_in_excel() {
        let of = |text: &str| crate::range::area_in(text).unwrap_or_default();
        let after = |way: &str, cells: &str, reference: &str| {
            let (down, insert) = (matches!(way, "up" | "down"), matches!(way, "down" | "right"));
            Shift::new(0, of(cells), down, insert, false).area(0, of(reference)).map_or("#REF!".to_string(), super::super::cut::place_of)
        };
        let whole = |way: &str, cells: &str, reference: &str| after(way, cells, reference) == super::super::cut::place_of(of(reference));
        for (way, cells, reference, expected) in [
            ("down", "B8:E10", "D6:E9", "D6:E12"),
            ("down", "B8:E10", "F1:H4", "F1:H4"),
            // Some of its columns stay.
            ("down", "B8:E10", "A7:B10", "A7:B10"),
            ("up", "A4:XFD4", "B3:B6", "B3:B5"),
            ("up", "A3:XFD3", "B3:B6", "B3:B5"),
            ("up", "A6:XFD6", "B3:B6", "B3:B5"),
            ("up", "A3:XFD6", "B3:B6", "#REF!"),
            ("up", "A1:XFD2", "B3:B6", "B1:B4"),
            ("down", "A3:XFD3", "B3:B6", "B4:B7"),
            ("down", "A7:XFD7", "B3:B6", "B3:B6"),
            ("left", "E1:F1048576", "F1:H4", "E1:F4"),
            ("left", "E1:F1048576", "F8", "#REF!"),
            // All its cells at one side are deleted.
            ("left", "C2:E3", "D3:D6", "D4:D6"),
            ("up", "C2:F4", "B2:D3", "B2:B3"),
        ] {
            assert_eq!(after(way, cells, reference), expected, "{way} {cells} {reference}");
        }
        assert!(whole("up", "A3:B5", "A3:XFD4") && whole("left", "A1:B3", "A1:A1048576") && whole("up", "A4:XFD4", "B1:B1048576"));
    }

    #[test]
    fn cells_keep_their_looks_when_they_move() {
        let rows = |first: u32, last: u32, insert: bool, from_after: bool| Shift::new(0, (first, 1, last, LAST_COLUMN), true, insert, from_after);
        assert_eq!(rows(4, 5, false, false).pieces((2, 2, 8, 3)), [(2, 2, 3, 3), (4, 2, 6, 3)]);
        assert_eq!(rows(4, 5, false, false).pieces((4, 2, 5, 3)), []);
        assert_eq!(rows(4, 5, false, false).pieces((6, 2, 6, 3)), [(4, 2, 4, 3)]);
        assert_eq!(rows(1, 1, false, false).pieces((1, 2, 1, 3)), []);
        assert_eq!(rows(4, 5, false, false).pieces((1, 2, 3, 3)), [(1, 2, 3, 3)]);
        // A new row looks like the one above it.
        assert_eq!(rows(4, 5, true, false).pieces((3, 2, 3, 3)), [(3, 2, 5, 3)]);
        assert_eq!(rows(4, 5, true, false).pieces((4, 2, 4, 3)), [(6, 2, 6, 3)]);
        assert_eq!(rows(4, 5, true, false).pieces((2, 2, 8, 3)), [(2, 2, 5, 3), (6, 2, 10, 3)]);
        assert_eq!(rows(4, 5, true, true).pieces((3, 2, 3, 3)), [(3, 2, 3, 3)]);
        assert_eq!(rows(4, 5, true, true).pieces((4, 2, 4, 3)), [(4, 2, 6, 3)]);
        let cells = Shift::new(0, (2, 2, 2, 3), true, false, false);
        assert_eq!(cells.pieces((1, 1, 4, 4)), [(1, 1, 4, 1), (1, 4, 4, 4), (1, 2, 1, 3), (2, 2, 3, 3)]);
    }
}
