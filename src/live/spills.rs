//! Dynamic array formulas, `Range("F2").Formula2 = "=SORT(A2:A9)"`: what a formula gives fills as many cells as it has.
//!
//! Only the first cell has the formula. The cells it fills are worked out when they are next asked for after a change
//! ([`LiveWorkbook::settle`]): a formula may read cells that another one fills, so that is done until none changes.

use std::collections::{BTreeMap, HashMap};

use codcel_calculation_engine::excel_error::ExcelError;
use codcel_calculation_engine::value::Value;

use super::calculation::{Calculation, Key};
use super::formulas::{is_one_call, Parsed, ARRAY};
use super::moves::{failed, LAST_COLUMN, LAST_ROW};
use super::{arrays, Area, Cells, LiveWorkbook, Place};
use crate::error::VbaResult;
use crate::range::column_letters;
use crate::variant::Variant;

/// Functions that give one value whatever they are given.
const OF_ONE: &[&str] = &[
    "SUM", "SUMPRODUCT", "COUNT", "COUNTA", "AVERAGE", "MIN", "MAX", "MEDIAN", "PRODUCT", "STDEV", "STDEV.S", "STDEV.P", "VAR", "VAR.S", "VAR.P",
    "AND", "OR", "CONCAT", "TEXTJOIN", "SUMSQ",
];

/// How often the cells filled are worked out before it is given up.
const MOST_ROUNDS: usize = 20;

/// The most cells one formula may fill here.
const MOST_FILLED: u64 = 1_000_000;

/// The rows and columns a formula fills; none when other cells are in the way.
type Size = (u32, u32);

/// The cells dynamic array formulas of a sheet fill.
#[derive(Clone, Default)]
pub(super) struct Spills {
    sizes: BTreeMap<Place, Size>,
    /// The cells after the first of each, with the first.
    filled: HashMap<Place, Place>,
}

impl Spills {
    pub(super) fn holds(&self, at: Place) -> bool {
        self.filled.contains_key(&at)
    }

    pub(super) fn cells(&self) -> impl Iterator<Item = &Place> {
        self.filled.keys()
    }

    fn fill(&mut self, first: Place, size: Size) {
        self.sizes.insert(first, size);
        self.filled.extend(filled(first, size).map(|at| (at, first)));
    }

    /// The areas of more than one cell.
    fn areas(&self) -> impl Iterator<Item = Area> + '_ {
        self.sizes.iter().filter(|(_, size)| size.0 * size.1 > 1).map(|(first, size)| area_of(*first, *size))
    }
}

fn area_of(first: Place, size: Size) -> Area {
    (first.0, first.1, first.0 + size.0.max(1) - 1, first.1 + size.1.max(1) - 1)
}

/// The cells a formula fills besides its own.
fn filled(first: Place, size: Size) -> impl Iterator<Item = Place> {
    arrays::cells_of(area_of(first, size)).skip(1)
}

fn size_of(value: &Value) -> Option<Size> {
    match value {
        Value::AreaValue(rows) => Some((rows.len().max(1) as u32, rows.iter().map(Vec::len).max().unwrap_or(1).max(1) as u32)),
        Value::VecValue(items) if items.len() > 1 => None,
        _ => Some((1, 1)),
    }
}

/// The value in a row and a column, from 0; None beyond what there is.
fn part_of(value: &Value, row: usize, column: usize) -> Option<Value> {
    let item = match value {
        Value::AreaValue(rows) => rows.get(row)?.get(column)?,
        Value::VecValue(items) if column == 0 => items.get(row)?,
        value if (row, column) == (0, 0) => value,
        _ => return None,
    };
    // A blank cell shows as 0 where a formula gives it.
    Some(if matches!(item, Value::None) { Value::F64(0.0) } else { item.clone() })
}

/// Whether a formula gives one value whatever its cells hold, by its pattern.
fn gives_one(pattern: &str) -> bool {
    is_one_call(pattern.trim_start_matches(ARRAY), OF_ONE)
}

impl Cells {
    /// The cells filled are `now` from here on.
    fn set_spills(&mut self, now: Spills) {
        let before = std::mem::replace(&mut self.spills, now);
        let is_held = |cells: &Cells, at: &Place| cells.values.contains_key(at) || cells.formulas.contains(at) || cells.unreadable.contains(at);
        let gone: Vec<Place> = before.filled.keys().filter(|at| !self.spills.holds(**at) && !is_held(self, at)).copied().collect();
        let new: Vec<Place> = self.spills.filled.keys().filter(|at| !before.holds(**at) && !is_held(self, at)).copied().collect();
        for (cells, is) in [(gone, false), (new, true)] {
            cells.into_iter().for_each(|at| self.count(at, is));
        }
    }

    /// No cell is filled until they are worked out again.
    pub(super) fn forget_spills(&mut self) {
        self.set_spills(Spills::default());
    }

    /// Those the workbook was saved with, in `areas`.
    pub(super) fn seed_spills(&mut self, areas: impl Iterator<Item = Area>) {
        let mut spills = Spills::default();
        for area in areas.filter(|area| self.formulas.contains(&(area.0, area.1))) {
            spills.fill((area.0, area.1), (area.2 - area.0 + 1, area.3 - area.1 + 1));
        }
        self.set_spills(spills);
    }
}

impl LiveWorkbook {
    /// Whether a cell has a dynamic array formula.
    pub(super) fn is_dynamic(&self, (sheet, at): Key) -> bool {
        let state = self.state();
        let cells = &state.sheets[sheet];
        match cells.new.get(&at) {
            Some(new) => new.spills,
            None => cells.formulas.contains(&at) && self.facts.is_dynamic(self.sheets[sheet].name, at.0, at.1),
        }
    }

    /// The cell whose formula fills this one.
    pub(super) fn filled_by(&self, (sheet, at): Key) -> Option<Place> {
        self.state().sheets[sheet].spills.filled.get(&at).copied()
    }

    /// The cells a dynamic array formula in `first` fills; None without one, and when others are in the way.
    pub(super) fn spill_at(&self, (sheet, first): Key) -> Option<Area> {
        let state = self.state();
        state.sheets[sheet].spills.sizes.get(&first).filter(|size| size.0 > 0).map(|size| area_of(first, *size))
    }

    /// Whether other cells are in the way of what the formula in `first` fills.
    pub(super) fn is_blocked(&self, (sheet, first): Key) -> bool {
        self.state().sheets[sheet].spills.sizes.get(&first) == Some(&(0, 0))
    }

    /// Whether a formula that fills several cells has some in `area`.
    pub(super) fn has_spill_in(&self, sheet: usize, area: Area) -> bool {
        let _ = self.settle();
        let meets = |other: Area| other.0 <= area.2 && area.0 <= other.2 && other.1 <= area.3 && area.1 <= other.3;
        self.state().sheets[sheet].spills.areas().any(meets)
    }

    /// The formulas that may fill other cells.
    fn spilling(&self) -> Vec<Key> {
        let mut found = Vec::new();
        for sheet in 0..self.sheets.len() {
            if self.is_deleted(sheet) {
                continue;
            }
            let saved: Vec<Place> = self.facts.dynamic(self.sheets[sheet].name).map(|area| (area.0, area.1)).collect();
            let state = self.state();
            let cells = &state.sheets[sheet];
            let saved: Vec<Key> = saved.into_iter().filter(|at| cells.formulas.contains(at) && !cells.new.contains_key(at)).map(|at| (sheet, at)).collect();
            if cells.has_dynamic {
                found.extend(cells.new.iter().filter(|(_, new)| new.spills && !gives_one(new.parsed.pattern())).map(|(at, _)| (sheet, *at)));
            }
            drop(state);
            found.extend(saved.into_iter().filter(|key| !self.saved_parsed(*key).is_some_and(|parsed| gives_one(parsed.pattern()))));
        }
        found.sort_unstable();
        found
    }

    /// Works out which cells the dynamic array formulas fill, if that may have changed.
    pub(super) fn settle(&self) -> VbaResult<()> {
        {
            let mut state = self.state();
            // With manual calculation they stay as they are until the next one.
            if !state.spills_due || state.settling || state.calculating > 0 || state.manual.is_some() {
                return Ok(());
            }
            state.spills_due = false;
        }
        let formulas = self.spilling();
        let is_blank = |cells: &Cells| cells.spills.sizes.is_empty();
        if formulas.is_empty() && self.state().sheets.iter().all(is_blank) {
            return Ok(());
        }
        /// Ends the settling, by an error too, after which it is still to be done.
        struct Done<'a>(&'a LiveWorkbook, bool);
        impl Drop for Done<'_> {
            fn drop(&mut self) {
                let mut state = self.0.state();
                state.settling = false;
                state.spills_due |= !self.1;
            }
        }
        self.state().settling = true;
        let mut done = Done(self, false);
        for _ in 0..MOST_ROUNDS {
            let mut now: Vec<Spills> = self.state().sheets.iter().map(|_| Spills::default()).collect();
            for key in &formulas {
                let size = self.now().size(self, *key)?;
                if u64::from(size.0) * u64::from(size.1) > MOST_FILLED {
                    return Err(self.cannot_fill(*key, "it fills too many cells"));
                }
                let free = self.has_room(*key, size, &now[key.0]);
                if free && size != (1, 1) {
                    self.check_filled(*key, size)?;
                }
                now[key.0].fill(key.1, if free { size } else { (0, 0) });
            }
            let mut state = self.state();
            let mut same = true;
            for (cells, now) in state.sheets.iter_mut().zip(now) {
                if cells.spills.sizes != now.sizes {
                    same = false;
                    cells.set_spills(now);
                }
            }
            if same {
                drop(state);
                done.1 = true;
                return Ok(());
            }
            state.now = None;
        }
        Err(self.stop("Codcel can't work out which cells the formulas of the macro fill: each changes what another gives".to_string()))
    }

    /// Whether nothing is in the way of a formula that fills `size`.
    fn has_room(&self, (sheet, first): Key, size: Size, others: &Spills) -> bool {
        let area = area_of(first, size);
        if size == (1, 1) {
            return !others.holds(first);
        }
        if u64::from(first.0) + u64::from(size.0) - 1 > u64::from(LAST_ROW) || u64::from(first.1) + u64::from(size.1) - 1 > u64::from(LAST_COLUMN) {
            return false;
        }
        let in_table = self.names().tables.iter().any(|table| {
            let other = table.table.area;
            table.on == sheet && other.0 <= area.2 && area.0 <= other.2 && other.1 <= area.3 && area.1 <= other.3
        });
        let state = self.state();
        let cells = &state.sheets[sheet];
        !in_table && filled(first, size).all(|at| !cells.values.contains_key(&at) && !cells.formulas.contains(&at) && !cells.unreadable.contains(&at) && !others.holds(at))
    }

    /// An error for cells that other formulas don't read as they are now.
    fn check_filled(&self, (sheet, first): Key, size: Size) -> VbaResult<()> {
        let is_new = |at: &Place| !self.state().sheets[sheet].spills.holds(*at);
        filled(first, size).filter(is_new).try_for_each(|at| self.check(sheet, at, false)).map_err(|error| self.stop(error.description))
    }

    fn cannot_fill(&self, (sheet, at): Key, why: &str) -> crate::error::VbaError {
        self.stop(format!("Codcel can't calculate the formula in {}!{}{}: {why}", self.tab(sheet), column_letters(at.1), at.0))
    }

    /// An error for a formula calculated on its own, with manual calculation, that fills other cells.
    pub(super) fn check_one(&self, calculation: &Calculation, key: Key) -> VbaResult<()> {
        if !self.is_dynamic(key) || calculation.size(self, key)? == (1, 1) {
            return Ok(());
        }
        Err(self.cannot_fill(key, "with manual calculation, one that fills other cells is calculated only with the whole workbook"))
    }

    /// Whether it is one that was saved filling several cells.
    pub(super) fn is_saved_spill(&self, sheet: usize, at: Place) -> bool {
        !self.state().sheets[sheet].new.contains_key(&at) && self.facts.dynamic_at(self.sheets[sheet].name, at.0, at.1).is_some_and(|area| (area.0, area.1) != (area.2, area.3))
    }

    /// With manual calculation the cells filled aren't worked out again when they move.
    pub(super) fn check_moving_spills(&self) -> VbaResult<()> {
        let is_filling = self.state().sheets.iter().any(|cells| cells.spills.areas().next().is_some());
        if self.is_manual() && is_filling {
            return Err(failed("Codcel can't move cells with manual calculation while a dynamic array formula fills several"));
        }
        Ok(())
    }

    /// The cells the formulas fill that a macro wrote, or that a saved one no longer fills: where each is, and its value.
    pub(super) fn filled_now(&self, sheet: usize) -> Vec<(Place, Variant)> {
        let saved: Vec<Area> = self.facts.dynamic(self.sheets[sheet].name).collect();
        let (mut cells, state) = (Vec::new(), self.state());
        let held = &state.sheets[sheet];
        for (first, size) in &held.spills.sizes {
            if held.new.contains_key(first) {
                cells.extend(filled(*first, *size));
            }
        }
        // Not those of a formula that is still there: they are what it gives.
        let is_there = |area: &Area| held.formulas.contains(&(area.0, area.1)) && !held.new.contains_key(&(area.0, area.1));
        for area in saved.iter().filter(|area| !is_there(area)) {
            cells.extend(arrays::cells_of(*area).skip(1).filter(|at| !held.is_used(*at)));
        }
        drop(state);
        cells.sort_unstable();
        cells.dedup();
        cells.into_iter().map(|at| (at, self.read(sheet, at).unwrap_or(Variant::Error(2015)))).collect()
    }
}

impl Parsed {
    /// The value of a dynamic array formula in the cell `at` that was saved filling `area`, as rows and columns.
    fn in_rows(&self, value: Value, at: Place, area: Option<Area>) -> Value {
        match self.shaped(value, at) {
            // What Codcel gives as a list was a row or a column when the workbook was saved.
            Value::VecValue(items) if area.is_some_and(|area| area.0 == area.2 && area.1 < area.3) => Value::AreaValue(vec![items]),
            Value::VecValue(items) if area.is_some() || self.gives_columns() => Value::AreaValue(items.into_iter().map(|item| vec![item]).collect()),
            value => value,
        }
    }

    /// Whether it is one call of a function whose list is a column.
    fn gives_columns(&self) -> bool {
        is_one_call(self.pattern(), &["FILTER", "SORT", "SORTBY", "UNIQUE", "SEQUENCE"]) && !self.pattern().contains("«1x")
    }
}

impl Calculation {
    /// All that a dynamic array formula gives.
    fn all_of(&self, book: &LiveWorkbook, key: Key) -> VbaResult<std::sync::Arc<Value>> {
        if let Some(whole) = self.array(key) {
            return Ok(whole);
        }
        self.calculated(book, key)?;
        // Without one, its only value.
        Ok(match self.array(key) {
            Some(whole) => whole,
            None => std::sync::Arc::new(self.calculated(book, key)?),
        })
    }

    fn size(&self, book: &LiveWorkbook, key: Key) -> VbaResult<Size> {
        let whole = self.all_of(book, key)?;
        size_of(&whole).ok_or_else(|| book.cannot_fill(key, "Codcel doesn't know whether what it gives is a row or a column"))
    }

    /// The value a dynamic array formula shows in its own cell. `value` is all it gives.
    pub(super) fn first_of(&self, book: &LiveWorkbook, key: Key, value: Value, parsed: &Parsed, saved: Option<Area>) -> Value {
        let whole = parsed.in_rows(value, key.1, saved);
        let first = part_of(&whole, 0, 0).unwrap_or(Value::Error(ExcelError::Calc));
        self.keep_array(key, std::sync::Arc::new(whole));
        if book.is_blocked(key) { Value::Error(ExcelError::Spill) } else { first }
    }

    /// The value of a cell that the formula in `first` fills.
    pub(super) fn filled(&self, book: &LiveWorkbook, (sheet, at): Key, first: Place) -> VbaResult<Value> {
        if self.array((sheet, first)).is_none() && self.is_open((sheet, first)) {
            return Err(book.stop_for((sheet, first), "it refers to itself, or to a cell that refers to it"));
        }
        let whole = self.all_of(book, (sheet, first))?;
        // It gives fewer when it is being worked out which it fills.
        Ok(part_of(&whole, (at.0 - first.0) as usize, (at.1 - first.1) as usize).unwrap_or(Value::None))
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn some_formulas_give_one_value() {
        for (pattern, one) in [
            ("SUM((«3x1»>1)*«3x1»)", true),
            ("SUM(«3x1»)*«3x1»", false),
            ("XLOOKUP(«c»,«9x1»,«9x2»)", false),
            ("XLOOKUP(«3x1»,«9x1»,«9x1»)", false),
            ("SORT(«3x1»)", false),
        ] {
            assert_eq!(gives_one(&format!("{ARRAY}{pattern}")), one, "{pattern}");
        }
    }

    #[test]
    fn a_value_fills_as_many_cells_as_it_has() {
        let row = |values: &[f64]| values.iter().map(|n| Value::F64(*n)).collect::<Vec<_>>();
        let area = Value::AreaValue(vec![row(&[1.0, 2.0]), row(&[3.0, 4.0])]);
        assert_eq!((size_of(&area), size_of(&Value::F64(1.0))), (Some((2, 2)), Some((1, 1))));
        assert_eq!(size_of(&Value::VecValue(row(&[1.0, 2.0]))), None);
        assert_eq!((part_of(&area, 1, 0), part_of(&area, 2, 0)), (Some(Value::F64(3.0)), None));
        let mut spills = Spills::default();
        spills.fill((2, 6), (3, 1));
        assert!(spills.holds((4, 6)) && !spills.holds((2, 6)) && !spills.holds((5, 6)));
        assert_eq!(spills.areas().collect::<Vec<_>>(), [(2, 6, 4, 6)]);
    }
}
