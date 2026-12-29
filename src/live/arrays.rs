//! Array formulas a macro writes in several cells, `Range("D1:D3").FormulaArray = "=A1:A3*B1:B3"`.
//!
//! Each of the cells has the formula, whose references are those of the first cell, with its own place in the array.
//! That place is in the text of the formula, so that it goes where the text goes.

use std::borrow::Cow;
use std::collections::{BTreeSet, HashMap, HashSet};

use codcel_calculation_engine::excel_error::ExcelError;
use codcel_calculation_engine::value::Value;

use super::formulas::{NewFormula, ARRAY};
use super::moves::{failed, Content, Held, LAST_COLUMN, LAST_ROW};
use super::{within, Area, LiveWorkbook, Place};
use crate::error::{VbaError, VbaResult};

/// What is around the place in the text.
const PLACE: char = '\u{E00A}';

/// What comes after [`ARRAY`] in the text of a dynamic array formula, which fills the cells it needs.
pub(super) const SPILLS: char = '\u{E00B}';

/// What the text of a dynamic array formula starts with.
pub(super) const DYNAMIC: &str = "\u{E001}\u{E00B}";

/// The place of a cell in an array, from 0, and the size of that.
#[derive(Debug, Clone, Copy, PartialEq)]
pub(super) struct Part {
    row: u32,
    column: u32,
    rows: u32,
    columns: u32,
}

impl Part {
    /// The part of the cell `at` in the array in `area`; None for an array of one cell.
    pub(super) fn of(area: Area, at: Place) -> Option<Part> {
        let part = Part { row: at.0 - area.0, column: at.1 - area.1, rows: area.2 - area.0 + 1, columns: area.3 - area.1 + 1 };
        ((part.rows, part.columns) != (1, 1)).then_some(part)
    }

    /// The first cell of the array of which the cell `at` is this part.
    pub(super) fn first(&self, at: Place) -> Place {
        (at.0.saturating_sub(self.row).max(1), at.1.saturating_sub(self.column).max(1))
    }

    pub(super) fn area(&self, at: Place) -> Area {
        let (row, column) = self.first(at);
        (row, column, (row + self.rows - 1).min(LAST_ROW), (column + self.columns - 1).min(LAST_COLUMN))
    }

    /// The value of the cell: one row or column fills them all, and beyond more there is #N/A. None for a list,
    /// which can be a row or a column.
    pub(super) fn pick(&self, value: &Value) -> Option<Value> {
        let shown = |value: &Value| if matches!(value, Value::None) { Value::F64(0.0) } else { value.clone() };
        let line = |own: u32, count: usize| if count == 1 { 0 } else { own as usize };
        match value {
            Value::VecValue(_) => None,
            Value::AreaValue(rows) => {
                let cell = rows.get(line(self.row, rows.len())).and_then(|row| row.get(line(self.column, row.len())));
                Some(cell.map_or(Value::Error(ExcelError::Na), shown))
            }
            value => Some(shown(value)),
        }
    }
}

/// What the text of an array formula says besides the formula.
#[derive(Debug, Clone, Copy, PartialEq, Default)]
pub(super) struct Kept {
    pub(super) part: Option<Part>,
    pub(super) spills: bool,
}

/// What is said besides the formula in a text, and the text without it.
pub(super) fn split(text: &str) -> (Kept, Cow<'_, str>) {
    if let Some(formula) = text.strip_prefix(ARRAY).and_then(|rest| rest.strip_prefix(SPILLS)) {
        return (Kept { spills: true, part: None }, format!("{ARRAY}{formula}").into());
    }
    let (part, text) = split_part(text);
    (Kept { part, spills: false }, text)
}

/// The text of an array formula with what [`split`] took from it.
pub(super) fn with_kept(text: &str, kept: Kept) -> String {
    match text.strip_prefix(ARRAY) {
        Some(formula) if kept.spills => format!("{ARRAY}{SPILLS}{formula}"),
        _ => with_part(text, kept.part),
    }
}

fn split_part(text: &str) -> (Option<Part>, Cow<'_, str>) {
    let found = text.strip_prefix(ARRAY).and_then(|rest| rest.strip_prefix(PLACE)).and_then(|rest| rest.split_once(PLACE));
    let Some((numbers, formula)) = found else { return (None, text.into()) };
    let numbers: Vec<u32> = numbers.split(' ').filter_map(|number| number.parse().ok()).collect();
    let [row, column, rows, columns] = numbers[..] else { return (None, text.into()) };
    (Some(Part { row, column, rows, columns }), format!("{ARRAY}{formula}").into())
}

/// The text of an array formula, `text`, with a part.
pub(super) fn with_part(text: &str, part: Option<Part>) -> String {
    let (Some(Part { row, column, rows, columns }), Some(formula)) = (part, text.strip_prefix(ARRAY)) else { return text.to_string() };
    format!("{ARRAY}{PLACE}{row} {column} {rows} {columns}{PLACE}{formula}")
}

/// The text of the array formula `formula`, in R1C1 form, of the cells `area` as the cell `at` has it.
pub(crate) fn text_in_array(formula: &str, area: Area, at: Place, dynamic: bool) -> String {
    if dynamic {
        return format!("{ARRAY}{SPILLS}{formula}");
    }
    with_part(&format!("{ARRAY}{formula}"), Part::of(area, at))
}

fn meet(a: &Area, b: &Area) -> bool {
    a.0 <= b.2 && b.0 <= a.2 && a.1 <= b.3 && b.1 <= a.3
}

pub(super) fn cells_of(area: Area) -> impl Iterator<Item = Place> {
    (area.0..=area.2).flat_map(move |row| (area.1..=area.3).map(move |column| (row, column)))
}

/// Excel's error for a change to some cells of an array only.
pub(super) fn part_of_an_array() -> VbaError {
    failed("You can't change part of an array.")
}

/// What was copied of a cell in `from`: Excel makes an array of the cells copied, also when they are only some of one.
pub(super) fn as_copied(held: &mut Held, at: Place, from: Area) {
    let Content::Formula(text, _) = &mut held.content else { return };
    if let (Some(part), formula) = split_part(text) {
        let whole = part.area(at);
        let copied = (whole.0.max(from.0), whole.1.max(from.1), whole.2.min(from.2), whole.3.min(from.3));
        *text = with_part(&formula, Part::of(copied, at));
    }
}

impl LiveWorkbook {
    /// The array of several cells that a cell is in.
    pub(super) fn array_at(&self, sheet: usize, at: Place) -> Option<Area> {
        let state = self.state();
        let cells = &state.sheets[sheet];
        match cells.new.get(&at) {
            Some(new) => new.part.map(|part| part.area(at)),
            None if !cells.formulas.contains(&at) => None,
            None => self.facts.array_of(self.sheets[sheet].name, at.0, at.1),
        }
    }

    /// The arrays of several cells with cells in one of `areas`.
    pub(super) fn arrays_in(&self, sheet: usize, areas: &[Area]) -> Vec<Area> {
        let state = self.state();
        let cells = &state.sheets[sheet];
        let mut found = BTreeSet::new();
        if cells.has_arrays {
            found.extend(cells.new.iter().filter_map(|(at, new)| Some(new.part?.area(*at))));
        }
        // Those the workbook was saved with, if no macro has changed them.
        let is_there = |area: &Area| {
            let first = (area.0, area.1);
            cells.formulas.contains(&first) && !cells.new.contains_key(&first)
        };
        found.extend(self.facts.arrays(self.sheets[sheet].name).filter(is_there));
        found.retain(|array| areas.iter().any(|area| meet(array, area)));
        found.into_iter().collect()
    }

    /// Excel's error when only some cells of an array are in `areas`, but for the arrays in `beside`.
    pub(super) fn check_arrays(&self, sheet: usize, areas: &[Area], beside: Option<Area>) -> VbaResult<()> {
        let is_whole = |array: &Area| {
            areas.iter().any(|area| within(area, (array.0, array.1)) && within(area, (array.2, array.3)))
                || cells_of(*array).all(|at| areas.iter().any(|area| within(area, at)))
        };
        let is_beside = |array: &Area| beside.is_some_and(|area| within(&area, (array.0, array.1)) && within(&area, (array.2, array.3)));
        let arrays = self.arrays_in(sheet, areas);
        if arrays.iter().all(|array| is_whole(array) || is_beside(array)) { Ok(()) } else { Err(part_of_an_array()) }
    }

    /// The error of `method`, which would paste on `pasted` some cells of an array only: Excel raises the events of
    /// `changed` first, and says another thing after a handler.
    pub(super) fn check_pasted(&self, method: &str, sheet: usize, pasted: &[Area], beside: Option<Area>, changed: &[(usize, Vec<Area>)]) -> VbaResult<()> {
        let Err(error) = self.check_arrays(sheet, pasted, beside) else { return Ok(()) };
        let error = self.refused(changed, error);
        Err(if error.is_pending() || error == part_of_an_array() { error } else { failed(&format!("{method} class failed")) })
    }

    /// Excel's error when the cells `changed`, each with its new formula, are only some of an array, unless `whole`
    /// is false; and an error when only some cells get an array.
    pub(super) fn check_whole<'a>(&self, sheet: usize, changed: impl Iterator<Item = (Place, Option<&'a NewFormula>)>, whole: bool) -> VbaResult<()> {
        let (mut cells, mut made) = (HashSet::new(), HashMap::<Area, u64>::new());
        for (at, new) in changed {
            cells.insert(at);
            if let Some(part) = new.and_then(|new| new.part) {
                *made.entry(part.area(at)).or_default() += 1;
            }
        }
        let size = |area: &Area| u64::from(area.2 - area.0 + 1) * u64::from(area.3 - area.1 + 1);
        if made.iter().any(|(area, count)| size(area) != *count) {
            return Err(failed("Codcel can't put only some cells of an array formula in these cells"));
        }
        // Those of an array that a macro changes one by one, but all of them.
        let is_open = |at: &Place| self.state().changing.iter().any(|(on, area)| *on == sheet && within(area, *at));
        if whole && cells.iter().any(|at| !is_open(at) && self.array_at(sheet, *at).is_some_and(|array| cells_of(array).any(|at| !cells.contains(&at)))) {
            return Err(part_of_an_array());
        }
        Ok(())
    }

    /// The arrays all of whose cells are in `changes`, by sheet, which can be changed one by one.
    pub(super) fn whole_in(&self, changes: &[(usize, Place)]) -> Vec<(usize, Area)> {
        let cells: HashSet<&(usize, Place)> = changes.iter().collect();
        let arrays: BTreeSet<(usize, Area)> = changes.iter().filter_map(|(on, at)| Some((*on, self.array_at(*on, *at)?))).collect();
        arrays.into_iter().filter(|(on, area)| cells_of(*area).all(|at| cells.contains(&(*on, at)))).collect()
    }

    /// Excel's error for a method that takes no cells of an array.
    pub(super) fn check_no_arrays(&self, sheet: usize, area: Area) -> VbaResult<()> {
        if self.arrays_in(sheet, &[area]).is_empty() && !self.has_spill_in(sheet, area) { Ok(()) } else { Err(part_of_an_array()) }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_part_is_in_the_text() {
        let text = format!("{ARRAY}RC[-3]:R[2]C[-3]*2");
        assert_eq!(split(&text), (Kept::default(), text.as_str().into()));
        let part = Part::of((2, 4, 4, 4), (3, 4)).unwrap();
        let written = with_part(&text, Some(part));
        assert_eq!(split(&written), (Kept { part: Some(part), spills: false }, text.as_str().into()));
        let spills = text_in_array("RC[-3]:R[2]C[-3]*2", (2, 4, 4, 4), (2, 4), true);
        assert_eq!(split(&spills), (Kept { part: None, spills: true }, text.as_str().into()));
        assert_eq!(with_kept(&text, split(&spills).0), spills);
        assert_eq!((part.first((13, 6)), part.area((13, 6))), ((12, 6), (12, 6, 14, 6)));
        assert_eq!(Part::of((2, 4, 2, 4), (2, 4)), None);
    }

    #[test]
    fn a_row_or_column_fills_the_cells_and_beyond_more_is_na() {
        let number = Value::F64;
        let column = Value::AreaValue(vec![vec![number(1.0)], vec![Value::None]]);
        let at = |row, column| Part::of((1, 1, 3, 2), (row, column)).unwrap();
        assert_eq!(at(1, 2).pick(&column), Some(number(1.0)));
        assert_eq!(at(2, 1).pick(&column), Some(number(0.0)));
        assert_eq!(at(3, 1).pick(&column), Some(Value::Error(ExcelError::Na)));
        assert_eq!(at(3, 2).pick(&Value::AreaValue(vec![vec![number(5.0), number(6.0)]])), Some(number(6.0)));
        assert_eq!(at(3, 2).pick(&number(7.0)), Some(number(7.0)));
        assert_eq!(at(1, 1).pick(&Value::VecValue(vec![number(1.0), number(2.0)])), None);
    }
}
