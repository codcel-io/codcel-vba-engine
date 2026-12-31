//! Cells copied, filled, merged or put in another order. What a cell holds goes with its number
//! format. A formula can only go where the workbook had the same one when it was saved, unless its
//! text is in a macro's code: the calculations of the generated project are of those formulas.

use super::faces::Carried;
use super::tables::By;
use super::formulas::NewFormula;
use super::{unreadable, within, Area, LiveWorkbook, Place, Range, MOST_CELLS};
use crate::entry::{number_in, Look};
use crate::error::{VbaError, VbaResult};
use crate::range::column_letters;
use crate::variant::{Variant, MAX_COLUMNS, MAX_ROWS};
use codcel_calculation_engine::value::Value;
use std::sync::Arc;

pub(super) const LAST_ROW: u32 = MAX_ROWS as u32;
pub(super) const LAST_COLUMN: u32 = MAX_COLUMNS as u32;

/// What a cell holds: a value, Empty for none, or a formula in R1C1 form, without `=`, with the
/// value it brings while the calculation is manual.
#[derive(Debug, Clone, PartialEq)]
pub(super) enum Content {
    Value(Variant),
    Formula(String, Option<Value>),
}

impl Content {
    pub(super) fn is_blank(&self) -> bool {
        *self == Content::Value(Variant::Empty)
    }
}

#[derive(Debug, Clone, PartialEq)]
pub(super) struct Held {
    pub(super) content: Content,
    pub(super) look: Look,
}

/// A change of a cell: None for what stays.
pub(super) struct Put {
    pub(super) at: Place,
    pub(super) content: Option<Content>,
    pub(super) look: Option<Look>,
}

impl Put {
    pub(super) fn held(at: Place, held: Held) -> Put {
        Put { at, content: Some(held.content), look: Some(held.look) }
    }
}

/// `Paste:=`, `Operation:=`, `SkipBlanks:=` and `Transpose:=`.
pub(super) struct Paste {
    pub(super) kind: i32,
    pub(super) operation: i32,
    pub(super) skip_blanks: bool,
    pub(super) transpose: bool,
    /// By `PasteSpecial`, which pastes the formulas of several areas too.
    pub(super) special: bool,
}

pub(super) const PASTE_ALL: i32 = -4104;
const PASTE_VALUES: i32 = -4163;
pub(super) const PASTE_FORMATS: i32 = -4122;
pub(super) const PASTE_FORMULAS: i32 = -4123;
const PASTE_VALUES_AND_FORMATS: i32 = 12;
const PASTE_FORMULAS_AND_FORMATS: i32 = 11;
/// All but the borders, all with the source's theme, and all with merged conditional formats.
const PASTE_ALL_BUT: [i32; 3] = [7, 13, 14];
/// Validation and column widths, which aren't in the results.
const PASTE_NOTHING: [i32; 2] = [6, 8];
const PASTE_COMMENTS: i32 = -4144;

pub(super) const NO_OPERATION: i32 = -4142;
const ADD: i32 = 2;
const SUBTRACT: i32 = 3;
const MULTIPLY: i32 = 4;
const DIVIDE: i32 = 5;

pub(super) fn failed(text: &str) -> VbaError {
    VbaError::with_description(1004, text)
}

/// Formulas are the same whatever their case and the spaces outside their texts.
pub(super) fn same_formula(a: &str, b: &str) -> bool {
    let plain = |text: &str| {
        let mut quoted = false;
        let mut out = String::new();
        for c in text.chars() {
            quoted ^= c == '"';
            if quoted || !c.is_whitespace() {
                out.extend(if quoted { vec![c] } else { c.to_lowercase().collect() });
            }
        }
        out
    };
    plain(a) == plain(b)
}

/// The areas of a Range, as places.
pub(crate) fn areas(range: &Range) -> VbaResult<Vec<Area>> {
    let area = |r: &Range| {
        let (top, left) = r.origin?;
        Some((top, left, top + r.rows().max(1) as u32 - 1, left + r.columns().max(1) as u32 - 1))
    };
    range.areas().iter().map(area).collect::<Option<_>>().ok_or_else(crate::range::application_error)
}

pub(super) fn is_one(area: Area) -> bool {
    (area.0, area.1) == (area.2, area.3)
}

/// The rows (or columns) of the areas copied: first ones and how many.
type Runs = Vec<(u32, u32)>;

fn place(runs: &Runs, mut at: u32) -> u32 {
    for (first, count) in runs {
        if at < *count {
            return first + at;
        }
        at -= count;
    }
    0
}

/// The rows and columns of areas that can be copied together: those with the same rows or the
/// same columns.
pub(super) fn runs(areas: &[Area]) -> VbaResult<(Runs, Runs)> {
    let rows = |a: &Area| (a.0, a.2 - a.0 + 1);
    let columns = |a: &Area| (a.1, a.3 - a.1 + 1);
    let one = |all: &Runs| all.iter().all(|r| *r == all[0]);
    let (mut down, mut across): (Runs, Runs) = (areas.iter().map(rows).collect(), areas.iter().map(columns).collect());
    match (one(&down), one(&across)) {
        (true, _) => {
            down.truncate(1);
            across.sort_unstable();
        }
        (false, true) => {
            across.truncate(1);
            down.sort_unstable();
        }
        _ => return Err(failed("This action won't work on multiple selections.")),
    }
    Ok((down, across))
}

/// A number as it is in a cell, whatever its format; a text that is one counts too.
fn numeric(value: &Variant) -> Option<f64> {
    match value {
        Variant::String(text) => number_in(&text.to_string_lossy()),
        Variant::Boolean(_) | Variant::Error(_) | Variant::Empty => None,
        other => crate::convert::c_dbl(other).ok(),
    }
}

/// What `Operation:=` makes of a target; None when it stays as it is.
fn operate(operation: i32, source: &Variant, target: &Variant) -> Option<Variant> {
    let blank = |v: &Variant| *v == Variant::Empty;
    if blank(source) && blank(target) {
        return None;
    }
    let number = |v: &Variant| if blank(v) { Some(0.0) } else { numeric(v) };
    let (from, to) = (number(source)?, number(target)?);
    let result = match operation {
        ADD => to + from,
        SUBTRACT => to - from,
        MULTIPLY => to * from,
        _ if from == 0.0 => return Some(Variant::Error(2007)),
        _ => to / from,
    };
    Some(if result.is_finite() { Variant::Double(result) } else { Variant::Error(2036) })
}

impl LiveWorkbook {
    /// What a cell holds; for a formula with `values` its value, and a value then as a plain number.
    pub(super) fn held(&self, sheet: usize, at: Place, values: bool) -> VbaResult<Held> {
        self.open(sheet)?;
        let name = self.sheets[sheet].name;
        let (has_formula, look, value, new) = {
            let mut state = self.state();
            let cells = &mut state.sheets[sheet];
            if cells.unreadable.contains(&at) {
                return Err(unreadable(name, at));
            }
            let look = self.look(cells, sheet, at);
            // One that a formula in another cell fills has a value, and nothing to copy or move.
            let is_filled = values && cells.spills.holds(at) && !cells.values.contains_key(&at);
            (is_filled || cells.formulas.contains(&at), look, cells.values.get(&at).cloned().unwrap_or_default(), cells.new.get(&at).cloned())
        };
        // An error typed into a cell, which the generated code gives as a formula.
        let typed_error = has_formula && new.is_none() && self.facts.is_constant(name, at.0, at.1);
        let value = match (has_formula, values || typed_error) {
            (true, false) => {
                let own = new.map(|new| new.text.clone()).or_else(|| self.facts.r1c1(name, at.0, at.1));
                let formula = own.ok_or_else(|| {
                    failed(&format!("Codcel can't copy or move the formula of {name}!{}{}", column_letters(at.1), at.0))
                })?;
                let brings = if self.is_manual() { Some(self.shown((sheet, at))?) } else { None };
                return Ok(Held { content: Content::Formula(formula, brings), look });
            }
            (true, true) => match self.read(sheet, at)? {
                value if values || matches!(value, Variant::Error(_)) => value,
                _ => return Err(failed(&format!("Codcel can't copy or move the formula of {name}!{}{}", column_letters(at.1), at.0))),
            },
            (false, _) => value,
        };
        Ok(match value {
            // The format of a date that isn't known to be one.
            Variant::Date(n) => Held { content: Content::Value(Variant::Double(n)), look: if look == Look::General { Look::KeptDate } else { look } },
            Variant::Currency(c) if values => Held { content: Content::Value(Variant::Double(c.to_f64())), look },
            value => Held { content: Content::Value(value), look },
        })
    }

    /// Makes the changes, or none when one of them can't be made.
    pub(super) fn put(&self, sheet: usize, puts: Vec<Put>) -> VbaResult<()> {
        self.put_checked(sheet, puts, true)
    }

    /// [`LiveWorkbook::put`], which without `whole` doesn't look whether all cells of an array change.
    pub(super) fn put_checked(&self, sheet: usize, puts: Vec<Put>, whole: bool) -> VbaResult<()> {
        self.open(sheet)?;
        let (mut changes, mut brought) = (Vec::with_capacity(puts.len()), Vec::new());
        for mut put in puts {
            let at = put.at;
            let new = match &put.content {
                Some(Content::Formula(formula, _)) => self.check_formula(sheet, at, formula)?,
                _ => None,
            };
            let same = {
                let state = self.state();
                let cells = &state.sheets[sheet];
                match &put.content {
                    None => true,
                    Some(_) if cells.unreadable.contains(&at) => false,
                    Some(Content::Formula(..)) => {
                        cells.formulas.contains(&at) && cells.new.get(&at) == new.as_ref()
                    }
                    Some(Content::Value(value)) => {
                        !cells.formulas.contains(&at) && cells.values.get(&at).unwrap_or(&Variant::Empty) == value
                    }
                }
            };
            if let Some(Content::Formula(_, brings)) = &put.content {
                brought.extend(brings.clone().map(|value| ((sheet, at), value)));
            }
            if same {
                put.content = None;
            } else if let Some(content) = &put.content {
                self.check(sheet, at, content.is_blank())?;
                if !content.is_blank() && self.is_covered(sheet, at) {
                    return Err(failed("Codcel can't fill or move cells to where others are merged"));
                }
            }
            if put.content.is_some() || put.look.is_some() {
                changes.push((put, new));
            }
        }
        self.check_whole(sheet, changes.iter().filter(|(put, _)| put.content.is_some()).map(|(put, new)| (put.at, new.as_deref())), whole)?;
        for (put, new) in changes {
            // Which of the formats like it isn't kept.
            if put.look.is_some_and(|look| !matches!(look, Look::General | Look::Text)) {
                self.state().sheets[sheet].unsure.insert(put.at);
            }
            self.set(sheet, put.at, put.content, put.look, new);
        }
        self.give(brought);
        Ok(())
    }

    /// The formula as one of those in the macros' code; None when the workbook was saved with it in
    /// the cell. An error for any other.
    pub(super) fn check_formula(&self, sheet: usize, at: Place, formula: &str) -> VbaResult<Option<Arc<NewFormula>>> {
        let name = self.sheets[sheet].name;
        // The calculation of the saved formula has the cells its names referred to then.
        let is_same = self.facts.r1c1(name, at.0, at.1).is_some_and(|saved| same_formula(&saved, formula));
        if is_same && !self.has_moved_name(formula) {
            return Ok(None);
        }
        let known = self.known_on(formula, sheet);
        // `Formula2` with a formula that is the same to Excel as the plain one.
        if let Some(plain) = known.as_ref().filter(|new| new.text != formula) {
            return self.check_formula(sheet, at, &plain.text);
        }
        let why = match known {
            Some(new) => match self.why_not(&new, sheet, at) {
                None => return Ok(Some(new)),
                Some(why) => why,
            },
            None => "a macro can write a formula whose text Codcel finds by reading its code (a loop of unknown length may add to it 20 times), or one of those a cell had when the workbook was saved".to_string(),
        };
        let name = self.tab(sheet);
        Err(failed(&format!("Codcel can't put this formula in {name}!{}{}: {why}", column_letters(at.1), at.0)))
    }

    /// The last row and column in use of a sheet, at least 1.
    pub(super) fn last(&self, sheet: usize) -> Place {
        let state = self.state();
        let last = |lines: &std::collections::BTreeMap<u32, usize>| lines.last_key_value().map_or(1, |(line, _)| *line);
        (last(&state.sheets[sheet].rows), last(&state.sheets[sheet].columns))
    }

    /// `area` with whole columns and rows only as far as the last cells in use.
    pub(super) fn in_use(&self, sheet: usize, area: Area) -> Area {
        let (row, column) = self.last(sheet);
        let bottom = if (area.0, area.2) == (1, LAST_ROW) { row } else { area.2 };
        let right = if (area.1, area.3) == (1, LAST_COLUMN) { column } else { area.3 };
        (area.0, area.1, bottom, right)
    }

    /// Pastes the cells of `from` on `to`, and gives the area they fill.
    pub(super) fn paste(&self, (source, from): (usize, &[Area]), (target, to): (usize, Area), how: &Paste) -> VbaResult<Vec<Area>> {
        let (down, across) = runs(from)?;
        let total = |runs: &Runs| runs.iter().map(|(_, count)| count).sum::<u32>();
        let (mut height, mut width) = (total(&down), total(&across));
        let whole = (height == LAST_ROW, width == LAST_COLUMN);
        if how.transpose {
            (height, width) = (width, height);
        }
        // One cell stands for the size of the source, and more for the source repeated.
        let repeated = |size: u32, cells: u32| if cells == 1 { Some(size) } else { cells.is_multiple_of(size).then_some(cells) };
        let (rows, columns) =
            repeated(height, to.2 - to.0 + 1).zip(repeated(width, to.3 - to.1 + 1)).unwrap_or((height, width));
        if to.0 + rows - 1 > LAST_ROW || to.1 + columns - 1 > LAST_COLUMN || (how.transpose && (whole.0 || whole.1)) {
            return Err(failed("You can't paste this here because the Copy area and paste area aren't the same size.\n\nSelect just one cell in the paste area or an area that's the same size, and try pasting again."));
        }
        let pasted = (to.0, to.1, to.0 + rows - 1, to.1 + columns - 1);
        let (used, there) = (self.last(source), self.last(target));
        let height_used = if whole.0 { used.0.max(there.0) } else { height };
        let width_used = if whole.1 { used.1.max(there.1) } else { width };
        let (rows, columns) = (if whole.0 { height_used } else { rows }, if whole.1 { width_used } else { columns });
        if u64::from(rows) * u64::from(columns) > MOST_CELLS {
            return Err(failed("Codcel can't copy so many cells"));
        }

        let kind = if PASTE_ALL_BUT.contains(&how.kind) { PASTE_ALL } else { how.kind };
        let formats = matches!(kind, PASTE_ALL | PASTE_FORMATS | PASTE_VALUES_AND_FORMATS | PASTE_FORMULAS_AND_FORMATS);
        let values = matches!(kind, PASTE_VALUES | PASTE_VALUES_AND_FORMATS | PASTE_FORMATS);
        if PASTE_NOTHING.contains(&kind) {
            return Ok(vec![pasted]);
        }
        if !formats && !matches!(kind, PASTE_VALUES | PASTE_FORMULAS | PASTE_COMMENTS) {
            return Err(failed("PasteSpecial method of Range class failed"));
        }
        if !matches!(how.operation, NO_OPERATION | ADD | SUBTRACT | MULTIPLY | DIVIDE) {
            return Err(failed("PasteSpecial method of Range class failed"));
        }
        if kind == PASTE_ALL && from.iter().any(|area| self.has_whole_table(source, *area)) {
            return Err(failed("Codcel can't copy all of a table with its headings, which makes a new table: copy its values, or its DataBodyRange"));
        }
        let operates = how.operation != NO_OPERATION && kind != PASTE_FORMATS;
        let brings = (matches!(kind, PASTE_ALL | PASTE_FORMATS), values || kind == PASTE_ALL);
        let merged = self.merged_by(&super::merged::Pasted { source: (source, from), to: (target, pasted), named: to, transpose: how.transpose, brings: (brings.0, brings.1 && kind != PASTE_FORMATS) });
        let merged = if kind == PASTE_COMMENTS { self.merged(target) } else { merged? };
        let is_merged = self.has_merged_in(target, &pasted) || from.iter().any(|area| self.has_merged_in(source, area));
        if is_merged && kind != PASTE_COMMENTS && (operates || how.skip_blanks) {
            return Err(failed("Codcel can't paste with an operation, or without the blanks, where cells are merged"));
        }
        // While a filter is on one cell goes to the cells that show, and as many as were copied to all.
        let shown = if (rows, columns) == (height_used, width_used) || !self.filters(target, &[pasted]) {
            vec![pasted]
        } else if (height, width) == (1, 1) {
            self.showing(target, vec![pasted])
        } else {
            return Err(failed("Codcel can't paste cells repeated where a filter hides rows"));
        };
        if is_merged && shown != [pasted] {
            return Err(failed("Codcel can't paste merged cells where a filter hides rows"));
        }

        // The cell that each of the target's cells is pasted from.
        let origin = |at: Place| {
            let (row, column) = ((at.0 - to.0) % height_used, (at.1 - to.1) % width_used);
            let (r, c) = if how.transpose { (column, row) } else { (row, column) };
            (place(&down, r), place(&across, c))
        };
        if kind == PASTE_COMMENTS {
            let cells = (0..rows).flat_map(|row| (0..columns).map(move |column| (to.0 + row, to.1 + column)));
            let cells = cells.filter(|at| shown.iter().any(|area| super::within(area, *at)));
            self.bring_notes(target, self.notes_of(source, target, cells.map(|at| (origin(at), at))));
            return Ok(shown);
        }
        // All of them before the first change: the target may be among them.
        let mut held = Vec::with_capacity((height_used * width_used) as usize);
        for row in 0..height_used {
            for column in 0..width_used {
                let (r, c) = if how.transpose { (column, row) } else { (row, column) };
                let at = (place(&down, r), place(&across, c));
                let mut cell = if kind == PASTE_FORMATS {
                    let look = self.look(&mut self.state().sheets[source], source, at);
                    Held { content: Content::Value(Variant::Empty), look }
                } else {
                    // Those of several areas are pasted as their values.
                    self.held(source, at, values || (from.len() > 1 && !how.special))?
                };
                if let [from] = from {
                    super::arrays::as_copied(&mut cell, at, *from);
                }
                let is_formula = matches!(cell.content, Content::Formula(..));
                if is_formula && (how.transpose || operates) {
                    return Err(failed("Codcel can't paste formulas transposed or with an operation"));
                }
                held.push(cell);
            }
        }
        let filled: Vec<Area> = shown.iter().map(|a| (a.0, a.1, a.2.min(to.0 + rows - 1), a.3.min(to.1 + columns - 1))).collect();
        self.check_unlocked(target, &filled)?;
        let mut puts = Vec::with_capacity((rows * columns) as usize);
        for row in (0..rows).filter(|row| shown.iter().any(|a| (a.0..=a.2).contains(&(to.0 + row)))) {
            for column in 0..columns {
                let cell = &held[(row % height_used * width_used + column % width_used) as usize];
                let at = (to.0 + row, to.1 + column);
                if how.skip_blanks && cell.content.is_blank() && kind != PASTE_FORMATS {
                    continue;
                }
                let look = formats.then_some(cell.look);
                let content = match (&cell.content, operates) {
                    _ if kind == PASTE_FORMATS => None,
                    (Content::Value(source), true) => {
                        let Held { content: Content::Value(there), .. } = self.held(target, at, false)? else {
                            return Err(failed("Codcel can't paste with an operation on a formula"));
                        };
                        operate(how.operation, source, &there).map(Content::Value)
                    }
                    // Only its number goes, without the look that makes it a date or a currency.
                    (Content::Value(Variant::Currency(c)), _) if !formats => Some(Content::Value(Variant::Double(c.to_f64()))),
                    (content, _) => Some(content.clone()),
                };
                puts.push(Put { at, content, look });
            }
        }
        // What is pasted on a protected sheet doesn't bring it.
        let locks = if formats && !self.blocks(target) {
            self.locks_of(source, puts.iter().map(|put| (origin(put.at), put.at)))
        } else {
            Vec::new()
        };
        let mut brought = if formats {
            self.formats_of(source, target, puts.iter().map(|put| (origin(put.at), put.at)))
        } else {
            Carried::default()
        };
        if !brings.0 {
            // Of these kinds only the number formats go.
            brought.faces.clear();
        } else if whole != (false, false) {
            // The cells after the last one of either sheet.
            self.forget_faces(target, pasted);
        }
        let notes = if kind == PASTE_ALL { self.notes_of(source, target, puts.iter().map(|put| (origin(put.at), put.at))) } else { Vec::new() };
        if brings.0 {
            self.forget_links(source, from);
            self.forget_links(target, &[pasted]);
            self.forget_rules(target, &[pasted]);
        }
        if is_merged {
            // Pasted on merged cells, one cell goes to the first of them.
            for put in puts.iter_mut().filter(|put| super::merged::is_covered(&merged, put.at) && put.content.is_some()) {
                put.content = Some(Content::Value(Variant::Empty));
            }
            let before = self.merged(target);
            self.set_merged(target, merged);
            self.put(target, puts).inspect_err(|_| self.set_merged(target, before))?;
        } else {
            self.put(target, puts)?;
        }
        self.bring_formats(target, brought);
        self.bring_notes(target, notes);
        self.bring_locks(target, locks);
        if whole != (false, false) && !how.transpose {
            self.hide_as_copied((source, &down, &across), (target, pasted), kind)?;
        }
        if kind != PASTE_FORMATS {
            self.tables_follow(target, &shown, By::Pasting)?;
        }
        Ok(shown)
    }

    /// Whole rows and columns copied bring whether they are hidden.
    fn hide_as_copied(&self, (source, down, across): (usize, &Runs, &Runs), (target, pasted): (usize, Area), kind: i32) -> VbaResult<()> {
        let rows = (pasted.1, pasted.3) == (1, LAST_COLUMN);
        let lines = if rows { down } else { across };
        let count = lines.iter().map(|(_, count)| count).sum::<u32>();
        let (first, last) = if rows { (pasted.0, pasted.2) } else { (pasted.1, pasted.3) };
        if count > 2 * self.last(source).0.max(self.last(source).1) || matches!(kind, PASTE_VALUES | PASTE_FORMULAS) {
            return Ok(());
        }
        let is_hidden = |sheet: usize, line: u32| self.hidden(sheet, |of| if rows { of.rows.contains(line) } else { of.columns.contains(line) });
        if kind == PASTE_ALL {
            let from = |at: u32| self.hidden(source, |of| of.outline.level(rows, place(lines, at)));
            let levels: Vec<u32> = (0..count).map(from).collect();
            self.hidden(target, |of| (first..=last).zip(levels.iter().cycle()).for_each(|(line, level)| of.outline.set_level(rows, (line, line), *level)));
        }
        let copied: Vec<bool> = (0..count).map(|at| is_hidden(source, place(lines, at))).collect();
        let targets: Vec<(u32, bool)> = (first..=last).zip(copied.iter().copied().cycle()).collect();
        let changed: Vec<&(u32, bool)> = targets.iter().filter(|(line, hidden)| is_hidden(target, *line) != *hidden).collect();
        if changed.is_empty() {
            return Ok(());
        }
        if !matches!(kind, PASTE_ALL | PASTE_FORMATS) {
            return Err(failed("Codcel can't tell whether Excel hides the rows or columns pasted on"));
        }
        self.hidden(target, |of| changed.iter().for_each(|(line, hidden)| of.hide(rows, (*line, *line), *hidden)));
        self.changed();
        Ok(())
    }

    /// `FillDown` and the others while a filter hides some of the rows: from the first that shows to
    /// the others that do.
    pub(super) fn fill_showing(&self, sheet: usize, area: Area, method: &str) -> VbaResult<()> {
        let area = self.in_use(sheet, area);
        if !self.filters(sheet, &[area]) {
            return self.fill(sheet, area, method);
        }
        self.check_not_merged(sheet, &area, "fill")?;
        let shown = self.showing(sheet, vec![area]);
        if shown == [area] {
            return self.fill(sheet, area, method);
        }
        if matches!(method, "fillright" | "fillleft") {
            return shown.into_iter().try_for_each(|area| self.fill(sheet, area, method));
        }
        let mut targets: Vec<u32> = shown.iter().flat_map(|a| a.0..=a.2).collect();
        if method == "fillup" {
            targets.reverse();
        }
        let first = targets.remove(0);
        let source = if targets.is_empty() {
            if method == "fillup" {
                return Err(failed("Codcel can't fill one row up while a filter hides others"));
            }
            targets.push(first);
            first - 1
        } else {
            first
        };
        if source == 0 {
            return Err(crate::range::application_error());
        }
        if targets.len() as u64 * u64::from(area.3 - area.1 + 1) > MOST_CELLS {
            return Err(failed("Codcel can't fill so many cells"));
        }
        let mut puts = Vec::new();
        for column in area.1..=area.3 {
            let held = self.held(sheet, (source, column), false)?;
            puts.extend(targets.iter().map(|row| Put::held((*row, column), held.clone())));
        }
        let formats = self.formats_of(sheet, sheet, puts.iter().map(|put| ((source, put.at.1), put.at)));
        self.put(sheet, puts)?;
        self.bring_formats(sheet, formats);
        Ok(())
    }

    /// `FillDown` and the others: the first row or column in the rest of `area`; the one before
    /// it in an area of one.
    pub(super) fn fill(&self, sheet: usize, area: Area, method: &str) -> VbaResult<()> {
        self.check_not_merged(sheet, &area, "fill")?;
        self.forget_links(sheet, &[area]);
        self.forget_rules(sheet, &[area]);
        let (top, left, bottom, right) = self.in_use(sheet, area);
        let down = matches!(method, "filldown" | "fillup");
        let (first, last, most) = if down { (top, bottom, LAST_ROW) } else { (left, right, LAST_COLUMN) };
        let back = matches!(method, "fillup" | "fillleft");
        let alone = if down { area.0 == area.2 } else { area.1 == area.3 };
        let (source, targets) = match (back, alone) {
            (false, true) => (first - 1, first..=last),
            (true, true) => (last + 1, first..=last),
            (false, false) => (first, first + 1..=last),
            (true, false) => (last, first..=last - 1),
        };
        if source == 0 || source > most {
            return Err(crate::range::application_error());
        }
        let place = |line: u32, other: u32| if down { (line, other) } else { (other, line) };
        let mut puts = Vec::new();
        for other in if down { left..=right } else { top..=bottom } {
            let mut held = self.held(sheet, place(source, other), false)?;
            let line = if down { (source, left, source, right) } else { (top, source, bottom, source) };
            super::arrays::as_copied(&mut held, place(source, other), line);
            if puts.len() as u64 + u64::from(last - first) > MOST_CELLS {
                return Err(failed("Codcel can't fill so many cells"));
            }
            puts.extend(targets.clone().map(|line| Put::held(place(line, other), held.clone())));
        }
        let from = |at: Place| if down { (source, at.1) } else { (at.0, source) };
        let locks = if self.blocks(sheet) { Vec::new() } else { self.locks_of(sheet, puts.iter().map(|put| (from(put.at), put.at))) };
        self.bring_locks(sheet, locks);
        let formats = self.formats_of(sheet, sheet, puts.iter().map(|put| (from(put.at), put.at)));
        self.put(sheet, puts)?;
        self.bring_formats(sheet, formats);
        self.tables_follow(sheet, &[(top, left, bottom, right)], By::Filling)
    }

    /// `AutoFill`: goes on with the cells of `from` in the rest of `to`, and gives that.
    pub(super) fn auto_fill(&self, sheet: usize, from: Area, to: Area, kind: i32) -> VbaResult<Option<Area>> {
        let sides = [from.0 - to.0.min(from.0), from.1 - to.1.min(from.1), to.2.max(from.2) - from.2, to.3.max(from.3) - from.3];
        let inside = within(&to, (from.0, from.1)) && within(&to, (from.2, from.3));
        let grown: Vec<usize> = (0..4).filter(|side| sides[*side] > 0).collect();
        let side = match grown.as_slice() {
            [] if inside => return Ok(None),
            [side] if inside => *side,
            _ => return Err(failed("AutoFill method of Range class failed")),
        };
        self.check_not_merged(sheet, &to, "fill")?;
        self.forget_links(sheet, &[from, to]);
        self.forget_rules(sheet, &[to]);
        let (down, back) = (side % 2 == 0, side < 2);
        let (lines, items) = if down { (from.1..=from.3, from.0..=from.2) } else { (from.0..=from.2, from.1..=from.3) };
        if u64::from(sides[side]) * lines.clone().count() as u64 > MOST_CELLS {
            return Err(failed("Codcel can't fill so many cells"));
        }
        let place = |line: u32, item: u32| if down { (item, line) } else { (line, item) };
        let held = lines
            .clone()
            .map(|line| items.clone().map(|item| self.held(sheet, place(line, item), false)).collect::<VbaResult<Vec<_>>>())
            .collect::<VbaResult<Vec<_>>>()?;
        let filled = super::series::extend(&held, kind, sides[side] as usize, back)?;
        let mut puts = Vec::new();
        let mut like = Vec::new();
        for (line, cells) in lines.zip(filled) {
            for (by, (content, look)) in (1..).zip(cells) {
                let item = if back { items.start() - by } else { items.end() + by };
                if look.is_some() {
                    let nth = (by - 1) % (items.end() - items.start() + 1);
                    like.push((place(line, if back { items.end() - nth } else { items.start() + nth }), place(line, item)));
                }
                puts.push(Put { at: place(line, item), content, look });
            }
        }
        let locks = if self.blocks(sheet) { Vec::new() } else { self.locks_of(sheet, like.iter().copied()) };
        self.bring_locks(sheet, locks);
        let formats = self.formats_of(sheet, sheet, like.into_iter());
        self.put(sheet, puts)?;
        self.bring_formats(sheet, formats);
        self.tables_follow(sheet, &[to], By::Filling)?;
        Ok(Some(match side {
            0 => (to.0, from.1, from.0 - 1, from.3),
            1 => (from.0, to.1, from.2, from.1 - 1),
            2 => (from.2 + 1, from.1, to.2, from.3),
            _ => (from.0, from.3 + 1, from.2, to.3),
        }))
    }

    /// `Merge`: the first cell keeps the first value there is, and the others none.
    pub(super) fn merge(&self, sheet: usize, area: Area, across: bool) -> VbaResult<()> {
        let blocks: Vec<Area> = if across { (area.0..=area.2).map(|row| (row, area.1, row, area.3)).collect() } else { vec![area] };
        for whole in blocks {
            // Merged cells it has a part of become a part of it.
            let whole = super::merged::grown(&self.merged(sheet), whole);
            if is_one(whole) || self.merged(sheet).contains(&whole) {
                continue;
            }
            let block = self.in_use(sheet, whole);
            if (u64::from(block.2 - block.0) + 1) * (u64::from(block.3 - block.1) + 1) > MOST_CELLS {
                return Err(failed("Codcel can't merge so many cells"));
            }
            self.check_no_arrays(sheet, block)?;
            let (mut kept, mut puts, mut like) = (None, Vec::new(), (block.0, block.1));
            for at in (block.0..=block.2).flat_map(|row| (block.1..=block.3).map(move |column| (row, column))) {
                let is_blank = !self.state().sheets[sheet].is_used(at);
                if is_blank {
                    continue;
                }
                let held = self.held(sheet, at, false)?;
                if at != (block.0, block.1) {
                    puts.push(Put { at, content: Some(Content::Value(Variant::Empty)), look: None });
                }
                if kept.is_none() {
                    like = at;
                    kept = Some(held);
                }
            }
            puts.extend(kept.map(|held| Put::held((block.0, block.1), held)));
            // They all get the format of the one whose value stays.
            let look = self.look(&mut self.state().sheets[sheet], sheet, like);
            let formats = self.formats_of(sheet, sheet, super::arrays::cells_of(block).map(|at| (like, at)));
            let face = self.face(sheet, like);
            self.unmerge(sheet, &[whole]);
            self.put(sheet, puts)?;
            self.set_looks(sheet, block, look);
            self.bring_formats(sheet, formats);
            self.face_whole(sheet, whole, block, face);
            self.note_merged(sheet, whole);
            // Only that of the first cell stays.
            let lost = [(whole.0, whole.1 + 1, whole.0, whole.3), (whole.0 + 1, whole.1, whole.2, whole.3)];
            self.clear_notes(sheet, &lost);
        }
        Ok(())
    }
}
