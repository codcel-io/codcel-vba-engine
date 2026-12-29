//! `ws.Copy`: a sheet with the cells, formats, filter and protection of another.

use super::events::Event;
use super::formulas::Lost;
use super::moves::failed;
use super::sheets::{names_sheet, VERY_HIDDEN, VISIBLE};
use super::{column_letters, Area, Cells, LiveSheet, LiveWorkbook, Look, Place};
use crate::error::VbaResult;
use crate::objects::bind;
use crate::variant::Variant;
use std::collections::HashMap;

/// The most characters of a sheet's name.
const LONGEST: usize = 31;
const WHAT: &str = "Copy method of Worksheet class failed";

/// `Plan (2)` as its name, the number and whether a blank goes before it; no number for any other.
fn numbered(name: &str) -> (&str, u32, &str) {
    let number = name.strip_suffix(')').and_then(|rest| rest.rsplit_once('(')).and_then(|(base, number)| {
        let number = number.trim();
        let is_number = !number.is_empty() && number.len() < 9 && number.bytes().all(|b| b.is_ascii_digit());
        Some((base, number.parse().ok().filter(|_| is_number)?))
    });
    match number {
        Some((base, number)) => match base.strip_suffix(' ') {
            Some(base) => (base, number, " "),
            None => (base, number, ""),
        },
        None => (name, 1, " "),
    }
}

/// The name of a copy: the next number that no sheet has.
fn name_of_copy(name: &str, is_taken: impl Fn(&str) -> bool) -> String {
    let (base, number, blank) = numbered(name);
    let named = |number: u32| {
        let end = format!("{blank}({number})");
        let mut units: Vec<u16> = base.encode_utf16().collect();
        units.truncate(LONGEST - end.len());
        format!("{}{end}", String::from_utf16_lossy(&units))
    };
    (number.saturating_add(1)..).map(named).find(|name| !is_taken(name)).unwrap_or_default()
}

impl LiveWorkbook {
    /// An error for a sheet Codcel can't copy.
    fn check_copied(&self, at: usize) -> VbaResult<()> {
        self.open(at)?;
        let refused = |why: &str| Err(failed(&format!("Codcel can't copy the sheet {}: {why}", self.tab(at))));
        let names = self.names();
        if names.tables.iter().any(|t| t.on == at) {
            return refused("it has a table, of which Excel makes another");
        }
        // The copy has names of its own for these.
        let is_excels = |name: &str| name.to_lowercase().contains("_xl") || name.to_lowercase().contains("_filterdatabase");
        let refers = |text: &str| names_sheet(text, self.sheets[at].name);
        let is_named = names.iter().any(|(name, of)| of.sheet == at && !is_excels(name))
            || self.workbook().names.iter().any(|(name, text)| !is_excels(name) && !names.contains_key(&name.to_lowercase()) && refers(text));
        if is_named {
            return refused("a name refers to it, of which Excel makes another");
        }
        let state = self.state();
        if state.handlers.iter().any(|handler| handler.sheet == self.sheets[at].name) {
            return refused("it has event procedures, which the copy would have too");
        }
        if !state.sheets[at].unreadable.is_empty() {
            return refused("some of its cells can't be read");
        }
        Ok(())
    }

    /// The cells of the sheet `from` as those of `to`, whose formulas refer to it instead, and with manual
    /// calculation the values of its formulas.
    #[allow(clippy::type_complexity)]
    fn copied_cells(&self, from: usize, to: usize) -> VbaResult<(Cells, Vec<(Place, codcel_calculation_engine::value::Value)>)> {
        self.check_moving_spills()?;
        self.settle()?;
        let hidden = self.hidden(from, |hidden| hidden.clone());
        let (mut cells, used) = {
            let state = self.state();
            (state.sheets[from].clone(), self.used_now(&state, from))
        };
        let area_of = |on: usize, area: Area| Ok::<_, Lost>((if on == from { to } else { on }, area));
        let mut formulas: Vec<Place> = cells.formulas.iter().copied().collect();
        formulas.sort_unstable();
        let (saved, mut values) = (std::mem::take(&mut cells.new), Vec::new());
        for at in formulas {
            let new = saved.get(&at).cloned();
            match self.formula_moved((from, at), (to, at), new, ("copy", &area_of))? {
                Some((text, _)) => {
                    let new = self.check_formula(to, at, &text)?;
                    cells.has_arrays |= new.as_ref().is_some_and(|new| new.part.is_some());
                    cells.has_dynamic |= new.as_ref().is_some_and(|new| new.spills);
                    cells.new.extend(new.map(|new| (at, new)));
                    if self.is_manual() {
                        values.push((at, self.shown((from, at))?));
                    }
                }
                None if self.facts.is_constant(self.sheets[from].name, at.0, at.1) => {
                    cells.formulas.remove(&at);
                    cells.values.insert(at, self.read(from, at)?);
                }
                None => {
                    let place = format!("{}!{}{}", self.tab(from), column_letters(at.1), at.0);
                    return Err(failed(&format!("Codcel can't copy the formula in {place}, which is of an array or isn't known")));
                }
            }
        }
        cells.before = cells.values.keys().chain(&cells.formulas).map(|at| (*at, Some((Variant::Empty, Look::General)))).collect();
        cells.used = Some(used);
        cells.reached = None;
        cells.hidden = Some(hidden);
        // One of a sheet that is only protected from the user isn't protected.
        cells.protection = cells.protection.filter(|_| !cells.user_only);
        (cells.shapes, cells.drawn) = Default::default();
        cells.is_copy = true;
        Ok((cells, values))
    }

    /// Makes a copy of a sheet, and gives where it is.
    fn copy_sheet(&self, from: usize, place: usize) -> VbaResult<usize> {
        let to = self.next_spare(&[])?;
        let before = self.order();
        self.tabs[to].rename(&name_of_copy(self.tab(from), |name| self.position(name).is_some()));
        let mut order = before.clone();
        order.insert(place, to);
        self.set_order(order);
        let facts = self.shown_facts(|facts| facts.with_copy(self.sheets[from].name, self.sheets[to].name));
        let (cells, values) = self.copied_cells(from, to).inspect_err(|_| self.set_order(before))?;
        *self.shown.write().unwrap_or_else(std::sync::PoisonError::into_inner) = Some(facts);
        self.tabs[to].set_visible(self.visible_now(from));
        let mut state = self.state();
        state.sheets[to] = cells;
        state.named_sheets += 1;
        state.copied = None;
        drop(state);
        self.changed();
        self.give(values.into_iter().map(|(at, value)| ((to, at), value)));
        Ok(to)
    }

    /// Gives the formulas written while the macro runs the new name of a sheet they refer to.
    pub(super) fn rename_in_formulas(&self, at: usize, name: &str) -> VbaResult<()> {
        let new: Vec<_> = {
            let state = self.state();
            state.sheets.iter().enumerate().flat_map(|(on, cells)| cells.new.iter().map(move |(cell, new)| ((on, *cell), new.clone()))).collect()
        };
        let mut texts: HashMap<String, Option<std::sync::Arc<super::formulas::NewFormula>>> = HashMap::new();
        let mut changed = Vec::new();
        for (key, formula) in new {
            if !formula.sheets().any(|sheet| self.position(sheet) == Some(at)) {
                continue;
            }
            let text = formula.parsed.with_sheet(&formula.text, name, |sheet| self.position(sheet) == Some(at));
            let now = texts.entry(text).or_insert_with_key(|text| self.known(text)).clone();
            let place = || format!("{}!{}{}", self.tab(key.0), column_letters(key.1 .1), key.1 .0);
            changed.push((key, now.ok_or_else(|| failed(&format!("Codcel can't rename the sheet {} in the formula in {}", self.tab(at), place())))?));
        }
        let mut state = self.state();
        for ((on, cell), new) in changed {
            state.sheets[on].new.insert(cell, new);
        }
        Ok(())
    }
}

impl LiveSheet {
    /// `ws.Copy Before:=…, After:=…`.
    pub(super) fn copy(&self, args: Vec<Variant>, named: Vec<(&str, Variant)>) -> VbaResult<()> {
        let [before, after] = <[_; 2]>::try_from(bind(&["before", "after"], args, named)?).map_err(|_| failed(WHAT))?;
        let book = &self.book;
        if book.check_structure(WHAT).is_err() {
            return Err(failed("Workbook is protected and cannot be changed."));
        }
        let Some(place) = book.place_given(before, after, WHAT)? else {
            return Err(failed("Codcel can't copy a sheet to a new workbook"));
        };
        if book.visible_now(self.at) == VERY_HIDDEN {
            return Err(failed(WHAT));
        }
        book.check_formulas("copy a sheet")?;
        book.check_copied(self.at)?;
        let copy = book.copy_sheet(self.at, place)?;
        // A copy of a hidden sheet is hidden too, and Excel goes to the next one that shows.
        let next = if book.visible_now(copy) == VISIBLE { copy } else { book.next_shown(copy).unwrap_or(copy) };
        let was = std::mem::replace(&mut book.state().active, next);
        if was == next {
            return Ok(());
        }
        book.raise(Event::Deactivate, was, &[])?;
        book.raise(Event::Activate, next, &[])
    }

    /// Whether the sheet is a copy that a macro made.
    pub(crate) fn is_copy(&self) -> bool {
        self.book.state().sheets[self.at].is_copy
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::live::sheets::check_name;

    #[test]
    fn a_copy_gets_the_next_number() {
        let name = |name: &str, taken: &[&str]| name_of_copy(name, |found| taken.contains(&found));
        assert_eq!(name("Data", &[]), "Data (2)");
        assert_eq!(name("Data", &["Data (2)"]), "Data (3)");
        assert_eq!(name("Data (2)", &["Data (2)"]), "Data (3)");
        assert_eq!(name("Plan ( 7)", &[]), "Plan (8)");
        assert_eq!(name("Plan(9)", &[]), "Plan(10)");
        assert_eq!(name("Plan (x)", &[]), "Plan (x) (2)");
        assert_eq!(name("Plan (0)", &["Plan (1)"]), "Plan (2)");
        assert_eq!(name("A name of just thirty-one chars", &["A name of just thirty-one c (2)"]), "A name of just thirty-one c (3)");
        assert!(check_name(&name("A name of just thirty-one chars", &[])).is_ok());
    }
}
