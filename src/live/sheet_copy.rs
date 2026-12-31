//! `ws.Copy`: a sheet with the cells, formats, filter and protection of another.

use super::events::Event;
use super::formulas::{own_key, Lost, NamedCells, Names};
use super::moves::failed;
use super::sheets::{names_sheet, VERY_HIDDEN, VISIBLE};
use super::{column_letters, Area, Cells, LiveSheet, LiveWorkbook, Look, Place};
use crate::error::VbaResult;
use super::tables::{Calculated, LiveTable};
use crate::objects::bind;
use crate::tables::each_table;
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

/// The formula of a copied sheet with its own tables in place of those of the first.
fn of_copy(text: &str, tables: &HashMap<String, String>) -> String {
    if tables.is_empty() {
        return text.to_string();
    }
    each_table(text, |name, inside| {
        let now = tables.get(&name.to_lowercase())?;
        Some(inside.map_or_else(|| now.clone(), |inside| format!("{now}[{inside}]")))
    })
}

/// Gives the sheet `to` tables like those of the sheet `from`: the names of these, in lower case, with those of the copies.
fn copy_tables(names: &mut Names, from: usize, (to, tab): (usize, &str)) -> HashMap<String, String> {
    let copied: Vec<LiveTable> = names.tables.iter().filter(|t| t.on == from).cloned().collect();
    let mut given = HashMap::new();
    let mut made = Vec::new();
    for mut table in copied {
        table.id = names.next_number();
        let was = table.table.name.clone();
        // `Tax5` would be a cell.
        let blank = if was.chars().count() <= 3 { "_" } else { "" };
        table.table.name = format!("{was}{blank}{}", table.id + 1);
        given.insert(was.to_lowercase(), table.table.name.clone());
        (table.on, table.table.sheet, table.was) = (to, tab.to_string(), None);
        made.push(table);
    }
    for column in made.iter_mut().flat_map(|t| &mut t.columns) {
        if let Calculated::Formula(text) = column {
            *text = of_copy(text, &given);
        }
    }
    names.tables.extend(made);
    given
}

impl LiveWorkbook {
    /// An error for a sheet Codcel can't copy.
    fn check_copied(&self, at: usize) -> VbaResult<()> {
        self.open(at)?;
        let refused = |why: &str| Err(failed(&format!("Codcel can't copy the sheet {}: {why}", self.tab(at))));
        if let Err(name) = self.names_of_copy(at) {
            return refused(&format!("the name {name}, of which Excel makes another, isn't of one range"));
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

    /// The names Excel gives a copy of a sheet for its own cells, for those that refer to the sheet, by the name in
    /// lower case. The first that isn't of one range where there is one.
    fn names_of_copy(&self, from: usize) -> Result<HashMap<String, (String, Area)>, String> {
        let names = self.names();
        let is_excels = |name: &str| name.to_lowercase().contains("_xl") || name.to_lowercase().contains("_filterdatabase");
        let of_book = names.iter().filter(|(lower, cells)| cells.sheet == from && !lower.contains('!') && !is_excels(lower));
        let mut found: HashMap<String, (String, Area)> = of_book.map(|(lower, cells)| (lower.clone(), (cells.name.clone(), cells.area))).collect();
        let facts = self.workbook();
        let mut own = Vec::new();
        for (name, text) in facts.names.iter().filter(|(name, _)| !is_excels(name) && !names.contains_key(&name.to_lowercase()) && !self.is_name_deleted(name)) {
            if !names_sheet(text, self.sheets[from].name) {
                continue;
            }
            let cells = crate::boundary::name_reference(text).filter(|(on, _)| self.saved_position(on) == Some(from));
            let area = cells.and_then(|(_, address)| crate::range::area_in(&address)).ok_or_else(|| name.clone())?;
            match name.rsplit_once('!') {
                None => drop(found.insert(name.to_lowercase(), (name.clone(), area))),
                Some((on, bare)) if self.saved_position(on) == Some(from) => own.push((bare.to_lowercase(), (bare.to_string(), area))),
                Some(_) => {}
            }
        }
        // Those the sheet has itself come before the workbook's.
        found.extend(own);
        found.extend(names.own(from).map(|(lower, cells)| (lower.to_string(), (cells.name.clone(), cells.area))));
        Ok(found)
    }

    /// The cells of the sheet `from` as those of `to`, whose formulas refer to it instead, and with manual
    /// calculation the values of its formulas.
    #[allow(clippy::type_complexity)]
    fn copied_cells(&self, from: usize, to: usize, tables: &HashMap<String, String>) -> VbaResult<(Cells, Vec<(Place, codcel_calculation_engine::value::Value)>)> {
        self.check_moving_spills()?;
        self.settle()?;
        let mut hidden = self.hidden(from, |hidden| hidden.clone());
        tables.iter().for_each(|(was, now)| hidden.rename_filter(was, now));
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
                    let new = self.check_formula(to, at, &of_copy(&text, tables))?;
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
        cells.bound_sorting.clear();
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
        let own = self.names_of_copy(from).map_err(|name| failed(&format!("the name {name} isn't of one range")))?;
        let names_before = self.state().names.clone();
        let mut tables = HashMap::new();
        if !own.is_empty() || self.names().tables.iter().any(|t| t.on == from) {
            let mut names = (*self.names()).clone();
            tables = copy_tables(&mut names, from, (to, self.tab(to)));
            if let Some(taken) = tables.values().find(|name| self.is_taken(name)) {
                self.set_order(before);
                return Err(failed(&format!("Codcel can't copy the sheet: there is a {taken} already, which Excel would name a table")));
            }
            for (lower, (name, area)) in own {
                let cells = NamedCells { name, on: self.tab(to).to_string(), sheet: to, area, one: super::moves::is_one(area) };
                names.insert(own_key(to, &lower), cells);
            }
            self.set_names(names);
        }
        let (cells, values) = self.copied_cells(from, to, &tables).inspect_err(|_| {
            self.set_order(before);
            let mut state = self.state();
            state.names = names_before;
            state.written.forget();
        })?;
        self.state().moved_names.extend(tables.values().map(|name| name.to_lowercase()));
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
        let mut texts: HashMap<(usize, String), Option<std::sync::Arc<super::formulas::NewFormula>>> = HashMap::new();
        let mut changed = Vec::new();
        for (key, formula) in new {
            if !formula.sheets().any(|sheet| self.position(sheet) == Some(at)) {
                continue;
            }
            let text = formula.parsed.with_sheet(&formula.text, name, |sheet| self.position(sheet) == Some(at));
            let now = texts.entry((key.0, text)).or_insert_with_key(|(on, text)| self.known_on(text, *on)).clone();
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
    fn a_copied_table_gets_a_name_of_its_own() {
        let table = |name: &str, id: u32| LiveTable {
            table: crate::tables::Table { name: name.to_string(), sheet: "Data".into(), area: (1, 1, 3, 1), headings: true, totals: false, empty: false, columns: vec!["N".into()] },
            on: 0, columns: vec![Calculated::Formula(format!("{name}[[#This Row],[N]]*2"))], ids: vec![0], id, was: Some(name.to_string()), kept: Default::default(),
        };
        let mut names = Names::default();
        (names.tables, names.numbers) = (vec![table("Sales", 1), table("Tax", 2)], [1, 2].into());
        let given = copy_tables(&mut names, 0, (1, "Data (2)"));
        assert_eq!((given["sales"].as_str(), given["tax"].as_str()), ("Sales4", "Tax_5"));
        assert_eq!(names.tables[2].columns, [Calculated::Formula("Sales4[[#This Row],[N]]*2".to_string())]);
        assert_eq!((names.tables[3].on, names.tables[3].id, names.next_number()), (1, 4, 5));
        assert_eq!(of_copy("=SUM(Sales[N])+Rate", &given), "=SUM(Sales4[N])+Rate");
    }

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
