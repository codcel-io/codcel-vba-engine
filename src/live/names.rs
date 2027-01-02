// SPDX-FileCopyrightText: Copyright (c) 2026 Codcel
// SPDX-License-Identifier: MIT OR Apache-2.0
//
// This file is part of Codcel (https://codcel.io).
// See LICENSE-MIT and LICENSE-APACHE in the project root.

//! Names that a macro adds, changes or deletes: `Names.Add`, `Range.Name = …`, `Names("Rates").Delete`.

use super::calculation::on_book;
use super::formulas::{has_name, NamedCells};
use super::moves::{areas, failed};
use super::{Area, LiveWorkbook};
use crate::convert::c_str;
use crate::error::{VbaError, VbaResult};
use crate::objects::bind;
use crate::range::{absolute_address, area_in};
use crate::variant::{Object, Range, Variant};
use std::collections::HashSet;

const WRONG_NAME: &str = "The syntax of this name isn't correct.";

/// `Names.Add Name:="Rates", RefersTo:="=Data!$A$1:$A$9"`: the name.
pub fn add_name(args: Vec<Variant>, named: Vec<(&str, Variant)>) -> VbaResult<Variant> {
    let members = [
        "name", "refersto", "visible", "macrotype", "shortcutkey", "category", "namelocal", "referstolocal", "categorylocal", "referstor1c1", "referstor1c1local",
    ];
    let mut slots = bind(&members, args, named)?;
    let mut take = |at: usize| slots[at].take().filter(|value| *value != Variant::Missing);
    let name = take(0).or_else(|| take(6)).ok_or_else(|| failed(WRONG_NAME))?;
    let name = c_str(&name.default_value())?.to_string();
    let (a1, r1c1) = (take(1).or_else(|| take(7)), take(9).or_else(|| take(10)));
    let is_r1c1 = a1.is_none();
    super::unsaved();
    let refers = a1.or(r1c1).ok_or_else(|| failed("Codcel can't add a name without what it refers to"))?;
    on_book(|book| book.define(&name, &refers, is_r1c1)).unwrap_or_else(|| Err(failed("A function called from a cell can't add a name")))?;
    crate::facts::name(None, &Variant::from(name.as_str()))
}

/// `n.Delete`.
pub(crate) fn delete_name(name: &str) -> VbaResult<()> {
    on_book(|book| book.delete_name(name)).unwrap_or_else(|| Err(VbaError::new(crate::objects::NO_SUCH_MEMBER)))
}

/// The names that a macro has added to those `saved`, and the sheets in order. An error for changes that Excel keeps
/// names of its own for.
pub(crate) fn names_added(saved: &[(String, String)]) -> VbaResult<(Vec<String>, Vec<String>)> {
    on_book(|book| {
        let is_saved = |name: &str| saved.iter().any(|(saved, _)| saved.eq_ignore_ascii_case(name));
        if book.state().print_names {
            return Err(failed("Codcel can't list the names after a change of the print area or titles, which Excel keeps as names"));
        }
        let sheets = book.order();
        let is_new = |at: &usize| super::sheets::is_new(book.sheets[*at].name);
        let is_static = |name: &str| !book.is_name_deleted(name) && !book.names().contains_key(&name.to_lowercase());
        let own = saved.iter().any(|(name, _)| name.contains("_xlnm.") && is_static(name));
        if own && !book.state().cuts.is_empty() {
            return Err(failed("Codcel can't list the names after cells have moved in a workbook with a print area, print titles or a filter, which Excel keeps as names"));
        }
        let copied = sheets.iter().any(|at| book.state().sheets[*at].is_copy);
        let renamed = |at: usize| !is_new(&at) && (book.is_deleted(at) || !book.tab(at).eq(book.sheets[at].name));
        let refers = |(name, text): &(String, String)| is_static(name) && (name.contains('!') || !crate::live::references::references(text).cells.is_empty());
        let has_names = !saved.is_empty() || !book.names().is_empty();
        // The copy has names of its own, but Codcel doesn't know which of those that Excel keeps for itself.
        let has_excels = saved.iter().any(|(name, _)| name.contains("_xlnm."));
        if copied && has_names && has_excels || (0..book.sheets.len()).any(renamed) && saved.iter().any(refers) {
            return Err(failed("Codcel can't list the names after a sheet is copied, or one is renamed or deleted that has names of its own or is in a name that isn't of one range"));
        }
        for at in 0..book.sheets.len() {
            let key = book.sheets[at].name;
            if !book.is_deleted(at) && !is_saved(&format!("{key}!_xlnm._FilterDatabase")) && book.hidden(at, |hidden| hidden.filter("").is_some()) {
                return Err(failed("Codcel can't list the names once the macro has filtered a sheet, which Excel keeps in a name"));
            }
        }
        let written = |(key, name): (&String, &NamedCells)| if key.contains('!') { format!("{}!{}", book.sheets[name.sheet].name, name.name) } else { name.name.clone() };
        let added = book.state().names.as_ref().map(|names| names.iter().map(written).filter(|name| !is_saved(name)).collect());
        Ok((added.unwrap_or_default(), book.order().into_iter().map(|at| book.sheets[at].name.to_string()).collect()))
    })
    // A function called from a cell has the names as they were saved.
    .unwrap_or_else(|| Ok((Vec::new(), crate::settings::current(|s| s.workbook.sheets.iter().map(|sheet| sheet.key().to_string()).collect()))))
}

/// The names of one range in a macro's workbook, those of copied sheets as `Sheet!Name`, whether their cells are on the sheet
/// `key`, and the cells. None in a function called from a cell.
pub(crate) fn names_now(key: &str) -> Option<Vec<(String, bool, Area)>> {
    on_book(|book| {
        let written = |(key, name): (&String, &NamedCells)| if key.contains('!') { format!("{}!{}", book.sheets[name.sheet].name, name.name) } else { name.name.clone() };
        book.names().iter().map(|(own, name)| (written((own, name)), book.sheets[name.sheet].name == key, name.area)).collect()
    })
}

pub(crate) fn is_name_gone(name: &str) -> bool {
    on_book(|book| book.is_name_deleted(name)).unwrap_or(false)
}

/// A macro changes the cells that are printed.
pub fn print_names_changed() -> VbaResult<()> {
    super::unsaved();
    on_book(|book| book.state().print_names = true);
    super::end_copy_mode()
}

/// `n.RefersTo = "=Data!$A$1"`.
pub(crate) fn redefine(name: &str, refers: &Variant, is_r1c1: bool) -> VbaResult<()> {
    on_book(|book| book.define(name, refers, is_r1c1)).unwrap_or_else(|| Err(VbaError::new(crate::objects::NO_SUCH_MEMBER)))
}

/// `r.Name = "Rates"`.
pub(super) fn name_range(range: &Range, name: &Variant) -> VbaResult<()> {
    let name = c_str(&name.default_value())?.to_string();
    let refers = Variant::Object(Object::Range(range.clone()));
    on_book(|book| book.define(&name, &refers, false)).unwrap_or_else(|| Err(crate::range::application_error()))
}

/// Whether Excel takes a text for a name.
pub(super) fn is_name(text: &str) -> bool {
    let is_first = |c: char| c.is_alphabetic() || c == '_';
    let starts = text.chars().next().is_some_and(is_first);
    let lower = text.to_lowercase();
    // `R1C1`, `R`, `C5`.
    let digits = |t: &str| t.trim_start_matches(|c: char| c.is_ascii_digit()).to_string();
    let is_r1c1 = lower.strip_prefix('r').map(digits).is_some_and(|rest| rest.is_empty() || rest.strip_prefix('c').map(digits).is_some_and(|rest| rest.is_empty()))
        || lower.strip_prefix('c').map(digits).is_some_and(|rest| rest.is_empty());
    starts
        && text.chars().count() <= 255
        && text.chars().all(|c| is_first(c) || c.is_numeric() || matches!(c, '.' | '?'))
        && !is_r1c1
        && crate::range::cell_address(text).is_none()
}

impl LiveWorkbook {
    /// The name, as it is written, and its cells, if a macro has changed any name.
    pub(super) fn named_now(&self, name: &str) -> Option<(String, usize, Area)> {
        self.state().names.as_ref()?.get(&name.to_lowercase()).map(|name| (name.name.clone(), name.sheet, name.area))
    }

    pub(super) fn is_name_deleted(&self, name: &str) -> bool {
        self.state().deleted_names.iter().any(|deleted| deleted.eq_ignore_ascii_case(name))
    }

    /// The cells that `refers` gives a name.
    fn cells_given(&self, refers: &Variant, is_r1c1: bool) -> VbaResult<(usize, Area)> {
        if let Variant::Object(Object::Range(range)) = refers {
            let sheet = range.sheet.as_ref().and_then(|sheet| sheet.live()).ok_or_else(crate::range::application_error)?;
            return match areas(range)?.as_slice() {
                [area] => Ok((sheet.at, *area)),
                _ => Err(failed("Codcel can't give a name to several areas")),
            };
        }
        let text = c_str(&refers.default_value())?.to_string();
        let refused = || failed(&format!("Codcel can give a name only to cells, with an absolute address (=Sheet1!$A$1:$B$9), not to {text}"));
        let formula = text.strip_prefix('=').ok_or_else(refused)?.trim();
        let (sheet, address) = match crate::boundary::name_reference(formula) {
            Some((sheet, address)) => (self.position(&sheet).ok_or_else(refused)?, address),
            None => (self.active().and_then(|sheet| sheet.live().map(|live| live.at)).ok_or_else(refused)?, formula.to_string()),
        };
        let area = if is_r1c1 {
            super::select::r1c1_area(&address)
        } else {
            area_in(&address).filter(|area| absolute_address(*area).eq_ignore_ascii_case(&address))
        };
        area.map(|area| (sheet, area)).ok_or_else(refused)
    }

    fn define(&self, name: &str, refers: &Variant, is_r1c1: bool) -> VbaResult<()> {
        if name.contains('!') {
            return Err(failed("Codcel can't add a name that belongs to one sheet"));
        }
        if !is_name(name) {
            return Err(failed(WRONG_NAME));
        }
        let (sheet, area) = self.cells_given(refers, is_r1c1)?;
        self.name_cells(name, sheet, area)
    }

    /// Gives a name to cells: a new one, or one there is, whose formulas are calculated with its new cells.
    pub(super) fn name_cells(&self, name: &str, sheet: usize, area: Area) -> VbaResult<()> {
        let lower = name.to_lowercase();
        let mut names = (*self.names()).clone();
        if names.is_own_somewhere(&lower) {
            return Err(failed(&format!("Codcel can't change the name {name}: a copied sheet has one of its own")));
        }
        match names.get_mut(&lower) {
            Some(now) if (now.sheet, now.area) == (sheet, area) => {}
            Some(now) => {
                now.go(sheet, self.tab(sheet), area);
                self.check_name_free(&lower, "change")?;
                self.set_names(names);
                // Some of the formulas may have it already when one can't be calculated.
                self.calculate_with(HashSet::from([lower])).map_err(|e| self.stop(e.description))?;
            }
            None => {
                let is_other = |saved: &str| saved.rsplit('!').next().is_some_and(|saved| saved.to_lowercase() == lower);
                let is_there = !self.is_name_deleted(name) && self.workbook().names.iter().any(|(saved, _)| is_other(saved));
                if is_there || names.tables.iter().any(|table| table.table.name.to_lowercase() == lower) {
                    return Err(failed(&format!("Codcel can't change what the name {name} is: it belongs to a sheet or a table, or isn't of one range")));
                }
                self.check_unread(&lower, "add")?;
                let one = super::moves::is_one(area);
                names.insert(lower, NamedCells { name: name.to_string(), on: self.tab(sheet).to_string(), sheet, area, one });
                self.state().deleted_names.retain(|deleted| !deleted.eq_ignore_ascii_case(name));
                self.set_names(names);
            }
        }
        Ok(())
    }

    pub(super) fn delete_name(&self, name: &str) -> VbaResult<()> {
        let lower = name.to_lowercase();
        let mut names = (*self.names()).clone();
        if names.is_own_somewhere(lower.rsplit('!').next().unwrap_or(&lower)) {
            return Err(failed(&format!("Codcel can't delete the name {name}: a copied sheet has one of its own")));
        }
        let Some(gone) = names.remove(&lower) else {
            // One of a sheet, or not of cells: a constant, a formula, or cells that are gone.
            let facts = self.workbook();
            let saved = facts.names.iter().map(|(saved, _)| saved).find(|saved| (saved.eq_ignore_ascii_case(name) || crate::facts::name_shown(saved).eq_ignore_ascii_case(name)) && !self.is_name_deleted(saved));
            let Some(saved) = saved else { return Err(VbaError::new(1004)) };
            let bare = lower.rsplit('!').next().unwrap_or(&lower);
            self.check_name_free(bare, "delete")?;
            self.check_unread(bare, "delete")?;
            self.state().deleted_names.push(saved.clone());
            return Ok(());
        };
        self.check_name_free(&lower, "delete")?;
        self.check_unread(&lower, "delete")?;
        self.set_names(names);
        if self.saved_names().contains_key(&lower) {
            self.state().deleted_names.push(gone.name);
        }
        Ok(())
    }

    /// An error for a name that something else than the formula of a cell has.
    fn check_name_free(&self, lower: &str, what: &str) -> VbaResult<()> {
        let refused = |who: &str| Err(failed(&format!("Codcel can't {what} the name {lower}: {who} it")));
        let (in_names, in_arrays) = self.name_readers(lower);
        if in_names {
            return refused("another name or an array formula refers to");
        }
        if in_arrays {
            return refused("a table or an array formula refers to");
        }
        if self.facts.reads_name(lower) {
            return refused("a function of the workbook's VBA reads");
        }
        Ok(())
    }

    /// An error for a name that a formula has, which would be `#NAME?` without it.
    fn check_unread(&self, lower: &str, what: &str) -> VbaResult<()> {
        let name = HashSet::from([lower.to_string()]);
        match self.formula_texts().into_iter().find(|(.., text)| has_name(text, &name)) {
            Some((on, at, _)) => {
                let cell = format!("{}!{}{}", self.tab(on), crate::range::column_letters(at.1), at.0);
                Err(failed(&format!("Codcel can't {what} the name {lower}: the formula in {cell} has it")))
            }
            None => Ok(()),
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn names_are_told_from_addresses() {
        for name in ["Rates", "_x", "Q1_2026", "tax.rate", "Año", "RC_1", "ABCD1"] {
            assert!(is_name(name), "{name}");
        }
        for name in ["", "A1", "1st", "two words", "R1C1", "r", "C", "c12", "a-b", "XFD5"] {
            assert!(!is_name(name), "{name}");
        }
    }
}
