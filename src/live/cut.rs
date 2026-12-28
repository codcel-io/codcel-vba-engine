//! `Cut`: cells moved with what they hold and their number formats. Excel changes the formulas,
//! names and Range variables that refer to them; the generated calculations and a Range here
//! can't follow, so a cut that would change one is an error.

use super::moves::{failed, Content, Held, Put, LAST_COLUMN, LAST_ROW};
use super::references::references;
use super::{within, Area, LiveWorkbook, MOST_CELLS};
use crate::entry::Look;
use crate::error::{VbaError, VbaResult};
use crate::range::{area_in, column_letters};
use crate::settings;
use crate::variant::Variant;
use std::collections::BTreeSet;

/// Cells that were cut: their sheet and place, and those they went to.
#[derive(Debug, Clone, Copy)]
pub(super) struct Moved {
    pub(super) from: (usize, Area),
    pub(super) to: (usize, Area),
}

/// The cells the workbook's formulas and names refer to.
#[derive(Default)]
pub(super) struct Referred {
    /// Whether a formula or a name does, the sheet and the cells.
    cells: BTreeSet<(&'static str, usize, Area)>,
    /// A name in a formula that isn't known.
    unknown: Option<String>,
}

fn inside(area: Area, outer: Area) -> bool {
    within(&outer, (area.0, area.1)) && within(&outer, (area.2, area.3))
}

impl Moved {
    /// Whether Excel changes a reference to `area` of `sheet`: one to cells that all went or were
    /// all written over, or one whose first or last row (or column) went further along it.
    pub(super) fn changes(&self, sheet: usize, area: Area) -> bool {
        let Moved { from: (source, from), to: (target, to) } = *self;
        if (source, from) == (target, to) {
            return false;
        }
        if (sheet == source && inside(area, from)) || (sheet == target && inside(area, to)) {
            return true;
        }
        if sheet != source {
            return false;
        }
        let covers = |first: u32, last: u32, from: (u32, u32)| from.0 <= first && last <= from.1;
        let holds = |line: u32, from: (u32, u32)| from.0 <= line && line <= from.1;
        let (rows, columns) = ((from.0, from.2), (from.1, from.3));
        // Whole columns and rows stay whole.
        let of_rows = (area.0, area.2) != (1, LAST_ROW) && covers(area.1, area.3, columns) && (holds(area.0, rows) || holds(area.2, rows));
        let of_columns = (area.1, area.3) != (1, LAST_COLUMN) && covers(area.0, area.2, rows) && (holds(area.1, columns) || holds(area.3, columns));
        let along = |line: bool| source != target || line;
        (of_rows && along(from.1 == to.1)) || (of_columns && along(from.0 == to.0))
    }
}

fn place_of(area: Area) -> String {
    let cell = |row: u32, column: u32| format!("{}{row}", column_letters(column));
    if (area.0, area.1) == (area.2, area.3) { cell(area.0, area.1) } else { format!("{}:{}", cell(area.0, area.1), cell(area.2, area.3)) }
}

impl LiveWorkbook {
    /// Moves the cells of `from` to those from the first of `to` on, and gives the cells they are in.
    pub(super) fn cut(&self, (source, from): (usize, Area), (target, to): (usize, Area)) -> VbaResult<Area> {
        self.open(source)?;
        self.open(target)?;
        let pasted = (to.0, to.1, to.0 + (from.2 - from.0), to.1 + (from.3 - from.1));
        if pasted.2 > LAST_ROW || pasted.3 > LAST_COLUMN {
            return Err(failed("You can't paste this here because the Copy area and paste area aren't the same size.\n\nSelect just one cell in the paste area or an area that's the same size, and try pasting again."));
        }
        let moved = Moved { from: (source, from), to: (target, pasted) };
        if (source, from) == (target, pasted) {
            return Ok(pasted);
        }
        self.check_cut(moved)?;

        let (used, there) = (self.last(source), self.last(target));
        let height = if (from.0, from.2) == (1, LAST_ROW) { used.0.max(there.0) } else { from.2 - from.0 + 1 };
        let width = if (from.1, from.3) == (1, LAST_COLUMN) { used.1.max(there.1) } else { from.3 - from.1 + 1 };
        if u64::from(height) * u64::from(width) > MOST_CELLS {
            return Err(failed("Codcel can't cut so many cells"));
        }
        let (mut there, mut here) = (Vec::new(), Vec::new());
        for (row, column) in (0..height).flat_map(|row| (0..width).map(move |column| (row, column))) {
            let at = (from.0 + row, from.1 + column);
            let held = self.held(source, at, false)?;
            if matches!(held.content, Content::Formula(..)) {
                return Err(failed(&format!("Codcel can't cut {}!{}{}, which has a formula", self.sheets[source].name, column_letters(at.1), at.0)));
            }
            there.push(Put::held((to.0 + row, to.1 + column), held));
            if source != target || !within(&pasted, at) {
                here.push(Put::held(at, Held { content: Content::Value(Variant::Empty), look: Look::General }));
            }
        }
        self.put(target, there)?;
        self.put(source, here)?;
        self.state().cuts.push(moved);
        Ok(pasted)
    }

    /// The cells that the formulas and names refer to.
    fn all_referred(&self) -> Referred {
        let mut referred = Referred::default();
        let (names, facts) = settings::current(|s| (s.workbook.names.clone(), s.workbook.facts.clone()));
        let is_known = |word: &str| {
            // `Data!Rate` is of the sheet.
            let same = |name: &str| name.rsplit('!').next().unwrap_or(name).eq_ignore_ascii_case(word);
            names.iter().any(|(name, ..)| same(name)) || facts.names.iter().any(|(name, _)| same(name)) || facts.tables.iter().any(|t| same(&t.name))
        };
        let of_formulas = self.facts.formulas().map(|(sheet, formula)| ("a formula", sheet, formula));
        let of_names = facts.names.iter().map(|(_, definition)| ("a name", "", definition.as_str()));
        for (what, own, text) in of_formulas.chain(of_names) {
            let found = references(text);
            for (sheet, area) in found.cells {
                if let Some(at) = self.position(sheet.as_deref().unwrap_or(own)) {
                    referred.cells.insert((what, at, area));
                }
            }
            if let Some(word) = found.words.into_iter().find(|word| !is_known(word)) {
                referred.unknown.get_or_insert(word);
            }
        }
        for (_, sheet, address) in &names {
            let Some(at) = self.position(sheet) else { continue };
            referred.cells.extend(address.split(',').filter_map(area_in).map(|area| ("a name", at, area)));
        }
        referred
    }

    /// An error for a cut that changes a formula or a name.
    fn check_cut(&self, moved: Moved) -> VbaResult<()> {
        let refused = |what: &str, sheet: &str, area: Area| {
            let text = format!("Codcel can't cut these cells: Excel would change {what} that refers to {sheet}!{}", place_of(area));
            Err(VbaError::with_description(1004, text))
        };
        let facts = settings::current(|s| s.workbook.facts.clone());
        let referred = self.referred.get_or_init(|| self.all_referred());
        if let Some(word) = &referred.unknown {
            return Err(failed(&format!("Codcel can't cut these cells: it doesn't know the cells of {word}, which a formula refers to")));
        }
        for (what, sheet, area) in &referred.cells {
            if moved.changes(*sheet, *area) {
                return refused(what, self.sheets[*sheet].name, *area);
            }
        }
        let written: Vec<_> = {
            let state = self.state();
            state.sheets.iter().enumerate().flat_map(|(sheet, cells)| cells.new.iter().map(move |(at, new)| (sheet, *at, new.clone()))).collect()
        };
        for (sheet, at, new) in written {
            for (sheet, area) in self.referred_by(&new, sheet, at) {
                if moved.changes(sheet, area) {
                    return refused("a formula", self.sheets[sheet].name, area);
                }
            }
        }
        for table in &facts.tables {
            if let Some(at) = self.position(&table.sheet) {
                if [moved.from, moved.to].iter().any(|(sheet, area)| *sheet == at && area.0 <= table.area.2 && table.area.0 <= area.2 && area.1 <= table.area.3 && table.area.1 <= area.3) {
                    return refused("a table", &table.sheet, table.area);
                }
            }
        }
        Ok(())
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    /// What Excel did to Range variables.
    #[test]
    fn a_cut_changes_references_as_in_excel() {
        let changes = |from: Area, to: (usize, Area), area: Area| Moved { from: (0, from), to }.changes(0, area);
        let (a1, f1) = ((1, 1, 1, 1), (0, (1, 6, 1, 6)));
        assert!(changes(a1, f1, a1) && changes(a1, f1, (1, 6, 1, 6)));
        // A1 went out of A1:A5 to the side, and A3 out of its middle.
        assert!(!changes(a1, f1, (1, 1, 5, 1)) && !changes((3, 1, 3, 1), f1, (1, 1, 5, 1)) && !changes(a1, f1, (1, 1, 5, 2)));
        // A5 went on down: A1:A5 becomes A1:A9.
        assert!(changes((5, 1, 5, 1), (0, (9, 1, 9, 1)), (1, 1, 5, 1)));
        // F1:F3 written over is gone, F1:F9 not.
        let over = (0, (1, 6, 3, 6));
        assert!(changes((1, 1, 3, 1), over, (1, 6, 3, 6)) && !changes((1, 1, 3, 1), over, (1, 6, 9, 6)));
        assert!(!changes((1, 1, 3, 1), (0, (9, 1, 11, 1)), (1, 1, LAST_ROW, 1)));
        assert!(changes((1, 1, 2, 1), (1, (3, 3, 4, 3)), (1, 1, 2, 1)));
    }
}
