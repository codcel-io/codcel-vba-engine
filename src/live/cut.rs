//! `Cut`: cells moved with what they hold and their number formats. The formulas, names and Range
//! variables that refer to them follow, as in Excel. What can't is an error.

use super::formulas::Lost;
use super::tables::By;
use super::moves::{failed, Content, Held, Put, LAST_COLUMN, LAST_ROW};
use super::references::references;
use super::{within, Area, LiveWorkbook, MOST_CELLS};
use crate::entry::Look;
use crate::error::VbaResult;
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

/// What a macro did that changes a Range made before.
#[derive(Debug, Clone, Copy)]
pub(super) enum Change {
    Cut(Moved),
    Shifted(super::shift::Shift),
}

/// The cells the workbook's formulas and names refer to.
#[derive(Default)]
pub(super) struct Referred {
    /// Whether a formula or a name does, the sheet and the cells.
    cells: BTreeSet<(&'static str, usize, Area)>,
    /// A name in a formula that isn't known.
    pub(super) unknown: Option<String>,
}

fn inside(area: Area, outer: Area) -> bool {
    within(&outer, (area.0, area.1)) && within(&outer, (area.2, area.3))
}

impl Moved {
    /// What Excel makes of a reference to `area` of `sheet`, as measured with 9,800 random ones. Cells that all
    /// went are followed, and those all written over are lost. Of others an end that went along the reference's
    /// rows or columns is followed, one that went elsewhere is left out, and so is one written over, unless
    /// the reference ends with it.
    pub(super) fn area(&self, sheet: usize, area: Area) -> Result<(usize, Area), Lost> {
        let Moved { from: (source, from), to: (target, to) } = *self;
        if (source, from) == (target, to) {
            return Ok((sheet, area));
        }
        let turned = |a: Area| (a.1, a.0, a.3, a.2);
        if sheet == source && inside(area, from) {
            let by = |line: u32, from: u32, to: u32| line - from + to;
            return Ok((target, (by(area.0, from.0, to.0), by(area.1, from.1, to.1), by(area.2, from.0, to.0), by(area.3, from.1, to.1))));
        }
        if sheet == target && inside(area, to) {
            return Err(Lost::Cells);
        }
        let meets = |a: Area, b: Area| a.0 <= b.2 && b.0 <= a.2 && a.1 <= b.3 && b.1 <= a.3;
        let met = sheet == source && meets(area, from);
        if met && source == target && meets(from, to) {
            // Not measured, as far as an end of it isn't among the cells that go.
            return Err(Lost::Unsure);
        }
        let holds = |line: u32, of: Area| of.0 <= line && line <= of.2;
        // By rows, and by columns turned round.
        let ways = [(area, from, to, false), (turned(area), turned(from), turned(to), true)];
        // Whole columns and rows stay whole.
        let goes = |of: Area, cells: Area, across: bool| (of.0, of.2) != (1, if across { LAST_COLUMN } else { LAST_ROW }) && cells.1 <= of.1 && of.3 <= cells.3;
        let back = |found: Area, across: bool| Ok((sheet, if across { turned(found) } else { found }));
        if met {
            for (of, from, to, across) in ways {
                let (starts, ends) = (holds(of.0, from), holds(of.2, from));
                if !goes(of, from, across) || !(starts || ends) {
                    continue;
                }
                let mut now = of;
                if source != target {
                    if starts { now.0 = from.2 + 1 } else { now.2 = from.0 - 1 }
                    return back(now, across);
                }
                if from.1 != to.1 {
                    continue;
                }
                let by = |line: u32| line - from.0 + to.0;
                if starts {
                    if holds(of.2, to) {
                        (now.0, now.2) = ((from.2 + 1).min(by(of.0)), of.2.max(to.2));
                    } else if by(of.0) <= of.2 {
                        now.0 = by(of.0).min(from.2 + 1);
                    }
                } else if holds(of.0, to) {
                    (now.0, now.2) = (of.0.min(to.0), by(of.2).max(from.0 - 1));
                } else if by(of.2) >= of.0 {
                    now.2 = by(of.2).max(from.0 - 1);
                }
                return back(now, across);
            }
        }
        if sheet == target && meets(area, to) {
            for (of, _, to, across) in ways {
                let mut now = of;
                if !goes(of, to, across) {
                    continue;
                } else if to.0 < of.0 && of.0 <= to.2 {
                    now.0 = to.2 + 1;
                } else if to.0 <= of.2 && of.2 < to.2 {
                    now.2 = to.0 - 1;
                }
                if now != of {
                    return if met { Err(Lost::Unsure) } else { back(now, across) };
                }
            }
            // Nothing is left but what went and what was written over.
            let size = |a: Area| u64::from(a.2 - a.0 + 1) * u64::from(a.3 - a.1 + 1);
            let shared = |b: Area| size((area.0.max(b.0), area.1.max(b.1), area.2.min(b.2), area.3.min(b.3)));
            if met && shared(from) + shared(to) == size(area) {
                return Err(Lost::Unsure);
            }
        }
        Ok((sheet, area))
    }
}

pub(super) fn place_of(area: Area) -> String {
    if (area.0, area.2) == (1, LAST_ROW) {
        return format!("{}:{}", column_letters(area.1), column_letters(area.3));
    }
    if (area.1, area.3) == (1, LAST_COLUMN) {
        return format!("{}:{}", area.0, area.2);
    }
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
        self.check_unlocked(source, &[from])?;
        self.check_unlocked(target, &[pasted])?;
        if source != target {
            self.check_unlocked_for_all(target, pasted)?;
        }
        self.check_cut(&moved)?;
        self.check_merged(source, &[from])?;
        self.check_arrays(source, &[from], None)?;
        self.check_arrays(target, &[pasted], (source == target).then_some(from))?;

        let (used, there) = (self.last(source), self.last(target));
        let height = if (from.0, from.2) == (1, LAST_ROW) { used.0.max(there.0) } else { from.2 - from.0 + 1 };
        let width = if (from.1, from.3) == (1, LAST_COLUMN) { used.1.max(there.1) } else { from.3 - from.1 + 1 };
        if u64::from(height) * u64::from(width) > MOST_CELLS {
            return Err(failed("Codcel can't cut so many cells"));
        }
        let area_of = |on: usize, area: Area| moved.area(on, area);
        self.with_names(&area_of, |names| {
            let is_in = |(on, cells): (usize, Area), key: (usize, super::Place)| on == key.0 && within(&cells, key.1);
            let changed = self.formulas_follow(("cut", &|key| is_in(moved.from, key) || is_in(moved.to, key)), &area_of, names)?;
            let (mut there, mut here) = (Vec::new(), Vec::new());
            for (row, column) in (0..height).flat_map(|row| (0..width).map(move |column| (row, column))) {
                let (at, goes) = ((from.0 + row, from.1 + column), (to.0 + row, to.1 + column));
                let mut held = self.held(source, at, false)?;
                if let Content::Formula(text, _) = &mut held.content {
                    let new = self.new_in((source, at));
                    let now = self.formula_moved((source, at), (target, goes), new, ("cut", &area_of))?;
                    *text = now.ok_or_else(|| failed(&format!("Codcel can't cut {}!{}{}, which has a formula", self.tab(source), column_letters(at.1), at.0)))?.0;
                    self.check_formula(target, goes, text)?;
                }
                there.push(Put::held(goes, held));
                if source != target || !within(&pasted, at) {
                    self.check(source, at, true)?;
                    here.push(Put::held(at, Held { content: Content::Value(Variant::Empty), look: Look::General }));
                }
            }
            let others = self.formula_puts(changed)?;
            let place = |row: u32, column: u32| ((from.0 + row, from.1 + column), (to.0 + row, to.1 + column));
            let locks = self.locks_of(source, (0..height).flat_map(|row| (0..width).map(move |column| place(row, column))));
            // On a protected sheet the cells they leave stay unlocked.
            if !locks.is_empty() && !self.blocks(source) {
                self.lock(source, from, true);
            }
            self.bring_locks(target, locks);
            let formats = self.formats_of(source, target, (0..height).flat_map(|row| (0..width).map(move |column| place(row, column))));
            self.cut_merged((source, from), (target, pasted));
            self.forget_links(source, &[from]);
            self.forget_links(target, &[pasted]);
            self.forget_rules(source, &[from]);
            self.forget_rules(target, &[pasted]);
            // Whole arrays move, over cells they were in.
            self.put_checked(target, there, false)?;
            self.put_checked(source, here, false)?;
            self.clear_faces(source, from);
            self.bring_formats(target, formats);
            others.into_iter().try_for_each(|(sheet, puts)| self.put(sheet, puts))
        })?;
        self.outline_follows((source, from), (target, pasted));
        self.cut_notes((source, from), (target, pasted));
        self.state().cuts.push(Change::Cut(moved));
        self.tables_follow(target, &[pasted], By::Pasting)?;
        Ok(pasted)
    }

    /// The cells that the formulas and names refer to.
    pub(super) fn all_referred(&self) -> Referred {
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
                if let Some(at) = self.saved_position(sheet.as_deref().unwrap_or(own)) {
                    referred.cells.insert((what, at, area));
                }
            }
            if let Some(word) = found.words.into_iter().find(|word| !is_known(word)) {
                referred.unknown.get_or_insert(word);
            }
        }
        for (_, sheet, address) in &names {
            let Some(at) = self.saved_position(sheet) else { continue };
            referred.cells.extend(address.split(',').filter_map(area_in).map(|area| ("a name", at, area)));
        }
        referred
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    /// What Excel did to Range variables.
    #[test]
    fn a_cut_changes_references_as_in_excel() {
        let changes = |from: Area, to: (usize, Area), area: Area| !matches!(Moved { from: (0, from), to }.area(0, area), Ok(now) if now == (0, area));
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

    /// What Excel made of references in formulas.
    #[test]
    fn a_cut_moves_the_ends_of_references_as_in_excel() {
        let of = |text: &str| area_in(text).unwrap_or_default();
        for (from, to, reference, expected) in [
            ("B1:F4", (0, "C8:G11"), "F9:I11", "H9:I11"),
            ("B1:F4", (0, "C8:G11"), "F6:F9", "F6:F7"),
            ("B1:F4", (0, "C8:G11"), "G7:G11", "G7:G11"),
            ("A6:C10", (0, "E6:G10"), "A9:D10", "A9:D10"),
            ("A6:C10", (0, "E6:G10"), "A9:E9", "D9:G9"),
            ("A1:XFD7", (0, "A8:XFD14"), "H5:L9", "H8:L14"),
            ("A2", (0, "D2"), "A1:A5", "A1:A5"),
            ("A1:B2", (1, "F1:G2"), "A1:A5", "A3:A5"),
            ("A2:B9", (0, "D2:E9"), "A2:B9", "D2:E9"),
        ] {
            let moved = Moved { from: (0, of(from)), to: (to.0, of(to.1)) };
            let found = moved.area(0, of(reference)).map(|(_, area)| place_of(area));
            assert_eq!(found.ok().as_deref(), Some(expected), "{from} {} {reference}", to.1);
        }
    }
}
