//! `SpecialCells` in a macro: the blank cells of a Range, its constants or its formulas.

use super::moves::{areas, failed, is_one, LAST_COLUMN, LAST_ROW};
use super::{Area, LiveSheet, Place, MOST_CELLS};
use crate::convert::c_lng;
use crate::error::VbaResult;
use crate::variant::{Range, Sheet, Variant};
use std::collections::BTreeMap;

const FORMULAS: i32 = -4123;
const CONSTANTS: i32 = 2;
const BLANKS: i32 = 4;
const VISIBLE: i32 = 12;
const COMMENTS: i32 = -4144;
const VALIDATION: i32 = -4174;

const NUMBERS: i32 = 1;
const TEXTS: i32 = 2;
const LOGICALS: i32 = 4;
const ERRORS: i32 = 16;
const ANY: i32 = NUMBERS + TEXTS + LOGICALS + ERRORS;

/// First and last column of cells next to each other in a row.
type Run = (u32, u32);

fn runs(mut columns: Vec<u32>) -> Vec<Run> {
    columns.sort_unstable();
    let mut runs: Vec<Run> = Vec::new();
    for column in columns {
        match runs.last_mut() {
            Some(last) if column <= last.1 + 1 => last.1 = column,
            _ => runs.push((column, column)),
        }
    }
    runs
}

/// The areas Excel divides cells into, in its order. Cells next to each other in a row are an area
/// with the same columns of the next row. An area of one column takes its column from the longer
/// one above it, and so does one that ends in the same column as that.
fn divided(rows: BTreeMap<u32, Vec<Run>>) -> Vec<Area> {
    let mut rows: Vec<(u32, Vec<Run>)> = rows.into_iter().collect();
    for i in (1..rows.len()).rev() {
        let (above, below) = rows.split_at_mut(i);
        let (Some((row, above)), Some((next, below))) = (above.last_mut(), below.first()) else { continue };
        if *row + 1 != *next {
            continue;
        }
        while let Some((at, part)) = below.iter().find_map(|part| {
            let takes = |run: &Run| run.0 <= part.0 && part.1 <= run.1 && run != part && (part.0 == part.1 || part.1 == run.1);
            above.iter().position(takes).map(|at| (at, *part))
        }) {
            let whole = above[at];
            let parts = [(whole.0, part.0 - 1), part, (part.1 + 1, whole.1)];
            above.splice(at..=at, parts.into_iter().filter(|p| p.0 <= p.1));
        }
    }
    let mut found: Vec<Area> = Vec::new();
    // Those that reach the row before.
    let mut open: BTreeMap<Run, usize> = BTreeMap::new();
    let mut before = 0;
    for (row, runs) in rows {
        let last = std::mem::take(&mut open);
        for run in runs {
            let at = match last.get(&run).filter(|_| before + 1 == row) {
                Some(at) => *at,
                None => {
                    found.push((row, run.0, row, run.1));
                    found.len() - 1
                }
            };
            found[at].2 = row;
            open.insert(run, at);
        }
        before = row;
    }
    // A column counts from where it ends, and a wider area from where it starts.
    found.sort_by_key(|a| (if a.1 == a.3 { a.2 } else { a.0 }, a.1));
    found
}

/// The areas that single cells make.
pub(super) fn found_in(cells: impl Iterator<Item = Place>) -> Vec<Area> {
    let mut rows: BTreeMap<u32, Vec<u32>> = BTreeMap::new();
    cells.for_each(|at| rows.entry(at.0).or_default().push(at.1));
    divided(rows.into_iter().map(|(row, columns)| (row, runs(columns))).collect())
}

impl LiveSheet {
    /// `range.SpecialCells(kind, value)`.
    pub(crate) fn special_cells(&self, range: &Range, kind: &Variant, value: Option<&Variant>) -> VbaResult<Vec<Area>> {
        self.book.open(self.at)?;
        let kind = c_lng(&kind.default_value())?;
        let value = value.filter(|v| !matches!(v, Variant::Missing)).map_or(Ok(ANY), |v| c_lng(&v.default_value()))?;
        if kind == VISIBLE {
            // One cell stands for the whole sheet.
            let mut wanted = areas(range)?;
            if let [one] = wanted[..] {
                if is_one(one) {
                    wanted = vec![(1, 1, LAST_ROW, LAST_COLUMN)];
                }
            }
            let found = self.shown_cells(&wanted);
            return if found.is_empty() { Err(failed("No cells were found.")) } else { Ok(found) };
        }
        if kind == COMMENTS {
            let found = self.cells_with_notes(&areas(range)?);
            return if found.is_empty() { Err(failed("No cells were found.")) } else { Ok(found) };
        }
        if kind == VALIDATION {
            return self.cells_with_rules(areas(range)?);
        }
        if !matches!(kind, FORMULAS | CONSTANTS | BLANKS) {
            return Err(failed("Codcel's SpecialCells finds blanks, constants, formulas, comments, data validation, visible cells and the last cell only"));
        }
        if kind != BLANKS && value == 0 {
            return Err(failed("Unable to get the SpecialCells property of the Range class"));
        }
        let used = self.used_range().unwrap_or((1, 1, 1, 1));
        let mut wanted = areas(range)?;
        // One cell stands for all those in use.
        if let [one] = wanted[..] {
            if is_one(one) {
                wanted = vec![(1, 1, used.2, used.3)];
            }
        }
        let mut rows: BTreeMap<u32, Vec<u32>> = BTreeMap::new();
        let mut looked = 0;
        for (top, left, bottom, right) in wanted {
            let (bottom, right) = (bottom.min(used.2).min(LAST_ROW), right.min(used.3).min(LAST_COLUMN));
            if top > bottom || left > right {
                continue;
            }
            looked += u64::from(bottom - top + 1) * u64::from(right - left + 1);
            if looked > MOST_CELLS {
                return Err(failed("Codcel can't look at so many cells"));
            }
            for at in (top..=bottom).flat_map(|row| (left..=right).map(move |column| (row, column))) {
                if self.is_special(at, kind, value)? {
                    rows.entry(at.0).or_default().push(at.1);
                }
            }
        }
        // A cell of merged ones stands for them all.
        for merged in self.merged() {
            let is_in = |(_, columns): (&u32, &Vec<u32>)| columns.iter().any(|column| (merged.1..=merged.3).contains(column));
            if rows.range(merged.0..=merged.2).any(is_in) {
                (merged.0..=merged.2).for_each(|row| rows.entry(row).or_default().extend(merged.1..=merged.3));
            }
        }
        let found = divided(rows.into_iter().map(|(row, columns)| (row, runs(columns))).collect());
        if found.is_empty() { Err(failed("No cells were found.")) } else { Ok(found) }
    }

    /// The cells that have data validation, in the order of the rules: one cell stands for the whole sheet.
    fn cells_with_rules(&self, mut wanted: Vec<Area>) -> VbaResult<Vec<Area>> {
        if let [one] = wanted[..] {
            if is_one(one) {
                wanted = vec![(1, 1, LAST_ROW, LAST_COLUMN)];
            }
        }
        let common = |a: &Area, b: &Area| {
            let area = (a.0.max(b.0), a.1.max(b.1), a.2.min(b.2), a.3.min(b.3));
            (area.0 <= area.2 && area.1 <= area.3).then_some(area)
        };
        let (ruled, unknown) = self.book.shown_facts(|facts| {
            let (ruled, unknown) = facts.ruled(self.book.sheets[self.at].name);
            (ruled, unknown.to_vec())
        });
        if unknown.iter().any(|area| wanted.iter().any(|a| common(a, area).is_some())) {
            return Err(failed("Codcel doesn't know which cells have data validation once a macro has changed it, or has copied, filled or inserted cells"));
        }
        let mut found: Vec<Area> = Vec::new();
        let joins = |a: &Area, b: &Area| {
            let (below, beside) = (a.2 + 1 == b.0 || b.2 + 1 == a.0, a.3 + 1 == b.1 || b.3 + 1 == a.1);
            (below && (a.1, a.3) == (b.1, b.3)) || (beside && (a.0, a.2) == (b.0, b.2))
        };
        for mut area in ruled.iter().flat_map(|area| wanted.iter().filter_map(move |a| common(a, area))) {
            // One that lies against another makes one area with it, which is then the last.
            while let Some(at) = found.iter().position(|other| joins(other, &area)) {
                let other = found.remove(at);
                area = (area.0.min(other.0), area.1.min(other.1), area.2.max(other.2), area.3.max(other.3));
            }
            found.push(area);
        }
        if found.is_empty() { Err(failed("No cells were found.")) } else { Ok(found) }
    }

    /// `range.RowDifferences(comparison)` (`by_row`), where a row's cells differ from the one in the column of
    /// `comparison`, and `range.ColumnDifferences(comparison)`: by the text of their formulas in R1C1 form.
    pub(crate) fn differences(&self, range: &Range, comparison: &Range, by_row: bool) -> VbaResult<Vec<Area>> {
        self.book.open(self.at)?;
        let what = if by_row { "Row" } else { "Column" };
        let [area] = areas(range)?[..] else { return Err(failed(&format!("Codcel's {what}Differences takes one area"))) };
        let (row, column) = areas(comparison)?.first().map_or((0, 0), |a| (a.0, a.1));
        if !super::within(&area, (row, column)) {
            return Err(failed(&format!("Unable to get the {what}Differences property of the Range class")));
        }
        let used = self.used_range().unwrap_or((1, 1, 1, 1));
        let (bottom, right) = (area.2.min(used.2), area.3.min(used.3));
        if u64::from((bottom + 1).saturating_sub(area.0)) * u64::from((right + 1).saturating_sub(area.1)) > MOST_CELLS {
            return Err(failed("Codcel can't look at so many cells"));
        }
        let one = Range { more: Vec::new(), ..range.clone() };
        let text = |at: Place| -> VbaResult<String> {
            let cell = one.cell(i64::from(at.0 - area.0) + 1, i64::from(at.1 - area.1) + 1)?;
            let text = crate::cells::formula(&Variant::Object(crate::variant::Object::Range(cell)), true)?;
            Ok(crate::convert::c_str(&text)?.to_string_lossy().to_lowercase())
        };
        let mut wanted = std::collections::HashMap::new();
        let mut rows: BTreeMap<u32, Vec<u32>> = BTreeMap::new();
        for at in (area.0..=bottom).flat_map(|row| (area.1..=right).map(move |column| (row, column))) {
            let like = if by_row { (at.0, column) } else { (row, at.1) };
            if at == like {
                continue;
            }
            if let std::collections::hash_map::Entry::Vacant(place) = wanted.entry(like) {
                place.insert(text(like)?);
            }
            if text(at)? != wanted[&like] {
                rows.entry(at.0).or_default().push(at.1);
            }
        }
        let found = divided(rows.into_iter().map(|(row, columns)| (row, runs(columns))).collect());
        if found.is_empty() { Err(failed("No cells were found.")) } else { Ok(found) }
    }

    fn is_special(&self, at: Place, kind: i32, value: i32) -> VbaResult<bool> {
        let (used, formula) = {
            let state = self.book.state();
            let cells = &state.sheets[self.at];
            // An error typed into a cell, which the generated code gives as a formula.
            // A cell that a formula in another fills is neither blank, a constant nor a formula.
            if cells.spills.holds(at) && !cells.values.contains_key(&at) {
                return Ok(false);
            }
            (cells.is_used(at), cells.new.contains_key(&at) || (cells.formulas.contains(&at) && !self.book.facts.is_constant(self.key(), at.0, at.1)))
        };
        if !used || kind == BLANKS {
            return Ok(!used && kind == BLANKS);
        }
        if formula != (kind == FORMULAS) {
            return Ok(false);
        }
        if value & ANY == ANY {
            return Ok(true);
        }
        let of = match self.cell(at.0, at.1)? {
            Variant::Empty => return Ok(false),
            Variant::String(_) => TEXTS,
            Variant::Boolean(_) => LOGICALS,
            Variant::Error(_) => ERRORS,
            _ => NUMBERS,
        };
        Ok(value & of != 0)
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    /// The areas of the cells with a 1, as Excel's `Address` gives them.
    fn of(grid: &str) -> String {
        let rows = grid.split('/').zip(1..).map(|(line, row)| {
            (row, runs(line.chars().zip(1..).filter(|(c, _)| *c == '1').map(|(_, column)| column).collect()))
        });
        let name = |row: u32, column: u32| format!("{}{row}", crate::range::column_letters(column));
        let area = |a: &Area| if is_one(*a) { name(a.0, a.1) } else { format!("{}:{}", name(a.0, a.1), name(a.2, a.3)) };
        divided(rows.filter(|(_, runs)| !runs.is_empty()).collect()).iter().map(area).collect::<Vec<_>>().join(",")
    }

    /// The grids and areas are Excel's.
    #[test]
    fn cells_are_divided_as_excel_does() {
        for (grid, areas) in GRIDS {
            assert_eq!(of(grid), *areas, "{grid}");
        }
    }

    const GRIDS: &[(&str, &str)] = &[
        ("00010/01000/00010/00101/00100/10101", "D1,B2,D3,E4,A6,C4:C6,E6"),
        ("01011/11001/00001/10011/10111/00100/00111/10010/01101", "B1,D1,A2:B2,E1:E3,D4:E5,A4:A5,C5:C7,E7,A8,D7:D8,B9:C9,E9"),
        ("11010/11110/11101/01111/00111/11111/10111", "D1:D2,A1:A3,C2:C3,E3,B1:B4,C4:E7,B6,A6:A7"),
        ("1010111/1011101/1111011/1111110/0100101/1000110/1100001/0100000/0101111", "C1,E1:F1,C2:E2,C3:D4,G1:G3,A1:A4,F3:F4,B3:B5,E4:E5,G5,E6:F6,A6:A7,G7,B7:B9,D9:G9"),
        ("11011/11110/01111/10000/10101/11101/00010/01111/01001/01001", "A1:B1,D1:E1,A2:D2,B3:E3,A4:A5,C5,A6:C6,E5:E6,D7,C8:D8,B8:B10,E8:E10"),
        ("11101/01111/00111/01100/11101/11111/11110/01111", "A1,C1,E1,B1:B2,C2:E3,B4:C4,A5:C5,E5,A6:E6,A7:D7,B8:E8"),
        ("0101000/1100100/0110110/0111111/1110110/0000001/0000001/1100001/0001001/1101101", "B1,D1,A2:B2,E2,B3:C3,E3:F3,B4:G4,A5:C5,E5:F5,A8:B8,D9,A10:B10,D10:E10,G6:G10"),
        ("00010/00010/01010/11000/00011/11011", "B3,D1:D3,A4:B4,D5:E6,A6:B6"),
        ("1100110/0110101/0100111/1101111/1110100/1101001/1111111/1110111", "A1,F1,C2,G2,B1:B3,F3:G4,A4:B4,D4,A5:C5,E1:E5,A6:B6,D6,G6,A7:D7,E7:G8,A8:C8"),
        ("00110/11110/11110/01011/11010/11101/11001/11101/00111", "A2:A3,C1:C3,B2:B4,E4,A5:B5,D1:D5,A6:C6,A7:B7,A8:C8,E6:E8,C9:E9"),
        ("10110/11010/01111/01010/01100/00001/00011", "C1,A1:A2,C3,E3,B2:B4,D1:D4,B5:C5,E6,D7:E7"),
        ("1000110/0010100/1110111/0000100/0111111/1111101/0110101/1101111/0010111", "A1,F1,C2,A3:C3,F3:G3,B5:D5,F5,A6:D6,B7:C7,E1:E7,G5:G7,A8:B8,D8,E8:G9,C9"),
        ("11111/10011/00111/10101/11111/11111/10011/10111/11110/11111", "B1:C1,A1:A2,D1:D3,C3:C4,E1:E4,B5:C6,D5:E7,A4:A8,C8:E8,A9:D9,A10:E10"),
        ("11110/01101/00000/10000/10011/10110/01000/01011", "A1:D1,B2:C2,E2,D5:E5,A4:A6,C6:D6,B7:B8,D8:E8"),
        ("1111110/1101100/1010001/1010001/1110110/1101101/1100110/1000000/1010011/1101111", "C1:F1,B1:B2,D2:E2,G3:G4,C3:C5,E5:F5,D6:E6,G6,B5:B7,E7:F7,A1:A9,C9,F9:G9,A10:B10,D10:G10"),
        ("11111/00001/11111/10110/00110/11001", "A1:D1,E1:E2,B3:E3,A3:A4,C4:D5,A6:B6,E6"),
        ("00110/00010/00010/10001/11100/11110/00010/11000/10011", "C1,D1:D3,A4,E4,A5:C6,D6:D7,B8,A8:A9,D9:E9"),
        ("000101/110000/000000/101101/011010/100101/100100/001010/100111/101001", "D1,F1,A2:B2,A4,C4:D4,F4,B5:C5,E5,F6,A6:A7,D6:D7,C8,E8,D9:E9,A9:A10,C10,F9:F10"),
        ("00011/10101/11000/00111/11111/10110/11111", "D1,A2,C2,E1:E2,A3:B3,C4:E4,B5:E5,A5:A6,C6:D6,A7:E7"),
        ("1101111/0011101/1011101/1101110/0111101/1111111/1101110/1101111/1111101", "A1:B1,D1:F1,C2:E3,A3,G1:G3,A4:B4,D4:F4,B5:E5,G5,A6:G6,A7:B8,D7:F8,A9:E9,G8:G9"),
        ("11010/00010/01001/01001/00000/10111/11011/01100/00111/00001", "A1:B1,D1:D2,B3:B4,E3:E4,A6,C6,D6:E7,A7:B7,B8:C8,C9:D9,E9:E10"),
        ("10001/11111/11110/10110/11110/11101/10011/11111", "E1,C2:E2,B2:B3,C3:D4,B5:D5,B6:C6,E6,A1:A7,D7:E7,A8:E8"),
        ("0110011/0111111/1110010/1111110/1110010/1110111/1001110/0010111/0001011/0110111", "B1:C1,B2:E2,G1:G2,B3:C3,B4:E4,B5:C6,G6,A3:A7,D7,F1:F7,C8,E6:E8,F8:G9,D9,B10:C10,E10:G10"),
        ("10111/00000/10110/11011/10010/00001", "A1,C1:E1,C3,B4,E4,A3:A5,D3:D5,E6"),
    ];
}
