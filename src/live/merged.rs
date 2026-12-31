//! Merged cells in a macro, as Excel was seen to treat them. The first cell has what they all show, and the others
//! are blank and stay so: what is written to them is lost. A part of merged cells can't be cleared or pasted on,
//! and copies and cuts bring how cells are merged.

use super::moves::{failed, is_one, LAST_COLUMN, LAST_ROW};
use super::{Area, LiveSheet, LiveWorkbook, Place};
use crate::error::{VbaError, VbaResult};

const SIZES: &str = "To do this, all the merged cells need to be the same size.";

fn meet(a: &Area, b: &Area) -> bool {
    a.0 <= b.2 && b.0 <= a.2 && a.1 <= b.3 && b.1 <= a.3
}

fn holds(outer: &Area, inner: &Area) -> bool {
    outer.0 <= inner.0 && inner.2 <= outer.2 && outer.1 <= inner.1 && inner.3 <= outer.3
}

pub(super) fn is_covered(merged: &[Area], at: Place) -> bool {
    merged.iter().any(|area| super::within(area, at) && (area.0, area.1) != at)
}

fn one_cell(at: Place) -> Area {
    (at.0, at.1, at.0, at.1)
}

/// The error for a change of only some of the cells that are merged.
pub(super) fn part_of_merged() -> VbaError {
    failed("We can't do that to a merged cell.")
}

/// `area` with all of the merged cells it has a part of.
pub(super) fn grown(merged: &[Area], mut area: Area) -> Area {
    while let Some(more) = merged.iter().find(|other| meet(other, &area) && !holds(&area, other)) {
        area = (area.0.min(more.0), area.1.min(more.1), area.2.max(more.2), area.3.max(more.3));
    }
    area
}

/// Cells to paste: where they come from and go to, how many rows and columns there are of each, and whether they
/// are turned.
pub(super) struct Pasted<'a> {
    pub(super) source: (usize, &'a [Area]),
    pub(super) to: (usize, Area),
    /// The cells named to paste on, of which one stands for as many as were copied.
    pub(super) named: Area,
    pub(super) transpose: bool,
    /// Whether it brings formats, and with them how cells are merged, and whether it brings values.
    pub(super) brings: (bool, bool),
}

impl LiveWorkbook {
    pub(super) fn merged(&self, sheet: usize) -> Vec<Area> {
        self.state().sheets[sheet].merged.clone()
    }

    pub(super) fn has_merged_in(&self, sheet: usize, area: &Area) -> bool {
        self.state().sheets[sheet].merged.iter().any(|merged| meet(merged, area))
    }

    /// Whether a cell is one of merged cells, and not the first.
    pub(super) fn is_covered(&self, sheet: usize, at: Place) -> bool {
        is_covered(&self.state().sheets[sheet].merged, at)
    }

    /// An error when `areas` have a part of merged cells and not all of them.
    pub(super) fn check_merged(&self, sheet: usize, areas: &[Area]) -> VbaResult<()> {
        let is_part = |merged: &Area| areas.iter().any(|area| meet(area, merged)) && !areas.iter().any(|area| holds(area, merged));
        if self.state().sheets[sheet].merged.iter().any(is_part) { Err(part_of_merged()) } else { Ok(()) }
    }

    /// `UnMerge`: of all the merged cells that `areas` have a part of.
    pub(super) fn unmerge(&self, sheet: usize, areas: &[Area]) {
        self.state().sheets[sheet].merged.retain(|merged| !areas.iter().any(|area| meet(area, merged)));
    }

    /// Notes that all of `area` are merged.
    pub(super) fn note_merged(&self, sheet: usize, area: Area) {
        self.unmerge(sheet, &[area]);
        if !is_one(area) {
            self.state().sheets[sheet].merged.push(area);
        }
    }

    /// An error for a command that moves cells or fills them, where some are merged.
    pub(super) fn check_not_merged(&self, sheet: usize, area: &Area, what: &str) -> VbaResult<()> {
        let merged: Vec<Area> = self.merged(sheet).into_iter().filter(|merged| meet(merged, area)).collect();
        let Some(first) = merged.first() else { return Ok(()) };
        let size = |a: &Area| (a.2 - a.0, a.3 - a.1);
        let cells = |a: &Area| u64::from(a.2 - a.0 + 1) * u64::from(a.3 - a.1 + 1);
        let is_all = merged.iter().all(|a| size(a) == size(first) && holds(area, a)) && merged.iter().map(cells).sum::<u64>() == cells(area);
        Err(failed(&if is_all { format!("Codcel can't {what} merged cells") } else { SIZES.to_string() }))
    }

    /// How cells are merged where they are pasted, once they are. An error for cells that can't be pasted there.
    pub(super) fn merged_by(&self, pasted: &Pasted) -> VbaResult<Vec<Area>> {
        let ((source, from), (target, to)) = (pasted.source, pasted.to);
        let (here, there) = (self.merged(source), self.merged(target));
        let met: Vec<Area> = here.into_iter().filter(|merged| from.iter().any(|area| meet(area, merged))).collect();
        let on: Vec<Area> = there.iter().filter(|merged| meet(merged, &to)).copied().collect();
        if met.is_empty() && on.is_empty() {
            return Ok(there);
        }
        let [from] = from else {
            return Err(failed("Codcel can't copy several areas with merged cells, or to them"));
        };
        let is_whole = (from.0, from.2) == (1, LAST_ROW) || (from.1, from.3) == (1, LAST_COLUMN);
        if is_whole && met.iter().any(|merged| !holds(from, merged)) {
            return Err(failed("Codcel can't copy rows or columns with only some of the cells that are merged"));
        }
        // Merged cells of which the first is copied stay so, as far as they are.
        let kept = |merged: &Area| (merged.0, merged.1, merged.2.min(from.2), merged.3.min(from.3));
        let copied: Vec<Area> = met.iter().filter(|m| super::within(from, (m.0, m.1))).map(kept).filter(|m| !is_one(*m)).collect();
        let (mut height, mut width) = (from.2 - from.0 + 1, from.3 - from.1 + 1);
        if pasted.transpose {
            (height, width) = (width, height);
        }
        let place = |merged: &Area| {
            let (a, b) = ((merged.0 - from.0, merged.2 - from.0), (merged.1 - from.1, merged.3 - from.1));
            let (rows, columns) = if pasted.transpose { (b, a) } else { (a, b) };
            (to.0 + rows.0, to.1 + columns.0, to.0 + rows.1, to.1 + columns.1)
        };
        let mut brought = Vec::new();
        if !copied.is_empty() {
            let times = u64::from((to.2 - to.0 + 1) / height) * u64::from((to.3 - to.1 + 1) / width);
            if times * copied.len() as u64 > super::MOST_CELLS {
                return Err(failed("Codcel can't paste so many merged cells"));
            }
            for down in (0..to.2 - to.0 + 1).step_by(height as usize) {
                for across in (0..to.3 - to.1 + 1).step_by(width as usize) {
                    brought.extend(copied.iter().map(place).map(|m| (m.0 + down, m.1 + across, m.2 + down, m.3 + across)));
                }
            }
        }
        let (formats, values) = pasted.brings;
        if !formats {
            let is_same = brought.len() == on.len() && brought.iter().all(|merged| on.contains(merged));
            return match (on.is_empty() || is_same, values) {
                (true, _) => Ok(there),
                (false, true) => Err(failed(SIZES)),
                (false, false) => Err(failed("Codcel can't paste formulas on merged cells")),
            };
        }
        // One cell pasted on merged cells becomes theirs.
        if values && is_one(*from) && on == [pasted.named] {
            return Ok(there);
        }
        if values && on.iter().any(|merged| !holds(&to, merged)) {
            return Err(part_of_merged());
        }
        Ok(there.into_iter().filter(|merged| !meet(merged, &to)).chain(brought).collect())
    }

    pub(super) fn set_merged(&self, sheet: usize, merged: Vec<Area>) {
        self.state().sheets[sheet].merged = merged;
    }

    /// Cells that were cut take how they are merged with them.
    pub(super) fn cut_merged(&self, (source, from): (usize, Area), (target, to): (usize, Area)) {
        let moved: Vec<Area> = self.merged(source).into_iter().filter(|merged| holds(&from, merged)).collect();
        self.unmerge(source, &[from]);
        self.unmerge(target, &[to]);
        let place = |a: Area| (to.0 + a.0 - from.0, to.1 + a.1 - from.1, to.0 + a.2 - from.0, to.1 + a.3 - from.1);
        self.state().sheets[target].merged.extend(moved.into_iter().map(place));
    }
}

impl LiveSheet {
    /// The cells that are merged now.
    pub(crate) fn merged(&self) -> Vec<Area> {
        self.book.merged(self.at)
    }

    /// `areas` as Excel selects them: with all of the merged cells they have a part of.
    pub(super) fn with_merged(&self, areas: Vec<Area>) -> Vec<Area> {
        let merged = self.merged();
        if merged.is_empty() { areas } else { areas.into_iter().map(|area| grown(&merged, area)).collect() }
    }

    /// A cell, or the first of those it is merged with.
    pub(super) fn first_merged(&self, at: Place) -> Place {
        self.merged().iter().find(|area| meet(area, &one_cell(at))).map_or(at, |area| (area.0, area.1))
    }
}

/// What `r.Offset(down, right)` counts from: a cell of merged ones stands for them all, and goes on after them.
/// None where Excel moves the cells as they are.
pub(crate) fn offset_from(merged: &[Area], area: Area, (down, right): (i64, i64)) -> Option<(i64, i64)> {
    let of = merged.iter().find(|merged| **merged == area || (is_one(area) && meet(merged, &area)))?;
    let past = |by: i64, first: u32, last: u32| if by > 0 { by + i64::from(last - first) } else { by };
    Some((past(down, area.0, of.2), past(right, area.1, of.3)))
}

#[cfg(test)]
mod tests {
    use super::*;

    /// Excel's results with B2:C3 merged.
    #[test]
    fn an_offset_goes_past_merged_cells() {
        let merged = [(2, 2, 3, 3)];
        assert_eq!(offset_from(&merged, (2, 2, 2, 2), (1, 0)), Some((2, 0)));
        assert_eq!(offset_from(&merged, (3, 3, 3, 3), (1, 1)), Some((1, 1)));
        assert_eq!(offset_from(&merged, (3, 2, 3, 2), (-1, 0)), Some((-1, 0)));
        assert_eq!(offset_from(&merged, (2, 2, 3, 3), (0, 2)), Some((0, 3)));
        assert_eq!(offset_from(&merged, (2, 2, 3, 2), (1, 0)), None);
        assert_eq!(offset_from(&merged, (1, 1, 1, 1), (1, 1)), None);
    }

    #[test]
    fn an_area_grows_to_whole_merged_cells() {
        let merged = [(2, 2, 3, 3), (3, 4, 5, 4)];
        assert_eq!(grown(&merged, (3, 1, 3, 2)), (2, 1, 3, 3));
        assert_eq!(grown(&merged, (1, 3, 1, 4)), (1, 3, 1, 4));
        assert_eq!(grown(&merged, (3, 3, 3, 4)), (2, 2, 5, 4));
    }
}
