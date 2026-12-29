//! The outline of a sheet, `Rows("2:4").Group` and `ActiveSheet.Outline.ShowLevels 1`: rows and columns have a level
//! from 1 to 8, and those of a deeper level are hidden together.

use super::filter::{Hidden, Lines};
use super::moves::{areas, failed, LAST_COLUMN, LAST_ROW};
use super::shift::Shift;
use super::{Area, LiveSheet, LiveWorkbook};
use crate::convert::{c_bool, c_dbl, c_lng};
use crate::error::{VbaError, VbaResult};
use crate::objects::bind;
use crate::variant::{Range, RangeUnit, Variant};

type Run = (u32, u32);

const DEEPEST: u32 = 8;
const SHOW_FAILED: &str = "ShowLevels method of Outline class failed";

/// The levels of rows or of columns: in the first the lines whose level is above 1, in the next those above 2, and so on.
#[derive(Debug, Clone, PartialEq, Default)]
struct Levels([Lines; 7]);

impl Levels {
    fn of(runs: &[(u32, u32, u32)]) -> Levels {
        Levels(std::array::from_fn(|above| Lines::of(runs.iter().filter(|(.., level)| *level > above as u32 + 1).map(|(first, last, _)| (*first, *last)))))
    }

    fn level(&self, line: u32) -> u32 {
        1 + self.0.iter().filter(|lines| lines.contains(line)).count() as u32
    }

    /// One level more; says whether any line could have it.
    fn group(&mut self, run: Run) -> bool {
        if self.0[6].others(run.0, run.1).is_empty() {
            return false;
        }
        for at in (1..self.0.len()).rev() {
            for (first, last) in self.0[at - 1].within(run) {
                self.0[at].set(first, last, true);
            }
        }
        self.0[0].set(run.0, run.1, true);
        true
    }

    /// One level less; says whether any line was in a group.
    fn ungroup(&mut self, run: Run) -> bool {
        let was_any = self.0[0].is_in(run.0, run.1);
        for at in 0..self.0.len() {
            let deeper = self.0.get(at + 1).map(|lines| lines.within(run)).unwrap_or_default();
            self.0[at].set(run.0, run.1, false);
            deeper.into_iter().for_each(|(first, last)| self.0[at].set(first, last, true));
        }
        was_any
    }

    fn set(&mut self, (first, last): Run, level: u32) {
        for (above, lines) in (1..).zip(&mut self.0) {
            lines.set(first, last, level > above);
        }
    }

    fn shift(&mut self, moved: impl Fn(Run) -> Option<Run>, shift: &Shift) {
        self.0.iter_mut().for_each(|lines| *lines = lines.moved(&moved));
        // New lines have the level of those they look like.
        if let Some((first, last)) = shift.inserted() {
            let like = if shift.is_from_after() { last + 1 } else { first - 1 };
            self.set((first, last), self.level(like));
        }
    }
}

/// The outline of a sheet.
#[derive(Debug, Clone, PartialEq, Default)]
pub(crate) struct Outline {
    rows: Levels,
    columns: Levels,
    /// The totals are above the rows of a group, not below them.
    pub(super) above: bool,
    /// They are to the left of its columns.
    pub(super) left: bool,
}

impl Outline {
    /// Runs of rows and of columns with their level, as the workbook was saved.
    pub(crate) fn saved(rows: &[(u32, u32, u32)], columns: &[(u32, u32, u32)], (above, left): (bool, bool)) -> Outline {
        Outline { rows: Levels::of(rows), columns: Levels::of(columns), above, left }
    }

    fn of(&mut self, rows: bool) -> &mut Levels {
        if rows { &mut self.rows } else { &mut self.columns }
    }

    pub(super) fn shift(&mut self, moved: impl Fn(Run) -> Option<Run>, shift: &Shift) {
        self.of(shift.down).shift(moved, shift);
    }

    pub(super) fn level(&self, rows: bool, line: u32) -> u32 {
        if rows { self.rows.level(line) } else { self.columns.level(line) }
    }

    pub(super) fn set_level(&mut self, rows: bool, run: Run, level: u32) {
        self.of(rows).set(run, level);
    }
}

impl Hidden {
    /// Takes lines out of all groups; those that were in one show again.
    pub(super) fn clear_outline(&mut self, rows: bool, run: Run) {
        for line in self.outline.of(rows).0[0].within(run) {
            self.hide(rows, line, false);
        }
        self.outline.of(rows).set(run, 1);
    }

    /// Shows the lines in groups down to a level, and hides the deeper ones. Those in none stay as they are.
    fn show_levels(&mut self, rows: bool, level: u32) {
        let grouped = self.outline.of(rows).0[0].within((1, LAST_ROW));
        let deeper = self.outline.of(rows).0.get(level as usize - 1).map(|lines| lines.within((1, LAST_ROW))).unwrap_or_default();
        grouped.into_iter().for_each(|run| self.hide(rows, run, false));
        deeper.into_iter().for_each(|run| self.hide(rows, run, true));
    }

    /// The lines of the group that `line` has the totals of.
    fn group_of(&mut self, rows: bool, line: u32) -> Option<Run> {
        let before = if rows { !self.outline.above } else { !self.outline.left };
        let last = if rows { LAST_ROW } else { LAST_COLUMN };
        let level = self.outline.level(rows, line);
        let deeper = self.outline.of(rows).0.get(level as usize - 1)?;
        let near = if before { line.checked_sub(1).filter(|near| *near > 0)? } else { Some(line + 1).filter(|near| *near <= last)? };
        deeper.within((1, last)).into_iter().find(|run| (run.0..=run.1).contains(&near))
    }
}

/// The rows or columns a Range is, if it is whole ones.
fn lines_of(area: Area) -> Option<(bool, Run)> {
    if (area.1, area.3) == (1, LAST_COLUMN) {
        return Some((true, (area.0, area.2)));
    }
    ((area.0, area.2) == (1, LAST_ROW)).then_some((false, (area.1, area.3)))
}

impl LiveSheet {
    /// `r.Group`, `r.Ungroup` and `r.ClearOutline`.
    pub(super) fn outline(&self, range: &Range, member: &str, has_arguments: bool) -> VbaResult<()> {
        if has_arguments {
            return Err(failed("Codcel can't group the items of a PivotTable"));
        }
        let [area] = areas(range)?[..] else {
            return Err(failed(super::select::ONE_AREA));
        };
        if member == "clearoutline" {
            // Of one cell it is the whole sheet's.
            let area = if super::moves::is_one(area) { (1, 1, LAST_ROW, LAST_COLUMN) } else { area };
            let shows = self.book.hidden(self.at, |hidden| {
                let grouped = hidden.outline.of(true).0[0].within((area.0, area.2));
                grouped.into_iter().any(|(first, last)| hidden.rows.is_in(first, last))
            });
            // Excel keeps their old values until other rows are hidden or shown.
            if shows && self.book.leaves_out_hidden(self.at) {
                return Err(failed("Codcel can't follow a SUBTOTAL or AGGREGATE that leaves out hidden rows when ClearOutline shows rows: show them with Outline.ShowLevels first"));
            }
            self.book.hidden(self.at, |hidden| {
                hidden.clear_outline(true, (area.0, area.2));
                hidden.clear_outline(false, (area.1, area.3));
            });
            self.book.changed();
            return Ok(());
        }
        // Cells that aren't whole rows are grouped by their columns, unless they were asked for as rows.
        let is_rows = range.unit == RangeUnit::Rows || (area.1, area.3) == (1, LAST_COLUMN);
        let run = if is_rows { (area.0, area.2) } else { (area.1, area.3) };
        let groups = member == "group";
        let done = self.book.hidden(self.at, |hidden| if groups { hidden.outline.of(is_rows).group(run) } else { hidden.outline.of(is_rows).ungroup(run) });
        if done { Ok(()) } else { Err(failed(&format!("{} method of Range class failed", if groups { "Group" } else { "Ungroup" }))) }
    }

    /// `ws.Outline.ShowLevels RowLevels, ColumnLevels`.
    pub(super) fn show_levels(&self, args: Vec<Variant>, named: Vec<(&str, Variant)>) -> VbaResult<()> {
        self.check_command()?;
        let slots = bind(&["rowlevels", "columnlevels"], args, named)?;
        if slots.iter().all(Option::is_none) {
            return Err(failed(SHOW_FAILED));
        }
        let mut levels = [0_i64; 2];
        for (level, slot) in levels.iter_mut().zip(&slots) {
            // Without its decimals.
            *level = slot.as_ref().map_or(Ok(0.0), |value| c_dbl(&value.default_value()))?.trunc() as i64;
        }
        let [rows, columns] = levels.map(|level| u32::try_from(level).ok().filter(|level| *level <= DEEPEST));
        let (Some(rows), Some(columns)) = (rows, columns) else { return Err(failed(SHOW_FAILED)) };
        self.book.hidden(self.at, |hidden| {
            for (is_rows, level) in [(true, rows), (false, columns)] {
                // 0 leaves them as they are.
                if level > 0 {
                    hidden.show_levels(is_rows, level);
                }
            }
        });
        self.book.changed();
        Ok(())
    }

    /// `r.OutlineLevel`: Null when the lines' differ.
    pub(crate) fn outline_level(&self, range: &Range) -> VbaResult<Variant> {
        let error = || failed("Unable to get the OutlineLevel property of the Range class");
        let mut levels = Vec::new();
        for area in areas(range)? {
            let (rows, run) = lines_of(area).ok_or_else(error)?;
            self.book.hidden(self.at, |hidden| {
                let lines = &hidden.outline.of(rows).0;
                // Where the level changes is where a run of one of them starts or ends.
                let ends = lines.iter().flat_map(|lines| lines.within(run)).flat_map(|(first, last)| [first, last + 1]).filter(|line| *line <= run.1);
                let starts: Vec<u32> = std::iter::once(run.0).chain(ends).collect();
                levels.extend(starts.into_iter().map(|line| hidden.outline.level(rows, line)));
            });
        }
        let first = levels.first().copied().ok_or_else(error)?;
        Ok(if levels.iter().all(|level| *level == first) { Variant::Long(first as i32) } else { Variant::Null })
    }

    /// `r.OutlineLevel = 2`.
    pub(super) fn set_outline_level(&self, range: &Range, value: &Variant) -> VbaResult<()> {
        let error = || failed("Unable to set the OutlineLevel property of the Range class");
        let level = u32::try_from(c_lng(value)?).ok().filter(|level| (1..=DEEPEST).contains(level)).ok_or_else(error)?;
        for area in areas(range)? {
            let (rows, run) = lines_of(area).ok_or_else(error)?;
            self.book.hidden(self.at, |hidden| hidden.outline.set_level(rows, run, level));
        }
        Ok(())
    }

    /// The row or column of `r.ShowDetail`, and the group it has the totals of.
    fn detail(&self, range: &Range, verb: &str) -> VbaResult<(bool, u32, Run)> {
        let [area] = areas(range)?[..] else { return Err(failed("Codcel can't tell which group ShowDetail is of: give one row or column")) };
        let (rows, run) = lines_of(area).ok_or_else(|| failed(&format!("Unable to {verb} the ShowDetail property of the Range class")))?;
        if run.0 != run.1 {
            return Err(failed("Codcel can't tell which group ShowDetail is of: give one row or column"));
        }
        let group = self.book.hidden(self.at, |hidden| hidden.group_of(rows, run.0));
        let group = group.ok_or_else(|| failed("Codcel can't tell which group ShowDetail is of: the row or column isn't next to one"))?;
        Ok((rows, run.0, group))
    }

    /// `r.ShowDetail`.
    pub(crate) fn shows_detail(&self, range: &Range) -> VbaResult<Variant> {
        let (rows, _, group) = self.detail(range, "get")?;
        let shows = self.book.hidden(self.at, |hidden| !if rows { &hidden.rows } else { &hidden.columns }.others(group.0, group.1).is_empty());
        Ok(Variant::Boolean(shows))
    }

    /// `r.ShowDetail = False`.
    pub(super) fn show_detail(&self, range: &Range, value: &Variant) -> VbaResult<()> {
        let shows = c_bool(value)?;
        let (rows, line, group) = self.detail(range, "set")?;
        self.book.hidden(self.at, |hidden| {
            let level = hidden.outline.level(rows, line);
            let has_groups = hidden.outline.of(rows).0.get(level as usize).is_some_and(|deeper| deeper.is_in(group.0, group.1));
            if shows && has_groups {
                return Err(failed("Codcel can't tell which of the groups inside this one Excel shows with ShowDetail: use Outline.ShowLevels"));
            }
            hidden.hide(rows, group, !shows);
            Ok(())
        })?;
        self.book.changed();
        Ok(())
    }

    /// `ws.Outline.SummaryRow`: 0 above and 1 below; `SummaryColumn`: `xlSummaryOnLeft` and `xlSummaryOnRight`.
    pub(super) fn summary(&self, rows: bool) -> Variant {
        const LEFT: i32 = -4131;
        const RIGHT: i32 = -4152;
        self.book.hidden(self.at, |hidden| match rows {
            true => Variant::Long(i32::from(!hidden.outline.above)),
            false => Variant::Long(if hidden.outline.left { LEFT } else { RIGHT }),
        })
    }

    pub(super) fn set_summary(&self, rows: bool, value: &Variant) -> VbaResult<()> {
        let error = || failed(&format!("Unable to set the Summary{} property of the Outline class", if rows { "Row" } else { "Column" }));
        let first = match (rows, c_lng(value)?) {
            _ if self.book.blocks(self.at) => return Err(error()),
            (true, 0) | (false, -4131) => true,
            (true, 1) | (false, -4152) => false,
            _ => return Err(error()),
        };
        self.book.hidden(self.at, |hidden| if rows { hidden.outline.above = first } else { hidden.outline.left = first });
        Ok(())
    }
}

impl LiveWorkbook {
    /// Whole rows or columns that are cut take their levels along, and leave none.
    pub(super) fn outline_follows(&self, (source, from): (usize, Area), (target, to): (usize, Area)) {
        let Some((rows, run)) = lines_of(from) else { return };
        let first = if rows { to.0 } else { to.1 };
        if run.1 - run.0 >= LAST_COLUMN {
            return;
        }
        let levels: Vec<u32> = self.hidden(source, |hidden| (run.0..=run.1).map(|line| hidden.outline.level(rows, line)).collect());
        self.hidden(source, |hidden| hidden.outline.set_level(rows, run, 1));
        self.hidden(target, |hidden| (first..).zip(levels).for_each(|(line, level)| hidden.outline.set_level(rows, (line, line), level)));
    }
}

/// An error for a member an `Outline` hasn't got.
pub(super) fn no_member() -> VbaError {
    VbaError::new(crate::objects::NO_SUCH_MEMBER)
}

#[cfg(test)]
mod tests {
    use super::*;

    fn levels(of: &Levels) -> Vec<u32> {
        (1..=8).map(|line| of.level(line)).collect()
    }

    #[test]
    fn groups_have_levels() {
        let mut rows = Levels::of(&[(2, 4, 2), (7, 7, 3)]);
        assert_eq!(levels(&rows), [1, 2, 2, 2, 1, 1, 3, 1]);
        assert!(rows.group((3, 5)));
        assert_eq!(levels(&rows), [1, 2, 3, 3, 2, 1, 3, 1]);
        assert!(rows.ungroup((2, 7)));
        assert_eq!(levels(&rows), [1, 1, 2, 2, 1, 1, 2, 1]);
        assert!(rows.ungroup((1, 8)) && !rows.ungroup((1, 8)));
        // The eighth level is the last one.
        assert!((0..7).all(|_| rows.group((3, 3))) && !rows.group((3, 3)) && rows.group((3, 4)));
        assert_eq!(levels(&rows), [1, 1, 8, 2, 1, 1, 1, 1]);
    }

    #[test]
    fn levels_are_shown_and_cleared() {
        let mut hidden = Hidden::default();
        hidden.outline = Outline::saved(&[(2, 2, 2), (3, 3, 3), (4, 4, 2)], &[], (false, false));
        hidden.hide(true, (9, 9), true);
        let shown = |hidden: &Hidden| (1..=9).filter(|row| !hidden.rows.contains(*row)).collect::<Vec<u32>>();
        hidden.show_levels(true, 1);
        assert_eq!(shown(&hidden), [1, 5, 6, 7, 8]);
        hidden.show_levels(true, 2);
        assert_eq!(shown(&hidden), [1, 2, 4, 5, 6, 7, 8]);
        assert_eq!((hidden.group_of(true, 5), hidden.group_of(true, 4), hidden.group_of(true, 7)), (Some((2, 4)), Some((3, 3)), None));
        hidden.clear_outline(true, (1, 9));
        assert_eq!((shown(&hidden), hidden.outline.level(true, 3)), ((1..=8).collect(), 1));
    }
}
