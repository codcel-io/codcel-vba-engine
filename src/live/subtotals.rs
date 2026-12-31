//! `Range.Subtotal` and `Range.RemoveSubtotal` in a macro: a row with totals for each group of rows, and one for all.
//! They raise no `Change` event.

use super::moves::{areas, failed, is_one, Content, Put, LAST_COLUMN, LAST_ROW};
use super::select::{flag, whole};
use super::shift::Shift;
use super::{Area, LiveSheet, Look, Place};
use crate::convert::c_lng;
use crate::error::{VbaError, VbaResult};
use crate::objects::{bind, no_arguments, required};
use crate::variant::{Range, Sheet, Variant};

/// Each function: its constant, its number in `SUBTOTAL` and its name in the labels.
const FUNCTIONS: [(i32, u32, &str); 11] = [
    (-4106, 1, "Average"),
    (-4113, 2, "Count"),
    (-4112, 3, "Count"),
    (-4136, 4, "Max"),
    (-4139, 5, "Min"),
    (-4149, 6, "Product"),
    (-4155, 7, "StdDev"),
    (-4156, 8, "StdDevp"),
    (-4157, 9, "Total"),
    (-4164, 10, "Var"),
    (-4165, 11, "Varp"),
];
const ABOVE: i32 = 0;
const BELOW: i32 = 1;

/// A row of totals once all are there: its label, and how many rows from it its cells start and end.
#[derive(Debug, PartialEq)]
struct Row {
    row: u32,
    label: String,
    from: i64,
    to: i64,
}

fn refused(what: &str) -> VbaError {
    failed(&format!("Codcel can't make a Subtotal {what}"))
}

/// The groups of these texts one after another, which don't differ by case: the first one and how many.
fn groups(texts: &[String]) -> Vec<(usize, usize)> {
    let mut groups: Vec<(usize, usize)> = Vec::new();
    for (at, text) in texts.iter().enumerate() {
        match groups.last_mut() {
            Some((first, count)) if texts[*first].to_lowercase() == text.to_lowercase() => *count += 1,
            _ => groups.push((at, 1)),
        }
    }
    groups
}

/// The rows of totals of these groups, the first of which starts at the row `top` now.
fn rows(top: u32, texts: &[String], groups: &[(usize, usize)], name: &str, above: bool) -> Vec<Row> {
    let last = top + texts.len() as u32 + groups.len() as u32;
    let mut found = Vec::new();
    let mut row = top + u32::from(above);
    if above {
        found.push(Row { row: top, label: format!("Grand {name}"), from: 2, to: i64::from(last - top) });
    }
    for (first, count) in groups {
        let label = format!("{} {name}", texts[*first]);
        let count = *count as u32;
        found.push(match above {
            true => Row { row, label, from: 1, to: i64::from(count) },
            false => Row { row: row + count, label, from: -i64::from(count), to: -1 },
        });
        row += count + 1;
    }
    if !above {
        found.push(Row { row: last, label: format!("Grand {name}"), from: i64::from(top) - i64::from(last), to: -2 });
    }
    found
}

impl LiveSheet {
    /// The cells to total: those around a single one.
    fn to_total(&self, range: &Range, error: impl Fn() -> VbaError) -> VbaResult<Area> {
        let [given] = areas(range)?[..] else { return Err(error()) };
        if given.2 == LAST_ROW || given.3 == LAST_COLUMN {
            return Err(refused("of whole columns or rows: give the cells of the list"));
        }
        let area = if is_one(given) { super::current_region(self, (given.0, given.1)) } else { given };
        if self.book.is_protected(self.at) {
            return Err(error());
        }
        if self.book.meets_table(self.at, area) {
            return Err(refused("in a table"));
        }
        if self.book.hidden(self.at, |hidden| hidden.filtered_part(area)).is_some_and(|shown| shown != area) {
            return Err(refused("while a filter hides rows"));
        }
        Ok(area)
    }

    /// The rows of the area with a formula that is a `SUBTOTAL`.
    fn rows_of_totals(&self, area: Area) -> Vec<u32> {
        let is_total = |at: Place| self.book.formula_in((self.at, at)).is_some_and(|text| text.to_ascii_uppercase().contains("SUBTOTAL("));
        (area.0..=area.2).filter(|row| (area.1..=area.3).any(|column| is_total((*row, column)))).collect()
    }

    /// `r.RemoveSubtotal`.
    pub(super) fn remove_subtotal(&self, range: &Range, args: Vec<Variant>, named: Vec<(&str, Variant)>) -> VbaResult<()> {
        no_arguments(args, named)?;
        let area = self.to_total(range, || failed("RemoveSubtotal method of Range class failed"))?;
        self.remove_totals_in(area)?;
        self.book.state().copied = None;
        Ok(())
    }

    /// Deletes the rows of totals, and gives the area without them.
    fn remove_totals_in(&self, mut area: Area) -> VbaResult<Area> {
        for row in self.rows_of_totals(area).into_iter().rev() {
            self.book.shift(Shift::new(self.at, (row, 1, row, LAST_COLUMN), true, false, false))?;
            area.2 -= 1;
        }
        // Its rows are in no group any more.
        self.book.hidden(self.at, |hidden| hidden.clear_outline(true, (area.0, area.2)));
        self.book.changed();
        Ok(area)
    }

    /// `r.Subtotal GroupBy, Function, TotalList, Replace, PageBreaks, SummaryBelowData`.
    pub(super) fn subtotal(&self, range: &Range, args: Vec<Variant>, named: Vec<(&str, Variant)>) -> VbaResult<()> {
        let mut slots = bind(&["groupby", "function", "totallist", "replace", "pagebreaks", "summarybelowdata"], args, named)?;
        let error = || failed("Subtotal method of Range class failed");
        let group_by = c_lng(&required(&mut slots[0])?.default_value())?;
        let function = c_lng(&required(&mut slots[1])?.default_value())?;
        let list = match required(&mut slots[2])?.default_value() {
            Variant::Array(array) => array.items.iter().map(Variant::default_value).collect(),
            one => vec![one],
        };
        let mut columns = list.iter().map(|column| c_lng(column).map_err(|_| error())).collect::<VbaResult<Vec<_>>>()?;
        columns.sort_unstable();
        columns.dedup();
        let Some((_, number, name)) = FUNCTIONS.into_iter().find(|(constant, ..)| *constant == function) else {
            return Err(refused("with this Function"));
        };
        let above = match slots[5].as_ref().map(Variant::default_value) {
            // `True` is as good as `xlSummaryBelow`.
            Some(Variant::Boolean(below)) => !below,
            Some(_) => match whole(&slots[5], BELOW)? {
                ABOVE => true,
                BELOW => false,
                _ => return Err(refused("with this SummaryBelowData")),
            },
            // Excel goes on as the last time on the sheet.
            None => self.book.hidden(self.at, |hidden| hidden.outline.above),
        };
        let area = self.to_total(range, error)?;
        if area.0 == area.2 {
            return Err(failed("This can't be applied to the selected range. Select a single cell in a range and try again."));
        }
        let width = (area.3 - area.1 + 1) as i32;
        if columns.is_empty() || !(1..=width).contains(&group_by) || columns.iter().any(|column| !(1..=width).contains(column)) {
            return Err(error());
        }
        if columns.contains(&group_by) {
            return Err(refused("of the column it groups by: Excel puts the labels in another column"));
        }
        if !self.rows_of_totals(area).is_empty() && !flag(&slots[3], true)? {
            return Err(refused("in rows that have one, with Replace:=False"));
        }
        let area = self.remove_totals_in(area)?;
        if area.0 == area.2 {
            return Err(error());
        }
        let label_in = area.1 + group_by as u32 - 1;
        let mut texts = Vec::new();
        for row in area.0 + 1..=area.2 {
            let text = self.shown_text((row, label_in))?;
            let is_text = matches!(self.cell(row, label_in)?, Variant::String(_));
            if text.is_empty() || (!is_text && text.starts_with("##")) {
                return Err(refused("where a cell of the column it groups by is blank or too narrow for its value"));
            }
            texts.push(text);
        }
        let top = area.0 + 1;
        let groups = groups(&texts);
        if area.2 as usize + groups.len() + 1 > LAST_ROW as usize {
            return Err(error());
        }
        let totals = rows(top, &texts, &groups, name, above);
        let formula = |total: &Row| format!("SUBTOTAL({number},R[{}]C:R[{}]C)", total.from, total.to);
        // Nothing is changed when one can't be written.
        if totals.iter().any(|total| self.book.known(&formula(total)).is_none()) {
            return Err(refused("that Codcel didn't find by reading the code"));
        }
        self.book.state().copied = None;
        // From the last one up, so that the rows above keep their numbers.
        let insert = |row: u32, count: u32| {
            let rows = (row, 1, row + count - 1, LAST_COLUMN);
            self.book.shift(Shift::new(self.at, rows, true, true, above)).map(drop)
        };
        for (at, (first, count)) in groups.iter().enumerate().rev() {
            let for_all = if above { at == 0 } else { at + 1 == groups.len() };
            let row = top + (if above { *first } else { first + count }) as u32;
            insert(row, 1 + u32::from(for_all))?;
        }
        // Its rows are in groups now: the totals of each in one, and what they are of in another within it.
        let last = area.2 + totals.len() as u32;
        self.book.hidden(self.at, |hidden| {
            hidden.outline.above = above;
            hidden.clear_outline(true, (area.0, last));
            let grand = if above { top } else { last };
            hidden.outline.set_level(true, (top, last), 3);
            totals.iter().for_each(|total| hidden.outline.set_level(true, (total.row, total.row), if total.row == grand { 1 } else { 2 }));
        });
        self.book.changed();
        // Only these are of the kind they total: Excel takes the number format from the others.
        let look = (!matches!(number, 1 | 4 | 5 | 9)).then_some(Look::General);
        let mut puts = Vec::new();
        for total in &totals {
            puts.push(Put { at: (total.row, label_in), content: Some(Content::Value(Variant::from(total.label.as_str()))), look: None });
            for column in &columns {
                puts.push(Put { at: (total.row, area.1 + *column as u32 - 1), content: Some(Content::Formula(formula(total), None)), look });
            }
        }
        let cells: Vec<Place> = puts.iter().filter(|put| matches!(put.content, Some(Content::Formula(..)))).map(|put| put.at).collect();
        self.book.put(self.at, puts)?;
        totals.iter().for_each(|total| self.embolden((total.row, label_in)));
        for at in cells {
            if look.is_some() {
                self.book.note_format(self.at, (at.0, at.1, at.0, at.1), "General");
            }
            self.book.calculate_one((self.at, at))?;
        }
        Ok(())
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn found(above: bool) -> Vec<(u32, String, i64, i64)> {
        let texts = ["Fig", "fig", "Kiwi", "Fig"].map(String::from);
        let groups = groups(&texts);
        assert_eq!(groups, [(0, 2), (2, 1), (3, 1)]);
        rows(2, &texts, &groups, "Total", above).into_iter().map(|row| (row.row, row.label, row.from, row.to)).collect()
    }

    #[test]
    fn the_totals_are_where_excel_has_them() {
        let row = |row, label: &str, from, to| (row, label.to_string(), from, to);
        // C2:C3, C5:C5, C7:C7 and C2:C7.
        let below = [row(4, "Fig Total", -2, -1), row(6, "Kiwi Total", -1, -1), row(8, "Fig Total", -1, -1), row(9, "Grand Total", -7, -2)];
        assert_eq!(found(false), below);
        // C4:C9, C4:C5, C7:C7 and C9:C9.
        let above = [row(2, "Grand Total", 2, 7), row(3, "Fig Total", 1, 2), row(6, "Kiwi Total", 1, 1), row(8, "Fig Total", 1, 1)];
        assert_eq!(found(true), above);
    }
}
