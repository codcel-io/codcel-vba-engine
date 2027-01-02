//! `AutoFilter`, and which rows and columns are hidden. While a filter is on, most of what a macro
//! does to several cells is done to those that show; when none of them does, to all.

use super::faces::Shade;
use super::moves::{areas, failed, is_one, LAST_COLUMN, LAST_ROW};
use super::select::whole;
use super::shift::Shift;
use super::{Area, LiveSheet, LiveWorkbook, Place};
use crate::collate;
use crate::convert::{c_dbl, c_str};
use crate::entry::{enter, Look};
use crate::error::{VbaError, VbaResult};
use crate::objects::bind;
use crate::search::{matches, parts, Part};
use crate::variant::{Object, Range, Variant};
use std::cmp::Ordering;
use std::collections::{BTreeMap, HashSet};

const AND: i32 = 1;
const OR: i32 = 2;
const TOP: i32 = 3;
const BOTTOM: i32 = 4;
const TOP_PERCENT: i32 = 5;
const BOTTOM_PERCENT: i32 = 6;
const VALUES: i32 = 7;
const CELL_COLOR: i32 = 8;
const FONT_COLOR: i32 = 9;
const DYNAMIC: i32 = 11;
const NO_FILL: i32 = 12;
const AUTOMATIC_FONT: i32 = 13;
const ABOVE_AVERAGE: i32 = 33;
const BELOW_AVERAGE: i32 = 34;

/// The name of the filter of `AdvancedFilter`, which no table can have.
pub(super) const ADVANCED: &str = "\u{1}";

const FAILED: &str = "AutoFilter method of Range class failed";

/// Rows or columns as sorted runs, no two next to each other: the first and last of each.
#[derive(Debug, Clone, PartialEq, Default)]
pub(super) struct Lines(Vec<(u32, u32)>);

impl Lines {
    pub(super) fn of(runs: impl IntoIterator<Item = (u32, u32)>) -> Lines {
        let mut runs: Vec<(u32, u32)> = runs.into_iter().filter(|(first, last)| first <= last).collect();
        runs.sort_unstable();
        let mut joined: Vec<(u32, u32)> = Vec::with_capacity(runs.len());
        for (first, last) in runs {
            match joined.last_mut() {
                Some(end) if first <= end.1.saturating_add(1) => end.1 = end.1.max(last),
                _ => joined.push((first, last)),
            }
        }
        Lines(joined)
    }

    pub(super) fn contains(&self, at: u32) -> bool {
        let next = self.0.partition_point(|(first, _)| *first <= at);
        next > 0 && self.0[next - 1].1 >= at
    }

    pub(super) fn is_in(&self, first: u32, last: u32) -> bool {
        let next = self.0.partition_point(|(_, end)| *end < first);
        self.0.get(next).is_some_and(|(start, _)| *start <= last)
    }

    /// The lines of `first..=last` that aren't among these.
    pub(super) fn others(&self, first: u32, last: u32) -> Vec<(u32, u32)> {
        let mut found = Vec::new();
        let mut from = first;
        for (start, end) in &self.0[self.0.partition_point(|(_, end)| *end < first)..] {
            if *start > last {
                break;
            }
            if *start > from {
                found.push((from, start - 1));
            }
            from = end + 1;
        }
        if from <= last {
            found.push((from, last));
        }
        found
    }

    /// The lines of `run` that are among these.
    pub(super) fn within(&self, run: (u32, u32)) -> Vec<(u32, u32)> {
        self.0.iter().map(|(first, last)| ((*first).max(run.0), (*last).min(run.1))).filter(|(first, last)| first <= last).collect()
    }

    /// Adds `first..=last`, or takes them out.
    pub(super) fn set(&mut self, first: u32, last: u32, on: bool) {
        let rest = self.0.iter().flat_map(|(a, b)| [(*a, (*b).min(first - 1)), ((*a).max(last + 1), *b)]);
        *self = Lines::of(rest.chain(on.then_some((first, last))));
    }

    pub(super) fn moved(&self, moved: impl Fn((u32, u32)) -> Option<(u32, u32)>) -> Lines {
        Lines::of(self.0.iter().filter_map(|run| moved(*run)))
    }
}

/// What is compared with a cell.
#[derive(Debug, Clone, PartialEq)]
enum Test {
    Blank,
    /// The text the cell shows; with `*` and `?` only of cells with a text.
    Like { pattern: Vec<Part>, open: bool },
    /// A number or a text, and the orders of the cell to it that pass.
    Number(f64, &'static [Ordering]),
    Text(String, &'static [Ordering]),
}

/// What one column of a filter shows.
#[derive(Debug, Clone, PartialEq)]
enum Criterion {
    /// Tests and whether each is to fail; all of them, or with `any` one, must be so.
    /// `dates` when a text is a date, which a cell shows in the way of the region.
    Tests { tests: Vec<(Test, bool)>, any: bool, dates: bool },
    /// Any of these texts, in lower case, and blank cells for an empty one.
    Texts { texts: HashSet<String>, dates: bool, given: usize },
    Most { count: f64, percent: bool, bottom: bool },
    Average { above: bool },
    /// Cells with a colour.
    Shade(Shade),
}

/// The filter of a sheet or of a table.
#[derive(Debug, Clone, PartialEq)]
pub(super) struct Filter {
    /// The table's name; empty for the sheet's.
    table: String,
    /// Its cells with the headings, as they were when it was last applied.
    area: Area,
    /// The criteria, by their column in the area from 0.
    fields: BTreeMap<u32, Criterion>,
    /// The workbook was saved with criteria, which aren't known.
    saved: bool,
    /// The rows it hides.
    pub(super) hides: Lines,
}

impl Filter {
    pub(super) fn new(table: &str, area: Area) -> Filter {
        Filter { table: table.to_string(), area, fields: BTreeMap::new(), saved: false, hides: Lines::default() }
    }

    /// Whether it is the sheet's own or that of `AdvancedFilter`.
    fn is_of_sheet(&self) -> bool {
        self.table.is_empty() || self.table == ADVANCED
    }

    fn is_on(&self) -> bool {
        self.saved || !self.fields.is_empty() || self.table == ADVANCED
    }
}

/// Which rows and columns of a sheet are hidden, and its filters.
#[derive(Debug, Clone, PartialEq, Default)]
pub(crate) struct Hidden {
    pub(super) rows: Lines,
    pub(super) columns: Lines,
    /// The sheet's own and those of its tables.
    filters: Vec<Filter>,
    /// Whether the sheet had criteria for a table with another filter there: what Excel says of the sheet's
    /// filter follows no rule then.
    several: bool,
    /// What Excel calls filter mode, in which cells of hidden rows aren't changed: as the last thing done to a
    /// filter left it. A table that the workbook was saved with filtered doesn't set it.
    mode: bool,
    /// The rows hidden and whether a filter was on when the workbook was saved.
    was: (Lines, bool),
    /// The groups of rows and columns.
    pub(super) outline: super::outline::Outline,
}

impl Hidden {
    pub(crate) fn saved(rows: &[(u32, u32)], columns: &[(u32, u32)], filter: Option<(Area, bool)>, of_tables: &[(Area, bool, String)]) -> Hidden {
        let rows = Lines::of(rows.iter().copied());
        let hides = |area: &Area| Lines::of(rows.0.iter().map(|(first, last)| ((*first).max(area.0 + 1), (*last).min(area.2))));
        let all = filter.map(|(area, on)| (area, on, String::new())).into_iter().chain(of_tables.iter().cloned());
        let filters: Vec<Filter> = all.map(|(area, on, table)| Filter { saved: on, hides: if on { hides(&area) } else { Lines::default() }, ..Filter::new(&table, area) }).collect();
        let was = (rows.clone(), filters.iter().any(Filter::is_on));
        let mut hidden = Hidden { rows, columns: Lines::of(columns.iter().copied()), filters, several: false, mode: filter.is_some_and(|(_, on)| on), was, outline: Default::default() };
        hidden.note_several();
        hidden
    }

    pub(crate) fn with_outline(self, outline: super::outline::Outline) -> Hidden {
        Hidden { outline, ..self }
    }

    fn note_several(&mut self) {
        let of_tables = self.filters.iter().filter(|filter| filter.is_on() && !filter.is_of_sheet()).count();
        self.several |= of_tables > 1 || (of_tables == 1 && self.filters.iter().any(Filter::is_of_sheet));
    }

    /// The filter of a table, or with no name of the sheet.
    pub(super) fn filter(&self, table: &str) -> Option<&Filter> {
        self.filters.iter().find(|filter| filter.table.eq_ignore_ascii_case(table))
    }

    fn take_filter(&mut self, table: &str) -> Option<Filter> {
        self.filters.iter().position(|filter| filter.table.eq_ignore_ascii_case(table)).map(|at| self.filters.remove(at))
    }

    /// The filter of a new table, without criteria.
    pub(super) fn add_filter(&mut self, table: &str, area: Area) {
        self.take_filter(table);
        self.filters.push(Filter::new(table, area));
        self.note_several();
    }

    pub(super) fn rename_filter(&mut self, from: &str, to: &str) {
        if let Some(filter) = self.filters.iter_mut().find(|filter| filter.table.eq_ignore_ascii_case(from)) {
            filter.table = to.to_string();
        }
    }

    /// Takes the filter of a table away, whose rows with the cells `area` show again.
    pub(super) fn drop_filter(&mut self, table: &str, area: Area) {
        let Some(filter) = self.take_filter(table) else { return };
        if filter.is_on() {
            self.mode = false;
            self.show_all(area);
        }
    }

    fn set_filter(&mut self, filter: Filter) {
        self.take_filter(&filter.table);
        self.mode = filter.is_on();
        self.filters.push(filter);
        self.note_several();
    }

    /// Shows the rows again that `AdvancedFilter` left out; says whether there was one.
    pub(super) fn drop_advanced(&mut self) -> bool {
        let Some(filter) = self.take_filter(ADVANCED) else { return false };
        self.mode = false;
        self.show_all(filter.area);
        true
    }

    /// Hides the rows of a filter that don't pass, and shows its others.
    pub(super) fn apply(&mut self, filter: Filter) {
        self.show_all(filter.area);
        self.rows = Lines::of(self.rows.0.iter().chain(&filter.hides.0).copied());
        self.set_filter(filter);
    }

    pub(super) fn has_criteria(&self) -> bool {
        self.filters.iter().any(Filter::is_on)
    }

    /// Whether SUBTOTAL and AGGREGATE leave out the rows they did when the workbook was saved.
    pub(super) fn is_as_saved(&self) -> bool {
        self.rows == self.was.0 && (self.rows.0.is_empty() || self.has_criteria() == self.was.1)
    }

    pub(super) fn was_filtered(&self) -> bool {
        self.was.1
    }

    pub(super) fn hide(&mut self, rows: bool, (first, last): (u32, u32), hidden: bool) {
        if rows { &mut self.rows } else { &mut self.columns }.set(first, last, hidden);
    }

    /// Shows the rows of the filter's cells again.
    fn show_all(&mut self, area: Area) {
        if area.2 > area.0 {
            self.rows.set(area.0 + 1, area.2, false);
        }
    }

    /// `areas` without the rows that are hidden while a filter is on; None when that is all of them
    /// as they are, or nothing.
    fn showing(&self, areas: &[Area]) -> Option<Vec<Area>> {
        if !self.mode || !areas.iter().any(|a| self.rows.is_in(a.0, a.2)) {
            return None;
        }
        let shown = |a: &Area| {
            let area = *a;
            self.rows.others(a.0, a.2).into_iter().map(move |(first, last)| (first, area.1, last, area.3))
        };
        Some(areas.iter().flat_map(shown).collect::<Vec<_>>()).filter(|found| !found.is_empty())
    }

    /// From the first row of `area` that shows to the last, when there is a filter with criteria and some are hidden.
    pub(super) fn filtered_part(&self, area: Area) -> Option<Area> {
        if !self.has_criteria() || !self.rows.is_in(area.0, area.2) {
            return None;
        }
        let shown = self.rows.others(area.0, area.2);
        Some((shown.first()?.0, area.1, shown.last()?.1, area.3))
    }

    /// The rows, columns and the filter once cells have moved.
    pub(super) fn shift(&mut self, shift: &Shift) {
        let whole = |rows: bool, (first, last): (u32, u32)| if rows { (first, 1, last, LAST_COLUMN) } else { (1, first, LAST_ROW, last) };
        let moved = |rows: bool| move |run| shift.moved(whole(rows, run)).map(|a| if rows { (a.0, a.2) } else { (a.1, a.3) });
        if shift.is_whole() {
            self.outline.shift(moved(shift.down), shift);
            if shift.down {
                self.rows = self.rows.moved(moved(true));
                self.was.0 = self.was.0.moved(moved(true));
                // A new row shows.
                if let Some((first, last)) = shift.inserted() {
                    self.rows.set(first, last, false);
                    self.was.0.set(first, last, false);
                }
            } else {
                self.columns = self.columns.moved(moved(false));
                if let Some((first, last)) = shift.inserted() {
                    self.columns.set(first, last, false);
                }
            }
        }
        for filter in std::mem::take(&mut self.filters) {
            self.shift_filter(filter, shift);
        }
    }

    fn shift_filter(&mut self, mut filter: Filter, shift: &Shift) {
        let moved = |(first, last): (u32, u32)| shift.moved((first, 1, last, LAST_COLUMN)).map(|a| (a.0, a.2));
        let heading = shift.moved((filter.area.0, filter.area.1, filter.area.0, filter.area.3));
        match shift.moved(filter.area).filter(|_| heading.is_some()) {
            Some(mut area) => {
                if !filter.table.is_empty() && shift.adds.is_some_and(|own| (own.0, own.1) == (filter.area.0, filter.area.1)) {
                    // A new first column is one of the table's.
                    area.1 = filter.area.1;
                }
                if shift.is_whole() && shift.down {
                    filter.hides = filter.hides.moved(moved);
                    shift.inserted().into_iter().for_each(|(first, last)| filter.hides.set(first, last, false));
                }
                let column = |field: u32| shift.moved((filter.area.0, filter.area.1 + field, filter.area.0, filter.area.1 + field)).map(|a| a.1 - area.1);
                filter.fields = std::mem::take(&mut filter.fields).into_iter().filter_map(|(field, of)| Some((column(field)?, of))).collect();
                filter.area = area;
                self.filters.push(filter);
            }
            // Without its headings there is no filter.
            None => {
                self.mode &= !filter.is_on();
                let area = shift.moved(filter.area).unwrap_or_default();
                if area.0 > 0 {
                    self.rows.set(area.0, area.2, false);
                }
            }
        }
    }

    /// Whether `shift` would delete a column of the filter the workbook was saved with.
    pub(super) fn may_lose_criteria(&self, shift: &Shift) -> bool {
        self.filters.iter().any(|filter| filter.saved && !shift.down && !shift.is_beside(filter.area))
    }
}

/// The number or text of `>=5`, as if typed.
fn operand(text: &str) -> VbaResult<Variant> {
    Ok(match enter(&Variant::from(text), Look::General, false)?.0 {
        Variant::Boolean(_) => return Err(failed("Codcel can't filter by an order to TRUE or FALSE")),
        Variant::String(_) => Variant::from(text),
        number => Variant::Double(c_dbl(&number)?),
    })
}

fn shown_blank(text: &str) -> bool {
    text.trim_matches(' ').is_empty()
}

impl Test {
    /// Reads `=x`, `<>x`, `>5` or `x`, and says whether the test is to fail.
    fn read(text: &str) -> VbaResult<(Test, bool)> {
        const ORDERS: [(&str, &[Ordering]); 4] = [
            (">=", &[Ordering::Greater, Ordering::Equal]),
            ("<=", &[Ordering::Less, Ordering::Equal]),
            (">", &[Ordering::Greater]),
            ("<", &[Ordering::Less]),
        ];
        let text = text.trim_matches(' ');
        if let Some(rest) = text.strip_prefix("<>") {
            // A number is another one, whatever the cell shows, and no text is one.
            let rest = rest.trim_matches(' ');
            return Ok((if rest.is_empty() { Test::Blank } else { match operand(rest)? {
                Variant::Double(n) => Test::Number(n, &[Ordering::Equal]),
                _ => Test::like(rest),
            } }, true));
        }
        for (sign, orders) in ORDERS {
            let Some(rest) = text.strip_prefix(sign) else { continue };
            let rest = rest.trim_matches(' ');
            if rest.is_empty() || rest.contains(['*', '?']) {
                return Err(failed(&format!("Codcel can't filter by {text}")));
            }
            return Ok((
                match operand(rest)? {
                    Variant::Double(n) => Test::Number(n, orders),
                    _ => Test::Text(rest.to_string(), orders),
                },
                false,
            ));
        }
        Ok((Test::like(text.strip_prefix('=').unwrap_or(text)), false))
    }

    fn like(text: &str) -> Test {
        let text = text.trim_matches(' ').to_lowercase();
        if text.is_empty() {
            return Test::Blank;
        }
        let pattern = parts(&text);
        let open = pattern.iter().any(|part| matches!(part, Part::Any | Part::Many));
        Test::Like { pattern, open }
    }

    /// Whether the text is one a cell with a date may show in the way of a region.
    fn is_of_date(text: &str) -> bool {
        if text.starts_with(['<', '>']) {
            return false;
        }
        let text = text.trim_start_matches('=').trim_matches(' ');
        crate::entry::plain_number(text).is_none() && matches!(enter(&Variant::from(text), Look::General, false), Ok((_, look)) if look.is_date())
    }

    fn passes(&self, value: &Variant, shown: &str) -> bool {
        match self {
            Test::Blank => shown_blank(shown),
            Test::Like { open: true, .. } if !matches!(value, Variant::String(_)) => false,
            Test::Like { pattern, .. } => matches(pattern, &shown.trim_matches(' ').to_lowercase(), true),
            Test::Number(n, orders) => match value {
                Variant::String(_) | Variant::Boolean(_) | Variant::Empty | Variant::Error(_) => false,
                number => c_dbl(number).ok().and_then(|value| value.partial_cmp(n)).is_some_and(|order| orders.contains(&order)),
            },
            Test::Text(text, orders) => match value {
                Variant::String(value) => orders.contains(&collate::compare(value.to_string_lossy().trim_matches(' '), text, false)),
                _ => false,
            },
        }
    }
}

/// The text of `Criteria1:=x`.
fn criterion_text(value: &Variant) -> VbaResult<String> {
    match value.default_value() {
        Variant::Date(_) => Err(failed("Codcel can't filter by a date given as one: give CLng of it, with > or <")),
        value => Ok(c_str(&value)?.to_string_lossy()),
    }
}

impl Criterion {
    /// `Criteria1`, `Operator` and `Criteria2`; None shows every row.
    fn read(first: Option<Variant>, operator: i32, second: Option<Variant>) -> VbaResult<Option<Criterion>> {
        let refused = || failed("Codcel can't filter by this Operator");
        let shade = match (operator, &first) {
            (NO_FILL, _) => Some(Shade::NoFill),
            (AUTOMATIC_FONT, _) => Some(Shade::AutomaticInk),
            (CELL_COLOR | FONT_COLOR, None) => Some(Shade::None),
            (CELL_COLOR | FONT_COLOR, Some(color)) => Some(Shade::of(operator == FONT_COLOR, c_dbl(&color.default_value())?)),
            _ => None,
        };
        if let Some(shade) = shade {
            return Ok(Some(Criterion::Shade(shade)));
        }
        let first = match (first, operator) {
            (None, AND | OR) if second.is_none() => return Ok(None),
            (None, _) => return Err(refused()),
            (Some(first), _) => first,
        };
        if second.is_some() && !matches!(operator, AND | OR) {
            return Err(refused());
        }
        if let (Variant::Array(list), VALUES) = (&first, operator) {
            // Excel compares numbers with no cell.
            let mut texts = Vec::new();
            for item in &list.items {
                if let Variant::String(text) = item.default_value() {
                    texts.push(text.to_string_lossy());
                }
            }
            if texts.iter().any(|text| text.trim_start().starts_with(['<', '>'])) {
                return Err(failed(FAILED));
            }
            return Ok(Some(if list.items.len() <= 2 {
                let dates = texts.iter().any(|text| Test::is_of_date(text));
                Criterion::Tests { tests: texts.iter().map(|text| Test::read(text)).collect::<VbaResult<_>>()?, any: true, dates }
            } else {
                let plain = |text: &String| text.strip_prefix('=').unwrap_or(text).trim_matches(' ').to_lowercase();
                let dates = texts.iter().any(|text| Test::is_of_date(text));
                Criterion::Texts { texts: texts.iter().map(plain).collect(), dates, given: list.items.len() }
            }));
        }
        if matches!(first, Variant::Array(_)) {
            return Err(failed("Codcel can filter by an array only with Operator:=xlFilterValues"));
        }
        Ok(Some(match operator {
            AND | OR | VALUES => {
                let mut texts = vec![criterion_text(&first)?];
                if let Some(second) = second {
                    texts.push(criterion_text(&second)?);
                }
                let tests = texts.iter().map(|text| Test::read(text)).collect::<VbaResult<_>>()?;
                Criterion::Tests { tests, any: operator == OR, dates: texts.iter().any(|text| Test::is_of_date(text)) }
            }
            TOP | BOTTOM | TOP_PERCENT | BOTTOM_PERCENT => {
                let count = c_dbl(&first.default_value())?;
                let percent = matches!(operator, TOP_PERCENT | BOTTOM_PERCENT);
                if count < 1.0 || count > if percent { 100.0 } else { 500.0 } {
                    return Err(failed(FAILED));
                }
                Criterion::Most { count: count.trunc(), percent, bottom: matches!(operator, BOTTOM | BOTTOM_PERCENT) }
            }
            DYNAMIC => match whole(&Some(first), 0)? {
                ABOVE_AVERAGE => Criterion::Average { above: true },
                BELOW_AVERAGE => Criterion::Average { above: false },
                _ => return Err(refused()),
            },
            _ => return Err(refused()),
        }))
    }

    /// Whether each cell of a column passes, by its value and the text it shows.
    fn passes(&self, cells: &[(Variant, String)]) -> VbaResult<Vec<bool>> {
        let numbers = || -> VbaResult<Vec<Option<f64>>> {
            let number = |(value, _): &(Variant, String)| match value {
                Variant::Error(_) => Err(failed("Codcel can't filter a column with errors by its highest, lowest or average numbers")),
                Variant::String(_) | Variant::Boolean(_) | Variant::Empty => Ok(None),
                number => Ok(c_dbl(number).ok()),
            };
            cells.iter().map(number).collect()
        };
        let of_dates = matches!(self, Criterion::Tests { dates: true, .. } | Criterion::Texts { dates: true, .. });
        if of_dates && cells.iter().any(|(value, _)| matches!(value, Variant::Date(_))) {
            return Err(failed("Codcel can't filter dates by one as text, which depends on the region: give CLng of the date, with >= and <="));
        }
        Ok(match self {
            // `apply_filter` looks at the cells for it.
            Criterion::Shade(_) => vec![false; cells.len()],
            Criterion::Tests { tests, any, .. } => {
                let passes = |(value, shown): &(Variant, String)| {
                    let mut each = tests.iter().map(|(test, fails)| test.passes(value, shown) != *fails);
                    if *any { each.any(|is| is) } else { each.all(|is| is) }
                };
                cells.iter().map(passes).collect()
            }
            Criterion::Texts { texts, .. } => cells.iter().map(|(_, shown)| texts.contains(&shown.trim_matches(' ').to_lowercase())).collect(),
            Criterion::Most { count, percent, bottom } => {
                let numbers = numbers()?;
                let mut sorted: Vec<f64> = numbers.iter().flatten().copied().collect();
                sorted.sort_unstable_by(f64::total_cmp);
                if !bottom {
                    sorted.reverse();
                }
                let count = if *percent { (sorted.len() as f64 * count / 100.0).floor().max(1.0) } else { *count };
                let Some(limit) = sorted.get((count as usize).min(sorted.len()).saturating_sub(1)) else { return Ok(vec![false; cells.len()]) };
                numbers.iter().map(|n| n.is_some_and(|n| if *bottom { n <= *limit } else { n >= *limit })).collect()
            }
            Criterion::Average { above } => {
                let numbers = numbers()?;
                let (sum, count) = numbers.iter().flatten().fold((0.0, 0.0), |(sum, count), n| (sum + n, count + 1.0));
                let average = sum / count;
                numbers.iter().map(|n| n.is_some_and(|n| if *above { n > average } else { n < average })).collect()
            }
        })
    }
}

impl LiveWorkbook {
    /// `f` of what is hidden on a sheet now.
    pub(super) fn hidden<T>(&self, sheet: usize, f: impl FnOnce(&mut Hidden) -> T) -> T {
        let mut state = self.state();
        let hidden = state.sheets[sheet].hidden.get_or_insert_with(|| self.shown_facts(|facts| facts.hidden(self.sheets[sheet].name)));
        f(hidden)
    }

    /// The cells of `areas` that something done to them changes: while a filter is on only those
    /// that show, unless none does.
    pub(super) fn showing(&self, sheet: usize, areas: Vec<Area>) -> Vec<Area> {
        self.hidden(sheet, |hidden| hidden.showing(&areas)).unwrap_or(areas)
    }

    /// Whether a filter is on and hides some of the rows of `areas`.
    pub(super) fn filters(&self, sheet: usize, areas: &[Area]) -> bool {
        self.hidden(sheet, |hidden| hidden.mode && areas.iter().any(|a| hidden.rows.is_in(a.0, a.2)))
    }

    pub(super) fn has_hidden_columns(&self, sheet: usize, area: Area) -> bool {
        self.hidden(sheet, |hidden| hidden.columns.is_in(area.1, area.3))
    }

    pub(super) fn has_hidden_rows(&self, sheet: usize, area: Area) -> bool {
        self.hidden(sheet, |hidden| hidden.rows.is_in(area.0, area.2))
    }

    /// The cells of a Range that `member` changes, None for all it has.
    pub(super) fn part_showing(&self, sheet: usize, range: &Range) -> VbaResult<Option<Range>> {
        let given = areas(range)?;
        let Some(shown) = self.hidden(sheet, |hidden| hidden.showing(&given)) else { return Ok(None) };
        let on = self.sheet_at(sheet).ok_or_else(crate::range::application_error)?;
        match super::select::range_of(&on, &shown)? {
            Variant::Object(Object::Range(range)) => Ok(Some(range)),
            _ => Err(crate::range::application_error()),
        }
    }
}

impl Shift {
    /// Whether the cells deleted or inserted are all to the left or right of `area`, or the cells of
    /// the area aren't among those that move.
    fn is_beside(&self, area: Area) -> bool {
        self.moved(area).is_some_and(|now| (now.2 - now.0, now.3 - now.1) == (area.2 - area.0, area.3 - area.1))
    }
}

impl LiveSheet {
    pub(crate) fn is_row_hidden(&self, row: u32) -> bool {
        self.book.hidden(self.at, |hidden| hidden.rows.contains(row))
    }

    pub(crate) fn is_column_hidden(&self, column: u32) -> bool {
        self.book.hidden(self.at, |hidden| hidden.columns.contains(column))
    }

    /// Whether `Subtotal` leaves a row out: with function numbers 1 to 11 only while a filter is on.
    pub(crate) fn leaves_out(&self, row: u32, always: bool) -> bool {
        self.book.hidden(self.at, |hidden| (always || hidden.has_criteria()) && hidden.rows.contains(row))
    }

    /// Whether the cell's formula has a SUBTOTAL or an AGGREGATE.
    pub(crate) fn is_total(&self, row: u32, column: u32) -> bool {
        self.book.total((self.at, (row, column))).is_some()
    }

    /// Whether the filter hides the cell, which a search then doesn't come to.
    pub(super) fn is_filtered_out(&self, row: u32) -> bool {
        self.book.hidden(self.at, |hidden| hidden.filters.iter().any(|filter| filter.is_on() && filter.hides.contains(row)) && hidden.rows.contains(row))
    }

    /// `r.EntireRow.Hidden = True`, or `r.RowHeight = 0`, which any cells can have.
    pub(super) fn hide(&self, areas: &[Area], member: &str, hidden: bool) -> VbaResult<()> {
        for area in areas {
            let run = match (member, (area.1, area.3) == (1, LAST_COLUMN), (area.0, area.2) == (1, LAST_ROW)) {
                ("rowheight" | "autofitrows", ..) | ("hidden", true, _) => (true, (area.0, area.2)),
                ("columnwidth" | "autofitcolumns", ..) | ("hidden", _, true) => (false, (area.1, area.3)),
                _ => return Err(failed("Unable to set the Hidden property of the Range class")),
            };
            self.book.hidden(self.at, |of| of.hide(run.0, run.1, hidden));
        }
        self.book.changed();
        Ok(())
    }

    /// The cells of a filter now, with the rows under it that were filled since.
    fn filtered(&self, area: Area) -> Area {
        let last = self.book.last(self.at).0;
        let columns = area.1.saturating_sub(1).max(1)..=(area.3 + 1).min(LAST_COLUMN);
        let state = self.book.state();
        let is_used = |row: u32| columns.clone().any(|column| state.sheets[self.at].is_used((row, column)));
        let bottom = (area.2 + 1..=last).take_while(|row| is_used(*row)).last().unwrap_or(area.2);
        (area.0, area.1, bottom, area.3)
    }

    /// The cells of a filter now: those of its table without the totals, or those of the sheet's own.
    fn cells_of(&self, filter: &Filter) -> VbaResult<Area> {
        if filter.table.is_empty() {
            return Ok(self.filtered(filter.area));
        }
        let names = self.book.names();
        let own = names.tables.iter().find(|t| t.table.name.eq_ignore_ascii_case(&filter.table));
        let own = own.ok_or_else(|| failed(&format!("Codcel doesn't know the table {}", filter.table)))?;
        if !own.table.headings {
            return Err(failed(&format!("Codcel can't filter the table {}, which has no headings", own.table.name)));
        }
        Ok((own.table.area.0, own.table.area.1, own.table.body().1, own.table.area.3))
    }

    /// The filter buttons of a table that has none.
    pub(super) fn new_table_filter(&self, table: &str) -> VbaResult<()> {
        self.check_command()?;
        if !self.has_filter(table) {
            let filter = Filter::new(table, (0, 0, 0, 0));
            let area = self.cells_of(&filter)?;
            self.book.hidden(self.at, |hidden| hidden.set_filter(Filter { area, ..filter }));
        }
        Ok(())
    }

    /// The cells a new filter is for.
    fn to_filter(&self, given: Area) -> VbaResult<Area> {
        let none = || failed(FAILED);
        let area = if is_one(given) {
            let on = self.book.sheet_at(self.at).ok_or_else(none)?;
            super::current_region(on.as_ref(), (given.0, given.1))
        } else {
            let (down, across) = ((given.0, given.2) == (1, LAST_ROW), (given.1, given.3) == (1, LAST_COLUMN));
            let used = self.book.used_now(&self.book.state(), self.at).ok_or_else(none)?;
            if (down && used.0 > 1) || (across && used.1 > 1) {
                return Err(failed("Codcel can't tell which cells of whole rows or columns Excel filters when the first ones are blank: give the cells"));
            }
            (given.0, given.1, if down { used.2 } else { given.2 }, if across { used.3 } else { given.3 })
        };
        let area = self.filtered(area);
        let state = self.book.state();
        let is_used = (area.0..=area.2).any(|row| (area.1..=area.3).any(|column| state.sheets[self.at].is_used((row, column))));
        if !is_used {
            return Err(none());
        }
        drop(state);
        if self.book.meets_table(self.at, area) {
            return Err(failed("Codcel can't filter cells of which only some are in a table"));
        }
        Ok(area)
    }

    /// `r.AutoFilter Field, Criteria1, Operator, Criteria2, VisibleDropDown`.
    pub(super) fn auto_filter(&self, range: &Range, args: Vec<Variant>, named: Vec<(&str, Variant)>) -> VbaResult<()> {
        let names = ["field", "criteria1", "operator", "criteria2", "visibledropdown", "subfield"];
        let slots = bind(&names, args, named)?;
        if slots[5].is_some() {
            return Err(failed("Codcel can't filter by a SubField"));
        }
        // Cells of a table filter that table.
        let first = areas(range)?.first().map_or((0, 0), |a| (a.0, a.1));
        let table = self.book.names().tables.iter().find(|t| t.on == self.at && super::within(&t.table.area, first)).map(|t| t.table.name.clone()).unwrap_or_default();
        if table.is_empty() {
            self.book.hidden(self.at, |hidden| hidden.drop_advanced());
        }
        let old = self.book.hidden(self.at, |hidden| hidden.filter(&table).cloned());
        if slots.iter().all(Option::is_none) && old.is_some() {
            return self.no_filter(&table);
        }
        let mut filter = match old {
            Some(old) => old,
            None if !table.is_empty() => {
                let filter = Filter::new(&table, (0, 0, 0, 0));
                Filter { area: self.cells_of(&filter)?, ..filter }
            }
            None => {
                let [given] = areas(range)?[..] else { return Err(failed(FAILED)) };
                Filter::new("", self.to_filter(given)?)
            }
        };
        let given = slots[1].is_some() || slots[2].is_some() || slots[3].is_some();
        let Some(field) = &slots[0] else {
            if given {
                return Err(failed(FAILED));
            }
            self.book.hidden(self.at, |hidden| hidden.set_filter(filter));
            return Ok(());
        };
        let field = whole(&Some(field.clone()), 0)?;
        let width = (filter.area.3 - filter.area.1 + 1) as i32;
        if !(1..=width).contains(&field) {
            return Err(failed(FAILED));
        }
        if filter.saved {
            return Err(failed("Codcel doesn't know the criteria of the filter the workbook was saved with: turn it off first, with AutoFilterMode = False or ShowAllData"));
        }
        match Criterion::read(slots[1].clone(), whole(&slots[2], AND)?, slots[3].clone())? {
            Some(criterion) => drop(filter.fields.insert(field as u32 - 1, criterion)),
            None => drop(filter.fields.remove(&(field as u32 - 1))),
        }
        self.apply_filter(filter)
    }

    /// Hides the rows that don't pass, and shows all others of the filter. Every column is tested on
    /// its own, so the highest numbers are those of all rows.
    fn apply_filter(&self, mut filter: Filter) -> VbaResult<()> {
        self.book.open(self.at)?;
        filter.area = self.cells_of(&filter)?;
        let (top, left, bottom, _) = filter.area;
        let mut shows = vec![true; (bottom - top) as usize];
        for (field, criterion) in &filter.fields {
            if let Criterion::Shade(shade) = criterion {
                let has = self.book.have_shade(self.at, *shade, (top + 1..=bottom).map(|row| (row, left + field)))?;
                shows.iter_mut().zip(has).for_each(|(shows, has)| *shows &= has);
                continue;
            }
            let of_all = matches!(criterion, Criterion::Most { .. } | Criterion::Average { .. });
            let mut cells = Vec::with_capacity(shows.len());
            for row in top + 1..=bottom {
                let at = (row, left + field);
                cells.push((self.value_at(at)?, if of_all { String::new() } else { self.shown_text(at)? }));
            }
            for (shows, passes) in shows.iter_mut().zip(criterion.passes(&cells)?) {
                *shows &= passes;
            }
        }
        // Excel shows rows of one filter that another hides.
        let others = self.book.hidden(self.at, |hidden| hidden.filters.iter().filter(|other| other.is_on() && other.table != filter.table).cloned().collect::<Vec<_>>());
        for other in others {
            let area = self.cells_of(&other)?;
            if filter.is_on() && area.0 <= bottom && top <= area.2 {
                return Err(failed("Codcel can't filter rows that another filter on the sheet is for too"));
            }
        }
        filter.hides = Lines::of((top + 1..).zip(&shows).filter(|(_, shows)| !**shows).map(|(row, _)| (row, row)));
        self.book.hidden(self.at, |hidden| hidden.apply(filter));
        self.book.changed();
        Ok(())
    }

    fn value_at(&self, at: Place) -> VbaResult<Variant> {
        crate::variant::Sheet::cell(self, at.0, at.1)
    }

    /// `ws.AutoFilterMode = False`, `ListObject.ShowAutoFilter = False`.
    pub(crate) fn no_filter(&self, table: &str) -> VbaResult<()> {
        if self.has_filter(table) {
            self.check_command()?;
        }
        if let Some(filter) = self.book.hidden(self.at, |hidden| hidden.take_filter(table)) {
            self.book.hidden(self.at, |hidden| hidden.mode &= !filter.is_on());
            // Without criteria no row was hidden by it.
            if filter.is_on() {
                let area = self.cells_of(&filter)?;
                self.book.hidden(self.at, |hidden| hidden.show_all(area));
            }
        }
        self.book.changed();
        Ok(())
    }

    /// `ws.AutoFilterMode`.
    pub(crate) fn has_filter(&self, table: &str) -> bool {
        self.book.hidden(self.at, |hidden| hidden.filter(table).is_some())
    }

    /// An error for what is asked of a sheet with several filters.
    fn check_one(&self, what: &str) -> VbaResult<()> {
        if self.book.hidden(self.at, |hidden| hidden.several) {
            return Err(failed(&format!("Codcel can't tell which filter {what} is about on a sheet with a filtered table and another filter: use the ListObject's AutoFilter")));
        }
        Ok(())
    }

    /// `ws.FilterMode`. Excel doesn't know it of a table the workbook was saved with filtered.
    pub(crate) fn filter_mode(&self) -> VbaResult<bool> {
        self.check_one("FilterMode")?;
        Ok(self.is_filtered())
    }

    /// `ws.AutoFilterMode = False`.
    pub(crate) fn no_sheet_filter(&self) -> VbaResult<()> {
        // Not even with `UserInterfaceOnly`.
        if self.has_filter("") && self.check_table_rows().is_err() {
            return Err(failed("Method 'AutoFilterMode' of object '_Worksheet' failed"));
        }
        if self.has_filter("") && !self.filter_in_reach().is_empty() {
            return Err(failed("Codcel can't tell which filter Excel takes away while the active cell is in a table with one: use the ListObject's ShowAutoFilter"));
        }
        self.no_filter("")
    }

    /// Whether Excel is in filter mode.
    pub(crate) fn is_filtered(&self) -> bool {
        self.book.hidden(self.at, |hidden| hidden.mode)
    }

    /// Whether the filter of a table, or with no name of the sheet, has criteria.
    pub(crate) fn is_filter_on(&self, table: &str) -> bool {
        self.book.hidden(self.at, |hidden| hidden.filter(table).is_some_and(Filter::is_on))
    }

    /// `ws.ShowAllData`: of the table the active cell is in, or of the sheet's own filter.
    pub(crate) fn show_all_data(&self) -> VbaResult<()> {
        self.check_one("ShowAllData")?;
        let table = self.active_table();
        if table.is_empty() && !self.has_filter("") && !self.book.is_protected(self.at) && self.book.hidden(self.at, |hidden| hidden.drop_advanced()) {
            self.book.changed();
            return Ok(());
        }
        if !table.is_empty() && !self.is_filter_on(&table) {
            return Err(failed("ShowAllData method of Worksheet class failed"));
        }
        self.show_all(&table)
    }

    /// The name of the table with the active cell; empty when it isn't in one.
    fn active_table(&self) -> String {
        let active = self.book.state().sheets[self.at].selected.cell;
        let names = self.book.names();
        let inside = names.tables.iter().find(|t| t.on == self.at && super::within(&t.table.area, active));
        inside.map(|t| t.table.name.clone()).unwrap_or_default()
    }

    /// The table whose filter `ws.AutoFilter` is, the active cell's; empty for the sheet's own.
    pub(super) fn filter_in_reach(&self) -> String {
        Some(self.active_table()).filter(|table| self.has_filter(table)).unwrap_or_default()
    }

    /// `ListObject.AutoFilter.ShowAllData`, `ws.AutoFilter.ShowAllData`.
    pub(crate) fn show_all(&self, table: &str) -> VbaResult<()> {
        self.check_command()?;
        let Some(mut filter) = self.book.hidden(self.at, |hidden| hidden.filter(table).cloned()).filter(Filter::is_on) else {
            if self.has_filter(table) && !table.is_empty() {
                return Ok(());
            }
            return Err(failed("ShowAllData method of Worksheet class failed"));
        };
        filter.fields.clear();
        filter.saved = false;
        self.apply_filter(filter)
    }

    /// How many columns the sheet is filtered by.
    pub(super) fn filtered_by(&self) -> usize {
        self.criteria_of("")
    }

    /// How many columns a table, or with no name the sheet, is filtered by.
    pub(super) fn criteria_of(&self, table: &str) -> usize {
        self.book.hidden(self.at, |hidden| hidden.filter(table).map_or(0, |filter| filter.fields.len()))
    }

    /// `ws.AutoFilter.ApplyFilter`.
    pub(crate) fn filter_again(&self, table: &str) -> VbaResult<()> {
        self.check_command()?;
        let filter = self.book.hidden(self.at, |hidden| hidden.filter(table).cloned()).ok_or_else(|| VbaError::new(91))?;
        if filter.saved {
            return Err(failed("Codcel doesn't know the criteria of the filter the workbook was saved with"));
        }
        self.apply_filter(filter)
    }

    /// The cells of `ws.AutoFilter.Range`.
    pub(crate) fn filter_area(&self, table: &str) -> VbaResult<Area> {
        let filter = self.book.hidden(self.at, |hidden| hidden.filter(table).cloned()).ok_or_else(|| VbaError::new(91))?;
        self.cells_of(&filter)
    }

    /// `ws.AutoFilter.Filters(field).On`.
    pub(crate) fn is_field_on(&self, table: &str, field: i32) -> VbaResult<bool> {
        let filter = self.book.hidden(self.at, |hidden| hidden.filter(table).cloned()).ok_or_else(|| VbaError::new(91))?;
        if field < 1 || field as u32 > filter.area.3 - filter.area.1 + 1 {
            return Err(VbaError::new(9));
        }
        if filter.saved {
            return Err(failed("Codcel doesn't know the criteria of the filter the workbook was saved with"));
        }
        Ok(filter.fields.contains_key(&(field as u32 - 1)))
    }

    /// `ws.AutoFilter.Filters(field).Count`: how many criteria the field has. An error for one without any.
    pub(crate) fn criteria_in(&self, table: &str, field: i32) -> VbaResult<i32> {
        if !self.is_field_on(table, field)? {
            return Err(crate::range::application_error());
        }
        Ok(self.book.hidden(self.at, |hidden| match hidden.filter(table).and_then(|filter| filter.fields.get(&(field as u32 - 1))) {
            Some(Criterion::Tests { tests, .. }) => tests.len().max(1) as i32,
            Some(Criterion::Texts { given, .. }) => *given as i32,
            _ => 1,
        }))
    }

    /// The cells of `areas` whose row and column show, for `SpecialCells(xlCellTypeVisible)`.
    pub(super) fn shown_cells(&self, areas: &[Area]) -> Vec<Area> {
        self.book.hidden(self.at, |hidden| {
            let mut found = Vec::new();
            for area in areas {
                for (top, bottom) in hidden.rows.others(area.0, area.2) {
                    found.extend(hidden.columns.others(area.1, area.3).into_iter().map(|(left, right)| (top, left, bottom, right)));
                }
            }
            found
        })
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn lines_are_joined_and_divided() {
        let mut lines = Lines::of([(8, 9), (2, 3), (4, 4), (12, 12)]);
        assert_eq!(lines.0, [(2, 4), (8, 9), (12, 12)]);
        assert!(lines.contains(4) && !lines.contains(5) && lines.is_in(5, 8) && !lines.is_in(5, 7));
        assert_eq!(lines.others(1, 12), [(1, 1), (5, 7), (10, 11)]);
        assert_eq!(lines.others(3, 3), []);
        lines.set(3, 8, false);
        assert_eq!(lines.0, [(2, 2), (9, 9), (12, 12)]);
        lines.set(10, 11, true);
        assert_eq!(lines.0, [(2, 2), (9, 12)]);
    }

    /// The cells and the rows Excel shows of them for each criterion.
    #[test]
    fn criteria_pass_cells_as_in_excel() {
        let number = |n: f64, shown: &str| (Variant::Double(n), shown.to_string());
        let text = |t: &str| (Variant::from(t), t.to_string());
        let cells = [
            number(5.0, "5"), number(5.25, "5.25"), text("5"), text("apple"), text("Apple pie"), (Variant::Empty, String::new()), number(0.0, "0"),
            number(-3.0, "-3"), number(12.0, "12"), (Variant::Boolean(true), "TRUE".to_string()), text("TRUE"), text("a*b"), text("a?b"), text("50%"),
            number(0.5, "50%"), number(45366.0, "3/15/2024"), number(45366.5, "3/15/2024 12:00"), text(""), text("  apple"), text("pineapple"),
            number(1234.5, "1,234.50"), (Variant::Error(2007), "#DIV/0!".to_string()), number(5.0, "5.00"), text("zoo"),
        ];
        let rows = |criterion: VbaResult<Option<Criterion>>| -> Vec<usize> {
            let passes = criterion.unwrap_or_default().map(|c| c.passes(&cells).unwrap_or_default()).unwrap_or_default();
            passes.iter().zip(2..).filter(|(is, _)| **is).map(|(_, row)| row).collect()
        };
        let of = |text: &str| rows(Criterion::read(Some(Variant::from(text)), AND, None));
        for (text, expected) in [
            ("5", &[2, 4][..]), ("=5.00", &[24]), ("<>5", &[3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 22, 23, 25]),
            (">5", &[3, 10, 17, 18, 22]), (">=5", &[2, 3, 10, 17, 18, 22, 24]), ("<5", &[8, 9, 16]), ("=", &[7, 19]), ("", &[7, 19]),
            ("=APPLE", &[5, 20]), ("=*apple*", &[5, 6, 20, 21]), ("=a~*b", &[13]), ("=a*b", &[13, 14]), ("a*", &[5, 6, 13, 14, 20]),
            ("=*", &[4, 5, 6, 12, 13, 14, 15, 19, 20, 21, 25]), ("<>*", &[2, 3, 7, 8, 9, 10, 11, 16, 17, 18, 22, 23, 24]),
            (">a", &[5, 6, 12, 13, 14, 20, 21, 25]), (">=apple", &[5, 6, 12, 20, 21, 25]), ("<b", &[4, 5, 6, 13, 14, 15, 19, 20]), ("TRUE", &[11, 12]),
            ("=0.5", &[]), ("50%", &[15, 16]), ("=1234.5", &[]), ("=1,234.50", &[22]), (">1,000", &[17, 18, 22]), ("=#DIV/0!", &[23]),
            (">3/14/2024", &[17, 18]), (">=45366", &[17, 18]), (">=2024-03-15", &[17, 18]), ("=5*", &[4, 15]), ("=zoo ", &[25]), ("> 5", &[3, 10, 17, 18, 22]),
            ("=?????", &[5, 20]),
        ] {
            assert_eq!(of(text), expected, "{text}");
        }
        let two = |a: &str, operator: i32, b: &str| rows(Criterion::read(Some(Variant::from(a)), operator, Some(Variant::from(b))));
        assert_eq!(two(">=5", AND, "<=12"), [2, 3, 10, 24]);
        assert_eq!(two("=apple", OR, "=zoo"), [5, 20, 25]);
        assert_eq!(two("=a*", AND, "<>*e*"), [13, 14]);
        let list = |items: &[&str]| rows(Criterion::read(Some(Variant::Array(Box::new(crate::variant::Array::from_items(0, items.iter().map(|i| Variant::from(*i)).collect())))), VALUES, None));
        assert_eq!(list(&["5", "apple", "zoo"]), [2, 4, 5, 20, 25]);
        assert_eq!(list(&["5.00", "50%", "1,234.50"]), [15, 16, 22, 24]);
        assert_eq!(list(&["=", "TRUE"]), [7, 11, 12, 19]);
        assert_eq!(list(&["*apple*"]), [5, 6, 20, 21]);
        assert_eq!(list(&["a*", "zoo", "12"]), [10, 25]);
        assert_eq!(list(&["=apple", "=5"]), [2, 4, 5, 20]);
    }
}
