//! `Range.Sort`, a sheet's `Sort` object and `RemoveDuplicates`
//! (`macros/macro-sort.bas`).

use super::faces::Shade;
use super::moves::{failed, is_one, Content, Put};
use super::{Area, LiveWorkbook, Place};
use crate::entry::{number_in, Look};
use crate::error::VbaResult;
use crate::variant::Variant;
use std::cmp::Ordering;
use std::collections::{HashMap, HashSet};

pub(super) const GUESS: i32 = 0;
pub(super) const YES: i32 = 1;
pub(super) const NO: i32 = 2;
pub(super) const DESCENDING: i32 = 2;
pub(super) const LEFT_TO_RIGHT: i32 = 2;

/// One of the columns (or rows) a table is sorted by.
#[derive(Debug, Clone, PartialEq)]
pub(super) struct SortKey {
    pub(super) sheet: usize,
    pub(super) area: Area,
    pub(super) descending: bool,
    pub(super) text_as_numbers: bool,
    /// The texts that come first, in their order.
    pub(super) custom: Vec<String>,
    /// Not by the values but by a colour, which comes first.
    pub(super) by: Option<ByColor>,
}

/// `SortOn` for a colour, and `SortOnValue.Color`.
#[derive(Debug, Clone, Copy, PartialEq)]
pub(super) struct ByColor {
    pub(super) font: bool,
    pub(super) color: Option<f64>,
}

pub(super) const WRONG_KEY: &str =
    "The sort reference is not valid. Make sure that it's within the data you want to sort, and the first Sort By box isn't the same or blank.";

/// What a sheet's `Sort` object holds, and what `Range.Sort` remembers.
#[derive(Debug, Clone, PartialEq)]
pub(super) struct Sorting {
    pub(super) fields: Vec<SortKey>,
    pub(super) area: Option<Area>,
    pub(super) header: i32,
    pub(super) match_case: bool,
    pub(super) orientation: i32,
    /// `SortMethod`, how Chinese is sorted.
    pub(super) method: i32,
    /// `Order1:=` to `Order3:=` of the last `Range.Sort`.
    pub(super) orders: [i32; 3],
}

impl Default for Sorting {
    fn default() -> Self {
        Sorting { fields: Vec::new(), area: None, header: GUESS, match_case: false, orientation: 1, method: 1, orders: [1; 3] }
    }
}

impl Sorting {
    /// Follows cells that move: `moved` says where, None for those deleted.
    pub(super) fn moved(&mut self, moved: impl Fn(Area) -> Option<Area>) {
        self.area = self.area.and_then(&moved);
        self.fields.retain_mut(|key| moved(key.area).map(|area| key.area = area).is_some());
    }
}

/// Where a value comes in Excel's order: numbers, texts, logicals, errors and blanks.
fn compare(a: &Variant, b: &Variant, key: &SortKey, match_case: bool) -> Ordering {
    let read = |v: &Variant| match v {
        Variant::String(text) if key.text_as_numbers => number_in(&text.to_string_lossy()).map_or_else(|| v.clone(), Variant::Double),
        other => other.clone(),
    };
    let (a, b) = (read(a), read(b));
    let kind = |v: &Variant| match v {
        Variant::Empty => 4,
        Variant::Error(_) => 3,
        Variant::Boolean(_) => 2,
        Variant::String(_) => 1,
        _ => 0,
    };
    let custom = |v: &Variant| match v {
        Variant::String(text) => {
            let text = text.to_string_lossy().to_lowercase();
            key.custom.iter().position(|c| c.to_lowercase() == text).unwrap_or(usize::MAX)
        }
        _ => usize::MAX,
    };
    // Blanks come last whatever the order.
    let blanks = (kind(&a) == 4).cmp(&(kind(&b) == 4));
    if blanks != Ordering::Equal {
        return blanks;
    }
    let order = custom(&a).cmp(&custom(&b)).then_with(|| kind(&a).cmp(&kind(&b))).then_with(|| match (&a, &b) {
        (Variant::String(a), Variant::String(b)) => crate::collate::compare(&a.to_string_lossy(), &b.to_string_lossy(), match_case),
        (Variant::Boolean(a), Variant::Boolean(b)) => a.cmp(b),
        (Variant::Error(_), _) | (Variant::Empty, _) => Ordering::Equal,
        _ => {
            let number = |v: &Variant| crate::convert::c_dbl(v).unwrap_or_default();
            number(&a).total_cmp(&number(&b))
        }
    });
    if key.descending { order.reverse() } else { order }
}

/// Whether two cells are the same, by value, whatever the case of a text.
fn identity(value: &Variant) -> String {
    match value {
        Variant::Empty => "blank".to_string(),
        Variant::Error(n) => format!("error {n}"),
        // TRUE and the text are the same.
        Variant::Boolean(b) => format!("text {}", if *b { "true" } else { "false" }),
        Variant::String(text) => format!("text {}", text.to_string_lossy().to_lowercase()),
        number => {
            let n = crate::convert::c_dbl(number).unwrap_or_default();
            format!("number {}", if n == 0.0 { 0 } else { n.to_bits() })
        }
    }
}

impl LiveWorkbook {
    /// The values of `area`, row by row.
    pub(super) fn grid(&self, sheet: usize, area: Area) -> VbaResult<Vec<Vec<Variant>>> {
        let value = |at| {
            Ok(match self.held(sheet, at, true)?.content {
                Content::Value(value) => value,
                Content::Formula(..) => Variant::Empty,
            })
        };
        (area.0..=area.2).map(|row| (area.1..=area.3).map(|column| value((row, column))).collect()).collect()
    }

    /// The cells a table is in: `area`, or those around it when it is one cell.
    fn table(&self, sheet: usize, area: Area) -> VbaResult<Area> {
        let area = if is_one(area) {
            let on = self.sheet_at(sheet).ok_or_else(crate::range::application_error)?;
            super::current_region(on.as_ref(), (area.0, area.1))
        } else {
            area
        };
        let area = self.in_use(sheet, area);
        if u64::from(area.2 - area.0 + 1) * u64::from(area.3 - area.1 + 1) > super::MOST_CELLS {
            return Err(failed("Codcel can't sort or compare so many cells"));
        }
        Ok(area)
    }

    /// Whether the first row is one of headings.
    pub(super) fn has_headings(header: i32, values: &[Vec<Variant>]) -> VbaResult<bool> {
        if header != GUESS {
            return Ok(header == YES);
        }
        let [first, second, ..] = values else { return Ok(false) };
        let is_text = |v: &Variant| matches!(v, Variant::String(_));
        let is_other = |v: &Variant| !is_text(v) && *v != Variant::Empty;
        if first.iter().zip(second).any(|(a, b)| is_text(a) && is_other(b)) {
            return Ok(true);
        }
        if first.iter().any(is_other) {
            return Ok(false);
        }
        Err(failed("Codcel can't tell whether the first row is headings, which Excel guesses from its format here: give Header as xlYes or xlNo"))
    }

    /// What `Range.Sort` of cells that are all in one table sorts: all of its rows, without the totals, and with
    /// `xlNo` its headings among them, which only an error tells of here.
    pub(super) fn rows_to_sort(&self, sheet: usize, area: Area, how: &Sorting) -> VbaResult<Option<Area>> {
        let names = self.names();
        let has = |of: &Area| super::within(of, (area.0, area.1)) && super::within(of, (area.2, area.3));
        let Some(own) = names.tables.iter().find(|t| t.on == sheet && has(&t.table.area)) else { return Ok(None) };
        if how.orientation == LEFT_TO_RIGHT || !own.table.headings {
            return Ok(None);
        }
        if how.header == NO {
            return Err(failed(&format!("Codcel can't sort these cells: without Header:=xlYes Excel sorts the headings of the table {} into its rows", own.table.name)));
        }
        Ok(Some(own.body()))
    }

    /// Sorts the rows (or columns) of `area`, and gives the cells sorted, without the headings.
    pub(super) fn sort(&self, sheet: usize, area: Area, keys: &[SortKey], how: &Sorting) -> VbaResult<Area> {
        let area = self.table(sheet, area)?;
        self.check_sort(sheet, area)?;
        self.check_no_arrays(sheet, area)?;
        let across = how.orientation == LEFT_TO_RIGHT;
        let inside = |key: &SortKey| {
            key.sheet == sheet
                && if across { (area.0..=area.2).contains(&key.area.0) } else { (area.1..=area.3).contains(&key.area.1) }
        };
        if !keys.iter().all(inside) {
            return Err(failed(WRONG_KEY));
        }
        let values = self.grid(sheet, area)?;
        let headings = usize::from(if across { how.header == YES } else { Self::has_headings(how.header, &values)? });
        // Hidden rows stay where they are.
        let sorted = match (across, headings > 0) {
            (_, false) => area,
            (true, true) => (area.0, area.1 + 1, area.2, area.3),
            (false, true) => (area.0 + 1, area.1, area.2, area.3),
        };
        if sorted.0 <= sorted.2 && sorted.1 <= sorted.3 {
            self.check_not_merged(sheet, &sorted, "sort")?;
            self.forget_links(sheet, &[sorted]);
        }
        let hides = self.has_hidden_rows(sheet, area);
        if (across && self.has_hidden_columns(sheet, area)) || (hides && !across && how.header == GUESS) {
            return Err(failed("Codcel can't sort across hidden columns, or guess whether the first row is headings when rows are hidden"));
        }
        let shown: Vec<usize> = match hides && !across {
            true => (area.0..=area.2).filter(|row| !self.has_hidden_rows(sheet, (*row, 1, *row, 1))).map(|row| (row - area.0) as usize).collect(),
            false => Vec::new(),
        };
        let lines = if across { area.3 - area.1 + 1 } else { area.2 - area.0 + 1 } as usize;
        let value = |key: &SortKey, line: usize| {
            if across { &values[(key.area.0 - area.0) as usize][line] } else { &values[line][(key.area.1 - area.1) as usize] }
        };
        let places: Vec<usize> = if hides && !across { shown.into_iter().filter(|line| *line >= headings).collect() } else { (headings..lines).collect() };
        let mut order = places.clone();
        // Which lines have the colour, for the keys that are one.
        let mut colored = Vec::with_capacity(keys.len());
        for key in keys {
            let Some(by) = key.by else {
                colored.push(None);
                continue;
            };
            let color = by.color.ok_or_else(|| failed("Codcel can sort by a colour only with SortOnValue.Color"))?;
            let cells = (0..lines as u32).map(|line| if across { (key.area.0, area.1 + line) } else { (area.0 + line, key.area.1) });
            colored.push(Some(self.have_shade(sheet, Shade::of(by.font, color), cells)?));
        }
        order.sort_by(|a, b| {
            let by = |(key, colored): (&SortKey, &Option<Vec<bool>>)| if let Some(has) = colored {
                let order = has[*b].cmp(&has[*a]);
                if key.descending { order.reverse() } else { order }
            } else { compare(value(key, *a), value(key, *b), key, how.match_case) };
            keys.iter().zip(&colored).map(by).find(|o| *o != Ordering::Equal).unwrap_or(Ordering::Equal)
        });
        let others = if across { area.0..=area.2 } else { area.1..=area.3 };
        let place = |line: usize, other: u32| if across { (other, area.1 + line as u32) } else { (area.0 + line as u32, other) };
        let (mut puts, mut moved) = (Vec::new(), Vec::new());
        for (to, from) in places.into_iter().zip(order).filter(|(to, from)| to != from) {
            for other in others.clone() {
                moved.push((place(from, other), place(to, other)));
                puts.push(Put::held(place(to, other), self.held(sheet, place(from, other), false)?));
            }
        }
        let formats = self.formats_of(sheet, sheet, moved.iter().copied());
        self.put(sheet, puts)?;
        self.bring_formats(sheet, formats);
        self.bring_notes(sheet, self.notes_of(sheet, sheet, moved.into_iter()));
        self.state().sheets[sheet].shapes.sorted.push(area);
        let by = headings as u32;
        Ok(if across { (area.0, area.1 + by, area.2, area.3) } else { (area.0 + by, area.1, area.2, area.3) })
    }

    /// `RemoveDuplicates`: the first of the rows that are the same in `columns` stays, and the
    /// others move up. No columns: nothing. Gives the cells of its `Change` events.
    pub(super) fn remove_duplicates(&self, sheet: usize, area: Area, columns: &[i32], header: i32) -> VbaResult<Vec<Area>> {
        if columns.is_empty() {
            return Ok(Vec::new());
        }
        if self.meets_table(sheet, area) {
            return self.remove_table_duplicates(sheet, area, columns, header != YES && header != GUESS);
        }
        let area = self.table(sheet, area)?;
        if self.meets_table(sheet, area) {
            return Err(failed("Codcel can't remove duplicates in cells of which only some are in a table"));
        }
        if self.has_hidden_rows(sheet, area) {
            return Err(failed("Codcel can't remove duplicates in cells with hidden rows"));
        }
        self.check_no_arrays(sheet, area)?;
        self.check_not_merged(sheet, &area, "remove duplicates in")?;
        self.forget_links(sheet, &[area]);
        let width = (area.3 - area.1 + 1) as usize;
        let columns: Vec<usize> = columns
            .iter()
            .map(|c| usize::try_from(*c).ok().filter(|c| (1..=width).contains(c)).map(|c| c - 1))
            .collect::<Option<_>>()
            .ok_or_else(crate::range::application_error)?;
        let values = self.grid(sheet, area)?;
        let headings = usize::from(Self::has_headings(header, &values)?);
        let kept = self.first_shown(sheet, (area.0 + headings as u32, area.1), &values[headings..], &columns)?;
        let kept: Vec<usize> = kept.into_iter().map(|row| row + headings).collect();
        let mut puts = Vec::new();
        for to in headings..values.len() {
            let from = kept.get(to - headings);
            if from == Some(&to) {
                continue;
            }
            for column in area.1..=area.3 {
                let at = (area.0 + to as u32, column);
                puts.push(match from {
                    Some(from) => Put::held(at, self.held(sheet, (area.0 + *from as u32, column), false)?),
                    None => Put { at, content: Some(Content::Value(Variant::Empty)), look: Some(Look::General) },
                });
            }
        }
        if !puts.is_empty() {
            self.state().sheets[sheet].shapes.sorted.push(area);
        }
        // Blank rows are duplicates too, of which none goes.
        if puts.is_empty() || !puts.iter().any(|put| self.state().sheets[sheet].is_used(put.at)) {
            return Ok(Vec::new());
        }
        let last = self.last(sheet);
        let rows = kept.iter().map(|row| area.0 + *row as u32).zip(area.0 + headings as u32..).filter(|(from, to)| from != to);
        let formats = self.formats_of(sheet, sheet, rows.flat_map(|(from, to)| (area.1..=area.3).map(move |column| ((from, column), (to, column)))));
        self.put(sheet, puts)?;
        self.bring_formats(sheet, formats);
        let freed = (area.0 + (headings + kept.len()) as u32, area.1, area.2, area.3);
        self.note_format(sheet, freed, "General");
        self.clear_faces(sheet, freed);
        self.gather_notes(sheet, (area.0 + headings as u32, area.1, area.2, area.3), &kept.iter().map(|row| area.0 + *row as u32).collect::<Vec<_>>());
        Ok(vec![(area.0, area.1, area.2.min(last.0).max(area.0), area.3.min(last.1).max(area.1))])
    }
}

impl LiveWorkbook {
    /// The rows of `values`, whose first cell is `from`, that `RemoveDuplicates` keeps: numbers are the same to it only
    /// when they are shown in the same way too.
    pub(super) fn first_shown(&self, sheet: usize, from: Place, values: &[Vec<Variant>], columns: &[usize]) -> VbaResult<Vec<usize>> {
        // How the numbers of a row are shown; None for one whose format isn't known.
        let shown = |row: usize| -> Option<Vec<String>> {
            let text = |column: &usize| {
                let value = &values[row][*column];
                if !identity(value).starts_with("number") {
                    return Some(String::new());
                }
                let format = self.format_of(sheet, (from.0 + row as u32, from.1 + *column as u32))?;
                Some(crate::cells::shown(value, &format, 255))
            };
            columns.iter().map(text).collect()
        };
        // The rows kept with the same values.
        let mut seen: HashMap<Vec<String>, Vec<usize>> = HashMap::new();
        let mut kept = Vec::new();
        for (row, held) in values.iter().enumerate() {
            let same = seen.entry(columns.iter().map(|c| identity(&held[*c])).collect()).or_default();
            if !same.is_empty() {
                let unsure = || failed("Codcel can't tell whether these rows are duplicates to Excel, which looks at how numbers are shown");
                let own = shown(row).ok_or_else(unsure)?;
                let mut is_there = false;
                for other in same.iter() {
                    is_there |= shown(*other).ok_or_else(unsure)? == own;
                }
                if is_there {
                    continue;
                }
            }
            same.push(row);
            kept.push(row);
        }
        Ok(kept)
    }

    /// The comments of the rows `kept` go up with them, and those of the others to the rows left free.
    pub(super) fn gather_notes(&self, sheet: usize, area: Area, kept: &[u32]) {
        let is_kept: HashSet<u32> = kept.iter().copied().collect();
        let others = (area.0..=area.2).filter(|row| !is_kept.contains(row));
        let rows = kept.iter().copied().chain(others).zip(area.0..=area.2).filter(|(from, to)| from != to);
        let pairs = rows.flat_map(|(from, to)| (area.1..=area.3).map(move |column| ((from, column), (to, column))));
        self.bring_notes(sheet, self.notes_of(sheet, sheet, pairs));
    }
}

/// The rows that aren't the same as one before them in these columns.
pub(super) fn first_of_each(values: &[Vec<Variant>], columns: &[usize]) -> Vec<usize> {
    let mut seen = HashSet::new();
    (0..values.len()).filter(|row| seen.insert(columns.iter().map(|c| identity(&values[*row][*c])).collect::<Vec<_>>())).collect()
}

/// The formula a text would be in the cell at `row`, `column`, in R1C1 form.
pub(super) fn formula_text(text: &str, r1c1: bool, (row, column): super::Place) -> String {
    let text = text.strip_prefix('=').unwrap_or(text).trim();
    if r1c1 { text.to_string() } else { crate::cells::relative(text, row, column) }
}
