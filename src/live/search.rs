//! `Find`, `FindNext` and `Replace` in a macro. A cell is compared by the text it shows or by the
//! text its formula bar has, both as US English, which is what VBA gets. Excel goes on with what
//! the last search, of `Find` or `Replace`, was given: where to look, the whole cell or a part,
//! and the order.

use super::events::Event;
use super::faces::Carried;
use super::moves::{areas, failed};
use super::select::{flag, whole};
use super::{within, Area, LiveSheet, LiveWorkbook, Place, MOST_CELLS};
use crate::convert::c_str;
use crate::entry::{edits_as, enter, is_formula, Edits, Look};
use crate::error::{VbaError, VbaResult};
use crate::objects::{bind, required};
use crate::search::{matches, parts, replaced, Options, Part};
use crate::variant::{Object, Range, Sheet, Variant};

const FORMULAS: i32 = -4123;
/// `xlFormulas2`.
const FORMULAS_TOO: i32 = -4185;
const VALUES: i32 = -4163;
const PART: i32 = 2;
const WHOLE: i32 = 1;
const BY_ROWS: i32 = 1;
const BY_COLUMNS: i32 = 2;
const PREVIOUS: i32 = 2;

/// A search, which the next goes on from.
#[derive(Debug, Clone)]
pub(super) struct Search {
    text: String,
    formulas: bool,
    whole: bool,
    by_columns: bool,
    match_case: bool,
}

/// As in an Excel just started.
impl Default for Search {
    fn default() -> Self {
        Search { text: String::new(), formulas: true, whole: false, by_columns: false, match_case: false }
    }
}

impl Search {
    fn fold(&self, text: &str) -> String {
        if self.match_case { text.to_string() } else { text.to_lowercase() }
    }

    fn pattern(&self) -> Vec<Part> {
        parts(&self.fold(&self.text))
    }
}

/// What is looked for, or put in its place, as text.
fn text_of(value: &Variant) -> VbaResult<String> {
    Ok(match value.default_value() {
        Variant::Date(serial) => edits_as(serial, Edits::Date),
        value => c_str(&value)?.to_string_lossy(),
    })
}

fn look_at(given: i32) -> VbaResult<bool> {
    match given {
        WHOLE => Ok(true),
        PART => Ok(false),
        _ => Err(crate::range::application_error()),
    }
}

fn order(given: i32) -> VbaResult<bool> {
    match given {
        BY_COLUMNS => Ok(true),
        BY_ROWS => Ok(false),
        _ => Err(crate::range::application_error()),
    }
}

/// Whether Excel shows a number format given by VBA as the computer's region has it.
fn follows_region(format: &str) -> bool {
    format.contains('$') || matches!(format, "h:mm" | "h:mm:ss" | "m/d/yyyy h:mm")
}

impl LiveWorkbook {
    /// A cell's number format; None when a macro gave it one that isn't known.
    pub(super) fn format_of(&self, sheet: usize, at: Place) -> Option<String> {
        let mut state = self.state();
        let cells = &mut state.sheets[sheet];
        let look = self.look(cells, sheet, at);
        if cells.unsure.contains(&at) && !matches!(look, Look::General | Look::Text) {
            return None;
        }
        let given = cells.formats.iter().rev().find(|(area, _)| within(area, at)).map(|(_, format)| format.clone());
        let saved = || self.shown_facts(|facts| facts.number_format(self.sheets[sheet].name, at.0, at.1));
        if let Some(format) = given.or_else(saved).filter(|format| Look::of(format) == look) {
            return Some(format);
        }
        let format = match look {
            Look::General => "General",
            Look::Text => "@",
            Look::Date => "m/d/yyyy",
            _ => return None,
        };
        Some(format.to_string())
    }

    /// The number formats and looks that cells of `sheet` give others of `target`.
    pub(super) fn formats_of(&self, sheet: usize, target: usize, cells: impl Iterator<Item = (Place, Place)>) -> Carried {
        let cells: Vec<(Place, Place)> = cells.collect();
        Carried { formats: self.number_formats_of(sheet, &cells), faces: self.faces_of(sheet, target, cells.into_iter()) }
    }

    /// The number formats, a column of cells with the same one together.
    fn number_formats_of(&self, sheet: usize, cells: &[(Place, Place)]) -> Vec<(Area, String)> {
        let mut given: Vec<(Place, String)> = cells
            .iter()
            .filter_map(|(from, to)| Some(((to.1, to.0), self.format_of(sheet, *from)?)))
            .filter(|(_, format)| !matches!(Look::of(format), Look::General | Look::Text))
            .collect();
        given.sort();
        let mut areas: Vec<(Area, String)> = Vec::new();
        for ((column, row), format) in given {
            match areas.last_mut() {
                Some((area, last)) if area.1 == column && area.2 + 1 == row && *last == format => area.2 = row,
                _ => areas.push(((row, column, row, column), format)),
            }
        }
        areas
    }

    pub(super) fn bring_formats(&self, sheet: usize, carried: Carried) {
        for (area, format) in carried.formats {
            self.note_format(sheet, area, &format);
        }
        self.bring_faces(sheet, carried.faces);
    }
}

impl LiveSheet {
    /// `range.Find(what, …)`.
    pub(crate) fn find(&self, range: &Range, what: &Variant, options: &Options<'_>) -> VbaResult<Variant> {
        let given = |v: Option<&Variant>| v.filter(|v| !matches!(v, Variant::Missing)).cloned();
        let mut search = self.book.state().search.clone().unwrap_or_default();
        search.text = text_of(what)?;
        search.formulas = match whole(&given(options.look_in), if search.formulas { FORMULAS } else { VALUES })? {
            FORMULAS | FORMULAS_TOO => true,
            VALUES => false,
            _ => return Err(failed("Codcel's Find looks in values and formulas only")),
        };
        search.whole = look_at(whole(&given(options.look_at), if search.whole { WHOLE } else { PART })?)?;
        search.by_columns = order(whole(&given(options.search_order), if search.by_columns { BY_COLUMNS } else { BY_ROWS })?)?;
        search.match_case = flag(&given(options.match_case), false)?;
        let previous = whole(&given(options.search_direction), 1)? == PREVIOUS;
        self.book.state().search = Some(search.clone());
        self.next_match(range, &search, given(options.after).as_ref(), previous, VbaError::type_mismatch)
    }

    /// `range.FindNext(after)`, `range.FindPrevious(after)`.
    pub(crate) fn find_again(&self, range: &Range, after: Option<&Variant>, previous: bool) -> VbaResult<Variant> {
        let after = after.filter(|v| !matches!(v, Variant::Missing));
        let Some(search) = self.book.state().search.clone() else {
            return Err(failed("Codcel goes on only with a Find of the same macro"));
        };
        let name = if previous { "FindPrevious" } else { "FindNext" };
        let outside = || failed(&format!("Unable to get the {name} property of the Range class"));
        self.next_match(range, &search, after, previous, outside)
    }

    /// The cell found after `after`, going round from the end to the start; Nothing for none.
    fn next_match(
        &self, range: &Range, search: &Search, after: Option<&Variant>, previous: bool, outside: impl Fn() -> VbaError,
    ) -> VbaResult<Variant> {
        self.book.open(self.at)?;
        let wanted = areas(range)?;
        // Where a cell comes in the search.
        let turn = |area: usize, at: Place| if search.by_columns { (area, at.1, at.0) } else { (area, at.0, at.1) };
        let start = match after {
            None => turn(0, (wanted[0].0, wanted[0].1)),
            Some(Variant::Object(Object::Range(cell))) => match areas(cell)?[..] {
                [one] if (one.0, one.1) == (one.2, one.3) => {
                    let area = wanted.iter().position(|area| within(area, (one.0, one.1))).ok_or_else(&outside)?;
                    turn(area, (one.0, one.1))
                }
                _ => return Err(outside()),
            },
            Some(_) => return Err(VbaError::type_mismatch()),
        };
        let pattern = search.pattern();
        let mut cells = Vec::new();
        // Blank cells Excel comes to only sometimes, past the last in use.
        let mut past = std::collections::HashSet::new();
        for (i, area) in wanted.iter().enumerate() {
            let mut found = self.searched(*area, pattern.is_empty())?;
            if pattern.is_empty() {
                let (below, known) = self.blanks_past(*area, search.by_columns || area.1 == area.3);
                if previous || !known {
                    past.extend(below.iter().copied());
                }
                found.extend(below);
            }
            cells.extend(found.into_iter().map(|at| (turn(i, at), at)));
        }
        let (last_row, last_column) = self.book.last(self.at);
        let after_last = if search.by_columns { (start.2 > last_row, start.1 > last_column) } else { (start.1 > last_row, start.2 > last_column) };
        let unknown = || Err(failed("Codcel can't find a blank cell past the last row or column in use"));
        if pattern.is_empty() && (after_last.0 || after_last.1) {
            return unknown();
        }
        cells.sort_unstable();
        if previous {
            cells.reverse();
        }
        // Those after the start first, and the start itself last.
        let first = cells.partition_point(|(turn, _)| if previous { *turn >= start } else { *turn <= start });
        cells.rotate_left(first);
        for (_, at) in cells {
            if past.contains(&at) {
                return unknown();
            }
            if self.is_match(at, search, &pattern)? {
                let sheet = self.book.sheet_at(self.at).ok_or_else(crate::range::application_error)?;
                return super::select::range_of(&sheet, &[(at.0, at.1, at.0, at.1)]);
            }
        }
        Ok(Variant::Object(Object::Nothing))
    }

    /// The cells of `area` a search looks at: those in use, or with `blank` the others up to
    /// the last row and column in use.
    fn searched(&self, area: Area, blank: bool) -> VbaResult<Vec<Place>> {
        let (last_row, last_column) = self.book.last(self.at);
        let (bottom, right) = (area.2.min(last_row), area.3.min(last_column));
        let mut cells = Vec::new();
        if area.0 <= bottom && area.1 <= right {
            if u64::from(bottom - area.0 + 1) * u64::from(right - area.1 + 1) > MOST_CELLS {
                return Err(failed("Codcel can't look at so many cells"));
            }
            let state = self.book.state();
            let held = &state.sheets[self.at];
            let all = (area.0..=bottom).flat_map(|row| (area.1..=right).map(move |column| (row, column)));
            cells.extend(all.filter(|at| held.is_used(*at) != blank));
        }
        Ok(cells)
    }

    /// The blank cells of `area` a search comes to first past the last row and column in use, and
    /// whether Excel gives them: the one under each column, when it goes down the columns.
    fn blanks_past(&self, area: Area, down: bool) -> (Vec<Place>, bool) {
        let (last_row, last_column) = self.book.last(self.at);
        if area.0 > last_row || area.1 > last_column {
            return (vec![(area.0, area.1)], false);
        }
        let right = area.3.min(last_column);
        if down {
            if area.3 > last_column {
                return (vec![(area.0, last_column + 1)], false);
            }
            let under = (area.1..=right).filter(|_| area.2 > last_row).map(|column| (last_row + 1, column));
            return (under.collect(), true);
        }
        let mut found = Vec::new();
        if area.3 > last_column {
            found.extend((area.0..=area.2.min(last_row)).map(|row| (row, last_column + 1)));
        }
        if area.2 > last_row {
            found.push((last_row + 1, area.1));
        }
        (found, false)
    }

    fn is_match(&self, at: Place, search: &Search, pattern: &[Part]) -> VbaResult<bool> {
        if self.is_filtered_out(at.0) || (!search.formulas && self.is_hidden(at)) {
            return Ok(false);
        }
        if pattern.is_empty() {
            return Ok(true);
        }
        let text = if search.formulas { self.edited(at)? } else { self.shown_text(at)? };
        Ok(matches(pattern, &search.fold(&text), search.whole))
    }

    /// The text a cell in use has in the formula bar.
    pub(super) fn edited(&self, at: Place) -> VbaResult<String> {
        let (is_formula, look) = {
            let mut state = self.book.state();
            let cells = &mut state.sheets[self.at];
            (cells.formulas.contains(&at), self.book.look(cells, self.at, at))
        };
        if let Some(formula) = self.new_formula(at.0, at.1, false) {
            return Ok(format!("={formula}"));
        }
        if is_formula && !self.book.facts.is_constant(self.key(), at.0, at.1) {
            return Ok(self.book.facts.formula_text(self.key(), at.0, at.1).unwrap_or_default());
        }
        let edits = match (look, self.format_of(at)) {
            (Look::Percent, _) => Edits::Percent,
            (Look::Date | Look::KeptDate, _) => Edits::Date,
            (Look::Time, _) => Edits::Time,
            (Look::Kept | Look::KeptMoney, Some(format)) => Edits::of(&format),
            _ => Edits::Number,
        };
        Ok(match self.cell(at.0, at.1)? {
            Variant::Double(n) | Variant::Date(n) => edits_as(n, edits),
            value => crate::cells::constant(&value),
        })
    }

    /// The text a cell in use shows.
    pub(super) fn shown_text(&self, at: Place) -> VbaResult<String> {
        let value = self.cell(at.0, at.1)?;
        if let Variant::Boolean(_) | Variant::Error(_) = value {
            return Ok(crate::cells::constant(&value));
        }
        let Some(format) = self.format_of(at) else {
            if let Variant::String(text) = &value {
                return Ok(text.to_string_lossy());
            }
            let place = format!("{}!{}{}", self.name(), crate::range::column_letters(at.1), at.0);
            return Err(failed(&format!("Codcel doesn't know the number format a macro gave {place}, so not the text it shows")));
        };
        self.book.shown_facts(|facts| facts.text(self.key(), at, &value, &format))
    }

    /// A cell's number format as VBA has it; None when a macro gave it one that isn't known.
    pub(crate) fn format_of(&self, at: Place) -> Option<String> {
        // Excel's own date formats follow the region, which is US English for VBA.
        self.book.format_of(self.at, at).map(|format| match format.as_str() {
            "mm-dd-yy" => "m/d/yyyy".to_string(),
            "m/d/yy h:mm" => "m/d/yyyy h:mm".to_string(),
            _ => format,
        })
    }

    /// `range.Text`: what all its cells show, Null when they don't show the same.
    pub(crate) fn text(&self, range: &Range) -> VbaResult<Variant> {
        let mut first: Option<String> = None;
        for area in areas(range)? {
            // Past the last cell in use they all show nothing, as the one after it does.
            let used = self.book.used_now(&self.book.state(), self.at).unwrap_or((1, 1, 1, 1));
            let (bottom, right) = (area.2.min(area.0.max(used.2 + 1)), area.3.min(area.1.max(used.3 + 1)));
            for at in (area.0..=bottom).flat_map(|row| (area.1..=right).map(move |column| (row, column))) {
                let text = self.text_of(at)?;
                if first.get_or_insert_with(|| text.clone()) != &text {
                    return Ok(Variant::Null);
                }
            }
        }
        Ok(first.unwrap_or_default().into())
    }

    /// `cell.Text`: what it shows, with the number format it has now.
    pub(super) fn text_of(&self, at: Place) -> VbaResult<String> {
        let value = self.cell(at.0, at.1)?;
        let (room, is_given) = {
            let state = self.book.state();
            let cells = &state.sheets[self.at];
            let width = cells.widths.iter().rev().find(|(area, _)| (area.1..=area.3).contains(&at.1)).map(|(_, width)| *width as usize);
            // In a file this is the region's short date, and written by a macro it is itself.
            (width, cells.formats.iter().rev().find(|(area, _)| within(area, at)).is_some_and(|(_, format)| format == "mm-dd-yy"))
        };
        let room = room.unwrap_or_else(|| self.book.shown_facts(|facts| facts.room(self.key(), at.1)));
        if !self.is_reformatted(at.0, at.1) {
            let format = self.book.shown_facts(|facts| facts.number_format(self.key(), at.0, at.1)).unwrap_or_else(|| "General".to_string());
            return Ok(crate::cells::shown(&value, &format, room));
        }
        let is_number = matches!(value, Variant::Double(_) | Variant::Date(_) | Variant::Currency(_));
        let format = self.format_of(at).filter(|format| !is_number || !follows_region(format));
        let text = match format.as_deref() {
            Some("m/d/yyyy") if is_given => crate::cells::shown(&value, "mm-dd-yy", room),
            Some("m/d/yyyy") if is_number => return self.short_date(&value, at),
            Some(format) => crate::cells::shown(&value, format, room),
            None if !is_number => crate::cells::shown(&value, "General", room),
            None => return Err(self.unknown_text(at)),
        };
        // A date before 1900, for which Excel shows `####`.
        if is_number && text.starts_with('#') { Err(self.unknown_text(at)) } else { Ok(text) }
    }

    /// A whole day in the region's short date, which is what Excel shows for its own date format.
    fn short_date(&self, value: &Variant, at: Place) -> VbaResult<String> {
        let day = crate::convert::c_dbl(value)?;
        if day < 61.0 {
            return Err(self.unknown_text(at));
        }
        Ok(crate::convert::c_str(&Variant::Date(day.floor()))?.to_string_lossy())
    }

    fn unknown_text(&self, at: Place) -> VbaError {
        let place = format!("{}!{}{}", self.name(), crate::range::column_letters(at.1), at.0);
        failed(&format!("Codcel doesn't know the text {place} shows with the number format a macro gave it"))
    }

    fn is_hidden(&self, at: Place) -> bool {
        self.is_row_hidden(at.0) || self.is_column_hidden(at.1)
    }

    /// `range.Replace(What, Replacement, …)`.
    pub(super) fn replace(&self, range: &Range, args: Vec<Variant>, named: Vec<(&str, Variant)>) -> VbaResult<()> {
        let names = ["what", "replacement", "lookat", "searchorder", "matchcase", "matchbyte", "searchformat", "replaceformat", "formulaversion"];
        let mut slots = bind(&names, args, named)?;
        if flag(&slots[6], false)? || flag(&slots[7], false)? {
            return Err(failed("Codcel can't replace by format"));
        }
        let last = self.book.state().search.clone().unwrap_or_default();
        let search = Search {
            text: text_of(&required(&mut slots[0])?)?,
            formulas: true,
            whole: look_at(whole(&slots[2], if last.whole { WHOLE } else { PART })?)?,
            by_columns: order(whole(&slots[3], if last.by_columns { BY_COLUMNS } else { BY_ROWS })?)?,
            match_case: flag(&slots[4], false)?,
        };
        let new = text_of(&required(&mut slots[1])?)?;
        self.book.state().search = Some(search.clone());
        // On a protected sheet Excel replaces nothing, without an error, `UserInterfaceOnly` or not.
        if self.book.is_protected(self.at) {
            return Ok(());
        }
        let pattern = search.pattern();
        let used = self.used_range().unwrap_or((1, 1, 1, 1));
        let mut done = std::collections::HashSet::new();
        for area in self.book.showing(self.at, areas(range)?) {
            let area = (area.0, area.1, area.2.min(used.2), area.3.min(used.3));
            if area.0 > area.2 || area.1 > area.3 {
                continue;
            }
            let mut cells = self.searched(area, pattern.is_empty())?;
            if search.by_columns {
                cells.sort_unstable_by_key(|at| (at.1, at.0));
            }
            for at in cells {
                if !done.insert(at) {
                    continue;
                }
                if self.is_new_array(at.0, at.1) {
                    return Err(failed("Codcel can't replace text in an array formula a macro wrote"));
                }
                let old = if pattern.is_empty() { String::new() } else { self.edited(at)? };
                let text = if pattern.is_empty() {
                    new.clone()
                } else {
                    match replaced(&pattern, &old, &new, search.whole, |text| search.fold(text)) {
                        Some(text) => text,
                        None => continue,
                    }
                };
                self.retype(at, &old, &text)?;
                let own = (at.0, at.1, at.0, at.1);
                self.book.tables_follow(self.at, &[own], super::tables::By::Typing)?;
                self.book.raise(Event::Change, self.at, &[own])?;
            }
        }
        Ok(())
    }

    /// Types `text` in a cell that has `old` in the formula bar. A cell with the format Text gets
    /// numbers and dates too.
    fn retype(&self, at: Place, old: &str, text: &str) -> VbaResult<()> {
        if is_formula(text) {
            if text == old {
                return Ok(());
            }
            return self.type_formula(at, super::sorting::formula_text(text, false, at), at);
        }
        // Text that reads as a number was typed after a `'`, which stays.
        let was_text = matches!(self.cell(at.0, at.1)?, Variant::String(_));
        let quoted = was_text && !matches!(enter(&Variant::from(old), Look::General, false), Ok((Variant::String(_), _)));
        let face = quoted.then(|| self.book.face(self.at, at));
        let has_prefix = face.as_ref().is_some_and(|face| face.quoted);
        let is_unknown = face.is_some_and(|face| face.unknown & super::faces::PREFIX != 0);
        self.book.change(self.at, at, |look| {
            if look == Look::Text && is_unknown {
                return Err(failed("Codcel can't tell whether a cell with the format Text has a ' before its text"));
            }
            if quoted && (look != Look::Text || has_prefix) {
                return Ok((Variant::from(text), look));
            }
            let (value, new) = enter(&Variant::from(text), if look == Look::Text { Look::General } else { look }, false)?;
            Ok((value, if look == Look::Text && new == Look::General { Look::Text } else { new }))
        })
    }
}
