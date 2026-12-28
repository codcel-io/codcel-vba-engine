//! `Find`, `FindNext` and `Replace` in a macro. A cell is compared by the text it shows or by the
//! text its formula bar has, both as US English, which is what VBA gets. Excel goes on with what
//! the last search, of `Find` or `Replace`, was given: where to look, the whole cell or a part,
//! and the order.

use super::events::Event;
use super::moves::{areas, failed};
use super::select::{flag, whole};
use super::{within, Area, LiveSheet, Place, MOST_CELLS};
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
        if !search.formulas && self.is_hidden(at) {
            return Ok(false);
        }
        if pattern.is_empty() {
            return Ok(true);
        }
        let text = if search.formulas { self.edited(at)? } else { self.shown_text(at)? };
        Ok(matches(pattern, &search.fold(&text), search.whole))
    }

    /// The text a cell in use has in the formula bar.
    fn edited(&self, at: Place) -> VbaResult<String> {
        let (is_formula, look) = {
            let mut state = self.book.state();
            let cells = &mut state.sheets[self.at];
            (cells.formulas.contains(&at), self.book.look(cells, self.at, at))
        };
        if let Some(formula) = self.new_formula(at.0, at.1, false) {
            return Ok(format!("={formula}"));
        }
        if is_formula && !self.book.facts.is_constant(self.name(), at.0, at.1) {
            return Ok(self.book.facts.formula_text(self.name(), at.0, at.1).unwrap_or_default());
        }
        let edits = match (look, self.format_of(at)) {
            (Look::Percent, _) => Edits::Percent,
            (Look::Date | Look::KeptDate, _) => Edits::Date,
            (Look::Time, _) => Edits::Time,
            (Look::Kept, Some(format)) => Edits::of(&format),
            _ => Edits::Number,
        };
        Ok(match self.cell(at.0, at.1)? {
            Variant::Double(n) | Variant::Date(n) => edits_as(n, edits),
            value => crate::cells::constant(&value),
        })
    }

    /// The text a cell in use shows.
    fn shown_text(&self, at: Place) -> VbaResult<String> {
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
        self.book.facts.text(self.name(), at, &value, &format)
    }

    /// A cell's number format as VBA has it; None when a macro gave it one that isn't known.
    pub(crate) fn format_of(&self, at: Place) -> Option<String> {
        let mut state = self.book.state();
        let cells = &mut state.sheets[self.at];
        let look = self.book.look(cells, self.at, at);
        if cells.unsure.contains(&at) && !matches!(look, Look::General | Look::Text) {
            return None;
        }
        let given = cells.formats.iter().rev().find(|(area, _)| within(area, at)).map(|(_, format)| format.clone());
        let saved = || self.book.facts.number_format(self.name(), at.0, at.1);
        if let Some(format) = given.or_else(saved).filter(|format| Look::of(format) == look) {
            // Excel's own date formats follow the region, which is US English for VBA.
            return Some(match format.as_str() {
                "mm-dd-yy" => "m/d/yyyy".to_string(),
                "m/d/yy h:mm" => "m/d/yyyy h:mm".to_string(),
                _ => format,
            });
        }
        let format = match look {
            Look::General => "General",
            Look::Text => "@",
            Look::Date => "m/d/yyyy",
            _ => return None,
        };
        Some(format.to_string())
    }

    fn is_hidden(&self, at: Place) -> bool {
        let state = self.book.state();
        let given = |rows: bool| state.sheets[self.at].hidden.iter().rev().find(|(of_rows, area, _)| *of_rows == rows && within(area, at)).map(|h| h.2);
        let name = self.name();
        given(true).unwrap_or_else(|| self.book.facts.hides_rows(name, at.0, at.0))
            || given(false).unwrap_or_else(|| self.book.facts.hides_column(name, at.1))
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
        let pattern = search.pattern();
        let used = self.used_range().unwrap_or((1, 1, 1, 1));
        let mut done = std::collections::HashSet::new();
        for area in areas(range)? {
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
                self.book.raise(Event::Change, self.at, &[(at.0, at.1, at.0, at.1)])?;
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
        let saved_quoted = quoted && self.book.facts.is_quoted(self.name(), at.0, at.1);
        let written = self.book.state().sheets[self.at].before.contains_key(&at);
        self.book.change(self.at, at, |look| {
            if look == Look::Text && saved_quoted && written {
                return Err(failed("Codcel can't tell whether a cell with the format Text still has the ' it was saved with"));
            }
            if quoted && (look != Look::Text || saved_quoted) {
                return Ok((Variant::from(text), look));
            }
            let (value, new) = enter(&Variant::from(text), if look == Look::Text { Look::General } else { look }, false)?;
            Ok((value, if look == Look::Text && new == Look::General { Look::Text } else { new }))
        })
    }
}
