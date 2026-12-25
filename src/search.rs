//! `Range.Find`: the next cell, in the order Excel looks, whose text is or
//! holds what is asked for.

use crate::convert::{c_bool, c_lng, c_str};
use crate::error::{VbaError, VbaResult};
use crate::variant::{Object, Range, Variant};

const XL_BY_COLUMNS: i32 = 2;
const XL_PREVIOUS: i32 = 2;
const XL_WHOLE: i32 = 1;

/// What `Find` is given besides the text, each left out or not.
#[derive(Default)]
pub struct Options<'a> {
    pub after: Option<&'a Variant>,
    /// `xlWhole`, or `xlPart` as in an Excel just started.
    pub look_at: Option<&'a Variant>,
    pub search_order: Option<&'a Variant>,
    pub search_direction: Option<&'a Variant>,
    pub match_case: Option<&'a Variant>,
}

fn given(value: Option<&Variant>) -> Option<Variant> {
    value.filter(|v| !matches!(v, Variant::Missing)).map(Variant::default_value)
}

/// `r.Find(what, …)`: the cell found after the one given (the range's first
/// when none is), going round from the end to the start; Nothing when there is
/// none. Cells are compared by their values' text.
pub fn find(target: &Variant, what: &Variant, options: &Options<'_>) -> VbaResult<Variant> {
    let Variant::Object(Object::Range(range)) = target else { return Err(crate::range::not_a_range(target)) };
    let number = |v: Option<&Variant>, default: i32| given(v).map_or(Ok(default), |v| c_lng(&v));
    let whole = number(options.look_at, 0)? == XL_WHOLE;
    let by_columns = number(options.search_order, 1)? == XL_BY_COLUMNS;
    let previous = number(options.search_direction, 1)? == XL_PREVIOUS;
    let match_case = given(options.match_case).map_or(Ok(false), |v| c_bool(&v))?;
    let fold = |text: String| if match_case { text } else { text.to_lowercase() };
    let pattern: Vec<Part> = parts(&fold(c_str(&what.default_value())?.to_string()));

    let areas = range.areas().iter().map(|a| a.loaded().map(|a| a.into_owned())).collect::<VbaResult<Vec<Range>>>()?;
    // Where a cell comes in the search.
    let place = |area: usize, row: usize, column: usize| if by_columns { (area, column, row) } else { (area, row, column) };
    let start = match options.after.filter(|v| !matches!(v, Variant::Missing)) {
        None => place(0, 0, 0),
        Some(after) => {
            let Variant::Object(Object::Range(cell)) = after else { return Err(VbaError::type_mismatch()) };
            let at = areas.iter().enumerate().find_map(|(i, area)| {
                let ((row, column), (top, left)) = (cell.origin?, area.origin?);
                let (row, column) = (row.checked_sub(top)? as usize, column.checked_sub(left)? as usize);
                (row < area.rows() && column < area.columns()).then(|| place(i, row, column))
            });
            at.filter(|_| cell.rows() * cell.columns() == 1).ok_or_else(VbaError::type_mismatch)?
        }
    };
    let mut found = Vec::new();
    for (i, area) in areas.iter().enumerate() {
        for (r, row) in area.values.iter().enumerate() {
            for (c, value) in row.iter().enumerate() {
                let matched = if matches!(value, Variant::Empty) {
                    pattern.is_empty()
                } else {
                    !pattern.is_empty() && matches(&pattern, &fold(shown(value)?), whole)
                };
                if matched {
                    found.push((place(i, r, c), (i, r, c)));
                }
            }
        }
        // Past the last used cell every cell is blank: the first and last of them.
        let (held_rows, held_columns) = (area.values.len(), area.values.first().map_or(0, Vec::len));
        if pattern.is_empty() && (held_rows, held_columns) != (area.rows(), area.columns()) {
            let last = (area.rows() - 1, area.columns() - 1);
            let blank = [(held_rows, 0), (0, held_columns), last];
            found.extend(blank.iter().filter(|b| b.0 <= last.0 && b.1 <= last.1).map(|&(r, c)| (place(i, r, c), (i, r, c))));
        }
    }
    found.sort_unstable();
    let next = if previous {
        found.iter().rev().find(|(at, _)| *at < start).or(found.last())
    } else {
        found.iter().find(|(at, _)| *at > start).or(found.first())
    };
    match next {
        None => Ok(Variant::Object(Object::Nothing)),
        Some((_, (i, row, column))) => {
            let cell = areas[*i].cell(*row as i64 + 1, *column as i64 + 1)?;
            Ok(Variant::Object(Object::Range(cell)))
        }
    }
}

/// `r.FindNext`, `r.FindPrevious` in a function called from a cell: Excel
/// finds nothing.
pub fn find_again(target: &Variant) -> VbaResult<Variant> {
    match target {
        Variant::Object(Object::Range(r)) if r.sheet.as_ref().is_some_and(|s| s.live().is_some()) => {
            Err(crate::error::VbaError::with_description(1004, "Codcel can't go on with a search: use Find with After"))
        }
        Variant::Object(Object::Range(_)) => Ok(Variant::Object(Object::Nothing)),
        _ => Err(crate::range::not_a_range(target)),
    }
}

/// A cell's value as text; an error as its cell shows it.
fn shown(value: &Variant) -> VbaResult<String> {
    Ok(match value {
        Variant::Error(number) => match number {
            2000 => "#NULL!",
            2007 => "#DIV/0!",
            2015 => "#VALUE!",
            2023 => "#REF!",
            2029 => "#NAME?",
            2036 => "#NUM!",
            _ => "#N/A",
        }
        .to_string(),
        other => c_str(other)?.to_string(),
    })
}

/// A character of what is looked for, `?` or `*`.
#[derive(Debug, Clone, Copy, PartialEq)]
enum Part {
    One(char),
    Any,
    Many,
}

/// `~*`, `~?` and `~~` are the characters themselves.
fn parts(text: &str) -> Vec<Part> {
    let mut chars = text.chars().peekable();
    let mut parts = Vec::new();
    while let Some(c) = chars.next() {
        parts.push(match c {
            '*' => Part::Many,
            '?' => Part::Any,
            '~' => Part::One(chars.next_if(|c| matches!(c, '*' | '?' | '~')).unwrap_or('~')),
            c => Part::One(c),
        });
    }
    parts
}

fn matches(pattern: &[Part], text: &str, whole: bool) -> bool {
    let text: Vec<char> = text.chars().collect();
    // The positions in the text the pattern so far can end at.
    let mut ends: Vec<bool> = (0..=text.len()).map(|i| i == 0 || !whole).collect();
    for part in pattern {
        let mut next = vec![false; text.len() + 1];
        for at in 0..=text.len() {
            next[at] = match part {
                Part::Many => ends[at] || (at > 0 && next[at - 1]),
                Part::Any => at > 0 && ends[at - 1],
                Part::One(c) => at > 0 && ends[at - 1] && text[at - 1] == *c,
            };
        }
        ends = next;
    }
    if whole { ends[text.len()] } else { ends.contains(&true) }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn patterns() {
        let is = |pattern: &str, text: &str, whole| matches(&parts(pattern), text, whole);
        assert!(is("p*r", "pear", true) && is("pea?", "pear", true) && is("*", "x", true));
        assert!(!is("pea", "pear", true) && is("ea", "pear", false) && !is("eb", "pear", false));
        assert!(is("a~*b", "a*b", true) && !is("a~*b", "axb", true) && is("a~b", "a~b", true));
    }
}
