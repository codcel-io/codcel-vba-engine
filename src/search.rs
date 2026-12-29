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
    /// `xlFormulas` or `xlValues`. A function called from a cell looks in values.
    pub look_in: Option<&'a Variant>,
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
    let range = &*crate::range::current(range)?;
    if let Some(live) = in_macro(range) {
        return live.find(range, what, options);
    }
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
        Variant::Object(Object::Range(_)) => Ok(Variant::Object(Object::Nothing)),
        _ => Err(crate::range::not_a_range(target)),
    }
}

/// `r.FindNext(after)`, `r.FindPrevious(after)` in a macro, and as [`find_again`] in a function
/// called from a cell.
pub fn find_next(target: &Variant, after: Option<&Variant>, previous: bool) -> VbaResult<Variant> {
    let Variant::Object(Object::Range(range)) = target else { return find_again(target) };
    let range = &*crate::range::current(range)?;
    in_macro(range).map_or_else(|| find_again(target), |live| live.find_again(range, after, previous))
}

/// The sheet of a Range in a macro.
fn in_macro(range: &Range) -> Option<&crate::live::LiveSheet> {
    range.sheet.as_ref().and_then(|s| s.live()).filter(|live| !live.is_calculating())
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
pub(crate) enum Part {
    One(char),
    Any,
    Many,
}

/// `~*`, `~?` and `~~` are the characters themselves.
pub(crate) fn parts(text: &str) -> Vec<Part> {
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

pub(crate) fn matches(pattern: &[Part], text: &str, whole: bool) -> bool {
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

/// The end of the match of `pattern` that starts at `from`: the nearest, and with a `*` at its end
/// the last.
fn end_from(pattern: &[Part], text: &[char], from: usize) -> Option<usize> {
    let mut ends: Vec<bool> = (from..=text.len()).map(|i| i == from).collect();
    for part in pattern {
        let mut next = vec![false; ends.len()];
        for at in 0..ends.len() {
            next[at] = match part {
                Part::Many => ends[at] || (at > 0 && next[at - 1]),
                Part::Any => at > 0 && ends[at - 1],
                Part::One(c) => at > 0 && ends[at - 1] && text[from + at - 1] == *c,
            };
        }
        ends = next;
    }
    let found = if pattern.last() == Some(&Part::Many) { ends.iter().rposition(|e| *e) } else { ends.iter().position(|e| *e) };
    found.map(|at| from + at)
}

/// `text` with `new` where it matches; None when it doesn't. `fold` is what the pattern was
/// folded with.
pub(crate) fn replaced(pattern: &[Part], text: &str, new: &str, whole: bool, fold: impl Fn(&str) -> String) -> Option<String> {
    if whole {
        return matches(pattern, &fold(text), true).then(|| new.to_string());
    }
    let written: Vec<char> = text.chars().collect();
    // A letter whose lower case is several stays as it is, so that the places are the same.
    let folded: Vec<char> = written
        .iter()
        .map(|c| {
            let lower: Vec<char> = fold(&c.to_string()).chars().collect();
            if let [one] = lower[..] { one } else { *c }
        })
        .collect();
    let (mut out, mut at, mut found) = (String::new(), 0, false);
    while at < written.len() {
        match end_from(pattern, &folded, at).filter(|end| *end > at) {
            Some(end) => {
                out.push_str(new);
                (at, found) = (end, true);
            }
            None => {
                out.push(written[at]);
                at += 1;
            }
        }
    }
    found.then_some(out)
}

#[cfg(test)]
mod tests {
    use super::*;

    /// Excel's results.
    #[test]
    fn replacements() {
        let with = |what: &str, new: &str, text: &str| replaced(&parts(what), text, new, false, str::to_lowercase);
        assert_eq!(with("*x", "-", "aXbXc").as_deref(), Some("--c"));
        assert_eq!(with("x*", "-", "aXbXc").as_deref(), Some("a-"));
        assert_eq!(with("*", "-", "aXbXc").as_deref(), Some("-"));
        assert_eq!(with("?", "-", "aXbXc").as_deref(), Some("-----"));
        assert_eq!(with("b", "~*", "aXbXc").as_deref(), Some("aX~*Xc"));
        assert_eq!(with("a*a", "-", "aaa").as_deref(), Some("-a"));
        assert_eq!(with("b*", "-", "abcabc").as_deref(), Some("a-"));
        assert_eq!(with("a", "aa", "banana").as_deref(), Some("baanaanaa"));
        assert_eq!(with("z", "-", "aXbXc"), None);
    }

    #[test]
    fn patterns() {
        let is = |pattern: &str, text: &str, whole| matches(&parts(pattern), text, whole);
        assert!(is("p*r", "pear", true) && is("pea?", "pear", true) && is("*", "x", true));
        assert!(!is("pea", "pear", true) && is("ea", "pear", false) && !is("eb", "pear", false));
        assert!(is("a~*b", "a*b", true) && !is("a~*b", "axb", true) && is("a~b", "a~b", true));
    }
}
