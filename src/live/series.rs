//! `AutoFill`: how Excel goes on with a list of cells (`codcel-tests/vba/macros/macro-fill.bas`).
//! Numbers go on as a trend, dates by their days, months or years, texts by the number in them,
//! and days and months by their names. Anything else is repeated.

use super::moves::{failed, Content, Held};
use crate::entry::Look;
use crate::error::VbaResult;
use crate::text::{date_time_to_serial, serial_to_date_time};
use crate::variant::Variant;
use chrono::{Datelike, Months, NaiveDateTime};

const COPY: i32 = 1;
const FORMATS: i32 = 3;
const VALUES: i32 = 4;
const DAYS: i32 = 5;
const WEEKDAYS: i32 = 6;
const MONTHS: i32 = 7;
const YEARS: i32 = 8;
const GROWTH: i32 = 10;

const LISTS: [&[&str]; 4] = [
    &["Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat"],
    &["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"],
    &["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"],
    &["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"],
];

/// `Item 007` or `5 days`.
#[derive(Debug, Clone, PartialEq)]
struct Numbered {
    before: String,
    number: i64,
    digits: usize,
    after: String,
    /// `3rd`: the ending goes with the number.
    ordinal: bool,
}

impl Numbered {
    fn of(text: &str) -> Option<Numbered> {
        // The number at the start with a space after it, `1 of 3` and `1st of 3`; or else the one at the end.
        let end = text.len() - text.trim_start_matches(|c: char| c.is_ascii_digit()).len();
        let ending = |digits: &str, after: &str| {
            let ending = after.get(..2).filter(|e| after[e.len()..].chars().next().is_none_or(|c| !c.is_alphanumeric()));
            digits.parse().is_ok_and(|number| ending.is_some_and(|e| e.eq_ignore_ascii_case(ending_of(number))))
        };
        let is_first = end > 0 && (text[end..].starts_with(' ') || ending(&text[..end], &text[end..]));
        let start = text.trim_end_matches(|c: char| c.is_ascii_digit()).len();
        let (before, digits, after) = if is_first { ("", &text[..end], &text[end..]) } else { (&text[..start], &text[start..], "") };
        if digits.is_empty() || digits.len() > 15 {
            return None;
        }
        let number = digits.parse().ok()?;
        let ordinal = ending(digits, after);
        let after = if ordinal { &after[2..] } else { after };
        Some(Numbered { before: before.to_string(), number, digits: digits.len(), after: after.to_string(), ordinal })
    }

    fn is_like(&self, other: &Numbered) -> bool {
        self.before.to_lowercase() == other.before.to_lowercase() && self.after.to_lowercase() == other.after.to_lowercase() && self.ordinal == other.ordinal
    }

    /// `Q1` to `Q4`.
    fn is_quarter(&self) -> bool {
        matches!(self.before.trim_end().to_lowercase().as_str(), "q" | "qtr" | "quarter") && self.after.is_empty() && (1..=4).contains(&self.number)
    }

    fn with(&self, number: i64) -> String {
        let number = if self.is_quarter() { (number - 1).rem_euclid(4) + 1 } else { number.abs() };
        let ending = if self.ordinal { ending_of(number) } else { "" };
        format!("{}{number:0digits$}{ending}{}", self.before, self.after, digits = self.digits)
    }
}

fn ending_of(number: i64) -> &'static str {
    match (number % 100, number % 10) {
        (11..=13, _) => "th",
        (_, 1) => "st",
        (_, 2) => "nd",
        (_, 3) => "rd",
        _ => "th",
    }
}

#[derive(Debug, Clone, PartialEq)]
enum Kind {
    Blank,
    Number(f64),
    Date(f64),
    Time(f64),
    Numbered(Numbered),
    /// A word of one of the lists: which list, and where in it.
    Listed(usize, usize),
    /// Repeated: plain text, a logical, an error or a formula.
    Other,
}

impl Kind {
    fn of(held: &Held) -> Kind {
        let Content::Value(value) = &held.content else { return Kind::Other };
        match value {
            Variant::Empty => Kind::Blank,
            Variant::Boolean(_) | Variant::Error(_) => Kind::Other,
            Variant::String(text) => {
                let text = text.to_string_lossy();
                let listed = LISTS.iter().enumerate().find_map(|(list, words)| Some((list, words.iter().position(|w| w.eq_ignore_ascii_case(&text))?)));
                match (listed, Numbered::of(&text)) {
                    (Some((list, at)), _) => Kind::Listed(list, at),
                    (None, Some(numbered)) => Kind::Numbered(numbered),
                    _ => Kind::Other,
                }
            }
            number => match crate::convert::c_dbl(number) {
                Ok(n) if held.look == Look::Time => Kind::Time(n),
                Ok(n) if matches!(held.look, Look::Date | Look::KeptDate) => Kind::Date(n),
                Ok(n) => Kind::Number(n),
                Err(_) => Kind::Other,
            },
        }
    }

    /// Whether the two go on together.
    fn joins(&self, other: &Kind) -> bool {
        match (self, other) {
            (Kind::Number(_), Kind::Number(_)) | (Kind::Date(_), Kind::Date(_)) | (Kind::Time(_), Kind::Time(_)) => true,
            (Kind::Numbered(a), Kind::Numbered(b)) => a.is_like(b),
            (Kind::Listed(a, _), Kind::Listed(b, _)) => a == b,
            _ => false,
        }
    }
}

/// What comes at a place of a run, counted from its first cell and before it too; None where the
/// cells are repeated.
type Next = Box<dyn Fn(i64) -> VbaResult<Option<Variant>>>;

fn repeated() -> Next {
    Box::new(|_| Ok(None))
}

fn numbers(value: impl Fn(f64) -> f64 + 'static) -> Next {
    Box::new(move |at| {
        // To the 15 digits Excel keeps.
        let n = value(at as f64);
        Ok(Some(Variant::Double(format!("{n:.14e}").parse().unwrap_or(n))))
    })
}

/// The straight line nearest to the values at 0, 1, 2…
fn trend(values: &[f64]) -> (f64, f64) {
    let n = values.len() as f64;
    let (x, y) = ((n - 1.0) / 2.0, values.iter().sum::<f64>() / n);
    let (mut up, mut across) = (0.0, 0.0);
    for (i, value) in values.iter().enumerate() {
        let by = i as f64 - x;
        up += by * (value - y);
        across += by * by;
    }
    let slope = if across == 0.0 { 0.0 } else { up / across };
    (y - slope * x, slope)
}

/// The same step between each value and the next.
fn step(values: &[i64]) -> Option<i64> {
    let step = values.get(1)? - values[0];
    values.windows(2).all(|pair| pair[1] - pair[0] == step).then_some(step)
}

fn is_month_end(at: NaiveDateTime) -> bool {
    (at + chrono::Duration::days(1)).month() != at.month()
}

/// `serial` some months on: the last day of a month that is too short, or with `end` always.
fn months_on(serial: f64, months: i64, end: bool) -> VbaResult<Option<Variant>> {
    let at = serial_to_date_time(serial);
    let by = Months::new(u32::try_from(months.unsigned_abs()).unwrap_or(u32::MAX));
    let moved = if months < 0 { at.checked_sub_months(by) } else { at.checked_add_months(by) };
    let mut moved = moved.ok_or_else(|| failed("AutoFill method of Range class failed"))?;
    while end && !is_month_end(moved) {
        moved += chrono::Duration::days(1);
    }
    Ok(Some(Variant::Double(date_time_to_serial(moved))))
}

fn dates(serials: &[f64], kind: i32) -> Next {
    let (first, last) = (serials[0], serials[serials.len() - 1]);
    let count = serials.len() as i64;
    match kind {
        MONTHS | YEARS => {
            let months = if kind == YEARS { 12 } else { 1 };
            return Box::new(move |at| months_on(last, (at + 1 - count) * months, false));
        }
        WEEKDAYS => {
            return Box::new(move |at| {
                let mut serial = last;
                let mut left = at + 1 - count;
                while left != 0 {
                    serial += left.signum() as f64;
                    // Serial 1 is a Sunday in VBA's calendar.
                    if !matches!((serial.trunc() as i64).rem_euclid(7), 0 | 1) {
                        left -= left.signum();
                    }
                }
                Ok(Some(Variant::Double(serial)))
            });
        }
        _ => {}
    }
    if count == 1 || kind == DAYS {
        return numbers(move |at| last + at + 1.0 - count as f64);
    }
    let all: Vec<NaiveDateTime> = serials.iter().map(|s| serial_to_date_time(*s)).collect();
    let months: Vec<i64> = all.iter().map(|d| i64::from(d.year()) * 12 + i64::from(d.month0())).collect();
    let ends = all.iter().all(|d| is_month_end(*d));
    if let Some(step) = step(&months).filter(|s| *s != 0 && (ends || all.iter().all(|d| d.day() == all[0].day()))) {
        return Box::new(move |at| months_on(first, at * step, ends));
    }
    let by = serials[1] - first;
    if serials.windows(2).all(|pair| (pair[1] - pair[0] - by).abs() < 1e-9) {
        return numbers(move |at| first + by * at);
    }
    repeated()
}

/// The word of a list `by` on, in the case of `like`.
fn listed(list: usize, at: i64, like: &str) -> Variant {
    let words = LISTS[list];
    let word = words[at.rem_euclid(words.len() as i64) as usize];
    let is = |case: fn(&char) -> bool| like.chars().all(|c| case(&c));
    Variant::from(if is(|c| c.is_lowercase()) {
        word.to_lowercase()
    } else if is(|c| c.is_uppercase()) {
        word.to_uppercase()
    } else {
        word.to_string()
    })
}

/// How a run goes on. `counts`: a number by itself goes up by one.
fn next(run: &[&Kind], source: &Held, kind: i32, counts: bool) -> VbaResult<Next> {
    let serials: Vec<f64> = run.iter().filter_map(|k| if let Kind::Number(n) | Kind::Date(n) | Kind::Time(n) = k { Some(*n) } else { None }).collect();
    Ok(match run[0] {
        Kind::Date(_) => dates(&serials, kind),
        Kind::Time(_) if serials.len() == 1 => numbers(move |at| serials[0] + at / 24.0),
        Kind::Number(_) if serials.len() == 1 => {
            if counts || !matches!(kind, 0 | VALUES) {
                numbers(move |at| serials[0] + at)
            } else {
                repeated()
            }
        }
        Kind::Number(_) if kind == GROWTH => {
            if serials.iter().any(|n| *n <= 0.0) {
                return Err(failed("AutoFill method of Range class failed"));
            }
            let (from, by) = trend(&serials.iter().map(|n| n.ln()).collect::<Vec<_>>());
            numbers(move |at| (from + by * at).exp())
        }
        Kind::Number(_) | Kind::Time(_) => {
            let (from, by) = trend(&serials);
            numbers(move |at| from + by * at)
        }
        Kind::Numbered(first) => {
            let all: Vec<i64> = run.iter().filter_map(|k| if let Kind::Numbered(n) = k { Some(n.number) } else { None }).collect();
            let first = first.clone();
            match if all.len() == 1 { Some(1) } else { step(&all) } {
                Some(by) => Box::new(move |at| Ok(Some(Variant::from(first.with(first.number + by * at))))),
                None => repeated(),
            }
        }
        Kind::Listed(list, _) => {
            let words = LISTS[*list].len() as i64;
            let all: Vec<i64> = run.iter().filter_map(|k| if let Kind::Listed(_, at) = k { Some(*at as i64) } else { None }).collect();
            let steps: Vec<i64> = all.windows(2).map(|pair| (pair[1] - pair[0]).rem_euclid(words)).collect();
            let like = if let Content::Value(Variant::String(text)) = &source.content { text.to_string_lossy() } else { String::new() };
            let (list, first) = (*list, all[0]);
            match steps.first().copied() {
                Some(by) if steps.iter().any(|s| *s != by) => repeated(),
                by => Box::new(move |at| Ok(Some(listed(list, first + at * by.unwrap_or(1), &like)))),
            }
        }
        Kind::Blank | Kind::Other => repeated(),
    })
}

/// A cell filled: what it holds and its format, None for what stays.
type Filled = (Option<Content>, Option<Look>);

/// The `count` cells after each line of `lines`, or with `back` before it, nearest first.
pub(super) fn extend(lines: &[Vec<Held>], kind: i32, count: usize, back: bool) -> VbaResult<Vec<Vec<Filled>>> {
    if !(0..=GROWTH).contains(&kind) {
        return Err(failed("AutoFill method of Range class failed"));
    }
    let kinds: Vec<Vec<Kind>> = lines.iter().map(|line| line.iter().map(Kind::of).collect()).collect();
    let one_cell = lines.len() == 1 && lines[0].len() == 1;
    // A number by itself counts up when no other number is beside it.
    let counts = |line: usize, item: usize| {
        let beside = |others: &mut dyn Iterator<Item = usize>| {
            others.map(|l| &kinds[l][item]).find(|k| **k != Kind::Blank).is_some_and(|k| matches!(k, Kind::Number(_)))
        };
        !one_cell && !beside(&mut (0..line).rev()) && !beside(&mut (line + 1..lines.len()))
    };
    let mut all = Vec::with_capacity(lines.len());
    for (l, line) in lines.iter().enumerate() {
        // The run each cell is in and its place there.
        let mut runs: Vec<Vec<usize>> = Vec::new();
        for (item, this) in kinds[l].iter().enumerate().filter(|(_, k)| **k != Kind::Blank) {
            match runs.last_mut() {
                Some(run) if run.last().is_some_and(|before| kinds[l][*before].joins(this)) => run.push(item),
                _ => runs.push(vec![item]),
            }
        }
        let going = runs
            .iter()
            .map(|run| {
                let members: Vec<&Kind> = run.iter().map(|item| &kinds[l][*item]).collect();
                if kind == COPY { Ok(repeated()) } else { next(&members, &line[run[0]], kind, counts(l, run[0])) }
            })
            .collect::<VbaResult<Vec<Next>>>()?;
        let size = line.len() as i64;
        let mut filled = Vec::with_capacity(count);
        for by in 0..count as i64 {
            let at = if back { -1 - by } else { size + by };
            let (cycle, item) = (at.div_euclid(size), at.rem_euclid(size) as usize);
            let in_run = runs.iter().enumerate().find_map(|(r, run)| Some((r, run.iter().position(|i| *i == item)?)));
            let value = match in_run {
                Some((run, place)) => going[run](cycle * runs[run].len() as i64 + place as i64)?,
                None => None,
            };
            let content = value.map_or_else(|| line[item].content.clone(), Content::Value);
            let look = line[item].look;
            filled.push(((kind != FORMATS).then_some(content), (kind != VALUES).then_some(look)));
        }
        all.push(filled);
    }
    Ok(all)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_text_goes_on_by_one_of_its_numbers() {
        let next = |text: &str| Numbered::of(text).map(|n| n.with(n.number + 1));
        for (text, expected) in [
            ("1 of 3", Some("2 of 3")), ("3rd of 4", Some("4th of 4")), ("12 x", Some("13 x")), ("1 - 2", Some("2 - 2")), ("2025 Q4", Some("2026 Q4")),
            ("2025-01", Some("2025-02")), ("1of3", Some("1of4")), ("1: 2", Some("1: 3")), ("Week 1 of 5", Some("Week 1 of 6")), ("(1) 2", Some("(1) 3")),
            ("1st", Some("2nd")), ("99", Some("100")), ("12-x", None), ("Net", None),
        ] {
            assert_eq!(next(text).as_deref(), expected, "{text}");
        }
    }
}
