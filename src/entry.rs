//! What a cell holds once a macro has written a value to it: Excel reads text
//! as if it were typed (`"12"` is a number, `"5-Mar-24"` a date), and some
//! values change the cell's number format, which decides whether `.Value` then
//! gives a Date, a Currency or a Double.
//!
//! Excel reads the text a macro writes as US English, whatever the PC's region:
//! `"3/4/2024"` is 4 March and `"$5"` a currency, also in the UK.

use crate::convert::c_dbl;
use crate::dates::today;
use crate::error::{VbaError, VbaResult};
use crate::range::application_error;
use crate::text::date_time_to_serial;
use crate::variant::{Currency, Variant};
use crate::vba_string::VbaString;
use chrono::{Datelike, NaiveDate};

/// The number format of a cell, as far as writing to it and reading it back
/// needs to know it.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub(crate) enum Look {
    #[default]
    General,
    /// `0`, `0.00`, `#,##0`, `#,##0.00` or one of the user's own, which a value
    /// written to the cell doesn't change.
    Kept,
    /// One of the user's own with a date in it.
    KeptDate,
    /// Built-in formats, which another kind of value replaces.
    Percent,
    Scientific,
    Fraction,
    Date,
    Time,
    /// Excel's built-in ones with the region's currency, also set by writing a Currency or `"$5"`.
    Currency,
    /// One of the user's own with the region's currency in it, `$` to VBA.
    KeptMoney,
    /// `@`.
    Text,
}

/// Excel's built-in formats a cell of the workbook may have, as written in the file.
const DATES: &[&str] = &["mm-dd-yy", "m/d/yyyy", "dd/mm/yyyy", "d-mmm-yy", "d-mmm", "mmm-yy", "m/d/yy h:mm", "m/d/yyyy h:mm", "dd/mm/yyyy hh:mm"];
const TIMES: &[&str] = &["h:mm AM/PM", "h:mm:ss AM/PM", "h:mm", "h:mm:ss", "hh:mm", "hh:mm:ss", "mm:ss", "[h]:mm:ss", "mmss.0", "mm:ss.0"];

/// Excel's built-in formats with the region's currency, as VBA has them.
pub(crate) const MONEY: &[&str] = &[
    "$#,##0_);($#,##0)",
    "$#,##0_);[Red]($#,##0)",
    "$#,##0.00_);($#,##0.00)",
    "$#,##0.00_);[Red]($#,##0.00)",
    r#"_($* #,##0_);_($* (#,##0);_($* "-"_);_(@_)"#,
    r#"_($* #,##0.00_);_($* (#,##0.00);_($* "-"??_);_(@_)"#,
];

impl Look {
    /// Of a number format as the workbook's file has it.
    pub(crate) fn of(format: &str) -> Look {
        match format {
            "" | "General" => Look::General,
            "@" => Look::Text,
            "0%" | "0.00%" => Look::Percent,
            "0.00E+00" | "##0.0E+0" => Look::Scientific,
            "# ?/?" | "# ??/??" => Look::Fraction,
            f if DATES.contains(&f) => Look::Date,
            f if TIMES.contains(&f) => Look::Time,
            f if MONEY.contains(&f) => Look::Currency,
            f if has_date(f) => Look::KeptDate,
            f if has_currency(f) => Look::KeptMoney,
            _ => Look::Kept,
        }
    }

    /// Of one of Excel's own styles: None for one that isn't, Some(None) for one without a number
    /// format.
    pub(crate) fn of_style(name: &str) -> Option<Option<Look>> {
        let look = match name.to_lowercase().as_str() {
            "normal" => Look::General,
            "percent" => Look::Percent,
            "currency" | "currency [0]" => Look::Currency,
            "comma" | "comma [0]" => Look::Kept,
            "good" | "bad" | "neutral" | "calculation" | "check cell" | "explanatory text" | "followed hyperlink" | "hyperlink" | "input"
            | "linked cell" | "note" | "output" | "warning text" | "title" | "total" | "heading 1" | "heading 2" | "heading 3"
            | "heading 4" => return Some(None),
            other => {
                let accent = other.split_once("accent").is_some_and(|(before, number)| {
                    matches!(before, "" | "20% - " | "40% - " | "60% - ") && matches!(number, "1" | "2" | "3" | "4" | "5" | "6")
                });
                return accent.then_some(None);
            }
        };
        Some(Some(look))
    }

    pub(crate) fn is_date(self) -> bool {
        matches!(self, Look::Date | Look::KeptDate)
    }

    /// Whether `.Value` of a number in the cell is a Currency.
    pub(crate) fn is_money(self) -> bool {
        matches!(self, Look::Currency | Look::KeptMoney)
    }

    fn is_kept(self) -> bool {
        matches!(self, Look::Kept | Look::KeptDate | Look::KeptMoney | Look::Text)
    }

    /// The format once a value that brings `new` is written.
    fn given(self, new: Option<Look>) -> Look {
        match new {
            Some(new) if !self.is_kept() => new,
            _ => self,
        }
    }

    /// `value`, what the cell holds, as a Range has it: a date is a Date, and money a number with all its digits, which
    /// `.Value2` and worksheet functions get.
    pub(crate) fn held(self, value: &Variant) -> Variant {
        if self.is_money() { value.clone() } else { self.shown(value) }
    }

    /// `value`, what the cell holds, as `.Value` gives it.
    pub(crate) fn shown(self, value: &Variant) -> Variant {
        match value {
            Variant::Double(n) | Variant::Date(n) if self.is_date() => Variant::Date(*n),
            Variant::Double(n) if self.is_money() => Currency::from_f64(*n).map_or(Variant::Double(*n), Variant::Currency),
            Variant::Date(n) => Variant::Double(*n),
            other => other.clone(),
        }
    }
}

/// Whether a number format that is no date's has the region's currency in its first part.
fn has_currency(format: &str) -> bool {
    let mut chars = format.chars();
    let mut found = false;
    while let Some(c) = chars.next() {
        match c {
            '"' => drop(chars.by_ref().find(|c| *c == '"')),
            '[' => drop(chars.by_ref().find(|c| *c == ']')),
            '\\' | '_' | '*' => drop(chars.next()),
            ';' => break,
            '@' => return false,
            '$' => found = true,
            _ => {}
        }
    }
    found
}

/// Whether a number format shows a day, a month or a year, in its first part.
fn has_date(format: &str) -> bool {
    let mut chars = format.chars().peekable();
    let mut code = String::new();
    while let Some(c) = chars.next() {
        match c {
            '"' => while chars.next().is_some_and(|c| c != '"') {},
            '[' => {
                // `[h]`, `[mm]` and `[ss]` count hours, minutes and seconds past a day; the others are
                // colours, conditions and locales.
                let inside: String = chars.by_ref().take_while(|c| *c != ']').collect();
                if !inside.is_empty() && inside.chars().all(|c| matches!(c.to_ascii_lowercase(), 'h' | 'm' | 's')) {
                    code.push('h');
                }
            }
            '\\' | '_' | '*' => {
                chars.next();
            }
            ';' => break,
            c => code.push(c.to_ascii_lowercase()),
        }
    }
    if code.contains(['d', 'y']) {
        return true;
    }
    // `m` is minutes next to hours or seconds; `mmm` is always a month.
    code.contains('m') && (code.contains("mmm") || !code.contains(['h', 's']))
}

/// What is written to a cell: the value it then holds, Empty for none, and its
/// format. `value2` for `r.Value2 = x`, which writes a Date or a Currency as a
/// number.
pub(crate) fn enter(value: &Variant, look: Look, value2: bool) -> VbaResult<(Variant, Look)> {
    let number = |n: f64, new: Option<Look>| Ok((Variant::Double(n), look.given(new)));
    match value {
        Variant::Empty | Variant::Null => Ok((Variant::Empty, look)),
        Variant::Boolean(_) => Ok((value.clone(), look)),
        // CVErr of a number that is no error of a cell.
        Variant::Error(n) if !matches!(n, 2000 | 2007 | 2015 | 2023 | 2029 | 2036 | 2042 | 2045 | 2050) => Err(application_error()),
        Variant::Error(_) => Ok((value.clone(), look)),
        Variant::Date(d) if value2 => number(*d, None),
        Variant::Date(d) if !(0.0..2_958_466.0).contains(d) => Err(application_error()),
        Variant::Date(d) if look == Look::Text => Ok((Variant::from(date_text(*d)), look)),
        Variant::Date(d) => number(*d, Some(date_look(*d, look))),
        Variant::Currency(c) if value2 => number(c.to_f64(), None),
        Variant::Currency(c) => {
            // Rounded to cents, half away from zero.
            let cents = (c.0.unsigned_abs().saturating_add(50) / 100) as f64;
            let n = if c.0 < 0 { -cents / 100.0 } else { cents / 100.0 };
            if look == Look::Text {
                let text = format!("${}", grouped(cents / 100.0));
                let text = if c.0 < 0 { format!("({text})") } else { format!("{text} ") };
                return Ok((Variant::from(text), look));
            }
            number(n, Some(Look::Currency))
        }
        Variant::String(text) => {
            // A cell holds 32,767 characters.
            let text = if text.len() > 32_767 { text.slice(0, 32_767) } else { text.clone() };
            typed(&text.to_string_lossy(), look).map(|(typed, look)| (typed.unwrap_or(Variant::String(text)), look))
        }
        Variant::Byte(_) | Variant::Integer(_) | Variant::Long(_) | Variant::LongLong(_) | Variant::Single(_) | Variant::Double(_)
        | Variant::Decimal(_) => number(c_dbl(value)?, None),
        Variant::Array(_) | Variant::Record(_) | Variant::Missing => Err(VbaError::type_mismatch()),
        Variant::Object(_) => Err(application_error()),
    }
}

/// What a cell holds of an item of a `String` array: the text as it is, whatever it looks like.
pub(crate) fn given_text(text: &VbaString) -> Variant {
    if text.is_empty() {
        return Variant::Empty;
    }
    let text = if text.len() > 32_767 { text.slice(0, 32_767) } else { text.clone() };
    match text.to_string_lossy().strip_prefix('\'') {
        Some(rest) => Variant::from(rest),
        None => Variant::String(text),
    }
}

fn date_look(serial: f64, look: Look) -> Look {
    match () {
        () if (0.0..1.0).contains(&serial) => Look::Time,
        () if look.is_date() => look,
        () => Look::Date,
    }
}

/// How the formula bar shows a number, by its cell's format.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum Edits {
    Number,
    Percent,
    Date,
    Time,
}

impl Edits {
    /// Of a number format.
    pub(crate) fn of(format: &str) -> Edits {
        let mut plain = String::new();
        let mut chars = format.chars();
        while let Some(c) = chars.next() {
            match c {
                '"' => while chars.next().is_some_and(|c| c != '"') {},
                '\\' | '_' | '*' => drop(chars.next()),
                '[' => {
                    let inside: String = chars.by_ref().take_while(|c| *c != ']').collect();
                    if !inside.is_empty() && inside.chars().all(|c| matches!(c.to_ascii_lowercase(), 'h' | 'm' | 's')) {
                        plain.push('h');
                    }
                }
                ';' => break,
                c => plain.push(c.to_ascii_lowercase()),
            }
        }
        match () {
            () if plain.contains("general") => Edits::Number,
            () if has_date(format) => Edits::Date,
            () if plain.contains(['h', 's']) => Edits::Time,
            () if plain.contains('%') => Edits::Percent,
            () => Edits::Number,
        }
    }
}

/// A number as the formula bar has it, in US English: `3/5/2024  6:00:00 AM`, `12.5%`.
pub(crate) fn edits_as(n: f64, edits: Edits) -> String {
    let number = |n: f64| crate::cells::constant(&Variant::Double(n));
    match edits {
        Edits::Percent => format!("{}%", number(n * 100.0)),
        Edits::Date | Edits::Time if (0.0..2_958_466.0).contains(&n) => {
            let time = crate::text::serial_to_date_time(n).format("%-I:%M:%S %p").to_string();
            if edits == Edits::Time && n < 1.0 {
                return time;
            }
            // Excel's first day is 0 January 1900, and it has a 29 February 1900.
            let day = match n as u32 {
                60 => "2/29/1900".to_string(),
                day @ 32..=59 => format!("2/{}/1900", day - 31),
                day @ 0..=31 => format!("1/{day}/1900"),
                _ => {
                    let at = crate::text::serial_to_date_time(n);
                    format!("{}/{}/{}", at.month(), at.day(), at.year())
                }
            };
            if n.fract() == 0.0 { day } else { format!("{day}  {time}") }
        }
        _ => number(n),
    }
}

/// A date as a cell with the format Text gets it: `3/5/2024`, `3/5/2024  6:00:00 AM`.
fn date_text(serial: f64) -> String {
    let at = crate::text::serial_to_date_time(serial);
    let day = format!("{}/{}/{}", at.month(), at.day(), at.year());
    let time = at.format("%-I:%M:%S %p").to_string();
    match (serial >= 1.0, serial.fract() != 0.0) {
        (true, false) => day,
        (true, true) => format!("{day}  {time}"),
        _ => time,
    }
}

/// `1,234.50`.
pub(crate) fn grouped(n: f64) -> String {
    let text = format!("{n:.2}");
    let (whole, part) = text.split_once('.').unwrap_or((&text, "00"));
    let mut out = String::new();
    for (i, c) in whole.chars().enumerate() {
        if i > 0 && (whole.len() - i) % 3 == 0 {
            out.push(',');
        }
        out.push(c);
    }
    format!("{out}.{part}")
}

/// Text written to a cell: None when it stays the text it is.
fn typed(text: &str, look: Look) -> VbaResult<(Option<Variant>, Look)> {
    if text.is_empty() && look != Look::Text {
        return Ok((Some(Variant::Empty), look));
    }
    if let Some(rest) = text.strip_prefix('\'') {
        return Ok((Some(Variant::from(rest)), look));
    }
    if look == Look::Text {
        return Ok((None, look));
    }
    if is_formula(text) {
        return Err(VbaError::with_description(1004, "Codcel can't write a formula to a cell: a macro can put back only the formula a cell had when the workbook was saved"));
    }
    let constant = match text.to_ascii_uppercase().as_str() {
        "TRUE" => Some(Variant::Boolean(true)),
        "FALSE" => Some(Variant::Boolean(false)),
        "#NULL!" => Some(Variant::Error(2000)),
        "#DIV/0!" => Some(Variant::Error(2007)),
        "#VALUE!" => Some(Variant::Error(2015)),
        "#REF!" => Some(Variant::Error(2023)),
        "#NAME?" => Some(Variant::Error(2029)),
        "#NUM!" => Some(Variant::Error(2036)),
        "#N/A" => Some(Variant::Error(2042)),
        _ => None,
    };
    if constant.is_some() {
        return Ok((constant, look));
    }
    let read = number(text).or_else(|| date_or_time(text, look));
    Ok(match read {
        Some((n, new)) => (Some(Variant::Double(n)), look.given(new)),
        None => (None, look),
    })
}

/// Whether Excel would take the text for a formula: `=A1`, and `+A1`, `-A1` and `@A1`.
pub(crate) fn is_formula(text: &str) -> bool {
    let mut chars = text.chars();
    match chars.next() {
        Some('=') => text.len() > 1,
        Some('+' | '-' | '@') => chars.next().is_some_and(|c| c.is_ascii_alphabetic()),
        _ => false,
    }
}

/// The number a text is, typed in a cell; None for any other.
pub(crate) fn number_in(text: &str) -> Option<f64> {
    number(text).or_else(|| date_or_time(text, Look::General)).map(|(n, _)| n)
}

/// The number a text is, without a currency, as [`number`] reads it.
pub(crate) fn plain_number(text: &str) -> Option<f64> {
    number(text).filter(|_| !text.contains('$')).map(|(n, _)| n)
}

/// A number as typed, and the format it brings: `-1,234.5`, `$5`, `(5)`, `10%`, `1e3`, `1 1/2`.
fn number(text: &str) -> Option<(f64, Option<Look>)> {
    let text = text.trim_matches(' ');
    let (text, percent_after) = match text.strip_suffix('%') {
        Some(rest) => (rest.trim_end_matches(' '), true),
        None => (text, false),
    };
    let (text, bracketed) = match text.strip_prefix('(').and_then(|t| t.strip_suffix(')')) {
        Some(inner) => (inner.trim_matches(' '), true),
        None => (text, false),
    };
    // A sign, `$` and `%`, each once, in any order.
    let (mut sign, mut dollar, mut percent) = (None, false, percent_after);
    let mut rest = text;
    while let Some(c) = rest.chars().next() {
        match c {
            '+' | '-' if sign.is_none() && !bracketed => sign = Some(c),
            '$' if !dollar && !percent => dollar = true,
            '%' if !percent && !dollar => percent = true,
            _ => break,
        }
        rest = rest[1..].trim_start_matches(' ');
    }
    // `1 1/2`.
    let (rest, fraction) = match rest.split_once(' ') {
        Some((whole, part)) => {
            let (over, under) = part.trim_matches(' ').split_once('/')?;
            let digits = |t: &str| (!t.is_empty() && t.len() <= 5 && t.bytes().all(|b| b.is_ascii_digit())).then(|| t.parse::<f64>().ok()).flatten();
            let under = digits(under).filter(|n| *n != 0.0)?;
            (whole, Some(digits(over)? / under))
        }
        None => (rest, None),
    };
    let (body, exponent) = match rest.find(['e', 'E']) {
        Some(at) => (&rest[..at], Some(&rest[at + 1..])),
        None => (rest, None),
    };
    if let Some(e) = exponent {
        let digits = e.strip_prefix(['+', '-']).unwrap_or(e);
        if fraction.is_some() || digits.is_empty() || !digits.bytes().all(|b| b.is_ascii_digit()) {
            return None;
        }
    }
    let (whole, decimals) = body.split_once('.').unwrap_or((body, ""));
    let point = body.contains('.');
    if !decimals.bytes().all(|b| b.is_ascii_digit()) || (fraction.is_some() && point) || (whole.is_empty() && decimals.is_empty()) {
        return None;
    }
    let mut groups = whole.split(',');
    let first = groups.next().unwrap_or_default();
    let grouped = whole.contains(',');
    if !first.bytes().all(|b| b.is_ascii_digit()) || (grouped && (first.is_empty() || first.starts_with('0'))) {
        return None;
    }
    if !groups.all(|g| g.len() >= 3 && g.bytes().all(|b| b.is_ascii_digit())) {
        return None;
    }
    // Excel takes 15 digits.
    let mut kept = 0;
    let mut first_digits = |part: &str| -> String {
        let digit = |c: char| {
            kept += usize::from(kept > 0 || c != '0');
            if kept > 15 { '0' } else { c }
        };
        part.chars().map(digit).collect()
    };
    let whole = first_digits(&whole.replace(',', ""));
    let decimals = first_digits(decimals);
    let digits = format!("{}.{decimals}0e{}", if whole.is_empty() { "0".to_string() } else { whole }, exponent.unwrap_or("0"));
    let mut n: f64 = digits.parse().ok().filter(|n: &f64| n.is_finite())?;
    n += fraction.unwrap_or(0.0);
    if percent {
        n /= 100.0;
    }
    if bracketed || sign == Some('-') {
        n = -n;
    }
    let look = match () {
        () if exponent.is_some() => Some(Look::Scientific),
        () if fraction.is_some() => Some(Look::Fraction),
        () if percent => Some(Look::Percent),
        () if dollar => Some(Look::Currency),
        () if grouped => Some(Look::Kept),
        () => None,
    };
    Some((n, look))
}

/// Whether the text is a number as typed, also one of money.
pub(crate) fn plain_or_money(text: &str) -> bool {
    number(text).is_some()
}

/// Whether the text is a sum that `TextToColumns` calculates, such as `-5-3-26`.
pub(crate) fn is_sum(text: &str) -> bool {
    text.starts_with(['-', '+'])
        && text.bytes().any(|b| b.is_ascii_digit())
        && text.bytes().all(|b| b.is_ascii_digit() || b" .+-*/^()%".contains(&b))
        && number(text).is_none()
}

/// What a text is as a date whose parts have a given order.
#[derive(Debug, PartialEq)]
pub(crate) enum Ordered {
    /// Its serial number and the number format it brings.
    Date(f64, &'static str),
    /// None in this order: Excel reads it as if typed.
    None,
    /// One Excel parts in a way that isn't known.
    Unknown,
}

/// The date a text is with its parts in the order of `xlMDYFormat` (3), `xlDMYFormat`, `xlYMDFormat`, `xlMYDFormat`,
/// `xlDYMFormat` and `xlYDMFormat` (8).
pub(crate) fn ordered_date(text: &str, order: i32) -> Ordered {
    let text = text.trim_matches(' ');
    let order = match order {
        3 => "mdy",
        4 => "dmy",
        5 => "ymd",
        6 => "myd",
        7 => "dym",
        _ => "ydm",
    };
    if text.starts_with(['-', '+']) {
        return Ordered::None;
    }
    let short = if matches!(order, "mdy" | "myd" | "dym") { "md" } else { "dm" };
    let is_digits = |part: &str| !part.is_empty() && part.bytes().all(|b| b.is_ascii_digit());
    let mut parts: Vec<&str> = text.split(['/', '-', '.', ' ', ':']).filter(|part| !part.is_empty()).collect();
    if let [digits] = parts[..] {
        if !is_digits(digits) {
            return Ordered::None;
        }
        // Without anything between them.
        let long = |c: char| if c == 'y' { 4 } else { 2 };
        let widths: Vec<usize> = match digits.len() {
            4 => vec![2, 2],
            5 => return Ordered::Unknown,
            6 => vec![2, 2, 2],
            8 => order.chars().map(long).collect(),
            _ => return Ordered::None,
        };
        let mut rest = digits;
        parts = widths.into_iter().map(|width| { let (part, after) = rest.split_at(width); rest = after; part }).collect();
    }
    let of = |order: &str| -> Option<(f64, bool)> {
        let part = |c: char| order.find(c).map(|at| parts[at]);
        let two = |part: &str| (is_digits(part) && part.len() <= 2).then(|| part.parse::<u32>().ok()).flatten();
        let year = match part('y') {
            None => today().year(),
            Some(year) if !is_digits(year) => return None,
            Some(year) => match (year.len(), year.parse::<i32>().ok()?) {
                (1 | 2, year @ 0..=29) => 2000 + year,
                (1 | 2, year) => 1900 + year,
                (4, year) if year >= 1900 => year,
                _ => return None,
            },
        };
        let named = part('y').and_then(|_| month_named(part('m')?));
        let month = named.or_else(|| two(part('m')?))?;
        let day = NaiveDate::from_ymd_opt(year, month, two(part('d')?)?)?;
        Some((date_time_to_serial(day.and_time(chrono::NaiveTime::MIN)), named.is_some()))
    };
    match parts[..] {
        [_, _, _] => match of(order) {
            Some((day, true)) => Ordered::Date(day, "d-mmm-yy"),
            Some((day, false)) => Ordered::Date(day, "m/d/yyyy"),
            None => Ordered::None,
        },
        [a, b] if is_digits(a) && is_digits(b) => match (a.len(), b.len()) {
            (1 | 2, 1 | 2) => of(short).map_or(Ordered::None, |(day, _)| Ordered::Date(day, "d-mmm")),
            (4, 1 | 2) if order.starts_with('y') => {
                let first = a.parse().ok().filter(|year| *year >= 1900).and_then(|year| NaiveDate::from_ymd_opt(year, b.parse().ok()?, 1));
                first.map_or(Ordered::None, |day| Ordered::Date(date_time_to_serial(day.and_time(chrono::NaiveTime::MIN)), "mmm-yy"))
            }
            // Excel parts the four digits too.
            (4, 1 | 2) if order == "dym" => Ordered::Unknown,
            (1 | 2, 4) if order == "mdy" => Ordered::Unknown,
            (4, 1 | 2) | (1 | 2, 4) => Ordered::None,
            _ => Ordered::Unknown,
        },
        _ => Ordered::None,
    }
}

const MONTHS: [&str; 12] =
    ["january", "february", "march", "april", "may", "june", "july", "august", "september", "october", "november", "december"];

fn month_named(text: &str) -> Option<u32> {
    let text = text.to_ascii_lowercase();
    MONTHS.iter().position(|m| text == *m || (text.len() == 3 && m.starts_with(&text))).map(|i| i as u32 + 1)
}

/// A date, a time or both, as typed, as its serial number.
fn date_or_time(text: &str, look: Look) -> Option<(f64, Option<Look>)> {
    let text = text.trim_matches(' ');
    if !text.contains(|c: char| c.is_ascii_digit()) {
        return None;
    }
    if let Some((time, _)) = time(text) {
        return Some((time, Some(Look::Time)));
    }
    if let Some(day) = date(text) {
        return Some((day, Some(if look.is_date() { look } else { Look::Date })));
    }
    // The date first or the time first.
    text.match_indices(' ').find_map(|(at, _)| {
        let (a, b) = (text[..at].trim_end(), text[at..].trim_start());
        let ((time, long), day) = match (date(a), time(b)) {
            (Some(day), Some(time)) => (time, day),
            _ => (time(a)?, date(b)?),
        };
        // `[h]:mm` for a day of more than 24 hours.
        let new = if long { Look::Time } else if look.is_date() { look } else { Look::Date };
        Some((day + time, Some(new)))
    })
}

/// The number format Excel gives a cell for a text that is a number or a date, `look` being the kind;
/// None for one that isn't known, or follows the region.
pub(crate) fn typed_format(text: &str, look: Look) -> Option<&'static str> {
    let has_decimals = text.contains('.');
    match look {
        Look::Percent => Some(if has_decimals { "0.00%" } else { "0%" }),
        Look::Scientific => Some("0.00E+00"),
        Look::Kept if text.contains(',') && !text.contains('$') => Some(if has_decimals { "#,##0.00" } else { "#,##0" }),
        Look::Date if !text.contains(':') => {
            let parts: Vec<&str> = text.split(['/', '-', ' ', ',']).filter(|part| !part.is_empty()).collect();
            // The number after the month, or beside its name: a day, or a year when the month has no such day.
            let number = parts.iter().rev().find_map(|part| part.parse::<u32>().ok());
            let is_first = date(text).is_some_and(|serial| crate::dates::serial_date(serial).day() == 1);
            match (parts.len(), text.contains(|c: char| c.is_ascii_alphabetic())) {
                (3, true) => Some("d-mmm-yy"),
                (3, false) => Some("m/d/yyyy"),
                (2, _) => Some(if is_first && number != Some(1) { "mmm-yy" } else { "d-mmm" }),
                _ => None,
            }
        }
        _ => None,
    }
}

/// `18:30`, `6:15:30 PM`, `6 PM`, and whether it is 24 hours or more.
fn time(text: &str) -> Option<(f64, bool)> {
    let upper = text.to_ascii_uppercase();
    let (body, half) = match upper.rsplit_once(' ') {
        Some((body, "AM" | "A")) => (body.trim_end(), Some(0.0)),
        Some((body, "PM" | "P")) => (body.trim_end(), Some(12.0)),
        _ => (upper.as_str(), None),
    };
    let parts: Vec<&str> = body.split(':').map(str::trim).collect();
    if parts.len() > 3 || (parts.len() == 1 && half.is_none()) {
        return None;
    }
    let mut values = [0.0; 3];
    for (i, part) in parts.iter().enumerate() {
        let (whole, fraction) = part.split_once('.').unwrap_or((part, ""));
        let digits = |t: &str| t.bytes().all(|b| b.is_ascii_digit());
        if whole.is_empty() || whole.len() > 4 || !digits(whole) || !digits(fraction) || (part.contains('.') && i != 2) {
            return None;
        }
        values[i] = part.trim_end_matches('.').parse().ok()?;
    }
    let mut hours: f64 = values[0];
    if let Some(half) = half {
        if hours > 12.0 {
            return None;
        }
        hours = hours % 12.0 + half;
    }
    Some(((hours * 3600.0 + values[1] * 60.0 + values[2]) / 86_400.0, hours >= 24.0))
}

/// `3/5/2024`, `3-5-24`, `2024-03-05`, `3/2024`, `5-Mar-24`, `5 March 2024`,
/// `March 5, 2024`, `Mar 2024`, or without its year.
fn date(text: &str) -> Option<f64> {
    let number = |t: &str| (!t.is_empty() && t.len() <= 4 && t.bytes().all(|b| b.is_ascii_digit())).then(|| t.parse::<u32>().ok()).flatten();
    // Written with two digits or four; `30` to `99` are in the last century.
    let year = |t: &str| {
        let n = number(t)?;
        match t.len() {
            4 => Some(n as i32),
            1 | 2 => Some(if n < 30 { 2000 + n as i32 } else { 1900 + n as i32 }),
            _ => None,
        }
    };
    let this_year = || today().year();
    // `2/28` is a day of this year, and `2/30` is February 1930.
    let day_or_year = |m: u32, given: &str| {
        let day = number(given).filter(|day| given.len() <= 2 && NaiveDate::from_ymd_opt(this_year(), m, *day).is_some());
        match day {
            Some(day) => Some((this_year(), m, day)),
            None => Some((year(given)?, m, 1)),
        }
    };
    let marked = text.contains(['/', '-']);
    let parts: Vec<&str> = if marked {
        text.split(['/', '-']).map(str::trim).collect()
    } else {
        text.split(' ').filter(|p| !p.is_empty()).collect()
    };
    let (y, m, d) = match parts.as_slice() {
        // `March 5, 2024`, which is a text without the comma.
        [m, d, y] if !marked && month_named(m).is_some() => (year(y)?, month_named(m)?, number(d.strip_suffix(',')?)?),
        [d, m, y] if month_named(m).is_some() => (year(y)?, month_named(m)?, number(d)?),
        [y, m, d] if marked && y.len() == 4 => (number(y)? as i32, number(m)?, number(d)?),
        [m, d, y] if marked => (year(y)?, number(m)?, number(d)?),
        [m, d] if month_named(m).is_some() => day_or_year(month_named(m)?, d)?,
        [d, m] if month_named(m).is_some() => (this_year(), month_named(m)?, number(d)?),
        [m, d] if marked && m.len() <= 2 => day_or_year(number(m)?, d)?,
        _ => return None,
    };
    if !(1900..=9999).contains(&y) {
        return None;
    }
    // Excel has a 29 February 1900, and counts the days before it one lower than VBA.
    if (y, m, d) == (1900, 2, 29) {
        return Some(60.0);
    }
    let serial = date_time_to_serial(NaiveDate::from_ymd_opt(y, m, d)?.and_time(chrono::NaiveTime::MIN));
    Some(if serial < 61.0 { serial - 1.0 } else { serial })
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn dates_are_read_in_the_order_given() {
        // By the number of the order, 3 to 8.
        let read = |text: &str| -> Vec<i64> {
            let serial = |order| match ordered_date(text, order) {
                Ordered::Date(serial, _) => serial as i64,
                Ordered::None => 0,
                Ordered::Unknown => -1,
            };
            (3..=8).map(serial).collect()
        };
        assert_eq!(read("20260301"), [0, 0, 46082, 0, 256_786, 46025]);
        assert_eq!(read("260303"), [0, 37706, 46084, 0, 37706, 46084]);
        assert_eq!(read("5/3/26"), [46145, 46086, 38437, 37767, 0, 0]);
        assert_eq!(read("2026 3 5"), [0, 0, 46086, 0, 0, 46145]);
        assert_eq!(read("5-Mar-26"), [0, 46086, 38437, 0, 0, 0]);
        assert_eq!(read("Mar 5 2026"), [46086, 0, 0, 0, 0, 0]);
        assert_eq!(read("5//3/2026"), [46145, 46086, 0, 0, 0, 0]);
        assert_eq!(read("12526"), [-1; 6]);
        assert_eq!(read("305"), [0; 6]);
        assert_eq!(read("-3"), [0; 6]);
        assert_eq!(ordered_date("2026/5", 5), Ordered::Date(46143.0, "mmm-yy"));
        assert!(matches!(ordered_date("12:30", 3), Ordered::Date(_, "d-mmm")));
        assert_eq!(ordered_date("12:30", 4), Ordered::None);
        assert!(is_sum("-5-3-26") && !is_sum("-5") && !is_sum("5-3"));
    }

    #[test]
    fn numbers_in_the_formula_bar() {
        let of = |n: f64, format: &str| edits_as(n, Edits::of(format));
        assert_eq!(of(45_356.0, "d mmm yyyy"), "3/5/2024");
        assert_eq!(of(45_356.25, "yyyy-mm-dd"), "3/5/2024  6:00:00 AM");
        assert_eq!(of(0.5, "h:mm;@"), "12:00:00 PM");
        assert_eq!(of(0.3, "dd/mm/yyyy"), "1/0/1900  7:12:00 AM");
        assert_eq!(of(1.5, "[h]:mm"), "1/1/1900  12:00:00 PM");
        assert_eq!(of(0.125, "0%"), "12.5%");
        assert_eq!(of(1500.0, "#,##0.00"), "1500");
        assert_eq!(of(5.0, "0 \"days\""), "5");
        assert_eq!(of(5.0, "General"), "5");
    }

    #[test]
    fn number_formats() {
        for (format, look) in [
            ("General", Look::General), ("#,##0.00", Look::Kept), ("yyyy-mm-dd", Look::KeptDate), ("mm-dd-yy", Look::Date),
            ("$#,##0", Look::KeptMoney), ("0.00$", Look::KeptMoney), ("[Red]$0", Look::KeptMoney), ("$#,##0_);($#,##0)", Look::Currency),
            ("0;$0", Look::Kept), ("\\$0", Look::Kept), ("[$$-409]0", Look::Kept), ("\"a$\"0", Look::Kept), ("$ @", Look::Kept), ("$m/d", Look::KeptDate),
            ("h:mm", Look::Time), ("hh:mm.0", Look::Kept), ("[Red]0", Look::Kept), ("\"day\" 0", Look::Kept),
            ("dd mmm hh:mm", Look::KeptDate), ("[h]:mm", Look::Kept), ("[mm]:ss", Look::Kept), ("[mm]", Look::Kept), ("@", Look::Text), ("0%", Look::Percent),
        ] {
            assert_eq!(Look::of(format), look, "{format}");
        }
    }

    #[test]
    fn a_date_without_its_year_is_this_years() {
        let day = NaiveDate::from_ymd_opt(today().year(), 3, 5).unwrap_or_default().and_time(chrono::NaiveTime::MIN);
        for text in ["5 Mar", "Mar 5", "3/5", "5-Mar"] {
            assert_eq!(date(text), Some(date_time_to_serial(day)), "{text}");
        }
    }

    #[test]
    fn formulas_are_refused() {
        for text in ["=A1", "+A1", "-foo", "@A1"] {
            assert!(enter(&Variant::from(text), Look::General, false).is_err(), "{text}");
        }
        for text in ["=", "-", "+", "--5", "@"] {
            assert_eq!(enter(&Variant::from(text), Look::General, false).map(|(v, _)| v), Ok(Variant::from(text)), "{text}");
        }
    }
}
