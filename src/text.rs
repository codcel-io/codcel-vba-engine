//! Numbers and dates to text and back, as VBA does it.
//!
//! Numbers are written with `.` here; `CStr` puts in the locale's separator
//! (`convert::c_str`), `Str` doesn't. Text is read with the [`Regional`]
//! settings given, except by `Val`, which only knows `.`.

use crate::regional::{DateOrder, Regional};
use chrono::{Duration, NaiveDate, NaiveDateTime, NaiveTime, Timelike};

/// A Double as `CStr` writes it: up to 15 significant digits, in plain
/// notation unless that needs more than 15 digits before or after the point
/// (`1E+15`, `1.23456789012345E+15`, `0.000000000000001`).
pub fn double_to_text(x: f64) -> String {
    float_to_text(x, 15)
}

/// A Single as `CStr` writes it: up to 7 significant digits.
pub fn single_to_text(x: f32) -> String {
    float_to_text(f64::from(x), 7)
}

fn float_to_text(x: f64, significant: usize) -> String {
    if x == 0.0 || !x.is_finite() {
        return "0".to_string();
    }
    let (digits, exponent) = significant_digits(x.abs(), significant);
    let sign = if x < 0.0 { "-" } else { "" };
    let count = digits.len() as i32;
    let limit = significant as i32;
    if exponent >= limit || (exponent < 0 && count - 1 - exponent > limit) {
        let (first, rest) = digits.split_at(1);
        let mantissa = if rest.is_empty() { first.to_string() } else { format!("{first}.{rest}") };
        let exp_sign = if exponent < 0 { '-' } else { '+' };
        return format!("{sign}{mantissa}E{exp_sign}{:02}", exponent.abs());
    }
    if exponent < 0 {
        return format!("{sign}0.{}{digits}", "0".repeat((-exponent - 1) as usize));
    }
    let int_len = (exponent + 1) as usize;
    if digits.len() <= int_len {
        format!("{sign}{digits}{}", "0".repeat(int_len - digits.len()))
    } else {
        format!("{sign}{}.{}", &digits[..int_len], &digits[int_len..])
    }
}

/// The significant digits of `x > 0` rounded to `significant`, without
/// trailing zeros, and the decimal exponent of the first one.
fn significant_digits(x: f64, significant: usize) -> (String, i32) {
    let text = format!("{:.*e}", significant.saturating_sub(1), x);
    let (mantissa, exponent) = text.split_once('e').unwrap_or((&text, "0"));
    let exponent = exponent.parse::<i32>().unwrap_or(0);
    let digits: String = mantissa.chars().filter(char::is_ascii_digit).collect();
    let digits = digits.trim_end_matches('0');
    let digits = if digits.is_empty() { "0" } else { digits };
    (digits.to_string(), exponent)
}

/// A number as `Str` writes it: a leading space for a positive number, no
/// zero before the point (`Str(0.5)` is `" .5"`, `Str(-0.5)` is `"-.5"`).
pub fn str_number(x: f64) -> String {
    with_sign_column(&double_to_text(x))
}

/// A number's text as `Str` gives it: see [`str_number`].
pub(crate) fn with_sign_column(text: &str) -> String {
    let (sign, body) = match text.strip_prefix('-') {
        Some(body) => ("-", body),
        None => (" ", text),
    };
    let body = body.strip_prefix("0.").map_or_else(|| body.to_string(), |rest| format!(".{rest}"));
    format!("{sign}{body}")
}

/// A string as a number, the way `CDbl` and implicit conversion read it:
/// surrounding spaces, a sign, the locale's currency symbol, thousands separators, `(5)` for -5, an
/// exponent (`1e3`, `1D2`), `&H`/`&O` literals. None when it isn't a number
/// (error 13 to the caller). The separators are the locale's: `"1,5"` is 1.5
/// in German and 15 in English.
pub fn parse_number(text: &str, regional: &Regional) -> Option<f64> {
    number_text(text, regional)?.parse().ok()
}

/// The number [`parse_number`] reads, as `-1234.5e6`: every digit, which a
/// Decimal can keep.
pub(crate) fn number_text(text: &str, regional: &Regional) -> Option<String> {
    let t = text.trim_matches(|c: char| c == ' ' || c == '\t');
    if t.is_empty() {
        return None;
    }
    if let Some(inner) = t.strip_prefix('(').and_then(|r| r.strip_suffix(')')) {
        if inner.contains(['-', '+', '(']) {
            return None;
        }
        return number_text(inner, regional).map(|x| x.strip_prefix('-').map_or_else(|| format!("-{x}"), str::to_string));
    }
    if let Some(value) = parse_radix(t, true) {
        return value.map(|x| x.to_string());
    }
    // A sign and the currency symbol, each once, before the number or after it.
    let (mut sign, mut symbol) = (None, false);
    let body = strip_marks(t, &mut sign, &mut symbol, regional);
    let mut clean = String::new();
    let mut seen_digit = false;
    let mut seen_point = false;
    let mut chars = body.chars().peekable();
    while let Some(&c) = chars.peek() {
        if c.is_ascii_digit() {
            seen_digit = true;
            clean.push(c);
        } else if !seen_point && regional.decimal.starts_with(c) {
            seen_point = true;
            clean.push('.');
        } else if !seen_digit || !(is_group(c, &regional.group) || is_group(c, &regional.currency_group)) {
            // After the decimal separator too: "1.234,5" is 1.2345 in English.
            break;
        }
        chars.next();
    }
    if !seen_digit {
        return None;
    }
    if let Some(&c) = chars.peek() {
        if matches!(c, 'e' | 'E' | 'd' | 'D') {
            chars.next();
            let mut exponent = String::new();
            if let Some(&s) = chars.peek() {
                if s == '+' || s == '-' {
                    exponent.push(s);
                    chars.next();
                }
            }
            while let Some(&d) = chars.peek() {
                if !d.is_ascii_digit() {
                    break;
                }
                exponent.push(d);
                chars.next();
            }
            if !exponent.chars().any(|c| c.is_ascii_digit()) {
                return None;
            }
            clean.push('e');
            clean.push_str(&exponent);
        }
    }
    let after: String = chars.collect();
    if !strip_marks(&after, &mut sign, &mut symbol, regional).is_empty() {
        return None;
    }
    Some(if sign == Some('-') { format!("-{clean}") } else { clean })
}

/// `text` without the spaces, the sign and the currency symbol it starts with.
fn strip_marks<'a>(text: &'a str, sign: &mut Option<char>, symbol: &mut bool, regional: &Regional) -> &'a str {
    let mut text = text;
    loop {
        text = text.trim_start_matches([' ', '\u{a0}']);
        if let (None, Some(c @ ('-' | '+'))) = (*sign, text.chars().next()) {
            *sign = Some(c);
            text = &text[1..];
        } else if let (false, Some(rest)) = (*symbol || regional.currency_symbol.is_empty(), text.strip_prefix(regional.currency_symbol.as_str())) {
            *symbol = true;
            text = rest;
        } else {
            return text;
        }
    }
}

/// Whether `c` is the thousands separator `group`: any space for a space
/// (French writes a no-break one), either apostrophe for the Swiss one.
fn is_group(c: char, group: &str) -> bool {
    let same = |c: char| match c {
        '\u{a0}' | '\u{202f}' => ' ',
        '\u{2019}' => '\'',
        other => other,
    };
    group.chars().next().is_some_and(|g| same(g) == same(c))
}

/// `&H…` / `&O…`: up to 16 bits read as an Integer (`&HFFFF` is -1), up to
/// 32 bits as a Long. `whole` requires the literal to be all of `t`.
/// Outer None: not a radix literal; inner None: a bad one.
fn parse_radix(t: &str, whole: bool) -> Option<Option<f64>> {
    let bytes = t.as_bytes();
    if bytes.len() < 2 || bytes[0] != b'&' {
        return None;
    }
    let radix = match bytes[1] {
        b'H' | b'h' => 16,
        b'O' | b'o' => 8,
        _ => return None,
    };
    let digits: String = t[2..].chars().take_while(|c| c.is_digit(radix)).collect();
    if digits.is_empty() || (whole && digits.len() != t.len() - 2) {
        return Some(None);
    }
    let Ok(value) = u64::from_str_radix(&digits, radix) else { return Some(None) };
    let value = if value <= 0xFFFF {
        f64::from(value as u16 as i16)
    } else if value <= 0xFFFF_FFFF {
        f64::from(value as u32 as i32)
    } else {
        return Some(None);
    };
    Some(Some(value))
}

/// `Val(text)`: the number at the start of the text, ignoring spaces
/// anywhere; 0 when there is none. Only `.` is a decimal point.
pub fn val(text: &str) -> f64 {
    let t: String = text.chars().filter(|c| !matches!(c, ' ' | '\t' | '\n' | '\r')).collect();
    if let Some(value) = parse_radix(&t, false) {
        return value.unwrap_or(0.0);
    }
    let mut end = 0;
    let bytes = t.as_bytes();
    let mut longest = 0;
    if matches!(bytes.first(), Some(b'+' | b'-')) {
        end = 1;
    }
    let mut digits = false;
    while end < bytes.len() && bytes[end].is_ascii_digit() {
        end += 1;
        digits = true;
    }
    if end < bytes.len() && bytes[end] == b'.' {
        end += 1;
        while end < bytes.len() && bytes[end].is_ascii_digit() {
            end += 1;
            digits = true;
        }
    }
    if digits {
        longest = end;
        if end < bytes.len() && matches!(bytes[end], b'e' | b'E' | b'd' | b'D') {
            let mut e = end + 1;
            if e < bytes.len() && matches!(bytes[e], b'+' | b'-') {
                e += 1;
            }
            let start = e;
            while e < bytes.len() && bytes[e].is_ascii_digit() {
                e += 1;
            }
            if e > start {
                longest = e;
            }
        }
    }
    if longest == 0 {
        return 0.0;
    }
    let number = t[..longest].replace(['d', 'D'], "e");
    number.parse().unwrap_or(0.0)
}

fn epoch() -> NaiveDateTime {
    NaiveDate::from_ymd_opt(1899, 12, 30).unwrap_or_default().and_time(NaiveTime::MIN)
}

/// The date and time of a VBA serial. A negative serial counts days back
/// from 1899-12-30 and its fraction is still the time forward from midnight
/// (-1.25 is 1899-12-29 06:00).
pub fn serial_to_date_time(serial: f64) -> NaiveDateTime {
    let days = serial.trunc();
    let seconds = ((serial - days).abs() * 86_400.0).round() as i64;
    epoch() + Duration::days(days as i64) + Duration::seconds(seconds)
}

/// The VBA serial of a date and time.
pub fn date_time_to_serial(at: NaiveDateTime) -> f64 {
    let days = (at.date() - epoch().date()).num_days() as f64;
    let time = f64::from(at.time().num_seconds_from_midnight()) / 86_400.0;
    if days < 0.0 && time > 0.0 {
        days - time
    } else {
        days + time
    }
}

/// A piece of a date or time in text.
#[derive(Debug, Clone, PartialEq)]
enum Token {
    /// Its value and how many digits it is written with.
    Number(u32, usize),
    /// In lower case.
    Word(String),
    Mark(char),
    Space,
}

fn tokens(text: &str) -> Option<Vec<Token>> {
    let mut out = Vec::new();
    let mut chars = text.chars().filter(|c| !matches!(c, '\u{200e}' | '\u{200f}')).peekable();
    while let Some(&c) = chars.peek() {
        if c.is_ascii_digit() {
            let mut digits = String::new();
            while let Some(d) = chars.next_if(char::is_ascii_digit) {
                digits.push(d);
            }
            out.push(Token::Number(digits.parse().ok()?, digits.len()));
        } else if c.is_alphabetic() {
            let mut word = String::new();
            // Some scripts' names hold combining marks.
            while let Some(l) = chars.next_if(|c| !c.is_ascii_digit() && !c.is_whitespace() && !c.is_ascii_punctuation()) {
                word.extend(l.to_lowercase());
            }
            out.push(Token::Word(word));
        } else {
            chars.next();
            out.push(if c.is_whitespace() { Token::Space } else { Token::Mark(c) });
        }
    }
    Some(out)
}

/// Text as a date for `CDate` and implicit conversion: a date or time (see
/// [`parse_date_only`]) or a number. None when it is neither (error 13).
pub fn parse_date(text: &str, regional: &Regional) -> Option<f64> {
    // Before numbers: "15.01.2024" is also a German number with separators,
    // and VBA reads "1.5" as five past one.
    parse_date_only(text, regional).or_else(|| parse_number(text.trim(), regional))
}

/// Text that is a date in the locale's order (`15/01/2024`, `15.1.24`,
/// `15 January 2024`, `15 Jan`) or ISO (`2024-01-15`), a time (`12:30`,
/// `6 PM`), or both. A date that can't be in the locale's order is read with
/// day and month the other way round, as VBA does.
pub fn parse_date_only(text: &str, regional: &Regional) -> Option<f64> {
    let t = text.trim();
    tokens(t).and_then(|tokens| date_and_time(&tokens, regional)).or_else(|| long_date(t, regional))
}

/// Text that is exactly the locale's long date. Its words differ too much to
/// read one by one (`2024年1月15日`, `dilluns, 15 de gener del 2024`), so this
/// writes the dates its numbers allow and compares.
fn long_date(text: &str, regional: &Regional) -> Option<f64> {
    if !text.chars().any(char::is_alphabetic) {
        return None;
    }
    let numbers: Vec<&str> = text.split(|c: char| !c.is_ascii_digit()).filter(|n| !n.is_empty()).collect();
    if !(2..=3).contains(&numbers.len()) {
        return None;
    }
    let year: i32 = numbers.iter().find(|n| n.len() == 4)?.parse().ok()?;
    // The day is one of the others; in some languages the month is a number too.
    let days = numbers.iter().filter(|n| n.len() <= 2).filter_map(|n| n.parse::<u32>().ok());
    days.flat_map(|day| (1..=12).filter_map(move |month| NaiveDate::from_ymd_opt(year, month, day)))
        .map(|date| date_time_to_serial(date.and_time(NaiveTime::MIN)))
        .find(|serial| crate::format::long_date(*serial, regional).to_lowercase() == text.to_lowercase())
}

fn date_and_time(tokens: &[Token], regional: &Regional) -> Option<f64> {
    let seconds = |t: NaiveTime| f64::from(t.num_seconds_from_midnight()) / 86_400.0;
    let Some((date, used)) = date_at_start(tokens, regional) else {
        if let Some(at) = time(tokens, regional) {
            return Some(seconds(at));
        }
        // The time first: `5pm 1/2/2020`.
        let spaces = tokens.iter().enumerate().filter(|(_, t)| matches!(t, Token::Space));
        return spaces.map(|(i, _)| tokens.split_at(i)).find_map(|(first, rest)| {
            let at = time(first, regional)?;
            let (date, used) = date_at_start(rest, regional)?;
            (used == rest.len()).then(|| date_time_to_serial(date.and_time(at)))
        });
    };
    let mut rest = &tokens[used..];
    while let Some((first, after)) = rest.split_first() {
        let ignored = match first {
            Token::Space | Token::Mark('.') => true,
            Token::Mark(',') => !after.is_empty(),
            // Bulgarian's `г.` after the year, Hungarian's day name at the end.
            Token::Word(w) => w == "г" || day_name(w, regional),
            Token::Mark(_) | Token::Number(..) => false,
        };
        if !ignored {
            break;
        }
        rest = after;
    }
    let time = if rest.is_empty() { NaiveTime::MIN } else { time(rest, regional)? };
    Some(date_time_to_serial(date.and_time(time)))
}

/// The date `tokens` start with, and how many of them it takes.
fn date_at_start(tokens: &[Token], regional: &Regional) -> Option<(NaiveDate, usize)> {
    let mut numbers: Vec<(u32, usize)> = Vec::new();
    // The month's name, and how many numbers came before it.
    let mut month: Option<(u32, usize)> = None;
    // A mark after the last part, which another part must follow.
    let mut mark = false;
    let mut dots = false;
    let mut used = 0;
    let has_words = tokens.iter().any(|t| matches!(t, Token::Word(_)));
    for (i, token) in tokens.iter().enumerate() {
        match token {
            Token::Number(n, digits) => {
                if starts_time(&tokens[i + 1..]) {
                    break;
                }
                // "31Jan" isn't a date.
                if i > 0 && matches!(tokens[i - 1], Token::Word(_)) {
                    return None;
                }
                numbers.push((*n, *digits));
                mark = false;
            }
            Token::Word(w) => {
                if i > 0 && matches!(tokens[i - 1], Token::Number(..)) {
                    return None;
                }
                match month_number(w, regional) {
                    Some(m) if month.is_none() => {
                        month = Some((m, numbers.len()));
                        mark = false;
                    }
                    _ if day_name(w, regional) => {}
                    _ => return None,
                }
            }
            Token::Mark(c) => {
                // "1,5" is a date everywhere, even where the comma is the decimal separator.
                let allowed = matches!(c, '/' | '-' | ',') || regional.date_separator.contains(*c);
                // `Friday, January 5, 2024`. (`15. Januar 2024` only where dates have dots.)
                let in_words = matches!(c, ',' | '-') && has_words;
                if numbers.is_empty() && month.is_none() && !in_words || !(allowed || in_words) {
                    return None;
                }
                dots |= *c == '.';
                mark = true;
            }
            Token::Space => {}
        }
        used = i + 1;
        if numbers.len() + usize::from(month.is_some()) == 3 {
            break;
        }
    }
    if mark {
        return None;
    }
    let ymd = |y: (u32, usize), m: u32, d: u32| NaiveDate::from_ymd_opt(full_year(y), m, d);
    let this_year = |m: u32, d: u32| NaiveDate::from_ymd_opt(chrono::Datelike::year(&crate::dates::today()), m, d);
    // Where a time is written with dots too, `10.11.12` is a time: VBA writes
    // a date's year in full.
    let time_like = |parts: &[(u32, usize)]| dots && regional.time_separator == "." && parts.iter().all(|p| p.1 <= 2);
    let date = match (month, numbers.as_slice()) {
        (Some((m, _)), &[a]) => {
            let year = || ymd(a, m, 1);
            if a.1 > 2 || a.0 > 31 { year()? } else { this_year(m, a.0).or_else(year)? }
        }
        (Some((m, before)), &[a, b]) => {
            // `2024 January 15`, else the day is first; where dates start with
            // the year, `05-Jan-24` is in 2005.
            let year_first = before == 1 && regional.date_order == DateOrder::YearMonthDay && b.1 <= 2;
            let (day, year) = if a.1 > 2 && before > 0 || year_first { (b, a) } else { (a, b) };
            ymd(year, m, day.0).or_else(|| ymd(day, m, year.0))?
        }
        (None, parts @ &[a, b]) if !time_like(parts) => {
            if a.1 > 2 {
                ymd(a, b.0, 1)?
            } else if b.1 > 2 {
                ymd(b, a.0, 1)?
            } else {
                // Day and month of this year in either order, else a month and a year.
                let (m, d) = if regional.date_order == DateOrder::DayMonthYear { (b, a) } else { (a, b) };
                let day = this_year(m.0, d.0).or_else(|| this_year(d.0, m.0));
                day.or_else(|| ymd(b, a.0, 1)).or_else(|| ymd(a, b.0, 1))?
            }
        }
        (None, parts @ &[a, b, c]) if !time_like(parts) => {
            if a.1 > 2 {
                ymd(a, b.0, c.0)?
            } else {
                let (year, month, day) = match regional.date_order {
                    DateOrder::YearMonthDay if c.1 <= 2 => (a, b, c),
                    // Where dates start with the year, one that ends with it has the month first.
                    DateOrder::MonthDayYear | DateOrder::YearMonthDay => (c, a, b),
                    DateOrder::DayMonthYear => (c, b, a),
                };
                let swapped = ymd(year, month.0, day.0).or_else(|| ymd(year, day.0, month.0));
                swapped.or_else(|| ymd(a, b.0, c.0)).or_else(|| ymd(c, a.0, b.0))?
            }
        }
        _ => return None,
    };
    ((100..=9999).contains(&chrono::Datelike::year(&date))).then_some((date, used))
}

/// Whether a number before `rest` is an hour: `10:00`, `6 pm`.
fn starts_time(rest: &[Token]) -> bool {
    let mut rest = rest.iter().filter(|t| !matches!(t, Token::Space));
    match rest.next() {
        Some(Token::Mark(c)) => *c == ':',
        // Not the date's last number before `PM6:05`, as in Hong Kong.
        Some(Token::Word(w)) => {
            matches!(w.as_str(), "am" | "pm" | "a" | "p" | "h") && !matches!((w.as_str(), rest.next()), ("am" | "pm", Some(Token::Number(..))))
        }
        _ => false,
    }
}

/// A year below 100 is 1950 to 2049 (Excel: "1/1/49" is in 2049, and so is "1/1/0049").
fn full_year((year, _): (u32, usize)) -> i32 {
    let century = match year {
        0..=49 => 2000,
        50..=99 => 1900,
        _ => 0,
    };
    i32::try_from(year).map_or(i32::MAX, |y| y.saturating_add(century))
}

/// The month a word names, in full or cut to three letters or more, in the
/// locale's language only: VBA in German doesn't read "5 January 2024".
fn month_number(word: &str, regional: &Regional) -> Option<u32> {
    let local: Vec<String> = regional.month_names.iter().map(|m| m.to_lowercase()).collect();
    let cut = |name: &String| word.chars().count() >= 3 && name.starts_with(word);
    let found = local.iter().position(|name| name == word).or_else(|| local.iter().position(cut))?;
    u32::try_from(found + 1).ok()
}

/// A day's name, where the locale's long date has one. (In the UK's it hasn't,
/// and VBA there doesn't take "Friday 31 January 2020" for a date.)
fn day_name(word: &str, regional: &Regional) -> bool {
    if !regional.long_date.contains("ddd") {
        return false;
    }
    // "segunda-feira" is two words here.
    let in_name = |name: &String| name.to_lowercase().split('-').any(|part| part == word || word.chars().count() >= 3 && part.starts_with(word));
    regional.day_names.iter().any(in_name)
}

/// A time that is all of `tokens`: `18:05`, `6:05:00 PM`, `6 PM`.
fn time(tokens: &[Token], regional: &Regional) -> Option<NaiveTime> {
    let mut numbers: Vec<u32> = Vec::new();
    let mut separated = true;
    let mut pm = None;
    // Where a dot isn't in dates, `10.30` is a time.
    let dots = regional.time_separator.contains('.') || !regional.date_separator.contains('.');
    for token in tokens {
        match token {
            Token::Number(n, _) if separated && numbers.len() < 3 => {
                numbers.push(*n);
                separated = false;
            }
            Token::Number(..) => return None,
            Token::Word(w) => match w.as_str() {
                "am" | "a" if pm.is_none() => pm = Some(false),
                "pm" | "p" if pm.is_none() => pm = Some(true),
                // Canadian French's `18 h 05 min 00 s`.
                "h" | "min" | "s" if !separated => separated = true,
                _ => return None,
            },
            Token::Mark(c) if !separated && (*c == ':' || *c == '.' && dots || regional.time_separator.contains(*c)) => separated = true,
            Token::Mark(_) => return None,
            Token::Space => {}
        }
    }
    let (&hour, rest) = numbers.split_first()?;
    if rest.is_empty() && pm.is_none() || separated && !matches!(tokens.last(), Some(Token::Word(_))) {
        return None;
    }
    let hour = match pm {
        None => hour,
        Some(_) if !(1..=12).contains(&hour) => return None,
        Some(pm) => hour % 12 + if pm { 12 } else { 0 },
    };
    NaiveTime::from_hms_opt(hour, rest.first().copied().unwrap_or(0), rest.get(1).copied().unwrap_or(0))
}

#[cfg(test)]
mod tests {
    use super::*;
    use codcel_calculation_engine::value_format::ValueFormat;

    fn locale(tag: &str) -> Regional {
        Regional::of(&ValueFormat::from_language(tag))
    }

    fn parse_number(text: &str) -> Option<f64> {
        super::parse_number(text, &locale("en"))
    }

    #[test]
    fn doubles_as_cstr_writes_them() {
        assert_eq!(double_to_text(1.0), "1");
        assert_eq!(double_to_text(-0.5), "-0.5");
        assert_eq!(double_to_text(0.1 + 0.2), "0.3");
        assert_eq!(double_to_text(1e300), "1E+300");
        assert_eq!(double_to_text(123456789012345.0), "123456789012345");
        assert_eq!(double_to_text(1234567890123450.0), "1.23456789012345E+15");
        assert_eq!(double_to_text(1e15), "1E+15");
        assert_eq!(double_to_text(0.00001), "0.00001");
        assert_eq!(double_to_text(1e-15), "0.000000000000001");
        assert_eq!(double_to_text(2147483648.0), "2147483648");
        assert_eq!(double_to_text(1.5), "1.5");
    }

    #[test]
    fn str_has_a_sign_column_and_no_leading_zero() {
        assert_eq!(str_number(5.0), " 5");
        assert_eq!(str_number(-5.0), "-5");
        assert_eq!(str_number(0.5), " .5");
        assert_eq!(str_number(-0.5), "-.5");
        assert_eq!(str_number(0.0), " 0");
    }

    #[test]
    fn numbers_in_text() {
        assert_eq!(parse_number(" 12 "), Some(12.0));
        assert_eq!(parse_number("1e3"), Some(1000.0));
        assert_eq!(parse_number("&H10"), Some(16.0));
        assert_eq!(parse_number("(5)"), Some(-5.0));
        assert_eq!(parse_number("1,000.5"), Some(1000.5));
        assert_eq!(parse_number("12abc"), None);
        assert_eq!(parse_number(""), None);
        assert_eq!(parse_number("   "), None);
        assert_eq!(parse_number("."), None);
    }

    #[test]
    fn val_reads_a_prefix() {
        assert_eq!(val("12abc"), 12.0);
        assert_eq!(val("  1 2 3"), 123.0);
        assert_eq!(val("&HFFFF"), -1.0);
        assert_eq!(val("&O17"), 15.0);
        assert_eq!(val("1d2"), 100.0);
        assert_eq!(val("1,5"), 1.0);
        assert_eq!(val("1.2.3"), 1.2);
        assert_eq!(val(".5"), 0.5);
        assert_eq!(val("abc"), 0.0);
        assert_eq!(val("True"), 0.0);
    }

    #[test]
    fn numbers_in_the_locales_text() {
        let n = |tag: &str, text: &str| super::parse_number(text, &locale(tag));
        assert_eq!(n("de-DE", "1,5"), Some(1.5));
        assert_eq!(n("de-DE", "1.234,5"), Some(1234.5));
        assert_eq!(n("de-DE", "1.5"), Some(15.0));
        assert_eq!(n("en-GB", "1,5"), Some(15.0));
        assert_eq!((n("en-GB", "1.234,5"), n("de-DE", "1,234.5")), (Some(1.2345), Some(1.2345)));
        for space in [' ', '\u{a0}', '\u{202f}'] {
            assert_eq!(n("fr-FR", &format!("1{space}234,5")), Some(1234.5));
        }
        assert_eq!(n("de-CH", "1'234.5"), Some(1234.5));
        assert_eq!(n("de-CH", "1\u{2019}234.5"), Some(1234.5));
        assert_eq!(n("de-DE", "1,2,3"), None);
        assert_eq!([n("en-GB", "-£1,234.50"), n("en-GB", "5 £"), n("de-DE", "1,50 €")], [Some(-1234.5), Some(5.0), Some(1.5)]);
        assert_eq!([n("en-GB", "$5"), n("en-GB", "£"), n("en-GB", "(-5)"), n("en-GB", "-5-")], [None; 4]);
    }

    #[test]
    fn dates() {
        let d = |tag: &str, text: &str| parse_date(text, &locale(tag));
        let jan_5 = Some(45296.0);
        let jan_15 = Some(45306.0);
        for tag in ["en-US", "en-GB", "de-DE", "fr-FR", "sv-SE", "fi-FI"] {
            assert_eq!(d(tag, "2024-01-15"), jan_15, "{tag}");
            assert_eq!(d(tag, "2024-01-15 12:00"), Some(45306.5), "{tag}");
            assert_eq!(d(tag, "2024-01-15T12:00:00"), None, "{tag}");
            assert_eq!(d(tag, "12:00"), Some(0.5), "{tag}");
            assert_eq!(d(tag, "6:00 PM"), Some(0.75), "{tag}");
            let english = if tag.starts_with("en") { jan_5 } else { None };
            assert_eq!(d(tag, "5 January 2024"), english, "{tag}");
            assert_eq!(d(tag, "45296"), jan_5, "{tag}");
            for bad in ["abc", "", "32/13/2024", "12:", "25:00", "2024-02-30", "13:00 PM", "1/", "13/2024"] {
                assert_eq!(d(tag, bad), None, "{tag} {bad}");
            }
        }
        assert_eq!(d("en-US", "01/05/2024"), jan_5);
        assert_eq!(d("en-GB", "05/01/2024"), jan_5);
        assert_eq!(d("en-GB", "5/1/24"), jan_5);
        assert_eq!(d("en-GB", "1/1/30"), Some(47484.0));
        assert_eq!(d("de-DE", "05.01.2024"), jan_5);
        assert_eq!(d("de-DE", "05.01.2024 18:00:00"), Some(45296.75));
        assert_eq!(d("de-DE", "Freitag, 5. Januar 2024"), jan_5);
        assert_eq!(d("pt-PT", "sexta-feira, 5 de janeiro de 2024"), jan_5);
        assert_eq!(d("en-US", "Friday, January 5, 2024"), jan_5);
        assert_eq!(d("en-GB", "05-Jan-24"), jan_5);
        // Only possible the other way round.
        assert_eq!(d("en-US", "15/01/2024"), jan_15);
        assert_eq!(d("en-GB", "01/15/2024"), jan_15);
        assert_eq!(d("en-US", "1 5 2024"), jan_5);
        // A comma is between a date's parts in every locale.
        assert_eq!((d("de-DE", "1,5"), d("en-GB", "1,234")), (d("en-GB", "1/5"), Some(-608492.0)));
        assert_eq!([d("en-GB", "5. Januar 2024"), d("pt-PT", "5 de janeiro de 2024")], [None; 2]);
        assert_eq!(d("de-DE", "1.234.567"), Some(1234567.0));
        // A time.
        assert_eq!(d("en-US", "10.30"), Some(0.4375));
        // Finnish writes both with dots.
        assert_eq!(d("fi-FI", "5.1.2024 18.00.00"), Some(45296.75));
        assert_eq!(d("fi-FI", "12.00.00"), Some(0.5));
        assert_eq!(date_time_to_serial(serial_to_date_time(-1.25)), -1.25);
        assert_eq!(d("en-GB", "29/12/1899 06:00:00"), Some(-1.25));
    }
}
