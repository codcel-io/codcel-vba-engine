//! `Format(value[, format[, firstDayOfWeek[, firstWeekOfYear]]])`,
//! `FormatNumber`, `FormatCurrency`, `FormatPercent` and `FormatDateTime`.
//!
//! VBA's format language, not Excel's `TEXT`: `n`/`nn` are minutes, `@ & < >
//! !` format text, `ttttt` is the time. A `Format` pattern is written the same
//! in every locale: `.` and `,` stand for the decimal point and thousands
//! separator, `/` and `:` for the date and time separators, and the result has
//! the locale's (`Format(1234.5, "#,##0.00")` is `1.234,50` in German). So do
//! the named formats ("Short Date", "Currency", ...), the four `Format…`
//! functions and month and day names ([`crate::regional`]).
//!
//! Numbers are rounded half away from zero on their 15-significant-digit
//! decimal form, as VBA does (`Format(2.5, "0")` is "3", unlike `Round`).

use crate::convert::{c_date, c_lng, c_str, number, text_number};
use crate::dates::{first_day_of_week, first_week_of_year, week_of_year, FirstWeek};
use crate::error::{VbaError, VbaResult};
use crate::regional::{Locales, Regional};
use crate::text::{double_to_text, parse_date, serial_to_date_time};
use crate::variant::Variant;
use crate::vba_string::VbaString;
use chrono::{Datelike, Timelike};

/// The week settings of `Format`'s `w` and `ww`.
#[derive(Clone, Copy)]
struct Weeks {
    first_day: u32,
    first_week: FirstWeek,
}

const DEFAULT_WEEKS: Weeks = Weeks {
    first_day: 1,
    first_week: FirstWeek::Jan1,
};

/// `Format(value[, format])` as a String Variant (Null for Null without a
/// format section for it).
pub fn format(value: &Variant, format_text: Option<&Variant>) -> VbaResult<Variant> {
    format_weeks(value, format_text, None, None)
}

/// `Format(value, format, firstDayOfWeek[, firstWeekOfYear])`: the week
/// settings change what `w` and `ww` give. Error 5 for a first day outside
/// 0-7 or a first week outside 0-3; error 13 for a left-out `Optional`
/// Variant passed on as either.
pub fn format_weeks(
    value: &Variant,
    format_text: Option<&Variant>,
    first_day: Option<&Variant>,
    first_week: Option<&Variant>,
) -> VbaResult<Variant> {
    let weeks = Weeks {
        first_day: first_day_of_week(passed(first_day)?)?,
        first_week: first_week_of_year(passed(first_week)?)?,
    };
    let value = value.default_value();
    let fmt = match format_text.filter(|v| !matches!(v, Variant::Missing)) {
        None => String::new(),
        Some(f) => c_str(f)?.to_string_lossy(),
    };
    if matches!(
        value,
        Variant::Error(_) | Variant::Missing | Variant::Array(_) | Variant::Object(_)
    ) {
        return Err(value.not_a_value());
    }
    format_value(&value, &fmt, weeks).map(Variant::String)
}

fn format_value(value: &Variant, fmt: &str, weeks: Weeks) -> VbaResult<VbaString> {
    let locales = Locales::current();
    let pattern = named(fmt, &locales.vba);
    let pattern = pattern.as_deref().unwrap_or(fmt);
    if pattern.is_empty() {
        return match value {
            Variant::Empty | Variant::Null => Ok(VbaString::new()),
            other => c_str(other),
        };
    }
    match value {
        Variant::Null => {
            let section = split_sections(pattern).get(3).map(|s| literal_only(s));
            return Ok(VbaString::from(section.unwrap_or_default()));
        }
        Variant::Empty => return Ok(VbaString::new()),
        _ => {}
    }
    let kind = classify(pattern);
    let as_number = match value {
        Variant::String(s) if kind == Kind::Date => parse_date(&s.to_string_lossy(), &locales.vba),
        Variant::String(s) => text_number(s),
        Variant::Boolean(_) if kind == Kind::Text => None,
        // A Single is first read as its 7-significant-digit decimal form, so
        // `Format(0.0863523483!, "0.0000000")` is "0.0863524" (VBA's `Rnd`).
        Variant::Single(x) => format!("{:.6e}", f64::from(*x)).parse().ok(),
        other => Some(number(other, false)?),
    };
    let number = match (kind, as_number) {
        (Kind::Date | Kind::Number, Some(x)) => x,
        _ => {
            let text = c_str(value)?;
            let sections = split_sections(pattern);
            let own = VbaString::from(format_text(&text.to_string_lossy(), &sections));
            return Ok(own.shown_as(&format_text(&text.to_shown_string(), &sections)));
        }
    };
    let exact = exact_text(value);
    Ok(locales.text(|regional| {
        // "Short Date" and the like are another pattern in each locale.
        let named = named(fmt, regional);
        let currency = named.as_deref() == Some("\u{a4}");
        let sections = split_sections(named.as_deref().unwrap_or(fmt));
        match kind {
            Kind::Date => format_date(number, sections.first().copied().unwrap_or(""), regional, weeks),
            _ if currency => currency_text(&regional.localise_number(&plain_number(number, exact.as_deref(), 2, true, true)), number, false, regional),
            _ => format_number(number, exact.as_deref(), &sections, &regional.decimal, &regional.group),
        }
    }))
}

/// A named format's pattern; the regional ones from `regional` ("Currency"
/// is marked with `¤` and written by [`currency_text`]).
fn named(fmt: &str, regional: &Regional) -> Option<String> {
    Some(
        match fmt.to_ascii_lowercase().as_str() {
            "general number" => "",
            "currency" => "\u{a4}",
            "fixed" => "0.00",
            "standard" => "#,##0.00",
            "percent" => "0.00%",
            "scientific" => "0.00E+00",
            "yes/no" => "\"Yes\";\"Yes\";\"No\"",
            "true/false" => "\"True\";\"True\";\"False\"",
            "on/off" => "\"On\";\"On\";\"Off\"",
            "general date" => "c",
            "long date" => return Some(regional.long_date.clone()),
            "medium date" => "dd-mmm-yy",
            "short date" => return Some(regional.short_date.clone()),
            "long time" => return Some(regional.long_time.clone()),
            "medium time" => "hh:mm AM/PM",
            "short time" => "hh:mm",
            _ => return None,
        }
        .to_string(),
    )
}

/// A tristate argument (`vbTrue` -1, `vbFalse` 0, `vbUseDefault` -2): its
/// value, or `default` when left out or -2. Error 5 for any other number.
/// An optional argument of `FormatNumber` and the like, None when the call
/// leaves it out. A left-out `Optional` Variant passed on (`FormatNumber(x,
/// digits)` with `digits` missing) is error 13 in VBA, not the default.
fn passed(value: Option<&Variant>) -> VbaResult<Option<&Variant>> {
    match value {
        Some(Variant::Missing) => Err(VbaError::type_mismatch()),
        other => Ok(other),
    }
}

fn tristate(value: Option<&Variant>, default: bool) -> VbaResult<bool> {
    match passed(value)? {
        None => Ok(default),
        Some(v) => match c_lng(v)? {
            -2 => Ok(default),
            0 => Ok(false),
            // VBA reads any other number as True.
            _ => Ok(true),
        },
    }
}

/// The number of `FormatNumber` and the like: a number, or text that reads
/// as one; error 13 otherwise. None for Null and Empty, which give "" (Excel:
/// `FormatNumber(Empty)` is "", `TypeName(FormatNumber(Null))` "String").
fn format_operand(value: &Variant) -> VbaResult<Option<f64>> {
    let value = value.default_value();
    match &value {
        Variant::Null | Variant::Empty => Ok(None),
        Variant::Error(_) | Variant::Missing | Variant::Array(_) | Variant::Object(_) => {
            Err(value.not_a_value())
        }
        Variant::String(s) => text_number(s)
            .map(Some)
            .ok_or_else(VbaError::type_mismatch),
        other => number(other, false).map(Some),
    }
}

fn empty_text() -> Variant {
    Variant::String(VbaString::from(String::new()))
}

/// The digits after the decimal point: -1 or left out is the regional
/// default (2); error 5 below -1 or above 99.
fn decimals(value: Option<&Variant>) -> VbaResult<usize> {
    match passed(value)? {
        None => Ok(2),
        Some(v) => match c_lng(v)? {
            -1 => Ok(2),
            d @ 0..=99 => Ok(d as usize),
            _ => Err(VbaError::invalid_call()),
        },
    }
}

/// `x`'s magnitude with `decimals` decimals, in `.`/`,` form: grouped when
/// `group`, and "0.5" or ".5" by `leading`.
fn plain_number(x: f64, exact: Option<&str>, decimals: usize, leading: bool, group: bool) -> String {
    let int = match (group, leading) {
        (true, true) => "#,##0",
        (true, false) => "#,###",
        (false, true) => "0",
        (false, false) => "#",
    };
    let pattern = if decimals == 0 {
        int.to_string()
    } else {
        format!("{int}.{}", "0".repeat(decimals))
    };
    let text = format_number(x.abs(), exact, &[&pattern], ".", ",");
    if text.is_empty() {
        "0".to_string()
    } else {
        text
    }
}

/// Whether `text` (a formatted magnitude) is all zeros: a negative number
/// that rounds to zero shows no sign.
fn all_zero(text: &str) -> bool {
    !text.chars().any(|c| c.is_ascii_digit() && c != '0')
}

fn signed(x: f64, magnitude: String, parens: bool) -> String {
    if x >= 0.0 || all_zero(&magnitude) {
        magnitude
    } else if parens {
        format!("({magnitude})")
    } else {
        format!("-{magnitude}")
    }
}

/// `number`, the text of `x`'s magnitude, with the currency symbol and sign.
fn currency_text(number: &str, x: f64, parens: bool, regional: &Regional) -> String {
    let body = if regional.currency_before {
        format!(
            "{}{}{number}",
            regional.currency_symbol, regional.currency_space
        )
    } else {
        format!(
            "{number}{}{}",
            regional.currency_space, regional.currency_symbol
        )
    };
    signed(x, body, parens)
}

/// `FormatNumber(expression[, digits[, leadingDigit[, parensForNegative[,
/// groupDigits]]]])`: the number with `digits` decimals (2 by default),
/// grouped in thousands, a leading 0 and a minus sign for negatives unless
/// the tristate arguments say otherwise, in the regional separators.
pub fn format_number_fn(
    value: &Variant,
    digits: Option<&Variant>,
    leading: Option<&Variant>,
    parens: Option<&Variant>,
    group: Option<&Variant>,
) -> VbaResult<Variant> {
    let (d, lead, paren, grp) = (
        decimals(digits)?,
        tristate(leading, true)?,
        tristate(parens, false)?,
        tristate(group, true)?,
    );
    let Some(x) = format_operand(value)? else {
        return Ok(empty_text());
    };
    let magnitude = plain_number(x, exact_text(value).as_deref(), d, lead, grp);
    let text = Locales::current().text(|r| signed(x, r.localise_number(&magnitude), paren));
    Ok(Variant::String(text))
}

/// `FormatPercent(expression[, …])`: as `FormatNumber` of 100 times the
/// number, followed by `%`.
pub fn format_percent(
    value: &Variant,
    digits: Option<&Variant>,
    leading: Option<&Variant>,
    parens: Option<&Variant>,
    group: Option<&Variant>,
) -> VbaResult<Variant> {
    let (d, lead, paren, grp) = (
        decimals(digits)?,
        tristate(leading, true)?,
        tristate(parens, false)?,
        tristate(group, true)?,
    );
    let Some(x) = format_operand(value)? else {
        return Ok(empty_text());
    };
    let x = x * 100.0;
    let exact = exact_text(value).map(|text| format!("{text}E2"));
    let magnitude = format!("{}%", plain_number(x, exact.as_deref(), d, lead, grp));
    let text = Locales::current().text(|r| signed(x, r.localise_number(&magnitude), paren));
    Ok(Variant::String(text))
}

/// `FormatCurrency(expression[, …])`: as `FormatNumber`, with the regional
/// currency symbol before or after the number (`£1,234.50`, `1.234,50 €`).
pub fn format_currency(
    value: &Variant,
    digits: Option<&Variant>,
    leading: Option<&Variant>,
    parens: Option<&Variant>,
    group: Option<&Variant>,
) -> VbaResult<Variant> {
    let (d, lead, paren, grp) = (
        decimals(digits)?,
        tristate(leading, true)?,
        tristate(parens, false)?,
        tristate(group, true)?,
    );
    let Some(x) = format_operand(value)? else {
        return Ok(empty_text());
    };
    let exact = exact_text(value);
    let text = Locales::current().text(|r| currency_text(&r.localise_currency(&plain_number(x, exact.as_deref(), d, lead, grp)), x, paren, r));
    Ok(Variant::String(text))
}

/// `FormatDateTime(date[, namedFormat])`: `vbGeneralDate` (0, the default:
/// the short date, then the long time unless it is midnight; the time alone
/// on 1899-12-30), `vbLongDate` (1), `vbShortDate` (2), `vbLongTime` (3) or
/// `vbShortTime` (4, `hh:mm`), in the regional patterns. Error 5 for another
/// format; "" for Null.
pub fn format_date_time(value: &Variant, named_format: Option<&Variant>) -> VbaResult<Variant> {
    let named = match passed(named_format)? {
        None => 0,
        Some(v) => c_lng(v)?,
    };
    let value = value.default_value();
    if value.is_null() {
        return Ok(empty_text());
    }
    let serial = c_date(&value)?;
    if !(0..=4).contains(&named) {
        return Err(VbaError::invalid_call());
    }
    let text = Locales::current().text(|regional| {
        let fmt = |pattern: &str| format_date(serial, pattern, regional, DEFAULT_WEEKS);
        match named {
            0 => general_date(serial, regional),
            1 => fmt(&regional.long_date),
            2 => fmt(&regional.short_date),
            3 => fmt(&regional.long_time),
            _ => fmt("hh:mm"),
        }
    });
    Ok(Variant::String(text))
}

#[derive(Clone, Copy, PartialEq, Eq)]
enum Kind {
    Number,
    Date,
    Text,
}

/// The format's characters outside quotes and escapes.
fn bare(fmt: &str) -> String {
    let mut out = String::new();
    let mut chars = fmt.chars();
    while let Some(c) = chars.next() {
        match c {
            '"' => {
                for q in chars.by_ref() {
                    if q == '"' {
                        break;
                    }
                }
            }
            '\\' => {
                chars.next();
            }
            other => out.push(other),
        }
    }
    out
}

fn classify(fmt: &str) -> Kind {
    let b = bare(fmt).to_ascii_lowercase();
    if b.contains(['0', '#']) {
        Kind::Number
    } else if b.contains(['d', 'y', 'h', 'n', 's', 'm', 'q', 'w', 'c', 't']) || b.contains("am/pm") || b.contains("a/p") {
        Kind::Date
    } else if b.contains(['@', '&', '<', '>', '!']) {
        Kind::Text
    } else {
        Kind::Number
    }
}

fn split_sections(fmt: &str) -> Vec<&str> {
    let mut sections = Vec::new();
    let mut start = 0;
    let mut quoted = false;
    let mut escaped = false;
    for (i, c) in fmt.char_indices() {
        if escaped {
            escaped = false;
            continue;
        }
        match c {
            '"' => quoted = !quoted,
            '\\' if !quoted => escaped = true,
            ';' if !quoted => {
                sections.push(&fmt[start..i]);
                start = i + 1;
            }
            _ => {}
        }
    }
    sections.push(&fmt[start..]);
    sections
}

/// The literal text of a section with no placeholders (`"zero"`).
fn literal_only(section: &str) -> String {
    let mut out = String::new();
    let mut chars = section.chars();
    while let Some(c) = chars.next() {
        match c {
            '"' => {
                for q in chars.by_ref() {
                    if q == '"' {
                        break;
                    }
                    out.push(q);
                }
            }
            '\\' => out.extend(chars.next()),
            other => out.push(other),
        }
    }
    out
}

/// A piece of a numeric section.
enum Piece {
    Zero,
    Hash,
    Point,
    Comma,
    Percent,
    Exponent(bool),
    Literal(String),
}

fn pieces(section: &str) -> Vec<Piece> {
    let mut out = Vec::new();
    let mut chars = section.chars().peekable();
    while let Some(c) = chars.next() {
        out.push(match c {
            '0' => Piece::Zero,
            '#' => Piece::Hash,
            '.' => Piece::Point,
            ',' => Piece::Comma,
            '%' => Piece::Percent,
            'E' | 'e' if matches!(chars.peek(), Some('+' | '-')) => {
                let plus = chars.next() == Some('+');
                Piece::Exponent(plus)
            }
            '"' => {
                let mut text = String::new();
                for q in chars.by_ref() {
                    if q == '"' {
                        break;
                    }
                    text.push(q);
                }
                Piece::Literal(text)
            }
            '\\' => Piece::Literal(chars.next().map(String::from).unwrap_or_default()),
            other => Piece::Literal(other.to_string()),
        });
    }
    out
}

/// `x` (>= 0) with `decimals` decimals, rounded half away from zero on its
/// 15-significant-digit form: (integer digits, decimal digits).
fn fixed(x: f64, decimals: usize) -> (String, String) {
    fixed_text(&double_to_text(x), decimals)
}

/// `x` (>= 0) with `decimals` decimals, rounded as Excel does: see [`fixed`].
pub(crate) fn rounded(x: f64, decimals: usize) -> String {
    let (whole, fraction) = fixed(x, decimals);
    let whole = if whole.is_empty() { "0" } else { &whole };
    if fraction.is_empty() { whole.to_string() } else { format!("{whole}.{fraction}") }
}

/// [`fixed`] of a number's text.
fn fixed_text(plain: &str, decimals: usize) -> (String, String) {
    let (mantissa, exponent) = match plain.split_once('E') {
        Some((m, e)) => (m.to_string(), e.parse::<i32>().unwrap_or(0)),
        None => (plain.to_string(), 0),
    };
    let (int_part, frac_part) = mantissa.split_once('.').unwrap_or((&mantissa, ""));
    let mut digits: Vec<u8> = format!("{int_part}{frac_part}").bytes().map(|b| b - b'0').collect();
    let mut point = int_part.len() as i32 + exponent;
    while point < 0 {
        digits.insert(0, 0);
        point += 1;
    }
    let point = point as usize;
    while digits.len() < point + decimals + 1 {
        digits.push(0);
    }
    let keep = point + decimals;
    let round_up = digits[keep] >= 5;
    digits.truncate(keep);
    let mut carry = round_up;
    for d in digits.iter_mut().rev() {
        if !carry {
            break;
        }
        if *d == 9 {
            *d = 0;
        } else {
            *d += 1;
            carry = false;
        }
    }
    let mut int_digits: String = digits[..point].iter().map(|d| char::from(b'0' + d)).collect();
    if carry {
        int_digits.insert(0, '1');
    }
    let int_digits = int_digits.trim_start_matches('0').to_string();
    let frac_digits = digits[point..].iter().map(|d| char::from(b'0' + d)).collect();
    (int_digits, frac_digits)
}

/// A Decimal's magnitude with every digit, which a Double doesn't have.
fn exact_text(value: &Variant) -> Option<String> {
    match value.default_value() {
        Variant::Decimal(d) => Some(d.abs().to_string()),
        _ => None,
    }
}

/// `x` in a pattern's section for it, with the separators given. `exact` is
/// [`exact_text`].
fn format_number(x: f64, exact: Option<&str>, sections: &[&str], decimal: &str, group: &str) -> String {
    let (section, value, sign) = if x < 0.0 && sections.len() >= 2 {
        (sections[1], -x, "")
    } else if x == 0.0 && sections.len() >= 3 {
        (sections[2], x, "")
    } else if x < 0.0 {
        (sections[0], -x, "-")
    } else {
        (sections[0], x, "")
    };
    let pieces = pieces(section);
    let percent = pieces.iter().filter(|p| matches!(p, Piece::Percent)).count();
    let point = pieces.iter().position(|p| matches!(p, Piece::Point));
    let exponent = pieces.iter().position(|p| matches!(p, Piece::Exponent(_)));
    let int_end = point.or(exponent).unwrap_or(pieces.len());
    let placeholder = |p: &Piece| matches!(p, Piece::Zero | Piece::Hash);
    // A comma after the last digit before the point divides by a thousand.
    let first_slot = pieces.iter().position(placeholder);
    let last_int = pieces[..int_end].iter().rposition(placeholder);
    let thousands = match (last_int, exponent) {
        (Some(last), None) => pieces[last..int_end].iter().filter(|p| matches!(p, Piece::Comma)).count(),
        _ => 0,
    };
    let value = value * 100f64.powi(percent as i32) / 1000f64.powi(thousands as i32);
    let int_slots = pieces[..int_end].iter().filter(|p| placeholder(p)).count();
    let int_zeros = pieces[..int_end].iter().filter(|p| matches!(p, Piece::Zero)).count();
    let frac_range = point.map_or(0..0, |p| p + 1..exponent.unwrap_or(pieces.len()));
    let frac_slots: Vec<&Piece> = pieces[frac_range.clone()].iter().filter(|p| placeholder(p)).collect();
    let grouping = {
        let first = pieces[..int_end].iter().position(placeholder);
        let last = pieces[..int_end].iter().rposition(placeholder);
        matches!((first, last), (Some(f), Some(l)) if pieces[f..l].iter().any(|p| matches!(p, Piece::Comma)))
    };

    let (mut int_digits, frac_digits, exp_value) = match exponent {
        Some(_) if value != 0.0 => {
            let shift = int_slots.max(1) as i32;
            let mut e = value.abs().log10().floor() as i32 - (shift - 1);
            let (mut i, mut f) = fixed(value / 10f64.powi(e), frac_slots.len());
            if i.len() > shift as usize {
                e += 1;
                (i, f) = fixed(value / 10f64.powi(e), frac_slots.len());
            }
            (i, f, e)
        }
        _ => {
            let (i, f) = match exact {
                Some(text) => {
                    // `text` may have an exponent already (`FormatPercent`).
                    let (digits, e) = text.split_once('E').unwrap_or((text, "0"));
                    let e = e.parse::<i32>().unwrap_or(0) + 2 * percent as i32 - 3 * thousands as i32;
                    fixed_text(&format!("{digits}E{e}"), frac_slots.len())
                },
                None => fixed(value, frac_slots.len()),
            };
            (i, f, 0)
        }
    };
    while int_digits.len() < int_zeros {
        int_digits.insert(0, '0');
    }
    let all_zeros = int_digits.chars().all(|c| c == '0');
    // The digits fill the placeholders from the right, and those left over go
    // in the first: `Format(2079460001, "00000 000000")` is "02079 460001".
    // `places` counts the digits after the ones to write.
    let mut int_iter = int_digits.chars().rev().enumerate().collect::<Vec<_>>().into_iter().rev().peekable();
    let mut write_int = |out: &mut String, places: usize| {
        while let Some((place, digit)) = int_iter.next_if(|(place, _)| *place >= places) {
            out.push(digit);
            if grouping && place > 0 && place % 3 == 0 {
                out.push_str(group);
            }
        }
    };
    // Decimal digits: '0' slots always show, trailing '#' slots drop zeros.
    let mut frac: Vec<char> = frac_digits.chars().collect();
    let mut k = frac.len();
    while k > 0 && matches!(frac_slots[k - 1], Piece::Hash) && frac[k - 1] == '0' {
        k -= 1;
    }
    frac.truncate(k);

    // A negative number that rounds to zero shows no sign (`Format(-0.4, "0")` is "0").
    let zero = all_zeros && frac.iter().all(|c| *c == '0');
    let mut out = String::from(if zero { "" } else { sign });
    let mut int_left = int_slots;
    let mut frac_iter = frac.into_iter();
    for (index, piece) in pieces.iter().enumerate() {
        match piece {
            Piece::Zero | Piece::Hash if index < int_end => {
                int_left -= 1;
                write_int(&mut out, int_left);
            }
            Piece::Zero | Piece::Hash => out.extend(frac_iter.next()),
            Piece::Point => {
                write_int(&mut out, 0);
                if !frac_digits.is_empty() || frac_slots.is_empty() {
                    out.push_str(decimal);
                }
            }
            Piece::Comma if first_slot.is_some_and(|first| index < first) => out.push_str(group),
            Piece::Comma => {}
            Piece::Percent => out.push('%'),
            Piece::Exponent(plus) => {
                out.push('E');
                if exp_value < 0 {
                    out.push('-');
                } else if *plus {
                    out.push('+');
                }
                let digits = pieces[index + 1..].iter().take_while(|p| placeholder(p)).count();
                out.push_str(&format!("{:0width$}", exp_value.abs(), width = digits));
                break;
            }
            Piece::Literal(text) => out.push_str(text),
        }
    }
    out
}

/// Text formats: `@` a character or a space, `&` a character or nothing,
/// filled from the right (from the left after `!`); `<` lower case, `>` upper.
fn format_text(text: &str, sections: &[&str]) -> String {
    let section = if text.is_empty() && sections.len() >= 2 { sections[1] } else { sections[0] };
    let mut slots = Vec::new();
    let mut literals: Vec<(usize, String)> = Vec::new();
    let mut lower = false;
    let mut upper = false;
    let mut left_to_right = false;
    let mut chars = section.chars();
    while let Some(c) = chars.next() {
        match c {
            '@' | '&' => slots.push(c),
            '<' => lower = true,
            '>' => upper = true,
            '!' => left_to_right = true,
            '"' => {
                let mut t = String::new();
                for q in chars.by_ref() {
                    if q == '"' {
                        break;
                    }
                    t.push(q);
                }
                literals.push((slots.len(), t));
            }
            '\\' => literals.push((slots.len(), chars.next().map(String::from).unwrap_or_default())),
            other => literals.push((slots.len(), other.to_string())),
        }
    }
    let text: String = if upper {
        text.to_uppercase()
    } else if lower {
        text.to_lowercase()
    } else {
        text.to_string()
    };
    if slots.is_empty() {
        let mut out: String = literals.iter().map(|(_, t)| t.as_str()).collect();
        out.push_str(&text);
        return out;
    }
    let chars: Vec<char> = text.chars().collect();
    let mut filled: Vec<String> = vec![String::new(); slots.len()];
    if left_to_right {
        for (k, slot) in slots.iter().enumerate() {
            filled[k] = chars.get(k).map(|c| c.to_string()).unwrap_or_else(|| if *slot == '@' { " ".into() } else { String::new() });
        }
        if chars.len() > slots.len() {
            if let Some(last) = filled.last_mut() {
                last.extend(&chars[slots.len()..]);
            }
        }
    } else {
        let offset = chars.len() as isize - slots.len() as isize;
        for (k, slot) in slots.iter().enumerate() {
            let source = k as isize + offset;
            filled[k] = if source >= 0 {
                chars[source as usize].to_string()
            } else if *slot == '@' {
                " ".into()
            } else {
                String::new()
            };
        }
        if offset > 0 {
            let extra: String = chars[..offset as usize].iter().collect();
            filled[0].insert_str(0, &extra);
        }
    }
    let mut out = String::new();
    for (k, slot_text) in filled.iter().enumerate() {
        for (_, t) in literals.iter().filter(|(at, _)| *at == k) {
            out.push_str(t);
        }
        out.push_str(slot_text);
    }
    for (_, t) in literals.iter().filter(|(at, _)| *at == slots.len()) {
        out.push_str(t);
    }
    out
}

/// A date in the general date format (`Format`'s `c`, `vbGeneralDate`): the
/// short date, then the long time unless it is midnight; the time alone on
/// 1899-12-30.
pub(crate) fn general_date(serial: f64, regional: &Regional) -> String {
    let fmt = |pattern: &str| format_date(serial, pattern, regional, DEFAULT_WEEKS);
    match (serial.trunc() != 0.0, serial.fract() != 0.0) {
        (true, false) => fmt(&regional.short_date),
        (false, _) => fmt(&regional.long_time),
        (true, true) => format!("{} {}", fmt(&regional.short_date), fmt(&regional.long_time)),
    }
}

/// A date as `Format`'s `Long Date` writes it.
pub(crate) fn long_date(serial: f64, regional: &Regional) -> String {
    format_date(serial, &regional.long_date, regional, DEFAULT_WEEKS)
}

/// A month or day name, in full or short.
pub(crate) fn name(name: &str, short: bool) -> String {
    if short { short_name(name) } else { name.to_string() }
}

/// A month or day name's first three letters (`mmm`, `ddd`).
fn short_name(name: &str) -> String {
    name.chars().take(3).collect()
}

fn format_date(serial: f64, section: &str, regional: &Regional, weeks: Weeks) -> String {
    let at = serial_to_date_time(serial);
    let chars: Vec<char> = section.chars().collect();
    let twelve_hour = {
        let lower = bare(section).to_ascii_lowercase();
        lower.contains("am/pm") || lower.contains("a/p") || lower.contains("ampm")
    };
    let mut out = String::new();
    let mut i = 0;
    // An `m` right after an hour (or before a second) is minutes.
    let mut after_hour = false;
    let run = |i: usize, c: char| chars[i..].iter().take_while(|&&x| x.eq_ignore_ascii_case(&c)).count();
    while i < chars.len() {
        let c = chars[i];
        let lower = c.to_ascii_lowercase();
        let starts = |text: &str| {
            chars[i..].iter().collect::<String>().to_ascii_lowercase().starts_with(text)
        };
        if starts("am/pm") || starts("a/p") || starts("ampm") {
            let len = if starts("am/pm") { 5 } else if starts("ampm") { 4 } else { 3 };
            let pm = at.hour() >= 12;
            let token: String = chars[i..i + len].iter().collect();
            let text = if len == 3 { if pm { &token[2..3] } else { &token[0..1] } } else if pm { "PM" } else { "AM" };
            let text = if len == 5 && token.starts_with('a') { text.to_ascii_lowercase() } else { text.to_string() };
            out.push_str(&text);
            i += len;
            continue;
        }
        let n = run(i, lower);
        match lower {
            '"' => {
                i += 1;
                while i < chars.len() && chars[i] != '"' {
                    out.push(chars[i]);
                    i += 1;
                }
                i += 1;
                continue;
            }
            '\\' => {
                out.extend(chars.get(i + 1));
                i += 2;
                continue;
            }
            '/' | ':' => {
                out.push_str(if c == '/' { &regional.date_separator } else { &regional.time_separator });
                i += 1;
                continue;
            }
            'c' => out.push_str(&general_date(serial, regional)),
            'd' => match n {
                1 => out.push_str(&at.day().to_string()),
                2 => out.push_str(&format!("{:02}", at.day())),
                3 => out.push_str(&short_name(&regional.day_names[at.weekday().num_days_from_sunday() as usize])),
                4 => out.push_str(&regional.day_names[at.weekday().num_days_from_sunday() as usize]),
                5 => out.push_str(&format_date(serial, &regional.short_date, regional, weeks)),
                _ => out.push_str(&format_date(serial, &regional.long_date, regional, weeks)),
            },
            'w' if n == 1 => {
                let sunday_based = at.weekday().num_days_from_sunday() + 1;
                out.push_str(&((sunday_based + 7 - weeks.first_day) % 7 + 1).to_string())
            }
            'w' => out.push_str(&week_of_year(at.date(), weeks.first_day, weeks.first_week).to_string()),
            'm' => {
                let minutes = after_hour && n <= 2 || (n <= 2 && chars[i + n..].iter().find(|c| c.is_alphabetic()).is_some_and(|c| c.eq_ignore_ascii_case(&'s')));
                if minutes {
                    out.push_str(&if n == 2 { format!("{:02}", at.minute()) } else { at.minute().to_string() });
                } else {
                    match n {
                        1 => out.push_str(&at.month().to_string()),
                        2 => out.push_str(&format!("{:02}", at.month())),
                        3 => out.push_str(&short_name(&regional.month_names[at.month0() as usize])),
                        _ => out.push_str(&regional.month_names[at.month0() as usize]),
                    }
                }
            }
            'q' => out.push_str(&(at.month0() / 3 + 1).to_string()),
            'y' => match n {
                1 => out.push_str(&at.ordinal().to_string()),
                2 | 3 => out.push_str(&format!("{:02}", at.year() % 100)),
                _ => out.push_str(&format!("{:04}", at.year())),
            },
            'h' => {
                let hour = if twelve_hour { (at.hour() + 11) % 12 + 1 } else { at.hour() };
                out.push_str(&if n >= 2 { format!("{hour:02}") } else { hour.to_string() });
            }
            'n' => out.push_str(&if n >= 2 { format!("{:02}", at.minute()) } else { at.minute().to_string() }),
            's' => out.push_str(&if n >= 2 { format!("{:02}", at.second()) } else { at.second().to_string() }),
            't' if n >= 5 => out.push_str(&format_date(serial, &regional.long_time, regional, weeks)),
            _ => {
                out.push(c);
                i += 1;
                continue;
            }
        }
        after_hour = lower == 'h' || (after_hour && !c.is_alphabetic());
        i += n.max(1);
    }
    out
}

#[cfg(test)]
mod tests {
    /// Measured in Excel.
    #[test]
    fn a_comma_after_the_digits_divides_by_a_thousand() {
        let cases = [
            ("0,", ["0", "1", "1235", "3", "-4"]),
            ("#,##0,", ["0", "1", "1,235", "3", "-4"]),
            ("0,,", ["0", "0", "1", "0", "0"]),
            ("0.0,", ["0.0", "1234.0", "1234567.0", "2500.0", "-3500.0"]),
            ("0,.0", ["0.0", "1.2", "1234.6", "2.5", "-3.5"]),
            ("0,\" k\"", ["0 k", "1 k", "1235 k", "3 k", "-4 k"]),
            ("0,-0", ["0-0", "1,23-4", "1,234,56-7", "2,50-0", "-3,50-0"]),
            (",0", [",0", ",1234", ",1234567", ",2500", "-,3500"]),
            ("0%,", ["0%", "123%", "123457%", "250%", "-350%"]),
            ("#,##0,;(#,##0,)", ["0", "1", "1,235", "3", "(4)"]),
        ];
        for (pattern, expected) in cases {
            for (value, expected) in [0.0, 1234.0, 1_234_567.0, 2500.0, -3500.0].into_iter().zip(expected) {
                let shown = format(&Variant::Double(value), Some(&Variant::from(pattern)));
                assert_eq!(shown, Ok(Variant::from(expected)), "{value} as {pattern}");
            }
        }
    }

    /// Measured in Excel.
    #[test]
    fn text_between_digits_stays_where_the_pattern_has_it() {
        let values = [0.0, 5.0, 42.0, 1234.0, 2_079_460_001.0, 12_345_678_901.0, -1234.0, 12.345, -7.5];
        let cases = [
            ("00000 000000", ["00000 000000", "00000 000005", "00000 000042", "00000 001234", "02079 460001", "12345 678901", "-00000 001234", "00000 000012", "-00000 000008"]),
            ("(000) 000-0000", ["(000) 000-0000", "(000) 000-0005", "(000) 000-0042", "(000) 000-1234", "(207) 946-0001", "(1234) 567-8901", "-(000) 000-1234", "(000) 000-0012", "-(000) 000-0008"]),
            ("00-00", ["00-00", "00-05", "00-42", "12-34", "20794600-01", "123456789-01", "-12-34", "00-12", "-00-08"]),
            ("##-##", ["-", "-5", "-42", "12-34", "20794600-01", "123456789-01", "-12-34", "-12", "--8"]),
            ("#,##0 000", ["0, 000", "0, 005", "0, 042", "1, 234", "2,079,460, 001", "12,345,678, 901", "-1, 234", "0, 012", "-0, 008"]),
            ("0,000-00", ["000,0-00", "000,0-05", "000,0-42", "001,2-34", "2,079,460,0-01", "12,345,678,9-01", "-001,2-34", "000,0-12", "-000,0-08"]),
            ("#,###-##", ["-", "-5", "-42", "1,2-34", "2,079,460,0-01", "12,345,678,9-01", "-1,2-34", "-12", "--8"]),
            ("00-00.00-00", ["00-00.00-00", "00-05.00-00", "00-42.00-00", "12-34.00-00", "20794600-01.00-00", "123456789-01.00-00", "-12-34.00-00", "00-12.34-50", "-00-07.50-00"]),
            ("00-00E+00", ["00-00E+00", "50-00E-03", "42-00E-02", "12-34E+00", "20-79E+06", "12-35E+07", "-12-34E+00", "12-35E-02", "-75-00E-03"]),
            ("0-0%", ["0-0%", "50-0%", "420-0%", "12340-0%", "20794600010-0%", "123456789010-0%", "-12340-0%", "123-5%", "-75-0%"]),
            ("##\" x \"##", [" x ", " x 5", " x 42", "12 x 34", "20794600 x 01", "123456789 x 01", "-12 x 34", " x 12", "- x 8"]),
            ("\\A0\\B0", ["A0B0", "A0B5", "A4B2", "A123B4", "A207946000B1", "A1234567890B1", "-A123B4", "A1B2", "-A0B8"]),
            ("(#) #", ["() ", "() 5", "(4) 2", "(123) 4", "(207946000) 1", "(1234567890) 1", "-(123) 4", "(1) 2", "-() 8"]),
            ("# ##0.00", [" 0.00", " 5.00", " 42.00", "1 234.00", "2079460 001.00", "12345678 901.00", "-1 234.00", " 12.35", "- 7.50"]),
            ("##.##.##", ["..", "5..", "42..", "1234..", "2079460001..", "12345678901..", "-1234..", "12.34.5", "-7.5."]),
            ("+00 (0) 000", ["+00 (0) 000", "+00 (0) 005", "+00 (0) 042", "+00 (1) 234", "+207946 (0) 001", "+1234567 (8) 901", "-+00 (1) 234", "+00 (0) 012", "-+00 (0) 008"]),
        ];
        for (pattern, expected) in cases {
            for (value, expected) in values.into_iter().zip(expected) {
                let shown = format(&Variant::Double(value), Some(&Variant::from(pattern)));
                assert_eq!(shown, Ok(Variant::from(expected)), "{value} as {pattern}");
            }
        }
    }

    use super::*;

    fn f(value: Variant, fmt: &str) -> String {
        match format(&value, Some(&Variant::from(fmt))) {
            Ok(Variant::String(s)) => s.to_string_lossy(),
            other => format!("{other:?}"),
        }
    }

    #[test]
    fn numbers() {
        assert_eq!(f(0.5.into(), "0%"), "50%");
        assert_eq!(f(1234.0.into(), "00000"), "01234");
        assert_eq!(f((-3.0).into(), "0;(0)"), "(3)");
        assert_eq!(f(0.0.into(), "0;(0);\"zero\""), "zero");
        assert_eq!(f(2.5.into(), "0"), "3");
        assert_eq!(f((-0.4).into(), "0"), "0");
        assert_eq!(f((-2.5).into(), "0"), "-3");
        assert_eq!(f(1234567.891.into(), "#,##0.00"), "1,234,567.89");
        assert_eq!(f(0.5.into(), "#.##"), ".5");
        assert_eq!(f(12345.0.into(), "0.00E+00"), "1.23E+04");
        assert_eq!(f("12".into(), "000"), "012");
    }

    #[test]
    fn text() {
        assert_eq!(f("abc".into(), ">"), "ABC");
        assert_eq!(f("ab".into(), "@@@@"), "  ab");
        assert_eq!(f("ab".into(), "!@@@@"), "ab  ");
    }

    #[test]
    fn dates() {
        assert_eq!(f(Variant::Date(45296.0), "yyyy-mm-dd"), "2024-01-05");
        assert_eq!(f(0.75.into(), "hh:nn:ss"), "18:00:00");
        assert_eq!(f(Variant::Date(45296.75), "h:mm AM/PM"), "6:00 PM");
        assert_eq!(f(Variant::Date(45296.0), "dddd d mmmm yy"), "Friday 5 January 24");
    }

    fn text_of(result: VbaResult<Variant>) -> String {
        match result {
            Ok(Variant::String(s)) => s.to_string_lossy(),
            other => format!("{other:?}"),
        }
    }

    fn with_locale<T>(language: &str, region: &str, symbol: &str, f: impl FnOnce() -> T) -> T {
        let mut settings = crate::Settings::default();
        settings.value_format.language = language.into();
        settings.value_format.region = region.into();
        settings.value_format.currency_symbol = symbol.into();
        if language == "de" {
            settings.value_format.decimal_separator = ",".into();
            settings.value_format.thousands_separator = ".".into();
        }
        crate::settings::enter(&settings, f)
    }

    #[test]
    fn format_number_percent_currency() {
        let n = |x: f64, args: &[i32]| {
            let a: Vec<Variant> = args.iter().map(|v| Variant::Long(*v)).collect();
            text_of(format_number_fn(
                &x.into(),
                a.first(),
                a.get(1),
                a.get(2),
                a.get(3),
            ))
        };
        assert_eq!(n(1234.565, &[]), "1,234.57");
        assert_eq!(n(-0.5, &[]), "-0.50");
        assert_eq!(n(-0.5, &[1, 0, -1]), "(.5)");
        assert_eq!(n(1234.5, &[0, -2, -2, 0]), "1235");
        assert_eq!(n(-0.001, &[]), "0.00");
        assert!(n(1.0, &[100]).contains("number: 5"));
        assert_eq!(
            text_of(format_percent(&0.1234.into(), None, None, None, None)),
            "12.34%"
        );
        assert!(text_of(format_number_fn(
            &Variant::from("x"),
            None,
            None,
            None,
            None
        ))
        .contains("number: 13"));
        assert_eq!(
            text_of(format_currency(&(-1234.5).into(), None, None, None, None)),
            "-$1,234.50"
        );
        let gb = with_locale("en", "GB", "£", || {
            text_of(format_currency(&1234.5.into(), None, None, None, None))
        });
        assert_eq!(gb, "£1,234.50");
        let missing = Variant::Missing;
        assert!(text_of(format_number_fn(&1.0.into(), Some(&missing), None, None, None)).contains("number: 13"));
        assert_eq!(text_of(format_number_fn(&Variant::Empty, None, None, None, None)), "");
        assert_eq!(text_of(format_currency(&Variant::Null, None, None, None, None)), "");
        assert_eq!(text_of(format_date_time(&Variant::Null, None)), "");
        let de = with_locale("de", "", "€", || {
            text_of(format_currency(&(-1234.5).into(), None, None, None, None))
        });
        assert_eq!(de, "-1.234,50 €");
    }

    #[test]
    fn format_date_time_named() {
        let d = |x: f64, named: i32| {
            text_of(format_date_time(
                &Variant::Date(x),
                Some(&Variant::Long(named)),
            ))
        };
        assert_eq!(d(45306.75, 0), "1/15/2024 6:00:00 PM");
        assert_eq!(d(45306.0, 0), "1/15/2024");
        assert_eq!(d(0.75, 0), "6:00:00 PM");
        assert_eq!(d(45306.0, 1), "Monday, January 15, 2024");
        assert_eq!(d(45306.75, 4), "18:00");
        let gb = with_locale("en", "GB", "£", || (d(45296.75, 0), d(45296.0, 1)));
        assert_eq!(
            gb,
            (
                "05/01/2024 18:00:00".to_string(),
                "05 January 2024".to_string()
            )
        );
        assert!(d(45306.0, 5).contains("number: 5"));
    }

    #[test]
    fn week_arguments() {
        let w = |fmt: &str, first: i32, rule: i32| {
            text_of(format_weeks(
                &Variant::Date(45656.0),
                Some(&Variant::from(fmt)),
                Some(&Variant::Long(first)),
                Some(&Variant::Long(rule)),
            ))
        };
        // 2024-12-30, a Monday.
        assert_eq!(f(Variant::Date(45656.0), "ww"), "53");
        assert_eq!(w("ww", 2, 2), "1");
        assert_eq!(w("w", 2, 1), "1");
        assert_eq!(f(Variant::Date(45656.0), "w"), "2");
    }
}
