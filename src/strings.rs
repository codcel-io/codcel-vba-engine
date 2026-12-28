//! VBA's string functions. Positions are 1-based and count UTF-16 code
//! units. A Null argument gives Null from the Variant forms (`Left`); the
//! String forms (`Left$`) raise error 94, which [`dollar`] adds.
//!
//! Functions that compare text take the resolved [`CompareMode`]: the
//! module's `Option Compare`, or the explicit compare argument through
//! [`compare_arg`].

use crate::ansi;
use crate::compare::{compare_text, CompareMode};
use crate::convert::{c_bool, c_lng, to_text, VbaType};
use crate::error::{VbaError, VbaResult};
use crate::variant::{Array, Variant};
use crate::vba_string::VbaString;

/// An optional argument: None when omitted or passed as a missing Optional.
fn given(arg: Option<&Variant>) -> Option<&Variant> {
    arg.filter(|v| !matches!(v, Variant::Missing))
}

/// The text of an argument, None for Null; error 13 for an error value.
fn text_or_null(value: &Variant) -> VbaResult<Option<VbaString>> {
    let value = value.default_value();
    if value.is_null() {
        return Ok(None);
    }
    to_text(&value).map(Some)
}

/// A length or count argument: rounded half to even, error 5 if negative.
fn count(value: &Variant) -> VbaResult<usize> {
    let n = c_lng(value)?;
    usize::try_from(n).map_err(|_| VbaError::invalid_call())
}

/// The String form of a function (`Left$`, `Mid$`): Null is error 94.
pub fn dollar(result: VbaResult<Variant>) -> VbaResult<Variant> {
    match result? {
        Variant::Null => Err(VbaError::invalid_use_of_null()),
        other => Ok(other),
    }
}

/// The compare argument of `InStr`, `StrComp`, `Replace`, `Split`…: 0
/// (`vbBinaryCompare`), 1 (`vbTextCompare`), 2 (`vbDatabaseCompare`, as
/// Text), -1 or omitted (the module's `Option Compare`). Anything else is
/// error 5.
pub fn compare_arg(arg: Option<&Variant>, option_compare: CompareMode) -> VbaResult<CompareMode> {
    let Some(arg) = given(arg) else { return Ok(option_compare) };
    match c_lng(arg)? {
        -1 => Ok(option_compare),
        0 => Ok(CompareMode::Binary),
        1 | 2 => Ok(CompareMode::Text),
        _ => Err(VbaError::invalid_call()),
    }
}

fn string(s: VbaString) -> Variant {
    Variant::String(s)
}

/// `Len(x)`: the length of `CStr(x)` in UTF-16 units; 0 for Empty.
pub fn len(value: &Variant) -> VbaResult<Variant> {
    Ok(match text_or_null(value)? {
        None => Variant::Null,
        Some(s) => Variant::Long(s.len() as i32),
    })
}

/// `Left(s, n)`.
pub fn left(s: &Variant, n: &Variant) -> VbaResult<Variant> {
    let n = count(n)?;
    Ok(match text_or_null(s)? {
        None => Variant::Null,
        Some(s) => string(s.slice(0, n)),
    })
}

/// `Right(s, n)`.
pub fn right(s: &Variant, n: &Variant) -> VbaResult<Variant> {
    let n = count(n)?;
    Ok(match text_or_null(s)? {
        None => Variant::Null,
        Some(s) => string(s.slice(s.len().saturating_sub(n), s.len())),
    })
}

/// `Mid(s, start[, length])`: error 5 for `start < 1` or a negative length;
/// "" from past the end.
pub fn mid(s: &Variant, start: &Variant, length: Option<&Variant>) -> VbaResult<Variant> {
    let start = c_lng(start)?;
    if start < 1 {
        return Err(VbaError::invalid_call());
    }
    let length = given(length).map(count).transpose()?;
    Ok(match text_or_null(s)? {
        None => Variant::Null,
        Some(s) => {
            let from = (start - 1) as usize;
            let to = length.map_or(s.len(), |n| from.saturating_add(n));
            string(s.slice(from, to))
        }
    })
}

/// `s` padded with spaces (on the left when `right`), or cut to its first
/// `length` characters (UTF-16 units).
fn fit(s: &VbaString, length: usize, right: bool) -> VbaString {
    if s.len() >= length {
        return s.slice(0, length);
    }
    let pad = VbaString::from_units(vec![u16::from(b' '); length - s.len()]);
    if right {
        pad.concat(s)
    } else {
        s.concat(&pad)
    }
}

/// A value assigned to a `String * length` variable or field: converted to
/// a String, then padded with spaces or cut to the length.
pub fn fixed(value: &Variant, length: usize) -> VbaResult<Variant> {
    let text = match crate::convert::VbaType::String.assign(value)? {
        Variant::String(s) => s,
        _ => VbaString::new(),
    };
    Ok(Variant::String(fit(&text, length, false)))
}

/// A `String * length` before anything is assigned: `length` null
/// characters (`Chr(0)`).
pub fn fixed_initial(length: usize) -> Variant {
    Variant::String(VbaString::from_units(vec![0; length]))
}

/// `LSet target = value`: the value left-aligned in the target's length.
pub fn lset(target: &Variant, value: &Variant) -> VbaResult<Variant> {
    aligned(target, value, false)
}

/// `RSet target = value`: the value right-aligned in the target's length.
pub fn rset(target: &Variant, value: &Variant) -> VbaResult<Variant> {
    aligned(target, value, true)
}

fn aligned(target: &Variant, value: &Variant, right: bool) -> VbaResult<Variant> {
    let length = to_text(target)?.len();
    Ok(Variant::String(fit(&to_text(value)?, length, right)))
}

/// The `Mid` statement, `Mid(target, start[, length]) = replacement`:
/// overwrites characters in place without changing the length. Error 5 when
/// `start` is outside the string.
pub fn mid_assign(target: &mut Variant, start: &Variant, length: Option<&Variant>, replacement: &Variant) -> VbaResult<()> {
    let start = c_lng(start)?;
    let length = given(length).map(count).transpose()?;
    let Some(current) = text_or_null(target)? else { return Err(VbaError::invalid_use_of_null()) };
    let Some(replacement) = text_or_null(replacement)? else { return Err(VbaError::invalid_use_of_null()) };
    if start < 1 || start as usize > current.len() {
        return Err(VbaError::invalid_call());
    }
    let from = (start - 1) as usize;
    let n = replacement.len().min(current.len() - from).min(length.unwrap_or(usize::MAX));
    let mut out = current.slice(0, from);
    out.push_slice(&replacement, 0, n);
    out.push_slice(&current, from + n, current.len());
    *target = string(out);
    Ok(())
}

fn fold(s: &VbaString, mode: CompareMode) -> VbaString {
    match mode {
        CompareMode::Binary => s.clone(),
        CompareMode::Text => s.to_lower(),
    }
}

/// The first position at or after `from` (0-based) where `find` occurs.
fn position(haystack: &[u16], find: &[u16], from: usize) -> Option<usize> {
    if find.is_empty() {
        return (from <= haystack.len()).then_some(from);
    }
    if haystack.len() < find.len() {
        return None;
    }
    (from..=haystack.len() - find.len()).find(|&i| &haystack[i..i + find.len()] == find)
}

/// `InStr([start,] s, find[, compare])`: the 1-based position of `find`, 0
/// when absent. An empty `find` gives `start`; an empty `s` gives 0.
pub fn instr(start: Option<&Variant>, s: &Variant, find: &Variant, mode: CompareMode) -> VbaResult<Variant> {
    let start = match given(start) {
        None => 1,
        Some(v) => c_lng(v)?,
    };
    if start < 1 {
        return Err(VbaError::invalid_call());
    }
    let (Some(s), Some(find)) = (text_or_null(s)?, text_or_null(find)?) else { return Ok(Variant::Null) };
    let start = start as usize;
    if s.is_empty() || start > s.len() + 1 {
        return Ok(Variant::Long(0));
    }
    let (s, find) = (fold(&s, mode), fold(&find, mode));
    Ok(Variant::Long(position(s.units(), find.units(), start - 1).map_or(0, |i| i as i32 + 1)))
}

/// `InStrRev(s, find[, start[, compare]])`: the last occurrence that ends at
/// or before `start` (-1 or omitted: the end of `s`).
pub fn instr_rev(s: &Variant, find: &Variant, start: Option<&Variant>, mode: CompareMode) -> VbaResult<Variant> {
    let start = match given(start) {
        None => -1,
        Some(v) => c_lng(v)?,
    };
    if start == 0 || start < -1 {
        return Err(VbaError::invalid_call());
    }
    let (Some(s), Some(find)) = (text_or_null(s)?, text_or_null(find)?) else { return Ok(Variant::Null) };
    if s.is_empty() {
        return Ok(Variant::Long(0));
    }
    let end = if start == -1 { s.len() } else { start as usize };
    if end > s.len() {
        return Ok(Variant::Long(0));
    }
    if find.is_empty() {
        return Ok(Variant::Long(end as i32));
    }
    let (s, find) = (fold(&s, mode), fold(&find, mode));
    let (hay, needle) = (s.units(), find.units());
    if needle.len() > end {
        return Ok(Variant::Long(0));
    }
    let found = (0..=end - needle.len()).rev().find(|&i| &hay[i..i + needle.len()] == needle);
    Ok(Variant::Long(found.map_or(0, |i| i as i32 + 1)))
}

/// `Replace(s, find, replacement[, start[, count[, compare]]])`. The result
/// begins at `start` (the part before it is dropped); `count` -1 replaces
/// every occurrence, left to right, without overlaps.
pub fn replace(
    s: &Variant, find: &Variant, replacement: &Variant, start: Option<&Variant>, count: Option<&Variant>,
    mode: CompareMode,
) -> VbaResult<Variant> {
    let start = given(start).map(c_lng).transpose()?.unwrap_or(1);
    let limit = given(count).map(c_lng).transpose()?.unwrap_or(-1);
    if start < 1 || limit < -1 {
        return Err(VbaError::invalid_call());
    }
    let s = text_or_null(s)?.ok_or_else(VbaError::invalid_use_of_null)?;
    let find = text_or_null(find)?.ok_or_else(VbaError::invalid_use_of_null)?;
    let replacement = text_or_null(replacement)?.ok_or_else(VbaError::invalid_use_of_null)?;
    let from = (start - 1) as usize;
    if from >= s.len() {
        return Ok(string(VbaString::new()));
    }
    let mut rest = s.slice(from, s.len());
    // VBA changing the separators of a number or date (`Replace(x, ",", ".")`) wants its own
    // format, also where there is none to change.
    if matches!(find.units(), [c] if b".,/".iter().any(|s| u16::from(*s) == *c)) {
        rest = rest.shown_as_is();
    }
    if find.is_empty() || limit == 0 {
        return Ok(string(rest));
    }
    let (hay, needle) = (fold(&rest, mode), fold(&find, mode));
    let mut out = VbaString::from_units(Vec::with_capacity(rest.len()));
    let mut i = 0;
    let mut done = 0;
    while let Some(at) = position(hay.units(), needle.units(), i) {
        if limit != -1 && done == limit {
            break;
        }
        out.push_slice(&rest, i, at);
        out.push(&replacement);
        i = at + needle.len();
        done += 1;
    }
    out.push_slice(&rest, i, rest.len());
    Ok(string(out))
}

/// An array of Strings from 0, as `Split` returns (`0 To -1` when empty).
fn string_array(parts: Vec<VbaString>) -> Variant {
    let mut array = Array::from_items(0, parts.into_iter().map(Variant::String).collect());
    array.element = VbaType::String;
    Variant::Array(Box::new(array))
}

/// `Split(s[, delimiter[, limit[, compare]]])`: the parts between
/// delimiters, empty ones kept; the delimiter defaults to a space. An empty
/// `s` gives an empty array, an empty delimiter the whole string.
pub fn split(s: &Variant, delimiter: Option<&Variant>, limit: Option<&Variant>, mode: CompareMode) -> VbaResult<Variant> {
    let limit = given(limit).map(c_lng).transpose()?.unwrap_or(-1);
    if limit < -1 {
        return Err(VbaError::invalid_call());
    }
    let s = text_or_null(s)?.ok_or_else(VbaError::invalid_use_of_null)?;
    let delimiter = match given(delimiter) {
        None => VbaString::from(" "),
        Some(d) => text_or_null(d)?.ok_or_else(VbaError::invalid_use_of_null)?,
    };
    if s.is_empty() || limit == 0 {
        return Ok(string_array(Vec::new()));
    }
    if delimiter.is_empty() || limit == 1 {
        return Ok(string_array(vec![s]));
    }
    let (hay, needle) = (fold(&s, mode), fold(&delimiter, mode));
    let mut parts = Vec::new();
    let mut i = 0;
    while let Some(at) = position(hay.units(), needle.units(), i) {
        if limit != -1 && parts.len() as i32 == limit - 1 {
            break;
        }
        parts.push(s.slice(i, at));
        i = at + needle.len();
    }
    parts.push(s.slice(i, s.len()));
    Ok(string_array(parts))
}

/// `Join(array[, delimiter])`: a one-dimensional array's items as text; error 5 for any other array.
pub fn join(array: &Variant, delimiter: Option<&Variant>) -> VbaResult<Variant> {
    let Variant::Array(array) = array else { return Err(VbaError::type_mismatch()) };
    // An array without a size gives an empty text; one of numbers, dates or logicals isn't joined.
    let is_joined = matches!(array.element, VbaType::Variant | VbaType::String | VbaType::FixedString(_) | VbaType::Object);
    if array.dimensions() > 1 || !is_joined {
        return Err(VbaError::invalid_call());
    }
    let delimiter = match given(delimiter) {
        None => VbaString::from(" "),
        Some(d) => to_text(d)?,
    };
    let mut out = VbaString::new();
    for (k, item) in array.items.iter().enumerate() {
        if k > 0 {
            out.push(&delimiter);
        }
        out.push(&to_text(item)?);
    }
    Ok(string(out))
}

/// `StrComp(a, b[, compare])`: -1, 0 or 1 as an Integer; Null with a Null.
pub fn str_comp(a: &Variant, b: &Variant, mode: CompareMode) -> VbaResult<Variant> {
    let (Some(a), Some(b)) = (text_or_null(a)?, text_or_null(b)?) else { return Ok(Variant::Null) };
    Ok(Variant::Integer(compare_text(&a, &b, mode) as i16))
}

fn trim_units(s: &VbaString, front: bool, back: bool) -> VbaString {
    let units = s.units();
    let mut from = 0;
    let mut to = units.len();
    if front {
        while from < to && units[from] == u16::from(b' ') {
            from += 1;
        }
    }
    if back {
        while to > from && units[to - 1] == u16::from(b' ') {
            to -= 1;
        }
    }
    s.slice(from, to)
}

fn map_text(value: &Variant, f: impl Fn(&VbaString) -> VbaString) -> VbaResult<Variant> {
    Ok(match text_or_null(value)? {
        None => Variant::Null,
        Some(s) => string(f(&s)),
    })
}

/// `Trim(s)`: removes spaces (U+0020 only, not tabs or non-breaking spaces).
pub fn trim(s: &Variant) -> VbaResult<Variant> {
    map_text(s, |s| trim_units(s, true, true))
}

pub fn ltrim(s: &Variant) -> VbaResult<Variant> {
    map_text(s, |s| trim_units(s, true, false))
}

pub fn rtrim(s: &Variant) -> VbaResult<Variant> {
    map_text(s, |s| trim_units(s, false, true))
}

/// `UCase(s)`: letters mapped one to one (`UCase("ß")` is "ß").
pub fn ucase(s: &Variant) -> VbaResult<Variant> {
    map_text(s, VbaString::to_upper)
}

pub fn lcase(s: &Variant) -> VbaResult<Variant> {
    map_text(s, VbaString::to_lower)
}

/// `Space(n)`.
pub fn space(n: &Variant) -> VbaResult<Variant> {
    Ok(string(VbaString::from_units(vec![u16::from(b' '); count(n)?])))
}

/// `String(n, character)`: the first character of a string, or a character
/// code (modulo 256, through the ANSI code page), repeated.
pub fn string_of(n: &Variant, character: &Variant) -> VbaResult<Variant> {
    let n = count(n)?;
    let unit = match character.default_value() {
        Variant::Null => return Ok(Variant::Null),
        Variant::String(s) => *s.units().first().ok_or_else(VbaError::invalid_call)?,
        other => ansi::to_unit(c_lng(&other)?.rem_euclid(256) as u8),
    };
    Ok(string(VbaString::from_units(vec![unit; n])))
}

/// `Chr(n)`: the character of an ANSI code (Windows-1252: 128 is "€"); error
/// 5 outside 0 to 255.
pub fn chr(n: &Variant) -> VbaResult<Variant> {
    let n = c_lng(n)?;
    let byte = u8::try_from(n).map_err(|_| VbaError::invalid_call())?;
    Ok(string(VbaString::from_units(vec![ansi::to_unit(byte)])))
}

/// `ChrW(n)`: the UTF-16 unit `n` (-32768 to 65535; a negative n is n + 65536).
pub fn chr_w(n: &Variant) -> VbaResult<Variant> {
    let n = c_lng(n)?;
    if !(-32768..=65535).contains(&n) {
        return Err(VbaError::invalid_call());
    }
    Ok(string(VbaString::from_units(vec![n as u16])))
}

fn first_unit(s: &Variant) -> VbaResult<u16> {
    let s = text_or_null(s)?.ok_or_else(VbaError::invalid_use_of_null)?;
    s.units().first().copied().ok_or_else(VbaError::invalid_call)
}

/// `Asc(s)`: the ANSI code of the first character ("" is error 5); of a
/// character Windows-1252 lacks, that of the nearest it has, or "?" (63).
pub fn asc(s: &Variant) -> VbaResult<Variant> {
    Ok(Variant::Integer(i16::from(ansi::from_unit(first_unit(s)?))))
}

/// `AscW(s)`: the first UTF-16 unit as a signed Integer (above 32767 is negative).
pub fn asc_w(s: &Variant) -> VbaResult<Variant> {
    Ok(Variant::Integer(first_unit(s)? as i16))
}

/// `StrReverse(s)`: error 94 for Null.
pub fn str_reverse(s: &Variant) -> VbaResult<Variant> {
    let s = text_or_null(s)?.ok_or_else(VbaError::invalid_use_of_null)?;
    Ok(string(VbaString::from_units(s.units().iter().rev().copied().collect())))
}

/// `StrConv(s, conversion)`: `vbUpperCase` (1), `vbLowerCase` (2) and
/// `vbProperCase` (3), which work through the ANSI code page; `vbUnicode` (64)
/// and `vbFromUnicode` (128), between text and ANSI bytes, two to a character.
/// The conversions for East Asian text, and two at once, are error 5, as in
/// Excel with a western code page.
pub fn str_conv(s: &Variant, conversion: &Variant) -> VbaResult<Variant> {
    let conversion = c_lng(conversion)?;
    let Some(s) = text_or_null(s)? else { return Ok(Variant::Null) };
    let ansi_text = |s: VbaString| {
        let units: Vec<u16> = s.units().iter().map(|&u| ansi::to_unit(ansi::from_unit(u))).collect();
        // Kept as it is when nothing changes: it may know how the caller is shown a number.
        if units == s.units() { s } else { VbaString::from_units(units) }
    };
    Ok(string(match conversion {
        0 => s,
        1 => ansi_text(s).to_upper(),
        2 => ansi_text(s).to_lower(),
        3 => ansi_text(s).to_proper(),
        64 => VbaString::from_units(s.bytes().into_iter().map(ansi::to_unit).collect()),
        128 => VbaString::from_bytes(&s.units().iter().map(|&u| ansi::from_unit(u)).collect::<Vec<u8>>()),
        _ => return Err(VbaError::invalid_call()),
    }))
}

/// `Filter(array, match[, include[, compare]])`: the items of a
/// one-dimensional array of Strings or Variants that hold `match` (or, with
/// `include` False, don't), in an array from 0.
pub fn filter(
    array: &Variant, find: &Variant, include: Option<&Variant>, compare: Option<&Variant>, option_compare: CompareMode,
) -> VbaResult<Variant> {
    let Variant::Array(array) = array else { return Err(VbaError::type_mismatch()) };
    if array.dimensions() != 1 || !matches!(array.element, VbaType::String | VbaType::FixedString(_) | VbaType::Variant) {
        return Err(VbaError::type_mismatch());
    }
    let include = given(include).map(c_bool).transpose()?.unwrap_or(true);
    let mode = match given(compare).map(c_lng).transpose()? {
        None => option_compare,
        Some(0) => CompareMode::Binary,
        Some(1 | 3..) => CompareMode::Text,
        Some(_) => return Err(VbaError::invalid_call()),
    };
    let find = fold(&to_text(&find.default_value())?, mode);
    let mut kept = Vec::new();
    for item in array.items.iter() {
        let text = to_text(&item.default_value())?;
        if position(fold(&text, mode).units(), find.units(), 0).is_some() == include {
            kept.push(text);
        }
    }
    Ok(string_array(kept))
}

/// `LenB(x)`: the bytes of `CStr(x)`, two to a character.
pub fn len_b(value: &Variant) -> VbaResult<Variant> {
    Ok(text_or_null(value)?.map_or(Variant::Null, |s| Variant::Long(s.byte_len() as i32)))
}

/// `LeftB(s, n)`: the first `n` bytes.
pub fn left_b(s: &Variant, n: &Variant) -> VbaResult<Variant> {
    let n = count(n)?;
    Ok(text_or_null(s)?.map_or(Variant::Null, |s| string(s.slice_bytes(0, n))))
}

/// `RightB(s, n)`: the last `n` bytes.
pub fn right_b(s: &Variant, n: &Variant) -> VbaResult<Variant> {
    let n = count(n)?;
    Ok(text_or_null(s)?.map_or(Variant::Null, |s| string(s.slice_bytes(s.byte_len().saturating_sub(n), usize::MAX))))
}

/// `MidB(s, start[, length])`, counted in bytes.
pub fn mid_b(s: &Variant, start: &Variant, length: Option<&Variant>) -> VbaResult<Variant> {
    let from = count(start)?.checked_sub(1).ok_or_else(VbaError::invalid_call)?;
    let length = given(length).map(count).transpose()?;
    let to = length.map_or(usize::MAX, |n| from.saturating_add(n));
    Ok(text_or_null(s)?.map_or(Variant::Null, |s| string(s.slice_bytes(from, to))))
}

/// `InStrB([start,] s, find)`: the position in bytes. It always compares the
/// bytes, whatever the compare argument says.
pub fn instr_b(start: Option<&Variant>, s: &Variant, find: &Variant) -> VbaResult<Variant> {
    let start = given(start).map(count).transpose()?.unwrap_or(1);
    let from = start.checked_sub(1).ok_or_else(VbaError::invalid_call)?;
    let (Some(s), Some(find)) = (text_or_null(s)?, text_or_null(find)?) else { return Ok(Variant::Null) };
    let (s, find) = (s.bytes(), find.bytes());
    if s.is_empty() || find.is_empty() {
        return Ok(Variant::Long(if s.is_empty() || start > s.len() + 1 { 0 } else { start as i32 }));
    }
    let at = s.get(from..).and_then(|rest| rest.windows(find.len()).position(|w| w == find));
    Ok(Variant::Long(at.map_or(0, |i| (from + i) as i32 + 1)))
}

/// `AscB(s)`: the first byte.
pub fn asc_b(s: &Variant) -> VbaResult<Variant> {
    let s = text_or_null(s)?.ok_or_else(VbaError::invalid_use_of_null)?;
    s.bytes().first().map(|b| Variant::Byte(*b)).ok_or_else(VbaError::invalid_call)
}

/// `ChrB(n)`: a string of one byte.
pub fn chr_b(n: &Variant) -> VbaResult<Variant> {
    let byte = u8::try_from(c_lng(n)?).map_err(|_| VbaError::invalid_call())?;
    Ok(string(VbaString::from_bytes(&[byte])))
}

/// `Partition(number, start, stop, interval)`: the range `number` is in, as
/// `" 10: 19"`, each side as wide as the widest it can be.
pub fn partition(number: &Variant, start: &Variant, stop: &Variant, interval: &Variant) -> VbaResult<Variant> {
    let mut values = [0i64; 4];
    for (value, argument) in values.iter_mut().zip([number, start, stop, interval]) {
        let argument = argument.default_value();
        if argument.is_null() {
            return Ok(Variant::Null);
        }
        *value = i64::from(c_lng(&argument)?);
    }
    let [number, start, stop, interval] = values;
    if start < 0 || stop <= start || interval < 1 {
        return Err(VbaError::invalid_call());
    }
    let width = (start - 1).to_string().len().max((stop + 1).to_string().len());
    let text = if number < start {
        format!("{:width$}:{:>width$}", "", start - 1)
    } else if number > stop {
        format!("{:>width$}:{:width$}", stop + 1, "")
    } else {
        let low = start + (number - start) / interval * interval;
        format!("{low:>width$}:{:>width$}", (low + interval - 1).min(stop))
    };
    Ok(string(VbaString::from(text)))
}

/// One element of a `Like` pattern.
enum Token {
    One,
    Any,
    Digit,
    Unit(u16),
    Set { negate: bool, ranges: Vec<(u16, u16)> },
}

fn pattern(p: &[u16]) -> VbaResult<Vec<Token>> {
    let bad = || VbaError::new(93);
    let mut tokens = Vec::new();
    let mut i = 0;
    while i < p.len() {
        let unit = p[i];
        i += 1;
        tokens.push(match unit {
            0x3F => Token::One,   // ?
            0x2A => Token::Any,   // *
            0x23 => Token::Digit, // #
            0x5B => {
                // [
                let close = p[i..].iter().position(|&u| u == 0x5D).ok_or_else(bad)? + i;
                let mut body = &p[i..close];
                i = close + 1;
                let negate = body.first() == Some(&0x21);
                if negate {
                    body = &body[1..];
                }
                let mut ranges = Vec::new();
                let mut k = 0;
                while k < body.len() {
                    if k + 2 < body.len() && body[k + 1] == 0x2D {
                        if body[k] > body[k + 2] {
                            return Err(bad());
                        }
                        ranges.push((body[k], body[k + 2]));
                        k += 3;
                    } else {
                        ranges.push((body[k], body[k]));
                        k += 1;
                    }
                }
                if ranges.is_empty() && !negate {
                    // `[]` matches the empty string: it consumes nothing.
                    continue;
                }
                Token::Set { negate, ranges }
            }
            other => Token::Unit(other),
        });
    }
    Ok(tokens)
}

fn matches_one(token: &Token, unit: u16) -> bool {
    match token {
        Token::One => true,
        Token::Any => false,
        Token::Digit => (0x30..=0x39).contains(&unit),
        Token::Unit(u) => *u == unit,
        Token::Set { negate, ranges } => ranges.iter().any(|&(lo, hi)| (lo..=hi).contains(&unit)) != *negate,
    }
}

/// `s Like pattern`: `?` one character, `*` any run, `#` a digit, `[a-c]`,
/// `[!a-c]`, `[*]` a literal. Case-insensitive under `Option Compare Text`.
/// Null with a Null; error 93 for a bad pattern.
pub fn like(s: &Variant, pattern_text: &Variant, mode: CompareMode) -> VbaResult<Variant> {
    let (Some(s), Some(p)) = (text_or_null(s)?, text_or_null(pattern_text)?) else { return Ok(Variant::Null) };
    let (s, p) = (fold(&s, mode), fold(&p, mode));
    let tokens = pattern(p.units())?;
    let text = s.units();
    // reachable[j]: the first j units of the text are matched by the tokens so far.
    let mut reachable = vec![false; text.len() + 1];
    reachable[0] = true;
    for token in &tokens {
        let mut next = vec![false; text.len() + 1];
        if matches!(token, Token::Any) {
            let mut seen = false;
            for j in 0..=text.len() {
                seen |= reachable[j];
                next[j] = seen;
            }
        } else {
            for j in 0..text.len() {
                if reachable[j] && matches_one(token, text[j]) {
                    next[j + 1] = true;
                }
            }
        }
        reachable = next;
    }
    Ok(Variant::Boolean(reachable[text.len()]))
}

#[cfg(test)]
mod fixed_tests {
    use super::*;

    #[test]
    fn fixed_length_strings_pad_and_cut() {
        assert_eq!(fixed(&"ab".into(), 4), Ok("ab  ".into()));
        assert_eq!(fixed(&"abcdef".into(), 4), Ok("abcd".into()));
        assert_eq!(fixed(&Variant::Double(1.5), 4), Ok("1.5 ".into()));
        assert_eq!(fixed(&Variant::Null, 4), Err(VbaError::invalid_use_of_null()));
        assert_eq!(rset(&"12345".into(), &"ab".into()), Ok("   ab".into()));
        assert_eq!(rset(&"123".into(), &"abcd".into()), Ok("abc".into()));
        assert_eq!(lset(&"12345".into(), &"ab".into()), Ok("ab   ".into()));
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn s(text: &str) -> Variant {
        Variant::from(text)
    }

    #[test]
    fn positions_count_utf16_units() {
        assert_eq!(len(&s("😀")), Ok(Variant::Long(2)));
        assert_eq!(mid(&s("abc"), &4.0.into(), None), Ok(s("")));
        assert_eq!(mid(&s("abc"), &0.0.into(), None), Err(VbaError::invalid_call()));
        assert_eq!(left(&s("abcdef"), &2.5.into()), Ok(s("ab")));
    }

    #[test]
    fn instr_edges() {
        let b = CompareMode::Binary;
        assert_eq!(instr(None, &s("abc"), &s(""), b), Ok(Variant::Long(1)));
        assert_eq!(instr(None, &s(""), &s(""), b), Ok(Variant::Long(0)));
        assert_eq!(instr(Some(&7.0.into()), &s("abcabc"), &s(""), b), Ok(Variant::Long(7)));
        assert_eq!(instr_rev(&s("abcabc"), &s("bc"), Some(&5.0.into()), b), Ok(Variant::Long(2)));
    }

    #[test]
    fn replace_and_split() {
        let b = CompareMode::Binary;
        assert_eq!(replace(&s("aaa"), &s("a"), &s("b"), Some(&2.0.into()), None, b), Ok(s("bb")));
        assert_eq!(replace(&s("aaaa"), &s("aa"), &s("b"), None, None, b), Ok(s("bb")));
        let parts = split(&s("a,,b,"), Some(&s(",")), None, b).and_then(|p| join(&p, Some(&s("|"))));
        assert_eq!(parts, Ok(s("a||b|")));
    }

    #[test]
    fn like_patterns() {
        let t = |text: &str, p: &str| like(&s(text), &s(p), CompareMode::Binary);
        assert_eq!(t("a*c", "a[*]c"), Ok(Variant::Boolean(true)));
        assert_eq!(t("-", "[-a]"), Ok(Variant::Boolean(true)));
        assert_eq!(t("", "?"), Ok(Variant::Boolean(false)));
        assert_eq!(t("ABC", "a*"), Ok(Variant::Boolean(false)));
        assert_eq!(like(&s("B"), &s("[a-c]"), CompareMode::Text), Ok(Variant::Boolean(true)));
    }

    #[test]
    fn character_codes() {
        assert_eq!(chr(&128.0.into()), Ok(s("€")));
        assert_eq!(asc(&s("€")), Ok(Variant::Integer(128)));
        assert_eq!(asc_w(&s("가")), Ok(Variant::Integer(-21504)));
        assert_eq!(chr_w(&65536.0.into()), Err(VbaError::invalid_call()));
    }
}
