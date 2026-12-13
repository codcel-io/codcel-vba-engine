//! VBA strings: sequences of UTF-16 code units, as VBA keeps them.
//!
//! `Len`, `Mid`, `InStr` and the rest count code units, so an emoji is two
//! characters, and `Mid("a😀b", 2, 1)` is half of it: a lone surrogate, which
//! a Rust `String` can't hold. Converted code that walks a string with
//! `Mid(s, i, 1)` and joins the pieces back must get the emoji back, so the
//! units are kept as they are and only turned into text (lossily, for a lone
//! surrogate) at the boundary.
//!
//! Text made from a number or a date can also remember how the caller's
//! locale writes it ([`VbaString::shown_as`]), when that isn't the locale the
//! VBA runs in (see [`crate::settings`]). The VBA never sees it: `Len`, `=`,
//! `CDbl` and the rest use the units. It only replaces them in the text the
//! function returns ([`VbaString::to_shown_string`]). It stays with its piece
//! of the text through `&`, and is dropped when the piece is cut or changed.

use std::cmp::Ordering;
use std::fmt;
use std::hash::{Hash, Hasher};

/// Units `at..at + len` of a string, and the caller's text for them.
#[derive(Clone)]
struct Shown {
    at: usize,
    len: usize,
    units: Vec<u16>,
}

#[derive(Clone, Default)]
pub struct VbaString {
    units: Vec<u16>,
    /// In order, without overlaps. None in most strings, so a string stays small.
    #[allow(clippy::box_collection)]
    shown: Option<Box<Vec<Shown>>>,
}

impl VbaString {
    pub fn new() -> Self {
        Self::default()
    }

    pub fn from_units(units: Vec<u16>) -> Self {
        Self { units, shown: None }
    }

    /// This text, shown to the caller as `text`.
    pub fn shown_as(self, text: &str) -> Self {
        let units: Vec<u16> = text.encode_utf16().collect();
        if units == self.units || self.units.is_empty() {
            return Self::from_units(self.units);
        }
        let shown = Shown { at: 0, len: self.units.len(), units };
        Self { units: self.units, shown: Some(Box::new(vec![shown])) }
    }

    /// This text, shown to the caller as it is.
    pub fn shown_as_is(self) -> Self {
        Self::from_units(self.units)
    }

    pub fn units(&self) -> &[u16] {
        &self.units
    }

    /// The number of UTF-16 code units (`Len`).
    pub fn len(&self) -> usize {
        self.units.len()
    }

    pub fn is_empty(&self) -> bool {
        self.units.is_empty()
    }

    /// The text, with a lone surrogate as U+FFFD.
    pub fn to_string_lossy(&self) -> String {
        String::from_utf16_lossy(&self.units)
    }

    /// The text as the caller is shown it.
    pub fn to_shown_string(&self) -> String {
        let Some(shown) = &self.shown else { return self.to_string_lossy() };
        let mut units = Vec::with_capacity(self.len());
        let mut from = 0;
        for piece in shown.iter() {
            units.extend_from_slice(&self.units[from..piece.at]);
            units.extend_from_slice(&piece.units);
            from = piece.at + piece.len;
        }
        units.extend_from_slice(&self.units[from..]);
        String::from_utf16_lossy(&units)
    }

    pub fn push(&mut self, other: &VbaString) {
        self.push_slice(other, 0, other.len());
    }

    /// Adds units `from..to` of `other` (within it).
    pub fn push_slice(&mut self, other: &VbaString, from: usize, to: usize) {
        let start = self.len();
        self.units.extend_from_slice(&other.units[from..to]);
        if let Some(shown) = &other.shown {
            let whole = shown.iter().filter(|p| p.at >= from && p.at + p.len <= to);
            let moved: Vec<Shown> = whole.map(|p| Shown { at: p.at - from + start, ..p.clone() }).collect();
            if !moved.is_empty() {
                self.shown.get_or_insert_default().extend(moved);
            }
        }
    }

    pub fn concat(&self, other: &VbaString) -> VbaString {
        let mut out = Self::from_units(Vec::with_capacity(self.len() + other.len()));
        out.push(self);
        out.push(other);
        out
    }

    /// Units `from..to` (0-based, clipped to the string).
    pub fn slice(&self, from: usize, to: usize) -> VbaString {
        let to = to.min(self.len());
        let from = from.min(to);
        let mut out = Self::from_units(Vec::with_capacity(to - from));
        out.push_slice(self, from, to);
        out
    }

    /// Maps each character with `f` when it gives exactly one character (so
    /// `UCase("ß")` stays "ß", as in VBA); a lone surrogate is kept.
    pub fn map_chars(&self, f: impl Fn(char) -> Option<char>) -> VbaString {
        let units = map_units(&self.units, &f);
        if units.len() != self.units.len() {
            return Self::from_units(units);
        }
        let shown = self.shown.as_ref().map(|shown| {
            Box::new(shown.iter().map(|p| Shown { units: map_units(&p.units, &f), ..p.clone() }).collect())
        });
        Self { units, shown }
    }

    /// Lower case for `Option Compare Text`, `UCase`/`LCase`.
    pub fn to_lower(&self) -> VbaString {
        self.map_chars(|c| single(c.to_lowercase()))
    }

    pub fn to_upper(&self) -> VbaString {
        self.map_chars(|c| single(c.to_uppercase()))
    }
}

fn map_units(units: &[u16], f: &impl Fn(char) -> Option<char>) -> Vec<u16> {
    let mut out = Vec::with_capacity(units.len());
    for decoded in char::decode_utf16(units.iter().copied()) {
        match decoded {
            Ok(c) => {
                let mapped = f(c).unwrap_or(c);
                let mut buffer = [0u16; 2];
                out.extend_from_slice(mapped.encode_utf16(&mut buffer));
            }
            Err(e) => out.push(e.unpaired_surrogate()),
        }
    }
    out
}

/// Strings are equal, ordered and hashed by their units alone.
impl PartialEq for VbaString {
    fn eq(&self, other: &Self) -> bool {
        self.units == other.units
    }
}

impl Eq for VbaString {}

impl Hash for VbaString {
    fn hash<H: Hasher>(&self, state: &mut H) {
        self.units.hash(state);
    }
}

fn single(mut mapping: impl Iterator<Item = char>) -> Option<char> {
    let first = mapping.next()?;
    mapping.next().is_none().then_some(first)
}

/// Binary order: by code unit, as `Option Compare Binary`.
impl Ord for VbaString {
    fn cmp(&self, other: &Self) -> Ordering {
        self.units.cmp(&other.units)
    }
}

impl PartialOrd for VbaString {
    fn partial_cmp(&self, other: &Self) -> Option<Ordering> {
        Some(self.cmp(other))
    }
}

impl From<&str> for VbaString {
    fn from(s: &str) -> Self {
        Self::from_units(s.encode_utf16().collect())
    }
}

impl From<String> for VbaString {
    fn from(s: String) -> Self {
        Self::from(s.as_str())
    }
}

impl From<&String> for VbaString {
    fn from(s: &String) -> Self {
        Self::from(s.as_str())
    }
}

impl fmt::Display for VbaString {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        f.write_str(&self.to_string_lossy())
    }
}

impl fmt::Debug for VbaString {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        write!(f, "{:?}", self.to_string_lossy())
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn units_survive_a_split_emoji() {
        let s = VbaString::from("a😀b");
        assert_eq!(s.len(), 4);
        let rejoined = s.slice(0, 2).concat(&s.slice(2, 4));
        assert_eq!(rejoined.to_string_lossy(), "a😀b");
    }

    #[test]
    fn case_maps_one_to_one() {
        assert_eq!(VbaString::from("ß").to_upper().to_string_lossy(), "ß");
        assert_eq!(VbaString::from("äÖé").to_upper().to_string_lossy(), "ÄÖÉ");
    }

    #[test]
    fn the_callers_text_stays_with_its_piece() {
        let price = VbaString::from("1,5").shown_as("1.5");
        let text = VbaString::from("a ").concat(&price).concat(&VbaString::from(" b"));
        assert_eq!(text, VbaString::from("a 1,5 b"));
        assert_eq!(text.len(), 7);
        assert_eq!(text.to_string_lossy(), "a 1,5 b");
        assert_eq!(text.to_shown_string(), "a 1.5 b");
        assert_eq!(text.slice(2, 5).to_shown_string(), "1.5");
        assert_eq!(text.slice(1, 99).to_shown_string(), " 1.5 b");
        // Cut through, the piece is the VBA's own text.
        assert_eq!(text.slice(0, 4).to_shown_string(), "a 1,");
        assert_eq!(text.concat(&text).to_shown_string(), "a 1.5 ba 1.5 b");
        assert_eq!(VbaString::from("mai").shown_as("may").to_upper().to_shown_string(), "MAY");
    }
}
