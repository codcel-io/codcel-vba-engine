//! `Range.TextToColumns` in a macro: the texts of a column parted at characters or at places, each part
//! then read as if typed, kept as text, or read as a date with its day, month and year in a given order.
//! Excel goes on with the characters of the last time, also in another macro.

use super::moves::{areas, failed, Content, Put};
use super::shift::meet;
use super::select::{flag, whole, ONE_AREA};
use super::{Area, LiveSheet, Look, Place};
use crate::convert::{c_lng, c_str};
use crate::entry::{is_formula, is_sum, ordered_date, plain_or_money, Ordered};
use crate::error::VbaResult;
use crate::objects::bind;
use crate::range::application_error;
use crate::variant::{Object, Range, Sheet, Variant, MAX_COLUMNS};
use std::collections::BTreeMap;

const DELIMITED: i32 = 1;
const FIXED_WIDTH: i32 = 2;
const GENERAL: i32 = 1;
const TEXT: i32 = 2;
const SKIP: i32 = 9;
/// `xlEMDFormat`, the last of them.
const LAST_TYPE: i32 = 10;
const NO_QUALIFIER: i32 = -4142;

const ONE_COLUMN: &str = "Microsoft Excel can convert only one column at a time. The range can be many rows tall but no more than one column wide. Try again by selecting cells in one column only.";

/// Where the last `TextToColumns` parted texts.
#[derive(Debug, Clone, PartialEq)]
pub(super) struct Parting {
    /// Tab, semicolon, comma, space and the other character.
    at: [bool; 5],
    other: Option<char>,
    qualifier: Option<char>,
    together: bool,
}

impl Default for Parting {
    fn default() -> Self {
        Parting { at: [true, false, false, false, false], other: None, qualifier: Some('"'), together: false }
    }
}

impl Parting {
    fn is_delimiter(&self, c: char) -> bool {
        match c {
            '\t' if self.at[0] => true,
            ';' if self.at[1] => true,
            ',' if self.at[2] => true,
            ' ' if self.at[3] => true,
            c => self.at[4] && self.other == Some(c),
        }
    }

    fn parts(&self, text: &str) -> Vec<String> {
        let mut parts = Vec::new();
        let mut rest = text.chars().peekable();
        loop {
            let mut part = String::new();
            if self.qualifier.is_some() && rest.peek().copied() == self.qualifier {
                rest.next();
                while let Some(c) = rest.next() {
                    if Some(c) != self.qualifier {
                        part.push(c);
                    } else if rest.peek().copied() == self.qualifier {
                        part.extend(rest.next());
                    } else {
                        break;
                    }
                }
            }
            while let Some(c) = rest.next_if(|c| !self.is_delimiter(*c)) {
                part.push(c);
            }
            parts.push(part);
            if rest.next().is_none() {
                return parts;
            }
            while self.together && rest.next_if(|c| self.is_delimiter(*c)).is_some() {}
        }
    }
}

/// The parts of a text that start at `starts`, without the blanks around them.
fn parts_at(text: &str, starts: &[i32]) -> Vec<String> {
    let chars: Vec<char> = text.chars().collect();
    let place = |start: i32| usize::try_from(start).unwrap_or(0).min(chars.len());
    let ends = starts.iter().skip(1).map(|start| place(*start)).chain([chars.len()]);
    let cut = |(start, end): (&i32, usize)| chars[place(*start)..end].iter().collect::<String>().trim_matches(' ').to_string();
    starts.iter().zip(ends).map(cut).collect()
}

/// `FieldInfo:=Array(Array(1, 2), Array(2, 4))`, or `Array(1, 2)` for one: the type by the number of the column, or by
/// the place where it starts.
fn types_of(given: &Variant) -> VbaResult<BTreeMap<i32, i32>> {
    let Variant::Array(array) = given.default_value() else { return Err(application_error()) };
    let items: Vec<Variant> = array.items.iter().map(Variant::default_value).collect();
    let pair = |items: &[Variant]| match items {
        [at, kind] => Ok((c_lng(at)?, c_lng(kind)?)),
        _ => Err(application_error()),
    };
    let types: BTreeMap<i32, i32> = if items.iter().any(|item| matches!(item, Variant::Array(_))) {
        let each = |item: &Variant| match item {
            Variant::Array(array) => pair(&array.items.iter().map(Variant::default_value).collect::<Vec<_>>()),
            _ => Err(application_error()),
        };
        items.iter().map(each).collect::<VbaResult<_>>()?
    } else if array.bounds.len() == 1 {
        [pair(&items)?].into()
    } else {
        return Err(refused("with a FieldInfo of two dimensions"));
    };
    if types.values().any(|kind| !(GENERAL..=LAST_TYPE).contains(kind)) {
        return Err(refused("with a FieldInfo that has another type than 1 to 10"));
    }
    Ok(types)
}

fn refused(what: &str) -> crate::error::VbaError {
    failed(&format!("Codcel can't part these texts into columns {what}"))
}

fn first_char(value: &Option<Variant>) -> VbaResult<Option<char>> {
    let Some(value) = value else { return Ok(None) };
    Ok(c_str(&value.default_value())?.to_string_lossy().chars().next())
}

/// How numbers are written in the texts.
struct Numbers {
    decimal: char,
    thousands: char,
    minus_after: bool,
}

impl Numbers {
    /// The text as VBA would type it; None for one that then is no number, though it looks like one.
    fn typed(&self, text: &str) -> Option<String> {
        let mut typed = text.to_string();
        if (self.decimal, self.thousands) != ('.', ',') {
            let swap = |c: char| match c {
                c if c == self.decimal => '.',
                c if c == self.thousands => ',',
                '.' | ',' => '\0',
                c => c,
            };
            typed = text.chars().map(swap).collect();
        }
        if self.minus_after {
            if let Some(rest) = typed.trim_end_matches(' ').strip_suffix('-').filter(|rest| !rest.trim_start_matches(' ').starts_with(['-', '+', '('])) {
                typed = format!("-{}", rest.trim_matches(' '));
            }
        }
        if plain_or_money(&typed) {
            return Some(typed);
        }
        (!plain_or_money(text)).then(|| text.to_string())
    }
}

/// Whether Excel can't read the text as a formula, and so keeps it as text.
fn is_broken(formula: &str) -> bool {
    let (mut depth, mut in_text) = (0, false);
    for c in formula.chars() {
        match c {
            '"' => in_text = !in_text,
            '(' if !in_text => depth += 1,
            ')' if !in_text => depth -= 1,
            _ => {}
        }
        if depth < 0 {
            return true;
        }
    }
    in_text || depth != 0
}

impl LiveSheet {
    /// `r.TextToColumns(…)`. It raises no `Change` event.
    pub(super) fn text_to_columns(&self, range: &Range, args: Vec<Variant>, named: Vec<(&str, Variant)>) -> VbaResult<()> {
        let names = [
            "destination", "datatype", "textqualifier", "consecutivedelimiter", "tab", "semicolon", "comma", "space", "other", "otherchar",
            "fieldinfo", "decimalseparator", "thousandsseparator", "trailingminusnumbers",
        ];
        let slots = bind(&names, args, named)?;
        let [area] = areas(range)?[..] else { return Err(failed(ONE_AREA)) };
        if area.1 != area.3 {
            return Err(failed(ONE_COLUMN));
        }
        let area = self.book.in_use(self.at, area);
        if self.book.check_no_arrays(self.at, area).is_err() {
            return Err(failed("Codcel can't split the texts of an array formula"));
        }
        let from = match slots[0].as_ref() {
            None => (area.0, area.1),
            // On another sheet, Excel takes the same cells of this one.
            Some(Variant::Object(Object::Range(to))) => areas(to)?.first().map(|to| (to.0, to.1)).ok_or_else(application_error)?,
            Some(_) => return Err(application_error()),
        };
        let types = slots[10].as_ref().map(types_of).transpose()?;
        let numbers = Numbers {
            decimal: first_char(&slots[11])?.unwrap_or('.'),
            thousands: first_char(&slots[12])?.unwrap_or(','),
            minus_after: flag(&slots[13], false)?,
        };
        let mut parting = self.book.state().parting.clone();
        for (slot, at) in (4..9).zip(0..) {
            parting.at[at] = flag(&slots[slot], parting.at[at])?;
        }
        parting.other = first_char(&slots[9])?.or(parting.other);
        parting.together = flag(&slots[3], parting.together)?;
        parting.qualifier = match slots[2].as_ref().map(|_| whole(&slots[2], 1)).transpose()? {
            None => parting.qualifier,
            Some(1) => Some('"'),
            Some(2) => Some('\''),
            Some(NO_QUALIFIER) => None,
            Some(_) => return Err(application_error()),
        };
        let is_fixed = match whole(&slots[1], DELIMITED)? {
            DELIMITED => false,
            FIXED_WIDTH => true,
            _ => return Err(application_error()),
        };
        if is_fixed && types.as_ref().is_none_or(|types| types.keys().next() != Some(&0)) {
            return Err(refused("of a fixed width without a FieldInfo that starts at 0: Excel guesses them"));
        }
        let types = types.unwrap_or_default();
        let (starts, kinds): (Vec<i32>, Vec<i32>) = types.into_iter().unzip();
        let mut rows = Vec::new();
        for row in area.0..=area.2 {
            let at = (row, area.1);
            if !self.book.is_used(self.at, at) {
                rows.push(Vec::new());
                continue;
            }
            if numbers.decimal != '.' && !matches!(self.cell(row, area.1)?, Variant::String(_)) {
                return Err(refused("with another DecimalSeparator where a cell isn't a text"));
            }
            let text = self.edited(at)?;
            let parts = if is_fixed { parts_at(&text, &starts) } else { parting.parts(&text) };
            // The first type is of the first column, whatever number it has.
            let typed = parts.into_iter().enumerate().map(|(i, part)| (part, kinds.get(i).copied().unwrap_or(GENERAL)));
            rows.push(typed.filter(|(_, kind)| *kind != SKIP).collect::<Vec<_>>());
        }
        if rows.iter().all(Vec::is_empty) {
            return Err(failed("No data was selected to parse."));
        }
        let width = rows.iter().map(Vec::len).max().unwrap_or(0).min(MAX_COLUMNS as usize - from.1 as usize + 1);
        let block = (from.0, from.1, from.0 + (area.2 - area.0), from.1 + width.max(1) as u32 - 1);
        self.check_parted(area, block)?;
        self.book.state().parting = parting;
        self.book.state().copied = None;
        for (row, parts) in (block.0..).zip(rows) {
            let mut parts = parts.into_iter();
            for column in (block.1..=block.3).take(width) {
                match parts.next().filter(|(part, _)| !part.is_empty()) {
                    Some((part, kind)) => self.put_part((row, column), &part, kind, &numbers)?,
                    None if self.book.is_used(self.at, (row, column)) => self.book.change(self.at, (row, column), |look| Ok((Variant::Empty, look)))?,
                    None => {}
                }
            }
        }
        self.book.tables_follow(self.at, &[block], super::tables::By::Pasting)
    }

    /// An error for cells whose parts Excel puts in another way.
    fn check_parted(&self, from: Area, block: Area) -> VbaResult<()> {
        let is_merged = self.book.state().sheets[self.at].merged
            || self.book.shown_facts(|facts| facts.merged(self.name())).iter().any(|merged| meet(merged, &block) || meet(merged, &from));
        if is_merged {
            return Err(refused("where cells are merged"));
        }
        let shown = self.book.hidden(self.at, |hidden| hidden.filtered_part(from));
        if shown.is_some_and(|shown| shown != from) {
            return Err(refused("while a filter hides some of them"));
        }
        for table in self.book.names().tables.iter().filter(|table| table.on == self.at) {
            let (whole, body) = (table.table.area, table.body());
            let around = (whole.0, whole.1, whole.2 + 1, whole.3 + 1);
            let is_in = !table.table.empty && body.0 <= block.0 && block.2 <= body.2 && body.1 <= block.1 && block.3 <= body.3;
            if meet(&around, &block) && !is_in {
                return Err(refused(&format!("in or beside cells of the table {}, unless they are all in its rows", table.table.name)));
            }
        }
        Ok(())
    }

    fn put_part(&self, at: Place, part: &str, kind: i32, numbers: &Numbers) -> VbaResult<()> {
        let cell = (at.0, at.1, at.0, at.1);
        let put = |value: Variant, look: Option<Look>| self.book.put(self.at, vec![Put { at, content: Some(Content::Value(value)), look }]);
        if kind == TEXT {
            put(Variant::from(part), Some(Look::Text))?;
            self.book.note_format(self.at, cell, "@");
            return Ok(());
        }
        let old = self.book.look(&mut self.book.state().sheets[self.at], self.at, at);
        if kind != GENERAL {
            match ordered_date(part, kind) {
                Ordered::Date(serial, format) => {
                    put(Variant::Double(serial), Some(Look::Date))?;
                    self.book.note_format(self.at, cell, format);
                    return Ok(());
                }
                Ordered::Unknown => return Err(refused(&format!("with a date in {part}, which Excel reads in a way of its own"))),
                Ordered::None => {}
            }
        }
        let Some(typed) = numbers.typed(part) else { return put(Variant::from(part), None) };
        if is_sum(&typed) {
            return Err(refused(&format!("with {part}, which Excel calculates")));
        }
        if typed.starts_with('\'') || (is_formula(&typed) && is_broken(&typed)) {
            return put(Variant::from(part), None);
        }
        // In a cell with the format of a text the part is a number too, and the cell keeps that format.
        if old == Look::Text {
            self.book.set_looks(self.at, cell, Look::General);
        }
        self.write_cell(at, &Variant::from(typed.as_str()), super::Written::default(), None, at)?;
        if old == Look::Text && self.book.look(&mut self.book.state().sheets[self.at], self.at, at) == Look::General {
            self.book.set_looks(self.at, cell, Look::Text);
        }
        Ok(())
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn texts_part_as_in_excel() {
        let of = |text: &str, change: fn(&mut Parting)| {
            let mut parting = Parting { at: [true, true, false, false, false], ..Parting::default() };
            change(&mut parting);
            parting.parts(text).join("|")
        };
        assert_eq!(of("a;b\tc", |_| ()), "a|b|c");
        assert_eq!(of("\"q;r\";5", |_| ()), "q;r|5");
        assert_eq!(of("\"a\"\"b\";\"c\"d;e\"f", |_| ()), "a\"b|cd|e\"f");
        assert_eq!(of("\"abc;d", |_| ()), "abc;d");
        assert_eq!(of("\"q;r\"", |p| p.qualifier = None), "\"q|r\"");
        assert_eq!(of(";;a;;b;;", |p| p.together = true), "|a|b|");
        assert_eq!(of(";;a;", |_| ()), "||a|");
        assert_eq!(of("a|b;c", |p| (p.at[4], p.other) = (true, Some('|'))), "a|b|c");
        assert_eq!(parts_at("ab12  34567 8", &[0, 4, 10]), ["ab12", "3456", "7 8"]);
        assert_eq!(parts_at("ab", &[0, 4, 10]), ["ab", "", ""]);
    }

    #[test]
    fn numbers_are_read_with_other_separators() {
        let numbers = Numbers { decimal: ',', thousands: '.', minus_after: true };
        assert_eq!(numbers.typed("1.234,5 -").as_deref(), Some("-1,234.5"));
        assert_eq!(numbers.typed("1,234.5"), None);
        assert_eq!(numbers.typed("3.4.2026").as_deref(), Some("3.4.2026"));
        assert_eq!(numbers.typed("x-").as_deref(), Some("x-"));
        let plain = Numbers { decimal: '.', thousands: ',', minus_after: false };
        assert_eq!(plain.typed("12-").as_deref(), Some("12-"));
    }

    #[test]
    fn formulas_that_cannot_be_read_stay_texts() {
        assert!(is_broken("=\"x"));
        assert!(is_broken("=SUM(A1"));
        assert!(!is_broken("=SUM(A1)&\"(\""));
    }
}
