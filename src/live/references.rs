//! The cells that the text of a formula refers to, for `Cut`: Excel changes a formula that refers
//! to cells that move.

use super::Area;
use crate::range::area_in;

/// What a formula refers to.
#[derive(Debug, Default, PartialEq)]
pub(super) struct References {
    /// Each with its sheet, None for the formula's own.
    pub(super) cells: Vec<(Option<String>, Area)>,
    /// The other words: names, tables, and the sheets of a reference to several.
    pub(super) words: Vec<String>,
}

fn is_word(c: char) -> bool {
    c.is_alphanumeric() || matches!(c, '_' | '.' | '$' | '\\' | '?')
}

struct Reader<'a> {
    text: &'a str,
    at: usize,
}

impl<'a> Reader<'a> {
    fn next(&self) -> Option<char> {
        self.text[self.at..].chars().next()
    }

    fn word(&mut self) -> &'a str {
        let rest = &self.text[self.at..];
        let word = &rest[..rest.find(|c| !is_word(c)).unwrap_or(rest.len())];
        self.at += word.len();
        word
    }

    /// Text between two `quote`s, the first of which is next. One in the text is doubled.
    fn quoted(&mut self, quote: char) -> String {
        let mut out = String::new();
        self.at += 1;
        while let Some(c) = self.next() {
            self.at += c.len_utf8();
            if c != quote {
                out.push(c);
            } else if self.next() == Some(quote) {
                self.at += 1;
                out.push(c);
            } else {
                break;
            }
        }
        out
    }

    /// Goes past `[…]`, with those in it.
    fn brackets(&mut self) {
        let mut depth = 0;
        while let Some(c) = self.next() {
            self.at += c.len_utf8();
            match c {
                // The next is not a bracket.
                '\'' => self.at += self.next().map_or(0, char::len_utf8),
                '[' => depth += 1,
                ']' => depth -= 1,
                _ => {}
            }
            if depth == 0 {
                break;
            }
        }
    }

    /// `A1`, `A1:B2`, `A:A` or a name, of `sheet` when one was given.
    fn reference(&mut self, sheet: Option<String>, found: &mut References) {
        let first = self.word();
        if self.next() == Some('(') {
            return;
        }
        let from = self.at;
        if self.next() == Some(':') {
            self.at += 1;
            let second = self.word();
            if !second.is_empty() && !matches!(self.next(), Some('(' | '!')) {
                if let Some(area) = area_in(&format!("{first}:{second}")) {
                    found.cells.push((sheet, area));
                    return;
                }
            }
            if self.next() == Some('!') {
                // `Jan:Mar!A1`.
                found.words.push(self.text[from - first.len()..self.at].to_string());
                return;
            }
            self.at = from;
        }
        let is_number = first.starts_with(|c: char| c.is_ascii_digit() || c == '.');
        if is_number || matches!(first.to_ascii_uppercase().as_str(), "TRUE" | "FALSE") || first.starts_with("_xlpm.") {
            return;
        }
        match area_in(first) {
            Some(area) => found.cells.push((sheet, area)),
            None => found.words.push(first.to_string()),
        }
    }
}

/// What a formula or the definition of a name refers to.
pub(super) fn references(formula: &str) -> References {
    let mut found = References::default();
    let mut reader = Reader { text: formula, at: 0 };
    // The sheet the next reference is of, and whether that is in another workbook.
    let (mut sheet, mut elsewhere): (Option<String>, bool) = (None, false);
    while let Some(c) = reader.next() {
        match c {
            '"' => drop(reader.quoted('"')),
            '\'' => {
                let name = reader.quoted('\'');
                elsewhere = name.contains('[');
                if name.contains(':') && !elsewhere {
                    found.words.push(name);
                } else {
                    sheet = Some(name);
                }
            }
            '[' => {
                let after_a_table = reader.text[..reader.at].ends_with(is_word);
                reader.brackets();
                elsewhere = !after_a_table && reader.next().is_some_and(is_word);
            }
            // `#REF!`; after a cell, the cells it spilled into.
            '#' => {
                reader.at += 1;
                if !reader.text[..reader.at - 1].ends_with(is_word) {
                    let rest = &reader.text[reader.at..];
                    reader.at += rest.find(|c: char| !(c.is_ascii_alphanumeric() || matches!(c, '/' | '!' | '?'))).unwrap_or(rest.len());
                }
                sheet = None;
            }
            c if is_word(c) => {
                let from = reader.at;
                let word = reader.word();
                if reader.next() == Some('!') {
                    sheet = Some(word.to_string());
                    continue;
                }
                reader.at = from;
                let of = sheet.take();
                let mut other = References::default();
                reader.reference(of, if std::mem::take(&mut elsewhere) { &mut other } else { &mut found });
            }
            c => reader.at += c.len_utf8(),
        }
    }
    found
}

#[cfg(test)]
mod tests {
    use super::*;

    fn of(formula: &str) -> (String, String) {
        let found = references(formula);
        let cells: Vec<String> =
            found.cells.iter().map(|(sheet, a)| format!("{}{},{},{},{}", sheet.as_ref().map_or(String::new(), |s| format!("{s}!")), a.0, a.1, a.2, a.3)).collect();
        (cells.join(" "), found.words.join(" "))
    }

    #[test]
    fn a_formula_refers_to_cells_and_names() {
        let is = |formula: &str, cells: &str, words: &str| assert_eq!(of(formula), (cells.to_string(), words.to_string()), "{formula}");
        is("=A1*2+$B$3", "1,1,1,1 3,2,3,2", "");
        is("=SUM(A1:B2,'My ''own'' sheet'!C3:C4)+Data!D5", "1,1,2,2 My 'own' sheet!3,3,4,3 Data!5,4,5,4", "");
        is("=SUM(A:B)+SUM($2:3)", "1,1,1048576,2 2,1,3,16384", "");
        is("=IF(A1<>\"B2 \"\"C3\"\"\",1E+20,TRUE)", "1,1,1,1", "");
        is("=Rate*Prices[[#Totals],[A1]]+#REF!+Data!#REF!+B1#", "1,2,1,2", "Rate Prices");
        is("=LOG10(A1)+_xlfn.LET(_xlpm.x,A2,_xlpm.x)", "1,1,1,1 2,1,2,1", "");
        is("=[1]Data!A1+'[2]My data'!A2+A3", "3,1,3,1", "");
        is("=SUM(Jan:Mar!A1)+SUM('Jan 1:Mar 1'!A1)", "1,1,1,1 1,1,1,1", "Jan:Mar Jan 1:Mar 1");
        is("=SUM(A1:INDEX(B1:B9,3))", "1,1,1,1 1,2,9,2", "");
    }
}
