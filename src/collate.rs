//! The order Excel sorts text in: symbols, digits, then letters whatever their
//! case, with accents and hyphens deciding only between texts otherwise equal
//! (`codcel-tests/vba/macros/macro-sort.bas`).

use std::cmp::Ordering;

/// The symbols that don't come by their code, in Excel's order: `-` and `'` are left out.
const SYMBOLS: &str = " \u{a0}\t\n\u{b}\u{c}\r!\"\u{201c}\u{201d}\u{2018}\u{2019}#$%&()*,./:;?@[\\]^_`{|}~";
/// Those after every other symbol.
const LAST_SYMBOLS: &str = "+<=>";

/// The accented letters of each letter, from the lightest accent.
const ACCENTED: &[(char, &str)] = &[
    ('a', "áàȧǡâấầẫẩäǟǎăắằẵẳãåǻąāạậặȁȃḁả"),
    ('b', "ḃḅḇƀ"),
    ('c', "ćċĉčçḉ"),
    ('d', "ḋďḑḍḏḓðđ"),
    ('e', "éèėêếềễểëěĕẽęȩḝēḗḕẹệȅȇḙḛẻ"),
    ('f', "ḟ"),
    ('g', "ǵġĝǧğģḡ"),
    ('h', "ḣĥḧȟḩḥẖḫħ"),
    ('i', "íìîïḯǐĭĩįīịȉȋḭỉı"),
    ('j', "ĵǰ"),
    ('k', "ḱǩķḳḵ"),
    ('l', "ĺľļḷḹḻḽł"),
    ('m', "ḿṁṃ"),
    ('n', "ńǹṅňñņṇṉṋ"),
    ('o', "óòȯȱôốồỗổöȫǒŏõṍṏȭǫǭōṓṑőọộȍȏơớờỡợởỏø"),
    ('p', "ṕṗ"),
    ('r', "ŕṙřŗṛṝṟȑȓ"),
    ('s', "śṥṡŝšṧşṣṩș"),
    ('t', "ṫẗťţṭṯțṱŧ"),
    ('u', "úùûüǘǜǚǖǔŭũṹůųūṻűụȕȗưứừữựửṳṵṷủ"),
    ('v', "ṽṿ"),
    ('w', "ẃẁẇŵẅẘẉ"),
    ('x', "ẋẍ"),
    ('y', "ýỳẏŷÿỹẙȳỵỷ"),
    ('z', "źżẑžẓẕ"),
];

/// Characters sorted as two letters.
const PAIRS: &[(char, &str)] = &[('æ', "ae"), ('œ', "oe"), ('ß', "ss"), ('þ', "th")];

#[derive(Default)]
struct Weights {
    /// What each character is, whatever its case and accent.
    main: Vec<(u8, u32)>,
    accents: Vec<usize>,
    capitals: Vec<bool>,
    /// Where the hyphens and apostrophes are.
    passed: Vec<(usize, char)>,
}

fn weights(text: &str) -> Weights {
    let mut w = Weights::default();
    let mut add = |main: (u8, u32), accent: usize, capital: bool| {
        w.main.push(main);
        w.accents.push(accent);
        w.capitals.push(capital);
    };
    let mut passed = Vec::new();
    for (at, c) in text.chars().enumerate() {
        if matches!(c, '-' | '\'' | '\u{ad}' | '\u{2010}'..='\u{2015}') {
            passed.push((at, c));
            continue;
        }
        let capital = c.is_uppercase();
        let lower = c.to_lowercase().next().unwrap_or(c);
        if let Some((_, pair)) = PAIRS.iter().find(|(p, _)| *p == lower) {
            pair.chars().for_each(|p| add((3, p as u32), 1, capital));
        } else if lower.is_ascii_alphabetic() {
            add((3, lower as u32), 0, capital);
        } else if let Some((base, accent)) =
            ACCENTED.iter().find_map(|(base, letters)| letters.chars().position(|l| l == lower).map(|i| (*base, i + 1)))
        {
            add((3, base as u32), accent, capital);
        } else if c.is_ascii_digit() {
            add((2, c as u32), 0, false);
        } else if lower.is_alphanumeric() {
            add((4, lower as u32), 0, capital);
        } else if let Some(i) = SYMBOLS.chars().position(|s| s == c) {
            add((0, i as u32), 0, false);
        } else if let Some(i) = LAST_SYMBOLS.chars().position(|s| s == c) {
            add((1, u32::MAX - 9 + i as u32), 0, false);
        } else {
            add((1, c as u32), 0, false);
        }
    }
    w.passed = passed;
    w
}

/// Which of two texts comes first.
pub(crate) fn compare(a: &str, b: &str, match_case: bool) -> Ordering {
    let (a, b) = (weights(a), weights(b));
    a.main
        .cmp(&b.main)
        .then_with(|| a.accents.cmp(&b.accents))
        .then_with(|| if match_case { a.capitals.cmp(&b.capitals) } else { Ordering::Equal })
        .then_with(|| a.passed.len().cmp(&b.passed.len()))
        .then_with(|| a.passed.cmp(&b.passed))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn text_is_in_excels_order() {
        // From `SortText` and `SortAccents`.
        for list in [
            &["_x", "1a", "co op", "coop", "co-op", "ea", "éa", "eb", "item10", "item9", "its", "it's", "x", "Z", "zebra"][..],
            &["a b", "a\nb", "aa", "a–b", "ac", "a-c", "a--c", "cote", "coté", "côte", "côté", "cotf", "α", "ж"],
            &["\"a", "~a", "£a", "€a", "+a", "=a", "0", "a", "-a", "ä", "a b", "ae", "æ", "az", "n", "ñ", "o", "ø", "ss", "ß"],
        ] {
            for (i, pair) in list.windows(2).enumerate() {
                assert_eq!(compare(pair[0], pair[1], false), Ordering::Less, "{i}: {pair:?}");
            }
        }
        assert_eq!(compare("apple", "Apple", false), Ordering::Equal);
        assert_eq!(compare("apple", "Apple", true), Ordering::Less);
        assert_eq!(compare("Apple", "apples", true), Ordering::Less);
    }
}
