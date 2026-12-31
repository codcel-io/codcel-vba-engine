//! `Range.Consolidate` in a macro: cells of several places calculated together, by place or by label.

use super::moves::{areas, failed, Content, Put, LAST_COLUMN, LAST_ROW};
use super::select::{flag, r1c1_area, whole};
use super::{Area, LiveSheet, LiveWorkbook, Place, MOST_CELLS};
use crate::collate;
use crate::convert::c_str;
use crate::entry::Look;
use crate::error::{VbaError, VbaResult};
use crate::objects::bind;
use crate::settings;
use crate::variant::{Object, Range, Variant};
use std::collections::HashMap;

const SUM: i32 = -4157;
const AVERAGE: i32 = -4106;
const COUNT: i32 = -4112;
const COUNT_NUMBERS: i32 = -4113;
const MOST: i32 = -4136;
const LEAST: i32 = -4139;
const PRODUCT: i32 = -4149;
const DEVIATION: i32 = -4155;
const DEVIATION_OF_ALL: i32 = -4156;
const VARIANCE: i32 = -4164;
const VARIANCE_OF_ALL: i32 = -4165;
const FUNCTIONS: [i32; 11] = [SUM, AVERAGE, COUNT, COUNT_NUMBERS, MOST, LEAST, PRODUCT, DEVIATION, DEVIATION_OF_ALL, VARIANCE, VARIANCE_OF_ALL];
/// `#DIV/0!`.
const DIVISION: i32 = 2007;

/// The function and whether the labels of the top row and the left column count, as a sheet's last
/// `Consolidate` had them.
pub(super) type Choice = (i32, bool, bool);

fn refused(what: &str) -> VbaError {
    failed(&format!("Codcel can't Consolidate {what}"))
}

fn not_valid() -> VbaError {
    failed("Reference isn't valid.")
}

#[derive(Debug, Clone, PartialEq)]
struct Label {
    /// Without a difference between capitals and small letters.
    key: String,
    value: Variant,
}

impl Label {
    /// None for a blank cell, whose row or column is left out.
    fn of(value: Variant) -> VbaResult<Option<Label>> {
        let key = match &value {
            Variant::Empty => return Ok(None),
            Variant::Error(_) => return Err(refused("cells whose label is an error")),
            other => c_str(other)?.to_string_lossy().to_lowercase(),
        };
        // Excel matches these with other labels.
        if key.is_empty() || key.contains(['*', '?', '~']) {
            return Err(refused("cells with a label that is empty text or has *, ? or ~ in it"));
        }
        Ok(Some(Label { key, value }))
    }
}

/// The labels of the target. Those `there` stay in their places. Others go after them, a new one before the
/// next label of its source that has a place already. There are no more than `most`.
fn arranged(there: Vec<Option<Label>>, sources: &[Vec<Option<Label>>], most: usize) -> VbaResult<Vec<Option<Label>>> {
    let fixed = there.len();
    let mut found = there;
    let is_text = |label: &Label| matches!(label.value, Variant::String(_));
    let mut kinds: HashMap<String, bool> = HashMap::new();
    for label in found.iter().chain(sources.iter().flatten()).flatten() {
        if *kinds.entry(label.key.clone()).or_insert_with(|| is_text(label)) != is_text(label) {
            return Err(refused("cells whose labels are the same number, once as text and once not"));
        }
    }
    for source in sources {
        // One that is there twice has the place of the first.
        let mut seen = std::collections::HashSet::new();
        let labels: Vec<&Label> = source.iter().flatten().filter(|label| seen.insert(label.key.as_str())).collect();
        for (i, label) in labels.iter().enumerate() {
            let place = |found: &[Option<Label>], key: &str| found.iter().position(|l| l.as_ref().is_some_and(|l| l.key == key));
            if found.len() >= most || place(&found, &label.key).is_some() {
                continue;
            }
            let next = labels[i + 1..].iter().filter_map(|l| place(&found, &l.key)).find(|at| *at >= fixed);
            found.insert(next.unwrap_or(found.len()), Some((*label).clone()));
        }
    }
    Ok(found)
}

/// What is calculated for a cell of the target.
#[derive(Default, Clone)]
struct Cell {
    numbers: Vec<f64>,
    count: usize,
    error: Option<i32>,
    /// The first cell that counts, whose number format it gets.
    first: Option<(usize, Place)>,
}

impl Cell {
    fn add(&mut self, value: &Variant, from: (usize, Place), function: i32) -> VbaResult<()> {
        match value {
            Variant::Empty => return Ok(()),
            Variant::Error(error) => self.error = self.error.or(Some(*error)),
            Variant::Boolean(_) | Variant::String(_) if function != COUNT => return Ok(()),
            Variant::Boolean(_) | Variant::String(_) => {}
            number => self.numbers.push(crate::convert::c_dbl(number)?),
        }
        self.count += 1;
        self.first = self.first.or(Some(from));
        Ok(())
    }

    fn result(&self, function: i32) -> Variant {
        if self.count == 0 {
            return Variant::Empty;
        }
        let n = self.numbers.len() as f64;
        match (function, self.error) {
            (COUNT, _) => return Variant::Double(self.count as f64),
            (COUNT_NUMBERS, _) => return Variant::Double(n),
            (_, Some(error)) => return Variant::Error(error),
            _ => {}
        }
        let sum = || self.numbers.iter().sum::<f64>();
        let spread = |by: f64| {
            let mean = sum() / n;
            (by > 0.0).then(|| self.numbers.iter().map(|x| (x - mean).powi(2)).sum::<f64>() / by)
        };
        let result = match function {
            AVERAGE => Some(sum() / n),
            MOST => self.numbers.iter().copied().reduce(f64::max),
            LEAST => self.numbers.iter().copied().reduce(f64::min),
            PRODUCT => Some(self.numbers.iter().product()),
            DEVIATION => spread(n - 1.0).map(f64::sqrt),
            DEVIATION_OF_ALL => spread(n).map(f64::sqrt),
            VARIANCE => spread(n - 1.0),
            VARIANCE_OF_ALL => spread(n),
            _ => Some(sum()),
        };
        match result {
            None => Variant::Error(DIVISION),
            Some(result) if result.is_finite() => Variant::Double(result),
            Some(_) => Variant::Error(2036),
        }
    }
}

/// `C1:C3` or `R2`: whole columns or rows.
fn whole_lines(text: &str) -> Option<Area> {
    let (first, last) = text.split_once(':').unwrap_or((text, text));
    let line = |text: &str, letter: char, most: u32| {
        let digits = text.trim().strip_prefix([letter, letter.to_ascii_lowercase()])?;
        let is_plain = !digits.is_empty() && digits.bytes().all(|b| b.is_ascii_digit());
        is_plain.then(|| digits.parse().ok()).flatten().filter(|n| (1..=most).contains(n))
    };
    let lines = |letter, most| Some((line(first, letter, most)?, line(last, letter, most)?));
    if let Some((a, b)) = lines('C', LAST_COLUMN) {
        return Some((1, a.min(b), LAST_ROW, a.max(b)));
    }
    lines('R', LAST_ROW).map(|(a, b)| (a.min(b), 1, a.max(b), LAST_COLUMN))
}

impl LiveWorkbook {
    /// `'North'!R1C1:R5C3`, or a name.
    fn source(&self, text: &str, target: usize) -> VbaResult<(usize, Area)> {
        let (sheet, address) = match text.rsplit_once('!') {
            Some((sheet, address)) => {
                let sheet = sheet.trim();
                let plain = sheet.strip_prefix('\'').and_then(|s| s.strip_suffix('\'')).map_or(sheet.to_string(), |s| s.replace("''", "'"));
                let plain = match plain.strip_prefix('[').and_then(|s| s.split_once(']')) {
                    Some((book, sheet)) if settings::current(|s| s.workbook.name.eq_ignore_ascii_case(book)) => sheet.to_string(),
                    None if !plain.contains(['[', ']', '\\', '/']) => plain,
                    _ => return Err(refused(&format!("cells of another workbook ({text})"))),
                };
                let sheet = self.position(&plain).ok_or_else(|| refused(&format!("cells of {plain}, which isn't a sheet of this workbook")))?;
                (Some(sheet), address)
            }
            None => (None, text),
        };
        if address.contains('[') {
            return Err(refused(&format!("cells counted from the active cell ({text})")));
        }
        if let Some(area) = r1c1_area(address).or_else(|| whole_lines(address)) {
            let sheet = sheet.unwrap_or(target);
            self.open(sheet)?;
            return Ok((sheet, area));
        }
        if sheet.is_some() || crate::range::cell_address(address).is_some() || crate::range::area_in(address).is_some() {
            return Err(not_valid());
        }
        let named = crate::range::range_between(&crate::range::active_sheet()?, &Variant::from(address), None).map_err(|_| not_valid())?;
        match super::select::given(self, &named)? {
            (sheet, areas) if areas.len() == 1 => Ok((sheet, areas[0])),
            _ => Err(refused("a name with several areas")),
        }
    }

    /// The labels of a line of cells.
    fn labels(&self, sheet: usize, cells: impl Iterator<Item = Place>) -> VbaResult<Vec<Option<Label>>> {
        cells
            .map(|at| match self.held(sheet, at, true)?.content {
                Content::Value(value) => Label::of(value),
                Content::Formula(..) => Ok(None),
            })
            .collect()
    }
}

impl LiveSheet {
    /// `r.Consolidate Sources, Function, TopRow, LeftColumn, CreateLinks`.
    pub(super) fn consolidate(&self, range: &Range, args: Vec<Variant>, named: Vec<(&str, Variant)>) -> VbaResult<()> {
        let book = &self.book;
        let slots = bind(&["sources", "function", "toprow", "leftcolumn", "createlinks"], args, named)?;
        let was = book.state().sheets[self.at].consolidated.unwrap_or((SUM, false, false));
        let (function, top, left) = (whole(&slots[1], was.0)?, flag(&slots[2], was.1)?, flag(&slots[3], was.2)?);
        if !FUNCTIONS.contains(&function) {
            return Err(refused("with this Function"));
        }
        if flag(&slots[4], false)? {
            return Err(refused("with CreateLinks:=True, which adds rows and an outline"));
        }
        let [target] = areas(range)?[..] else {
            return Err(failed("This can't be done on a multiple range selection.\n\nSelect a single range and try again."));
        };
        let given = match &slots[0] {
            None => return Err(refused("without Sources")),
            Some(Variant::Array(array)) => array.items.to_vec(),
            Some(one) => vec![one.clone()],
        };
        let mut sources = Vec::new();
        for source in given {
            let source = match &source {
                Variant::String(text) => text.to_string_lossy().to_string(),
                Variant::Object(Object::Range(_)) => return Err(refused("cells given as a Range: give their addresses as text, as \"North!R1C1:R5C3\"")),
                _ => return Err(not_valid()),
            };
            let (sheet, area) = book.source(&source, self.at)?;
            let overlaps = |a: Area| a.0 <= area.2 && area.0 <= a.2 && a.1 <= area.3 && area.1 <= a.3;
            if sheet == self.at && overlaps(target) {
                return Err(failed("Source reference overlaps destination area."));
            }
            if sources.contains(&(sheet, area)) {
                return Err(failed("Cannot add duplicate source reference."));
            }
            sources.push((sheet, area));
        }
        // Excel goes through them by the names of their sheets.
        sources.sort_by(|a, b| match a.0 == b.0 {
            true => a.1.cmp(&b.1),
            false => collate::compare(book.tab(a.0), book.tab(b.0), false).then(a.0.cmp(&b.0)),
        });
        let used: Vec<(usize, Area)> = sources.iter().map(|(sheet, area)| (*sheet, book.in_use(*sheet, *area))).collect();
        let size = |a: &Area| u64::from(a.2 - a.0 + 1) * u64::from(a.3 - a.1 + 1);
        if used.iter().map(|(_, area)| size(area)).sum::<u64>() > MOST_CELLS {
            return Err(refused("so many cells"));
        }

        // The first cell of the target, and of each source, that has a value and no label.
        let (skip_row, skip_column) = (u32::from(top), u32::from(left));
        let inner = |area: &Area| (area.0 + skip_row, area.1 + skip_column);
        // The labels of the target's top row or left column, where it takes any, and its number of lines.
        let lines = |labelled: bool, across: bool| -> VbaResult<(Vec<Option<Label>>, usize)> {
            let line = |area: &Area| {
                let from = inner(area);
                let (area, across) = (*area, across);
                let range = if across { from.1..=area.3 } else { from.0..=area.2 };
                range.map(move |i| if across { (area.0, i) } else { (i, area.1) })
            };
            let there = line(&target).count();
            let is_several = if across { target.1 < target.3 } else { target.0 < target.2 };
            if !labelled {
                let most = used.iter().map(|(_, area)| line(area).count()).max().unwrap_or(0);
                return Ok((Vec::new(), if is_several { there } else { most }));
            }
            let mut labels = book.labels(self.at, line(&target))?;
            while labels.last().is_some_and(Option::is_none) {
                labels.pop();
            }
            let is_limited = is_several || !labels.is_empty();
            let given = used.iter().map(|(sheet, area)| book.labels(*sheet, line(area))).collect::<VbaResult<Vec<_>>>()?;
            let labels = arranged(labels, &given, if is_limited { there } else { usize::MAX })?;
            let count = if is_limited { there } else { labels.len() };
            Ok((labels, count))
        };
        let (headings, columns) = lines(top, true)?;
        let (items, rows) = lines(left, false)?;
        if rows == 0 || columns == 0 {
            return Err(refused("sources that have only labels"));
        }
        let from = inner(&target);
        let (bottom, right) = (u64::from(from.0) + rows as u64 - 1, u64::from(from.1) + columns as u64 - 1);
        if bottom > u64::from(LAST_ROW) || right > u64::from(LAST_COLUMN) || rows as u64 * columns as u64 > MOST_CELLS {
            return Err(refused("so many cells"));
        }
        let changed = (target.0, target.1, bottom as u32, right as u32);
        if sources.iter().any(|(sheet, a)| *sheet == self.at && a.0 <= changed.2 && changed.0 <= a.2 && a.1 <= changed.3 && changed.1 <= a.3) {
            return Err(refused("to where the results cover a source"));
        }
        if book.has_merged_in(self.at, &changed) {
            return Err(refused("to where cells are merged"));
        }
        if book.blocks(self.at) {
            return Err(refused("on a protected sheet"));
        }

        let mut results = vec![Cell::default(); rows * columns];
        for (sheet, area) in &used {
            let (first_row, first_column) = inner(area);
            let places = |labelled: bool, across: bool, all: &[Option<Label>], count: usize| -> VbaResult<Vec<Option<usize>>> {
                let cells: Vec<Place> =
                    if across { (first_column..=area.3).map(|c| (area.0, c)).collect() } else { (first_row..=area.2).map(|r| (r, area.1)).collect() };
                if !labelled {
                    return Ok((0..cells.len()).map(|i| (i < count).then_some(i)).collect());
                }
                let place = |label: Option<Label>| label.and_then(|label| all.iter().position(|l| l.as_ref().is_some_and(|l| l.key == label.key)));
                Ok(book.labels(*sheet, cells.into_iter())?.into_iter().map(place).collect())
            };
            let across = places(top, true, &headings, columns)?;
            let down = places(left, false, &items, rows)?;
            for (row, i) in (first_row..=area.2).zip(&down) {
                for (column, j) in (first_column..=area.3).zip(&across) {
                    let (Some(i), Some(j)) = (i, j) else { continue };
                    if let Content::Value(value) = book.held(*sheet, (row, column), true)?.content {
                        results[i * columns + j].add(&value, (*sheet, (row, column)), function)?;
                    }
                }
            }
        }

        let label = |at: Place, label: &Option<Label>| label.as_ref().map(|l| Put { at, content: Some(Content::Value(l.value.clone())), look: None });
        let mut puts: Vec<Put> = (from.1..).zip(&headings).filter_map(|(column, l)| label((target.0, column), l)).collect();
        puts.extend((from.0..).zip(&items).filter_map(|(row, l)| label((row, target.1), l)));
        let mut formats = Vec::new();
        for (i, result) in results.iter().enumerate() {
            let at = (from.0 + (i / columns) as u32, from.1 + (i % columns) as u32);
            let look = match result.first {
                Some((sheet, first)) => Some(book.look(&mut book.state().sheets[sheet], sheet, first)).filter(|look| !matches!(look, Look::General | Look::Text)),
                None => None,
            };
            if let (Some(_), Some((sheet, first))) = (look, result.first) {
                formats.extend(book.format_of(sheet, first).map(|format| (at, format)));
            }
            puts.push(Put { at, content: Some(Content::Value(result.result(function))), look });
        }
        book.put(self.at, puts)?;
        for ((row, column), format) in formats {
            book.note_format(self.at, (row, column, row, column), &format);
        }
        let mut state = book.state();
        state.sheets[self.at].consolidated = Some((function, top, left));
        // Excel raises no event.
        state.copied = None;
        Ok(())
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn labels(texts: &[&str]) -> Vec<Option<Label>> {
        texts.iter().map(|text| if text.is_empty() { None } else { Label::of(Variant::from(*text)).unwrap() }).collect()
    }

    fn in_order(there: &[&str], sources: &[&[&str]]) -> String {
        let sources: Vec<_> = sources.iter().map(|s| labels(s)).collect();
        let found = arranged(labels(there), &sources, usize::MAX).unwrap();
        found.iter().map(|l| l.as_ref().map_or("-".to_string(), |l| c_str(&l.value).unwrap().to_string_lossy().to_string())).collect::<Vec<_>>().join(" ")
    }

    #[test]
    fn a_new_label_goes_before_the_next_known_one() {
        // As Excel put them.
        let (north, south): (&[&str], &[&str]) = (&["A", "B", "C", "D"], &["X", "D", "Y", "B", "Z"]);
        assert_eq!(in_order(&[], &[north, south]), "A Y B C X D Z");
        assert_eq!(in_order(&[], &[north, south, &["Q", "Y", "R", "A", "X", "X"]]), "R A Q Y B C X D Z");
        assert_eq!(in_order(&["D", "Nope"], &[north, south]), "D Nope A X Y B C Z");
        assert_eq!(in_order(&["D", "", "A"], &[north, south]), "D - A X Y B C Z");
        assert_eq!(in_order(&[], &[&["Pear", "", "pear", "Fig"]]), "Pear Fig");
    }

    #[test]
    fn labels_that_excel_matches_otherwise_are_refused() {
        assert!(Label::of(Variant::from("Pe*")).is_err());
        assert!(Label::of(Variant::Error(2042)).is_err());
        assert!(arranged(Vec::new(), &[vec![Label::of(Variant::from("1")).unwrap()], vec![Label::of(Variant::Double(1.0)).unwrap()]], usize::MAX).is_err());
    }

    #[test]
    fn whole_columns_and_rows_are_read() {
        assert_eq!(whole_lines("C1:C3"), Some((1, 1, LAST_ROW, 3)));
        assert_eq!(whole_lines("r4"), Some((4, 1, 4, LAST_COLUMN)));
        assert_eq!(whole_lines("C"), None);
        assert_eq!(whole_lines("A1:C3"), None);
    }
}
