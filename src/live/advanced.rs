//! `Range.AdvancedFilter` in a macro: the rows of a list that pass criteria in cells, left showing or copied, and
//! lists without duplicates. The rows it leaves showing are a filter of the sheet without `AutoFilterMode`.

use super::filter::{Filter, Lines, ADVANCED};
use super::moves::{areas, failed, Content, Put, LAST_ROW};
use super::select::{flag, given, whole};
use super::shift::meet;
use super::sorting::first_of_each;
use super::{Area, LiveSheet, Look, Place};
use crate::collate;
use crate::convert::c_dbl;
use crate::entry::{enter, number_in};
use crate::error::VbaResult;
use crate::objects::{bind, required};
use crate::range::application_error;
use crate::search::{matches, parts, Part};
use crate::variant::{Range, Variant};
use std::cmp::Ordering;
use std::collections::HashSet;

const IN_PLACE: i32 = 1;
const COPY: i32 = 2;

const ONE_ROW: &str = "This command requires at least two rows of source data. You cannot use the command on a selection in only one row. Try the following:\n\n If you're using an advanced filter, select a range of cells that contains at least two rows of data. Then click the Advanced Filter command again.\n If you're creating a PivotTable report or PivotChart report, type a cell reference or select a range that includes at least two rows of data.";
const WRONG_HEADING: &str = "The extract range has a missing or invalid field name.";

/// What one cell of the criteria asks of a cell of the list.
#[derive(Debug, Clone, PartialEq)]
enum Asks {
    Blank(bool),
    /// The number, or a text that is one.
    Number(f64),
    /// Anything but the number.
    NotNumber(f64),
    Truth(bool),
    /// A text with this pattern, or with `false` any cell without.
    Like(Vec<Part>, bool),
    NumberIs(&'static [Ordering], f64),
    TextIs(&'static [Ordering], String),
}

impl Asks {
    /// None for a blank cell, which asks nothing.
    fn read(cell: &Variant) -> VbaResult<Option<Asks>> {
        const ORDERS: [(&str, &[Ordering]); 4] = [
            (">=", &[Ordering::Greater, Ordering::Equal]),
            ("<=", &[Ordering::Less, Ordering::Equal]),
            (">", &[Ordering::Greater]),
            ("<", &[Ordering::Less]),
        ];
        let text = match cell {
            Variant::Empty => return Ok(None),
            Variant::Boolean(truth) => return Ok(Some(Asks::Truth(*truth))),
            Variant::Error(_) => return Err(refused("by a criterion that is an error")),
            Variant::String(text) => text.to_string_lossy(),
            number => return Ok(Some(Asks::Number(c_dbl(number)?))),
        };
        if text.is_empty() {
            return Ok(None);
        }
        // The number a text is as if typed; TRUE and FALSE aren't one.
        let number = |text: &str| -> VbaResult<Option<f64>> {
            match enter(&Variant::from(text), Look::General, false)?.0 {
                Variant::Boolean(_) | Variant::Error(_) => Err(refused(&format!("by {text} after a sign: put the value itself in the cell"))),
                Variant::String(_) => Ok(None),
                number => Ok(Some(c_dbl(&number)?)),
            }
        };
        let pattern = |text: &str| parts(&text.to_lowercase());
        if let Some(rest) = text.strip_prefix("<>") {
            return Ok(Some(match number(rest) {
                _ if rest.is_empty() => Asks::Blank(false),
                number => number?.map_or_else(|| Asks::Like(pattern(rest), false), Asks::NotNumber),
            }));
        }
        for (sign, orders) in ORDERS {
            let Some(rest) = text.strip_prefix(sign) else { continue };
            if rest.is_empty() || rest.contains(['*', '?']) {
                return Err(refused(&format!("by {text}")));
            }
            return Ok(Some(number(rest)?.map_or_else(|| Asks::TextIs(orders, rest.to_string()), |n| Asks::NumberIs(orders, n))));
        }
        if let Some(rest) = text.strip_prefix('=') {
            return Ok(Some(match rest {
                "" => Asks::Blank(true),
                rest => number(rest)?.map_or_else(|| Asks::Like(pattern(rest), true), Asks::Number),
            }));
        }
        // A text that starts with it.
        let begins = || Asks::Like(pattern(&text).into_iter().chain([Part::Many]).collect(), true);
        Ok(Some(number(&text)?.map_or_else(begins, Asks::Number)))
    }

    fn passes(&self, cell: &Variant) -> bool {
        let number = match cell {
            Variant::Empty | Variant::Boolean(_) | Variant::Error(_) | Variant::String(_) => None,
            number => c_dbl(number).ok(),
        };
        let text = match cell {
            Variant::String(text) => Some(text.to_string_lossy()),
            _ => None,
        };
        match self {
            Asks::Blank(blank) => (*cell == Variant::Empty) == *blank,
            Asks::Number(n) => number.or_else(|| number_in(text.as_ref()?)) == Some(*n),
            Asks::NotNumber(n) => number != Some(*n),
            Asks::Truth(truth) => *cell == Variant::Boolean(*truth),
            Asks::Like(pattern, is) => text.is_some_and(|text| matches(pattern, &text.to_lowercase(), true)) == *is,
            Asks::NumberIs(orders, n) => number.and_then(|number| number.partial_cmp(n)).is_some_and(|order| orders.contains(&order)),
            Asks::TextIs(orders, than) => text.is_some_and(|text| orders.contains(&collate::compare(&text, than, false))),
        }
    }
}

fn refused(what: &str) -> crate::error::VbaError {
    failed(&format!("Codcel can't filter these cells {what}"))
}

/// A heading as it is compared with others.
fn heading(value: &Variant) -> VbaResult<String> {
    Ok(match value {
        Variant::Empty => String::new(),
        value => crate::convert::c_str(value)?.to_string_lossy().to_lowercase(),
    })
}

/// Which rows of a list pass one of the rows of criteria: each cell by its column in the list.
fn passing(rows: &[Vec<Variant>], criteria: &[Vec<(usize, Asks)>]) -> Vec<bool> {
    let passes = |row: &Vec<Variant>| criteria.iter().any(|all| all.iter().all(|(column, asks)| asks.passes(&row[*column])));
    rows.iter().map(passes).collect()
}

/// The criteria in cells under `headings` of the list, a row of them an entry.
fn criteria(cells: &[Vec<Variant>], headings: &[String]) -> VbaResult<Vec<Vec<(usize, Asks)>>> {
    let Some((first, rows)) = cells.split_first() else { return Ok(vec![Vec::new()]) };
    let columns = first.iter().map(heading).collect::<VbaResult<Vec<_>>>()?;
    let mut all = Vec::new();
    for row in rows {
        let mut asks = Vec::new();
        for (name, cell) in columns.iter().zip(row) {
            let Some(asked) = Asks::read(cell)? else { continue };
            let Some(column) = headings.iter().position(|heading| !heading.is_empty() && heading == name) else {
                return Err(refused("by a formula: the criteria have a heading that the list hasn't got"));
            };
            asks.push((column, asked));
        }
        all.push(asks);
    }
    Ok(if all.is_empty() { vec![Vec::new()] } else { all })
}

/// The columns of the list to copy, for the cells they are copied to; None for all of them, with their headings.
fn columns_to_copy(to: &[Variant], headings: &[String]) -> VbaResult<Option<Vec<usize>>> {
    if to.iter().all(|cell| *cell == Variant::Empty) {
        return if to.len() == 1 || to.len() >= headings.len() { Ok(None) } else { Err(failed(WRONG_HEADING)) };
    }
    let column = |cell: &Variant| {
        let name = heading(cell)?;
        headings.iter().position(|heading| !name.is_empty() && *heading == name).ok_or_else(|| failed(WRONG_HEADING))
    };
    to.iter().map(column).collect::<VbaResult<_>>().map(Some)
}

impl LiveSheet {
    /// `r.AdvancedFilter Action, CriteriaRange, CopyToRange, Unique`. It raises no `Change` event.
    pub(super) fn advanced_filter(&self, range: &Range, args: Vec<Variant>, named: Vec<(&str, Variant)>) -> VbaResult<()> {
        let mut slots = bind(&["action", "criteriarange", "copytorange", "unique"], args, named)?;
        let action = whole(&Some(required(&mut slots[0])?), 0)?;
        let unique = flag(&slots[3], false)?;
        let [list] = areas(range)?[..] else { return Err(failed("Database or table range is not valid.")) };
        let list = self.book.in_use(self.at, list);
        if list.0 >= list.2 {
            return Err(failed(ONE_ROW));
        }
        let to = match (action, &slots[2]) {
            (IN_PLACE, _) => None,
            (COPY, Some(to)) => Some(given(&self.book, to)?),
            (COPY, None) => return Err(refused("without a CopyToRange, where Excel takes that of the last time")),
            _ => return Err(application_error()),
        };
        let mut rows = self.book.grid(self.at, list)?;
        let headings = rows.remove(0).iter().map(heading).collect::<VbaResult<Vec<_>>>()?;
        let mut names = HashSet::new();
        if headings.iter().any(|name| name.is_empty() || !names.insert(name)) {
            return Err(refused("unless each column has a heading of its own"));
        }
        let asked = match &slots[1] {
            None => vec![Vec::new()],
            Some(cells) => {
                let (sheet, places) = given(&self.book, cells)?;
                let [area] = places[..] else { return Err(application_error()) };
                criteria(&self.book.grid(sheet, self.book.in_use(sheet, area))?, &headings)?
            }
        };
        let mut shows = passing(&rows, &asked);
        match to {
            None => self.filter_in_place(list, &rows, shows, unique),
            Some((sheet, places)) => {
                // Those that such a filter hides now aren't copied.
                let hides = self.book.hidden(self.at, |hidden| hidden.filter(ADVANCED).map(|filter| filter.hides.clone())).unwrap_or_default();
                (list.0 + 1..).zip(&mut shows).for_each(|(row, shows)| *shows &= !hides.contains(row));
                let [place] = places[..] else { return Err(application_error()) };
                self.copy_filtered(list, (&headings, rows, &shows), (sheet, place), unique)
            }
        }
    }

    fn filter_in_place(&self, list: Area, rows: &[Vec<Variant>], mut shows: Vec<bool>, unique: bool) -> VbaResult<()> {
        if self.book.is_protected(self.at) {
            return Err(refused("in place on a protected sheet"));
        }
        if self.book.meets_table(self.at, list) {
            return Err(refused("in place, as they are in a table: copy the rows, or use AutoFilter"));
        }
        if unique {
            let passed: Vec<usize> = (0..rows.len()).filter(|row| shows[*row]).collect();
            let values: Vec<Vec<Variant>> = passed.iter().map(|row| rows[*row].clone()).collect();
            let first: HashSet<usize> = first_of_each(&values, &every(&values)).into_iter().map(|at| passed[at]).collect();
            shows = (0..rows.len()).map(|row| first.contains(&row)).collect();
        }
        self.no_filter("")?;
        let hides = Lines::of((list.0 + 1..).zip(&shows).filter(|(_, shows)| !**shows).map(|(row, _)| (row, row)));
        self.book.hidden(self.at, |hidden| {
            hidden.drop_advanced();
            let mut filter = Filter::new(ADVANCED, list);
            filter.hides = hides;
            hidden.apply(filter);
        });
        self.book.changed();
        Ok(())
    }

    fn copy_filtered(&self, list: Area, (headings, rows, shows): (&[String], Vec<Vec<Variant>>, &[bool]), (sheet, to): (usize, Area), unique: bool) -> VbaResult<()> {
        let first = self.book.grid(sheet, (to.0, to.1, to.0, to.3))?.remove(0);
        let chosen = columns_to_copy(&first, headings)?;
        let with_headings = chosen.is_none();
        let columns = chosen.unwrap_or_else(|| (0..headings.len()).collect());
        let mut from: Vec<usize> = (0..rows.len()).filter(|row| shows[*row]).collect();
        if unique {
            // Excel tells a number that a formula gives from one that was typed, but not in the first column.
            let state = self.book.state();
            let formulas = &state.sheets[self.at].formulas;
            let compared = |row: usize, at: usize, column: usize| match &rows[row][column] {
                value @ (Variant::Double(_) | Variant::Date(_) | Variant::Currency(_)) if at > 0 && formulas.contains(&(list.0 + 1 + row as u32, list.1 + column as u32)) => {
                    Variant::from(format!("\u{1}{:?}", c_dbl(value)))
                }
                value => value.clone(),
            };
            let values: Vec<Vec<Variant>> = from.iter().map(|row| columns.iter().enumerate().map(|(at, column)| compared(*row, at, *column)).collect()).collect();
            drop(state);
            from = first_of_each(&values, &every(&values)).into_iter().map(|at| from[at]).collect();
        }
        if to.2 > to.0 && from.len() > (to.2 - to.0) as usize {
            return Err(refused("into so few rows, where Excel asks: give only the first cell or the headings"));
        }
        // Excel clears all cells below.
        let right = to.1 + columns.len() as u32 - 1;
        let below = (to.0, to.1, LAST_ROW, right);
        if right > super::moves::LAST_COLUMN || to.0 as usize + from.len() > LAST_ROW as usize {
            return Err(application_error());
        }
        if sheet == self.at && meet(&below, &list) {
            return Err(refused("into cells above the list, which Excel clears"));
        }
        let is_beside = |table: &Area| meet(&(table.0, table.1, table.2 + 1, table.3 + 1), &below);
        if self.book.names().tables.iter().any(|table| table.on == sheet && is_beside(&table.table.area)) {
            return Err(refused("into cells with a table in or beside the columns below them"));
        }
        self.book.check_unlocked(sheet, &[(to.0, to.1, to.0 + from.len() as u32, right)])?;
        self.no_filter("")?;
        let rows_from = with_headings.then_some(list.0).into_iter().chain(from.iter().map(|row| list.0 + 1 + *row as u32));
        let cells: Vec<(Place, Place)> = rows_from
            .zip(to.0 + u32::from(!with_headings)..)
            .flat_map(|(row, onto)| columns.iter().zip(to.1..).map(move |(column, at)| ((row, list.1 + *column as u32), (onto, at))))
            .collect();
        let formats = self.book.formats_of(self.at, sheet, cells.iter().copied());
        let mut puts = Vec::with_capacity(cells.len());
        for (from, at) in &cells {
            let value = self.book.grid(self.at, (from.0, from.1, from.0, from.1))?.remove(0).remove(0);
            let look = self.book.look(&mut self.book.state().sheets[self.at], self.at, *from);
            puts.push(Put { at: *at, content: Some(Content::Value(value)), look: Some(look) });
        }
        let last = to.0 + from.len() as u32;
        let used = self.book.last(sheet).0;
        for row in last + 1..=used {
            for at in (to.1..=right).map(|column| (row, column)).filter(|at| self.book.is_used(sheet, *at)) {
                puts.push(Put { at, content: Some(Content::Value(Variant::Empty)), look: None });
            }
        }
        self.book.state().copied = None;
        self.book.put(sheet, puts)?;
        self.book.bring_formats(sheet, formats);
        Ok(())
    }
}

/// All columns of these rows.
fn every(values: &[Vec<Variant>]) -> Vec<usize> {
    (0..values.first().map_or(0, Vec::len)).collect()
}

#[cfg(test)]
mod tests {
    use super::*;

    fn names() -> Vec<Variant> {
        ["Pear", "apple", "Pearl", "", "7", "70"].iter().map(|name| if name.is_empty() { Variant::Empty } else { Variant::from(*name) }).chain([Variant::Double(7.0), Variant::Double(12.0)]).collect()
    }

    fn found(criterion: &str) -> Vec<usize> {
        let asks = Asks::read(&Variant::from(criterion)).unwrap().unwrap();
        names().iter().enumerate().filter(|(_, name)| asks.passes(name)).map(|(at, _)| at).collect()
    }

    #[test]
    fn criteria_are_read_as_in_excel() {
        assert_eq!(found("Pear"), [0, 2]);
        assert_eq!(found("=pear"), [0]);
        assert_eq!(found("*p*e"), [0, 1, 2]);
        assert_eq!(found("<>Pear"), [1, 2, 3, 4, 5, 6, 7]);
        assert_eq!(found("<>Pea*"), [1, 3, 4, 5, 6, 7]);
        assert_eq!(found("="), [3]);
        assert_eq!(found("<>"), [0, 1, 2, 4, 5, 6, 7]);
        assert_eq!(found("7"), [4, 6]);
        assert_eq!(found("=7"), [4, 6]);
        assert_eq!(found("<>7"), [0, 1, 2, 3, 4, 5, 7]);
        assert_eq!(found(">7"), [7]);
        assert_eq!(found("<=pear"), [0, 1, 4, 5]);
        assert_eq!(found(" Pear"), [0; 0]);
        assert_eq!(Asks::read(&Variant::Empty).unwrap(), None);
        assert!(Asks::read(&Variant::from(">=")).is_err());
        assert!(Asks::read(&Variant::from(">P*")).is_err());
    }

    #[test]
    fn a_row_of_criteria_needs_all_and_one_row_is_enough() {
        let headings = ["name".to_string(), "unit".to_string()];
        let cells = |texts: &[[&str; 2]]| -> Vec<Vec<Variant>> {
            texts.iter().map(|row| row.iter().map(|text| if text.is_empty() { Variant::Empty } else { Variant::from(*text) }).collect()).collect()
        };
        let rows = cells(&[["Pear", "x"], ["Fig", "x"], ["Fig", "y"]]);
        let pass = |of: &[[&str; 2]]| criteria(&cells(of), &headings).map(|asked| passing(&rows, &asked));
        assert_eq!(pass(&[["NAME", "Unit"], ["Fig", "x"]]).unwrap(), [false, true, false]);
        assert_eq!(pass(&[["Name", "Unit"], ["Pear", ""], ["", "y"]]).unwrap(), [true, false, true]);
        assert_eq!(pass(&[["Name", "Unit"], ["Pear", ""], ["", ""]]).unwrap(), [true; 3]);
        assert_eq!(pass(&[["Name", "Other"]]).unwrap(), [true; 3]);
        assert!(pass(&[["Name", "Other"], ["", "x"]]).is_err());
    }

    #[test]
    fn the_headings_to_copy_to_choose_the_columns() {
        let headings = ["name".to_string(), "unit".to_string(), "price".to_string()];
        let of = |cells: &[Variant]| columns_to_copy(cells, &headings).map_err(|error| error.description);
        assert_eq!(of(&[Variant::Empty]), Ok(None));
        assert_eq!(of(&[Variant::Empty, Variant::Empty, Variant::Empty]), Ok(None));
        assert_eq!(of(&[Variant::from("PRICE"), Variant::from("name")]), Ok(Some(vec![2, 0])));
        assert_eq!(of(&[Variant::Empty, Variant::Empty]), Err(WRONG_HEADING.to_string()));
        assert_eq!(of(&[Variant::from("Nope")]), Err(WRONG_HEADING.to_string()));
    }
}
