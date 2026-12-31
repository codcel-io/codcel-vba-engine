//! `Range.GoalSeek` in a macro: the value of one cell for which the formula in another gives a number.
//!
//! The cell is left with the last number tried, not the exact answer, so the numbers tried here are the
//! ones Excel tries. They were found by logging them (`codcel-tests/vba/macros/macro-goal-seek.bas`).
//!
//! 1. The first step is 1% of the first number, or 0.01 from 0. When that is no nearer the goal, steps go to both
//!    sides, further away and closer by turns.
//! 2. After the first number that is nearer, the next is where the line through the last two meets the goal, at most
//!    ten steps away, and then at most twice the step before it.
//! 3. When that is further from the goal without passing it, shorter and longer steps are tried, four of each by turns.
//! 4. It ends when the formula is less than `MaxChange` from the goal, or after `MaxIterations`, at least 100.
//!
//! A formula that jumps past the goal takes Excel another way, which isn't known: the macro stops.

use super::moves::{areas, failed};
use super::select::given;
use super::{LiveSheet, Place};
use crate::convert::{c_dbl, c_lng};
use crate::error::VbaResult;
use crate::objects::{bind, required};
use crate::settings;
use crate::variant::{Range, Sheet, Variant};

/// What `Application.MaxChange` and `MaxIterations` are until a macro sets them.
const CHANGE: f64 = 0.001;
const ITERATIONS: usize = 100;

const NOT_VALID: &str = "Reference isn't valid.";

/// `Application.MaxChange` and `Application.MaxIterations`, where a macro set them.
#[derive(Debug, Default, Clone, Copy)]
pub(super) struct Limits {
    change: Option<f64>,
    iterations: Option<i32>,
}

/// `Application.MaxChange = 0.00001`, `Application.MaxIterations = 1000`.
/// Nothing in a function called from a cell.
pub fn set_limit(member: &str, value: &Variant) -> VbaResult<()> {
    let (change, iterations) = if member == "maxchange" { (Some(c_dbl(value)?), None) } else { (None, Some(c_lng(value)?)) };
    if change.is_some_and(|change| change < 0.0) || iterations.is_some_and(|most| !(1..=32767).contains(&most)) {
        return Err(failed(&format!("Unable to set the {} property of the Application class", if change.is_some() { "MaxChange" } else { "MaxIterations" })));
    }
    if let Some(live) = settings::current(|s| s.workbook.active.clone()).as_ref().and_then(|s| s.live()).filter(|live| !live.is_calculating()) {
        let limits = &mut live.book.state().limits;
        limits.change = change.or(limits.change);
        limits.iterations = iterations.or(limits.iterations);
    }
    super::end_copy_mode()
}

/// How a search ended.
#[derive(Debug, Clone, Copy, PartialEq)]
enum Found {
    Yes,
    No,
    /// The formula jumps or moves in steps near the goal, and Excel goes on in a way of its own.
    Unknown,
}

/// A number tried, and what the formula gave for it less the goal.
#[derive(Debug, Clone, Copy)]
struct Tried {
    x: f64,
    y: f64,
    off: f64,
}

impl Tried {
    fn crosses(&self, other: &Tried) -> bool {
        (self.off > 0.0) != (other.off > 0.0)
    }

    /// Whether Excel goes on from here, after `best`: on the other side of the goal, or no further from it. It
    /// compares with 64 bits, in which results that hardly differ are as far.
    fn is_better(&self, best: &Tried) -> bool {
        let further = if self.off > 0.0 { self.y - best.y } else { best.y - self.y };
        self.crosses(best) || (self.y != best.y && further <= self.off.abs() * 0.5f64.powi(64))
    }
}

/// Looks for the `x` for which `result` gives `goal`, from `start`, trying what Excel tries. `result` gives None
/// for an error or a text.
fn seek(start: f64, goal: f64, change: f64, most: usize, mut result: impl FnMut(f64) -> VbaResult<Option<f64>>) -> VbaResult<Found> {
    let (mut count, mut failed) = (0, false);
    let mut attempt = |x: f64| -> VbaResult<Result<Option<Tried>, Found>> {
        if count > most {
            // The number left in the cell depends on where exactly Excel's function overflows.
            return Ok(Err(if failed { Found::Unknown } else { Found::No }));
        }
        count += 1;
        let tried = result(x)?.map(|y| if y.abs() < f64::MIN_POSITIVE { 0.0 } else { y }).map(|y| Tried { x, y, off: y - goal });
        failed |= tried.is_none();
        Ok(match tried {
            Some(tried) if tried.off.abs() < change => Err(Found::Yes),
            tried => Ok(tried),
        })
    };
    // Without a result the search doesn't start, which the caller has looked at.
    let mut best = match attempt(start)? {
        Ok(Some(first)) => first,
        Ok(None) => return Ok(Found::Unknown),
        Err(end) => return Ok(end),
    };
    // On both sides of the start, further away and nearer by turns.
    let first = if start == 0.0 { 0.01 } else { start * 0.01 };
    let (mut far, mut near, mut turn) = (first, first, 0);
    let mut last;
    let mut step;
    loop {
        step = match turn {
            0 => first,
            1 => -first,
            _ => {
                let (round, part) = ((turn - 2) / 4, (turn - 2) % 4);
                match part {
                    0 => far *= 2.0,
                    2 => near /= 2.0,
                    _ => {}
                }
                let side = if round % 2 == 0 { 1.0 } else { -1.0 };
                match part {
                    0 => side * far,
                    1 => -side * far,
                    2 => -side * near,
                    _ => side * near,
                }
            }
        };
        turn += 1;
        match attempt(best.x + step)? {
            Ok(Some(tried)) if tried.is_better(&best) => {
                last = std::mem::replace(&mut best, tried);
                break;
            }
            Ok(_) => {}
            Err(end) => return Ok(end),
        }
    }
    let mut is_between = best.crosses(&last);
    let mut longest = 10.0 * step.abs();
    loop {
        // Along the line through the last two, but not too far.
        let line = -best.off * (best.x - last.x) / (best.off - last.off);
        let fits = best.off != last.off && line.abs() <= longest && (best.crosses(&last) || (line > 0.0) == (step > 0.0));
        if !fits && is_between {
            return Ok(Found::Unknown);
        }
        let taken = if fits { line } else { longest.copysign(step) };
        let tried = match attempt(best.x + taken)? {
            Ok(tried) => tried,
            Err(end) => return Ok(end),
        };
        if is_between && tried.is_none_or(|tried| tried.y == best.y || tried.y == last.y) {
            return Ok(Found::Unknown);
        }
        if let Some(tried) = tried.filter(|tried| tried.is_better(&best)) {
            is_between |= tried.crosses(&best);
            last = std::mem::replace(&mut best, tried);
            (step, longest) = (taken, 2.0 * taken.abs());
            continue;
        }
        // Further away: shorter steps and longer ones, four of each.
        let (mut short, mut long, mut turn) = (taken, taken, 1);
        loop {
            let next = if turn / 4 % 2 == 0 {
                short /= 2.0;
                short
            } else {
                long *= 2.0;
                long
            };
            turn += 1;
            match attempt(best.x + next)? {
                Ok(Some(tried)) if tried.is_better(&best) => {
                    is_between |= tried.crosses(&best);
                    last = std::mem::replace(&mut best, tried);
                    (step, longest) = (next, 2.0 * next.abs());
                    break;
                }
                Ok(_) => {}
                Err(end) => return Ok(end),
            }
        }
    }
}

impl LiveSheet {
    /// `r.GoalSeek Goal, ChangingCell`: whether it was found. Excel raises no `Change` event for it.
    pub(super) fn goal_seek(&self, range: &Range, args: Vec<Variant>, named: Vec<(&str, Variant)>) -> VbaResult<bool> {
        let mut slots = bind(&["goal", "changingcell"], args, named)?;
        let (goal, changing) = (required(&mut slots[0])?.default_value(), required(&mut slots[1])?);
        let goal = c_dbl(&goal).map_err(|_| failed("GoalSeek method of Range class failed"))?;
        let not_valid = || failed(NOT_VALID);
        let one = |areas: &[super::Area]| -> Option<Place> {
            let [area] = areas else { return None };
            ((area.0, area.1) == (area.2, area.3)).then_some((area.0, area.1))
        };
        let book = &self.book;
        book.open(self.at)?;
        book.settle()?;
        let (sheet, to) = given(book, &changing)?;
        let (Some(from), Some(to)) = (one(&areas(range)?), one(&to)) else { return Err(not_valid()) };
        let other = book.sheet_at(sheet).ok_or_else(not_valid)?;
        let cell = other.live().ok_or_else(not_valid)?;
        let holds_formula = |at: usize, place: Place| book.state().sheets[at].formulas.contains(&place);
        if !holds_formula(self.at, from) || holds_formula(sheet, to) || book.check_unlocked(sheet, &[(to.0, to.1, to.0, to.1)]).is_err() {
            return Err(not_valid());
        }
        let start = match cell.cell(to.0, to.1)? {
            Variant::Empty => 0.0,
            value @ (Variant::Double(_) | Variant::Date(_) | Variant::Currency(_)) => c_dbl(&value)?,
            _ => return Err(not_valid()),
        };
        let result = || -> VbaResult<Option<f64>> {
            // With manual calculation too, Excel calculates for each number.
            if book.is_manual() {
                book.calculate_all();
            }
            Ok(match self.cell(from.0, from.1)? {
                Variant::Boolean(on) => Some(f64::from(u8::from(on))),
                value @ (Variant::Double(_) | Variant::Date(_) | Variant::Currency(_)) => Some(c_dbl(&value)?),
                Variant::Empty => Some(0.0),
                _ => None,
            })
        };
        if result()?.is_none() {
            return Err(not_valid());
        }
        let limits = book.state().limits;
        let most = limits.iterations.map_or(ITERATIONS, |most| (most as usize).max(ITERATIONS));
        let mut is_first = true;
        let found = seek(start, goal, limits.change.unwrap_or(CHANGE), most, |x| {
            // The cell keeps what it has when that is the answer.
            if !std::mem::take(&mut is_first) {
                book.change(sheet, to, |look| Ok((Variant::Double(x), look)))?;
            }
            result()
        })?;
        book.state().copied = None;
        match found {
            Found::Yes => Ok(true),
            Found::No => Ok(false),
            Found::Unknown => Err(book.stop(format!(
                "Codcel can't tell which number Excel's GoalSeek ends with: the formula in {}!{}{} gives an error, jumps or moves in steps near the goal",
                book.tab(self.at),
                super::column_letters(from.1),
                from.0
            ))),
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    /// The numbers tried, and how it ended.
    fn path(start: f64, goal: f64, f: impl Fn(f64) -> f64) -> (Vec<f64>, Found) {
        let mut tried = Vec::new();
        let found = seek(start, goal, CHANGE, ITERATIONS, |x| {
            tried.push(x);
            Ok(Some(f(x)).filter(|y| y.is_finite()))
        });
        (tried, found.unwrap())
    }

    fn assert_path(found: (Vec<f64>, Found), excel: &[f64], end: Found) {
        assert_eq!(found.1, end, "{:?}", found.0);
        for (at, (tried, excel)) in found.0.iter().zip(excel).enumerate() {
            assert!((tried - excel).abs() <= excel.abs() * 1e-12, "{at}: {tried}, Excel {excel}");
        }
        assert!(found.0.len() == excel.len() || excel.len() < 40 && end == Found::No, "{:?}", found.0);
    }

    #[test]
    fn tries_what_excel_tries() {
        assert_path(path(10.0, 100.0, |x| x * 2.0), &[10.0, 10.1, 11.1, 13.1, 17.1, 25.1, 41.1, 50.0], Found::Yes);
        assert_path(path(5.0, 0.0, |x| x * 2.0 + 1.0), &[5.0, 5.05, 4.95, 4.45, 3.45, 1.45, -0.5], Found::Yes);
        assert_path(path(3.0, 3.0, |x| x), &[3.0], Found::Yes);
        let squares = [0.0, 0.01, 0.11, 0.31, 0.71, 1.51, 1.38382882882883, 1.41320782030727, 1.41422448793773];
        assert_path(path(0.0, 2.0, |x| x * x), &squares, Found::Yes);
        let growth = [0.05, 0.0505, 0.0555, 0.0655, 0.0722191014064699, 0.0717616072639913, 0.0717734403705758];
        assert_path(path(0.05, 2000.0, |x| 1000.0 * (1.0 + x).powi(10)), &growth, Found::Yes);
        let powers = [
            1.0, 1.01, 1.11, 1.31, 1.71, 2.51, 4.11, 5.39460023959645, 4.42499140794297, 4.54193792409762, 4.61110333085162, 4.60498081755275,
            4.60516962475075,
        ];
        assert_path(path(1.0, 100.0, f64::exp), &powers, Found::Yes);
    }

    #[test]
    fn passes_over_errors() {
        // The three below 0 aren't in the log: `LN` gives an error for them.
        let logs = [1.0, 1.01, 0.99, 0.89, 0.69, 0.29, -0.51, -0.11, 0.09, -0.011199715830485, 0.0394001420847575, 0.053733161720213, 0.0502095080214764, 0.0497705635840014];
        assert_path(path(1.0, -3.0, |x| if x > 0.0 { x.ln() } else { f64::NAN }), &logs, Found::Yes);
    }

    #[test]
    fn gives_up_where_excel_does() {
        let start = [1.0, 1.01, 0.99, 0.89, 0.69, 0.29, -0.51, -0.11, -0.91, -0.51, -0.31, -0.21, -1.71, -3.31, -6.51, -12.91, -0.16, -0.135, -0.1225, -0.11625, -25.71];
        let (tried, found) = path(1.0, -1.0, |x| x * x);
        assert_eq!((tried.len(), (tried[100] * 10.0).round()), (101, -281474976710657.0));
        assert_path((tried, found), &start, Found::No);
        let level = [1.0, 1.01, 0.99, 1.02, 0.98, 0.995, 1.005, 0.96, 1.04, 1.0025, 0.9975, 1.08, 0.92, 0.99875, 1.00125, 0.84, 1.16, 1.000625];
        let (tried, found) = path(1.0, 5.0, |_| 3.0);
        assert_eq!((tried.len(), (tried[100] * 100.0).round()), (101, -33554332.0));
        assert_path((tried, found), &level, Found::No);
    }

    #[test]
    fn a_formula_that_jumps_is_not_guessed_at() {
        assert_eq!(path(3.0, 33.0, |x| if x > 20.0 { x * 3.0 } else { x }).1, Found::Unknown);
        assert_eq!(path(40.0, 33.0, |x| (x / 5.0).ceil() * 5.0).1, Found::Unknown);
        assert_eq!(path(100.0, 2.0, |x| if x > 215.0 { f64::INFINITY } else { 10800.0 / x }).1, Found::Unknown);
    }
}
