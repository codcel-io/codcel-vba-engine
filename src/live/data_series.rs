//! `Range.DataSeries` in a macro: numbers and dates that go on from the first cell of each row or column.

use super::moves::{areas, failed, Content, Put, LAST_COLUMN, LAST_ROW};
use super::select::{flag, whole};
use super::tables::By;
use super::events::Event;
use super::{Area, LiveSheet, Place, MOST_CELLS};
use crate::convert::c_dbl;
use crate::dates::date_add;
use crate::error::VbaResult;
use crate::objects::bind;
use crate::variant::{Range, Sheet, Variant};

const ROWS: i32 = 1;
const COLUMNS: i32 = 2;
const LINEAR: i32 = -4132;
const GROWTH: i32 = 2;
const CHRONOLOGICAL: i32 = 3;
const AUTO_FILL: i32 = 4;

/// How a series goes on.
#[derive(Debug, Clone, Copy, PartialEq)]
enum Kind {
    Linear,
    Growth,
    Weekdays,
    Months(i32),
}

fn refused(what: &str) -> crate::error::VbaError {
    failed(&format!("Codcel can't make a DataSeries {what}"))
}

/// The value `by` cells after `first`.
fn value_at(kind: Kind, first: f64, step: f64, by: u32) -> VbaResult<f64> {
    let by = f64::from(by);
    Ok(match kind {
        Kind::Linear => first + by * step,
        Kind::Growth => first * step.powf(by),
        Kind::Months(months) => {
            let count = Variant::Double((by * step).floor() * f64::from(months));
            c_dbl(&date_add(&Variant::from("m"), &count, &Variant::Date(first))?)?
        }
        Kind::Weekdays => {
            // Monday is 0: the serial 2 is one.
            let is_weekend = |serial: f64| (serial.floor() - 2.0).rem_euclid(7.0) >= 5.0;
            let (mut serial, mut left) = (first, (by * step).abs());
            while left > 0.0 {
                serial += step.signum();
                if !is_weekend(serial) {
                    left -= 1.0;
                }
            }
            serial
        }
    })
}

/// Whether a value is past the last one asked for, but for what adding fractions leaves.
fn is_past(value: f64, stop: f64, up: bool) -> bool {
    let near = 1e-12 * value.abs().max(stop.abs());
    if up { value > stop + near } else { value < stop - near }
}

/// The values after `first`: `most` of them, or as far as `stop`.
fn values(kind: Kind, first: f64, step: f64, stop: Option<f64>, most: u32) -> VbaResult<Vec<f64>> {
    let up = if kind == Kind::Growth { step >= 1.0 } else { step >= 0.0 };
    let mut found = Vec::new();
    for by in 1..=most {
        let value = value_at(kind, first, step, by)?;
        if stop.is_some_and(|stop| is_past(value, stop, up)) {
            break;
        }
        if !value.is_finite() {
            return Err(refused("with numbers this large"));
        }
        if found.len() as u64 >= MOST_CELLS {
            return Err(refused("of so many cells"));
        }
        found.push(value);
    }
    Ok(found)
}

impl LiveSheet {
    /// `r.DataSeries Rowcol, Type, Date, Step, Stop, Trend`.
    pub(super) fn data_series(&self, range: &Range, args: Vec<Variant>, named: Vec<(&str, Variant)>) -> VbaResult<()> {
        let slots = bind(&["rowcol", "type", "date", "step", "stop", "trend"], args, named)?;
        let error = || failed("DataSeries method of Range class failed");
        let number = |slot: &Option<Variant>| slot.as_ref().map(|value| c_dbl(&value.default_value()).map_err(|_| error())).transpose();
        if flag(&slots[5], false)? {
            return Err(refused("with a Trend"));
        }
        let kind = whole(&slots[1], LINEAR)?;
        let unit = whole(&slots[2], 1)?;
        let step = number(&slots[3])?.unwrap_or(1.0);
        let stop = number(&slots[4])?;
        let kind = match (kind, unit) {
            (LINEAR, _) | (CHRONOLOGICAL, 1) => Kind::Linear,
            (GROWTH, _) => Kind::Growth,
            (CHRONOLOGICAL, 2) => Kind::Weekdays,
            (CHRONOLOGICAL, 3) => Kind::Months(1),
            (CHRONOLOGICAL, 4) => Kind::Months(12),
            (AUTO_FILL, _) => return Err(refused("with xlAutoFill: use AutoFill")),
            _ => return Err(error()),
        };
        if step == 0.0 && stop.is_some() {
            return Err(error());
        }
        if kind == Kind::Growth && step <= 0.0 {
            return Err(refused("that grows by a Step of 0 or less"));
        }
        if matches!(kind, Kind::Weekdays | Kind::Months(_)) && step.fract() != 0.0 {
            return Err(refused("of dates with a fraction as the Step"));
        }
        for area in areas(range)? {
            let down = match whole(&slots[0], if area.2 - area.0 > area.3 - area.1 { COLUMNS } else { ROWS })? {
                ROWS => false,
                COLUMNS => true,
                _ => return Err(error()),
            };
            self.series_in(area, down, (kind, step, stop))?;
        }
        Ok(())
    }

    fn series_in(&self, area: Area, down: bool, (kind, step, stop): (Kind, f64, Option<f64>)) -> VbaResult<()> {
        let book = &self.book;
        let (start, end, last) = if down { (area.0, area.2, LAST_ROW) } else { (area.1, area.3, LAST_COLUMN) };
        // One cell in the direction of the series goes on to the last value.
        let most = if start < end { end - start } else if stop.is_some() { last - start } else { return Ok(()) };
        if book.filters(self.at, &[area]) {
            return Err(refused("while a filter hides rows"));
        }
        let used = book.in_use(self.at, area);
        let lines = if down { area.1..=used.3.max(area.1) } else { area.0..=used.2.max(area.0) };
        let place = |line: u32, item: u32| -> Place { if down { (item, line) } else { (line, item) } };
        let (mut puts, mut like) = (Vec::new(), Vec::new());
        let mut changed: Option<Area> = None;
        for line in lines {
            let from = place(line, start);
            // Only a number goes on.
            let first = match self.cell(from.0, from.1)? {
                Variant::Empty | Variant::Boolean(_) | Variant::Error(_) | Variant::String(_) => continue,
                number => c_dbl(&number)?,
            };
            if kind == Kind::Growth && first <= 0.0 {
                return Err(refused("that grows from 0 or less"));
            }
            let look = book.look(&mut book.state().sheets[self.at], self.at, from);
            for (item, value) in (start + 1..).zip(values(kind, first, step, stop, most)?) {
                let at = place(line, item);
                puts.push(Put { at, content: Some(Content::Value(Variant::Double(value))), look: Some(look) });
                like.push((from, at));
                changed = Some(changed.map_or((at.0, at.1, at.0, at.1), |c| (c.0.min(at.0), c.1.min(at.1), c.2.max(at.0), c.3.max(at.1))));
            }
            if puts.len() as u64 > MOST_CELLS {
                return Err(refused("of so many cells"));
            }
        }
        let Some(mut changed) = changed else { return Ok(()) };
        // Excel's event has the lines before the first number too.
        if down { changed.1 = area.1 } else { changed.0 = area.0 }
        book.check_unlocked(self.at, &[changed])?;
        let locks = if book.blocks(self.at) { Vec::new() } else { book.locks_of(self.at, like.iter().copied()) };
        book.bring_locks(self.at, locks);
        let formats = book.formats_of(self.at, self.at, like.into_iter());
        book.put(self.at, puts)?;
        book.bring_formats(self.at, formats);
        book.tables_follow(self.at, &[changed], By::Filling)?;
        book.state().copied = None;
        book.raise(Event::Change, self.at, &[changed])
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn series(kind: Kind, first: f64, step: f64, stop: Option<f64>) -> Vec<f64> {
        values(kind, first, step, stop, 4).unwrap()
    }

    #[test]
    fn numbers_go_on_as_in_excel() {
        assert_eq!(series(Kind::Linear, 1.0, 3.0, Some(8.0)), [4.0, 7.0]);
        assert_eq!(series(Kind::Linear, 0.1, 0.1, Some(0.3)), [0.2, 0.1 + 0.2]);
        assert_eq!(series(Kind::Linear, 10.0, -3.0, Some(0.0)), [7.0, 4.0, 1.0]);
        // Away from the last value, there is none.
        assert_eq!(series(Kind::Linear, 1.0, -1.0, Some(5.0)), [0.0; 0]);
        assert_eq!(series(Kind::Growth, 2.0, 3.0, None), [6.0, 18.0, 54.0, 162.0]);
    }

    #[test]
    fn dates_go_on_as_in_excel() {
        assert_eq!(series(Kind::Months(1), 46053.0, 1.0, None), [46081.0, 46112.0, 46142.0, 46173.0]);
        assert_eq!(series(Kind::Months(12), 45351.0, 1.0, None), [45716.0, 46081.0, 46446.0, 46812.0]);
        assert_eq!(series(Kind::Weekdays, 46025.0, 2.0, None)[..3], [46028.0, 46030.0, 46034.0]);
        assert_eq!(series(Kind::Weekdays, 46031.0, -2.0, None), [46029.0, 46027.0, 46023.0, 46021.0]);
    }
}
