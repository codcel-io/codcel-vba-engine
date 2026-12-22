//! VBA's date functions: `DateSerial`, `TimeSerial`, `Year`, `Month`, `Day`,
//! `Weekday`, `Hour`, `Minute`, `Second`, `DateAdd`, `DateDiff`, `DatePart`,
//! and date literals.
//!
//! A VBA Date is a Double counting days from 1899-12-30 on the real
//! (proleptic Gregorian) calendar, so it has no 1900-02-29:
//! `DateSerial(1900, 2, 29)` is 1900-03-01 (61), and serials below 61 are one
//! day earlier than the day Excel shows for the same number. The serial
//! itself passes between cells and VBA unchanged, so a cell showing
//! 1900-01-01 (serial 1) is 1899-12-31 to VBA.

use crate::convert::{c_date, c_dbl, c_int, c_lng, c_str};
use crate::error::{VbaError, VbaResult};
use crate::variant::Variant;
use chrono::{Datelike, Duration, NaiveDate};

fn epoch() -> NaiveDate {
    NaiveDate::from_ymd_opt(1899, 12, 30).unwrap_or_default()
}

/// The calendar day of a serial: its whole part (a negative serial's
/// fraction is a time on the same day).
pub fn serial_date(serial: f64) -> NaiveDate {
    epoch() + Duration::days(serial.trunc() as i64)
}

/// The time of a serial in whole seconds, rounded (0.999999 is midnight,
/// not 23:59:59) and read from the fraction's absolute value.
pub fn serial_seconds(serial: f64) -> u32 {
    ((serial.fract().abs() * 86_400.0).round() as u32) % 86_400
}

/// The serial of a calendar day.
pub fn date_to_serial(date: NaiveDate) -> f64 {
    (date - epoch()).num_days() as f64
}

/// `DateSerial(year, month, day)`: months and days outside their range carry
/// into the year and month (`DateSerial(2024, 13, 1)` is 2025-01-01, day 0 is
/// the last day of the previous month). A year 0-99 is read through
/// Windows' two-digit-year window, by default 1950-2049 (`DateSerial(30, 1, 1)`
/// is 2030, `DateSerial(99, 1, 1)` 1999; the VBA documentation's 1930-2029 is
/// out of date). Error 5 outside the years 100 to 9999.
pub fn date_serial(year: &Variant, month: &Variant, day: &Variant) -> VbaResult<Variant> {
    let (y, m, d) = (i64::from(c_int(year)?), i64::from(c_int(month)?), i64::from(c_int(day)?));
    let y = match y {
        0..=49 => y + 2000,
        50..=99 => y + 1900,
        _ => y,
    };
    let months = y * 12 + (m - 1);
    let (year, month) = (months.div_euclid(12), months.rem_euclid(12) + 1);
    let first = i32::try_from(year).ok().and_then(|y| NaiveDate::from_ymd_opt(y, month as u32, 1));
    let date = first.and_then(|f| f.checked_add_signed(Duration::days(d - 1))).ok_or_else(VbaError::invalid_call)?;
    if !(100..=9999).contains(&date.year()) {
        return Err(VbaError::invalid_call());
    }
    Ok(Variant::Date(date_to_serial(date)))
}

/// `TimeSerial(hour, minute, second)`: the total as a fraction of a day; values
/// past their range carry over, negative ones count back.
pub fn time_serial(hour: &Variant, minute: &Variant, second: &Variant) -> VbaResult<Variant> {
    let seconds = i64::from(c_int(hour)?) * 3600 + i64::from(c_int(minute)?) * 60 + i64::from(c_int(second)?);
    Ok(Variant::Date(seconds as f64 / 86_400.0))
}

/// Applies `f` to the date of `value` (as `CDate`), Null for Null.
fn part(value: &Variant, f: impl Fn(f64) -> i64) -> VbaResult<Variant> {
    let value = value.default_value();
    if value.is_null() {
        return Ok(Variant::Null);
    }
    Ok(Variant::Integer(f(c_date(&value)?) as i16))
}

/// `Year(d)`.
pub fn year(value: &Variant) -> VbaResult<Variant> {
    part(value, |s| i64::from(serial_date(s).year()))
}

/// `Month(d)`.
pub fn month(value: &Variant) -> VbaResult<Variant> {
    part(value, |s| i64::from(serial_date(s).month()))
}

/// `Day(d)`.
pub fn day(value: &Variant) -> VbaResult<Variant> {
    part(value, |s| i64::from(serial_date(s).day()))
}

/// `Hour(d)`.
pub fn hour(value: &Variant) -> VbaResult<Variant> {
    part(value, |s| i64::from(serial_seconds(s) / 3600))
}

/// `Minute(d)`.
pub fn minute(value: &Variant) -> VbaResult<Variant> {
    part(value, |s| i64::from(serial_seconds(s) / 60 % 60))
}

/// `Second(d)`.
pub fn second(value: &Variant) -> VbaResult<Variant> {
    part(value, |s| i64::from(serial_seconds(s) % 60))
}

/// `Weekday(d[, firstDayOfWeek])`: 1 for the first day of the week (Sunday
/// unless given; 0 is the system's, Sunday). Error 5 for a first day outside 0-7.
pub fn weekday(value: &Variant, first_day: Option<&Variant>) -> VbaResult<Variant> {
    let first = match first_day.filter(|v| !matches!(v, Variant::Missing)) {
        None => 1,
        Some(f) => match c_lng(f)? {
            0 => 1,
            f @ 1..=7 => f,
            _ => return Err(VbaError::invalid_call()),
        },
    };
    part(value, |s| {
        let sunday_based = i64::from(serial_date(s).weekday().num_days_from_sunday()) + 1;
        (sunday_based - i64::from(first)).rem_euclid(7) + 1
    })
}

/// A Date, or the date in a text; error 13 for a number, 94 for Null.
fn date_only(value: &Variant) -> VbaResult<f64> {
    match value.default_value() {
        Variant::Date(d) => Ok(d),
        Variant::Null => Err(VbaError::invalid_use_of_null()),
        other => {
            let text = c_str(&other)?.to_string_lossy();
            crate::text::parse_date_only(&text, &crate::regional::Locales::current().vba).ok_or_else(VbaError::type_mismatch)
        }
    }
}

/// `DateValue(d)`: the date, without its time.
pub fn date_value(value: &Variant) -> VbaResult<Variant> {
    Ok(Variant::Date(date_only(value)?.trunc()))
}

/// `TimeValue(d)`: the time, without its date.
pub fn time_value(value: &Variant) -> VbaResult<Variant> {
    Ok(Variant::Date(date_only(value)?.fract().abs()))
}

/// Whether a function's `abbreviate` argument asks for the short name.
fn abbreviated(value: Option<&Variant>) -> VbaResult<bool> {
    given(value).map_or(Ok(false), crate::convert::c_bool)
}

/// `MonthName(month[, abbreviate])`, in the locale's language; error 5
/// outside 1 to 12.
pub fn month_name(month: &Variant, abbreviate: Option<&Variant>) -> VbaResult<Variant> {
    let month = c_lng(month)?;
    let short = abbreviated(abbreviate)?;
    let index = usize::try_from(month - 1).ok().filter(|m| *m < 12).ok_or_else(VbaError::invalid_call)?;
    Ok(Variant::String(crate::regional::Locales::current().text(|regional| {
        regional.month_names.get(index).map_or(String::new(), |name| crate::format::name(name, short))
    })))
}

/// `WeekdayName(weekday[, abbreviate[, firstDayOfWeek]])`: the name of the
/// day that is `weekday`th in the week. Unlike in `Weekday`, a first day left
/// out is the locale's: Monday in the UK, Sunday in the US.
pub fn weekday_name(weekday: &Variant, abbreviate: Option<&Variant>, first_day: Option<&Variant>) -> VbaResult<Variant> {
    let weekday = c_lng(weekday)?;
    let short = abbreviated(abbreviate)?;
    let locales = crate::regional::Locales::current();
    let first = match given(first_day).map(c_lng).transpose()? {
        None | Some(0) => locales.vba.first_day,
        Some(f @ 1..=7) => f as u32,
        Some(_) => return Err(VbaError::invalid_call()),
    };
    if !(1..=7).contains(&weekday) {
        return Err(VbaError::invalid_call());
    }
    let index = (weekday as usize + first as usize - 2) % 7;
    Ok(Variant::String(locales.text(|regional| {
        regional.day_names.get(index).map_or(String::new(), |name| crate::format::name(name, short))
    })))
}

/// An interval of `DateAdd`, `DateDiff` and `DatePart`.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
enum Interval {
    Year,
    Quarter,
    Month,
    DayOfYear,
    Day,
    Weekday,
    Week,
    Hour,
    Minute,
    Second,
}

/// The interval named by `value` ("yyyy", "q", "m", "y", "d", "w", "ww", "h",
/// "n", "s", in any case); error 5 for any other text.
fn interval(value: &Variant) -> VbaResult<Interval> {
    let text = c_str(&value.default_value())?
        .to_string_lossy()
        .to_lowercase();
    Ok(match text.as_str() {
        "yyyy" => Interval::Year,
        "q" => Interval::Quarter,
        "m" => Interval::Month,
        "y" => Interval::DayOfYear,
        "d" => Interval::Day,
        "w" => Interval::Weekday,
        "ww" => Interval::Week,
        "h" => Interval::Hour,
        "n" => Interval::Minute,
        "s" => Interval::Second,
        _ => return Err(VbaError::invalid_call()),
    })
}

/// A left-out optional argument: not given, or `Missing`.
fn given(value: Option<&Variant>) -> Option<&Variant> {
    value.filter(|v| !matches!(v, Variant::Missing))
}

/// The first day of the week, 1 (Sunday) to 7 (Saturday); 0 or left out is
/// the system's, Sunday. Error 5 for any other number.
pub(crate) fn first_day_of_week(value: Option<&Variant>) -> VbaResult<u32> {
    match given(value) {
        None => Ok(1),
        Some(v) => match c_lng(v)? {
            0 => Ok(1),
            f @ 1..=7 => Ok(f as u32),
            _ => Err(VbaError::invalid_call()),
        },
    }
}

/// How the first week of the year is chosen.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(crate) enum FirstWeek {
    /// The week holding January 1 (`vbFirstJan1`, and the system's).
    Jan1,
    /// The first week with at least four days in the year (`vbFirstFourDays`).
    FourDays,
    /// The first full week of the year (`vbFirstFullWeek`).
    FullWeek,
}

pub(crate) fn first_week_of_year(value: Option<&Variant>) -> VbaResult<FirstWeek> {
    match given(value) {
        None => Ok(FirstWeek::Jan1),
        Some(v) => match c_lng(v)? {
            0 | 1 => Ok(FirstWeek::Jan1),
            2 => Ok(FirstWeek::FourDays),
            3 => Ok(FirstWeek::FullWeek),
            _ => Err(VbaError::invalid_call()),
        },
    }
}

/// A moment as VBA's date functions see it: a calendar day and the time on
/// it in whole seconds. A serial's fraction is the time of its day whatever
/// the sign (-1.25 is 1899-12-29 06:00), and the time is rounded to the
/// second, carrying into the next day.
#[derive(Clone, Copy, Debug, PartialEq)]
struct Moment {
    date: NaiveDate,
    seconds: i64,
}

impl Moment {
    fn of(serial: f64) -> Moment {
        let day = serial.trunc() as i64;
        let seconds = (serial.fract().abs() * 86_400.0).round() as i64;
        Moment {
            date: epoch() + Duration::days(day + seconds / 86_400),
            seconds: seconds % 86_400,
        }
    }

    /// Seconds since 1899-12-30 00:00.
    fn timestamp(self) -> i64 {
        self.day() * 86_400 + self.seconds
    }

    /// Days since 1899-12-30.
    fn day(self) -> i64 {
        (self.date - epoch()).num_days()
    }

    fn from_timestamp(t: i64) -> Moment {
        Moment {
            date: epoch() + Duration::days(t.div_euclid(86_400)),
            seconds: t.rem_euclid(86_400),
        }
    }

    /// The serial, as VBA writes it: the time counts away from zero on days
    /// before 1899-12-30. Error 5 outside the years 100 to 9999.
    fn serial(self) -> VbaResult<f64> {
        if !(100..=9999).contains(&self.date.year()) {
            return Err(VbaError::invalid_call());
        }
        let (day, time) = (self.day() as f64, self.seconds as f64 / 86_400.0);
        Ok(if day < 0.0 { day - time } else { day + time })
    }

    /// The day of the week counted from `first` (1 = Sunday): 0 to 6.
    fn weekday_from(self, first: u32) -> i64 {
        (i64::from(self.date.weekday().num_days_from_sunday()) + 1 - i64::from(first)).rem_euclid(7)
    }
}

/// The moment of a date argument, None for Null.
fn moment(value: &Variant) -> VbaResult<Option<Moment>> {
    let value = value.default_value();
    if value.is_null() {
        return Ok(None);
    }
    Ok(Some(Moment::of(c_date(&value)?)))
}

/// The day `months` months after `date`, on the same day of the month or the
/// month's last day when it is shorter. Error 5 outside the years 100 to 9999.
fn add_months(date: NaiveDate, months: i64) -> VbaResult<NaiveDate> {
    let total = i64::from(date.year()) * 12 + i64::from(date.month0()) + months;
    let year = i32::try_from(total.div_euclid(12)).map_err(|_| VbaError::invalid_call())?;
    let month = total.rem_euclid(12) as u32 + 1;
    if !(100..=9999).contains(&year) {
        return Err(VbaError::invalid_call());
    }
    let mut day = date.day();
    loop {
        if let Some(d) = NaiveDate::from_ymd_opt(year, month, day) {
            return Ok(d);
        }
        day -= 1;
    }
}

/// `DateAdd(interval, number, date)`: the date `number` intervals later
/// (earlier when negative), a Date. Months, quarters and years keep the day
/// of the month, or take the month's last day; "y", "d" and "w" all add days;
/// "ww" adds weeks. `number` is rounded to a whole number as `CLng` rounds.
/// Null for a Null date; error 5 for an unknown interval or a result outside
/// the years 100 to 9999.
pub fn date_add(interval_name: &Variant, number: &Variant, date: &Variant) -> VbaResult<Variant> {
    let unit = interval(interval_name)?;
    // A fractional number is truncated (Excel: `DateAdd("d", 1.5, d)` adds one
    // day, -1.5 subtracts one), error 6 beyond a Long.
    let x = c_dbl(number)?.trunc();
    if !(f64::from(i32::MIN)..=f64::from(i32::MAX)).contains(&x) {
        return Err(VbaError::overflow());
    }
    let n = x as i64;
    let Some(at) = moment(date)? else {
        return Ok(Variant::Null);
    };
    let moved = match unit {
        Interval::Year => Moment {
            date: add_months(at.date, n * 12)?,
            ..at
        },
        Interval::Quarter => Moment {
            date: add_months(at.date, n * 3)?,
            ..at
        },
        Interval::Month => Moment {
            date: add_months(at.date, n)?,
            ..at
        },
        Interval::DayOfYear | Interval::Day | Interval::Weekday => {
            Moment::from_timestamp(at.timestamp() + n * 86_400)
        }
        Interval::Week => Moment::from_timestamp(at.timestamp() + n * 7 * 86_400),
        Interval::Hour => Moment::from_timestamp(at.timestamp() + n * 3_600),
        Interval::Minute => Moment::from_timestamp(at.timestamp() + n * 60),
        Interval::Second => Moment::from_timestamp(at.timestamp() + n),
    };
    Ok(Variant::Date(moved.serial()?))
}

/// `DateDiff(interval, date1, date2[, firstDayOfWeek[, firstWeekOfYear]])`:
/// how many interval boundaries lie between the two dates, negative when
/// `date2` is earlier, a Long. It counts calendar boundaries, not whole
/// periods: from 2023-12-31 to 2024-01-01 is one year and from 10:59 to 11:00
/// one hour. "w" counts whole weeks; "ww" counts the first days of the week
/// (Sunday unless given) after `date1` up to and including `date2`; the first
/// day is only read (error 5 outside 0 to 7) for "ww", and the first week of
/// the year never is. Null when either date is Null. A Long, or a Double when
/// the count is beyond a Long (64-bit VBA gives a LongLong:
/// `DateDiff("s", 0, #2024-01-15#)` is 3914438400).
///
/// A serial between -1 and 0 (1899-12-30, counted back) is, for "h", "n"
/// and "s", a moment just before its time of day, as Excel counts it:
/// `DateDiff("n", -0.5, 0.5)` is 1, `DateDiff("h", -0.75, 0.25)` is -11.
pub fn date_diff(
    interval_name: &Variant,
    date1: &Variant,
    date2: &Variant,
    first_day: Option<&Variant>,
    _first_week: Option<&Variant>,
) -> VbaResult<Variant> {
    let unit = interval(interval_name)?;
    let first = if unit == Interval::Week { first_day_of_week(first_day)? } else { 1 };
    let (Some(a), Some(b)) = (moment(date1)?, moment(date2)?) else {
        return Ok(Variant::Null);
    };
    // Milliseconds since 1899-12-30, a serial between -1 and 0 one less.
    let early = |value: &Variant| -> VbaResult<i64> {
        let serial = c_date(&value.default_value())?;
        Ok(i64::from(serial > -1.0 && serial < 0.0 && serial.fract() != 0.0))
    };
    let (early_a, early_b) = (early(date1)?, early(date2)?);
    let units = |m: Moment, early: i64, seconds: i64| (m.timestamp() * 1_000 - early).div_euclid(seconds * 1_000);
    let months = |m: Moment| i64::from(m.date.year()) * 12 + i64::from(m.date.month0());
    let quarters = |m: Moment| i64::from(m.date.year()) * 4 + i64::from(m.date.month0() / 3);
    let week_start = |m: Moment| m.day() - m.weekday_from(first);
    let count = match unit {
        Interval::Year => i64::from(b.date.year() - a.date.year()),
        Interval::Quarter => quarters(b) - quarters(a),
        Interval::Month => months(b) - months(a),
        Interval::DayOfYear | Interval::Day => b.day() - a.day(),
        Interval::Weekday => (b.day() - a.day()) / 7,
        Interval::Week => (week_start(b) - week_start(a)) / 7,
        Interval::Hour => units(b, early_b, 3_600) - units(a, early_a, 3_600),
        Interval::Minute => units(b, early_b, 60) - units(a, early_a, 60),
        Interval::Second => units(b, early_b, 1) - units(a, early_a, 1),
    };
    Ok(i32::try_from(count).map_or(Variant::Double(count as f64), Variant::Long))
}

/// The week of the year of `date` (1 to 53), the week starting on `first`
/// (1 = Sunday) and the first week chosen by `rule`. A day before the
/// year's first week is in the last week of the year before.
pub(crate) fn week_of_year(date: NaiveDate, first: u32, rule: FirstWeek) -> i64 {
    let at = |d: NaiveDate| Moment {
        date: d,
        seconds: 0,
    };
    let week1_start = |year: i32| -> NaiveDate {
        let jan1 = NaiveDate::from_ymd_opt(year, 1, 1).unwrap_or_default();
        let offset = at(jan1).weekday_from(first);
        let start = jan1 - Duration::days(offset);
        let days_in_year = 7 - offset;
        let full = match rule {
            FirstWeek::Jan1 => true,
            FirstWeek::FourDays => days_in_year >= 4,
            FirstWeek::FullWeek => offset == 0,
        };
        if full {
            start
        } else {
            start + Duration::days(7)
        }
    };
    // A day in the week that starts the next year's first week is in week 1
    // (ISO 8601 weeks: 2024-12-30 is week 1 of 2025). Only the four-day rule
    // can start the first week before January 1.
    if rule == FirstWeek::FourDays && date >= week1_start(date.year() + 1) {
        return 1;
    }
    let mut start = week1_start(date.year());
    if date < start {
        start = week1_start(date.year() - 1);
    }
    (date - start).num_days() / 7 + 1
}

/// `DatePart(interval, date[, firstDayOfWeek[, firstWeekOfYear]])`: one part
/// of a date as an Integer: the year, quarter (1-4), month, day of the year
/// ("y"), day, weekday ("w", 1 for the first day of the week), week of the
/// year ("ww"), hour, minute or second. Null for a Null date.
pub fn date_part(
    interval_name: &Variant,
    date: &Variant,
    first_day: Option<&Variant>,
    first_week: Option<&Variant>,
) -> VbaResult<Variant> {
    let unit = interval(interval_name)?;
    let first = first_day_of_week(first_day)?;
    let rule = first_week_of_year(first_week)?;
    let Some(at) = moment(date)? else {
        return Ok(Variant::Null);
    };
    let d = at.date;
    let part = match unit {
        Interval::Year => i64::from(d.year()),
        Interval::Quarter => i64::from(d.month0() / 3 + 1),
        Interval::Month => i64::from(d.month()),
        Interval::DayOfYear => i64::from(d.ordinal()),
        Interval::Day => i64::from(d.day()),
        Interval::Weekday => at.weekday_from(first) + 1,
        Interval::Week => week_of_year(d, first, rule),
        Interval::Hour => at.seconds / 3_600,
        Interval::Minute => at.seconds / 60 % 60,
        Interval::Second => at.seconds % 60,
    };
    Ok(Variant::Integer(part as i16))
}

/// A date literal's value: `#1/15/2024#`, `#12:30:00 PM#`, `#2/29/2000 6:00:00 AM#`.
/// The date part is always month/day/year, whatever the locale.
pub fn date_literal(text: &str) -> VbaResult<Variant> {
    let t = text.trim().trim_matches('#').trim();
    let (date_part, time_part) = match t.split_once(' ') {
        Some((d, rest)) if d.contains('/') => (Some(d), Some(rest.trim())),
        _ if t.contains('/') => (Some(t), None),
        _ => (None, Some(t)),
    };
    let day = match date_part {
        Some(d) => {
            let date = NaiveDate::parse_from_str(d, "%m/%d/%Y").map_err(|_| VbaError::type_mismatch())?;
            date_to_serial(date)
        }
        None => 0.0,
    };
    let time = match time_part {
        Some(t) => match crate::text::parse_date(t, &crate::regional::Locales::current().vba) {
            Some(fraction) if (0.0..1.0).contains(&fraction) => fraction,
            _ => return Err(VbaError::type_mismatch()),
        },
        None => 0.0,
    };
    Ok(Variant::Date(day + time))
}

/// The current wall-clock time, in the timezone of the current settings'
/// `ValueFormat` (see [`crate::settings`]), as VBA's local time.
pub(crate) fn today() -> NaiveDate {
    wall_clock().date()
}

fn wall_clock() -> chrono::NaiveDateTime {
    crate::settings::current(|s| codcel_calculation_engine::clock::now(&s.value_format)).naive_utc()
}

/// `Now`: today's date and the time, a Date.
pub fn now() -> Variant {
    Variant::Date(crate::text::date_time_to_serial(wall_clock()))
}

/// `Date`: today's date, a Date with no time.
pub fn date() -> Variant {
    Variant::Date(crate::text::date_time_to_serial(wall_clock()).floor())
}

/// `Time`: the time of day, a Date on 1899-12-30.
pub fn time() -> Variant {
    let serial = crate::text::date_time_to_serial(wall_clock());
    Variant::Date(serial - serial.floor())
}

/// `Timer`: seconds since midnight, a Single.
pub fn timer() -> Variant {
    use chrono::Timelike;
    let at = wall_clock();
    let seconds = f64::from(at.num_seconds_from_midnight()) + f64::from(at.nanosecond() % 1_000_000_000) / 1e9;
    Variant::Single(seconds as f32)
}

#[cfg(test)]
mod tests {
    use super::*;

    fn ds(y: i16, m: i16, d: i16) -> VbaResult<Variant> {
        date_serial(&Variant::Integer(y), &Variant::Integer(m), &Variant::Integer(d))
    }

    #[test]
    fn date_serial_carries_and_has_no_1900_leap_day() {
        assert_eq!(ds(2024, 1, 15), Ok(Variant::Date(45306.0)));
        assert_eq!(ds(1900, 2, 29), Ok(Variant::Date(61.0)));
        assert_eq!(ds(1900, 1, 1), Ok(Variant::Date(2.0)));
        assert_eq!(ds(2024, 0, 1), Ok(Variant::Date(45261.0)));
        assert_eq!(ds(0, 0, 0), Ok(Variant::Date(36494.0)));
        assert_eq!(ds(30, 1, 1), Ok(Variant::Date(47484.0)));
        assert_eq!(ds(100, 1, 1), Ok(Variant::Date(-657434.0)));
        assert_eq!(ds(10000, 1, 1), Err(VbaError::invalid_call()));
    }

    #[test]
    fn parts() {
        assert_eq!(day(&Variant::Double(1.0)), Ok(Variant::Integer(31)));
        assert_eq!(hour(&Variant::Double(-1.75)), Ok(Variant::Integer(18)));
        assert_eq!(second(&Variant::Double(0.999999)), Ok(Variant::Integer(0)));
        assert_eq!(weekday(&Variant::Double(0.0), None), Ok(Variant::Integer(7)));
        assert_eq!(weekday(&Variant::Double(45306.0), Some(&Variant::Integer(2))), Ok(Variant::Integer(1)));
    }

    fn s(text: &str) -> Variant {
        Variant::from(text)
    }

    fn ymd_hms(serial: f64) -> (i32, u32, u32, i64) {
        let m = Moment::of(serial);
        (m.date.year(), m.date.month(), m.date.day(), m.seconds)
    }

    fn add(interval: &str, n: f64, serial: f64) -> VbaResult<Variant> {
        date_add(&s(interval), &Variant::Double(n), &Variant::Double(serial))
    }

    #[test]
    fn date_add_clamps_months_and_keeps_the_time() {
        assert_eq!(
            add("m", 1.0, 45322.75).map(|d| ymd_hms(c_date(&d).unwrap_or_default())),
            Ok((2024, 2, 29, 64_800))
        );
        assert_eq!(
            add("yyyy", 1.0, 45351.0).map(|d| ymd_hms(c_date(&d).unwrap_or_default())),
            Ok((2025, 2, 28, 0))
        );
        assert_eq!(add("w", 3.0, 45322.0), Ok(Variant::Date(45325.0)));
        assert_eq!(add("ww", 2.0, 45322.0), Ok(Variant::Date(45336.0)));
        assert_eq!(add("H", 6.0, 45306.0), Ok(Variant::Date(45306.25)));
        assert_eq!(add("d", 2.5, 45306.0), Ok(Variant::Date(45308.0)));
        assert_eq!(add("d", 1.5, 45306.0), Ok(Variant::Date(45307.0)));
        assert_eq!(add("d", -1.5, 45306.0), Ok(Variant::Date(45305.0)));
        assert_eq!(add("dd", 1.0, 45306.0), Err(VbaError::invalid_call()));
        assert_eq!(add("d", 1.0, 2_958_465.0), Err(VbaError::invalid_call()));
        assert_eq!(
            date_add(&s("d"), &Variant::Integer(1), &Variant::Null),
            Ok(Variant::Null)
        );
    }

    #[test]
    fn date_add_before_1899_12_30_counts_the_time_forward() {
        // -1.25 is 1899-12-29 06:00; a day later is 1899-12-30 06:00.
        assert_eq!(add("d", 1.0, -1.25), Ok(Variant::Date(0.25)));
        assert_eq!(add("h", -30.0, 0.25), Ok(Variant::Date(-1.0)));
        assert_eq!(add("h", 1.0, -0.75), Ok(Variant::Date(0.75 + 1.0 / 24.0)));
    }

    fn diff(interval: &str, a: f64, b: f64, first: Option<i32>) -> VbaResult<Variant> {
        let first = first.map(Variant::Long);
        date_diff(
            &s(interval),
            &Variant::Double(a),
            &Variant::Double(b),
            first.as_ref(),
            None,
        )
    }

    #[test]
    fn date_diff_counts_boundaries() {
        assert_eq!(diff("d", 45306.9, 45307.1, None), Ok(Variant::Long(1)));
        assert_eq!(diff("yyyy", 45291.0, 45292.0, None), Ok(Variant::Long(1)));
        assert_eq!(diff("m", 45322.0, 45291.0, None), Ok(Variant::Long(-1)));
        assert_eq!(diff("q", 45382.0, 45383.0, None), Ok(Variant::Long(1)));
        assert_eq!(diff("h", 45306.4999, 45306.5, None), Ok(Variant::Long(1)));
        assert_eq!(diff("w", 45319.0, 45306.0, None), Ok(Variant::Long(-1)));
        assert_eq!(diff("ww", 45305.0, 45312.0, None), Ok(Variant::Long(1)));
        assert_eq!(diff("ww", 45305.0, 45306.0, Some(2)), Ok(Variant::Long(1)));
        assert_eq!(diff("s", 0.0, 45306.0, None), Ok(Variant::Double(3_914_438_400.0)));
        assert_eq!(diff("ww", 0.0, 1.0, Some(8)), Err(VbaError::invalid_call()));
        assert_eq!(diff("d", 0.0, 1.0, Some(-1)), Ok(Variant::Long(1)));
        assert_eq!(diff("h", -0.75, 0.25, None), Ok(Variant::Long(-11)));
        assert_eq!(diff("h", -1.25, 0.25, None), Ok(Variant::Long(24)));
        assert_eq!(diff("n", -0.5, 0.5, None), Ok(Variant::Long(1)));
    }

    fn week(serial: f64, first: i32, rule: i32) -> VbaResult<Variant> {
        date_part(
            &s("ww"),
            &Variant::Double(serial),
            Some(&Variant::Long(first)),
            Some(&Variant::Long(rule)),
        )
    }

    #[test]
    fn date_part_weeks() {
        assert_eq!(week(45657.0, 1, 1), Ok(Variant::Integer(53)));
        // ISO weeks: 2021-01-01 is week 53 of 2020, 2024-12-30 week 1 of 2025.
        assert_eq!(week(44197.0, 2, 2), Ok(Variant::Integer(53)));
        assert_eq!(week(45656.0, 2, 2), Ok(Variant::Integer(1)));
        assert_eq!(week(46023.0, 2, 2), Ok(Variant::Integer(1)));
        // First full week: 2021-01-01 (a Friday) is in 2020's last week.
        assert_eq!(week(44197.0, 2, 3), Ok(Variant::Integer(52)));
        assert_eq!(week(45306.0, 1, 4), Err(VbaError::invalid_call()));
        let part = |i: &str, x: f64| date_part(&s(i), &Variant::Double(x), None, None);
        assert_eq!(part("y", 61.0), Ok(Variant::Integer(60)));
        assert_eq!(part("q", 45657.0), Ok(Variant::Integer(4)));
        assert_eq!(part("h", -1.75), Ok(Variant::Integer(18)));
    }

    #[test]
    fn literals() {
        assert_eq!(date_literal("#1/15/2024#"), Ok(Variant::Date(45306.0)));
        assert_eq!(date_literal("#12:00:00 AM#"), Ok(Variant::Date(0.0)));
        assert_eq!(date_literal("#2/29/2000 6:00:00 AM#"), Ok(Variant::Date(36585.25)));
    }
}
