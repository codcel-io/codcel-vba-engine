//! The regional settings VBA reads from Windows to turn numbers and dates into
//! text and back (`CStr`, `&`, `CDbl`, `CDate`, `Format`, `FormatNumber`...),
//! taken from a `ValueFormat`: its decimal and
//! thousands separators and currency symbol, and its language and region's
//! date patterns (the calculation engine's CLDR table).
//!
//! The default `ValueFormat` (language `en`, no region) gives Windows'
//! English (United States) settings, `en-GB` English (United Kingdom). Other
//! languages follow CLDR, adjusted as Windows writes them: four-digit years in
//! the short date, the full date as the long date.

use crate::settings::Settings;
use crate::vba_string::VbaString;
use codcel_calculation_engine::value_format::ValueFormat;
use std::rc::Rc;

/// The order of a date's parts in the short date.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum DateOrder {
    DayMonthYear,
    MonthDayYear,
    YearMonthDay,
}

/// One locale's settings, as `Format` patterns (`dd/mm/yyyy`, `hh:mm:ss`).
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Regional {
    pub decimal: String,
    pub group: String,
    /// `FormatCurrency`'s thousands separator, which VBA also reads in
    /// numbers: a dot in Austria, where everything else, `Format(x,
    /// "Currency")` included, has a no-break space.
    pub currency_group: String,
    pub currency_symbol: String,
    /// Whether the symbol comes before the number (`£1.00`) or after
    /// (`1,00 €`).
    pub currency_before: bool,
    /// The text between the symbol and the number (a space in `1,00 €`).
    pub currency_space: String,
    pub short_date: String,
    pub long_date: String,
    pub long_time: String,
    /// What `/` is in a `Format` pattern: `.` in German.
    pub date_separator: String,
    /// What `:` is in a `Format` pattern: `.` in Finnish.
    pub time_separator: String,
    pub date_order: DateOrder,
    pub month_names: [String; 12],
    pub day_names: [String; 7],
    /// The first day of the week, from 1 (Sunday) to 7.
    pub first_day: u32,
}

/// The regions whose week starts on Sunday or Saturday (Unicode CLDR); in
/// the others it starts on Monday.
const SUNDAY_FIRST: &str = "AG AS BD BR BS BT BW BZ CA CO DM DO ET GT GU HK HN ID IL IN JM JP KE KH KR LA MH MM MO MT MX MZ \
NI NP PA PE PH PK PR PT PY SA SG SV TH TT TW UM US VE VI WS YE ZA ZW";
const SATURDAY_FIRST: &str = "AF BH DJ DZ EG IQ IR JO KW LY OM QA SD SY";

fn first_day(region: &str) -> u32 {
    let listed = |regions: &str| regions.split(' ').any(|r| r.eq_ignore_ascii_case(region));
    match () {
        () if listed(SUNDAY_FIRST) => 1,
        () if listed(SATURDAY_FIRST) => 7,
        () => 2,
    }
}

impl Regional {
    pub fn of(format: &ValueFormat) -> Regional {
        let locale = format.locale();
        let dates = &locale.dates;
        let english_gb =
            format.language.eq_ignore_ascii_case("en") && format.region.eq_ignore_ascii_case("GB");
        let short_date = four_digit_year(dates.date_formats.short);
        // Windows' English (UK) long date is `dd mmmm yyyy`; other locales'
        // is the full CLDR date, with the day name.
        let long_date = if english_gb {
            "dd mmmm yyyy".to_string()
        } else if dates.date_formats.full.contains("mmmm") {
            dates.date_formats.full.to_string()
        } else {
            // Yoruba's has `mmm`, and its months' first three letters are the same.
            dates.date_formats.full.replace("mmm", "mmmm")
        };
        let long_time = dates
            .time_formats
            .medium
            .replace(['\u{202f}', '\u{a0}'], " ");
        let pattern = locale.currency.standard;
        let currency_before = pattern
            .find('¤')
            .is_some_and(|at| at < pattern.find(['#', '0']).unwrap_or(0));
        // Windows writes a plain space where CLDR has a no-break one.
        let spaced = ["¤\u{a0}", "\u{a0}¤", "¤ ", " ¤"].iter().any(|s| pattern.contains(s));
        let currency_space = if spaced { " ".to_string() } else { String::new() };
        let austrian = format.region.eq_ignore_ascii_case("AT") && format.thousands_separator == "\u{a0}";
        let currency_group = if austrian { ".".to_string() } else { format.thousands_separator.clone() };
        let date_separator = separator(&short_date, "/");
        let time_separator = separator(&long_time, ":");
        let date_order = date_order(&short_date);
        Regional {
            decimal: format.decimal_separator.clone(),
            group: format.thousands_separator.clone(),
            currency_group,
            currency_symbol: format.currency_symbol.clone(),
            currency_before,
            currency_space,
            short_date,
            long_date,
            long_time,
            date_separator,
            time_separator,
            date_order,
            month_names: dates.months.map(String::from),
            day_names: dates.day_names.map(String::from),
            first_day: first_day(&format.region),
        }
    }

    /// `text`, written with `.` and `,`, in this locale's separators.
    pub fn localise_number(&self, text: &str) -> String {
        self.localise(text, &self.group)
    }

    /// [`localise_number`](Self::localise_number) for `FormatCurrency`.
    pub fn localise_currency(&self, text: &str) -> String {
        self.localise(text, &self.currency_group)
    }

    fn localise(&self, text: &str, group: &str) -> String {
        if self.decimal == "." && group == "," {
            return text.to_string();
        }
        text.chars()
            .map(|c| match c {
                '.' => self.decimal.clone(),
                ',' => group.to_string(),
                other => other.to_string(),
            })
            .collect()
    }
}

/// The regional settings of a call: the ones the VBA reads and writes text
/// in (the workbook's), and the caller's when they differ.
#[derive(Debug)]
pub struct Locales {
    pub vba: Regional,
    pub caller: Option<Regional>,
}

impl Locales {
    pub fn of(settings: &Settings) -> Locales {
        let caller = Regional::of(&settings.value_format);
        match &settings.workbook_format {
            Some(format) => {
                let vba = Regional::of(format);
                let caller = (caller != vba).then_some(caller);
                Locales { vba, caller }
            }
            None => Locales { vba: caller, caller: None },
        }
    }

    /// The current settings' locales.
    pub fn current() -> Rc<Locales> {
        crate::settings::locales()
    }

    /// Text written by `write` for a locale: in the VBA's, remembering the
    /// caller's.
    pub fn text(&self, write: impl Fn(&Regional) -> String) -> VbaString {
        let text = VbaString::from(write(&self.vba));
        match &self.caller {
            Some(caller) => text.shown_as(&write(caller)),
            None => text,
        }
    }
}

/// The text between the first two parts of a date or time pattern (`.` in
/// `dd.mm.yyyy`, `. ` in `d. m. yyyy`); `default` when it isn't plain
/// punctuation (`hh "h" mm`).
fn separator(pattern: &str, default: &str) -> String {
    let start = pattern.find(['d', 'm', 'y', 'h']).unwrap_or(0);
    let found: String = pattern[start..]
        .chars()
        .skip_while(|c| c.is_alphabetic())
        .take_while(|c| !c.is_alphabetic())
        .filter(|c| *c != '\u{200f}')
        .collect();
    if found.trim().is_empty() || found.contains('"') {
        default.to_string()
    } else {
        found
    }
}

fn date_order(short_date: &str) -> DateOrder {
    let at = |c: char| short_date.find(c).unwrap_or(usize::MAX);
    if at('y') < at('d') {
        DateOrder::YearMonthDay
    } else if at('m') < at('d') {
        DateOrder::MonthDayYear
    } else {
        DateOrder::DayMonthYear
    }
}

/// A short date pattern with a two-digit year (`m/d/yy`) as Windows writes
/// it, with four digits (`m/d/yyyy`).
fn four_digit_year(pattern: &str) -> String {
    if pattern.contains("yyyy") {
        return pattern.to_string();
    }
    if pattern.contains("yy") {
        return pattern.replacen("yy", "yyyy", 1);
    }
    pattern.replacen('y', "yyyy", 1)
}

#[cfg(test)]
mod tests {
    use super::*;

    fn tag(language: &str, region: &str) -> Regional {
        let format = ValueFormat {
            language: language.into(),
            region: region.into(),
            ..ValueFormat::default()
        };
        Regional::of(&format)
    }

    #[test]
    fn english_us_and_uk() {
        let us = tag("en", "");
        assert_eq!(
            (us.short_date.as_str(), us.long_date.as_str()),
            ("m/d/yyyy", "dddd, mmmm d, yyyy")
        );
        assert_eq!(us.long_time, "h:mm:ss AM/PM");
        assert!(us.currency_before && us.currency_space.is_empty());
        let gb = tag("en", "GB");
        assert_eq!(
            (gb.short_date.as_str(), gb.long_date.as_str()),
            ("dd/mm/yyyy", "dd mmmm yyyy")
        );
        assert_eq!(gb.long_time, "hh:mm:ss");
    }

    #[test]
    fn german() {
        let de = tag("de", "");
        assert_eq!(de.short_date, "dd.mm.yyyy");
        assert!(!de.currency_before);
        assert_eq!(de.currency_space, " ");
    }

    #[test]
    fn separators_and_order() {
        let parts = |language: &str, region: &str| {
            let r = tag(language, region);
            (r.date_separator, r.time_separator, r.date_order)
        };
        let is = |d: &str, t: &str, order: DateOrder| (d.to_string(), t.to_string(), order);
        assert_eq!(parts("en", ""), is("/", ":", DateOrder::MonthDayYear));
        assert_eq!(parts("en", "GB"), is("/", ":", DateOrder::DayMonthYear));
        assert_eq!(parts("de", ""), is(".", ":", DateOrder::DayMonthYear));
        assert_eq!(parts("sv", ""), is("-", ":", DateOrder::YearMonthDay));
        assert_eq!(parts("fi", ""), is(".", ".", DateOrder::DayMonthYear));
        assert_eq!(parts("hu", ""), is(". ", ":", DateOrder::YearMonthDay));
        assert_eq!(parts("zh", "TW").1, ":");
        assert_eq!(parts("fr", "CA").1, ":");
    }
}
