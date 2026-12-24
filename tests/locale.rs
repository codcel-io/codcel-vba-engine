//! Numbers and dates in text, in the workbook's and the caller's locale.
//!
//! The expected text follows VBA's rules and the engine's CLDR table. Seven
//! locales are compared with Excel in `codcel-vba/corpus-tests`
//! (`tests/locale_text.rs`), which lists where the table differs from Windows.

#![allow(clippy::unwrap_used)]

use codcel_calculation_engine::value::Value;
use codcel_calculation_engine::value_format::ValueFormat;
use codcel_vba_engine::compare::CompareMode;
use codcel_vba_engine::{boundary, convert, format, ops, settings, strings, worksheet, Settings, Variant};

const TAGS: [&str; 22] = [
    "en-US", "en-GB", "en-IE", "de-DE", "de-AT", "de-CH", "fr-FR", "fr-CH", "fr-CA", "es-ES", "it-IT", "pt-PT", "nl-NL",
    "pl-PL", "cs-CZ", "hu-HU", "hr-HR", "bg-BG", "el-GR", "da-DK", "fi-FI", "sv-SE",
];

/// 2024-01-15 and 2024-01-05 18:05.
const DAY: f64 = 45306.0;
const DAY_TIME: f64 = 45296.0 + (18.0 * 60.0 + 5.0) / 1440.0;

fn run<T>(workbook: &str, caller: &str, f: impl FnOnce() -> T) -> T {
    let settings = Settings {
        value_format: ValueFormat::from_language(caller),
        workbook_format: Some(ValueFormat::from_language(workbook)),
        ..Settings::default()
    };
    settings::enter(&settings, f)
}

/// What the caller gets for text the VBA returns.
fn returned(value: Variant) -> String {
    match boundary::to_value(Ok(value)) {
        Value::String(s) => s,
        other => format!("{other:?}"),
    }
}

fn c_str(value: Variant) -> Variant {
    Variant::String(convert::c_str(&value).unwrap())
}

fn fmt(value: Variant, pattern: &str) -> Variant {
    format::format(&value, Some(&pattern.into())).unwrap()
}

fn replace(text: &Variant, find: &str, with: &str) -> Variant {
    strings::replace(text, &find.into(), &with.into(), None, None, CompareMode::Binary).unwrap()
}

#[test]
fn text_follows_the_locale() {
    // CStr(1234.5), Format "#,##0.00", CStr(date), Format "dd/mm/yyyy", CStr(date and time).
    let expected = [
        ("en-US", "1234.5", "1,234.50", "1/15/2024", "15/01/2024", "1/5/2024 6:05:00 PM"),
        ("en-GB", "1234.5", "1,234.50", "15/01/2024", "15/01/2024", "05/01/2024 18:05:00"),
        ("de-DE", "1234,5", "1.234,50", "15.01.2024", "15.01.2024", "05.01.2024 18:05:00"),
        ("fr-FR", "1234,5", "1\u{202f}234,50", "15/01/2024", "15/01/2024", "05/01/2024 18:05:00"),
        ("pt-PT", "1234,5", "1\u{a0}234,50", "15/01/2024", "15/01/2024", "05/01/2024 18:05:00"),
        ("de-CH", "1234.5", "1'234.50", "15.01.2024", "15.01.2024", "05.01.2024 18:05:00"),
        ("sv-SE", "1234,5", "1 234,50", "2024-01-15", "15-01-2024", "2024-01-05 18:05:00"),
    ];
    for (tag, number, grouped, date, pattern, date_time) in expected {
        // As the workbook's own locale, and as another workbook's caller.
        for workbook in [tag, "en-US", "en-GB", "de-DE"] {
            run(workbook, tag, || {
                let context = format!("{workbook} for {tag}");
                assert_eq!(returned(c_str(1234.5.into())), number, "{context}");
                assert_eq!(returned(fmt(1234.5.into(), "#,##0.00")), grouped, "{context}");
                assert_eq!(returned(fmt(1234.5.into(), "Standard")), grouped, "{context}");
                assert_eq!(returned(c_str(Variant::Date(DAY))), date, "{context}");
                assert_eq!(returned(fmt(Variant::Date(DAY), "Short Date")), date, "{context}");
                assert_eq!(returned(fmt(Variant::Date(DAY), "dd/mm/yyyy")), pattern, "{context}");
                assert_eq!(returned(c_str(Variant::Date(DAY_TIME))), date_time, "{context}");
                let joined = ops::concat(&"Total: ".into(), &1234.5.into()).unwrap();
                assert_eq!(returned(joined), format!("Total: {number}"), "{context}");
            });
        }
    }
}

/// What VBA writes but does not read back, in one pair of locales.
fn round_trip_failures(workbook: &str, caller: &str) -> Vec<String> {
    let mut failures = Vec::new();
    run(workbook, caller, || {
        let mut check = |what: &str, text: &Variant, back: f64, expected: f64| {
            if (back - expected).abs() > 1e-9 * expected.abs().min(1.0) || back.is_nan() {
                failures.push(format!("{workbook} for {caller}: {what} {text:?} is {back}, not {expected}"));
            }
        };
        for x in [0.0, 1.5, -1.5, 1234.5, 1234567.25, 0.001, 1e20, 1.5e-20] {
            let text = c_str(x.into());
            check("CStr", &text, convert::c_dbl(&text).unwrap_or(f64::NAN), x);
        }
        for pattern in ["0.00", "#,##0.00", "Standard", "Fixed"] {
            for x in [1.5, -1234.5, 1234567.25] {
                let text = fmt(x.into(), pattern);
                check(pattern, &text, convert::c_dbl(&text).unwrap_or(f64::NAN), x);
                check("IsNumeric", &text, f64::from(u8::from(convert::is_numeric(&text))), 1.0);
            }
        }
        for d in [DAY, DAY_TIME, 0.75, 0.0, 1.0, -1.25, 36526.0, 2958465.0, 45_270.423_611_111_11] {
            for text in [c_str(Variant::Date(d)), format::format_date_time(&Variant::Date(d), None).unwrap()] {
                // Whole seconds are written, so a date is read back to within rounding.
                let back = convert::c_date(&text).unwrap_or(f64::NAN);
                check("date", &text, if (back - d).abs() < 1e-9 { d } else { back }, d);
            }
        }
        for d in [DAY, 45296.0] {
            for pattern in ["dd/mm/yyyy", "Short Date", "Long Date"] {
                // 05/01 is read in the locale's order, as VBA does.
                if pattern == "dd/mm/yyyy" && d == 45296.0 {
                    continue;
                }
                let text = fmt(Variant::Date(d), pattern);
                check(pattern, &text, convert::c_date(&text).unwrap_or(f64::NAN), d);
            }
        }
        // Every month's and weekday's name.
        for d in (0..12).map(|month| 45306.0 + 31.0 * f64::from(month)) {
            let text = fmt(Variant::Date(d), "Long Date");
            check("Long Date", &text, convert::c_date(&text).unwrap_or(f64::NAN), d);
        }
    });
    failures
}

/// Text VBA writes it reads back, whoever calls.
#[test]
fn round_trips_in_every_pair_of_locales() {
    let pairs = TAGS.iter().flat_map(|workbook| TAGS.iter().map(move |caller| (workbook, caller)));
    let failures: Vec<String> = pairs.flat_map(|(workbook, caller)| round_trip_failures(workbook, caller)).collect();
    assert!(failures.is_empty(), "{} failures:\n{}", failures.len(), failures.join("\n"));
}

/// The same for every locale the engine has data for.
#[test]
fn round_trips_in_every_locale_there_is_data_for() {
    let pairs = codcel_calculation_engine::locale::tags().flat_map(|tag| [tag, "de-DE", "en-US"].map(|caller| (tag, caller)));
    let failures: Vec<String> = pairs.flat_map(|(workbook, caller)| round_trip_failures(workbook, caller)).collect();
    assert!(failures.is_empty(), "{} failures:\n{}", failures.len(), failures.join("\n"));
}

/// Every result but the text returned is the same for every caller.
#[test]
fn the_caller_changes_no_calculation() {
    for caller in TAGS {
        run("de-DE", caller, || {
            assert_eq!(convert::c_dbl(&"1,5".into()), Ok(1.5), "{caller}");
            assert_eq!(convert::c_date(&"05.01.2024".into()), Ok(45296.0), "{caller}");
            assert_eq!(strings::len(&1234.5.into()), Ok(Variant::Long(6)), "{caller}");
            assert_eq!(c_str(1.5.into()), "1,5".into(), "{caller}");
            assert_eq!(ops::add(&c_str(1.5.into()), &1.0.into(), ops::Promote::Yes), Ok(2.5.into()), "{caller}");
            let sum = worksheet::call("Sum", &["1,5".into(), 1.0.into()], worksheet::Form::WorksheetFunction);
            assert_eq!(sum, Ok(2.5.into()), "{caller}");
            // `Val` and `Str` only know the point.
            assert_eq!(convert::val(&"1,5".into()), Ok(1.0), "{caller}");
            assert_eq!(convert::str(&1.5.into()).map(|s| s.to_shown_string()), Ok(" 1.5".to_string()), "{caller}");
            // VBA that picks its own separators gets them.
            assert_eq!(returned(replace(&c_str(1.5.into()), ",", ".")), "1.5", "{caller}");
            assert_eq!(returned(replace(&c_str(1.5.into()), ".", "")), "1,5", "{caller}");
        });
    }
}

#[test]
fn text_is_shown_in_the_callers_locale_after_string_functions() {
    run("en-GB", "de-DE", || {
        let price = fmt(1234.5.into(), "#,##0.00");
        assert_eq!(returned(strings::trim(&price).unwrap()), "1.234,50");
        assert_eq!(returned(strings::left(&price, &3.0.into()).unwrap()), "1,2");
        assert_eq!(returned(replace(&ops::concat(&"x ".into(), &price).unwrap(), "x", "y")), "y 1.234,50");
        assert_eq!(returned(strings::ucase(&fmt(Variant::Date(DAY), "mmmm")).unwrap()), "JANUAR");
        assert_eq!(returned(fmt(1.5.into(), "0.0 \"a.b\"")), "1,5 a.b");
        let fixed = worksheet::call("Fixed", &[1234.5.into(), 2.0.into()], worksheet::Form::WorksheetFunction);
        assert_eq!(returned(fixed.unwrap()), "1.234,50");
    });
}

/// `cargo test --release --test locale timing -- --ignored --nocapture`
#[test]
#[ignore]
fn timing() {
    for caller in ["en-GB", "de-DE"] {
        run("en-GB", caller, || {
            let start = std::time::Instant::now();
            let mut total = 0;
            for i in 0..1_000_000 {
                let text = ops::concat(&"n ".into(), &(f64::from(i) + 0.5).into()).unwrap();
                total += matches!(text, Variant::String(_)) as usize;
            }
            println!("{caller}: {total} `\"n \" & x` in {:?}", start.elapsed());
        });
    }
}
