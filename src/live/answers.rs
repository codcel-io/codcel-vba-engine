//! `MsgBox` with its answer used, `InputBox` and `Application.InputBox` in a macro. The answers
//! are given before the macro runs, and used in order. One that is missing, or that the box
//! doesn't take, stops the macro, whatever its `On Error` says: going on would do what nobody
//! asked for.

use super::calculation::on_book;
use super::LiveWorkbook;
use crate::convert::{c_lng, c_str};
use crate::error::{VbaError, VbaResult, ENDED};
use crate::objects::{bind, required};
use crate::range;
use crate::variant::Variant;

const NUMBER: i32 = 1;
const TEXT: i32 = 2;
const LOGICAL: i32 = 4;
const RANGE: i32 = 8;

/// The buttons a `MsgBox` can have, and the numbers of its answers.
const BUTTONS: [&[(&str, i32)]; 6] = [
    &[("ok", 1)],
    &[("ok", 1), ("cancel", 2)],
    &[("abort", 3), ("retry", 4), ("ignore", 5)],
    &[("yes", 6), ("no", 7), ("cancel", 2)],
    &[("yes", 6), ("no", 7)],
    &[("retry", 4), ("cancel", 2)],
];

/// The answers a macro was given and how many it has used.
#[derive(Debug, Default)]
pub(super) struct Answers {
    given: Vec<String>,
    used: usize,
}

impl LiveWorkbook {
    /// Gives the answers to the boxes the macro shows, in order: `yes` for a `MsgBox`, the text
    /// for an `InputBox` (none for Cancel).
    pub fn answer(&self, answers: &[String]) {
        self.state().answers = Answers { given: answers.to_vec(), used: 0 };
    }

    /// Stops the macro with an error that `On Error` doesn't catch.
    pub(super) fn stop(&self, text: String) -> VbaError {
        self.state().stopped = Some(VbaError::with_description(1004, text));
        VbaError::new(ENDED)
    }
}

/// Stops the macro at a statement that wasn't converted, whatever its `On Error`: going on without it could
/// give other results.
pub fn not_converted(text: &str) -> VbaError {
    super::calculation::stop_with(VbaError::with_description(1004, text))
}

/// Shows `prompt`, and gives what `read` makes of its answer. `wants` says what that can be.
fn answered<T>(prompt: &Variant, wants: &str, read: impl FnOnce(&str) -> Option<T>) -> VbaResult<T> {
    crate::messages::show(prompt, None, None)?;
    let prompt = c_str(&prompt.default_value())?.to_string();
    let next = on_book(|book| {
        let mut state = book.state();
        state.answers.used += 1;
        (state.answers.used, state.answers.given.get(state.answers.used - 1).cloned())
    });
    let Some((number, answer)) = next else {
        return Err(VbaError::with_description(1004, "A function called from a cell can't ask anything"));
    };
    let problem = match &answer {
        None => format!("The macro asks \"{prompt}\" and there is no answer {number}: give {wants}"),
        Some(answer) => match read(answer) {
            Some(value) => return Ok(value),
            None => format!("Answer {number}, \"{answer}\", doesn't fit what the macro asks, \"{prompt}\": give {wants}"),
        },
    };
    Err(on_book(|book| book.stop(problem)).unwrap_or_else(range::application_error))
}

/// `MsgBox(prompt, buttons, title)` with its answer used.
pub fn msg_box(prompt: &Variant, buttons: Option<&Variant>, title: Option<&Variant>) -> VbaResult<Variant> {
    let kind = buttons.map_or(Ok(0), |b| c_lng(&b.default_value()))? & 0xF;
    if let Some(title) = title {
        c_str(&title.default_value())?;
    }
    let buttons = usize::try_from(kind).ok().and_then(|kind| BUTTONS.get(kind));
    let buttons = buttons.ok_or_else(|| VbaError::with_description(1004, "Codcel doesn't know the buttons of this MsgBox"))?;
    let names: Vec<&str> = buttons.iter().map(|(name, _)| *name).collect();
    answered(prompt, &names.join(" or "), |answer| {
        buttons.iter().find(|(name, _)| name.eq_ignore_ascii_case(answer.trim())).map(|(_, number)| Variant::Long(*number))
    })
}

/// `InputBox(prompt, title, default)`: text, none when it is cancelled.
pub fn input_box(prompt: &Variant, title: Option<&Variant>, default: Option<&Variant>) -> VbaResult<Variant> {
    for text in [title, default].into_iter().flatten() {
        c_str(&text.default_value())?;
    }
    answered(prompt, "its text, or no text for Cancel", |answer| Some(Variant::from(answer)))
}

/// `Application.InputBox(Prompt, …, Type)`; False when it is cancelled.
pub fn application_input_box(args: Vec<Variant>, named: Vec<(&str, Variant)>) -> VbaResult<Variant> {
    let mut slots = bind(&["prompt", "title", "default", "left", "top", "helpfile", "helpcontextid", "type"], args, named)?;
    let prompt = required(&mut slots[0])?;
    let kind = slots[7].take().filter(|v| !matches!(v, Variant::Missing)).map_or(Ok(TEXT), |v| c_lng(&v.default_value()))?;
    if kind != RANGE && (kind <= 0 || kind & !(NUMBER | TEXT | LOGICAL) != 0) {
        let stop = |book: &LiveWorkbook| book.stop("Codcel's Application.InputBox gives a number, a text, a logical value or a range only".to_string());
        return Err(on_book(stop).unwrap_or_else(range::application_error));
    }
    let mut wants: Vec<&str> = [(NUMBER, "a number"), (TEXT, "a text"), (LOGICAL, "TRUE or FALSE"), (RANGE, "cells such as Data!B2:C3")]
        .into_iter()
        .filter_map(|(of, name)| (kind & of != 0).then_some(name))
        .collect();
    wants.push("no text for Cancel");
    answered(&prompt, &wants.join(", or "), |answer| if answer.is_empty() { Some(Variant::Boolean(false)) } else { value_of(answer, kind) })
}

/// The cells of `Data!B2:C3`, of the active sheet's `B2`, or of a name.
pub(super) fn cells_of(text: &str) -> Option<Variant> {
    let text = text.trim();
    let text = text.strip_prefix('=').unwrap_or(text);
    let Some((sheet, _)) = text.split_once('!') else {
        return range::sheet_range(&range::active_sheet().ok()?, &text.into(), None).ok();
    };
    // `Data!A1:B2,Data!D1`: all of one sheet.
    let places: Vec<&str> = text.split(',').map(|part| part.trim().strip_prefix(sheet)?.strip_prefix('!')).collect::<Option<_>>()?;
    let name = sheet.strip_prefix('\'').and_then(|s| s.strip_suffix('\'')).map_or(sheet.to_string(), |s| s.replace("''", "'"));
    let sheet = range::worksheet(&name.as_str().into()).ok()?;
    range::sheet_range(&sheet, &places.join(",").as_str().into(), None).ok()
}

/// What Excel makes of the text in the box; None when the box doesn't take it.
fn value_of(answer: &str, kind: i32) -> Option<Variant> {
    if kind == RANGE {
        return cells_of(answer);
    }
    // Excel calculates a formula.
    if answer.starts_with('=') {
        return None;
    }
    let logical = match answer.trim().to_ascii_uppercase().as_str() {
        "TRUE" => Some(true),
        "FALSE" => Some(false),
        _ => None,
    };
    if let (Some(value), false) = (logical, kind == TEXT) {
        return Some(if kind & LOGICAL != 0 { Variant::Boolean(value) } else { Variant::Double(f64::from(u8::from(value))) });
    }
    if kind != TEXT {
        // An amount and a date are read as this computer writes them: they must be given as numbers.
        match crate::entry::plain_number(answer) {
            Some(n) if kind & NUMBER != 0 => return Some(Variant::Double(n)),
            Some(n) if kind & TEXT == 0 => return Some(Variant::Boolean(n != 0.0)),
            None if crate::entry::number_in(answer).is_some() => return None,
            _ => {}
        }
    }
    (kind & TEXT != 0).then(|| Variant::from(answer))
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::cells::CellFacts;
    use crate::live::{run, Outcome, SavedSheet};
    use codcel_calculation_engine::input::Input;
    use codcel_calculation_engine::value_format::ValueFormat;

    /// Runs a macro that goes on after an error, whatever it is.
    fn asks(answers: &[&str], ask: impl Fn() -> VbaResult<Variant>) -> (Outcome, Option<Variant>) {
        let input = Input::new("test", ValueFormat::default());
        let sheets = vec![SavedSheet { name: "Data", ..Default::default() }];
        let book = LiveWorkbook::new(sheets, Vec::new(), CellFacts::default(), input, Box::new(|_, _, _, _| Box::pin(async { Err("no formulas".into()) })));
        book.answer(&answers.iter().map(|a| a.to_string()).collect::<Vec<_>>());
        let mut got = None;
        let outcome = run(&book, "Data", crate::Settings::default(), &[], |settings| {
            match crate::settings::enter(settings, &ask) {
                Ok(value) => got = Some(value),
                Err(e) if e.is_pending() => return Err(e),
                Err(_) => {}
            }
            Ok(())
        });
        (outcome, got)
    }

    #[test]
    fn an_answer_that_is_missing_or_does_not_fit_stops_the_macro() {
        let go_on = || msg_box(&"Go on?".into(), Some(&Variant::Long(4 + 32)), None);
        assert_eq!(asks(&["Yes"], go_on).1, Some(Variant::Long(6)));
        for (answers, text) in [
            (&[][..], "The macro asks \"Go on?\" and there is no answer 1: give yes or no"),
            (&["ok"], "Answer 1, \"ok\", doesn't fit what the macro asks, \"Go on?\": give yes or no"),
        ] {
            let (outcome, got) = asks(answers, go_on);
            assert_eq!((outcome.error_number, outcome.error_text.as_str(), got), (1004, text, None));
            assert_eq!(outcome.messages, ["Go on?"]);
        }
    }

    #[test]
    fn an_input_box_takes_what_its_type_says() {
        let of = |kind: i32, answer: &str| {
            let ask = || application_input_box(vec!["Rate?".into()], vec![("type", Variant::Long(kind))]);
            asks(&[answer], ask).1
        };
        assert_eq!(of(NUMBER, "1,234.5"), Some(Variant::Double(1234.5)));
        assert_eq!(of(NUMBER, ""), Some(Variant::Boolean(false)));
        // As this computer writes them, or calculated.
        for answer in ["$7", "3/5/2024", "abc", "=2*3"] {
            assert_eq!(of(NUMBER, answer), None, "{answer}");
        }
        assert_eq!(of(NUMBER + TEXT, "$7"), None);
        assert_eq!(of(TEXT, "$7"), Some(Variant::from("$7")));
        assert_eq!(of(LOGICAL, "yes"), None);
        assert_eq!(of(RANGE, "no cells"), None);
        assert_eq!(of(64, "1"), None);
    }
}
