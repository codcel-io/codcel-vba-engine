//! `Application.Run` with a name that is worked out as the macro runs: which of the workbook's procedures it is.

use super::calculation::stop_with;
use super::moves::failed;
use crate::error::VbaResult;
use crate::range;
use crate::settings;
use crate::variant::{Object, Variant};

/// What a name is of.
#[derive(Debug, PartialEq)]
enum Found<'a> {
    Procedure(&'a str),
    /// One that Codcel can't run this way.
    Unsure,
    Nothing,
}

/// The name without this workbook's before it. None for another workbook's.
fn in_workbook<'n>(name: &'n str, book: &str) -> Option<&'n str> {
    let Some((of, own)) = name.rsplit_once('!') else { return Some(name) };
    let is_book = match of.strip_prefix('\'').and_then(|of| of.strip_suffix('\'')) {
        Some(quoted) => quoted.replace("''", "'").eq_ignore_ascii_case(book),
        // Excel reads other names only in quotes.
        None => of.eq_ignore_ascii_case(book) && of.chars().all(|c| c.is_alphanumeric() || matches!(c, '_' | '.')) && !of.starts_with(|c: char| c.is_ascii_digit()),
    };
    is_book.then_some(own)
}

/// `known` and `unsure` have the procedures as `module.name` in lower case, with a space between them. One in `known`
/// that starts with `*` has a name that is in another module too.
fn find<'a>(name: &str, known: &'a str, unsure: &str) -> Found<'a> {
    let name = name.to_lowercase();
    let plain = |full: &str| full.rsplit('.').next() == Some(name.as_str());
    let is_full = name.contains('.');
    for full in known.split(' ').filter(|full| !full.is_empty()) {
        let (full, is_only) = full.strip_prefix('*').map_or((full, true), |full| (full, false));
        if is_full && full == name || !is_full && is_only && plain(full) {
            return Found::Procedure(full);
        }
        if !is_full && plain(full) {
            return Found::Unsure;
        }
    }
    let is_unsure = |full: &str| if is_full { full == name } else { plain(full) };
    if unsure.split(' ').filter(|full| !full.is_empty()).any(is_unsure) { Found::Unsure } else { Found::Nothing }
}

fn given(name: &Variant) -> VbaResult<String> {
    let value = if matches!(name, Variant::Object(Object::Range(_))) { range::value(name)? } else { name.clone() };
    Ok(crate::convert::c_str(&value)?.to_string())
}

/// The procedure that `name` is of, one of `known`. An empty text when there is none.
pub fn macro_to_run(name: &Variant, known: &str, unsure: &str) -> VbaResult<Variant> {
    let text = given(name)?;
    let book = settings::current(|s| s.workbook.name.clone());
    let found = in_workbook(&text, &book).map_or(Found::Nothing, |own| find(own, known, unsure));
    match found {
        Found::Procedure(full) => Ok(full.into()),
        Found::Nothing => Ok("".into()),
        Found::Unsure => Err(stop_with(failed(&format!("Codcel can't run the macro {text} by a name that is worked out: it is behind a sheet, takes other arguments, or is in several modules")))),
    }
}

/// The error for a macro that isn't there.
pub fn no_macro(name: &Variant, _known: &str, _unsure: &str) -> VbaResult<()> {
    let name = given(name)?;
    Err(failed(&format!("Cannot run the macro '{name}'. The macro may not be available in this workbook or all macros may be disabled.")))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_procedure_is_found_by_its_names() {
        let known = "steps.step1 *steps.both other.both2";
        assert_eq!(find("Step1", known, ""), Found::Procedure("steps.step1"));
        assert_eq!(find("steps.STEP1", known, ""), Found::Procedure("steps.step1"));
        assert_eq!(find("Both", known, ""), Found::Unsure);
        assert_eq!(find("Steps.Both", known, ""), Found::Procedure("steps.both"));
        assert_eq!(find("Go", known, "sheet1.go"), Found::Unsure);
        assert_eq!(find("Step", known, "sheet1.go"), Found::Nothing);
        assert_eq!(find("", known, ""), Found::Nothing);
    }

    #[test]
    fn a_workbook_with_other_characters_needs_quotes() {
        assert_eq!(in_workbook("Step1", "my-book.xlsm"), Some("Step1"));
        assert_eq!(in_workbook("'My-Book.xlsm'!Step1", "my-book.xlsm"), Some("Step1"));
        assert_eq!(in_workbook("my-book.xlsm!Step1", "my-book.xlsm"), None);
        assert_eq!(in_workbook("Book1.xlsm!M.Step1", "book1.xlsm"), Some("M.Step1"));
        assert_eq!(in_workbook("Other.xlsm!Step1", "book1.xlsm"), None);
    }
}
