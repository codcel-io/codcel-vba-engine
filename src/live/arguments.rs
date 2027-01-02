//! The arguments of a macro that is run by itself, as `Application.Run` gives them in Excel.

use crate::boundary::from_value;
use crate::error::{VbaError, VbaResult};
use crate::convert::VbaType;
use crate::variant::{Object, Variant};
use codcel_calculation_engine::value::Value;

/// The arguments given to a macro. None is one left out.
pub fn given(arguments: &[Option<Value>]) -> Vec<Variant> {
    arguments.iter().map(|value| value.as_ref().map_or(Variant::Missing, from_value)).collect()
}

/// The argument for the parameter `name`: `declared` is its type, None for a Range, whose cells
/// are given as text, such as `Data!B2:C3`.
pub fn argument(given: Option<Variant>, name: &str, declared: Option<VbaType>, optional: bool) -> VbaResult<Variant> {
    let given = given.unwrap_or(Variant::Missing);
    if matches!(given, Variant::Missing) {
        return if optional { Ok(given) } else { Err(VbaError::with_description(449, format!("Argument not optional: {name}"))) };
    }
    let no_cells = || VbaError::with_description(13, format!("Type mismatch: {name} takes cells, such as Data!B2:C3"));
    match (declared, &given) {
        (Some(declared), _) => declared.assign(&given),
        (None, Variant::Object(Object::Range(_))) => Ok(given),
        (None, Variant::String(text)) => super::answers::cells_of(&text.to_string_lossy()).ok_or_else(no_cells),
        (None, _) => Err(no_cells()),
    }
}

/// The argument for the parameter `name`, a Worksheet: the sheet whose name is given.
pub fn sheet_argument(given: Option<Variant>, name: &str, optional: bool) -> VbaResult<Variant> {
    match given.unwrap_or(Variant::Missing) {
        Variant::Missing if optional => Ok(Variant::Missing),
        Variant::Missing => Err(VbaError::with_description(449, format!("Argument not optional: {name}"))),
        Variant::String(sheet) => crate::range::worksheet(&Variant::String(sheet.clone())).map_err(|_| {
            VbaError::with_description(9, format!("Subscript out of range: {name} takes the name of a sheet, and there is none called {}", sheet.to_string_lossy()))
        }),
        _ => Err(VbaError::with_description(13, format!("Type mismatch: {name} takes the name of a sheet"))),
    }
}

/// The value a text stands for, for a parameter that takes any: a number (`12.5`), a logical value
/// (`true`), a date (`2025-01-31`, `2025-01-31T14:30:00`), else the text.
pub fn read(text: &str) -> Value {
    let plain = text.trim();
    let is_number = !plain.is_empty() && plain.chars().all(|c| c.is_ascii_digit() || matches!(c, '.' | '-' | '+' | 'e' | 'E'));
    if let (true, Ok(n)) = (is_number, plain.parse::<f64>()) {
        if n.is_finite() {
            return Value::F64(n);
        }
    }
    if let "true" | "false" = plain.to_ascii_lowercase().as_str() {
        return Value::Bool(plain.eq_ignore_ascii_case("true"));
    }
    let at = plain.strip_suffix('Z').unwrap_or(plain);
    let day = || chrono::NaiveDate::parse_from_str(at, "%Y-%m-%d").ok()?.and_hms_opt(0, 0, 0);
    match chrono::NaiveDateTime::parse_from_str(at, "%Y-%m-%dT%H:%M:%S%.f").ok().or_else(day) {
        Some(at) => Value::ChronoDateTime(at.and_utc()),
        None => Value::String(text.to_string()),
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_sheet_is_given_by_its_name() {
        let number = |given, optional| sheet_argument(given, "ws", optional).unwrap_err().number;
        assert_eq!(number(None, false), 449);
        assert_eq!(number(Some("Nowhere".into()), true), 9);
        assert_eq!(number(Some(Variant::Long(1)), false), 13);
        assert_eq!(sheet_argument(None, "ws", true).unwrap(), Variant::Missing);
    }

    #[test]
    fn a_text_is_read_as_what_it_stands_for() {
        assert_eq!(read("12.5"), Value::F64(12.5));
        assert_eq!(read(" -3 "), Value::F64(-3.0));
        assert_eq!(read("True"), Value::Bool(true));
        assert_eq!(from_value(&read("2024-03-05")), Variant::Date(45_356.0));
        assert_eq!(from_value(&read("2024-03-05T12:00:00Z")), Variant::Date(45_356.5));
        for text in ["", "abc", "1,5", "3/5/2024", "inf", "NaN", "-", "e"] {
            assert_eq!(read(text), Value::String(text.to_string()));
        }
    }

    #[test]
    fn an_argument_has_its_parameters_type() {
        let long = |given: Option<Variant>, optional| argument(given, "n", Some(VbaType::Long), optional);
        assert_eq!(long(Some(Variant::Double(2.5)), false), Ok(Variant::Long(2)));
        assert_eq!(long(None, true), Ok(Variant::Missing));
        assert_eq!(long(Some(Variant::Missing), false).unwrap_err().description, "Argument not optional: n");
        assert_eq!(long(Some("x".into()), false).unwrap_err().number, 13);
        assert_eq!(argument(Some(Variant::Double(1.0)), "r", None, false).unwrap_err().number, 13);
    }
}
