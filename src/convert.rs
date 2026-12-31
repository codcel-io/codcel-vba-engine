//! Type conversion: the `C…` functions and the implicit conversion on
//! assignment to a typed variable.
//!
//! The two differ on an Error value: `CDbl(CVErr(2042))` is 2042 and
//! `CStr(CVErr(2042))` is "Error 2042", but `d = CVErr(2042)` with `d As
//! Double` is error 13.

use crate::decimal::Decimal;
use crate::error::{VbaError, VbaResult};
use crate::regional::Locales;
use crate::text;
use crate::variant::{Currency, Variant};
use crate::vba_string::VbaString;

/// The largest and smallest Date serials (9999-12-31 23:59:59 and
/// 0100-01-01).
const DATE_MAX: f64 = 2_958_465.999_988_426;
const DATE_MIN: f64 = -657_434.0;

/// The declared type of a variable, parameter or function result.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum VbaType {
    Variant,
    Boolean,
    Byte,
    Integer,
    Long,
    LongLong,
    Single,
    Double,
    Currency,
    Date,
    String,
    /// `String * n`, as an array's element type.
    FixedString(u16),
    /// Any object type, as an array's element type.
    Object,
}

impl VbaType {
    /// The type named in a declaration (`As Long`); None for objects, user
    /// types and anything the runtime doesn't hold.
    pub fn from_name(name: &str) -> Option<Self> {
        Some(match name.to_ascii_lowercase().as_str() {
            "variant" => Self::Variant,
            "boolean" => Self::Boolean,
            "byte" => Self::Byte,
            "integer" => Self::Integer,
            "long" => Self::Long,
            "longlong" | "longptr" => Self::LongLong,
            "single" => Self::Single,
            "double" => Self::Double,
            "currency" => Self::Currency,
            "date" => Self::Date,
            "string" => Self::String,
            _ => return None,
        })
    }

    /// The type's name, as `TypeName` writes it.
    pub fn name(self) -> &'static str {
        match self {
            Self::Variant => "Variant",
            Self::Boolean => "Boolean",
            Self::Byte => "Byte",
            Self::Integer => "Integer",
            Self::Long => "Long",
            Self::LongLong => "LongLong",
            Self::Single => "Single",
            Self::Double => "Double",
            Self::Currency => "Currency",
            Self::Date => "Date",
            Self::String | Self::FixedString(_) => "String",
            Self::Object => "Object",
        }
    }

    /// The type's `VarType` number.
    pub fn var_type(self) -> i32 {
        use crate::variant::var_type::*;
        match self {
            Self::Variant => VARIANT,
            Self::Boolean => BOOLEAN,
            Self::Byte => BYTE,
            Self::Integer => INTEGER,
            Self::Long => LONG,
            Self::LongLong => LONG_LONG,
            Self::Single => SINGLE,
            Self::Double => DOUBLE,
            Self::Currency => CURRENCY,
            Self::Date => DATE,
            Self::String | Self::FixedString(_) => STRING,
            Self::Object => OBJECT,
        }
    }

    /// The value a variable of this type starts with.
    pub fn initial(self) -> Variant {
        match self {
            Self::Variant => Variant::Empty,
            Self::Boolean => Variant::Boolean(false),
            Self::Byte => Variant::Byte(0),
            Self::Integer => Variant::Integer(0),
            Self::Long => Variant::Long(0),
            Self::LongLong => Variant::LongLong(0),
            Self::Single => Variant::Single(0.0),
            Self::Double => Variant::Double(0.0),
            Self::Currency => Variant::Currency(Currency(0)),
            Self::Date => Variant::Date(0.0),
            Self::String => Variant::String(VbaString::new()),
            Self::FixedString(n) => crate::strings::fixed_initial(usize::from(n)),
            Self::Object => Variant::Object(crate::variant::Object::Nothing),
        }
    }

    /// Assignment to a variable of this type (`i = x`): the value converted,
    /// error 13 when it can't be, error 6 when it doesn't fit. A Variant
    /// takes the value as it is (a Range's value, not the Range).
    pub fn assign(self, value: &Variant) -> VbaResult<Variant> {
        if self == Self::Object {
            return match value {
                Variant::Object(_) => Ok(value.clone()),
                _ => Err(VbaError::new(crate::error::OBJECT_REQUIRED)),
            };
        }
        // `x = d`: an object without a value of its own is an error.
        let value = value.default_value();
        if matches!(&value, Variant::Object(object) if object.has_no_value()) {
            return Err(value.not_a_value());
        }
        if matches!(value, Variant::Error(_) | Variant::Missing) && self != Self::Variant {
            return Err(VbaError::type_mismatch());
        }
        if value.is_null() && self != Self::Variant {
            return Err(VbaError::invalid_use_of_null());
        }
        Ok(match self {
            Self::Variant => value,
            Self::Boolean => Variant::Boolean(c_bool(&value)?),
            Self::Byte => Variant::Byte(c_byte(&value)?),
            Self::Integer => Variant::Integer(c_int(&value)?),
            Self::Long => Variant::Long(c_lng(&value)?),
            Self::LongLong => Variant::LongLong(c_lng_lng(&value)?),
            Self::Single => Variant::Single(c_sng(&value)?),
            Self::Double => Variant::Double(c_dbl(&value)?),
            Self::Currency => Variant::Currency(c_cur(&value)?),
            Self::Date => Variant::Date(c_date(&value)?),
            Self::String => Variant::String(c_str(&value)?),
            Self::FixedString(n) => crate::strings::fixed(&value, usize::from(n))?,
            Self::Object => value,
        })
    }
}

/// The number a value stands for. An Error value is its number for the
/// `C…` functions (`allow_error`), error 13 otherwise.
pub(crate) fn number(value: &Variant, allow_error: bool) -> VbaResult<f64> {
    match value {
        Variant::Empty => Ok(0.0),
        Variant::Null => Err(VbaError::invalid_use_of_null()),
        Variant::Boolean(b) => Ok(if *b { -1.0 } else { 0.0 }),
        Variant::Byte(n) => Ok(f64::from(*n)),
        Variant::Integer(n) => Ok(f64::from(*n)),
        Variant::Long(n) => Ok(f64::from(*n)),
        Variant::LongLong(n) => Ok(*n as f64),
        Variant::Single(n) => Ok(f64::from(*n)),
        Variant::Double(n) | Variant::Date(n) => Ok(*n),
        Variant::Currency(c) => Ok(c.to_f64()),
        Variant::Decimal(d) => Ok(d.to_f64()),
        Variant::String(s) => text_number(s).ok_or_else(VbaError::type_mismatch),
        Variant::Error(code) if allow_error => Ok(f64::from(*code)),
        Variant::Object(crate::variant::Object::Range(_)) => number(&value.default_value(), allow_error),
        Variant::Object(object) if object.has_no_value() => match value.default_value() {
            Variant::Object(_) => Err(value.not_a_value()),
            value => number(&value, allow_error),
        },
        Variant::Error(_) | Variant::Missing | Variant::Array(_) | Variant::Object(_) | Variant::Record(_) => {
            Err(VbaError::type_mismatch())
        }
    }
}

/// The number `s` reads as, with the separators of the VBA's locale.
pub(crate) fn text_number(s: &VbaString) -> Option<f64> {
    text::parse_number(&s.to_string_lossy(), &Locales::current().vba)
}

/// Rounds half to even and checks the result fits in `[min, max]` (error 6).
fn whole(x: f64, min: f64, max: f64) -> VbaResult<f64> {
    let rounded = x.round_ties_even();
    if rounded.is_nan() || rounded < min || rounded > max {
        return Err(VbaError::overflow());
    }
    Ok(rounded)
}

/// `CDbl(x)`.
pub fn c_dbl(value: &Variant) -> VbaResult<f64> {
    number(value, true)
}

/// `CLng(x)`: rounded half to even (`CLng(2.5)` is 2).
pub fn c_lng(value: &Variant) -> VbaResult<i32> {
    Ok(whole(c_dbl(value)?, f64::from(i32::MIN), f64::from(i32::MAX))? as i32)
}

/// `CLngLng(x)` (and `CLngPtr`): rounded half to even, exact for a whole
/// number of any subtype and for whole numbers in text.
pub fn c_lng_lng(value: &Variant) -> VbaResult<i64> {
    match &value.default_value() {
        Variant::LongLong(n) => Ok(*n),
        Variant::Decimal(d) => d.to_i64(0),
        Variant::Currency(c) => {
            let (whole, rest) = (c.0.div_euclid(Currency::SCALE), c.0.rem_euclid(Currency::SCALE));
            let up = rest * 2 > Currency::SCALE || (rest * 2 == Currency::SCALE && whole % 2 != 0);
            Ok(whole + i64::from(up))
        }
        Variant::String(s) => match s.to_string_lossy().trim().parse::<i64>() {
            Ok(n) => Ok(n),
            Err(_) => long_long(c_dbl(value)?),
        },
        other => long_long(c_dbl(other)?),
    }
}

/// A Double as a LongLong, rounded half to even; error 6 outside its range.
fn long_long(x: f64) -> VbaResult<i64> {
    let rounded = x.round_ties_even();
    if (-9_223_372_036_854_775_808.0..9_223_372_036_854_775_808.0).contains(&rounded) {
        Ok(rounded as i64)
    } else {
        Err(VbaError::overflow())
    }
}

/// `CInt(x)`: rounded half to even.
pub fn c_int(value: &Variant) -> VbaResult<i16> {
    Ok(whole(c_dbl(value)?, f64::from(i16::MIN), f64::from(i16::MAX))? as i16)
}

/// `CByte(x)`: rounded half to even, 0 to 255.
pub fn c_byte(value: &Variant) -> VbaResult<u8> {
    Ok(whole(c_dbl(value)?, 0.0, 255.0)? as u8)
}

/// `CSng(x)`: error 6 beyond the Single range.
pub fn c_sng(value: &Variant) -> VbaResult<f32> {
    let x = c_dbl(value)?;
    if x.abs() > f64::from(f32::MAX) {
        return Err(VbaError::overflow());
    }
    Ok(x as f32)
}

/// `CCur(x)`: four decimals, halves to even.
pub fn c_cur(value: &Variant) -> VbaResult<Currency> {
    let value = &value.default_value();
    match value {
        Variant::Currency(c) => Ok(*c),
        Variant::Decimal(d) => d.to_i64(4).map(Currency),
        Variant::LongLong(n) => n.checked_mul(Currency::SCALE).map(Currency).ok_or_else(VbaError::overflow),
        // The digits as they are written, which a Double may not hold.
        Variant::String(_) => crate::decimal::Decimal::of(value)?.to_i64(4).map(Currency),
        other => Currency::from_f64(c_dbl(other)?),
    }
}

/// `CDec(x)`.
pub fn c_dec(value: &Variant) -> VbaResult<Decimal> {
    Decimal::of(value)
}

/// `CBool(x)`: zero is False, any other number True; the text "True" or
/// "False" in any case, or a number in text.
pub fn c_bool(value: &Variant) -> VbaResult<bool> {
    let value = &value.default_value();
    match value {
        Variant::Boolean(b) => Ok(*b),
        Variant::String(s) => {
            let lossy = s.to_string_lossy();
            let t = lossy.trim();
            if t.eq_ignore_ascii_case("true") {
                Ok(true)
            } else if t.eq_ignore_ascii_case("false") {
                Ok(false)
            } else {
                text::parse_number(t, &Locales::current().vba).map(|n| n != 0.0).ok_or_else(VbaError::type_mismatch)
            }
        }
        other => Ok(c_dbl(other)? != 0.0),
    }
}

/// `CDate(x)`: a number as its serial, or a date or time in text. Error 6
/// outside 0100-01-01 to 9999-12-31.
pub fn c_date(value: &Variant) -> VbaResult<f64> {
    let value = &value.default_value();
    let serial = match value {
        Variant::Date(d) => return Ok(*d),
        Variant::String(s) => text::parse_date(&s.to_string_lossy(), &Locales::current().vba).ok_or_else(VbaError::type_mismatch)?,
        other => c_dbl(other)?,
    };
    if !(DATE_MIN..=DATE_MAX).contains(&serial) {
        return Err(VbaError::overflow());
    }
    Ok(serial)
}

/// `CStr(x)`: numbers and dates as VBA writes them in its locale (`1,5` and
/// `15.01.2024` in German), "True"/"False", "" for Empty,
/// "Error 2042" for an error value. Error 94 for Null.
pub fn c_str(value: &Variant) -> VbaResult<VbaString> {
    let decimal = |text: String| {
        if !text.contains('.') {
            return VbaString::from(text);
        }
        Locales::current().text(|regional| regional.localise_number(&text))
    };
    Ok(VbaString::from(match value {
        Variant::Empty => String::new(),
        Variant::Null => return Err(VbaError::invalid_use_of_null()),
        Variant::Boolean(b) => if *b { "True" } else { "False" }.to_string(),
        Variant::Byte(n) => n.to_string(),
        Variant::Integer(n) => n.to_string(),
        Variant::Long(n) => n.to_string(),
        Variant::LongLong(n) => n.to_string(),
        Variant::Single(n) => return Ok(decimal(text::single_to_text(*n))),
        Variant::Double(n) => return Ok(decimal(text::double_to_text(*n))),
        Variant::Currency(c) => return Ok(decimal(c.to_text())),
        Variant::Decimal(d) => return Ok(decimal(d.to_string())),
        Variant::Date(d) => return Ok(Locales::current().text(|regional| crate::format::general_date(*d, regional))),
        Variant::String(s) => return Ok(s.clone()),
        Variant::Error(code) => format!("Error {code}"),
        Variant::Missing => "Error 448".to_string(),
        Variant::Object(crate::variant::Object::Range(_)) => return c_str(&value.default_value()),
        Variant::Object(object) if object.has_no_value() => {
            return match value.default_value() {
                Variant::Object(_) => Err(value.not_a_value()),
                value => c_str(&value),
            }
        }
        Variant::Array(_) | Variant::Object(_) | Variant::Record(_) => return Err(VbaError::type_mismatch()),
    }))
}

/// The text a value turns into for `&` and for a String variable: as
/// `CStr`, but an Error value is error 13.
pub fn to_text(value: &Variant) -> VbaResult<VbaString> {
    match value {
        Variant::Error(_) | Variant::Missing => Err(VbaError::type_mismatch()),
        other => c_str(other),
    }
}

/// `Val(x)`: the number at the start of `CStr(x)`.
pub fn val(value: &Variant) -> VbaResult<f64> {
    Ok(text::val(&to_text(value)?.to_string_lossy()))
}

/// `Str(x)`: a number with a leading space for its sign.
pub fn str(value: &Variant) -> VbaResult<VbaString> {
    match value {
        Variant::Boolean(_) | Variant::Date(_) => c_str(value),
        Variant::LongLong(n) if *n >= 0 => Ok(VbaString::from(format!(" {n}"))),
        Variant::LongLong(n) => Ok(VbaString::from(n.to_string())),
        Variant::Decimal(d) => Ok(VbaString::from(text::with_sign_column(&d.to_string()))),
        Variant::Currency(c) => Ok(VbaString::from(text::with_sign_column(&c.to_text()))),
        other => Ok(VbaString::from(text::str_number(number(other, false)?))),
    }
}

/// `IsNumeric(x)`: True for numbers, Booleans, Empty and text that reads as
/// a number; False for a Date, an error value and other text.
pub fn is_numeric(value: &Variant) -> bool {
    match value {
        Variant::Empty
        | Variant::Boolean(_)
        | Variant::Byte(_)
        | Variant::Integer(_)
        | Variant::Long(_)
        | Variant::LongLong(_)
        | Variant::Single(_)
        | Variant::Double(_)
        | Variant::Currency(_)
        | Variant::Decimal(_) => true,
        Variant::String(s) => text_number(s).is_some(),
        Variant::Object(crate::variant::Object::Range(_)) => is_numeric(&value.default_value()),
        _ => false,
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn rounding_is_half_to_even() {
        assert_eq!(c_lng(&Variant::Double(2.5)), Ok(2));
        assert_eq!(c_lng(&Variant::Double(-2.5)), Ok(-2));
        assert_eq!(c_int(&Variant::Double(-32768.5)), Ok(-32768));
        assert_eq!(c_int(&Variant::Double(32767.5)), Err(VbaError::overflow()));
        assert_eq!(c_byte(&Variant::Double(-0.5)), Ok(0));
        assert_eq!(c_cur(&Variant::Double(0.00015)).map(Currency::to_f64), Ok(0.0001));
    }

    #[test]
    fn errors_convert_explicitly_but_not_on_assignment() {
        let na = Variant::Error(2042);
        assert_eq!(c_dbl(&na), Ok(2042.0));
        assert_eq!(c_str(&na), Ok("Error 2042".into()));
        assert_eq!(c_bool(&na), Ok(true));
        assert_eq!(VbaType::Double.assign(&na), Err(VbaError::type_mismatch()));
        assert_eq!(VbaType::String.assign(&na), Err(VbaError::type_mismatch()));
    }

    #[test]
    fn booleans_in_text() {
        assert_eq!(c_bool(&"false".into()), Ok(false));
        assert_eq!(c_bool(&"1".into()), Ok(true));
        assert_eq!(c_bool(&"yes".into()), Err(VbaError::type_mismatch()));
        assert_eq!(c_bool(&"".into()), Err(VbaError::type_mismatch()));
    }
}
