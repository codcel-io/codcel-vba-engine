//! The information functions: `TypeName`, `VarType`, `IsEmpty`, `IsNull`,
//! `IsError`, `IsMissing`, `IsNumeric`, `IsArray`, `IsObject`, and `CVErr`.

use crate::convert::c_lng;
use crate::error::VbaResult;
use crate::variant::Variant;

pub use crate::convert::is_numeric;

/// `IsDate(x)`: a Date, or text that is a date or a time. A number isn't.
pub fn is_date(value: &Variant) -> bool {
    match value.default_value() {
        Variant::Date(_) => true,
        Variant::String(s) => crate::text::parse_date_only(&s.to_string_lossy(), &crate::regional::Locales::current().vba).is_some(),
        _ => false,
    }
}

/// `TypeName(x)`.
pub fn type_name(value: &Variant) -> Variant {
    Variant::from(value.type_name())
}

/// `VarType(x)`, an Integer.
///
/// An object with a default property gives that property's type, as VBA's
/// documentation says: a Range gives its value's (`vbDouble` for a number
/// cell, `vbArray + vbVariant` for several cells), not `vbObject`. A Long: in
/// Excel, `TypeName(VarType(x))` is "Long".
pub fn var_type(value: &Variant) -> Variant {
    Variant::Long(value.default_value().var_type())
}

/// `IsEmpty(x)`: only an uninitialised Variant or a blank cell, not "" or 0.
pub fn is_empty(value: &Variant) -> bool {
    matches!(value.default_value(), Variant::Empty)
}

/// `IsNull(x)`.
pub fn is_null(value: &Variant) -> bool {
    value.default_value().is_null()
}

/// `IsError(x)`: an error value (`CVErr`, an error cell) or a missing argument.
pub fn is_error(value: &Variant) -> bool {
    matches!(value.default_value(), Variant::Error(_) | Variant::Missing)
}

/// `IsMissing(x)`: an `Optional` Variant argument the caller left out.
pub fn is_missing(value: &Variant) -> bool {
    matches!(value, Variant::Missing)
}

/// `IsArray(x)`.
pub fn is_array(value: &Variant) -> bool {
    matches!(value, Variant::Array(_))
}

/// `IsObject(x)`.
pub fn is_object(value: &Variant) -> bool {
    matches!(value, Variant::Object(_))
}

/// `CVErr(n)`: the error value `n` (`CVErr(xlErrNA)` shows `#N/A`).
pub fn cv_err(number: &Variant) -> VbaResult<Variant> {
    Ok(Variant::Error(c_lng(number)?))
}
