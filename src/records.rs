//! Values of user-defined types (`Type Point: X As Double: Y As Double: End
//! Type`).
//!
//! A [`Record`] is a value, as in VBA: assigning one copies it, fields and
//! arrays in it included (an object in a field is still the same object).
//! Converted code knows each field's position and type, so it reads and
//! writes fields by position ([`field`], [`field_mut`]) and converts a value
//! to the field's type itself. Each type gets a generated function that
//! makes a new value with every field at its initial value.
//!
//! A Variant can't hold a user-defined type in VBA (a compile error in a
//! standard module), so a record only ever lives in a variable, array
//! element or field declared with its type. Returned to a cell it is
//! `#VALUE!`.

use crate::error::{VbaError, VbaResult};
use crate::variant::Variant;

/// A value of a user-defined type: its name and its fields, in the order
/// the `Type` declares them.
#[derive(Debug, Clone, PartialEq)]
pub struct Record {
    pub name: &'static str,
    pub fields: Vec<Variant>,
}

/// A new value of the type `name` with these initial field values.
pub fn new(name: &'static str, fields: Vec<Variant>) -> Variant {
    Variant::Record(Box::new(Record { name, fields }))
}

/// Error 13: the generated code reached a field of something that isn't a
/// record (it can't, for code VBA compiles).
fn not_a_record() -> VbaError {
    VbaError::type_mismatch()
}

/// The field at `index` of a record.
pub fn field(value: &Variant, index: usize) -> VbaResult<&Variant> {
    match value {
        Variant::Record(record) => record.fields.get(index).ok_or_else(not_a_record),
        _ => Err(not_a_record()),
    }
}

/// The field at `index` of a record, to change it.
pub fn field_mut(value: &mut Variant, index: usize) -> VbaResult<&mut Variant> {
    match value {
        Variant::Record(record) => record.fields.get_mut(index).ok_or_else(not_a_record),
        _ => Err(not_a_record()),
    }
}

/// An array of a user-defined type after `Dim`, `ReDim` or `Erase`: every
/// element not set yet (Empty) becomes a new value of the type. `ReDim
/// Preserve` keeps the elements there were.
pub fn fill(array: &mut Variant, initial: &Variant) {
    if let Variant::Array(array) = array {
        for item in array.items.iter_mut().filter(|item| matches!(item, Variant::Empty)) {
            *item = initial.clone();
        }
    }
}

/// [`fill`] on a new array: `records::filled(arrays::fixed(…)?, &new_point()?)`.
pub fn filled(mut array: Variant, initial: &Variant) -> Variant {
    fill(&mut array, initial);
    array
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::arrays;
    use crate::convert::VbaType;

    fn point() -> Variant {
        new("Point", vec![Variant::Double(0.0), Variant::Double(0.0)])
    }

    #[test]
    fn records_are_values() {
        let mut a = point();
        *field_mut(&mut a, 1).unwrap_or(&mut Variant::Empty) = Variant::Double(2.0);
        let b = a.clone();
        *field_mut(&mut a, 1).unwrap_or(&mut Variant::Empty) = Variant::Double(3.0);
        assert_eq!(field(&b, 1), Ok(&Variant::Double(2.0)));
        assert_eq!(field(&Variant::Empty, 0), Err(VbaError::type_mismatch()));
    }

    #[test]
    fn arrays_of_records_start_filled() {
        let pair = (Variant::Long(1), Variant::Long(3));
        let fixed = filled(arrays::fixed(VbaType::Variant, std::slice::from_ref(&pair)).unwrap_or_default(), &point());
        assert_eq!(arrays::get(&fixed, &[Variant::Long(3)]), Ok(point()));
        let mut points = arrays::dynamic(VbaType::Variant);
        arrays::redim(&mut points, VbaType::Variant, &[pair], false).unwrap_or_default();
        fill(&mut points, &point());
        assert_eq!(arrays::get(&points, &[Variant::Long(2)]), Ok(point()));
        let bigger = (Variant::Long(1), Variant::Long(4));
        arrays::set(&mut points, &[Variant::Long(1)], &new("Point", vec![1.0.into(), 1.0.into()])).unwrap_or_default();
        arrays::redim(&mut points, VbaType::Variant, &[bigger], true).unwrap_or_default();
        fill(&mut points, &point());
        assert_eq!(arrays::get(&points, &[Variant::Long(4)]), Ok(point()));
        assert_eq!(arrays::get(&points, &[Variant::Long(1)]), Ok(new("Point", vec![1.0.into(), 1.0.into()])));
    }
}
