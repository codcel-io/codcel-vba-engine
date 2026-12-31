//! Arrays: `Dim a(…)`, `ReDim [Preserve]`, `Erase`, `Array()`, `LBound`,
//! `UBound`, indexing and `For Each`.
//!
//! Arrays are values: assigning one copies it (`dst = src`), so converted
//! code clones the Variant, and `For Each` gives copies of the items.

use crate::convert::{c_lng, VbaType};
use crate::error::{VbaError, VbaResult, ARRAY_LOCKED};
use crate::variant::{Array, Object, Range, Variant};
use std::borrow::Cow;
use std::collections::VecDeque;

fn array(value: &Variant) -> VbaResult<&Array> {
    match value {
        Variant::Array(array) => Ok(array),
        _ => Err(VbaError::type_mismatch()),
    }
}

/// `(lower, upper)` pairs from the converter's bound expressions.
fn bounds(pairs: &[(Variant, Variant)]) -> VbaResult<Vec<(i32, i32)>> {
    pairs.iter().map(|(lower, upper)| Ok((c_lng(lower)?, c_lng(upper)?))).collect()
}

/// `Dim a(lower To upper, …) As T`: a fixed array, items at T's initial value.
/// (The converter supplies `Option Base` for a bound written without `To`.)
pub fn fixed(element: VbaType, pairs: &[(Variant, Variant)]) -> VbaResult<Variant> {
    Ok(Variant::Array(Box::new(Array::with_bounds(bounds(pairs)?, element, true)?)))
}

/// `Dim a() As T`: a dynamic array with no bounds yet (`UBound` is error 9).
pub fn dynamic(element: VbaType) -> Variant {
    Variant::Array(Box::new(Array::unallocated(element)))
}

/// `ReDim [Preserve] a(lower To upper, …)`. Without `Preserve` the items
/// reset; with it they are kept where their indexes still exist, and only the
/// last dimension's upper bound may change (error 9 otherwise). A bound pair
/// with upper < lower is error 9; a fixed array is error 10.
pub fn redim(target: &mut Variant, element: VbaType, pairs: &[(Variant, Variant)], preserve: bool) -> VbaResult<()> {
    let new_bounds = bounds(pairs)?;
    let mut fresh = Array::with_bounds(new_bounds.clone(), element, false)?;
    if let Variant::Array(old) = target {
        if old.fixed {
            return Err(VbaError::new(ARRAY_LOCKED));
        }
        fresh.element = old.element;
        if preserve && old.dimensions() > 0 {
            let n = new_bounds.len();
            if old.dimensions() != n
                || old.bounds[..n - 1] != new_bounds[..n - 1]
                || old.bounds[n - 1].0 != new_bounds[n - 1].0
            {
                return Err(VbaError::subscript());
            }
            // Only the last dimension changes, and it varies slowest, so the
            // kept items are a prefix.
            let kept = fresh.items.len().min(old.items.len());
            for (slot, item) in fresh.items.iter_mut().zip(old.items.iter()).take(kept) {
                *slot = item.clone();
            }
        }
    }
    *target = Variant::Array(Box::new(fresh));
    Ok(())
}

/// `Erase a`: a fixed array's items go back to their initial value, a dynamic
/// array loses its bounds.
pub fn erase(target: &mut Variant) -> VbaResult<()> {
    let Variant::Array(array) = target else { return Err(VbaError::type_mismatch()) };
    if array.fixed {
        let initial = array.element.initial();
        array.items.iter_mut().for_each(|item| *item = initial.clone());
    } else {
        **array = Array::unallocated(array.element);
    }
    Ok(())
}

/// `Array(a, b, …)`: a Variant array from `Option Base` (0 by default).
pub fn array_of(lower: i32, items: Vec<Variant>) -> Variant {
    Variant::Array(Box::new(Array::from_items(lower, items)))
}

fn dimension(dimension: Option<&Variant>) -> VbaResult<usize> {
    match dimension.filter(|v| !matches!(v, Variant::Missing)) {
        None => Ok(1),
        Some(d) => usize::try_from(c_lng(d)?).map_err(|_| VbaError::subscript()),
    }
}

/// `LBound(a[, dimension])`, a Long.
pub fn lbound(value: &Variant, dim: Option<&Variant>) -> VbaResult<Variant> {
    Ok(Variant::Long(array(value)?.bound(dimension(dim)?)?.0))
}

/// `UBound(a[, dimension])`, a Long.
pub fn ubound(value: &Variant, dim: Option<&Variant>) -> VbaResult<Variant> {
    Ok(Variant::Long(array(value)?.bound(dimension(dim)?)?.1))
}

/// Indexes rounded half to even, as VBA does (`a(2.5)` is `a(2)`).
fn indexes(indexes: &[Variant]) -> VbaResult<Vec<i32>> {
    indexes.iter().map(c_lng).collect()
}

/// `a(i, j, …)`: error 9 outside the bounds, 13 when `a` is not an array.
pub fn get(value: &Variant, index: &[Variant]) -> VbaResult<Variant> {
    array(value)?.get(&indexes(index)?).cloned()
}

/// `a(i, j, …)` itself, without copying it (`a(i).X`, a record's field).
pub fn element<'a>(value: &'a Variant, index: &[Variant]) -> VbaResult<&'a Variant> {
    array(value)?.get(&indexes(index)?)
}

/// `a(i, j, …)` itself, to change it in place (`a(i).X = v`).
pub fn element_mut<'a>(value: &'a mut Variant, index: &[Variant]) -> VbaResult<&'a mut Variant> {
    let index = indexes(index)?;
    match value {
        Variant::Array(array) => array.get_mut(&index),
        _ => Err(VbaError::type_mismatch()),
    }
}

/// `a(i, j, …) = v`: the value converted to the array's element type.
pub fn set(target: &mut Variant, index: &[Variant], value: &Variant) -> VbaResult<()> {
    let index = indexes(index)?;
    match target {
        Variant::Array(array) => {
            let converted = array.element.assign(value)?;
            *array.get_mut(&index)? = converted;
            Ok(())
        }
        _ => Err(VbaError::type_mismatch()),
    }
}

/// `Set a(i, j, …) = object`: the object itself, not its default value.
pub fn set_object(target: &mut Variant, index: &[Variant], value: &Variant) -> VbaResult<()> {
    if !matches!(value, Variant::Object(_)) {
        return Err(VbaError::new(crate::error::OBJECT_REQUIRED));
    }
    match target {
        Variant::Array(array) if matches!(array.element, VbaType::Variant | VbaType::Object) => {
            *array.get_mut(&indexes(index)?)? = value.clone();
            Ok(())
        }
        _ => Err(VbaError::type_mismatch()),
    }
}

/// After a call that took `x(i)` `ByRef`: the element's new value put back
/// when `x` holds an array. An item of an object was a copy, as in VBA.
pub fn put_back(target: &mut Variant, index: &[Variant], value: &Variant) -> VbaResult<()> {
    match target {
        Variant::Array(_) if matches!(value, Variant::Object(_)) => set_object(target, index, value),
        Variant::Array(_) => set(target, index, value),
        _ => Ok(()),
    }
}

/// The items `For Each item In x` visits, as copies: an array's items first
/// index fastest, a Range's cells row by row (as one-cell Ranges), a
/// dictionary's keys, a collection's items. Nothing is error 424, anything
/// else error 13.
pub fn for_each(value: &Variant) -> VbaResult<Items> {
    if let Variant::Object(Object::Range(range)) = value {
        let range = crate::range::current(range)?.into_owned();
        return Ok(Items { items: cells_of(&range)?.into(), at: 0, range: range.sheet.as_ref().is_some_and(|s| s.live().is_some()).then_some(range) });
    }
    if let Variant::Object(Object::Attached(attached)) = value {
        if let crate::cells::Attached::Sheets(sheets) = &**attached {
            return Ok(sheets.items().into());
        }
    }
    items(value).map(Items::from)
}

fn cells_of(range: &Range) -> VbaResult<Vec<Variant>> {
    Ok(range.items()?.into_iter().map(|cell| Variant::Object(Object::Range(cell))).collect())
}

/// What a `For Each` loop has still to visit.
#[derive(Debug, Clone, Default)]
pub struct Items {
    items: VecDeque<Variant>,
    /// How many were visited.
    at: usize,
    /// The cells of a macro's workbook the items are of. When cells are deleted or inserted
    /// meanwhile, the loop goes on with the next one by its number, as Excel does.
    range: Option<Range>,
}

impl From<Vec<Variant>> for Items {
    fn from(items: Vec<Variant>) -> Items {
        Items { items: items.into(), at: 0, range: None }
    }
}

impl Iterator for Items {
    type Item = Variant;

    fn next(&mut self) -> Option<Variant> {
        if let Some(range) = &self.range {
            // Without the Range the items are of, those left give the error.
            if let Ok(Cow::Owned(now)) = crate::range::current(range) {
                self.items = cells_of(&now).unwrap_or_default().into_iter().skip(self.at).collect();
                self.range = Some(now);
            }
        }
        self.at += 1;
        self.items.pop_front()
    }
}

/// The items of what isn't a Range.
pub(crate) fn items(value: &Variant) -> VbaResult<Vec<Variant>> {
    match value {
        Variant::Array(array) => Ok(array.items.clone()),
        Variant::Object(Object::Range(range)) => cells_of(range),
        Variant::Object(Object::Nothing) => Err(VbaError::new(crate::error::OBJECT_REQUIRED)),
        Variant::Object(Object::Instance(instance)) => instance.items(),
        Variant::Object(Object::Shape(shape)) => shape.items().unwrap_or_else(|| Err(VbaError::type_mismatch())),
        Variant::Object(Object::Drawing(drawing)) => drawing.items(),
        Variant::Object(object) => crate::objects::for_each(object).ok_or_else(VbaError::type_mismatch),
        _ => Err(VbaError::type_mismatch()),
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn pair(lower: i32, upper: i32) -> (Variant, Variant) {
        (Variant::Long(lower), Variant::Long(upper))
    }

    #[test]
    fn redim_preserve_keeps_what_fits() {
        let mut a = dynamic(VbaType::Long);
        redim(&mut a, VbaType::Long, &[pair(1, 3)], false).unwrap_or_default();
        for i in 1..=3 {
            set(&mut a, &[Variant::Long(i)], &Variant::Long(i * 10)).unwrap_or_default();
        }
        redim(&mut a, VbaType::Long, &[pair(1, 5)], true).unwrap_or_default();
        assert_eq!(get(&a, &[Variant::Long(3)]), Ok(Variant::Long(30)));
        assert_eq!(get(&a, &[Variant::Long(5)]), Ok(Variant::Long(0)));
        assert_eq!(redim(&mut a, VbaType::Long, &[pair(0, 5)], true), Err(VbaError::subscript()));
    }

    #[test]
    fn two_dimensions_store_the_first_index_fastest() {
        let mut a = fixed(VbaType::String, &[pair(1, 2), pair(1, 3)]).unwrap_or_default();
        for i in 1..=2 {
            for j in 1..=3 {
                set(&mut a, &[Variant::Long(i), Variant::Long(j)], &Variant::from(format!("{i}{j}"))).unwrap_or_default();
            }
        }
        let order: Vec<String> = for_each(&a).unwrap_or_default().map(|v| format!("{v:?}")).collect();
        assert_eq!(order.join(" "), r#"String("11") String("21") String("12") String("22") String("13") String("23")"#);
    }

    #[test]
    fn erase_fixed_and_dynamic() {
        let mut f = fixed(VbaType::Long, &[pair(1, 2)]).unwrap_or_default();
        set(&mut f, &[Variant::Long(1)], &Variant::Long(5)).unwrap_or_default();
        erase(&mut f).unwrap_or_default();
        assert_eq!(get(&f, &[Variant::Long(1)]), Ok(Variant::Long(0)));
        let mut d = dynamic(VbaType::Long);
        redim(&mut d, VbaType::Long, &[pair(1, 2)], false).unwrap_or_default();
        erase(&mut d).unwrap_or_default();
        assert_eq!(ubound(&d, None), Err(VbaError::subscript()));
    }
}
