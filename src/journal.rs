//! Undoing a run that read a formula cell not calculated yet.
//!
//! A converted function that reads such a cell is run again once the cell is
//! calculated (see [`crate::boundary::FormulaCells`]). VBA knows nothing of
//! the first run, so what it did to values that outlive it must go: module-level
//! and `Static` variables, and the objects they hold. Without that, `If cache Is
//! Nothing Then` fill it would find the first run's half-filled cache.
//!
//! [`watch`] turns this on for a run made by that loop; every other call pays
//! only for finding it off. The first change to a variable or an object saves
//! its value, and [`run`] puts them back when a cell was missing. An object is
//! saved with the references it holds, whose own changes are saved with them.

use std::cell::{Cell, RefCell};
use std::collections::HashSet;
use std::sync::{Arc, Mutex, PoisonError};

#[derive(Default)]
struct Journal {
    /// The addresses of the values saved, each kept alive by its undo.
    saved: HashSet<usize>,
    undo: Vec<Box<dyn FnOnce()>>,
}

thread_local! {
    static WATCHED: Cell<bool> = const { Cell::new(false) };
    /// A formula cell not calculated yet was read.
    static MISSING: Cell<bool> = const { Cell::new(false) };
    static JOURNAL: RefCell<Option<Journal>> = const { RefCell::new(None) };
}

/// Runs `f`, one run of the loop that calculates the formula cells it reads.
pub(crate) fn watch<T>(f: impl FnOnce() -> T) -> T {
    struct Restore(bool, bool);
    impl Drop for Restore {
        fn drop(&mut self) {
            WATCHED.set(self.0);
            MISSING.set(self.1);
        }
    }
    let _restore = Restore(WATCHED.replace(true), MISSING.replace(false));
    let shown = crate::messages::count();
    let result = f();
    if MISSING.get() {
        // It shows them again when it runs again.
        crate::messages::take_back(shown);
    }
    result
}

/// The run read a formula cell that isn't calculated yet: it will run again,
/// even if its own error handling hid the error.
pub(crate) fn missing() {
    MISSING.set(true);
}

/// Runs `f`, a call that may change shared values, and undoes what it changed
/// when it has to run again. The caller keeps other threads' calls out.
pub(crate) fn run<T>(f: impl FnOnce() -> T) -> T {
    /// Ends the journal, by a panic too, and goes back to the one of the call
    /// this one is part of.
    struct End(Option<Journal>);
    impl Drop for End {
        fn drop(&mut self) {
            let outer = self.0.take();
            let Some(mut journal) = JOURNAL.with(|j| std::mem::replace(&mut *j.borrow_mut(), outer)) else { return };
            if MISSING.get() {
                journal.undo.into_iter().rev().for_each(|undo| undo());
                return;
            }
            // The outer call may have to undo what this one keeps.
            JOURNAL.with(|j| {
                if let Some(outer) = j.borrow_mut().as_mut() {
                    outer.saved.extend(journal.saved);
                    outer.undo.append(&mut journal.undo);
                }
            });
        }
    }
    if !WATCHED.get() {
        return f();
    }
    let _end = End(JOURNAL.with(|j| j.borrow_mut().replace(Journal::default())));
    f()
}

/// About to change `value`, what `cell` holds (locked by the caller): saves it
/// if this is the run's first change to it.
pub(crate) fn changing<T: Clone + 'static>(cell: &Arc<Mutex<T>>, value: &T) {
    JOURNAL.with(|j| {
        let mut journal = j.borrow_mut();
        let Some(journal) = journal.as_mut() else { return };
        if !journal.saved.insert(Arc::as_ptr(cell) as *const () as usize) {
            return;
        }
        let (cell, value) = (cell.clone(), value.clone());
        journal.undo.push(Box::new(move || {
            // The new value is dropped once the lock is released: it may hold
            // the last reference to other objects.
            let changed = std::mem::replace(&mut *cell.lock().unwrap_or_else(PoisonError::into_inner), value);
            drop(changed);
        }));
    });
}

#[cfg(test)]
mod tests {
    use crate::boundary::{calculated_sheet, FormulaCells, SheetCell};
    use crate::control::{exclusive, index, Shared};
    use crate::objects::{call, let_member, new_collection, new_dictionary};
    use crate::variant::{Object, Variant};
    use codcel_calculation_engine::value::Value;

    static CELLS: &[(u32, u32, SheetCell)] =
        &[(1, 1, SheetCell::Formula(&SheetCell::Number(0.0))), (2, 1, SheetCell::Formula(&SheetCell::Number(0.0)))];

    /// The generated project's loop: runs `f` until every cell it reads is given.
    fn calculate<T>(mut f: impl FnMut(&dyn Fn(u32) -> Option<Variant>) -> T) -> (T, usize) {
        let formulas = FormulaCells::default();
        let mut runs = 0;
        loop {
            runs += 1;
            let sheet = calculated_sheet("S", CELLS, Vec::new(), &formulas);
            let value = formulas.run(|| exclusive(|| f(&|row| sheet.cell(row, 1).ok())));
            let wanted = formulas.take_wanted();
            if wanted.is_empty() {
                return (value, runs);
            }
            for (sheet, row, column) in wanted {
                formulas.give(sheet, row, column, Some(&Value::F64(f64::from(row) * 10.0)));
            }
        }
    }

    #[test]
    fn a_counter_counts_a_call_once() {
        static COUNT: Shared = Shared::new(|| Variant::Long(0));
        let count = || {
            calculate(|cell| {
                COUNT.set(Variant::Long(if let Variant::Long(n) = COUNT.get() { n + 1 } else { 0 }));
                cell(1);
                cell(2);
            })
        };
        assert_eq!(count().1, 2);
        assert_eq!(COUNT.get(), Variant::Long(1));
        count();
        assert_eq!(COUNT.get(), Variant::Long(2));
    }

    #[test]
    fn a_cache_is_filled_whole() {
        static CACHE: Shared = Shared::new(|| Variant::Object(Object::Nothing));
        let look_up = |key: u32| {
            calculate(|cell| {
                if matches!(CACHE.get(), Variant::Object(Object::Nothing)) {
                    CACHE.set(new_dictionary());
                    for row in 1..=2 {
                        let value = cell(row)?;
                        let_member(&CACHE.get(), "item", vec![Variant::Long(row as i32)], &value, false).ok()?;
                    }
                }
                index(&CACHE.get(), &[Variant::Long(key as i32)]).ok()
            })
        };
        assert_eq!(look_up(2), (Some(Variant::Double(20.0)), 3));
        assert_eq!(look_up(1), (Some(Variant::Double(10.0)), 1));
    }

    #[test]
    fn objects_kept_from_earlier_calls_are_put_back() {
        static KEPT: Shared = Shared::new(|| Variant::Object(Object::Nothing));
        let list = new_collection();
        let _ = call(&list, "add", vec![Variant::Long(1), Variant::from("a")], Vec::new());
        KEPT.set(list.clone());
        calculate(|cell| {
            let list = KEPT.get();
            let _ = call(&list, "add", vec![Variant::Long(2)], Vec::new());
            let _ = call(&list, "remove", vec![Variant::from("a")], Vec::new());
            // Its own error handling hides the missing cell.
            let _ = cell(1);
        });
        assert_eq!(call(&list, "count", Vec::new(), Vec::new()), Ok(Variant::Long(1)));
        assert_eq!(index(&list, &[Variant::Long(1)]), Ok(Variant::Long(2)));
    }

    #[test]
    fn a_run_that_needs_no_cell_keeps_its_changes() {
        static LAST: Shared = Shared::new(|| Variant::Empty);
        assert_eq!(calculate(|_| LAST.set(Variant::Long(7))).1, 1);
        assert_eq!(LAST.get(), Variant::Long(7));
    }
}
