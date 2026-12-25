//! What the formula cells are calculated from. With automatic calculation that is the cells as
//! they are. With manual calculation a formula cell keeps the value of the last calculation: it is
//! worked out when it is read, from what the cells held then, or it is the value the cell was given
//! since, by `Range.Calculate` or by a copy of a formula, which brings its value.

use super::{date_value, wait, within, AnyError, Area, LiveSheet, LiveWorkbook, Look, Place};
use crate::boundary::to_cell_value;
use crate::convert::c_lng;
use crate::error::{VbaError, VbaResult};
use crate::range::column_letters;
use crate::settings;
use crate::variant::{Sheet, Variant};
use codcel_calculation_engine::excel_error::ExcelError;
use codcel_calculation_engine::input::{Input, LiveCells};
use codcel_calculation_engine::value::Value;
use std::any::Any;
use std::collections::{HashMap, HashSet};
use std::sync::{Arc, Mutex, MutexGuard, PoisonError, Weak};

/// `xlCalculationAutomatic`, `xlCalculationManual` and `xlCalculationSemiautomatic`.
const AUTOMATIC: i32 = -4105;
const MANUAL: i32 = -4135;
const SEMIAUTOMATIC: i32 = 2;
/// `xlDone` and `xlPending`.
const DONE: i32 = 0;
const PENDING: i32 = 2;

pub(super) type Key = (usize, Place);

/// The cells a calculation sees.
#[derive(PartialEq)]
enum View {
    /// As they are.
    Now,
    /// As they were at the last calculation.
    Last,
    /// As they are, but of the formulas only these are calculated; the others keep their value.
    Part(HashSet<Key>),
}

/// The formula cells calculated from one view of the workbook. It lasts until the view changes.
pub(super) struct Calculation {
    book: Weak<LiveWorkbook>,
    view: View,
    /// It keeps what the formulas share.
    input: Arc<Input>,
    values: Mutex<HashMap<Key, Value>>,
    /// Those being calculated, which can't be read.
    calculating: Mutex<Vec<Key>>,
}

/// While the calculation is manual.
#[derive(Default)]
pub(super) struct Manual {
    /// What the cells changed since the last calculation held then: None for a formula.
    before: HashMap<Key, Option<(Variant, Look)>>,
    /// The values formula cells were given since.
    values: HashMap<Key, Value>,
    last: Option<Arc<Calculation>>,
}

impl Manual {
    /// Notes that a cell will change; with `content` what it holds, not only how it looks.
    pub(super) fn note(&mut self, key: Key, held: Option<(Variant, Look)>, content: bool) {
        self.before.entry(key).or_insert(held);
        if content {
            self.values.remove(&key);
        }
    }
}

fn locked<T>(of: &Mutex<T>) -> MutexGuard<'_, T> {
    of.lock().unwrap_or_else(PoisonError::into_inner)
}

/// The value a formula cell shows: of an array formula its first.
pub(super) fn first(value: Value) -> Value {
    match value {
        Value::VecValue(items) => items.into_iter().next().unwrap_or(Value::None),
        Value::AreaValue(rows) => rows.into_iter().flatten().next().unwrap_or(Value::None),
        value => value,
    }
}

/// A value as the calculations have it.
fn calculated_from(value: &Variant) -> Value {
    match value {
        Variant::Date(serial) => date_value(*serial),
        value => to_cell_value(value),
    }
}

impl Calculation {
    fn new(book: &LiveWorkbook, view: View) -> Arc<Calculation> {
        Arc::new_cyclic(|own: &Weak<Calculation>| {
            // A clone has caches of its own.
            let mut input = book.input.clone();
            input.set_live(own.clone());
            Calculation { book: book.own.clone(), view, input: Arc::new(input), values: Mutex::default(), calculating: Mutex::default() }
        })
    }

    pub(super) fn input(&self) -> Arc<Input> {
        self.input.clone()
    }

    /// What the cell holds in this view: None for a formula.
    fn held(&self, book: &LiveWorkbook, key: Key) -> Option<Variant> {
        let mut state = book.state();
        if self.view == View::Last {
            if let Some(before) = state.manual.as_ref().and_then(|manual| manual.before.get(&key)) {
                return before.as_ref().map(|(value, look)| look.shown(value));
            }
        }
        let cells = &mut state.sheets[key.0];
        if cells.formulas.contains(&key.1) {
            return None;
        }
        let value = cells.values.get(&key.1).cloned().unwrap_or_default();
        Some(if value == Variant::Empty { value } else { book.look(cells, key.0, key.1).shown(&value) })
    }

    /// The value of a formula cell in this view.
    fn formula(&self, book: &LiveWorkbook, key: Key) -> VbaResult<Value> {
        match &self.view {
            View::Part(wanted) if !wanted.contains(&key) => book.shown(key),
            _ => self.calculated(book, key),
        }
    }

    /// Calculates a formula cell, or gives the value it had.
    fn calculated(&self, book: &LiveWorkbook, key: Key) -> VbaResult<Value> {
        if let Some(value) = locked(&self.values).get(&key) {
            return Ok(value.clone());
        }
        let (sheet, at) = (book.sheets[key.0].name, key.1);
        {
            let mut calculating = locked(&self.calculating);
            if calculating.contains(&key) {
                let name = format!("{sheet}!{}{}", column_letters(at.1), at.0);
                return Err(VbaError::with_description(1004, format!("{name}'s formula needs the result of the function reading it")));
            }
            calculating.push(key);
        }
        book.state().calculating += 1;
        /// Takes the cell off the list, by a panic too.
        struct Done<'a>(&'a LiveWorkbook, &'a Calculation);
        impl Drop for Done<'_> {
            fn drop(&mut self) {
                self.0.state().calculating -= 1;
                locked(&self.1.calculating).pop();
            }
        }
        let done = Done(book, self);
        let result = wait((book.calculate)(&self.input, sheet, at.0, at.1));
        drop(done);
        let value = result.unwrap_or_else(|e| Value::Error(ExcelError::from_err(e.as_ref())));
        locked(&self.values).insert(key, value.clone());
        Ok(value)
    }
}

impl LiveCells for Calculation {
    fn cell(&self, sheet: &str, row: u32, column: u32) -> Value {
        let Some(book) = self.book.upgrade() else { return Value::None };
        let Some(sheet) = book.position(sheet) else { return Value::None };
        self.held(&book, (sheet, (row, column))).map_or(Value::None, |value| calculated_from(&value))
    }

    fn written(&self, sheet: &str, row: u32, column: u32) -> Option<Value> {
        let book = self.book.upgrade()?;
        let key = (book.position(sheet)?, (row, column));
        match (self.held(&book, key), &self.view) {
            (Some(value), _) => Some(calculated_from(&value)),
            (None, View::Part(wanted)) if !wanted.contains(&key) => Some(book.shown(key).unwrap_or(Value::Error(ExcelError::Value))),
            _ => None,
        }
    }

    fn as_any(self: Arc<Self>) -> Arc<dyn Any + Send + Sync> {
        self
    }
}

impl LiveWorkbook {
    /// The calculation from the cells as they are now.
    pub(super) fn now(&self) -> Arc<Calculation> {
        self.state().now.get_or_insert_with(|| Calculation::new(self, View::Now)).clone()
    }

    /// The value a formula cell shows the macro.
    pub(super) fn shown(&self, key: Key) -> VbaResult<Value> {
        let last = {
            let mut state = self.state();
            match &mut state.manual {
                None => None,
                Some(manual) => {
                    if let Some(value) = manual.values.get(&key) {
                        return Ok(value.clone());
                    }
                    Some(manual.last.get_or_insert_with(|| Calculation::new(self, View::Last)).clone())
                }
            }
        };
        match last {
            None => self.now().calculated(self, key),
            // `Evaluate` calculates its formula each time.
            Some(_) if self.sheets[key.0].name.starts_with(crate::facts::EVALUATED) => {
                Calculation::new(self, View::Part(HashSet::from([key]))).calculated(self, key)
            }
            Some(last) => last.calculated(self, key),
        }
    }

    /// The formula cells are calculated again when they are next read; not with manual calculation.
    pub(super) fn changed(&self) {
        let mut state = self.state();
        if state.manual.is_none() {
            state.now = None;
        }
    }

    pub(super) fn is_manual(&self) -> bool {
        self.state().manual.is_some()
    }

    /// `Calculate`: every formula cell.
    pub(super) fn calculate_all(&self) {
        let mut state = self.state();
        state.now = None;
        if let Some(manual) = &mut state.manual {
            *manual = Manual::default();
        }
    }

    /// Back to automatic calculation.
    pub(super) fn calculate_always(&self) {
        let mut state = self.state();
        (state.now, state.manual, state.semiautomatic) = (None, None, false);
    }

    /// Calculates the formula cells of `areas`, or of the whole sheet. The other formulas they
    /// need keep the values they have.
    pub(super) fn calculate_part(&self, sheet: usize, areas: Option<&[Area]>) -> VbaResult<()> {
        let keys: HashSet<Key> = {
            let state = self.state();
            if state.manual.is_none() {
                return Ok(());
            }
            let wanted = |at: &Place| areas.is_none_or(|areas| areas.iter().any(|area| within(area, *at)));
            state.sheets[sheet].formulas.iter().copied().filter(wanted).map(|at| (sheet, at)).collect()
        };
        let part = Calculation::new(self, View::Part(keys.clone()));
        let values = keys.into_iter().map(|key| Ok((key, part.calculated(self, key)?))).collect::<VbaResult<Vec<_>>>()?;
        self.give(values);
        Ok(())
    }

    /// The values of formula cells while the calculation is manual.
    pub(super) fn give(&self, values: impl IntoIterator<Item = (Key, Value)>) {
        if let Some(manual) = &mut self.state().manual {
            manual.values.extend(values);
        }
    }
}

impl LiveSheet {
    /// A cell as `self.by` sees it, or the macro.
    pub(super) fn read(&self, at: Place) -> VbaResult<Variant> {
        let Some(by) = &self.by else { return self.book.read(self.at, at) };
        self.book.open(self.at)?;
        if self.book.state().sheets[self.at].unreadable.contains(&at) {
            return Err(super::unreadable(self.name(), at));
        }
        match by.held(&self.book, (self.at, at)) {
            Some(value) => Ok(value),
            None => self.book.formula_shown(self.at, at, by.formula(&self.book, (self.at, at))?),
        }
    }

    /// The cells whose content was other at the last calculation, for a formula calculated from
    /// it: whether each was in use.
    pub(super) fn before(&self) -> HashMap<Place, bool> {
        if self.by.as_ref().is_none_or(|by| by.view != View::Last) {
            return HashMap::new();
        }
        let state = self.book.state();
        let held = state.manual.iter().flat_map(|manual| &manual.before).filter(|((sheet, _), _)| *sheet == self.at);
        held.map(|((_, at), held)| (*at, held.as_ref().is_none_or(|(value, _)| *value != Variant::Empty))).collect()
    }
}

/// The sheet `name` of the workbook `input` calculates, for a function called from one of its cells.
pub fn sheet_of(input: &Input, name: &str) -> Result<Arc<dyn Sheet>, AnyError> {
    let by = input.live()?.as_any().downcast::<Calculation>().map_err(|_| "not a macro's workbook")?;
    let book = by.book.upgrade().ok_or("the macro has ended")?;
    let at = book.position(name).ok_or_else(|| format!("The macro wasn't given the sheet {name}"))?;
    Ok(Arc::new(LiveSheet { book, at, by: Some(by) }))
}

/// `f` of the workbook a macro runs on; None in a function called from a cell.
pub(super) fn on_book<T>(f: impl FnOnce(&LiveWorkbook) -> T) -> Option<T> {
    let active = settings::current(|s| s.workbook.active.clone())?;
    let live = active.live().filter(|live| !live.is_calculating())?;
    Some(f(&live.book))
}

/// `Application.Calculation`.
pub fn calculation() -> VbaResult<Variant> {
    let mode = on_book(|book| match book.state() {
        state if state.manual.is_some() => MANUAL,
        state if state.semiautomatic => SEMIAUTOMATIC,
        _ => AUTOMATIC,
    });
    Ok(Variant::Long(mode.unwrap_or(AUTOMATIC)))
}

/// `Application.Calculation = value`. Nothing in a function called from a cell.
pub fn set_calculation(value: &Variant) -> VbaResult<()> {
    on_book(|book| {
        let mode = c_lng(&value.default_value())?;
        book.state().copied = None;
        // Excel takes any other number for manual.
        if matches!(mode, AUTOMATIC | SEMIAUTOMATIC) {
            book.calculate_always();
            book.state().semiautomatic = mode == SEMIAUTOMATIC;
        } else if !book.is_manual() {
            let mut state = book.state();
            (state.now, state.manual) = (None, Some(Manual::default()));
        }
        Ok(())
    })
    .unwrap_or(Ok(()))
}

/// `Application.CalculationState`: whether a change waits for a calculation.
pub fn calculation_state() -> VbaResult<Variant> {
    let waits = on_book(|book| book.state().manual.as_ref().is_some_and(|manual| !manual.before.is_empty()));
    Ok(Variant::Long(if waits == Some(true) { PENDING } else { DONE }))
}

/// `Calculate` and `Application.CalculateFull`. Nothing in a function called from a cell.
pub fn calculate() -> VbaResult<()> {
    on_book(|book| {
        book.state().copied = None;
        book.calculate_all();
    });
    Ok(())
}
