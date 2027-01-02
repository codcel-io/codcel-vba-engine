//! What the formula cells are calculated from. With automatic calculation that is the cells as
//! they are. With manual calculation a formula cell keeps the value of the last calculation: it is
//! worked out when it is read, from what the cells held then, or it is the value the cell was given
//! since, by `Range.Calculate` or by a copy of a formula, which brings its value.

use super::formulas::{calculation_of, NewFormula};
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

/// By sheet and column, the values of its rows that are kept.
type Columns = HashMap<(usize, u32), Vec<Option<Value>>>;

/// The formula cells calculated from one view of the workbook. It lasts until the view changes.
pub(super) struct Calculation {
    book: Weak<LiveWorkbook>,
    own: Weak<Calculation>,
    view: View,
    /// It keeps what the formulas share.
    input: Arc<Input>,
    values: Mutex<HashMap<Key, Value>>,
    /// The values of the cells of a column, by its sheet and number, for the formulas that read many.
    columns: Mutex<Columns>,
    /// Those being calculated, which can't be read.
    calculating: Mutex<Vec<Key>>,
    /// All that the array formulas in several cells give, by the first cell.
    arrays: Mutex<HashMap<Key, Arc<Value>>>,
}

/// While the calculation is manual.
#[derive(Default)]
pub(super) struct Manual {
    /// What the cells changed since the last calculation held then: None for a formula.
    before: HashMap<Key, Option<(Variant, Look)>>,
    /// Of those with a formula the macro had written, which.
    new: HashMap<Key, Arc<NewFormula>>,
    /// The values formula cells were given since.
    values: HashMap<Key, Value>,
    last: Option<Arc<Calculation>>,
}

impl Manual {
    /// Notes that a cell will change; with `content` what it holds, not only how it looks.
    pub(super) fn note(&mut self, key: Key, held: Option<(Variant, Look)>, content: bool, new: Option<&Arc<NewFormula>>) {
        self.before.entry(key).or_insert_with(|| {
            self.new.extend(new.map(|new| (key, new.clone())));
            held
        });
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
            Calculation { book: book.own.clone(), own: own.clone(), view, input: Arc::new(input), values: Mutex::default(), columns: Mutex::default(), calculating: Mutex::default(), arrays: Mutex::default() }
        })
    }

    pub(super) fn array(&self, first: Key) -> Option<Arc<Value>> {
        locked(&self.arrays).get(&first).cloned()
    }

    pub(super) fn keep_array(&self, first: Key, whole: Arc<Value>) {
        locked(&self.arrays).insert(first, whole);
    }

    pub(super) fn input(&self) -> Arc<Input> {
        self.input.clone()
    }

    /// What the cell holds in this view: None for a formula.
    fn held(&self, book: &LiveWorkbook, key: Key) -> Option<Variant> {
        let mut state = book.state();
        if self.view == View::Last {
            if let Some(before) = state.manual.as_ref().and_then(|manual| manual.before.get(&key)) {
                return before.as_ref().map(|(value, look)| look.held(value));
            }
        }
        let cells = &mut state.sheets[key.0];
        if cells.formulas.contains(&key.1) || (cells.spills.holds(key.1) && !cells.values.contains_key(&key.1)) {
            return None;
        }
        let value = cells.values.get(&key.1).cloned().unwrap_or_default();
        Some(if value == Variant::Empty { value } else { book.look(cells, key.0, key.1).held(&value) })
    }

    /// The value of a formula cell in this view.
    fn formula(&self, book: &LiveWorkbook, key: Key) -> VbaResult<Value> {
        match &self.view {
            View::Part(wanted) if !wanted.contains(&key) => book.shown(key),
            _ => self.calculated(book, key),
        }
    }

    /// The formula the macro wrote in a cell, in this view.
    pub(super) fn new_formula(&self, book: &LiveWorkbook, key: Key) -> Option<Arc<NewFormula>> {
        let state = book.state();
        match state.manual.as_ref().filter(|manual| self.view == View::Last && manual.before.contains_key(&key)) {
            Some(manual) => manual.new.get(&key).cloned(),
            None => state.sheets[key.0].new.get(&key.1).cloned(),
        }
    }

    /// Whether this works out the cell, and not only gives the value it has.
    pub(super) fn calculates(&self, key: Key) -> bool {
        !matches!(&self.view, View::Part(wanted) if !wanted.contains(&key))
    }

    /// Whether it is of the cells as they were at the last calculation.
    pub(super) fn is_of_last(&self) -> bool {
        self.view == View::Last
    }

    pub(super) fn is_done(&self, key: Key) -> bool {
        locked(&self.values).contains_key(&key)
    }

    /// Whether the cell is being calculated.
    pub(super) fn is_open(&self, key: Key) -> bool {
        locked(&self.calculating).contains(&key)
    }

    /// The values kept of the rows `(first, last)` of a column.
    pub(super) fn kept(&self, sheet: usize, column: u32, (first, last): (u32, u32)) -> Vec<Option<Value>> {
        let columns = locked(&self.columns);
        let kept = columns.get(&(sheet, column)).map_or(&[][..], |kept| kept.as_slice());
        (first..=last).map(|row| kept.get(row as usize).cloned().flatten()).collect()
    }

    /// Keeps values of a column. With manual calculation the cells can change while this lasts.
    pub(super) fn keep(&self, sheet: usize, column: u32, values: Vec<(u32, Value)>) {
        let Some(last) = values.last().map(|(row, _)| *row as usize) else { return };
        if self.book.upgrade().is_none_or(|book| book.is_manual()) {
            return;
        }
        let mut columns = locked(&self.columns);
        let kept = columns.entry((sheet, column)).or_default();
        if kept.len() <= last {
            kept.resize(last + 1, None);
        }
        for (row, value) in values {
            kept[row as usize] = Some(value);
        }
    }

    /// How many cells are being calculated.
    pub(super) fn depth(&self) -> usize {
        locked(&self.calculating).len()
    }

    /// The value of a cell for a formula the macro wrote.
    pub(super) fn value_of(&self, key: Key) -> VbaResult<Value> {
        let book = self.book.upgrade().ok_or_else(|| VbaError::with_description(1004, "the macro has ended"))?;
        if book.state().sheets[key.0].unreadable.contains(&key.1) {
            return Err(super::unreadable(book.tab(key.0), key.1));
        }
        match self.held(&book, key) {
            Some(value) => Ok(calculated_from(&value)),
            None => self.formula(&book, key).map(first),
        }
    }

    fn itself(&self) -> VbaResult<Arc<Calculation>> {
        self.own.upgrade().ok_or_else(|| VbaError::with_description(1004, "the macro has ended"))
    }

    /// Whether the sheet at `at` was saved with the name `name`.
    pub(super) fn is_of(&self, at: usize, name: &str) -> bool {
        self.book.upgrade().is_some_and(|book| book.saved_position(name) == Some(at))
    }

    /// Calculates a formula cell, or gives the value it had.
    pub(super) fn calculated(&self, book: &LiveWorkbook, key: Key) -> VbaResult<Value> {
        if let Some(value) = locked(&self.values).get(&key) {
            return Ok(value.clone());
        }
        if let Some(first) = book.filled_by(key) {
            return self.filled(book, key, first);
        }
        let new = self.own.upgrade().zip(self.new_formula(book, key));
        let total = book.total_since(key);
        if let Some((own, _)) = &new {
            own.prepare(book, key)?;
        }
        let (sheet, at) = (book.sheets[key.0].name, key.1);
        {
            let mut calculating = locked(&self.calculating);
            if calculating.contains(&key) {
                let is_new = new.is_some() || calculating.iter().any(|key| self.new_formula(book, *key).is_some());
                drop(calculating);
                if is_new {
                    return Err(book.stop_for(key, "it refers to itself, or to a cell that refers to it"));
                }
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
        let value = match new {
            _ if total.is_some() => self.of_total(book, key, total.as_deref().unwrap_or_default())?,
            Some((own, new)) => own.of_new(book, key, &new)?,
            None => match (book.facts.array_of(sheet, at.0, at.1), book.facts.dynamic_at(sheet, at.0, at.1)) {
                (Some(area), _) => self.itself()?.of_saved(book, key, area)?,
                (None, Some(area)) => self.itself()?.of_saved_spill(book, key, area),
                (None, None) => {
                    let result = wait((book.calculate)(&self.input, sheet, at.0, at.1));
                    result.unwrap_or_else(|e| Value::Error(ExcelError::from_err(e.as_ref())))
                }
            },
        };
        drop(done);
        locked(&self.values).insert(key, value.clone());
        Ok(value)
    }
}

impl LiveCells for Calculation {
    fn cell(&self, sheet: &str, row: u32, column: u32) -> Value {
        let Some(book) = self.book.upgrade() else { return Value::None };
        let Some(sheet) = book.saved_position(sheet) else { return Value::None };
        if book.is_deleted(sheet) {
            return Value::Error(ExcelError::Ref);
        }
        // A formula the macro wrote, which stopped the macro if it can't be calculated.
        self.value_of((sheet, (row, column))).unwrap_or(Value::Error(ExcelError::Value))
    }

    fn written(&self, sheet: &str, row: u32, column: u32) -> Option<Value> {
        let book = self.book.upgrade()?;
        let key = (book.saved_position(sheet)?, (row, column));
        match (self.held(&book, key), &self.view) {
            (Some(value), _) => Some(calculated_from(&value)),
            (None, View::Part(wanted)) if !wanted.contains(&key) => Some(book.shown(key).unwrap_or(Value::Error(ExcelError::Value))),
            (None, _) if self.new_formula(&book, key).is_some() || book.total_since(key).is_some() || book.facts.is_in_array(book.sheets[key.0].name, row, column) || book.filled_by(key).is_some() => Some(self.formula(&book, key).unwrap_or(Value::Error(ExcelError::Value))),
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

    /// The value of a text given to `Evaluate` on `sheet`: with manual calculation too it is calculated, from the
    /// values the cells have.
    pub(super) fn evaluated_now(&self, sheet: usize, new: &NewFormula) -> VbaResult<Value> {
        let calculation = if self.is_manual() { Calculation::new(self, View::Part(HashSet::new())) } else { self.now() };
        calculation.of_new(self, (sheet, (1, 1)), new)
    }

    /// The formula cells are calculated again when they are next read; not with manual calculation.
    pub(super) fn changed(&self) {
        let mut state = self.state();
        state.spills_due |= !state.settling;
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
        (state.now, state.spills_due) = (None, true);
        if let Some(manual) = &mut state.manual {
            *manual = Manual::default();
        }
    }

    /// Back to automatic calculation.
    pub(super) fn calculate_always(&self) {
        let mut state = self.state();
        (state.now, state.manual, state.semiautomatic, state.spills_due) = (None, None, false, true);
    }

    /// Calculates a formula that was typed, which Excel does with manual calculation too.
    pub(super) fn calculate_one(&self, key: Key) -> VbaResult<()> {
        if self.is_manual() {
            let calculation = Calculation::new(self, View::Part(HashSet::from([key])));
            let value = calculation.calculated(self, key)?;
            self.check_one(&calculation, key)?;
            self.give([(key, value)]);
        }
        Ok(())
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
        keys.iter().filter(|key| self.is_dynamic(**key)).try_for_each(|key| self.check_one(&part, *key))?;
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
    let by = calculation_of(input)?;
    let book = by.book.upgrade().ok_or("the macro has ended")?;
    let at = book.saved_position(name).filter(|at| !book.is_deleted(*at)).ok_or_else(|| format!("The macro wasn't given the sheet {name}"))?;
    Ok(Arc::new(LiveSheet { book, at, by: Some(by) }))
}

/// `f` of the workbook a macro runs on; None in a function called from a cell.
pub(super) fn on_book<T>(f: impl FnOnce(&LiveWorkbook) -> T) -> Option<T> {
    let active = settings::current(|s| s.workbook.active.clone())?;
    let live = active.live().filter(|live| !live.is_calculating())?;
    Some(f(&live.book))
}

/// An error that stops the macro whatever its `On Error`.
pub(crate) fn stop_with(error: crate::error::VbaError) -> crate::error::VbaError {
    match on_book(|book| book.state().stopped.get_or_insert(error.clone()).clone()) {
        Some(_) => crate::error::VbaError::new(crate::error::ENDED),
        None => error,
    }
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
        {
            let mut state = book.state();
            (state.copied, state.unsaved) = (None, true);
        }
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

/// `Application.ReferenceStyle = value`: only as it is, `xlA1`.
pub fn set_reference_style(value: &Variant) -> VbaResult<()> {
    match c_lng(&value.default_value())? {
        1 => Ok(()),
        _ => Err(VbaError::with_description(1004, "Codcel can't show the columns as numbers (Application.ReferenceStyle = xlR1C1)")),
    }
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
