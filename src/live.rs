//! The workbook a converted macro runs on: its cells, which the macro changes,
//! and its formula cells, calculated when they are read after a change.
//!
//! Every Range on a [`LiveSheet`] reads its cells when their values are asked
//! for, so `Set r = Range("A1")` gives what is in A1 now. A write drops the
//! values calculated so far. Nothing here outlives the run: the macro's results
//! are the cells it changed ([`LiveWorkbook::changes`]) and what is then
//! calculated from them. With manual calculation the formula cells keep their values
//! ([`calculation`]); what a macro changes sets off the workbook's events ([`events`]).
//!
//! The macro is plain code on a thread of its own ([`run`]), which waits for the
//! calculation of each formula cell it reads.

use crate::boundary::{error_number, excel_error, from_value, SheetCell};
use crate::cells::CellFacts;
use crate::convert::VbaType;
use crate::entry::{enter, given_text, is_formula, Look, typed_format};
use crate::facts::Facts;
use crate::error::{VbaError, VbaResult};
use crate::facts::EVALUATED;
use crate::range::{application_error, column_letters};
use crate::settings::Settings;
use crate::variant::{LeftOut, Object, Range, Sheet, Variant, MAX_COLUMNS, MAX_ROWS};
use chrono::{SubsecRound, Timelike};
use codcel_calculation_engine::date_system::DateSemantics;
use codcel_calculation_engine::date_time_base::{excel_to_date_time, excel_to_time};
use codcel_calculation_engine::excel_error::ExcelError;
use codcel_calculation_engine::input::{Input, LiveCells};
use codcel_calculation_engine::value::Value;
use std::collections::{BTreeMap, HashMap, HashSet};
use std::future::Future;
use std::pin::Pin;
use std::sync::{Arc, Mutex, MutexGuard, PoisonError, RwLock, Weak};
use std::task::{Context, Poll, Wake, Waker};

mod advanced;
mod answers;
mod files;
mod arguments;
mod arrays;
pub(crate) use arrays::text_in_array;
mod calculation;
mod consolidate;
mod controls;
mod charts;
mod columns;
mod comments;
mod cut;
mod data_series;
mod evaluated;
pub(crate) mod faces;
mod events;
mod filter;
mod formulas;
mod goal_seek;
mod groups;
mod label_names;
mod implicit;
mod making;
mod merged;
mod moves;
mod names;
mod outline;
mod parting;
mod password;
mod protection;
mod references;
mod ribbon;
mod run_names;
mod search;
mod select;
mod series;
mod shapes;
mod sheet_copy;
mod sheets;
mod shift;
mod spills;
mod sorting;
mod special;
mod subtotals;
mod tables;
mod tabs;
mod environment;
mod this_workbook;
mod time_limit;
mod totals;
mod totals_row;

pub(crate) use calculation::stop_with;
pub use calculation::{calculate, calculation, calculation_state, set_calculation, set_reference_style, sheet_of};
pub use events::{enable_events, set_enable_events, set_setting, setting, Handler};
pub use arguments::{argument, given, read as read_argument, sheet_argument};
pub use files::{file, TextFile, TextStream};
pub use ribbon::{control_id, control_tag, ribbon, ribbon_control, Ribbon};
pub(crate) use files::{file_system, FILE_MEMBERS};
pub use answers::{application_input_box, input_box, msg_box, not_converted};
pub use formulas::{written_area, Format, WrittenFormula};
pub(crate) use formulas::sheet_shown;
pub(crate) use moves::areas as areas_of;
pub(crate) use outline::Outline;
pub(crate) use select::{range_of, sheet_filter, sheet_outline, sheet_sort, show_table_filter, table_filter, METHODS};
pub use charts::{active_chart, Drawing};
pub(crate) use charts::chart_objects;
pub(crate) use tabs::tab_color;
pub(crate) use shapes::{shapes, COLLECTIONS};
pub use controls::SavedControl;
pub use shapes::{SavedShape, Shape};
pub use evaluated::cells_of_name;
pub use goal_seek::set_limit;
pub use run_names::{macro_to_run, no_macro};
pub(crate) use time_limit::start_clock;
pub use time_limit::check_time;
pub use environment::environ;
pub use this_workbook::{follow_hyperlink, is_addin, saved, set_saved, workbook_full_name, workbook_path};
pub(crate) use this_workbook::{note_change, of_workbook, unsaved};
pub use names::{add_name, print_names_changed};
pub(crate) use names::{delete_name, is_name_gone, names_added, names_now, redefine};
pub use protection::protect_workbook;
pub(crate) use protection::{protect, Protection, MEMBERS as PROTECTION};
pub use sheets::add_sheet;
pub(crate) use sheets::{call as call_sheet, check_there, is_new, sheets_now};
pub use groups::{selected_sheets, sheets_together, SheetsTogether};
pub(crate) use groups::{group_in, sheets_of};
pub use select::{active_cell, cut_copy_mode, end_copy_mode, goto, selected, selection, undo, SheetSort};

use calculation::{Calculation, Manual};
use events::Event;
use formulas::NewFormula;
pub(crate) use filter::Hidden;
pub(crate) use merged::offset_from;
use moves::{Content, Put};
pub(crate) use shift::Shift;

type AnyError = Box<dyn std::error::Error + Send + Sync>;

/// First row and column, last row and column, from 1.
pub type Area = (u32, u32, u32, u32);

/// A sheet of the workbook as it was saved.
#[derive(Clone, Copy, Default)]
pub struct SavedSheet {
    pub name: &'static str,
    /// Its cells, sorted by row and column.
    pub cells: &'static [(u32, u32, SheetCell)],
    /// The cells its file says are used, for `UsedRange`.
    pub used: Option<Area>,
    /// The cells `Subtotal` and `Aggregate` leave out.
    pub left_out: Option<LeftOut>,
    /// The cells the calculations read as they are now. A write to another cell
    /// would not reach the formulas, so it is an error.
    pub live: &'static [Area],
    /// Cells that a formula refers to (`SUM(A:A)`) and its calculation leaves out,
    /// as they were blank when the workbook was saved.
    pub missed: &'static [Area],
    /// Why its cells can't be read or changed ("a table's sheet"), when only its name and place
    /// are known; empty for any other sheet.
    pub closed: &'static str,
    /// The cells selected and the active cell among them; none stands for A1.
    pub selected: &'static [Area],
    pub active_cell: (u32, u32),
    /// Its buttons and other shapes.
    pub shapes: &'static [SavedShape],
}

/// Calculates a formula cell of a sheet, by its row and column.
pub type Calculate =
    dyn for<'a> Fn(&'a Input, &'a str, u32, u32) -> Pin<Box<dyn Future<Output = Result<Value, AnyError>> + Send + 'a>> + Send + Sync;

type Place = (u32, u32);

#[derive(Clone, Default)]
struct Cells {
    /// The cells holding a value, without a formula.
    values: HashMap<Place, Variant>,
    formulas: HashSet<Place>,
    /// Whether the macro has written array formulas in several cells.
    has_arrays: bool,
    /// Whether it has written dynamic array formulas, and the cells all of those fill.
    has_dynamic: bool,
    spills: spills::Spills,
    /// Those of them with a formula the macro wrote, which the workbook wasn't saved with.
    new: HashMap<Place, Arc<NewFormula>>,
    /// Those of a CRUD table or a circular reference, which have a value that can't be read here.
    unreadable: HashSet<Place>,
    /// The number formats asked for or changed so far.
    looks: HashMap<Place, Look>,
    /// Those given to many cells at once, the latest last; `looks` goes before them.
    broad_looks: Vec<(Area, Look)>,
    /// How many cells in use each row and column has.
    rows: BTreeMap<u32, usize>,
    columns: BTreeMap<u32, usize>,
    /// What each cell written to was before: None for a formula.
    before: BTreeMap<Place, Option<(Variant, Look)>>,
    /// The furthest row and column written to.
    reached: Option<Area>,
    /// The cells in use as the workbook was saved, where a macro has deleted or inserted some since.
    used: Option<Option<Area>>,
    selected: select::Selected,
    sorting: sorting::Sorting,
    /// Those of tables, by their names in lower case, and of the sheet's filter, without one.
    bound_sorting: HashMap<String, sorting::Sorting>,
    shapes: shapes::Changed,
    drawn: charts::Drawn,
    /// The colour a macro gave its tab.
    tab: Option<tabs::Tab>,
    /// The cells that are merged.
    merged: Vec<Area>,
    /// The number formats the macro gave, the latest last, and the cells whose format isn't known.
    formats: Vec<(Area, String)>,
    unsure: HashSet<Place>,
    faces: faces::Faces,
    /// The rows and columns hidden now, and the filter; None as long as nothing asked for them.
    hidden: Option<filter::Hidden>,
    protection: Option<protection::Protection>,
    /// The last `UserInterfaceOnly`, which stays when a sheet is unprotected.
    user_only: bool,
    /// The cells whose `Locked` the macro changed, the latest last.
    locks: Vec<(Area, bool)>,
    /// The widths a macro gave columns, the last given last.
    widths: Vec<(Area, f64)>,
    /// What its last `Consolidate` was asked.
    consolidated: Option<consolidate::Choice>,
    /// A copy of another sheet, whose shapes and code name aren't known.
    is_copy: bool,
}

impl Cells {
    fn is_used(&self, at: Place) -> bool {
        self.values.contains_key(&at) || self.formulas.contains(&at) || self.unreadable.contains(&at) || self.spills.holds(at)
    }

    fn count(&mut self, (row, column): Place, used: bool) {
        for (lines, line) in [(&mut self.rows, row), (&mut self.columns, column)] {
            if used {
                *lines.entry(line).or_default() += 1;
            } else if let Some(n) = lines.get_mut(&line) {
                *n -= 1;
                if *n == 0 {
                    lines.remove(&line);
                }
            }
        }
    }
}

#[derive(Default)]
struct State {
    sheets: Vec<Cells>,
    /// The cells that are being written to, in which whole arrays may change.
    changing: Vec<(usize, Area)>,
    /// The formula cells calculated since the last write.
    now: Option<Arc<Calculation>>,
    /// `Application.MaxChange` and `MaxIterations`, which `GoalSeek` uses.
    limits: goal_seek::Limits,
    /// While `Application.Calculation` is `xlCalculationManual`.
    manual: Option<Manual>,
    semiautomatic: bool,
    /// Whether the cells that dynamic array formulas fill may be others, and whether that is being worked out.
    spills_due: bool,
    settling: bool,
    /// How many formula cells are being calculated, one for another.
    calculating: usize,
    /// The workbook's event procedures, and whether `Application.EnableEvents` is False.
    handlers: &'static [Handler],
    events_off: bool,
    /// The other settings of `Application` the macro has changed.
    settings: HashMap<&'static str, Variant>,
    /// How many handlers are running, one inside another.
    raising: usize,
    /// The error of a handler that stopped the macro.
    stopped: Option<VbaError>,
    /// How long the macro may run.
    time_limit: Option<std::time::Duration>,
    active: usize,
    /// Whether the macro has changed how a cell looks, which isn't kept.
    restyled: bool,
    /// Whether the macro added a hyperlink.
    linked: bool,
    /// Whether the macro has changed what is printed, which Excel keeps in names.
    print_names: bool,
    /// The cells copied and their sheet, while `Application.CutCopyMode` is `xlCopy`.
    copied: Option<(usize, Vec<Area>)>,
    /// They were copied from every selected sheet, each to be pasted on its own.
    copied_on_each: bool,
    /// The sheets selected together, while the active one is among them.
    together: Vec<usize>,
    /// Whether they were cut.
    cutting: bool,
    /// The cells cut, deleted and inserted so far.
    cuts: Vec<cut::Change>,
    /// The formulas the workbook was saved with, for deleting and inserting cells.
    texts: shift::Texts,
    /// The last search.
    search: Option<search::Search>,
    /// Where the last `TextToColumns` parted texts.
    parting: parting::Parting,
    answers: answers::Answers,
    files: files::Files,
    /// Whether it was changed since it was last saved.
    unsaved: bool,
    /// What `Environ` gives for each name, in upper case.
    environment: BTreeMap<String, String>,
    /// The addresses given to `FollowHyperlink`.
    links: Vec<String>,
    /// The formulas in the macros' code.
    written: formulas::Written,
    /// The cells the names refer to, once some have moved, and which names' have, in lower case.
    names: Option<Arc<formulas::Names>>,
    moved_names: HashSet<String>,
    /// Those of the workbook that a macro deleted.
    deleted_names: Vec<String>,
    /// How many sheets were given a name of their own, `Sheet4`.
    named_sheets: usize,
    structure: protection::Structure,
}

pub struct LiveWorkbook {
    /// Those saved, and blank ones a macro may add.
    sheets: Vec<SavedSheet>,
    tabs: Vec<sheets::Tab>,
    /// The sheets there are, in the workbook's order.
    order: RwLock<Vec<usize>>,
    facts: CellFacts,
    input: Input,
    calculate: Box<Calculate>,
    state: Mutex<State>,
    /// What in a formula depends on which sheets there are, once looked for.
    on_sheets: std::sync::OnceLock<Option<&'static str>>,
    /// The cells the formulas and names refer to, for `Cut`.
    referred: std::sync::OnceLock<cut::Referred>,
    /// Whether the workbook was saved with a cell that isn't locked.
    has_unlocked: std::sync::OnceLock<bool>,
    /// What can't follow cells that move.
    fixed: std::sync::OnceLock<shift::Fixed>,
    /// The cells with a SUBTOTAL or an AGGREGATE in the formula they were saved with.
    saved_totals: std::sync::OnceLock<HashSet<calculation::Key>>,
    /// `facts` as it is once cells are deleted or inserted: how those that moved look.
    shown: RwLock<Option<CellFacts>>,
    saved_names: std::sync::OnceLock<Arc<formulas::Names>>,
    /// Its names and tables as saved, which it needs before a macro runs and after.
    workbook: std::sync::OnceLock<Arc<Facts>>,
    /// Itself, for the inputs and the sheets it gives.
    own: Weak<LiveWorkbook>,
}

/// A cell whose value converted code can't have.
fn unreadable(sheet: &str, at: Place) -> VbaError {
    let place = format!("{sheet}!{}{}", column_letters(at.1), at.0);
    VbaError::with_description(1004, format!("The value of {place} can't be read by converted VBA"))
}

fn within(area: &Area, (row, column): Place) -> bool {
    area.0 <= row && row <= area.2 && area.1 <= column && column <= area.3
}

/// `value` without the forms only calculations use: an array of one value is that value.
fn plain(value: Value) -> Value {
    let or_blank = |value: Option<Value>| value.unwrap_or(Value::None);
    match value {
        Value::AreaValue(rows) | Value::OptionAreaValue(Some(rows)) if rows.len() == 1 && rows[0].len() == 1 => {
            or_blank(rows.into_iter().flatten().next().map(plain))
        }
        Value::VecValue(values) | Value::OptionVecValue(Some(values)) if values.len() == 1 => or_blank(values.into_iter().next().map(plain)),
        Value::OptionAreaValue(Some(rows)) => Value::AreaValue(rows),
        Value::OptionVecValue(Some(values)) => Value::VecValue(values),
        Value::OptionF64(n) => or_blank(n.map(Value::F64)),
        Value::OptionI32(n) => or_blank(n.map(Value::I32)),
        Value::OptionString(s) => or_blank(s.map(Value::String)),
        Value::OptionBool(b) => or_blank(b.map(Value::Bool)),
        Value::OptionChronoDateTime(d) => or_blank(d.map(Value::ChronoDateTime)),
        Value::OptionTime(t) => or_blank(t.map(Value::Time)),
        Value::OptionVecValue(None) | Value::OptionAreaValue(None) => Value::None,
        value => value,
    }
}

impl LiveWorkbook {
    /// The workbook as saved, with the project's inputs, (sheet, row, column, value), in their
    /// cells. `input` is what the formula cells are calculated with, besides the cells.
    pub fn new(
        mut sheets: Vec<SavedSheet>, inputs: Vec<(&str, u32, u32, Value)>, facts: CellFacts, input: Input, calculate: Box<Calculate>,
    ) -> Arc<LiveWorkbook> {
        let mut state = State { structure: protection::Structure::saved(facts.structure()), ..State::default() };
        let order = (0..sheets.len()).filter(|at| !sheets[*at].name.starts_with(EVALUATED)).collect();
        sheets.extend(sheets::spare());
        for sheet in &sheets {
            let mut cells = Cells { protection: facts.protection(sheet.name), user_only: facts.macros_may(), merged: facts.merged(sheet.name), ..Cells::default() };
            if !sheet.selected.is_empty() {
                cells.selected = select::Selected { areas: sheet.selected.to_vec(), cell: sheet.active_cell };
            }
            let is_read = |first: Place| sheet.cells.iter().any(|(row, column, cell)| (*row, *column) == first && matches!(cell, SheetCell::Formula(_)));
            let filled: Vec<Area> = facts.dynamic(sheet.name).filter(|area| (area.0, area.1) != (area.2, area.3) && is_read((area.0, area.1))).collect();
            for (row, column, cell) in sheet.cells {
                let at = (*row, *column);
                // One that a formula in another cell fills has what that gives.
                if filled.iter().any(|area| within(area, at) && (area.0, area.1) != at) {
                    continue;
                }
                match cell {
                    SheetCell::Formula(saved) => {
                        // The date format of a formula cell shows in the value Excel saved.
                        if let SheetCell::Date(_) = saved {
                            cells.looks.insert(at, Look::KeptDate);
                        }
                        if saved.is_money() && facts.number_format(sheet.name, at.0, at.1).is_none() {
                            cells.looks.insert(at, Look::KeptMoney);
                        }
                        cells.formulas.insert(at);
                    }
                    SheetCell::Blank => continue,
                    SheetCell::Table(SheetCell::Blank) => {
                        cells.unreadable.insert(at);
                        continue;
                    }
                    SheetCell::Table(_) | SheetCell::Unreadable => {
                        cells.unreadable.insert(at);
                    }
                    other => {
                        if other.is_money() && facts.number_format(sheet.name, at.0, at.1).is_none() {
                            cells.looks.insert(at, Look::KeptMoney);
                        }
                        cells.values.insert(at, other.variant());
                    }
                }
                cells.count(at, true);
            }
            cells.seed_spills(facts.dynamic(sheet.name));
            state.sheets.push(cells);
        }
        state.spills_due = !inputs.is_empty();
        for (name, row, column, value) in inputs {
            let Some(at) = sheets.iter().position(|s| s.name == name) else { continue };
            let (cells, place) = (&mut state.sheets[at], (row, column));
            let was = cells.is_used(place);
            cells.formulas.remove(&place);
            match from_value(&value) {
                Variant::Empty => cells.values.remove(&place),
                value => cells.values.insert(place, value),
            };
            let is = cells.is_used(place);
            if was != is {
                cells.count(place, is);
            }
        }
        Arc::new_cyclic(|own| LiveWorkbook { tabs: sheets.iter().map(|_| Default::default()).collect(), order: RwLock::new(order), sheets, facts, input, calculate, state: Mutex::new(state), referred: Default::default(), has_unlocked: Default::default(), on_sheets: Default::default(), fixed: Default::default(), saved_totals: Default::default(), shown: RwLock::default(), workbook: Default::default(), saved_names: Default::default(), own: own.clone() })
    }

    /// Gives its names and tables.
    pub fn with_facts(self: Arc<Self>, facts: Arc<Facts>) -> Arc<Self> {
        let _ = self.workbook.set(facts);
        self
    }

    /// Its names and tables as saved: those of the settings when it wasn't given any.
    fn workbook(&self) -> Arc<Facts> {
        self.workbook.get().cloned().unwrap_or_else(|| crate::settings::current(|s| s.workbook.facts.clone()))
    }

    fn state(&self) -> MutexGuard<'_, State> {
        self.state.lock().unwrap_or_else(PoisonError::into_inner)
    }

    /// The sheets, in the workbook's order.
    pub fn sheets(&self) -> Vec<Arc<dyn Sheet>> {
        self.order().into_iter().filter_map(|at| self.sheet_at(at)).collect()
    }

    /// The hidden sheets with the formulas of `Evaluate`.
    fn evaluated(&self) -> Vec<Arc<dyn Sheet>> {
        (0..self.sheets.len()).filter(|at| self.sheets[*at].name.starts_with(EVALUATED)).filter_map(|at| self.sheet_at(at)).collect()
    }

    /// The sheet that was saved with this name.
    pub fn sheet(&self, name: &str) -> Option<Arc<dyn Sheet>> {
        self.sheet_at(self.saved_position(name)?)
    }

    fn sheet_at(&self, at: usize) -> Option<Arc<dyn Sheet>> {
        Some(Arc::new(LiveSheet { book: self.own.upgrade()?, at, by: None }))
    }

    /// The active sheet.
    pub(crate) fn active(&self) -> Option<Arc<dyn Sheet>> {
        let at = self.state().active;
        self.sheet_at(at)
    }

    /// Makes `name` the active sheet.
    pub fn activate(&self, name: &str) -> bool {
        let at = self.position(name);
        if let Some(at) = at {
            self.state().active = at;
        }
        at.is_some()
    }

    /// `f` of what the workbook's file says of how the cells look, for the cells where they are now.
    fn shown_facts<T>(&self, f: impl FnOnce(&CellFacts) -> T) -> T {
        let shown = self.shown.read().unwrap_or_else(PoisonError::into_inner);
        f(shown.as_ref().unwrap_or(&self.facts))
    }

    fn look(&self, cells: &mut Cells, sheet: usize, at: Place) -> Look {
        if let Some(look) = cells.looks.get(&at) {
            return *look;
        }
        if let Some((_, look)) = cells.broad_looks.iter().rev().find(|(area, _)| within(area, at)) {
            return *look;
        }
        let look = match self.shown_facts(|facts| facts.number_format(self.sheets[sheet].name, at.0, at.1)) {
            Some(format) => Look::of(&format),
            // A Date is only given for a cell with the format of one.
            None if matches!(cells.values.get(&at), Some(Variant::Date(_))) => Look::KeptDate,
            None => Look::General,
        };
        cells.looks.insert(at, look);
        look
    }

    /// The input for calculating with the cells as they are now.
    pub fn input(&self) -> Arc<Input> {
        self.now().input()
    }

    /// Whether a cell of `area` holds anything.
    fn is_used_in(&self, sheet: usize, area: Area) -> bool {
        let state = self.state();
        let cells = &state.sheets[sheet];
        let holds = |lines: &BTreeMap<u32, usize>, first: u32, last: u32| first <= last && lines.range(first..=last).next().is_some();
        holds(&cells.rows, area.0, area.2)
            && holds(&cells.columns, area.1, area.3)
            && (cells.values.keys().chain(&cells.formulas).chain(&cells.unreadable).chain(cells.spills.cells())).any(|at| within(&area, *at))
    }

    /// An error for a sheet whose cells aren't known.
    fn open(&self, sheet: usize) -> VbaResult<()> {
        self.check_there(sheet)?;
        let closed = self.sheets[sheet].closed;
        if closed.is_empty() {
            return Ok(());
        }
        Err(VbaError::with_description(1004, format!("The cells of {}, {closed}, can't be used by converted VBA", self.tab(sheet))))
    }

    /// What a cell gives a Range: a date is a Date, and money has all its digits.
    fn read(&self, sheet: usize, at: Place) -> VbaResult<Variant> {
        let name = self.tab(sheet);
        self.open(sheet)?;
        self.settle()?;
        {
            let mut state = self.state();
            let cells = &mut state.sheets[sheet];
            if cells.unreadable.contains(&at) {
                return Err(unreadable(name, at));
            }
            if !cells.formulas.contains(&at) && !cells.spills.holds(at) {
                let Some(value) = cells.values.get(&at).cloned() else { return Ok(Variant::Empty) };
                return Ok(self.look(cells, sheet, at).held(&value));
            }
        }
        self.formula_shown(sheet, at, self.shown((sheet, at))?)
    }

    /// The value of a formula cell as VBA gets it.
    fn formula_shown(&self, sheet: usize, at: Place, value: Value) -> VbaResult<Variant> {
        let value = from_value(&calculation::first(value));
        // A cell that a formula in another one fills takes no format from it.
        let is_new = self.new_in((sheet, at)).is_some() || self.filled_by((sheet, at)).is_some();
        let look = self.look(&mut self.state().sheets[sheet], sheet, at);
        Ok(match value {
            // A formula cell whose format isn't known. That of a new formula is.
            Variant::Date(_) if look == Look::General && !is_new => value,
            value => look.held(&value),
        })
    }

    fn is_money(&self, sheet: usize, at: Place) -> bool {
        self.look(&mut self.state().sheets[sheet], sheet, at).is_money()
    }

    /// What a cell holds now, for an output of the project: every value of an array formula.
    pub fn output(&self, sheet: &str, row: u32, column: u32) -> Value {
        self.saved_position(sheet).filter(|at| !self.is_deleted(*at)).map_or(Value::Error(ExcelError::Ref), |at| self.output_of(at, row, column))
    }

    fn output_of(&self, at: usize, row: u32, column: u32) -> Value {
        // All that an array formula in several cells shows.
        if let Some(area) = self.array_at(at, (row, column)).filter(|area| (area.0, area.1) == (row, column)) {
            let shown = |row, column| match self.read(at, (row, column)) {
                Ok(_) => self.now().value_of((at, (row, column))).unwrap_or(Value::Error(ExcelError::Value)),
                Err(_) => Value::Error(ExcelError::Value),
            };
            return Value::AreaValue((area.0..=area.2).map(|row| (area.1..=area.3).map(|column| shown(row, column)).collect()).collect());
        }
        // All that a dynamic array formula fills.
        let key = (at, (row, column));
        if self.is_dynamic(key) {
            if let Err(error) = self.settle() {
                return Value::Error(ExcelError::from_err(&error));
            }
            if self.is_blocked(key) {
                return Value::Error(ExcelError::Spill);
            }
        }
        let area = self.spill_at(key).filter(|area| (area.0, area.1) != (area.2, area.3) || self.is_saved_spill(at, key.1));
        if let Some(area) = area {
            let shown = |row, column| self.now().value_of((at, (row, column))).unwrap_or(Value::Error(ExcelError::Value));
            return Value::AreaValue((area.0..=area.2).map(|row| (area.1..=area.3).map(|column| shown(row, column)).collect()).collect());
        }
        let is_saved = {
            let state = self.state();
            state.sheets[at].formulas.contains(&(row, column)) && !state.sheets[at].new.contains_key(&(row, column))
        };
        if !is_saved {
            return match self.read(at, (row, column)) {
                Ok(_) => self.now().cell(self.sheets[at].name, row, column),
                Err(_) => Value::Error(ExcelError::Value),
            };
        }
        let input = self.input();
        let value = wait((self.calculate)(&input, self.sheets[at].name, row, column));
        value.map_or_else(|e| Value::Error(ExcelError::from_err(e.as_ref())), plain)
    }

    /// Changes a cell: `change` gives its value, Empty for none, and its format.
    fn change(&self, sheet: usize, at: Place, change: impl FnOnce(Look) -> VbaResult<(Variant, Look)>) -> VbaResult<()> {
        self.open(sheet)?;
        let look = self.look(&mut self.state().sheets[sheet], sheet, at);
        let (value, new_look) = change(look)?;
        self.check(sheet, at, value == Variant::Empty)?;
        let is_open = |state: &State| state.changing.iter().any(|(on, area)| *on == sheet && within(area, at));
        if self.array_at(sheet, at).is_some() && !is_open(&self.state()) {
            return Err(arrays::part_of_an_array());
        }
        self.set(sheet, at, Some(Content::Value(value)), Some(new_look), None);
        Ok(())
    }

    /// An error for a cell a macro can't change, or not to anything but a `blank` one.
    fn check(&self, sheet: usize, at: Place, blank: bool) -> VbaResult<()> {
        let saved = &self.sheets[sheet];
        let refused = |why: &str| {
            let address = format!("{}!{}{}", self.tab(sheet), column_letters(at.1), at.0);
            Err(VbaError::with_description(1004, format!("Codcel can't change {address}: {why}")))
        };
        if saved.cells.binary_search_by(|(r, c, _)| (*r, *c).cmp(&at)).is_ok_and(|i| matches!(saved.cells[i].2, SheetCell::Table(_) | SheetCell::Unreadable)) {
            return refused("it is in a table or a circular reference");
        }
        if !saved.live.iter().any(|area| within(area, at)) {
            return refused("the formulas were built with the value it was saved with");
        }
        if !blank && saved.missed.iter().any(|area| within(area, at)) {
            return refused("it is below or to the right of the cells the formulas read");
        }
        Ok(())
    }

    /// Changes a cell that [`LiveWorkbook::check`] allows: what it holds and its format, None for
    /// what stays. `new` is the formula of `content`, unless the cell was saved with it.
    fn set(&self, sheet: usize, at: Place, content: Option<Content>, look: Option<Look>, new: Option<Arc<NewFormula>>) {
        let mut state = self.state();
        let State { sheets, manual, .. } = &mut *state;
        let cells = &mut sheets[sheet];
        let old_look = self.look(cells, sheet, at);
        // Clearing a cell that a formula in another fills changes nothing.
        let is_filled = cells.spills.holds(at) && !cells.values.contains_key(&at) && !cells.formulas.contains(&at);
        let content = content.filter(|content| !(is_filled && content.is_blank()));
        let before = if cells.formulas.contains(&at) || is_filled { None } else { Some((cells.values.get(&at).cloned().unwrap_or_default(), old_look)) };
        if let Some(manual) = manual {
            manual.note((sheet, at), before.clone(), content.is_some(), cells.new.get(&at));
        }
        if let Some(content) = content {
            cells.before.entry(at).or_insert(before);
            let was = cells.is_used(at);
            cells.formulas.remove(&at);
            cells.values.remove(&at);
            cells.new.remove(&at);
            if new.is_some() || !matches!(content, Content::Formula(..) | Content::Value(Variant::Empty)) {
                let (top, left, bottom, right) = cells.reached.unwrap_or((at.0, at.1, at.0, at.1));
                cells.reached = Some((top.min(at.0), left.min(at.1), bottom.max(at.0), right.max(at.1)));
            }
            match content {
                Content::Value(Variant::Empty) => {}
                Content::Value(value) => {
                    cells.values.insert(at, value);
                }
                Content::Formula(..) => {
                    cells.formulas.insert(at);
                    cells.has_arrays |= new.as_ref().is_some_and(|new| new.part.is_some());
                    cells.has_dynamic |= new.as_ref().is_some_and(|new| new.spills);
                    cells.new.extend(new.map(|new| (at, new)));
                }
            }
            let is = cells.is_used(at);
            if was != is {
                cells.count(at, is);
            }
        }
        let look = look.unwrap_or(old_look);
        self.note_look(cells, sheet, at, old_look, look);
        cells.looks.insert(at, look);
        drop(state);
        self.changed();
    }

    /// A number that becomes a date, or a date a number, is a change of its cell.
    fn note_look(&self, cells: &mut Cells, sheet: usize, at: Place, old: Look, new: Look) {
        let Some(value) = cells.values.get(&at) else { return };
        if old.shown(value) != new.shown(value) && self.check(sheet, at, false).is_ok() {
            let value = value.clone();
            cells.before.entry(at).or_insert(Some((value, old)));
        }
    }

    /// Gives the cells of `area` a number format.
    fn set_looks(&self, sheet: usize, area: Area, look: Look) {
        let mut state = self.state();
        let State { sheets, manual, .. } = &mut *state;
        let cells = &mut sheets[sheet];
        let held: Vec<Place> = cells.values.keys().copied().filter(|at| within(&area, *at)).collect();
        for at in held {
            let old = self.look(cells, sheet, at);
            if let Some(manual) = manual {
                manual.note((sheet, at), cells.values.get(&at).map(|value| (value.clone(), old)), false, None);
            }
            self.note_look(cells, sheet, at, old, look);
        }
        cells.looks.retain(|at, _| !within(&area, *at));
        cells.broad_looks.retain(|(old, _)| !(within(&area, (old.0, old.1)) && within(&area, (old.2, old.3))));
        cells.broad_looks.push((area, look));
        drop(state);
        // Formulas read a date as one.
        self.changed();
    }

    /// Notes the number format a macro gives cells.
    fn note_format(&self, sheet: usize, area: Area, format: &str) {
        let mut state = self.state();
        let cells = &mut state.sheets[sheet];
        cells.unsure.retain(|at| !within(&area, *at));
        cells.formats.retain(|(old, _)| !(within(&area, (old.0, old.1)) && within(&area, (old.2, old.3))));
        cells.formats.push((area, format.to_string()));
    }

    /// The cells whose value is no longer the one saved (or the input's), sheet by sheet. One with
    /// a formula the macro wrote is there twice: with the formula, then with its value.
    pub fn changes(&self) -> Vec<ChangedCell> {
        let moved = |(sheet, area, name): (usize, Area, String)| ChangedCell {
            sheet: self.tab(sheet).to_string(), address: cut::place_of(area), kind: NAME.to_string(), value: name,
        };
        let mut changes = self.sheets_changed();
        changes.extend(self.names_changed().into_iter().map(moved));
        // One that is gone has no cells.
        let gone = |name: &String| ChangedCell { kind: NAME.to_string(), value: crate::facts::name_shown(name), ..ChangedCell::default() };
        changes.extend(self.state().deleted_names.iter().map(gone));
        let left = |(name, now): (String, String)| ChangedCell { address: now, kind: TABLE.to_string(), value: name, ..ChangedCell::default() };
        changes.extend(self.tables_gone().into_iter().map(left));
        let grown = self.tables_changed().into_iter().map(moved).map(|change| ChangedCell { kind: TABLE.to_string(), ..change });
        changes.extend(grown);
        let rows = self.totals_changed().into_iter().map(|(name, row)| ChangedCell {
            sheet: row.map(|(on, _)| self.tab(on).to_string()).unwrap_or_default(),
            address: row.map(|(_, area)| cut::place_of(area)).unwrap_or_default(),
            kind: TABLE.to_string(),
            value: name + TOTALS,
        });
        changes.extend(rows);
        let tables: Vec<crate::tables::Table> = self.names().tables.iter().map(|t| t.table.clone()).collect();
        for i in self.order() {
            let sheet = self.tab(i);
            let written: Vec<Place> = self.state().sheets[i].before.keys().copied().collect();
            let filled = self.filled_now(i);
            for at in written {
                if let Some(new) = self.new_in((i, at)) {
                    if self.is_as_saved((i, at), &new) {
                        continue;
                    }
                    // That of an array is there once, with all its cells.
                    if new.first(at) == at {
                        let formula = format!("={}", crate::tables::as_shown(&tables, &self.new_text(&new, at, false), sheet, at));
                        let formula = if new.is_array() { format!("{{{formula}}}") } else { formula };
                        let mut change = ChangedCell { kind: FORMULA.to_string(), value: formula, ..ChangedCell::of(sheet, at, &Variant::Empty) };
                        if let Some(part) = new.part {
                            change.address = cut::place_of(part.area(at));
                        }
                        if new.spills {
                            change.kind = FORMULA2.to_string();
                            change.address = cut::place_of(self.spill_at((i, at)).unwrap_or((at.0, at.1, at.0, at.1)));
                        }
                        changes.push(change);
                    }
                    let value = self.read(i, at).unwrap_or(Variant::Error(error_number(ExcelError::Value)));
                    let value = if self.is_money(i, at) { Look::Currency.shown(&value) } else { value };
                    let whole = from_value(&calculation::first(self.output_of(i, at.0, at.1)));
                    changes.push(ChangedCell::of(sheet, at, &value).exactly(&whole));
                    continue;
                }
                let mut state = self.state();
                let cells = &mut state.sheets[i];
                // Its formula was put back, or one in another cell fills it.
                if cells.formulas.contains(&at) || (cells.spills.holds(at) && !cells.values.contains_key(&at)) {
                    continue;
                }
                let before = cells.before.get(&at).cloned().flatten();
                let value = cells.values.get(&at).cloned().unwrap_or_default();
                let look = self.look(cells, i, at);
                let shown = look.shown(&value);
                if before.is_some_and(|(value, look)| look.shown(&value) == shown) {
                    continue;
                }
                changes.push(ChangedCell::of(sheet, at, &shown).exactly(&value));
            }
            for (at, value) in filled {
                let whole = self.now().value_of((i, at)).map_or(Variant::Error(error_number(ExcelError::Value)), |value| from_value(&value));
                changes.push(ChangedCell::of(sheet, at, &value).exactly(&whole));
            }
        }
        changes
    }

    /// Makes the changes of an earlier run, so that a macro goes on from them.
    pub fn apply(&self, changes: &[ChangedCell]) -> Result<(), String> {
        self.state().unsaved |= !changes.is_empty();
        self.apply_sheets(changes.iter().filter(|change| change.kind == SHEET)).map_err(|e| e.description)?;
        let (mut names, mut tables, mut gone, mut totals) = (Vec::new(), Vec::new(), Vec::new(), Vec::new());
        for change in changes.iter().filter(|change| change.kind == NAME || change.kind == TABLE) {
            if change.kind == NAME && change.address.is_empty() {
                self.delete_name(&change.value).map_err(|e| e.description)?;
                continue;
            }
            // A table that has got a row of totals, or has lost it.
            if let (TABLE, Some(table)) = (change.kind.as_str(), change.value.strip_suffix(TOTALS)) {
                totals.push((table.to_string(), !change.sheet.is_empty()));
                continue;
            }
            // One that is no more, or has the name that is its address.
            if change.kind == TABLE && change.sheet.is_empty() {
                gone.push((change.value.clone(), change.address.clone()));
                continue;
            }
            let place = || format!("{}!{}", change.sheet, change.address);
            let sheet = self.position(&change.sheet).ok_or_else(|| format!("{}: there is no such sheet", place()))?;
            let area = crate::range::area_in(&change.address).ok_or_else(|| format!("{}: not the address of cells", place()))?;
            if change.kind == NAME { &mut names } else { &mut tables }.push((sheet, area, change.value.clone()));
        }
        // The headings of tables are in their cells, which come later.
        let heading = |sheet: usize, at: Place| {
            let is_it = |change: &&ChangedCell| ![NAME, TABLE, SHEET, FORMULA, FORMULA2].contains(&change.kind.as_str()) && self.position(&change.sheet) == Some(sheet) && crate::range::cell_address(&change.address) == Some(at);
            changes.iter().find(is_it).map(|change| change.value.clone())
        };
        self.apply_gone(&gone).map_err(|e| e.description)?;
        let tables = self.apply_tables(&tables, &totals, &heading).map_err(|e| e.description)?;
        if !tables.is_empty() {
            self.calculate_with(tables.iter().map(|(.., name)| name.to_lowercase()).collect()).map_err(|e| e.description)?;
        }
        if !names.is_empty() {
            self.apply_names(&names).map_err(|e| e.description)?;
        }
        let same = |a: &ChangedCell, b: &ChangedCell| a.sheet.eq_ignore_ascii_case(&b.sheet) && a.address.eq_ignore_ascii_case(&b.address);
        let mut changes = changes.iter().filter(|change| ![NAME, TABLE, SHEET].contains(&change.kind.as_str())).peekable();
        let mut in_arrays: Vec<(usize, Area)> = Vec::new();
        let cells: Vec<(usize, Place)> = changes.clone().filter_map(|change| Some((self.position(&change.sheet)?, crate::range::cell_address(&change.address)?))).collect();
        let whole = self.whole_in(&cells);
        self.state().changing = whole;
        while let Some(change) = changes.next() {
            let place = || format!("{}!{}", change.sheet, change.address);
            let sheet = self.position(&change.sheet).ok_or_else(|| format!("{}: there is no such sheet", place()))?;
            if let Some(area) = crate::range::area_in(&change.address).filter(|area| change.kind == FORMULA && (area.0, area.1) != (area.2, area.3)) {
                self.apply_array(sheet, area, &change.value).map_err(|e| e.description)?;
                in_arrays.push((sheet, area));
                continue;
            }
            let first = |address: &str| crate::range::area_in(address).filter(|_| change.kind == FORMULA2).map(|area| (area.0, area.1));
            let at = crate::range::cell_address(&change.address).or_else(|| first(&change.address)).ok_or_else(|| format!("{}: not the address of a cell", place()))?;
            if change.kind == FORMULA2 {
                let area = crate::range::area_in(&change.address).unwrap_or((at.0, at.1, at.0, at.1));
                let same = |next: &&ChangedCell| next.sheet.eq_ignore_ascii_case(&change.sheet) && crate::range::cell_address(&next.address) == Some((area.0, area.1));
                let value = changes.next_if(|next| same(next) && ![FORMULA, FORMULA2].contains(&next.kind.as_str())).and_then(ChangedCell::variant);
                self.apply_formula(sheet, (area.0, area.1), &change.value, value.as_ref(), true).map_err(|e| e.description)?;
                in_arrays.push((sheet, area));
                continue;
            }
            if change.kind == FORMULA {
                // Its value comes next, and says whether the cell has the format of a date.
                let value = changes.next_if(|next| same(next, change) && next.kind != FORMULA).and_then(ChangedCell::variant);
                self.apply_formula(sheet, at, &change.value, value.as_ref(), false).map_err(|e| e.description)?;
                continue;
            }
            let value = change.variant().ok_or_else(|| format!("{}: \"{}\" is not of the type {}", place(), change.value, change.kind))?;
            // What the cell was saved with is in the way of the formula that fills it now.
            let is_filled = in_arrays.iter().any(|(on, area)| *on == sheet && within(area, at) && (area.0, area.1) != at && self.is_dynamic((sheet, (area.0, area.1))));
            if is_filled {
                let is_held = {
                    let state = self.state();
                    state.sheets[sheet].formulas.contains(&at) || state.sheets[sheet].values.contains_key(&at)
                };
                if is_held {
                    self.change(sheet, at, |look| Ok((Variant::Empty, look))).map_err(|e| e.description)?;
                }
            }
            // One of an array, which is calculated.
            if in_arrays.iter().any(|(on, area)| *on == sheet && within(area, at)) {
                let look = match value {
                    Variant::Date(_) => Look::Date,
                    Variant::Currency(_) if self.is_money(sheet, at) => continue,
                    Variant::Currency(_) => Look::Currency,
                    _ => continue,
                };
                self.put(sheet, vec![Put { at, content: None, look: Some(look) }]).map_err(|e| e.description)?;
                continue;
            }
            let look = |look: Look| match value {
                Variant::Date(_) if !matches!(look, Look::Date | Look::KeptDate) => Look::Date,
                Variant::Currency(_) if !look.is_money() => Look::Currency,
                // Its format isn't a date's any more.
                Variant::Double(_) if look.shown(&value) != value => Look::General,
                _ => look,
            };
            let held = match &value {
                Variant::Date(n) => Variant::Double(*n),
                Variant::Currency(c) => Variant::Double(change.value.parse().unwrap_or(c.to_f64())),
                other => other.clone(),
            };
            self.change(sheet, at, |old| Ok((held, look(old)))).map_err(|e| e.description)?;
        }
        self.state().changing.clear();
        if !tables.is_empty() {
            self.settle_tables(&tables);
        }
        Ok(())
    }

    /// Puts an array formula of an earlier run back, `{=A1:A3*2}`, in all its cells.
    fn apply_array(&self, sheet: usize, area: Area, text: &str) -> VbaResult<()> {
        let first = (area.0, area.1);
        let Some(text) = text.strip_prefix("{=").and_then(|text| text.strip_suffix('}')) else {
            return Err(moves::failed(&format!("{}!{}: {text} isn't an array formula", self.tab(sheet), cut::place_of(area))));
        };
        let tables: Vec<crate::tables::Table> = self.names().tables.iter().map(|t| t.table.clone()).collect();
        let text = crate::tables::as_saved(&tables, text, self.tab(sheet), first);
        self.put_array(sheet, area, &format!("{}{}", formulas::ARRAY, sorting::formula_text(&text, false, first)))
    }

    /// Puts an array formula in all the cells of `area`.
    fn put_array(&self, sheet: usize, area: Area, formula: &str) -> VbaResult<()> {
        let put = |at: Place| Put { at, content: Some(Content::Formula(arrays::with_part(formula, arrays::Part::of(area, at)), None)), look: None };
        self.put(sheet, arrays::cells_of(area).map(put).collect())
    }

    /// Puts a formula of an earlier run back, `=A2*B2`, with the format its value had.
    fn apply_formula(&self, sheet: usize, at: Place, text: &str, value: Option<&Variant>, dynamic: bool) -> VbaResult<()> {
        let old = self.look(&mut self.state().sheets[sheet], sheet, at);
        let look = match value {
            Some(Variant::Date(_)) if !matches!(old, Look::Date | Look::KeptDate) => Some(Look::Date),
            Some(Variant::Currency(_)) if !old.is_money() => Some(Look::Currency),
            _ => None,
        };
        let tables: Vec<crate::tables::Table> = self.names().tables.iter().map(|t| t.table.clone()).collect();
        // `{=SUM(A1:A9*2)}`
        let array = text.strip_prefix("{=").and_then(|text| text.strip_suffix('}'));
        let text = crate::tables::as_saved(&tables, array.unwrap_or(text), self.tab(sheet), at);
        let mut formula = sorting::formula_text(&text, false, at);
        if array.is_some() {
            formula.insert(0, formulas::ARRAY);
        }
        if dynamic {
            formula.insert_str(0, arrays::DYNAMIC);
        }
        let content = Some(Content::Formula(formula, None));
        self.put(sheet, vec![Put { at, content, look }])
    }
}

/// A sheet of the workbook a macro runs on.
pub struct LiveSheet {
    book: Arc<LiveWorkbook>,
    at: usize,
    /// The calculation that reads it; none for the macro.
    by: Option<Arc<Calculation>>,
}

impl LiveSheet {
    /// The cells a name of the workbook refers to, if a macro has moved any that a name refers to.
    pub(crate) fn name_now(&self, name: &str) -> Option<(Arc<dyn Sheet>, Area)> {
        let (sheet, area) = self.book.name_now(name)?;
        Some((self.book.sheet_at(sheet)?, area))
    }

    /// The sheet that has this name now, or this key, also one that a macro made.
    pub(crate) fn sheet_called(&self, name: &str) -> Option<Arc<dyn Sheet>> {
        self.book.sheet_at(self.book.position(name).or_else(|| self.book.saved_position(name))?)
    }

    /// The name as it is written, with its cells, if a macro has changed any name.
    pub(crate) fn named_now(&self, name: &str) -> Option<(String, Arc<dyn Sheet>, Area)> {
        let (name, sheet, area) = self.book.named_now(name)?;
        Some((name, self.book.sheet_at(sheet)?, area))
    }

    /// The cells of a name that only this sheet has, as a copy that a macro made does.
    pub(crate) fn own_name(&self, name: &str) -> Option<(String, Area)> {
        let names = self.book.state().names.clone()?;
        names.get(&formulas::own_key(self.at, &name.to_lowercase())).map(|own| (own.name.clone(), own.area))
    }

    pub(crate) fn is_name_deleted(&self, name: &str) -> bool {
        self.book.is_name_deleted(name)
    }
}

impl Sheet for LiveSheet {
    fn cell(&self, row: u32, column: u32) -> VbaResult<Variant> {
        self.read((row, column))
    }

    fn is_money(&self, row: u32, column: u32) -> bool {
        self.book.is_money(self.at, (row, column))
    }

    fn name(&self) -> &str {
        self.book.tab(self.at)
    }

    fn key(&self) -> &str {
        self.book.sheets[self.at].name
    }

    fn extent(&self) -> Option<(u32, u32)> {
        if !self.book.sheets[self.at].closed.is_empty() {
            return None;
        }
        let before = self.before();
        let _ = self.book.settle();
        let state = self.book.state();
        let last = |lines: &BTreeMap<u32, usize>| lines.last_key_value().map_or(0, |(line, _)| *line);
        let cells = &state.sheets[self.at];
        let now = (last(&cells.rows), last(&cells.columns));
        Some(before.iter().filter(|(_, used)| **used).fold(now, |most, (at, _)| (most.0.max(at.0), most.1.max(at.1))))
    }

    fn is_blank(&self, row: u32, column: u32) -> bool {
        let _ = self.book.settle();
        // The cells of a closed sheet aren't known: reading one is the error.
        if let Some(used) = self.before().get(&(row, column)) {
            return !used;
        }
        self.book.sheets[self.at].closed.is_empty() && !self.book.state().sheets[self.at].is_used((row, column))
    }

    fn used_range(&self) -> Option<Area> {
        let _ = self.book.settle();
        self.book.used_now(&self.book.state(), self.at)
    }

    fn left_out(&self) -> Option<LeftOut> {
        self.book.sheets[self.at].left_out
    }

    fn live(&self) -> Option<&LiveSheet> {
        Some(self)
    }
}

/// Where the cells of a Range are now.
pub(crate) enum Followed {
    Same,
    To(Area),
    /// They were deleted.
    Deleted,
    /// They were cut to another sheet, or in part, which can't be followed.
    Cut,
}

/// A write of a value to more cells than this is refused: each is kept.
const MOST_CELLS: u64 = 2_000_000;

impl LiveSheet {
    /// Whether a formula cell is being calculated: a function it calls can't write to cells.
    pub(crate) fn is_calculating(&self) -> bool {
        self.book.state().calculating > 0
    }

    /// How many times the macro has cut cells.
    pub(crate) fn cuts(&self) -> usize {
        self.book.state().cuts.len()
    }

    /// Whether the macro has inserted or deleted cells anywhere.
    pub(crate) fn has_shifted(&self) -> bool {
        self.book.shown_facts(crate::cells::CellFacts::is_shifted)
    }

    /// The cells of a Range's first area now, when the macro has moved them since it was made.
    pub(crate) fn followed(&self, range: &Range) -> Followed {
        let state = self.book.state();
        let Some((top, left)) = range.origin.filter(|_| range.cuts < state.cuts.len()) else { return Followed::Same };
        let was = (top, left, top + range.rows().max(1) as u32 - 1, left + range.columns().max(1) as u32 - 1);
        let mut area = was;
        for change in &state.cuts[range.cuts..] {
            match change {
                cut::Change::Cut(moved) => match moved.area(self.at, area) {
                    Ok((sheet, now)) if sheet == self.at => area = now,
                    Err(formulas::Lost::Cells) => return Followed::Deleted,
                    _ => return Followed::Cut,
                },
                // A Range of all of a table's rows doesn't get new ones.
                cut::Change::Shifted(shift) if shift.sheet != self.at => {}
                cut::Change::Shifted(shift) => match shift.moved(area) {
                    Some(now) => area = now,
                    None => return Followed::Deleted,
                },
            }
        }
        if area == was { Followed::Same } else { Followed::To(area) }
    }

    /// What the workbook's file says of the sheet's cells, where they are now; None as long as none
    /// were deleted or inserted.
    pub(crate) fn shown_facts(&self) -> Option<CellFacts> {
        self.book.shown.read().unwrap_or_else(PoisonError::into_inner).clone()
    }

    /// The sheet that is active now.
    pub(crate) fn active(&self) -> Option<Arc<dyn Sheet>> {
        self.book.active()
    }

    pub(crate) fn has_new_links(&self) -> bool {
        self.book.state().linked
    }

    /// `ws.Hyperlinks.Add`: Excel's error for a protected sheet has no text of its own.
    pub(crate) fn add_link(&self, link: crate::cells::Link) -> VbaResult<()> {
        if self.book.blocks(self.at) {
            return Err(crate::range::application_error());
        }
        let area = link.area;
        let known = self.book.change_links(self.at, |links| match links.iter_mut().find(|old| old.area == link.area) {
            Some(old) => *old = link,
            None => links.push(link),
        });
        self.book.change_faces(self.at, area, &faces::Change::Link);
        let mut state = self.book.state();
        state.linked |= known.is_none();
        state.restyled = true;
        Ok(())
    }

    pub(crate) fn delete_link(&self, area: Area) -> VbaResult<()> {
        if self.book.blocks(self.at) {
            return Err(crate::range::application_error());
        }
        self.book.change_links(self.at, |links| links.retain(|link| link.area != area));
        Ok(())
    }

    /// `ws.Activate`, and the rest a macro can do to a sheet.
    pub(crate) fn change_sheet(&self, member: &str, value: &Variant) -> VbaResult<()> {
        self.book.check_there(self.at)?;
        match member {
            "autofiltermode" if crate::convert::c_bool(value)? => return Err(moves::failed("Unable to set the AutoFilterMode property of the Worksheet class")),
            "autofiltermode" => return self.no_sheet_filter(),
            "select" => return self.select_sheet(value),
            "activate" => return self.show(),
            // What the user can select doesn't bind a macro.
            "enableselection" | "enableautofilter" | "enableoutlining" => {}
            "scrollarea" | "displaypagebreaks" => {}
            "enablecalculation" if crate::convert::c_bool(&value.default_value())? => {}
            "enablecalculation" => return Err(VbaError::with_description(1004, "Codcel can't stop the calculation of one sheet (EnableCalculation = False)")),
            tab if tab.starts_with("tab.") => return self.set_tab(&tab[4..], value),
            "name" => return self.rename(value),
            "visible" => return self.set_visible(value),
            "calculate" => {
                self.book.state().copied = None;
                return self.book.calculate_part(self.at, None);
            }
            _ => return Err(VbaError::with_description(1004, format!("Codcel can't change a sheet's {member}"))),
        }
        Ok(())
    }

    /// Whether the macro has written over the cell's formula.
    pub(crate) fn is_overwritten(&self, row: u32, column: u32) -> bool {
        let state = self.book.state();
        let cells = &state.sheets[self.at];
        matches!(cells.before.get(&(row, column)), Some(None)) && !cells.formulas.contains(&(row, column))
    }

    /// The cells that a dynamic array formula fills, of which the cell is one.
    pub(crate) fn spill_of(&self, row: u32, column: u32) -> Option<Area> {
        let _ = self.book.settle();
        let first = self.book.filled_by((self.at, (row, column))).unwrap_or((row, column));
        self.book.spill_at((self.at, first))
    }

    pub(crate) fn is_dynamic(&self, row: u32, column: u32) -> bool {
        self.book.is_dynamic((self.at, (row, column)))
    }

    /// Whether the macro wrote an array formula in the cell.
    pub(crate) fn is_new_array(&self, row: u32, column: u32) -> bool {
        self.book.new_in((self.at, (row, column))).is_some_and(|new| new.is_array())
    }

    /// The cells of the array the macro wrote in the cell.
    pub(crate) fn new_array_area(&self, row: u32, column: u32) -> Option<Area> {
        let new = self.book.new_in((self.at, (row, column))).filter(|new| new.is_array())?;
        Some(new.part.map_or((row, column, row, column), |part| part.area((row, column))))
    }

    /// `range.FormulaArray = "=SUM(B2:B9*C2:C9)"`: one array formula in all the cells.
    fn write_array(&self, range: &Range, value: &Variant) -> VbaResult<Area> {
        let value = value.default_value();
        let areas = moves::areas(range)?;
        // Excel writes to the first area only.
        let mut area = areas[0];
        let refused = || moves::failed("Unable to set the FormulaArray property of the Range class");
        if (area.0, area.1) == (area.2, area.3) {
            // One cell of an array stands for all of it.
            area = self.book.array_at(self.at, (area.0, area.1)).unwrap_or(area);
        }
        if u64::from(area.2 - area.0 + 1) * u64::from(area.3 - area.1 + 1) > MOST_CELLS {
            return Err(moves::failed("Codcel can't write an array formula to so many cells"));
        }
        self.book.check_arrays(self.at, &[area], None).map_err(|_| refused())?;
        let first = (area.0, area.1);
        self.book.state().changing = vec![(self.at, area)];
        let text = match &value {
            Variant::String(text) if is_formula(&text.to_string_lossy()) => text.to_string_lossy(),
            // Each item goes to its own cell.
            Variant::Array(_) => {
                let Variant::Object(Object::Range(cells)) = select::range_of(&self.book.sheet_at(self.at).ok_or_else(application_error)?, &[area])? else { return Err(refused()) };
                return self.write(&cells, first, &value, Written { value2: true, ..Written::default() }).map(|()| area);
            }
            _ => return arrays::cells_of(area).try_for_each(|at| self.write_cell(at, &value, Written { value2: true, ..Written::default() }, Some(first), first)).map(|()| area),
        };
        let meets = |other: &Area| other.0 <= area.2 && area.0 <= other.2 && other.1 <= area.3 && area.1 <= other.3;
        if text.encode_utf16().count() > 255 || self.book.has_merged_in(self.at, &area) {
            return Err(refused());
        }
        if arrays::cells_of(area).any(|at| self.book.look(&mut self.book.state().sheets[self.at], self.at, at) == Look::Text) {
            return Err(moves::failed("Codcel can't write an array formula to a cell with the format Text"));
        }
        let near = |table: &crate::tables::Table| {
            let (top, left, bottom, right) = table.area;
            table.sheet.eq_ignore_ascii_case(self.name()) && meets(&(top, left, bottom + 1, right + 1))
        };
        if self.tables_now().iter().any(near) {
            return Err(moves::failed("Codcel can't write an array formula in a table or beside one"));
        }
        let text = crate::tables::as_saved(&self.tables_now(), &text, self.name(), first);
        // Excel takes both forms.
        let formula = |r1c1| format!("{}{}", formulas::ARRAY, sorting::formula_text(&text, r1c1, first));
        let is_known = |formula: &str| self.book.known_on(formula, self.at).is_some_and(|new| self.book.why_not(&new, self.at, first).is_none());
        let r1c1 = !is_known(&formula(false)) && is_known(&formula(true));
        self.book.put_array(self.at, area, &formula(r1c1))?;
        arrays::cells_of(area).try_for_each(|at| self.book.calculate_one((self.at, at))).map(|()| area)
    }

    /// The formula the macro wrote in the cell, without `=`; None for one it was saved with.
    pub(crate) fn new_formula(&self, row: u32, column: u32, r1c1: bool) -> Option<String> {
        let new = self.book.new_in((self.at, (row, column)))?;
        Some(self.book.new_text(&new, (row, column), r1c1))
    }

    /// Whether the macro has changed the cell's number format.
    pub(crate) fn is_reformatted(&self, row: u32, column: u32) -> bool {
        let mut state = self.book.state();
        let cells = &mut state.sheets[self.at];
        let look = self.book.look(cells, self.at, (row, column));
        cells.formats.iter().any(|(area, _)| within(area, (row, column)))
            || self.book.shown_facts(|facts| facts.number_format(self.key(), row, column)).is_some_and(|format| Look::of(&format) != look)
    }

    /// `f` of the places of a Range's cells, and where each is in it. With `used`, only of
    /// those up to the sheet's last cell in use.
    fn each(&self, range: &Range, used: bool, mut f: impl FnMut(Place, usize, usize) -> VbaResult<()>) -> VbaResult<()> {
        let (top, left) = range.origin.ok_or_else(application_error)?;
        let (mut rows, mut columns) = (range.rows(), range.columns());
        if used {
            let (last_row, last_column) = self.extent().unwrap_or_default();
            rows = rows.min((last_row + 1).saturating_sub(top) as usize);
            columns = columns.min((last_column + 1).saturating_sub(left) as usize);
        } else if (rows * columns) as u64 > MOST_CELLS {
            return Err(VbaError::with_description(1004, "Codcel can't write a value to so many cells"));
        }
        for row in 0..rows {
            for column in 0..columns {
                f((top + row as u32, left + column as u32), row, column)?;
            }
        }
        Ok(())
    }

    /// Writes a value to a cell, as if typed. `from` is the cell the references of a formula are
    /// written from, None for one in R1C1 form, and `first` the first of the cells it is given to,
    /// whose references decide the number format of them all.
    fn write_cell(&self, at: Place, value: &Variant, how: Written, from: Option<Place>, first: Place) -> VbaResult<()> {
        // What is given to a cell that merged ones cover is lost.
        if self.book.is_covered(self.at, at) {
            return Ok(());
        }
        let old = self.book.look(&mut self.book.state().sheets[self.at], self.at, at);
        if let Variant::String(text) = value {
            let text = text.to_string_lossy();
            let look = old;
            if is_formula(&text) && look != Look::Text {
                let text = crate::tables::as_saved(&self.tables_now(), &text, self.name(), from.unwrap_or(at));
                let mut formula = sorting::formula_text(&text, from.is_none(), from.unwrap_or(at));
                if how.dynamic {
                    formula.insert_str(0, arrays::DYNAMIC);
                }
                return self.type_formula(at, formula, first);
            }
        }
        self.book.change(self.at, at, |look| enter(value, look, how.value2))?;
        if matches!(value, Variant::Empty) || matches!(value, Variant::String(text) if text.is_empty()) {
            self.book.drop_links(self.at, (at.0, at.1, at.0, at.1));
        }
        if matches!(value, Variant::String(text) if text.to_string_lossy().starts_with('\'')) {
            self.book.change_faces(self.at, (at.0, at.1, at.0, at.1), &faces::Change::Prefix);
        }
        if matches!(value, Variant::String(text) if text.to_string_lossy().contains('\n')) {
            self.book.change_faces(self.at, (at.0, at.1, at.0, at.1), &faces::Change::Wrap(true));
        }
        if let Variant::String(text) = value {
            let look = self.book.look(&mut self.book.state().sheets[self.at], self.at, at);
            if look != old && !matches!(look, Look::General | Look::Text) {
                match typed_format(&text.to_string_lossy(), look) {
                    Some(format) => self.book.note_format(self.at, (at.0, at.1, at.0, at.1), format),
                    None => drop(self.book.state().sheets[self.at].unsure.insert(at)),
                }
            }
        }
        Ok(())
    }

    /// Puts a formula in a cell, with the number format Excel gives the cell for it.
    fn type_formula(&self, at: Place, formula: String, first: Place) -> VbaResult<()> {
        let taken = self.book.known_on(&formula, self.at).and_then(|new| self.book.format_for(&new, self.at, first));
        let content = Some(Content::Formula(formula, None));
        self.book.put(self.at, vec![Put { at, content, look: None }])?;
        if let Some((look, format)) = taken {
            self.take_format(at, look, format);
        }
        self.book.calculate_one((self.at, at))
    }

    /// Gives a cell the number format of its formula, if its own is one Excel replaces.
    fn take_format(&self, at: Place, look: Look, format: Option<String>) {
        let old = self.book.look(&mut self.book.state().sheets[self.at], self.at, at);
        let takes = match old {
            Look::General => true,
            Look::Percent | Look::Scientific | Look::Fraction => matches!(look, Look::Date | Look::KeptDate | Look::Time | Look::Currency),
            _ => false,
        };
        if takes {
            let area = (at.0, at.1, at.0, at.1);
            self.book.set_looks(self.at, area, look);
            match format {
                Some(format) => self.book.note_format(self.at, area, &format),
                None => drop(self.book.state().sheets[self.at].unsure.insert(at)),
            }
        }
    }

    /// `first` is the first of all the cells the value is given to.
    fn write(&self, range: &Range, first: Place, value: &Variant, how: Written) -> VbaResult<()> {
        let from = |at: Place| (!how.r1c1).then_some(at);
        let Variant::Array(array) = value else {
            // An empty text is one in a cell with the format Text, and nothing in any other.
            let is_large = (range.rows() * range.columns()) as u64 > MOST_CELLS;
            let nothing = matches!(value, Variant::Empty | Variant::Null) || (is_large && matches!(value, Variant::String(s) if s.is_empty()));
            // The references of a formula given to several cells are the first one's.
            return self.each(range, nothing, |at, _, _| self.write_cell(at, value, how, from(first), first));
        };
        // Rows and columns, and how to find an item; a list is a row.
        let (rows, columns) = match array.bounds.as_slice() {
            [(l, u)] => (1, (u - l + 1).max(0) as usize),
            [(rl, ru), (cl, cu)] => ((ru - rl + 1).max(0) as usize, (cu - cl + 1).max(0) as usize),
            _ => return Err(application_error()),
        };
        if rows * columns == 0 {
            return Err(application_error());
        }
        let missing = Variant::Error(2042);
        // The items of an array of texts aren't read as if typed, and those of dates and currencies are numbers.
        let is_text = matches!(array.element, VbaType::String);
        let how = Written { value2: how.value2 || matches!(array.element, VbaType::Date | VbaType::Currency), ..how };
        self.each(range, false, |at, row_at, column_at| {
            if self.book.is_covered(self.at, at) {
                return Ok(());
            }
            // One row or column fills them all; past the end of more there is #N/A.
            let (row, column) = (if rows == 1 { 0 } else { row_at }, if columns == 1 { 0 } else { column_at });
            let item = if row < rows && column < columns { array.items.get(row + column * rows) } else { None };
            let item = item.map_or_else(|| missing.clone(), Variant::default_value);
            if let (true, Variant::String(text)) = (is_text, &item) {
                if text.to_string_lossy().starts_with('\'') {
                    self.book.change_faces(self.at, (at.0, at.1, at.0, at.1), &faces::Change::Prefix);
                }
                return self.book.change(self.at, at, |look| Ok((given_text(text), look)));
            }
            // The references of one that is repeated are those of the first it is given to.
            let given = (if rows == 1 { at.0 - row_at as u32 } else { at.0 }, if columns == 1 { at.1 - column_at as u32 } else { at.1 });
            self.write_cell(at, &item, how, from(given), at)
        })
    }

    /// `ClearContents`, or with `formats` `Clear`.
    fn clear(&self, range: &Range, contents: bool, formats: bool) -> VbaResult<()> {
        if contents {
            moves::areas(range)?.into_iter().for_each(|area| self.book.drop_links(self.at, area));
        }
        self.each(range, true, |at, _, _| {
            let held = {
                let state = self.book.state();
                let cells = &state.sheets[self.at];
                if !contents && cells.formulas.contains(&at) {
                    // Only the look of a formula cell goes.
                    None
                } else {
                    Some(if contents { Variant::Empty } else { cells.values.get(&at).cloned().unwrap_or_default() })
                }
            };
            match held {
                Some(value) => self.book.change(self.at, at, |look| Ok((value, if formats { Look::General } else { look }))),
                None => {
                    let mut state = self.book.state();
                    state.sheets[self.at].looks.insert(at, Look::General);
                    drop(state);
                    self.book.changed();
                    Ok(())
                }
            }
        })?;
        if formats {
            self.book.state().restyled = true;
        }
        Ok(())
    }
}

/// `range.member(args)` for one of [`METHODS`] in a macro.
pub(crate) fn call(range: &Range, member: &str, args: Vec<Variant>, named: Vec<(&str, Variant)>) -> VbaResult<()> {
    let sheet = range.sheet.clone().ok_or_else(application_error)?;
    let live = sheet.live().filter(|live| !live.is_calculating()).ok_or_else(|| VbaError::new(crate::objects::NO_SUCH_MEMBER))?;
    if let Some(done) = live.call_on_each(range, member, &args, &named) {
        return done;
    }
    let range = crate::range::current(range)?;
    live.call(&range, member, args, named)
}

/// `range.GoalSeek` in a macro: whether it was found.
pub(crate) fn goal_seek(range: &Range, args: Vec<Variant>, named: Vec<(&str, Variant)>) -> VbaResult<bool> {
    let range = crate::range::current(range)?;
    let sheet = range.sheet.clone().ok_or_else(application_error)?;
    let live = sheet.live().filter(|live| !live.is_calculating()).ok_or_else(|| VbaError::new(crate::objects::NO_SUCH_MEMBER))?;
    live.goal_seek(&range, args, named)
}

/// `ws.Paste` in a macro.
pub(crate) fn paste(sheet: &dyn Sheet, args: Vec<Variant>, named: Vec<(&str, Variant)>) -> VbaResult<()> {
    let live = sheet.live().filter(|live| !live.is_calculating()).ok_or_else(|| VbaError::new(crate::objects::NO_SUCH_MEMBER))?;
    live.paste_sheet(args, named)
}

/// Whether `part` of cells is only how they look.
fn is_look(part: &str) -> bool {
    matches!(
        part,
        "interior" | "font" | "characters" | "fontcolor" | "borders" | "columnwidth" | "rowheight" | "horizontalalignment" | "verticalalignment" | "wraptext"
            | "indentlevel" | "orientation" | "shrinktofit" | "autofit" | "addindent" | "readingorder" | "formulahidden" | "borderaround" | "insertindent"
            | "numberformat" | "numberformatlocal" | "style"
    )
}

/// With which property values are given to cells.
#[derive(Clone, Copy, Default)]
struct Written {
    /// Not `Value`, which takes dates and currencies as such.
    value2: bool,
    r1c1: bool,
    /// `Formula2`.
    dynamic: bool,
}

/// Whether the plain formula of a cell surely has no `@` in `Formula2`.
pub(crate) fn has_no_at_sign(formula: &str, at: Place) -> bool {
    implicit::has_none(formulas::Parsed::read(&crate::cells::relative(formula, at.0, at.1)).pattern())
}

/// What a cell gets when a macro writes a value or formula to it.
const WRITTEN: &[&str] = &["value", "item", "value2", "formula", "formula2", "formulalocal", "formular1c1", "formula2r1c1", "formulaarray"];

/// What `Font` has of its colour.
const FONT_COLORS: &[&str] = &["color", "colorindex", "themecolor", "tintandshade"];

/// `range.member = value` in a macro, and `range.member` for a method. None when the Range isn't on
/// a sheet of a macro's workbook, or a cell's formula calls the function doing it.
pub(crate) fn assign(range: &Range, member: &str, value: &Variant) -> Option<VbaResult<()>> {
    let sheet = range.sheet.clone()?;
    let live = sheet.live().filter(|live| !live.is_calculating())?;
    if let Some(done) = live.assign_on_each(range, member, value) {
        return Some(done);
    }
    // `interior.color`: the part of the cells and what changes of it.
    let (part, property) = member.split_once('.').unwrap_or((member, member));
    let member = if part == "font" && FONT_COLORS.contains(&property) { "fontcolor" } else { part };
    let range = match crate::range::current(range) {
        Ok(range) => range,
        Err(e) => return Some(Err(e)),
    };
    let range = range.as_ref();
    // Before the types: `r.Value = Nothing` is this error too.
    if matches!(value, Variant::Object(Object::Nothing)) {
        return Some(Err(application_error()));
    }
    // Given without its `.Value`, one cell writes its `Value2`, and more write blanks.
    let given = match value {
        Variant::Object(Object::Range(from)) if from.rows() * from.columns() > 1 || !from.more.is_empty() => Ok(Variant::Empty),
        Variant::Object(Object::Range(_)) => crate::range::value2(value),
        value => VbaType::Variant.assign(value),
    };
    let value = &match given {
        Ok(value) => value,
        Err(e) => return Some(Err(e)),
    };
    let (first, unit) = (range.origin.unwrap_or((1, 1)), range.unit);
    // While a filter is on, only the cells that show are changed.
    let shows = !matches!(member, "select" | "activate" | "calculate" | "mergecells");
    let shown = match if shows { live.book.part_showing(live.at, range) } else { Ok(None) } {
        Ok(shown) => shown,
        Err(e) => return Some(Err(e)),
    };
    let range = shown.as_ref().unwrap_or(range);
    let each = |f: &dyn Fn(&Range) -> VbaResult<()>| range.areas().iter().try_for_each(f);
    let each_place = |f: &dyn Fn(Area) -> VbaResult<()>| moves::areas(range)?.into_iter().try_for_each(f);
    let is_of_columns = match unit {
        crate::variant::RangeUnit::Rows => false,
        crate::variant::RangeUnit::Columns => true,
        crate::variant::RangeUnit::Cells => range.rows() as i64 == MAX_ROWS,
    };
    if let Err(e) = live.check_change(range, member, is_of_columns) {
        // Excel raises the event of a value or formula it then refuses.
        let is_written = WRITTEN.contains(&member);
        return Some(Err(if is_written { moves::areas(range).map_or_else(|e| e, |areas| live.book.refused(&[(live.at, areas)], e)) } else { e }));
    }
    // Excel forgets the cells copied, except where only values, sizes or the selection change.
    let keeps_copied = matches!(
        member,
        "value" | "item" | "value2" | "formula" | "formula2" | "formulalocal" | "formular1c1" | "formula2r1c1" | "formulaarray" | "select" | "activate"
            | "calculate" | "columnwidth" | "rowheight" | "autofit" | "hidden" | "interior" | "fontcolor" | "formatconditions" | "validation" | "clearcomments" | "clearnotes"
    );
    if !keeps_copied {
        live.book.state().copied = None;
    }
    if matches!(member, "clearcontents" | "clear" | "clearformats") {
        if let Err(e) = moves::areas(range).and_then(|areas| live.book.check_merged(live.at, &areas)) {
            return Some(Err(e));
        }
    }
    // Excel changes an array as a whole only.
    if (WRITTEN.contains(&member) && member != "formulaarray") || matches!(member, "clearcontents" | "clear") {
        let areas = match moves::areas(range).and_then(|areas| live.book.check_arrays(live.at, &areas, None).map(|()| areas)) {
            Ok(areas) => areas,
            // It doesn't take a value for some of its cells, and says nothing.
            Err(e) if WRITTEN.contains(&member) && e == arrays::part_of_an_array() => return Some(Ok(())),
            Err(e) => return Some(Err(e)),
        };
        live.book.state().changing = areas.into_iter().map(|area| (live.at, area)).collect();
    }
    let done = match member {
        "value" | "item" | "value2" | "formula" | "formula2" | "formulalocal" | "formular1c1" | "formula2r1c1" => {
            each(&|area| live.write(area, first, value, Written { value2: member != "value" && member != "item", r1c1: member.ends_with("r1c1"), dynamic: member.starts_with("formula2") }))
        }
        "formulaarray" => {
            let written = live.write_array(range, value);
            live.book.state().changing.clear();
            // The cells of an array of values each have an event.
            return Some(written.and_then(|area| match value {
                Variant::Array(_) => arrays::cells_of(area).try_for_each(|at| live.book.raise(Event::Change, live.at, &[(at.0, at.1, at.0, at.1)])),
                _ => live.book.raise(Event::Change, live.at, &[area]),
            }));
        }
        "name" => names::name_range(range, value),
        "clearcontents" => each(&|area| live.clear(area, true, false)),
        "clear" => each(&|area| live.clear(area, true, true)).and_then(|()| live.cleared(range, true)).and_then(|()| {
            let areas = moves::areas(range)?;
            live.book.clear_notes(live.at, &areas);
            areas.iter().for_each(|area| live.book.change_faces(live.at, *area, &faces::Change::Clear));
            live.book.unmerge(live.at, &areas);
            live.book.forget_rules(live.at, &areas);
            Ok(())
        }),
        "clearcomments" | "clearnotes" => moves::areas(range).map(|areas| live.book.clear_notes(live.at, &areas)),
        "clearformats" => each(&|area| live.clear(area, false, true)).and_then(|()| live.cleared(range, false)).and_then(|()| {
            let areas = moves::areas(range)?;
            areas.iter().for_each(|area| live.book.change_faces(live.at, *area, &faces::Change::Clear));
            live.book.unmerge(live.at, &areas);
            Ok(())
        }),
        "locked" => live.set_locked(range, value),
        "outlinelevel" => live.set_outline_level(range, value),
        "showdetail" => live.show_detail(range, value),
        // How cells look doesn't change what is calculated.
        "interior" | "font" | "characters" | "fontcolor" | "borders" | "columnwidth" | "rowheight" | "hidden" | "horizontalalignment" | "verticalalignment"
        | "wraptext" | "indentlevel" | "orientation" | "shrinktofit" | "autofit"
        | "addindent" | "readingorder" | "formulahidden" | "borderaround" | "insertindent" | "formatconditions" | "validation" => {
            if member == "validation" {
                if let Err(e) = moves::areas(range).map(|areas| live.book.forget_rules(live.at, &areas)) {
                    return Some(Err(e));
                }
            }
            live.book.state().restyled = true;
            if let Err(e) = moves::areas(range).and_then(|areas| live.book.paint(live.at, &areas, (part, property), value)) {
                return Some(Err(e));
            }
            // A row without a height is hidden, and one given a height, or `AutoFit`, shows.
            let member = if member == "autofit" { if is_of_columns { "autofitcolumns" } else { "autofitrows" } } else { member };
            let hidden = match member {
                "hidden" => crate::convert::c_bool(value).map(Some),
                "rowheight" | "columnwidth" => crate::convert::c_dbl(value).map(|size| Some(size == 0.0)),
                "autofitcolumns" | "autofitrows" => Ok(Some(false)),
                _ => Ok(None),
            };
            let width = match member {
                "columnwidth" => crate::convert::c_dbl(value).ok(),
                // Wide enough for what is in it.
                "autofitcolumns" => Some(255.0),
                _ => None,
            };
            if let (Some(width), Ok(areas)) = (width, moves::areas(range)) {
                live.book.state().sheets[live.at].widths.extend(areas.into_iter().map(|area| (area, width)));
            }
            hidden.and_then(|hidden| hidden.map_or(Ok(()), |hidden| moves::areas(range).and_then(|areas| live.hide(&areas, member, hidden))))
        }
        "calculate" => moves::areas(range).and_then(|areas| {
            live.book.check_arrays(live.at, &areas, None).map_err(|_| moves::failed("Calculate method of Range class failed"))?;
            live.book.calculate_part(live.at, Some(&areas))
        }),
        "mergecells" => match crate::convert::c_bool(value) {
            Ok(true) => each_place(&|area| live.book.merge(live.at, area, false)),
            Ok(false) => moves::areas(range).map(|areas| live.book.unmerge(live.at, &areas)),
            Err(e) => Err(e),
        },
        "style" => {
            let style = match crate::convert::c_str(value) {
                Ok(style) => style.to_string_lossy(),
                Err(e) => return Some(Err(e)),
            };
            live.book.state().restyled = true;
            let is_normal = style.eq_ignore_ascii_case("normal");
            let change = match Look::of_style(&style) {
                _ if is_normal => Some(faces::Change::Clear),
                // `Percent` and its like have a number format only.
                Some(Some(_)) => None,
                _ => Some(faces::Change::Forget(faces::ALL)),
            };
            if let (Some(change), Ok(areas)) = (change, moves::areas(range)) {
                areas.into_iter().for_each(|area| live.book.change_faces(live.at, area, &change));
            }
            if is_normal {
                if let Err(e) = live.cleared(range, false) {
                    return Some(Err(e));
                }
            }
            match Look::of_style(&style) {
                Some(Some(look)) => each_place(&|area| {
                    live.book.set_looks(live.at, area, look);
                    Ok(())
                }),
                Some(None) => Ok(()),
                None => Err(VbaError::with_description(1004, format!("Codcel doesn't know the number format of the style {style}"))),
            }
        }
        // Only cells of the active sheet can be selected.
        "select" | "activate" if live.book.state().active != live.at => {
            let method = if member == "select" { "Select" } else { "Activate" };
            Err(VbaError::with_description(1004, format!("{method} method of Range class failed")))
        }
        "select" => moves::areas(range).and_then(|areas| live.select(areas)),
        "activate" => moves::areas(range).and_then(|areas| live.activate(areas)),
        "numberformat" | "numberformatlocal" => {
            let format = match crate::convert::c_str(value) {
                Ok(format) => format.to_string_lossy(),
                Err(e) => return Some(Err(e)),
            };
            each_place(&|area| {
                live.book.set_looks(live.at, area, Look::of(&format));
                live.book.note_format(live.at, area, &format);
                Ok(())
            })
        }
        _ => Err(VbaError::with_description(1004, format!("Codcel can't change a Range's {member}"))),
    };
    live.book.state().changing.clear();
    let changes = WRITTEN.contains(&member) || matches!(member, "clearcontents" | "clear" | "clearformats");
    Some(match done {
        Ok(()) if changes => moves::areas(range).and_then(|areas| {
            let is_list = WRITTEN.contains(&member) && matches!(value, Variant::Array(_) | Variant::Object(_));
            live.book.tables_follow(live.at, &areas, if is_list { tables::By::Listing } else { tables::By::Typing })?;
            live.book.raise(Event::Change, live.at, &areas)
        }),
        done => done,
    })
}

/// An error for a macro's sheet whose cells aren't known.
pub(crate) fn check_open(sheet: &dyn Sheet) -> VbaResult<()> {
    sheet.live().map_or(Ok(()), |live| live.book.open(live.at))
}

/// `r.CurrentRegion` in a macro: the cells around the Range's first one, as far as blank rows
/// and columns.
pub(crate) fn current_region(sheet: &dyn Sheet, (row, column): Place) -> Area {
    let (mut top, mut left, mut bottom, mut right) = (row, column, row, column);
    let (last_row, last_column) = sheet.extent().unwrap_or((MAX_ROWS as u32, MAX_COLUMNS as u32));
    let used = |rows: std::ops::RangeInclusive<u32>, columns: std::ops::RangeInclusive<u32>| {
        let columns = *columns.start()..=(*columns.end()).min(last_column);
        (*rows.start()..=(*rows.end()).min(last_row)).any(|r| columns.clone().any(|c| !sheet.is_blank(r, c)))
    };
    loop {
        let was = (top, left, bottom, right);
        let around = |a: u32, b: u32, most: i64| a.saturating_sub(1).max(1)..=(b + 1).min(most as u32);
        if top > 1 && used(top - 1..=top - 1, around(left, right, MAX_COLUMNS)) {
            top -= 1;
        }
        if used(bottom + 1..=bottom + 1, around(left, right, MAX_COLUMNS)) {
            bottom += 1;
        }
        if left > 1 && used(around(top, bottom, MAX_ROWS), left - 1..=left - 1) {
            left -= 1;
        }
        if used(around(top, bottom, MAX_ROWS), right + 1..=right + 1) {
            right += 1;
        }
        if was == (top, left, bottom, right) {
            return was;
        }
    }
}

/// `at` without the little that a serial is off: 14:30 is read from its serial as 14:29:59.999999.
fn whole<T: Copy + SubsecRound + Timelike + std::ops::Sub<Output = chrono::TimeDelta>>(at: T) -> T {
    let rounded = at.round_subsecs(3);
    if (rounded - at).num_microseconds().is_some_and(|off| off.abs() <= 1) { rounded } else { at }
}

/// A date's serial as the calculations have it: before 1 a time of day (also a rate in a cell that
/// was left with a date's format), and a number where a date or time wouldn't hold all of it.
fn date_value(serial: f64) -> Value {
    let value = if (0.0..1.0).contains(&serial) {
        excel_to_time(serial).map(|at| Value::Time(whole(at)))
    } else {
        excel_to_date_time(serial, DateSemantics::EXCEL_1900).map(|at| Value::ChronoDateTime(whole(at)))
    };
    // They hold microseconds.
    let holds = |value: &Value| matches!(from_value(value), Variant::Date(held) if (held - serial).abs() < 2e-11);
    value.ok().filter(holds).unwrap_or(Value::F64(serial))
}

/// The kind of a [`ChangedCell`] with a formula.
const FORMULA: &str = "formula";
/// The kind of one with a dynamic array formula, with all the cells it fills.
const FORMULA2: &str = "formula2";
/// The kind of one with the cells a name refers to now.
const NAME: &str = "name";
/// The kind of one with the cells of a table that has other rows now.
const TABLE: &str = "table";
/// After the name of a table: its row of totals, which it has or hasn't got now.
const TOTALS: &str = "[#Totals]";
/// The kind of one that is a sheet, of which there is one for each when a macro has changed the sheets.
const SHEET: &str = "sheet";

/// A cell a macro changed.
#[derive(Debug, Clone, PartialEq, Eq, Default)]
pub struct ChangedCell {
    pub sheet: String,
    /// `B2`.
    pub address: String,
    /// `number`, `text`, `boolean`, `date`, `time`, `currency`, `error` or `empty`; `formula` for
    /// the text of a formula the macro wrote, with the cell's value in the next one. `name` for a name
    /// of the workbook that refers to the cells `address` now, because the macro moved them, and `table`
    /// for a table that has these cells now. When the macro has added, renamed, moved or deleted sheets, the
    /// first ones are of the kind `sheet`: every sheet there is now, in order, without an address. The value is
    /// the name it had in the workbook, empty for a new one.
    pub kind: String,
    /// The value as text: `12.5`, `TRUE`, `2024-03-05`, `2024-03-05T18:30:00`, `18:30:00`, `#N/A`;
    /// `=A2*B2` for a formula.
    pub value: String,
}

/// A date with a time, and a time of day, written and read. Seconds have decimals only if needed.
const TIMED: &str = "%Y-%m-%dT%H:%M:%S%.f";
const TIME: &str = "%H:%M:%S%.f";

impl ChangedCell {
    fn of(sheet: &str, (row, column): Place, value: &Variant) -> ChangedCell {
        let (kind, value) = match value {
            Variant::Empty => ("empty", String::new()),
            Variant::Boolean(b) => ("boolean", if *b { "TRUE" } else { "FALSE" }.to_string()),
            Variant::Error(n) => ("error", excel_error(*n).display().to_string()),
            Variant::String(s) => ("text", s.to_string_lossy()),
            Variant::Date(serial) => match date_value(*serial) {
                Value::Time(at) => ("time", at.format(TIME).to_string()),
                Value::ChronoDateTime(at) if serial.fract() == 0.0 => ("date", at.format("%Y-%m-%d").to_string()),
                Value::ChronoDateTime(at) => ("date", at.format(TIMED).to_string()),
                _ => ("number", serial.to_string()),
            },
            Variant::Currency(c) => ("currency", c.to_f64().to_string()),
            other => ("number", crate::convert::c_dbl(other).unwrap_or_default().to_string()),
        };
        ChangedCell { sheet: sheet.to_string(), address: format!("{}{row}", column_letters(column)), kind: kind.to_string(), value }
    }

    /// An amount of money with every digit of the cell's number, of which VBA shows four.
    fn exactly(mut self, value: &Variant) -> ChangedCell {
        if let ("currency", Variant::Double(n)) = (self.kind.as_str(), value) {
            self.value = n.to_string();
        }
        self
    }

    fn variant(&self) -> Option<Variant> {
        let number = || self.value.parse::<f64>().ok().filter(|n| n.is_finite());
        Some(match self.kind.as_str() {
            "empty" => Variant::Empty,
            "text" => Variant::from(self.value.as_str()),
            "number" => Variant::Double(number()?),
            "currency" => Variant::Currency(crate::variant::Currency::from_f64(number()?).ok()?),
            "boolean" => Variant::Boolean(self.value.parse::<bool>().ok().or_else(|| self.value.to_lowercase().parse().ok())?),
            "date" => {
                let whole = if self.value.contains('T') { self.value.clone() } else { format!("{}T00:00:00", self.value) };
                let at = chrono::NaiveDateTime::parse_from_str(&whole, TIMED).ok()?.and_utc();
                match from_value(&Value::ChronoDateTime(at)) {
                    date @ Variant::Date(_) => date,
                    _ => return None,
                }
            }
            "time" => match from_value(&Value::Time(chrono::NaiveTime::parse_from_str(&self.value, TIME).ok()?)) {
                time @ Variant::Date(_) => time,
                _ => return None,
            },
            "error" => {
                let known = [ExcelError::Null, ExcelError::Div0, ExcelError::Value, ExcelError::Ref, ExcelError::Name, ExcelError::Num, ExcelError::Na, ExcelError::Spill, ExcelError::Calc];
                Variant::Error(known.into_iter().find(|e| e.display() == self.value).map(error_number)?)
            }
            _ => return None,
        })
    }
}

/// What a macro did.
#[derive(Debug, Clone, PartialEq, Eq, Default)]
pub struct Outcome {
    /// Also those changed before an error.
    pub changed_cells: Vec<ChangedCell>,
    /// The texts of its `MsgBox`es.
    pub messages: Vec<String>,
    /// The text files it wrote, changed or deleted.
    pub files: Vec<TextFile>,
    /// The addresses it followed with `FollowHyperlink`. None was opened.
    pub links: Vec<String>,
    /// `Err.Number` and `Err.Description` of the error that stopped it; 0 and no text for none.
    pub error_number: i32,
    pub error_text: String,
}

/// Runs a macro on `book`. `active` is the active sheet, and `handlers` the workbook's event
/// procedures, which what the macro does sets off.
pub fn run(
    book: &LiveWorkbook, active: &str, mut settings: Settings, handlers: &'static [Handler],
    macro_: impl FnOnce(&Settings) -> VbaResult<()>,
) -> Outcome {
    settings.workbook.sheets = book.sheets();
    settings.workbook.evaluated = book.evaluated();
    book.activate(active);
    settings.workbook.active = book.active();
    settings.workbook.caller = None;
    book.state().handlers = handlers;
    let limit = book.state().time_limit;
    let ((result, late), messages) = crate::messages::gather(|| time_limit::within(limit, || macro_(&settings)));
    // What is read now is calculated from the cells as the macro left them.
    book.calculate_always();
    book.calculate_new();
    let result = book.state().stopped.take().or(late).map_or(result, Err);
    let (error_number, error_text) = result.map_or_else(|e| (e.number, e.description), |()| (0, String::new()));
    Outcome { changed_cells: book.changes(), messages, files: book.changed_files(), links: book.links(), error_number, error_text }
}

/// The stack of the thread a macro runs on: a formula cell can need a long chain of others, and
/// call functions that read more. Only the part used takes memory.
const STACK: usize = 256 * 1024 * 1024;

/// Runs a whole macro, `work`, on a thread of its own, and waits for it.
pub fn run_apart<T: Send>(work: impl FnOnce() -> T + Send) -> std::io::Result<T> {
    std::thread::scope(|scope| {
        let thread = std::thread::Builder::new().name("codcel-macro".to_string()).stack_size(STACK).spawn_scoped(scope, work)?;
        thread.join().map_or_else(|panic| std::panic::resume_unwind(panic), Ok)
    })
}

/// Runs `future` to its end on this thread.
fn wait<T>(mut future: Pin<Box<dyn Future<Output = T> + Send + '_>>) -> T {
    struct Thread(std::thread::Thread);
    impl Wake for Thread {
        fn wake(self: Arc<Self>) {
            self.0.unpark();
        }
    }
    let waker = Waker::from(Arc::new(Thread(std::thread::current())));
    let mut context = Context::from_waker(&waker);
    loop {
        match future.as_mut().poll(&mut context) {
            Poll::Ready(value) => return value,
            Poll::Pending => std::thread::park(),
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use codcel_calculation_engine::value_format::ValueFormat;

    /// Data: A1 = 2, B1 = A1 * 10 as a list of two, C1 in a circular reference, D1:D9 a table's,
    /// E10 and below missed by a formula. Lookup is a table's sheet.
    fn book() -> Arc<LiveWorkbook> {
        const LAST: u32 = MAX_ROWS as u32;
        const DATA: &[(u32, u32, SheetCell)] = &[
            (1, 1, SheetCell::Number(2.0)),
            (1, 2, SheetCell::Formula(&SheetCell::Number(20.0))),
            (1, 3, SheetCell::Unreadable),
            (1, 4, SheetCell::Table(&SheetCell::Number(4.0))),
            (2, 4, SheetCell::Table(&SheetCell::Blank)),
        ];
        let sheets = vec![
            SavedSheet {
                name: "Data",
                cells: DATA,
                live: &[(1, 1, LAST, 3), (1, 5, LAST, 6)],
                missed: &[(10, 5, LAST, 5)],
                ..Default::default()
            },
            SavedSheet { name: "Lookup", closed: "a table's sheet", ..Default::default() },
            SavedSheet { name: "Evaluate: Data", ..Default::default() },
        ];
        LiveWorkbook::new(
            sheets,
            Vec::new(),
            CellFacts::default(),
            Input::new("Test", ValueFormat::default()),
            Box::new(|input, sheet, _, _| {
                let value = input.live_cell(sheet, 1, 1).map(|value| match value {
                    Value::F64(n) => Value::VecValue(vec![Value::F64(n * 10.0), Value::F64(n)]),
                    other => other,
                });
                Box::pin(std::future::ready(value))
            }),
        )
    }

    fn write(book: &LiveWorkbook, address: &str, value: &str) -> Result<(), String> {
        let change = ChangedCell { sheet: "Data".into(), address: address.into(), kind: "number".into(), value: value.into() };
        book.apply(&[change])
    }

    fn change(book: &LiveWorkbook, address: &str, kind: &str, value: &str) {
        let change = ChangedCell { sheet: "Data".into(), address: address.into(), kind: kind.into(), value: value.into() };
        book.apply(&[change]).unwrap();
    }

    /// The files a macro changed, run with `given`.
    fn with_text_files(given: &[TextFile], macro_: impl FnOnce() -> VbaResult<()> + Send) -> Outcome {
        let book = book();
        book.give_files(given).unwrap();
        run(&book, "Data", Settings::default(), &[], |settings| crate::settings::enter(settings, macro_))
    }

    fn text_file(path: &str, kind: &str, text: &str) -> TextFile {
        TextFile { path: path.to_string(), kind: kind.to_string(), text: text.to_string() }
    }

    fn on_files(name: &str, args: &[&str]) -> VbaResult<Variant> {
        file(name, &args.iter().map(|arg| Variant::from(*arg)).collect::<Vec<_>>())
    }

    #[test]
    fn a_macros_files_never_touch_the_disk() {
        // Files that are there on this computer, by their full paths.
        let folder = std::env::temp_dir().join(format!("codcel-vba-engine-{}", std::process::id()));
        std::fs::create_dir_all(&folder).unwrap();
        let (there, new) = (folder.join("there.txt"), folder.join("new.txt"));
        std::fs::write(&there, "saved").unwrap();
        let (there_path, new_path) = (there.to_string_lossy().into_owned(), new.to_string_lossy().into_owned());
        let outcome = with_text_files(&[], || {
            assert_eq!(on_files("open", &[&there_path, "input", "1"]).unwrap_err().number, 53);
            assert_eq!(on_files("dir", &[&there_path])?, Variant::from(""));
            assert_eq!(on_files("kill", &[&there_path]).unwrap_err().number, 53);
            on_files("open", &[&there_path, "output", "1"])?;
            on_files("print", &["1", "value", "changed"])?;
            on_files("open", &[&new_path, "output", "2"])?;
            on_files("mkdir", &["made"])?;
            on_files("reset", &[])?;
            Ok(())
        });
        let (kept, made) = (std::fs::read_to_string(&there).unwrap(), new.exists());
        std::fs::remove_dir_all(&folder).unwrap();
        assert_eq!((outcome.error_number, outcome.files.len()), (0, 2), "{outcome:?}");
        assert_eq!((kept.as_str(), made), ("saved", false));
    }

    #[test]
    fn links_are_given_and_not_opened() {
        let text = |text: &str| Variant::from(text);
        let outcome = with_text_files(&[], || {
            follow_hyperlink(vec![text("https://example.com/a")], vec![("newwindow", Variant::Boolean(true))])?;
            follow_hyperlink(vec![text("manual.pdf"), text("page=2")], vec![])?;
            assert_eq!(follow_hyperlink(vec![text("")], vec![]).unwrap_err().number, 5);
            follow_hyperlink(vec![text("https://example.com"), Variant::Missing, Variant::Missing, Variant::Missing, text("q=1")], vec![])
        });
        assert_eq!(outcome.links, ["https://example.com/a", "manual.pdf#page=2"]);
        assert!(outcome.error_text.contains("ExtraInfo"), "{outcome:?}");
    }

    #[test]
    fn environ_never_reads_this_computer() {
        assert!(std::env::var("PATH").is_ok());
        let of = |given: &[(&str, &str)], name: Variant| {
            let book = book();
            let given: Vec<(String, String)> = given.iter().map(|(name, value)| (name.to_string(), value.to_string())).collect();
            book.give_environment(&given).unwrap();
            let mut got = None;
            // `On Error Resume Next` doesn't hide that there is none.
            let outcome = run(&book, "Data", Settings::default(), &[], |settings| {
                crate::settings::enter(settings, || {
                    got = environ(&name).ok();
                    Ok(())
                })
            });
            (got, outcome.error_number, outcome.error_text)
        };
        let (got, number, text) = of(&[("USERNAME", "someone")], "Path".into());
        assert!(got.is_none() && number == 1004 && text.contains("Path"), "{text}");
        assert_eq!(of(&[("UserName", "someone")], " username ".into()).0, Some("someone".into()));
        assert_eq!(of(&[("TEMP", "")], "temp".into()).0, Some("".into()));
        assert_eq!(of(&[("A", "1"), ("a", "2")], "A".into()).0, Some("2".into()));
        assert_eq!(of(&[], Variant::Long(1)).1, 1004);
        for wrong in ["", " ", "A=B"] {
            assert!(book().give_environment(&[(wrong.to_string(), String::new())]).is_err(), "{wrong}");
        }
        // Outside a macro there is no request.
        assert_eq!(environ(&"PATH".into()).unwrap_err().number, 1004);
    }

    #[test]
    fn the_folder_is_never_made_up() {
        let outcome = with_text_files(&[], || {
            // `On Error Resume Next` doesn't hide it.
            let _ = workbook_path();
            Ok(())
        });
        assert!(outcome.error_number == 1004 && outcome.error_text.contains("workbook_folder"), "{outcome:?}");
        for wrong in ["Reports", "\\Reports", "https://example.com/Reports", "C:\\Rep*"] {
            assert!(book().give_folder(Some(wrong)).is_err(), "{wrong}");
        }
        for (right, clean) in [("C:\\", "C:"), ("c:/Reports/2026/", "c:\\Reports\\2026"), ("\\\\server\\share\\Reports", "\\\\server\\share\\Reports")] {
            let book = book();
            book.give_folder(Some(right)).unwrap();
            assert_eq!(book.state().files.folder.as_deref(), Some(clean));
            book.give_files(&[text_file(&format!("{}\\in.txt", clean.to_uppercase()), "text", "x")]).unwrap();
            book.give_files(&[text_file("IN.txt", "deleted", "")]).unwrap();
            assert!(book.changed_files().is_empty());
        }
        assert!(book().give_folder(Some(" ")).is_ok());
    }

    #[test]
    fn files_go_on_from_one_macro_to_the_next() {
        let given = [text_file("a.txt", "text", "one\r\n"), text_file("b.txt", "text", "two")];
        let first = with_text_files(&given, || {
            on_files("open", &["\\A.TXT", "append", "1"])?;
            on_files("print", &["1", "value", "more", "end", ""])?;
            on_files("close", &[])?;
            on_files("kill", &["b.txt"]).map(|_| ())
        });
        assert_eq!(first.files, [text_file("a.txt", "text", "one\r\nmore\r\n"), text_file("b.txt", "deleted", "")]);
        // What the first changed comes after what it was given.
        let next = with_text_files(&[&given[..], &first.files].concat(), || {
            on_files("open", &["a.txt", "input", "1"])?;
            assert_eq!(on_files("line input", &["1"])?, Variant::from("one"));
            assert_eq!(on_files("line input", &["1"])?, Variant::from("more"));
            on_files("open", &["b.txt", "input", "2"]).map(|_| ())
        });
        assert_eq!((next.error_number, next.files.len()), (53, 0));
    }

    #[test]
    fn a_file_can_only_be_so_long() {
        let outcome = with_text_files(&[], || {
            on_files("open", &["a.txt", "output", "1"])?;
            on_files("print", &["1", "spc", "2000000000"]).map(|_| ())
        });
        assert_eq!(outcome.error_number, 61);
        assert!(book().give_files(&[text_file("a.txt", "binary", "")]).is_err());
    }

    fn by_first_column(area: Area) -> sorting::SortKey {
        sorting::SortKey { sheet: 0, area, descending: false, text_as_numbers: false, custom: Vec::new(), by: None }
    }

    #[test]
    fn a_sort_guesses_headings_only_where_the_values_show_them() {
        let book = book();
        for (address, value) in [("E1", "Pear"), ("E2", "Fig"), ("E3", "Apple")] {
            change(&book, address, "text", value);
        }
        let area = (1, 5, 3, 5);
        // Excel looks at the formats of a table that is all text.
        let error = book.sort(0, area, &[by_first_column(area)], &sorting::Sorting::default()).unwrap_err();
        assert!(error.description.contains("give Header as xlYes or xlNo"), "{}", error.description);
        assert_eq!(book.read(0, (1, 5)).unwrap(), Variant::from("Pear"));
        // Text over a number is a heading.
        change(&book, "E2", "number", "5");
        change(&book, "E3", "number", "4");
        assert_eq!(book.sort(0, area, &[by_first_column(area)], &sorting::Sorting::default()).unwrap(), (2, 5, 3, 5));
        let sorted: Vec<Variant> = (1..=3).map(|row| book.read(0, (row, 5)).unwrap()).collect();
        assert_eq!(sorted, [Variant::from("Pear"), Variant::Double(4.0), Variant::Double(5.0)]);
    }

    /// Writes `value` to E1 of Data as a macro does.
    fn assigns(book: &LiveWorkbook, value: f64) -> VbaResult<()> {
        let cell = select::range_of(&book.sheet("Data").unwrap(), &[(1, 5, 1, 5)])?;
        let Variant::Object(Object::Range(cell)) = &cell else { unreachable!() };
        assign(cell, "value", &Variant::Double(value)).unwrap()
    }

    #[test]
    fn a_handlers_error_stops_the_macro_whatever_its_on_error() {
        static HANDLERS: &[Handler] =
            &[Handler { sheet: "Data", event: "change", run: |_| Err(VbaError::with_description(1234, "no")) }];
        let book = book();
        let outcome = run(&book, "Data", Settings::default(), HANDLERS, |settings| {
            crate::settings::enter(settings, || {
                let error = assigns(&book, 5.0).unwrap_err();
                assert!(error.is_pending());
                Err(error)
            })
        });
        assert_eq!((outcome.error_number, outcome.error_text.as_str()), (1234, "no"));
        // The change itself stays.
        assert_eq!(outcome.changed_cells.len(), 1);
    }

    /// Runs `macro_` on `book()` with `limit`.
    fn timed(limit: u64, macro_: impl FnOnce(&LiveWorkbook) -> VbaResult<Variant>) -> Outcome {
        let book = book();
        book.limit_time(Some(std::time::Duration::from_millis(limit)));
        run(&book, "Data", Settings::default(), &[], |settings| {
            crate::control::run_unshared_macro(|| crate::settings::enter(settings, || macro_(&book)))
        })
    }

    #[test]
    fn a_macro_that_never_ends_is_stopped_whatever_its_on_error() {
        let outcome = timed(20, |book| {
            assigns(book, 5.0)?;
            loop {
                // On Error Resume Next goes on after any other error.
                match check_time() {
                    Err(e) if e.is_pending() => return Err(e),
                    _ => {}
                }
            }
        });
        assert_eq!(outcome.error_number, 1004);
        assert!(outcome.error_text.contains("longer than 0.02 seconds"), "{}", outcome.error_text);
        // What it did before stays, and the next macro has its own time.
        assert_eq!(outcome.changed_cells.len(), 1);
        assert_eq!(timed(60_000, |_| check_time().map(|()| Variant::Empty)).error_number, 0);
        assert!(check_time().is_ok());
    }

    #[test]
    fn the_time_spent_waiting_for_another_macro_does_not_count() {
        let (locked, is_locked) = std::sync::mpsc::channel();
        std::thread::scope(|scope| {
            scope.spawn(move || {
                crate::control::exclusive(|| {
                    locked.send(()).unwrap();
                    std::thread::sleep(std::time::Duration::from_millis(1200));
                })
            });
            is_locked.recv().unwrap();
            let book = book();
            book.limit_time(Some(std::time::Duration::from_secs(1)));
            let outcome = run(&book, "Data", Settings::default(), &[], |settings| {
                crate::control::run_macro(|| crate::settings::enter(settings, || check_time().map(|()| Variant::Empty)))
            });
            assert_eq!(outcome.error_number, 0);
        });
    }

    #[test]
    fn a_macro_without_shared_variables_does_not_wait() {
        crate::control::exclusive(|| {
            let other = std::thread::scope(|scope| scope.spawn(|| timed(60_000, |_| Ok(Variant::Empty)).error_number).join());
            assert_eq!(other.unwrap(), 0);
        });
    }

    #[test]
    fn a_handler_that_sets_itself_off_for_ever_is_out_of_stack() {
        static HANDLERS: &[Handler] = &[Handler {
            sheet: "",
            event: "sheetchange",
            run: |given| {
                let [Variant::Object(Object::Worksheet(sheet)), Variant::Object(Object::Range(target))] = &given[..] else { panic!() };
                assert_eq!(sheet.sheet.name(), "Data");
                assign(target, "value", &Variant::Double(1.0)).unwrap().map(|()| Variant::Empty)
            },
        }];
        let book = book();
        // On the thread a macro has: the depth is more than the stack of a test holds.
        let outcome = run_apart(|| run(&book, "Data", Settings::default(), HANDLERS, |settings| crate::settings::enter(settings, || assigns(&book, 5.0))));
        assert_eq!(outcome.unwrap().error_number, crate::error::OUT_OF_STACK);
    }

    #[test]
    fn a_macro_that_leaves_the_calculation_manual_gives_calculated_outputs() {
        let book = book();
        let outcome = run(&book, "Data", Settings::default(), &[], |settings| {
            crate::settings::enter(settings, || {
                set_calculation(&Variant::Long(-4135))?;
                book.change(0, (1, 1), |look| Ok((Variant::Double(7.0), look)))?;
                assert_eq!(book.read(0, (1, 2))?, Variant::Double(20.0));
                // A function the old value is calculated with sees the cells as they were.
                let last = book.shown((0, (1, 2)));
                assert!(last.is_ok());
                assert_eq!(calculation()?, Variant::Long(-4135));
                book.calculate_part(0, Some(&[(1, 2, 1, 2)]))?;
                assert_eq!(book.read(0, (1, 2))?, Variant::Double(70.0));
                book.change(0, (1, 1), |look| Ok((Variant::Double(8.0), look)))
            })
        });
        assert_eq!(outcome.error_number, 0);
        assert_eq!(book.read(0, (1, 2)).unwrap(), Variant::Double(80.0));
    }

    #[test]
    fn a_formula_is_not_moved_to_a_cell_that_was_not_saved_with_it() {
        let book = book();
        change(&book, "B2", "number", "1");
        let area = (1, 2, 2, 2);
        let how = sorting::Sorting { header: 2, ..Default::default() };
        assert!(book.sort(0, area, &[by_first_column(area)], &how).is_err());
        // Nothing was changed.
        assert_eq!(book.read(0, (1, 2)).unwrap(), Variant::Double(20.0));
        assert_eq!(book.read(0, (2, 2)).unwrap(), Variant::Double(1.0));
    }

    #[test]
    fn copy_mode_ends_without_error_outside_a_macro() {
        assert!(end_copy_mode().is_ok());
    }

    #[test]
    fn an_output_has_every_value_of_its_formula_as_the_cells_are_now() {
        let book = book();
        assert_eq!(book.output("Data", 1, 2), Value::VecValue(vec![Value::F64(20.0), Value::F64(2.0)]));
        assert_eq!(book.read(0, (1, 2)).unwrap(), Variant::Double(20.0));
        write(&book, "A1", "3").unwrap();
        assert_eq!(book.output("Data", 1, 2), Value::VecValue(vec![Value::F64(30.0), Value::F64(3.0)]));
        // Its formula is gone.
        write(&book, "B1", "7").unwrap();
        assert_eq!(book.output("Data", 1, 2), Value::F64(7.0));
        assert_eq!(book.output("Data", 1, 3), Value::Error(ExcelError::Value));
    }

    #[test]
    fn dates_and_times_keep_all_of_their_serial() {
        for (serial, kind, text) in [
            (45_306.0, "date", "2024-01-15"),
            (45_306.75, "date", "2024-01-15T18:00:00"),
            (45_306.0 + 1.5 / 86_400.0, "date", "2024-01-15T00:00:01.500"),
            (45_356.0 + 14.5 / 24.0, "date", "2024-03-05T14:30:00"),
            (0.75, "time", "18:00:00"),
            (0.999_999_999_99, "time", "23:59:59.999999"),
            // 29 February 1900, which only Excel has.
            (60.0, "number", "60"),
            (0.0, "time", "00:00:00"),
            (-2.5, "number", "-2.5"),
        ] {
            let cell = ChangedCell::of("Data", (1, 1), &Variant::Date(serial));
            assert_eq!((cell.kind.as_str(), cell.value.as_str()), (kind, text), "{serial}");
            let number = |value: Variant| crate::convert::c_dbl(&value).unwrap();
            assert!((number(cell.variant().unwrap()) - serial).abs() < 2e-11, "{serial}");
            assert!((number(from_value(&date_value(serial))) - serial).abs() < 2e-11, "{serial}");
        }
        // A rate in a cell with a date's format.
        let rate = date_value(0.0725).f64(&ValueFormat::default()).unwrap();
        assert!((rate - 0.0725).abs() < 1e-10, "{rate}");
    }

    #[test]
    fn an_array_of_one_value_is_that_value() {
        let text = || Value::String("a".into());
        assert_eq!(plain(Value::AreaValue(vec![vec![Value::OptionString(Some("a".into()))]])), text());
        assert_eq!(plain(Value::VecValue(vec![Value::I32(3)])), Value::I32(3));
        assert_eq!(plain(Value::OptionF64(None)), Value::None);
        let two = Value::AreaValue(vec![vec![text()], vec![text()]]);
        assert_eq!(plain(two.clone()), two);
    }

    #[test]
    fn cells_whose_values_are_not_known_are_refused() {
        let book = book();
        for column in [3, 4] {
            assert_eq!(book.read(0, (1, column)).unwrap_err().number, 1004);
        }
        assert_eq!(book.read(0, (2, 4)).unwrap_err().number, 1004);
        for address in ["C1", "D1", "D2", "D5", "E10"] {
            assert!(write(&book, address, "1").is_err(), "{address}");
        }
        write(&book, "E9", "1").unwrap();
        let lookup = ChangedCell { sheet: "Lookup".into(), address: "A1".into(), kind: "number".into(), value: "1".into() };
        assert!(book.apply(&[lookup]).unwrap_err().contains("a table's sheet"));
        assert!(book.read(1, (1, 1)).is_err());
        // Nor do they pass for blank, which `.Value` and `End` ask first.
        let sheet = book.sheet("Lookup").unwrap();
        assert!(!sheet.is_blank(1, 1) && sheet.used_range().is_none());
        let first = crate::range::cells(&Variant::Object(Object::Worksheet(crate::variant::Worksheet { sheet })), &Variant::Integer(1), &Variant::Integer(1)).unwrap();
        for result in [crate::range::value(&first), crate::range::end(&first, &Variant::Integer(-4121)), crate::range::current_region(&first)] {
            assert_eq!(result.unwrap_err().number, 1004);
        }
    }

    #[test]
    fn the_sheets_of_evaluated_formulas_are_not_the_workbooks() {
        let book = book();
        let names: Vec<String> = book.sheets().iter().map(|s| s.name().to_string()).collect();
        assert_eq!(names, ["Data", "Lookup"]);
        assert!(sheet_of(&book.input(), "Evaluate: Data").is_ok());
    }
}
