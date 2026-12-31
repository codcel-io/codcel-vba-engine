//! Where converted code meets the calculation engine: cell values in,
//! the function's result out.
//!
//! A formula `=MyFunc(A1, B1:C2)` calls the converted function with engine
//! `Value`s. Each becomes a [`Variant`] (a range becomes a Range object), and
//! the function's `VbaResult<Variant>` becomes the `Value` the cell shows.

use crate::convert::VbaType;
use crate::error::{VbaError, VbaResult, OVERFLOW, PENDING};
use crate::variant::{Array, LeftOut, Object, Range, Sheet, Variant};
use std::collections::{BTreeSet, HashMap};
use std::sync::{Arc, Mutex};
use codcel_calculation_engine::date_system::DateSemantics;
use codcel_calculation_engine::date_time_base::{date_time_to_excel, time_to_excel};
use codcel_calculation_engine::excel_error::ExcelError;
use codcel_calculation_engine::value::Value;

/// The `xlErr…` number of an Excel error (`xlErrNA` is 2042).
pub fn error_number(error: ExcelError) -> i32 {
    match error {
        ExcelError::Null => 2000,
        ExcelError::Div0 => 2007,
        ExcelError::Value => 2015,
        ExcelError::Ref => 2023,
        ExcelError::Name => 2029,
        ExcelError::Num => 2036,
        ExcelError::Na => 2042,
        ExcelError::Spill => 2045,
        ExcelError::Calc => 2050,
    }
}

/// The Excel error an `xlErr…` number shows as; `#VALUE!` for a number that
/// is not one (`CVErr(1)` shows `#VALUE!`).
pub fn excel_error(number: i32) -> ExcelError {
    match number {
        2000 => ExcelError::Null,
        2007 => ExcelError::Div0,
        2023 => ExcelError::Ref,
        2029 => ExcelError::Name,
        2036 => ExcelError::Num,
        2042 => ExcelError::Na,
        2045 => ExcelError::Spill,
        2050 => ExcelError::Calc,
        _ => ExcelError::Value,
    }
}

/// A cell value as VBA sees it: a number is a Double, a date a Date, a blank
/// cell Empty, an error cell an Error value, a range a Range object.
pub fn from_value(value: &Value) -> Variant {
    match value {
        // What the engine's `NA()` gives.
        Value::F64(n) | Value::OptionF64(Some(n)) if n.is_nan() => Variant::Error(error_number(ExcelError::Na)),
        Value::F64(n) | Value::OptionF64(Some(n)) => Variant::Double(*n),
        Value::I32(n) | Value::OptionI32(Some(n)) => Variant::Double(f64::from(*n)),
        Value::String(s) | Value::OptionString(Some(s)) => Variant::from(s.as_str()),
        Value::Bool(b) | Value::OptionBool(Some(b)) => Variant::Boolean(*b),
        Value::ChronoDateTime(at) | Value::OptionChronoDateTime(Some(at)) => {
            match date_time_to_excel(at, DateSemantics::EXCEL_1900) {
                Ok(serial) => Variant::Date(serial),
                Err(_) => Variant::Error(error_number(ExcelError::Value)),
            }
        }
        Value::Time(t) | Value::OptionTime(Some(t)) => match time_to_excel(t) {
            Ok(fraction) => Variant::Date(fraction),
            Err(_) => Variant::Error(error_number(ExcelError::Value)),
        },
        Value::Error(e) => Variant::Error(error_number(*e)),
        Value::VecValue(items) | Value::OptionVecValue(Some(items)) => {
            Variant::Object(Object::Range(Range::new(vec![items.iter().map(from_value).collect()])))
        }
        Value::AreaValue(rows) | Value::OptionAreaValue(Some(rows)) => Variant::Object(Object::Range(Range::new(
            rows.iter().map(|row| row.iter().map(from_value).collect()).collect(),
        ))),
        Value::None
        | Value::OptionF64(None)
        | Value::OptionI32(None)
        | Value::OptionString(None)
        | Value::OptionBool(None)
        | Value::OptionChronoDateTime(None)
        | Value::OptionTime(None)
        | Value::OptionVecValue(None)
        | Value::OptionAreaValue(None) => Variant::Empty,
    }
}

/// The top-left value of an array, or the value itself.
fn first_value(value: &Value) -> &Value {
    match value {
        Value::VecValue(items) | Value::OptionVecValue(Some(items)) => items.first(),
        Value::AreaValue(rows) | Value::OptionAreaValue(Some(rows)) => rows.first().and_then(|row| row.first()),
        _ => None,
    }
    .unwrap_or(value)
}

/// A cell reference passed to a function (`=F(A1:B3)`): a Range object
/// holding the cells' values, where the range is (1-based top-left row and
/// column), and the sheet, so `.Cells(i, j)` can reach past the range. A
/// `Variant` or `Range` parameter receives it as it is; a typed one through
/// [`convert_argument`].
pub fn range(values: &[Vec<Value>], origin: (u32, u32), sheet: Option<Arc<dyn Sheet>>) -> Variant {
    let values = values.iter().map(|row| row.iter().map(from_value).collect()).collect();
    Variant::Object(Object::Range(Range { values, origin: Some(origin), sheet, ..Range::default() }))
}

/// A Range from [`range`] with the areas of its sheet whose number format has the region's currency: Excel gives `.Value`
/// of a number there as a Currency, with four decimals.
pub fn with_money(range: Variant, money: &'static [(u32, u32, u32, u32)]) -> Variant {
    match range {
        Variant::Object(Object::Range(range)) => Variant::Object(Object::Range(Range { money, ..range })),
        other => other,
    }
}

/// Whether a number format, as VBA has it (`$` for the region's currency), makes `.Value` of a number a Currency.
pub fn is_money_format(format: &str) -> bool {
    crate::entry::Look::of(format).is_money()
}

/// A cell of a worksheet, as a generated project lists it for
/// [`static_sheet`] and [`calculated_sheet`].
#[derive(Debug, Clone, Copy, PartialEq)]
pub enum SheetCell {
    Number(f64),
    /// A number whose format has the region's currency, so a Currency to VBA.
    Currency(f64),
    Text(&'static str),
    Bool(bool),
    /// A date and time cell, as its serial.
    Date(f64),
    /// An error cell: the `xlErr…` number.
    Error(i32),
    /// No value: a formula's saved value when it isn't known.
    Blank,
    /// A cell with a formula, and the value Excel saved for it. A calculation
    /// calculates it when converted code reads it ([`FormulaCells`]); the
    /// generated tests read the saved value. A saved date makes the calculated
    /// number a Date, as the cell's date format does in Excel.
    Formula(&'static SheetCell),
    /// A cell in the rows of a database (CRUD) table, and the value Excel
    /// saved for it. The rows are in the database when a calculation runs, so
    /// reading it there is error 1004; the generated tests read the saved value.
    Table(&'static SheetCell),
    /// A cell converted code can't read (a table's cell, or one in a circular
    /// reference): error 1004.
    Unreadable,
}

impl SheetCell {
    pub(crate) fn variant(&self) -> Variant {
        match *self {
            SheetCell::Number(n) | SheetCell::Currency(n) => Variant::Double(n),
            SheetCell::Text(s) => Variant::from(s),
            SheetCell::Bool(b) => Variant::Boolean(b),
            SheetCell::Date(d) => Variant::Date(d),
            SheetCell::Error(n) => Variant::Error(n),
            SheetCell::Blank | SheetCell::Unreadable => Variant::Empty,
            SheetCell::Formula(saved) | SheetCell::Table(saved) => saved.variant(),
        }
    }

    pub(crate) fn is_money(&self) -> bool {
        match self {
            SheetCell::Currency(_) => true,
            SheetCell::Formula(saved) | SheetCell::Table(saved) => saved.is_money(),
            _ => false,
        }
    }
}

/// The formula cells' values a calculation has given a converted function's
/// sheets ([`calculated_sheet`]), shared by them, and the formula cells the
/// function read that it hasn't been given yet.
///
/// A converted function is plain code, while the calculation of a cell is
/// async, so the generated project runs the function and, when it read a
/// formula cell it wasn't given, calculates the cells it asked for
/// ([`FormulaCells::take_wanted`]), gives them ([`FormulaCells::give`]) and
/// runs it again, until it reads none it wasn't given. Reading such a cell
/// raises [`crate::error::PENDING`], which ends the run.
#[derive(Clone, Default)]
pub struct FormulaCells(Arc<Mutex<Formulas>>);

#[derive(Default)]
struct Formulas {
    /// None: the cell depends on the cell whose function reads it.
    given: HashMap<(&'static str, u32, u32), Option<Variant>>,
    wanted: BTreeSet<(&'static str, u32, u32)>,
}

impl FormulaCells {
    fn lock(&self) -> std::sync::MutexGuard<'_, Formulas> {
        self.0.lock().unwrap_or_else(std::sync::PoisonError::into_inner)
    }

    /// Runs the function once. When it reads a cell it wasn't given, what it
    /// changed in module-level variables is undone, as it runs again.
    pub fn run<T>(&self, function: impl FnOnce() -> T) -> T {
        crate::journal::watch(function)
    }

    /// The cells read and not given since the last call: (sheet, row, column).
    pub fn take_wanted(&self) -> Vec<(&'static str, u32, u32)> {
        std::mem::take(&mut self.lock().wanted).into_iter().collect()
    }

    /// The calculated value of a formula cell; None when calculating it needs
    /// the result of the function reading it (a circular reference Excel doesn't
    /// see), which reading it then raises as error 1004.
    pub fn give(&self, sheet: &'static str, row: u32, column: u32, value: Option<&Value>) {
        // A cell of an array formula holds its first value; `Evaluate` gives them all.
        let whole = sheet.starts_with(crate::facts::EVALUATED);
        let value = value.map(|value| from_value(if whole { value } else { first_value(value) }));
        self.lock().given.insert((sheet, row, column), value);
    }

    fn get(&self, sheet: &'static str, row: u32, column: u32) -> Option<Option<Variant>> {
        let mut formulas = self.lock();
        let found = formulas.given.get(&(sheet, row, column)).cloned();
        if found.is_none() {
            formulas.wanted.insert((sheet, row, column));
            crate::journal::missing();
        }
        found
    }
}

/// Where a sheet's formula cells get their values.
#[derive(Clone)]
enum FormulaSource {
    /// Not available: error 1004.
    None,
    /// The value Excel saved (the generated tests).
    Saved,
    /// Calculated for the calculation the function runs in.
    Calculated(FormulaCells),
}

/// The cells of a worksheet a generated project gives a converted function,
/// for reading past the range passed to it: the sheet's constant cells, its
/// input cells with their values for this calculation, and its formula cells
/// (see [`FormulaSource`]). Any other cell is blank.
struct StaticSheet {
    name: &'static str,
    /// Sorted by row, then column.
    cells: &'static [(u32, u32, SheetCell)],
    inputs: Vec<(u32, u32, Variant)>,
    formulas: FormulaSource,
}

impl StaticSheet {
    fn address(&self, row: u32, column: u32) -> String {
        format!("{}!{}{row}", self.name, crate::range::column_letters(column))
    }
}

impl Sheet for StaticSheet {
    fn name(&self) -> &str {
        self.name
    }

    fn extent(&self) -> Option<(u32, u32)> {
        let cells = self.cells.iter().map(|(r, c, _)| (*r, *c));
        let inputs = self.inputs.iter().map(|(r, c, _)| (*r, *c));
        Some(cells.chain(inputs).fold((0, 0), |(rows, columns), (r, c)| (rows.max(r), columns.max(c))))
    }

    fn is_blank(&self, row: u32, column: u32) -> bool {
        if let Some((_, _, value)) = self.inputs.iter().find(|(r, c, _)| (*r, *c) == (row, column)) {
            return matches!(value, Variant::Empty);
        }
        self.cells.binary_search_by(|(r, c, _)| (*r, *c).cmp(&(row, column))).is_err()
    }

    fn is_money(&self, row: u32, column: u32) -> bool {
        self.cells.binary_search_by(|(r, c, _)| (*r, *c).cmp(&(row, column))).is_ok_and(|at| self.cells[at].2.is_money())
    }

    fn cell(&self, row: u32, column: u32) -> VbaResult<Variant> {
        if let Some((_, _, value)) = self.inputs.iter().find(|(r, c, _)| (*r, *c) == (row, column)) {
            return Ok(value.clone());
        }
        let Ok(at) = self.cells.binary_search_by(|(r, c, _)| (*r, *c).cmp(&(row, column))) else {
            return Ok(Variant::Empty);
        };
        match self.cells[at].2 {
            SheetCell::Formula(saved) => match &self.formulas {
                FormulaSource::Saved => Ok(saved.variant()),
                FormulaSource::Calculated(formulas) => match formulas.get(self.name, row, column) {
                    Some(Some(value)) => Ok(match (saved, value) {
                        (SheetCell::Date(_), Variant::Double(d)) => Variant::Date(d),
                        (_, value) => value,
                    }),
                    Some(None) => Err(VbaError::with_description(
                        1004,
                        format!("{}'s formula needs the result of the function reading it", self.address(row, column)),
                    )),
                    None => Err(VbaError::with_description(
                        PENDING,
                        format!("{} is being calculated", self.address(row, column)),
                    )),
                },
                FormulaSource::None => Err(VbaError::with_description(
                    1004,
                    format!(
                        "{} is calculated by a formula: converted VBA called here reads only the constant and \
                         input cells outside the cells passed to it",
                        self.address(row, column)
                    ),
                )),
            },
            SheetCell::Table(saved) if matches!(self.formulas, FormulaSource::Saved) => Ok(saved.variant()),
            SheetCell::Unreadable | SheetCell::Table(_) => Err(VbaError::with_description(
                1004,
                format!("{} can't be read by converted VBA (a table's cell or a circular reference)", self.address(row, column)),
            )),
            other => Ok(other.variant()),
        }
    }
}

/// A defined name's formula as the (sheet, address) it refers to:
/// `=Rates!$B$2:$C$4`, `'Tax rates'!$A:$A`. None for anything else (a
/// constant, a formula, areas on more than one sheet), which `Range("name")`
/// can't read. Several areas are `$A$1,$C$3:$D$4`.
pub fn name_reference(formula: &str) -> Option<(String, String)> {
    let formula = formula.trim().trim_start_matches('=');
    let one = |reference: &str| {
        let (sheet, address) = reference.trim().rsplit_once('!')?;
        let sheet = match sheet.strip_prefix('\'').and_then(|s| s.strip_suffix('\'')) {
            Some(quoted) => quoted.replace("''", "'"),
            None => sheet.to_string(),
        };
        let plain = !address.is_empty() && address.bytes().all(|b| b.is_ascii_alphanumeric() || b == b'$' || b == b':');
        (plain && !sheet.is_empty() && !sheet.contains(['[', ']'])).then(|| (sheet, address.to_string()))
    };
    // A comma in a sheet's quoted name doesn't separate areas.
    let mut quoted = false;
    let areas: Vec<&str> = formula
        .split(|c| {
            quoted ^= c == '\'';
            c == ',' && !quoted
        })
        .collect();
    let areas: Vec<(String, String)> = areas.into_iter().map(one).collect::<Option<_>>()?;
    let sheet = areas.first()?.0.clone();
    let addresses: Vec<&str> = areas.iter().map(|(_, address)| address.as_str()).collect();
    areas.iter().all(|(s, _)| *s == sheet).then(|| (sheet, addresses.join(",")))
}

fn sheet_with(
    name: &'static str, cells: &'static [(u32, u32, SheetCell)], inputs: Vec<(u32, u32, Value)>, formulas: FormulaSource,
) -> Arc<dyn Sheet> {
    let inputs = inputs.into_iter().map(|(r, c, v)| (r, c, from_value(&v))).collect();
    Arc::new(StaticSheet { name, cells, inputs, formulas })
}

/// The sheet `name` for a converted function's Range arguments: its constant
/// cells (`cells`, sorted by row and column) and the current values of its
/// input cells. Its formula cells are error 1004.
pub fn static_sheet(
    name: &'static str, cells: &'static [(u32, u32, SheetCell)], inputs: Vec<(u32, u32, Value)>,
) -> Arc<dyn Sheet> {
    sheet_with(name, cells, inputs, FormulaSource::None)
}

/// [`static_sheet`] whose formula cells have the values Excel saved (for the
/// generated tests, which check a function against the results Excel saved).
pub fn saved_sheet(
    name: &'static str, cells: &'static [(u32, u32, SheetCell)], inputs: Vec<(u32, u32, Value)>,
) -> Arc<dyn Sheet> {
    sheet_with(name, cells, inputs, FormulaSource::Saved)
}

/// [`static_sheet`] whose formula cells have the values the calculation gives
/// `formulas` (see [`FormulaCells`]).
pub fn calculated_sheet(
    name: &'static str, cells: &'static [(u32, u32, SheetCell)], inputs: Vec<(u32, u32, Value)>,
    formulas: &FormulaCells,
) -> Arc<dyn Sheet> {
    sheet_with(name, cells, inputs, FormulaSource::Calculated(formulas.clone()))
}

/// A sheet whose cells converted code can't read (a table's: its rows live in
/// the table engine), for its name and its place among the sheets.
pub fn table_sheet(name: &'static str) -> Arc<dyn Sheet> {
    Arc::new(TableSheet(name))
}

struct TableSheet(&'static str);

impl Sheet for TableSheet {
    fn cell(&self, _: u32, _: u32) -> VbaResult<Variant> {
        Err(VbaError::with_description(1004, format!("The cells of {}, a table's sheet, can't be read by converted VBA", self.0)))
    }

    fn name(&self) -> &str {
        self.0
    }
}

/// `sheet` with the range its file says is used (first row and column, last
/// row and column), for `UsedRange`.
pub fn with_used_range(sheet: Arc<dyn Sheet>, used: (u32, u32, u32, u32)) -> Arc<dyn Sheet> {
    Arc::new(UsedSheet { sheet, used })
}

struct UsedSheet {
    sheet: Arc<dyn Sheet>,
    used: (u32, u32, u32, u32),
}

impl Sheet for UsedSheet {
    fn cell(&self, row: u32, column: u32) -> VbaResult<Variant> {
        self.sheet.cell(row, column)
    }

    fn name(&self) -> &str {
        self.sheet.name()
    }

    fn extent(&self) -> Option<(u32, u32)> {
        self.sheet.extent()
    }

    fn is_blank(&self, row: u32, column: u32) -> bool {
        self.sheet.is_blank(row, column)
    }

    fn used_range(&self) -> Option<(u32, u32, u32, u32)> {
        Some(self.used)
    }

    fn is_money(&self, row: u32, column: u32) -> bool {
        self.sheet.is_money(row, column)
    }

    fn left_out(&self) -> Option<LeftOut> {
        self.sheet.left_out()
    }
}

/// `sheet` with the cells `WorksheetFunction.Subtotal` and `Aggregate` leave
/// out: its rows hidden when the workbook was saved, and its own totals.
pub fn with_left_out(sheet: Arc<dyn Sheet>, left_out: LeftOut) -> Arc<dyn Sheet> {
    Arc::new(TotalledSheet { sheet, left_out })
}

struct TotalledSheet {
    sheet: Arc<dyn Sheet>,
    left_out: LeftOut,
}

impl Sheet for TotalledSheet {
    fn cell(&self, row: u32, column: u32) -> VbaResult<Variant> {
        self.sheet.cell(row, column)
    }

    fn name(&self) -> &str {
        self.sheet.name()
    }

    fn extent(&self) -> Option<(u32, u32)> {
        self.sheet.extent()
    }

    fn is_blank(&self, row: u32, column: u32) -> bool {
        self.sheet.is_blank(row, column)
    }

    fn used_range(&self) -> Option<(u32, u32, u32, u32)> {
        self.sheet.used_range()
    }

    fn left_out(&self) -> Option<LeftOut> {
        Some(self.left_out)
    }

    fn is_money(&self, row: u32, column: u32) -> bool {
        self.sheet.is_money(row, column)
    }
}

/// An argument for a parameter declared with a type (`ByVal n As Integer`).
/// Excel converts the cell before the call: `#NUM!` when the number doesn't
/// fit, `#VALUE!` when it can't be converted (text, an error cell).
pub fn argument(value: &Value, declared: VbaType) -> Result<Variant, ExcelError> {
    convert_argument(&from_value(value), declared)
}

/// As [`argument`], for an argument already a Variant (a Range from [`range`]).
pub fn convert_argument(variant: &Variant, declared: VbaType) -> Result<Variant, ExcelError> {
    if declared == VbaType::Variant {
        return Ok(variant.clone());
    }
    declared.assign(variant).map_err(|e| if e.number == OVERFLOW { ExcelError::Num } else { ExcelError::Value })
}

/// An argument of a converted worksheet function as Excel passes it:
/// `declared` is the parameter's type (None for `As Range`/`As Object`).
/// A typed parameter's value is converted first, as in [`convert_argument`];
/// an argument left out stays Missing for an `Optional` parameter.
pub fn entry_argument(variant: Variant, declared: Option<VbaType>, optional: bool) -> Result<Variant, ExcelError> {
    if matches!(variant, Variant::Missing) {
        if optional {
            return Ok(variant);
        }
        return match declared {
            Some(t) => convert_argument(&Variant::Empty, t),
            None => Err(ExcelError::Value),
        };
    }
    match declared {
        Some(t) => convert_argument(&variant, t),
        None if matches!(variant, Variant::Object(_)) => Ok(variant),
        None => Err(ExcelError::Value),
    }
}

/// What the cell shows for the function's result. An unhandled VBA error is
/// `#VALUE!`; Empty is 0; an array spills (a 1-D array across a row). Text is
/// as the caller's locale writes it ([`crate::vba_string`]).
pub fn to_value(result: VbaResult<Variant>) -> Value {
    match result {
        Ok(Variant::String(s)) => Value::String(shown_in_cell(&s)),
        // An object of a class module, or a RegExp's match: its default member's value.
        Ok(object @ Variant::Object(crate::variant::Object::Instance(_) | crate::variant::Object::Match(_))) => match object.default_value() {
            Variant::Object(_) => Value::Error(ExcelError::Value),
            value => to_value(Ok(value)),
        },
        Ok(variant) => cell_value(&variant, true),
        Err(_) => Value::Error(ExcelError::Value),
    }
}

/// The text a cell gets: up to the first NUL, as Excel cuts it.
fn shown_in_cell(s: &crate::vba_string::VbaString) -> String {
    let mut text = s.to_shown_string();
    // Half a character at the end (`StrConv("abc", vbFromUnicode)`) is shown as one.
    text.extend(s.odd_byte().map(char::from));
    if let Some(end) = text.find('\0') {
        text.truncate(end);
    }
    text
}

/// A single value as the engine holds it (an array or Range is `#VALUE!`).
pub fn to_cell_value(variant: &Variant) -> Value {
    match variant {
        Variant::Empty => Value::None,
        other => cell_value(other, false),
    }
}

fn cell_value(variant: &Variant, top: bool) -> Value {
    match variant {
        Variant::Empty => Value::F64(0.0),
        // A worksheet function returning Null shows 0 in Excel (corpus
        // hex-oct-switch-choose: `Switch` with no True test, `Choose(4, …)`).
        Variant::Null => Value::F64(0.0),
        Variant::Boolean(b) => Value::Bool(*b),
        Variant::Byte(n) => Value::F64(f64::from(*n)),
        Variant::Integer(n) => Value::F64(f64::from(*n)),
        Variant::Long(n) => Value::F64(f64::from(*n)),
        Variant::LongLong(n) => Value::F64(*n as f64),
        Variant::Single(n) => Value::F64(f64::from(*n)),
        Variant::Double(n) | Variant::Date(n) => Value::F64(*n),
        Variant::Currency(c) => Value::F64(c.to_f64()),
        Variant::Decimal(d) => Value::F64(d.to_f64()),
        Variant::String(s) => Value::String(s.to_string_lossy()),
        Variant::Error(number) => Value::Error(excel_error(*number)),
        Variant::Missing | Variant::Object(Object::Nothing) => Value::Error(ExcelError::Value),
        Variant::Array(array) if top => array_value(array),
        Variant::Object(Object::Range(range)) if top => match range.loaded().map(|r| r.raw_value()) {
            Ok(Variant::Array(array)) => array_value(&array),
            Ok(single) => cell_value(&single, false),
            Err(_) => Value::Error(ExcelError::Value),
        },
        Variant::Array(_) | Variant::Object(_) | Variant::Record(_) => Value::Error(ExcelError::Value),
    }
}

fn array_value(array: &Array) -> Value {
    // Only a function's result is an array here, so its text is the caller's.
    let cell = |v: &Variant| match v {
        Variant::String(s) => Value::String(shown_in_cell(s)),
        other => cell_value(other, false),
    };
    match array.bounds.as_slice() {
        [(lower, upper)] if upper >= lower => Value::AreaValue(vec![array.items.iter().map(cell).collect()]),
        [(rl, ru), (cl, cu)] if ru >= rl && cu >= cl => {
            // Items are stored first index fastest: (i, j) is at i + j * rows.
            let (rows, columns) = ((ru - rl + 1) as usize, (cu - cl + 1) as usize);
            Value::AreaValue(
                (0..rows)
                    .map(|i| (0..columns).map(|j| array.items.get(i + j * rows).map_or(Value::None, cell)).collect())
                    .collect(),
            )
        }
        _ => Value::Error(ExcelError::Value),
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn names_refer_to_ranges() {
        let pair = |s: &str, a: &str| Some((s.to_string(), a.to_string()));
        assert_eq!(name_reference("=Rates!$B$2:$C$4"), pair("Rates", "$B$2:$C$4"));
        assert_eq!(name_reference("'Tax ''23'!$A:$A"), pair("Tax '23", "$A:$A"));
        assert_eq!(name_reference("=0.2"), None);
        assert_eq!(name_reference("=OFFSET(Rates!$A$1,0,0,5)"), None);
        assert_eq!(name_reference("=[1]Rates!$A$1"), None);
    }
    use crate::error::VbaError;

    static CELLS: &[(u32, u32, SheetCell)] = &[
        (1, 1, SheetCell::Number(5.0)),
        (1, 2, SheetCell::Formula(&SheetCell::Number(50.0))),
        (2, 1, SheetCell::Text("a")),
        (2, 2, SheetCell::Formula(&SheetCell::Date(45322.0))),
        (3, 2, SheetCell::Unreadable),
    ];

    fn failure(result: VbaResult<Variant>) -> (i32, String) {
        match result {
            Err(e) => (e.number, e.description),
            Ok(v) => (0, format!("{v:?}")),
        }
    }

    #[test]
    fn a_static_sheet_gives_constants_and_inputs_but_not_formulas() {
        let sheet = static_sheet("Data", CELLS, vec![(3, 1, Value::F64(7.0))]);
        assert_eq!(sheet.cell(1, 1), Ok(Variant::Double(5.0)));
        assert_eq!(sheet.cell(2, 1), Ok(Variant::from("a")));
        assert_eq!(sheet.cell(3, 1), Ok(Variant::Double(7.0)));
        assert_eq!(sheet.cell(9, 9), Ok(Variant::Empty));
        let (number, description) = failure(sheet.cell(1, 2));
        assert_eq!(number, 1004);
        assert!(description.starts_with("Data!B1 is calculated"), "{description}");
        assert_eq!(failure(sheet.cell(3, 2)).0, 1004);
        assert!(!sheet.is_blank(1, 2));
    }

    #[test]
    fn a_saved_sheet_gives_the_saved_values_of_formulas() {
        let sheet = saved_sheet("Data", CELLS, vec![]);
        assert_eq!(sheet.cell(1, 2), Ok(Variant::Double(50.0)));
        assert_eq!(sheet.cell(2, 2), Ok(Variant::Date(45322.0)));
    }

    #[test]
    fn a_calculated_sheet_asks_for_its_formula_cells() {
        let formulas = FormulaCells::default();
        let sheet = calculated_sheet("Data", CELLS, vec![], &formulas);
        assert_eq!(sheet.cell(1, 1), Ok(Variant::Double(5.0)));
        let (number, _) = failure(sheet.cell(1, 2));
        assert!(VbaError::new(number).is_pending());
        let _ = sheet.cell(2, 2);
        assert_eq!(formulas.take_wanted(), vec![("Data", 1, 2), ("Data", 2, 2)]);
        assert_eq!(formulas.take_wanted(), vec![]);
        formulas.give("Data", 1, 2, Some(&Value::F64(60.0)));
        // A saved date makes the calculated number a Date.
        formulas.give("Data", 2, 2, Some(&Value::F64(45323.0)));
        assert_eq!(sheet.cell(1, 2), Ok(Variant::Double(60.0)));
        assert_eq!(sheet.cell(2, 2), Ok(Variant::Date(45323.0)));
        assert_eq!(formulas.take_wanted(), vec![]);
        // One that needs the reading function's own result.
        formulas.give("Data", 1, 2, None);
        let (number, description) = failure(sheet.cell(1, 2));
        assert_eq!(number, 1004);
        assert!(description.contains("needs the result of the function"), "{description}");
    }

    #[test]
    fn a_block_asks_for_all_its_formula_cells_at_once() {
        let formulas = FormulaCells::default();
        let sheet = calculated_sheet("Data", CELLS, vec![], &formulas);
        let start = Range { values: vec![], origin: Some((1, 1)), sheet: Some(sheet), ..Range::default() };
        assert!(matches!(start.block(1, 1, 2, 2), Err(e) if e.is_pending()));
        assert_eq!(formulas.take_wanted(), vec![("Data", 1, 2), ("Data", 2, 2)]);
        formulas.give("Data", 1, 2, Some(&Value::F64(60.0)));
        formulas.give("Data", 2, 2, Some(&Value::F64(1.0)));
        let values = start.block(1, 1, 2, 2).map(|block| block.values);
        let expected = vec![
            vec![Variant::Double(5.0), Variant::Double(60.0)],
            vec![Variant::from("a"), Variant::Date(1.0)],
        ];
        assert_eq!(values, Ok(expected));
    }

    #[test]
    fn errors_round_trip() {
        for error in ExcelError::ALL {
            assert_eq!(excel_error(error_number(error)), error);
        }
        assert_eq!(excel_error(1), ExcelError::Value);
    }

    #[test]
    fn typed_parameters_are_converted_by_excel() {
        assert_eq!(argument(&Value::F64(2.5), VbaType::Integer), Ok(Variant::Integer(2)));
        assert_eq!(argument(&Value::F64(40000.0), VbaType::Integer), Err(ExcelError::Num));
        assert_eq!(argument(&Value::String("x".into()), VbaType::Integer), Err(ExcelError::Value));
        assert_eq!(argument(&Value::Error(ExcelError::Na), VbaType::String), Err(ExcelError::Value));
        assert_eq!(argument(&Value::None, VbaType::String), Ok(Variant::from("")));
    }

    #[test]
    fn results() {
        assert!(matches!(to_value(Err(VbaError::division_by_zero())), Value::Error(ExcelError::Value)));
        assert!(matches!(to_value(Ok(Variant::Integer(3))), Value::F64(n) if n == 3.0));
        assert!(matches!(to_value(Ok(Variant::Empty)), Value::F64(n) if n == 0.0));
        let array = Variant::Array(Box::new(Array::from_items(0, vec![1.0.into(), "a".into()])));
        assert!(matches!(to_value(Ok(array)), Value::AreaValue(rows) if rows.len() == 1 && rows[0].len() == 2));
    }

    /// A database table's rows: error 1004 in a calculation, not the rows Excel
    /// saved; the generated tests, which compare with Excel, read those.
    #[test]
    fn the_rows_of_a_database_table_are_read_only_by_the_tests() {
        static CELLS: &[(u32, u32, SheetCell)] = &[
            (1, 1, SheetCell::Text("ID")),
            (2, 1, SheetCell::Table(&SheetCell::Number(7.0))),
            (3, 1, SheetCell::Table(&SheetCell::Blank)),
        ];
        let formulas = FormulaCells::default();
        for sheet in [static_sheet("Data", CELLS, vec![]), calculated_sheet("Data", CELLS, vec![], &formulas)] {
            assert_eq!(sheet.cell(1, 1).unwrap(), Variant::from("ID"));
            assert_eq!(sheet.cell(2, 1).unwrap_err().number, 1004);
            assert_eq!(sheet.cell(3, 1).unwrap_err().number, 1004);
        }
        assert!(formulas.take_wanted().is_empty(), "it isn't a cell to calculate");
        let saved = saved_sheet("Data", CELLS, vec![]);
        assert_eq!(saved.cell(2, 1).unwrap(), Variant::Double(7.0));
        assert_eq!(saved.cell(3, 1).unwrap(), Variant::Empty);
    }
}
