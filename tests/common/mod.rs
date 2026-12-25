//! Reads a snapshot of a VBA test workbook (`tests/excel/<area>.tsv`: its
//! cells, names and cases as Excel on Windows saved them) and checks hand
//! translations of its VBA functions against the values Excel calculated.
//!
//! The translations are written the way the converter will generate code,
//! so these tests fix the runtime's API as well as its behaviour.
//!
//! A snapshot is tab-separated text, one record a line (`\\`, `\t`, `\n` and
//! `\r` escaped in the last fields):
//!
//! ```text
//! sheet  <name>  <rows>  <columns>       every sheet, in the workbook's order
//! cell   <A1>  <kind>  <value>           a cell of the sheet above it
//! about  <line>                         what the file says of its cells (`cells::CellFacts::read`)
//! name   <name>  <sheet>  <address>      a defined name (`Sheet!Name` if local)
//! case   <id>  <A1>  <formula>  <kind>  <value>
//! ```
//!
//! A kind is `n` (number), `d` (date, as its serial), `s` (text), `b`
//! (`TRUE` or `FALSE`), `e` (an error, as Excel shows it) or `-` (empty). A
//! case is the formula in its cell and the value Excel saved there; the
//! formula's arguments are references to cells of the snapshot.

#![allow(dead_code, clippy::unwrap_used, clippy::expect_used, clippy::panic)]

use codcel_calculation_engine::date_system::DateSemantics;
use codcel_calculation_engine::date_time_base::excel_to_date_time;
use codcel_calculation_engine::excel_error::ExcelError;
use codcel_calculation_engine::value::Value;
use codcel_vba_engine::{Sheet, Variant};
use std::collections::HashMap;
use std::path::PathBuf;
use std::sync::Arc;

/// A cell as Excel saved it.
#[derive(Clone, Debug, PartialEq)]
pub enum Saved {
    Empty,
    Number(f64),
    /// A date or time, as its serial number.
    Date(f64),
    Text(String),
    Bool(bool),
    /// An error, as Excel shows it (`#DIV/0!`).
    Error(String),
}

/// One case: the function a formula calls and its arguments (None for one
/// left out, `=F(A1,,C1)`), and the value Excel calculated.
pub struct Case {
    pub id: String,
    pub function: String,
    pub args: Args,
    pub formula: String,
    pub expected: Saved,
}

/// A reference's 0-based (row, column) corners.
pub type Corners = ((u32, u32), (u32, u32));

/// A case's arguments: each a cell reference (`C7`, `T2:V4` or `Data!B2`)
/// with its sheet and the values in it, or left out (`=F(A1,,C1)`).
pub struct Args {
    pub values: Vec<Option<Value>>,
    pub refs: Vec<Option<(Arc<CellSheet>, Corners)>>,
    pub sheet: Arc<CellSheet>,
    /// The formula's cell, 1-based (`Application.Caller`).
    pub caller: (u32, u32),
    /// Every sheet of the workbook, in order (`Worksheets("…")`).
    pub sheets: Arc<Vec<Arc<dyn Sheet>>>,
    /// The workbook's names that refer to ranges (`Range("Rates")`).
    pub names: Arc<Vec<(String, String, String)>>,
    /// The workbook's tables, names and code names, and the formulas given to `Evaluate`.
    pub facts: Arc<codcel_vba_engine::facts::Facts>,
    /// By sheet, the values of those formulas.
    pub evaluated: Arc<Vec<Arc<dyn Sheet>>>,
}

impl Args {
    pub fn len(&self) -> usize {
        self.values.len()
    }
}

/// A sheet of the workbook, for `.Cells(i, j)` reaching past a range and
/// `Worksheets("…")`: its name, extent (rows, columns) and cells, by 0-based
/// (row, column).
pub struct CellSheet {
    pub name: String,
    pub extent: (u32, u32),
    pub cells: HashMap<(u32, u32), Saved>,
}

impl CellSheet {
    /// The cell at 0-based (row, column).
    pub fn get(&self, row: u32, column: u32) -> Saved {
        self.cells.get(&(row, column)).cloned().unwrap_or(Saved::Empty)
    }
}

impl Sheet for CellSheet {
    fn cell(&self, row: u32, column: u32) -> codcel_vba_engine::VbaResult<Variant> {
        Ok(codcel_vba_engine::boundary::from_value(&value(&self.get(row - 1, column - 1))))
    }

    fn name(&self) -> &str {
        &self.name
    }

    fn extent(&self) -> Option<(u32, u32)> {
        Some(self.extent)
    }

    fn used_range(&self) -> Option<(u32, u32, u32, u32)> {
        let start = (u32::MAX, u32::MAX, 0, 0);
        let used = self.cells.keys().fold(start, |u, (r, c)| (u.0.min(r + 1), u.1.min(c + 1), u.2.max(r + 1), u.3.max(c + 1)));
        (used.0 <= used.2).then_some(used)
    }
}

/// The workbook a case's call sees: its formula's cell, every sheet, and the names.
pub fn workbook_of(args: &Args) -> codcel_vba_engine::Workbook {
    let caller: Arc<dyn Sheet> = args.sheet.clone();
    codcel_vba_engine::Workbook {
        name: format!("{}.xlsm", args.sheet.name()),
        caller: Some((caller, args.caller.0, args.caller.1)),
        sheets: (*args.sheets).clone(),
        names: (*args.names).clone(),
        facts: args.facts.clone(),
        evaluated: (*args.evaluated).clone(),
        ..Default::default()
    }
}

/// `tests/excel/<area>.tsv` of this crate, or of `codcel-vba-engine` above
/// it when another crate includes this file.
pub fn snapshot_path(area: &str) -> PathBuf {
    let start = PathBuf::from(env!("CARGO_MANIFEST_DIR"));
    let own = start.join("tests/excel");
    let dir = if own.is_dir() {
        own
    } else {
        start
            .ancestors()
            .map(|dir| dir.join("codcel-vba-engine/tests/excel"))
            .find(|dir| dir.is_dir())
            .unwrap_or_else(|| panic!("no tests/excel in or above {}", start.display()))
    };
    dir.join(format!("{area}.tsv"))
}

/// Every case of an area, its arguments read from the cells the formula
/// refers to.
pub fn cases(area: &str) -> Vec<Case> {
    let path = snapshot_path(area);
    let text = std::fs::read_to_string(&path).unwrap_or_else(|e| panic!("{}: {e}", path.display()));
    cases_in(area, &text)
}

/// The cases of a snapshot's text.
pub fn cases_in(area: &str, text: &str) -> Vec<Case> {
    let mut cell_sheets: Vec<CellSheet> = Vec::new();
    let mut names: Vec<(String, String, String)> = Vec::new();
    let mut facts = codcel_vba_engine::facts::Facts::default();
    let mut about: Vec<String> = Vec::new();
    // (id, caller, formula, expected)
    let mut raw: Vec<(String, (u32, u32), String, Saved)> = Vec::new();
    for line in text.lines() {
        if line.is_empty() || line.starts_with('#') {
            continue;
        }
        let f: Vec<&str> = line.split('\t').collect();
        match f[0] {
            "sheet" => cell_sheets.push(CellSheet {
                name: unescape(f[1]),
                extent: (f[2].parse().unwrap(), f[3].parse().unwrap()),
                cells: HashMap::new(),
            }),
            "cell" => {
                let at = corner(f[1]);
                let sheet = cell_sheets.last_mut().unwrap_or_else(|| panic!("{area}: a cell before any sheet"));
                sheet.cells.insert(at, saved(f[2], f[3]));
            }
            "name" => names.push((unescape(f[1]), unescape(f[2]), unescape(f[3]))),
            "about" => about.push(unescape(f[1])),
            "defined" => facts.names.push((unescape(f[1]), unescape(f[2]))),
            "code" => facts.code_names.push((unescape(f[1]), unescape(f[2]))),
            "table" => {
                let area: Vec<u32> = f[3].split(',').map(|n| n.parse().unwrap()).collect();
                facts.tables.push(codcel_vba_engine::tables::Table {
                    sheet: unescape(f[1]),
                    name: unescape(f[2]),
                    area: (area[0], area[1], area[2], area[3]),
                    headings: f[4] == "true",
                    totals: f[5] == "true",
                    empty: f[6] == "true",
                    columns: f[7..].iter().map(|c| unescape(c)).collect(),
                });
            }
            "case" => raw.push((unescape(f[1]), corner(f[2]), unescape(f[3]), saved(f[4], f[5]))),
            other => panic!("{area}: unknown record {other}"),
        }
    }
    facts.cells = codcel_vba_engine::cells::CellFacts::read(&about.join("\n"));
    let cell_sheets: Vec<Arc<CellSheet>> = cell_sheets.into_iter().map(Arc::new).collect();
    let sheet = cell_sheets
        .iter()
        .find(|s| s.name == area)
        .unwrap_or_else(|| panic!("{area}: no sheet {area}"))
        .clone();
    let sheets: Arc<Vec<Arc<dyn Sheet>>> =
        Arc::new(cell_sheets.iter().map(|s| s.clone() as Arc<dyn Sheet>).collect());
    let names = Arc::new(names);
    // The sheet `Evaluated` has each formula given to `Evaluate`, and beside it its value.
    let mut evaluated: Vec<Arc<dyn Sheet>> = Vec::new();
    if let Some(sheet) = cell_sheets.iter().find(|s| s.name == "Evaluated") {
        for row in 0..sheet.extent.0 {
            let Saved::Text(formula) = sheet.get(row, 0) else { panic!("{area}: Evaluated!A{} isn't text", row + 1) };
            facts.formulas.push(formula);
        }
        let values: HashMap<_, _> = (0..sheet.extent.0).map(|row| ((row, 0), sheet.get(row, 1))).collect();
        for on in &cell_sheets {
            let name = format!("Evaluate: {}", on.name);
            evaluated.push(Arc::new(CellSheet { name, extent: (sheet.extent.0, 1), cells: values.clone() }));
        }
    }
    let (facts, evaluated) = (Arc::new(facts), Arc::new(evaluated));
    let mut cases = Vec::new();
    for (id, (r, column), formula, expected) in raw {
        let Some((function, args)) = formula.split_once('(') else { continue };
        let args = args.strip_suffix(')').unwrap_or(args);
        let refs: Vec<Option<(Arc<CellSheet>, Corners)>> = if args.is_empty() {
            Vec::new()
        } else {
            args.split(',')
                .map(|arg| {
                    let arg = arg.trim();
                    let (on, address) = match arg.rsplit_once('!') {
                        Some((name, address)) => {
                            let name = name.trim_matches('\'');
                            let on = cell_sheets.iter().find(|s| s.name.eq_ignore_ascii_case(name));
                            (on.unwrap_or_else(|| panic!("argument {arg}: no sheet {name}")).clone(), address)
                        }
                        None => (sheet.clone(), arg),
                    };
                    reference(address).map(|corners| (on, corners))
                })
                .collect()
        };
        let args = Args {
            values: refs
                .iter()
                .map(|r| r.as_ref().map(|(on, range)| read(&|row, column| on.get(row, column), *range)))
                .collect(),
            refs,
            sheet: sheet.clone(),
            caller: (r + 1, column + 1),
            sheets: sheets.clone(),
            names: names.clone(),
            facts: facts.clone(),
            evaluated: evaluated.clone(),
        };
        cases.push(Case { id, function: function.to_string(), args, formula, expected });
    }
    assert!(!cases.is_empty(), "no cases in {area}");
    cases
}

/// A snapshot's field with its escapes undone.
fn unescape(text: &str) -> String {
    let mut out = String::with_capacity(text.len());
    let mut chars = text.chars();
    while let Some(c) = chars.next() {
        if c != '\\' {
            out.push(c);
            continue;
        }
        match chars.next() {
            Some('t') => out.push('\t'),
            Some('n') => out.push('\n'),
            Some('r') => out.push('\r'),
            Some(other) => out.push(other),
            None => out.push('\\'),
        }
    }
    out
}

/// A snapshot's kind and value as a cell.
fn saved(kind: &str, text: &str) -> Saved {
    match kind {
        "-" => Saved::Empty,
        "n" => Saved::Number(text.parse().unwrap_or_else(|_| panic!("number {text}"))),
        "d" => Saved::Date(text.parse().unwrap_or_else(|_| panic!("date {text}"))),
        "s" => Saved::Text(unescape(text)),
        "b" => Saved::Bool(text == "TRUE"),
        "e" => Saved::Error(unescape(text)),
        other => panic!("unknown kind {other}"),
    }
}

/// `C7` as 0-based (row, column).
fn corner(a1: &str) -> (u32, u32) {
    reference(a1).unwrap_or_else(|| panic!("cell {a1}")).0
}

/// `C7` or `C7:E9` as 0-based (row, column) corners; None for an empty argument.
fn reference(text: &str) -> Option<((u32, u32), (u32, u32))> {
    if text.is_empty() {
        return None;
    }
    let corner = |a1: &str| {
        let letters: String = a1.chars().take_while(char::is_ascii_alphabetic).collect();
        let column = letters.bytes().fold(0u32, |n, b| n * 26 + u32::from(b.to_ascii_uppercase() - b'A' + 1)) - 1;
        let row: u32 = a1[letters.len()..].trim_start_matches('$').parse().unwrap_or_else(|_| panic!("argument {text}"));
        (row - 1, column)
    };
    let text = text.replace('$', "");
    Some(match text.split_once(':') {
        Some((a, b)) => (corner(a), corner(b)),
        None => (corner(&text), corner(&text)),
    })
}

fn read(cell: &impl Fn(u32, u32) -> Saved, ((r1, c1), (r2, c2)): ((u32, u32), (u32, u32))) -> Value {
    if (r1, c1) == (r2, c2) {
        return value(&cell(r1, c1));
    }
    Value::AreaValue((r1..=r2).map(|r| (c1..=c2).map(|c| value(&cell(r, c))).collect()).collect())
}

/// A cell as the engine passes it to a function.
pub fn value(saved: &Saved) -> Value {
    match saved {
        Saved::Number(n) => Value::F64(*n),
        Saved::Text(s) => Value::String(s.clone()),
        Saved::Bool(b) => Value::Bool(*b),
        Saved::Date(d) => match excel_to_date_time(*d, DateSemantics::EXCEL_1900) {
            Ok(at) => Value::ChronoDateTime(at),
            Err(_) => Value::F64(*d),
        },
        Saved::Error(e) => Value::Error(match e.as_str() {
            "#DIV/0!" => ExcelError::Div0,
            "#N/A" => ExcelError::Na,
            "#NAME?" => ExcelError::Name,
            "#NULL!" => ExcelError::Null,
            "#NUM!" => ExcelError::Num,
            "#REF!" => ExcelError::Ref,
            _ => ExcelError::Value,
        }),
        Saved::Empty => Value::None,
    }
}

/// Whether the function's result shows what Excel showed. A spilled array
/// is compared by its top-left value, the one the cell holds.
fn same(actual: &Value, expected: &Saved) -> bool {
    let actual = match actual {
        Value::AreaValue(rows) => rows.first().and_then(|r| r.first()).cloned().unwrap_or(Value::None),
        other => other.clone(),
    };
    match (&actual, value(expected)) {
        (Value::F64(a), Value::F64(e)) => a == &e || (a - e).abs() <= e.abs() * 1e-14,
        (Value::String(a), Value::String(e)) => a == &e,
        (Value::String(a), Value::None) => a.is_empty(),
        (Value::Bool(a), Value::Bool(e)) => a == &e,
        (Value::Error(a), Value::Error(e)) => a == &e,
        _ => false,
    }
}

/// Cases checked to a looser relative tolerance than the last digit, each with
/// the tolerance and the reason.
const CLOSE: &[(&str, f64, &str)] = &[
    ("rate_basic", 1e-9, VBA_SOLVER),
    ("rate_fv", 1e-9, VBA_SOLVER),
    ("rate_due", 1e-9, VBA_SOLVER),
    ("rate_guess", 1e-9, VBA_SOLVER),
    ("rate_all", 1e-9, VBA_SOLVER),
    ("irr_basic", 1e-9, VBA_SOLVER),
    ("irr_negative", 1e-9, VBA_SOLVER),
    ("irr_guess", 1e-9, VBA_SOLVER),
    ("irr_zero_first", 1e-9, VBA_SOLVER),
];

const VBA_SOLVER: &str = "VBA's IRR and Rate stop iterating about 1E-11 from the root; ours goes on to it";

/// Cases that differ from Excel for a reason outside the runtime, each with
/// the reason. Keep this short; every entry is a documented divergence.
const KNOWN_DIFFERENCES: &[(&str, &str)] = &[
    (
        "arrives_date_1900_02_29",
        "a date cell reaches generated code as a ChronoDateTime, which has no 1900-02-29, so Excel's serial 60 arrives as 59",
    ),
    // Excel is less exact than the engine.
    ("besseli", "Excel's Bessel functions are approximations good to about 1E-8; the engine's are exact (I3(2.5) = 0.47437040877803559)"),
    ("besselj", "Excel's Bessel functions are approximations good to about 1E-8; the engine's are exact (J3(2.5) = 0.21660039103911352)"),
    ("besselj_edge", "Excel's Bessel functions are approximations: BESSELJ(0,0) is exactly 1, Excel shows 1.00000000283141"),
    ("besselk", "Excel's Bessel functions are approximations good to about 1E-8"),
    ("bessely", "Excel's Bessel functions are approximations good to about 1E-8"),
    ("multinomial", "45!/(1!2!3!4!5!2!4!6!8!10!) is exactly 684511639294828654611080636457600000; Excel shows 6.845116392948165E+35, off in the 13th digit"),
    ("imcsc", "the 15th digit: the imaginary part is -0.30393100162842645 (…426 to 15 digits); Excel shows …427"),
    ("xirr", "Excel's XIRR stops iterating early: its 0.506820684671402 leaves an XNPV of 7E-8, the engine's 0.5068206848029415 one of 2E-15"),
    ("oddfyield", "Excel's ODDFYIELD stops iterating early: its 0.07843001690058438 leaves a price 3E-10 off, the engine's 0.07843001690106469 one 4E-14 off"),
    // The workbook's regional settings.
    // Not fixed yet: an engine finding.
    ("forecast_ets_stat", "FORECAST.ETS.STAT(…, 1) (alpha) is 0.9 in Excel and 0.1 in the engine: its ETS fit differs from Excel's"),
];

/// Runs every case of `area` through `call` and fails listing each case
/// whose result differs from Excel's, or whose function `call` doesn't know
/// (`call` returns None).
pub fn check(area: &str, call: impl Fn(&str, &Args) -> Option<Value>) {
    let mut failures = Vec::new();
    let all = cases(area);
    for case in &all {
        if let Some((_, reason)) = KNOWN_DIFFERENCES.iter().find(|(id, _)| *id == case.id) {
            // Still run it, so a case that starts to match is noticed.
            if let Some(actual) = call(&case.function, &case.args) {
                assert!(!same(&actual, &case.expected), "{} now matches Excel; remove it from KNOWN_DIFFERENCES", case.id);
            }
            eprintln!("{}: known difference: {reason}", case.id);
            continue;
        }
        let close = CLOSE.iter().find(|(id, _, _)| *id == case.id).map(|(_, tolerance, _)| *tolerance);
        let expected = match value(&case.expected) {
            Value::F64(e) => Some(e),
            _ => None,
        };
        let actual = close.and(call(&case.function, &case.args));
        if let (Some(tolerance), Some(Value::F64(actual)), Some(expected)) = (close, actual, expected) {
            if (actual - expected).abs() > expected.abs() * tolerance {
                failures.push(format!("{}: gave {actual}, Excel {expected} (tolerance {tolerance})", case.id));
            }
            continue;
        }
        match call(&case.function, &case.args) {
            None => failures.push(format!("{}: no translation of {}", case.id, case.function)),
            Some(actual) if !same(&actual, &case.expected) => failures.push(format!(
                "{}: ={} with {:?} gave {:?}, Excel {:?}",
                case.id, case.formula, case.args.values, actual, case.expected
            )),
            Some(_) => {}
        }
    }
    assert!(failures.is_empty(), "{} of {} cases differ from Excel:\n{}", failures.len(), all.len(), failures.join("\n"));
}

/// Argument `i` as a `Variant` or `Range` parameter receives it: a Range
/// object for the cell reference, Missing when left out.
pub fn arg(args: &Args, i: usize) -> Variant {
    match (args.refs.get(i).cloned().flatten(), args.values.get(i).cloned().flatten()) {
        (Some((on, ((r1, c1), _))), Some(value)) => {
            let rows = match value {
                Value::AreaValue(rows) => rows,
                single => vec![vec![single]],
            };
            codcel_vba_engine::boundary::range(&rows, (r1 + 1, c1 + 1), Some(on))
        }
        _ => Variant::Missing,
    }
}

/// Argument `i` for a parameter declared with a type: Excel converts the
/// cell before the call, and a cell it can't convert is the result.
pub fn typed(args: &Args, i: usize, t: codcel_vba_engine::VbaType) -> Result<Variant, ExcelError> {
    let value = match arg(args, i) {
        Variant::Missing => Variant::Empty,
        other => other,
    };
    codcel_vba_engine::boundary::convert_argument(&value, t)
}

/// As [`typed`] for an `Optional` parameter with a default.
pub fn typed_or(args: &Args, i: usize, t: codcel_vba_engine::VbaType, default: Variant) -> Result<Variant, ExcelError> {
    match arg(args, i) {
        Variant::Missing => Ok(default),
        _ => typed(args, i, t),
    }
}

/// The cell's value for a call whose arguments Excel may have refused.
pub fn cell(result: Result<codcel_vba_engine::VbaResult<codcel_vba_engine::Variant>, ExcelError>) -> Value {
    match result {
        Ok(result) => codcel_vba_engine::boundary::to_value(result),
        Err(e) => Value::Error(e),
    }
}

/// A call whose typed arguments Excel converts first: `?` on an argument
/// gives the cell Excel's error instead of running the function.
#[macro_export]
macro_rules! call {
    ($body:expr) => {
        {
            // The closure scopes `?` on the arguments to this one call.
            #[allow(clippy::redundant_closure_call)]
            let result = (|| -> Result<codcel_vba_engine::VbaResult<codcel_vba_engine::Variant>, codcel_calculation_engine::excel_error::ExcelError> {
                Ok($body)
            })();
            result
        }
    };
}
