//! The VBA `Variant` and the values it holds.
//!
//! VBA's semantics depend on the subtype a value has (`Integer * Integer`
//! overflows at 32767, `Currency` keeps four decimals, `Date + 1` is still a
//! `Date`), which the engine's `Value` can't say. Converted code works on
//! [`Variant`] and turns cell values into Variants, and its result back into a
//! `Value`, only at the worksheet-function boundary ([`crate::boundary`]).

use crate::convert::VbaType;
use crate::error::{VbaError, VbaResult};
use crate::objects::{Collection, Dictionary};
use crate::vba_string::VbaString;
use std::sync::Arc;

/// A VBA value with its subtype. A variable declared with a type (`Dim i As
/// Integer`) holds the matching subtype; a `Variant` variable holds any.
#[derive(Debug, Clone, PartialEq, Default)]
pub enum Variant {
    /// An uninitialised Variant, or a blank cell.
    #[default]
    Empty,
    Null,
    Boolean(bool),
    Byte(u8),
    Integer(i16),
    Long(i32),
    /// `LongLong` (and `LongPtr`, the same type in 64-bit Office).
    LongLong(i64),
    Single(f32),
    Double(f64),
    Currency(Currency),
    /// What `CDec` makes: there is no variable of this type.
    Decimal(crate::decimal::Decimal),
    /// A date and time as VBA's serial: days since 1899-12-30, the fraction is
    /// the time of day. The same number as the cell's serial in Excel's 1900
    /// date system (a cell holding 1, shown as 1900-01-01, reaches VBA as
    /// serial 1 and comes back as 1).
    Date(f64),
    String(VbaString),
    /// An error value: `CVErr(2042)` or a cell showing `#N/A`. The number is
    /// the `xlErr…` constant (2000 + Excel's error code).
    Error(i32),
    /// An `Optional` Variant argument the caller left out (`IsMissing` is
    /// True). VBA keeps it as an Error subtype, so `TypeName` is "Error".
    Missing,
    Array(Box<Array>),
    Object(Object),
    /// A value of a user-defined type ([`crate::records`]).
    Record(Box<crate::records::Record>),
}

/// The objects converted code can hold. Anything else makes the function a
/// stub (`unsupported/create-object`).
#[derive(Debug, Clone, PartialEq)]
pub enum Object {
    Nothing,
    Range(Range),
    /// `Scripting.Dictionary` ([`crate::objects`]).
    Dictionary(Dictionary),
    /// VBA's `Collection` ([`crate::objects`]).
    Collection(Collection),
    /// A worksheet (`Worksheets("Rates")`, `ActiveSheet`, `r.Worksheet`).
    Worksheet(Worksheet),
    /// An object of a class module of the project ([`crate::class`]).
    Instance(crate::class::Instance),
    /// `VBScript.RegExp` and what its `Execute` gives ([`crate::regexp`]).
    RegExp(crate::regexp::RegExp),
    Matches(crate::regexp::Matches),
    Match(crate::regexp::Match),
    SubMatches(crate::regexp::SubMatches),
    /// Excel itself, held in a variable: its worksheet functions
    /// ([`crate::worksheet`]) are found by name.
    Application,
    WorksheetFunction,
    /// The workbook, held in a variable or given to a procedure: its members are written out in the converted code.
    Workbook,
    /// A table of the workbook, its columns or rows ([`crate::tables`]).
    List(crate::tables::List),
    /// A defined name ([`crate::facts`]).
    Name(crate::facts::Name),
    /// A collection of .NET ([`crate::net`]).
    Net(crate::net::Net),
    /// `Scripting.FileSystemObject` ([`crate::paths`]).
    FileSystem,
    /// Its `TextStream`, in a macro ([`crate::live`]).
    TextStream(crate::live::TextStream),
    /// What belongs to cells: their `Interior`, `Font`, comment or hyperlink ([`crate::cells`]).
    Attached(Box<crate::cells::Attached>),
    /// `ws.Sort` in a macro, and its `SortFields` ([`crate::live`]).
    Sort(crate::live::SheetSort),
    /// `ws.Shapes` in a macro, or one of them ([`crate::live`]).
    Shape(crate::live::Shape),
    /// `ws.ChartObjects`, a chart or a part of one, or a shape that the macro added ([`crate::live`]).
    Drawing(crate::live::Drawing),
    /// The ribbon a workbook adds to Excel, or a control of it, in a macro ([`crate::live`]).
    Ribbon(crate::live::Ribbon),
}

impl Object {
    /// Whether using the object as a value asks for its default member, with
    /// that member's error when there is none or it needs an argument.
    pub(crate) fn has_no_value(&self) -> bool {
        !matches!(self, Object::Nothing | Object::Range(_) | Object::Worksheet(_))
    }
}

/// A worksheet converted code can read: the cells its [`Sheet`] gives (in a
/// generated project, its constant and input cells).
#[derive(Clone)]
pub struct Worksheet {
    pub sheet: Arc<dyn Sheet>,
}

impl Worksheet {
    pub fn name(&self) -> &str {
        self.sheet.name()
    }

    /// The sheet as a Range of no cells at A1, from which `Cells(i, j)` and
    /// `Range("B2")` reach its cells.
    pub fn top_left(&self) -> Range {
        let cuts = self.sheet.live().map_or(0, crate::live::LiveSheet::cuts);
        Range { values: Vec::new(), origin: Some((1, 1)), sheet: Some(self.sheet.clone()), cuts, ..Range::default() }
    }
}

impl std::fmt::Debug for Worksheet {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        f.debug_struct("Worksheet").field("name", &self.name()).finish()
    }
}

/// The same sheet (`Is`).
impl PartialEq for Worksheet {
    fn eq(&self, other: &Self) -> bool {
        std::ptr::addr_eq(Arc::as_ptr(&self.sheet), Arc::as_ptr(&other.sheet)) || self.name() == other.name()
    }
}

/// Read access to the worksheet a Range lies on, so `.Cells(i, j)`,
/// `.Offset` and `r(i)` can reach cells outside the range, as they do in
/// Excel (`r.Cells(2, 1)` of a one-cell range is the cell below it). Rows
/// and columns are 1-based and absolute. A cell the sheet can't give (a
/// formula cell in a generated project) is an error.
pub trait Sheet: Send + Sync {
    fn cell(&self, row: u32, column: u32) -> VbaResult<Variant>;

    /// The sheet's name, as its tab shows it.
    fn name(&self) -> &str {
        ""
    }

    /// The name the workbook was saved with it under, by which the facts of its cells are known.
    fn key(&self) -> &str {
        self.name()
    }

    /// The last row and column holding anything (a value or a formula), so a
    /// whole column (`Range("A:A")`) is read only that far; None when not
    /// known (the whole column is then read).
    fn extent(&self) -> Option<(u32, u32)> {
        None
    }

    /// Whether the cell holds nothing (`End(xlUp)` steps over these): a
    /// formula cell is not blank, even one the sheet can't give the value of.
    fn is_blank(&self, row: u32, column: u32) -> bool {
        matches!(self.cell(row, column), Ok(Variant::Empty))
    }

    /// The first row and column and the last row and column of `UsedRange`,
    /// which counts formatted blank cells too; None when not known.
    fn used_range(&self) -> Option<(u32, u32, u32, u32)> {
        None
    }

    /// Whether the cell's number format has the region's currency, so that `.Value` of a number is a Currency.
    fn is_money(&self, _row: u32, _column: u32) -> bool {
        false
    }

    /// The cells `WorksheetFunction.Subtotal` and `Aggregate` leave out; None
    /// when there are none, or they are not known.
    fn left_out(&self) -> Option<LeftOut> {
        None
    }

    /// The sheet itself, when it is one whose cells a macro changes: its Ranges
    /// then read their cells each time.
    fn live(&self) -> Option<&crate::live::LiveSheet> {
        None
    }
}

/// The cells of a sheet that `Subtotal` and `Aggregate` leave out of their
/// ranges, as Excel does. Rows and columns are from 1.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub struct LeftOut {
    /// The hidden rows, as sorted runs: (first, last).
    pub hidden: &'static [(u32, u32)],
    /// The sheet has an active filter: function numbers 1 to 11 leave its
    /// hidden rows out too.
    pub filtered: bool,
    /// The cells whose formula has a SUBTOTAL or an AGGREGATE: (row, column),
    /// sorted.
    pub totals: &'static [(u32, u32)],
}

impl LeftOut {
    pub(crate) fn is_hidden(&self, row: u32) -> bool {
        let next = self.hidden.partition_point(|(first, _)| *first <= row);
        next > 0 && self.hidden[next - 1].1 >= row
    }

    pub(crate) fn is_total(&self, row: u32, column: u32) -> bool {
        self.totals.binary_search(&(row, column)).is_ok()
    }
}

/// What a Range counts and lists: its cells, or whole rows or columns
/// (`r.Rows`, `r.Rows(2)`, `r.EntireColumn`).
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum RangeUnit {
    #[default]
    Cells,
    Rows,
    Columns,
}

/// A worksheet range passed to a function: its values, row by row, where it
/// is, and the sheet it is on, when the caller knows them.
#[derive(Clone, Default)]
pub struct Range {
    /// The outer `Vec` are the rows.
    pub values: Vec<Vec<Variant>>,
    /// 1-based row and column of the top-left cell.
    pub origin: Option<(u32, u32)>,
    pub sheet: Option<Arc<dyn Sheet>>,
    /// The range's rows and columns when `values` holds fewer: a whole column
    /// or row (`Range("A:A")`) is read only to its sheet's last used cell,
    /// and the cells past it are blank. Worksheet functions get `values`.
    pub size: Option<(usize, usize)>,
    pub unit: RangeUnit,
    /// The cells haven't been read (`r.EntireRow`: often only for its place,
    /// and the sheet may hold cells that can't be): see [`Range::loaded`].
    pub unread: bool,
    /// The areas after the first (`Range("A1,C3:D4")`, `Union`). Everything
    /// else here is the first's, whose place and value are the Range's own.
    pub more: Vec<Range>,
    /// How many times the macro had cut cells when the Range was made.
    // Public so that other crates can build a Range with `..Range::default()`.
    #[doc(hidden)]
    pub cuts: usize,
    /// The areas of the sheet that are money ([`Sheet::is_money`]), for a Range without its sheet.
    #[doc(hidden)]
    pub money: &'static [(u32, u32, u32, u32)],
    /// It is what `Selection` or `ActiveCell` gave, whose changes are for every selected sheet.
    #[doc(hidden)]
    pub is_selection: bool,
}

impl std::fmt::Debug for Range {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        let mut debug = f.debug_struct("Range");
        debug.field("values", &self.values).field("origin", &self.origin);
        if let Some(size) = self.size {
            debug.field("size", &size);
        }
        if !self.more.is_empty() {
            debug.field("more", &self.more);
        }
        debug.finish()
    }
}

/// Two Ranges are equal when they hold the same values at the same place.
impl PartialEq for Range {
    fn eq(&self, other: &Self) -> bool {
        self.values == other.values
            && self.origin == other.origin
            && self.size == other.size
            && self.unit == other.unit
            && self.more == other.more
    }
}

impl Range {
    pub fn new(values: Vec<Vec<Variant>>) -> Self {
        Self { values, origin: None, sheet: None, ..Range::default() }
    }

    /// A Range of these areas; None for no areas.
    pub(crate) fn of_areas(areas: impl IntoIterator<Item = Range>) -> Option<Range> {
        let mut areas = areas.into_iter();
        let first = areas.next()?;
        Some(Range { more: areas.collect(), ..first })
    }

    /// Its areas, each a rectangle: one for most Ranges.
    pub(crate) fn areas(&self) -> Vec<Range> {
        let first = Range { more: Vec::new(), is_selection: false, ..self.clone() };
        std::iter::once(first).chain(self.more.iter().cloned()).collect()
    }

    /// `f` of each area, as one Range.
    pub(crate) fn each_area(&self, f: impl Fn(&Range) -> VbaResult<Range>) -> VbaResult<Range> {
        let first = f(self)?;
        let more = self.more.iter().map(f).collect::<VbaResult<_>>()?;
        Ok(Range { more, ..first })
    }

    pub fn rows(&self) -> usize {
        self.size.map_or(self.values.len(), |(rows, _)| rows)
    }

    pub fn columns(&self) -> usize {
        self.size.map_or_else(|| self.values.first().map_or(0, Vec::len), |(_, columns)| columns)
    }

    /// The cell at the 0-based `row`, `column`: from `values`, else blank
    /// (past the sheet's last used cell).
    fn held(&self, row: usize, column: usize) -> Variant {
        self.values.get(row).and_then(|r| r.get(column)).cloned().unwrap_or_default()
    }

    /// Whether `.Value` of the cell at the 0-based `row`, `column` is a Currency when it is a number.
    fn is_money(&self, row: usize, column: usize) -> bool {
        let Some((top, left)) = self.origin else { return false };
        let (row, column) = (top + row as u32, left + column as u32);
        self.money.iter().any(|area| (area.0..=area.2).contains(&row) && (area.1..=area.3).contains(&column))
            || self.sheet.as_ref().is_some_and(|sheet| sheet.is_money(row, column))
    }

    /// `Range.Value`: the single cell's value, or a 2-D array (1-based in both
    /// dimensions) for more than one cell. Error 6 for money that a Currency can't hold.
    pub fn value(&self) -> VbaResult<Variant> {
        self.values_as(|row, column| match self.held(row, column) {
            Variant::Double(n) if self.is_money(row, column) => Currency::from_f64(n).map(Variant::Currency),
            value => Ok(value),
        })
    }

    /// As [`Range::value`], with all the digits of money.
    pub(crate) fn raw_value(&self) -> Variant {
        self.values_as(|row, column| Ok(self.held(row, column))).unwrap_or_default()
    }

    fn values_as(&self, held: impl Fn(usize, usize) -> VbaResult<Variant>) -> VbaResult<Variant> {
        if self.rows() == 1 && self.columns() == 1 {
            return held(0, 0);
        }
        let bounds = vec![(1, self.rows() as i32), (1, self.columns() as i32)];
        let mut items = Vec::with_capacity(self.rows() * self.columns());
        for column in 0..self.columns() {
            for row in 0..self.rows() {
                items.push(held(row, column)?);
            }
        }
        Ok(Variant::Array(Box::new(Array { bounds, items, element: VbaType::Variant, fixed: false })))
    }

    /// The Range with its cells' values, read from the sheet when it was made
    /// without them (`End` of a formula cell, `EntireRow`).
    pub fn loaded(&self) -> VbaResult<std::borrow::Cow<'_, Range>> {
        if !self.unread {
            return Ok(std::borrow::Cow::Borrowed(self));
        }
        let now = crate::range::current(self)?;
        let read = now.read_block(1, 1, now.rows() as i64, now.columns() as i64)?;
        // The other areas are read when they are used.
        Ok(std::borrow::Cow::Owned(Range { unit: self.unit, more: now.more.clone(), ..read }))
    }

    /// Whether the Range is on a sheet whose cells a macro changes.
    fn is_live(&self) -> bool {
        self.origin.is_some() && self.sheet.as_ref().is_some_and(|s| s.live().is_some())
    }

    /// The Range as the cells `area` of its sheet, one rectangle, to be read when needed.
    pub(crate) fn at(&self, (top, left, bottom, right): (u32, u32, u32, u32)) -> Range {
        let cuts = self.sheet.as_ref().and_then(|s| s.live()).map_or(self.cuts, |live| live.cuts());
        Range {
            origin: Some((top, left)),
            sheet: self.sheet.clone(),
            size: Some(((bottom - top + 1) as usize, (right - left + 1) as usize)),
            unit: self.unit,
            unread: true,
            cuts,
            money: self.money,
            ..Range::default()
        }
    }

    /// How many cuts a Range made from this one has seen.
    fn stamp(&self) -> usize {
        match self.sheet.as_ref().and_then(|s| s.live()) {
            Some(live) if matches!(live.followed(self), crate::live::Followed::Same) => live.cuts(),
            _ => self.cuts,
        }
    }

    /// As [`Range::block`], without reading the cells.
    pub fn block_unread(&self, row: i64, column: i64, rows: i64, columns: i64) -> VbaResult<Range> {
        let (top, left) = self.origin.unwrap_or((1, 1));
        let (top, left) = (i64::from(top) + row - 1, i64::from(left) + column - 1);
        if top < 1 || left < 1 || top + rows - 1 > MAX_ROWS || left + columns - 1 > MAX_COLUMNS {
            return Err(VbaError::with_description(1004, "Application-defined or object-defined error"));
        }
        Ok(Range {
            values: Vec::new(),
            origin: self.origin.map(|_| (top as u32, left as u32)),
            sheet: self.sheet.clone(),
            size: Some((rows as usize, columns as usize)),
            unread: true,
            cuts: self.stamp(),
            money: self.money,
            ..Range::default()
        })
    }

    /// The cell `row`, `column` relative to the top-left cell (1, 1); 0 and
    /// negative numbers count up and left, numbers past the range read the
    /// sheet. A cell outside the sheet (before row or column 1, past row
    /// 1048576 or column 16384) is error 1004, and so is one outside the range
    /// when the sheet isn't available.
    pub fn cell(&self, row: i64, column: i64) -> VbaResult<Range> {
        let (top, left) = self.origin.unwrap_or((1, 1));
        let (absolute_row, absolute_column) = (i64::from(top) + row - 1, i64::from(left) + column - 1);
        if !(1..=MAX_ROWS).contains(&absolute_row) || !(1..=MAX_COLUMNS).contains(&absolute_column) {
            return Err(VbaError::with_description(1004, "Application-defined or object-defined error"));
        }
        if self.is_live() {
            return self.block_unread(row, column, 1, 1);
        }
        Ok(Range {
            values: vec![vec![self.value_at(row, column)?]],
            origin: self.origin.map(|_| (absolute_row as u32, absolute_column as u32)),
            sheet: self.sheet.clone(),
            cuts: self.cuts,
            money: self.money,
            ..Range::default()
        })
    }

    /// The value of a cell on the sheet, relative to the top-left one: one the
    /// Range holds, else the sheet's.
    fn value_at(&self, row: i64, column: i64) -> VbaResult<Variant> {
        let (top, left) = self.origin.unwrap_or((1, 1));
        let inside = (row >= 1 && column >= 1)
            .then(|| self.values.get((row - 1) as usize).and_then(|r| r.get((column - 1) as usize)))
            .flatten();
        match (inside, &self.sheet) {
            (Some(value), _) => Ok(value.clone()),
            (None, Some(sheet)) => sheet.cell((i64::from(top) + row - 1) as u32, (i64::from(left) + column - 1) as u32),
            (None, None) => Err(VbaError::with_description(
                1004,
                "A cell outside the range passed to the function (the sheet's other cells aren't available)",
            )),
        }
    }

    /// The range `rows` × `columns` cells big whose top-left cell is the
    /// cell `row`, `column` relative to this one's (`Offset`, `Resize`).
    ///
    /// Rows and columns past the sheet's last used cell are not read (a whole
    /// column, `Offset` of one): the Range keeps its size and those cells are
    /// blank.
    pub fn block(&self, row: i64, column: i64, rows: i64, columns: i64) -> VbaResult<Range> {
        if self.is_live() {
            self.block_unread(row, column, rows, columns)
        } else {
            self.read_block(row, column, rows, columns)
        }
    }

    fn read_block(&self, row: i64, column: i64, rows: i64, columns: i64) -> VbaResult<Range> {
        let (top, left) = self.origin.unwrap_or((1, 1));
        let origin = (i64::from(top) + row - 1, i64::from(left) + column - 1);
        let (mut read_rows, mut read_columns) = (rows.max(0), columns.max(0));
        if let (Some((last_row, last_column)), Some(_)) = (self.sheet.as_ref().and_then(|s| s.extent()), self.origin) {
            // The cells this Range holds count as used too.
            let held_row = i64::from(top) + self.values.len() as i64 - 1;
            let held_column = i64::from(left) + self.values.first().map_or(0, Vec::len) as i64 - 1;
            let last_row = i64::from(last_row).max(held_row);
            let last_column = i64::from(last_column).max(held_column);
            read_rows = read_rows.min((last_row - origin.0 + 1).max(0));
            read_columns = read_columns.min((last_column - origin.1 + 1).max(0));
        }
        if (read_rows, read_columns) != (rows.max(0), columns.max(0)) {
            // Its far corner must still be on the sheet (past the last used
            // cell, so blank).
            self.cell(row + rows - 1, column + columns - 1)?;
        }
        let mut values = Vec::with_capacity(read_rows as usize);
        // Every formula cell not calculated yet is asked for at once, not one per run.
        let mut pending = None;
        for r in 0..read_rows {
            let mut line = Vec::with_capacity(read_columns as usize);
            for c in 0..read_columns {
                // A cell off the sheet is an error.
                match self.block_unread(row + r, column + c, 1, 1).and_then(|_| self.value_at(row + r, column + c)) {
                    Ok(value) => line.push(value),
                    Err(e) if e.is_pending() => {
                        pending.get_or_insert(e);
                        line.push(Variant::Empty);
                    }
                    Err(e) => return Err(e),
                }
            }
            values.push(line);
        }
        if let Some(e) = pending {
            return Err(e);
        }
        let size = ((read_rows, read_columns) != (rows.max(0), columns.max(0)))
            .then_some((rows.max(0) as usize, columns.max(0) as usize));
        let origin = (origin.0 as u32, origin.1 as u32);
        Ok(Range { values, origin: self.origin.map(|_| origin), sheet: self.sheet.clone(), size, cuts: self.stamp(), money: self.money, ..Range::default() })
    }

    /// What `For Each` gives: every cell, row by row, or every row or column.
    /// Those of each area in turn.
    pub fn items(&self) -> VbaResult<Vec<Range>> {
        let mut all = self.first_items()?;
        for area in &self.more {
            all.extend(area.first_items()?);
        }
        Ok(all)
    }

    fn first_items(&self) -> VbaResult<Vec<Range>> {
        let (rows, columns) = (self.rows() as i64, self.columns() as i64);
        let line = |block: VbaResult<Range>, unit| block.map(|b| Range { unit, ..b });
        match self.unit {
            RangeUnit::Rows => (1..=rows).map(|i| line(self.block(i, 1, 1, columns), RangeUnit::Rows)).collect(),
            RangeUnit::Columns => (1..=columns).map(|i| line(self.block(1, i, rows, 1), RangeUnit::Columns)).collect(),
            RangeUnit::Cells => (1..=rows).flat_map(|r| (1..=columns).map(move |c| self.cell(r, c))).collect(),
        }
    }
}

/// The last row and column of a worksheet.
pub const MAX_ROWS: i64 = 1_048_576;
pub const MAX_COLUMNS: i64 = 16_384;

/// A VBA array: its bounds per dimension, its items with the first dimension
/// varying fastest (`a(1, 1), a(2, 1), …, a(1, 2)`, as VBA stores them and
/// `For Each` visits them), the declared element type, and whether it was
/// declared with bounds (`Dim a(3)`, fixed) or without (`Dim a()`, dynamic).
#[derive(Debug, Clone, PartialEq)]
pub struct Array {
    /// `(lower, upper)` per dimension. An array with no items has
    /// `upper = lower - 1` (`Split("")` is `0 To -1`); a dynamic array not yet
    /// dimensioned (or erased) has no dimensions.
    pub bounds: Vec<(i32, i32)>,
    pub items: Vec<Variant>,
    pub element: VbaType,
    pub fixed: bool,
}

impl Array {
    /// A one-dimensional Variant array from `lower` (`Array(…)` is `0 To n - 1`).
    pub fn from_items(lower: i32, items: Vec<Variant>) -> Self {
        let upper = lower + items.len() as i32 - 1;
        Self { bounds: vec![(lower, upper)], items, element: VbaType::Variant, fixed: false }
    }

    /// An array with these bounds, every item the element type's initial
    /// value. Error 9 for a dimension whose upper bound is below its lower one.
    pub fn with_bounds(bounds: Vec<(i32, i32)>, element: VbaType, fixed: bool) -> VbaResult<Self> {
        let mut len = 1usize;
        for &(lower, upper) in &bounds {
            if upper < lower {
                return Err(VbaError::subscript());
            }
            len = len.saturating_mul((i64::from(upper) - i64::from(lower) + 1) as usize);
        }
        Ok(Self { bounds, items: vec![element.initial(); len], element, fixed })
    }

    /// A dynamic array not dimensioned yet (`Dim a() As Long`).
    pub fn unallocated(element: VbaType) -> Self {
        Self { bounds: Vec::new(), items: Vec::new(), element, fixed: false }
    }

    pub fn dimensions(&self) -> usize {
        self.bounds.len()
    }

    /// The bounds of `dimension` (1-based, as `LBound(a, 2)`); error 9 when the
    /// array has no such dimension.
    pub fn bound(&self, dimension: usize) -> VbaResult<(i32, i32)> {
        dimension.checked_sub(1).and_then(|d| self.bounds.get(d)).copied().ok_or_else(VbaError::subscript)
    }

    /// The position in `items` of an element; error 9 outside the bounds.
    pub fn offset(&self, indexes: &[i32]) -> VbaResult<usize> {
        if indexes.len() != self.bounds.len() {
            return Err(VbaError::subscript());
        }
        let mut offset = 0usize;
        for (&index, &(lower, upper)) in indexes.iter().zip(&self.bounds).rev() {
            if index < lower || index > upper {
                return Err(VbaError::subscript());
            }
            offset = offset * (upper - lower + 1) as usize + (index - lower) as usize;
        }
        Ok(offset)
    }

    pub fn get(&self, indexes: &[i32]) -> VbaResult<&Variant> {
        let offset = self.offset(indexes)?;
        self.items.get(offset).ok_or_else(VbaError::subscript)
    }

    pub fn get_mut(&mut self, indexes: &[i32]) -> VbaResult<&mut Variant> {
        let offset = self.offset(indexes)?;
        self.items.get_mut(offset).ok_or_else(VbaError::subscript)
    }
}

/// VBA's `Currency`: a 64-bit integer scaled by 10,000, so four decimals are
/// exact (`0.1 + 0.2 = 0.3` is True in Currency).
#[derive(Debug, Clone, Copy, PartialEq, Eq, PartialOrd, Ord, Hash)]
pub struct Currency(pub i64);

impl Currency {
    pub const SCALE: i64 = 10_000;

    /// `CCur(x)`: rounded to four decimals, halves to even. Error 6 outside
    /// ±922,337,203,685,477.5807.
    ///
    /// The rounding is of the Double's exact binary value: 0.00005 is
    /// slightly more than a half ten-thousandth, so `CCur(0.00005)` is
    /// 0.0001, and 0.00015 slightly less, so `CCur(0.00015)` is also 0.0001.
    pub fn from_f64(x: f64) -> VbaResult<Self> {
        let scale = Self::SCALE as f64;
        let product = x * scale;
        // The rounding error of the product, exactly (product + error == x * 10000).
        let error = x.mul_add(scale, -product);
        let scaled = if (product - product.trunc()).abs() == 0.5 && error != 0.0 {
            if error > 0.0 {
                product.ceil()
            } else {
                product.floor()
            }
        } else {
            product.round_ties_even()
        };
        // 2^63 is the first value past i64::MAX (i64::MAX itself is not a Double).
        if !scaled.is_finite() || scaled >= 9_223_372_036_854_775_808.0 || scaled < -9_223_372_036_854_775_808.0 {
            return Err(VbaError::overflow());
        }
        Ok(Self(scaled as i64))
    }

    pub fn to_f64(self) -> f64 {
        self.0 as f64 / Self::SCALE as f64
    }

    /// All its digits, with a point.
    pub(crate) fn to_text(self) -> String {
        let (all, scale) = (self.0.unsigned_abs(), Self::SCALE.unsigned_abs());
        let sign = if self.0 < 0 { "-" } else { "" };
        let text = format!("{sign}{}.{:04}", all / scale, all % scale);
        text.trim_end_matches('0').trim_end_matches('.').to_string()
    }
}

/// `VarType` numbers.
pub mod var_type {
    pub const EMPTY: i32 = 0;
    pub const DECIMAL: i32 = 14;
    pub const NULL: i32 = 1;
    pub const INTEGER: i32 = 2;
    pub const LONG: i32 = 3;
    pub const SINGLE: i32 = 4;
    pub const DOUBLE: i32 = 5;
    pub const CURRENCY: i32 = 6;
    pub const DATE: i32 = 7;
    pub const STRING: i32 = 8;
    pub const OBJECT: i32 = 9;
    pub const ERROR: i32 = 10;
    pub const BOOLEAN: i32 = 11;
    pub const VARIANT: i32 = 12;
    pub const BYTE: i32 = 17;
    pub const LONG_LONG: i32 = 20;
    pub const USER_DEFINED_TYPE: i32 = 36;
    pub const ARRAY: i32 = 8192;
}

impl Variant {
    /// `VarType(v)`. An array is `vbArray` plus its element type (8204 for
    /// Variants).
    pub fn var_type(&self) -> i32 {
        use var_type::*;
        match self {
            Variant::Empty => EMPTY,
            Variant::Null => NULL,
            Variant::Boolean(_) => BOOLEAN,
            Variant::Byte(_) => BYTE,
            Variant::Integer(_) => INTEGER,
            Variant::Long(_) => LONG,
            Variant::LongLong(_) => LONG_LONG,
            Variant::Single(_) => SINGLE,
            Variant::Double(_) => DOUBLE,
            Variant::Currency(_) => CURRENCY,
            Variant::Decimal(_) => DECIMAL,
            Variant::Date(_) => DATE,
            Variant::String(_) => STRING,
            Variant::Error(_) | Variant::Missing => ERROR,
            Variant::Array(a) => ARRAY + a.element.var_type(),
            // With a default member, that of its value.
            Variant::Object(Object::Instance(instance)) => match instance.default_value() {
                Ok(value) if !matches!(value, Variant::Object(_)) => value.var_type(),
                _ => OBJECT,
            },
            Variant::Object(_) => OBJECT,
            Variant::Record(_) => USER_DEFINED_TYPE,
        }
    }

    /// `TypeName(v)`: "Long()" for an array of Longs.
    pub fn type_name(&self) -> String {
        match self {
            Variant::Array(a) => format!("{}()", a.element.name()),
            Variant::Record(r) => r.name.to_string(),
            other => other.scalar_type_name().to_string(),
        }
    }

    fn scalar_type_name(&self) -> &'static str {
        match self {
            Variant::Empty => "Empty",
            Variant::Null => "Null",
            Variant::Boolean(_) => "Boolean",
            Variant::Byte(_) => "Byte",
            Variant::Integer(_) => "Integer",
            Variant::Long(_) => "Long",
            Variant::LongLong(_) => "LongLong",
            Variant::Single(_) => "Single",
            Variant::Double(_) => "Double",
            Variant::Currency(_) => "Currency",
            Variant::Decimal(_) => "Decimal",
            Variant::Date(_) => "Date",
            Variant::String(_) => "String",
            Variant::Error(_) | Variant::Missing => "Error",
            Variant::Array(_) => "Variant()",
            Variant::Record(_) => "Record",
            Variant::Object(Object::Nothing) => "Nothing",
            Variant::Object(Object::Range(_)) => "Range",
            Variant::Object(Object::Dictionary(_)) => "Dictionary",
            Variant::Object(Object::Collection(_)) => "Collection",
            Variant::Object(Object::Worksheet(_)) => "Worksheet",
            Variant::Object(Object::Instance(instance)) => instance.class().name,
            Variant::Object(Object::RegExp(_)) => "RegExp",
            Variant::Object(Object::Matches(_)) => "MatchCollection",
            Variant::Object(Object::Match(_)) => "Match",
            Variant::Object(Object::SubMatches(_)) => "SubMatches",
            Variant::Object(Object::Application) => "Application",
            Variant::Object(Object::Workbook) => "Workbook",
            Variant::Object(Object::WorksheetFunction) => "WorksheetFunction",
            Variant::Object(Object::List(list)) => list.type_name(),
            Variant::Object(Object::Name(_)) => "Name",
            Variant::Object(Object::Net(net)) => net.type_name(),
            Variant::Object(Object::FileSystem) => "FileSystemObject",
            Variant::Object(Object::TextStream(_)) => "TextStream",
            Variant::Object(Object::Attached(attached)) => attached.type_name(),
            Variant::Object(Object::Sort(sort)) => sort.type_name(),
            Variant::Object(Object::Shape(shape)) => shape.type_name(),
            Variant::Object(Object::Drawing(drawing)) => drawing.type_name(),
            Variant::Object(Object::Ribbon(ribbon)) => ribbon.type_name(),
        }
    }

    pub fn is_null(&self) -> bool {
        matches!(self, Variant::Null)
    }

    /// The value a plain assignment (`x = r`) takes: a Range's `.Value`,
    /// anything else itself.
    pub fn default_value(&self) -> Variant {
        match self {
            // An unread Range whose cells can't be read is `#REF!`, not blank.
            Variant::Object(Object::Range(range)) => match range.loaded() {
                // Money too big for a Currency: what uses it raises the error.
                Ok(range) => range.value().unwrap_or_else(|_| self.clone()),
                Err(_) if crate::range::current(range).is_err() => self.clone(),
                Err(_) => Variant::Error(2023),
            },
            // One without a default member, or whose default member fails, stays the
            // object: what uses it asks again and raises the error.
            Variant::Object(Object::Instance(instance)) => instance.default_value().unwrap_or_else(|_| self.clone()),
            Variant::Object(Object::Match(found)) => found.value(),
            Variant::Object(Object::List(list)) => list.name().unwrap_or_else(|_| self.clone()),
            Variant::Object(Object::Name(name)) => name.refers_to(),
            Variant::Object(Object::Application) => Variant::from("Microsoft Excel"),
            other => other.clone(),
        }
    }

    /// Why an object can't be used as a value: error 438 (or the error of its
    /// default member) for a class module's or a RegExp, 450 for a collection,
    /// whose default member needs an argument, 13 for any other value.
    pub(crate) fn not_a_value(&self) -> VbaError {
        match self {
            Variant::Object(Object::Instance(instance)) => {
                instance.default_value().err().unwrap_or_else(VbaError::type_mismatch)
            }
            Variant::Object(Object::Range(range)) => crate::range::current(range).err().unwrap_or_else(VbaError::type_mismatch),
            Variant::Object(Object::Drawing(drawing)) => drawing.not_a_value(),
            Variant::Object(Object::RegExp(_) | Object::WorksheetFunction | Object::Attached(_) | Object::Sort(_) | Object::Shape(_) | Object::Ribbon(_)) => VbaError::new(crate::objects::NO_SUCH_MEMBER),
            Variant::Object(
                Object::Dictionary(_) | Object::Collection(_) | Object::Matches(_) | Object::SubMatches(_),
            ) => VbaError::new(crate::objects::WRONG_ARGUMENTS),
            Variant::Object(Object::Net(_)) => VbaError::invalid_call(),
            _ => VbaError::type_mismatch(),
        }
    }
}

impl From<f64> for Variant {
    fn from(x: f64) -> Self {
        Variant::Double(x)
    }
}

impl From<i16> for Variant {
    fn from(x: i16) -> Self {
        Variant::Integer(x)
    }
}

impl From<i32> for Variant {
    fn from(x: i32) -> Self {
        Variant::Long(x)
    }
}

impl From<i64> for Variant {
    fn from(x: i64) -> Self {
        Variant::LongLong(x)
    }
}

impl From<bool> for Variant {
    fn from(x: bool) -> Self {
        Variant::Boolean(x)
    }
}

impl From<&str> for Variant {
    fn from(x: &str) -> Self {
        Variant::String(VbaString::from(x))
    }
}

impl From<String> for Variant {
    fn from(x: String) -> Self {
        Variant::String(VbaString::from(x))
    }
}

impl From<VbaString> for Variant {
    fn from(x: VbaString) -> Self {
        Variant::String(x)
    }
}
