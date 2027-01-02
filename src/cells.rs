//! What the workbook's file says of its cells besides their values, for
//! converted code: formulas (`r.Formula`), number formats (`r.Text`), colours
//! and fonts (`r.Interior`, `r.Font`), hidden rows and columns, merged cells,
//! comments and hyperlinks. All as the workbook was saved, except that a
//! constant's `Formula` and every `Text` are of the cell's current value.

mod validity;

use std::borrow::Cow;
use std::collections::HashMap;
use std::sync::atomic::{AtomicU64, Ordering};
use std::sync::Arc;

use crate::boundary::{excel_error, from_value, to_cell_value};
use crate::error::{VbaError, VbaResult};
use crate::live::{faces, Shift};
use crate::format::rounded;
use crate::objects::{self, NO_SUCH_MEMBER};
use crate::range;
use crate::settings;
use crate::variant::{Array, Object, Range, Sheet, Variant, Worksheet, MAX_COLUMNS, MAX_ROWS};
use codcel_calculation_engine::value::Value;

/// First row and column, last row and column, from 1.
type Area = (u32, u32, u32, u32);

pub(crate) const NONE: i32 = -4142;
pub(crate) const AUTOMATIC: i32 = -4105;

/// A colour as Excel gives it: None when automatic.
#[derive(Debug, Clone, Copy, PartialEq, Default)]
pub(crate) struct Color {
    /// `0xRRGGBB`.
    pub(crate) rgb: Option<u32>,
    pub(crate) theme: Option<i32>,
    pub(crate) tint: f64,
    /// The `ColorIndex` a macro gave: two of the palette's colours can be the same.
    pub(crate) index: Option<i32>,
}

#[derive(Debug, Clone, PartialEq)]
pub(crate) struct Style {
    number_format: String,
    pub(crate) fill: Color,
    pub(crate) pattern: i32,
    pub(crate) font: Color,
    pub(crate) bold: bool,
    pub(crate) italic: bool,
    pub(crate) underline: i32,
    pub(crate) strikethrough: bool,
    pub(crate) size: f64,
    pub(crate) name: String,
    pub(crate) horizontal: i32,
    pub(crate) vertical: i32,
    pub(crate) wrap: bool,
    locked: bool,
    /// Typed after a `'`.
    pub(crate) quoted: bool,
    /// What isn't known of it after a macro changed it, as `live::faces` has it.
    pub(crate) unknown: u8,
}

impl Default for Style {
    fn default() -> Self {
        Style {
            number_format: "General".to_string(),
            fill: Color::default(),
            pattern: NONE,
            font: Color::default(),
            bold: false,
            italic: false,
            underline: NONE,
            strikethrough: false,
            size: 11.0,
            name: String::new(),
            horizontal: 1,
            vertical: -4107,
            wrap: false,
            locked: true,
            quoted: false,
            unknown: 0,
        }
    }
}

impl Style {
    /// Whether cells with it look the same, but for their number formats.
    pub(crate) fn looks_as(&self, other: &Style) -> bool {
        *self == Style { number_format: self.number_format.clone(), locked: self.locked, quoted: self.quoted, ..other.clone() }
    }
}

#[derive(Debug, Clone, Default)]
pub(crate) struct Note {
    /// None for one that a macro has added, which has the user's name.
    author: Option<String>,
    pub(crate) text: String,
    /// Its box stays on the sheet.
    pub(crate) visible: bool,
    /// Which comment it is, wherever its cell goes.
    pub(crate) id: u64,
}

/// Whether they say the same, whichever comments they are.
impl PartialEq for Note {
    fn eq(&self, other: &Note) -> bool {
        (&self.author, &self.text, self.visible) == (&other.author, &other.text, other.visible)
    }
}

impl Note {
    pub(crate) fn new(author: Option<String>, text: &str) -> Note {
        static NEXT: AtomicU64 = AtomicU64::new(1);
        Note { author, text: text.to_string(), visible: false, id: NEXT.fetch_add(1, Ordering::Relaxed) }
    }

    /// Another comment like it.
    pub(crate) fn copied(&self) -> Note {
        Note { visible: self.visible, ..Note::new(self.author.clone(), &self.text) }
    }
}

#[derive(Debug, Clone, PartialEq, Default)]
pub(crate) struct Link {
    pub(crate) area: Area,
    address: String,
    place: String,
    tip: String,
}

/// What may be entered in cells: a rule of data validation, as calamine's `rule` line has it.
#[derive(Debug, Clone, PartialEq, Default)]
pub(crate) struct Rule {
    areas: Vec<Area>,
    /// The kind, the style and the operator, by the names the file has.
    kinds: [String; 3],
    /// Blanks may stay, the list shows its arrow, and the two messages show.
    flags: [bool; 4],
    formulas: [String; 2],
    messages: [String; 4],
}

#[derive(Debug, Clone, PartialEq, Default)]
struct SheetCells {
    name: String,
    /// The colour of its tab.
    tab: Option<Color>,
    visible: i32,
    /// What is protected and allowed, and the hash of the password.
    protection: Option<(String, String)>,
    /// Some users may edit ranges of it while it is protected.
    edit_ranges: bool,
    /// Macros can change protected sheets from the start.
    macros_may: bool,
    /// The hash of the password the workbook's structure is protected with.
    structure: Option<String>,
    formulas: HashMap<(u32, u32), String>,
    /// The areas one formula fills, and whether it spilled into them.
    arrays: Vec<(Area, bool)>,
    palette: Vec<u32>,
    styles: HashMap<u32, Style>,
    looks: Vec<(Area, u32)>,
    rows: Vec<(u32, u32, u32)>,
    columns: Vec<(u32, u32, u32)>,
    /// First and last column and their width; 0 and 0 for the others.
    widths: Vec<(u32, u32, f64)>,
    hidden_rows: Vec<(u32, u32)>,
    hidden_columns: Vec<(u32, u32)>,
    /// Runs of rows and of columns that are in groups, and their level.
    grouped_rows: Vec<(u32, u32, u32)>,
    grouped_columns: Vec<(u32, u32, u32)>,
    /// Whether the totals of groups are above their rows, and to the left of their columns.
    totals_first: (bool, bool),
    /// The names of the workbook that VBA functions its formulas call read, in lower case; `*` for any.
    reads_names: Vec<String>,
    /// The formulas of the columns of its tables: the table, the column from 0 and the formula.
    calculated: Vec<(String, usize, String)>,
    /// The cells of its filter, and whether it was saved with criteria.
    filter: Option<(Area, bool)>,
    /// Those of its tables, with the table's name.
    table_filters: Vec<(Area, bool, String)>,
    /// The numbers the file has for the tables, which Excel names new ones by.
    table_ids: Vec<(u32, String)>,
    /// The tables whose row of totals was hidden when the workbook was saved.
    had_totals: Vec<String>,
    /// The comments of its tables, by their names, and those of the workbook's names.
    table_comments: Vec<(String, String)>,
    name_comments: Vec<(String, String)>,
    merged: Vec<Area>,
    notes: Vec<((u32, u32), Note)>,
    links: Vec<Link>,
    rules: Vec<Rule>,
    /// Cells whose rule isn't known after what a macro did.
    without_rules: Vec<Area>,
    /// A macro inserted or deleted cells.
    is_shifted: bool,
    /// The last row and column anything here is said of.
    last: (u32, u32),
}

/// The cells of the workbook's sheets, besides their values.
#[derive(Debug, Clone, PartialEq, Default)]
pub struct CellFacts {
    sheets: Vec<Arc<SheetCells>>,
}

/// `xlSheetVisible`.
const VISIBLE: i32 = -1;

/// The last row and column of a sheet.
const LAST: (u32, u32) = (MAX_ROWS as u32, MAX_COLUMNS as u32);

fn unescape(text: &str) -> String {
    let mut out = String::with_capacity(text.len());
    let mut chars = text.chars();
    while let Some(c) = chars.next() {
        match (c, if c == '\\' { chars.next() } else { None }) {
            ('\\', Some('t')) => out.push('\t'),
            ('\\', Some('n')) => out.push('\n'),
            ('\\', Some('r')) => out.push('\r'),
            ('\\', Some(other)) => out.push(other),
            (c, _) => out.push(c),
        }
    }
    out
}

impl CellFacts {
    /// Reads the lines `calamine::CellFacts::lines` writes, each sheet's after
    /// a line `sheet`, its name and its `Visible`.
    pub fn read(text: &str) -> CellFacts {
        let mut sheets: Vec<SheetCells> = Vec::new();
        for line in text.lines() {
            let fields: Vec<&str> = line.split('\t').collect();
            if fields[0] == "sheet" {
                let visible = fields.get(2).and_then(|v| v.parse().ok()).unwrap_or(-1);
                sheets.push(SheetCells { name: unescape(fields.get(1).unwrap_or(&"")), visible, ..SheetCells::default() });
            } else if let Some(sheet) = sheets.last_mut() {
                sheet.read(&fields);
            }
        }
        CellFacts { sheets: sheets.into_iter().map(Arc::new).collect() }
    }
}

impl CellFacts {
    /// The number format of a cell as saved; None for a sheet nothing is known of.
    pub(crate) fn number_format(&self, sheet: &str, row: u32, column: u32) -> Option<String> {
        let sheet = self.sheets.iter().find(|s| s.name.eq_ignore_ascii_case(sheet))?;
        Some(sheet.style(row, column).number_format)
    }

    /// The formula a cell was saved with, with its `=`; None for the cells one spilled into.
    pub(crate) fn formula_text(&self, sheet: &str, row: u32, column: u32) -> Option<String> {
        self.sheet(sheet)?.formula(row, column).map(|(formula, _)| format!("={formula}"))
    }

    /// Every formula, with its sheet.
    pub(crate) fn formulas(&self) -> impl Iterator<Item = (&str, &str)> {
        self.sheets.iter().flat_map(|s| s.formulas.values().map(|formula| (s.name.as_str(), formula.as_str())))
    }

    /// Every formula, with its sheet and its cell.
    pub(crate) fn formula_cells(&self) -> impl Iterator<Item = (&str, (u32, u32), &str)> {
        self.sheets.iter().flat_map(|s| s.formulas.iter().map(|(at, formula)| (s.name.as_str(), *at, formula.as_str())))
    }

    /// The cells of every array formula, with its sheet, and whether it was entered as one and doesn't spill.
    pub(crate) fn array_areas(&self) -> impl Iterator<Item = (&str, Area, bool)> {
        self.sheets.iter().flat_map(|s| s.arrays.iter().map(|(area, dynamic)| (s.name.as_str(), *area, !dynamic)))
    }

    /// `Visible` of a sheet, which a new one is.
    pub(crate) fn visible(&self, sheet: &str) -> i32 {
        self.sheet(sheet).map_or(VISIBLE, |s| s.visible)
    }

    pub(crate) fn has_notes(&self, sheet: &str) -> bool {
        self.sheet(sheet).is_some_and(|s| !s.notes.is_empty())
    }

    pub(crate) fn merged(&self, sheet: &str) -> Vec<Area> {
        self.sheet(sheet).map(|s| s.merged.clone()).unwrap_or_default()
    }

    /// The cells with a format of their own.
    pub(crate) fn styled(&self, sheet: &str) -> Vec<Area> {
        self.sheet(sheet).map(|s| s.looks.iter().filter(|(_, style)| *style != 0).map(|(area, _)| *area).collect()).unwrap_or_default()
    }

    /// Whether whole rows or columns have a format of their own.
    pub(crate) fn has_styled_lines(&self, sheet: &str) -> bool {
        self.sheet(sheet).is_some_and(|s| s.rows.iter().chain(&s.columns).any(|(.., style)| *style != 0))
    }

    /// How a cell looks, without what a macro changed.
    pub(crate) fn face(&self, sheet: &str, at: (u32, u32)) -> Style {
        self.sheet(sheet).filter(|s| !s.styles.is_empty()).map_or_else(|| self.normal(sheet), |s| s.style(at.0, at.1))
    }

    /// The colour a sheet's tab was saved with.
    pub(crate) fn tab(&self, sheet: &str) -> Option<Color> {
        self.sheet(sheet)?.tab
    }

    /// The `ColorIndex` of a colour.
    pub(crate) fn nearest(&self, sheet: &str, rgb: u32) -> i32 {
        self.sheet(sheet).map_or_else(|| SheetCells::default().nearest(rgb), |s| s.nearest(rgb))
    }

    /// How a cell without a format looks.
    pub(crate) fn normal(&self, sheet: &str) -> Style {
        let own = self.sheet(sheet).and_then(|s| s.styles.get(&0));
        own.or_else(|| self.sheets.iter().find_map(|s| s.styles.get(&0))).cloned().unwrap_or_default()
    }

    /// The colour `ColorIndex` 1 to 56 gives.
    pub(crate) fn in_palette(&self, sheet: &str, index: i32) -> Option<u32> {
        let own = self.sheet(sheet).map(|s| &s.palette).filter(|palette| palette.len() == 56);
        own.map_or(&PALETTE[..], Vec::as_slice).get(usize::try_from(index).ok()?.checked_sub(1)?).copied()
    }

    /// The number the file has for a table.
    pub(crate) fn table_id(&self, table: &str) -> Option<u32> {
        self.sheets.iter().flat_map(|sheet| &sheet.table_ids).find(|(_, name)| name == table).map(|(id, _)| *id)
    }

    /// `ListObject.Comment` of the table with this number, 0 where it has none, and this name.
    pub(crate) fn table_comment(&self, id: u32, table: &str) -> &str {
        let mut ids = self.sheets.iter().flat_map(|sheet| &sheet.table_ids).peekable();
        let saved = if id == 0 || ids.peek().is_none() { Some(table) } else { ids.find(|(own, _)| *own == id).map(|(_, name)| name.as_str()) };
        let mut comments = self.sheets.iter().flat_map(|sheet| &sheet.table_comments);
        comments.find(|(name, _)| Some(name.as_str()) == saved).map_or("", |(_, comment)| comment)
    }

    /// `Name.Comment` of a name, as [`crate::facts::Facts::names`] has it.
    pub(crate) fn name_comment(&self, name: &str) -> &str {
        let mut comments = self.sheets.iter().flat_map(|sheet| &sheet.name_comments);
        comments.find(|(own, _)| own.eq_ignore_ascii_case(name)).map_or("", |(_, comment)| comment)
    }

    pub(crate) fn had_totals(&self, table: &str) -> bool {
        self.sheets.iter().any(|sheet| sheet.had_totals.iter().any(|name| name == table))
    }

    /// The formula a table's column has for new rows, as the file has it.
    pub(crate) fn calculated(&self, table: &str, column: usize) -> Option<String> {
        let mut all = self.sheets.iter().flat_map(|sheet| &sheet.calculated);
        all.find(|(name, at, _)| name == table && *at == column).map(|(.., formula)| formula.clone())
    }

    /// How a sheet was saved protected.
    pub(crate) fn protection(&self, sheet: &str) -> Option<crate::live::Protection> {
        self.sheet(sheet)?.protection.as_ref().map(|(flags, hash)| crate::live::Protection::saved(flags, hash, self.macros_may()))
    }

    /// Whether `Workbook_Open` protects the sheets with `UserInterfaceOnly`.
    pub(crate) fn macros_may(&self) -> bool {
        self.sheets.iter().any(|sheet| sheet.macros_may)
    }

    /// Whether some users may edit ranges of the sheet while it is protected.
    pub(crate) fn has_edit_ranges(&self, sheet: &str) -> bool {
        self.sheet(sheet).is_some_and(|sheet| sheet.edit_ranges)
    }

    /// The hash of the password the workbook's structure is protected with; empty for none.
    pub(crate) fn structure(&self) -> Option<&str> {
        self.sheets.iter().find_map(|sheet| sheet.structure.as_deref())
    }

    /// `Locked` of a cell, which a new one has.
    pub(crate) fn is_locked(&self, sheet: &str, row: u32, column: u32) -> bool {
        self.sheet(sheet).is_none_or(|s| s.style(row, column).locked)
    }

    /// Whether some cell isn't locked.
    pub(crate) fn has_unlocked(&self) -> bool {
        self.sheets.iter().any(|sheet| sheet.styles.values().any(|style| !style.locked))
    }

    /// The last row and column with a format of their own: those after them are all like the next.
    pub(crate) fn last_look(&self, sheet: &str) -> (u32, u32) {
        let Some(sheet) = self.sheet(sheet) else { return (0, 0) };
        // A whole row or column goes on as it starts.
        let of = |first: u32, last: u32, most: u32| if last == most { first } else { last };
        let rows = sheet.looks.iter().map(|(a, _)| of(a.0, a.2, LAST.0)).chain(sheet.rows.iter().map(|(a, b, _)| of(*a, *b, LAST.0)));
        let columns = sheet.looks.iter().map(|(a, _)| of(a.1, a.3, LAST.1)).chain(sheet.columns.iter().map(|(a, b, _)| of(*a, *b, LAST.1)));
        (rows.max().unwrap_or(0), columns.max().unwrap_or(0))
    }

    /// Whether a VBA function that a formula calls may read a name, given in lower case.
    pub(crate) fn reads_name(&self, name: &str) -> bool {
        self.sheets.iter().flat_map(|sheet| &sheet.reads_names).any(|read| read == name || read == "*")
    }

    /// The facts with a sheet `to` that looks as `from`. Its formulas are those a macro writes.
    pub(crate) fn with_copy(&self, from: &str, to: &str) -> CellFacts {
        let mut sheets = self.sheets.clone();
        sheets.retain(|sheet| sheet.name != to);
        if let Some(sheet) = self.sheet(from) {
            let mut copy = SheetCells { name: to.to_string(), ..SheetCells::clone(sheet) };
            (copy.formulas, copy.arrays, copy.calculated) = Default::default();
            (copy.protection, copy.structure, copy.reads_names) = Default::default();
            copy.notes = copy.notes.iter().map(|(at, note)| (*at, note.copied())).collect();
            sheets.push(Arc::new(copy));
        }
        CellFacts { sheets }
    }

    pub(crate) fn notes(&self, sheet: &str) -> &[((u32, u32), Note)] {
        self.sheet(sheet).map_or(&[], |sheet| &sheet.notes)
    }

    pub(crate) fn links(&self, sheet: &str) -> &[Link] {
        self.sheet(sheet).map_or(&[], |sheet| &sheet.links)
    }

    /// None for a sheet of which nothing is known.
    pub(crate) fn notes_mut(&mut self, sheet: &str) -> Option<&mut Vec<((u32, u32), Note)>> {
        self.sheet_mut(sheet).map(|sheet| &mut sheet.notes)
    }

    /// Which rule cells have, when any has one, isn't known any more.
    pub(crate) fn forget_rules(&mut self, sheet: &str, areas: &[Area]) {
        if let Some(cells) = self.sheet_mut(sheet) {
            cells.without_rules.extend(areas);
        }
    }

    /// Whether a macro has inserted or deleted cells anywhere.
    pub(crate) fn is_shifted(&self) -> bool {
        self.sheets.iter().any(|sheet| sheet.is_shifted)
    }

    pub(crate) fn has_rules(&self) -> bool {
        self.sheets.iter().any(|sheet| !sheet.rules.is_empty() || !sheet.without_rules.is_empty())
    }

    /// The cells of a sheet that have a rule, in the order of the rules, and those of which it isn't known.
    pub(crate) fn ruled(&self, sheet: &str) -> (Vec<Area>, &[Area]) {
        self.sheet(sheet).map_or((Vec::new(), &[]), |s| (s.rules.iter().flat_map(|rule| rule.areas.iter().copied()).collect(), &s.without_rules))
    }

    /// None for a sheet of which nothing is known.
    pub(crate) fn links_mut(&mut self, sheet: &str) -> Option<&mut Vec<Link>> {
        self.sheet_mut(sheet).map(|sheet| &mut sheet.links)
    }

    fn sheet_mut(&mut self, sheet: &str) -> Option<&mut SheetCells> {
        if self.sheet(sheet).is_none() && crate::live::is_new(sheet) {
            self.sheets.push(Arc::new(SheetCells { name: sheet.to_string(), visible: VISIBLE, ..SheetCells::default() }));
        }
        let found = self.sheets.iter_mut().find(|s| s.name.eq_ignore_ascii_case(sheet))?;
        Some(Arc::make_mut(found))
    }

    /// The facts once cells of a sheet have moved. The formulas stay where they were saved.
    pub(crate) fn shifted(&self, sheet: &str, shift: &Shift) -> CellFacts {
        let moved = |s: &Arc<SheetCells>| if s.name.eq_ignore_ascii_case(sheet) { Arc::new(s.shifted(shift)) } else { s.clone() };
        CellFacts { sheets: self.sheets.iter().map(moved).collect() }
    }

    /// The text a cell shows with a value and a number format.
    pub(crate) fn text(&self, sheet: &str, at: (u32, u32), value: &Variant, format: &str) -> VbaResult<String> {
        let blank = || crate::live::is_new(sheet).then(|| Arc::new(SheetCells::default()));
        let cells = self.sheet(sheet).cloned().or_else(blank).ok_or_else(|| unknown(sheet))?;
        Ok(shown(value, format, cells.room(at.1)))
    }

    fn sheet(&self, name: &str) -> Option<&Arc<SheetCells>> {
        self.sheets.iter().find(|s| s.name.eq_ignore_ascii_case(name))
    }

    /// How many characters a column has room for.
    pub(crate) fn room(&self, sheet: &str, column: u32) -> usize {
        self.sheet(sheet).map_or_else(|| SheetCells::default().room(column), |s| s.room(column))
    }

    /// The formula a cell was saved with, in R1C1 form, as the formulas a macro writes have it; None for one that
    /// spills too.
    pub(crate) fn r1c1(&self, sheet: &str, row: u32, column: u32) -> Option<String> {
        let sheet = self.sheet(sheet)?;
        if let Some((area, dynamic)) = sheet.array_at(row, column) {
            let formula = sheet.formulas.get(&(area.0, area.1)).filter(|_| !dynamic || (area.0, area.1) == (row, column))?;
            return Some(crate::live::text_in_array(&relative(formula, area.0, area.1), *area, (row, column), *dynamic));
        }
        sheet.formulas.get(&(row, column)).map(|formula| relative(formula, row, column))
    }

    /// Whether a cell was saved without a formula, its own or an array's.
    pub(crate) fn is_constant(&self, sheet: &str, row: u32, column: u32) -> bool {
        self.sheet(sheet).is_none_or(|s| s.array_at(row, column).is_none() && !s.formulas.contains_key(&(row, column)))
    }

    /// The arrays of several cells entered as one formula.
    pub(crate) fn arrays(&self, sheet: &str) -> impl Iterator<Item = Area> + '_ {
        let is_several = |area: &Area| (area.0, area.1) != (area.2, area.3);
        let arrays = self.sheet(sheet).map_or(&[][..], |s| &s.arrays);
        arrays.iter().filter(|(_, dynamic)| !dynamic).map(|(area, _)| *area).filter(is_several)
    }

    /// The cells the dynamic array formulas filled when the workbook was saved, their own among them.
    pub(crate) fn dynamic(&self, sheet: &str) -> impl Iterator<Item = Area> + '_ {
        let arrays = self.sheet(sheet).map_or(&[][..], |s| &s.arrays);
        arrays.iter().filter(|(_, dynamic)| *dynamic).map(|(area, _)| *area)
    }

    /// Those of the one that is in a cell.
    pub(crate) fn dynamic_at(&self, sheet: &str, row: u32, column: u32) -> Option<Area> {
        self.dynamic(sheet).find(|area| (area.0, area.1) == (row, column))
    }

    pub(crate) fn is_dynamic(&self, sheet: &str, row: u32, column: u32) -> bool {
        self.dynamic_at(sheet, row, column).is_some()
    }

    /// Whether a cell was saved in an array of several cells, or with a dynamic array formula.
    pub(crate) fn is_in_array(&self, sheet: &str, row: u32, column: u32) -> bool {
        self.array_of(sheet, row, column).is_some() || self.is_dynamic(sheet, row, column)
    }

    /// The one of them that a cell is in.
    pub(crate) fn array_of(&self, sheet: &str, row: u32, column: u32) -> Option<Area> {
        self.arrays(sheet).find(|a| (a.0..=a.2).contains(&row) && (a.1..=a.3).contains(&column))
    }

    /// Whether a column is hidden.
    pub(crate) fn hides_column(&self, sheet: &str, column: u32) -> bool {
        self.sheet(sheet).is_some_and(|s| s.hidden_columns.iter().any(|(a, b)| (*a..=*b).contains(&column)))
    }

    fn hides_row(&self, sheet: &str, row: u32) -> bool {
        self.sheet(sheet).is_some_and(|s| s.hidden_rows.iter().any(|(a, b)| (*a..=*b).contains(&row)))
    }

    /// The rows and columns a sheet hides, and its filter.
    pub(crate) fn hidden(&self, sheet: &str) -> crate::live::Hidden {
        self.sheet(sheet).map_or_else(Default::default, |s| {
            let outline = crate::live::Outline::saved(&s.grouped_rows, &s.grouped_columns, s.totals_first);
            crate::live::Hidden::saved(&s.hidden_rows, &s.hidden_columns, s.filter, &s.table_filters).with_outline(outline)
        })
    }
}

impl SheetCells {
    fn read(&mut self, fields: &[&str]) {
        let text = |i: usize| unescape(fields.get(i).copied().unwrap_or(""));
        let number = |i: usize| fields.get(i).and_then(|f| f.parse::<u32>().ok()).unwrap_or(0);
        let whole = |i: usize| fields.get(i).and_then(|f| f.parse::<i32>().ok()).unwrap_or(0);
        let real = |i: usize| fields.get(i).and_then(|f| f.parse::<f64>().ok()).unwrap_or(0.0);
        let is = |i: usize| fields.get(i) == Some(&"true");
        let rgb = |i: usize| fields.get(i).and_then(|f| u32::from_str_radix(f, 16).ok());
        let color = |i: usize| Color { rgb: rgb(i), theme: fields.get(i + 1).and_then(|f| f.parse().ok()), tint: real(i + 2), index: None };
        let area = (number(1), number(2), number(3), number(4));
        let mut reached = (0, 0);
        match fields[0] {
            "formula" => {
                reached = (area.0, area.1);
                self.formulas.insert(reached, text(3));
            }
            "array" => {
                reached = (area.2, area.3);
                self.arrays.push((area, fields.get(5) == Some(&"dynamic")));
            }
            "tab" => self.tab = Some(color(1)),
            "palette" => self.palette = (1..fields.len()).filter_map(rgb).collect(),
            "style" => {
                let style = Style {
                    number_format: text(2),
                    fill: color(3),
                    pattern: whole(6),
                    font: color(7),
                    bold: is(10),
                    italic: is(11),
                    underline: whole(12),
                    strikethrough: is(13),
                    size: real(14),
                    name: text(15),
                    horizontal: whole(16),
                    vertical: whole(17),
                    wrap: is(18),
                    locked: is(19),
                    quoted: is(20),
                    unknown: 0,
                };
                self.styles.insert(number(1), style);
            }
            "cells" => {
                reached = (area.2, area.3);
                self.looks.push((area, number(5)));
            }
            "rows" => {
                reached = (number(2), 0);
                self.rows.push((number(1), number(2), number(3)));
            }
            "columns" => {
                reached = (0, number(2));
                self.columns.push((number(1), number(2), number(3)));
            }
            "width" => self.widths.push((number(1), number(2), real(3))),
            "hiddenrows" => self.hidden_rows.push((number(1), number(2))),
            "hiddencolumns" => self.hidden_columns.push((number(1), number(2))),
            "groupedrows" => self.grouped_rows.push((number(1), number(2), number(3))),
            "groupedcolumns" => self.grouped_columns.push((number(1), number(2), number(3))),
            "totalsabove" => self.totals_first.0 = true,
            "totalsleft" => self.totals_first.1 = true,
            "readsname" => self.reads_names.push(text(1)),
            "calculated" => self.calculated.push((text(1), number(2) as usize, text(3))),
            "filter" => self.filter = Some((area, is(5))),
            "tablefilter" => self.table_filters.push((area, is(5), text(6))),
            "tableid" => self.table_ids.push((number(1), text(2))),
            "hadtotals" => self.had_totals.push(text(1)),
            "tablecomment" => self.table_comments.push((text(1), text(2))),
            "namecomment" => self.name_comments.push((text(1), text(2))),
            "macrosmay" => self.macros_may = true,
            "editranges" => self.edit_ranges = true,
            "protection" => self.protection = Some((text(1), text(2))),
            "structure" => self.structure = Some(text(1)),
            "merged" => {
                reached = (area.2, area.3);
                self.merged.push(area);
            }
            "note" => self.notes.push(((area.0, area.1), Note { visible: text(5) == "shown", ..Note::new(Some(text(3)), &text(4)) })),
            "rule" => self.rules.push(Rule {
                kinds: [text(1), text(2), text(3)],
                flags: std::array::from_fn(|i| fields.get(4).and_then(|f| f.as_bytes().get(i)) == Some(&b'1')),
                formulas: [text(5), text(6)],
                messages: std::array::from_fn(|i| text(7 + i)),
                areas: (11..fields.len()).step_by(4).map(|i| (number(i), number(i + 1), number(i + 2), number(i + 3))).collect(),
            }),
            "link" => self.links.push(Link { area, address: text(5), place: text(6), tip: text(7) }),
            _ => {}
        }
        self.last = (self.last.0.max(reached.0), self.last.1.max(reached.1));
    }

    fn style(&self, row: u32, column: u32) -> Style {
        let holds = |a: &Area| a.0 <= row && row <= a.2 && a.1 <= column && column <= a.3;
        let line = |lines: &[(u32, u32, u32)], at: u32| {
            lines.iter().find(|(first, last, _)| (*first..=*last).contains(&at)).map(|(_, _, style)| *style)
        };
        let of_cell = self.looks.iter().find(|(area, _)| holds(area)).map(|(_, style)| *style);
        let number = of_cell.or_else(|| line(&self.rows, row)).or_else(|| line(&self.columns, column)).unwrap_or(0);
        self.styles.get(&number).cloned().unwrap_or_default()
    }

    fn shifted(&self, shift: &Shift) -> SheetCells {
        let mut now = SheetCells { is_shifted: true, ..self.clone() };
        if !shift.is_whole() {
            // The format of a row or a column stays with the cells that move out of it.
            now.looks.extend(now.rows.drain(..).map(|(first, last, style)| ((first, 1, last, LAST.1), style)));
            now.looks.extend(now.columns.drain(..).map(|(first, last, style)| ((1, first, LAST.0, last), style)));
        }
        // `looks` has whole rows and columns here, which stay whole where they are cut in two.
        now.looks = now.looks.iter().flat_map(|(area, style)| shift.pieces(*area).into_iter().map(move |area| (area, *style))).collect();
        now.merged = now.merged.iter().filter_map(|area| shift.moved(*area)).collect();
        let cell = |at: (u32, u32)| shift.moved((at.0, at.1, at.0, at.1)).map(|area| (area.0, area.1));
        now.notes = now.notes.into_iter().filter_map(|(at, note)| Some((cell(at)?, note))).collect();
        now.links = now.links.into_iter().filter_map(|link| Some(Link { area: shift.moved(link.area)?, ..link })).collect();
        let of_rules = |areas: &[Area]| areas.iter().filter_map(|area| shift.moved(*area)).collect::<Vec<_>>();
        for rule in &mut now.rules {
            rule.areas = of_rules(&rule.areas);
        }
        now.without_rules = of_rules(&now.without_rules);
        // New cells may take the rule of those before them.
        now.without_rules.extend(shift.new_cells().filter(|_| !now.rules.is_empty()));
        if shift.is_whole() {
            let is_rows = shift.is_of_rows();
            let line = |first: u32, last: u32| if is_rows { (first, 1, last, LAST.1) } else { (1, first, LAST.0, last) };
            let of = move |area: Area| if is_rows { (area.0, area.2) } else { (area.1, area.3) };
            let pieces = |first: u32, last: u32| shift.pieces(line(first, last)).into_iter().map(of);
            let lines = if is_rows { &mut now.rows } else { &mut now.columns };
            *lines = lines.iter().flat_map(|(first, last, style)| pieces(*first, *last).map(move |(a, b)| (a, b, *style))).collect();
            let hidden = if is_rows { &mut now.hidden_rows } else { &mut now.hidden_columns };
            *hidden = hidden.iter().filter_map(|(first, last)| shift.moved(line(*first, *last)).map(of)).collect();
            if !is_rows {
                let widths = now.widths.iter().flat_map(|(first, last, width)| {
                    // The width of the columns not listed.
                    let lines = if *first == 0 { vec![(0, 0)] } else { pieces(*first, *last).collect() };
                    lines.into_iter().map(move |(a, b)| (a, b, *width))
                });
                now.widths = widths.collect();
            }
        }
        now
    }

    /// How many characters a column has room for.
    fn room(&self, column: u32) -> usize {
        let width = |at: u32| self.widths.iter().find(|(first, last, _)| (*first..=*last).contains(&at)).map(|w| w.2);
        // All but the margin.
        (width(column).or_else(|| width(0)).unwrap_or(8.71) - 0.69).max(0.0) as usize
    }

    fn array_at(&self, row: u32, column: u32) -> Option<&(Area, bool)> {
        self.arrays.iter().find(|(a, _)| a.0 <= row && row <= a.2 && a.1 <= column && column <= a.3)
    }

    /// The formula of a cell, and whether it is one entered as an array.
    fn formula(&self, row: u32, column: u32) -> Option<(&str, bool)> {
        if let Some(formula) = self.formulas.get(&(row, column)) {
            let entered = self.array_at(row, column).is_some_and(|(_, dynamic)| !dynamic);
            return Some((formula, entered));
        }
        // The other cells of an array have its formula; those a formula spilled into have none.
        let (area, dynamic) = self.array_at(row, column)?;
        if *dynamic {
            return None;
        }
        self.formulas.get(&(area.0, area.1)).map(|f| (f.as_str(), true))
    }

    /// Excel's palette number (1 to 56) of the colour nearest to `rgb`.
    fn nearest(&self, rgb: u32) -> i32 {
        let palette = if self.palette.len() == 56 { &self.palette } else { &PALETTE.to_vec() };
        let parts = |c: u32| [c >> 16 & 255, c >> 8 & 255, c & 255];
        let far = |c: u32| parts(c).iter().zip(parts(rgb)).map(|(a, b)| a.abs_diff(b)).sum::<u32>();
        let nearest = (0..palette.len()).min_by_key(|i| far(palette[*i]));
        nearest.map_or(NONE, |i| i as i32 + 1)
    }
}

/// The colours of `ColorIndex` 1 to 56, as `0xRRGGBB`.
const PALETTE: [u32; 56] = [
    0x000000, 0xFFFFFF, 0xFF0000, 0x00FF00, 0x0000FF, 0xFFFF00, 0xFF00FF, 0x00FFFF, 0x800000, 0x008000, 0x000080,
    0x808000, 0x800080, 0x008080, 0xC0C0C0, 0x808080, 0x9999FF, 0x993366, 0xFFFFCC, 0xCCFFFF, 0x660066, 0xFF8080,
    0x0066CC, 0xCCCCFF, 0x000080, 0xFF00FF, 0xFFFF00, 0x00FFFF, 0x800080, 0x800000, 0x008080, 0x0000FF, 0x00CCFF,
    0xCCFFFF, 0xCCFFCC, 0xFFFF99, 0x99CCFF, 0xFF99CC, 0xCC99FF, 0xFFCC99, 0x3366FF, 0x33CCCC, 0x99CC00, 0xFFCC00,
    0xFF9900, 0xFF6600, 0x666699, 0x969696, 0x003366, 0x339966, 0x003300, 0x333300, 0x993300, 0x993366, 0x333399,
    0x333333,
];

/// A Range's first area, where it is, and what is known of its sheet.
struct Place<'a> {
    range: Cow<'a, Range>,
    area: Area,
    sheet: Arc<dyn Sheet>,
    cells: Arc<SheetCells>,
}

fn known(sheet: &Arc<dyn Sheet>) -> VbaResult<Arc<SheetCells>> {
    // A sheet the macro has added.
    let blank = || crate::live::is_new(sheet.key()).then(|| Arc::new(SheetCells { visible: VISIBLE, ..SheetCells::default() }));
    // Those of cells that a macro has moved are where the cells are now.
    if let Some(shown) = sheet.live().and_then(|live| live.shown_facts()) {
        return shown.sheet(sheet.key()).cloned().or_else(blank).ok_or_else(|| unknown(sheet.name()));
    }
    let facts = settings::current(|s| s.workbook.facts.clone());
    let found = facts.cells.sheets.iter().find(|s| s.name.eq_ignore_ascii_case(sheet.key()));
    found.cloned().or_else(blank).ok_or_else(|| unknown(sheet.name()))
}

fn unknown(sheet: &str) -> VbaError {
    VbaError::with_description(1004, format!("What the workbook says of the cells of {sheet} is not known"))
}

fn place(target: &Variant) -> VbaResult<Place<'_>> {
    let range = match target {
        Variant::Object(Object::Range(range)) => range,
        Variant::Object(object) if *object != Object::Nothing => return Err(VbaError::new(NO_SUCH_MEMBER)),
        other => return Err(range::not_a_range(other)),
    };
    let range = range::current(range)?;
    let (Some((top, left)), Some(sheet)) = (range.origin, range.sheet.clone()) else {
        return Err(VbaError::with_description(1004, "Where the Range's cells are is not known"));
    };
    let area = (top, left, top + range.rows().max(1) as u32 - 1, left + range.columns().max(1) as u32 - 1);
    Ok(Place { range, area, cells: known(&sheet)?, sheet })
}

/// [`place`], to read how its cells look: an error where a macro changed one of `what` in a way that isn't known.
fn styled(target: &Variant, what: u8) -> VbaResult<Place<'_>> {
    let place = place(target)?;
    if place.sheet.live().is_some() && place.each().iter().any(|(row, column)| place.face(*row, *column).unknown & what != 0) {
        return Err(VbaError::with_description(1004, "Codcel doesn't know how the cells look after what the macro did"));
    }
    Ok(place)
}

impl Place<'_> {
    /// How a cell looks, after what a macro changed.
    fn face(&self, row: u32, column: u32) -> Style {
        self.sheet.live().map_or_else(|| self.cells.style(row, column), |live| live.face(row, column))
    }

    /// What every cell gives; Null when they differ.
    fn faces<T: PartialEq + Into<Variant>>(&self, of: impl Fn(&Style) -> T) -> Variant {
        self.same(|row, column| of(&self.face(row, column))).map_or(Variant::Null, Into::into)
    }

    /// Whether a macro has changed the number format of one of the cells.
    fn is_reformatted(&self) -> bool {
        self.sheet.live().is_some_and(|live| self.each().iter().any(|(row, column)| live.is_reformatted(*row, *column)))
    }

    /// The formula of a cell, or the one a macro has written over it.
    fn formula(&self, row: u32, column: u32) -> Option<(Cow<'_, str>, bool)> {
        if let Some(new) = self.sheet.live().and_then(|live| live.new_formula(row, column, false)) {
            return Some((new.into(), self.sheet.live().is_some_and(|live| live.is_new_array(row, column))));
        }
        let gone = self.sheet.live().is_some_and(|live| live.is_overwritten(row, column));
        if gone { None } else { self.cells.formula(row, column).map(|(formula, entered)| (formula.into(), entered)) }
    }

    /// The cells of the array formula in a cell, its own or one a macro has written.
    fn array(&self, row: u32, column: u32) -> Option<Area> {
        let live = self.sheet.live();
        if live.is_some_and(|live| live.new_formula(row, column, false).is_some()) {
            return live.and_then(|live| live.new_array_area(row, column));
        }
        if live.is_some_and(|live| live.is_overwritten(row, column)) {
            return None;
        }
        self.cells.array_at(row, column).filter(|(_, dynamic)| !dynamic).map(|(area, _)| *area)
    }

    /// The cells that a dynamic array formula fills, of which this is one; None for one that fills only its own.
    fn spill(&self, row: u32, column: u32) -> Option<Area> {
        match self.sheet.live() {
            Some(live) => live.spill_of(row, column),
            None => self.cells.array_at(row, column).filter(|(_, dynamic)| *dynamic).map(|(area, _)| *area),
        }
        .filter(|area| (area.0, area.1) != (area.2, area.3))
    }

    /// The cell with the formula that fills this one, which has none itself.
    fn filled_by(&self, row: u32, column: u32) -> Option<(u32, u32)> {
        self.spill(row, column).map(|area| (area.0, area.1)).filter(|first| *first != (row, column))
    }

    /// Whether the cell has an array formula of either kind, or is filled by one.
    fn is_array_formula(&self, row: u32, column: u32) -> bool {
        let is_dynamic = || match self.sheet.live() {
            Some(live) => live.is_dynamic(row, column),
            None => self.cells.array_at(row, column).is_some_and(|(area, dynamic)| *dynamic && (area.0, area.1) == (row, column)),
        };
        self.formula(row, column).is_some_and(|(_, entered)| entered) || is_dynamic() || self.filled_by(row, column).is_some()
    }

    fn is_one(&self) -> bool {
        (self.area.0, self.area.1) == (self.area.2, self.area.3) && self.range.more.is_empty()
    }

    /// The Range's cells, all those past the last one with a fact standing as one.
    fn each(&self) -> Vec<(u32, u32)> {
        let areas = std::iter::once(self.area).chain(self.range.more.iter().filter_map(|r| {
            let (top, left) = r.origin?;
            Some((top, left, top + r.rows().max(1) as u32 - 1, left + r.columns().max(1) as u32 - 1))
        }));
        // A macro may have written beyond the cells saved.
        let written = self.sheet.live().and_then(|_| self.sheet.extent()).unwrap_or_default();
        let painted = self.sheet.live().map(|live| live.last_face()).unwrap_or_default();
        let last = (self.cells.last.0.max(written.0).max(painted.0), self.cells.last.1.max(written.1).max(painted.1));
        let mut cells = Vec::new();
        for (top, left, bottom, right) in areas {
            let bottom = bottom.min(top.max(last.0 + 1));
            let right = right.min(left.max(last.1 + 1));
            cells.extend((top..=bottom).flat_map(|row| (left..=right).map(move |column| (row, column))));
        }
        cells
    }

    /// What every cell gives; None when they differ.
    fn same<T: PartialEq>(&self, of: impl Fn(u32, u32) -> T) -> Option<T> {
        let mut cells = self.each().into_iter();
        let (row, column) = cells.next()?;
        let first = of(row, column);
        cells.all(|(row, column)| of(row, column) == first).then_some(first)
    }

    fn style<T: PartialEq + Into<Variant>>(&self, of: impl Fn(&Style) -> T) -> Variant {
        self.same(|row, column| of(&self.cells.style(row, column))).map_or(Variant::Null, Into::into)
    }

    /// Whether the formula of a rule may refer to other cells than when the workbook was saved: Excel has the new name of a
    /// sheet, and the new place of cells, in it.
    fn has_other_references(&self, formula: &str) -> bool {
        formula.contains('!') && settings::current(|s| s.workbook.sheets.iter().any(|sheet| sheet.key() != sheet.name()))
            || self.sheet.live().is_some_and(|live| live.cuts() > 0 || live.has_shifted())
    }

    /// A value for each cell, as `Value` gives them: one, or rows and columns.
    fn values(&self, of: impl Fn(u32, u32, &Variant) -> Variant) -> VbaResult<Variant> {
        let held = self.range.loaded()?;
        let blank = Variant::Empty;
        let (rows, columns) = (held.rows().max(1), held.columns().max(1));
        let value = |row: usize, column: usize| held.values.get(row).and_then(|r| r.get(column)).unwrap_or(&blank);
        let at = |row: usize, column: usize| of(self.area.0 + row as u32, self.area.1 + column as u32, value(row, column));
        if rows * columns == 1 {
            return Ok(at(0, 0));
        }
        let items = (0..columns).flat_map(|column| (0..rows).map(move |row| (row, column))).map(|(r, c)| at(r, c)).collect();
        let bounds = vec![(1, rows as i32), (1, columns as i32)];
        Ok(Variant::Array(Box::new(Array { bounds, items, element: crate::convert::VbaType::Variant, fixed: false })))
    }
}

/// A constant as `Formula` gives it, in the same way everywhere.
pub(crate) fn constant(value: &Variant) -> String {
    match value {
        Variant::Empty | Variant::Null | Variant::Missing => String::new(),
        Variant::Boolean(b) => if *b { "TRUE" } else { "FALSE" }.to_string(),
        Variant::Error(n) => excel_error(*n).display().to_string(),
        Variant::String(s) => s.to_string(),
        value => match crate::convert::c_dbl(value) {
            Ok(n) => number(n),
            Err(_) => String::new(),
        },
    }
}

/// A number with at most 15 digits, written out in full up to 21 characters.
fn number(n: f64) -> String {
    if n == 0.0 {
        return "0".to_string();
    }
    let short = format!("{:.14e}", n.abs());
    let (digits, exponent) = short.split_once('e').unwrap_or((&short, "0"));
    let exponent: i32 = exponent.parse().unwrap_or(0);
    let digits = digits.replace('.', "");
    let digits = digits.trim_end_matches('0');
    let sign = if n < 0.0 { "-" } else { "" };
    let full = if exponent < 0 {
        format!("0.{}{digits}", "0".repeat((-exponent - 1) as usize))
    } else if digits.len() as i32 <= exponent + 1 {
        format!("{digits}{}", "0".repeat((exponent + 1) as usize - digits.len()))
    } else {
        format!("{}.{}", &digits[..(exponent + 1) as usize], &digits[(exponent + 1) as usize..])
    };
    if full.len() <= 21 {
        return format!("{sign}{full}");
    }
    let (first, rest) = digits.split_at(1);
    let point = if rest.is_empty() { "" } else { "." };
    format!("{sign}{first}{point}{rest}E{}{:02}", if exponent < 0 { '-' } else { '+' }, exponent.abs())
}

/// `r.Formula`, `r.FormulaR1C1` (`r1c1`): a formula with its `=`, or the
/// constant as it would be typed.
pub fn formula(target: &Variant, r1c1: bool) -> VbaResult<Variant> {
    let place = place(target)?;
    let tables = crate::tables::tables_now();
    let shown = |formula: &str, at: (u32, u32)| crate::tables::as_shown(&tables, formula, place.sheet.name(), at);
    place.values(|row, column, value| {
        Variant::from(match place.formula(row, column) {
            Some((formula, _)) if r1c1 => {
                // The references of an array are those of its first cell.
                let (row, column) = place.array(row, column).map_or((row, column), |area| (area.0, area.1));
                format!("={}", relative(&shown(&formula, (row, column)), row, column))
            }
            Some((formula, _)) => format!("={}", shown(&formula, (row, column))),
            None if place.filled_by(row, column).is_some() => String::new(),
            None => constant(value),
        })
    })
}

/// `r.Formula2`: as `Formula`, with an `@` where that takes one cell of a range. An error where Codcel doesn't know
/// whether Excel shows one.
pub fn formula2(target: &Variant, r1c1: bool) -> VbaResult<Variant> {
    // That of a rule for what a cell takes.
    if let (Variant::Object(Object::Attached(_)), false) = (target, r1c1) {
        return objects::call(target, "formula2", vec![], vec![]);
    }
    let place = place(target)?;
    for (row, column) in place.each() {
        let Some((formula, _)) = place.formula(row, column) else { continue };
        if !place.is_array_formula(row, column) && !crate::live::has_no_at_sign(&formula, (row, column)) {
            let shown = format!("{}!{}{}", place.sheet.name(), range::column_letters(column), row);
            return Err(VbaError::with_description(1004, format!("Codcel doesn't know whether Formula2 of {shown} has an @")));
        }
    }
    formula(target, r1c1)
}

/// `r.SavedAsArray`: whether the cells have array formulas of either kind, or are filled by one.
pub fn saved_as_array(target: &Variant) -> VbaResult<Variant> {
    let place = place(target)?;
    Ok(place.same(|row, column| place.is_array_formula(row, column)).map_or(Variant::Null, Variant::Boolean))
}

/// `r.HasSpill`: whether the cells are among those that a dynamic array formula fills.
pub fn has_spill(target: &Variant) -> VbaResult<Variant> {
    let place = place(target)?;
    Ok(place.same(|row, column| place.spill(row, column).is_some()).map_or(Variant::Null, Variant::Boolean))
}

/// `r.SpillParent`: the cell with the formula that fills the first cell; Nothing without one.
pub fn spill_parent(target: &Variant) -> VbaResult<Variant> {
    let place = place(target)?;
    match (place.spill(place.area.0, place.area.1), place.range.sheet.as_ref()) {
        (Some(area), Some(sheet)) => crate::live::range_of(sheet, &[(area.0, area.1, area.0, area.1)]),
        _ => Ok(Variant::Object(Object::Nothing)),
    }
}

/// `r.SpillingToRange`: the cells that the formula in the first cell fills; Nothing without one, or when it fills only its own.
pub fn spilling_to(target: &Variant) -> VbaResult<Variant> {
    let place = place(target)?;
    let first = (place.area.0, place.area.1);
    match (place.spill(first.0, first.1).filter(|area| (area.0, area.1) == first), place.range.sheet.as_ref()) {
        (Some(area), Some(sheet)) => crate::live::range_of(sheet, &[area]),
        _ => Ok(Variant::Object(Object::Nothing)),
    }
}

/// `r.FormulaArray`: as `Formula` for one cell. For several with one formula each, Null when they aren't in one array.
pub fn formula_array(target: &Variant) -> VbaResult<Variant> {
    let place = place(target)?;
    if place.is_one() {
        // A cell that a formula fills has that.
        if let (Some(first), Some(sheet)) = (place.filled_by(place.area.0, place.area.1), place.range.sheet.as_ref()) {
            return formula(&crate::live::range_of(sheet, &[(first.0, first.1, first.0, first.1)])?, false);
        }
        return formula(target, false);
    }
    let cells = place.each();
    let first = cells.first().and_then(|at| place.array(at.0, at.1));
    if first.is_some() && cells.iter().all(|at| place.array(at.0, at.1) == first) {
        let sheet = place.range.sheet.as_ref().ok_or_else(range::application_error)?;
        let one = crate::live::range_of(sheet, &[(place.area.0, place.area.1, place.area.0, place.area.1)])?;
        return formula(&one, false);
    }
    Ok(Variant::Null)
}

/// `r.CurrentArray`: the cells of the array formula that the first cell is in. In a function called from a cell,
/// Excel gives the Range itself.
pub fn current_array(target: &Variant) -> VbaResult<Variant> {
    let place = place(target)?;
    if place.sheet.live().is_none_or(|live| live.is_calculating()) {
        return itself(target);
    }
    let sheet = place.range.sheet.as_ref();
    match (place.array(place.area.0, place.area.1), sheet) {
        (Some(area), Some(sheet)) => crate::live::range_of(sheet, &[area]),
        _ => Err(VbaError::with_description(1004, "No cells were found.")),
    }
}

/// `r.HasFormula`; `r.HasArray` (`array`). Null when some cells do and some don't.
pub fn has_formula(target: &Variant, array: bool) -> VbaResult<Variant> {
    let place = place(target)?;
    let has = |row, column| place.formula(row, column).is_some_and(|(_, entered)| entered || !array);
    Ok(place.same(has).map_or(Variant::Null, Variant::Boolean))
}

/// `WorksheetFunction.IsFormula(r)`: of the first cell.
pub fn is_formula(target: &Variant) -> VbaResult<Variant> {
    let place = place(target)?;
    Ok(Variant::Boolean(place.formula(place.area.0, place.area.1).is_some()))
}

/// A formula's references written from the cell it is in: `A1` in B2 is `R[-1]C[-1]`.
pub(crate) fn relative(formula: &str, row: u32, column: u32) -> String {
    let chars: Vec<char> = formula.chars().collect();
    let mut out = String::with_capacity(formula.len() + 16);
    let mut at = 0;
    let part_of_name = |c: char| c.is_alphanumeric() || matches!(c, '_' | '.' | '\\' | '?');
    while at < chars.len() {
        let c = chars[at];
        if matches!(c, '"' | '\'') {
            let end = chars[at + 1..].iter().position(|d| *d == c).map_or(chars.len(), |n| at + 2 + n);
            out.extend(&chars[at..end]);
            at = end;
        } else if c == '[' {
            // A table's columns, or another workbook.
            let mut depth = 0;
            while at < chars.len() {
                depth += i32::from(chars[at] == '[') - i32::from(chars[at] == ']');
                out.push(chars[at]);
                at += 1;
                if depth == 0 {
                    break;
                }
            }
        } else if part_of_name(c) || c == '$' {
            let word_end = |from: usize| from + chars[from..].iter().take_while(|c| part_of_name(**c) || **c == '$').count();
            let end = word_end(at);
            let word: String = chars[at..end].iter().collect();
            let next = chars.get(end).copied();
            let after = if next == Some(':') { word_end(end + 1) } else { end };
            let second: String = chars.get(end + 1..after).unwrap_or_default().iter().collect();
            let called = |at: usize| matches!(chars.get(at), Some('(' | '!'));
            let (r, c) = (i64::from(row), i64::from(column));
            match (cell(&word), lines(&word, &second)) {
                (_, Some(whole)) if !called(after) => {
                    out.push_str(&whole.shown(r, c));
                    at = after;
                    continue;
                }
                (Some(cell), _) if !called(end) => out.push_str(&cell.shown(r, c)),
                _ => out.push_str(&word),
            }
            at = end;
        } else {
            out.push(c);
            at += 1;
        }
    }
    out
}

/// A row or column of a reference, and whether it has a `$`.
#[derive(Clone, Copy, PartialEq)]
struct Line(i64, bool);

impl Line {
    fn shown(self, letter: char, from: i64) -> String {
        match (self.1, self.0 - from) {
            (true, _) => format!("{letter}{}", self.0),
            (false, 0) => letter.to_string(),
            (false, by) => format!("{letter}[{by}]"),
        }
    }
}

struct CellPlace(Line, Line);

impl CellPlace {
    fn shown(&self, row: i64, column: i64) -> String {
        format!("{}{}", self.0.shown('R', row), self.1.shown('C', column))
    }
}

/// `$A` or `12`: a column or a row.
fn line(word: &str, column: bool) -> Option<Line> {
    let name = word.strip_prefix('$').unwrap_or(word);
    let number = if column {
        if name.is_empty() || name.len() > 3 || !name.bytes().all(|b| b.is_ascii_alphabetic()) {
            return None;
        }
        name.bytes().fold(0, |n, b| n * 26 + i64::from(b.to_ascii_uppercase() - b'A') + 1)
    } else {
        name.bytes().all(|b| b.is_ascii_digit()).then(|| name.parse().ok()).flatten()?
    };
    let most = if column { MAX_COLUMNS } else { MAX_ROWS };
    (1..=most).contains(&number).then_some(Line(number, word.starts_with('$')))
}

fn cell(word: &str) -> Option<CellPlace> {
    let digits = word.char_indices().skip(1).find(|(i, c)| c.is_ascii_digit() || (*c == '$' && *i > 0))?.0;
    let (column, row) = word.split_at(digits);
    Some(CellPlace(line(row, false)?, line(column, true)?))
}

/// `A:C` or `$2:$2`: whole columns or rows.
struct Lines(char, Line, Line);

impl Lines {
    fn shown(&self, row: i64, column: i64) -> String {
        let from = if self.0 == 'R' { row } else { column };
        let (first, last) = (self.1.shown(self.0, from), self.2.shown(self.0, from));
        if first == last { first } else { format!("{first}:{last}") }
    }
}

fn lines(first: &str, last: &str) -> Option<Lines> {
    if last.is_empty() {
        return None;
    }
    let of = |column: bool| Some((line(first, column)?, line(last, column)?));
    of(true).map(|(a, b)| Lines('C', a, b)).or_else(|| of(false).map(|(a, b)| Lines('R', a, b)))
}

/// `r.NumberFormat`: Null when the cells' differ.
pub fn number_format(target: &Variant) -> VbaResult<Variant> {
    let place = place(target)?;
    if place.is_reformatted() {
        let formats: Option<Vec<String>> = place.each().iter().map(|at| place.sheet.live().and_then(|live| live.format_of(*at))).collect();
        let formats = formats.ok_or_else(|| VbaError::with_description(1004, "Codcel doesn't know the number format a macro gave a cell"))?;
        let same = formats.windows(2).all(|pair| pair[0] == pair[1]);
        return Ok(formats.first().filter(|_| same).map_or(Variant::Null, |format| Variant::from(format.as_str())));
    }
    Ok(place.style(|s| s.number_format.clone()))
}

/// `r.PrefixCharacter`: `'` for a text typed after one.
pub fn prefix_character(target: &Variant) -> VbaResult<Variant> {
    let place = styled(target, faces::PREFIX)?;
    let held = place.range.loaded()?;
    let quoted = |row: u32, column: u32| {
        let value = held.values.get((row - place.area.0) as usize).and_then(|r| r.get((column - place.area.1) as usize));
        let is_text = matches!(value, Some(Variant::String(_))) && place.formula(row, column).is_none();
        is_text && place.face(row, column).quoted
    };
    Ok(place.same(quoted).map_or(Variant::Null, |quoted| Variant::from(if quoted { "'" } else { "" })))
}

/// `r.HorizontalAlignment` and the like.
pub fn look(target: &Variant, member: &str) -> VbaResult<Variant> {
    if member == "locked" {
        let place = place(target)?;
        if let Some(live) = place.sheet.live() {
            return live.locked(&place.range);
        }
    }
    let place = styled(target, faces::ALIGNMENT)?;
    Ok(match member {
        "horizontalalignment" => place.faces(|s| s.horizontal),
        "verticalalignment" => place.faces(|s| s.vertical),
        "wraptext" => place.faces(|s| s.wrap),
        "locked" => place.style(|s| s.locked),
        _ => return Err(VbaError::new(NO_SUCH_MEMBER)),
    })
}

/// A value as its cell shows it. General rounds to the column's width; a value
/// too wide for it in another format is given whole, where Excel gives `####`.
pub(crate) fn shown(value: &Variant, format: &str, room: usize) -> String {
    let general = format.eq_ignore_ascii_case("general");
    match value {
        Variant::Empty | Variant::Null | Variant::Missing => return String::new(),
        Variant::Error(n) => return excel_error(*n).display().to_string(),
        Variant::Boolean(b) => return if *b { "TRUE" } else { "FALSE" }.to_string(),
        Variant::String(s) if general || !format.contains('@') || format == "@" => return s.to_string(),
        // Numbers and dates of a hidden column.
        value if room == 0 && !matches!(value, Variant::String(_)) => return String::new(),
        _ => {}
    }
    let value = match to_cell_value(value) {
        Value::String(s) => Value::String(s),
        other => match crate::convert::c_dbl(&from_value(&other)) {
            Ok(n) if general || format == "@" => return in_general(n, room),
            Ok(n) => Value::F64(n),
            Err(_) => return String::new(),
        },
    };
    let made = settings::current_vba_format(|vf, _| {
        codcel_calculation_engine::text_base::text(value, Value::String(with_currency(format, &vf.currency_symbol)), vf)
    });
    let one = |value: Value| match value {
        Value::AreaValue(mut rows) if rows.len() == 1 && rows[0].len() == 1 => rows.remove(0).remove(0),
        value => value,
    };
    match made.map(|v| from_value(&one(v))) {
        Ok(Variant::String(s)) => s.to_string(),
        Ok(Variant::Error(n)) => excel_error(n).display().to_string(),
        _ => String::new(),
    }
}

/// A number format of VBA, which has `$` for the region's currency, as the region has it.
fn with_currency(format: &str, currency: &str) -> String {
    if currency == "$" || currency.is_empty() || !format.contains('$') {
        return format.to_string();
    }
    let currency = format!("\"{currency}\"");
    // Excel's own have the region's layout, where it goes before the number for a pound.
    if let Some(at) = crate::entry::MONEY.iter().position(|own| *own == format).filter(|at| *at < 4) {
        let digits = if at < 2 { "#,##0" } else { "#,##0.00" };
        let number = if currency.contains('\u{a3}') { format!("{currency}{digits}") } else { format!("{digits} {currency}") };
        return format!("{number};-{number}");
    }
    let mut out = String::new();
    let mut chars = format.chars();
    while let Some(c) = chars.next() {
        match c {
            '$' => out.push_str(&currency),
            '\\' | '_' | '*' => {
                out.push(c);
                out.extend(chars.next());
            }
            '"' | '[' => {
                out.push(c);
                let end = if c == '"' { '"' } else { ']' };
                for c in chars.by_ref() {
                    out.push(c);
                    if c == end {
                        break;
                    }
                }
            }
            c => out.push(c),
        }
    }
    out
}

/// A number in the format General, in a cell with room for `room` characters.
fn in_general(n: f64, room: usize) -> String {
    let size = n.abs();
    let sign = if n < 0.0 { "-" } else { "" };
    // General never takes more than 11, the sign aside.
    let room = room.saturating_sub(sign.len()).min(11);
    let point = settings::locales().vba.decimal.clone();
    let trimmed = |text: String| {
        if text.contains('.') { text.trim_end_matches('0').trim_end_matches('.').to_string() } else { text }
    };
    let plain = number(size);
    let text = if plain.len() <= room && !plain.contains('E') {
        plain
    } else if size >= 1e-4 && rounded(size, 0).len() <= room {
        let before = format!("{:.0}", size.trunc()).len();
        trimmed(rounded(size, room.saturating_sub(before + 1)))
    } else {
        let exponent = |text: &str| text.split_once('e').and_then(|(_, e)| e.parse::<i32>().ok()).unwrap_or(0);
        let digits = room.saturating_sub(if exponent(&format!("{size:e}")).abs() > 99 { 5 } else { 4 });
        let text = format!("{size:.14e}");
        let digit = |text: &str| text.split('e').next().and_then(|m| m.parse::<f64>().ok()).unwrap_or(0.0);
        let (digits, more) = match rounded(digit(&text), digits.saturating_sub(2)) {
            ten if ten.starts_with("10") => ("1".to_string(), 1),
            digits => (trimmed(digits), 0),
        };
        let by = exponent(&text) + more;
        format!("{digits}E{}{:02}", if by < 0 { '-' } else { '+' }, by.abs())
    };
    format!("{sign}{}", text.replace('.', &point))
}

/// `r.Text`: Null when the cells show different texts. A comment's text too.
pub fn text(target: &Variant) -> VbaResult<Variant> {
    if let Variant::Object(Object::Attached(attached)) = target {
        return attached.call("text");
    }
    let place = place(target)?;
    if let Some(live) = place.sheet.live() {
        return live.text(&place.range);
    }
    let held = place.range.loaded()?;
    let mut texts = (0..held.rows().max(1).min(held.values.len() + 1)).flat_map(|row| {
        let (held, place) = (&held, &place);
        (0..held.columns().max(1)).map(move |column| {
            let value = held.values.get(row).and_then(|r| r.get(column)).unwrap_or(&Variant::Empty);
            let style = place.cells.style(place.area.0 + row as u32, place.area.1 + column as u32);
            shown(value, &style.number_format, place.cells.room(place.area.1 + column as u32))
        })
    });
    let first = texts.next().unwrap_or_default();
    Ok(if texts.all(|text| text == first) { Variant::from(first) } else { Variant::Null })
}

/// Whether a row (or a column) is hidden: now, on a macro's sheet, and else as saved, as far as the
/// workbook's facts say so.
pub(crate) fn is_hidden(sheet: &dyn Sheet, row: bool, line: u32) -> bool {
    match sheet.live() {
        Some(live) if row => live.is_row_hidden(line),
        Some(live) => live.is_column_hidden(line),
        None => settings::current(|s| {
            let cells = &s.workbook.facts.cells;
            if row { cells.hides_row(sheet.key(), line) } else { cells.hides_column(sheet.key(), line) }
        }),
    }
}

/// A Range of a macro's sheet and what the sheet is to the macro.
fn of_macro(target: &Variant) -> VbaResult<(std::borrow::Cow<'_, Range>, Arc<dyn Sheet>)> {
    let Variant::Object(Object::Range(range)) = target else { return Err(VbaError::new(crate::objects::NO_SUCH_MEMBER)) };
    let sheet = range.sheet.clone().filter(|sheet| sheet.live().is_some_and(|live| !live.is_calculating()));
    Ok((range::current(range)?, sheet.ok_or_else(range::application_error)?))
}

/// `r.OutlineLevel` in a macro.
pub fn outline_level(target: &Variant) -> VbaResult<Variant> {
    let (range, sheet) = of_macro(target)?;
    sheet.live().map_or_else(|| Err(range::application_error()), |live| live.outline_level(&range))
}

/// `r.ShowDetail` in a macro.
pub fn show_detail(target: &Variant) -> VbaResult<Variant> {
    let (range, sheet) = of_macro(target)?;
    sheet.live().map_or_else(|| Err(range::application_error()), |live| live.shows_detail(&range))
}

/// `r.EntireRow.Hidden`, `r.EntireColumn.Hidden`: of the first row or column.
/// Error 1004 for cells that aren't whole rows or columns.
pub fn hidden(target: &Variant) -> VbaResult<Variant> {
    let place = place(target)?;
    let (rows, columns) = (place.range.rows() as i64, place.range.columns() as i64);
    if columns == MAX_COLUMNS {
        Ok(Variant::Boolean(is_hidden(place.sheet.as_ref(), true, place.area.0)))
    } else if rows == MAX_ROWS {
        Ok(Variant::Boolean(is_hidden(place.sheet.as_ref(), false, place.area.1)))
    } else {
        Err(range::application_error())
    }
}

/// The merged cells of a sheet: now, on a macro's, and else as saved, as far as the workbook's facts say so.
pub(crate) fn merged_on(sheet: &dyn Sheet) -> Vec<Area> {
    match sheet.live() {
        Some(live) => live.merged(),
        None => settings::current(|s| s.workbook.facts.cells.merged(sheet.key())),
    }
}

fn merged_at(merged: &[Area], row: u32, column: u32) -> Option<Area> {
    merged.iter().find(|a| a.0 <= row && row <= a.2 && a.1 <= column && column <= a.3).copied()
}

/// `r.MergeCells`: Null when some cells are merged and some aren't.
pub fn merge_cells(target: &Variant) -> VbaResult<Variant> {
    let place = place(target)?;
    let merged = merged_on(place.sheet.as_ref());
    let merged = place.same(|row, column| merged_at(&merged, row, column).is_some());
    Ok(merged.map_or(Variant::Null, Variant::Boolean))
}

/// `r.MergeArea`: the merged cells a cell is one of, or the cell.
pub fn merge_area(target: &Variant) -> VbaResult<Variant> {
    let place = place(target)?;
    if !place.is_one() {
        return Err(range::application_error());
    }
    let area = merged_at(&merged_on(place.sheet.as_ref()), place.area.0, place.area.1).unwrap_or(place.area);
    range::area_of(&place.sheet, area)
}

/// `r.SpecialCells(…)`, `r.CurrentArray`, `r.Precedents`: in a function called
/// from a cell, Excel gives the Range itself.
pub fn itself(target: &Variant) -> VbaResult<Variant> {
    place(target).map(|_| target.clone())
}

/// `r.Precedents`: as [`itself`] in a function called from a cell. In a macro it is the cells that formulas refer to,
/// which Codcel doesn't find.
pub fn precedents(target: &Variant) -> VbaResult<Variant> {
    if let Variant::Object(Object::Range(range)) = target {
        if range.sheet.as_ref().and_then(|sheet| sheet.live()).is_some_and(|live| !live.is_calculating()) {
            return Err(VbaError::with_description(1004, "Codcel can't find the precedents of cells in a macro"));
        }
    }
    itself(target)
}

/// `r.SpecialCells(kind, value)` in a macro, and as [`itself`] in a function called from a cell.
pub fn special(target: &Variant, kind: &Variant, value: Option<&Variant>) -> VbaResult<Variant> {
    let Variant::Object(Object::Range(range)) = target else { return itself(target) };
    let range = &*range::current(range)?;
    let Some(sheet) = range.sheet.as_ref().filter(|s| s.live().is_some_and(|live| !live.is_calculating())) else { return itself(target) };
    sheet.live().map_or(Ok(()), |live| live.check_command())?;
    if crate::convert::c_lng(&kind.default_value())? == LAST_CELL {
        return last_cell(target);
    }
    let areas = sheet.live().map_or(Ok(Vec::new()), |live| live.special_cells(range, kind, value))?;
    sheet.live().map_or(Ok(()), |live| live.looked_at(range, &areas, 1))?;
    crate::live::range_of(sheet, &areas)
}

/// `r.RowDifferences(comparison)` (`by_row`) and `r.ColumnDifferences(comparison)`, in a macro.
pub fn differences(target: &Variant, comparison: &Variant, by_row: bool) -> VbaResult<Variant> {
    let (Variant::Object(Object::Range(range)), Variant::Object(Object::Range(comparison))) = (target, comparison) else {
        return Err(VbaError::type_mismatch());
    };
    let (range, comparison) = (&*range::current(range)?, &*range::current(comparison)?);
    let sheet = range.sheet.as_ref().filter(|s| s.live().is_some_and(|live| !live.is_calculating()));
    let (Some(sheet), Some(live)) = (sheet, sheet.and_then(|s| s.live())) else { return itself(target) };
    live.check_command()?;
    let areas = live.differences(range, comparison, by_row)?;
    crate::live::range_of(sheet, &areas)
}

/// `xlCellTypeLastCell`.
const LAST_CELL: i32 = 11;

/// `r.SpecialCells(xlLastCell)`: in a macro the last cell of the sheet's used
/// range, and as [`itself`] in a function called from a cell.
pub fn last_cell(target: &Variant) -> VbaResult<Variant> {
    if !place(target)?.sheet.live().is_some_and(|live| !live.is_calculating()) {
        return itself(target);
    }
    let Variant::Object(Object::Worksheet(on)) = range::parent(target)? else { return Err(range::application_error()) };
    let (_, _, row, column) = on.sheet.used_range().unwrap_or((1, 1, 1, 1));
    let last = (row, column, row, column);
    if let (Variant::Object(Object::Range(given)), Some(live)) = (target, on.sheet.live()) {
        live.looked_at(&*range::current(given)?, &[last], 2)?;
    }
    range::area_of(&on.sheet, last)
}

/// `ws.Visible`.
pub fn visible(target: &Variant) -> VbaResult<Variant> {
    match target {
        Variant::Object(Object::Worksheet(sheet)) => {
            crate::live::check_there(sheet.sheet.as_ref())?;
            let since = sheet.sheet.live().and_then(|live| live.visible());
            Ok(Variant::Long(since.map_or_else(|| known(&sheet.sheet).map(|cells| cells.visible), Ok)?))
        }
        Variant::Object(Object::Attached(attached)) if matches!(&**attached, Attached::Comment(_) | Attached::Sheets(_)) => attached.call("visible"),
        Variant::Object(Object::Name(_)) => Err(VbaError::with_description(1004, "Codcel doesn't know which names are hidden")),
        Variant::Object(object) if *object != Object::Nothing => Err(VbaError::new(NO_SUCH_MEMBER)),
        // `Worksheets.Visible`
        other => match crate::live::group_in(other) {
            Some(group) => visible(&group?),
            None => Err(range::not_a_range(other)),
        },
    }
}

/// An object that belongs to cells.
#[derive(Debug, Clone, PartialEq)]
pub enum Attached {
    /// `r.Interior`.
    Interior(Range),
    /// `r.Font`.
    Font(Range),
    Comment(CommentAt),
    Hyperlink(LinkAt),
    /// `r.Validation`.
    Validation(Range),
    /// `r.Characters(start, length)`: the letters, or None for what isn't one cell with a text; and whether they are all.
    Characters(Range, Option<String>, bool),
    /// `Sheets(Array("A", "B"))`, `ActiveWindow.SelectedSheets`.
    Sheets(crate::live::SheetsTogether),
}

/// A comment, and the sheet it is on.
#[derive(Debug, Clone, PartialEq)]
pub struct CommentAt {
    sheet: Worksheet,
    id: u64,
}

/// A hyperlink, and the sheet it is on.
#[derive(Debug, Clone, PartialEq)]
pub struct LinkAt {
    sheet: Worksheet,
    link: Link,
}

fn attached(attached: Attached) -> Variant {
    Variant::Object(Object::Attached(Box::new(attached)))
}

/// `r.Interior`, `r.Font`.
pub fn part(target: &Variant, font: bool) -> VbaResult<Variant> {
    if let Variant::Object(Object::Drawing(drawing)) = target {
        return drawing.call(if font { "font" } else { "interior" }, Vec::new(), Vec::new());
    }
    if let (Variant::Object(Object::Attached(attached)), true) = (target, font) {
        return attached.call("font");
    }
    let range = place(target)?.range.clone();
    Ok(attached(if font { Attached::Font(range.into_owned()) } else { Attached::Interior(range.into_owned()) }))
}

/// `r.Characters(start, length)`, to read: without either, all of the cell's text.
pub fn characters(target: &Variant, start: Option<&Variant>, length: Option<&Variant>) -> VbaResult<Variant> {
    let number = |n: Option<&Variant>| {
        let n = n.filter(|n| !matches!(n, Variant::Missing));
        n.map(|n| crate::convert::c_lng(&n.default_value())).transpose()
    };
    let (start, length) = (number(start)?, number(length)?);
    let place = place(target)?;
    let has_formula = place.formula(place.area.0, place.area.1).is_some();
    let text = match if place.is_one() && !has_formula { target.default_value() } else { Variant::Null } {
        Variant::String(text) => Some(text.to_string_lossy()),
        Variant::Empty => Some(String::new()),
        _ => None,
    };
    let units = |text: String| -> Vec<u16> { text.encode_utf16().collect() };
    let first = usize::try_from(start.unwrap_or(1) - 1).unwrap_or(0);
    let most = length.map_or(usize::MAX, |n| usize::try_from(n).unwrap_or(0));
    let part = text.map(|text| String::from_utf16_lossy(&units(text).into_iter().skip(first).take(most).collect::<Vec<_>>()));
    Ok(attached(Attached::Characters(place.range.clone().into_owned(), part, start.is_none() && length.is_none())))
}

/// `r.Validation`.
pub fn validation(target: &Variant) -> VbaResult<Variant> {
    Ok(attached(Attached::Validation(place(target)?.range.clone().into_owned())))
}

/// Why the rules of cells aren't known.
const UNKNOWN_RULES: &str = "Codcel doesn't know the data validation of cells once a macro has changed it, or has copied, filled or inserted cells";

/// Excel's numbers for what the file has names for.
const KINDS: [&str; 8] = ["none", "whole", "decimal", "list", "date", "time", "textLength", "custom"];
const STYLES: [&str; 3] = ["stop", "warning", "information"];
const OPERATORS: [&str; 8] =
    ["between", "notBetween", "equal", "notEqual", "greaterThan", "lessThan", "greaterThanOrEqual", "lessThanOrEqual"];

/// `r.Validation.Type` and the others. Excel fails for cells without a rule and for cells whose rules differ, but for the
/// two titles.
fn rule_of(range: &Range, member: &str) -> VbaResult<Variant> {
    let target = Variant::Object(Object::Range(range.clone()));
    let place = place(&target)?;
    let meets = |a: &Area, b: &Area| a.0 <= b.2 && b.0 <= a.2 && a.1 <= b.3 && b.1 <= a.3;
    let wanted: Vec<Area> = crate::live::areas_of(&place.range)?;
    if place.cells.without_rules.iter().any(|area| wanted.iter().any(|a| meets(a, area))) {
        return Err(VbaError::with_description(1004, UNKNOWN_RULES));
    }
    let mut meeting = place.cells.rules.iter().filter(|rule| rule.areas.iter().any(|area| wanted.iter().any(|a| meets(a, area))));
    let size = |a: &Area| u64::from(a.2 - a.0 + 1) * u64::from(a.3 - a.1 + 1);
    let common = |a: &Area, b: &Area| (a.0.max(b.0), a.1.max(b.1), a.2.min(b.2), a.3.min(b.3));
    let rule = meeting.next().filter(|_| meeting.next().is_none()).filter(|rule| {
        wanted.iter().all(|a| rule.areas.iter().filter(|area| meets(a, area)).map(|area| size(&common(a, area))).sum::<u64>() == size(a))
    });
    let Some(rule) = rule else {
        return match member {
            "inputtitle" | "errortitle" => Ok("".into()),
            _ => Err(range::application_error()),
        };
    };
    let named = |names: &[&str], i: usize| names.iter().position(|name| *name == rule.kinds[i]).ok_or_else(range::application_error);
    let long = |n: usize| Variant::Long(n as i32);
    Ok(match member {
        "type" => long(named(&KINDS, 0)?),
        "alertstyle" => long(named(&STYLES, 1)? + 1),
        "operator" => long(named(&OPERATORS, 2)? + 1),
        "ignoreblank" => rule.flags[0].into(),
        "incelldropdown" => rule.flags[1].into(),
        "showinput" => rule.flags[2].into(),
        "showerror" => rule.flags[3].into(),
        "inputtitle" => rule.messages[0].as_str().into(),
        "inputmessage" => rule.messages[1].as_str().into(),
        "errortitle" => rule.messages[2].as_str().into(),
        "errormessage" => rule.messages[3].as_str().into(),
        "formula1" | "formula2" => {
            let formula = &rule.formulas[usize::from(member == "formula2")];
            if formula.is_empty() {
                return Ok("".into());
            }
            if let Some(list) = formula.strip_prefix('"').and_then(|f| f.strip_suffix('"')).filter(|_| rule.kinds[0] == "list") {
                return Ok(list.replace("\"\"", "\"").into());
            }
            let is_time = matches!(rule.kinds[0].as_str(), "date" | "time");
            if let Ok(number) = formula.parse::<f64>() {
                if is_time {
                    return Err(VbaError::with_description(1004, "Codcel doesn't know how Excel shows the date or time of a data validation"));
                }
                return Ok(crate::convert::c_str(&Variant::Double(number))?.into());
            }
            // Its references are those of the first cell with the rule.
            let (first, here) = (rule.areas[0], wanted[0]);
            let is_same = relative(formula, first.0, first.1) == relative(formula, here.0, here.1);
            let is_first = rule.areas.len() == 1 && (first.0, first.1) == (here.0, here.1);
            if !(is_same || is_first) || place.has_other_references(formula) {
                return Err(VbaError::with_description(1004, "Codcel doesn't know the references of this data validation's formula from this cell, or after a macro has moved cells or renamed sheets"));
            }
            format!("={formula}").into()
        }
        _ => return Err(VbaError::new(NO_SUCH_MEMBER)),
    })
}

fn listed(items: impl IntoIterator<Item = Attached>) -> VbaResult<Variant> {
    let list = objects::new_collection();
    for item in items {
        objects::call(&list, "Add", vec![attached(item)], Vec::new())?;
    }
    Ok(list)
}

/// `r.Comment`: Nothing for a cell without one, and for several cells. The text that a name or a table has for one.
pub fn comment(target: &Variant) -> VbaResult<Variant> {
    match target {
        Variant::Object(Object::Name(name)) => return Ok(name.comment()),
        Variant::Object(Object::List(list)) => return list.comment(),
        _ => {}
    }
    let place = place(target)?;
    let cell = (place.area.0, place.area.1);
    let found = place.cells.notes.iter().find(|(at, _)| *at == cell && place.is_one());
    Ok(match found {
        Some((_, note)) => {
            attached(Attached::Comment(CommentAt { sheet: Worksheet { sheet: place.sheet.clone() }, id: note.id }))
        }
        None => Variant::Object(Object::Nothing),
    })
}

/// `r.NoteText`: empty for a cell without a comment.
pub fn note_text(target: &Variant) -> VbaResult<Variant> {
    let place = place(target)?;
    let note = place.cells.notes.iter().find(|(at, _)| *at == (place.area.0, place.area.1));
    Ok(Variant::from(note.map_or("", |(_, note)| note.text.as_str())))
}

/// `r.AddComment text`: the comment, which Excel refuses for a cell that has one. Nothing where the workbook doesn't
/// say which comments its cells have.
pub fn add_comment(target: &Variant, comment: Option<&Variant>) -> VbaResult<Variant> {
    let Variant::Object(Object::Range(range)) = target else { return Err(range::not_a_range(target)) };
    crate::live::unsaved();
    let text = match comment.map(Variant::default_value).as_ref() {
        None | Some(Variant::Missing) => String::new(),
        Some(Variant::String(text)) => text.to_string_lossy().to_string(),
        Some(_) => return Err(range::application_error()),
    };
    let range = range::current(range)?;
    let sheet = range.sheet.clone().filter(|sheet| sheet.live().is_some_and(|live| !live.is_calculating()));
    let (Some(sheet), Some(at)) = (sheet, range.origin) else {
        objects::change_cell("addcomment")?;
        return Ok(Variant::Object(Object::Nothing));
    };
    if range.rows() * range.columns() != 1 || !range.more.is_empty() {
        return Err(VbaError::invalid_call());
    }
    let added = sheet.live().map_or(Ok(None), |live| live.add_note(at, &text))?;
    Ok(added.map_or(Variant::Object(Object::Nothing), |note| attached(Attached::Comment(CommentAt { sheet: Worksheet { sheet }, id: note.id }))))
}

/// `r.NoteText text, start, length`: the comment gets the text, or loses `length` characters for it. Without any text
/// the cell has no comment.
pub fn set_note_text(target: &Variant, text: Option<&Variant>, start: Option<&Variant>, length: Option<&Variant>) -> VbaResult<()> {
    let Some(text) = text else { return note_text(target).map(|_| ()) };
    let text = crate::convert::c_str(&text.default_value())?.to_string_lossy().to_string();
    let found = comment(target)?;
    let Variant::Object(Object::Attached(held)) = &found else {
        if start.is_some() || length.is_some() {
            return Err(VbaError::with_description(1004, "Codcel's NoteText changes a part only of a comment that is there"));
        }
        return if text.is_empty() { Ok(()) } else { add_comment(target, Some(&Variant::from(text.as_str()))).map(|_| ()) };
    };
    let Attached::Comment(held) = &**held else { return Err(VbaError::invalid_call()) };
    let text = match (start, length) {
        (None, None) => text,
        (Some(start), Some(length)) => {
            let old: Vec<char> = held.note()?.1.text.chars().collect();
            let start = usize::try_from(crate::convert::c_lng(start)? - 1).ok().filter(|start| *start <= old.len());
            let length = usize::try_from(crate::convert::c_lng(length)?).ok();
            let (Some(start), Some(length)) = (start, length) else {
                return Err(VbaError::with_description(1004, "Codcel's NoteText changes a part that is within the comment"));
            };
            old[..start].iter().copied().chain(text.chars()).chain(old.iter().copied().skip(start + length)).collect()
        }
        _ => return Err(VbaError::with_description(1004, "Codcel's NoteText needs both Start and Length, or neither")),
    };
    crate::live::unsaved();
    held.set((!text.is_empty()).then_some(&text))
}

/// `ws.Comments`: in the order of their cells.
pub fn comments(target: &Variant) -> VbaResult<Variant> {
    let Variant::Object(Object::Worksheet(sheet)) = target else {
        return Err(if matches!(target, Variant::Object(o) if *o != Object::Nothing) { VbaError::new(NO_SUCH_MEMBER) } else { range::not_a_range(target) });
    };
    let mut notes = known(&sheet.sheet)?.notes.clone();
    notes.sort_by_key(|(cell, _)| *cell);
    listed(notes.into_iter().map(|(_, note)| Attached::Comment(CommentAt { sheet: sheet.clone(), id: note.id })))
}

/// `ws.Comments(i)`, `r.Hyperlinks(i)`. Excel's errors for one that isn't
/// there: 1004 for a comment, 9 for a hyperlink.
pub fn nth(list: &Variant, index: &Variant, comment: bool) -> VbaResult<Variant> {
    let count = crate::convert::c_lng(&objects::call(list, "count", Vec::new(), Vec::new())?)?;
    if !(1..=count).contains(&crate::convert::c_lng(index)?) {
        return Err(if comment { range::application_error() } else { VbaError::new(9) });
    }
    crate::control::index(list, std::slice::from_ref(index))
}

/// `r.Hyperlinks`, `ws.Hyperlinks`.
pub fn hyperlinks(target: &Variant) -> VbaResult<Variant> {
    if settings::current(|s| s.workbook.sheets.iter().find_map(|sheet| sheet.live()).is_some_and(|live| live.has_new_links())) {
        return Err(VbaError::with_description(1004, "Codcel doesn't know the hyperlinks once a macro has copied, moved, filled or sorted cells that have one"));
    }
    let on = |sheet: Worksheet, links: Vec<Link>| {
        listed(links.into_iter().map(|link| Attached::Hyperlink(LinkAt { sheet: sheet.clone(), link })))
    };
    if let Variant::Object(Object::Worksheet(sheet)) = target {
        return on(sheet.clone(), known(&sheet.sheet)?.links.clone());
    }
    let place = place(target)?;
    let (top, left, bottom, right) = place.area;
    let meets = |a: &Area| a.0 <= bottom && top <= a.2 && a.1 <= right && left <= a.3;
    let links = place.cells.links.iter().filter(|link| meets(&link.area)).cloned().collect();
    on(Worksheet { sheet: place.sheet.clone() }, links)
}

/// `ws.Hyperlinks.Delete`, `r.Hyperlinks.Delete`: the cells also lose their formats, as Excel has it. `keeps` for
/// `r.ClearHyperlinks`, with which they keep them.
pub fn delete_hyperlinks(target: &Variant, keeps: bool) -> VbaResult<()> {
    let list = hyperlinks(target)?;
    let count = crate::convert::c_lng(&objects::call(&list, "count", Vec::new(), Vec::new())?)?;
    if count > 0 {
        crate::live::unsaved();
    }
    for i in 1..=count {
        match objects::call(&list, "item", vec![Variant::Long(i)], Vec::new())? {
            Variant::Object(Object::Attached(link)) => match &*link {
                Attached::Hyperlink(link) => link.delete(keeps)?,
                _ => return Err(VbaError::invalid_call()),
            },
            _ => return Err(VbaError::invalid_call()),
        }
    }
    Ok(())
}

impl LinkAt {
    fn delete(&self, keeps: bool) -> VbaResult<()> {
        let live = self.sheet.sheet.live().filter(|live| !live.is_calculating()).ok_or_else(range::application_error)?;
        live.delete_link(self.link.area)?;
        if keeps {
            return Ok(());
        }
        objects::let_member(&range::area_of(&self.sheet.sheet, self.link.area)?, "clearformats", Vec::new(), &Variant::Empty, false)
    }
}

/// `ws.Hyperlinks.Add(anchor, address, subaddress, screentip, texttodisplay)`: the link, and what it writes to the
/// first cell, which is as if typed.
pub fn add_hyperlink(args: Vec<Variant>, named: Vec<(&str, Variant)>) -> VbaResult<()> {
    let given = objects::bind(&["anchor", "address", "subaddress", "screentip", "texttodisplay"], args, named)?;
    let [Some(anchor), Some(address), place, tip, shown] = &given[..] else { return Err(VbaError::new(crate::error::ARGUMENT_NOT_OPTIONAL)) };
    let Variant::Object(Object::Range(range)) = anchor else {
        return Err(VbaError::with_description(1004, "Codcel's Hyperlinks.Add takes cells only"));
    };
    let text = |value: &Option<Variant>| match value.as_ref().map(Variant::default_value).as_ref() {
        None | Some(Variant::Missing) => Ok(String::new()),
        Some(Variant::String(text)) => Ok(text.to_string_lossy().to_string()),
        Some(_) => Err(VbaError::invalid_call()),
    };
    let (address, place, tip, shown) = (text(&Some(address.clone()))?, text(place)?, text(tip)?, text(shown)?);
    let range = range::current(range)?;
    let live = range.sheet.as_ref().and_then(|sheet| sheet.live()).filter(|live| !live.is_calculating());
    let (Some(live), Some(first), Some(sheet)) = (live, range.origin, range.sheet.as_ref()) else { return Err(range::application_error()) };
    let area = (first.0, first.1, first.0 + range.rows().max(1) as u32 - 1, first.1 + range.columns().max(1) as u32 - 1);
    crate::live::unsaved();
    live.add_link(Link { area, address: address.clone(), place: place.clone(), tip })?;
    if address.is_empty() && place.is_empty() {
        return Ok(());
    }
    let cell = range::area_of(sheet, (first.0, first.1, first.0, first.1))?;
    let is_blank = sheet.is_blank(first.0, first.1);
    let shown = match (shown.is_empty(), address.is_empty(), place.is_empty()) {
        (false, ..) => shown,
        (_, false, false) => format!("{address} - {place}"),
        (_, false, _) => address,
        _ => place,
    };
    // Without a text a cell keeps what it has, and one with a formula always.
    let is_kept = !is_blank && !matches!(given[4], Some(ref text) if !matches!(text, Variant::Missing));
    let is_same = matches!(range::value(&cell)?, Variant::String(ref old) if old.to_string_lossy() == shown);
    if is_kept || is_same || is_formula(&cell)? == Variant::Boolean(true) {
        return Ok(());
    }
    if shown.starts_with('=') {
        return Err(VbaError::with_description(1004, "Codcel's Hyperlinks.Add can't write a formula"));
    }
    objects::let_member(&cell, "value", Vec::new(), &Variant::from(shown.as_str()), false)
}

impl CommentAt {
    /// The comment as it is now, and its cell.
    fn note(&self) -> VbaResult<((u32, u32), Note)> {
        let cells = known(&self.sheet.sheet)?;
        let found = cells.notes.iter().find(|(_, note)| note.id == self.id).cloned();
        found.ok_or_else(|| VbaError::with_description(1004, "Codcel can't use a Comment that was deleted, sorted or moved to another sheet: ask the cell for its Comment again"))
    }

    /// `comment.Next` and `comment.Previous`, in the order of `ws.Comments`: Nothing past the last and the first.
    fn beside(&self, by: isize) -> VbaResult<Variant> {
        let (here, _) = self.note()?;
        let mut notes: Vec<_> = known(&self.sheet.sheet)?.notes.iter().map(|(cell, note)| (*cell, note.id)).collect();
        notes.sort_unstable();
        let at = notes.iter().position(|(cell, _)| *cell == here).and_then(|at| at.checked_add_signed(by));
        let found = at.and_then(|at| notes.get(at)).map(|(_, id)| Attached::Comment(CommentAt { sheet: self.sheet.clone(), id: *id }));
        Ok(found.map_or(Variant::Object(Object::Nothing), attached))
    }

    /// `comment.Visible = True`.
    fn show(&self, value: &Variant) -> VbaResult<()> {
        let visible = crate::convert::c_bool(&value.default_value())?;
        self.note()?;
        let Some(live) = self.sheet.sheet.live().filter(|live| !live.is_calculating()) else { return Err(range::application_error()) };
        live.show_note(self.id, visible);
        Ok(())
    }

    /// Changes the text, or with None deletes the comment.
    fn set(&self, text: Option<&str>) -> VbaResult<()> {
        self.note()?;
        let Some(live) = self.sheet.sheet.live().filter(|live| !live.is_calculating()) else { return Err(range::application_error()) };
        live.change_note(self.id, text);
        Ok(())
    }

    /// `comment.Text(text, start, overwrite)`: what is at `start` and after it goes, unless `overwrite` is False.
    fn text(&self, args: Vec<Variant>, named: Vec<(&str, Variant)>) -> VbaResult<Variant> {
        let given: Vec<Variant> = objects::bind(&["text", "start", "overwrite"], args, named)?.into_iter().map(|v| v.unwrap_or(Variant::Missing)).collect();
        let old = self.note()?.1.text;
        let is_given = |v: &Variant| !matches!(v, Variant::Missing);
        let [text, start, overwrite] = &given[..] else { return Err(VbaError::invalid_call()) };
        if !is_given(text) {
            return Ok(Variant::from(old.as_str()));
        }
        let text = crate::convert::c_str(&text.default_value())?.to_string_lossy().to_string();
        let refused = |why: &str| Err(VbaError::with_description(1004, format!("Codcel's Comment.Text {why}")));
        let inserts = is_given(overwrite);
        if inserts && crate::convert::c_bool(overwrite)? {
            return if is_given(start) { Err(VbaError::invalid_call()) } else { refused("takes Overwrite:=False only") };
        }
        let new = if inserts || is_given(start) {
            let old: Vec<char> = old.chars().collect();
            let start = if is_given(start) { crate::convert::c_lng(start)? } else { 1 };
            let Some(start) = usize::try_from(start - 1).ok().filter(|start| *start <= old.len()) else {
                return refused("needs a Start within the text");
            };
            let rest = if inserts { &old[start..] } else { &[] };
            old[..start].iter().copied().chain(text.chars()).chain(rest.iter().copied()).collect()
        } else {
            text
        };
        self.set(Some(&new))?;
        Ok(Variant::from(new.as_str()))
    }
}

impl Attached {
    /// Whether `member` is a method that changes it.
    pub(crate) fn is_changed_by(&self, member: &str) -> bool {
        match self {
            Attached::Comment(_) => matches!(member, "text" | "delete"),
            Attached::Hyperlink(_) => member == "delete",
            Attached::Validation(_) => matches!(member, "add" | "delete" | "modify"),
            _ => false,
        }
    }

    pub(crate) fn change(&self, member: &str, args: Vec<Variant>, named: Vec<(&str, Variant)>) -> VbaResult<Variant> {
        match self {
            Attached::Comment(comment) if member == "text" => comment.text(args, named),
            Attached::Comment(comment) => comment.set(None).map(|()| Variant::Empty),
            Attached::Hyperlink(link) => link.delete(false).map(|()| Variant::Empty),
            Attached::Validation(range) => {
                crate::live::assign(range, "validation", &Variant::Empty).unwrap_or(Err(range::application_error())).map(|()| Variant::Empty)
            }
            _ => Err(VbaError::new(NO_SUCH_MEMBER)),
        }
    }

    /// `comment.Visible = True`; `box` for how the comment's box looks, which isn't kept and doesn't change `Visible`; and
    /// `shape`, for the text of the box.
    pub(crate) fn assign(&self, member: &str, value: &Variant) -> VbaResult<()> {
        match (self, member) {
            (Attached::Validation(range), _) => crate::live::assign(range, "validation", value).unwrap_or(Err(range::application_error())),
            (Attached::Comment(comment), "visible") => comment.show(value),
            (Attached::Comment(comment), "box") => comment.note().map(|_| ()),
            (Attached::Comment(comment), "shape") => {
                comment.set(Some(&crate::convert::c_str(&value.default_value())?.to_string_lossy()))
            }
            _ => Err(VbaError::new(NO_SUCH_MEMBER)),
        }
    }

    pub(crate) fn type_name(&self) -> &'static str {
        match self {
            Attached::Interior(_) => "Interior",
            Attached::Font(_) => "Font",
            Attached::Comment(_) => "Comment",
            Attached::Hyperlink(_) => "Hyperlink",
            Attached::Validation(_) => "Validation",
            Attached::Characters(..) => "Characters",
            Attached::Sheets(_) => "Sheets",
        }
    }

    /// Reads the property `member`, in lower case.
    pub(crate) fn call(&self, member: &str) -> VbaResult<Variant> {
        let no_such = || Err(VbaError::new(NO_SUCH_MEMBER));
        match self {
            Attached::Interior(range) | Attached::Font(range) => {
                let target = Variant::Object(Object::Range(range.clone()));
                let font = matches!(self, Attached::Font(_));
                let what = match member {
                    "parent" => 0,
                    "color" | "colorindex" | "themecolor" | "tintandshade" => if font { faces::INK } else { faces::FILL },
                    "pattern" if !font => faces::PATTERN,
                    _ => faces::FONT,
                };
                let place = styled(&target, what)?;
                let of = |s: &Style| if font { s.font } else { s.fill };
                Ok(match member {
                    "parent" => target.clone(),
                    "color" => {
                        let blank = if font { 0 } else { 0xFFFFFF };
                        match place.same(|row, column| of(&place.face(row, column)).rgb.unwrap_or(blank)) {
                            // VBA has red in the lowest byte.
                            Some(rgb) => Variant::Double(f64::from((rgb & 255) << 16 | rgb & 0xFF00 | rgb >> 16)),
                            None if font => Variant::Null,
                            None => Variant::Double(0.0),
                        }
                    }
                    "colorindex" => place.faces(|s| match of(s).rgb {
                        Some(rgb) => of(s).index.unwrap_or_else(|| place.cells.nearest(rgb)),
                        None if font || s.pattern != NONE => AUTOMATIC,
                        None => NONE,
                    }),
                    "themecolor" if font && place.same(|row, column| place.face(row, column).font.theme.is_some()) == Some(false) => {
                        return Err(VbaError::invalid_call());
                    }
                    "themecolor" => place.faces(|s| match of(s) {
                        Color { theme: Some(theme), .. } => theme + 1,
                        Color { rgb: None, .. } if !font && s.pattern == NONE => NONE,
                        _ => 0,
                    }),
                    "tintandshade" => place.faces(|s| of(s).tint),
                    "pattern" if !font => place.faces(|s| s.pattern),
                    "bold" if font => place.faces(|s| s.bold),
                    "italic" if font => place.faces(|s| s.italic),
                    "underline" if font => place.faces(|s| s.underline),
                    "strikethrough" if font => place.faces(|s| s.strikethrough),
                    "size" if font => place.faces(|s| s.size),
                    "name" if font => place.faces(|s| s.name.clone()),
                    _ => return no_such(),
                })
            }
            Attached::Comment(comment) => {
                let ((row, column), note) = comment.note()?;
                match member {
                    "text" => Ok(Variant::from(note.text.as_str())),
                    "author" => match note.author {
                        Some(author) => Ok(Variant::from(author.as_str())),
                        None => Err(VbaError::with_description(1004, "The author of a comment that a macro adds is Excel's user, whom Codcel doesn't know")),
                    },
                    "parent" => range::area_of(&comment.sheet.sheet, (row, column, row, column)),
                    "visible" => Ok(Variant::Boolean(note.visible)),
                    "next" => comment.beside(1),
                    "previous" => comment.beside(-1),
                    _ => no_such(),
                }
            }
            Attached::Validation(range) if member == "parent" => Ok(Variant::Object(Object::Range(range.clone()))),
            Attached::Validation(range) if member == "value" => validity::is_valid(range).map(Variant::Boolean),
            Attached::Validation(range) => rule_of(range, member),
            Attached::Sheets(sheets) => sheets.call(member, Vec::new(), Vec::new()),
            Attached::Characters(range, text, is_all) => {
                let unable = |what: &str| VbaError::with_description(1004, format!("Unable to get the {what} property of the Characters class"));
                match member {
                    "parent" => Ok(Variant::Object(Object::Range(range.clone()))),
                    "font" if *is_all => Ok(attached(Attached::Font(range.clone()))),
                    "font" => Err(VbaError::with_description(1004, "Codcel doesn't know how a part of a cell's text looks")),
                    "text" => text.as_deref().map(Variant::from).ok_or_else(|| unable("Text")),
                    "count" if !is_all => Err(VbaError::with_description(1004, "Codcel doesn't know the Count of a part of a cell's text: take the Len of its Text")),
                    "count" => text.as_ref().map(|text| Variant::Long(text.encode_utf16().count() as i32)).ok_or_else(|| unable("Count")),
                    _ => no_such(),
                }
            }
            Attached::Hyperlink(LinkAt { sheet, link }) => match member {
                "address" => Ok(Variant::from(link.address.as_str())),
                "subaddress" => Ok(Variant::from(link.place.as_str())),
                "name" => Ok(Variant::from(if link.address.is_empty() { link.place.as_str() } else { link.address.as_str() })),
                "screentip" => Ok(Variant::from(link.tip.as_str())),
                // `msoHyperlinkRange`
                "type" => Ok(Variant::Long(0)),
                "range" | "parent" => range::area_of(&sheet.sheet, link.area),
                "texttodisplay" => {
                    let (row, column, ..) = link.area;
                    text(&range::area_of(&sheet.sheet, (row, column, row, column))?)
                }
                _ => no_such(),
            },
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_number_is_written_as_excel_types_it() {
        // Read from `Range.Formula` in Excel 16.
        for (n, expected) in [
            (1e14, "100000000000000"), (1e20, "100000000000000000000"), (1e21, "1E+21"), (1.5e21, "1.5E+21"),
            (123456789012345678.0, "123456789012346000"), (0.1, "0.1"), (0.0000123, "0.0000123"),
            (1.5e-15, "0.0000000000000015"), (1e-19, "0.0000000000000000001"), (1e-20, "1E-20"),
            (1.23456789012345e-7, "1.23456789012345E-07"), (1.0 / 3.0, "0.333333333333333"), (-1e20, "-100000000000000000000"),
            (12345.678901234567, "12345.6789012346"), (2.5e-300, "2.5E-300"), (0.0, "0"),
        ] {
            assert_eq!(number(n), expected);
        }
    }

    #[test]
    fn references_are_written_from_the_formulas_cell() {
        // Read from `Range.FormulaR1C1` in Excel 16, for A10.
        let formula = "$A$1+B10+A11+SUM(C:C,$2:$2,11:12)+Sheet1!$A9";
        assert_eq!(relative(formula, 10, 1), "R1C1+RC[1]+R[1]C+SUM(C[2],R2,R[1]:R[2])+Sheet1!R[-1]C1");
        assert_eq!(relative("LOG10(A1)&\"A1\"&Rates[A1]&'A1'!B2&RATE2024&x.A1", 1, 1), "LOG10(RC)&\"A1\"&Rates[A1]&'A1'!R[1]C[1]&RATE2024&x.A1");
        assert_eq!(relative("SUM(B2#)", 1, 4), "SUM(R[1]C[-2]#)");
    }
}
