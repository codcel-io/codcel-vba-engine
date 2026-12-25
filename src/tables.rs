//! The workbook's tables: `Range("Rates[Price]")` and `ws.ListObjects`, with
//! their columns and rows.

use std::sync::Arc;

use crate::convert::c_lng;
use crate::error::{VbaError, VbaResult, SUBSCRIPT};
use crate::objects::NO_SUCH_MEMBER;
use crate::range;
use crate::variant::{Object, Sheet, Variant, Worksheet};

/// A table, as the workbook was saved.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct Table {
    pub name: String,
    /// The name of the sheet it is on.
    pub sheet: String,
    /// First row and column, last row and column, from 1, with its headings and totals.
    pub area: (u32, u32, u32, u32),
    pub headings: bool,
    pub totals: bool,
    /// It has no rows, only the blank one a new row is typed in.
    pub empty: bool,
    pub columns: Vec<String>,
}

impl Table {
    /// The first and last row of its data, the blank row of an empty table included.
    fn body(&self) -> (u32, u32) {
        (self.area.0 + u32::from(self.headings), self.area.2 - u32::from(self.totals))
    }

    fn rows(&self) -> usize {
        let (first, last) = self.body();
        if self.empty { 0 } else { (last + 1).saturating_sub(first) as usize }
    }

    fn column(&self, name: &str) -> Option<usize> {
        self.columns.iter().position(|c| c.to_lowercase() == name.to_lowercase())
    }
}

/// `ListObjects`, a `ListObject`, and its `ListColumns` and `ListRows`.
#[derive(Clone)]
pub struct List {
    sheet: Arc<dyn Sheet>,
    part: Part,
}

#[derive(Debug, Clone, PartialEq)]
enum Part {
    Tables,
    Table(Table),
    Columns(Table),
    /// A column's or row's place, from 0.
    Column(Table, usize),
    Rows(Table),
    Row(Table, usize),
}

impl std::fmt::Debug for List {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        f.debug_struct("List").field("sheet", &self.sheet.name()).field("part", &self.part).finish()
    }
}

impl PartialEq for List {
    fn eq(&self, other: &List) -> bool {
        self.sheet.name() == other.sheet.name() && self.part == other.part
    }
}

fn no_such_member() -> VbaError {
    VbaError::new(NO_SUCH_MEMBER)
}

impl List {
    fn with(&self, part: Part) -> List {
        List { sheet: self.sheet.clone(), part }
    }

    pub(crate) fn type_name(&self) -> &'static str {
        match self.part {
            Part::Tables => "ListObjects",
            Part::Table(_) => "ListObject",
            Part::Columns(_) => "ListColumns",
            Part::Column(..) => "ListColumn",
            Part::Rows(_) => "ListRows",
            Part::Row(..) => "ListRow",
        }
    }

    /// Its default member: a table's or column's name.
    pub(crate) fn name(&self) -> VbaResult<Variant> {
        match &self.part {
            Part::Table(table) => Ok(Variant::from(table.name.as_str())),
            Part::Column(table, at) => Ok(Variant::from(table.columns[*at].as_str())),
            _ => Err(no_such_member()),
        }
    }

    pub(crate) fn index(&self) -> VbaResult<Variant> {
        match &self.part {
            Part::Column(_, at) | Part::Row(_, at) => Ok(Variant::Long(*at as i32 + 1)),
            _ => Err(no_such_member()),
        }
    }

    pub(crate) fn parent(&self) -> Variant {
        match &self.part {
            Part::Tables | Part::Table(_) => Variant::Object(Object::Worksheet(Worksheet { sheet: self.sheet.clone() })),
            Part::Columns(t) | Part::Column(t, _) | Part::Rows(t) | Part::Row(t, _) => list(self.with(Part::Table(t.clone()))),
        }
    }

    pub(crate) fn count(&self) -> VbaResult<Variant> {
        self.items().map(|items| Variant::Long(items.len() as i32)).ok_or_else(no_such_member)
    }

    /// What `For Each` visits; None for one table, column or row.
    pub(crate) fn items(&self) -> Option<Vec<Variant>> {
        let all = |parts: Vec<Part>| Some(parts.into_iter().map(|part| list(self.with(part))).collect());
        match &self.part {
            Part::Tables => all(tables_on(self.sheet.name()).map(Part::Table).collect()),
            Part::Columns(t) => all((0..t.columns.len()).map(|at| Part::Column(t.clone(), at)).collect()),
            Part::Rows(t) => all((0..t.rows()).map(|at| Part::Row(t.clone(), at)).collect()),
            _ => None,
        }
    }

    /// `ListObjects("Rates")`, `ListColumns(2)`: error 9 for one there isn't.
    pub(crate) fn item(&self, index: &Variant) -> VbaResult<Variant> {
        let items = self.items().ok_or_else(no_such_member)?;
        let at = match &index.default_value() {
            Variant::String(name) if !matches!(self.part, Part::Rows(_)) => {
                let name = name.to_string().to_lowercase();
                items.iter().position(|item| match item {
                    Variant::Object(Object::List(l)) => l.name().is_ok_and(|n| n == Variant::from(name.as_str()) || lower(&n) == name),
                    _ => false,
                })
            }
            other => usize::try_from(c_lng(other)?).ok().and_then(|n| n.checked_sub(1)),
        };
        at.and_then(|at| items.get(at).cloned()).ok_or_else(|| VbaError::new(SUBSCRIPT))
    }

    /// `Range`: a table's, column's or row's cells, with the headings and totals.
    pub(crate) fn range(&self) -> VbaResult<Variant> {
        let (area, columns) = match &self.part {
            Part::Table(t) => (t, None),
            Part::Column(t, at) => (t, Some(*at as u32)),
            Part::Row(t, at) => {
                let row = t.body().0 + *at as u32;
                return self.cells(row, t.area.1, row, t.area.3);
            }
            _ => return Err(no_such_member()),
        };
        let (left, right) = columns.map_or((area.area.1, area.area.3), |c| (area.area.1 + c, area.area.1 + c));
        self.cells(area.area.0, left, area.area.2, right)
    }

    /// `DataBodyRange`, `HeaderRowRange`, `TotalsRowRange` and a column's `Total`.
    fn rows(&self, wanted: Rows) -> VbaResult<Variant> {
        let (table, left, right) = match (&self.part, wanted) {
            (Part::Table(t), Rows::Body | Rows::Headings | Rows::Totals) => (t, t.area.1, t.area.3),
            (Part::Column(t, at), Rows::Body | Rows::Total) => (t, t.area.1 + *at as u32, t.area.1 + *at as u32),
            _ => return Err(no_such_member()),
        };
        let (first, last) = table.body();
        match wanted {
            Rows::Body if table.rows() > 0 => self.cells(first, left, last, right),
            Rows::Headings if table.headings => self.cells(table.area.0, left, table.area.0, right),
            Rows::Totals | Rows::Total if table.totals => self.cells(table.area.2, left, table.area.2, right),
            _ => Ok(Variant::Object(Object::Nothing)),
        }
    }

    fn cells(&self, top: u32, left: u32, bottom: u32, right: u32) -> VbaResult<Variant> {
        range::area_of(&self.sheet, (top, left, bottom, right))
    }
}

#[derive(Clone, Copy)]
enum Rows {
    Body,
    Headings,
    Totals,
    Total,
}

fn lower(name: &Variant) -> String {
    crate::convert::c_str(name).map(|s| s.to_string().to_lowercase()).unwrap_or_default()
}

fn list(list: List) -> Variant {
    Variant::Object(Object::List(list))
}

fn tables_on(sheet: &str) -> impl Iterator<Item = Table> {
    let sheet = sheet.to_lowercase();
    let facts = crate::settings::current(|s| s.workbook.facts.clone());
    let on_it: Vec<Table> = facts.tables.iter().filter(|t| t.sheet.to_lowercase() == sheet).cloned().collect();
    on_it.into_iter()
}

/// The [`List`] whose member is asked for: error 91 for Nothing, 438 for
/// another object, 424 for a value.
fn of(target: &Variant) -> VbaResult<&List> {
    match target {
        Variant::Object(Object::List(list)) => Ok(list),
        Variant::Object(object) if *object != Object::Nothing => Err(no_such_member()),
        other => Err(range::not_a_range(other)),
    }
}

/// `ws.ListObjects`.
pub fn list_objects(target: &Variant) -> VbaResult<Variant> {
    match target {
        Variant::Object(Object::Worksheet(sheet)) => Ok(list(List { sheet: sheet.sheet.clone(), part: Part::Tables })),
        other => of(other).and(Err(no_such_member())),
    }
}

/// `t.ListColumns`.
pub fn list_columns(target: &Variant) -> VbaResult<Variant> {
    let of = of(target)?;
    let Part::Table(table) = &of.part else { return Err(no_such_member()) };
    Ok(list(of.with(Part::Columns(table.clone()))))
}

/// `t.ListRows`.
pub fn list_rows(target: &Variant) -> VbaResult<Variant> {
    let of = of(target)?;
    let Part::Table(table) = &of.part else { return Err(no_such_member()) };
    Ok(list(of.with(Part::Rows(table.clone()))))
}

/// `r.ListObject`: the table the Range's first cell is in, or Nothing.
pub fn list_object(target: &Variant) -> VbaResult<Variant> {
    let (row, column) = range::first_cell(target)?;
    let Variant::Object(Object::Worksheet(sheet)) = range::parent(target)? else { return Err(no_such_member()) };
    let holds = |t: &Table| (t.area.0..=t.area.2).contains(&row) && (t.area.1..=t.area.3).contains(&column);
    let found = tables_on(sheet.name()).find(holds);
    Ok(found.map_or(Variant::Object(Object::Nothing), |t| list(List { sheet: sheet.sheet.clone(), part: Part::Table(t) })))
}

/// `t.Range`, `c.Range`, `row.Range`.
pub fn cells(target: &Variant) -> VbaResult<Variant> {
    // A hyperlink's.
    if let Variant::Object(Object::Attached(attached)) = target {
        return attached.call("range");
    }
    of(target)?.range()
}

/// `t.DataBodyRange`: Nothing for a table without rows.
pub fn data_body_range(target: &Variant) -> VbaResult<Variant> {
    of(target)?.rows(Rows::Body)
}

/// `t.HeaderRowRange`: Nothing for a table without headings.
pub fn header_row_range(target: &Variant) -> VbaResult<Variant> {
    of(target)?.rows(Rows::Headings)
}

/// `t.TotalsRowRange`: Nothing for a table without a totals row.
pub fn totals_row_range(target: &Variant) -> VbaResult<Variant> {
    of(target)?.rows(Rows::Totals)
}

/// `c.Total`: the column's cell of the totals row.
pub fn total(target: &Variant) -> VbaResult<Variant> {
    of(target)?.rows(Rows::Total)
}

/// `t.DisplayName`.
pub fn display_name(target: &Variant) -> VbaResult<Variant> {
    match of(target)? {
        list @ List { part: Part::Table(_), .. } => list.name(),
        _ => Err(no_such_member()),
    }
}

/// `t.ShowTotals`.
pub fn show_totals(target: &Variant) -> VbaResult<Variant> {
    match &of(target)?.part {
        Part::Table(t) => Ok(Variant::Boolean(t.totals)),
        _ => Err(no_such_member()),
    }
}

/// `t.ShowHeaders`.
pub fn show_headers(target: &Variant) -> VbaResult<Variant> {
    match &of(target)?.part {
        Part::Table(t) => Ok(Variant::Boolean(t.headings)),
        _ => Err(no_such_member()),
    }
}

/// `text` parted at `by`, but not inside the brackets of a reference to a
/// table, where `'` comes before a character that is part of a name.
pub(crate) fn split(text: &str, by: char) -> Vec<&str> {
    let (mut parts, mut from, mut depth, mut escaped) = (Vec::new(), 0, 0usize, false);
    for (at, c) in text.char_indices() {
        match c {
            _ if escaped => escaped = false,
            '\'' if depth > 0 => escaped = true,
            '[' => depth += 1,
            ']' => depth = depth.saturating_sub(1),
            c if c == by && depth == 0 => {
                parts.push(&text[from..at]);
                from = at + c.len_utf8();
            }
            _ => {}
        }
    }
    parts.push(&text[from..]);
    parts
}

/// A sheet's name, and cells of it: first row and column, last row and column.
type Place = (String, (u32, u32, u32, u32));

/// The cells `Rates`, `Rates[Price]` or `Rates[[#Headers],[Price]]` refers
/// to: None when the text doesn't start with a table's name.
pub(crate) fn referred(text: &str) -> VbaResult<Option<Place>> {
    let text = text.trim();
    let (name, inside) = match text.split_once('[') {
        Some((name, rest)) => match rest.strip_suffix(']') {
            Some(inside) => (name, inside),
            None => return Ok(None),
        },
        None => (text, ""),
    };
    let facts = crate::settings::current(|s| s.workbook.facts.clone());
    let Some(table) = facts.tables.iter().find(|t| t.name.to_lowercase() == name.to_lowercase()) else { return Ok(None) };
    let wrong = || VbaError::with_description(1004, format!("Range(\"{text}\"): not a part of the table {}", table.name));
    let mut rows: Option<(u32, u32)> = None;
    let mut columns: Option<(u32, u32)> = None;
    let items = if inside.trim_start().starts_with('[') { split(inside, ',') } else { vec![inside] };
    for item in items {
        let ends: Vec<String> = if inside.trim_start().starts_with('[') {
            let one = |end: &str| Some(unescaped(end.trim().strip_prefix('[')?.strip_suffix(']')?));
            split(item, ':').into_iter().map(one).collect::<Option<_>>().ok_or_else(wrong)?
        } else {
            vec![if item.trim_start().starts_with('#') { item.trim().to_string() } else { unescaped(item) }]
        };
        if ends.len() == 1 && ends[0].is_empty() {
            continue;
        }
        let (first, last) = table.body();
        let part = match ends[0].to_lowercase().as_str() {
            "#all" => Some((table.area.0, table.area.2)),
            "#data" => Some((first, last)),
            "#headers" if table.headings => Some((table.area.0, table.area.0)),
            "#totals" if table.totals => Some((table.area.2, table.area.2)),
            special if special.starts_with('#') || special.starts_with('@') => return Err(wrong()),
            _ => None,
        };
        if let Some((top, bottom)) = part {
            rows = Some(rows.map_or((top, bottom), |(t, b)| (t.min(top), b.max(bottom))));
            continue;
        }
        let at = |name: &String| table.column(name).map(|c| table.area.1 + c as u32).ok_or_else(wrong);
        let (left, right) = match ends.as_slice() {
            [one] => (at(one)?, at(one)?),
            [from, to] => (at(from)?.min(at(to)?), at(from)?.max(at(to)?)),
            _ => return Err(wrong()),
        };
        columns = Some((left, right));
    }
    let (top, bottom) = rows.unwrap_or_else(|| table.body());
    let (left, right) = columns.unwrap_or((table.area.1, table.area.3));
    Ok(Some((table.sheet.clone(), (top, left, bottom, right))))
}

/// A column's name as written in a reference: `'` before `[`, `]`, `#`, `'` or
/// `@` is left out.
fn unescaped(text: &str) -> String {
    let mut out = String::new();
    let mut characters = text.chars();
    while let Some(c) = characters.next() {
        out.push(if c == '\'' { characters.next().unwrap_or(c) } else { c });
    }
    out
}
