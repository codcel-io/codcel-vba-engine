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
    pub(crate) fn body(&self) -> (u32, u32) {
        (self.area.0 + u32::from(self.headings), self.area.2 - u32::from(self.totals))
    }

    fn rows(&self) -> usize {
        let (first, last) = self.body();
        if self.empty { 0 } else { (last + 1).saturating_sub(first) as usize }
    }

    /// The cells that `Rates[inside]` refers to: its rows, None for the row of the cell it is in, and its
    /// columns. None for what isn't a part of the table.
    #[allow(clippy::type_complexity)]
    pub(crate) fn part(&self, inside: &str) -> Option<(Option<(u32, u32)>, (u32, u32))> {
        let inside = inside.trim();
        // `@Price`, `@[Net price]` and `@` are `[#This Row],[Price]`.
        let short = inside.strip_prefix('@').map(|rest| match rest.trim() {
            "" => "[#This Row]".to_string(),
            rest if rest.starts_with('[') => format!("[#This Row],{rest}"),
            rest => format!("[#This Row],[{rest}]"),
        });
        let inside = short.as_deref().unwrap_or(inside);
        let is_list = inside.starts_with('[');
        let (first, last) = self.body();
        let mut rows: Option<(u32, u32)> = None;
        let mut columns: Option<(u32, u32)> = None;
        let mut is_this = false;
        for item in if is_list { split(inside, ',') } else { vec![inside] } {
            let ends: Vec<String> = if is_list {
                let one = |end: &str| Some(unescaped(end.trim().strip_prefix('[')?.strip_suffix(']')?));
                split(item, ':').into_iter().map(one).collect::<Option<_>>()?
            } else {
                vec![if item.starts_with('#') { item.to_string() } else { unescaped(item) }]
            };
            if ends.len() == 1 && ends[0].is_empty() {
                continue;
            }
            let part = match ends[0].to_lowercase().as_str() {
                "#all" => Some((self.area.0, self.area.2)),
                "#data" => Some((first, last)),
                "#headers" if self.headings => Some((self.area.0, self.area.0)),
                "#totals" if self.totals => Some((self.area.2, self.area.2)),
                "#this row" => {
                    is_this = true;
                    continue;
                }
                special if special.starts_with('#') && !is_list => return None,
                _ => None,
            };
            if let Some((top, bottom)) = part {
                rows = Some(rows.map_or((top, bottom), |(t, b)| (t.min(top), b.max(bottom))));
                continue;
            }
            let at = |name: &String| self.column(name).map(|c| self.area.1 + c as u32);
            columns = Some(match ends.as_slice() {
                [one] => (at(one)?, at(one)?),
                [from, to] => (at(from)?.min(at(to)?), at(from)?.max(at(to)?)),
                _ => return None,
            });
        }
        let columns = columns.unwrap_or((self.area.1, self.area.3));
        Some((if is_this { None } else { Some(rows.unwrap_or((first, last))) }, columns))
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

    /// The same with its table as it is now: a macro may have added or deleted rows since.
    fn now(&self) -> List {
        let now = |table: &Table| tables_on(self.sheet.name()).find(|t| t.name == table.name).unwrap_or_else(|| table.clone());
        self.with(match &self.part {
            Part::Tables => Part::Tables,
            Part::Table(t) => Part::Table(now(t)),
            Part::Columns(t) => Part::Columns(now(t)),
            Part::Column(t, at) => Part::Column(now(t), *at),
            Part::Rows(t) => Part::Rows(now(t)),
            Part::Row(t, at) => Part::Row(now(t), *at),
        })
    }

    /// `ListRows.Add(Position, AlwaysInsert)`, in a macro.
    pub(crate) fn add(&self, args: Vec<Variant>, named: Vec<(&str, Variant)>) -> VbaResult<Variant> {
        let Part::Rows(table) = &self.part else {
            return Err(VbaError::with_description(1004, format!("Codcel can't add to {}", self.type_name())));
        };
        let slots = crate::objects::bind(&["position", "alwaysinsert"], args, named)?;
        let position = slots[0].as_ref().map(|position| c_lng(&position.default_value())).transpose()?;
        let live = self.sheet.live().ok_or_else(no_such_member)?;
        let at = live.add_table_row(&table.name, position)?;
        Ok(list(self.with(Part::Row(table.clone(), at)).now()))
    }

    /// `ListRows(2).Delete`, in a macro.
    pub(crate) fn delete(&self) -> VbaResult<()> {
        let Part::Row(table, at) = &self.part else {
            return Err(VbaError::with_description(1004, format!("Codcel can't delete a {}", self.type_name())));
        };
        self.sheet.live().ok_or_else(no_such_member)?.delete_table_row(&table.name, *at)
    }

    /// `ListObject.AutoFilter` and `ShowAutoFilter`, in a macro.
    pub(crate) fn filter(&self, member: &str) -> VbaResult<Variant> {
        let Part::Table(table) = &self.part else { return Err(no_such_member()) };
        crate::live::table_filter(&self.sheet, &table.name, member)
    }

    /// `ListObject.ShowAutoFilter = x`, in a macro.
    pub(crate) fn show_filter(&self, value: &Variant) -> VbaResult<()> {
        let Part::Table(table) = &self.part else { return Err(no_such_member()) };
        crate::live::show_table_filter(&self.sheet, &table.name, value)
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
        let this = self.now();
        let all = |parts: Vec<Part>| Some(parts.into_iter().map(|part| list(self.with(part))).collect());
        match &this.part {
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
        let this = self.now();
        let (area, columns) = match &this.part {
            Part::Row(t, at) if *at >= t.rows() => return Err(range::application_error()),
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
        let this = self.now();
        let (table, left, right) = match (&this.part, wanted) {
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
    tables_now().into_iter().filter(move |t| t.sheet.to_lowercase() == sheet)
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
    let tables = tables_now();
    let Some(table) = tables.iter().find(|t| t.name.to_lowercase() == name.to_lowercase()) else { return Ok(None) };
    let wrong = || VbaError::with_description(1004, format!("Range(\"{text}\"): not a part of the table {}", table.name));
    let (rows, (left, right)) = table.part(inside).ok_or_else(wrong)?;
    let (top, bottom) = rows.ok_or_else(wrong)?;
    Ok(Some((table.sheet.clone(), (top, left, bottom, right))))
}

/// The workbook's tables, as a macro has them now.
pub(crate) fn tables_now() -> Vec<Table> {
    crate::settings::current(|s| {
        let live = s.workbook.sheets.iter().find_map(|sheet| sheet.live()).map(|live| live.tables_now());
        live.unwrap_or_else(|| s.workbook.facts.tables.clone())
    })
}

/// The nearest first or last row (or, going across, column) of a table of the sheet in the direction `step` from
/// a cell, where `End` stops.
pub(crate) fn next_edge(sheet: &str, (row, column): (u32, u32), step: (i64, i64)) -> Option<u32> {
    let edges = tables_on(sheet).filter_map(|t| {
        let (top, left, bottom, right) = t.area;
        let (from, lines, is_beside) =
            if step.0 != 0 { (row, [top, bottom], (left..=right).contains(&column)) } else { (column, [left, right], (top..=bottom).contains(&row)) };
        let ahead = lines.into_iter().filter(|line| if step.0 + step.1 > 0 { *line > from } else { *line < from });
        is_beside.then(|| ahead.min_by_key(|line| line.abs_diff(from))).flatten()
    });
    edges.min_by_key(|line| line.abs_diff(if step.0 != 0 { row } else { column }))
}

/// `formula`, as the file has it, with its references to tables as Excel shows them in the cell `at` of a sheet:
/// `[@Units]` for `Sales[[#This Row],[Units]]` in the table itself.
pub(crate) fn as_shown(tables: &[Table], formula: &str, sheet: &str, at: (u32, u32)) -> String {
    if !formula.contains('[') {
        return formula.to_string();
    }
    let own = tables.iter().find(|t| holds(t, sheet, at)).map(|t| t.name.to_lowercase());
    references(formula, |name, inside| {
        let table = tables.iter().find(|t| t.name.eq_ignore_ascii_case(name))?;
        let is_own = own.as_deref() == Some(&table.name.to_lowercase());
        let name = |shown: bool| if shown { name } else { "" };
        let trimmed = inside.trim();
        if trimmed.to_lowercase().starts_with("[#this row]") {
            let rest = trimmed["[#this row]".len()..].trim_start_matches([',', ' ']);
            let is_plain = |c: &str| c.chars().all(char::is_alphanumeric);
            let one = rest.strip_prefix('[').and_then(|rest| rest.strip_suffix(']')).filter(|c| is_plain(c));
            return Some(format!("{}[@{}]", name(!is_own), one.unwrap_or(rest)));
        }
        let is_column = !trimmed.is_empty() && !trimmed.starts_with(['[', '#', '@']);
        Some(format!("{}[{inside}]", name(!(is_own && is_column))))
    })
}

/// The other way: `Sales[[#This Row],[Units]]` for `[@Units]`, as the file has it.
pub(crate) fn as_saved(tables: &[Table], formula: &str, sheet: &str, at: (u32, u32)) -> String {
    if !formula.contains('[') {
        return formula.to_string();
    }
    let own = tables.iter().find(|t| holds(t, sheet, at));
    references(formula, |name, inside| {
        let table = if name.is_empty() { own } else { tables.iter().find(|t| t.name.eq_ignore_ascii_case(name)) }?;
        let trimmed = inside.trim();
        let Some(rest) = trimmed.strip_prefix('@') else {
            // `[-1]` in `R[-1]C` isn't a column.
            return (!name.is_empty() || table.part(trimmed).is_some()).then(|| format!("{}[{inside}]", table.name));
        };
        Some(match rest.trim() {
            "" => format!("{}[#This Row]", table.name),
            rest if rest.starts_with('[') => format!("{}[[#This Row],{rest}]", table.name),
            rest => format!("{}[[#This Row],[{rest}]]", table.name),
        })
    })
}

fn holds(table: &Table, sheet: &str, (row, column): (u32, u32)) -> bool {
    let area = table.area;
    table.sheet.eq_ignore_ascii_case(sheet) && (area.0..=area.2).contains(&row) && (area.1..=area.3).contains(&column)
}

/// `formula` with what `other` gives for each `name[inside]`, if anything; the name may be empty.
fn references(formula: &str, other: impl Fn(&str, &str) -> Option<String>) -> String {
    let is_word = |c: char| c.is_alphanumeric() || matches!(c, '_' | '.' | '\\');
    let (mut out, mut rest) = (String::with_capacity(formula.len()), formula);
    while let Some(c) = rest.chars().next() {
        if matches!(c, '"' | '\'') {
            let end = rest[1..].find(c).map_or(rest.len(), |end| end + 2);
            out.push_str(&rest[..end]);
            rest = &rest[end..];
            continue;
        }
        let name = &rest[..rest.find(|c| !is_word(c)).unwrap_or(rest.len())];
        let after = &rest[name.len()..];
        if !after.starts_with('[') {
            let length = name.len().max(c.len_utf8());
            out.push_str(&rest[..length]);
            rest = &rest[length..];
            continue;
        }
        let (mut depth, mut escaped) = (0, false);
        let end = after.char_indices().find(|(_, c)| {
            let is_plain = !escaped;
            escaped = is_plain && *c == '\'';
            depth += i32::from(is_plain && *c == '[') - i32::from(is_plain && *c == ']');
            depth == 0
        });
        let end = end.map_or(after.len(), |(at, _)| at + 1);
        let whole = &rest[..name.len() + end];
        let inside = after[1..end].strip_suffix(']').unwrap_or(&after[1..end]);
        out.push_str(&other(name, inside).unwrap_or_else(|| whole.to_string()));
        rest = &rest[whole.len()..];
    }
    out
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

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn references_are_shown_as_excel_shows_them() {
        let columns = ["Units", "Net price", "Net_u", "Net#"].map(String::from).to_vec();
        let sales = Table { name: "Sales".into(), sheet: "Data".into(), area: (3, 2, 7, 5), headings: true, totals: false, empty: false, columns };
        let tables = [sales];
        for (saved, own, elsewhere) in [
            ("Sales[[#This Row],[Units]]*2", "[@Units]*2", "Sales[@Units]*2"),
            ("Sales[[#This Row],[Net price]]", "[@[Net price]]", "Sales[@[Net price]]"),
            ("Sales[[#This Row],[Net_u]]", "[@[Net_u]]", "Sales[@[Net_u]]"),
            ("Sales[[#This Row],[Net'#]]", "[@[Net'#]]", "Sales[@[Net'#]]"),
            ("Sales[[#This Row],[Units]:[Net price]]", "[@[Units]:[Net price]]", "Sales[@[Units]:[Net price]]"),
            ("SUM(Sales[Units])", "SUM([Units])", "SUM(Sales[Units])"),
            ("SUM(Sales[[#All],[Units]])", "SUM(Sales[[#All],[Units]])", "SUM(Sales[[#All],[Units]])"),
            ("ROWS(Sales)&\"Sales[Units]\"", "ROWS(Sales)&\"Sales[Units]\"", "ROWS(Sales)&\"Sales[Units]\""),
        ] {
            assert_eq!(as_shown(&tables, saved, "Data", (4, 5)), own);
            assert_eq!(as_shown(&tables, saved, "Data", (4, 9)), elsewhere);
            assert_eq!(as_saved(&tables, own, "Data", (4, 5)), saved);
            assert_eq!(as_saved(&tables, elsewhere, "Data", (4, 9)), saved);
        }
        assert_eq!(as_saved(&tables, "R[-1]C+RC[-2]", "Data", (4, 5)), "R[-1]C+RC[-2]");
    }
}
