//! Tables that grow and shrink. A value typed just below a table makes it longer, as `ListRows.Add` does, and
//! deleted rows make it shorter. References to all of its rows follow, the new rows get the columns' formulas,
//! and `Rates[Price]` in a formula is the cells the table has now.
//!
//! What Excel does was measured with 5,600 random references. What isn't done is an error: a table without
//! headings, and a formula written just below a table. Columns are in `columns.rs`.

use super::events::Event;
use super::formulas::Lost;
use super::moves::{failed, same_formula, Content, Put, LAST_COLUMN};
use super::shift::Shift;
use super::{within, Area, LiveSheet, LiveWorkbook, Look, Place};
use crate::error::{VbaResult, ENDED};
use crate::tables::Table;
use crate::variant::Variant;

/// The formula that all the cells of a column have, and new ones get.
#[derive(Debug, Clone, PartialEq)]
pub(super) enum Calculated {
    None,
    /// In R1C1 form.
    Formula(String),
    /// Codcel doesn't know whether Excel still has one.
    Unsure,
}

/// A table as it is now.
#[derive(Debug, Clone, PartialEq)]
pub(super) struct LiveTable {
    pub(super) table: Table,
    /// Its sheet.
    pub(super) on: usize,
    pub(super) columns: Vec<Calculated>,
    /// Which column each is: the numbers stay when others come and go.
    pub(super) ids: Vec<u32>,
    /// Which table it is, whatever its name.
    pub(super) id: u32,
    /// The name it was saved with; None for one a macro made.
    pub(super) was: Option<String>,
    /// What its row of totals has while it is hidden.
    pub(super) kept: super::totals_row::Kept,
}

/// What put cells just below a table.
#[derive(Clone, Copy, PartialEq)]
pub(super) enum By {
    /// An assignment.
    Typing,
    /// One of an array, or of the values of other cells.
    Listing,
    Pasting,
    Filling,
}

/// The cells that `area` of the sheet `on` is once the table with the rows `body` below its headings has
/// `count` more: a reference to all of its rows, with or without the headings, has the new ones too.
pub(super) fn grown((on, body): (usize, Area), count: u32, (sheet, area): (usize, Area)) -> Area {
    let has_all = area.2 == body.2 && (area.0 == body.0 || area.0 + 1 == body.0);
    let is_in = sheet == on && body.1 <= area.1 && area.3 <= body.3;
    if is_in && has_all { (area.0, area.1, area.2 + count, area.3) } else { area }
}

impl LiveTable {
    /// Its rows without the headings and totals; the blank one of an empty table.
    pub(super) fn body(&self) -> Area {
        let (first, last) = self.table.body();
        (first, self.table.area.1, last, self.table.area.3)
    }

    /// Whether `area` is whole rows of the table.
    pub(super) fn is_of_rows(&self, area: Area) -> bool {
        let body = self.body();
        (area.1, area.3) == (body.1, body.3) && body.0 <= area.0 && area.2 <= body.2
    }

    fn shown(&self) -> &str {
        &self.table.name
    }
}

impl LiveWorkbook {
    /// The tables as the workbook was saved.
    pub(super) fn saved_tables(&self) -> Vec<LiveTable> {
        let facts = self.workbook();
        // Without their numbers, which a file always has, they are counted.
        let live = |(at, table): (usize, &Table)| {
            let on = self.saved_position(&table.sheet)?;
            let columns = (0..table.columns.len()).map(|column| self.calculated(table, column)).collect();
            let id = self.facts.table_id(&table.name).unwrap_or(at as u32 + 1);
            let mut kept = super::totals_row::Kept::default();
            kept.is_unknown = self.facts.had_totals(&table.name);
            Some(LiveTable { kept, table: table.clone(), on, columns, ids: (0..table.columns.len() as u32).collect(), id, was: Some(table.name.clone()) })
        };
        facts.tables.iter().enumerate().filter_map(live).collect()
    }

    /// The formula a column was saved with, as most of its cells have it: the file has it for one cell only.
    fn calculated(&self, table: &Table, column: usize) -> Calculated {
        let Some(formula) = self.facts.calculated(&table.name, column) else { return Calculated::None };
        let (first, last) = table.body();
        let at = table.area.1 + column as u32;
        let mut found: Vec<(String, usize)> = Vec::new();
        for text in (first..=last).filter_map(|row| self.facts.r1c1(&table.sheet, row, at)) {
            match found.iter_mut().find(|(other, _)| *other == text) {
                Some((_, count)) => *count += 1,
                None => found.push((text, 1)),
            }
        }
        let most = found.into_iter().max_by_key(|(_, count)| *count).map(|(text, _)| text);
        Calculated::Formula(most.unwrap_or_else(|| crate::cells::relative(&formula, first, at)))
    }

    /// The tables with other cells than the workbook was saved with.
    pub(super) fn tables_changed(&self) -> Vec<(usize, Area, String)> {
        let Some(names) = self.state().names.clone() else { return Vec::new() };
        let facts = self.workbook();
        let is_other = |now: &&LiveTable| facts.tables.iter().find(|was| was.name == now.table.name).is_none_or(|was| was.sheet != now.table.sheet || was.area != now.table.area || was.empty != now.table.empty || was.totals != now.table.totals);
        names.tables.iter().filter(is_other).map(|now| (now.on, now.table.area, now.table.name.clone())).collect()
    }

    /// The rows of totals that weren't there when the workbook was saved, and without cells those that are gone.
    pub(super) fn totals_changed(&self) -> Vec<(String, Option<(usize, Area)>)> {
        let Some(names) = self.state().names.clone() else { return Vec::new() };
        let had = |now: &LiveTable| self.workbook().tables.iter().any(|was| now.was.as_ref() == Some(&was.name) && was.totals);
        let row = |t: &LiveTable| t.table.totals.then_some((t.on, (t.table.area.2, t.table.area.1, t.table.area.2, t.table.area.3)));
        names.tables.iter().filter(|now| had(now) != now.table.totals).map(|now| (now.table.name.clone(), row(now))).collect()
    }

    /// Gives tables the cells and rows of `totals` an earlier run left them with, and the headings that `heading` finds among its changes.
    /// Gives those that change.
    pub(super) fn apply_tables(&self, changed: &[(usize, Area, String)], totals: &[(String, bool)], heading: &dyn Fn(usize, Place) -> Option<String>) -> VbaResult<Vec<(usize, Area, String)>> {
        let mut names = (*self.names()).clone();
        let mut before: Vec<Area> = names.tables.iter().map(|t| t.table.area).collect();
        let totals_of = |name: &str| totals.iter().find(|(table, _)| table.eq_ignore_ascii_case(name)).map(|(_, has)| *has);
        for (on, area, name) in changed {
            let own = names.tables.iter_mut().find(|t| t.table.name.eq_ignore_ascii_case(name) && t.on == *on);
            let Some(own) = own else {
                if area.2 == area.0 || names.tables.iter().any(|t| t.table.name.eq_ignore_ascii_case(name)) {
                    return Err(failed(&format!("the table {name} can't have these cells")));
                }
                self.made_before(&mut names, *on, *area, name, totals_of(name) == Some(true));
                continue;
            };
            if let Some(has) = totals_of(name) {
                own.kept.is_unknown = own.table.totals && !has;
                own.table.totals = has;
            }
            if area.2 - area.0 < u32::from(own.table.headings) + u32::from(own.table.totals) {
                return Err(failed(&format!("the table {name} can't have these cells")));
            }
            own.table.area = *area;
        }
        before.extend(names.tables[before.len()..].iter().map(|t| t.table.area));
        let mut all = changed.to_vec();
        for (own, was) in names.tables.iter_mut().zip(before) {
            let now = self.columns_left(own, was, heading);
            if now == own.table.columns {
                continue;
            }
            // Those with other names are looked at once their cells are there.
            let same = |name: &String| own.table.columns.iter().position(|old| old == name).map(|at| own.columns[at].clone());
            own.columns = now.iter().map(|name| same(name).unwrap_or(Calculated::None)).collect();
            own.ids = (0..now.len() as u32).collect();
            own.table.columns = now;
            if !all.iter().any(|(on, _, name)| *on == own.on && *name == own.table.name) {
                all.push((own.on, own.table.area, own.table.name.clone()));
            }
        }
        if !all.is_empty() {
            self.set_names(names);
            self.state().moved_names.extend(all.iter().map(|(.., name)| name.to_lowercase()));
        }
        Ok(all)
    }

    /// Once the cells of an earlier run are there: which tables are empty, and which columns still have their formula.
    pub(super) fn settle_tables(&self, changed: &[(usize, Area, String)]) {
        let mut names = (*self.names()).clone();
        for own in names.tables.iter_mut().filter(|t| changed.iter().any(|(on, _, name)| t.on == *on && t.table.name == *name)) {
            let body = own.body();
            let cells: Vec<Place> = (body.1..=body.3).map(|column| (body.0, column)).collect();
            own.table.empty = body.0 == body.2 && cells.iter().all(|at| !self.is_used(own.on, *at));
            let was = self.workbook().tables.iter().find(|t| Some(&t.name) == own.was.as_ref()).map(|t| t.columns.clone()).unwrap_or_default();
            for ((column, calculated), name) in (body.1..=body.3).zip(&mut own.columns).zip(&own.table.columns) {
                if !was.contains(name) && !own.table.empty {
                    let texts: Vec<Option<String>> = (body.0..=body.2).map(|row| self.formula_in((own.on, (row, column)))).collect();
                    *calculated = self.formula_of_all(&texts);
                    continue;
                }
                let Calculated::Formula(formula) = calculated else { continue };
                let has = |row: u32| self.formula_in((own.on, (row, column))).is_some_and(|text| same_formula(&text, formula));
                if !own.table.empty && !(body.0..=body.2).any(has) {
                    let texts: Vec<Option<String>> = (body.0..=body.2).map(|row| self.formula_in((own.on, (row, column)))).collect();
                    *calculated = if texts.iter().any(Option::is_some) { self.formula_of_all(&texts) } else { Calculated::Unsure };
                }
            }
        }
        self.set_names(names);
    }

    /// The formula of a column all of whose cells have these.
    pub(super) fn formula_of_all(&self, texts: &[Option<String>]) -> Calculated {
        match texts.first() {
            Some(None) if texts.iter().all(Option::is_none) => Calculated::None,
            Some(Some(first)) if texts.iter().all(|text| text.as_deref().is_some_and(|text| same_formula(text, first))) => Calculated::Formula(first.clone()),
            _ => Calculated::Unsure,
        }
    }

    pub(super) fn is_used(&self, sheet: usize, at: Place) -> bool {
        self.state().sheets[sheet].is_used(at)
    }

    /// The formula of a cell in R1C1 form.
    pub(super) fn formula_in(&self, (sheet, at): (usize, Place)) -> Option<String> {
        if let Some(new) = self.new_in((sheet, at)) {
            return Some(new.text.clone());
        }
        let has = self.state().sheets[sheet].formulas.contains(&at);
        if has { self.facts.r1c1(self.sheets[sheet].name, at.0, at.1) } else { None }
    }

    /// Whether the formula, in a cell of the row `at` has, is an error as it refers to the row it is in of a table
    /// that hasn't got it: None when it has, false when Codcel doesn't know what it makes of the error.
    pub(super) fn is_beside_rows(&self, text: &str, at: Place) -> Option<bool> {
        if !text.contains('[') {
            return None;
        }
        let names = self.names();
        let is_beside = std::cell::Cell::new(false);
        crate::tables::each_table(text, |name, inside| {
            let own = names.tables.iter().find(|t| t.table.name.eq_ignore_ascii_case(name))?;
            let body = own.body();
            let is_row = own.table.part(inside?).is_some_and(|(rows, _)| rows.is_none());
            is_beside.set(is_beside.get() || (is_row && !(body.0..=body.2).contains(&at.0)));
            None
        });
        is_beside.get().then(|| super::totals::passes_errors_on(text))
    }

    /// Whether a formula is the text its cell was saved with, `saved`, as Excel shows both: `[@Units]` is
    /// `Sales[@Units]` in a row the table had before, and stays when the table gets another name.
    pub(super) fn is_shown_as(&self, text: &str, saved: &str, (sheet, at): (usize, Place)) -> bool {
        if !text.contains('[') {
            return super::moves::same_formula(saved, text);
        }
        let now: Vec<Table> = self.names().tables.iter().map(|t| t.table.clone()).collect();
        let now = crate::tables::as_shown(&now, text, self.tab(sheet), at);
        super::moves::same_formula(&crate::tables::as_shown(&self.workbook().tables, saved, self.sheets[sheet].name, at), &now)
    }

    /// Changes one of the tables.
    pub(super) fn change_table(&self, which: usize, change: impl FnOnce(&mut LiveTable)) {
        let mut names = (*self.names()).clone();
        change(&mut names.tables[which]);
        self.set_names(names);
    }

    /// An error that stops the macro whatever its `On Error`: the cells are changed already, and Excel would
    /// have done more.
    pub(super) fn stop_table(&self, why: &str) -> crate::error::VbaError {
        self.state().stopped.get_or_insert(failed(why));
        crate::error::VbaError::new(ENDED)
    }

    /// What Excel does to the tables of a sheet when a macro has written to the cells `area`: a table just above
    /// takes them as new rows and one just left of them as new columns, and a formula may fill its column.
    pub(super) fn tables_follow(&self, sheet: usize, areas: &[Area], by: By) -> VbaResult<()> {
        // Those of a protected sheet don't get longer.
        if self.blocks(sheet) {
            return Ok(());
        }
        let names = self.names();
        // The headings that Excel changes have events of their own.
        let mut headings = Vec::new();
        for which in (0..names.tables.len()).filter(|which| names.tables[*which].on == sheet) {
            for area in areas {
                let has_totals = names.tables[which].table.totals;
                if by == By::Filling && has_totals && self.fills_totals(&names.tables[which], *area) {
                    return Err(self.stop_table(&format!("Codcel can't fill cells into the row of totals of the table {}", names.tables[which].shown())));
                }
                let wider = self.widened(which, *area, areas.len() == 1, by).map_err(|error| self.stop_table(&error.description))?;
                headings.extend(self.totals_follow(which, *area).map_err(|error| self.stop_table(&error.description))?);
                headings.extend(wider);
                self.table_follows(which, &self.names().tables[which], *area, areas.len() == 1, by)?;
            }
        }
        headings.iter().try_for_each(|cell| self.raise(Event::Change, sheet, &[*cell]))
    }

    /// Whether `area` has cells of a table's row of totals and of the row above, which Excel fills by moving the totals.
    fn fills_totals(&self, table: &LiveTable, area: Area) -> bool {
        let whole = table.table.area;
        area.0 < whole.2 && whole.2 <= area.2 && area.1 <= whole.3 && whole.1 <= area.3
    }

    /// What the cells `area`, once written, do to the headings and the width of a table: gives the cells of the
    /// headings that Excel changes itself.
    fn widened(&self, which: usize, area: Area, alone: bool, by: By) -> VbaResult<Vec<Area>> {
        let names = self.names();
        let table = &names.tables[which];
        let (sheet, whole) = (table.on, table.table.area);
        let is_beside = whole.0 <= area.0 && area.2 <= whole.2 && whole.1 <= area.1 && area.1 <= whole.3 + 1 && area.3 > whole.3;
        let is_wider = alone && is_beside && {
            let columns = whole.3 + 1..=area.3.min(self.last(sheet).1);
            let is_used = |rows: std::ops::RangeInclusive<u32>, inside: bool| {
                rows.into_iter().any(|row| columns.clone().any(|column| within(&area, (row, column)) == inside && self.is_used(sheet, (row, column))))
            };
            is_used(area.0..=area.2, true) && !is_used(whole.0..=whole.2, false)
        };
        let met = (area.1.max(whole.1), area.3.min(whole.3));
        let has_headings = table.table.headings && met.0 <= met.1 && area.0 <= whole.0 && whole.0 <= area.2;
        if !is_wider && !has_headings {
            return Ok(Vec::new());
        }
        let right = if is_wider { area.3 } else { whole.3 };
        // A value in the blank row of a table without rows makes it one, which gets no formulas then.
        let fills_row = is_wider && table.table.empty && (area.0..=area.2).contains(&table.body().0);
        let cells = self.headings_follow(which, if has_headings { (area.1, right) } else { (whole.3 + 1, right) }, right, by != By::Typing)?;
        if fills_row {
            self.change_table(which, |table| table.table.empty = false);
        }
        Ok(cells)
    }

    fn table_follows(&self, which: usize, table: &LiveTable, area: Area, alone: bool, by: By) -> VbaResult<()> {
        let whole = table.table.area;
        let body = table.body();
        let name = table.shown();
        let sheet = table.on;
        let met = (area.0.max(whole.0), area.1.max(whole.1), area.2.min(whole.2), area.3.min(whole.3));
        let meets = met.0 <= met.2 && met.1 <= met.3;
        let inside = (met.0.max(body.0), met.1, met.2.min(body.2), met.3);
        if meets && inside.0 <= inside.2 && !table.table.empty {
            for column in inside.1..=inside.3 {
                self.column_follows(which, column, inside, alone && super::moves::is_one(area) && by == By::Typing)?;
            }
        }
        if !alone || table.table.totals && area.0 > body.2 {
            return Ok(());
        }
        // The last row that has something in it.
        let last = if table.table.empty { body.0 - 1 } else { body.2 };
        let blank = |rows: std::ops::RangeInclusive<u32>, columns: std::ops::RangeInclusive<u32>| {
            rows.clone().all(|row| columns.clone().all(|column| within(&area, (row, column)) || !self.is_used(sheet, (row, column))))
        };
        let written = |new: Area| {
            let (bottom, right) = self.last(sheet);
            (new.0..=new.2.min(bottom)).flat_map(|row| (new.1..=new.3.min(right)).map(move |column| (row, column))).filter(|at| self.is_used(sheet, *at)).collect::<Vec<_>>()
        };
        let below = whole.1 <= area.1 && area.3 <= whole.3 && whole.0 <= area.0 && area.0 <= last + 1 && area.2 > last;
        if !below || area.2 >= super::moves::LAST_ROW {
            return Ok(());
        }
        let cells = written((area.0.max(last + 1), area.1, area.2, area.3));
        if cells.is_empty() || !blank(last + 1..=area.2, whole.1..=whole.3) {
            return Ok(());
        }
        if !table.table.headings {
            return Err(self.stop_table(&format!("Codcel can't add rows to the table {name}, which has no headings")));
        }
        let is_formula = |at: &Place| self.state().sheets[sheet].formulas.contains(at);
        let has_formula = match by {
            By::Typing | By::Listing => cells.iter().any(is_formula),
            By::Pasting => cells.iter().all(is_formula),
            By::Filling => false,
        };
        if has_formula {
            return Err(self.stop_table(&format!("Codcel can't tell what Excel changes when a formula is written just below the table {name}")));
        }
        self.grow(which, table, area.2 - last).map_err(|error| self.stop_table(&error.description))
    }

    /// A column some or all of whose cells were written to: `inside` are those of the table.
    fn column_follows(&self, which: usize, column: u32, inside: Area, typed_one: bool) -> VbaResult<()> {
        let tables = self.names();
        let table = &tables.tables[which];
        let (sheet, body) = (table.on, table.body());
        let own = &table.columns[(column - body.1) as usize];
        let texts: Vec<Option<String>> = (inside.0..=inside.2).map(|row| self.formula_in((sheet, (row, column)))).collect();
        if (inside.0, inside.2) == (body.0, body.2) {
            // All of them.
            let now = self.formula_of_all(&texts);
            if *own != now {
                self.change_table(which, |table| table.columns[(column - body.1) as usize] = now);
            }
            return Ok(());
        }
        let (true, Some(new)) = (typed_one, texts[0].as_ref()) else { return Ok(()) };
        // A formula in one cell fills the column when nothing else is in it, or only its formula.
        let others = || (body.0..=body.2).filter(|row| *row != inside.0);
        let is_blank = others().all(|row| !self.is_used(sheet, (row, column)));
        let has_own = |formula: &str| others().all(|row| self.formula_in((sheet, (row, column))).is_some_and(|text| same_formula(&text, formula)));
        let fills = match own {
            _ if is_blank => true,
            Calculated::Formula(formula) => !same_formula(formula, new) && has_own(formula),
            _ => false,
        };
        if !fills {
            return Ok(());
        }
        let puts = others().map(|row| Put { at: (row, column), content: Some(Content::Formula(new.clone(), None)), look: None }).collect();
        self.put(sheet, puts).map_err(|error| self.stop_table(&error.description))?;
        self.change_table(which, |table| table.columns[(column - body.1) as usize] = Calculated::Formula(new.clone()));
        Ok(())
    }

    /// The table has `count` more rows, below its others, whose cells are there already.
    pub(super) fn grow(&self, which: usize, table: &LiveTable, count: u32) -> VbaResult<()> {
        let (sheet, body) = (table.on, table.body());
        // The number formats that all of a column has, before the names are others.
        let look = |at: Place| self.look(&mut self.state().sheets[sheet], sheet, at);
        let looks: Vec<Option<Look>> = (body.1..=body.3)
            .map(|column| {
                let first = look((body.0, column));
                (first != Look::General && (body.0..=body.2).all(|row| look((row, column)) == first)).then_some(first)
            })
            .collect();
        let faces: Vec<_> = (body.1..=body.3).map(|column| self.face_of_all(sheet, (body.0, column, body.2, column))).collect();
        let first = if table.table.empty { body.0 } else { body.2 + 1 };
        let more = if table.table.empty { count - 1 } else { count };
        if more > 0 {
            let area_of = |on: usize, area: Area| Ok::<_, Lost>((on, grown((sheet, body), more, (on, area))));
            self.check_growth(&area_of)?;
            self.with_names(&area_of, |names| {
                let others = self.formulas_follow(("extend", &|_| false), &area_of, names)?;
                self.put_formulas(others)
            })?;
        }
        if table.table.empty {
            self.change_table(which, |table| table.table.empty = false);
        }
        let new: Vec<u32> = (first..first + count).collect();
        let puts = looks.iter().zip(body.1..).filter_map(|(look, column)| Some((look.as_ref()?, column))).flat_map(|(look, column)| new.iter().map(move |row| Put { at: (*row, column), content: None, look: Some(*look) }));
        self.put(sheet, puts.collect())?;
        for (face, column) in faces.into_iter().zip(body.1..) {
            match face {
                Some(face) => self.bring_faces(sheet, new.iter().map(|row| ((*row, column), face.clone())).collect()),
                None => self.forget_faces(sheet, (first, column, first + count - 1, column)),
            }
        }
        self.forget_rules(sheet, &[(first, body.1, first + count - 1, body.3)]);
        self.fill_new_rows(which, &new)
    }

    /// The table has only its first `count` rows, and references to all of its rows have only these. The cells
    /// below stay where they are.
    pub(super) fn shrink(&self, table: &LiveTable, count: u32) -> VbaResult<()> {
        let (on, body) = (table.on, table.body());
        let gone = body.2 - body.0 + 1 - count;
        let area_of = |sheet: usize, area: Area| {
            let is_longer = grown((on, body), 1, (sheet, area)) != area;
            Ok::<_, Lost>((sheet, if is_longer { (area.0, area.1, area.2 - gone, area.3) } else { area }))
        };
        self.check_growth(&area_of)?;
        self.with_names(&area_of, |names| {
            let others = self.formulas_follow(("shorten", &|_| false), &area_of, names)?;
            self.put_formulas(others)
        })
    }

    /// `RemoveDuplicates` in a table: all of its rows are compared, whichever `area` has, by these of its
    /// `columns`. Gives the cells of the two `Change` events; none when there were no duplicates.
    pub(super) fn remove_table_duplicates(&self, sheet: usize, area: Area, columns: &[i32], with_headings: bool) -> VbaResult<Vec<Area>> {
        let names = self.names();
        let inside = |t: &LiveTable| {
            let whole = t.table.area;
            t.on == sheet && whole.0 <= area.0 && area.2 <= whole.2 && whole.1 <= area.1 && area.3 <= whole.3
        };
        let found = names.tables.iter().position(inside).ok_or_else(|| failed("Codcel can't remove duplicates in cells of which only some are in a table"))?;
        let table = &names.tables[found];
        let (whole, body) = (table.table.area, table.body());
        let refused = |why: &str| Err(failed(&format!("Codcel can't remove duplicates in the table {}: {why}", table.shown())));
        if super::moves::is_one(area) {
            return refused("give all of its cells, not one of them");
        }
        if table.table.totals || !table.table.headings || table.table.empty {
            return refused("it has a row of totals, no headings or no rows");
        }
        if self.has_hidden_rows(sheet, whole) {
            return refused("some of its rows are hidden");
        }
        // The columns are counted from the table's first one, whichever `area` starts with.
        let width = body.3 - body.1 + 1;
        let given = columns.iter().map(|c| u32::try_from(*c).ok().filter(|c| (1..=width).contains(c)).map(|c| c as usize - 1));
        let given: Vec<usize> = given.collect::<Option<_>>().ok_or_else(crate::range::application_error)?;
        let first = if with_headings { whole.0 } else { body.0 };
        let kept = self.first_shown(sheet, (first, body.1), &self.grid(sheet, (first, body.1, body.2, body.3))?, &given)?;
        let rows: Vec<u32> = kept.into_iter().map(|row| first + row as u32).filter(|row| *row >= body.0).collect();
        let count = rows.len() as u32;
        if count == body.2 - body.0 + 1 {
            return Ok(Vec::new());
        }
        if count == 0 {
            return refused("no row would be left");
        }
        self.shrink(table, count)?;
        let moved = || -> VbaResult<()> {
            let mut puts = Vec::new();
            for (to, from) in (body.0..).zip(&rows).filter(|(to, from)| to != *from) {
                for column in body.1..=body.3 {
                    puts.push(Put::held((to, column), self.held(sheet, (*from, column), false)?));
                }
            }
            let freed = (body.0 + count..=body.2).flat_map(|row| (body.1..=body.3).map(move |column| (row, column)));
            puts.extend(freed.map(|at| Put { at, content: Some(Content::Value(Variant::Empty)), look: Some(Look::General) }));
            self.state().sheets[sheet].shapes.sorted.push(whole);
            let moved = (body.0..).zip(&rows).filter(|(to, from)| to != *from);
            let formats = self.formats_of(sheet, sheet, moved.flat_map(|(to, from)| (body.1..=body.3).map(move |column| ((*from, column), (to, column)))));
            self.put(sheet, puts)?;
            self.bring_formats(sheet, formats);
            let freed = (body.0 + count, body.1, body.2, body.3);
            self.note_format(sheet, freed, "General");
            self.clear_faces(sheet, freed);
            self.gather_notes(sheet, body, &rows);
            Ok(())
        };
        moved().map_err(|error| self.stop_table(&error.description))?;
        Ok(vec![(first, body.1, body.2, body.3), (whole.0, whole.1, body.0 + count - 1, whole.3)])
    }

    /// Puts the columns' formulas in the blank cells of new rows.
    fn fill_new_rows(&self, which: usize, rows: &[u32]) -> VbaResult<()> {
        let tables = self.names();
        let table = &tables.tables[which];
        let mut puts = Vec::new();
        for (calculated, column) in table.columns.iter().zip(table.table.area.1..) {
            let blank: Vec<Place> = rows.iter().map(|row| (*row, column)).filter(|at| !self.is_used(table.on, *at)).collect();
            match calculated {
                Calculated::None => {}
                Calculated::Unsure if blank.is_empty() => {}
                Calculated::Unsure => return Err(failed(&format!("Codcel can't tell whether a column of the table {} still has a formula", table.shown()))),
                Calculated::Formula(formula) => {
                    puts.extend(blank.into_iter().map(|at| Put { at, content: Some(Content::Formula(formula.clone(), None)), look: None }));
                }
            }
        }
        self.put(table.on, puts)
    }

    /// What a shift does to the tables, before it is done: an error when that isn't known. Gives the table
    /// that gets new rows, and those to grow with it.
    pub(super) fn shift_tables(&self, shift: &Shift) -> VbaResult<Option<(usize, Vec<u32>)>> {
        let mut grows = None;
        let what = if shift.is_insert() { "insert" } else { "delete" };
        for (which, table) in self.names().tables.iter().enumerate().filter(|(_, t)| t.on == shift.sheet) {
            let (whole, body, name) = (table.table.area, table.body(), table.shown());
            let zone = shift.zone();
            let is_met = zone.0 <= whole.2 && whole.0 <= zone.2 && zone.1 <= whole.3 && whole.1 <= zone.3;
            if !is_met {
                continue;
            }
            let refused = |why: &str| Err(failed(&format!("Codcel can't {what} these cells: {why} the table {name}")));
            let lines = if shift.down { (whole.0, whole.2) } else { (whole.1, whole.3) };
            let across = if shift.down { (whole.1, whole.3) } else { (whole.0, whole.2) };
            let band = shift.band();
            if band.0 > across.0 || band.1 < across.1 {
                return Err(failed("This won't work because it would move cells in a table on your worksheet."));
            }
            let (first, last) = shift.lines();
            if shift.adds == Some(whole) {
                continue;
            }
            // All of it moves.
            if first <= lines.0 && (shift.is_insert() || last < lines.0) {
                continue;
            }
            if !shift.down {
                if band != across && band != (1, super::moves::LAST_ROW) {
                    return Err(failed("This won't work because it would move cells in a table on your worksheet."));
                }
                if !table.table.headings || (!shift.is_insert() && first <= lines.0 && lines.1 <= last) {
                    return refused("it has no headings, or they are all the columns of");
                }
                continue;
            }
            if shift.is_insert() {
                if !table.table.headings || first < body.0 || (first > body.2 && !table.table.totals) || first > body.2 + 1 {
                    return refused("Excel would add rows to");
                }
                if band != across && band != (1, LAST_COLUMN) {
                    return Err(failed("This won't work because it would move cells in a table on your worksheet."));
                }
                grows = Some((which, (first..=last).collect()));
                continue;
            }
            if first < body.0 || (first <= body.0 && last >= body.2) || last.min(whole.2) > body.2 {
                return refused("Excel would delete the headings, the totals or all the rows of");
            }
            if band != across && band != (1, LAST_COLUMN) {
                return Err(failed("This won't work because it would move cells in a table on your worksheet."));
            }
        }
        Ok(grows)
    }

    /// Once rows are inserted in a table: they get its formulas, and look like the row above or, first in the
    /// table, the one below.
    pub(super) fn rows_inserted(&self, (which, rows): (usize, Vec<u32>)) -> VbaResult<()> {
        let tables = self.names();
        let table = &tables.tables[which];
        let body = table.body();
        if let (Some(first), Some(last)) = (rows.first(), rows.last()) {
            let from = if *first == body.0 { last + 1 } else { first - 1 };
            let looks: Vec<(u32, Look)> = (body.1..=body.3).map(|column| (column, self.look(&mut self.state().sheets[table.on], table.on, (from, column)))).collect();
            let puts = rows.iter().flat_map(|row| looks.iter().map(move |(column, look)| Put { at: (*row, *column), content: None, look: Some(*look) })).collect();
            let formats = self.formats_of(table.on, table.on, rows.iter().flat_map(|row| (body.1..=body.3).map(move |column| ((from, column), (*row, column)))));
            self.put(table.on, puts)?;
            self.bring_formats(table.on, formats);
        }
        self.fill_new_rows(which, &rows)
    }

    /// The table all of whose rows are in `area`, which is deleted.
    pub(super) fn emptied(&self, sheet: usize, area: Area) -> Option<usize> {
        let is_emptied = |t: &LiveTable| {
            let body = t.body();
            let columns = (area.1, area.3) == (body.1, body.3) || (area.1, area.3) == (1, LAST_COLUMN);
            t.on == sheet && t.table.headings && area.0 == body.0 && area.2 == body.2 && columns
        };
        self.names().tables.iter().position(is_emptied)
    }

    /// Whether all the cells of a table are in `area`.
    pub(super) fn has_whole_table(&self, sheet: usize, area: Area) -> bool {
        let is_inside = |t: &Area| area.0 <= t.0 && area.1 <= t.1 && t.2 <= area.2 && t.3 <= area.3;
        self.names().tables.iter().any(|t| t.on == sheet && is_inside(&t.table.area))
    }

    /// Whether whole rows and columns that move would take rows of a table with them.
    pub(super) fn meets_table(&self, sheet: usize, area: Area) -> bool {
        let meets = |t: &Area| t.0 <= area.2 && area.0 <= t.2 && t.1 <= area.3 && area.1 <= t.3;
        self.names().tables.iter().any(|t| t.on == sheet && meets(&t.table.area))
    }
}

impl LiveSheet {
    /// The tables of the workbook as they are.
    pub(crate) fn tables_now(&self) -> Vec<Table> {
        self.book.names().tables.iter().map(|t| t.table.clone()).collect()
    }

    pub(super) fn table_named(&self, name: &str) -> VbaResult<(usize, LiveTable)> {
        let names = self.book.names();
        let found = names.tables.iter().position(|t| t.table.name == name).map(|which| (which, names.tables[which].clone()));
        found.ok_or_else(|| failed(&format!("Codcel doesn't know the table {name}")))
    }

    /// `ListRows.Add`: gives the new row's place, from 0.
    pub(crate) fn add_table_row(&self, name: &str, before: Option<i32>) -> VbaResult<usize> {
        self.book.open(self.at)?;
        if self.is_calculating() {
            return Err(crate::error::VbaError::new(crate::objects::NO_SUCH_MEMBER));
        }
        self.check_table_rows()?;
        let (which, table) = self.table_named(name)?;
        let body = table.body();
        let rows = if table.table.empty { 0 } else { body.2 - body.0 + 1 };
        let at = match before {
            None => rows,
            Some(n) => u32::try_from(n).ok().filter(|n| (1..=rows + 1).contains(n)).ok_or_else(|| crate::error::VbaError::new(crate::error::SUBSCRIPT))? - 1,
        };
        if !table.table.headings {
            return Err(failed(&format!("Codcel can't add rows to the table {name}, which has no headings")));
        }
        if at < rows && self.is_filter_on(name) {
            return Err(failed("Can't move cells in a filtered range or table."));
        }
        self.book.state().copied = None;
        let row = body.0 + at;
        let new = (row, body.1, row, body.3);
        if table.table.empty {
            self.book.change_table(which, |table| table.table.empty = false);
            self.book.fill_new_rows(which, &[row])?;
            self.book.raise(Event::Change, self.at, &[new])?;
            self.book.raise(Event::Change, self.at, &[(row + 1, body.1, row + 1, body.3)])?;
            return Ok(0);
        }
        self.book.shift(Shift::of_table(self.at, new, body, true))?;
        self.book.raise(Event::Change, self.at, &[new])?;
        Ok(at as usize)
    }

    /// `ListRows(2).Delete`.
    pub(crate) fn delete_table_row(&self, name: &str, at: usize) -> VbaResult<()> {
        self.book.open(self.at)?;
        if self.is_calculating() {
            return Err(crate::error::VbaError::new(crate::objects::NO_SUCH_MEMBER));
        }
        self.check_table_rows()?;
        let (which, table) = self.table_named(name)?;
        let body = table.body();
        let row = body.0 + at as u32;
        if table.table.empty || row > body.2 {
            return Err(crate::range::application_error());
        }
        if self.is_filter_on(name) {
            return Err(failed("Can't move cells in a filtered range or table."));
        }
        self.book.state().copied = None;
        let gone = (row, body.1, row, body.3);
        if body.0 == body.2 {
            return self.empty_table(which, body);
        }
        self.book.shift(Shift::of_table(self.at, gone, body, false))?;
        self.book.raise(Event::Change, self.at, &[gone])
    }

    /// All rows of a table deleted: a blank one stays. `rows` are those deleted, from the first on.
    pub(super) fn empty_table(&self, which: usize, rows: Area) -> VbaResult<()> {
        let table = self.book.names().tables[which].clone();
        let body = table.body();
        let gone = (rows.0 + 1, rows.1, rows.2, rows.3);
        if gone.0 <= gone.2 {
            self.book.shift(Shift::new(self.at, gone, true, false, false))?;
        }
        let blank = |column: u32| Put { at: (body.0, column), content: Some(Content::Value(Variant::Empty)), look: None };
        self.book.put(self.at, (body.1..=body.3).map(blank).collect())?;
        self.book.change_table(which, |table| table.table.empty = true);
        if gone.0 <= gone.2 { self.book.raise(Event::Change, self.at, &[gone]) } else { Ok(()) }
    }
}

#[cfg(test)]
mod tests {
    use super::super::formulas::{Format, WrittenFormula};
    use super::super::{run, SavedSheet};
    use super::*;
    use crate::boundary::SheetCell;
    use crate::objects::{call, let_member};
    use crate::{Settings, Workbook};
    use codcel_calculation_engine::input::Input;
    use codcel_calculation_engine::value::Value;
    use codcel_calculation_engine::value_format::ValueFormat;
    use std::sync::Arc;

    /// Runs `change` with the table Sales in B2:C4 of Data, and gives the error's text and the kinds and
    /// addresses of what changed.
    fn after(change: impl Fn(&Variant) -> VbaResult<()>) -> (String, Vec<String>) {
        let (error, changed) = after_run(&[], false, change);
        (error, changed.into_iter().map(|c| format!("{} {}", c.kind, c.address)).collect())
    }

    /// The same after an earlier run with these changes, and all of what changed.
    fn after_run(earlier: &[super::super::ChangedCell], totals: bool, change: impl Fn(&Variant) -> VbaResult<()>) -> (String, Vec<super::super::ChangedCell>) {
        const CELLS: &[(u32, u32, SheetCell)] = &[
            (2, 2, SheetCell::Text("Item")), (2, 3, SheetCell::Text("Units")),
            (3, 2, SheetCell::Text("Pear")), (3, 3, SheetCell::Number(1.0)),
            (4, 2, SheetCell::Text("Fig")), (4, 3, SheetCell::Number(2.0)),
        ];
        const KNOWN: &[WrittenFormula] = &[WrittenFormula { pattern: "«c»*2", refused: "", words: &[], missed: &[], paired: &[], counts: false, format: Format::Any }];
        let sheet = SavedSheet { name: "Data", cells: CELLS, live: &[(1, 1, 1_048_576, 16_384)], ..Default::default() };
        let input = Input::new("Test", ValueFormat::default());
        let cells = crate::cells::CellFacts::read("sheet\tData\t-1\n");
        let book = LiveWorkbook::new(vec![sheet], Vec::new(), cells.clone(), input, Box::new(|_, _, _, _| Box::pin(std::future::ready(Ok(Value::None)))));
        let table = Table { name: "Sales".into(), sheet: "Data".into(), area: (2, 2, 4, 3), headings: true, totals, empty: false, columns: vec!["Item".into(), "Units".into()] };
        let facts = Arc::new(crate::facts::Facts { tables: vec![table], cells, ..Default::default() });
        let book = book.with_facts(facts.clone()).with_formulas(KNOWN);
        let settings = Settings { workbook: Workbook { facts, ..Workbook::default() }, ..Settings::default() };
        book.apply(earlier).unwrap();
        let outcome = run(&book, "Data", settings, &[], |settings| {
            crate::settings::enter(settings, || change(&crate::range::active_sheet()?).map(|()| Variant::Empty)).map(|_| ())
        });
        (outcome.error_text, outcome.changed_cells)
    }

    fn write(sheet: &Variant, address: &str, member: &str, value: &str) -> VbaResult<()> {
        let_member(&crate::range::sheet_range(sheet, &address.into(), None)?, member, vec![], &value.into(), false)
    }

    #[test]
    fn a_value_just_below_a_table_makes_it_longer() {
        assert_eq!(after(|sheet| write(sheet, "B5", "Value", "Plum")), (String::new(), vec!["table B2:C5".into(), "text B5".into()]));
        // Not one further down, beside it, or nothing.
        for (address, value) in [("B6", "Plum"), ("A5", "Plum"), ("A5:B5", "Plum"), ("D6", "Plum")] {
            let (error, changed) = after(|sheet| write(sheet, address, "Value", value));
            assert!(error.is_empty() && !changed.iter().any(|c| c.starts_with("table")), "{address}: {error} {changed:?}");
        }
    }

    /// The headings of the table Sales.
    fn headings(sheet: &Variant) -> VbaResult<String> {
        let columns = crate::tables::list_columns(&crate::control::index(&crate::tables::list_objects(sheet)?, &[Variant::Long(1)])?)?;
        let Variant::Object(crate::variant::Object::List(columns)) = &columns else { return Ok(String::new()) };
        let names = columns.items().unwrap_or_default().iter().map(|c| Ok(crate::convert::c_str(&c.default_value())?.to_string_lossy())).collect::<VbaResult<Vec<_>>>()?;
        Ok(names.join("|"))
    }

    #[test]
    fn a_table_gets_columns_and_names_and_goes_on_from_them() {
        let (error, changed) = after_run(&[], false, |sheet| {
            write(sheet, "D3", "Value", "x")?;
            assert_eq!(headings(sheet)?, "Item|Units|Column1");
            write(sheet, "C2", "Value", "Item")?;
            write(sheet, "E2", "Value", "column1")?;
            assert_eq!(headings(sheet)?, "Item|Item2|Column1|column12");
            Ok(())
        });
        assert_eq!(error, "");
        let shown: Vec<String> = changed.iter().map(|c| format!("{} {} {}", c.kind, c.address, c.value)).collect();
        for expected in ["table B2:E4 Sales", "text C2 Item2", "text D2 Column1", "text D3 x", "text E2 column12"] {
            assert!(shown.iter().any(|c| c == expected), "{expected}: {shown:?}");
        }
        let (error, again) = after_run(&changed, false, |sheet| {
            assert_eq!(headings(sheet)?, "Item|Item2|Column1|column12");
            write(sheet, "F2", "Value", "Last")?;
            assert_eq!(headings(sheet)?, "Item|Item2|Column1|column12|Last");
            Ok(())
        });
        assert!(error.is_empty() && again.iter().any(|c| c.kind == "table" && c.address == "B2:F4"), "{error} {again:?}");
        // Only another name, which no table with other cells tells of.
        let (_, renamed) = after_run(&[], false, |sheet| write(sheet, "C2", "Value", "Count"));
        assert!(renamed.iter().all(|c| c.kind != "table"));
        let (error, _) = after_run(&renamed, false, |sheet| {
            assert_eq!(headings(sheet)?, "Item|Count");
            Ok(())
        });
        assert_eq!(error, "");
    }

    /// The table called `name`, or the workbook's tables for none.
    fn table(sheet: &Variant, name: &str) -> VbaResult<Variant> {
        let all = crate::tables::list_objects(sheet)?;
        if name.is_empty() { Ok(all) } else { crate::control::index(&all, &[name.into()]) }
    }

    /// `ListObjects.Add(xlSrcRange, Range(address), , headings)`: the name it gets.
    fn make(sheet: &Variant, address: &str, headings: i32) -> VbaResult<String> {
        let range = crate::range::sheet_range(sheet, &address.into(), None)?;
        let args = vec![Variant::Long(1), range, Variant::Missing, Variant::Long(headings)];
        let made = call(&table(sheet, "")?, "add", args, vec![])?;
        Ok(crate::convert::c_str(&crate::tables::display_name(&made)?)?.to_string_lossy())
    }

    fn shown(changed: &[super::super::ChangedCell]) -> Vec<String> {
        changed.iter().filter(|c| c.kind == "table").map(|c| format!("{}!{} {}", c.sheet, c.address, c.value)).collect()
    }

    #[test]
    fn tables_are_made_and_a_later_run_has_them() {
        let (error, changed) = after_run(&[], false, |sheet| {
            write(sheet, "F2", "Value", "Tax")?;
            write(sheet, "F3:G4", "Value", "1")?;
            assert_eq!(make(sheet, "F2:G4", 1)?, "Table2");
            assert_eq!(make(sheet, "J2:K3", 2)?, "Table3");
            call(&table(sheet, "Table2")?, "unlist", vec![], vec![])?;
            // Its number isn't used again.
            assert_eq!(make(sheet, "F2:G4", 1)?, "Table4");
            Ok(())
        });
        assert_eq!((error.as_str(), shown(&changed)), ("", vec!["Data!J2:K4 Table3".to_string(), "Data!F2:G4 Table4".to_string()]), "{changed:?}");
        let (error, _) = after_run(&changed, false, |sheet| {
            write(sheet, "H2", "Value", "Last")?;
            let columns = crate::tables::list_columns(&table(sheet, "Table4")?)?;
            let Variant::Object(crate::variant::Object::List(columns)) = &columns else { panic!("{columns:?}") };
            assert_eq!(columns.items().unwrap_or_default().len(), 3);
            Ok(())
        });
        assert_eq!(error, "");
        let (error, changed) = after(|sheet| make(sheet, "C4:D9", 1).map(|_| ()));
        assert!(error.starts_with("A table can't overlap another table.") && changed.is_empty(), "{error} {changed:?}");
    }

    #[test]
    fn tables_get_names_and_sizes_and_go() {
        let (error, renamed) = after_run(&[], false, |sheet| {
            let_member(&table(sheet, "Sales")?, "name", vec![], &"Orders".into(), false)?;
            assert!(table(sheet, "Sales").is_err());
            Ok(())
        });
        assert_eq!((error.as_str(), shown(&renamed)), ("", vec!["!Orders Sales".to_string(), "Data!B2:C4 Orders".to_string()]));
        let resize = |sheet: &Variant, name: &str, address: &str| {
            call(&table(sheet, name)?, "resize", vec![crate::range::sheet_range(sheet, &address.into(), None)?], vec![]).map(|_| ())
        };
        let (error, resized) = after_run(&renamed, false, |sheet| resize(sheet, "Orders", "B2:D6"));
        assert_eq!((error.as_str(), shown(&resized)), ("", vec!["!Orders Sales".to_string(), "Data!B2:D6 Orders".to_string()]));
        for address in ["B3:C5", "B2:C2", "E2:F4"] {
            assert!(!after(|sheet| resize(sheet, "Sales", address)).0.is_empty(), "{address}");
        }
        let (error, gone) = after_run(&[], false, |sheet| call(&table(sheet, "Sales")?, "unlist", vec![], vec![]).map(|_| ()));
        assert_eq!((error.as_str(), shown(&gone)), ("", vec!["! Sales".to_string()]));
        // The next value below it is one of a cell.
        let (error, changed) = after_run(&gone, false, |sheet| write(sheet, "B5", "Value", "Plum"));
        assert_eq!((error.as_str(), shown(&changed)), ("", vec!["! Sales".to_string()]));
    }

    #[test]
    fn a_new_table_gets_the_first_number_that_is_free() {
        let mut names = super::super::formulas::Names::default();
        names.numbers.extend([1, 3]);
        assert_eq!([names.next_number(), names.next_number()], [2, 4]);
    }

    #[test]
    fn a_row_of_totals_holds_texts_and_is_not_filled() {
        let (error, changed) = after_run(&[], true, |sheet| write(sheet, "C4", "Value", "12"));
        assert!(error.is_empty() && changed.iter().any(|c| (c.kind.as_str(), c.address.as_str(), c.value.as_str()) == ("text", "C4", "12")), "{error} {changed:?}");
        let fill = |sheet: &Variant| crate::objects::call(&crate::range::sheet_range(sheet, &"C3:C4".into(), None)?, "filldown", vec![], vec![]).map(|_| ());
        let (error, _) = after_run(&[], true, fill);
        assert!(error.contains("row of totals"), "{error}");
        assert_eq!(after_run(&[], false, fill).0, "");
    }

    #[test]
    fn what_a_table_cannot_follow_stops_the_macro() {
        for (address, member, value, why) in [
            ("D2", "Formula", "=C4*2", "which text"),
            ("C2", "Value", "12345678901", "so long a number"),
            ("C5", "Formula", "=C4*2", "written just below"),
        ] {
            // Whatever the macro's `On Error` says: the cell is written.
            let (error, _) = after(|sheet| write(sheet, address, member, value).or(Ok(())));
            assert!(error.contains(why), "{address}: {error}");
        }
        // The heading it has already.
        assert_eq!(after(|sheet| write(sheet, "C2", "Value", "Units")).0, "");
    }

    #[test]
    fn a_table_changes_before_anything_is_written_or_not_at_all() {
        let range = |sheet: &Variant, address: &str| crate::range::sheet_range(sheet, &address.into(), None);
        for (address, member, why) in [
            ("B3", "delete", "in a table on your worksheet"),
            ("B2:C2", "delete", "the headings"),
            ("B1:B9", "delete", "in a table on your worksheet"),
            ("A1:D9", "delete", "all columns of"),
            ("B3", "removeduplicates", "give all of its cells"),
            ("B3:C3", "cut", "in a table"),
        ] {
            let (error, changed) = after(|sheet| {
                let args = match member {
                    "removeduplicates" => vec![Variant::Long(1)],
                    "cut" => vec![range(sheet, "F1")?],
                    _ => vec![],
                };
                call(&range(sheet, address)?, member, args, vec![]).map(|_| ())
            });
            assert!(error.contains(why) && changed.is_empty(), "{member} {address}: {error} {changed:?}");
        }
    }

    #[test]
    fn a_reference_to_all_rows_gets_the_new_ones() {
        let body = (0, (4, 2, 7, 5));
        for (area, expected) in [((4, 3, 7, 3), (4, 3, 9, 3)), ((3, 2, 7, 5), (3, 2, 9, 5)), ((4, 3, 6, 3), (4, 3, 6, 3)), ((2, 3, 7, 3), (2, 3, 7, 3)), ((4, 5, 7, 6), (4, 5, 7, 6))] {
            assert_eq!(grown(body, 2, (0, area)), expected);
            assert_eq!(grown(body, 2, (1, area)), area);
        }
    }
}
