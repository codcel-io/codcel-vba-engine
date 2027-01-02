//! The sheets a macro adds, renames, moves and deletes.
//!
//! A workbook has room for [`MOST_ADDED`] blank sheets after its own, which are in no order until one is added.
//! What the file and the calculations know a sheet by is the name it was saved with ([`super::SavedSheet::name`]);
//! what the macro and Excel call it is its tab's ([`LiveWorkbook::tab`]).

use super::events::Event;
use super::moves::failed;
use super::{Cells, ChangedCell, LiveSheet, LiveWorkbook, SavedSheet, SHEET};
use crate::convert::{c_lng, c_str};
use crate::error::{VbaError, VbaResult};
use crate::objects::bind;
use crate::variant::{Object, Sheet, Variant, Worksheet};
use std::sync::atomic::{AtomicBool, AtomicI32, Ordering};
use std::sync::{Arc, LazyLock, OnceLock, PoisonError};

/// How many sheets a macro can add.
const MOST_ADDED: usize = 100;
/// The error where no sheet would be left to show.
pub(super) const NONE_LEFT: &str = "A workbook must contain at least one visible worksheet. \n\nTo hide, delete, or move the selected sheet(s), you must first insert a new sheet or unhide a sheet that is already hidden.";
/// The start of the names of the sheets a macro may add, which no workbook has.
const NEW: &str = "New: ";
/// `xlSheetVisible`, `xlSheetHidden` and `xlSheetVeryHidden`.
pub(super) const VISIBLE: i32 = -1;
const HIDDEN: i32 = 0;
pub(super) const VERY_HIDDEN: i32 = 2;
/// `xlWorksheet`.
const WORKSHEET: i32 = -4167;

static NEW_NAMES: LazyLock<Vec<&'static str>> = LazyLock::new(|| (1..=MOST_ADDED).map(|n| &*Box::leak(format!("{NEW}{n}").into_boxed_str())).collect());

/// Whether a sheet of this name, as [`SavedSheet::name`] has it, is one a macro added.
pub(crate) fn is_new(name: &str) -> bool {
    name.starts_with(NEW)
}

/// Room for the sheets a macro may add.
pub(super) fn spare() -> impl Iterator<Item = SavedSheet> {
    const EVERYWHERE: &[super::Area] = &[(1, 1, super::moves::LAST_ROW, super::moves::LAST_COLUMN)];
    NEW_NAMES.iter().map(|name| SavedSheet { name, live: EVERYWHERE, ..SavedSheet::default() })
}

/// The names given to a sheet since, one after another: a name read stays where it is.
#[derive(Default)]
struct Given(OnceLock<Box<(String, Given)>>);

/// The tab of a sheet.
#[derive(Default)]
pub(super) struct Tab {
    given: Given,
    deleted: AtomicBool,
    /// `Visible`, once the macro has set it.
    visible: OnceLock<AtomicI32>,
}

impl Tab {
    fn name(&self) -> Option<&str> {
        let (mut given, mut name) = (&self.given, None);
        while let Some(next) = given.0.get() {
            (name, given) = (Some(next.0.as_str()), &next.1);
        }
        name
    }

    pub(super) fn set_visible(&self, visible: i32) {
        self.visible.get_or_init(AtomicI32::default).store(visible, Ordering::Relaxed);
    }

    pub(super) fn rename(&self, name: &str) {
        let mut given = &self.given;
        while let Some(next) = given.0.get() {
            given = &next.1;
        }
        let _ = given.0.set(Box::new((name.to_string(), Given::default())));
    }
}

/// An error for a name a sheet can't have.
pub(super) fn check_name(name: &str) -> VbaResult<()> {
    let is_wrong = name.encode_utf16().count() > 31 || name.contains([':', '\\', '/', '?', '*', '[', ']']) || name.starts_with('\'') || name.ends_with('\'');
    if name.is_empty() {
        return Err(failed("Method 'Name' of object '_Worksheet' failed"));
    }
    if is_wrong {
        return Err(failed("You typed an invalid name for a sheet or chart. Make sure that:\n\n The name that you type does not exceed 31 characters.\n The name does not contain any of the following characters:  :  \\  /  ?  *  [  or  ]\n You did not leave the name blank."));
    }
    if name.eq_ignore_ascii_case("history") {
        return Err(failed("History is a reserved name."));
    }
    Ok(())
}

/// The parts of a formula outside its texts.
fn outside_texts(formula: &str) -> impl Iterator<Item = &str> {
    formula.split('"').step_by(2)
}

/// Whether a formula, or what a name refers to, has the sheet `name` in it.
pub(super) fn names_sheet(formula: &str, name: &str) -> bool {
    let quoted = format!("'{}'!", name.replace('\'', "''").to_lowercase());
    let plain = format!("{}!", name.to_lowercase());
    outside_texts(formula).any(|part| {
        let part = part.to_lowercase();
        let is_start = |at: usize| !part[..at].ends_with(|c: char| c.is_alphanumeric() || matches!(c, '_' | '.' | '\'' | ']'));
        part.contains(&quoted) || part.match_indices(&plain).any(|(at, _)| is_start(at))
    })
}

/// The functions whose value depends on the names, the number or the order of the sheets.
const ON_SHEETS: [&str; 4] = ["SHEET", "SHEETS", "INDIRECT", "CELL"];

/// What in a formula depends on the names, the number or the order of the sheets.
fn depends_on_sheets(formula: &str) -> Option<&'static str> {
    let is_word = |c: char| c.is_alphanumeric() || matches!(c, '_' | '.');
    outside_texts(formula).find_map(|part| {
        let part = part.to_uppercase();
        let is_called = |function: &&str| part.match_indices(&format!("{function}(")).any(|(at, _)| !part[..at].ends_with(is_word));
        // `Jan:Mar!A1` and `'Jan 1:Mar 1'!A1`: the same cells of several sheets.
        let mut before = part.split('!');
        before.next_back();
        let several = before.any(|before| match before.strip_suffix('\'') {
            Some(quoted) => quoted.rsplit('\'').next().is_some_and(|name| name.contains(':')),
            None => before.trim_end_matches(is_word).strip_suffix(':').is_some_and(|first| first.ends_with(is_word)),
        });
        ON_SHEETS.iter().find(|function| is_called(function)).copied().or(several.then_some("a reference to several sheets"))
    })
}

fn same(a: &str, b: &str) -> bool {
    a == b || a.to_lowercase() == b.to_lowercase()
}

impl LiveWorkbook {
    /// The name of a sheet now.
    pub(super) fn tab(&self, at: usize) -> &str {
        self.tabs[at].name().unwrap_or(self.sheets[at].name)
    }

    /// The sheets there are, in order.
    pub(super) fn order(&self) -> Vec<usize> {
        self.order.read().unwrap_or_else(PoisonError::into_inner).clone()
    }

    pub(super) fn set_order(&self, order: Vec<usize>) {
        *self.order.write().unwrap_or_else(PoisonError::into_inner) = order;
    }

    /// The sheet with this name now.
    pub(super) fn position(&self, name: &str) -> Option<usize> {
        let order = self.order.read().unwrap_or_else(PoisonError::into_inner);
        order.iter().copied().find(|at| same(self.tab(*at), name))
    }

    /// The sheet that was saved with this name.
    pub(super) fn saved_position(&self, name: &str) -> Option<usize> {
        self.sheets.iter().position(|s| s.name.eq_ignore_ascii_case(name))
    }

    pub(super) fn is_deleted(&self, at: usize) -> bool {
        self.tabs[at].deleted.load(Ordering::Relaxed)
    }

    /// `Visible` of a sheet now.
    pub(super) fn visible_now(&self, at: usize) -> i32 {
        let given = self.tabs[at].visible.get().map(|visible| visible.load(Ordering::Relaxed));
        given.unwrap_or_else(|| self.facts.visible(self.sheets[at].name))
    }

    /// Whether the tab shows.
    pub(super) fn shows(&self, at: usize) -> bool {
        self.visible_now(at) == VISIBLE
    }

    /// The sheet that Excel makes the active one instead of `at`: the next that shows, or the one before.
    pub(super) fn next_shown(&self, at: usize) -> Option<usize> {
        let order = self.order();
        let place = order.iter().position(|other| *other == at)?;
        order[place + 1..].iter().chain(order[..place].iter().rev()).copied().find(|at| self.shows(*at))
    }

    /// The name of the sheet a macro starts on: the one given, by its name now, or else the one that was saved as
    /// `saved`. When an earlier run deleted that one, it is the first sheet that shows.
    pub fn starts_on(&self, given: Option<&str>, saved: &str) -> VbaResult<String> {
        let at = match given {
            Some(name) => self.position(name),
            None => match self.saved_position(saved) {
                Some(at) if self.is_deleted(at) => self.order().into_iter().find(|at| self.shows(*at)),
                at => at,
            },
        };
        let none = || failed(&format!("There is no sheet {}", given.unwrap_or(saved)));
        at.map(|at| self.tab(at).to_string()).ok_or_else(none)
    }

    /// An error for a sheet the macro has deleted.
    pub(super) fn check_there(&self, at: usize) -> VbaResult<()> {
        if self.is_deleted(at) { Err(VbaError::new(crate::error::OBJECT_REQUIRED)) } else { Ok(()) }
    }

    /// The sheets as the workbook was saved.
    fn saved_order(&self) -> Vec<usize> {
        (0..self.sheets.len()).filter(|at| !is_new(self.sheets[*at].name) && !self.sheets[*at].name.starts_with(crate::facts::EVALUATED)).collect()
    }

    /// Every sheet, in order, once the macro has added, renamed, moved or deleted any.
    pub(super) fn sheets_changed(&self) -> Vec<ChangedCell> {
        let order = self.order();
        let is_as_saved = order == self.saved_order() && order.iter().all(|at| self.tab(*at) == self.sheets[*at].name);
        if is_as_saved {
            return Vec::new();
        }
        let saved = |at: usize| Some(self.sheets[at].name).filter(|name| !is_new(name)).unwrap_or_default().to_string();
        order.iter().map(|at| ChangedCell { sheet: self.tab(*at).to_string(), address: String::new(), kind: SHEET.to_string(), value: saved(*at) }).collect()
    }

    /// Puts the sheets as an earlier run left them, from [`LiveWorkbook::sheets_changed`].
    pub(super) fn apply_sheets<'a>(&self, sheets: impl Iterator<Item = &'a ChangedCell>) -> VbaResult<()> {
        let mut order = Vec::new();
        let mut renamed: Vec<(usize, String)> = Vec::new();
        for sheet in sheets {
            let at = if sheet.value.is_empty() {
                self.next_spare(&order)?
            } else {
                self.saved_position(&sheet.value).filter(|at| self.saved_order().contains(at)).ok_or_else(|| failed(&format!("{}: the workbook wasn't saved with the sheet {}", sheet.sheet, sheet.value)))?
            };
            check_name(&sheet.sheet).map_err(|_| failed(&format!("{}: not the name of a sheet", sheet.sheet)))?;
            if order.contains(&at) || renamed.iter().any(|(_, name)| same(name, &sheet.sheet)) {
                return Err(failed(&format!("{}: there are two such sheets", sheet.sheet)));
            }
            order.push(at);
            renamed.push((at, sheet.sheet.clone()));
        }
        if order.is_empty() {
            return Ok(());
        }
        self.check_formulas("add, rename, move or delete a sheet")?;
        for at in self.order().into_iter().filter(|at| !order.contains(at)) {
            self.check_unused(at, "delete", false)?;
            self.forget(at);
        }
        for (at, name) in renamed {
            if self.tab(at) != name {
                if !is_new(self.sheets[at].name) {
                    self.check_unused(at, "rename", true)?;
                }
                self.tabs[at].rename(&name);
            }
        }
        self.set_order(order);
        Ok(())
    }

    pub(super) fn next_spare(&self, taken: &[usize]) -> VbaResult<usize> {
        let order = self.order();
        let is_free = |at: &usize| is_new(self.sheets[*at].name) && !self.is_deleted(*at) && !order.contains(at) && !taken.contains(at);
        (0..self.sheets.len()).find(is_free).ok_or_else(|| failed(&format!("Codcel can't add more than {MOST_ADDED} sheets")))
    }

    /// `Sheet4`: a name for a new sheet, as Excel counts in a workbook just opened.
    fn next_name(&self) -> String {
        loop {
            let mut state = self.state();
            state.named_sheets += 1;
            let name = format!("Sheet{}", state.named_sheets);
            drop(state);
            if self.position(&name).is_none() {
                return name;
            }
        }
    }

    /// The names of cells of a sheet have its new name.
    pub(super) fn rename_in_names(&self, at: usize, name: &str) {
        let names = self.names();
        if names.values().any(|named| named.sheet == at) || names.tables.iter().any(|table| table.on == at) {
            let mut names = (*names).clone();
            names.tables.iter_mut().filter(|table| table.on == at).for_each(|table| table.table.sheet = name.to_string());
            names.values_mut().filter(|named| named.sheet == at).for_each(|named| named.on = name.to_string());
            self.set_names(names);
        }
    }

    /// Takes a sheet out, with its cells.
    fn forget(&self, at: usize) {
        if self.names().own(at).next().is_some() || self.names().tables.iter().any(|table| table.on == at) {
            let mut names = (*self.names()).clone();
            names.tables.retain(|table| table.on != at);
            let start = super::formulas::own_key(at, "");
            names.retain(|key, _| !key.starts_with(&start));
            self.set_names(names);
        }
        self.tabs[at].deleted.store(true, Ordering::Relaxed);
        self.set_order(self.order().into_iter().filter(|other| *other != at).collect());
        let mut state = self.state();
        state.sheets[at] = Cells::default();
        if state.copied.as_ref().is_some_and(|(sheet, _)| *sheet == at) {
            state.copied = None;
        }
        drop(state);
        self.changed();
    }

    /// An error when a formula's value depends on which sheets there are.
    pub(super) fn check_formulas(&self, what: &str) -> VbaResult<()> {
        match self.on_sheets.get_or_init(|| self.facts.formulas().find_map(|(_, text)| depends_on_sheets(text))) {
            Some(why) => Err(failed(&format!("Codcel can't {what} in a workbook with {why} in a formula"))),
            None => Ok(()),
        }
    }

    /// An error for a sheet that a formula or a name refers to; one of the sheet's own formulas only with `own`.
    fn check_unused(&self, at: usize, what: &str, own: bool) -> VbaResult<()> {
        let tab = self.tab(at).to_string();
        let refused = |why: String| Err(failed(&format!("Codcel can't {what} the sheet {tab}: {why}")));
        if !self.sheets[at].closed.is_empty() {
            return refused(format!("it is {}", self.sheets[at].closed));
        }
        let names = self.names();
        if names.tables.iter().any(|t| t.on == at && t.was.is_some()) {
            return refused("it has a table".to_string());
        }
        // No formula has a name the macro added, which stays with the sheet's cells.
        let saved_names = self.saved_names();
        if names.iter().any(|(lower, name)| name.sheet == at && !lower.contains('!') && (what == "delete" || saved_names.contains_key(lower))) {
            return refused("a name refers to it".to_string());
        }
        // The workbook's formulas and names have the name it was saved with.
        let saved = self.sheets[at].name;
        let facts = self.workbook();
        let is_excels = |name: &str| name.to_lowercase().contains("_xl") || name.to_lowercase().contains("_filterdatabase");
        let refers = |text: &str| names_sheet(text, saved);
        if facts.names.iter().any(|(name, text)| !is_excels(name) && !names.contains_key(&name.to_lowercase()) && refers(text)) {
            return refused("a name refers to it".to_string());
        }
        let (over, new) = {
            let state = self.state();
            let over: Vec<_> = state.sheets.iter().map(|cells| cells.before.iter().filter(|(_, was)| was.is_none()).map(|(at, _)| *at).collect::<Vec<_>>()).collect();
            let new: Vec<_> = state.sheets.iter().enumerate().flat_map(|(on, cells)| cells.new.iter().map(move |(at, new)| ((on, *at), new.clone()))).collect();
            (over, new)
        };
        for (sheet, cell, text) in self.facts.formula_cells() {
            let on = self.saved_position(sheet);
            // One the macro has written over, or on a sheet it has deleted.
            let is_gone = on.is_some_and(|on| over[on].binary_search(&cell).is_ok() || self.is_deleted(on));
            if !is_gone && (own || on != Some(at)) && refers(text) {
                return refused("a formula refers to it".to_string());
            }
        }
        for ((on, cell), new) in new {
            let refers = new.sheets().any(|name| self.position(name) == Some(at));
            // Those written while the macro runs get the new name.
            if !own && on != at && refers {
                return refused(format!("the formula in {}!{}{} refers to it", self.tab(on), crate::range::column_letters(cell.1), cell.0));
            }
        }
        Ok(())
    }

    /// Where `Before` and `After` put a sheet; None for neither.
    pub(super) fn place_given(&self, before: Option<Variant>, after: Option<Variant>, what: &str) -> VbaResult<Option<usize>> {
        let place = |given: Option<Variant>| match given {
            None | Some(Variant::Missing) => Ok(None),
            Some(Variant::Object(Object::Worksheet(sheet))) => {
                let at = sheet.sheet.live().map(|live| live.at).filter(|at| self.order().contains(at));
                at.map(Some).ok_or_else(|| failed(what))
            }
            Some(_) => Err(failed(what)),
        };
        let index = |at: usize| self.order().iter().position(|other| *other == at).unwrap_or_default();
        match (place(before)?, place(after)?) {
            (Some(_), Some(_)) => Err(failed(what)),
            (Some(at), None) => Ok(Some(index(at))),
            (None, Some(at)) => Ok(Some(index(at) + 1)),
            (None, None) => Ok(None),
        }
    }

    /// Makes the sheet `at` the active one, with the events of that.
    fn activate_at(&self, at: usize) -> VbaResult<()> {
        self.sheet_at(at).as_ref().and_then(|sheet| sheet.live()).map_or(Ok(()), LiveSheet::show)
    }

    fn add(&self, slots: Vec<Option<Variant>>) -> VbaResult<usize> {
        const WHAT: &str = "Method 'Add' of object 'Sheets' failed";
        let [before, after, count, kind] = <[_; 4]>::try_from(slots).map_err(|_| failed(WHAT))?;
        let number = |given: Option<Variant>, usual: i32| match given {
            None | Some(Variant::Missing) => Ok(usual),
            Some(given) => c_lng(&given.default_value()),
        };
        let (count, kind) = (number(count, 1)?, number(kind, WORKSHEET)?);
        if kind != WORKSHEET || count < 1 {
            return Err(failed(if kind == WORKSHEET { WHAT } else { "Codcel can only add worksheets" }));
        }
        self.check_structure("Method 'Add' of object 'Sheets'")?;
        self.check_one_selected("add a sheet")?;
        self.check_formulas("add a sheet")?;
        let from = self.state().active;
        let place = self.place_given(before, after, WHAT)?;
        let place = place.unwrap_or_else(|| self.order().iter().position(|at| *at == from).unwrap_or_default());
        let was = self.order().get(place).or(self.order().last()).copied().unwrap_or(from);
        let mut added = Vec::new();
        for _ in 0..count {
            let at = self.next_spare(&[])?;
            self.tabs[at].rename(&self.next_name());
            let mut order = self.order();
            order.insert(place.min(order.len()), at);
            self.set_order(order);
            added.push(at);
        }
        let last = *added.last().unwrap_or(&from);
        self.state().active = last;
        // The sheet that was in its place is no longer active, whichever was; at the end, the last one.
        let mut was = was;
        for at in added {
            self.raise(Event::NewSheet, at, &[])?;
            self.raise(Event::Deactivate, was, &[])?;
            self.raise(Event::Activate, at, &[])?;
            was = at;
        }
        Ok(last)
    }
}

fn on_book<T>(f: impl FnOnce(&LiveWorkbook) -> VbaResult<T>) -> VbaResult<T> {
    super::calculation::on_book(f).unwrap_or_else(|| Err(failed("A function called from a cell can't change the sheets")))
}

/// `Worksheets.Add Before:=…, After:=…, Count:=…, Type:=…`: the last of the new sheets.
pub fn add_sheet(args: Vec<Variant>, named: Vec<(&str, Variant)>) -> VbaResult<Variant> {
    let slots = bind(&["before", "after", "count", "type"], args, named)?;
    super::unsaved();
    on_book(|book| {
        let at = book.add(slots)?;
        let sheet = book.sheet_at(at).ok_or_else(crate::range::application_error)?;
        Ok(Variant::Object(Object::Worksheet(Worksheet { sheet })))
    })
}

impl LiveSheet {
    /// `ws.Name = …`.
    pub(super) fn rename(&self, name: &Variant) -> VbaResult<()> {
        self.book.check_structure("Method 'Name' of object '_Worksheet'")?;
        let name = c_str(&name.default_value())?.to_string();
        check_name(&name)?;
        if self.book.position(&name).is_some_and(|at| at != self.at) {
            return Err(failed("That name is already taken. Try a different one."));
        }
        if self.book.tab(self.at) != name {
            self.book.check_formulas("rename a sheet")?;
            self.book.check_unused(self.at, "rename", true)?;
            // The formulas are read again with the names as they are now.
            let before = self.book.tab(self.at).to_string();
            self.book.rename_in_names(self.at, &name);
            self.book.rename_in_formulas(self.at, &name).inspect_err(|_| self.book.rename_in_names(self.at, &before))?;
            self.book.tabs[self.at].rename(&name);
        }
        Ok(())
    }

    /// `ws.Visible = …`.
    pub(super) fn set_visible(&self, value: &Variant) -> VbaResult<()> {
        const WHAT: &str = "Unable to set the Visible property of the Worksheet class";
        self.book.check_structure("Method 'Visible' of object '_Worksheet'")?;
        let visible = c_lng(&value.default_value())?;
        if !matches!(visible, VISIBLE | HIDDEN | VERY_HIDDEN) {
            return Err(failed(WHAT));
        }
        let next = self.book.next_shown(self.at);
        if visible != VISIBLE && self.book.shows(self.at) && next.is_none() {
            return Err(failed("Method 'Visible' of object '_Worksheet' failed"));
        }
        self.book.tabs[self.at].set_visible(visible);
        match next {
            Some(next) if visible != VISIBLE && self.book.state().active == self.at => self.book.activate_at(next),
            _ => Ok(()),
        }
    }

    /// `ws.Visible`, when the macro has set it.
    pub(crate) fn visible(&self) -> Option<i32> {
        self.book.tabs[self.at].visible.get().map(|visible| visible.load(Ordering::Relaxed))
    }

    /// Whether the sheet can be the active one.
    pub(super) fn is_shown(&self) -> bool {
        self.book.shows(self.at)
    }

    /// `ws.Delete`.
    fn delete_sheet(&self) -> VbaResult<()> {
        let book = &self.book;
        book.check_structure("Delete method of Worksheet class")?;
        if let Some(word) = &book.referred.get_or_init(|| book.all_referred()).unknown {
            return Err(failed(&format!("Codcel can't delete the sheet {}: it doesn't know the cells of {word}, which a formula refers to", book.tab(self.at))));
        }
        let Some(next) = book.next_shown(self.at) else { return Err(failed(NONE_LEFT)) };
        book.check_formulas("delete a sheet")?;
        book.check_unused(self.at, "delete", false)?;
        book.raise(Event::BeforeDelete, self.at, &[])?;
        book.raise(Event::Deactivate, self.at, &[])?;
        // A handler may have made another one active, or deleted it.
        book.check_there(self.at)?;
        let was_active = book.state().active == self.at;
        book.forget(self.at);
        if !was_active {
            return Ok(());
        }
        book.state().active = next;
        book.raise(Event::Activate, next, &[])
    }

    /// `ws.Move Before:=…, After:=…`.
    pub(super) fn move_to(&self, args: Vec<Variant>, named: Vec<(&str, Variant)>) -> VbaResult<()> {
        const WHAT: &str = "Move method of Worksheet class failed";
        let [before, after] = <[_; 2]>::try_from(bind(&["before", "after"], args, named)?).map_err(|_| failed(WHAT))?;
        let book = &self.book;
        book.check_structure("Move method of Worksheet class")?;
        let Some(place) = book.place_given(before, after, WHAT)? else {
            return Err(failed("Codcel can't move a sheet to a new workbook"));
        };
        book.check_formulas("move a sheet")?;
        let mut order = book.order();
        let from = order.iter().position(|at| *at == self.at).ok_or_else(|| failed(WHAT))?;
        order.remove(from);
        order.insert(if place > from { place - 1 } else { place }, self.at);
        book.set_order(order);
        book.activate_at(self.at)
    }
}

/// `ws.Delete`, `ws.Move` and `ws.Copy` in a macro.
pub(crate) fn call(sheet: &Worksheet, member: &str, args: Vec<Variant>, named: Vec<(&str, Variant)>) -> VbaResult<()> {
    let live = sheet.sheet.live().filter(|live| !live.is_calculating()).ok_or_else(|| VbaError::new(crate::objects::NO_SUCH_MEMBER))?;
    live.book.check_there(live.at)?;
    match member {
        "delete" if args.is_empty() && named.is_empty() => live.delete_sheet(),
        "move" => live.move_to(args, named),
        "copy" => live.copy(args, named),
        _ => Err(VbaError::new(crate::objects::NO_SUCH_MEMBER)),
    }
}

/// The sheets there are now, of those the settings have.
pub(crate) fn sheets_now(given: &[Arc<dyn Sheet>]) -> Vec<Arc<dyn Sheet>> {
    given.iter().find_map(|sheet| sheet.live()).map_or_else(|| given.to_vec(), |live| live.book.sheets())
}

/// An error for a sheet that the macro has deleted.
pub(crate) fn check_there(sheet: &dyn Sheet) -> VbaResult<()> {
    sheet.live().map_or(Ok(()), |live| live.book.check_there(live.at))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_formula_has_a_sheet_or_not() {
        for text in ["Data!A1", "SUM(1,data!A1:B2)", "'Data'!A1", "Jan:Data!A1"] {
            assert!(names_sheet(text, "Data"), "{text}");
        }
        for text in ["OldData!A1", "'My Data'!A1", "\"Data!A1\"", "Data", "Data2!A1"] {
            assert!(!names_sheet(text, "Data"), "{text}");
        }
        assert!(names_sheet("1+'It''s, a'!B2", "It's, a"));
    }

    #[test]
    fn a_formula_depends_on_the_sheets_or_not() {
        for text in ["SHEETS()+1", "1+sheet(A1)", "SUM(INDIRECT(A1))", "SUM(Jan:Mar!A1)", "Jan:Mar!A1", "1+'Jan 1:Mar 1'!A1:B2"] {
            assert!(depends_on_sheets(text).is_some(), "{text}");
        }
        for text in ["MYSHEET(1)&\"SHEETS()\"", "SUM(A1:B2)+Data!A1:B2", "SUM(A1:A9,Data!B1)", "'My data'!A1:B2+'It''s'!C1", "\"a:b!\""] {
            assert_eq!(depends_on_sheets(text), None, "{text}");
        }
    }

    #[test]
    fn a_tab_keeps_its_last_name() {
        let tab = Tab::default();
        assert_eq!(tab.name(), None);
        tab.rename("One");
        let first = tab.name();
        tab.rename("Two");
        assert_eq!((first, tab.name()), (Some("One"), Some("Two")));
    }

    #[test]
    fn a_name_is_as_excel_allows() {
        for name in ["Report", " a ", "x'y", &"a".repeat(31)] {
            assert!(check_name(name).is_ok(), "{name}");
        }
        for name in ["", "a/b", "[x", "'x", "x'", "History", &"a".repeat(32)] {
            assert!(check_name(name).is_err(), "{name}");
        }
    }
}
