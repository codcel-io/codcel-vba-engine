//! Several sheets selected at once: `Sheets(Array("A", "B")).Select`, `ws.Select False` and
//! `ActiveWindow.SelectedSheets`. What a macro does to `Selection` or `ActiveCell` is done on each of them.

use super::moves::{areas, failed, Paste, NO_OPERATION, PASTE_ALL, PASTE_FORMATS, PASTE_FORMULAS};
use super::select::range_of;
use super::sheets::names_sheet;
use super::{Area, LiveSheet, LiveWorkbook};
use crate::arrays;
use crate::cells::Attached;
use crate::convert::c_bool;
use crate::error::{VbaError, VbaResult};
use crate::objects::{bind, no_arguments, required, NO_SUCH_MEMBER};
use crate::range::{self, application_error};
use crate::settings;
use crate::variant::{Object, Range, Variant, Worksheet};

/// What of a Range a macro sets on every selected sheet, besides how the cells look.
const WRITTEN: &[&str] = &["value", "item", "value2", "formula", "formulalocal", "formular1c1", "formular1c1local", "mergecells"];
/// The methods it calls there.
const METHODS: &[&str] = &[
    "clear", "clearcontents", "clearformats", "clearcomments", "clearnotes", "delete", "insert", "merge", "unmerge", "filldown", "fillup", "fillleft",
    "fillright", "pastespecial",
];
const ALONE: &[&str] = &["select", "activate", "calculate"];

impl LiveWorkbook {
    /// The selected sheets, in the order of their tabs: the active one, and those selected with it.
    pub(super) fn group(&self) -> Vec<usize> {
        let (active, together) = {
            let state = self.state();
            (state.active, state.together.clone())
        };
        if !together.contains(&active) {
            return vec![active];
        }
        self.order().into_iter().filter(|at| *at == active || together.contains(at) && self.shows(*at)).collect()
    }

    /// Gives the sheets selected with the active one its selected cells.
    pub(super) fn select_together(&self) {
        let group = self.group();
        let mut state = self.state();
        let selected = state.sheets[state.active].selected.clone();
        for at in group {
            if at != state.active {
                state.sheets[at].selected = selected.clone();
                state.sheets[at].drawn.active = None;
            }
        }
    }

    /// The same cells of each selected sheet, for a Range that is the `Selection` or `ActiveCell`; None for any other,
    /// and where one sheet is selected.
    fn each_selected(&self, on: usize, range: &Range) -> VbaResult<Option<Vec<(usize, Range)>>> {
        if !range.is_selection {
            return Ok(None);
        }
        let group = self.group();
        if group.len() < 2 || !group.contains(&on) {
            return Ok(None);
        }
        if !self.state().handlers.is_empty() {
            return Err(failed("Codcel can't change the cells of several selected sheets in a workbook with event procedures: it doesn't know their order"));
        }
        let places: Vec<Area> = areas(range)?;
        let on_sheet = |at: usize| {
            let sheet = self.sheet_at(at).ok_or_else(application_error)?;
            match range_of(&sheet, &places)? {
                Variant::Object(Object::Range(cells)) => Ok((at, Range { unit: range.unit, ..cells })),
                _ => Err(application_error()),
            }
        };
        group.into_iter().map(on_sheet).collect::<VbaResult<Vec<_>>>().map(Some)
    }

    /// The error of adding, or doing something else that Excel does as often as sheets are selected.
    pub(super) fn check_one_selected(&self, what: &str) -> VbaResult<()> {
        if self.group().len() > 1 { Err(failed(&format!("Codcel can't {what} while several sheets are selected"))) } else { Ok(()) }
    }

    /// An error where one of the sheets has a formula with another of them: together, Excel lets the copy refer to
    /// the other's copy.
    fn check_apart(&self, sheets: &[usize]) -> VbaResult<()> {
        let refers = |on: usize, text: &str| sheets.iter().any(|at| *at != on && names_sheet(text, self.sheets[*at].name));
        let saved = self.facts.formula_cells().any(|(sheet, _, text)| self.saved_position(sheet).is_some_and(|on| sheets.contains(&on) && refers(on, text)));
        let written = {
            let state = self.state();
            let new: Vec<_> = sheets.iter().flat_map(|on| state.sheets[*on].new.values().map(|new| (*on, new.clone()))).collect();
            drop(state);
            new.iter().any(|(on, new)| new.sheets().any(|name| self.position(name).is_some_and(|at| at != *on && sheets.contains(&at))))
        };
        if saved || written {
            return Err(failed("Codcel can't copy sheets together when one has a formula that refers to another of them"));
        }
        Ok(())
    }

    fn unknown(member: &str) -> VbaError {
        failed(&format!("Codcel can't do {member} on the cells of several selected sheets: select one sheet first"))
    }
}

impl LiveSheet {
    /// `Selection.member = value` where several sheets are selected; None where not.
    pub(super) fn assign_on_each(&self, range: &Range, member: &str, value: &Variant) -> Option<VbaResult<()>> {
        let each = match self.book.each_selected(self.at, range) {
            Ok(None) => return None,
            Ok(Some(_)) if ALONE.contains(&member) => return None,
            Ok(Some(each)) => each,
            Err(e) => return Some(Err(e)),
        };
        let part = member.split_once('.').map_or(member, |(part, _)| part);
        if !WRITTEN.contains(&part) && !METHODS.contains(&part) && !super::is_look(part) {
            return Some(Err(LiveWorkbook::unknown(member)));
        }
        Some(each.iter().try_for_each(|(_, range)| super::assign(range, member, value).unwrap_or_else(|| Err(application_error()))))
    }

    /// `Selection.member args` where several sheets are selected; None where not.
    pub(super) fn call_on_each(&self, range: &Range, member: &str, args: &[Variant], named: &[(&str, Variant)]) -> Option<VbaResult<()>> {
        let each = match self.book.each_selected(self.at, range) {
            Ok(None) => return None,
            Ok(Some(_)) if ALONE.contains(&member) => return None,
            Ok(Some(each)) => each,
            Err(e) => return Some(Err(e)),
        };
        let call = |range: &Range| super::call(range, member, args.to_vec(), named.to_vec());
        Some(match member {
            // Each sheet's own cells are copied.
            "copy" if args.is_empty() && named.is_empty() => {
                let own = each.iter().find(|(at, _)| *at == self.at).map_or(Ok(()), |(_, range)| call(range));
                own.map(|()| self.book.state().copied_on_each = true)
            }
            "sort" => Err(failed("Sort method of Range class failed")),
            "pastespecial" => self.paste_on_each(each, |(_, range)| call(range)),
            _ if METHODS.contains(&member) => each.iter().try_for_each(|(_, range)| call(range)),
            _ => Err(LiveWorkbook::unknown(member)),
        })
    }

    /// `ActiveSheet.Paste` on the selected cells of several sheets; None for one.
    pub(super) fn paste_sheets(&self) -> Option<VbaResult<()>> {
        let group = self.book.group();
        if group.len() < 2 || !group.contains(&self.at) {
            return None;
        }
        if !self.book.state().handlers.is_empty() {
            return Some(Err(LiveWorkbook::unknown("Paste")));
        }
        let sheets: VbaResult<Vec<_>> = group.into_iter().map(|at| Ok((at, self.book.sheet_at(at).ok_or_else(application_error)?))).collect();
        Some(sheets.and_then(|sheets| {
            self.paste_on_each(sheets, |(_, sheet)| sheet.live().map_or_else(|| Err(application_error()), |live| live.paste_one(Vec::new(), Vec::new())))
        }))
    }

    /// Pastes on each sheet: what was copied there, or the cells copied from a sheet that isn't among them.
    fn paste_on_each<T>(&self, each: Vec<(usize, T)>, paste: impl Fn(&(usize, T)) -> VbaResult<()>) -> VbaResult<()> {
        let (copied, on_each, cutting) = {
            let state = self.book.state();
            (state.copied.clone(), state.copied_on_each, state.cutting)
        };
        let Some((from, places)) = copied.clone() else { return Err(failed("Paste method of Worksheet class failed")) };
        let is_among = each.iter().any(|(at, _)| *at == from);
        if cutting || is_among != on_each {
            return Err(LiveWorkbook::unknown("the paste of these cells"));
        }
        for one in &each {
            self.book.state().copied = Some((if on_each { one.0 } else { from }, places.clone()));
            paste(one)?;
        }
        let mut state = self.book.state();
        if state.copied.is_some() {
            state.copied = copied;
        }
        Ok(())
    }

    /// `ws.Select` and `ws.Select False`.
    pub(super) fn select_sheet(&self, replace: &Variant) -> VbaResult<()> {
        if !self.is_shown() {
            return Err(failed("Select method of Worksheet class failed"));
        }
        let replaces = matches!(replace, Variant::Empty | Variant::Missing) || c_bool(&replace.default_value())?;
        if replaces {
            self.book.state().together.clear();
            return self.show();
        }
        let mut together = self.book.group();
        together.push(self.at);
        self.book.state().together = together;
        self.book.select_together();
        Ok(())
    }
}

/// The error where a function called from a cell does this.
fn live_of(sheet: &Worksheet) -> VbaResult<&LiveSheet> {
    sheet.sheet.live().filter(|live| !live.is_calculating()).ok_or_else(|| VbaError::new(NO_SUCH_MEMBER))
}

/// `Sheets(Array("A", "B"))`: a member of the sheets themselves. And whether they were asked for by name or number,
/// which Excel's errors tell.
#[derive(Debug, Clone, PartialEq)]
pub struct SheetsTogether(Vec<Worksheet>, bool);

/// `sheets` as an object: `Worksheets.Select`, `Sheets(Array("A", "B")).Copy`.
pub fn sheets_together(sheets: &Variant) -> VbaResult<Variant> {
    together(sheets, false)
}

/// `sheets` as an object where it is the value of `Worksheets`: `Dim all As Sheets: Set all = Worksheets`.
pub(crate) fn group_in(sheets: &Variant) -> Option<VbaResult<Variant>> {
    let Variant::Array(items) = sheets else { return None };
    matches!(items.items.first(), Some(Variant::Object(Object::Worksheet(_)))).then(|| sheets_together(sheets))
}

fn together(sheets: &Variant, by_index: bool) -> VbaResult<Variant> {
    let mut found = Vec::new();
    for sheet in arrays::for_each(sheets)? {
        let Variant::Object(Object::Worksheet(sheet)) = sheet else { return Err(application_error()) };
        found.push(sheet);
    }
    Ok(Variant::Object(Object::Attached(Box::new(Attached::Sheets(SheetsTogether(found, by_index))))))
}

/// `ActiveWindow.SelectedSheets`.
pub fn selected_sheets() -> VbaResult<Variant> {
    let sheet = settings::current(|s| s.workbook.active.clone());
    let live = sheet.as_ref().and_then(|s| s.live()).filter(|live| !live.is_calculating());
    let live = live.ok_or_else(|| failed("The selected sheets aren't known to a function called from a cell"))?;
    let sheets = live.book.group().into_iter().filter_map(|at| live.book.sheet_at(at)).map(|sheet| Worksheet { sheet }).collect();
    Ok(Variant::Object(Object::Attached(Box::new(Attached::Sheets(SheetsTogether(sheets, false))))))
}

impl SheetsTogether {
    pub(crate) fn items(&self) -> Vec<Variant> {
        self.0.iter().map(|sheet| Variant::Object(Object::Worksheet(sheet.clone()))).collect()
    }

    /// The live workbook, and the sheets by their place among its tabs.
    fn placed(&self) -> VbaResult<(&LiveSheet, Vec<&Worksheet>)> {
        let first = live_of(self.0.first().ok_or_else(application_error)?)?;
        let order = first.book.order();
        let mut sheets = self.0.iter().map(|sheet| Ok((live_of(sheet)?.at, sheet))).collect::<VbaResult<Vec<_>>>()?;
        sheets.sort_by_key(|(at, _)| order.iter().position(|other| other == at));
        Ok((first, sheets.into_iter().map(|(_, sheet)| sheet).collect()))
    }

    pub(crate) fn call(&self, member: &str, args: Vec<Variant>, named: Vec<(&str, Variant)>) -> VbaResult<Variant> {
        match member {
            "count" => no_arguments(args, named).map(|()| Variant::Long(self.0.len() as i32)),
            "item" => {
                let mut slots = bind(&["index"], args, named)?;
                let index = required(&mut slots[0])?.default_value();
                let found = match &index {
                    Variant::String(name) => {
                        let name = name.to_string_lossy();
                        self.0.iter().find(|sheet| sheet.sheet.name().eq_ignore_ascii_case(&name))
                    }
                    number => usize::try_from(crate::convert::c_lng(number)?).ok().and_then(|n| n.checked_sub(1)).and_then(|n| self.0.get(n)),
                };
                found.map(|sheet| Variant::Object(Object::Worksheet(sheet.clone()))).ok_or_else(|| VbaError::new(crate::error::SUBSCRIPT))
            }
            "select" => {
                let mut slots = bind(&["replace"], args, named)?;
                self.select(&slots[0].take().unwrap_or(Variant::Empty)).map(|()| Variant::Empty)
            }
            "delete" => {
                no_arguments(args, named)?;
                let (_, sheets) = self.placed()?;
                sheets.into_iter().try_for_each(|sheet| super::call_sheet(sheet, "delete", Vec::new(), Vec::new()))?;
                Ok(Variant::Boolean(true))
            }
            "copy" | "move" => self.put(member, args, named).map(|()| Variant::Empty),
            "fillacrosssheets" => self.fill_across(args, named).map(|()| Variant::Empty),
            "parent" => no_arguments(args, named).map(|()| Variant::Object(Object::Workbook)),
            "visible" => Err(self.no_visible("get")),
            _ => Err(VbaError::new(NO_SUCH_MEMBER)),
        }
    }

    /// `FillAcrossSheets Range, Type`: cells of one of the sheets, on all of them.
    fn fill_across(&self, args: Vec<Variant>, named: Vec<(&str, Variant)>) -> VbaResult<()> {
        let mut slots = bind(&["range", "type"], args, named)?;
        let kind = match slots[1].take().filter(|kind| *kind != Variant::Missing) {
            Some(kind) => crate::convert::c_lng(&kind.default_value())?,
            None => PASTE_ALL,
        };
        // `xlFillWithContents`
        let kind = if kind == 2 { PASTE_FORMULAS } else { kind };
        let refused = || failed("FillAcrossSheets method of Sheets class failed");
        let Variant::Object(Object::Range(range)) = required(&mut slots[0])? else { return Err(refused()) };
        let (live, sheets) = self.placed()?;
        let from = range.sheet.as_ref().and_then(|sheet| sheet.live()).ok_or_else(refused)?.at;
        if !matches!(kind, PASTE_ALL | PASTE_FORMULAS | PASTE_FORMATS) {
            return Err(refused());
        }
        let areas = super::moves::areas(&range)?;
        if areas.len() > 1 {
            return Err(failed("This can't be done on a multiple range selection.\n\nSelect a single range and try again."));
        }
        let to = sheets.into_iter().map(live_of).collect::<VbaResult<Vec<_>>>()?;
        if !to.iter().any(|sheet| sheet.at == from) {
            return Err(refused());
        }
        if !live.book.state().handlers.is_empty() {
            return Err(LiveWorkbook::unknown("FillAcrossSheets"));
        }
        let how = Paste { kind, operation: NO_OPERATION, skip_blanks: false, transpose: false, special: true };
        let source = (from, areas.clone());
        to.iter().filter(|sheet| sheet.at != from).try_for_each(|sheet| {
            areas.iter().try_for_each(|area| sheet.book.check_unlocked_for_all(sheet.at, *area))?;
            sheet.paste_copied(&source, &areas, &how).map(|_| ())
        })?;
        super::end_copy_mode()
    }

    pub(crate) fn assign(&self, member: &str, value: &Variant) -> VbaResult<()> {
        match member {
            "select" => self.select(value),
            "visible" => self.hide(value),
            _ => Err(VbaError::new(NO_SUCH_MEMBER)),
        }
    }

    /// The error of `Visible`, which can't be read.
    fn no_visible(&self, what: &str) -> VbaError {
        match self.1 {
            true => failed(&format!("Unable to {what} the Visible property of the Sheets class")),
            false => failed("Method 'Visible' of object 'Sheets' failed"),
        }
    }

    /// `Worksheets.Visible = False`. Excel can't show several sheets at once, nor hide those of which one is hidden.
    fn hide(&self, value: &Variant) -> VbaResult<()> {
        let lives = self.0.iter().map(live_of).collect::<VbaResult<Vec<_>>>()?;
        let refused = || self.no_visible("set");
        let first = lives.first().ok_or_else(refused)?;
        let protected = first.book.check_structure("").is_err();
        if protected || crate::convert::c_lng(&value.default_value()).ok() != Some(0) || lives.iter().any(|live| !live.is_shown()) {
            return Err(refused());
        }
        let stays = |at: usize| first.book.shows(at) && !lives.iter().any(|live| live.at == at);
        if !first.book.order().into_iter().any(stays) {
            return Err(if self.1 { refused() } else { failed(super::sheets::NONE_LEFT) });
        }
        self.0.iter().try_for_each(|sheet| live_of(sheet)?.change_sheet("visible", value))
    }

    /// The first one named becomes the active sheet, unless they are added to those selected.
    fn select(&self, replace: &Variant) -> VbaResult<()> {
        let lives = self.0.iter().map(live_of).collect::<VbaResult<Vec<_>>>()?;
        let first = lives.first().ok_or_else(application_error)?;
        if lives.iter().any(|live| !live.is_shown()) {
            return Err(failed("Select method of Sheets class failed"));
        }
        let replaces = matches!(replace, Variant::Empty | Variant::Missing) || c_bool(&replace.default_value())?;
        let mut together: Vec<usize> = lives.iter().map(|live| live.at).collect();
        if replaces {
            first.book.state().together.clone_from(&together);
            first.show()?;
        } else {
            together.extend(first.book.group());
            first.book.state().together = together;
        }
        first.book.select_together();
        Ok(())
    }

    /// `Copy` and `Move`, which put the sheets next to each other in the order of their tabs.
    fn put(&self, member: &str, args: Vec<Variant>, named: Vec<(&str, Variant)>) -> VbaResult<()> {
        let [before, after] = <[_; 2]>::try_from(bind(&["before", "after"], args, named)?).map_err(|_| application_error())?;
        let given = |slot: &Option<Variant>| slot.clone().filter(|v| !matches!(v, Variant::Missing));
        let (before, after) = (given(&before), given(&after));
        let (live, sheets) = self.placed()?;
        let book = &live.book;
        let on_group = |target: &Option<Variant>| matches!(target, Some(Variant::Object(Object::Worksheet(target))) if sheets.contains(&target));
        if member == "move" && (on_group(&before) || on_group(&after)) {
            return Err(failed("Codcel can't move sheets next to one of themselves"));
        }
        if member == "copy" && sheets.len() > 1 {
            book.check_apart(&sheets.iter().map(|sheet| live_of(sheet).map(|live| live.at)).collect::<VbaResult<Vec<_>>>()?)?;
        }
        let mut after = after;
        let mut first = None;
        for sheet in sheets {
            let place = [("before", before.clone()), ("after", after.clone())].into_iter().filter_map(|(name, at)| Some((name, at?))).collect();
            super::call_sheet(sheet, member, Vec::new(), place)?;
            // The next goes after this one.
            let put = book.sheet_at(book.state().active).ok_or_else(application_error)?;
            let put = if member == "copy" { Worksheet { sheet: put } } else { sheet.clone() };
            if after.is_some() {
                after = Some(Variant::Object(Object::Worksheet(put.clone())));
            }
            first.get_or_insert(put);
        }
        first.map_or(Ok(()), |first| live_of(&first)?.select_sheet(&Variant::Empty))
    }
}

/// `Worksheets(index)` of an array of names or numbers.
pub(crate) fn sheets_of(index: &Variant) -> VbaResult<Variant> {
    together(&range::worksheets_in(index)?, true)
}
