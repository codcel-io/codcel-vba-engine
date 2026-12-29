//! The selected cells of each sheet, and the members of Ranges and sheets that move cells:
//! `Copy`, `PasteSpecial`, `FillDown`, `Sort`… Each takes its arguments as VBA gives them.

use super::moves::{areas, failed, Paste, NO_OPERATION, PASTE_ALL};
use super::sorting::{SortKey, Sorting, DESCENDING};
use super::events::Event;
use super::{Area, LiveSheet, LiveWorkbook, Place};
use crate::convert::{c_bool, c_lng, c_str};
use crate::error::{VbaError, VbaResult};
use crate::objects::{bind, no_arguments, required, NO_SUCH_MEMBER};
use crate::range::{self, application_error};
use crate::settings;
use crate::variant::{Object, Range, Sheet, Variant, Worksheet, MAX_COLUMNS, MAX_ROWS};
use std::sync::Arc;

/// `xlCopy` and `xlCut`.
const COPYING: i32 = 1;
const CUTTING: i32 = 2;

pub(super) const ONE_AREA: &str = "This can't be done on a multiple range selection.\n\nSelect a single range and try again.";

/// The cells selected on a sheet.
#[derive(Debug, Clone)]
pub(super) struct Selected {
    pub(super) areas: Vec<Area>,
    pub(super) cell: Place,
}

impl Default for Selected {
    fn default() -> Self {
        Selected { areas: vec![(1, 1, 1, 1)], cell: (1, 1) }
    }
}

fn contains(outer: &Area, inner: &Area) -> bool {
    outer.0 <= inner.0 && outer.1 <= inner.1 && outer.2 >= inner.2 && outer.3 >= inner.3
}

/// The areas of `sheet` as a Range.
pub(crate) fn range_of(sheet: &Arc<dyn Sheet>, areas: &[Area]) -> VbaResult<Variant> {
    let top_left = Worksheet { sheet: sheet.clone() }.top_left();
    let block = |a: &Area| {
        top_left.block_unread(i64::from(a.0), i64::from(a.1), i64::from(a.2 - a.0) + 1, i64::from(a.3 - a.1) + 1)
    };
    let areas = areas.iter().map(block).collect::<VbaResult<Vec<_>>>()?;
    Range::of_areas(areas).map(|r| Variant::Object(Object::Range(r))).ok_or_else(application_error)
}

/// `f` of the sheet active now, in a macro.
fn on_active<T>(f: impl FnOnce(&Arc<dyn Sheet>, &LiveSheet) -> VbaResult<T>) -> VbaResult<T> {
    let sheet = settings::current(|s| s.workbook.active.clone()).filter(|s| s.live().is_some_and(|live| !live.is_calculating()));
    let sheet = sheet.and_then(|s| s.live().and_then(LiveSheet::active));
    match sheet.as_ref().and_then(|s| Some((s, s.live()?))) {
        Some((sheet, live)) => f(sheet, live),
        None => Err(failed("The selection isn't known to a function called from a cell")),
    }
}

/// `Selection`: the cells selected on the active sheet.
pub fn selection() -> VbaResult<Variant> {
    on_active(|sheet, live| {
        let areas = live.book.state().sheets[live.at].selected.areas.clone();
        range_of(sheet, &areas)
    })
}

/// `ActiveCell`.
pub fn active_cell() -> VbaResult<Variant> {
    on_active(|sheet, live| {
        let (row, column) = live.book.state().sheets[live.at].selected.cell;
        range_of(sheet, &[(row, column, row, column)])
    })
}

/// `Application.CutCopyMode`: `xlCopy`, `xlCut` or 0.
pub fn cut_copy_mode() -> VbaResult<Variant> {
    on_active(|_, live| {
        let state = live.book.state();
        Ok(Variant::Long(match (&state.copied, state.cutting) {
            (None, _) => 0,
            (_, true) => CUTTING,
            _ => COPYING,
        }))
    })
}

/// `Application.CutCopyMode = False`.
/// Nothing in a function called from a cell.
pub fn end_copy_mode() -> VbaResult<()> {
    if let Some(live) = settings::current(|s| s.workbook.active.clone()).as_ref().and_then(|s| s.live()).filter(|live| !live.is_calculating()) {
        live.book.state().copied = None;
    }
    Ok(())
}

/// `R3C2` or `R1C1:R5C3`.
pub(super) fn r1c1_area(text: &str) -> Option<Area> {
    let cell = |text: &str| -> Option<Place> {
        let text = text.trim().to_ascii_uppercase();
        let (row, column) = text.strip_prefix('R')?.split_once('C')?;
        let digits = |t: &str| t.bytes().all(|b| b.is_ascii_digit()).then(|| t.parse::<u32>().ok()).flatten();
        let (row, column) = (digits(row)?, digits(column)?);
        ((1..=MAX_ROWS as u32).contains(&row) && (1..=MAX_COLUMNS as u32).contains(&column)).then_some((row, column))
    };
    let (first, last) = text.split_once(':').unwrap_or((text, text));
    let (a, b) = (cell(first)?, cell(last)?);
    Some((a.0.min(b.0), a.1.min(b.1), a.0.max(b.0), a.1.max(b.1)))
}

/// `Application.Goto Reference, Scroll`: a Range, a name, or a place such as `"R3C2"`.
pub fn goto(args: Vec<Variant>, named: Vec<(&str, Variant)>) -> VbaResult<()> {
    let mut slots = bind(&["reference", "scroll"], args, named)?;
    let reference = slots[0].take().ok_or_else(|| failed("Codcel can't go back to the cells selected before a Goto"))?;
    let target = match &reference {
        Variant::Object(Object::Range(_)) => reference,
        Variant::String(text) => {
            let text = text.to_string_lossy();
            let (sheet, place) = text.rsplit_once('!').map_or((None, text.as_str()), |(sheet, place)| (Some(sheet), place));
            let on = |sheet: Option<&str>| match sheet {
                Some(name) => range::worksheet(&Variant::from(name.trim_matches('\'').replace("''", "'").as_str())),
                None => range::active_sheet(),
            };
            match r1c1_area(place) {
                Some(area) => {
                    let Variant::Object(Object::Worksheet(sheet)) = on(sheet)? else { return Err(application_error()) };
                    range_of(&sheet.sheet, &[area])?
                }
                // `A1` is no reference here.
                None if range::cell_address(place).is_some() => return Err(failed("Reference isn't valid.")),
                None => range::sheet_range(&range::active_sheet()?, &reference, None)?,
            }
        }
        _ => return Err(failed("Method 'Goto' of object '_Application' failed")),
    };
    let Variant::Object(Object::Range(cells)) = &target else { return Err(application_error()) };
    let sheet = cells.sheet.clone().ok_or_else(application_error)?;
    let live = sheet.live().filter(|live| !live.is_calculating()).ok_or_else(application_error)?;
    live.book.open(live.at)?;
    let from = std::mem::replace(&mut live.book.state().active, live.at);
    live.select(areas(cells)?)?;
    live.shown_after(from)
}

/// A whole-number argument, or `default` when left out.
pub(super) fn whole(slot: &Option<Variant>, default: i32) -> VbaResult<i32> {
    slot.as_ref().map_or(Ok(default), |v| c_lng(&v.default_value()))
}

pub(super) fn flag(slot: &Option<Variant>, default: bool) -> VbaResult<bool> {
    slot.as_ref().map_or(Ok(default), |v| c_bool(&v.default_value()))
}

/// The sheet and the areas of a Range given as an argument, of the same workbook.
pub(super) fn given(book: &LiveWorkbook, value: &Variant) -> VbaResult<(usize, Vec<Area>)> {
    let Variant::Object(Object::Range(range)) = value else { return Err(application_error()) };
    let range = &*range::current(range)?;
    let at = range.sheet.as_ref().and_then(|s| s.live()).map(|live| live.at).ok_or_else(application_error)?;
    book.open(at)?;
    Ok((at, areas(range)?))
}

fn custom(slot: &Option<Variant>) -> VbaResult<Vec<String>> {
    match slot {
        None => Ok(Vec::new()),
        Some(Variant::String(list)) => Ok(list.to_string_lossy().split(',').map(|word| word.trim().to_string()).filter(|w| !w.is_empty()).collect()),
        // The number of one of Excel's own lists; 0 and 1 are none.
        Some(number) if matches!(c_lng(&number.default_value()), Ok(0 | 1)) => Ok(Vec::new()),
        Some(_) => Err(failed("Codcel can't sort by one of Excel's custom lists: give the list as text")),
    }
}

/// The members of a Range that `call` does.
pub(crate) const METHODS: &[&str] = &[
    "copy", "cut", "replace", "pastespecial", "filldown", "fillup", "fillleft", "fillright", "autofill", "dataseries", "subtotal", "removesubtotal", "sort", "removeduplicates", "texttocolumns", "merge", "unmerge", "delete", "insert", "autofilter", "advancedfilter",
    "clear", "clearcontents", "clearformats", "clearcomments", "select", "activate", "autofit", "calculate",
];

impl LiveSheet {
    /// Makes `areas` the selection, and says whether it was another.
    fn mark(&self, areas: Vec<Area>) -> bool {
        let cell = areas.first().map_or((1, 1), |a| (a.0, a.1));
        let was = std::mem::replace(&mut self.book.state().sheets[self.at].selected, Selected { areas: areas.clone(), cell });
        was.areas != areas
    }

    pub(super) fn select(&self, areas: Vec<Area>) -> VbaResult<()> {
        if self.mark(areas.clone()) { self.book.raise(Event::SelectionChange, self.at, &areas) } else { Ok(()) }
    }

    /// `ws.Activate`.
    pub(super) fn show(&self) -> VbaResult<()> {
        let from = std::mem::replace(&mut self.book.state().active, self.at);
        self.shown_after(from)
    }

    /// The events of this sheet becoming the active one after `from`.
    fn shown_after(&self, from: usize) -> VbaResult<()> {
        if from == self.at {
            return Ok(());
        }
        self.book.raise(Event::Deactivate, from, &[])?;
        self.book.raise(Event::Activate, self.at, &[])
    }

    /// `f`, for which Excel goes to this sheet and back.
    fn visiting(&self, f: impl FnOnce() -> VbaResult<()>) -> VbaResult<()> {
        let active = self.book.state().active;
        self.shown_after(active)?;
        f()?;
        match self.book.sheet_at(active).as_ref().and_then(|sheet| sheet.live()) {
            Some(back) => back.shown_after(self.at),
            None => Ok(()),
        }
    }

    /// `r.Activate`: a cell of the selection becomes the active one; others are selected.
    pub(super) fn activate(&self, areas: Vec<Area>) -> VbaResult<()> {
        let inside = {
            let mut state = self.book.state();
            let selected = &mut state.sheets[self.at].selected;
            let inside = areas.iter().all(|a| selected.areas.iter().any(|s| contains(s, a)));
            if let (true, Some(first)) = (inside, areas.first()) {
                selected.cell = (first.0, first.1);
            }
            inside
        };
        if inside { Ok(()) } else { self.select(areas) }
    }

    fn sort_range(&self, range: &Range, args: Vec<Variant>, named: Vec<(&str, Variant)>) -> VbaResult<()> {
        let names = [
            "key1", "order1", "key2", "type", "order2", "key3", "order3", "header", "ordercustom", "matchcase", "orientation",
            "sortmethod", "dataoption1", "dataoption2", "dataoption3",
        ];
        let slots = bind(&names, args, named)?;
        let [area] = areas(range)?[..] else { return Err(failed("This action won't work on multiple selections.")) };
        let mut sorting = self.book.state().sheets[self.at].sorting.clone();
        let first_row = Range { more: Vec::new(), ..range.clone() };
        let mut keys = Vec::new();
        for (i, (key, order, option)) in [(0, 1, 12), (2, 4, 13), (5, 6, 14)].into_iter().enumerate() {
            sorting.orders[i] = whole(&slots[order], sorting.orders[i])?;
            let Some(key) = &slots[key] else { continue };
            let (sheet, places) = match key {
                Variant::Object(_) => given(&self.book, key)?,
                // A heading, or an address.
                text => given(&self.book, &self.heading(&first_row, area, text)?)?,
            };
            keys.push(SortKey {
                sheet,
                area: places[0],
                descending: sorting.orders[i] == DESCENDING,
                text_as_numbers: whole(&slots[option], 0)? == 1,
                custom: Vec::new(),
            });
        }
        if keys.is_empty() {
            return Err(failed("Sort method of Range class failed"));
        }
        keys[0].custom = custom(&slots[8])?;
        let how = Sorting {
            header: whole(&slots[7], 2)?,
            match_case: flag(&slots[9], false)?,
            orientation: whole(&slots[10], 1)?,
            ..sorting.clone()
        };
        let sorted = match self.book.rows_to_sort(self.at, area, &how)? {
            Some(rows) => self.book.sort(self.at, rows, &keys, &Sorting { header: super::sorting::NO, ..how })?,
            None => self.book.sort(self.at, area, &keys, &how)?,
        };
        sorting.area = Some(sorted);
        // Excel selects them for a moment.
        if let Some(shown) = self.book.hidden(self.at, |hidden| hidden.filtered_part(sorted)) {
            self.book.raise(Event::SelectionChange, self.at, &[shown])?;
        }
        sorting.fields = keys;
        self.book.state().sheets[self.at].sorting = sorting;
        Ok(())
    }

    /// The cell of the first row of `area` with the text `key`, or the cells it is the address of.
    fn heading(&self, range: &Range, area: Area, key: &Variant) -> VbaResult<Variant> {
        let wanted = c_str(&key.default_value())?.to_string_lossy();
        let width = self.book.in_use(self.at, area).3 - area.1 + 1;
        for column in 0..width {
            let value = self.cell(area.0, area.1 + column)?;
            if matches!(&value, Variant::String(text) if text.to_string_lossy().eq_ignore_ascii_case(&wanted)) {
                return Ok(Variant::Object(Object::Range(range.cell(1, i64::from(column) + 1)?)));
            }
        }
        let sheet = self.book.sheet_at(self.at).ok_or_else(application_error)?;
        range::sheet_range(&Variant::Object(Object::Worksheet(Worksheet { sheet })), &Variant::from(wanted.as_str()), None)
    }

    /// `r.member(args)` for one of [`METHODS`].
    pub(super) fn call(&self, range: &Range, member: &str, args: Vec<Variant>, named: Vec<(&str, Variant)>) -> VbaResult<()> {
        let book = &self.book;
        book.open(self.at)?;
        self.check_method(range, member)?;
        let mut changed = Vec::new();
        match member {
            "copy" => {
                let mut slots = bind(&["destination"], args, named)?;
                let from = book.showing(self.at, areas(range)?);
                super::moves::runs(&from)?;
                let Some(to) = slots[0].take() else {
                    let mut state = book.state();
                    (state.copied, state.cutting) = (Some((self.at, from)), false);
                    return Ok(());
                };
                let (target, places) = given(book, &to)?;
                if target != self.at {
                    let to = |to: &Area| (to.0, to.1, to.2.max(to.0 + (from[0].2 - from[0].0)), to.3.max(to.1 + (from[0].3 - from[0].1)));
                    places.iter().try_for_each(|place| book.check_unlocked_for_all(target, to(place)))?;
                }
                let how = Paste { kind: PASTE_ALL, operation: NO_OPERATION, skip_blanks: false, transpose: false, special: false };
                let pasted = places.iter().map(|to| book.paste((self.at, &from), (target, *to), &how)).collect::<VbaResult<Vec<_>>>()?.concat();
                book.state().copied = None;
                book.raise(Event::Change, target, &pasted)?;
                // Excel raises it for a destination that isn't all the cells pasted on.
                return if pasted == places { Ok(()) } else { book.raise(Event::SelectionChange, target, &pasted) };
            }
            "cut" => {
                let mut slots = bind(&["destination"], args, named)?;
                let [from] = areas(range)?[..] else { return Err(failed(ONE_AREA)) };
                let Some(to) = slots[0].take() else {
                    let mut state = book.state();
                    (state.copied, state.cutting) = (Some((self.at, vec![from])), true);
                    return Ok(());
                };
                let (target, places) = given(book, &to)?;
                let [to] = places[..] else {
                    // Excel raises the events of what it then doesn't do.
                    book.raise(Event::Change, self.at, &[from])?;
                    book.raise(Event::Change, target, &places)?;
                    return Err(failed("Cut method of Range class failed"));
                };
                return book.cut_and_raise((self.at, from), (target, to), true);
            }
            "autofilter" => {
                self.auto_filter(range, args, named)?;
                book.state().copied = None;
                return Ok(());
            }
            "delete" => return self.delete(range, args, named),
            "insert" => return self.insert(range, args, named),
            // The cells copied stay so.
            "replace" => return self.replace(range, args, named),
            "pastespecial" => {
                let slots = bind(&["paste", "operation", "skipblanks", "transpose"], args, named)?;
                let how = Paste {
                    kind: whole(&slots[0], PASTE_ALL)?,
                    operation: whole(&slots[1], NO_OPERATION)?,
                    skip_blanks: flag(&slots[2], false)?,
                    transpose: flag(&slots[3], false)?,
                    special: true,
                };
                let places = areas(range)?;
                let from = self.copied("PasteSpecial method of Range class failed")?;
                return self.visiting(|| {
                    self.select(places.clone())?;
                    if book.state().cutting {
                        return Err(failed("PasteSpecial method of Range class failed"));
                    }
                    let pasted = self.paste_copied(&from, &places, &how)?;
                    self.mark(pasted.clone());
                    book.raise(Event::Change, self.at, &pasted)
                });
            }
            "autofill" => {
                let mut slots = bind(&["destination", "type"], args, named)?;
                let (sheet, to) = given(book, &required(&mut slots[0])?)?;
                match (areas(range)?.as_slice(), to.as_slice()) {
                    ([from], [to]) if sheet == self.at => {
                        book.check_unlocked(self.at, &[*to])?;
                        if from != to {
                            book.raise(Event::SelectionChange, self.at, &[*to])?;
                        }
                        changed.extend(book.auto_fill(self.at, *from, *to, whole(&slots[1], 0)?)?);
                    }
                    _ => return Err(failed("AutoFill method of Range class failed")),
                }
            }
            "dataseries" => return self.data_series(range, args, named),
            "subtotal" => return self.subtotal(range, args, named),
            "removesubtotal" => return self.remove_subtotal(range, args, named),
            "sort" => self.sort_range(range, args, named)?,
            "advancedfilter" => self.advanced_filter(range, args, named)?,
            "texttocolumns" => self.text_to_columns(range, args, named)?,
            "removeduplicates" => {
                let slots = bind(&["columns", "header"], args, named)?;
                let columns = match slots[0].as_ref().map(Variant::default_value) {
                    None => Vec::new(),
                    Some(Variant::Array(array)) => array.items.iter().map(|c| c_lng(&c.default_value())).collect::<VbaResult<_>>()?,
                    Some(one) => vec![c_lng(&one)?],
                };
                let [area] = areas(range)?[..] else { return Err(failed("This action won't work on multiple selections.")) };
                let mut events = book.remove_duplicates(self.at, area, &columns, whole(&slots[1], 2)?)?;
                // One in a table raises two.
                changed.extend(events.pop());
                book.state().copied = None;
                events.into_iter().try_for_each(|area| book.raise(Event::Change, self.at, &[area]))?;
            }
            "merge" => {
                let slots = bind(&["across"], args, named)?;
                let across = flag(&slots[0], false)?;
                areas(range)?.into_iter().try_for_each(|area| book.merge(self.at, area, across))?;
            }
            _ => {
                no_arguments(args, named)?;
                match member {
                    "filldown" | "fillup" | "fillleft" | "fillright" => {
                        changed = areas(range)?;
                        changed.iter().try_for_each(|area| book.fill_showing(self.at, *area, member))?;
                    }
                    "unmerge" => book.state().sheets[self.at].merged = true,
                    _ => return super::assign(range, member, &Variant::Empty).unwrap_or(Err(VbaError::new(NO_SUCH_MEMBER))),
                }
            }
        }
        book.state().copied = None;
        if changed.is_empty() { Ok(()) } else { book.raise(Event::Change, self.at, &changed) }
    }

    /// The cells copied and their sheet, or an error.
    fn copied(&self, otherwise: &str) -> VbaResult<(usize, Vec<Area>)> {
        self.book.state().copied.clone().ok_or_else(|| failed(otherwise))
    }

    /// Pastes the cells copied on each of `places`, and gives the cells pasted on.
    fn paste_copied(&self, (source, from): &(usize, Vec<Area>), places: &[Area], how: &Paste) -> VbaResult<Vec<Area>> {
        Ok(places.iter().map(|to| self.book.paste((*source, from), (self.at, *to), how)).collect::<VbaResult<Vec<_>>>()?.concat())
    }

    /// `ws.Paste Destination`.
    pub(super) fn paste_sheet(&self, args: Vec<Variant>, named: Vec<(&str, Variant)>) -> VbaResult<()> {
        const FAILED: &str = "Paste method of Worksheet class failed";
        let mut slots = bind(&["destination", "link"], args, named)?;
        if flag(&slots[1], false)? {
            return Err(failed("Codcel can't paste a link, which is a formula"));
        }
        let how = Paste { kind: PASTE_ALL, operation: NO_OPERATION, skip_blanks: false, transpose: false, special: false };
        let to = slots[0].take().map(|to| given(&self.book, &to)).transpose()?;
        let to = match to {
            Some((sheet, _)) if sheet != self.at => return Err(failed(FAILED)),
            to => to.map(|(_, places)| places),
        };
        let from = self.copied(FAILED)?;
        self.visiting(|| {
            // Only cells pasted on the selection are selected.
            let places = to.clone().unwrap_or_else(|| self.book.state().sheets[self.at].selected.areas.clone());
            if self.book.state().cutting {
                let [place] = places[..] else { return Err(failed(ONE_AREA)) };
                let (sheet, cut) = (from.0, from.1[0]);
                let pasted = (place.0, place.1, place.0 + (cut.2 - cut.0), place.1 + (cut.3 - cut.1));
                self.book.cut_and_raise((sheet, cut), (self.at, place), to.is_some())?;
                if to.is_none() {
                    self.select(vec![pasted])?;
                }
                return Ok(());
            }
            let pasted = self.paste_copied(&from, &places, &how)?;
            if to.is_none() {
                self.mark(pasted.clone());
            }
            self.book.raise(Event::Change, self.at, &pasted)?;
            if pasted == places { Ok(()) } else { self.book.raise(Event::SelectionChange, self.at, &pasted) }
        })
    }
}

impl LiveWorkbook {
    /// Cuts cells, and raises the changes of both places. With `goes` Excel then goes to those cut to,
    /// when they aren't all that was asked for.
    fn cut_and_raise(&self, (source, from): (usize, Area), (target, to): (usize, Area), goes: bool) -> VbaResult<()> {
        self.check_unlocked(source, &[from])?;
        let pasted = (to.0, to.1, to.0.saturating_add(from.2 - from.0), to.1.saturating_add(from.3 - from.1));
        let is_refused = if source == target { self.check_unlocked(target, &[pasted]) } else { self.check_unlocked_for_all(target, pasted) };
        if let Err(e) = is_refused {
            return Err(self.refused(&[(source, vec![from]), (target, vec![pasted])], e));
        }
        let pasted = self.cut((source, from), (target, to))?;
        self.state().copied = None;
        self.raise(Event::Change, source, &[from])?;
        self.raise(Event::Change, target, &[pasted])?;
        if goes && pasted != to { self.raise(Event::SelectionChange, target, &[pasted]) } else { Ok(()) }
    }
}

#[derive(Debug, Clone, Copy, PartialEq)]
enum Part {
    Sort,
    SortFields,
    AutoFilter,
    Filters,
    /// `Filters(2)`.
    Filter(i32),
}

/// `ws.Sort` and its `SortFields`; `ws.AutoFilter` and its `Filters`.
#[derive(Clone)]
pub struct SheetSort {
    sheet: Arc<dyn Sheet>,
    part: Part,
    /// The table whose filter it is; empty for the sheet's.
    table: String,
}

impl std::fmt::Debug for SheetSort {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        f.debug_struct("SheetSort").field("sheet", &self.sheet.name()).field("part", &self.part).finish()
    }
}

impl PartialEq for SheetSort {
    fn eq(&self, other: &Self) -> bool {
        self.part == other.part && self.table == other.table && self.sheet.name() == other.sheet.name()
    }
}

/// `ws.Sort` in a macro.
pub(crate) fn sheet_sort(sheet: &Worksheet) -> VbaResult<Variant> {
    if !sheet.sheet.live().is_some_and(|live| !live.is_calculating()) {
        return Err(VbaError::new(NO_SUCH_MEMBER));
    }
    Ok(Variant::Object(Object::Sort(SheetSort { sheet: sheet.sheet.clone(), part: Part::Sort, table: String::new() })))
}

/// What a macro reads or does of a sheet's filter: `ws.AutoFilter`, `ws.AutoFilterMode`,
/// `ws.FilterMode`, `ws.ShowAllData`.
pub(crate) fn sheet_filter(sheet: &Worksheet, member: &str) -> VbaResult<Variant> {
    let live = sheet.sheet.live().filter(|live| !live.is_calculating()).ok_or_else(|| VbaError::new(NO_SUCH_MEMBER))?;
    live.book.open(live.at)?;
    Ok(match member {
        "autofiltermode" => Variant::Boolean(live.has_filter("")),
        "filtermode" => Variant::Boolean(live.filter_mode()?),
        "showalldata" => {
            live.show_all_data()?;
            Variant::Empty
        }
        _ => filter_of(live, &sheet.sheet, &live.filter_in_reach()),
    })
}

/// The filter of a table, or with no name of the sheet; Nothing without one.
fn filter_of(live: &LiveSheet, sheet: &Arc<dyn Sheet>, table: &str) -> Variant {
    if !live.has_filter(table) {
        return Variant::Object(Object::Nothing);
    }
    Variant::Object(Object::Sort(SheetSort { sheet: sheet.clone(), part: Part::AutoFilter, table: table.to_string() }))
}

/// `ListObject.AutoFilter` and `ListObject.ShowAutoFilter`.
pub(crate) fn table_filter(sheet: &Arc<dyn Sheet>, table: &str, member: &str) -> VbaResult<Variant> {
    let live = sheet.live().filter(|live| !live.is_calculating()).ok_or_else(|| VbaError::new(NO_SUCH_MEMBER))?;
    live.book.open(live.at)?;
    Ok(if member == "showautofilter" { Variant::Boolean(live.has_filter(table)) } else { filter_of(live, sheet, table) })
}

/// `ListObject.ShowAutoFilter = x`.
pub(crate) fn show_table_filter(sheet: &Arc<dyn Sheet>, table: &str, value: &Variant) -> VbaResult<()> {
    let live = sheet.live().filter(|live| !live.is_calculating()).ok_or_else(|| VbaError::new(NO_SUCH_MEMBER))?;
    live.book.open(live.at)?;
    if c_bool(value)? { live.new_table_filter(table) } else { live.no_filter(table) }
}

impl SheetSort {
    pub(crate) fn type_name(&self) -> &'static str {
        match self.part {
            Part::Sort => "Sort",
            Part::SortFields => "SortFields",
            Part::AutoFilter => "AutoFilter",
            Part::Filters => "Filters",
            Part::Filter(_) => "Filter",
        }
    }

    fn live(&self) -> VbaResult<&LiveSheet> {
        self.sheet.live().ok_or_else(application_error)
    }

    pub(crate) fn call(&self, member: &str, args: Vec<Variant>, named: Vec<(&str, Variant)>) -> VbaResult<Variant> {
        let fields = match self.part {
            Part::Sort => false,
            Part::SortFields => true,
            _ => return self.filter_member(member, args, named),
        };
        let live = self.live()?;
        let sorting = || live.book.state().sheets[live.at].sorting.clone();
        match (fields, member) {
            (true, "add" | "add2") => {
                // `Add2` has a `SubField` after them.
                let mut slots = bind(&["key", "sorton", "order", "customorder", "dataoption", "subfield"], args, named)?;
                let (sheet, places) = given(&live.book, &required(&mut slots[0])?)?;
                if whole(&slots[1], 0)? != 0 || slots[5].is_some() {
                    return Err(failed("Codcel can sort by the values of cells only, not by their colours or icons"));
                }
                let key = SortKey {
                    sheet,
                    area: places[0],
                    descending: whole(&slots[2], 1)? == DESCENDING,
                    text_as_numbers: whole(&slots[4], 0)? == 1,
                    custom: custom(&slots[3])?,
                };
                live.book.state().sheets[live.at].sorting.fields.push(key);
            }
            (false, "setrange") => {
                let mut slots = bind(&["rng"], args, named)?;
                let (sheet, places) = given(&live.book, &required(&mut slots[0])?)?;
                if sheet != live.at || places.len() != 1 {
                    return Err(application_error());
                }
                live.book.state().sheets[live.at].sorting.area = Some(places[0]);
            }
            _ => {
                no_arguments(args, named)?;
                match (fields, member) {
                    // The range goes too: `Apply` does nothing until the next `SetRange`.
                    (true, "clear") => {
                        let mut state = live.book.state();
                        state.sheets[live.at].sorting.fields.clear();
                        state.sheets[live.at].sorting.area = None;
                    }
                    (true, "count") => return Ok(Variant::Long(sorting().fields.len() as i32)),
                    (false, "sortfields") => return Ok(Variant::Object(Object::Sort(SheetSort { part: Part::SortFields, ..self.clone() }))),
                    (false, "header") => return Ok(Variant::Long(sorting().header)),
                    (false, "matchcase") => return Ok(Variant::Boolean(sorting().match_case)),
                    (false, "orientation") => return Ok(Variant::Long(sorting().orientation)),
                    (false, "apply") => {
                        let sorting = sorting();
                        if let Some(area) = sorting.area.filter(|_| !sorting.fields.is_empty()) {
                            // Excel selects the cells for a moment.
                            if live.book.state().sheets[live.at].selected.areas != [area] {
                                live.book.raise(Event::SelectionChange, live.at, &[area])?;
                            }
                            live.book.sort(live.at, area, &sorting.fields, &sorting)?;
                        }
                        live.book.state().copied = None;
                    }
                    _ => return Err(VbaError::new(NO_SUCH_MEMBER)),
                }
            }
        }
        Ok(Variant::Empty)
    }

    /// A member of `ws.AutoFilter`, its `Filters` or one of them.
    fn filter_member(&self, member: &str, args: Vec<Variant>, named: Vec<(&str, Variant)>) -> VbaResult<Variant> {
        let live = self.live()?;
        let table = self.table.as_str();
        let part = |part: Part| Ok(Variant::Object(Object::Sort(SheetSort { part, ..self.clone() })));
        if matches!((self.part, member), (Part::AutoFilter, "filters") | (Part::Filters, "item")) {
            let slots = bind(&["index"], args, named)?;
            let Some(index) = &slots[0] else { return part(Part::Filters) };
            let index = c_lng(&index.default_value())?;
            live.is_field_on(table, index)?;
            return part(Part::Filter(index));
        }
        no_arguments(args, named)?;
        match (self.part, member) {
            (Part::AutoFilter, "range") => range_of(&self.sheet, &[live.filter_area(table)?]),
            (Part::AutoFilter, "filtermode") => Ok(Variant::Boolean(live.is_filter_on(table))),
            (Part::AutoFilter, "applyfilter") => live.filter_again(table).map(|()| Variant::Empty),
            (Part::AutoFilter, "showalldata") => live.show_all(table).map(|()| Variant::Empty),
            (Part::Filters, "count") => live.filter_area(table).map(|area| Variant::Long((area.3 - area.1 + 1) as i32)),
            (Part::Filter(index), "on") => live.is_field_on(table, index).map(Variant::Boolean),
            (Part::Filter(_), "criteria1" | "criteria2" | "operator") => Err(failed("Codcel doesn't give a filter's criteria")),
            _ => Err(VbaError::new(NO_SUCH_MEMBER)),
        }
    }

    pub(crate) fn assign(&self, member: &str, value: &Variant) -> VbaResult<()> {
        if !matches!(self.part, Part::Sort) {
            return Err(VbaError::new(NO_SUCH_MEMBER));
        }
        let live = self.live()?;
        let value = value.default_value();
        let mut state = live.book.state();
        let sorting = &mut state.sheets[live.at].sorting;
        match member {
            "header" => sorting.header = c_lng(&value)?,
            "matchcase" => sorting.match_case = c_bool(&value)?,
            "orientation" => sorting.orientation = c_lng(&value)?,
            // How Chinese is sorted.
            "sortmethod" => {}
            _ => return Err(VbaError::new(NO_SUCH_MEMBER)),
        }
        Ok(())
    }
}
