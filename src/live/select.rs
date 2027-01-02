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
        let areas = {
            let state = live.book.state();
            let cells = &state.sheets[live.at];
            if cells.drawn.active.is_some() {
                return Err(failed("The macro has selected a chart or a shape, which Codcel doesn't keep: use its name instead of Selection"));
            }
            cells.selected.areas.clone()
        };
        range_of(sheet, &areas).map(|range| selection_of(live, range))
    })
}

/// `range` as what is selected, which counts where other sheets are selected too.
fn selection_of(live: &LiveSheet, range: Variant) -> Variant {
    match range {
        Variant::Object(Object::Range(range)) if live.book.group().len() > 1 => Variant::Object(Object::Range(Range { is_selection: true, ..range })),
        range => range,
    }
}

/// `Selection` where a macro changes something of it: also a button or another shape it has selected. What a chart's
/// selection is isn't known: its area, or a part of it.
pub fn selected() -> VbaResult<Variant> {
    let shape = on_active(|sheet, live| {
        let active = live.book.state().sheets[live.at].drawn.active;
        Ok(active.map_or(Variant::Empty, |at| super::shapes::selected(sheet, live, at)))
    })?;
    if matches!(shape, Variant::Empty) { selection() } else { Ok(shape) }
}

/// `ActiveCell`.
pub fn active_cell() -> VbaResult<Variant> {
    on_active(|sheet, live| {
        let (row, column) = live.book.state().sheets[live.at].selected.cell;
        range_of(sheet, &[(row, column, row, column)]).map(|range| selection_of(live, range))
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

/// `Application.Undo`. What a macro changes can't be undone, and it empties the list of what a user did.
pub fn undo() -> VbaResult<()> {
    Err(failed("Method 'Undo' of object '_Application' failed"))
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
    show_cells(&target)
}

/// Selects cells on any sheet, which becomes the active one.
pub(super) fn show_cells(target: &Variant) -> VbaResult<()> {
    let Variant::Object(Object::Range(cells)) = target else { return Err(application_error()) };
    let sheet = cells.sheet.clone().ok_or_else(application_error)?;
    let live = sheet.live().filter(|live| !live.is_calculating()).ok_or_else(application_error)?;
    live.book.open(live.at)?;
    if !live.book.group().contains(&live.at) {
        live.book.state().together.clear();
    }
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
    "group", "ungroup", "clearoutline", "copy", "cut", "replace", "pastespecial", "filldown", "fillup", "fillleft", "fillright", "autofill", "dataseries", "consolidate", "createnames", "subtotal", "removesubtotal", "sort", "removeduplicates", "texttocolumns", "merge", "unmerge", "delete", "insert", "autofilter", "advancedfilter",
    "clear", "clearcontents", "clearformats", "clearcomments", "clearnotes", "select", "activate", "autofit", "calculate",
];

impl LiveSheet {
    /// Makes `areas` the selection, and says whether it was another.
    fn mark(&self, areas: Vec<Area>) -> bool {
        let cell = areas.first().map_or((1, 1), |a| self.first_merged((a.0, a.1)));
        let areas = self.with_merged(areas);
        let mut state = self.book.state();
        let cells = &mut state.sheets[self.at];
        cells.drawn.active = None;
        let was = std::mem::replace(&mut cells.selected, Selected { areas: areas.clone(), cell });
        let is_active = state.active == self.at;
        drop(state);
        if is_active {
            self.book.select_together();
        }
        was.areas != areas
    }

    pub(super) fn select(&self, areas: Vec<Area>) -> VbaResult<()> {
        let selected = self.with_merged(areas.clone());
        if self.mark(areas) { self.book.raise(Event::SelectionChange, self.at, &selected) } else { Ok(()) }
    }

    /// `ws.Activate`.
    pub(super) fn show(&self) -> VbaResult<()> {
        let from = {
            let mut state = self.book.state();
            if !state.together.contains(&self.at) {
                state.together.clear();
            }
            std::mem::replace(&mut state.active, self.at)
        };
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
        let first = areas.first().map(|area| self.first_merged((area.0, area.1)));
        let inside = {
            let mut state = self.book.state();
            state.sheets[self.at].drawn.active = None;
            let selected = &mut state.sheets[self.at].selected;
            let inside = areas.iter().all(|a| selected.areas.iter().any(|s| contains(s, a)));
            if let (true, Some(first)) = (inside, first) {
                selected.cell = first;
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
                by: None,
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
        book.settle()?;
        self.check_method(range, member)?;
        let mut changed = Vec::new();
        match member {
            "copy" => {
                let mut slots = bind(&["destination"], args, named)?;
                let from = book.showing(self.at, areas(range)?);
                super::moves::runs(&from)?;
                let Some(to) = slots[0].take() else {
                    let mut state = book.state();
                    (state.copied, state.cutting, state.copied_on_each) = (Some((self.at, from)), false, false);
                    return Ok(());
                };
                let (target, places) = given(book, &to)?;
                if target != self.at {
                    let to = |to: &Area| (to.0, to.1, to.2.max(to.0 + (from[0].2 - from[0].0)), to.3.max(to.1 + (from[0].3 - from[0].1)));
                    places.iter().try_for_each(|place| book.check_unlocked_for_all(target, to(place)))?;
                }
                self.book.check_pasted_on("Copy method of Range", target, &from, &places)?;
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
                    (state.copied, state.cutting, state.copied_on_each) = (Some((self.at, vec![from])), true, false);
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
            "group" | "ungroup" | "clearoutline" => {
                self.outline(range, member, !args.is_empty() || !named.is_empty())?;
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
            "consolidate" => return self.consolidate(range, args, named),
            "createnames" => return self.create_names(range, args, named),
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
                    "unmerge" => book.unmerge(self.at, &areas(range)?),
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
    pub(super) fn paste_copied(&self, (source, from): &(usize, Vec<Area>), places: &[Area], how: &Paste) -> VbaResult<Vec<Area>> {
        if !how.transpose && how.kind != super::moves::PASTE_FORMATS {
            self.book.check_pasted_on(if how.special { "PasteSpecial method of Range" } else { "Paste method of Worksheet" }, self.at, from, places)?;
        }
        Ok(places.iter().map(|to| self.book.paste((*source, from), (self.at, *to), how)).collect::<VbaResult<Vec<_>>>()?.concat())
    }

    /// `ws.Paste Destination`.
    pub(super) fn paste_sheet(&self, args: Vec<Variant>, named: Vec<(&str, Variant)>) -> VbaResult<()> {
        let done = if args.is_empty() && named.is_empty() { self.paste_sheets() } else { None };
        done.unwrap_or_else(|| self.paste_one(args, named))
    }

    pub(super) fn paste_one(&self, args: Vec<Variant>, named: Vec<(&str, Variant)>) -> VbaResult<()> {
        const FAILED: &str = "Paste method of Worksheet class failed";
        let mut slots = bind(&["destination", "link"], args, named)?;
        if flag(&slots[1], false)? {
            return Err(failed("Codcel can't paste a link, which is a formula"));
        }
        if slots[0].is_none() && self.book.state().sheets[self.at].drawn.active.is_some() {
            return Err(failed("Codcel can't paste while a chart or a shape is selected: select the cells first"));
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
    /// [`LiveWorkbook::check_pasted`] for the cells `from` pasted on each of `places`.
    fn check_pasted_on(&self, method: &str, sheet: usize, from: &[Area], places: &[Area]) -> VbaResult<()> {
        let [from] = from else { return Ok(()) };
        let size = |cells: u32, copied: u32| if cells.is_multiple_of(copied) { cells } else { copied };
        let on = |to: &Area| (to.0, to.1, to.0.saturating_add(size(to.2 - to.0 + 1, from.2 - from.0 + 1) - 1), to.1.saturating_add(size(to.3 - to.1 + 1, from.3 - from.1 + 1) - 1));
        let pasted: Vec<Area> = places.iter().map(on).collect();
        self.check_pasted(method, sheet, &pasted, None, &[(sheet, pasted.clone())])
    }

    /// Cuts cells, and raises the changes of both places. With `goes` Excel then goes to those cut to,
    /// when they aren't all that was asked for.
    fn cut_and_raise(&self, (source, from): (usize, Area), (target, to): (usize, Area), goes: bool) -> VbaResult<()> {
        self.check_unlocked(source, &[from])?;
        let pasted = (to.0, to.1, to.0.saturating_add(from.2 - from.0), to.1.saturating_add(from.3 - from.1));
        let is_refused = if source == target { self.check_unlocked(target, &[pasted]) } else { self.check_unlocked_for_all(target, pasted) };
        if let Err(e) = is_refused {
            return Err(self.refused(&[(source, vec![from]), (target, vec![pasted])], e));
        }
        let events = [(source, vec![from]), (target, vec![pasted])];
        self.check_pasted("Cut method of Range", source, &[from], None, &events)?;
        self.check_pasted("Cut method of Range", target, &[pasted], (source == target).then_some(from), &events)?;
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
    /// One of them, from 0, and its `SortOnValue`.
    SortField(usize),
    SortOnValue(usize),
    AutoFilter,
    Filters,
    /// `Filters(2)`.
    Filter(i32),
    /// `ws.Outline`.
    Outline,
}

/// `ws.Sort` and its `SortFields`; `ws.AutoFilter` and its `Filters`.
#[derive(Clone)]
pub struct SheetSort {
    sheet: Arc<dyn Sheet>,
    part: Part,
    /// The table whose filter or `Sort` it is; empty for the sheet's.
    table: String,
    /// `AutoFilter.Sort`. A table's is its own `Sort`, a sheet's another one than `ws.Sort`.
    by_filter: bool,
}

impl std::fmt::Debug for SheetSort {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        f.debug_struct("SheetSort").field("sheet", &self.sheet.name()).field("part", &self.part).finish()
    }
}

impl PartialEq for SheetSort {
    fn eq(&self, other: &Self) -> bool {
        self.part == other.part && self.table == other.table && self.by_filter == other.by_filter && self.sheet.name() == other.sheet.name()
    }
}

/// `ws.Sort` in a macro.
pub(crate) fn sheet_sort(sheet: &Worksheet) -> VbaResult<Variant> {
    if !sheet.sheet.live().is_some_and(|live| !live.is_calculating()) {
        return Err(VbaError::new(NO_SUCH_MEMBER));
    }
    Ok(Variant::Object(Object::Sort(SheetSort { sheet: sheet.sheet.clone(), part: Part::Sort, table: String::new(), by_filter: false })))
}

/// `ws.Outline` in a macro.
pub(crate) fn sheet_outline(sheet: &Worksheet) -> VbaResult<Variant> {
    let live = sheet.sheet.live().filter(|live| !live.is_calculating()).ok_or_else(|| VbaError::new(NO_SUCH_MEMBER))?;
    live.book.open(live.at)?;
    Ok(Variant::Object(Object::Sort(SheetSort { sheet: sheet.sheet.clone(), part: Part::Outline, table: String::new(), by_filter: false })))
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
    Variant::Object(Object::Sort(SheetSort { sheet: sheet.clone(), part: Part::AutoFilter, table: table.to_string(), by_filter: false }))
}

/// `ListObject.AutoFilter`, `ListObject.ShowAutoFilter` and `ListObject.Sort`.
pub(crate) fn table_filter(sheet: &Arc<dyn Sheet>, table: &str, member: &str) -> VbaResult<Variant> {
    let live = sheet.live().filter(|live| !live.is_calculating()).ok_or_else(|| VbaError::new(NO_SUCH_MEMBER))?;
    live.book.open(live.at)?;
    if member == "sort" {
        return Ok(Variant::Object(Object::Sort(SheetSort { sheet: sheet.clone(), part: Part::Sort, table: table.to_string(), by_filter: false })));
    }
    Ok(if member == "showautofilter" { Variant::Boolean(live.has_filter(table)) } else { filter_of(live, sheet, table) })
}

/// `ListObject.ShowAutoFilter = x`.
pub(crate) fn show_table_filter(sheet: &Arc<dyn Sheet>, table: &str, value: &Variant) -> VbaResult<()> {
    let live = sheet.live().filter(|live| !live.is_calculating()).ok_or_else(|| VbaError::new(NO_SUCH_MEMBER))?;
    live.book.open(live.at)?;
    if c_bool(value)? { live.new_table_filter(table) } else { live.no_filter(table) }
}

impl SheetSort {
    /// `ws.Outline.ShowLevels 1`, `ws.Outline.SummaryRow`.
    fn outline_member(&self, member: &str, args: Vec<Variant>, named: Vec<(&str, Variant)>) -> VbaResult<Variant> {
        let live = self.live()?;
        if member == "showlevels" {
            return live.show_levels(args, named).map(|()| Variant::Empty);
        }
        no_arguments(args, named)?;
        match member {
            "summaryrow" => Ok(live.summary(true)),
            "summarycolumn" => Ok(live.summary(false)),
            "automaticstyles" => Ok(Variant::Boolean(false)),
            _ => Err(super::outline::no_member()),
        }
    }

    pub(crate) fn type_name(&self) -> &'static str {
        match self.part {
            Part::Sort => "Sort",
            Part::SortFields => "SortFields",
            Part::SortField(_) => "SortField",
            Part::SortOnValue(_) => "Object",
            Part::AutoFilter => "AutoFilter",
            Part::Filters => "Filters",
            Part::Filter(_) => "Filter",
            Part::Outline => "Outline",
        }
    }

    fn live(&self) -> VbaResult<&LiveSheet> {
        self.sheet.live().ok_or_else(application_error)
    }

    /// Whether the cells it sorts are those of a table or a filter, not what `SetRange` says.
    fn is_bound(&self) -> bool {
        self.by_filter || !self.table.is_empty()
    }

    /// `f` of what it holds.
    fn held<T>(&self, live: &LiveSheet, f: impl FnOnce(&mut Sorting) -> T) -> T {
        let mut state = live.book.state();
        let cells = &mut state.sheets[live.at];
        if self.is_bound() {
            let held = cells.bound_sorting.entry(self.table.to_lowercase()).or_insert_with(|| Sorting { header: super::sorting::YES, ..Sorting::default() });
            return f(held);
        }
        f(&mut cells.sorting)
    }

    /// The cells it sorts, with their headings, when they are a table's or a filter's.
    fn bound_area(&self, live: &LiveSheet) -> VbaResult<Area> {
        if self.table.is_empty() {
            return live.filter_area("");
        }
        let names = live.book.names();
        let table = names.tables.iter().find(|t| t.table.name.eq_ignore_ascii_case(&self.table)).ok_or_else(application_error)?;
        let (area, body) = (table.table.area, table.body());
        Ok((area.0, area.1, body.2, area.3))
    }

    /// `Apply` for the `Sort` of a table or a filter.
    fn apply_bound(&self, live: &LiveSheet) -> VbaResult<()> {
        let area = self.bound_area(live)?;
        let body = (area.0 + 1, area.1, area.2, area.3);
        // Excel selects the rows for a moment, and then those that show.
        let shown = live.book.hidden(live.at, |hidden| hidden.filtered_part(body)).filter(|shown| *shown != body);
        for area in std::iter::once(body).chain(shown) {
            if live.book.state().sheets[live.at].selected.areas != [area] {
                live.book.raise(Event::SelectionChange, live.at, &[area])?;
            }
        }
        if self.by_filter && !self.table.is_empty() {
            return Err(application_error());
        }
        let sorting = self.held(live, |sorting| sorting.clone());
        if sorting.fields.is_empty() {
            return Ok(());
        }
        if sorting.fields.iter().any(|key| key.area.1 != key.area.3) {
            return Err(failed(super::sorting::WRONG_KEY));
        }
        // A key on another sheet is the same cells of this one.
        let keys: Vec<SortKey> = sorting.fields.iter().map(|key| SortKey { sheet: live.at, ..key.clone() }).collect();
        live.book.sort(live.at, body, &keys, &Sorting { header: super::sorting::NO, ..sorting }).map(|_| ())
    }

    /// What it belongs to: the sheet or the table, or the filter or `Sort` it is a part of.
    fn parent(&self) -> VbaResult<Variant> {
        match self.part {
            Part::Filters | Part::Filter(_) => return Ok(self.field(Part::AutoFilter)),
            Part::Sort if self.by_filter => return Ok(Variant::Object(Object::Sort(SheetSort { part: Part::AutoFilter, by_filter: false, ..self.clone() }))),
            Part::SortFields => return Ok(self.field(Part::Sort)),
            Part::SortField(_) | Part::SortOnValue(_) => return Err(failed("Codcel doesn't give what a SortField has")),
            _ => {}
        }
        let sheet = Variant::Object(Object::Worksheet(Worksheet { sheet: self.sheet.clone() }));
        if self.table.is_empty() {
            return Ok(sheet);
        }
        crate::objects::call(&crate::tables::list_objects(&sheet)?, "item", vec![Variant::from(self.table.as_str())], vec![])
    }

    pub(crate) fn call(&self, member: &str, args: Vec<Variant>, named: Vec<(&str, Variant)>) -> VbaResult<Variant> {
        if member == "parent" {
            no_arguments(args, named)?;
            return self.parent();
        }
        let fields = match self.part {
            Part::Sort => false,
            Part::SortFields => true,
            Part::Outline => return self.outline_member(member, args, named),
            Part::SortField(at) if member == "sortonvalue" => {
                no_arguments(args, named)?;
                return Ok(self.field(Part::SortOnValue(at)));
            }
            Part::SortField(_) | Part::SortOnValue(_) => return Err(failed("Codcel doesn't give what a SortField has")),
            _ => return self.filter_member(member, args, named),
        };
        let live = self.live()?;
        let sorting = || self.held(live, |sorting| sorting.clone());
        match (fields, member) {
            (true, "add" | "add2") => {
                // `Add2` has a `SubField` after them.
                let mut slots = bind(&["key", "sorton", "order", "customorder", "dataoption", "subfield"], args, named)?;
                let (sheet, places) = given(&live.book, &required(&mut slots[0])?)?;
                let by = match whole(&slots[1], 0)? {
                    0 => None,
                    on @ (1 | 2) => Some(super::sorting::ByColor { font: on == 2, color: None }),
                    _ => return Err(failed("Codcel can't sort by the icons of cells")),
                };
                if slots[5].is_some() {
                    return Err(failed("Codcel can't sort by a SubField"));
                }
                let key = SortKey {
                    sheet,
                    area: places[0],
                    descending: whole(&slots[2], 1)? == DESCENDING,
                    text_as_numbers: whole(&slots[4], 0)? == 1,
                    custom: custom(&slots[3])?,
                    by,
                };
                let at = self.held(live, |sorting| {
                    sorting.fields.push(key);
                    sorting.fields.len() - 1
                });
                return Ok(self.field(Part::SortField(at)));
            }
            (true, "item") | (false, "sortfields") if !args.is_empty() => {
                let slots = bind(&["index"], args, named)?;
                let at = c_lng(&required(&mut slots.into_iter().next().flatten())?.default_value())?;
                let count = sorting().fields.len();
                let at = usize::try_from(at).ok().filter(|at| (1..=count).contains(at)).ok_or_else(|| VbaError::new(9))?;
                return Ok(self.field(Part::SortField(at - 1)));
            }
            (false, "setrange") if self.is_bound() => return Err(application_error()),
            (false, "setrange") => {
                let mut slots = bind(&["rng"], args, named)?;
                let (sheet, places) = given(&live.book, &required(&mut slots[0])?)?;
                if sheet != live.at || places.len() != 1 {
                    return Err(application_error());
                }
                self.held(live, |sorting| sorting.area = Some(places[0]));
            }
            _ => {
                no_arguments(args, named)?;
                match (fields, member) {
                    // The range goes too: `Apply` does nothing until the next `SetRange`.
                    (true, "clear") => self.held(live, |sorting| {
                        sorting.fields.clear();
                        sorting.area = None;
                    }),
                    (true, "count") => return Ok(Variant::Long(sorting().fields.len() as i32)),
                    (false, "sortfields") => return Ok(Variant::Object(Object::Sort(SheetSort { part: Part::SortFields, ..self.clone() }))),
                    (false, "header") => return Ok(Variant::Long(sorting().header)),
                    (false, "matchcase") => return Ok(Variant::Boolean(sorting().match_case)),
                    (false, "sortmethod") => return Ok(Variant::Long(sorting().method)),
                    (false, "orientation") => return Ok(Variant::Long(sorting().orientation)),
                    (false, "rng") => {
                        let area = if self.is_bound() { self.bound_area(live)? } else { sorting().area.ok_or_else(application_error)? };
                        return range_of(&self.sheet, &[area]);
                    }
                    (false, "apply") if self.is_bound() => self.apply_bound(live)?,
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

    fn field(&self, part: Part) -> Variant {
        Variant::Object(Object::Sort(SheetSort { part, ..self.clone() }))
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
            (Part::AutoFilter, "sort") => Ok(Variant::Object(Object::Sort(SheetSort { part: Part::Sort, by_filter: true, ..self.clone() }))),
            (Part::AutoFilter, "range") => range_of(&self.sheet, &[live.filter_area(table)?]),
            (Part::AutoFilter, "filtermode") => Ok(Variant::Boolean(live.is_filter_on(table))),
            (Part::AutoFilter, "applyfilter") => live.filter_again(table).map(|()| Variant::Empty),
            (Part::AutoFilter, "showalldata") => live.show_all(table).map(|()| Variant::Empty),
            (Part::Filters, "count") => live.filter_area(table).map(|area| Variant::Long((area.3 - area.1 + 1) as i32)),
            (Part::Filter(index), "count") => live.criteria_in(table, index).map(Variant::Long),
            (Part::Filter(index), "on") => live.is_field_on(table, index).map(Variant::Boolean),
            (Part::Filter(_), "criteria1" | "criteria2" | "operator") => Err(failed("Codcel doesn't give a filter's criteria")),
            _ => Err(VbaError::new(NO_SUCH_MEMBER)),
        }
    }

    pub(crate) fn assign(&self, member: &str, value: &Variant) -> VbaResult<()> {
        if let (Part::Outline, "summaryrow" | "summarycolumn") = (self.part, member) {
            return self.live()?.set_summary(member == "summaryrow", &value.default_value());
        }
        if let (Part::SortOnValue(at), "color") = (self.part, member) {
            let color = crate::convert::c_dbl(&value.default_value())?;
            let live = self.live()?;
            return self.held(live, |sorting| match sorting.fields.get_mut(at).and_then(|key| key.by.as_mut()) {
                Some(by) => {
                    by.color = Some(color);
                    Ok(())
                }
                None => Err(application_error()),
            });
        }
        if !matches!(self.part, Part::Sort) {
            return Err(VbaError::new(NO_SUCH_MEMBER));
        }
        let live = self.live()?;
        let value = value.default_value();
        match member {
            "header" => {
                let header = c_lng(&value)?;
                if self.is_bound() && header != super::sorting::YES {
                    return Err(VbaError::invalid_call());
                }
                self.held(live, |sorting| sorting.header = header);
            }
            "matchcase" => {
                let match_case = c_bool(&value)?;
                self.held(live, |sorting| sorting.match_case = match_case);
            }
            "orientation" => {
                let orientation = c_lng(&value)?;
                if self.is_bound() && orientation != 1 {
                    return Err(failed("Codcel sorts the rows of a table or a filter, not its columns"));
                }
                self.held(live, |sorting| sorting.orientation = orientation);
            }
            "sortmethod" => {
                let method = c_lng(&value)?;
                self.held(live, |sorting| sorting.method = method);
            }
            _ => return Err(VbaError::new(NO_SUCH_MEMBER)),
        }
        Ok(())
    }
}
