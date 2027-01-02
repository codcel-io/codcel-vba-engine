//! The form controls of a sheet in a macro: `ws.CheckBoxes("Paid").Value`,
//! `ws.Shapes("Region").ControlFormat.ListIndex`. A control keeps its own state, as in Excel, and
//! goes with its linked cell: a change of the cell changes it, and it writes the cell when a macro
//! changes it, without a `Worksheet_Change`.

use super::moves::{failed, Content, Put};
use super::shapes::Shape;
use super::{Followed, LiveSheet};
use crate::convert::{c_dbl, c_lng, c_str};
use crate::error::{VbaError, VbaResult};
use crate::objects::NO_SUCH_MEMBER;
use crate::range::{absolute_address, value};
use crate::variant::{Object, Range, Variant, Worksheet};

const BUTTON: i32 = 0;
const CHECK_BOX: i32 = 1;
const DROP_DOWN: i32 = 2;
const LIST_BOX: i32 = 6;
const OPTION_BUTTON: i32 = 7;
const SCROLL_BAR: i32 = 8;
const SPINNER: i32 = 9;

/// `msoFormControl`.
const FORM_CONTROL: i32 = 8;

const ON: i32 = 1;
const MIXED: i32 = 2;
const OFF: i32 = -4146;
/// `#N/A`, which the cell of a mixed check box has.
const NOT_AVAILABLE: i32 = 2042;
/// The highest limit of a spinner or a scroll bar.
const MOST: i32 = 30_000;

/// The controls a sheet has collections of: `FormControlType`, the collection, and the names of its type.
const KINDS: [(i32, &str, &str, &str); 8] = [
    (CHECK_BOX, "checkboxes", "CheckBox", "CheckBoxes"),
    (DROP_DOWN, "dropdowns", "DropDown", "DropDowns"),
    (4, "groupboxes", "GroupBox", "GroupBoxes"),
    (5, "labels", "Label", "Labels"),
    (LIST_BOX, "listboxes", "ListBox", "ListBoxes"),
    (OPTION_BUTTON, "optionbuttons", "OptionButton", "OptionButtons"),
    (SCROLL_BAR, "scrollbars", "ScrollBar", "ScrollBars"),
    (SPINNER, "spinners", "Spinner", "Spinners"),
];

/// `Shape.ControlFormat`, as a [`Shape`] of this collection.
pub(super) const CONTROL_FORMAT: &str = "controlformat";

/// `FormControlType` of the controls in a collection, and its names: of one, and of all.
pub(super) fn kind_of(collection: &str) -> Option<(i32, &'static str, &'static str)> {
    KINDS.iter().find(|kind| kind.1 == collection).map(|kind| (kind.0, kind.2, kind.3))
}

/// A form control of a sheet, as the workbook was saved.
#[derive(Debug, Clone, Copy, Default)]
pub struct SavedControl {
    /// Its `FormControlType`.
    pub kind: i32,
    /// The cell that has its value, and those of its list.
    pub link: Option<&'static str>,
    pub list: Option<&'static str>,
    /// The items of a list that no cells have.
    pub items: &'static [&'static str],
    pub value: i32,
    pub min: i32,
    pub max: i32,
    /// `SmallChange` and `LargeChange`.
    pub steps: (i32, i32),
    /// The first option button of a group.
    pub first: bool,
    /// More than one item can be chosen.
    pub multiple: bool,
}

/// Cells a control goes with: their address, and how many changes of place they had seen when it was given.
type Place = (String, usize);

/// A control as a macro has it.
#[derive(Debug, Clone)]
pub(super) struct Control {
    kind: i32,
    link: Option<Place>,
    list: Option<Place>,
    items: Vec<String>,
    value: i32,
    /// What its linked cell had when `value` was taken from it.
    seen: Option<Variant>,
    min: i32,
    max: i32,
    steps: (i32, i32),
    multiple: bool,
}

impl From<&SavedControl> for Control {
    fn from(saved: &SavedControl) -> Control {
        let place = |text: Option<&str>| text.map(|text| (text.to_string(), 0));
        Control {
            kind: saved.kind,
            link: place(saved.link),
            list: place(saved.list),
            items: saved.items.iter().map(|item| item.to_string()).collect(),
            value: saved.value,
            seen: None,
            min: saved.min,
            max: saved.max,
            steps: saved.steps,
            multiple: saved.multiple,
        }
    }
}

impl Control {
    fn name(&self) -> &'static str {
        KINDS.iter().find(|kind| kind.0 == self.kind).map_or("Button", |kind| kind.2)
    }

    fn is_list(&self) -> bool {
        matches!(self.kind, DROP_DOWN | LIST_BOX)
    }

    fn is_slider(&self) -> bool {
        matches!(self.kind, SPINNER | SCROLL_BAR)
    }

    fn cant(&self, what: &str, member: &str) -> VbaError {
        failed(&format!("Unable to {what} the {member} property of the {} class", self.name()))
    }
}

fn no_member() -> VbaError {
    VbaError::new(NO_SUCH_MEMBER)
}

/// The type of a number that a control gives: a Long through `ControlFormat`.
fn number(of: &str, n: i32) -> Variant {
    if of == CONTROL_FORMAT { Variant::Long(n) } else { Variant::Double(f64::from(n)) }
}

impl LiveSheet {
    /// The controls of a kind, in the sheet's order.
    pub(super) fn controls(&self, kind: i32) -> VbaResult<Vec<usize>> {
        let saved = self.book.sheets[self.at].shapes;
        let there = |at: &usize| !self.is_gone(*at);
        let is_unknown = |at: usize| match (saved[at].kind, &saved[at].control) {
            (8, None) => true,
            (_, Some(control)) => control.kind == kind && saved[at].in_group,
            _ => false,
        };
        if self.is_copy() || self.has_added_control() || (0..saved.len()).filter(there).any(is_unknown) {
            return Err(failed("Codcel doesn't know all form controls of a sheet that was copied, that a macro added one to, or that has them in a group of shapes: use their names"));
        }
        Ok((0..saved.len()).filter(there).filter(|at| saved[*at].control.is_some_and(|control| control.kind == kind)).collect())
    }

    /// The buttons of `ws.Buttons`: those the workbook was saved with, and those a macro added, the only controls it can add.
    pub(super) fn buttons(&self) -> VbaResult<Vec<usize>> {
        let saved = self.book.sheets[self.at].shapes;
        let there = |at: &usize| !self.is_gone(*at);
        let is_unknown = |at: usize| match (saved[at].kind, &saved[at].control) {
            (FORM_CONTROL, None) => true,
            (_, Some(control)) => control.kind == BUTTON && saved[at].in_group,
            _ => false,
        };
        if self.is_copy() || (0..saved.len()).filter(there).any(is_unknown) {
            return Err(failed("Codcel doesn't know all buttons of a sheet that was copied or has them in a group of shapes: use their names"));
        }
        let count = self.drawing_count();
        let is_button = |at: &usize| match saved.get(*at) {
            Some(shape) => shape.control.is_some_and(|control| control.kind == BUTTON),
            None => self.added_kind(*at) == FORM_CONTROL,
        };
        Ok((0..count).filter(there).filter(is_button).collect())
    }

    /// The first option button of the group a control is in, which has the group's cell, and all of them.
    fn group(&self, at: usize) -> VbaResult<Vec<usize>> {
        let all = self.controls(OPTION_BUTTON)?;
        let saved = self.book.sheets[self.at].shapes;
        let groups = saved.iter().filter(|shape| shape.control.is_some_and(|control| control.kind == OPTION_BUTTON && control.first)).count();
        // Excel tells the groups apart by the place of the group boxes.
        if groups > 1 || !all.contains(&at) || saved.iter().enumerate().any(|(at, shape)| self.is_gone(at) && shape.control.is_some_and(|c| c.kind == OPTION_BUTTON)) {
            return Err(failed("Codcel can't tell which option buttons go together on a sheet with more than one group of them, or after one was deleted"));
        }
        Ok(all)
    }

    fn control(&self, at: usize) -> Option<Control> {
        let kept = self.book.state().sheets[self.at].shapes.controls.get(&at).cloned();
        kept.or_else(|| self.book.sheets[self.at].shapes.get(at)?.control.as_ref().map(Control::from))
    }

    fn keep(&self, at: usize, control: Control) {
        self.book.state().sheets[self.at].shapes.controls.insert(at, control);
    }
}

impl Shape {
    fn control_sheet(&self) -> Variant {
        Variant::Object(Object::Worksheet(Worksheet { sheet: self.sheet.clone() }))
    }

    /// The cells a control goes with, where they are now, and their address as Excel gives it.
    fn cells_of(&self, place: &Place) -> VbaResult<(Range, String)> {
        let (text, stamp) = place;
        let found = crate::range::range_between(&self.control_sheet(), &text.as_str().into(), None)?;
        let Variant::Object(Object::Range(range)) = found else { return Err(failed("Codcel can't read the cells of the form control")) };
        let mut range = range;
        let Some(sheet) = range.sheet.clone() else { return Err(failed("Codcel can't read the cells of the form control")) };
        range.cuts = *stamp;
        match sheet.live().map(|live| live.followed(&range)) {
            Some(Followed::Same) => Ok((range, text.clone())),
            Some(Followed::To(area)) => {
                let own = text.rsplit_once('!').map(|(sheet, _)| format!("{sheet}!")).unwrap_or_default();
                let Variant::Object(Object::Range(now)) = crate::range::area_of(&sheet, area)? else { return Err(super::application_error()) };
                Ok((now, format!("{own}{}", absolute_address(area))))
            }
            _ => Err(failed("Codcel can't follow the cells of a form control that were deleted, or cut in part or to another sheet")),
        }
    }

    /// The value of a control's linked cell.
    fn linked(&self, control: &Control) -> VbaResult<Option<Variant>> {
        let Some(link) = &control.link else { return Ok(None) };
        let (cells, _) = self.cells_of(link)?;
        if cells.rows() * cells.columns() != 1 {
            return Err(failed("Codcel can't read a form control linked to more than one cell"));
        }
        value(&Variant::Object(Object::Range(cells))).map(Some)
    }

    fn count(&self, control: &Control) -> VbaResult<i32> {
        let Some(list) = &control.list else { return Ok(control.items.len() as i32) };
        let (cells, _) = self.cells_of(list)?;
        if cells.columns() > 1 && cells.rows() == 1 {
            return Err(failed("Codcel can't read a list of a form control that is in one row of cells"));
        }
        Ok(cells.rows() as i32)
    }

    /// The text of an item, counted from 1: that of the cell as it shows.
    fn text_of(&self, control: &Control, item: i32) -> VbaResult<Variant> {
        match &control.list {
            None => Ok(control.items[item as usize - 1].as_str().into()),
            Some(list) => {
                let (cells, _) = self.cells_of(list)?;
                let first = crate::range::cells(&Variant::Object(Object::Range(cells)), &Variant::Long(item), &Variant::Long(1))?;
                crate::cells::text(&first)
            }
        }
    }

    /// The control with the state it has now: after a change of its linked cell, that of the cell.
    fn synced(&self, live: &LiveSheet, at: usize) -> VbaResult<Control> {
        let mut control = live.control(at).ok_or_else(|| failed("Codcel doesn't know the state of this form control, which the workbook's file doesn't have"))?;
        if let Some(cell) = self.linked(&control)? {
            if control.seen.as_ref() != Some(&cell) {
                control.value = self.state_in(&control, &cell)?;
                control.seen = Some(cell);
            }
        }
        if control.is_list() {
            control.value = control.value.clamp(0, self.count(&control)?);
        }
        live.keep(at, control.clone());
        Ok(control)
    }

    /// The state that a value in the linked cell gives.
    fn state_in(&self, control: &Control, cell: &Variant) -> VbaResult<i32> {
        let unknown = || failed("Codcel can't tell the state of a form control whose linked cell has a text or an error: Excel keeps the one it had");
        let n = match cell {
            Variant::Error(NOT_AVAILABLE) if control.kind == CHECK_BOX => return Ok(MIXED),
            Variant::Error(_) if control.kind != CHECK_BOX => 0.0,
            Variant::Error(_) | Variant::String(_) => return Err(unknown()),
            Variant::Boolean(on) => f64::from(u8::from(*on)),
            other => c_dbl(other)?,
        };
        let n = n.trunc().clamp(-1e6, 2e6) as i32;
        Ok(match control.kind {
            CHECK_BOX => if n == 0 { OFF } else { ON },
            SPINNER | SCROLL_BAR => n.clamp(control.min, control.max),
            _ => n.max(0),
        })
    }

    /// Gives a control a state, and its linked cell the value of it. On a protected sheet with a locked
    /// cell Excel changes neither, without an error.
    fn give(&self, live: &LiveSheet, at: usize, mut control: Control, new: i32) -> VbaResult<()> {
        if new == control.value {
            live.keep(at, control);
            return Ok(());
        }
        if let Some(link) = &control.link {
            let cell = match (control.kind, new) {
                (CHECK_BOX, MIXED) => Variant::Error(NOT_AVAILABLE),
                (CHECK_BOX, new) => Variant::Boolean(new == ON),
                (_, new) => Variant::Double(f64::from(new)),
            };
            let (cells, _) = self.cells_of(link)?;
            let (Some(place), Some(on)) = (cells.origin, cells.sheet.as_ref().and_then(|sheet| sheet.live())) else { return Err(super::application_error()) };
            if on.book.blocks(on.at) && on.book.is_locked(on.at, place) {
                return Ok(());
            }
            on.book.put(on.at, vec![Put { at: place, content: Some(Content::Value(cell)), look: None }])?;
            control.seen = self.linked(&control)?;
        }
        control.value = new;
        live.keep(at, control);
        Ok(())
    }

    /// A list that is to have items of its own. One in cells is empty then, with nothing chosen, also in its
    /// linked cell; that of a list which had its own items stays as it is.
    fn with_own_items(&self, live: &LiveSheet, at: usize, control: Control) -> VbaResult<Control> {
        if control.list.is_none() {
            return Ok(control);
        }
        self.give(live, at, control, 0)?;
        let mut control = live.control(at).ok_or_else(super::application_error)?;
        (control.list, control.value) = (None, 0);
        Ok(control)
    }

    /// Which option button of the group is on, counted from 1, and the control that has the group's state.
    fn chosen(&self, live: &LiveSheet, at: usize) -> VbaResult<(Vec<usize>, Control)> {
        let group = live.group(at)?;
        let first = group[0];
        let is_new = !live.book.state().sheets[live.at].shapes.controls.contains_key(&first);
        if is_new {
            let mut control = live.control(first).ok_or_else(super::application_error)?;
            let on = group.iter().position(|at| live.control(*at).is_some_and(|control| control.value == ON));
            control.value = on.map_or(0, |on| on as i32 + 1);
            live.keep(first, control);
        }
        let control = self.synced(live, first)?;
        Ok((group, control))
    }

    /// A member of a form control. None for one that isn't of controls only.
    pub(super) fn control_member(&self, live: &LiveSheet, at: usize, member: &str, args: &[Variant]) -> Option<VbaResult<Variant>> {
        let saved = live.book.sheets[live.at].shapes[at];
        let is_shape = self.of == "shapes";
        if is_shape {
            return match member {
                "controlformat" => Some(Ok(Variant::Object(Object::Shape(Shape { of: CONTROL_FORMAT, ..self.clone() })))),
                "formcontroltype" => Some(match (&saved.control, saved.kind) {
                    (Some(control), _) => Ok(Variant::Long(control.kind)),
                    (None, 8) => Err(failed("Codcel doesn't know the kind of this form control")),
                    (None, _) => Err(super::application_error()),
                }),
                _ => None,
            };
        }
        let known = ["value", "listindex", "list", "listcount", "min", "max", "smallchange", "largechange", "linkedcell", "listfillrange", "additem", "removeitem", "removeallitems", "index"];
        if !known.contains(&member) {
            // `DropDowns("Region").Text`, which Excel has for a list but doesn't give.
            let is_list = saved.control.is_some_and(|control| matches!(control.kind, DROP_DOWN | LIST_BOX));
            return match member {
                _ if self.of == CONTROL_FORMAT && member != "parent" => Some(Err(no_member())),
                "text" | "caption" if is_list => Some(Err(Control::from(&saved.control?).cant("get", if member == "text" { "Text" } else { "Caption" }))),
                _ => None,
            };
        }
        // `Buttons("Go").Index` isn't known.
        if self.of == "buttons" || self.of == "drawingobjects" {
            return None;
        }
        if saved.control.is_none() && saved.kind != 8 {
            return Some(Err(no_member()));
        }
        Some(self.of_control(live, at, member, args))
    }

    fn of_control(&self, live: &LiveSheet, at: usize, member: &str, args: &[Variant]) -> VbaResult<Variant> {
        let kind = live.control(at).map_or(0, |control| control.kind);
        if member == "index" {
            if self.of == CONTROL_FORMAT {
                return Err(no_member());
            }
            let place = live.controls(kind)?.iter().position(|own| *own == at).ok_or_else(super::application_error)?;
            return Ok(Variant::Long(place as i32 + 1));
        }
        if !matches!(member, "list" | "additem" | "removeitem") && !args.is_empty() {
            return Err(VbaError::new(crate::objects::WRONG_ARGUMENTS));
        }
        if kind == OPTION_BUTTON {
            let (group, control) = self.chosen(live, at)?;
            return match member {
                "value" => {
                    let is_on = group.get(control.value.max(0) as usize - usize::from(control.value > 0)) == Some(&at) && control.value > 0;
                    Ok(if is_on { Variant::Double(f64::from(ON)) } else { Variant::Long(OFF) })
                }
                "linkedcell" => self.address(control.link.as_ref()),
                _ => Err(no_member()),
            };
        }
        let mut control = self.synced(live, at)?;
        if control.multiple && matches!(member, "value" | "listindex" | "additem" | "removeitem" | "removeallitems") {
            return Err(failed("Codcel can't tell which items of a list box are chosen that lets the user choose more than one"));
        }
        let (is_list, is_slider) = (control.is_list(), control.is_slider());
        match member {
            "value" if control.kind == CHECK_BOX => Ok(if control.value == OFF { Variant::Long(OFF) } else { Variant::Double(f64::from(control.value)) }),
            "value" if is_list || is_slider => Ok(number(self.of, control.value)),
            "listindex" if is_list => Ok(number(self.of, control.value)),
            "listcount" if is_list => Ok(number(self.of, self.count(&control)?)),
            "list" if is_list => {
                let count = self.count(&control)?;
                match args {
                    [] if count > 0 => {
                        let items = (1..=count).map(|item| self.text_of(&control, item)).collect::<VbaResult<Vec<_>>>()?;
                        Ok(crate::arrays::array_of(1, items))
                    }
                    [item] => match c_lng(&item.default_value())? {
                        item if (1..=count).contains(&item) => self.text_of(&control, item),
                        _ => Err(control.cant("get", "List")),
                    },
                    _ => Err(control.cant("get", "List")),
                }
            }
            "min" if is_slider => Ok(number(self.of, control.min)),
            "max" if is_slider => Ok(number(self.of, control.max)),
            "smallchange" if is_slider => Ok(number(self.of, control.steps.0)),
            "largechange" if control.kind == SCROLL_BAR => Ok(number(self.of, control.steps.1)),
            "linkedcell" if is_list || is_slider || control.kind == CHECK_BOX => self.address(control.link.as_ref()),
            "listfillrange" if is_list => self.address(control.list.as_ref()),
            "additem" if is_list => {
                control = self.with_own_items(live, at, control)?;
                let (text, place) = match args {
                    [text] | [text, Variant::Missing] => (text, control.items.len() as i32 + 1),
                    [text, place] => (text, c_lng(&place.default_value())?),
                    _ => return Err(VbaError::new(crate::objects::WRONG_ARGUMENTS)),
                };
                if !(1..=control.items.len() as i32 + 1).contains(&place) {
                    return Err(failed("Codcel can't add an item to a form control past the end of its list"));
                }
                control.items.insert(place as usize - 1, c_str(&text.default_value())?.to_string());
                control.value += i32::from(control.value >= place);
                live.keep(at, control);
                Ok(Variant::Empty)
            }
            "removeitem" if is_list => {
                let [place] = args else { return Err(failed("Codcel can remove one item at a time from the list of a form control")) };
                let place = c_lng(&place.default_value())?;
                if control.list.is_some() || !(1..=control.items.len() as i32).contains(&place) {
                    return Err(failed(&format!("RemoveItem method of {} class failed", control.name())));
                }
                control.items.remove(place as usize - 1);
                control.value = match control.value {
                    chosen if chosen == place => 0,
                    chosen => chosen - i32::from(chosen > place),
                };
                live.keep(at, control);
                Ok(Variant::Empty)
            }
            "removeallitems" if is_list => {
                control = self.with_own_items(live, at, control)?;
                control.value = 0;
                control.items.clear();
                live.keep(at, control);
                Ok(Variant::Empty)
            }
            _ => Err(no_member()),
        }
    }

    /// `LinkedCell` and `ListFillRange`: the address as it was given, after cells moved the one they have now.
    fn address(&self, place: Option<&Place>) -> VbaResult<Variant> {
        match place {
            None => Ok("".into()),
            Some(place) => Ok(self.cells_of(place)?.1.as_str().into()),
        }
    }

    /// Changes a form control. None for a member that isn't of controls only.
    pub(super) fn assign_control(&self, live: &LiveSheet, at: usize, member: &str, new: &Variant) -> Option<VbaResult<()>> {
        let known = ["value", "listindex", "list", "min", "max", "smallchange", "largechange", "linkedcell", "listfillrange"];
        if !known.contains(&member) || matches!(self.of, "shapes" | "buttons" | "drawingobjects") {
            return None;
        }
        Some(self.change(live, at, member, new))
    }

    fn change(&self, live: &LiveSheet, at: usize, member: &str, new: &Variant) -> VbaResult<()> {
        if live.book.sheets[live.at].shapes[at].control.is_none() && live.book.sheets[live.at].shapes[at].kind != 8 {
            return Err(no_member());
        }
        let new = if matches!(member, "list") { new.clone() } else { new.default_value() };
        let is_option = live.control(at).is_some_and(|control| control.kind == OPTION_BUTTON);
        let (group, mut control) = if is_option { self.chosen(live, at)? } else { (vec![at], self.synced(live, at)?) };
        let at_state = group[0];
        let (is_list, is_slider) = (control.is_list(), control.is_slider());
        if control.multiple {
            return Err(failed("Codcel can't change a list box that lets the user choose more than one item"));
        }
        let whole = |new: &Variant| match new {
            Variant::Boolean(on) if !is_slider && !is_list => Some(i32::from(*on)),
            new => c_dbl(new).ok().map(|n| n.trunc().clamp(-1e6, 2e6) as i32),
        };
        match member {
            "value" if control.kind == CHECK_BOX || is_option => {
                let state = match whole(&new) {
                    Some(0 | OFF) => OFF,
                    Some(ON) => ON,
                    Some(MIXED) if !is_option => MIXED,
                    _ => return Err(control.cant("set", "Value")),
                };
                if !is_option {
                    return self.give(live, at, control, state);
                }
                let own = group.iter().position(|one| *one == at).map_or(0, |place| place as i32 + 1);
                let chosen = match state {
                    ON => own,
                    _ if control.value == own => 0,
                    _ => control.value,
                };
                self.give(live, at_state, control, chosen)
            }
            "value" | "listindex" if is_list => match whole(&new) {
                Some(item) if (0..=self.count(&control)?).contains(&item) => self.give(live, at, control, item),
                _ => Err(control.cant("set", if member == "value" { "Value" } else { "ListIndex" })),
            },
            "value" if is_slider => {
                let new = whole(&new).ok_or_else(|| control.cant("set", "Value"))?.clamp(control.min, control.max);
                self.give(live, at, control, new)
            }
            "min" | "max" | "smallchange" | "largechange" if is_slider && (member != "largechange" || control.kind == SCROLL_BAR) => {
                let name = match member {
                    "min" => "Min",
                    "max" => "Max",
                    "smallchange" => "SmallChange",
                    _ => "LargeChange",
                };
                let new = whole(&new).filter(|n| (0..=MOST).contains(n)).ok_or_else(|| control.cant("set", name))?;
                match member {
                    "min" => control.min = new,
                    "max" => control.max = new,
                    "smallchange" => control.steps.0 = new,
                    _ => control.steps.1 = new,
                }
                if control.min > control.max {
                    return Err(failed("Codcel can't give a form control a Min above its Max"));
                }
                let value = control.value.clamp(control.min, control.max);
                self.give(live, at, control, value)
            }
            "linkedcell" => {
                let text = c_str(&new)?.to_string();
                control.link = (!text.is_empty()).then(|| (text, live.cuts()));
                control.seen = None;
                let Some(link) = &control.link else {
                    live.keep(at_state, control);
                    return Ok(());
                };
                let (cells, _) = self.cells_of(link)?;
                if cells.rows() * cells.columns() != 1 {
                    return Err(failed("Codcel can't link a form control to more than one cell"));
                }
                // The cell gets the state of the control.
                let state = control.value;
                control.value = i32::MIN;
                self.give(live, at_state, control, state)
            }
            "listfillrange" if is_list => {
                let text = c_str(&new)?.to_string();
                control.items.clear();
                control.list = (!text.is_empty()).then(|| (text, live.cuts()));
                // The linked cell chooses among the new items.
                control.seen = None;
                self.count(&control)?;
                live.keep(at, control);
                self.synced(live, at).map(|_| ())
            }
            "list" if is_list => {
                if matches!(&new, Variant::Array(array) if array.bounds.len() > 1 && array.bounds[1].0 != array.bounds[1].1) {
                    return Err(failed("Codcel can't give the list of a form control more than one column"));
                }
                let items = crate::arrays::items(&new)?;
                let items = items.iter().map(|item| c_str(&item.default_value()).map(|text| text.to_string())).collect::<VbaResult<_>>()?;
                control = self.with_own_items(live, at, control)?;
                (control.items, control.value) = (items, 0);
                live.keep(at, control);
                Ok(())
            }
            _ => Err(no_member()),
        }
    }
}
