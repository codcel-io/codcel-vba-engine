//! The events that what a macro does sets off, and the workbook's procedures for them.
//!
//! Excel raises them once the cells are changed, first the sheet's and then the workbook's. An
//! error a handler doesn't catch stops the macro, whatever its `On Error`: Excel shows it.

use super::calculation::on_book;
use super::{Area, LiveWorkbook};
use crate::convert::{c_bool, c_lng};
use crate::error::{VbaError, VbaResult, ENDED, OUT_OF_STACK};
use crate::range::application_error;
use crate::variant::{Object, Variant, Worksheet};

/// A converted event procedure.
#[derive(Clone, Copy)]
pub struct Handler {
    /// The sheet it is behind; empty for the workbook.
    pub sheet: &'static str,
    /// `change`, `selectionchange`, `activate` or `deactivate`; `sheetchange`… for the workbook.
    pub event: &'static str,
    /// Its arguments are the sheet, for the workbook's, and the cells, for a change or a selection.
    pub run: fn(Vec<Variant>) -> VbaResult<Variant>,
}

#[derive(Clone, Copy, PartialEq, Eq)]
pub(super) enum Event {
    Change,
    SelectionChange,
    Activate,
    Deactivate,
    /// Of the workbook only.
    NewSheet,
    BeforeDelete,
}

impl Event {
    /// Its name for a sheet and for the workbook.
    fn names(self) -> (&'static str, &'static str) {
        match self {
            Event::Change => ("change", "sheetchange"),
            Event::SelectionChange => ("selectionchange", "sheetselectionchange"),
            Event::Activate => ("activate", "sheetactivate"),
            Event::Deactivate => ("deactivate", "sheetdeactivate"),
            Event::NewSheet => ("", "newsheet"),
            Event::BeforeDelete => ("beforedelete", "sheetbeforedelete"),
        }
    }
}

/// How many handlers can run one inside another. A handler that sets itself off for ever ends
/// Excel itself.
const MOST_NESTED: usize = 200;

impl LiveWorkbook {
    /// Runs the handlers of an event of `sheet`; `target` is the cells it is about, none for an
    /// activation.
    pub(super) fn raise(&self, event: Event, sheet: usize, target: &[Area]) -> VbaResult<()> {
        let (own, books) = event.names();
        let handlers = self.state().handlers;
        for (on, name) in [(self.sheets[sheet].name, own), ("", books)] {
            // The first handler may have turned events off.
            if self.state().events_off {
                break;
            }
            let Some(handler) = handlers.iter().find(|h| h.sheet == on && h.event == name) else { continue };
            let object = self.sheet_at(sheet).ok_or_else(application_error)?;
            let mut arguments = Vec::new();
            if on.is_empty() {
                arguments.push(Variant::Object(Object::Worksheet(Worksheet { sheet: object.clone() })));
            }
            if !target.is_empty() {
                arguments.push(super::select::range_of(&object, target)?);
            }
            self.run_handler(handler, arguments)?;
        }
        Ok(())
    }

    /// The error of a change that Excel refuses once it has raised its events. After a handler it has no text of its own.
    pub(super) fn refused(&self, changed: &[(usize, Vec<Area>)], error: VbaError) -> VbaError {
        let (own, books) = Event::Change.names();
        let is_handled = {
            let state = self.state();
            let handles = |sheet: usize| state.handlers.iter().any(|h| (h.sheet == self.sheets[sheet].name && h.event == own) || (h.sheet.is_empty() && h.event == books));
            !state.events_off && changed.iter().any(|(sheet, _)| handles(*sheet))
        };
        for (sheet, areas) in changed {
            if let Err(e) = self.raise(Event::Change, *sheet, areas) {
                return e;
            }
        }
        if is_handled { application_error() } else { error }
    }

    fn run_handler(&self, handler: &Handler, arguments: Vec<Variant>) -> VbaResult<()> {
        let nested = {
            let mut state = self.state();
            state.raising += 1;
            state.raising
        };
        let result = if nested > MOST_NESTED { Err(VbaError::new(OUT_OF_STACK)) } else { (handler.run)(arguments) };
        let mut state = self.state();
        state.raising -= 1;
        match result {
            Err(e) if !e.is_pending() => {
                state.stopped = Some(e);
                Err(VbaError::new(ENDED))
            }
            result => result.map(|_| ()),
        }
    }
}

/// `Application.EnableEvents`.
pub fn enable_events() -> VbaResult<Variant> {
    Ok(Variant::Boolean(!on_book(|book| book.state().events_off).unwrap_or(false)))
}

/// `Application.EnableEvents = value`. Nothing in a function called from a cell.
pub fn set_enable_events(value: &Variant) -> VbaResult<()> {
    let set = |book: &LiveWorkbook| {
        book.state().events_off = !c_bool(&value.default_value())?;
        Ok(())
    };
    on_book(set).unwrap_or(Ok(()))
}

/// A setting of `Application` that changes nothing a macro does, by its name in lower case:
/// `ScreenUpdating`, `DisplayAlerts`, `StatusBar`, `Cursor` or `Iteration`.
pub fn setting(name: &str) -> VbaResult<Variant> {
    let set = on_book(|book| book.state().settings.get(name).cloned()).flatten();
    Ok(set.unwrap_or(match name {
        "cursor" => Variant::Long(DEFAULT_CURSOR),
        "statusbar" | "iteration" => Variant::Boolean(false),
        _ => Variant::Boolean(true),
    }))
}

/// `xlDefault`.
const DEFAULT_CURSOR: i32 = -4143;

/// `Application.ScreenUpdating = value` and the others of [`setting`]: the macro only reads it
/// back. Nothing in a function called from a cell.
pub fn set_setting(name: &'static str, value: &Variant) -> VbaResult<()> {
    let set = |book: &LiveWorkbook| {
        let value = value.default_value();
        let value = match (name, value) {
            // Excel gives back a text.
            ("statusbar", Variant::Boolean(false)) => Variant::from("FALSE"),
            ("statusbar", value) => value,
            ("cursor", value) => Variant::Long(c_lng(&value)?),
            (_, value) => Variant::Boolean(c_bool(&value)?),
        };
        book.state().settings.insert(name, value);
        Ok(())
    };
    on_book(set).unwrap_or(Ok(()))
}
