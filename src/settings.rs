//! The settings of the calculation a converted function runs in: the
//! `ValueFormat` (separators, timezone, rounding flags) and Codcel's
//! `strict_type_conversion`. The generated entry function makes them current
//! for its call with [`enter`]; the runtime reads them with [`current`]
//! (`Now` reads the clock of the format's timezone, worksheet functions get
//! the format), and the [`Workbook`]: the calling cell and the sheets the
//! function may read. Outside a call (unit tests) the defaults apply.
//!
//! Two locales can be in play. VBA reads and writes numbers and dates in text
//! with the **workbook's** (`workbook_format`), as on the PC the workbook was
//! written on, so a result never depends on who asks for it. The text the
//! function returns is in the **caller's** (`value_format`): see
//! [`crate::vba_string`].

use crate::control::ErrObject;
use crate::regional::Locales;
use crate::variant::Sheet;
use codcel_calculation_engine::value_format::ValueFormat;
use std::cell::{OnceCell, RefCell};
use std::rc::Rc;
use std::sync::Arc;

#[derive(Debug, Clone, Default)]
pub struct Settings {
    /// The caller's format: the text a function returns follows it.
    pub value_format: ValueFormat,
    /// The format the project was generated with, which the VBA itself reads
    /// and writes text in. None: the same as `value_format`.
    pub workbook_format: Option<ValueFormat>,
    pub strict_type_conversion: bool,
    /// The cell calling the function and the sheets it may read, for
    /// `Application.Caller`, `ActiveSheet` and `Worksheets("…")`.
    pub workbook: Workbook,
}

/// What a converted function sees of the workbook: the cell whose formula
/// calls it (its sheet, row and column) and the other sheets it names, in
/// the workbook's order when it may name them by number.
#[derive(Clone, Default)]
pub struct Workbook {
    /// The workbook's file name: `Rates.xlsm`.
    pub name: String,
    pub caller: Option<(Arc<dyn Sheet>, u32, u32)>,
    /// The name of the button that runs the macro, which is then `Application.Caller`.
    pub clicked: Option<String>,
    /// The active sheet, for a macro, which no cell calls.
    pub active: Option<Arc<dyn Sheet>>,
    pub sheets: Vec<Arc<dyn Sheet>>,
    /// Named ranges (`Range("Rates")`): (name, sheet, address). A name local
    /// to one sheet is written `Sheet!Name`, as Excel shows it.
    pub names: Vec<(String, String, String)>,
    pub facts: Arc<crate::facts::Facts>,
    /// For each sheet, one named `Evaluate: ` and its name, with the values
    /// of the formulas given to `Evaluate` ([`crate::facts::Facts::formulas`]).
    pub evaluated: Vec<Arc<dyn Sheet>>,
}

impl std::fmt::Debug for Workbook {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        let caller = self.caller.as_ref().map(|(sheet, row, column)| (sheet.name().to_string(), *row, *column));
        let sheets: Vec<&str> = self.sheets.iter().map(|s| s.name()).collect();
        let names: Vec<&str> = self.names.iter().map(|(name, _, _)| name.as_str()).collect();
        f.debug_struct("Workbook").field("caller", &caller).field("sheets", &sheets).field("names", &names).finish()
    }
}

impl Settings {
    /// The format the VBA reads and writes text in: the workbook's locale,
    /// with the calculation's own flags (rounding, timezone).
    pub fn vba_format(&self) -> ValueFormat {
        match &self.workbook_format {
            Some(format) => format.clone().with_calculation_flags_from(&self.value_format),
            None => self.value_format.clone(),
        }
    }
}

/// The settings of a call, and what is worked out from them once.
struct Call {
    settings: Settings,
    vba_format: OnceCell<ValueFormat>,
    locales: OnceCell<Rc<Locales>>,
    /// VBA's `Err`: one for the whole call, whichever procedure uses it.
    err: RefCell<ErrObject>,
}

impl Call {
    fn new(settings: Settings) -> Rc<Call> {
        Rc::new(Call { settings, vba_format: OnceCell::new(), locales: OnceCell::new(), err: RefCell::default() })
    }
}

thread_local! {
    static CURRENT: RefCell<Vec<Rc<Call>>> = const { RefCell::new(Vec::new()) };
    static OUTSIDE: Rc<Call> = Call::new(Settings::default());
}

fn call() -> Rc<Call> {
    CURRENT.with(|stack| stack.borrow().last().cloned()).unwrap_or_else(|| OUTSIDE.with(Rc::clone))
}

/// Runs `f` with `settings` current (calls nest: the innermost wins).
pub fn enter<T>(settings: &Settings, f: impl FnOnce() -> T) -> T {
    CURRENT.with(|stack| stack.borrow_mut().push(Call::new(settings.clone())));
    let result = f();
    CURRENT.with(|stack| stack.borrow_mut().pop());
    result
}

/// `f` of the current settings, or of the defaults outside a call.
pub fn current<T>(f: impl FnOnce(&Settings) -> T) -> T {
    f(&call().settings)
}

/// `f` of the current [`Settings::vba_format`] and strict type conversion,
/// for a worksheet function called from VBA.
pub(crate) fn current_vba_format<T>(f: impl FnOnce(&ValueFormat, bool) -> T) -> T {
    let call = call();
    f(call.vba_format.get_or_init(|| call.settings.vba_format()), call.settings.strict_type_conversion)
}

/// `f` of the current call's `Err` object.
pub(crate) fn err<T>(f: impl FnOnce(&mut ErrObject) -> T) -> T {
    f(&mut call().err.borrow_mut())
}

/// The current call's regional settings.
pub(crate) fn locales() -> Rc<Locales> {
    let call = call();
    call.locales.get_or_init(|| Rc::new(Locales::of(&call.settings))).clone()
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn enter_makes_settings_current_for_the_call_only() {
        let settings = Settings { strict_type_conversion: true, ..Settings::default() };
        assert!(enter(&settings, || current(|s| s.strict_type_conversion)));
        assert!(!current(|s| s.strict_type_conversion));
    }
}
