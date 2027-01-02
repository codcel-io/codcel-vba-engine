//! What converted control flow needs: `If` conditions, `For` loops, `IIf`, `Switch`, `Choose`,
//! `Err.Raise`, and indexing a Variant that may hold an array or a Range.

use crate::arrays;
use crate::compare::{order, CompareMode, Declared};
use crate::convert::{c_bool, c_dbl, c_lng, c_str, VbaType};
use crate::error::{VbaError, VbaResult};
use crate::ops::{self, Promote};
use crate::range;
use crate::variant::{Object, Variant};
use std::cmp::Ordering;
use std::sync::atomic::{AtomicU64, Ordering as Atomic};
use std::sync::{Arc, Mutex, PoisonError};

/// The condition of `If`, `ElseIf`, `Do While`, `Case`…: Null counts as
/// False; an error value is error 13; anything else as `CBool` reads it
/// (text that is neither a number nor "True"/"False" is error 13).
pub fn condition(value: &Variant) -> VbaResult<bool> {
    let value = value.default_value();
    match value {
        Variant::Null => Ok(false),
        Variant::Error(_) | Variant::Missing => Err(VbaError::type_mismatch()),
        other => c_bool(&other),
    }
}

/// `Err.Raise number`: the error to return. 0 and numbers above 65535 are
/// error 5; negative ones (`vbObjectError + n`) are kept, as Excel does.
pub fn raise(number: &Variant) -> VbaError {
    match c_lng(number) {
        Ok(n) if n != 0 && n <= 65535 => VbaError::new(n),
        Ok(_) => VbaError::invalid_call(),
        Err(e) => e,
    }
}

/// `Err.Raise number, , description`: [`raise`] with the description given
/// (Null or Empty keeps the number's own).
pub fn raise_with(number: &Variant, description: &Variant) -> VbaError {
    let error = raise(number);
    if matches!(description, Variant::Null | Variant::Empty | Variant::Missing) {
        return error;
    }
    match c_str(description) {
        Ok(text) => VbaError::with_description(error.number, text.to_string()),
        Err(e) => e,
    }
}

/// `Err.Raise number, source, description`: [`raise_with`] with the source
/// given (left out, it is the project's name).
pub fn raise_from(number: &Variant, source: &Variant, description: &Variant) -> VbaError {
    let mut error = raise_with(number, description);
    if !matches!(source, Variant::Null | Variant::Empty | Variant::Missing) {
        match c_str(source) {
            Ok(text) => error.source = Some(text.to_string()),
            Err(e) => return e,
        }
    }
    error
}

/// `Err.Raise number, …, helpfile, helpcontext`: `error` with the help it was
/// given.
pub fn with_help(mut error: VbaError, file: &Variant, context: &Variant) -> VbaError {
    let left_out = |v: &Variant| matches!(v, Variant::Null | Variant::Empty | Variant::Missing);
    if !left_out(file) {
        match c_str(file) {
            Ok(text) => error.help_file = Some(text.to_string()),
            Err(e) => return e,
        }
    }
    if !left_out(context) {
        match c_lng(context) {
            Ok(n) => error.help_context = Some(n),
            Err(e) => return e,
        }
    }
    error
}

/// VBA's own help file, where Office puts it.
const HELP_FILE: &str = r"C:\Program Files\Common Files\Microsoft Shared\VBA\VBA7.1\1033\VbLR6.chm";

/// The help topic of an error number: 1000095, the one for errors a program
/// makes itself, when VBA has none.
fn help_topic(number: i32) -> i32 {
    if number < 0 {
        // "Automation error": `vbObjectError + n`.
        return 1_000_440;
    }
    let own = crate::error::description(number) != crate::error::description(APPLICATION_DEFINED);
    1_000_000 + if own { number } else { APPLICATION_DEFINED }
}

/// "Application-defined or object-defined error".
const APPLICATION_DEFINED: i32 = 95;

/// The error `Application.Run` gives its caller when the procedure fails,
/// whatever its number.
pub fn automation_error(error: VbaError) -> VbaError {
    // One of the runtime's own goes through as it is.
    if error.number == crate::error::PENDING || error.number == crate::error::ENDED {
        return error;
    }
    VbaError::new(440)
}

/// The `Error number` statement: the error to return, error 5 for a number
/// outside 1 to 65535.
pub fn error_statement(number: &Variant) -> VbaError {
    match c_lng(number) {
        Ok(n) if (1..=65535).contains(&n) => VbaError::new(n),
        Ok(_) => VbaError::invalid_call(),
        Err(e) => e,
    }
}

/// `Error(number)`: VBA's text for an error number; without one, the text
/// of the error in `Err` ("" when there is none).
pub fn error_text(number: Option<&Variant>) -> VbaResult<Variant> {
    let Some(number) = number.filter(|n| !matches!(n, Variant::Missing)) else {
        return Ok(err_description());
    };
    let n = c_lng(number)?;
    if n > 65535 {
        return Err(VbaError::overflow());
    }
    Ok(Variant::from(if n == 0 { "" } else { crate::error::description(n) }))
}

/// `On n GoTo a, b, …`: which label to jump to, from 1; 0 to go on with the
/// next statement (`n` is 0, or past the last label). Below 0 or above 255
/// is error 5.
pub fn on_index(value: &Variant, labels: usize) -> VbaResult<usize> {
    let n = c_lng(&value.default_value())?;
    if !(0..=255).contains(&n) {
        return Err(VbaError::invalid_call());
    }
    Ok(if n as usize <= labels { n as usize } else { 0 })
}

/// A call of a `Declare`'d function (a Windows API or other DLL function),
/// which converted code can't make: error 453, VBA's "Specified DLL function
/// not found", raised where the call is reached, so the procedure's `On
/// Error` handling runs as it would if the DLL call failed.
pub fn not_callable(name: &str, library: &str) -> VbaError {
    let description = format!("Can't call {name} in {library}: Codcel doesn't run Declare'd (DLL) functions");
    VbaError::with_description(453, description)
}

/// `Debug.Print`: the text goes nowhere, but a value that has none raises the
/// error VBA gives: 13 for an array, 91 for Nothing, 438 or 450 for an object
/// without a default value. Null and error values print.
pub fn debug_print(values: &[Variant]) -> VbaResult<()> {
    for value in values {
        match value.default_value() {
            Variant::Null | Variant::Error(_) | Variant::Missing => {}
            Variant::Object(Object::Nothing) => return Err(VbaError::new(91)),
            value => {
                crate::convert::c_str(&value)?;
            }
        }
    }
    Ok(())
}

/// The number in `Spc(n)` or `Tab(n)` of a `Debug.Print`, whatever its size.
pub fn print_position(n: &Variant) -> VbaResult<Variant> {
    c_lng(n).map(Variant::Long)
}

/// `IIf(condition, a, b)`: both `a` and `b` were evaluated already.
pub fn iif(test: &Variant, a: Variant, b: Variant) -> VbaResult<Variant> {
    Ok(if condition(test)? { a } else { b })
}

/// `Switch(test1, value1, test2, value2, …)`: the value after the first test
/// that is True, Null when none is. Every argument was evaluated already, as
/// VBA does. Tests read as [`condition`] reads them (Null is False); an odd
/// number of arguments is error 5.
pub fn switch(pairs: Vec<Variant>) -> VbaResult<Variant> {
    if !pairs.len().is_multiple_of(2) {
        return Err(VbaError::invalid_call());
    }
    let mut pairs = pairs.into_iter();
    while let (Some(test), Some(value)) = (pairs.next(), pairs.next()) {
        if condition(&test)? {
            return Ok(value);
        }
    }
    Ok(Variant::Null)
}

/// `Choose(index, choice1, choice2, …)`: the choice at `index` (from 1),
/// truncated to a whole number (Excel: `Choose(1.6, …)` is the first, not as
/// documented rounded); Null when it is below 1 or past
/// the last choice. Every choice was evaluated already. A Null index is
/// error 94; an error value or text that isn't a number is error 13.
pub fn choose(index: &Variant, choices: Vec<Variant>) -> VbaResult<Variant> {
    let at = crate::convert::number(&index.default_value(), false)?.trunc();
    if !(at >= 1.0 && at <= choices.len() as f64) {
        return Ok(Variant::Null);
    }
    Ok(choices.into_iter().nth(at as usize - 1).unwrap_or(Variant::Null))
}

/// `x Is Nothing`.
pub fn is_nothing(value: &Variant) -> Variant {
    Variant::Boolean(matches!(value, Variant::Object(Object::Nothing)))
}

/// `x Is y`: the same object. Two Ranges are the same when they hold the
/// same cells at the same place (Excel's own Range objects are new on each
/// read, so VBA is only True for the same variable's object). Error 424 when
/// either side isn't an object.
pub fn is_same(a: &Variant, b: &Variant) -> VbaResult<Variant> {
    match (a, b) {
        (Variant::Object(a), Variant::Object(b)) => Ok(Variant::Boolean(a == b)),
        _ => Err(VbaError::new(crate::error::OBJECT_REQUIRED)),
    }
}

/// The object types `TypeOf x Is …` can name.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum ObjectType {
    /// `Object`: any object but Nothing.
    Object,
    Range,
    Dictionary,
    Collection,
    Worksheet,
    Application,
    WorksheetFunction,
    ListObject,
    ListColumn,
    ListRow,
    Workbook,
}

/// `TypeOf x Is T`: False for Nothing and for anything that isn't an object.
pub fn type_of(value: &Variant, object_type: ObjectType) -> Variant {
    if let Variant::Object(Object::List(list)) = value {
        let named = match object_type {
            ObjectType::ListObject => "ListObject",
            ObjectType::ListColumn => "ListColumn",
            ObjectType::ListRow => "ListRow",
            other => return Variant::Boolean(other == ObjectType::Object),
        };
        return Variant::Boolean(list.type_name() == named);
    }
    let is = matches!(
        (value, object_type),
        (Variant::Object(Object::Range(_)), ObjectType::Range | ObjectType::Object)
            | (Variant::Object(Object::Dictionary(_)), ObjectType::Dictionary | ObjectType::Object)
            | (Variant::Object(Object::Collection(_)), ObjectType::Collection | ObjectType::Object)
            | (Variant::Object(Object::Worksheet(_)), ObjectType::Worksheet | ObjectType::Object)
            | (
                Variant::Object(
                    Object::Instance(_)
                        | Object::RegExp(_)
                        | Object::Matches(_)
                        | Object::Match(_)
                        | Object::SubMatches(_)
                        | Object::Application
                        | Object::WorksheetFunction
                        | Object::Workbook
                        | Object::List(_)
                        | Object::Name(_)
                        | Object::Net(_)
                        | Object::FileSystem
                        | Object::TextStream(_)
                        | Object::Attached(_)
                        | Object::Sort(_)
                        | Object::Shape(_)
                        | Object::Drawing(_)
                        | Object::Ribbon(_)
                ),
                ObjectType::Object
            )
            | (Variant::Object(Object::Application), ObjectType::Application)
            | (Variant::Object(Object::Workbook), ObjectType::Workbook)
            | (Variant::Object(Object::WorksheetFunction), ObjectType::WorksheetFunction)
    );
    Variant::Boolean(is)
}

/// `x(i, …)` where `x` may be an array (an element), a Range (its default
/// member `Item`, a cell), a Dictionary or a Collection (their `Item`).
/// Anything else is error 13.
pub fn index(value: &Variant, indexes: &[Variant]) -> VbaResult<Variant> {
    match value {
        Variant::Object(Object::Range(_)) => match indexes {
            [i] => range::item(value, i, None),
            [i, j] => range::item(value, i, Some(j)),
            _ => Err(VbaError::new(450)),
        },
        Variant::Object(Object::Nothing) => Err(VbaError::new(crate::error::OBJECT_NOT_SET)),
        Variant::Object(Object::Instance(instance)) => instance.default_member(indexes.to_vec()),
        Variant::Object(_) => crate::objects::call(value, "item", indexes.to_vec(), Vec::new()),
        _ => arrays::get(value, indexes),
    }
}

/// `x(i, …) = value` (`set` for `Set x(i) = object`): an array's element, or
/// a Dictionary's item. A Collection's items can't be assigned (error 438).
pub fn let_index(target: &mut Variant, indexes: &[Variant], value: &Variant, set: bool) -> VbaResult<()> {
    match target {
        Variant::Object(Object::Instance(instance)) => instance.assign_default(indexes.to_vec(), value, set),
        Variant::Object(_) => crate::objects::let_member(target, "item", indexes.to_vec(), value, set),
        _ if set => arrays::set_object(target, indexes, value),
        _ => arrays::set(target, indexes, value),
    }
}

/// `x(i)(j)`: the indexes of each level, the outer one first.
pub fn index_path(value: &Variant, path: &[Vec<Variant>]) -> VbaResult<Variant> {
    let [first, rest @ ..] = path else { return Ok(value.clone()) };
    if let (Variant::Array(_), [_, ..]) = (value, rest) {
        return index_path(arrays::element(value, first)?, rest);
    }
    let item = index(value, first)?;
    if rest.is_empty() { Ok(item) } else { index_path(&item, rest) }
}

/// Writes `x(i)(j) = value` when only arrays lead there. At an object it stops, and gives it with the level it
/// is at: its members may run VBA, which mustn't happen while a [`Shared`] is locked.
fn let_in_arrays(target: &mut Variant, path: &[Vec<Variant>], value: &Variant, set: bool) -> VbaResult<Option<(Variant, usize)>> {
    match (&*target, path) {
        (Variant::Object(_), _) => Ok(Some((target.clone(), 0))),
        (_, [first, rest @ ..]) if !rest.is_empty() => {
            let found = let_in_arrays(arrays::element_mut(target, first)?, rest, value, set)?;
            Ok(found.map(|(object, level)| (object, level + 1)))
        }
        (_, [last]) => let_index(target, last, value, set).map(|()| None),
        _ => Err(VbaError::type_mismatch()),
    }
}

/// `x(i)(j) = value`: an array in an array is changed where it is. What an object gives (a `Collection`'s array)
/// is a copy, as in VBA.
pub fn let_path(target: &mut Variant, path: &[Vec<Variant>], value: &Variant, set: bool) -> VbaResult<()> {
    match let_in_arrays(target, path, value, set)? {
        Some((object, level)) => let_in_object(object, &path[level..], value, set),
        None => Ok(()),
    }
}

fn let_in_object(mut object: Variant, path: &[Vec<Variant>], value: &Variant, set: bool) -> VbaResult<()> {
    match path {
        [last] => let_index(&mut object, last, value, set),
        [first, rest @ ..] => let_path(&mut index(&object, first)?, rest, value, set),
        [] => Err(VbaError::type_mismatch()),
    }
}

/// After a call that took `x(i)(j)` `ByRef`: its new value put back when only arrays lead there.
pub fn put_back_path(target: &mut Variant, path: &[Vec<Variant>], value: &Variant) -> VbaResult<()> {
    let set = matches!(value, Variant::Object(_));
    let_in_arrays(target, path, value, set).map(|_| ())
}

/// VBA's `Err` object: set when a handler catches an error, cleared by
/// `Resume`, `On Error`, `Err.Clear` and by leaving a procedure from its
/// handler. There is one for the whole call of a worksheet function
/// ([`err_set`] and the functions after it), so a helper called from a
/// handler sees the error being handled.
#[derive(Debug, Clone, Default, PartialEq)]
pub struct ErrObject {
    number: i32,
    description: String,
    source: Option<String>,
    help_file: String,
    help_context: i32,
    /// `Erl`: the last line number passed before the error.
    line: i32,
}

impl ErrObject {
    /// The handler caught `error`.
    pub fn set(&mut self, error: &VbaError) {
        self.number = error.number;
        self.description = error.description.clone();
        self.source = Some(error.source.clone().unwrap_or_default()).filter(|s| !s.is_empty());
        self.help_file = error.help_file.clone().unwrap_or_else(|| HELP_FILE.to_string());
        self.help_context = error.help_context.unwrap_or_else(|| help_topic(error.number));
        self.line = 0;
    }

    /// `Err.Clear`.
    pub fn clear(&mut self) {
        *self = ErrObject::default();
    }

    /// `Err.Number`, a Long: 0 when there is no error.
    pub fn number(&self) -> Variant {
        Variant::Long(self.number)
    }

    /// `Err.Description`.
    pub fn description(&self) -> Variant {
        Variant::from(self.description.as_str())
    }

    /// `Err.Source`: `project`, the VBA project's name, for an error raised
    /// without one; "" when there is no error.
    pub fn source(&self, project: &str) -> Variant {
        match &self.source {
            Some(source) => Variant::from(source.as_str()),
            None if self.number == 0 => Variant::from(""),
            None => Variant::from(project),
        }
    }
}

/// An `On Error` handler caught `error`; `line` is the last line number the
/// procedure passed (0 for none), for `Erl`.
pub fn err_set(error: &VbaError, line: i32) {
    crate::settings::err(|e| {
        e.set(error);
        e.line = line;
    });
}

/// `Err.Clear`, and what clears it by itself (`Resume`, `On Error …`).
pub fn err_clear() {
    crate::settings::err(ErrObject::clear);
}

/// `Err.Number` (and `Err` on its own).
pub fn err_number() -> Variant {
    crate::settings::err(|e| e.number())
}

/// `Err.Description`.
pub fn err_description() -> Variant {
    crate::settings::err(|e| e.description())
}

/// `Err.Source`; `project` is the VBA project's name.
pub fn err_source(project: &str) -> Variant {
    crate::settings::err(|e| e.source(project))
}

/// `Err.HelpFile`: "" when there is no error.
pub fn err_help_file() -> Variant {
    crate::settings::err(|e| Variant::from(e.help_file.as_str()))
}

/// `Err.HelpContext`, a Long.
pub fn err_help_context() -> Variant {
    crate::settings::err(|e| Variant::Long(e.help_context))
}

/// `Erl`, a Long.
pub fn erl() -> Variant {
    crate::settings::err(|e| Variant::Long(e.line))
}

/// `Err.Number = n`, `Err.Description = text`, `Err.Source = text`.
pub fn err_assign(member: &str, value: &Variant) -> VbaResult<()> {
    match member {
        "number" => {
            let n = c_lng(value)?;
            crate::settings::err(|e| e.number = n);
        }
        "description" => {
            let text = c_str(value)?.to_string();
            crate::settings::err(|e| e.description = text);
        }
        "source" => {
            let text = c_str(value)?.to_string();
            crate::settings::err(|e| e.source = Some(text));
        }
        "helpfile" => {
            let text = c_str(value)?.to_string();
            crate::settings::err(|e| e.help_file = text);
        }
        "helpcontext" => {
            let n = c_lng(value)?;
            crate::settings::err(|e| e.help_context = n);
        }
        _ => return Err(VbaError::new(438)),
    }
    Ok(())
}

/// Run-time error 20, `Resume` outside an error handler.
pub fn resume_without_error() -> VbaError {
    VbaError::new(20)
}

/// A module-level or `Static` variable: one value for the whole program, as
/// VBA keeps one for the Excel session, shared by every call. Converted code
/// declares one `static` per variable; it starts as `initial()` on first use.
/// Its lock covers one read or write; [`exclusive`] covers a whole call.
pub struct Shared {
    initial: fn() -> Variant,
    /// Made on first use: in an `Arc`, for [`crate::journal`] to put it back.
    value: std::sync::OnceLock<Arc<Mutex<Variant>>>,
    /// How many times [`end`] had run when the value was last used; None for
    /// an object's field, which `End` leaves alone.
    ends: Option<AtomicU64>,
}

/// How many times [`end`] has run.
static ENDS: AtomicU64 = AtomicU64::new(0);

/// The `End` statement: stops the function, whose cell shows `#VALUE!`, past
/// every error handler. Every module-level and `Static` variable is as at the
/// start when next used.
pub fn end() -> VbaError {
    ENDS.fetch_add(1, Atomic::SeqCst);
    VbaError::new(crate::error::ENDED)
}

impl Shared {
    pub const fn new(initial: fn() -> Variant) -> Shared {
        Shared { initial, value: std::sync::OnceLock::new(), ends: Some(AtomicU64::new(0)) }
    }

    /// A field of an object.
    pub(crate) const fn field(initial: fn() -> Variant) -> Shared {
        Shared { initial, value: std::sync::OnceLock::new(), ends: None }
    }

    fn cell(&self) -> &Arc<Mutex<Variant>> {
        let cell = self.value.get_or_init(|| Arc::new(Mutex::new((self.initial)())));
        if let Some(seen) = &self.ends {
            let ends = ENDS.load(Atomic::SeqCst);
            if seen.swap(ends, Atomic::SeqCst) != ends {
                let old = std::mem::replace(&mut *cell.lock().unwrap_or_else(PoisonError::into_inner), (self.initial)());
                drop(old);
            }
        }
        cell
    }

    /// The value, leaving none; None when it was never used.
    pub(crate) fn take(&mut self) -> Option<Variant> {
        let value = Arc::into_inner(self.value.take()?)?;
        Some(value.into_inner().unwrap_or_else(PoisonError::into_inner))
    }

    /// The value (a copy).
    pub fn get(&self) -> Variant {
        self.read(Variant::clone)
    }

    /// `x = value`.
    pub fn set(&self, value: Variant) {
        // The old value is dropped once the lock is released.
        drop(self.write(|v| std::mem::replace(v, value)));
    }

    /// Reads part of the value (`a(i)`) without copying all of it.
    pub fn read<T>(&self, f: impl FnOnce(&Variant) -> T) -> T {
        f(&self.cell().lock().unwrap_or_else(PoisonError::into_inner))
    }

    /// Changes the value in place (`a(i) = x`, `ReDim`, `Erase`).
    pub fn write<T>(&self, f: impl FnOnce(&mut Variant) -> T) -> T {
        let cell = self.cell();
        let mut value = cell.lock().unwrap_or_else(PoisonError::into_inner);
        crate::journal::changing(cell, &value);
        f(&mut value)
    }

    /// The object the variable holds, None for any other value. Its members
    /// are called with the variable unlocked: a class module's may use it.
    fn object(&self) -> Option<Variant> {
        self.read(|v| matches!(v, Variant::Object(_)).then(|| v.clone()))
    }

    /// `x(i, …)`: [`index`].
    pub fn index(&self, indexes: &[Variant]) -> VbaResult<Variant> {
        match self.object() {
            Some(object) => index(&object, indexes),
            None => {
                let indexes = settled(indexes)?;
                self.read(|v| index(v, &indexes))
            }
        }
    }

    /// `x(i, …) = value`: [`let_index`].
    pub fn let_index(&self, indexes: &[Variant], value: &Variant, set: bool) -> VbaResult<()> {
        if let Some(mut object) = self.object() {
            return let_index(&mut object, indexes, value, set);
        }
        let indexes = settled(indexes)?;
        if set {
            return self.write(|v| let_index(v, &indexes, value, true));
        }
        let value = settled(std::slice::from_ref(value))?;
        self.write(|v| let_index(v, &indexes, &value[0], false))
    }

    /// `x(i)(j) = value`: [`let_path`].
    pub fn let_path(&self, path: &[Vec<Variant>], value: &Variant, set: bool) -> VbaResult<()> {
        if let Some(object) = self.object() {
            return let_in_object(object, path, value, set);
        }
        let path = path.iter().map(|indexes| Ok(settled(indexes)?.into_owned())).collect::<VbaResult<Vec<_>>>()?;
        let settled = if set { value.clone() } else { settled(std::slice::from_ref(value))?[0].clone() };
        match self.write(|v| let_in_arrays(v, &path, &settled, set))? {
            Some((object, level)) => let_in_object(object, &path[level..], value, set),
            None => Ok(()),
        }
    }
}

/// `values` with the class modules' objects among them read: their default
/// members run VBA, which mustn't happen while a [`Shared`] is locked.
fn settled(values: &[Variant]) -> VbaResult<std::borrow::Cow<'_, [Variant]>> {
    let is_instance = |v: &Variant| matches!(v, Variant::Object(Object::Instance(_)));
    if !values.iter().any(is_instance) {
        return Ok(values.into());
    }
    let value = |v: &Variant| match v {
        Variant::Object(Object::Instance(instance)) => instance.default_value(),
        v => Ok(v.clone()),
    };
    values.iter().map(value).collect::<VbaResult<Vec<_>>>().map(Into::into)
}

/// Runs `f`, a call of a converted function that uses [`Shared`] variables,
/// while no other thread runs one. Excel runs VBA one call at a time, so VBA
/// expects nothing else to change its variables during a call (`If Not loaded
/// Then Load`, then reading what `Load` filled). A call inside `f` on the same
/// thread runs as part of it. A call that has to run again, for a formula cell
/// it read, leaves the variables as it found them ([`crate::journal`]).
pub fn exclusive<T>(f: impl FnOnce() -> T) -> T {
    static RUNNING: std::sync::Mutex<()> = std::sync::Mutex::new(());
    thread_local! {
        static HELD: std::cell::Cell<bool> = const { std::cell::Cell::new(false) };
    }
    /// Clears `HELD` when the call ends, by a panic too.
    struct Release;
    impl Drop for Release {
        fn drop(&mut self) {
            HELD.with(|held| held.set(false));
        }
    }
    if HELD.with(|held| held.get()) {
        // A function called from a formula cell that a macro reads.
        return crate::journal::run(f);
    }
    let _running = RUNNING.lock().unwrap_or_else(PoisonError::into_inner);
    HELD.with(|held| held.set(true));
    let _release = Release;
    crate::journal::run(f)
}

/// Runs a macro: its module-level and `Static` variables start as at the start
/// of the session, and nothing is left of them for the next. `End` only stops it.
pub fn run_macro(f: impl FnOnce() -> VbaResult<Variant>) -> VbaResult<()> {
    exclusive(|| {
        ENDS.fetch_add(1, Atomic::SeqCst);
        let result = run_unshared_macro(f);
        ENDS.fetch_add(1, Atomic::SeqCst);
        result
    })
}

/// Runs a macro that has no module-level or `Static` variables in reach, and no `End`: others can run
/// at the same time.
pub fn run_unshared_macro(f: impl FnOnce() -> VbaResult<Variant>) -> VbaResult<()> {
    // From here, so that waiting for another macro to end doesn't count.
    crate::live::start_clock();
    match f() {
        Err(e) if e.number != crate::error::ENDED => Err(e),
        _ => Ok(()),
    }
}

/// Run-time error 3, `Return` without a `GoSub`.
pub fn return_without_gosub() -> VbaError {
    VbaError::new(3)
}

/// The items a `For Each` loop has still to visit, for code that runs the
/// loop a step at a time (a procedure with an error handler).
#[derive(Debug, Clone, Default)]
pub struct Each(Option<arrays::Items>);

impl Each {
    pub fn new(items: impl Into<arrays::Items>) -> Each {
        Each(Some(items.into()))
    }

    /// `Next`: error 92 when `For Each` itself failed and `On Error Resume
    /// Next` ran the body all the same.
    pub fn again(&self) -> VbaResult<()> {
        match self.0 {
            Some(_) => Ok(()),
            None => Err(VbaError::new(crate::error::LOOP_NOT_INITIALIZED)),
        }
    }

    /// The next item; None when the loop is done.
    #[allow(clippy::should_implement_trait)]
    pub fn next(&mut self) -> Option<Variant> {
        self.0.as_mut()?.next()
    }
}

/// A running `For counter = start To end [Step step]` loop. The end and step
/// are evaluated once, converted to the counter's declared type.
#[derive(Debug, Clone, PartialEq)]
pub struct ForLoop {
    counter_type: VbaType,
    start: Variant,
    end: Variant,
    step: Variant,
    descending: bool,
}

/// A loop not started yet, for code that declares it before it runs. When
/// `For` itself fails, `On Error Resume Next` runs the body once with it:
/// `Next` adds 1 to the counter and finds it past the end, 0.
impl Default for ForLoop {
    fn default() -> Self {
        ForLoop {
            counter_type: VbaType::Variant,
            start: Variant::Empty,
            end: Variant::Integer(0),
            step: Variant::Integer(1),
            descending: false,
        }
    }
}

impl ForLoop {
    /// The loop; [`ForLoop::first`] is the counter's first value.
    pub fn start(counter_type: VbaType, start: &Variant, end: &Variant, step: Option<&Variant>) -> VbaResult<ForLoop> {
        let start = counter_type.assign(start)?;
        let end = counter_type.assign(end)?;
        let step = counter_type.assign(step.unwrap_or(&Variant::Integer(1)))?;
        let descending = c_dbl(&step)? < 0.0;
        Ok(ForLoop { counter_type, start, end, step, descending })
    }

    /// The counter's first value: the start, converted to its type.
    pub fn first(&self) -> Variant {
        self.start.clone()
    }

    /// Whether the body runs for this value of the counter.
    pub fn more(&self, counter: &Variant) -> VbaResult<bool> {
        let ordering = order(counter, Declared::Typed, &self.end, Declared::Typed, CompareMode::Binary)?;
        Ok(match ordering {
            None => false,
            Some(Ordering::Equal) => true,
            Some(Ordering::Less) => !self.descending,
            Some(Ordering::Greater) => self.descending,
        })
    }

    /// The counter's next value: overflow is error 6 for a typed counter, a
    /// Variant counter widens.
    pub fn next(&self, counter: &Variant) -> VbaResult<Variant> {
        let promote = if self.counter_type == VbaType::Variant { Promote::Yes } else { Promote::No };
        self.counter_type.assign(&ops::add(counter, &self.step, promote)?)
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn raised_errors_keep_their_description() {
        let e = raise_with(&Variant::Long(10014), &"ISO 8601 conversion error".into());
        assert_eq!((e.number, e.description.as_str()), (10014, "ISO 8601 conversion error"));
        assert_eq!(raise_with(&Variant::Long(5), &Variant::Missing), VbaError::invalid_call());
    }

    #[test]
    fn declared_calls_are_error_453() {
        let e = not_callable("GetTimeZoneInformation", "kernel32");
        assert_eq!(e.number, 453);
        assert!(e.description.contains("GetTimeZoneInformation in kernel32"), "{}", e.description);
    }

    fn run(t: VbaType, a: f64, b: f64, s: f64) -> VbaResult<(usize, Variant)> {
        let lp = ForLoop::start(t, &Variant::Double(a), &Variant::Double(b), Some(&Variant::Double(s)))?;
        let mut i = lp.first();
        let mut n = 0;
        while lp.more(&i)? {
            n += 1;
            i = lp.next(&i)?;
        }
        Ok((n, i))
    }

    #[test]
    fn for_loops_count_and_end_one_step_past() {
        assert_eq!(run(VbaType::Long, 1.0, 3.0, 1.0), Ok((3, Variant::Long(4))));
        assert_eq!(run(VbaType::Long, 3.0, 1.0, -1.0), Ok((3, Variant::Long(0))));
        assert_eq!(run(VbaType::Long, 3.0, 1.0, 1.0), Ok((0, Variant::Long(3))));
        assert_eq!(run(VbaType::Double, 0.0, 1.0, 0.5), Ok((3, Variant::Double(1.5))));
        assert_eq!(run(VbaType::Integer, 32766.0, 32767.0, 1.0), Err(VbaError::overflow()));
    }

    #[test]
    fn shared_values_start_initial_and_keep_changes() {
        static COUNT: Shared = Shared::new(|| Variant::Long(0));
        assert_eq!(COUNT.get(), Variant::Long(0));
        COUNT.set(Variant::Long(5));
        assert_eq!(COUNT.read(|v| v.clone()), Variant::Long(5));
    }

    #[test]
    fn exclusive_calls_do_not_interleave() {
        static COUNT: Shared = Shared::new(|| Variant::Long(0));
        std::thread::scope(|scope| {
            for _ in 0..8 {
                scope.spawn(|| {
                    for _ in 0..500 {
                        exclusive(|| {
                            let Variant::Long(n) = COUNT.get() else { return };
                            std::thread::yield_now();
                            COUNT.set(Variant::Long(n + 1));
                        });
                    }
                });
            }
        });
        assert_eq!(COUNT.get(), Variant::Long(4000));
    }

    #[test]
    fn exclusive_calls_nest_and_survive_a_panic() {
        assert_eq!(exclusive(|| exclusive(|| 1) + exclusive(|| 2)), 3);
        let panicked = std::panic::catch_unwind(|| exclusive(|| std::panic::resume_unwind(Box::new(()))));
        assert!(panicked.is_err());
        assert_eq!(exclusive(|| 4), 4);
        // Released for other threads too.
        assert_eq!(std::thread::spawn(|| exclusive(|| 5)).join().ok(), Some(5));
    }

    #[test]
    fn conditions() {
        assert_eq!(condition(&Variant::Null), Ok(false));
        assert_eq!(condition(&Variant::Empty), Ok(false));
        assert_eq!(condition(&Variant::from("true")), Ok(true));
        assert_eq!(condition(&Variant::from("x")), Err(VbaError::type_mismatch()));
    }

    #[test]
    fn switch_and_choose() {
        let t = |b| Variant::Boolean(b);
        assert_eq!(switch(vec![t(false), 1.into(), t(true), 2.into()]), Ok(Variant::from(2)));
        assert_eq!(switch(vec![t(false), 1.into()]), Ok(Variant::Null));
        assert_eq!(switch(vec![Variant::Null, 1.into(), t(true), 2.into()]), Ok(Variant::from(2)));
        assert_eq!(switch(vec![t(true)]), Err(VbaError::invalid_call()));
        assert_eq!(switch(Vec::new()), Ok(Variant::Null));
        let abc = || vec![Variant::from("a"), Variant::from("b"), Variant::from("c")];
        assert_eq!(choose(&Variant::Double(2.0), abc()), Ok(Variant::from("b")));
        assert_eq!(choose(&Variant::Double(2.5), abc()), Ok(Variant::from("b")));
        assert_eq!(choose(&Variant::Double(1.6), abc()), Ok(Variant::from("a")));
        assert_eq!(choose(&Variant::Double(3.5), abc()), Ok(Variant::from("c")));
        assert_eq!(choose(&Variant::Double(0.6), abc()), Ok(Variant::Null));
        assert_eq!(choose(&Variant::Double(4.0), abc()), Ok(Variant::Null));
        assert_eq!(choose(&Variant::Null, abc()), Err(VbaError::invalid_use_of_null()));
        assert_eq!(choose(&Variant::Error(2042), abc()), Err(VbaError::type_mismatch()));
    }
}
