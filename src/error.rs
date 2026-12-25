//! VBA runtime errors (`Err.Number`).
//!
//! Converted code returns `VbaResult<T>` and uses `?` where VBA would raise.
//! An error that leaves a worksheet function unhandled shows as `#VALUE!` in
//! the cell, which [`crate::boundary::to_value`] does.

use std::fmt;

/// A VBA runtime error: its number, description and source, as `Err.Number`,
/// `Err.Description` and `Err.Source` give them.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct VbaError {
    pub number: i32,
    pub description: String,
    /// The source `Err.Raise` was given; None for the project's name.
    pub source: Option<String>,
    /// The help file `Err.Raise` was given; None for VBA's own.
    pub help_file: Option<String>,
    /// The help topic `Err.Raise` was given; None for the number's own.
    pub help_context: Option<i32>,
}

pub type VbaResult<T> = Result<T, VbaError>;

/// `Invalid procedure call or argument`.
pub const INVALID_CALL: i32 = 5;
/// `Overflow`.
pub const OVERFLOW: i32 = 6;
/// `Subscript out of range`.
pub const SUBSCRIPT: i32 = 9;
/// `This array is fixed or temporarily locked`.
pub const ARRAY_LOCKED: i32 = 10;
/// `Division by zero`.
pub const DIVISION_BY_ZERO: i32 = 11;
/// `Type mismatch`.
pub const TYPE_MISMATCH: i32 = 13;
/// `Object variable or With block variable not set`.
pub const OUT_OF_STACK: i32 = 28;
pub const LOOP_NOT_INITIALIZED: i32 = 92;
pub const OBJECT_NOT_SET: i32 = 91;
/// `Invalid use of Null`.
pub const INVALID_USE_OF_NULL: i32 = 94;
/// `Object required`.
pub const OBJECT_REQUIRED: i32 = 424;
/// `Argument not optional`.
pub const ARGUMENT_NOT_OPTIONAL: i32 = 449;
/// Not a VBA error: the function read a formula cell whose value the
/// calculation hasn't given it yet ([`crate::boundary::FormulaCells`]). The
/// run stops, the cell is calculated, and the function runs again; error
/// handlers don't catch it.
pub const PENDING: i32 = i32::MIN;
/// Not a VBA error: the `End` statement, which stops the function past every
/// error handler ([`crate::control::end`]).
pub const ENDED: i32 = i32::MIN + 1;

impl VbaError {
    /// The error `number` with VBA's own description of it.
    pub fn new(number: i32) -> Self {
        Self { number, description: description(number).to_string(), source: None, help_file: None, help_context: None }
    }

    /// An error with the caller's description, as `Err.Raise n, , text` gives.
    pub fn with_description(number: i32, description: impl Into<String>) -> Self {
        Self { number, description: description.into(), source: None, help_file: None, help_context: None }
    }

    pub fn invalid_call() -> Self {
        Self::new(INVALID_CALL)
    }

    pub fn overflow() -> Self {
        Self::new(OVERFLOW)
    }

    pub fn subscript() -> Self {
        Self::new(SUBSCRIPT)
    }

    pub fn division_by_zero() -> Self {
        Self::new(DIVISION_BY_ZERO)
    }

    pub fn type_mismatch() -> Self {
        Self::new(TYPE_MISMATCH)
    }

    pub fn invalid_use_of_null() -> Self {
        Self::new(INVALID_USE_OF_NULL)
    }

    /// Whether this is [`PENDING`] or [`ENDED`], which `On Error` doesn't catch.
    pub fn is_pending(&self) -> bool {
        matches!(self.number, PENDING | ENDED)
    }
}

impl fmt::Display for VbaError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        write!(f, "VBA run-time error {}: {}", self.number, self.description)
    }
}

impl std::error::Error for VbaError {}

/// VBA's description of a run-time error number, as `Error(n)` gives it in
/// English Office (every number that has one of its own).
pub fn description(number: i32) -> &'static str {
    match number {
        3 => "Return without GoSub",
        5 => "Invalid procedure call or argument",
        6 => "Overflow",
        7 => "Out of memory",
        9 => "Subscript out of range",
        10 => "This array is fixed or temporarily locked",
        11 => "Division by zero",
        13 => "Type mismatch",
        14 => "Out of string space",
        16 => "Expression too complex",
        17 => "Can't perform requested operation",
        18 => "User interrupt occurred",
        20 => "Resume without error",
        28 => "Out of stack space",
        35 => "Sub or Function not defined",
        47 => "Too many DLL application clients",
        48 => "Error in loading DLL",
        49 => "Bad DLL calling convention",
        51 => "Internal error",
        52 => "Bad file name or number",
        53 => "File not found",
        54 => "Bad file mode",
        55 => "File already open",
        57 => "Device I/O error",
        58 => "File already exists",
        59 => "Bad record length",
        61 => "Disk full",
        62 => "Input past end of file",
        63 => "Bad record number",
        67 => "Too many files",
        68 => "Device unavailable",
        70 => "Permission denied",
        71 => "Disk not ready",
        74 => "Can't rename with different drive",
        75 => "Path/File access error",
        76 => "Path not found",
        91 => "Object variable or With block variable not set",
        92 => "For loop not initialized",
        93 => "Invalid pattern string",
        94 => "Invalid use of Null",
        96 => "Unable to sink events of object because the object is already firing events to the maximum number of event receivers that it supports",
        97 => "Can not call friend function on object which is not an instance of defining class",
        98 => "A property or method call cannot include a reference to a private object, either as an argument or as a return value",
        321 => "Invalid file format",
        322 => "Can't create necessary temporary file",
        325 => "Invalid format in resource file",
        380 => "Invalid property value",
        381 => "Invalid property array index",
        382 => "Set not supported at runtime",
        383 => "Set not supported (read-only property)",
        385 => "Need property array index",
        387 => "Set not permitted",
        393 => "Get not supported at runtime",
        394 => "Get not supported (write-only property)",
        422 => "Property not found",
        423 => "Property or method not found",
        424 => "Object required",
        429 => "ActiveX component can't create object",
        430 => "Class does not support Automation or does not support expected interface",
        432 => "File name or class name not found during Automation operation",
        438 => "Object doesn't support this property or method",
        440 => "Automation error",
        442 => "Connection to type library or object library for remote process has been lost. Press OK for dialog to remove reference.",
        443 => "Automation object does not have a default value",
        445 => "Object doesn't support this action",
        446 => "Object doesn't support named arguments",
        447 => "Object doesn't support current locale setting",
        448 => "Named argument not found",
        449 => "Argument not optional",
        450 => "Wrong number of arguments or invalid property assignment",
        451 => "Property let procedure not defined and property get procedure did not return an object",
        452 => "Invalid ordinal",
        453 => "Specified DLL function not found",
        454 => "Code resource not found",
        455 => "Code resource lock error",
        457 => "This key is already associated with an element of this collection",
        458 => "Variable uses an Automation type not supported in Visual Basic",
        459 => "Object or class does not support the set of events",
        460 => "Invalid clipboard format",
        461 => "Method or data member not found",
        462 => "The remote server machine does not exist or is unavailable",
        463 => "Class not registered on local machine",
        481 => "Invalid picture",
        482 => "Printer error",
        735 => "Can't save file to TEMP",
        744 => "Search text not found",
        746 => "Replacements too long",
        _ => "Application-defined or object-defined error",
    }
}
