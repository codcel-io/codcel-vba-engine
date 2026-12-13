//! VBA runtime errors (`Err.Number`).
//!
//! Converted code returns `VbaResult<T>` and uses `?` where VBA would raise.
//! An error that leaves a worksheet function unhandled shows as `#VALUE!` in
//! the cell, which [`crate::boundary::to_value`] does.

use std::fmt;

/// A VBA runtime error: its number and description, as `Err.Number` and
/// `Err.Description` give them.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct VbaError {
    pub number: i32,
    pub description: String,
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

impl VbaError {
    /// The error `number` with VBA's own description of it.
    pub fn new(number: i32) -> Self {
        Self { number, description: description(number).to_string() }
    }

    /// An error with the caller's description, as `Err.Raise n, , text` gives.
    pub fn with_description(number: i32, description: impl Into<String>) -> Self {
        Self { number, description: description.into() }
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

    /// Whether this is [`PENDING`], which `On Error` doesn't catch.
    pub fn is_pending(&self) -> bool {
        self.number == PENDING
    }
}

impl fmt::Display for VbaError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        write!(f, "VBA run-time error {}: {}", self.number, self.description)
    }
}

impl std::error::Error for VbaError {}

/// VBA's description of a run-time error number.
pub fn description(number: i32) -> &'static str {
    match number {
        3 => "Return without GoSub",
        INVALID_CALL => "Invalid procedure call or argument",
        OVERFLOW => "Overflow",
        7 => "Out of memory",
        SUBSCRIPT => "Subscript out of range",
        ARRAY_LOCKED => "This array is fixed or temporarily locked",
        DIVISION_BY_ZERO => "Division by zero",
        TYPE_MISMATCH => "Type mismatch",
        14 => "Out of string space",
        16 => "Expression too complex",
        17 => "Can't perform requested operation",
        18 => "User interrupt occurred",
        20 => "Resume without error",
        28 => "Out of stack space",
        35 => "Sub or Function not defined",
        OBJECT_NOT_SET => "Object variable or With block variable not set",
        92 => "For loop not initialized",
        93 => "Invalid pattern string",
        INVALID_USE_OF_NULL => "Invalid use of Null",
        OBJECT_REQUIRED => "Object required",
        438 => "Object doesn't support this property or method",
        448 => "Named argument not found",
        ARGUMENT_NOT_OPTIONAL => "Argument not optional",
        450 => "Wrong number of arguments or invalid property assignment",
        451 => "Property let procedure not defined and property get procedure did not return an object",
        457 => "This key is already associated with an element of this collection",
        _ => "Application-defined or object-defined error",
    }
}
