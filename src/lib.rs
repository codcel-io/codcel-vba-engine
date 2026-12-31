//! The VBA runtime for worksheet functions Codcel converts from VBA to Rust.
//!
//! Converted code holds VBA values as [`Variant`]s and calls this crate for
//! everything whose meaning is VBA's rather than Rust's: operators with
//! VBA's type promotion and overflow ([`ops`]), comparisons ([`compare`]),
//! conversions ([`convert`]), the information functions ([`info`]). Every
//! operation returns [`VbaResult`]; a VBA run-time error is an `Err` with
//! VBA's error number. [`boundary`] turns the cell values a formula passes
//! into Variants and the function's result back into the engine's `Value`.
//!
//! The expected behaviour comes from Excel itself: `tests/` run translations
//! of the functions in a corpus of VBA test workbooks and compare each case
//! with the value Excel saved, kept in `tests/excel/`.

mod ansi;
pub mod arrays;
pub mod boundary;
pub mod cells;
pub mod class;
mod collate;
pub mod compare;
pub mod control;
pub mod convert;
pub mod dates;
pub mod decimal;
mod entry;
pub mod error;
mod extended;
pub mod facts;
pub mod financial;
pub mod format;
pub mod info;
mod journal;
pub mod live;
pub mod math;
pub mod messages;
pub mod net;
pub mod objects;
pub mod ops;
pub mod paths;
pub mod range;
pub mod records;
pub mod regexp;
pub mod regional;
pub mod search;
pub mod settings;
pub mod strings;
pub mod tables;
pub mod text;
pub mod variant;
pub mod vba_string;
pub mod worksheet;
mod worksheet_arrays;
mod worksheet_passed;
pub mod worksheet_table;

pub use compare::{CompareMode, Comparison, Declared};
pub use convert::VbaType;
pub use error::{VbaError, VbaResult};
pub use ops::Promote;
pub use settings::{Settings, Workbook};
pub use variant::{Array, Currency, LeftOut, Object, Range, RangeUnit, Sheet, Variant, Worksheet};
pub use vba_string::VbaString;
