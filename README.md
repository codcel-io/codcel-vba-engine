<p align="center">
  <a href="https://codcel.io">
    <picture>
      <source media="(prefers-color-scheme: dark)" srcset="https://raw.githubusercontent.com/codcel-io/codcel-table-engine/refs/tags/release-0.1.9/assets/codcel-logo-lockup-dark.svg">
      <img src="https://raw.githubusercontent.com/codcel-io/codcel-table-engine/refs/tags/release-0.1.9/assets/codcel-logo-lockup.svg" alt="Codcel" width="320">
    </picture>
  </a>
</p>

# Codcel VBA Engine

[![License: MIT OR Apache-2.0](https://img.shields.io/badge/license-MIT%20OR%20Apache--2.0-blue.svg)](#licensing)

VBA's rules for numbers, text, dates, arrays and errors, in Rust.

## Overview

[Codcel](https://codcel.io) converts Excel workbooks, including the VBA functions their formulas call, into source code. The converted VBA calls this engine for everything whose meaning is VBA's rather than Rust's: `Round(2.5)` is 2, `32767 + 1` overflows an `Integer`, and `"1" + 2` is 3.

This is one of the open-source components of Codcel. Your generated project depends on it directly, so you can read exactly how your VBA is calculated.

This crate is the runtime only. It does not read or convert VBA source; Codcel does that. See the [VBA to Rust documentation](https://docs.codcel.io/vba-functions/).

## Capabilities

| Area | What it covers |
|---|---|
| Values | `Variant` with VBA's types: Boolean, Byte, Integer, Long, Single, Double, Currency, Date, String, Empty, Null, error values, arrays and objects |
| Operators | Arithmetic, text, comparison and logical operators, and `Like`, with VBA's type promotion and overflow |
| Built-in functions | 100 functions: text, `Format`, conversion, maths, dates, arrays and financial |
| Worksheet functions | 378 members of `WorksheetFunction`, calculated by [codcel-calculation-engine](https://github.com/codcel-io/codcel-calculation-engine) |
| Objects | `Range`, `Worksheet`, `Scripting.Dictionary` and `Collection` |
| Errors | VBA run-time errors with their numbers, as a Rust `Result` |
| Locales | Text read in the workbook's locale and returned in the caller's |

## Quick Start

```toml
[dependencies]
codcel-vba-engine = "0.2.0"
```

```rust
use codcel_vba_engine::{math, ops, Promote, Variant, VbaResult};

fn main() -> VbaResult<()> {
    // Round(2.5) rounds halves to the even digit.
    let rounded = math::round(&Variant::Double(2.5), None)?;
    assert!(matches!(rounded, Variant::Double(x) if x == 2.0));

    // 32767 + 1 doesn't fit an Integer: error 6, as in VBA.
    let sum = ops::add(&Variant::Integer(32767), &Variant::Integer(1), Promote::No);
    assert!(sum.is_err());

    // When an operand is declared Variant, it widens to a Long.
    let sum = ops::add(&Variant::Integer(32767), &Variant::Integer(1), Promote::Yes)?;
    assert!(matches!(sum, Variant::Long(32768)));
    Ok(())
}
```

Every operation returns `VbaResult<T>`; a VBA run-time error is an `Err`
carrying VBA's error number, so converted code uses `?` where VBA raises.

## Modules

- `src/variant.rs`: `Variant` with VBA's subtypes (Integer, Long, Currency,
  Date, Empty, Null, Error, arrays, Range), `TypeName`, `VarType`.
- `src/vba_string.rs`: `VbaString`, UTF-16 code units as VBA keeps them, so
  positions count units and a split emoji survives `Mid(s, i, 1)` loops.
- `src/strings.rs`: `Len Left Right Mid` (and the `Mid` statement), `InStr
  InStrRev Replace Split Join StrComp Like Trim UCase LCase Space String Chr
  ChrW Asc AscW`; `compare_arg` resolves a compare argument against the
  module's `Option Compare`.
- `src/format.rs`: `Format` (VBA's format language, not Excel's `TEXT`).
- `src/math.rs`: `Round` (half to even on `x * 10^d`), `Int`, `Fix`, `Abs`,
  `Sgn`, `Sqr`, `Exp`, `Log`, `Atn`, `Sin`, `Cos`, `Tan`, `Rnd` and
  `Randomize` (VBA's own generator).
- `src/control.rs`: what converted control flow needs: `If` conditions (Null
  is False), `For` loops (`ForLoop`: end and step evaluated once, in the
  counter's type), `Err.Raise`, `IIf`, `Is Nothing`, indexing a Variant that
  holds an array or a Range, and for procedures with an error handler the
  `Err` object (`ErrObject`) and step-at-a-time `For Each` (`Each`);
  `Shared`, a module-level or `Static` variable, and `exclusive`, which runs
  the calls of functions using them one at a time, as Excel does.
- `src/dates.rs`: `DateSerial TimeSerial Year Month Day Weekday Hour Minute
  Second Now Date Time Timer`, date literals (`#1/15/2024#`).
- `src/worksheet.rs`: `WorksheetFunction.X` / `Application.X` through the
  calculation engine; a failure raises 1004 or returns the error value.
  29 members by hand (where Excel showed engine differences, or the
  arguments need packing by hand), the rest through
  `src/worksheet_table.rs`: 378 of Excel's 387 members in all. That file is
  generated; don't edit it.
- `src/settings.rs`: the calculation's `ValueFormat` and strictness, made
  current for a converted function's call by its entry. VBA reads and writes
  text in the workbook's locale (`workbook_format`); the text it returns is in
  the caller's (`value_format`).
- `src/regional.rs`: a locale's separators, date patterns and names, as VBA
  uses them.
- `src/arrays.rs`: fixed and dynamic arrays with an element type, `ReDim
  [Preserve]`, `Erase`, `Array()`, `LBound`, `UBound`, indexing, `For Each`
  (items first index fastest, as VBA stores them).
- `src/financial.rs`: `Pmt PV FV NPer Rate IPmt PPmt NPV IRR MIRR SLN DDB SYD`.
- `src/objects.rs`: `Scripting.Dictionary` and `Collection`.
- `src/records.rs`: user-defined `Type`s.
- `src/range.rs`: Range members (`.Value .Value2 .Count .Rows.Count
  .Columns.Count .Row .Column .Cells(i, j)`, `r(i)`). A Range knows its
  position and can read its sheet (`Sheet` trait), since `.Cells` reaches
  past the range.
- `src/ops.rs`: `+ - * / \ Mod ^`, unary `-`, `&`, `Not And Or Xor Eqv Imp`
  with VBA's result types and overflow. `Promote::Yes` when either operand
  is declared Variant (overflow widens Integer → Long → Double),
  `Promote::No` for typed operands (error 6).
- `src/compare.rs`: `= <> < <= > >=`, which depend on whether each side is
  declared Variant (`Declared`), and `Option Compare Binary/Text`.
- `src/convert.rs`: `CStr CDbl CLng CInt CByte CSng CCur CBool CDate Val Str
  IsNumeric`, and `VbaType::assign` for assignment to a typed variable.
- `src/text.rs`: numbers and dates to text and back, as VBA writes and reads them.
- `src/info.rs`: `TypeName VarType IsEmpty IsNull IsError IsMissing CVErr`.
- `src/boundary.rs`: cell `Value`s in (`entry_argument` for a converted
  function's arguments), the result `Value` out (an unhandled
  VBA error shows `#VALUE!`; typed parameters are converted by Excel before
  the call, `#NUM!`/`#VALUE!` when they can't be).

## Tests

```bash
cargo test
cargo clippy --all-targets
```

The tests compare the engine with results saved by Excel. Codcel keeps a
corpus of VBA test workbooks, each built and calculated in Excel for Windows;
`tests/excel/<area>.tsv` is a snapshot of one: its cells, its names, and for
every case the formula calling a VBA function and the value Excel saved.
`tests/<area>.rs` translates that area's VBA functions as the converter does,
runs every case with the inputs read from the snapshot, and compares with
Excel's value. A case that differs for a reason outside the runtime is listed
in `KNOWN_DIFFERENCES` in `tests/common/mod.rs`, with the reason.

The snapshots are generated from the workbooks; don't edit them.

## About Codcel

[Codcel](https://codcel.io) turns Excel spreadsheets into production-ready software: real source code in Rust, Python, Java, C#, TypeScript, Go, Swift and more, with zero platform lock-in.

## Licensing

Licensed under either of

- MIT License ([LICENSE-MIT](LICENSE-MIT) or <https://opensource.org/licenses/MIT>)
- Apache License, Version 2.0 ([LICENSE-APACHE](LICENSE-APACHE) or <https://www.apache.org/licenses/LICENSE-2.0>)

at your option. There are no field-of-use restrictions and no commercial carve-outs.

### Contribution

Unless you explicitly state otherwise, any contribution intentionally submitted for
inclusion in this crate by you, as defined in the Apache-2.0 license, shall be dual
licensed as above, without any additional terms or conditions.
