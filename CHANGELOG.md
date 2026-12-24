<!--
SPDX-FileCopyrightText: Copyright (c) 2026 Codcel
SPDX-License-Identifier: MIT OR Apache-2.0
-->

# Changelog

## 0.2.2 (unreleased)

Code converted by this version of Codcel needs this version of the engine.

### Added

- Class modules: objects with fields, methods, properties, default members and
  `Class_Initialize`, called directly or found at run time (`class`).
- `VBScript.RegExp`, `MatchCollection`, `Match` and `SubMatches`, following
  VBScript's own rules, on UTF-16 text, with no new dependency (`regexp`). A
  search stops after 50 million steps with error 28.
- `LongLong` and `LongPtr`, with their promotion and overflow.
- 21 built-in functions: `IsDate`, `DateValue`, `TimeValue`, `MonthName`,
  `WeekdayName`, `StrReverse`, `StrConv`, `Filter`, `RGB`, `QBColor`,
  `Partition`, `CLngLng`, `CLngPtr`, `Error` and the byte functions (`LenB`, …).
- Ranges: `Rows(i)`, `Columns(i)`, `EntireRow`, `EntireColumn`,
  `CurrentRegion`, `Areas`, `Intersect`, `Union` and `UsedRange`; sheets:
  `Worksheets.Count`, `Index` and `For Each`.
- `Err.Source`, and one `Err` for the whole call, as in VBA.
- `FormulaCells::run`: a call that has to run again, for a formula cell it
  read, leaves module-level and `Static` variables, and the objects in them, as
  it found them.
- `Shared::index` and `Shared::let_index`.

- `LeftOut` and `boundary::with_left_out`: the hidden rows and totals of a sheet.

### Fixed

- `WorksheetFunction.Subtotal` and `Aggregate` leave out hidden rows and cells
  that are totals themselves, as in Excel, when the Range's sheet knows them.
- `WorksheetFunction.Match`, `VLookup`, `HLookup` and `Lookup` without an exact match give
  Excel's result in a range that is not sorted, also in a whole column or row
  (`Range("B:B")`).
- `WorksheetFunction.SumIfs`, `CountIfs` and `AverageIfs` fail for ranges of
  different sizes, as in Excel.
- `For Each` over Nothing is error 424, and an empty Collection's items are
  error 5, as in VBA.
- A module-level object's default member can use the variable it is in; it used
  to wait for itself.
- Sheet names and workbook names ignore case for accented letters too.
- Text in other locales, checked against Excel in seven: `CDate` reads month
  names in the locale's language only, a comma between a date's parts in every
  locale, and `05/01/2024` as month first where dates start with the year;
  `CDbl` ignores thousands separators after the decimal one; currency has a
  plain space, not a no-break one. `FormatCurrency` has a dot between
  thousands in Austria, which is also read in numbers.
- `Asc` and `Chr` use the nearest character Windows-1252 has.

## 0.2.1 - 2026-12-21

Requires `codcel-calculation-engine` 0.2.1.

### Changed

- Dependencies updated.

## 0.2.0 - 2026-12-13

First public release: VBA's runtime semantics for the VBA functions Codcel
converts to Rust.

### Added

- `Variant` with VBA's subtypes: Boolean, Byte, Integer, Long, Single, Double,
  Currency, Date, String, Empty, Null, error values, arrays and objects.
- Arithmetic, text, comparison and logical operators, and `Like`, with VBA's
  type promotion and overflow.
- 100 VBA built-in functions: text, `Format`, conversion, maths, dates, arrays
  and financial.
- 378 members of `WorksheetFunction`, calculated by codcel-calculation-engine.
- `Range`, `Worksheet`, `Scripting.Dictionary` and `Collection`.
- VBA run-time errors with their numbers, as a Rust `Result`.
- Text read in the workbook's locale and returned in the caller's.
- Tests that replay 3,059 cases Excel calculated, from snapshots of VBA test
  workbooks in `tests/excel/`.
