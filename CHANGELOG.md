<!--
SPDX-FileCopyrightText: Copyright (c) 2026 Codcel
SPDX-License-Identifier: MIT OR Apache-2.0
-->

# Changelog

## 0.2.2 (unreleased)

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
