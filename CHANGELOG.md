<!--
SPDX-FileCopyrightText: Copyright (c) 2026 Codcel
SPDX-License-Identifier: MIT OR Apache-2.0
-->

# Changelog

## 0.2.2 (unreleased)

Code converted by this version of Codcel needs this version of the engine.

### Added

- Macros: `Range.Replace`, `FindNext`, `FindPrevious`, `SpecialCells` and `Cut`. A search starts from the settings
  of the one before it, as in Excel.
- Macros: answers to `MsgBox`, `InputBox` and `Application.InputBox` (`LiveWorkbook::answer`), and arguments
  (`live::argument`, `live::given`, `live::read_argument`).
- Macros: formulas the workbook wasn't saved with, when their text is in a macro's code
  (`LiveWorkbook::with_formulas`, `live::WrittenFormula`, `live::written_area`). `ChangedCell` has the kind `formula`.
  Row and column numbers, other numbers, texts in quotes and sheet names can be added to the text while the macro runs.
  The text can be built up in a variable over several statements, in an array of up to three
  dimensions item by item, and in a `Collection` or `Dictionary`, also by another procedure.
- Fixed: a macro that writes a `String` array to cells (also one from `Split`) puts its items in as text, as Excel does,
  and not as if they were typed. The items of `Date` and `Currency` arrays are numbers, without a new number format.
- Fixed: setting a `Dictionary`'s `CompareMode` to what it is already is no error when it has entries, as in Excel.
- Fixed: `Join` of an array of numbers, dates or logicals (`As Long`), or of two dimensions, is error 5, as in Excel,
  and an array without a size gives an empty text.
- Macros: `Formula` and `FormulaR1C1` show the numbers in a formula the macro wrote as Excel does (`1.50` as `1.5`).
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
- Interfaces (`ClassDef::implements`) and events between class modules
  (`Instance::raise`, `Instance::event_field`).
- `End` (`control::end`), which resets module-level and `Static` variables.
- Writes to cells from a function called from a cell: error 1004, or no effect,
  as in Excel (`objects::let_member`).
- `LeftOut` and `boundary::with_left_out`: the hidden rows and totals of a sheet.
- `control::debug_print` and `control::print_position`: the errors `Debug.Print` raises.
- `SheetCell::Table`: a cell in the rows of a database table, which a calculation
  can't read (error 1004).
- `Decimal`, the type `CDec` gives: up to 28 decimals, exact arithmetic and
  VBA's rounding, checked against Excel (`decimal`).
- `CallByName`, and variables given `ByRef` to a method found at run time:
  they change, and one of another type is error 13 (`class::Lent`).
- `Application` and `WorksheetFunction` as values, `Err.HelpFile` and
  `Err.HelpContext`.
- Ranges of several areas, `Range.Find` (`search`), `CountLarge`, `Next`,
  `Previous` and every form of `Address`.
- Excel tables: `ListObjects`, their columns and rows, and
  `Range("Rates[Price]")` (`tables`).
- `Workbook::facts`: the workbook's tables, names, sheets' code names and the
  formulas given to `Evaluate` (`facts`).
- `Application.International` and its separators, and error 440 from
  `Application.Run` (`control::automation_error`).
- `MsgBox` whose answer isn't used: the calculation gives the text with its
  results, or with its error (`messages`).
- What a workbook's file says of cells besides their values (`cells`,
  `Facts::cells`): `Formula`, `FormulaR1C1`, `HasFormula`, `NumberFormat`,
  `Text`, `Interior`, `Font`, `Hidden`, `MergeArea`, `Comment`, `Hyperlinks`
  and others.
- 19 more members of `WorksheetFunction`: `XLookup`, `XMatch`, `TextJoin`, `Concat`,
  `MaxIfs`, `MinIfs`, `Filter`, `Sort`, `SortBy`, `Unique`, `Sequence`, `RandArray`,
  `Single`, `ArrayToText`, `ValueToText`, `EncodeUrl`, `FindB`, `SearchB` and
  `ReplaceB` (`worksheet_arrays`).
- Macros (`live`): `LiveWorkbook` holds a workbook's cells while a converted macro changes
  them, calculates its formula cells as they are read, and gives the cells changed. A value
  written becomes what Excel makes of it. `control::run_macro` runs one.
- What recorded macros use: `Selection`, `ActiveCell`, `Goto`, `Copy`, `Paste`,
  `PasteSpecial`, the fill methods with `AutoFill`'s series, `Sort`, a sheet's `Sort`
  object, `RemoveDuplicates` and `Merge`, with Excel's text order. Formats are accepted
  and not kept, other than number formats.
- Manual calculation in macros (`live::set_calculation`, `live::calculate`): formula cells
  keep the values of the last calculation, and a sheet's or a Range's `Calculate` calculates
  only its own.
- Events in macros (`live::Handler`): the workbook's event procedures run when a macro
  changes or selects cells or activates a sheet, unless `Application.EnableEvents` is False.
- Buttons in macros (`Workbook::clicked`, `live::SavedShape`): `Application.Caller` is the name
  of the button that runs the macro, and `Shapes` gives a shape's name, text and cells.
- The .NET collections `ArrayList`, `SortedList`, `Hashtable`, `Queue` and
  `Stack` (`net`), and `FileSystemObject`'s path functions (`paths`).

### Fixed

- A result of one row from `WorksheetFunction` (`Transpose` of a column, `LinEst`)
  is an array of one dimension, as in Excel.
- `Index` and `Choose` of a Range give its cells, not their values.
- `IfError`, `Match`, `VLookup`, `Round`, `Large`, `SumIf` and others given an
  array of keys or criteria calculate each of them.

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
- `VarType` gives a Long, as in Excel.
- Text with half a character at its end shows it in the cell.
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
