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
  (`live::argument`, `live::sheet_argument`, `live::given`, `live::read_argument`).
- Macros: formulas the workbook wasn't saved with, when their text is in a macro's code
  (`LiveWorkbook::with_formulas`, `live::WrittenFormula`, `live::written_area`). `ChangedCell` has the kind `formula`.
  Row and column numbers, column letters, the `Address` of a Range, other numbers, logical values, texts in quotes and
  sheet names can be added to the text while the macro runs.
  The text can be built up in a variable over several statements, in an array of up to three
  dimensions or of other arrays item by item, and in a `Collection` or `Dictionary`, also by another procedure.
- Macros: `Delete` and `Insert` of rows, columns and cells. The formulas that refer to them, formats and `Range`
  variables follow, as in Excel.
- Macros: names follow the cells they refer to (`ChangedCell` has the kind `name`), `Cut` moves the references to the
  cells that are cut, and whole rows and columns that were cut can be inserted.
- Macros: `ListRows.Add` and `ListRows(i).Delete`. Values written, pasted or filled just below a table make it longer,
  with its formulas and the references to all of its rows. `ChangedCell` has the kind `table`.
- Macros: `ListColumns.Add`, `ListColumn.Name` and `ListColumns(i).Delete`. Values written, pasted or filled just right
  of a table make it wider, and columns inserted in it are its own. New headings, and those written twice or cleared,
  are the ones Excel gives, and formulas get a column's new name.
- Macros: `ListObjects.Add`, `ListObject.Name`, `Resize`, `Unlist` and `Delete`. A `ChangedCell` of the kind `table`
  without a sheet is one that is gone, or that has the name in its address now.
- Macros: `Range.TextToColumns` and `Range.AdvancedFilter`.
- Macros: `Range.DataSeries`, `Range.Subtotal` and `Range.RemoveSubtotal`.
- Macros: text files. `LiveWorkbook::give_files` gives a macro those it reads, and `Outcome::files` has those it wrote,
  changed or deleted. `live::file` has VBA's statements and functions for them, and `FileSystemObject` its `TextStream`.
  No file of the computer is opened.
- Macros: `ThisWorkbook.Path` and `FullName`, in the folder that `LiveWorkbook::give_folder` gives; `Saved`, `ReadOnly`
  and `IsAddin`; and `FollowHyperlink`, whose addresses `Outcome::links` has. Nothing is opened.
- Macros: `Environ` (`live::environ`), with the values that `LiveWorkbook::give_environment` gives. The environment of the
  computer is never read.
- Macros: the ribbon's `IRibbonControl`, with the ID and the tag a macro is given (`live::ribbon_control`), and
  `IRibbonUI` (`live::ribbon`), whose methods do nothing.
- Macros: `live::not_converted`, the error of a line that wasn't converted, which `On Error` doesn't catch.
- Macros: a time limit (`LiveWorkbook::limit_time`, `live::check_time`), which `On Error` doesn't catch, and
  `control::run_unshared_macro`, so that macros without module-level or `Static` variables run at the same time.
- `HasFormula` and `HasArray` of several cells see the formulas a macro wrote beyond the saved cells.
- Macros: `Range.FormulaArray` for one cell and for several, and the array formulas a workbook was saved with, whose
  cells change together only. `Range.CurrentArray`. A `ChangedCell` of the kind `formula` has it in braces, once.
- Macros: `Range.Formula2` and dynamic array formulas, which fill the cells they need: `HasSpill`, `SpillParent`,
  `SpillingToRange`, `SavedAsArray` and `F2#`. `ChangedCell` has the kind `formula2`.
- Macros: `Group`, `Ungroup`, `ClearOutline`, `OutlineLevel`, `ShowDetail` and `ws.Outline`.
- Macros: `ThisWorkbook.Names` and `ws.Names` as lists (`facts::names`), and names of constants and of one sheet deleted.
- Macros: charts and the shapes a macro adds (`Object::Drawing`, `live::active_chart`): which there are, their names and
  which is selected. `SavedShape` has `kind` and `in_group`.
- Macros: `ListObject.Sort` and `AutoFilter.Sort`, and `Sort.Rng`.
- Macros: `Range.RowDifferences` and `ColumnDifferences` (`cells::differences`).
- Macros: comments that a macro adds, changes and deletes, and that go with their cells (`cells::add_comment`,
  `cells::set_note_text`), and `SpecialCells(xlCellTypeComments)`.
- Macros: `Hyperlinks.Add` (`cells::add_hyperlink`).
- `For Each` over `Worksheets(Array("A", "B"))` (`range::worksheets_in`).
- Fixed: a macro that goes on from a run in which a table was made knows the table's headings that were there before.
- The workbook as a value (`Object::Workbook`, `objects::check_workbook`), and as the `Parent` of a sheet.
- Fixed: a blank value as the criterion of `CountIf`, `SumIf` and the others counts the number 0, not blank cells.
- Fixed: a text such as `Mar 5 2026`, without a comma, stays a text when a macro writes it to a cell.
- A total has the number format of its column, unless it counts.
- Fixed: `Range.Sort` of cells of a table sorts the whole table, and stops the macro when Excel would sort its
  headings too.
- Macros: `ListObject.ShowTotals` and `ListColumn.TotalsCalculation` (`tables::totals_calculation`).
- Macros: filters on tables (`ListObject.Range.AutoFilter`, `ListObject.AutoFilter`, `ShowAutoFilter`) and
  `RemoveDuplicates` in a table.
- Macros: `Worksheets.Add`, `ws.Name`, `ws.Move`, `ws.Delete` and `ws.Visible`, with the events `NewSheet` and
  `BeforeDelete`. `ChangedCell` has the kind `sheet`, and `LiveWorkbook::starts_on` finds the sheet a macro starts on.
- Macros: how cells look after a macro changed it: fills, fonts and alignment, which move with the cells.
- Macros: `AutoFilter` and `SortFields` by the colour of cells and fonts (`SortOnValue.Color`).
- Macros: `MergeCells`, `MergeArea` and `Offset` after cells were merged, and `Hyperlinks` after some were added.
- `RemoveDuplicates` compares numbers as they are shown, as Excel does.
- Macros: `Range.Consolidate`.
- Macros: `Buttons.Add` and `Shapes.AddFormControl` for buttons, `Shapes(1)`, and changes of the shape that is selected
  (`live::selected`).
- Macros: `Range.CreateNames`. `cells::prefix_character` (`Range.PrefixCharacter`).
- Macros: several sheets selected at once (`live::sheets_together`, `live::selected_sheets`, `ws.Select False`):
  changes of `Selection` and `ActiveCell` are made on each of them.
- Macros: `range::range_between` takes a text that names a sheet (`Stock!B2`). `Characters` can be read
  (`cells::characters`). `Application.InchesToPoints` and `CentimetersToPoints`.
- Macros: `Range.Validation` as the workbook was saved (`cells::validation`), and `SpecialCells(xlCellTypeAllValidation)`.
- Fixed: `WorksheetFunction.Count` of an array counted its `Double`, `Date`, `Currency` and `Decimal` items only, so
  `Count(Array(1, 2, 3))` was 0. A text with a number, a logical and `Empty` count when passed directly, as in Excel.
- Fixed: `WorksheetFunction.CountA` counts the empty items of an array, as in Excel.
- Arithmetic on values declared `As Single`, `As Double` or `As Date` has the extra digits VBA has while it works out an
  expression, and is rounded when it is stored, compared or passed on (`ops::Wide`). `Int(120 * 0.825)` is 98, and
  `n = 0.425 * 140` gives a `Long` 59, as in Excel. They were 99 and 60.
- Fixed: a `Single` is compared with a `Double` as a `Single`, so `rate = 0.1` is True for a `Single` of 0.1, and with a
  `Currency` as a `Currency` (`compare::compare`, `compare::compare_case`). They were False.
- Fixed: a number in a `Variant` is compared with a typed `String`, or text in quotes, as text, as in Excel:
  `Range("A1").Value < "9"` is True for 10, and `Range("A1").Value = ".5"` is False for 0.5. They were compared as
  numbers. A typed number is less than any text in a `Variant` that isn't a number.
- Fixed: `Format` puts the digits where the pattern has them: `Format(2079460001, "00000 000000")` is `02079 460001`. All
  of them came before the space. A comma after the last digit divides by a thousand (`"#,##0,"`). It did nothing.
- Fixed: `Currency` times a `Single`, `Double`, text or `Date` is a `Double`, whose factor keeps all its decimals, and
  0 divided by `Empty` is error 11. `CCur` of a text reads its digits exactly.
- Fixed: `IfError` and `IfNa` give a number as a `Double`, as in Excel.
- Macros: `ws.Copy` of sheets with tables and with cells that names refer to. The copy gets its own, as in Excel. A
  `ChangedCell` of the kind `name` has the sheet in the name of one that belongs to a sheet.
- `Application.Undo` raises error 1004 (`live::undo`), as Excel does for what a macro changed.
- `Range.End` takes 1 to 4 for left, right, up and down. `Application.International` knows `xlRightBrace`, `xlCurrencyCode`
  and `xlCurrencyBefore`.
- Fixed: `Range.Precedents` in a macro gave the range itself, which is only right in a function called from a cell. It is
  error 1004 now (`cells::precedents`).
- Fixed: a new table on a sheet that the macro made is found by `Range("Table1[Units]")`.
- Fixed: a `Date` in an array given to `WorkDay` or `NetworkDays` as a holiday is read as Excel reads it, the month first.
- Fixed: `CountIf` and `CountIfs` with `""` count the blank cells beyond the last used one.
- Macros: `FillAcrossSheets`, `Application.ReferenceStyle` and `ws.EnableCalculation`.
- Macros: `Range.GoalSeek`, with Excel's steps, `Application.MaxChange` and `MaxIterations`.
- Macros: `Range("Rolling")` for a name whose cells `OFFSET` or `INDEX` gives (`live::cells_of_name`).
- Macros: `Application.Run` with a name that is worked out while the macro runs (`live::macro_to_run`).
- Macros: `Evaluate` and `[…]` of formulas, also put together while the macro runs.
- Macros: `Range.Text` of cells whose number format or column width the macro changed. Typed text, `Copy` and
  `AutoFill` give cells the number format Excel gives them (`"Jan 2026"` brings `mmm-yy`).
- Macros: `ws.Copy` in the workbook. Formulas written by a macro follow a sheet that is renamed.
- Macros: `Names.Add`, `Range.Name = …`, `Name.RefersTo = …` and `Name.Delete`. A `ChangedCell` of the kind `name`
  without an address is a name that was deleted.
- Fixed: `WorksheetFunction.EDate`, `EoMonth`, `WorkDay` and `WorkDay_Intl` give a number, as in Excel. They gave a `Date`.
- Fixed: a text such as `2/30` or `12-34` that a macro writes to a cell is a month and a year (February 1930), as in Excel,
  when the month has no such day. It stayed text.
- Fixed: a worksheet function of a Range of several areas that were whole rows or columns, or an `Intersect` or `Union`
  with them, read only the first area.
- Fixed: `RemoveDuplicates` of blank cells raises no `Change` event.
- Macros: `ws.Protect`, `ws.Unprotect`, `ProtectContents` and the like, `Range.Locked`, and `ThisWorkbook.Protect`.
- Fixed: a macro that changes a locked cell of a protected sheet gets error 1004, as in Excel. It changed the cell.
- Fixed: `Text` of a number in the format General rounds a half up, as Excel does (`12345678.5`).
- Fixed: `End` stops at the first and last row and column of a table, whether blank or hidden.
- Fixed: a macro that copies all of a table stops with an error, as Excel makes a new table. It copied the cells only.
- Fixed: `Formula` of a cell in a table gives `[@Units]` or `Sales[@Units]`, as Excel shows it.
- Macros: `AutoFilter`, `AutoFilterMode`, `FilterMode`, `ShowAllData`, `ws.AutoFilter`, and `SpecialCells` for visible
  cells. While a filter hides rows, writing, clearing, copying, filling, replacing and deleting change those that show, as
  in Excel. `SUBTOTAL` and `AGGREGATE` follow the rows the macro hides.
- Fixed: `End` passes over hidden rows and columns, as in Excel, in functions called from cells too.
- Fixed: `Subtotal` and `Aggregate` in a macro leave out the rows hidden at that point, not those hidden when the workbook
  was saved.
- Fixed: the references of a formula given to several areas (`Range("H3,H5").Formula = "=A2"`) are those of the first
  cell of them all, as in Excel.
- Macros: `SpecialCells` raises `SelectionChange` for the cells it finds, as in Excel.
- `v(i)(j) = x` changes an array in an array (`control::let_path`).
- Fixed: an item of an array in an array given `ByRef` keeps what the procedure gave it, as in VBA
  (`control::index_path`, `control::put_back_path`).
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
- Macros: form controls (`live::SavedControl`): `CheckBoxes`, `OptionButtons`, `DropDowns`, `ListBoxes`, `Spinners`,
  `ScrollBars` and `Shape.ControlFormat`, with their linked cells and lists.

### Fixed

- `WorksheetFunction.Power` has the odd roots of negative numbers, `Power(-8, 1 / 3)` is -2, as in Excel. It was error 1004.
- A result of one row from `WorksheetFunction` (`Transpose` of a column, `LinEst`)
  is an array of one dimension, as in Excel.
- A Currency multiplied by a Single, a Double or a text is a Double, without rounding the other factor to four
  decimals. 0 (a Single, Double, Date or text) divided by `Empty` is error 11, not 6.
- `IfError` and `IfNa` give a Double for every kind of number, as in Excel.
- `ws.Range("Rates")` of a name whose cells are on another sheet is error 1004, as in Excel; `Range("Rates")` finds
  them. `Range("B2:C9").Range("Own")` counts the cells of the name from B2.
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

### Changed

- `.Value` of a cell with the region's currency in its number format is a Currency, with four decimals, as in Excel
  (`Sheet::is_money`, `SheetCell::Currency`, `boundary::with_money`). A Range keeps all the digits for `Value2` and
  worksheet functions. `Range::value` gives a `VbaResult`: error 6 for a number a Currency can't hold.
- A Date or a Currency given to a worksheet function is text to it, as in Excel, unless its parameter is a Double.
  `Match` of a Date finds nothing, and `Sum` of an array leaves dates and Currency values out.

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
