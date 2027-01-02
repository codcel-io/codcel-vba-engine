//! Protected sheets and workbooks: `ws.Protect`, `ws.Unprotect`, `ThisWorkbook.Protect`, and what they stop.
//!
//! A sheet is protected as the workbook was saved, whatever an earlier run did. The changes of an earlier run and the
//! project's inputs are made on protected sheets too.

use super::moves::{areas, failed};
use super::{password, Area, LiveSheet, LiveWorkbook, Place, MOST_CELLS};
use crate::convert::{c_bool, c_str};
use crate::error::{VbaError, VbaResult};
use crate::objects::bind;
use crate::variant::{Range, Variant, Worksheet, MAX_COLUMNS, MAX_ROWS};

pub(super) const LOCKED: &str = "The cell or chart you're trying to change is on a protected sheet. To make a change, unprotect the sheet. You might be requested to enter a password.";
const COMMAND: &str = "You cannot use this command on a protected sheet. To use this command, you must first unprotect the sheet (Review tab, Protect group, Unprotect Sheet button). You may be prompted for a password.";
const WRONG: &str = "The password you supplied is not correct. Verify that the CAPS LOCK key is off and be sure to use the correct capitalization.";

/// What a protected sheet may allow, in the order of the arguments of `Protect`.
#[derive(Clone, Copy, PartialEq)]
pub(super) enum Allows {
    FormattingCells,
    FormattingColumns,
    FormattingRows,
    InsertingColumns,
    InsertingRows,
    DeletingColumns = 6,
    DeletingRows,
    Sorting,
}

#[derive(Debug, Clone, PartialEq)]
enum Password {
    Given(String),
    /// Its hash, as the file has it.
    Saved(String),
}

impl Password {
    /// Whether it is `given`; None when that can't be told.
    fn is(&self, given: &str) -> Option<bool> {
        match self {
            Password::Given(password) => Some(password == given),
            Password::Saved(hash) => password::is_password(given, hash),
        }
    }
}

/// How a sheet is protected.
#[derive(Debug, Clone, Default)]
pub(crate) struct Protection {
    contents: bool,
    drawings: bool,
    scenarios: bool,
    /// `UserInterfaceOnly`: macros may change it.
    user_only: bool,
    allows: [bool; 11],
    password: Option<Password>,
}

impl Protection {
    /// As a line of the workbook's facts has it: 14 digits for what is protected and allowed, and the password's hash.
    pub(crate) fn saved(flags: &str, hash: &str, user_only: bool) -> Protection {
        let is = |at: usize| flags.as_bytes().get(at) == Some(&b'1');
        Protection {
            contents: is(0),
            drawings: is(1),
            scenarios: is(2),
            user_only,
            allows: std::array::from_fn(|at| is(3 + at)),
            password: Some(hash).filter(|hash| !hash.is_empty()).map(|hash| Password::Saved(hash.to_string())),
        }
    }

    fn is_as(&self, other: &Protection) -> bool {
        let of = |p: &Protection| (p.contents, p.drawings, p.scenarios, p.user_only, p.allows);
        of(self) == of(other)
    }
}

/// Whether the structure of the workbook is protected, and the password.
#[derive(Default)]
pub(super) struct Structure {
    protected: bool,
    password: Option<Password>,
}

impl Structure {
    pub(super) fn saved(hash: Option<&str>) -> Structure {
        Structure { protected: hash.is_some(), password: hash.filter(|hash| !hash.is_empty()).map(|hash| Password::Saved(hash.to_string())) }
    }
}

/// A password argument, None for one left out.
fn password_of(given: &Option<Variant>) -> VbaResult<Option<String>> {
    match given {
        None | Some(Variant::Missing) => Ok(None),
        Some(given) => Ok(Some(c_str(&given.default_value())?.to_string())),
    }
}

fn flag(given: &Option<Variant>, usual: bool) -> VbaResult<bool> {
    match given {
        None | Some(Variant::Missing) => Ok(usual),
        Some(given) => c_bool(&given.default_value()),
    }
}

impl LiveWorkbook {
    /// An error when `given` isn't the password; one that stops the macro when Excel would ask for it.
    fn check_password(&self, password: &Option<Password>, given: &Option<String>, of: &str) -> VbaResult<()> {
        let Some(password) = password else { return Ok(()) };
        let Some(given) = given else {
            return Err(self.stop(format!("{of} is protected with a password, which the macro doesn't give: Excel asks for it")));
        };
        match password.is(given) {
            Some(true) => Ok(()),
            Some(false) => Err(failed(WRONG)),
            None => Err(self.stop(format!("Codcel can't check the password {of} was protected with"))),
        }
    }

    /// Whether a macro is kept from changing the sheet's locked cells.
    pub(super) fn blocks(&self, sheet: usize) -> bool {
        self.state().sheets[sheet].protection.as_ref().is_some_and(|p| p.contents && !p.user_only)
    }

    /// Whether its cells are protected, from the user at least.
    pub(super) fn is_protected(&self, sheet: usize) -> bool {
        self.state().sheets[sheet].protection.as_ref().is_some_and(|p| p.contents)
    }

    fn allows(&self, sheet: usize, what: Allows) -> bool {
        self.state().sheets[sheet].protection.as_ref().is_some_and(|p| p.allows[what as usize])
    }

    /// `Locked` of a cell.
    pub(super) fn is_locked(&self, sheet: usize, at: Place) -> bool {
        let given = self.state().sheets[sheet].locks.iter().rev().find(|(area, _)| super::within(area, at)).map(|(_, locked)| *locked);
        given.unwrap_or_else(|| self.shown_facts(|facts| facts.is_locked(self.sheets[sheet].name, at.0, at.1)))
    }

    /// Whether some cell of `area` has this `Locked`.
    fn any_locked(&self, sheet: usize, area: Area, locked: bool) -> VbaResult<bool> {
        // Past the last cell with a format all are as the one there.
        let (mut row, mut column) = self.shown_facts(|facts| facts.last_look(self.sheets[sheet].name));
        for (area, _) in &self.state().sheets[sheet].locks {
            row = row.max(if area.2 == MAX_ROWS as u32 { area.0 } else { area.2 });
            column = column.max(if area.3 == MAX_COLUMNS as u32 { area.1 } else { area.3 });
        }
        let (bottom, right) = (area.2.min((row + 1).max(area.0)), area.3.min((column + 1).max(area.1)));
        if u64::from(bottom - area.0 + 1) * u64::from(right - area.1 + 1) > MOST_CELLS {
            return Err(failed("Codcel can't tell whether so many cells are locked"));
        }
        Ok((area.0..=bottom).any(|row| (area.1..=right).any(|column| self.is_locked(sheet, (row, column)) == locked)))
    }

    /// An error when the sheet is protected and one of the cells is locked.
    pub(super) fn check_unlocked(&self, sheet: usize, areas: &[Area]) -> VbaResult<()> {
        if self.blocks(sheet) {
            for area in areas {
                if self.any_locked(sheet, *area, true)? {
                    if self.facts.has_edit_ranges(self.sheets[sheet].name) {
                        return Err(self.stop(format!("Codcel doesn't know which ranges of the protected sheet {} may be edited", self.tab(sheet))));
                    }
                    return Err(failed(LOCKED));
                }
            }
        }
        Ok(())
    }

    /// As [`LiveWorkbook::check_unlocked`], where Excel doesn't let a macro of `UserInterfaceOnly` through either.
    pub(super) fn check_unlocked_for_all(&self, sheet: usize, area: Area) -> VbaResult<()> {
        if self.is_protected(sheet) && self.any_locked(sheet, area, true)? { Err(failed(LOCKED)) } else { Ok(()) }
    }

    /// Gives cells a `Locked`.
    pub(super) fn lock(&self, sheet: usize, area: Area, locked: bool) {
        let mut state = self.state();
        let locks = &mut state.sheets[sheet].locks;
        locks.retain(|(old, _)| !(super::within(&area, (old.0, old.1)) && super::within(&area, (old.2, old.3))));
        locks.push((area, locked));
    }

    /// Whether every cell is locked, so that copying one changes no `Locked`.
    fn locks_all(&self) -> bool {
        let is_locked = self.state().sheets.iter().all(|cells| cells.locks.iter().all(|(_, locked)| *locked));
        is_locked && !*self.has_unlocked.get_or_init(|| self.facts.has_unlocked())
    }

    /// The `Locked` that cells copied bring to others, for [`LiveWorkbook::bring_locks`].
    pub(super) fn locks_of(&self, sheet: usize, cells: impl Iterator<Item = (Place, Place)>) -> Vec<(Place, bool)> {
        if self.locks_all() { Vec::new() } else { cells.map(|(from, to)| (to, self.is_locked(sheet, from))).collect() }
    }

    /// Gives cells the `Locked` that was copied to them.
    pub(super) fn bring_locks(&self, sheet: usize, brought: Vec<(Place, bool)>) {
        for (at, locked) in brought {
            if self.is_locked(sheet, at) != locked {
                self.lock(sheet, (at.0, at.1, at.0, at.1), locked);
            }
        }
    }

    /// An error for a change of the sheets of a protected workbook.
    pub(super) fn check_structure(&self, what: &str) -> VbaResult<()> {
        if self.state().structure.protected { Err(failed(&format!("{what} failed"))) } else { Ok(()) }
    }

    fn protect_structure(&self, args: Vec<Variant>, named: Vec<(&str, Variant)>) -> VbaResult<()> {
        let slots = bind(&["password", "structure", "windows"], args, named)?;
        let given = password_of(&slots[0])?.filter(|password| !password.is_empty());
        let (is, has_password) = {
            let state = self.state();
            (state.structure.protected, state.structure.password.is_some())
        };
        // Left out, it is the other of what it was.
        let protected = flag(&slots[1], !is)?;
        if protected == is {
            return Ok(());
        }
        if has_password && !protected {
            return Err(self.stop("Codcel can't take the protection of a workbook with a password away with Protect: use Unprotect".to_string()));
        }
        self.state().structure = Structure { protected, password: given.filter(|_| protected).map(Password::Given) };
        Ok(())
    }

    fn unprotect_structure(&self, args: Vec<Variant>, named: Vec<(&str, Variant)>) -> VbaResult<()> {
        let slots = bind(&["password"], args, named)?;
        let password = self.state().structure.password.clone();
        self.check_password(&password, &password_of(&slots[0])?, "The workbook")?;
        self.state().structure = Structure::default();
        Ok(())
    }
}

/// `ThisWorkbook.Protect`, `ThisWorkbook.Unprotect`, `ThisWorkbook.ProtectStructure`.
pub fn protect_workbook(member: &str, args: Vec<Variant>, named: Vec<(&str, Variant)>) -> VbaResult<Variant> {
    // Only taking it away counts as a change.
    if member == "unprotect" {
        super::unsaved();
    }
    let done = super::calculation::on_book(|book| match member {
        "protect" => book.protect_structure(args, named).map(|()| Variant::Empty),
        "unprotect" => book.unprotect_structure(args, named).map(|()| Variant::Empty),
        "protectstructure" => Ok(Variant::Boolean(book.state().structure.protected)),
        // Excel protects no windows any more.
        _ => Ok(Variant::Boolean(false)),
    });
    done.unwrap_or_else(|| Err(failed("A function called from a cell can't protect the workbook")))
}

/// The members of a sheet that [`protect`] does.
pub(crate) const MEMBERS: &[&str] =
    &["protect", "unprotect", "protectcontents", "protectdrawingobjects", "protectscenarios", "protectionmode"];

/// `ws.member(args)` for one of [`MEMBERS`].
pub(crate) fn protect(sheet: &Worksheet, member: &str, args: Vec<Variant>, named: Vec<(&str, Variant)>) -> VbaResult<Variant> {
    let live = sheet.sheet.live().filter(|live| !live.is_calculating()).ok_or_else(|| VbaError::new(crate::objects::NO_SUCH_MEMBER))?;
    live.book.check_there(live.at)?;
    live.book.open(live.at)?;
    match member {
        "protect" => return live.protect(args, named).map(|()| Variant::Empty),
        "unprotect" => return live.unprotect(args, named).map(|()| Variant::Empty),
        _ => crate::objects::no_arguments(args, named)?,
    }
    let state = live.book.state();
    let cells = &state.sheets[live.at];
    let of = |f: fn(&Protection) -> bool| cells.protection.as_ref().is_some_and(f);
    Ok(Variant::Boolean(match member {
        "protectcontents" => of(|p| p.contents),
        "protectdrawingobjects" => of(|p| p.drawings),
        "protectscenarios" => of(|p| p.scenarios),
        _ => cells.user_only,
    }))
}

impl LiveSheet {
    fn protect(&self, args: Vec<Variant>, named: Vec<(&str, Variant)>) -> VbaResult<()> {
        let names = [
            "password", "drawingobjects", "contents", "scenarios", "userinterfaceonly", "allowformattingcells", "allowformattingcolumns",
            "allowformattingrows", "allowinsertingcolumns", "allowinsertingrows", "allowinsertinghyperlinks", "allowdeletingcolumns",
            "allowdeletingrows", "allowsorting", "allowfiltering", "allowusingpivottables",
        ];
        let slots = bind(&names, args, named)?;
        let given = password_of(&slots[0])?.filter(|password| !password.is_empty());
        let (old, user_only) = {
            let state = self.book.state();
            (state.sheets[self.at].protection.clone(), state.sheets[self.at].user_only)
        };
        let mut new = Protection {
            contents: flag(&slots[2], true)?,
            drawings: flag(&slots[1], true)?,
            scenarios: flag(&slots[3], true)?,
            // Left out, it stays as it was, also when the sheet was unprotected since.
            user_only: flag(&slots[4], user_only)?,
            ..Protection::default()
        };
        for (allows, slot) in new.allows.iter_mut().zip(&slots[5..]) {
            *allows = flag(slot, false)?;
        }
        if let Some(old) = &old {
            // Nothing new: Excel doesn't look at the password either.
            if new.is_as(old) {
                return Ok(());
            }
            self.book.check_password(&old.password, &given, &format!("The sheet {}", self.book.tab(self.at)))?;
        }
        new.password = old.and_then(|old| old.password).or(given.map(Password::Given));
        let mut state = self.book.state();
        let cells = &mut state.sheets[self.at];
        cells.user_only = new.user_only;
        cells.protection = Some(new).filter(|p| p.contents || p.drawings || p.scenarios);
        Ok(())
    }

    fn unprotect(&self, args: Vec<Variant>, named: Vec<(&str, Variant)>) -> VbaResult<()> {
        let slots = bind(&["password"], args, named)?;
        let password = self.book.state().sheets[self.at].protection.as_ref().and_then(|p| p.password.clone());
        self.book.check_password(&password, &password_of(&slots[0])?, &format!("The sheet {}", self.book.tab(self.at)))?;
        self.book.state().sheets[self.at].protection = None;
        Ok(())
    }

    /// An error for a command a protected sheet doesn't have: `SpecialCells`, `CurrentRegion`, a filter.
    pub(crate) fn check_command(&self) -> VbaResult<()> {
        if self.book.blocks(self.at) { Err(failed(COMMAND)) } else { Ok(()) }
    }

    /// An error for the rows of a table on a protected sheet, `UserInterfaceOnly` or not.
    pub(super) fn check_table_rows(&self) -> VbaResult<()> {
        if self.book.is_protected(self.at) { Err(crate::range::application_error()) } else { Ok(()) }
    }

    /// An error for text given to a shape of a protected sheet.
    pub(super) fn check_drawings(&self) -> VbaResult<()> {
        let blocks = self.book.state().sheets[self.at].protection.as_ref().is_some_and(|p| p.drawings && !p.user_only);
        if blocks { Err(crate::range::application_error()) } else { Ok(()) }
    }

    /// An error for a change a protected sheet doesn't allow: `range.member = …`, and the methods without arguments.
    /// `of_columns` for the size of columns.
    pub(super) fn check_change(&self, range: &Range, member: &str, of_columns: bool) -> VbaResult<()> {
        if !self.book.blocks(self.at) {
            return Ok(());
        }
        let needs = match member {
            "select" | "activate" | "calculate" => return Ok(()),
            member if super::WRITTEN.contains(&member) || matches!(member, "clear" | "clearcontents") => {
                return self.book.check_unlocked(self.at, &areas(range)?);
            }
            "clearformats" if !self.book.allows(self.at, Allows::FormattingCells) => return self.book.check_unlocked(self.at, &areas(range)?),
            "columnwidth" | "rowheight" | "hidden" | "autofit" if of_columns => Some(Allows::FormattingColumns),
            "columnwidth" => Some(Allows::FormattingColumns),
            "rowheight" | "hidden" | "autofit" => Some(Allows::FormattingRows),
            "outlinelevel" => return Ok(()),
            "clearcomments" | "clearnotes" if self.book.has_notes_in(self.at, &areas(range)?) => {
                return Err(failed("Codcel can't tell whether Excel clears comments on a protected sheet"));
            }
            "clearcomments" | "clearnotes" => return Ok(()),
            "locked" | "showdetail" | "mergecells" => None,
            _ => Some(Allows::FormattingCells),
        };
        match needs {
            Some(needs) if self.book.allows(self.at, needs) => Ok(()),
            _ => {
                let spelt = ["ColumnWidth", "RowHeight", "Hidden", "Locked", "ShowDetail", "MergeCells", "NumberFormat", "HorizontalAlignment", "VerticalAlignment", "WrapText"];
                let member = spelt.into_iter().find(|name| name.eq_ignore_ascii_case(member)).unwrap_or(member);
                Err(failed(&format!("Unable to set the {member} property of the Range class")))
            }
        }
    }

    /// An error for a method a protected sheet doesn't allow; those that write to cells check them by themselves.
    pub(super) fn check_method(&self, range: &Range, member: &str) -> VbaResult<()> {
        if !self.book.blocks(self.at) {
            return Ok(());
        }
        let refused = || Err(failed(&format!("{member} method of Range class failed")));
        let areas = areas(range)?;
        let (last_row, last_column) = (MAX_ROWS as u32, MAX_COLUMNS as u32);
        let rows = areas.iter().all(|a| (a.1, a.3) == (1, last_column));
        let columns = areas.iter().all(|a| (a.0, a.2) == (1, last_row));
        let of_lines = |of_rows: Allows, of_columns: Allows| (rows && self.book.allows(self.at, of_rows)) || (columns && self.book.allows(self.at, of_columns));
        match member {
            "autofilter" | "texttocolumns" | "group" | "ungroup" | "clearoutline" => Err(failed(COMMAND)),
            "merge" | "unmerge" | "removeduplicates" | "dataseries" => refused(),
            "filldown" | "fillup" | "fillleft" | "fillright" => self.book.check_unlocked(self.at, &areas),
            "insert" if !of_lines(Allows::InsertingRows, Allows::InsertingColumns) => refused(),
            "insert" if self.book.state().copied.is_some() => {
                Err(self.book.refused(&[(self.at, areas)], failed("Insert method of Range class failed")))
            }
            "delete" if !of_lines(Allows::DeletingRows, Allows::DeletingColumns) => refused(),
            "delete" => self.book.check_unlocked(self.at, &areas),
            _ => Ok(()),
        }
    }

    /// `r.Locked`: Null when the cells' differ.
    pub(crate) fn locked(&self, range: &Range) -> VbaResult<Variant> {
        let (mut locked, mut unlocked) = (false, false);
        for area in areas(range)? {
            locked |= self.book.any_locked(self.at, area, true)?;
            unlocked |= self.book.any_locked(self.at, area, false)?;
        }
        Ok(if locked && unlocked { Variant::Null } else { Variant::Boolean(locked) })
    }

    /// `r.Locked = …`.
    pub(super) fn set_locked(&self, range: &Range, value: &Variant) -> VbaResult<()> {
        let locked = c_bool(value)?;
        if self.book.check_merged(self.at, &areas(range)?).is_err() {
            return Err(failed("Unable to set the Locked property of the Range class"));
        }
        areas(range)?.into_iter().for_each(|area| self.book.lock(self.at, area, locked));
        Ok(())
    }

    /// `Clear` and `ClearFormats` lock the cells, as new ones are.
    pub(super) fn cleared(&self, range: &Range, contents: bool) -> VbaResult<()> {
        // With its contents alone a cell of a protected sheet keeps `Locked`.
        if contents && self.book.blocks(self.at) && !self.book.allows(self.at, Allows::FormattingCells) {
            return Ok(());
        }
        areas(range)?.into_iter().for_each(|area| self.book.lock(self.at, area, true));
        Ok(())
    }
}

impl LiveWorkbook {
    /// An error for a sort a protected sheet doesn't allow.
    pub(super) fn check_sort(&self, sheet: usize, area: Area) -> VbaResult<()> {
        if self.blocks(sheet) && !self.allows(sheet, Allows::Sorting) {
            return Err(failed("Sort method of Range class failed"));
        }
        self.check_unlocked(sheet, &[area])
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::boundary::SheetCell;
    use crate::cells::CellFacts;
    use crate::live::{run, SavedSheet};
    use crate::objects::{call, let_member};
    use crate::Settings;
    use codcel_calculation_engine::input::Input;
    use codcel_calculation_engine::value::Value;
    use codcel_calculation_engine::value_format::ValueFormat;

    /// Runs `check` on Data, whose facts are `facts`, with B1 unlocked.
    fn on(facts: &str, check: impl Fn(&Variant) -> VbaResult<()>) -> String {
        const CELLS: &[(u32, u32, SheetCell)] = &[(1, 1, SheetCell::Number(2.0)), (1, 2, SheetCell::Number(1.0))];
        let sheet = SavedSheet { name: "Data", cells: CELLS, live: &[(1, 1, 100, 100)], ..Default::default() };
        let style = |number: u32, locked: bool| format!("style\t{number}\tGeneral\t-\t-\t0\t-4142\t-\t-\t0\tfalse\tfalse\t-4142\tfalse\t11\tCalibri\t1\t-4107\tfalse\t{locked}\n");
        let facts = CellFacts::read(&format!("sheet\tData\t-1\n{}{}cells\t1\t2\t1\t2\t1\n{facts}", style(0, true), style(1, false)));
        let input = Input::new("Test", ValueFormat::default());
        let book = LiveWorkbook::new(vec![sheet], Vec::new(), facts, input, Box::new(|_, _, _, _| Box::pin(std::future::ready(Ok(Value::None)))));
        let outcome = run(&book, "Data", Settings::default(), &[], |settings| {
            crate::settings::enter(settings, || check(&crate::range::active_sheet()?).map(|()| Variant::Empty)).map(|_| ())
        });
        outcome.error_text
    }

    fn cells(sheet: &Variant, address: &str) -> VbaResult<Variant> {
        crate::range::sheet_range(sheet, &address.into(), None)
    }

    fn write(sheet: &Variant, address: &str) -> i32 {
        let write = || let_member(&cells(sheet, address)?, "value", vec![], &Variant::Double(9.0), false);
        write().map_or_else(|e| e.number, |_| 0)
    }

    fn protect(sheet: &Variant, member: &str, args: Vec<Variant>, named: Vec<(&str, Variant)>) -> i32 {
        call(sheet, member, args, named).map_or_else(|e| e.number, |_| 0)
    }

    const SHEET: &str = "protection\t11100000000000\t\n";

    #[test]
    fn locked_cells_of_a_protected_sheet_are_not_changed() {
        let text = on(SHEET, |sheet| {
            assert_eq!([write(sheet, "A1"), write(sheet, "B1"), write(sheet, "A1:B1"), write(sheet, "A:A")], [1004, 0, 1004, 1004]);
            assert_eq!(protect(sheet, "Unprotect", vec!["any".into()], vec![]), 0);
            assert_eq!(write(sheet, "A1:B1"), 0);
            // Without `UserInterfaceOnly:=False` it stays as it was last given.
            assert_eq!(protect(sheet, "Protect", vec![], vec![("userinterfaceonly", true.into())]), 0);
            assert_eq!(write(sheet, "A1"), 0);
            assert_eq!(protect(sheet, "Unprotect", vec![], vec![]) + protect(sheet, "Protect", vec![], vec![]), 0);
            assert_eq!((write(sheet, "A1"), call(sheet, "ProtectionMode", vec![], vec![])?), (0, true.into()));
            assert_eq!(protect(sheet, "Protect", vec![], vec![("userinterfaceonly", false.into())]), 0);
            assert_eq!(write(sheet, "A1"), 1004);
            Ok(())
        });
        assert_eq!(text, "");
        // As `Workbook_Open` left it.
        assert_eq!(on(&format!("macrosmay\n{SHEET}"), |sheet| {
            assert_eq!(write(sheet, "A1"), 0);
            Ok(())
        }), "");
    }

    #[test]
    fn a_password_is_asked_for_or_wrong() {
        // "test", as an older Excel saved it.
        const SAVED: &str = "protection\t11100000000000\tCBEB\n";
        let text = on(SAVED, |sheet| {
            assert_eq!(protect(sheet, "Unprotect", vec!["TEST".into()], vec![]), 1004);
            assert_eq!(write(sheet, "A1"), 1004);
            assert_eq!(protect(sheet, "Unprotect", vec!["test".into()], vec![]), 0);
            assert_eq!(write(sheet, "A1"), 0);
            assert_eq!(protect(sheet, "Protect", vec![Variant::Integer(12)], vec![]), 0);
            assert_eq!(protect(sheet, "Unprotect", vec!["12".into()], vec![]), 0);
            Ok(())
        });
        assert_eq!(text, "");
        // Excel would ask for it, which `On Error` doesn't go on after.
        let text = on(SAVED, |sheet| {
            assert_ne!(protect(sheet, "Unprotect", vec![], vec![]), 0);
            Ok(())
        });
        assert!(text.contains("protected with a password"), "{text}");
        let text = on(&format!("editranges\n{SHEET}"), |sheet| {
            assert_ne!(write(sheet, "A1"), 0);
            Ok(())
        });
        assert!(text.contains("which ranges"), "{text}");
    }

    #[test]
    fn a_change_of_locked_is_followed() {
        let text = on("", |sheet| {
            let locked = |address: &str| match cells(sheet, address)? {
                Variant::Object(crate::variant::Object::Range(range)) => range.sheet.as_ref().and_then(|on| on.live()).unwrap().locked(&range),
                _ => panic!(),
            };
            assert_eq!([locked("A1")?, locked("B1")?, locked("A1:B1")?], [true.into(), false.into(), Variant::Null]);
            let_member(&cells(sheet, "C:C")?, "locked", vec![], &false.into(), false)?;
            assert_eq!([locked("C9")?, locked("C:C")?, locked("D9")?], [false.into(), false.into(), true.into()]);
            call(&cells(sheet, "B1")?, "Copy", vec![cells(sheet, "D1")?], vec![])?;
            call(&cells(sheet, "B1")?, "ClearFormats", vec![], vec![])?;
            assert_eq!([locked("B1")?, locked("D1")?], [true.into(), false.into()]);
            Ok(())
        });
        assert_eq!(text, "");
    }
}
