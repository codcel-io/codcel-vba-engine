//! The comments of cells, which a macro adds, changes and deletes, and which go with their cells. They are kept with
//! what the workbook says of its cells, so nothing is done for a sheet of which that isn't known.

use super::moves::{failed, is_one};
use super::protection::LOCKED;
use super::special::found_in;
use super::{within, Area, LiveSheet, LiveWorkbook, Place};
use crate::cells::{CellFacts, Link, Note};
use crate::error::VbaResult;
use std::collections::{BTreeMap, HashMap};
use std::sync::PoisonError;

/// The comment that a cell gets, or None where it loses the one it has.
pub(super) type Brought = Vec<(Place, Option<Note>)>;

impl LiveWorkbook {
    fn notes(&self, sheet: usize) -> Vec<(Place, Note)> {
        self.shown_facts(|facts| facts.notes(self.sheets[sheet].name).to_vec())
    }

    fn change_facts<T>(&self, change: impl FnOnce(&mut CellFacts) -> T) -> T {
        change(self.shown.write().unwrap_or_else(PoisonError::into_inner).get_or_insert_with(|| self.facts.clone()))
    }

    /// None for a sheet of which the comments aren't known.
    fn change_notes<T>(&self, sheet: usize, change: impl FnOnce(&mut Vec<(Place, Note)>) -> T) -> Option<T> {
        self.change_facts(|facts| facts.notes_mut(self.sheets[sheet].name).map(change))
    }

    /// None for a sheet of which the hyperlinks aren't known.
    pub(super) fn change_links<T>(&self, sheet: usize, change: impl FnOnce(&mut Vec<Link>) -> T) -> Option<T> {
        self.change_facts(|facts| facts.links_mut(self.sheets[sheet].name).map(change))
    }

    /// The cells of `area` are emptied, and lose their hyperlinks.
    pub(super) fn drop_links(&self, sheet: usize, area: Area) {
        let meets = |a: &Area| a.0 <= area.2 && area.0 <= a.2 && a.1 <= area.3 && area.1 <= a.3;
        if self.shown_facts(|facts| facts.links(self.sheets[sheet].name).iter().any(|link| meets(&link.area))) {
            self.change_links(sheet, |links| links.retain(|link| !meets(&link.area)));
        }
    }

    /// Cells are copied, moved, filled or sorted: which have a hyperlink isn't known where one of them has.
    pub(super) fn forget_links(&self, sheet: usize, areas: &[Area]) {
        let meets = |a: &Area, b: &Area| a.0 <= b.2 && b.0 <= a.2 && a.1 <= b.3 && b.1 <= a.3;
        let has_one = self.shown_facts(|facts| facts.links(self.sheets[sheet].name).iter().any(|link| areas.iter().any(|area| meets(area, &link.area))));
        self.state().linked |= has_one;
    }

    /// The data validation of cells changes, in a way that isn't followed.
    pub(super) fn forget_rules(&self, sheet: usize, areas: &[Area]) {
        if self.shown_facts(CellFacts::has_rules) {
            self.change_facts(|facts| facts.forget_rules(self.sheets[sheet].name, areas));
        }
    }

    /// The comments that cells get from others: `pairs` has where each comes from and goes to.
    pub(super) fn notes_of(&self, sheet: usize, target: usize, pairs: impl Iterator<Item = (Place, Place)>) -> Brought {
        let notes: HashMap<Place, Note> = self.notes(sheet).into_iter().collect();
        if notes.is_empty() && self.notes(target).is_empty() {
            return Vec::new();
        }
        pairs.map(|(from, to)| (to, notes.get(&from).map(Note::copied))).collect()
    }

    pub(super) fn bring_notes(&self, sheet: usize, brought: Brought) {
        if brought.is_empty() {
            return;
        }
        let brought: BTreeMap<Place, Option<Note>> = brought.into_iter().collect();
        self.change_notes(sheet, |notes| {
            notes.retain(|(at, _)| !brought.contains_key(at));
            notes.extend(brought.into_iter().filter_map(|(at, note)| Some((at, note?))));
        });
    }

    /// Comments of cells that were cut stay the same objects.
    pub(super) fn cut_notes(&self, (source, from): (usize, Area), (target, to): (usize, Area)) {
        let moved: Vec<(Place, Note)> = self.notes(source).into_iter().filter(|(at, _)| within(&from, *at)).collect();
        self.clear_notes(source, &[from]);
        self.clear_notes(target, &[to]);
        if !moved.is_empty() {
            let place = |at: Place| (to.0 + at.0 - from.0, to.1 + at.1 - from.1);
            self.change_notes(target, |notes| notes.extend(moved.into_iter().map(|(at, note)| (place(at), note))));
        }
    }

    pub(super) fn clear_notes(&self, sheet: usize, areas: &[Area]) {
        let is_in = |at: Place| areas.iter().any(|area| within(area, at));
        if self.has_notes_in(sheet, areas) {
            self.change_notes(sheet, |notes| notes.retain(|(at, _)| !is_in(*at)));
        }
    }

    pub(super) fn has_notes_in(&self, sheet: usize, areas: &[Area]) -> bool {
        self.notes(sheet).iter().any(|(at, _)| areas.iter().any(|area| within(area, *at)))
    }
}

impl LiveSheet {
    /// `cell.AddComment`. None for a sheet of which the comments aren't known.
    pub(crate) fn add_note(&self, at: Place, text: &str) -> VbaResult<Option<Note>> {
        if self.book.blocks(self.at) {
            return Err(failed(LOCKED));
        }
        if self.book.has_notes_in(self.at, &[(at.0, at.1, at.0, at.1)]) {
            return Err(crate::range::application_error());
        }
        let note = Note::new(None, text);
        Ok(self.book.change_notes(self.at, |notes| {
            notes.push((at, note.clone()));
            note
        }))
    }

    /// Changes the text of a comment, or with None deletes it.
    pub(crate) fn change_note(&self, id: u64, text: Option<&str>) {
        self.book.change_notes(self.at, |notes| match text {
            Some(text) => notes.iter_mut().filter(|(_, note)| note.id == id).for_each(|(_, note)| note.text = text.to_string()),
            None => notes.retain(|(_, note)| note.id != id),
        });
    }

    /// `comment.Visible = visible`.
    pub(crate) fn show_note(&self, id: u64, visible: bool) {
        self.book.change_notes(self.at, |notes| notes.iter_mut().filter(|(_, note)| note.id == id).for_each(|(_, note)| note.visible = visible));
    }

    /// `range.SpecialCells(xlCellTypeComments)`.
    pub(super) fn cells_with_notes(&self, wanted: &[Area]) -> Vec<Area> {
        let everywhere = matches!(wanted, [one] if is_one(*one));
        let notes = self.book.notes(self.at);
        found_in(notes.into_iter().map(|(at, _)| at).filter(|at| everywhere || wanted.iter().any(|area| within(area, *at))))
    }
}

#[cfg(test)]
mod tests {
    use crate::cells::{add_comment, comment, comments, set_note_text, CellFacts};
    use crate::error::VbaResult;
    use crate::live::{run, LiveWorkbook, SavedSheet, SheetCell};
    use crate::objects::{call, let_member};
    use crate::settings::{Settings, Workbook};
    use crate::variant::{Object, Variant};
    use codcel_calculation_engine::input::Input;
    use codcel_calculation_engine::value::Value;
    use codcel_calculation_engine::value_format::ValueFormat;

    /// Runs `check` on a sheet with 2, 1 in A1:A2 and a comment `old` in A2.
    fn with(check: impl Fn(&Variant) -> VbaResult<()>) {
        const CELLS: &[(u32, u32, SheetCell)] = &[(1, 1, SheetCell::Number(2.0)), (2, 1, SheetCell::Number(1.0))];
        let sheet = SavedSheet { name: "Data", cells: CELLS, live: &[(1, 1, 100, 100)], ..Default::default() };
        let facts = CellFacts::read("sheet\tData\t-1\nnote\t2\t1\tsomeone\told\n\
            rule\twhole\tstop\tbetween\t1111\t1\tA1\tPick\t\t\t\t2\t2\t5\t2\n\
            rule\tlist\twarning\tbetween\t0111\t\"a,b\"\t\t\t\t\t\t2\t3\t5\t3\n");
        let input = Input::new("Test", ValueFormat::default());
        let book = LiveWorkbook::new(vec![sheet], Vec::new(), facts.clone(), input, Box::new(|_, _, _, _| Box::pin(std::future::ready(Ok(Value::None)))));
        let settings = Settings { workbook: Workbook { facts: std::sync::Arc::new(crate::facts::Facts { cells: facts, ..Default::default() }), ..Workbook::default() }, ..Settings::default() };
        let outcome = run(&book, "Data", settings, &[], |settings| {
            crate::settings::enter(settings, || check(&crate::range::active_sheet()?).map(|()| Variant::Empty)).map(|_| ())
        });
        assert_eq!((outcome.error_number, outcome.error_text.as_str()), (0, ""));
    }

    fn cell(sheet: &Variant, address: &str) -> VbaResult<Variant> {
        crate::range::sheet_range(sheet, &address.into(), None)
    }

    fn texts(sheet: &Variant) -> VbaResult<Vec<(i32, String)>> {
        let list = comments(sheet)?;
        let count = crate::convert::c_lng(&call(&list, "count", vec![], vec![])?)?;
        (1..=count)
            .map(|i| {
                let one = call(&list, "item", vec![Variant::Long(i)], vec![])?;
                let row = crate::convert::c_lng(&crate::range::row(&call(&one, "parent", vec![], vec![])?)?)?;
                Ok((row, crate::convert::c_str(&call(&one, "text", vec![], vec![])?)?.to_string_lossy().to_string()))
            })
            .collect()
    }

    #[test]
    fn a_macro_adds_changes_and_deletes_comments() {
        with(|sheet| {
            assert_eq!(texts(sheet)?, [(2, "old".to_string())]);
            assert_eq!(add_comment(&cell(sheet, "A2")?, Some(&"x".into())).unwrap_err().number, 1004);
            assert_eq!(add_comment(&cell(sheet, "B1:B2")?, None).unwrap_err().number, 5);
            let new = add_comment(&cell(sheet, "A1")?, Some(&"new".into()))?;
            assert_eq!(call(&new, "text", vec!["er".into(), Variant::Long(4)], vec![])?, "newer".into());
            assert_eq!(call(&new, "text", vec!["a ".into(), Variant::Long(1), Variant::Boolean(false)], vec![])?, "a newer".into());
            assert!(call(&new, "author", vec![], vec![]).is_err());
            set_note_text(&cell(sheet, "A2")?, Some(&"i".into()), Some(&Variant::Long(1)), Some(&Variant::Long(2)))?;
            assert_eq!(texts(sheet)?, [(1, "a newer".to_string()), (2, "id".to_string())]);
            call(&new, "delete", vec![], vec![])?;
            assert_eq!(call(&new, "text", vec![], vec![]).unwrap_err().number, 1004);
            let_member(&cell(sheet, "A1:A9")?, "clearcomments", vec![], &Variant::Empty, false)?;
            assert_eq!(comment(&cell(sheet, "A2")?)?, Variant::Object(Object::Nothing));
            Ok(())
        });
    }

    #[test]
    fn a_comment_knows_those_beside_it_and_whether_it_shows() {
        with(|sheet| {
            let old = comment(&cell(sheet, "A2")?)?;
            let new = add_comment(&cell(sheet, "A1")?, Some(&"new".into()))?;
            let text = |note: &Variant| call(note, "text", vec![], vec![]);
            assert_eq!(text(&call(&new, "next", vec![], vec![])?)?, "old".into());
            assert_eq!(text(&call(&old, "previous", vec![], vec![])?)?, "new".into());
            assert_eq!(call(&old, "next", vec![], vec![])?, Variant::Object(Object::Nothing));
            assert_eq!(call(&new, "previous", vec![], vec![])?, Variant::Object(Object::Nothing));
            assert_eq!(call(&new, "visible", vec![], vec![])?, false.into());
            let_member(&new, "visible", vec![], &true.into(), false)?;
            // The box it is in looks as it likes.
            let_member(&new, "box", vec![], &false.into(), false)?;
            assert_eq!((call(&new, "visible", vec![], vec![])?, call(&old, "visible", vec![], vec![])?), (true.into(), false.into()));
            Ok(())
        });
    }

    #[test]
    fn a_macro_reads_data_validation_until_it_changes_it() {
        with(|sheet| {
            let read = |at: &str, member: &str| call(&crate::cells::validation(&cell(sheet, at)?)?, member, vec![], vec![]);
            assert_eq!((read("B2:B3", "type")?, read("C5", "type")?), (Variant::Long(1), Variant::Long(3)));
            assert_eq!((read("B2", "formula1")?, read("B2", "formula2")?, read("C3", "formula1")?), ("1".into(), "=A1".into(), "a,b".into()));
            assert_eq!((read("C2", "alertstyle")?, read("C2", "ignoreblank")?, read("B2", "inputtitle")?), (Variant::Long(2), false.into(), "Pick".into()));
            // The reference is another in this cell.
            assert!(read("B3", "formula2").is_err());
            for at in ["A1", "B1:B2", "B2:C2"] {
                assert_eq!((read(at, "type").unwrap_err().number, read(at, "errortitle")?), (1004, "".into()), "{at}");
            }
            let found = || crate::range::address(&crate::cells::special(&cell(sheet, "A1")?, &Variant::Long(-4174), None)?, None, None, None, None, None);
            assert_eq!(found()?, "$B$2:$C$5".into());
            let rule = crate::cells::validation(&cell(sheet, "B2")?)?;
            call(&rule, "delete", vec![], vec![])?;
            assert!(found().is_err() && read("B2:B3", "type").is_err());
            assert_eq!((read("B3", "type")?, read("C2", "type")?), (Variant::Long(1), Variant::Long(3)));
            Ok(())
        });
    }

    /// Excel's variable then has a copy of what was there, so its use is an error here.
    #[test]
    fn a_comment_that_was_sorted_is_asked_for_again() {
        with(|sheet| {
            let held = comment(&cell(sheet, "A2")?)?;
            let cells = cell(sheet, "A1:A2")?;
            call(&cells, "sort", vec![], vec![("key1", cell(sheet, "A1")?), ("header", Variant::Long(2))])?;
            assert!(call(&held, "text", vec![], vec![]).unwrap_err().description.contains("again"));
            assert_eq!(texts(sheet)?, [(1, "old".to_string())]);
            Ok(())
        });
    }
}
