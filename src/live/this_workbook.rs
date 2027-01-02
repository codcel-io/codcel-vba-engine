//! What a macro asks of its own workbook: the folder it is in, whether it is saved, and the links it follows.

use super::calculation::on_book;
use super::LiveWorkbook;
use crate::convert::{c_bool, c_str};
use crate::error::{VbaError, VbaResult};
use crate::objects::{bind, NO_SUCH_MEMBER};
use crate::settings;
use crate::variant::{Object, Variant};

/// The methods that change the workbook, by object. `copy` of a Range changes only where it has a destination.
const OF_RANGES_NOT: &[&str] = &["copy", "select", "activate", "calculate"];
const OF_OTHERS: &[&str] = &[
    "add", "add2", "addchart", "addchart2", "addformcontrol", "addline", "addpicture", "addshape", "addtextbox", "apply", "clear", "copy", "cut",
    "delete", "fillacrosssheets", "modify", "move", "paste", "protect", "resize", "showalldata", "showlevels", "text", "unlist",
];

impl LiveWorkbook {
    /// Where the workbook is, for `ThisWorkbook.Path`: `C:\Reports`. Before the files are given, as a path in this
    /// folder is the same file as its name alone.
    pub fn give_folder(&self, folder: Option<&str>) -> Result<(), String> {
        let Some(folder) = folder.filter(|folder| !folder.trim().is_empty()) else { return Ok(()) };
        let folder = folder.trim();
        let clean = super::files::cleaned(folder);
        if crate::paths::drive(&clean).0.is_empty() || folder.contains("://") || folder.contains(['*', '?', '"', '<', '>', '|']) {
            return Err(format!("The workbook's folder is {folder:?}, not a whole path such as C:\\Reports"));
        }
        self.state().files.folder = Some(clean);
        Ok(())
    }

    /// The addresses the macro followed, in order.
    pub(super) fn links(&self) -> Vec<String> {
        self.state().links.clone()
    }
}

/// The workbook is no longer as it was saved. Excel has it so as soon as a macro tries to change it.
pub(crate) fn unsaved() {
    on_book(|book| book.state().unsaved = true);
}

/// Notes a method of an Excel object, or a property that is given a value (`assigned`), that changes the workbook.
pub(crate) fn note_change(target: &Object, member: &str, has_arguments: bool, assigned: bool) {
    let changes = match target {
        Object::Range(_) if assigned => !matches!(member, "select" | "activate" | "calculate"),
        Object::Range(_) => {
            member == "goalseek" || super::METHODS.contains(&member) && (!OF_RANGES_NOT.contains(&member) || member == "copy" && has_arguments)
        }
        Object::Worksheet(sheet) => match member {
            "select" | "activate" | "calculate" | "enableselection" | "enableautofilter" | "enableoutlining" | "enablecalculation" | "scrollarea" | "displaypagebreaks" => false,
            // Nothing where there is none.
            "unprotect" => sheet.sheet.live().is_some_and(|live| live.book.is_protected(live.at)),
            "autofiltermode" => assigned && sheet.sheet.live().is_some_and(|live| live.has_filter("")),
            _ => assigned || OF_OTHERS.contains(&member),
        },
        Object::Sort(_) | Object::List(_) | Object::Shape(_) | Object::Drawing(_) | Object::Attached(_) | Object::Name(_) => {
            !matches!(member, "select" | "activate") && (assigned || OF_OTHERS.contains(&member))
        }
        _ => false,
    };
    if changes {
        unsaved();
    }
}

fn of_macros(member: &str) -> VbaError {
    VbaError::with_description(1004, format!("A function called from a cell can't use {member} of the workbook"))
}

/// `ThisWorkbook.Path`. Without a folder given the macro stops, whatever its `On Error`: any other would be made up.
pub fn workbook_path() -> VbaResult<Variant> {
    let folder = on_book(|book| match book.state().files.folder.clone() {
        Some(folder) => Ok(folder),
        None => Err(()),
    });
    match folder {
        Some(Ok(folder)) => Ok(Variant::from(folder)),
        Some(Err(())) => Err(super::stop_with(VbaError::with_description(
            1004, "The macro uses the folder the workbook is in, and none was given: give it as workbook_folder, such as C:\\Reports",
        ))),
        None => Err(of_macros("Path")),
    }
}

/// `ThisWorkbook.FullName`.
pub fn workbook_full_name() -> VbaResult<Variant> {
    let folder = c_str(&workbook_path()?)?.to_string();
    Ok(Variant::from(format!("{folder}\\{}", settings::current(|s| s.workbook.name.clone()))))
}

/// `ThisWorkbook.Saved`.
pub fn saved() -> VbaResult<Variant> {
    on_book(|book| Variant::Boolean(!book.state().unsaved)).ok_or_else(|| of_macros("Saved"))
}

/// `ThisWorkbook.Saved = value`, and `ThisWorkbook.Save`. Nothing in a function called from a cell.
pub fn set_saved(value: &Variant) -> VbaResult<()> {
    let value = c_bool(&value.default_value())?;
    on_book(|book| book.state().unsaved = !value);
    Ok(())
}

/// `ThisWorkbook.IsAddin`.
pub fn is_addin() -> Variant {
    let name = settings::current(|s| s.workbook.name.to_lowercase());
    Variant::Boolean(name.ends_with(".xlam") || name.ends_with(".xla"))
}

/// A property of the workbook where the code only knows it when it runs; None for one that Codcel hasn't got there.
pub(crate) fn of_workbook(member: &str) -> Option<VbaResult<Variant>> {
    Some(match member {
        "name" if settings::current(|s| !s.workbook.name.is_empty()) => Ok(crate::facts::workbook_name()),
        "path" => workbook_path(),
        "fullname" => workbook_full_name(),
        "saved" => saved(),
        "readonly" => Ok(Variant::Boolean(false)),
        "isaddin" => Ok(is_addin()),
        _ => return None,
    })
}

/// `ThisWorkbook.FollowHyperlink Address, SubAddress, NewWindow, …`. A place in the workbook, `#Data!B2`, is selected.
/// Anything else isn't opened: its address is among the links of [`super::Outcome`].
pub fn follow_hyperlink(args: Vec<Variant>, named: Vec<(&str, Variant)>) -> VbaResult<()> {
    let mut slots = bind(&["address", "subaddress", "newwindow", "addhistory", "extrainfo", "method", "headerinfo"], args, named)?;
    let mut text = |at: usize| match slots[at].take().map(|value| value.default_value()) {
        None | Some(Variant::Missing) => Ok(None),
        Some(value) => c_str(&value).map(|text| Some(text.to_string())),
    };
    let address = text(0)?.ok_or_else(|| VbaError::new(crate::error::ARGUMENT_NOT_OPTIONAL))?;
    let place = text(1)?.unwrap_or_default();
    let sends = text(4)?.is_some_and(|text| !text.is_empty()) || text(6)?.is_some_and(|text| !text.is_empty());
    if on_book(|_| ()).is_none() {
        return Err(VbaError::new(NO_SUCH_MEMBER));
    }
    if address.trim().is_empty() {
        return Err(VbaError::invalid_call());
    }
    if let Some(place) = address.strip_prefix('#') {
        // Excel says nothing of a place that isn't there.
        let cells = crate::range::range_between(&crate::range::active_sheet()?, &Variant::from(place), None);
        if let Ok(cells) = cells {
            super::select::show_cells(&cells)?;
        }
        return Ok(());
    }
    if sends {
        let text = "Codcel's FollowHyperlink gives an address only, without ExtraInfo or HeaderInfo";
        return Err(super::stop_with(VbaError::with_description(1004, text)));
    }
    let link = if place.is_empty() { address } else { format!("{address}#{place}") };
    on_book(|book| book.state().links.push(link));
    Ok(())
}
