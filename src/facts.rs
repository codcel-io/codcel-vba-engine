//! What the workbook's file says besides its cells, for converted code: its
//! name, tables, defined names and sheets' code names, and the formulas given
//! to `Evaluate`.

use std::sync::Arc;

use crate::boundary::name_reference;
use crate::convert::{c_lng, c_str};
use crate::error::{VbaError, VbaResult};
use crate::objects::NO_SUCH_MEMBER;
use crate::range;
use crate::regional::DateOrder;
use crate::settings;
use crate::tables::Table;
use crate::variant::{Object, Sheet, Variant};

/// The same for every call in a project.
#[derive(Debug, Clone, Default, PartialEq)]
pub struct Facts {
    pub tables: Vec<Table>,
    /// The defined names and what each refers to, without `=`. One local to a
    /// sheet is written `Sheet!Name`.
    pub names: Vec<(String, String)>,
    /// The sheets' names and their code names.
    pub code_names: Vec<(String, String)>,
    /// The formulas given to `Evaluate`, without `=`: the first is row 1,
    /// column 1 of each sheet of [`crate::Workbook::evaluated`].
    pub formulas: Vec<String>,
    /// What the file says of the cells besides their values, for code that asks.
    pub cells: crate::cells::CellFacts,
}

/// The start of the name of a sheet that holds, for a sheet of the workbook,
/// the formulas `Evaluate` is given. No sheet's own name can have a colon.
pub const EVALUATED: &str = "Evaluate: ";

fn facts() -> Arc<Facts> {
    settings::current(|s| s.workbook.facts.clone())
}

/// `ThisWorkbook.Name`.
pub fn workbook_name() -> Variant {
    settings::current(|s| Variant::from(s.workbook.name.as_str()))
}

/// `ws.CodeName`.
pub fn code_name(target: &Variant) -> VbaResult<Variant> {
    let Variant::Object(Object::Worksheet(sheet)) = target else {
        return Err(if matches!(target, Variant::Object(o) if *o != Object::Nothing) {
            VbaError::new(NO_SUCH_MEMBER)
        } else {
            range::not_a_range(target)
        });
    };
    // Excel gives a new sheet its code name later, once the editor asks for it.
    if crate::live::is_new(sheet.sheet.key()) {
        if sheet.sheet.live().is_some_and(|live| live.is_copy()) {
            return Err(VbaError::with_description(1004, "Codcel doesn't know the CodeName Excel gives a copied sheet"));
        }
        return Ok(Variant::from(""));
    }
    let facts = facts();
    let found = facts.code_names.iter().find(|(tab, _)| tab == sheet.sheet.key());
    let (_, code) = found.ok_or_else(|| VbaError::with_description(1004, "The sheet's code name is not known"))?;
    Ok(Variant::from(code.as_str()))
}

/// A defined name of the workbook, by its place in [`Facts::names`].
#[derive(Debug, Clone, PartialEq)]
pub struct Name {
    name: String,
    refers_to: String,
}

impl Name {
    /// `Rates`, `'My Data'!Rates`.
    pub(crate) fn name(&self) -> Variant {
        Variant::from(name_shown(&self.name))
    }

    pub(crate) fn delete(&self) -> VbaResult<()> {
        crate::live::delete_name(&self.name)
    }

    pub(crate) fn assign(&self, member: &str, value: &Variant) -> VbaResult<()> {
        match member {
            "refersto" | "value" | "referstolocal" => crate::live::redefine(&self.name, value, false),
            "referstor1c1" => crate::live::redefine(&self.name, value, true),
            // Whether the user sees it.
            "visible" | "comment" => Ok(()),
            _ => Err(VbaError::with_description(1004, format!("Codcel can't change a name's {member}"))),
        }
    }

    /// `n.Comment`.
    pub(crate) fn comment(&self) -> Variant {
        Variant::from(facts().cells.name_comment(&self.name))
    }

    /// `n.Index`: its place among all the names of the workbook.
    pub(crate) fn index(&self) -> VbaResult<Variant> {
        let all = names(None)?;
        let count = c_lng(&crate::objects::call(&all, "count", Vec::new(), Vec::new())?)?;
        for at in 1..=count {
            if matches!(crate::cells::nth(&all, &Variant::Long(at), false)?, Variant::Object(Object::Name(name)) if name.name.eq_ignore_ascii_case(&self.name)) {
                return Ok(Variant::Long(at));
            }
        }
        Err(VbaError::new(1004))
    }

    /// `n.Parent`: the workbook, or the sheet it belongs to.
    pub(crate) fn parent(&self) -> VbaResult<Variant> {
        let Some((on, _)) = self.name.rsplit_once('!') else { return Ok(Variant::Object(Object::Workbook)) };
        let found = settings::current(|s| s.workbook.sheets.iter().find(|sheet| sheet.key().eq_ignore_ascii_case(on)).cloned());
        match found {
            Some(sheet) => Ok(Variant::Object(Object::Worksheet(crate::variant::Worksheet { sheet }))),
            None => range::worksheet(&Variant::from(on)),
        }
    }

    pub(crate) fn refers_to(&self) -> Variant {
        // As the file writes newer functions and the parameters of LAMBDA.
        let text = ["_xlfn.", "_xlws.", "_xlpm."].iter().fold(self.refers_to.clone(), |text, mark| text.replace(mark, ""));
        Variant::from(format!("={text}"))
    }
}

/// What Excel shows of a name of its own, which the file marks: `Data!_xlnm.Print_Area`.
fn shown(name: &str) -> String {
    name.replacen("_xlnm.", "", 1)
}

/// The same with its sheet as Excel writes it: `'My Data'!Rates`.
pub(crate) fn name_shown(name: &str) -> String {
    match name.rsplit_once('!') {
        Some((sheet, name)) => format!("{}!{}", crate::live::sheet_shown(sheet), shown(name)),
        None => shown(name),
    }
}

/// `ThisWorkbook.Names` and `sheet.Names` in a macro, in Excel's order: by name, and of the same ones those of sheets first.
pub fn names(sheet: Option<&Variant>) -> VbaResult<Variant> {
    let on = match sheet {
        None => None,
        Some(Variant::Object(Object::Worksheet(sheet))) => Some(sheet.sheet.key().to_lowercase()),
        Some(other) => return Err(range::not_a_range(other)),
    };
    let facts = facts();
    let (added, places) = crate::live::names_added(&facts.names)?;
    let place = |name: &str| name.rsplit_once('!').map_or(usize::MAX, |(sheet, _)| places.iter().position(|known| known.eq_ignore_ascii_case(sheet)).unwrap_or(places.len()));
    let mut all: Vec<&str> = facts.names.iter().map(|(name, _)| name.as_str()).chain(added.iter().map(String::as_str)).collect();
    all.retain(|name| !crate::live::is_name_gone(name) && on.as_ref().is_none_or(|on| name.rsplit_once('!').is_some_and(|(sheet, _)| sheet.to_lowercase() == *on)));
    let bare = |name: &str| shown(name.rsplit('!').next().unwrap_or(name));
    all.sort_by(|a, b| crate::collate::compare(&bare(a), &bare(b), false).then_with(|| place(a).cmp(&place(b))));
    let found = crate::objects::new_collection();
    for name in all {
        crate::objects::call(&found, "add", vec![named_as(&facts, name)?], Vec::new())?;
    }
    Ok(found)
}

/// `r.Name` of a Range.
pub fn name_of_cells(target: &Variant) -> VbaResult<Variant> {
    range::name(target)
}

/// `r.Name`: the name of exactly these cells, of several the first in the order of `ThisWorkbook.Names`. Error 1004 for
/// cells without one.
pub(crate) fn name_of(range: &crate::variant::Range) -> VbaResult<Variant> {
    let held = range::current(range)?;
    let (Some(sheet), areas) = (held.sheet.as_ref(), crate::live::areas_of(&held)?) else { return Err(range::application_error()) };
    let facts = facts();
    // What a macro changed, and the names of one range as they are now.
    let now = crate::live::names_now(sheet.key());
    let is_in_now = |name: &str| now.as_ref().is_some_and(|now| now.iter().any(|(own, ..)| own.eq_ignore_ascii_case(name)));
    let is_of = |refers_to: &str| {
        name_reference(refers_to).is_some_and(|(on, address)| {
            on.eq_ignore_ascii_case(sheet.key()) && address.split(',').map(range::area_in).collect::<Option<Vec<_>>>().is_some_and(|own| own == areas)
        })
    };
    let saved = facts.names.iter().filter(|(name, refers_to)| !is_in_now(name) && is_of(refers_to) && !crate::live::is_name_gone(name));
    let of_now = now.iter().flatten().filter(|(_, is_here, area)| *is_here && areas == [*area]).map(|(name, ..)| name.as_str());
    let bare = |name: &str| shown(name.rsplit('!').next().unwrap_or(name));
    let first = saved.map(|(name, _)| name.as_str()).chain(of_now).min_by(|a, b| {
        crate::collate::compare(&bare(a), &bare(b), false).then_with(|| b.contains('!').cmp(&a.contains('!')))
    });
    named_as(&facts, first.ok_or_else(range::application_error)?)
}

/// The name that is written so in [`Facts::names`], or that a macro added.
fn named_as(facts: &Facts, name: &str) -> VbaResult<Variant> {
    if !name.contains('!') {
        return self::name(None, &Variant::from(name));
    }
    let Some((_, refers_to)) = facts.names.iter().find(|(saved, _)| saved == name) else {
        // One of a copy that a macro made.
        let (sheet, own) = name.rsplit_once('!').ok_or_else(|| VbaError::new(1004))?;
        let made = settings::current(|s| s.workbook.sheets.iter().find_map(|given| given.live()?.sheet_called(sheet)));
        let sheet = made.ok_or_else(|| VbaError::new(1004))?;
        return self::name(Some(&Variant::Object(Object::Worksheet(crate::variant::Worksheet { sheet }))), &Variant::from(own));
    };
    Ok(Variant::Object(Object::Name(Name { name: name.to_string(), refers_to: refers_to.clone() })))
}

/// `ThisWorkbook.Names("Rates")`; `sheet.Names("Rates")`: the sheet's own first.
pub fn name(sheet: Option<&Variant>, index: &Variant) -> VbaResult<Variant> {
    let index = index.default_value();
    if matches!(index, Variant::Integer(_) | Variant::Long(_) | Variant::Double(_) | Variant::Byte(_)) {
        let names = names(sheet)?;
        return crate::cells::nth(&names, &index, false);
    }
    let wanted = c_str(&index)?.to_string().to_lowercase();
    let own = match sheet {
        None => None,
        Some(Variant::Object(Object::Worksheet(w))) => Some(format!("{}!{wanted}", w.name().to_lowercase())),
        Some(other) => return Err(range::not_a_range(other)),
    };
    // One of a copy that a macro made.
    if let Some(Variant::Object(Object::Worksheet(w))) = sheet {
        if let Some((name, area)) = w.sheet.live().and_then(|live| live.own_name(&wanted)) {
            let sheet = crate::live::sheet_shown(w.name());
            let refers_to = format!("{sheet}!{}", range::absolute_address(area));
            return Ok(Variant::Object(Object::Name(Name { name: format!("{}!{name}", w.name()), refers_to })));
        }
    }
    let facts = facts();
    let find = |wanted: &str| facts.names.iter().find(|(name, _)| shown(&name.to_lowercase()) == wanted && !(name.contains('!') && crate::live::is_name_gone(name)));
    let found = match own {
        Some(own) => find(&own),
        None => find(&wanted),
    };
    // A macro may have moved its cells, added or deleted it.
    let of_book = found.map(|(name, _)| name.as_str()).or_else(|| sheet.is_none().then_some(wanted.as_str()));
    let of_book = of_book.filter(|name| !name.contains('!'));
    let live = settings::current(|s| s.workbook.sheets.iter().find_map(|sheet| sheet.live().map(|live| {
        of_book.map(|name| (live.named_now(name), live.is_name_deleted(name)))
    })));
    match live.flatten() {
        Some((Some((name, sheet, area)), _)) => {
            let refers_to = format!("{}!{}", crate::live::sheet_shown(sheet.name()), range::absolute_address(area));
            return Ok(Variant::Object(Object::Name(Name { name, refers_to })));
        }
        Some((None, true)) => return Err(VbaError::new(1004)),
        _ => {}
    }
    let (name, refers_to) = found.ok_or_else(|| VbaError::new(1004))?;
    Ok(Variant::Object(Object::Name(Name { name: name.clone(), refers_to: refers_to.clone() })))
}

fn named(target: &Variant) -> VbaResult<&Name> {
    match target {
        Variant::Object(Object::Name(name)) => Ok(name),
        Variant::Object(object) if *object != Object::Nothing => Err(VbaError::new(NO_SUCH_MEMBER)),
        other => Err(range::not_a_range(other)),
    }
}

/// `n.RefersTo`: `=Data!$A$1:$B$3`.
pub fn refers_to(target: &Variant) -> VbaResult<Variant> {
    named(target).map(Name::refers_to)
}

/// `n.RefersToRange`: error 1004 for a constant or a formula.
pub fn refers_to_range(target: &Variant) -> VbaResult<Variant> {
    let name = named(target)?;
    let (sheet, address) = name_reference(&name.refers_to).ok_or_else(|| VbaError::new(1004))?;
    range::sheet_range(&range::worksheet(&Variant::from(sheet))?, &Variant::from(address), None)
}

/// `Application.DecimalSeparator` (3), `ThousandsSeparator` (4).
/// `Application.InchesToPoints`.
pub fn inches_to_points(length: &Variant) -> VbaResult<Variant> {
    Ok(Variant::Double(crate::convert::c_dbl(&length.default_value())? * 72.0))
}

/// `Application.CentimetersToPoints`.
pub fn centimeters_to_points(length: &Variant) -> VbaResult<Variant> {
    Ok(Variant::Double(crate::convert::c_dbl(&length.default_value())? * (72.0 / 2.54)))
}

pub fn separator(which: i32) -> Variant {
    international(&Variant::Long(which)).unwrap_or_default()
}

/// `Application.International`, for the settings of the workbook's locale
/// that are known.
pub fn international(index: &Variant) -> VbaResult<Variant> {
    let locales = settings::locales();
    let regional = &locales.vba;
    let text = |t: &str| Variant::from(t);
    Ok(match c_lng(index)? {
        3 => text(&regional.decimal),
        4 => text(&regional.group),
        // xlListSeparator: Windows gives the semicolon where the comma is taken.
        5 => text(if regional.decimal == "," { ";" } else { "," }),
        12 => text("{"),
        13 => text("}"),
        15 => text(";"),
        17 => text(&regional.date_separator),
        18 => text(&regional.time_separator),
        25 => text(&regional.currency_symbol),
        37 => Variant::Boolean(regional.currency_before),
        32 => Variant::Long(match regional.date_order {
            DateOrder::MonthDayYear => 0,
            DateOrder::DayMonthYear => 1,
            DateOrder::YearMonthDay => 2,
        }),
        _ => return Err(VbaError::invalid_call()),
    })
}

/// What `Evaluate` gives for a name or table there isn't: the value `#NAME?`.
pub fn range_or_error(found: VbaResult<Variant>) -> VbaResult<Variant> {
    match found {
        Err(e) if e.number == 1004 => Ok(Variant::Error(2029)),
        other => other,
    }
}

/// `Evaluate` in a macro of a text that is put together while it runs.
pub fn evaluate_built(sheet: Option<&Variant>, text: &Variant) -> VbaResult<Variant> {
    let of_cells;
    let text = match text {
        Variant::Object(_) => {
            of_cells = range::value(text)?;
            &of_cells
        }
        text => text,
    };
    evaluate(sheet, &crate::convert::to_text(text)?.to_string())
}

/// `Evaluate("SUM(A1:A3)")` on `sheet`, or the calling cell's: the value of
/// the cell the formula was given. A row is an array of one dimension.
pub fn evaluate(sheet: Option<&Variant>, formula: &str) -> VbaResult<Variant> {
    let active;
    let sheet = match sheet {
        Some(sheet) => sheet,
        None => {
            active = range::active_sheet()?;
            &active
        }
    };
    let Variant::Object(Object::Worksheet(sheet)) = sheet else { return Err(VbaError::new(NO_SUCH_MEMBER)) };
    if let Some(live) = sheet.sheet.live().filter(|live| !live.is_calculating()) {
        return live.evaluate(formula);
    }
    let held = format!("{EVALUATED}{}", sheet.sheet.key());
    let cells: Option<Arc<dyn Sheet>> =
        settings::current(|s| s.workbook.evaluated.iter().find(|e| e.name().eq_ignore_ascii_case(&held)).cloned());
    let row = facts().formulas.iter().position(|f| f == formula);
    let (Some(cells), Some(row)) = (cells, row) else {
        return Err(VbaError::with_description(1004, format!("Evaluate(\"{formula}\"): the function wasn't given its value")));
    };
    Ok(match cells.cell(row as u32 + 1, 1)? {
        Variant::Empty => Variant::Double(0.0),
        // A formula gives a date as its number.
        Variant::Date(date) => Variant::Double(date),
        // The cells of an area: an array of values.
        Variant::Object(Object::Range(area)) => crate::worksheet_arrays::rows_of(area.values),
        value => value,
    })
}
