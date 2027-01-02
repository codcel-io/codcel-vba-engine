// SPDX-FileCopyrightText: Copyright (c) 2026 Codcel
// SPDX-License-Identifier: MIT OR Apache-2.0
//
// This file is part of Codcel (https://codcel.io).
// See LICENSE-MIT and LICENSE-APACHE in the project root.

//! `Range.Validation.Value`: whether a cell has what its rule of data validation allows.

use std::cmp::Ordering;

use super::{place, Area, Place, Rule, UNKNOWN_RULES};
use crate::error::{VbaError, VbaResult};
use crate::range;
use crate::variant::{Object, Range, Variant, Worksheet};

fn refused(formula: &str) -> VbaError {
    VbaError::with_description(1004, format!("Codcel can't work out the Validation.Value of a rule with ={formula}"))
}

/// Of several cells Excel looks at the first. One without a rule is valid, and one with an error value never is.
pub(super) fn is_valid(range: &Range) -> VbaResult<bool> {
    let target = Variant::Object(Object::Range(range.clone()));
    let place = place(&target)?;
    let at = crate::live::areas_of(&place.range)?.first().map(|area| (area.0, area.1)).ok_or_else(range::application_error)?;
    let has = |area: &Area| area.0 <= at.0 && at.0 <= area.2 && area.1 <= at.1 && at.1 <= area.3;
    if place.cells.without_rules.iter().any(has) {
        return Err(VbaError::with_description(1004, UNKNOWN_RULES));
    }
    let Some(rule) = place.cells.rules.iter().find(|rule| rule.areas.iter().any(has)) else { return Ok(true) };
    let value = range::value2(&range::area_of(&place.sheet, (at.0, at.1, at.0, at.1))?)?;
    Checked { place: &place, rule, at }.allows(&value)
}

/// A value the rule compares with.
enum Bound {
    Blank,
    Of(Variant),
}

struct Checked<'a> {
    place: &'a Place<'a>,
    rule: &'a Rule,
    at: (u32, u32),
}

impl Checked<'_> {
    fn allows(&self, value: &Variant) -> VbaResult<bool> {
        let (kind, ignores_blanks) = (self.rule.kinds[0].as_str(), self.rule.flags[0]);
        match value {
            Variant::Error(_) => return Ok(false),
            Variant::Empty if ignores_blanks => return Ok(true),
            _ => {}
        }
        match kind {
            "none" => Ok(true),
            "list" => self.is_listed(value),
            "custom" => Err(refused(&self.rule.formulas[0])),
            "textLength" => {
                let length = shown(value)?.encode_utf16().count();
                self.compares(&Variant::Double(length as f64))
            }
            _ => {
                let value = match value {
                    Variant::String(_) => return Ok(false),
                    Variant::Empty => &Variant::Double(0.0),
                    value => value,
                };
                if kind == "whole" && matches!(value, Variant::Double(n) if n.fract() != 0.0) {
                    return Ok(false);
                }
                self.compares(value)
            }
        }
    }

    /// Whether a number or a logical is as the operator and its bounds say.
    fn compares(&self, value: &Variant) -> VbaResult<bool> {
        let operator = self.rule.kinds[2].as_str();
        let count = if matches!(operator, "between" | "notBetween") { 2 } else { 1 };
        let mut orders = Vec::new();
        for formula in &self.rule.formulas[..count] {
            let bound = match self.bound(formula)? {
                // A blank cell is no bound, as a blank cell of the rule may stay.
                Bound::Blank if self.rule.flags[0] => return Ok(true),
                Bound::Blank => Variant::Double(0.0),
                Bound::Of(bound) => bound,
            };
            orders.push(compare(value, &bound).ok_or_else(|| refused(formula))?);
        }
        let first = orders[0];
        Ok(match operator {
            "between" => first.is_ge() && orders[1].is_le(),
            "notBetween" => first.is_lt() || orders[1].is_gt(),
            "equal" => first.is_eq(),
            "notEqual" => first.is_ne(),
            "greaterThan" => first.is_gt(),
            "lessThan" => first.is_lt(),
            "greaterThanOrEqual" => first.is_ge(),
            "lessThanOrEqual" => first.is_le(),
            _ => return Err(refused(&self.rule.formulas[0])),
        })
    }

    fn bound(&self, formula: &str) -> VbaResult<Bound> {
        let text = formula.trim();
        if let Ok(number) = text.parse::<f64>() {
            return Ok(Bound::Of(Variant::Double(number)));
        }
        let (cells, _) = self.cells(text)?;
        match range::value2(&cells)? {
            Variant::Empty => Ok(Bound::Blank),
            Variant::Array(_) | Variant::Error(_) => Err(refused(text)),
            value => Ok(Bound::Of(value)),
        }
    }

    /// Whether `value` is in the list: of texts in the rule, which are compared as they are written, or of cells.
    fn is_listed(&self, value: &Variant) -> VbaResult<bool> {
        let formula = self.rule.formulas[0].trim();
        if let Some(list) = formula.strip_prefix('"').and_then(|f| f.strip_suffix('"')) {
            let (list, value) = (list.replace("\"\"", "\""), shown(value)?);
            return Ok(*value.trim() != *"" && list.split(',').any(|item| item.trim() == value.trim()));
        }
        let (cells, is_name) = self.cells(formula)?;
        let items = match range::value2(&cells)? {
            Variant::Array(array) => array.items,
            one => vec![one],
        };
        // With a blank cell among those of a name, Excel allows anything.
        if is_name && self.rule.flags[0] && items.iter().any(|item| matches!(item, Variant::Empty)) {
            return Ok(true);
        }
        Ok(items.iter().any(|item| match (item, value) {
            (Variant::String(a), Variant::String(b)) => a.to_string_lossy().to_lowercase() == b.to_string_lossy().to_lowercase(),
            (Variant::Double(a), Variant::Double(b)) => a == b,
            (Variant::Boolean(a), Variant::Boolean(b)) => a == b,
            _ => false,
        }))
    }

    /// The cells a formula of the rule is, seen from the cell, and whether a name gives them.
    fn cells(&self, text: &str) -> VbaResult<(Variant, bool)> {
        let text = text.trim();
        if self.place.has_other_references(text) {
            return Err(VbaError::with_description(1004, "Codcel can't work out the Validation.Value of a rule that refers to cells once a macro has moved cells or renamed sheets"));
        }
        let own = Variant::Object(Object::Worksheet(Worksheet { sheet: self.place.sheet.clone() }));
        let (sheet, address) = match text.rsplit_once('!') {
            None => (own.clone(), text),
            Some((name, address)) => {
                let name = name.strip_prefix('\'').and_then(|n| n.strip_suffix('\'')).map_or(name.to_string(), |n| n.replace("''", "'"));
                (range::worksheet(&Variant::from(name)).map_err(|_| refused(text))?, address)
            }
        };
        if let (Some(area), Variant::Object(Object::Worksheet(on))) = (range::area_in(address), &sheet) {
            let area = self.seen(area, address).ok_or_else(|| refused(text))?;
            return Ok((range::area_of(&on.sheet, area)?, false));
        }
        let is_word = |c: char| c.is_alphanumeric() || matches!(c, '_' | '.' | '\\' | '?');
        if address.is_empty() || !address.chars().all(is_word) {
            return Err(refused(text));
        }
        let name = Variant::from(address);
        let found = crate::facts::name(Some(&sheet), &name).or_else(|_| crate::facts::name(None, &name));
        let cells = found.and_then(|name| crate::facts::refers_to_range(&name)).map_err(|_| refused(text))?;
        Ok((cells, true))
    }

    /// The cells an address is from this cell: it is written as the rule's first cell has it.
    fn seen(&self, area: Area, address: &str) -> Option<Area> {
        let first = self.rule.areas[0];
        let by = (i64::from(self.at.0) - i64::from(first.0), i64::from(self.at.1) - i64::from(first.1));
        let (from, to) = address.split_once(':').unwrap_or((address, address));
        // Whether the column and the row of an end move.
        let moves = |end: &str| {
            let is_fixed = end.starts_with('$');
            let end = end.trim_start_matches('$');
            let has_column = end.starts_with(|c: char| c.is_ascii_alphabetic());
            let row = end.trim_start_matches(|c: char| c.is_ascii_alphabetic());
            if has_column { (!is_fixed, !row.is_empty() && !row.starts_with('$')) } else { (false, !is_fixed) }
        };
        let ((left, top), (right, bottom)) = (moves(from), moves(to));
        if !(left || top || right || bottom) {
            return Some(area);
        }
        // Which cell the address is written for isn't known of a rule of several areas.
        if self.rule.areas.len() > 1 && by != (0, 0) {
            return None;
        }
        let line = |at: u32, is_moved: bool, by: i64| u32::try_from(i64::from(at) + if is_moved { by } else { 0 }).ok().filter(|at| *at > 0);
        Some((line(area.0, top, by.0)?, line(area.1, left, by.1)?, line(area.2, bottom, by.0)?, line(area.3, right, by.1)?))
    }
}

/// A value as a text, as the worksheet has it.
fn shown(value: &Variant) -> VbaResult<String> {
    Ok(match value {
        Variant::Boolean(on) => if *on { "TRUE" } else { "FALSE" }.to_string(),
        Variant::Empty => String::new(),
        value => crate::convert::c_str(value)?.to_string_lossy().to_string(),
    })
}

/// The order of a number or a logical to a bound, as the worksheet has it: numbers, texts, logicals.
fn compare(value: &Variant, bound: &Variant) -> Option<Ordering> {
    let rank = |v: &Variant| match v {
        Variant::Double(_) => Some(0),
        Variant::String(_) => Some(1),
        Variant::Boolean(_) => Some(2),
        _ => None,
    };
    match (value, bound) {
        (Variant::Double(a), Variant::Double(b)) => a.partial_cmp(b),
        (Variant::Boolean(a), Variant::Boolean(b)) => Some(a.cmp(b)),
        _ => Some(rank(value)?.cmp(&rank(bound)?)),
    }
}

#[cfg(test)]
mod tests {
    use crate::cells::CellFacts;
    use crate::boundary::SheetCell;
    use crate::error::VbaResult;
    use crate::live::{run, LiveWorkbook, SavedSheet};
    use crate::objects::let_member;
    use crate::settings::{Settings, Workbook};
    use crate::variant::Variant;
    use codcel_calculation_engine::input::Input;
    use codcel_calculation_engine::value::Value;
    use codcel_calculation_engine::value_format::ValueFormat;

    /// Runs `check` on a sheet with 5, 1, x in A1:A3 and 4, 2 in B1:B2.
    fn with(check: impl Fn(&Variant) -> VbaResult<()>) {
        const CELLS: &[(u32, u32, SheetCell)] = &[
            (1, 1, SheetCell::Number(5.0)), (2, 1, SheetCell::Number(1.0)), (3, 1, SheetCell::Text("x")),
            (1, 2, SheetCell::Number(4.0)), (2, 2, SheetCell::Number(2.0)),
        ];
        let sheet = SavedSheet { name: "Data", cells: CELLS, live: &[(1, 1, 100, 100)], ..Default::default() };
        let facts = CellFacts::read("sheet\tData\t-1\n\
            rule\tdecimal\tstop\tgreaterThan\t1111\tB1\t\t\t\t\t\t1\t1\t3\t1\n\
            rule\tcustom\tstop\tbetween\t1111\tB1>3\t\t\t\t\t\t1\t2\t4\t2\n\
            rule\tlist\tstop\tbetween\t1111\tOFFSET(A1,0,0,2)\t\t\t\t\t\t1\t3\t2\t3\n");
        let input = Input::new("Test", ValueFormat::default());
        let book = LiveWorkbook::new(vec![sheet], Vec::new(), facts.clone(), input, Box::new(|_, _, _, _| Box::pin(std::future::ready(Ok(Value::None)))));
        let settings = Settings { workbook: Workbook { facts: std::sync::Arc::new(crate::facts::Facts { cells: facts, ..Default::default() }), ..Workbook::default() }, ..Settings::default() };
        let outcome = run(&book, "Data", settings, &[], |settings| {
            crate::settings::enter(settings, || check(&crate::range::active_sheet()?).map(|()| Variant::Empty)).map(|_| ())
        });
        assert_eq!((outcome.error_number, outcome.error_text.as_str()), (0, ""));
    }

    #[test]
    fn a_rule_is_seen_from_its_cell() {
        with(|sheet| {
            let valid = |address: &str| {
                let cell = crate::range::sheet_range(sheet, &address.into(), None)?;
                crate::range::value(&crate::cells::validation(&cell)?)
            };
            // 5 > B1, 1 > B2, and a text that isn't a number.
            assert_eq!([valid("A1")?, valid("A2")?, valid("A3")?], [true, false, false].map(Variant::Boolean));
            let b2 = crate::range::sheet_range(sheet, &"B2".into(), None)?;
            let_member(&b2, "value", vec![], &Variant::Double(0.5), false)?;
            assert_eq!(valid("A2")?, Variant::Boolean(true));
            // Of a formula only what needs no calculation is known.
            assert!(valid("B1").unwrap_err().description.contains("=B1>3"));
            assert_eq!(valid("B4")?, Variant::Boolean(true));
            let c1 = crate::range::sheet_range(sheet, &"C1".into(), None)?;
            assert_eq!(valid("C1")?, Variant::Boolean(true));
            let_member(&c1, "value", vec![], &Variant::Double(5.0), false)?;
            assert!(valid("C1").unwrap_err().description.contains("OFFSET"));
            Ok(())
        });
    }
}
