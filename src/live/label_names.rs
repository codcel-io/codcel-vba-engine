// SPDX-FileCopyrightText: Copyright (c) 2026 Codcel
// SPDX-License-Identifier: MIT OR Apache-2.0
//
// This file is part of Codcel (https://codcel.io).
// See LICENSE-MIT and LICENSE-APACHE in the project root.

//! `r.CreateNames Top, Left, Bottom, Right`: names for cells, made from the labels beside them.

use super::moves::{areas, failed};
use super::names::is_name;
use super::{Area, LiveSheet, Place};
use crate::convert::c_bool;
use crate::error::VbaResult;
use crate::objects::bind;
use crate::variant::{Range, Sheet, Variant};

const NOT_VALID: &str = "This selection isn't valid. Make sure the copy and paste areas don't overlap unless they are the same size and shape.";

/// The name Excel makes from a label; None where nothing is left of it, and an error for characters whose treatment
/// isn't known.
fn name_of(label: &str) -> Result<Option<String>, char> {
    let stays = |c: char| c.is_alphanumeric() || matches!(c, '_' | '.' | '?');
    if let Some(c) = label.chars().find(|c| *c == '\\' || !c.is_ascii() && !c.is_alphanumeric()) {
        return Err(c);
    }
    let trimmed = label.trim_matches(|c: char| !stays(c));
    if trimmed.is_empty() {
        return Ok(None);
    }
    let name: String = trimmed.chars().map(|c| if stays(c) { c } else { '_' }).collect();
    let starts = name.starts_with(|c: char| c.is_alphabetic() || c == '_');
    let lower = name.to_ascii_lowercase();
    if !starts {
        return Ok(Some(format!("_{name}")));
    }
    if matches!(lower.as_str(), "r" | "c" | "rc" | "true" | "false") {
        return Ok(Some(format!("{name}_")));
    }
    if is_name(&name) || name.chars().count() > 255 {
        return Ok(Some(name));
    }
    // `R2C3` gets it in front, and `AB12` after it.
    let digits = |text: &str| text.trim_start_matches(|c: char| c.is_ascii_digit()).to_string();
    let after_row = lower.strip_prefix('r').map_or_else(|| lower.clone(), digits);
    let is_r1c1 = after_row.strip_prefix('c').map_or(after_row.clone(), digits).is_empty();
    Ok(Some(if is_r1c1 { format!("_{name}") } else { format!("{name}_") }))
}

impl LiveSheet {
    /// The label a cell holds: a text, or a date as it is shown. Numbers and the like aren't labels.
    fn label(&self, at: Place) -> VbaResult<Option<String>> {
        Ok(match self.cell(at.0, at.1)? {
            Variant::String(text) if !text.is_empty() => Some(text.to_string_lossy()),
            Variant::Date(_) => Some(self.text_of(at)?),
            _ => None,
        })
    }

    pub(super) fn create_names(&self, range: &Range, args: Vec<Variant>, named: Vec<(&str, Variant)>) -> VbaResult<()> {
        let slots = bind(&["top", "left", "bottom", "right"], args, named)?;
        for area in areas(range)? {
            self.create_names_of(area, &slots)?;
        }
        Ok(())
    }

    fn create_names_of(&self, area: Area, slots: &[Option<Variant>]) -> VbaResult<()> {
        let (rows, columns) = (area.2 - area.0 + 1, area.3 - area.1 + 1);
        // What isn't given goes by the second cell of the edge, of a table with several rows and columns.
        let is_label = |at: Place| self.label(at).map(|label| label.is_some());
        let guessed_top = columns > 1 && is_label((area.0, area.1 + 1))? || columns == 1 && rows > 1 && is_label((area.0, area.1))?;
        let guessed_left = rows > 1 && is_label((area.0 + 1, area.1))? || rows == 1 && columns > 1 && is_label((area.0, area.1))?;
        let (guessed_top, guessed_left) = (guessed_top && rows > 1, guessed_left && columns > 1);
        let guesses = [
            guessed_top,
            guessed_left,
            rows > 1 && !guessed_top && is_label((area.2, area.1 + u32::from(columns > 1)))?,
            columns > 1 && !guessed_left && is_label((area.0 + u32::from(rows > 1), area.3))?,
        ];
        let mut edges = [false; 4];
        for (edge, (given, guess)) in edges.iter_mut().zip(slots.iter().zip(guesses)) {
            *edge = match given.as_ref().filter(|value| **value != Variant::Missing) {
                Some(value) => c_bool(&value.default_value())?,
                None => guess,
            };
        }
        let [top, left, bottom, right] = edges;
        if !edges.contains(&true) {
            return Ok(());
        }
        let inside = (area.0 + u32::from(top), area.1 + u32::from(left), area.2 - u32::from(bottom), area.3 - u32::from(right));
        if inside.0 > inside.2 || inside.1 > inside.3 {
            return Err(failed(NOT_VALID));
        }
        // The labels of an edge name their row or column, and one in a corner of two edges all cells inside.
        let used = self.extent().unwrap_or_default();
        let is_inside = |line: u32, first: u32, last: u32| (first..=last).contains(&line);
        let along_row = |row: u32| {
            (area.1..=area.3.min(used.1)).map(move |column| {
                let cells = if is_inside(column, inside.1, inside.3) { (inside.0, column, inside.2, column) } else { inside };
                ((row, column), cells)
            })
        };
        let along_column = |column: u32| {
            (area.0..=area.2.min(used.0)).map(move |row| {
                let cells = if is_inside(row, inside.0, inside.2) { (row, inside.1, row, inside.3) } else { inside };
                ((row, column), cells)
            })
        };
        // Of labels that give the same name the last one counts.
        let mut labels: Vec<(Place, Area)> = Vec::new();
        labels.extend(top.then(|| along_row(area.0)).into_iter().flatten());
        labels.extend(left.then(|| along_column(area.1)).into_iter().flatten());
        labels.extend(bottom.then(|| along_row(area.2)).into_iter().flatten());
        labels.extend(right.then(|| along_column(area.3)).into_iter().flatten());
        let mut names: Vec<(String, Area)> = Vec::new();
        for (at, cells) in labels {
            let Some(label) = self.label(at)? else { continue };
            let refused = |why: &str| failed(&format!("Codcel can't make a name from the label {label}{why}"));
            let Some(name) = name_of(&label).map_err(|c| refused(&format!(": it has a {c}")))? else { continue };
            if name.chars().count() > 255 {
                return Err(refused(": it is too long"));
            }
            if matches!(name.to_ascii_lowercase().as_str(), "print_area" | "print_titles" | "criteria" | "extract" | "database") {
                return Err(refused(", which Excel uses itself"));
            }
            names.retain(|(other, _)| other.to_lowercase() != name.to_lowercase());
            names.push((name, cells));
        }
        for (name, cells) in names {
            // Excel then adds one that belongs to this sheet.
            if self.book.names().get(&name.to_lowercase()).is_some_and(|there| there.sheet != self.at) {
                return Err(failed(&format!("Codcel can't add the name {name} to the sheet: the workbook has it for cells of another sheet")));
            }
            self.book.name_cells(&name, self.at, cells)?;
        }
        Ok(())
    }
}

#[cfg(test)]
mod tests {
    use super::name_of;

    #[test]
    fn labels_become_names_as_in_excel() {
        for (label, name) in [
            ("Net price", "Net_price"), ("Q1", "Q1_"), ("AB12", "AB12_"), ("XFD1", "XFD1_"), ("XFE1", "XFE1"), ("2026", "_2026"),
            ("Qty (kg)", "Qty__kg"), ("% margin", "margin"), ("Cost/unit", "Cost_unit"), ("R", "R_"), ("C", "C_"), ("r1c1", "_r1c1"),
            ("R2", "_R2"), ("C5", "_C5"), ("RC", "RC_"), ("TRUE", "TRUE_"), ("Total:", "Total"), (" lead", "lead"), ("a  b", "a__b"),
            ("what?", "what?"), ("a.b", "a.b"), (".a", "_.a"), ("a, b", "a__b"), ("caf\u{e9}", "caf\u{e9}"), ("_x", "_x"), ("1st", "_1st"),
            ("--a", "a"), ("a-", "a"), ("a_", "a_"), ("a @ b", "a___b"), ("Q1 sales", "Q1_sales"), ("1.5", "_1.5"), ("12/5/2026x", "_12_5_2026x"),
        ] {
            assert_eq!(name_of(label), Ok(Some(name.to_string())), "{label}");
        }
        assert_eq!(name_of("-"), Ok(None));
        assert_eq!(name_of("\u{20ac} x"), Err('\u{20ac}'));
    }
}
