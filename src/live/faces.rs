//! How cells look once a macro has changed it: fills, fonts and how texts are aligned. What the workbook was saved
//! with is in the facts, and number formats are in `search`.

use super::moves::{LAST_COLUMN, LAST_ROW};
use super::shift::Shift;
use super::{within, Area, LiveSheet, LiveWorkbook, Place, MOST_CELLS};
use crate::cells::{Color, Style, AUTOMATIC, NONE};
use crate::convert::{c_bool, c_dbl, c_str};
use crate::error::{VbaError, VbaResult};
use crate::variant::Variant;
use std::collections::HashMap;

/// What isn't known of how a cell looks, in `Style::unknown`.
pub(crate) const FILL: u8 = 1;
pub(crate) const PATTERN: u8 = 2;
pub(crate) const INK: u8 = 4;
pub(crate) const FONT: u8 = 8;
pub(crate) const ALIGNMENT: u8 = 16;
/// Whether its text was typed after a `'`.
pub(crate) const PREFIX: u8 = 32;
pub(crate) const ALL: u8 = FILL | PATTERN | INK | FONT | ALIGNMENT | PREFIX;

const SOLID: i32 = 1;
/// `xlPattern…`, but for the gradients.
const PATTERNS: [i32; 18] = [SOLID, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, -4121, -4124, -4125, -4126, -4128, -4162, -4166];
const UNDERLINES: [i32; 5] = [NONE, 2, 4, 5, -4119];
const HORIZONTAL: [i32; 8] = [1, 5, 7, -4108, -4117, -4130, -4131, -4152];
const VERTICAL: [i32; 5] = [-4107, -4108, -4117, -4130, -4160];

/// More cells than these are changed as an area.
const FEW: u64 = 2000;

#[derive(Debug, Clone, PartialEq)]
pub(crate) enum Change {
    Fill(Color),
    NoFill,
    Pattern(i32),
    /// `Interior.TintAndShade`, and that of the font.
    Tint(f64),
    /// `Interior.ThemeColor`: the colours of the theme aren't known.
    Theme,
    Ink(Color),
    InkTint(f64),
    Bold(bool),
    Italic(bool),
    /// `Font.FontStyle`: bold and italic.
    Style(bool, bool),
    Underline(i32),
    Strikethrough(bool),
    Size(f64),
    Name(String),
    Horizontal(i32),
    Vertical(i32),
    Wrap(bool),
    /// Text is typed after a `'`, which Excel keeps with the formats.
    Prefix,
    /// As a new cell looks.
    Clear,
    /// The style Hyperlink, which leaves the fill.
    Link,
    /// It looks in some other way.
    Forget(u8),
}

impl Change {
    fn apply(&self, style: &mut Style, normal: &Style) {
        let known = match self {
            Change::Fill(color) => {
                style.fill = *color;
                if style.pattern == NONE {
                    style.pattern = SOLID;
                }
                FILL
            }
            Change::NoFill => {
                (style.fill, style.pattern) = (Color::default(), NONE);
                FILL | PATTERN
            }
            Change::Pattern(pattern) => {
                style.pattern = *pattern;
                PATTERN
            }
            Change::Tint(tint) => return style.unknown |= if style.fill.tint == *tint { 0 } else { FILL },
            Change::InkTint(tint) => return style.unknown |= if style.font.tint == *tint { 0 } else { INK },
            Change::Theme => {
                if style.pattern == NONE {
                    style.pattern = SOLID;
                }
                return style.unknown |= FILL;
            }
            Change::Ink(color) => {
                style.font = *color;
                INK
            }
            Change::Bold(on) => return style.bold = *on,
            Change::Italic(on) => return style.italic = *on,
            Change::Style(bold, italic) => return (style.bold, style.italic) = (*bold, *italic),
            Change::Underline(kind) => return style.underline = *kind,
            Change::Strikethrough(on) => return style.strikethrough = *on,
            Change::Size(size) => return style.size = *size,
            Change::Name(name) => return style.name.clone_from(name),
            Change::Horizontal(way) => return style.horizontal = *way,
            Change::Vertical(way) => return style.vertical = *way,
            Change::Wrap(on) => return style.wrap = *on,
            Change::Prefix => {
                style.quoted = true;
                PREFIX
            }
            Change::Clear => {
                *style = normal.clone();
                ALL
            }
            Change::Link => {
                let own = std::mem::replace(style, normal.clone());
                (style.fill, style.pattern, style.horizontal, style.vertical, style.wrap) = (own.fill, own.pattern, own.horizontal, own.vertical, own.wrap);
                style.underline = 2;
                style.unknown = (own.unknown & !FONT) | INK;
                return;
            }
            Change::Forget(what) => return style.unknown |= what,
        };
        style.unknown &= !known;
    }
}

/// What a filter or a sort by colour looks for.
#[derive(Debug, Clone, Copy, PartialEq)]
pub(super) enum Shade {
    /// A solid fill of a colour.
    Fill(u32),
    NoFill,
    Ink(u32),
    AutomaticInk,
    /// No cell has it.
    None,
}

impl Shade {
    /// The colour of a fill, or of a font, as `Color` gives it.
    pub(super) fn of(font: bool, color: f64) -> Shade {
        let rgb = color_of(color).rgb.unwrap_or_default();
        if font { Shade::Ink(rgb) } else { Shade::Fill(rgb) }
    }

    fn is_of(self, style: &Style) -> bool {
        // The first dark colour of the theme is what a font has that is given none.
        let is_automatic = style.font.rgb.is_none() || (style.font.theme == Some(1) && style.font.tint == 0.0);
        match self {
            Shade::Fill(rgb) => style.pattern == SOLID && style.fill.rgb == Some(rgb),
            Shade::NoFill => style.pattern == NONE,
            Shade::Ink(rgb) => !is_automatic && style.font.rgb == Some(rgb),
            Shade::AutomaticInk => is_automatic,
            Shade::None => false,
        }
    }

    fn needs(self) -> u8 {
        match self {
            Shade::Fill(_) => FILL | PATTERN,
            Shade::NoFill => PATTERN,
            Shade::Ink(_) | Shade::AutomaticInk => INK,
            Shade::None => 0,
        }
    }
}

/// The colour `Color` gives, which has red in the lowest byte.
pub(super) fn color_of(value: f64) -> Color {
    let given = value as i64 as u32 & 0xFF_FFFF;
    Color { rgb: Some((given & 255) << 16 | given & 0xFF00 | given >> 16), ..Color::default() }
}

/// What `r.Interior.Color = value` and its like change, by `interior`, `font`, `characters` or nothing and the
/// property. None for what no macro can read here.
fn change_of(part: &str, member: &str, value: &Variant, palette: impl Fn(i32) -> Option<u32>) -> VbaResult<Option<Change>> {
    let value = &value.default_value();
    let number = c_dbl(value).ok().filter(|_| !matches!(value, Variant::Null | Variant::Empty));
    let whole = number.map(|n| n.round_ties_even() as i32);
    let flag = c_bool(value).ok().filter(|_| !matches!(value, Variant::Null));
    let one_of = |known: &[i32]| whole.filter(|n| known.contains(n));
    let of_index = |index: i32| palette(index).map(|rgb| Color { rgb: Some(rgb), index: Some(index), ..Color::default() });
    let (made, of) = match (part, member) {
        ("interior", "color") => {
            let change = number.and_then(|n| match n as i64 {
                -4142 => Some(Change::NoFill),
                -4105 => None,
                _ => Some(Change::Fill(color_of(n))),
            });
            (change, FILL | PATTERN)
        }
        ("interior", "colorindex") => match whole {
            Some(0 | NONE) => (Some(Change::NoFill), 0),
            Some(AUTOMATIC) => (Some(Change::Fill(Color::default())), 0),
            Some(index) => (Some(Change::Fill(of_index(index).ok_or_else(|| VbaError::new(9))?)), 0),
            None => (None, FILL | PATTERN),
        },
        ("interior", "pattern") if whole == Some(NONE) => (Some(Change::NoFill), 0),
        ("interior", "pattern") => (one_of(&PATTERNS).map(Change::Pattern), FILL | PATTERN),
        ("interior", "themecolor") => (Some(Change::Theme), 0),
        ("interior", "tintandshade") => (number.map(Change::Tint), FILL),
        ("interior", "patterncolor" | "patterncolorindex" | "patternthemecolor" | "patterntintandshade" | "invertifnegative") => return Ok(None),
        ("interior", _) => (None, FILL | PATTERN),
        ("font", "color") => (number.filter(|n| *n != f64::from(AUTOMATIC)).map(|n| Change::Ink(color_of(n))), INK),
        ("font", "colorindex") if whole == Some(AUTOMATIC) => (Some(Change::Ink(Color::default())), 0),
        ("font", "colorindex") => (whole.and_then(of_index).map(Change::Ink), INK),
        ("font", "tintandshade") => (number.map(Change::InkTint), INK),
        ("font", "themecolor") => (None, INK),
        ("font", "bold") => (flag.map(Change::Bold), FONT),
        ("font", "italic") => (flag.map(Change::Italic), FONT),
        ("font", "strikethrough") => (flag.map(Change::Strikethrough), FONT),
        ("font", "underline") => match value {
            Variant::Boolean(on) => (Some(Change::Underline(if *on { 2 } else { NONE })), 0),
            _ => (one_of(&UNDERLINES).map(Change::Underline), FONT),
        },
        ("font", "fontstyle") => {
            let style = c_str(value).ok().map(|text| text.to_string().to_lowercase());
            let known = style.as_deref().and_then(|style| match style {
                "regular" => Some((false, false)),
                "bold" => Some((true, false)),
                "italic" => Some((false, true)),
                "bold italic" => Some((true, true)),
                _ => None,
            });
            (known.map(|(bold, italic)| Change::Style(bold, italic)), FONT)
        }
        ("font", "size") => (number.filter(|n| (1.0..=409.0).contains(n)).map(Change::Size), FONT),
        ("font", "name") => (c_str(value).ok().filter(|name| !name.to_string().is_empty()).map(|name| Change::Name(name.to_string())), FONT),
        ("font", "superscript" | "subscript" | "shadow" | "outlinefont" | "background") => return Ok(None),
        ("font", _) => (None, FONT),
        ("characters", _) => (None, INK | FONT),
        (_, "horizontalalignment") => (one_of(&HORIZONTAL).map(Change::Horizontal), ALIGNMENT),
        (_, "verticalalignment") => (one_of(&VERTICAL).map(Change::Vertical), ALIGNMENT),
        (_, "wraptext") => (flag.map(Change::Wrap), ALIGNMENT),
        (_, "indentlevel" | "shrinktofit" | "addindent" | "orientation" | "readingorder") => (None, ALIGNMENT),
        _ => return Ok(None),
    };
    Ok(Some(made.unwrap_or(Change::Forget(of))))
}

/// The cells of a sheet whose looks the macro has changed.
#[derive(Debug, Clone, Default)]
pub(super) struct Faces {
    /// The latest looks of each.
    cells: HashMap<Place, Style>,
    /// What changed in many cells at once, the latest last. `cells` have these changes in them already.
    broad: Vec<(Area, Change)>,
    /// The furthest row and column changed, those of whole columns and rows aside.
    last: Place,
}

impl Faces {
    fn is_empty(&self) -> bool {
        self.cells.is_empty() && self.broad.is_empty()
    }

    fn reach(&mut self, area: Area) {
        // A whole row or column goes on as it starts.
        let of = |first: u32, last: u32, most: u32| if last == most { first } else { last };
        self.last = (self.last.0.max(of(area.0, area.2, LAST_ROW)), self.last.1.max(of(area.1, area.3, LAST_COLUMN)));
    }

    /// Cells were inserted or deleted.
    pub(super) fn shift(&mut self, shift: &Shift) {
        let places = |area: Area| (area.0..=area.2).flat_map(move |row| (area.1..=area.3).map(move |column| (row, column)));
        let cells = std::mem::take(&mut self.cells);
        let moved = |at: Place, style: Style| shift.pieces((at.0, at.1, at.0, at.1)).into_iter().flat_map(places).map(move |at| (at, style.clone()));
        self.cells = cells.into_iter().flat_map(|(at, style)| moved(at, style)).collect();
        let broad = std::mem::take(&mut self.broad);
        self.broad = broad.into_iter().flat_map(|(area, change)| shift.pieces(area).into_iter().map(move |area| (area, change.clone()))).collect();
        self.last = (0, 0);
        let reached: Vec<Area> = self.cells.keys().map(|at| (at.0, at.1, at.0, at.1)).chain(self.broad.iter().map(|(area, _)| *area)).collect();
        reached.into_iter().for_each(|area| self.reach(area));
    }
}

/// The number formats and the looks that cells give others.
#[derive(Default)]
pub(super) struct Carried {
    pub(super) formats: Vec<(Area, String)>,
    pub(super) faces: Vec<(Place, Style)>,
}

impl LiveWorkbook {
    /// Whether some cell of the sheet doesn't look as a new one.
    fn has_faces(&self, sheet: usize) -> bool {
        !self.state().sheets[sheet].faces.is_empty() || self.shown_facts(|facts| !facts.styled(self.sheets[sheet].name).is_empty() || facts.has_styled_lines(self.sheets[sheet].name))
    }

    /// How a cell looks now.
    pub(super) fn face(&self, sheet: usize, at: Place) -> Style {
        let state = self.state();
        let faces = &state.sheets[sheet].faces;
        if let Some(style) = faces.cells.get(&at) {
            return style.clone();
        }
        let name = self.sheets[sheet].name;
        self.shown_facts(|facts| {
            let mut style = facts.face(name, at);
            if !faces.broad.is_empty() {
                let normal = facts.normal(name);
                faces.broad.iter().filter(|(area, _)| within(area, at)).for_each(|(_, change)| change.apply(&mut style, &normal));
            }
            style
        })
    }

    /// Whether each of the cells has a colour.
    pub(super) fn have_shade(&self, sheet: usize, shade: Shade, cells: impl Iterator<Item = Place>) -> VbaResult<Vec<bool>> {
        let has = |at: Place| {
            let style = self.face(sheet, at);
            if style.unknown & shade.needs() != 0 {
                return Err(super::moves::failed("Codcel doesn't know the colours of the cells after what the macro did"));
            }
            Ok(shade.is_of(&style))
        };
        cells.map(has).collect()
    }

    pub(super) fn change_faces(&self, sheet: usize, area: Area, change: &Change) {
        let name = self.sheets[sheet].name;
        let normal = self.shown_facts(|facts| facts.normal(name));
        let count = u64::from(area.2 - area.0 + 1) * u64::from(area.3 - area.1 + 1);
        if count <= FEW {
            for at in super::arrays::cells_of(area) {
                let mut style = self.face(sheet, at);
                change.apply(&mut style, &normal);
                self.state().sheets[sheet].faces.cells.insert(at, style);
            }
            return self.state().sheets[sheet].faces.reach(area);
        }
        let mut state = self.state();
        let faces = &mut state.sheets[sheet].faces;
        if *change == Change::Clear {
            faces.broad.retain(|(old, _)| !(within(&area, (old.0, old.1)) && within(&area, (old.2, old.3))));
            faces.cells.retain(|at, _| !within(&area, *at));
        } else {
            faces.cells.iter_mut().filter(|(at, _)| within(&area, **at)).for_each(|(_, style)| change.apply(style, &normal));
        }
        faces.broad.push((area, change.clone()));
        faces.reach(area);
    }

    /// The looks that cells of `sheet` give others of `target`, which may be the same.
    pub(super) fn faces_of(&self, sheet: usize, target: usize, cells: impl Iterator<Item = (Place, Place)>) -> Vec<(Place, Style)> {
        if !self.has_faces(sheet) && (sheet == target || !self.has_faces(target)) {
            return Vec::new();
        }
        cells.map(|(from, to)| (to, self.face(sheet, from))).collect()
    }

    pub(super) fn bring_faces(&self, sheet: usize, brought: Vec<(Place, Style)>) {
        let mut state = self.state();
        let faces = &mut state.sheets[sheet].faces;
        for (at, style) in brought {
            faces.reach((at.0, at.1, at.0, at.1));
            faces.cells.insert(at, style);
        }
    }

    /// How the cells of `area` look where they all look the same or the last one as a new cell does, which rows added
    /// to a table take.
    pub(super) fn face_of_all(&self, sheet: usize, area: Area) -> Option<Style> {
        let normal = self.shown_facts(|facts| facts.normal(self.sheets[sheet].name));
        if !self.has_faces(sheet) {
            return Some(normal);
        }
        let last = self.face(sheet, (area.2, area.3));
        let all = last.looks_as(&normal) || super::arrays::cells_of(area).all(|at| self.face(sheet, at).looks_as(&last));
        all.then_some(last)
    }

    pub(super) fn clear_faces(&self, sheet: usize, area: Area) {
        if self.has_faces(sheet) && area.0 <= area.2 && area.1 <= area.3 {
            self.change_faces(sheet, area, &Change::Clear);
        }
    }

    /// How the cells of `area` look isn't known.
    pub(super) fn forget_faces(&self, sheet: usize, area: Area) {
        if self.has_faces(sheet) {
            self.change_faces(sheet, area, &Change::Forget(ALL));
        }
    }

    /// All cells of a merged area look as one of them did, of which those of `block` do already.
    pub(super) fn face_whole(&self, sheet: usize, area: Area, block: Area, style: Style) {
        if area == block || !self.has_faces(sheet) {
            return;
        }
        if u64::from(area.2 - area.0 + 1) * u64::from(area.3 - area.1 + 1) > MOST_CELLS {
            return self.forget_faces(sheet, area);
        }
        self.bring_faces(sheet, super::arrays::cells_of(area).map(|at| (at, style.clone())).collect());
    }

    /// `r.Interior.Color = value` and its like, by `part` and the property.
    pub(super) fn paint(&self, sheet: usize, areas: &[Area], (part, member): (&str, &str), value: &Variant) -> VbaResult<()> {
        let name = self.sheets[sheet].name;
        let Some(change) = change_of(part, member, value, |index| self.shown_facts(|facts| facts.in_palette(name, index)))? else { return Ok(()) };
        // Of a merged area only the cells that are asked for.
        areas.iter().for_each(|area| self.change_faces(sheet, *area, &change));
        Ok(())
    }
}

impl LiveSheet {
    /// Makes the text of a cell bold, as Excel's subtotals have it.
    pub(super) fn embolden(&self, at: Place) {
        self.book.change_faces(self.at, (at.0, at.1, at.0, at.1), &Change::Bold(true));
    }

    /// How a cell looks now.
    pub(crate) fn face(&self, row: u32, column: u32) -> Style {
        self.book.face(self.at, (row, column))
    }

    /// The last row and column whose looks a macro changed.
    pub(crate) fn last_face(&self) -> Place {
        self.book.state().sheets[self.at].faces.last
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn change(part: &str, member: &str, value: impl Into<Variant>) -> Option<Change> {
        change_of(part, member, &value.into(), |index| (index == 3).then_some(255)).unwrap_or_default()
    }

    #[test]
    fn a_property_is_read_as_the_change_it_makes() {
        assert_eq!(change("font", "bold", true), Some(Change::Bold(true)));
        assert_eq!(change("font", "underline", true), Some(Change::Underline(2)));
        assert_eq!(change("font", "fontstyle", "Bold Italic"), Some(Change::Style(true, true)));
        assert_eq!(change("font", "color", 255.0), Some(Change::Ink(color_of(255.0))));
        assert_eq!(change("cells", "horizontalalignment", -4108.0), Some(Change::Horizontal(-4108)));
    }

    #[test]
    fn what_is_not_known_is_forgotten_and_what_does_not_count_is_no_change() {
        assert_eq!(change("font", "themecolor", 2.0), Some(Change::Forget(INK)));
        assert_eq!(change("font", "size", 1000.0), Some(Change::Forget(FONT)));
        assert_eq!(change("cells", "horizontalalignment", 3.0), Some(Change::Forget(ALIGNMENT)));
        assert_eq!(change("font", "shadow", true), None);
        assert_eq!(change("interior", "patterncolor", 5.0), None);
    }
}
