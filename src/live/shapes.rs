//! `ws.Shapes("Button 1")` in a macro: a button's or another shape's name, text and place, as
//! the workbook was saved.

use super::moves::failed;
use super::{application_error, Area, LiveSheet};
use crate::error::{VbaError, VbaResult};
use crate::objects::{no_arguments, no_named, NO_SUCH_MEMBER, WRONG_ARGUMENTS};
use crate::variant::{Object, Sheet, Variant, Worksheet};
use std::sync::Arc;

/// An object on a sheet, as the workbook was saved.
#[derive(Debug, Clone, Copy, Default)]
pub struct SavedShape {
    pub name: &'static str,
    pub text: &'static str,
    /// The cells its corners are in. None when they aren't known, as for a shape in a group.
    pub area: Option<Area>,
}

/// What a macro has done to the shapes of a sheet.
#[derive(Debug, Clone, Default)]
pub(super) struct Changed {
    /// The cells sorted, or moved up over duplicates: Excel takes the shapes on them along.
    pub(super) sorted: Vec<Area>,
    texts: Vec<usize>,
    moved: Vec<usize>,
}

/// `ws.Shapes`, or one of them.
#[derive(Clone)]
pub struct Shape {
    sheet: Arc<dyn Sheet>,
    /// Its position in the sheet's; None for the collection.
    at: Option<usize>,
    /// The collection's name: `shapes`, `buttons` or `drawingobjects`.
    of: &'static str,
}

impl std::fmt::Debug for Shape {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        f.debug_struct("Shape").field("sheet", &self.sheet.name()).field("at", &self.at).finish()
    }
}

impl PartialEq for Shape {
    fn eq(&self, other: &Self) -> bool {
        self.at == other.at && self.sheet.name() == other.sheet.name()
    }
}

/// The collections of a sheet's shapes, `ws.Shapes` and those Excel hides.
pub(crate) const COLLECTIONS: [&str; 3] = ["shapes", "buttons", "drawingobjects"];

/// `ws.Shapes`, or with an argument `ws.Shapes(name)`.
pub(crate) fn shapes(sheet: &Worksheet, member: &str, args: Vec<Variant>, named: Vec<(&str, Variant)>) -> VbaResult<Variant> {
    let of = COLLECTIONS.into_iter().find(|name| *name == member).ok_or_else(|| VbaError::new(NO_SUCH_MEMBER))?;
    if !sheet.sheet.live().is_some_and(|live| !live.is_calculating()) {
        return Err(VbaError::new(NO_SUCH_MEMBER));
    }
    let all = Shape { sheet: sheet.sheet.clone(), at: None, of };
    if args.is_empty() && named.is_empty() { Ok(Variant::Object(Object::Shape(all))) } else { all.item(args, named) }
}

impl Shape {
    pub(crate) fn type_name(&self) -> &'static str {
        match (self.at, self.of) {
            (Some(_), "shapes") => "Shape",
            (Some(_), _) => "Button",
            (None, "shapes") => "Shapes",
            (None, "buttons") => "Buttons",
            (None, _) => "DrawingObjects",
        }
    }

    fn live(&self) -> VbaResult<&LiveSheet> {
        self.sheet.live().ok_or_else(application_error)
    }

    fn item(&self, mut args: Vec<Variant>, named: Vec<(&str, Variant)>) -> VbaResult<Variant> {
        no_named(&named)?;
        let (Some(wanted), true) = (args.pop(), args.is_empty()) else { return Err(VbaError::new(WRONG_ARGUMENTS)) };
        let wanted = match wanted {
            Variant::Object(_) => crate::range::value(&wanted)?,
            other => other,
        };
        const NOT_FOUND: &str = "The item with the specified name wasn't found.";
        let missing = |number| match self.of {
            "shapes" => VbaError::with_description(number, NOT_FOUND),
            "buttons" => failed("Unable to get the Buttons property of the Worksheet class"),
            _ => failed("Unable to get the DrawingObjects property of the Worksheet class"),
        };
        let name = match wanted {
            Variant::String(name) => name.to_string().to_lowercase(),
            // `Application.Caller` when no button runs the macro.
            Variant::Error(_) => return Err(missing(-2_147_352_571)),
            _ => return Err(failed("Codcel finds a shape by its name only, not by its number")),
        };
        let live = self.live()?;
        if live.is_copy() {
            return Err(failed("Codcel doesn't know the shapes of a sheet that was copied"));
        }
        let saved = live.book.sheets[live.at].shapes;
        let at = saved.iter().position(|shape| shape.name.to_lowercase() == name).ok_or_else(|| missing(-2_147_024_809))?;
        Ok(Variant::Object(Object::Shape(Shape { at: Some(at), ..self.clone() })))
    }

    pub(crate) fn call(&self, member: &str, args: Vec<Variant>, named: Vec<(&str, Variant)>) -> VbaResult<Variant> {
        let Some(at) = self.at else {
            return if member == "item" { self.item(args, named) } else { Err(VbaError::new(NO_SUCH_MEMBER)) };
        };
        no_arguments(args, named)?;
        let live = self.live()?;
        let saved = live.book.sheets[live.at].shapes[at];
        match member {
            "name" => Ok(saved.name.into()),
            "parent" => Ok(Variant::Object(Object::Worksheet(Worksheet { sheet: self.sheet.clone() }))),
            "text" | "caption" => {
                if live.book.state().sheets[live.at].shapes.texts.contains(&at) {
                    return Err(failed(&format!("Codcel doesn't keep the text a macro gives the shape {}", saved.name)));
                }
                Ok(saved.text.into())
            }
            "topleftcell" | "bottomrightcell" => {
                let unknown = || failed(&format!("Codcel doesn't know the cells the shape {} is on", saved.name));
                let area = saved.area.ok_or_else(unknown)?;
                {
                    let state = live.book.state();
                    let changed = &state.sheets[live.at].shapes;
                    let on = |s: &Area| area.0 <= s.2 && s.0 <= area.2 && area.1 <= s.3 && s.1 <= area.3;
                    if changed.moved.contains(&at) || changed.sorted.iter().any(on) {
                        return Err(unknown());
                    }
                }
                let sheet = Variant::Object(Object::Worksheet(Worksheet { sheet: self.sheet.clone() }));
                let (row, column) = if member == "topleftcell" { (area.0, area.1) } else { (area.2, area.3) };
                crate::range::cells(&sheet, &Variant::Long(row as i32), &Variant::Long(column as i32))
            }
            _ => Err(VbaError::new(NO_SUCH_MEMBER)),
        }
    }

    /// A change of how the shape looks, which isn't kept, of its text or of its place.
    pub(crate) fn assign(&self, member: &str) -> VbaResult<()> {
        let at = self.at.ok_or_else(|| VbaError::new(NO_SUCH_MEMBER))?;
        let live = self.live()?;
        if member == "text" {
            live.check_drawings()?;
        }
        let mut state = live.book.state();
        let changed = &mut state.sheets[live.at].shapes;
        match member {
            "text" => changed.texts.push(at),
            "place" => changed.moved.push(at),
            "look" => {}
            _ => return Err(VbaError::new(NO_SUCH_MEMBER)),
        }
        Ok(())
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::boundary::SheetCell;
    use crate::live::{run, LiveWorkbook, SavedSheet};
    use crate::objects::{call, let_member};
    use crate::{Settings, Workbook};
    use codcel_calculation_engine::input::Input;
    use codcel_calculation_engine::value::Value;
    use codcel_calculation_engine::value_format::ValueFormat;

    /// Runs `check` as the macro of the button `clicked`, with Data active.
    fn click(clicked: Option<&str>, check: impl Fn(&Variant) -> VbaResult<()>) {
        const CELLS: &[(u32, u32, SheetCell)] = &[(1, 1, SheetCell::Number(2.0)), (2, 1, SheetCell::Number(1.0))];
        const SHAPES: &[SavedShape] = &[
            SavedShape { name: "Go", text: "Run", area: Some((2, 1, 2, 2)) },
            SavedShape { name: "In a group", text: "", area: None },
            SavedShape { name: "Far", text: "", area: Some((9, 9, 9, 9)) },
        ];
        let sheet = SavedSheet { name: "Data", cells: CELLS, live: &[(1, 1, 100, 100)], shapes: SHAPES, ..Default::default() };
        let facts = crate::cells::CellFacts::default();
        let input = Input::new("Test", ValueFormat::default());
        let book = LiveWorkbook::new(vec![sheet], Vec::new(), facts, input, Box::new(|_, _, _, _| Box::pin(std::future::ready(Ok(Value::None)))));
        let workbook = Workbook { clicked: clicked.map(str::to_string), ..Workbook::default() };
        let settings = Settings { workbook, ..Settings::default() };
        let outcome = run(&book, "Data", settings, &[], |settings| {
            crate::settings::enter(settings, || check(&crate::range::active_sheet()?).map(|()| Variant::Empty)).map(|_| ())
        });
        assert_eq!((outcome.error_number, outcome.error_text.as_str()), (0, ""));
    }

    fn shape(sheet: &Variant, name: &str) -> VbaResult<Variant> {
        call(sheet, "Shapes", vec![name.into()], vec![])
    }

    #[test]
    fn the_caller_is_the_button_that_was_clicked() {
        click(Some("Go"), |sheet| {
            assert_eq!(crate::range::caller()?, "Go".into());
            let go = call(sheet, "Shapes", vec![crate::range::caller()?], vec![])?;
            let cell = call(&go, "TopLeftCell", vec![], vec![])?;
            assert_eq!(crate::range::row(&cell)?, Variant::Long(2));
            Ok(())
        });
        click(None, |sheet| {
            assert_eq!(crate::range::caller()?, Variant::Error(2023));
            assert_eq!(call(sheet, "Shapes", vec![crate::range::caller()?], vec![]).unwrap_err().number, -2_147_352_571);
            Ok(())
        });
    }

    /// Codcel doesn't follow where Excel moves a shape, or keep a new text.
    #[test]
    fn what_a_macro_changed_of_a_shape_is_not_guessed() {
        click(None, |sheet| {
            let (go, far) = (shape(sheet, "go")?, shape(sheet, "Far")?);
            assert_eq!(call(&go, "Text", vec![], vec![])?, "Run".into());
            let_member(&go, "text", vec![], &"Stop".into(), false)?;
            assert_eq!(call(&go, "Caption", vec![], vec![]).unwrap_err().number, 1004);
            // Sorting the cells a shape is on takes it along.
            let cells = crate::range::sheet_range(sheet, &"A1:A2".into(), None)?;
            call(&cells, "Sort", vec![cells.clone()], vec![])?;
            assert_eq!(call(&go, "TopLeftCell", vec![], vec![]).unwrap_err().number, 1004);
            assert!(call(&far, "TopLeftCell", vec![], vec![]).is_ok());
            let_member(&far, "place", vec![], &1.0.into(), false)?;
            assert_eq!(call(&far, "BottomRightCell", vec![], vec![]).unwrap_err().number, 1004);
            assert_eq!(call(&shape(sheet, "In a group")?, "TopLeftCell", vec![], vec![]).unwrap_err().number, 1004);
            assert_eq!(call(sheet, "Shapes", vec![Variant::Long(1)], vec![]).unwrap_err().number, 1004);
            Ok(())
        });
    }
}
