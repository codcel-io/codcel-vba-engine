//! `ws.Shapes("Button 1")` in a macro: a button's or another shape's name, text and place, as
//! the workbook was saved.

use super::charts::CHART;
use super::moves::failed;
use super::controls::{kind_of, Control, SavedControl, CONTROL_FORMAT};
use super::{application_error, Area, LiveSheet};
use crate::error::{VbaError, VbaResult};
use crate::objects::{no_arguments, no_named, NO_SUCH_MEMBER, WRONG_ARGUMENTS};
use crate::variant::{Object, Sheet, Variant, Worksheet};
use std::collections::HashMap;
use std::sync::Arc;

/// An object on a sheet, as the workbook was saved.
#[derive(Debug, Clone, Copy, Default)]
pub struct SavedShape {
    pub name: &'static str,
    pub text: &'static str,
    /// The cells its corners are in. None when they aren't known, as for a shape in a group.
    pub area: Option<Area>,
    /// Its `Type`, 0 when it isn't known.
    pub kind: i32,
    pub in_group: bool,
    /// What a form control shows, where the workbook's code asks for it.
    pub control: Option<SavedControl>,
}

/// What a macro has done to the shapes of a sheet.
#[derive(Debug, Clone, Default)]
pub(super) struct Changed {
    /// The cells sorted, or moved up over duplicates: Excel takes the shapes on them along.
    pub(super) sorted: Vec<Area>,
    texts: Vec<usize>,
    pub(super) moved: Vec<usize>,
    /// The form controls a macro read or changed.
    pub(super) controls: HashMap<usize, Control>,
}

/// `ws.Shapes`, or one of them.
#[derive(Clone)]
pub struct Shape {
    pub(super) sheet: Arc<dyn Sheet>,
    /// Its position in the sheet's; None for the collection.
    pub(super) at: Option<usize>,
    /// The collection's name: `shapes`, `buttons`, `drawingobjects`, one of form controls, or
    /// `controlformat` for that of a shape.
    pub(super) of: &'static str,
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
pub(crate) const COLLECTIONS: [&str; 11] =
    ["shapes", "buttons", "drawingobjects", "checkboxes", "dropdowns", "groupboxes", "labels", "listboxes", "optionbuttons", "scrollbars", "spinners"];

/// `ws.Shapes`, or with an argument `ws.Shapes(name)`.
pub(crate) fn shapes(sheet: &Worksheet, member: &str, args: Vec<Variant>, named: Vec<(&str, Variant)>) -> VbaResult<Variant> {
    let of = COLLECTIONS.into_iter().find(|name| *name == member).ok_or_else(|| VbaError::new(NO_SUCH_MEMBER))?;
    if !sheet.sheet.live().is_some_and(|live| !live.is_calculating()) {
        return Err(VbaError::new(NO_SUCH_MEMBER));
    }
    let all = Shape { sheet: sheet.sheet.clone(), at: None, of };
    if args.is_empty() && named.is_empty() { Ok(Variant::Object(Object::Shape(all))) } else { all.item(args, named) }
}

/// The shape of a sheet that is selected; Empty for a chart.
pub(super) fn selected(sheet: &Arc<dyn Sheet>, live: &LiveSheet, at: usize) -> Variant {
    if live.is_chart(at) {
        return Variant::Empty;
    }
    match live.book.sheets[live.at].shapes.get(at) {
        Some(_) => Variant::Object(Object::Shape(Shape::saved(sheet.clone(), at))),
        None => super::charts::of_shapes(sheet, at),
    }
}

pub(super) const NOT_FOUND: &str = "The item with the specified name wasn't found.";

impl Shape {
    pub(super) fn saved(sheet: Arc<dyn Sheet>, at: usize) -> Shape {
        Shape { sheet, at: Some(at), of: COLLECTIONS[0] }
    }

    pub(crate) fn type_name(&self) -> &'static str {
        if let Some((_, one, all)) = kind_of(self.of) {
            return if self.at.is_some() { one } else { all };
        }
        match (self.at, self.of) {
            (Some(_), CONTROL_FORMAT) => "ControlFormat",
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
        let missing = |number| match self.of {
            "shapes" => VbaError::with_description(number, NOT_FOUND),
            "buttons" => failed("Unable to get the Buttons property of the Worksheet class"),
            "drawingobjects" => failed("Unable to get the DrawingObjects property of the Worksheet class"),
            of => failed(&format!("Unable to get the {} property of the Worksheet class", kind_of(of).map_or("Shapes", |kind| kind.2))),
        };
        let name = match wanted {
            Variant::String(name) => name.to_string().to_lowercase(),
            // `Application.Caller` when no button runs the macro.
            Variant::Error(_) => return Err(missing(-2_147_352_571)),
            // Excel has the buttons of a sheet apart from its other shapes.
            number if self.of == COLLECTIONS[0] || kind_of(self.of).is_some() => {
                let place = usize::try_from(crate::convert::c_lng(&number)?).ok().and_then(|n| n.checked_sub(1));
                let all = self.items().ok_or_else(application_error)??;
                let number = if self.of == COLLECTIONS[0] { -2_147_024_809 } else { 1004 };
                let missing = || VbaError::with_description(number, "The index into the specified collection is out of bounds.");
                return place.and_then(|n| all.into_iter().nth(n)).ok_or_else(missing);
            }
            _ => return Err(failed("Codcel finds a button by its name only, not by its number")),
        };
        let live = self.live()?;
        if live.is_copy() {
            return Err(failed("Codcel doesn't know the shapes of a sheet that was copied"));
        }
        let saved = live.book.sheets[live.at].shapes;
        let at = live.drawing_named(&name, false, missing(-2_147_024_809))?;
        if let Some((kind, ..)) = kind_of(self.of) {
            match saved.get(at).map(|shape| (shape.kind, shape.control)) {
                Some((_, Some(control))) if control.kind == kind => {}
                None | Some((8, None)) => return Err(failed(&format!("Codcel doesn't know the kind of the form control {name}"))),
                _ => return Err(missing(1004)),
            }
        } else if saved.get(at).is_none_or(|shape| shape.kind == CHART) {
            return Ok(super::charts::of_shapes(&self.sheet, at));
        }
        Ok(Variant::Object(Object::Shape(Shape { at: Some(at), ..self.clone() })))
    }

    /// For `For Each`, `ws.Shapes`.
    pub(crate) fn items(&self) -> Option<VbaResult<Vec<Variant>>> {
        if self.at.is_some() {
            return None;
        }
        if let Some((kind, ..)) = kind_of(self.of) {
            let all = self.live().and_then(|live| live.controls(kind));
            let one = |at| Variant::Object(Object::Shape(Shape { at: Some(at), ..self.clone() }));
            return Some(all.map(|all| all.into_iter().map(one).collect()));
        }
        if self.of != COLLECTIONS[0] {
            return None;
        }
        let all = self.live().and_then(|live| Ok((live, live.drawings()?)));
        Some(all.map(|(live, all)| {
            let one = |at: usize| match live.book.sheets[live.at].shapes.get(at) {
                Some(shape) if shape.kind != CHART => Variant::Object(Object::Shape(Shape { at: Some(at), ..self.clone() })),
                _ => super::charts::of_shapes(&self.sheet, at),
            };
            all.into_iter().map(one).collect()
        }))
    }

    pub(crate) fn call(&self, member: &str, args: Vec<Variant>, named: Vec<(&str, Variant)>) -> VbaResult<Variant> {
        let Some(at) = self.at else {
            return match member {
                "item" => self.item(args, named),
                "count" if self.of == "shapes" => {
                    no_arguments(args, named)?;
                    Ok(Variant::Long(self.live()?.drawings()?.len() as i32))
                }
                "count" if matches!(self.of, "buttons" | "drawingobjects") => {
                    no_arguments(args, named)?;
                    let live = self.live()?;
                    let all = if self.of == "buttons" { live.buttons()? } else { live.drawings()? };
                    Ok(Variant::Long(all.len() as i32))
                }
                "parent" => {
                    no_arguments(args, named)?;
                    Ok(Variant::Object(Object::Worksheet(Worksheet { sheet: self.sheet.clone() })))
                }
                "count" => {
                    no_arguments(args, named)?;
                    let (kind, ..) = kind_of(self.of).ok_or_else(|| VbaError::new(NO_SUCH_MEMBER))?;
                    Ok(Variant::Long(self.live()?.controls(kind)?.len() as i32))
                }
                "delete" if kind_of(self.of).is_some() => {
                    no_arguments(args, named)?;
                    let (kind, ..) = kind_of(self.of).ok_or_else(|| VbaError::new(NO_SUCH_MEMBER))?;
                    let live = self.live()?;
                    live.controls(kind)?.into_iter().try_for_each(|at| live.delete_drawing(at)).map(|()| Variant::Empty)
                }
                "value" => Err(failed(&format!("Unable to get the Value property of the {} class", self.type_name()))),
                // All of them, without an error where there are none.
                "delete" if self.of == "drawingobjects" => {
                    no_arguments(args, named)?;
                    let live = self.live()?;
                    if live.book.has_notes_in(live.at, &[(1, 1, u32::MAX, u32::MAX)]) {
                        return Err(failed("Codcel's DrawingObjects.Delete can't tell whether Excel deletes the comments of the sheet"));
                    }
                    live.drawings()?.into_iter().try_for_each(|at| live.delete_drawing(at)).map(|()| Variant::Empty)
                }
                add if super::charts::ADDS.contains(&add) && self.of == "shapes" => super::charts::add_shape(&self.sheet, add, &args, &named),
                "add" if self.of == "buttons" => super::charts::add_shape(&self.sheet, "add", &args, &named),
                _ => Err(VbaError::new(NO_SUCH_MEMBER)),
            };
        };
        if matches!(member, "list" | "additem" | "removeitem") {
            // `AddItem Text:="x", Index:=1`
            no_named(&named)?;
        } else if !matches!(member, "incrementleft" | "incrementtop" | "scalewidth" | "scaleheight" | "incrementrotation" | "flip" | "zorder" | "select") {
            no_arguments(args.clone(), named)?;
        }
        let live = self.live()?;
        let saved = live.book.sheets[live.at].shapes[at];
        if live.is_gone(at) {
            return Err(failed("The shape has been deleted"));
        }
        if let Some(found) = self.control_member(live, at, member, &args) {
            return found;
        }
        match member {
            "name" => Ok(live.drawing_name(at).unwrap_or_default().as_str().into()),
            "delete" => live.delete_drawing(at).map(|()| Variant::Empty),
            "select" => live.select_drawing(at).map(|()| Variant::Empty),
            "haschart" => Ok(Variant::Long(0)),
            "type" => super::charts::type_of(saved.kind),
            "incrementleft" | "incrementtop" | "scalewidth" | "scaleheight" => self.assign("place", &Variant::Empty).map(|()| Variant::Empty),
            "incrementrotation" | "flip" | "zorder" | "pickup" | "apply" => Ok(Variant::Empty),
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
    pub(crate) fn assign(&self, member: &str, value: &Variant) -> VbaResult<()> {
        let Some(at) = self.at else {
            // `ws.CheckBoxes.Value = xlOff`
            let ("value" | "listindex", Some(Ok(all)), true) = (member, self.items(), kind_of(self.of).is_some()) else {
                self.items().filter(|_| kind_of(self.of).is_some()).transpose()?;
                return Err(VbaError::new(NO_SUCH_MEMBER));
            };
            return all.iter().try_for_each(|one| match one {
                Variant::Object(Object::Shape(one)) => one.assign(member, value),
                _ => Ok(()),
            });
        };
        let live = self.live()?;
        // `Selection.Characters.Text` and `button.OnAction`, where the code doesn't tell that it is a shape.
        let member = match member {
            "caption" | "characters.text" => "text",
            "left" | "top" | "width" | "height" => "place",
            "onaction" | "placement" | "visible" | "locked" => "look",
            part if part.contains('.') => "look",
            member => member,
        };
        if member == "text" {
            live.check_drawings()?;
        }
        if live.is_gone(at) {
            return Err(failed("The shape has been deleted"));
        }
        if let Some(done) = self.assign_control(live, at, member, value) {
            return done;
        }
        if member == "name" {
            live.check_drawings()?;
            let name = crate::convert::c_str(&value.default_value())?.to_string();
            live.book.state().sheets[live.at].drawn.names.insert(at, name);
            return Ok(());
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
        const SHAPES: &[SavedShape] = &[
            SavedShape { name: "Go", text: "Run", area: Some((2, 1, 2, 2)), ..NONE },
            SavedShape { name: "In a group", text: "", area: None, ..NONE },
            SavedShape { name: "Far", text: "", area: Some((9, 9, 9, 9)), ..NONE },
        ];
        with(SHAPES, clicked, check);
    }

    const NONE: SavedShape = SavedShape { name: "", text: "", area: None, kind: 1, in_group: false, control: None };

    fn with(shapes: &'static [SavedShape], clicked: Option<&str>, check: impl Fn(&Variant) -> VbaResult<()>) {
        const CELLS: &[(u32, u32, SheetCell)] = &[(1, 1, SheetCell::Number(2.0)), (2, 1, SheetCell::Number(1.0))];
        let sheet = SavedSheet { name: "Data", cells: CELLS, live: &[(1, 1, 100, 100)], shapes, ..Default::default() };
        let facts = crate::cells::CellFacts::read("sheet\tData\t-1\n");
        let input = Input::new("Test", ValueFormat::default());
        let book = LiveWorkbook::new(vec![sheet], Vec::new(), facts.clone(), input, Box::new(|_, _, _, _| Box::pin(std::future::ready(Ok(Value::None)))));
        let workbook = Workbook { clicked: clicked.map(str::to_string), facts: std::sync::Arc::new(crate::facts::Facts { cells: facts, ..Default::default() }), ..Workbook::default() };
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
    fn a_control_goes_with_its_linked_cell() {
        const BOX: SavedControl = SavedControl { kind: 1, link: Some("$A$1"), list: None, items: &[], value: 1, min: 0, max: 100, steps: (1, 10), first: false, multiple: false };
        const SHAPES: &[SavedShape] = &[
            SavedShape { name: "Paid", kind: 8, control: Some(BOX), ..NONE },
            SavedShape { name: "Region", kind: 8, control: Some(SavedControl { kind: 2, link: None, items: &["North", "South"], value: 2, ..BOX }), ..NONE },
        ];
        with(SHAPES, None, |sheet| {
            let of = |collection: &str, name: &str| call(sheet, collection, vec![name.into()], vec![]);
            let paid = of("CheckBoxes", "Paid")?;
            let cell = crate::range::sheet_range(sheet, &"A1".into(), None)?;
            let_member(&paid, "Value", vec![], &Variant::Long(-4146), false)?;
            assert_eq!(crate::range::value(&cell)?, Variant::Boolean(false));
            let_member(&cell, "Value", vec![], &Variant::Double(5.0), false)?;
            assert_eq!(crate::range::value(&paid)?, Variant::Double(1.0));
            let region = call(&of("Shapes", "Region")?, "ControlFormat", vec![], vec![])?;
            assert_eq!(call(&region, "List", vec![call(&region, "ListIndex", vec![], vec![])?], vec![])?, "South".into());
            call(&region, "RemoveItem", vec![Variant::Long(1)], vec![])?;
            assert_eq!(call(&region, "ListIndex", vec![], vec![])?, Variant::Long(1));
            assert_eq!(let_member(&region, "ListIndex", vec![], &Variant::Long(4), false).unwrap_err().number, 1004);
            // One of another kind, and what a check box doesn't have.
            assert_eq!(of("CheckBoxes", "Region").unwrap_err().number, 1004);
            assert_eq!(call(&paid, "ListCount", vec![], vec![]).unwrap_err().number, 438);
            // All of a kind, and all there are.
            call(&call(sheet, "CheckBoxes", vec![], vec![])?, "Delete", vec![], vec![])?;
            assert_eq!(call(&call(sheet, "Shapes", vec![], vec![])?, "Count", vec![], vec![])?, Variant::Long(1));
            call(&call(sheet, "DrawingObjects", vec![], vec![])?, "Delete", vec![], vec![])?;
            assert_eq!(call(&call(sheet, "Shapes", vec![], vec![])?, "Count", vec![], vec![])?, Variant::Long(0));
            Ok(())
        });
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

    const DRAWINGS: &[SavedShape] = &[
        SavedShape { name: "Go", ..NONE },
        SavedShape { name: "Units", kind: CHART, area: Some((1, 4, 9, 6)), ..NONE },
        SavedShape { name: "In a group", in_group: true, ..NONE },
        SavedShape { name: "Costs", kind: CHART, ..NONE },
    ];

    fn read(of: &Variant, member: &str) -> VbaResult<Variant> {
        call(of, member, vec![], vec![])
    }

    #[test]
    fn charts_are_found_named_and_deleted() {
        with(DRAWINGS, None, |sheet| {
            let charts = read(sheet, "ChartObjects")?;
            assert_eq!(read(&charts, "Count")?, Variant::Long(2));
            assert_eq!(read(&read(sheet, "Shapes")?, "Count")?, Variant::Long(3));
            let second = call(sheet, "ChartObjects", vec![Variant::Long(2)], vec![])?;
            assert_eq!(read(&second, "Name")?, "Costs".into());
            let_member(&second, "Name", vec![], &"Rates".into(), false)?;
            assert_eq!(read(&call(sheet, "ChartObjects", vec!["rates".into()], vec![])?, "Index")?, Variant::Long(2));
            assert_eq!(call(sheet, "ChartObjects", vec!["Costs".into()], vec![]).unwrap_err().number, -2_147_024_809);
            read(&shape(sheet, "Units")?, "Delete")?;
            assert_eq!(read(&charts, "Count")?, Variant::Long(1));
            assert_eq!(read(&second, "Index")?, Variant::Long(1));
            assert_eq!(call(sheet, "ChartObjects", vec![Variant::Long(2)], vec![]).unwrap_err().number, 1004);
            Ok(())
        });
    }

    /// Looks are set and not read, and a new chart's name isn't known until it gets one.
    #[test]
    fn a_new_chart_has_the_name_it_is_given() {
        with(DRAWINGS, None, |sheet| {
            let made = call(&read(sheet, "ChartObjects")?, "Add", vec![1.0.into(); 4], vec![])?;
            assert_eq!(read(&made, "Name").unwrap_err().number, 1004);
            assert_eq!(shape(sheet, "Chart 5").unwrap_err().number, 1004);
            let chart = read(&made, "Chart")?;
            let_member(&chart, "HasTitle", vec![], &true.into(), false)?;
            let_member(&read(&chart, "ChartTitle")?, "Text", vec![], &"Units".into(), false)?;
            let_member(&made, "Name", vec![], &"Made".into(), false)?;
            assert_eq!(read(&shape(sheet, "made")?, "Type")?, Variant::Long(CHART));
            Ok(())
        });
    }

    #[test]
    fn a_selected_chart_is_not_the_selection_of_cells() {
        with(DRAWINGS, None, |sheet| {
            assert_eq!(crate::live::active_chart()?, Variant::Object(Object::Nothing));
            read(&call(sheet, "ChartObjects", vec![Variant::Long(1)], vec![])?, "Activate")?;
            assert_ne!(crate::live::active_chart()?, Variant::Object(Object::Nothing));
            assert_eq!(crate::live::selection().unwrap_err().number, 1004);
            assert_eq!(crate::range::row(&crate::live::active_cell()?)?, Variant::Long(1));
            // One the macro has added is looked up while the state is read.
            let added = call(&read(sheet, "Shapes")?, "AddChart2", vec![], vec![])?;
            read(&added, "Select")?;
            assert_ne!(crate::live::active_chart()?, Variant::Object(Object::Nothing));
            read(&crate::range::sheet_range(sheet, &"B2".into(), None)?, "Select")?;
            assert_eq!(crate::live::active_chart()?, Variant::Object(Object::Nothing));
            assert!(crate::live::selection().is_ok());
            Ok(())
        });
    }

    #[test]
    fn cells_that_differ_from_one_are_found() {
        with(&[], None, |sheet| {
            let cells = |address: &str| crate::range::sheet_range(sheet, &address.into(), None);
            for (address, value) in [("A1:C1", "Fig"), ("B1", "FIG"), ("C1", "Pear"), ("A2:B2", "5")] {
                let_member(&cells(address)?, "Value", vec![], &value.into(), false)?;
            }
            let found = |by_row: bool| crate::cells::differences(&cells("A1:C2")?, &cells("A1")?, by_row);
            let address = |of: Variant| crate::range::address(&of, None, None, None, None, None);
            assert_eq!(address(found(true)?)?, "$C$1:$C$2".into());
            assert_eq!(address(found(false)?)?, "$A$2:$C$2".into());
            assert_eq!(crate::cells::differences(&cells("A1:B1")?, &cells("A1")?, true).unwrap_err().number, 1004);
            Ok(())
        });
    }

    /// `Selection` is the shape selected where something is changed of it, and no cells where it is read.
    #[test]
    fn a_macro_adds_and_changes_a_button() {
        with(DRAWINGS, None, |sheet| {
            let button = call(&read(sheet, "Buttons")?, "Add", vec![1.0.into(); 4], vec![])?;
            for (member, value) in [("OnAction", "Go"), ("Caption", "Run"), ("Name", "btnRun"), ("characters.text", "Run")] {
                let_member(&button, member, vec![], &value.into(), false)?;
            }
            assert_eq!(read(&shape(sheet, "BTNRUN")?, "Type")?, Variant::Long(8));
            read(&button, "Select")?;
            assert!(crate::live::selection().is_err());
            read(&crate::live::selected()?, "Delete")?;
            assert!(shape(sheet, "btnRun").is_err());
            // One of the workbook.
            read(&shape(sheet, "Go")?, "Select")?;
            let_member(&crate::live::selected()?, "font.bold", vec![], &true.into(), false)?;
            let_member(&crate::live::selected()?, "Name", vec![], &"Start".into(), false)?;
            assert_eq!(read(&shape(sheet, "Start")?, "Name")?, "Start".into());
            // A chart's selection is its area.
            read(&shape(sheet, "Units")?, "Select")?;
            assert!(crate::live::selected().is_err());
            let control = |kind: i32| call(&read(sheet, "Shapes")?, "AddFormControl", vec![kind.into()], vec![]);
            assert!(control(0).is_ok() && control(1).is_err());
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
            assert_eq!(read(&call(sheet, "Shapes", vec![Variant::Long(1)], vec![])?, "Name")?, "Go".into());
            assert_eq!(call(sheet, "Shapes", vec![Variant::Long(9)], vec![]).unwrap_err().number, -2_147_024_809);
            assert_eq!(call(sheet, "Buttons", vec![Variant::Long(1)], vec![]).unwrap_err().number, 1004);
            Ok(())
        });
    }
}
