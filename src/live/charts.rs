//! Charts, and other drawings a macro adds: which there are, their names, and whether one is selected. How they look
//! isn't kept: what a macro sets of it is passed over, and reading it is an error.

use super::moves::failed;
use super::shapes::{Shape, NOT_FOUND};
use super::{application_error, LiveSheet};
use crate::convert::{c_bool, c_lng, c_str};
use crate::error::{VbaError, VbaResult};
use crate::objects::{bind, no_arguments, no_named, NO_SUCH_MEMBER};
use crate::settings;
use crate::variant::{Object, Sheet, Variant, Worksheet};
use std::collections::{BTreeSet, HashMap};
use std::sync::Arc;

/// What a macro has done to the drawings of a sheet. Each is known by its place among those saved, or after them.
#[derive(Debug, Clone, Default)]
pub(super) struct Drawn {
    /// The `Type` of those a macro added.
    added: Vec<i32>,
    pub(super) gone: BTreeSet<usize>,
    pub(super) names: HashMap<usize, String>,
    /// The one that is selected in place of cells.
    pub(super) active: Option<usize>,
}

/// What of a drawing an object is.
#[derive(Debug, Clone, Copy, PartialEq)]
enum What {
    /// `ws.ChartObjects`.
    All,
    /// A `ChartObject`.
    Frame,
    /// A shape that a macro added, or a chart as one of `ws.Shapes`.
    Shape,
    /// `co.Chart`.
    Chart,
    /// Anything in them: an axis, a series, a font.
    Part,
}

/// `ws.ChartObjects`, one of them, or a part of it.
#[derive(Clone)]
pub struct Drawing {
    sheet: Arc<dyn Sheet>,
    at: usize,
    what: What,
}

impl std::fmt::Debug for Drawing {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        f.debug_struct("Drawing").field("sheet", &self.sheet.name()).field("at", &self.at).field("what", &self.what).finish()
    }
}

impl PartialEq for Drawing {
    fn eq(&self, other: &Self) -> bool {
        self.at == other.at && self.what == other.what && self.what != What::Part && self.sheet.name() == other.sheet.name()
    }
}

/// `msoChart`.
pub(super) const CHART: i32 = 3;

/// The members of `ws.Shapes` that add a drawing.
pub(super) const ADDS: [&str; 12] =
    ["addformcontrol", "addchart", "addchart2", "addshape", "addtextbox", "addpicture", "addpicture2", "addline", "addconnector", "addlabel", "addtexteffect", "addcurve"];

/// `shape.Type`.
pub(super) fn type_of(kind: i32) -> VbaResult<Variant> {
    if kind == 0 { Err(failed("Codcel doesn't know the Type of this shape")) } else { Ok(Variant::Long(kind)) }
}

/// What a drawing does that Codcel can't follow.
const REFUSED: [&str; 14] =
    ["copy", "cut", "duplicate", "copypicture", "location", "move", "export", "exportasfixedformat", "zorder", "bringtofront", "sendtoback", "group", "ungroup", "regroup"];

/// `ws.ChartObjects`, or with an argument `ws.ChartObjects(1)`.
pub(crate) fn chart_objects(sheet: &Worksheet, args: Vec<Variant>, named: Vec<(&str, Variant)>) -> VbaResult<Variant> {
    if !sheet.sheet.live().is_some_and(|live| !live.is_calculating()) {
        return Err(VbaError::new(NO_SUCH_MEMBER));
    }
    let all = Drawing { sheet: sheet.sheet.clone(), at: 0, what: What::All };
    if args.is_empty() && named.is_empty() { Ok(object(all)) } else { all.item(args, named) }
}

/// `ActiveChart`: Nothing unless the macro has selected a chart.
pub fn active_chart() -> VbaResult<Variant> {
    let sheet = settings::current(|s| s.workbook.active.clone()).filter(|s| s.live().is_some_and(|live| !live.is_calculating()));
    let Some(sheet) = sheet.and_then(|s| s.live().and_then(LiveSheet::active)) else { return Ok(Variant::Object(Object::Nothing)) };
    let active = sheet.live().and_then(|live| {
        let selected = live.book.state().sheets[live.at].drawn.active;
        selected.filter(|at| live.is_chart(*at))
    });
    Ok(active.map_or(Variant::Object(Object::Nothing), |at| object(Drawing { sheet: sheet.clone(), at, what: What::Chart })))
}

fn object(drawing: Drawing) -> Variant {
    Variant::Object(Object::Drawing(drawing))
}

fn unknown_look() -> VbaError {
    failed("Codcel doesn't keep how charts and shapes look, so a macro can't read it")
}

impl LiveSheet {
    /// Whether the sheet's drawing `at` is a chart. The state must not be locked.
    pub(super) fn is_chart(&self, at: usize) -> bool {
        let saved = self.book.sheets[self.at].shapes;
        match saved.get(at) {
            Some(shape) => shape.kind == CHART,
            None => self.added_kind(at) == CHART,
        }
    }

    pub(super) fn added_kind(&self, at: usize) -> i32 {
        let saved = self.book.sheets[self.at].shapes.len();
        self.book.state().sheets[self.at].drawn.added.get(at - saved).copied().unwrap_or_default()
    }

    /// How many drawings there have been, those deleted too.
    pub(super) fn drawing_count(&self) -> usize {
        self.book.sheets[self.at].shapes.len() + self.book.state().sheets[self.at].drawn.added.len()
    }

    /// The members of `ws.Shapes`, in order. Excel has the comments among them.
    pub(super) fn drawings(&self) -> VbaResult<Vec<usize>> {
        if self.is_copy() || self.book.facts.has_notes(self.book.sheets[self.at].name) || self.book.shown_facts(|facts| facts.has_notes(self.book.sheets[self.at].name)) {
            return Err(failed("Codcel doesn't know all shapes of a sheet that was copied or has comments: use their names"));
        }
        let saved = self.book.sheets[self.at].shapes;
        let all = saved.len() + self.book.state().sheets[self.at].drawn.added.len();
        Ok((0..all).filter(|at| saved.get(*at).is_none_or(|shape| !shape.in_group) && !self.is_gone(*at)).collect())
    }

    /// The charts there are, in order.
    fn charts(&self) -> VbaResult<Vec<usize>> {
        if self.is_copy() {
            return Err(failed("Codcel doesn't know the charts of a sheet that was copied"));
        }
        let all = self.drawing_count();
        Ok((0..all).filter(|at| self.is_chart(*at) && !self.is_gone(*at)).collect())
    }

    pub(super) fn is_gone(&self, at: usize) -> bool {
        self.book.state().sheets[self.at].drawn.gone.contains(&at)
    }

    /// Whether a macro added a form control: a button of its own.
    pub(super) fn has_added_control(&self) -> bool {
        self.book.state().sheets[self.at].drawn.added.contains(&8)
    }

    /// The name of a drawing now. None for one that a macro added without giving it one.
    pub(super) fn drawing_name(&self, at: usize) -> Option<String> {
        let given = self.book.state().sheets[self.at].drawn.names.get(&at).cloned();
        given.or_else(|| self.book.sheets[self.at].shapes.get(at).map(|shape| shape.name.to_string()))
    }

    /// The drawing with a name, charts only or any. An error where Excel may have given it to a new one.
    pub(super) fn drawing_named(&self, name: &str, charts: bool, missing: VbaError) -> VbaResult<usize> {
        let count = self.drawing_count();
        let there = (0..count).filter(|at| !self.is_gone(*at) && (!charts || self.is_chart(*at)));
        let mut unnamed = false;
        for at in there {
            match self.drawing_name(at) {
                Some(own) if own.to_lowercase() == name.to_lowercase() => return Ok(at),
                Some(_) => {}
                None => unnamed = true,
            }
        }
        Err(if unnamed { failed(&format!("Codcel doesn't know if {name} is the name Excel gives a new chart or shape: have the macro give it one")) } else { missing })
    }

    /// Selects a drawing in place of cells.
    pub(super) fn select_drawing(&self, at: usize) -> VbaResult<()> {
        if self.book.state().active != self.at {
            return Err(application_error());
        }
        self.book.state().sheets[self.at].drawn.active = Some(at);
        Ok(())
    }

    pub(super) fn delete_drawing(&self, at: usize) -> VbaResult<()> {
        self.check_drawings()?;
        let mut state = self.book.state();
        let drawn = &mut state.sheets[self.at].drawn;
        drawn.gone.insert(at);
        if drawn.active == Some(at) {
            drawn.active = None;
        }
        Ok(())
    }
}

/// `msoFormControl`.
const CONTROL: i32 = 8;

/// `ws.Shapes.AddChart2(…)`, or `ws.Buttons.Add(…)`.
pub(super) fn add_shape(sheet: &Arc<dyn Sheet>, member: &str, args: &[Variant], named: &[(&str, Variant)]) -> VbaResult<Variant> {
    let kind = match member {
        "add" => CONTROL,
        "addformcontrol" => {
            let given = named.iter().find(|(name, _)| name.eq_ignore_ascii_case("type")).map(|(_, value)| value).or(args.first());
            // `xlButtonControl`. The others have a value, which may be linked to a cell.
            if !given.is_some_and(|kind| c_lng(&kind.default_value()).is_ok_and(|kind| kind == 0)) {
                return Err(failed("Codcel can add only buttons as form controls: others have a value of their own"));
            }
            CONTROL
        }
        "addchart" | "addchart2" => CHART,
        "addshape" => 1,
        "addpicture" | "addpicture2" => 13,
        "addtextbox" | "addlabel" => 17,
        _ => 0,
    };
    add(sheet, kind, What::Shape)
}

fn add(sheet: &Arc<dyn Sheet>, kind: i32, what: What) -> VbaResult<Variant> {
    let live = sheet.live().ok_or_else(application_error)?;
    live.check_drawings()?;
    let mut state = live.book.state();
    let added = &mut state.sheets[live.at].drawn.added;
    added.push(kind);
    let at = live.book.sheets[live.at].shapes.len() + added.len() - 1;
    Ok(object(Drawing { sheet: sheet.clone(), at, what }))
}

/// A drawing of `ws.Shapes` that is a chart or was added.
pub(super) fn of_shapes(sheet: &Arc<dyn Sheet>, at: usize) -> Variant {
    object(Drawing { sheet: sheet.clone(), at, what: What::Shape })
}

impl Drawing {
    pub(crate) fn type_name(&self) -> &'static str {
        match self.what {
            What::All => "ChartObjects",
            What::Frame => "ChartObject",
            What::Shape => "Shape",
            What::Chart => "Chart",
            What::Part => "Object",
        }
    }

    fn live(&self) -> VbaResult<&LiveSheet> {
        self.sheet.live().ok_or_else(application_error)
    }

    fn of(&self, at: usize, what: What) -> Variant {
        object(Drawing { sheet: self.sheet.clone(), at, what })
    }

    /// For `For Each`.
    pub(crate) fn items(&self) -> VbaResult<Vec<Variant>> {
        if self.what != What::All {
            return Err(unknown_look());
        }
        Ok(self.live()?.charts()?.into_iter().map(|at| self.of(at, What::Frame)).collect())
    }

    fn item(&self, args: Vec<Variant>, named: Vec<(&str, Variant)>) -> VbaResult<Variant> {
        no_named(&named)?;
        let [wanted] = &args[..] else { return Err(VbaError::new(crate::objects::WRONG_ARGUMENTS)) };
        let live = self.live()?;
        let charts = live.charts()?;
        let at = match wanted.default_value() {
            Variant::String(name) => live.drawing_named(&name.to_string(), true, VbaError::with_description(-2_147_024_809, NOT_FOUND))?,
            Variant::Array(_) => return Err(failed("Codcel finds one chart at a time")),
            number => {
                let number = usize::try_from(c_lng(&number)?).ok().and_then(|n| n.checked_sub(1));
                *number.and_then(|n| charts.get(n)).ok_or_else(application_error)?
            }
        };
        Ok(self.of(at, What::Frame))
    }

    fn check_there(&self) -> VbaResult<&LiveSheet> {
        let live = self.live()?;
        if self.what != What::All && live.is_gone(self.at) {
            return Err(failed("The chart or shape has been deleted"));
        }
        Ok(live)
    }

    pub(crate) fn call(&self, member: &str, args: Vec<Variant>, named: Vec<(&str, Variant)>) -> VbaResult<Variant> {
        let live = self.check_there()?;
        if REFUSED.contains(&member) && self.what != What::Part {
            return Err(failed(&format!("Codcel doesn't keep charts and shapes, so a macro can't use {member} of one")));
        }
        match (self.what, member) {
            (What::All, "count") => {
                no_arguments(args, named)?;
                Ok(Variant::Long(live.charts()?.len() as i32))
            }
            (What::All, "item") => self.item(args, named),
            (What::All, "add") => add(&self.sheet, CHART, What::Frame),
            (What::All, "delete") => {
                live.charts()?.into_iter().try_for_each(|at| live.delete_drawing(at))?;
                Ok(Variant::Boolean(true))
            }
            (What::All, "select") => match live.charts()?.first() {
                Some(at) => live.select_drawing(*at).map(|()| Variant::Empty),
                None => Err(application_error()),
            },
            (What::Frame | What::Shape, "name") => {
                let unnamed = || failed("Codcel doesn't know the name Excel gives a new chart or shape: have the macro give it one");
                live.drawing_name(self.at).map(|name| Variant::from(name.as_str())).ok_or_else(unnamed)
            }
            (What::Frame, "index") => {
                let place = live.charts()?.iter().position(|at| *at == self.at).ok_or_else(application_error)?;
                Ok(Variant::Long(place as i32 + 1))
            }
            (What::Frame | What::Shape, "chart") => {
                if live.is_chart(self.at) { Ok(self.of(self.at, What::Chart)) } else { Err(application_error()) }
            }
            (What::Shape, "type") => type_of(if live.is_chart(self.at) { CHART } else { live.added_kind(self.at) }),
            (What::Shape, "haschart") => Ok(Variant::Long(if live.is_chart(self.at) { -1 } else { 0 })),
            (What::Frame | What::Shape, "topleftcell" | "bottomrightcell") => match live.book.sheets[live.at].shapes.get(self.at) {
                Some(_) => Shape::saved(self.sheet.clone(), self.at).call(member, args, named),
                None => Err(failed("Codcel doesn't know the cells that a new chart or shape is on")),
            },
            (What::All | What::Frame | What::Shape, "parent") => Ok(Variant::Object(Object::Worksheet(Worksheet { sheet: self.sheet.clone() }))),
            (What::Chart, "parent") => Ok(self.of(self.at, What::Frame)),
            (_, "parent" | "application" | "creator") => Err(unknown_look()),
            (What::Frame | What::Shape, "delete") => live.delete_drawing(self.at).map(|()| Variant::Boolean(true)),
            (What::Chart, "delete") => Err(failed("Method 'Delete' of object '_Chart' failed")),
            // What is selected of a chart is in it: the cells aren't.
            (_, "select" | "activate") => {
                let slots = bind(&["replace"], args, named)?;
                if slots[0].as_ref().is_some_and(|replace| c_bool(replace).is_ok_and(|replace| !replace)) {
                    return Err(failed("Codcel can't select several charts or shapes"));
                }
                live.select_drawing(self.at).map(|()| Variant::Empty)
            }
            (What::Chart, "deselect") => {
                live.book.state().sheets[live.at].drawn.active = None;
                Ok(Variant::Empty)
            }
            (_, "count") => Err(unknown_look()),
            // How it looks, or a method that changes it.
            _ => Ok(self.of(self.at, What::Part)),
        }
    }

    pub(crate) fn assign(&self, member: &str, value: &Variant) -> VbaResult<()> {
        let live = self.check_there()?;
        // An error in it is one here too.
        if self.what != What::All && matches!(member, "select" | "activate") {
            return self.call(member, Vec::new(), Vec::new()).map(|_| ());
        }
        live.check_drawings()?;
        let mut state = live.book.state();
        let cells = &mut state.sheets[live.at];
        match (self.what, member) {
            (What::Frame | What::Shape, "name") => {
                cells.drawn.names.insert(self.at, c_str(&value.default_value())?.to_string());
            }
            (What::Frame | What::Shape, "top" | "left" | "width" | "height" | "place") => cells.shapes.moved.push(self.at),
            _ => {}
        }
        Ok(())
    }

    pub(crate) fn not_a_value(&self) -> VbaError {
        unknown_look()
    }
}
