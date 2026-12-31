//! `ws.Tab.Color` and `ColorIndex`: the colour of a sheet's tab.

use super::faces::color_of;
use super::moves::failed;
use super::LiveSheet;
use crate::cells::{Color, NONE};
use crate::convert::{c_bool, c_dbl};
use crate::error::{VbaError, VbaResult};
use crate::variant::{Variant, Worksheet};

/// The colour a macro gave a tab.
#[derive(Debug, Clone, Copy, PartialEq)]
pub(super) enum Tab {
    None,
    Of(Color),
    /// One of the theme, or with a tint.
    Unknown,
}

impl LiveSheet {
    /// `ws.Tab.Color = value`; `member` is the property.
    pub(super) fn set_tab(&self, member: &str, value: &Variant) -> VbaResult<()> {
        let value = &value.default_value();
        let tab = match member {
            "color" if matches!(value, Variant::Boolean(_)) && !c_bool(value)? => Tab::None,
            "color" => Tab::Of(color_of(c_dbl(value)?)),
            "colorindex" => match c_dbl(value)?.round_ties_even() as i32 {
                NONE => Tab::None,
                index => {
                    let name = self.book.sheets[self.at].name;
                    let rgb = self.book.shown_facts(|facts| facts.in_palette(name, index)).ok_or_else(|| VbaError::new(9))?;
                    Tab::Of(Color { rgb: Some(rgb), index: Some(index), ..Color::default() })
                }
            },
            _ => Tab::Unknown,
        };
        self.book.state().sheets[self.at].tab = Some(tab);
        Ok(())
    }

    fn tab(&self, member: &str) -> VbaResult<Variant> {
        let name = self.book.sheets[self.at].name;
        let given = self.book.state().sheets[self.at].tab;
        let color = match given {
            Some(Tab::Unknown) => return Err(failed("Codcel doesn't know the colour of a tab after a macro gave it one of the theme or a tint")),
            Some(Tab::None) => None,
            Some(Tab::Of(color)) => Some(color),
            None => self.book.shown_facts(|facts| facts.tab(name)),
        };
        let color = color.and_then(|color| Some((color, color.rgb?)));
        Ok(match (member, color) {
            ("tab.color", None) => Variant::Boolean(false),
            ("tab.color", Some((_, rgb))) => Variant::Long(((rgb & 255) << 16 | rgb & 0xFF00 | rgb >> 16) as i32),
            (_, None) => Variant::Long(NONE),
            (_, Some((color, rgb))) => Variant::Long(color.index.unwrap_or_else(|| self.book.shown_facts(|facts| facts.nearest(name, rgb)))),
        })
    }
}

/// `ws.Tab.Color`, whose member is `tab.color` here, and `tab.colorindex`.
pub(crate) fn tab_color(sheet: &Worksheet, member: &str) -> VbaResult<Variant> {
    match sheet.sheet.live() {
        Some(live) if !live.is_calculating() => live.tab(member),
        _ => Err(VbaError::new(crate::objects::NO_SUCH_MEMBER)),
    }
}

#[cfg(test)]
mod tests {
    use crate::live::{run, LiveWorkbook, SavedSheet};
    use crate::objects::{call, let_member};
    use crate::variant::Variant;
    use crate::{Settings, Workbook};
    use codcel_calculation_engine::input::Input;
    use codcel_calculation_engine::value::Value;
    use codcel_calculation_engine::value_format::ValueFormat;

    #[test]
    fn a_tab_has_the_colour_it_was_saved_with_until_a_macro_gives_it_another() {
        let sheet = SavedSheet { name: "Data", ..Default::default() };
        let facts = crate::cells::CellFacts::read("sheet\tData\t-1\ntab\tFF0000\t-\t0\n");
        let input = Input::new("Test", ValueFormat::default());
        let book = LiveWorkbook::new(vec![sheet], Vec::new(), facts.clone(), input, Box::new(|_, _, _, _| Box::pin(std::future::ready(Ok(Value::None)))));
        let workbook = Workbook { facts: std::sync::Arc::new(crate::facts::Facts { cells: facts, ..Default::default() }), ..Workbook::default() };
        let settings = Settings { workbook, ..Settings::default() };
        let outcome = run(&book, "Data", settings, &[], |settings| {
            crate::settings::enter(settings, || {
                let sheet = crate::range::active_sheet()?;
                let read = |member: &str| call(&sheet, member, vec![], vec![]);
                let give = |member: &str, value: &Variant| let_member(&sheet, member, vec![], value, false);
                assert_eq!((read("tab.color")?, read("tab.colorindex")?), (Variant::Long(255), Variant::Long(3)));
                give("tab.colorindex", &Variant::Long(25))?;
                assert_eq!((read("tab.color")?, read("tab.colorindex")?), (Variant::Long(8_388_608), Variant::Long(25)));
                assert_eq!(give("tab.colorindex", &Variant::Long(57)).map_err(|e| e.number), Err(9));
                give("tab.color", &Variant::Boolean(false))?;
                assert_eq!((read("tab.color")?, read("tab.colorindex")?), (Variant::Boolean(false), Variant::Long(-4142)));
                give("tab.themecolor", &Variant::Long(5))?;
                assert_eq!(read("tab.color").map_err(|e| e.number), Err(1004));
                Ok(Variant::Empty)
            })
            .map(|_| ())
        });
        assert_eq!((outcome.error_number, outcome.error_text.as_str()), (0, ""));
    }
}
