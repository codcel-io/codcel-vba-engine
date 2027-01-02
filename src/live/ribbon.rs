//! The ribbon a workbook adds to Excel, as a macro has it: `IRibbonUI`, whose methods do nothing, and
//! `IRibbonControl`, the control that was used, with the ID and the tag the macro was given.

use crate::error::{VbaError, VbaResult};
use crate::objects::{no_arguments, NO_SUCH_MEMBER, WRONG_ARGUMENTS};
use crate::variant::{Object, Variant};
use std::sync::Arc;

#[derive(Debug, Clone)]
pub enum Ribbon {
    /// `IRibbonUI`.
    Itself,
    /// `IRibbonControl`.
    Control(Arc<Control>),
}

/// What a macro was given of the control; none of what it wasn't.
#[derive(Debug)]
pub struct Control {
    id: Option<Variant>,
    tag: Option<Variant>,
}

/// The ribbon, which Excel gives a workbook when it opens it.
pub fn ribbon() -> Variant {
    Variant::Object(Object::Ribbon(Ribbon::Itself))
}

/// The control that runs a macro, with the ID and the tag in its arguments.
pub fn ribbon_control(id: Option<Variant>, tag: Option<Variant>) -> Variant {
    let given = |value: Option<Variant>| value.filter(|value| !matches!(value, Variant::Missing));
    Variant::Object(Object::Ribbon(Ribbon::Control(Arc::new(Control { id: given(id), tag: given(tag) }))))
}

/// `control.ID`. Without one the macro stops, whatever its `On Error`: what it does depends on it.
pub fn control_id(control: &Variant) -> VbaResult<Variant> {
    read(control, |control| &control.id, "ID", "control_id")
}

/// `control.Tag`.
pub fn control_tag(control: &Variant) -> VbaResult<Variant> {
    read(control, |control| &control.tag, "tag", "control_tag")
}

fn read(control: &Variant, part: impl Fn(&Control) -> &Option<Variant>, what: &str, field: &str) -> VbaResult<Variant> {
    match control {
        Variant::Object(Object::Ribbon(Ribbon::Control(control))) => part(control).clone().ok_or_else(|| {
            super::stop_with(VbaError::with_description(1004, format!("The macro reads the {what} of the ribbon control that runs it: give it as {field}")))
        }),
        // Object variable not set.
        Variant::Object(Object::Nothing) => Err(VbaError::new(91)),
        _ => Err(VbaError::new(NO_SUCH_MEMBER)),
    }
}

/// The same object, as `Is` has it.
impl PartialEq for Ribbon {
    fn eq(&self, other: &Ribbon) -> bool {
        self.address() == other.address()
    }
}

impl Ribbon {
    pub(crate) fn type_name(&self) -> &'static str {
        match self {
            Ribbon::Itself => "IRibbonUI",
            Ribbon::Control(_) => "IRibbonControl",
        }
    }

    /// Something only this object has, to tell whether two are the same.
    pub(crate) fn address(&self) -> usize {
        match self {
            Ribbon::Itself => 5,
            Ribbon::Control(control) => Arc::as_ptr(control) as usize,
        }
    }

    pub(crate) fn call(&self, member: &str, args: Vec<Variant>, named: Vec<(&str, Variant)>) -> VbaResult<Variant> {
        match (self, member) {
            (Ribbon::Control(_), "id" | "tag") => {
                no_arguments(args, named)?;
                let control = Variant::Object(Object::Ribbon(self.clone()));
                if member == "id" { control_id(&control) } else { control_tag(&control) }
            }
            (Ribbon::Itself, "invalidate") => no_arguments(args, named).map(|()| Variant::Empty),
            (Ribbon::Itself, "invalidatecontrol" | "invalidatecontrolmso" | "activatetab" | "activatetabmso" | "activatetabq") => {
                // Their only parameters are texts, and there is nothing to draw.
                let takes = if member == "activatetabq" { 2 } else { 1 };
                if args.len() + named.len() != takes {
                    return Err(VbaError::new(WRONG_ARGUMENTS));
                }
                Ok(Variant::Empty)
            }
            _ => Err(VbaError::new(NO_SUCH_MEMBER)),
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_control_has_what_it_was_given() {
        let control = ribbon_control(Some(Variant::from("btnGo")), Some(Variant::Missing));
        assert_eq!(control_id(&control).unwrap(), Variant::from("btnGo"));
        assert!(control_tag(&control).unwrap_err().to_string().contains("control_tag"));
        assert_eq!(control_id(&Variant::Object(Object::Nothing)).unwrap_err().number, 91);
        assert_eq!(control_id(&ribbon()).unwrap_err().number, NO_SUCH_MEMBER);
    }

    #[test]
    fn the_ribbon_draws_nothing() {
        let Variant::Object(Object::Ribbon(ribbon)) = ribbon() else { panic!() };
        assert_eq!(ribbon.call("invalidate", vec![], vec![]).unwrap(), Variant::Empty);
        assert_eq!(ribbon.call("invalidatecontrol", vec!["btnGo".into()], vec![]).unwrap(), Variant::Empty);
        assert_eq!(ribbon.call("invalidatecontrol", vec![], vec![]).unwrap_err().number, WRONG_ARGUMENTS);
        assert_eq!(ribbon.call("id", vec![], vec![]).unwrap_err().number, NO_SUCH_MEMBER);
    }
}
