//! `Environ`: the settings of the computer, such as `USERNAME`, as the request gives them. This machine's own
//! are never read: they can hold passwords, which a macro could write to a cell.

use super::calculation::{on_book, stop_with};
use super::LiveWorkbook;
use crate::convert::c_str;
use crate::error::{VbaError, VbaResult};
use crate::variant::Variant;

/// A name as `Environ` compares it: without the spaces around it, in upper or lower case.
fn key(name: &str) -> String {
    name.trim_matches(' ').to_uppercase()
}

impl LiveWorkbook {
    /// What `Environ` gives for each name. A name given an empty text is one that isn't set.
    pub fn give_environment(&self, variables: &[(String, String)]) -> Result<(), String> {
        for (name, value) in variables {
            let name = key(name);
            if name.is_empty() || name.contains(['=', '\0']) {
                return Err(format!("{name:?} can't be the name of an environment variable"));
            }
            self.state().environment.insert(name, value.clone());
        }
        Ok(())
    }
}

/// `Environ(name)`. Without a value given for it the macro stops, whatever its `On Error`: any other would be made up.
pub fn environ(name: &Variant) -> VbaResult<Variant> {
    let name = name.default_value();
    let is_text = matches!(name, Variant::String(_) | Variant::Null | Variant::Empty);
    if !is_text {
        return Err(stop_with(VbaError::with_description(1004, "Codcel can't give Environ by its position, only by its name")));
    }
    let name = c_str(&name)?.to_string_lossy().to_string();
    if name.is_empty() {
        return Err(VbaError::new(5));
    }
    // No variable has such a name.
    if name.contains('=') {
        return Ok(Variant::from(""));
    }
    match on_book(|book| book.state().environment.get(&key(&name)).cloned()) {
        Some(Some(value)) => Ok(Variant::from(value)),
        Some(None) => Err(stop_with(VbaError::with_description(
            1004,
            format!("The macro uses Environ(\"{0}\"), and no value was given for it: give {0} in environment, with an empty text if it isn't set", name.trim_matches(' ')),
        ))),
        None => Err(VbaError::with_description(1004, "A function called from a cell can't use Environ")),
    }
}
