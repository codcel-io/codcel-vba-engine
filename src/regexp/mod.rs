//! `CreateObject("VBScript.RegExp")` and the objects it gives: a
//! MatchCollection of Matches, each with its SubMatches.

mod pattern;

use crate::convert::{c_bool, c_lng, c_str};
use crate::error::{VbaError, VbaResult};
use crate::objects::{NAMED_ARGUMENT_NOT_FOUND, NO_SUCH_MEMBER, WRONG_ARGUMENTS};
use crate::variant::{Object, Variant};
use crate::vba_string::VbaString;
use pattern::{Captures, Program};
use std::sync::{Arc, Mutex, MutexGuard, PoisonError};

/// A RegExp, shared by every variable that holds it.
#[derive(Clone, Default)]
pub struct RegExp(Arc<Mutex<Settings>>);

#[derive(Clone, Default)]
struct Settings {
    pattern: VbaString,
    global: bool,
    ignore_case: bool,
    multi_line: bool,
    /// The pattern compiled, until it or a flag changes.
    program: Option<Arc<Program>>,
}

/// One match, and the text it is in.
#[derive(Clone)]
pub struct Match(Arc<Found>);

struct Found {
    text: Arc<Vec<u16>>,
    captures: Captures,
}

/// What a match's groups hold.
#[derive(Clone)]
pub struct SubMatches(Match);

/// The matches of one `Execute`.
#[derive(Clone)]
pub struct Matches(Arc<Vec<Match>>);

macro_rules! same_object {
    ($($type:ident, $inner:tt $(. $more:tt)*;)*) => {$(
        impl PartialEq for $type {
            fn eq(&self, other: &Self) -> bool {
                Arc::ptr_eq(&self.$inner $(. $more)*, &other.$inner $(. $more)*)
            }
        }
        impl $type {
            pub(crate) fn address(&self) -> usize {
                Arc::as_ptr(&self.$inner $(. $more)*) as *const () as usize
            }
        }
        impl std::fmt::Debug for $type {
            fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
                f.write_str(stringify!($type))
            }
        }
    )*};
}
same_object! { RegExp, 0; Match, 0; Matches, 0; SubMatches, 0 . 0; }

/// `New RegExp`, `CreateObject("VBScript.RegExp")`.
pub fn new_regexp() -> Variant {
    Variant::Object(Object::RegExp(RegExp::default()))
}

/// `Set r = value` for `Dim r As New RegExp`: made anew when set to Nothing.
pub fn or_new_regexp(value: Variant) -> Variant {
    match value {
        Variant::Object(Object::Nothing) => new_regexp(),
        value => value,
    }
}

/// The arguments by position, `names` being the parameters' (lower case).
/// Error 450 for one left out or too many.
fn arguments<const N: usize>(
    args: Vec<Variant>, named: Vec<(&str, Variant)>, names: [&str; N],
) -> VbaResult<[Variant; N]> {
    let mut slots: [Variant; N] = std::array::from_fn(|_| Variant::Missing);
    if args.len() > N {
        return Err(VbaError::new(WRONG_ARGUMENTS));
    }
    for (slot, arg) in slots.iter_mut().zip(args) {
        *slot = arg;
    }
    for (name, value) in named {
        let at = names.iter().position(|n| n.eq_ignore_ascii_case(name));
        slots[at.ok_or_else(|| VbaError::new(NAMED_ARGUMENT_NOT_FOUND))?] = value;
    }
    if slots.iter().any(|s| matches!(s, Variant::Missing)) {
        return Err(VbaError::new(WRONG_ARGUMENTS));
    }
    Ok(slots)
}

fn text(value: &Variant) -> VbaResult<VbaString> {
    match value.default_value() {
        Variant::Null => Err(VbaError::type_mismatch()),
        value => c_str(&value),
    }
}

/// The place of item `index` (from 0) of `count`: error 5 outside them.
fn place(index: &Variant, count: usize) -> VbaResult<usize> {
    let n = c_lng(index)?;
    usize::try_from(n).ok().filter(|&n| n < count).ok_or_else(VbaError::invalid_call)
}

fn count(n: usize) -> Variant {
    Variant::Long(i32::try_from(n).unwrap_or(i32::MAX))
}

impl RegExp {
    fn lock(&self) -> MutexGuard<'_, Settings> {
        self.0.lock().unwrap_or_else(PoisonError::into_inner)
    }

    /// The compiled pattern, and `Global`.
    fn program(&self) -> VbaResult<(Arc<Program>, bool)> {
        let mut settings = self.lock();
        let program = match &settings.program {
            Some(program) => program.clone(),
            None => Arc::new(Program::new(settings.pattern.units(), settings.ignore_case, settings.multi_line)?),
        };
        settings.program = Some(program.clone());
        Ok((program, settings.global))
    }

    pub(crate) fn call(&self, member: &str, args: Vec<Variant>, named: Vec<(&str, Variant)>) -> VbaResult<Variant> {
        match member {
            "test" => {
                let [source] = arguments(args, named, ["sourcestring"])?;
                let source = text(&source)?;
                Ok(Variant::Boolean(self.program()?.0.find(source.units(), 0)?.is_some()))
            }
            "execute" => {
                let [source] = arguments(args, named, ["sourcestring"])?;
                let source = Arc::new(text(&source)?.units().to_vec());
                let (program, global) = self.program()?;
                let found = program.matches(&source, global)?.into_iter();
                let found = found.map(|captures| Match(Arc::new(Found { text: source.clone(), captures })));
                Ok(Variant::Object(Object::Matches(Matches(Arc::new(found.collect())))))
            }
            "replace" => {
                let [source, by] = arguments(args, named, ["sourcestring", "replacevar"])?;
                let (source, by) = (text(&source)?, text(&by)?);
                let (program, global) = self.program()?;
                let source = source.units();
                let mut out = Vec::with_capacity(source.len());
                let mut done = 0;
                for captures in program.matches(source, global)? {
                    let Some(Some((start, end))) = captures.first().copied() else { continue };
                    out.extend_from_slice(&source[done..start]);
                    expand(by.units(), source, &captures, &mut out);
                    done = end;
                }
                out.extend_from_slice(&source[done..]);
                Ok(Variant::String(VbaString::from_units(out)))
            }
            "pattern" | "global" | "ignorecase" | "multiline" => {
                let [] = arguments(args, named, [])?;
                let settings = self.lock();
                Ok(match member {
                    "pattern" => Variant::String(settings.pattern.clone()),
                    "global" => Variant::Boolean(settings.global),
                    "ignorecase" => Variant::Boolean(settings.ignore_case),
                    _ => Variant::Boolean(settings.multi_line),
                })
            }
            _ => Err(VbaError::new(NO_SUCH_MEMBER)),
        }
    }

    pub(crate) fn assign(&self, member: &str, value: &Variant) -> VbaResult<()> {
        crate::journal::changing(&self.0, &self.lock());
        match member {
            "pattern" => {
                let pattern = text(value)?;
                self.lock().pattern = pattern;
            }
            "global" | "ignorecase" | "multiline" => {
                let on = c_bool(value)?;
                let mut settings = self.lock();
                match member {
                    "global" => settings.global = on,
                    "ignorecase" => settings.ignore_case = on,
                    _ => settings.multi_line = on,
                }
            }
            _ => return Err(VbaError::new(NO_SUCH_MEMBER)),
        }
        self.lock().program = None;
        Ok(())
    }
}

/// The replacement text for one match: `$1`, `$&`, `` $` ``, `$'`, `$_`, `$+`
/// and `$$`; any other `$` is itself.
fn expand(by: &[u16], source: &[u16], captures: &Captures, out: &mut Vec<u16>) {
    let group = |n: usize| captures.get(n).copied().flatten().map_or(&[][..], |(start, end)| &source[start..end]);
    let groups = captures.len().saturating_sub(1);
    let (start, end) = captures.first().copied().flatten().unwrap_or((0, 0));
    let digit = |at: usize| by.get(at).filter(|u| (0x30..=0x39).contains(*u)).map(|&u| usize::from(u - 0x30));
    let mut at = 0;
    while at < by.len() {
        if by[at] != u16::from(b'$') {
            out.push(by[at]);
            at += 1;
            continue;
        }
        let known = |n: &usize| (1..=groups).contains(n);
        if let Some(first) = digit(at + 1) {
            if let Some(two) = digit(at + 2).map(|d| first * 10 + d).filter(known) {
                out.extend_from_slice(group(two));
                at += 3;
            } else if known(&first) {
                out.extend_from_slice(group(first));
                at += 2;
            } else {
                out.push(by[at]);
                at += 1;
            }
            continue;
        }
        let text = match by.get(at + 1).and_then(|&u| u8::try_from(u).ok()) {
            Some(b'$') => &by[at..=at],
            Some(b'&') => &source[start..end],
            Some(b'`') => &source[..start],
            Some(b'\'') => &source[end..],
            Some(b'_') => source,
            // The last group, or the whole match without one.
            Some(b'+') => group(groups),
            _ => {
                out.push(by[at]);
                at += 1;
                continue;
            }
        };
        out.extend_from_slice(text);
        at += 2;
    }
}

impl Match {
    fn span(&self) -> (usize, usize) {
        self.0.captures.first().copied().flatten().unwrap_or((0, 0))
    }

    /// The matched text, also what the match is as a value.
    pub(crate) fn value(&self) -> Variant {
        let (start, end) = self.span();
        Variant::String(VbaString::from_units(self.0.text[start..end].to_vec()))
    }

    pub(crate) fn call(&self, member: &str, args: Vec<Variant>, named: Vec<(&str, Variant)>) -> VbaResult<Variant> {
        let (start, end) = self.span();
        let value = match member {
            "submatches" if args.is_empty() => Variant::Object(Object::SubMatches(SubMatches(self.clone()))),
            "submatches" => return SubMatches(self.clone()).call("item", args, named),
            "value" => self.value(),
            "firstindex" => count(start),
            "length" => count(end - start),
            _ => return Err(VbaError::new(NO_SUCH_MEMBER)),
        };
        let [] = arguments(args, named, [])?;
        Ok(value)
    }
}

impl Matches {
    pub(crate) fn items(&self) -> Vec<Variant> {
        self.0.iter().map(|m| Variant::Object(Object::Match(m.clone()))).collect()
    }

    pub(crate) fn call(&self, member: &str, args: Vec<Variant>, named: Vec<(&str, Variant)>) -> VbaResult<Variant> {
        items_call(&|| self.items(), self.0.len(), member, args, named)
    }
}

impl SubMatches {
    pub(crate) fn items(&self) -> Vec<Variant> {
        let found = &self.0 .0;
        let groups = found.captures.iter().skip(1);
        groups
            .map(|group| match group {
                Some((start, end)) => Variant::String(VbaString::from_units(found.text[*start..*end].to_vec())),
                None => Variant::Empty,
            })
            .collect()
    }

    pub(crate) fn call(&self, member: &str, args: Vec<Variant>, named: Vec<(&str, Variant)>) -> VbaResult<Variant> {
        items_call(&|| self.items(), self.0 .0.captures.len().saturating_sub(1), member, args, named)
    }
}

/// `Count` and `Item(index)`, which both collections have.
fn items_call(
    items: &dyn Fn() -> Vec<Variant>, length: usize, member: &str, args: Vec<Variant>, named: Vec<(&str, Variant)>,
) -> VbaResult<Variant> {
    match member {
        "count" => {
            let [] = arguments(args, named, [])?;
            Ok(count(length))
        }
        "item" => {
            let [index] = arguments(args, named, ["index"])?;
            let at = place(&index, length)?;
            Ok(items().swap_remove(at))
        }
        _ => Err(VbaError::new(NO_SUCH_MEMBER)),
    }
}
