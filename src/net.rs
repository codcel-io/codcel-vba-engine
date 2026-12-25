//! The collections of .NET that VBA makes with `CreateObject`: `ArrayList`,
//! `SortedList`, `Hashtable`, `Queue` and `Stack`.
//!
//! They follow .NET's rules, not VBA's: two values are the same only when
//! their types are too (`1&` isn't in a list of `1`), text is told apart by
//! case, and sorting values of different types is an error. Text is sorted as
//! words, small letters before capitals: `co-op` comes after `coop`.

use crate::convert::{c_lng, VbaType};
use crate::error::{VbaError, VbaResult, OBJECT_REQUIRED};
use crate::journal::changing;
use crate::objects::{no_named, NO_SUCH_MEMBER};
use crate::variant::{Array, Object, Variant};
use std::cmp::Ordering;
use std::sync::{Arc, Mutex, MutexGuard, PoisonError};

/// `ArgumentOutOfRangeException`: an index the list doesn't have.
const OUT_OF_RANGE: i32 = -2146233086;
/// `InvalidOperationException`: an empty queue, values that can't be ordered.
const INVALID_OPERATION: i32 = -2146233079;
/// `ArgumentException`: a key that is there already.
const KEY_THERE: i32 = -2147024809;

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Kind {
    ArrayList,
    SortedList,
    Hashtable,
    Queue,
    Stack,
}

/// One of the collections, shared by every variable that holds it.
#[derive(Clone)]
pub struct Net {
    kind: Kind,
    /// Its keys and items; the key is Empty where there are none. The next to
    /// leave a Queue or a Stack is the first.
    entries: Arc<Mutex<Vec<(Variant, Variant)>>>,
}

/// The same object, not an equal one.
impl PartialEq for Net {
    fn eq(&self, other: &Self) -> bool {
        Arc::ptr_eq(&self.entries, &other.entries)
    }
}

/// Only the size: a list may hold itself.
impl std::fmt::Debug for Net {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        write!(f, "{:?}({} items)", self.kind, self.lock().len())
    }
}

/// `CreateObject("System.Collections.ArrayList")`.
pub fn new(kind: Kind) -> Variant {
    made(kind, Vec::new())
}

fn made(kind: Kind, entries: Vec<(Variant, Variant)>) -> Variant {
    Variant::Object(Object::Net(Net { kind, entries: Arc::new(Mutex::new(entries)) }))
}

fn number(n: usize) -> Variant {
    Variant::Long(n as i32)
}

impl Net {
    fn lock(&self) -> MutexGuard<'_, Vec<(Variant, Variant)>> {
        self.entries.lock().unwrap_or_else(PoisonError::into_inner)
    }

    pub(crate) fn address(&self) -> usize {
        Arc::as_ptr(&self.entries) as usize
    }

    pub(crate) fn type_name(&self) -> &'static str {
        match self.kind {
            Kind::ArrayList => "ArrayList",
            Kind::SortedList => "SortedList",
            Kind::Hashtable => "Hashtable",
            Kind::Queue => "Queue",
            Kind::Stack => "Stack",
        }
    }

    /// What `For Each` visits; None for the lists of keys and items, whose
    /// entries VBA can't use.
    pub(crate) fn items(&self) -> Option<Vec<Variant>> {
        let keyed = matches!(self.kind, Kind::SortedList | Kind::Hashtable);
        (!keyed).then(|| self.lock().iter().map(|(_, item)| item.clone()).collect())
    }

    pub(crate) fn call(&self, member: &str, args: Vec<Variant>, named: &[(&str, Variant)]) -> VbaResult<Variant> {
        no_named(named)?;
        // Another collection's items, read before this one is locked: it may be the same.
        let given = match (member, args.last()) {
            ("addrange" | "insertrange", Some(Variant::Object(Object::Net(other)))) => other.items(),
            _ => None,
        };
        let args = args.into_iter().map(|a| held(&a)).collect::<VbaResult<Vec<_>>>()?;
        let mut entries = self.lock();
        let writes = [
            "add", "addrange", "clear", "dequeue", "enqueue", "insert", "insertrange", "pop", "push", "remove", "removeat",
            "removerange", "reverse", "setbyindex", "sort",
        ];
        if writes.contains(&member) {
            changing(&self.entries, &entries);
        }
        let items = |entries: &[(Variant, Variant)]| entries.iter().map(|(_, item)| item.clone()).collect::<Vec<_>>();
        let found = match (member, args.as_slice()) {
            ("count", []) => return Ok(number(entries.len())),
            ("clear", []) => {
                entries.clear();
                return Ok(Variant::Empty);
            }
            ("clone", []) => return Ok(made(self.kind, entries.clone())),
            ("contains", [value]) if matches!(self.kind, Kind::ArrayList | Kind::Queue | Kind::Stack) => {
                entries.iter().any(|(_, item)| item == value)
            }
            _ => {
                return match self.kind {
                    Kind::ArrayList => list(&mut entries, member, &args, given),
                    Kind::SortedList | Kind::Hashtable => keyed(self.kind, &mut entries, member, &args),
                    Kind::Queue | Kind::Stack => match (self.kind, member, args.as_slice()) {
                        (_, "toarray", []) => Ok(Variant::Array(Box::new(Array::from_items(0, items(&entries))))),
                        (_, "peek", []) => entries.first().map(|(_, item)| item.clone()).ok_or_else(empty),
                        (Kind::Queue, "enqueue", [value]) => {
                            entries.push((Variant::Empty, value.clone()));
                            Ok(Variant::Empty)
                        }
                        (Kind::Stack, "push", [value]) => {
                            entries.insert(0, (Variant::Empty, value.clone()));
                            Ok(Variant::Empty)
                        }
                        (Kind::Queue, "dequeue", []) | (Kind::Stack, "pop", []) => {
                            if entries.is_empty() { Err(empty()) } else { Ok(entries.remove(0).1) }
                        }
                        (Kind::Queue, "enqueue" | "dequeue", _) | (Kind::Stack, "push" | "pop", _) | (_, "peek" | "toarray", _) => {
                            Err(VbaError::invalid_call())
                        }
                        _ => Err(VbaError::new(NO_SUCH_MEMBER)),
                    },
                };
            }
        };
        Ok(Variant::Boolean(found))
    }

    /// `a(1) = x`, `h("key") = x`.
    pub(crate) fn assign(&self, member: &str, args: &[Variant], value: Variant) -> VbaResult<()> {
        let ("item", [index]) = (member, args) else {
            return Err(if member == "item" { VbaError::invalid_call() } else { VbaError::new(NO_SUCH_MEMBER) });
        };
        let index = held(index)?;
        let mut entries = self.lock();
        changing(&self.entries, &entries);
        match self.kind {
            Kind::ArrayList => {
                let at = place(&index, entries.len())?;
                entries[at].1 = value;
                Ok(())
            }
            Kind::SortedList | Kind::Hashtable => match find(self.kind, &entries, &index)? {
                Ok(at) => {
                    entries[at].1 = value;
                    Ok(())
                }
                Err(at) => {
                    entries.insert(at, (index, value));
                    Ok(())
                }
            },
            Kind::Queue | Kind::Stack => Err(VbaError::new(NO_SUCH_MEMBER)),
        }
    }
}

/// An argument as the collection holds it: an object itself, a Range too.
fn held(value: &Variant) -> VbaResult<Variant> {
    match value {
        Variant::Object(_) => Ok(value.clone()),
        value => VbaType::Variant.assign(value),
    }
}

fn empty() -> VbaError {
    VbaError::with_description(INVALID_OPERATION, "The queue or stack is empty.")
}

fn out_of_range() -> VbaError {
    VbaError::with_description(OUT_OF_RANGE, "Index was out of range.")
}

/// An index from 0 of one of `len` entries.
fn place(index: &Variant, len: usize) -> VbaResult<usize> {
    usize::try_from(c_lng(index)?).ok().filter(|at| *at < len).ok_or_else(out_of_range)
}

fn list(entries: &mut Vec<(Variant, Variant)>, member: &str, args: &[Variant], given: Option<Vec<Variant>>) -> VbaResult<Variant> {
    let of = |items: Vec<Variant>| items.into_iter().map(|item| (Variant::Empty, item)).collect::<Vec<_>>();
    let position = |from: usize, value: &Variant, entries: &[(Variant, Variant)]| {
        let at = entries.iter().skip(from).position(|(_, item)| item == value);
        Variant::Long(at.map_or(-1, |at| (at + from) as i32))
    };
    match (member, args) {
        ("add", [value]) => {
            entries.push((Variant::Empty, value.clone()));
            return Ok(number(entries.len() - 1));
        }
        ("item", [index]) => return Ok(entries[place(index, entries.len())?].1.clone()),
        ("addrange", [_]) => entries.extend(of(given.ok_or_else(|| VbaError::new(OBJECT_REQUIRED))?)),
        ("insert", [index, value]) => {
            let at = place(index, entries.len() + 1)?;
            entries.insert(at, (Variant::Empty, value.clone()));
        }
        ("insertrange", [index, _]) => {
            let at = place(index, entries.len() + 1)?;
            entries.splice(at..at, of(given.ok_or_else(|| VbaError::new(OBJECT_REQUIRED))?));
        }
        ("remove", [value]) => {
            if let Some(at) = entries.iter().position(|(_, item)| item == value) {
                entries.remove(at);
            }
        }
        ("removeat", [index]) => {
            let at = place(index, entries.len())?;
            entries.remove(at);
        }
        ("removerange" | "getrange", [index, count]) => {
            let from = place(index, entries.len() + 1)?;
            let count = usize::try_from(c_lng(count)?).map_err(|_| out_of_range())?;
            if from + count > entries.len() {
                return Err(VbaError::with_description(KEY_THERE, "The list doesn't have that many items."));
            }
            if member == "getrange" {
                return Ok(made(Kind::ArrayList, entries[from..from + count].to_vec()));
            }
            entries.drain(from..from + count);
        }
        ("indexof", [value, from]) => {
            let from = place(from, entries.len() + 1)?;
            return Ok(position(from, value, entries));
        }
        ("lastindexof", [value]) => {
            let at = entries.iter().rposition(|(_, item)| item == value);
            return Ok(Variant::Long(at.map_or(-1, |at| at as i32)));
        }
        ("reverse", []) => entries.reverse(),
        ("sort", []) => {
            // Every pair is compared first, as an error leaves the list as it was.
            for pair in entries.windows(2) {
                order(&pair[0].1, &pair[1].1)?;
            }
            entries.sort_by(|(_, a), (_, b)| order(a, b).unwrap_or(Ordering::Equal));
        }
        ("toarray", []) => {
            let items = entries.iter().map(|(_, item)| item.clone()).collect();
            return Ok(Variant::Array(Box::new(Array::from_items(0, items))));
        }
        (
            "add" | "item" | "addrange" | "insert" | "insertrange" | "remove" | "removeat" | "removerange" | "getrange" | "indexof"
            | "lastindexof" | "reverse" | "sort" | "toarray" | "count" | "clear" | "contains" | "clone",
            _,
        ) => return Err(VbaError::invalid_call()),
        _ => return Err(VbaError::new(NO_SUCH_MEMBER)),
    }
    Ok(Variant::Empty)
}

/// Where a key is, or (Err) where it would go.
fn find(kind: Kind, entries: &[(Variant, Variant)], key: &Variant) -> VbaResult<Result<usize, usize>> {
    if kind == Kind::Hashtable {
        return Ok(entries.iter().position(|(k, _)| k == key).ok_or(entries.len()));
    }
    for (at, (k, _)) in entries.iter().enumerate() {
        match order(k, key)? {
            Ordering::Less => {}
            Ordering::Equal => return Ok(Ok(at)),
            Ordering::Greater => return Ok(Err(at)),
        }
    }
    Ok(Err(entries.len()))
}

fn keyed(kind: Kind, entries: &mut Vec<(Variant, Variant)>, member: &str, args: &[Variant]) -> VbaResult<Variant> {
    let sorted = kind == Kind::SortedList;
    let long = |at: Option<usize>| Variant::Long(at.map_or(-1, |at| at as i32));
    match (member, args) {
        ("add", [key, value]) => match find(kind, entries, key)? {
            Ok(_) => return Err(VbaError::with_description(KEY_THERE, "Item has already been added.")),
            Err(at) => entries.insert(at, (key.clone(), value.clone())),
        },
        ("item", [key]) => return Ok(find(kind, entries, key)?.map_or(Variant::Empty, |at| entries[at].1.clone())),
        ("contains" | "containskey", [key]) => return Ok(Variant::Boolean(find(kind, entries, key)?.is_ok())),
        ("containsvalue", [value]) => return Ok(Variant::Boolean(entries.iter().any(|(_, item)| item == value))),
        ("remove", [key]) => {
            if let Ok(at) = find(kind, entries, key)? {
                entries.remove(at);
            }
        }
        ("getkey", [index]) if sorted => return Ok(entries[place(index, entries.len())?].0.clone()),
        ("getbyindex", [index]) if sorted => return Ok(entries[place(index, entries.len())?].1.clone()),
        ("setbyindex", [index, value]) if sorted => {
            let at = place(index, entries.len())?;
            entries[at].1 = value.clone();
        }
        ("removeat", [index]) if sorted => {
            let at = place(index, entries.len())?;
            entries.remove(at);
        }
        ("indexofkey", [key]) if sorted => return Ok(long(find(kind, entries, key)?.ok())),
        ("indexofvalue", [value]) if sorted => return Ok(long(entries.iter().position(|(_, item)| item == value))),
        ("getkeylist" | "getvaluelist", []) if sorted => {
            let part = |(key, item): &(Variant, Variant)| (Variant::Empty, if member == "getkeylist" { key.clone() } else { item.clone() });
            return Ok(made(Kind::ArrayList, entries.iter().map(part).collect()));
        }
        ("add" | "item" | "contains" | "containskey" | "containsvalue" | "remove" | "count" | "clear" | "clone", _) => {
            return Err(VbaError::invalid_call());
        }
        ("getkey" | "getbyindex" | "setbyindex" | "removeat" | "indexofkey" | "indexofvalue" | "getkeylist" | "getvaluelist", _) if sorted => {
            return Err(VbaError::invalid_call());
        }
        _ => return Err(VbaError::new(NO_SUCH_MEMBER)),
    }
    Ok(Variant::Empty)
}

/// Two values in order: only those of one type have one.
fn order(a: &Variant, b: &Variant) -> VbaResult<Ordering> {
    use Variant::*;
    Ok(match (a, b) {
        (Empty | Null, Empty | Null) => Ordering::Equal,
        (Empty | Null, _) => Ordering::Less,
        (_, Empty | Null) => Ordering::Greater,
        (String(a), String(b)) => words(&a.to_string(), &b.to_string()),
        (Boolean(a), Boolean(b)) => a.cmp(b),
        (Byte(_), Byte(_)) | (Integer(_), Integer(_)) | (Long(_), Long(_)) | (LongLong(_), LongLong(_)) | (Single(_), Single(_))
        | (Double(_), Double(_)) | (Currency(_), Currency(_)) | (Decimal(_), Decimal(_)) | (Date(_), Date(_)) => {
            let typed = crate::compare::Declared::Variant;
            crate::compare::order(a, typed, b, typed, crate::compare::CompareMode::Binary)?.unwrap_or(Ordering::Equal)
        }
        _ => return Err(VbaError::with_description(INVALID_OPERATION, "Failed to compare two elements in the array.")),
    })
}

/// Text as Windows sorts words: marks, digits, letters; then accents, then
/// small letters before capitals, then hyphens and apostrophes.
fn words(a: &str, b: &str) -> Ordering {
    const MARKS: &str = " _,;:!?.\"()[]{}@*/\\&#%`^+<=>|~$";
    let is_quiet = |c: &char| matches!(c, '-' | '\'');
    let base = |c: char| {
        let small = c.to_lowercase().next().unwrap_or(c);
        let plain = match small {
            'à' | 'á' | 'â' | 'ã' | 'ä' | 'å' => 'a',
            'ç' => 'c',
            'è' | 'é' | 'ê' | 'ë' => 'e',
            'ì' | 'í' | 'î' | 'ï' => 'i',
            'ñ' => 'n',
            'ò' | 'ó' | 'ô' | 'õ' | 'ö' | 'ø' => 'o',
            'ù' | 'ú' | 'û' | 'ü' => 'u',
            'ý' | 'ÿ' => 'y',
            other => other,
        };
        let class = match plain {
            c if MARKS.contains(c) => (0, MARKS.chars().position(|m| m == c).unwrap_or_default() as u32),
            c if c.is_numeric() => (2, c as u32),
            c if c.is_alphabetic() => (3, c as u32),
            c => (1, c as u32),
        };
        (class, small)
    };
    let loud = |text: &str| text.chars().filter(|c| !is_quiet(c)).collect::<Vec<_>>();
    let (x, y) = (loud(a), loud(b));
    let by_letter = x.iter().map(|c| base(*c).0).cmp(y.iter().map(|c| base(*c).0));
    let by_accent = || x.iter().map(|c| base(*c).1).cmp(y.iter().map(|c| base(*c).1));
    let by_case = || x.iter().map(|c| c.is_uppercase()).cmp(y.iter().map(|c| c.is_uppercase()));
    let quiet = |text: &str| text.char_indices().filter(|(_, c)| is_quiet(c)).collect::<Vec<_>>();
    let by_hyphen = || quiet(a).len().cmp(&quiet(b).len()).then_with(|| quiet(a).cmp(&quiet(b)));
    by_letter.then_with(by_accent).then_with(by_case).then_with(by_hyphen)
}
