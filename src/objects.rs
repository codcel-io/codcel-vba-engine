//! `Scripting.Dictionary` and VBA's `Collection`, and the late-bound calls of
//! their members (`d.Add k, v`, `c.Count`, `d(k) = v`).
//!
//! Both are objects: a variable holds a reference, so `Set b = a` makes `b`
//! the same dictionary as `a`, and a dictionary passed to a procedure is
//! changed in place. Here that is an `Arc<Mutex<…>>`, cloned with the
//! [`Variant`]; each member call locks it only while it runs.
//!
//! Members are found at run time by name, as VBA finds them on an `Object`
//! variable: a name the object doesn't have is error 438, a call on Nothing
//! error 91, on a value that isn't an object error 424.
//!
//! **Dictionary.** Keys keep the order they were added in. Two keys are the
//! same when they are numbers of equal value (whatever the subtype: `1`,
//! `1&`, `1#`, `#12/31/1899#`, `True` and `-1`; compared as Singles when
//! either is a Single, so `CSng(0.1)` finds `0.1`), or strings equal under the
//! dictionary's `CompareMode` (binary, case-sensitive, by default). Empty is
//! the same key as 0 and as "" (which are different keys from each other);
//! Null is a key of its own. An object key is the object itself, so a
//! Range read again (`For Each c In r: d.Add c, …`) is a new key each time.
//! Reading the item of a key that isn't there adds the key with Empty, as
//! VBA does. Errors: an existing key added again is 457, removing a key that
//! isn't there 32811, `CompareMode` set on a dictionary with items 5, an
//! argument left out or one too many (`d.Add "k"`, `d.Keys(1)`) 450.
//!
//! **Collection.** Items in order, from 1; a key is a String compared
//! without regard to case. An index past either end is error 9, a key that
//! isn't there error 5, a key that isn't a String error 13, an existing key
//! error 457, a Null index error 13; its items can't be assigned (451).

use crate::class::{Args, Lent};
use crate::convert::{c_lng, c_str, VbaType};
use crate::error::{VbaError, VbaResult, OBJECT_NOT_SET, OBJECT_REQUIRED};
use crate::journal::changing;
use crate::range;
use crate::variant::{Array, Object, Variant};
use crate::vba_string::VbaString;
use crate::worksheet;
use std::collections::HashMap;
use std::sync::atomic::{AtomicU64, Ordering};
use std::sync::{Arc, Mutex, MutexGuard, PoisonError};

/// `This key is already associated with an element of this collection`.
pub const KEY_EXISTS: i32 = 457;
/// What a dictionary raises for `Remove` (and `Key`) of a key it doesn't have.
pub const KEY_NOT_FOUND: i32 = 32811;
/// `Object doesn't support this property or method`.
pub const NO_SUCH_MEMBER: i32 = 438;
/// `Named argument not found`.
pub const NAMED_ARGUMENT_NOT_FOUND: i32 = 448;
/// `Object doesn't support named arguments`.
pub const NO_NAMED_ARGUMENTS: i32 = 446;
/// `Property let procedure not defined and property get procedure did not
/// return an object`.
pub const NO_PROPERTY_LET: i32 = 451;
/// `Wrong number of arguments or invalid property assignment`.
pub const WRONG_ARGUMENTS: i32 = 450;

fn lock<T>(mutex: &Mutex<T>) -> MutexGuard<'_, T> {
    mutex.lock().unwrap_or_else(PoisonError::into_inner)
}

/// A `Scripting.Dictionary`, shared by every variable that holds it.
#[derive(Clone, Default)]
pub struct Dictionary(Arc<Mutex<DictionaryData>>);

/// A VBA `Collection`, shared by every variable that holds it.
#[derive(Clone, Default)]
pub struct Collection(Arc<Mutex<CollectionData>>);

/// The same object, not an equal one (`a Is b`).
impl PartialEq for Dictionary {
    fn eq(&self, other: &Self) -> bool {
        Arc::ptr_eq(&self.0, &other.0)
    }
}

impl PartialEq for Collection {
    fn eq(&self, other: &Self) -> bool {
        Arc::ptr_eq(&self.0, &other.0)
    }
}

/// Only the size: a dictionary may hold itself.
impl std::fmt::Debug for Dictionary {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        write!(f, "Dictionary({} items)", lock(&self.0).len)
    }
}

impl std::fmt::Debug for Collection {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        write!(f, "Collection({} items)", lock(&self.0).order.len())
    }
}

/// How a dictionary tells keys apart. Equality isn't transitive, as in
/// VBA: Empty equals 0 and "", which differ.
#[derive(Debug, Clone)]
enum Key {
    Empty,
    Null,
    /// A number of any subtype, by value; whether it was a Single.
    Number(f64, bool),
    Text(VbaString),
    Error(i32),
    /// An object, by identity.
    Object(usize),
    /// A key equal to no other (a Range: VBA gets a new object each time).
    Unique(u64),
}

impl PartialEq for Key {
    fn eq(&self, other: &Self) -> bool {
        match (self, other) {
            (Key::Number(a, single_a), Key::Number(b, single_b)) => {
                if *single_a || *single_b {
                    *a as f32 == *b as f32
                } else {
                    a == b
                }
            }
            (Key::Empty, Key::Number(x, _)) | (Key::Number(x, _), Key::Empty) => *x == 0.0,
            (Key::Empty, Key::Text(s)) | (Key::Text(s), Key::Empty) => s.is_empty(),
            (Key::Empty, Key::Empty) | (Key::Null, Key::Null) => true,
            (Key::Text(a), Key::Text(b)) => a == b,
            (Key::Error(a), Key::Error(b)) => a == b,
            (Key::Object(a), Key::Object(b)) => a == b,
            (Key::Unique(a), Key::Unique(b)) => a == b,
            _ => false,
        }
    }
}

impl Eq for Key {}

/// Equal keys hash alike: numbers by their Single value, and Empty, 0 and
/// "" all the same.
impl std::hash::Hash for Key {
    fn hash<H: std::hash::Hasher>(&self, state: &mut H) {
        match self {
            Key::Empty => 0u8.hash(state),
            Key::Number(x, _) if *x == 0.0 => 0u8.hash(state),
            Key::Text(s) if s.is_empty() => 0u8.hash(state),
            Key::Number(x, _) => (1u8, (*x as f32).to_bits()).hash(state),
            Key::Null => 2u8.hash(state),
            Key::Text(s) => (3u8, s).hash(state),
            Key::Error(n) => (4u8, n).hash(state),
            Key::Object(p) => (5u8, p).hash(state),
            Key::Unique(n) => (6u8, n).hash(state),
        }
    }
}

static UNIQUE: AtomicU64 = AtomicU64::new(0);

#[derive(Clone, Default)]
struct DictionaryData {
    /// `CompareMode` as set: 0 binary, 1 text, 2 database (text).
    mode: i32,
    /// Key and item, in the order added; None where one was removed.
    entries: Vec<Option<(Variant, Variant)>>,
    index: HashMap<Key, usize>,
    len: usize,
}

impl DictionaryData {
    fn key(&self, key: &Variant) -> VbaResult<Key> {
        let number = |x: f64| Key::Number(x, false);
        Ok(match key {
            Variant::Empty => Key::Empty,
            Variant::Null => Key::Null,
            Variant::Boolean(b) => number(if *b { -1.0 } else { 0.0 }),
            Variant::Byte(n) => number(f64::from(*n)),
            Variant::Integer(n) => number(f64::from(*n)),
            Variant::Long(n) => number(f64::from(*n)),
            Variant::Single(n) => Key::Number(f64::from(*n), true),
            Variant::Double(n) | Variant::Date(n) => number(*n),
            Variant::Currency(c) => number(c.to_f64()),
            Variant::Decimal(d) => number(d.to_f64()),
            Variant::String(s) if self.mode == 0 => Key::Text(s.clone()),
            Variant::String(s) => Key::Text(s.to_lower()),
            Variant::Error(n) => Key::Error(*n),
            Variant::Missing => Key::Error(448),
            Variant::Object(Object::Instance(i)) => Key::Object(i.address()),
            Variant::Object(Object::RegExp(r)) => Key::Object(r.address()),
            Variant::Object(Object::Matches(m)) => Key::Object(m.address()),
            Variant::Object(Object::Match(m)) => Key::Object(m.address()),
            Variant::Object(Object::SubMatches(m)) => Key::Object(m.address()),
            Variant::Object(Object::Dictionary(d)) => Key::Object(Arc::as_ptr(&d.0) as usize),
            Variant::Object(Object::Collection(c)) => Key::Object(Arc::as_ptr(&c.0) as usize),
            Variant::Object(Object::Nothing) => Key::Object(0),
            Variant::Object(Object::Application) => Key::Object(1),
            Variant::Object(Object::WorksheetFunction) => Key::Object(2),
            Variant::Object(Object::FileSystem) => Key::Object(3),
            Variant::Object(Object::Workbook) => Key::Object(4),
            Variant::Object(Object::Net(net)) => Key::Object(net.address()),
            Variant::Object(Object::TextStream(stream)) => Key::Object(stream.address()),
            Variant::Object(Object::Ribbon(ribbon)) => Key::Object(ribbon.address()),
            Variant::Object(Object::Range(_) | Object::Worksheet(_) | Object::List(_) | Object::Name(_) | Object::Attached(_) | Object::Sort(_) | Object::Shape(_) | Object::Drawing(_)) => {
                Key::Unique(UNIQUE.fetch_add(1, Ordering::Relaxed))
            }
            // Excel: a LongLong can't be a key (error 5).
            Variant::LongLong(_) | Variant::Array(_) | Variant::Record(_) => return Err(VbaError::invalid_call()),
        })
    }

    fn position(&self, key: &Variant) -> VbaResult<Option<usize>> {
        Ok(self.index.get(&self.key(key)?).copied())
    }

    fn add(&mut self, key: Variant, item: Variant) -> VbaResult<()> {
        let id = self.key(&key)?;
        if self.index.contains_key(&id) {
            return Err(VbaError::new(KEY_EXISTS));
        }
        self.index.insert(id, self.entries.len());
        self.entries.push(Some((key, item)));
        self.len += 1;
        Ok(())
    }

    fn remove(&mut self, key: &Variant) -> VbaResult<()> {
        let id = self.key(key)?;
        let at = self.index.remove(&id).ok_or_else(|| VbaError::new(KEY_NOT_FOUND))?;
        self.entries[at] = None;
        self.len -= 1;
        if self.entries.len() > 16 && self.len < self.entries.len() / 2 {
            self.compact();
        }
        Ok(())
    }

    fn compact(&mut self) {
        self.entries.retain(Option::is_some);
        self.index.clear();
        for at in 0..self.entries.len() {
            if let Some((key, _)) = &self.entries[at] {
                if let Ok(id) = self.key(key) {
                    self.index.insert(id, at);
                }
            }
        }
    }

    fn live(&self) -> impl Iterator<Item = &(Variant, Variant)> {
        self.entries.iter().flatten()
    }
}

#[derive(Clone, Default)]
struct CollectionData {
    next: u64,
    /// Item ids in order.
    order: Vec<u64>,
    /// Each id's key (lower-cased) and item.
    items: HashMap<u64, (Option<VbaString>, Variant)>,
    keys: HashMap<VbaString, u64>,
}

impl CollectionData {
    /// The position (from 0) an index or key names: error 9 for an index
    /// outside 1..=Count (error 5 in an empty Collection), error 5 for a key
    /// that isn't there.
    fn position(&self, index: &Variant) -> VbaResult<usize> {
        match index.default_value() {
            Variant::String(key) => {
                let id = self.keys.get(&key.to_lower()).ok_or_else(VbaError::invalid_call)?;
                self.order.iter().position(|x| x == id).ok_or_else(VbaError::invalid_call)
            }
            Variant::Null => Err(VbaError::type_mismatch()),
            other => {
                let n = c_lng(&other)?;
                if self.order.is_empty() {
                    return Err(VbaError::invalid_call());
                }
                if n < 1 || n as usize > self.order.len() {
                    return Err(VbaError::subscript());
                }
                Ok(n as usize - 1)
            }
        }
    }

    fn item(&self, at: usize) -> Variant {
        self.order.get(at).and_then(|id| self.items.get(id)).map(|(_, item)| item.clone()).unwrap_or_default()
    }

    fn add(
        &mut self, item: Variant, key: Option<Variant>, before: Option<Variant>, after: Option<Variant>,
    ) -> VbaResult<()> {
        let key = match key.map(|k| k.default_value()) {
            None => None,
            Some(Variant::String(s)) => Some(s.to_lower()),
            Some(_) => return Err(VbaError::type_mismatch()),
        };
        let at = match (before, after) {
            (Some(_), Some(_)) => return Err(VbaError::invalid_call()),
            (Some(before), None) => self.position(&before)?,
            (None, Some(after)) => self.position(&after)? + 1,
            (None, None) => self.order.len(),
        };
        if let Some(key) = &key {
            if self.keys.contains_key(key) {
                return Err(VbaError::new(KEY_EXISTS));
            }
        }
        let id = self.next;
        self.next += 1;
        if let Some(key) = &key {
            self.keys.insert(key.clone(), id);
        }
        self.items.insert(id, (key, item));
        self.order.insert(at, id);
        Ok(())
    }

    fn remove(&mut self, index: &Variant) -> VbaResult<()> {
        let at = self.position(index)?;
        let id = self.order.remove(at);
        if let Some((Some(key), _)) = self.items.remove(&id) {
            self.keys.remove(&key);
        }
        Ok(())
    }
}

/// `CreateObject("Scripting.Dictionary")`, `New Scripting.Dictionary`.
pub fn new_dictionary() -> Variant {
    Variant::Object(Object::Dictionary(Dictionary::default()))
}

/// `New Collection`.
pub fn new_collection() -> Variant {
    Variant::Object(Object::Collection(Collection::default()))
}

/// `Set d = value` for `Dim d As New Scripting.Dictionary`: VBA makes a new
/// dictionary the next time `d` is used after it is set to Nothing.
pub fn or_new_dictionary(value: Variant) -> Variant {
    match value {
        Variant::Object(Object::Nothing) => new_dictionary(),
        other => other,
    }
}

/// `Set c = value` for `Dim c As New Collection`.
pub fn or_new_collection(value: Variant) -> Variant {
    match value {
        Variant::Object(Object::Nothing) => new_collection(),
        other => other,
    }
}

/// The arguments of a member call matched to its parameters: positional
/// ones first, then named ones (`Key:=`). A missing `Optional` passed on
/// counts as left out.
pub(crate) fn bind(params: &[&str], args: Vec<Variant>, named: Vec<(&str, Variant)>) -> VbaResult<Vec<Option<Variant>>> {
    if args.len() > params.len() {
        return Err(VbaError::new(WRONG_ARGUMENTS));
    }
    let given = |a: Variant| (!matches!(a, Variant::Missing)).then_some(a);
    let mut slots: Vec<Option<Variant>> = args.into_iter().map(given).collect();
    slots.resize(params.len(), None);
    for (name, value) in named {
        let at = params
            .iter()
            .position(|p| p.eq_ignore_ascii_case(name))
            .filter(|&at| slots[at].is_none())
            .ok_or_else(|| VbaError::new(NAMED_ARGUMENT_NOT_FOUND))?;
        slots[at] = given(value);
    }
    Ok(slots)
}

pub(crate) fn required(slot: &mut Option<Variant>) -> VbaResult<Variant> {
    slot.take().ok_or_else(|| VbaError::new(WRONG_ARGUMENTS))
}

/// Error 448 for arguments by name, to a member that takes none so.
pub(crate) fn no_named(named: &[(&str, Variant)]) -> VbaResult<()> {
    if named.is_empty() { Ok(()) } else { Err(VbaError::new(NAMED_ARGUMENT_NOT_FOUND)) }
}

pub(crate) fn no_arguments(args: Vec<Variant>, named: Vec<(&str, Variant)>) -> VbaResult<()> {
    if !named.is_empty() {
        return Err(VbaError::new(NAMED_ARGUMENT_NOT_FOUND));
    }
    if !args.is_empty() {
        return Err(VbaError::new(WRONG_ARGUMENTS));
    }
    Ok(())
}

/// The value of a `Set`: error 424 for one that isn't an object.
pub fn an_object(value: Variant) -> VbaResult<Variant> {
    if matches!(value, Variant::Object(_)) { Ok(value) } else { Err(VbaError::new(424)) }
}

/// The object a member is called on: error 91 for Nothing, 424 for a value
/// that isn't an object.
fn object(target: &Variant) -> VbaResult<&Object> {
    match target {
        Variant::Object(Object::Nothing) => Err(VbaError::new(OBJECT_NOT_SET)),
        Variant::Object(object) => Ok(object),
        _ => Err(VbaError::new(OBJECT_REQUIRED)),
    }
}

/// A 0-based Variant array (`d.Keys`, `d.Items`).
fn list(items: Vec<Variant>) -> Variant {
    Variant::Array(Box::new(Array::from_items(0, items)))
}

/// `target.member(args)`, reading a property or calling a method. A member
/// that takes no arguments, given some, is error 450 (`d.Keys(0)`; write
/// `d.Keys()(0)`).
pub fn call(target: &Variant, member: &str, args: Vec<Variant>, named: Vec<(&str, Variant)>) -> VbaResult<Variant> {
    call_with(target, member, args, named, None)
}

/// [`call`] with variables among the arguments, which a method of a class
/// module may change.
pub fn call_lending(
    target: &Variant, member: &str, args: Vec<Variant>, named: Vec<(&str, Variant)>, lent: &Lent,
) -> VbaResult<Variant> {
    call_with(target, member, args, named, Some(lent.clone()))
}

fn call_with(
    target: &Variant, member: &str, args: Vec<Variant>, named: Vec<(&str, Variant)>, lent: Option<Lent>,
) -> VbaResult<Variant> {
    if let Some(group) = crate::live::group_in(target) {
        return call_with(&group?, member, args, named, lent);
    }
    let name = member;
    let member = name.to_ascii_lowercase();
    crate::live::note_change(object(target)?, &member, !args.is_empty() || !named.is_empty(), false);
    match object(target)? {
        Object::Dictionary(d) => dictionary(d, &member, args, named),
        Object::Collection(c) => collection(c, &member, args, named),
        Object::Range(_) => match member.as_str() {
            "count" => {
                no_arguments(args, named)?;
                range::count(target)
            }
            "item" => {
                let mut slots = bind(&["rowindex", "columnindex"], args, named)?;
                let i = required(&mut slots[0])?;
                range::item(target, &i, slots[1].as_ref())
            }
            "goalseek" => {
                let Object::Range(range) = object(target)? else { return Err(VbaError::new(NO_SUCH_MEMBER)) };
                crate::live::goal_seek(range, args, named).map(Variant::Boolean)
            }
            method if crate::live::METHODS.contains(&method) => {
                let Object::Range(range) = object(target)? else { return Err(VbaError::new(NO_SUCH_MEMBER)) };
                crate::live::call(range, method, args, named)?;
                // `Replace` says so whether it finds anything or not.
                Ok(if matches!(method, "replace" | "consolidate" | "createnames") { Variant::Boolean(true) } else { Variant::Empty })
            }
            _ => Err(VbaError::new(NO_SUCH_MEMBER)),
        },
        Object::Sort(sort) => sort.call(&member, args, named),
        Object::Shape(shape) => shape.call(&member, args, named),
        Object::Drawing(drawing) => drawing.call(&member, args, named),
        Object::Worksheet(sheet) => match member.as_str() {
            "delete" | "move" | "copy" => {
                crate::live::call_sheet(sheet, &member, args, named)?;
                Ok(if member == "delete" { Variant::Boolean(true) } else { Variant::Empty })
            }
            protection if crate::live::PROTECTION.contains(&protection) => crate::live::protect(sheet, protection, args, named),
            "paste" => {
                crate::live::paste(sheet.sheet.as_ref(), args, named)?;
                Ok(Variant::Empty)
            }
            "sort" => {
                no_arguments(args, named)?;
                crate::live::sheet_sort(sheet)
            }
            "outline" => {
                no_arguments(args, named)?;
                crate::live::sheet_outline(sheet)
            }
            // `xlWorksheet`
            "type" => no_arguments(args, named).map(|()| Variant::Long(-4167)),
            "autofilter" | "autofiltermode" | "filtermode" | "showalldata" => {
                no_arguments(args, named)?;
                crate::live::sheet_filter(sheet, &member)
            }
            "tab.color" | "tab.colorindex" => crate::live::tab_color(sheet, &member),
            "chartobjects" => crate::live::chart_objects(sheet, args, named),
            shapes if crate::live::COLLECTIONS.contains(&shapes) => crate::live::shapes(sheet, shapes, args, named),
            "name" => {
                no_arguments(args, named)?;
                range::name(target)
            }
            "select" | "activate" if args.is_empty() && named.is_empty() => {
                let_member(target, &member, args, &Variant::Empty, false)?;
                Ok(Variant::Empty)
            }
            _ => Err(VbaError::new(NO_SUCH_MEMBER)),
        },
        Object::List(list) => match member.as_str() {
            "count" => {
                no_arguments(args, named)?;
                list.count()
            }
            "item" => {
                let mut slots = bind(&["index"], args, named)?;
                list.item(&required(&mut slots[0])?)
            }
            "add" => list.add(args, named),
            "unlist" => {
                no_arguments(args, named)?;
                list.unlist().map(|()| Variant::Empty)
            }
            "resize" => {
                let mut slots = bind(&["range"], args, named)?;
                list.resize(&required(&mut slots[0])?).map(|()| Variant::Empty)
            }
            "delete" => {
                no_arguments(args, named)?;
                list.delete().map(|()| Variant::Empty)
            }
            "autofilter" | "showautofilter" | "sort" => {
                no_arguments(args, named)?;
                list.filter(&member)
            }
            _ => Err(VbaError::new(NO_SUCH_MEMBER)),
        },
        Object::Net(net) => net.call(&member, args, &named),
        Object::FileSystem => crate::paths::call(&member, args, named),
        Object::TextStream(stream) => stream.call(&member, args, named),
        Object::Ribbon(ribbon) => ribbon.call(&member, args, named),
        Object::Name(name) if member == "delete" => {
            no_arguments(args, named)?;
            name.delete().map(|()| Variant::Empty)
        }
        Object::Name(name) => {
            no_arguments(args, named)?;
            match member.as_str() {
                "name" => Ok(name.name()),
                "index" => name.index(),
                "parent" => name.parent(),
                "comment" => Ok(name.comment()),
                _ => Err(VbaError::new(NO_SUCH_MEMBER)),
            }
        }
        Object::Attached(attached) if attached.is_changed_by(&member) => attached.change(&member, args, named),
        Object::Attached(attached) if matches!(&**attached, crate::cells::Attached::Sheets(_)) => match &**attached {
            crate::cells::Attached::Sheets(sheets) => sheets.call(&member, args, named),
            _ => Err(VbaError::new(NO_SUCH_MEMBER)),
        },
        Object::Attached(attached) => {
            no_arguments(args, named)?;
            attached.call(&member)
        }
        Object::RegExp(regexp) => regexp.call(&member, args, named),
        Object::Matches(matches) => matches.call(&member, args, named),
        Object::Match(found) => found.call(&member, args, named),
        Object::SubMatches(groups) => groups.call(&member, args, named),
        Object::Instance(instance) => instance.call(&member, Args::with_names(args, named).lending(lent)),
        Object::Application if named.is_empty() => worksheet::call(name, &args, worksheet::Form::Application),
        Object::WorksheetFunction if named.is_empty() => {
            worksheet::call(name, &args, worksheet::Form::WorksheetFunction)
        }
        Object::Application | Object::WorksheetFunction => Err(VbaError::new(NO_NAMED_ARGUMENTS)),
        Object::Workbook if args.is_empty() && named.is_empty() => crate::live::of_workbook(&member).unwrap_or_else(|| Err(member_of_workbook(name))),
        Object::Workbook => Err(member_of_workbook(name)),
        Object::Nothing => Err(VbaError::new(OBJECT_NOT_SET)),
    }
}

fn dictionary(d: &Dictionary, member: &str, args: Vec<Variant>, named: Vec<(&str, Variant)>) -> VbaResult<Variant> {
    let mut data = lock(&d.0);
    if matches!(member, "add" | "remove" | "removeall") {
        changing(&d.0, &data);
    }
    match member {
        "add" => {
            let mut slots = bind(&["key", "item"], args, named)?;
            let (key, item) = (required(&mut slots[0])?, required(&mut slots[1])?);
            data.add(key, item)?;
            Ok(Variant::Empty)
        }
        "count" => {
            no_arguments(args, named)?;
            Ok(Variant::Long(data.len as i32))
        }
        "exists" => {
            let mut slots = bind(&["key"], args, named)?;
            let key = required(&mut slots[0])?;
            Ok(Variant::Boolean(data.position(&key)?.is_some()))
        }
        "item" => {
            let mut slots = bind(&["key"], args, named)?;
            let key = required(&mut slots[0])?;
            match data.position(&key)? {
                Some(at) => Ok(data.entries[at].as_ref().map(|(_, item)| item.clone()).unwrap_or_default()),
                None => {
                    changing(&d.0, &data);
                    data.add(key, Variant::Empty)?;
                    Ok(Variant::Empty)
                }
            }
        }
        "keys" | "items" => {
            no_arguments(args, named)?;
            let keys = member == "keys";
            Ok(list(data.live().map(|(k, item)| if keys { k.clone() } else { item.clone() }).collect()))
        }
        "remove" => {
            let mut slots = bind(&["key"], args, named)?;
            let key = required(&mut slots[0])?;
            data.remove(&key)?;
            Ok(Variant::Empty)
        }
        "removeall" => {
            no_arguments(args, named)?;
            let mode = data.mode;
            *data = DictionaryData { mode, ..DictionaryData::default() };
            Ok(Variant::Empty)
        }
        "comparemode" => {
            no_arguments(args, named)?;
            Ok(Variant::Long(data.mode))
        }
        _ => Err(VbaError::new(NO_SUCH_MEMBER)),
    }
}

fn collection(c: &Collection, member: &str, args: Vec<Variant>, named: Vec<(&str, Variant)>) -> VbaResult<Variant> {
    let mut data = lock(&c.0);
    if matches!(member, "add" | "remove") {
        changing(&c.0, &data);
    }
    match member {
        "add" => {
            let mut slots = bind(&["item", "key", "before", "after"], args, named)?;
            let item = required(&mut slots[0])?;
            let (key, before, after) = (slots[1].take(), slots[2].take(), slots[3].take());
            data.add(item, key, before, after)?;
            Ok(Variant::Empty)
        }
        "count" => {
            no_arguments(args, named)?;
            Ok(Variant::Long(data.order.len() as i32))
        }
        "item" => {
            let mut slots = bind(&["index"], args, named)?;
            let index = required(&mut slots[0])?;
            let at = data.position(&index)?;
            Ok(data.item(at))
        }
        "remove" => {
            let mut slots = bind(&["index"], args, named)?;
            let index = required(&mut slots[0])?;
            data.remove(&index)?;
            Ok(Variant::Empty)
        }
        _ => Err(VbaError::new(NO_SUCH_MEMBER)),
    }
}

/// `target.member(args) = value` (`d.Item(k) = v`, `d(k) = v`, `d.Key(k) =
/// k2`, `d.CompareMode = vbTextCompare`); `set` for `Set … = object`.
pub fn let_member(target: &Variant, member: &str, args: Vec<Variant>, value: &Variant, set: bool) -> VbaResult<()> {
    if let Some(group) = crate::live::group_in(target) {
        return let_member(&group?, member, args, value, set);
    }
    let member = member.to_ascii_lowercase();
    crate::live::note_change(object(target)?, &member, !args.is_empty(), true);
    if let Object::Range(range) = object(target)? {
        // `o(2) = x`: a cell of the Range.
        if let ("item", [row, rest @ ..]) = (member.as_str(), args.as_slice()) {
            return let_member(&range::item(target, row, rest.first())?, "value", Vec::new(), value, set);
        }
        if let Some(done) = crate::live::assign(range, &member, value) {
            return done;
        }
    }
    // `x = obj` takes the object's value; `Set x = obj` the object.
    let value = if set { value.clone() } else { VbaType::Variant.assign(value)? };
    match object(target)? {
        Object::Instance(instance) => instance.assign(&member, Args::new(args), &value, set),
        Object::Dictionary(d) => {
            let mut data = lock(&d.0);
            changing(&d.0, &data);
            match (member.as_str(), args.as_slice()) {
                ("item", [key]) => match data.position(key)? {
                    Some(at) => {
                        if let Some((_, item)) = data.entries[at].as_mut() {
                            *item = value;
                        }
                        Ok(())
                    }
                    None => data.add(key.clone(), value),
                },
                ("key", [old]) => {
                    let at = data.position(old)?.ok_or_else(|| VbaError::new(KEY_NOT_FOUND))?;
                    let id = data.key(&value)?;
                    if data.index.contains_key(&id) {
                        return Err(VbaError::new(KEY_EXISTS));
                    }
                    let old_id = data.key(old)?;
                    data.index.remove(&old_id);
                    data.index.insert(id, at);
                    if let Some((key, _)) = data.entries[at].as_mut() {
                        *key = value;
                    }
                    Ok(())
                }
                ("comparemode", []) => {
                    let mode = c_lng(&value)?;
                    // The mode it has already is no change.
                    if mode < 0 || (data.len > 0 && mode != data.mode) {
                        return Err(VbaError::invalid_call());
                    }
                    data.mode = mode;
                    Ok(())
                }
                ("item" | "key" | "comparemode", _) => Err(VbaError::new(WRONG_ARGUMENTS)),
                _ => Err(VbaError::new(NO_SUCH_MEMBER)),
            }
        }
        Object::Net(net) => net.assign(&member, &args, value),
        Object::Sort(sort) if args.is_empty() => sort.assign(&member, &value),
        Object::List(list) if args.is_empty() && member == "showautofilter" => list.show_filter(&value),
        Object::List(list) if args.is_empty() && matches!(member.as_str(), "name" | "displayname") => list.rename(&member, &value),
        Object::List(list) if args.is_empty() && matches!(member.as_str(), "showtotals" | "totalscalculation") => list.set_totals(&member, &value),
        Object::List(list) if args.is_empty() && crate::tables::STYLES.contains(&member.as_str()) => list.style(),
        Object::Sort(_) => Err(VbaError::new(WRONG_ARGUMENTS)),
        Object::Shape(shape) => shape.assign(&member, &value),
        Object::Drawing(drawing) => drawing.assign(&member, &value),
        // `c(1) = x`: Item has no Let.
        Object::RegExp(regexp) if args.is_empty() => regexp.assign(&member, &value),
        Object::RegExp(_) | Object::Matches(_) | Object::Match(_) | Object::SubMatches(_) => {
            Err(VbaError::new(WRONG_ARGUMENTS))
        }
        Object::Collection(_) => Err(VbaError::new(NO_PROPERTY_LET)),
        Object::Range(_) => change_cell(&member),
        // As `r.Interior.Color = 1` and `r.Font.Bold = True`.
        Object::Attached(attached) => match &**attached {
            crate::cells::Attached::Interior(range) | crate::cells::Attached::Font(range)
                if range.sheet.as_ref().is_some_and(|s| s.live().is_some()) =>
            {
                let part = if matches!(&**attached, crate::cells::Attached::Interior(_)) { "interior" } else { "font" };
                crate::live::assign(range, &format!("{part}.{member}"), &value).unwrap_or(Err(range::application_error()))
            }
            crate::cells::Attached::Interior(_) => change_cell("interior"),
            crate::cells::Attached::Font(_) => change_cell("font"),
            crate::cells::Attached::Sheets(sheets) => sheets.assign(&member, &value),
            crate::cells::Attached::Comment(_) | crate::cells::Attached::Validation(_) => attached.assign(&member, &value),
            _ => Err(VbaError::new(NO_SUCH_MEMBER)),
        },
        Object::Worksheet(on) if on.sheet.live().is_some_and(|live| !live.is_calculating()) => {
            on.sheet.live().map_or(Ok(()), |live| live.change_sheet(&member, &value))
        }
        Object::Worksheet(_) if matches!(member.as_str(), "name" | "select" | "activate" | "calculate") || member.starts_with("tab.") => Ok(()),
        Object::Name(name) if args.is_empty() => name.assign(&member, &value),
        Object::Worksheet(_) | Object::Application | Object::WorksheetFunction | Object::List(_) | Object::Name(_) | Object::FileSystem | Object::TextStream(_) | Object::Ribbon(_) => Err(VbaError::new(NO_SUCH_MEMBER)),
        Object::Workbook if member == "saved" && args.is_empty() => crate::live::set_saved(&value),
        Object::Workbook => Err(member_of_workbook(&member)),
        Object::Nothing => Err(VbaError::new(OBJECT_NOT_SET)),
    }
}

/// A function called from a cell changes a Range's `member`: Excel raises
/// error 1004 for what is in the cell and its fill, and passes over the rest.
pub(crate) fn change_cell(member: &str) -> VbaResult<()> {
    match member.split_once('.').map_or(member, |(part, _)| part) {
        "value" | "value2" | "formula" | "formula2" | "formulalocal" | "formular1c1" | "formula2r1c1" | "formulaarray"
        | "item" | "interior" | "addcomment" => Err(range::application_error()),
        "font" | "characters" | "borders" | "numberformat" | "numberformatlocal" | "columnwidth" | "rowheight" | "hidden"
        | "horizontalalignment" | "verticalalignment" | "wraptext" | "locked" | "formulahidden" | "indentlevel" | "orientation"
        | "shrinktofit" | "style" | "select" | "activate" | "autofit" | "insertindent" | "clearformats" | "clearcomments" | "clearnotes" | "calculate" => Ok(()),
        _ => Err(VbaError::new(NO_SUCH_MEMBER)),
    }
}

/// `vbMethod`, `vbGet`, `vbLet` and `vbSet`, which may be added together.
const METHOD: i32 = 1;
const GET: i32 = 2;
const LET: i32 = 4;
const SET: i32 = 8;

/// `CallByName(target, member, kind, args…)`. Nothing is error 5, a member
/// the object doesn't have, or a kind that is none of the four, 438, and a
/// member of the other kind 450.
pub fn call_by_name(
    target: &Variant, member: &Variant, kind: &Variant, mut args: Vec<Variant>, lent: &Lent,
) -> VbaResult<Variant> {
    if matches!(target, Variant::Object(Object::Nothing)) {
        return Err(VbaError::invalid_call());
    }
    let member = c_str(member)?.to_string().to_ascii_lowercase();
    let kind = c_lng(kind)?;
    if kind & (METHOD | GET) != 0 {
        if let Object::Instance(instance) = object(target)? {
            let name = instance.full_name(&member);
            let is_method = instance.class().methods.contains(&name.as_str());
            if instance.class().has(&name) && kind & (if is_method { METHOD } else { GET }) == 0 {
                return Err(VbaError::new(WRONG_ARGUMENTS));
            }
        }
        return call_lending(target, &member, args, vec![], lent);
    }
    if kind & (LET | SET) == 0 {
        return Err(VbaError::new(NO_SUCH_MEMBER));
    }
    let value = args.pop().ok_or_else(|| VbaError::new(WRONG_ARGUMENTS))?;
    let_member(target, &member, args, &value, kind & SET != 0)?;
    Ok(Variant::Empty)
}

/// `Application`, as a value.
pub fn application() -> Variant {
    Variant::Object(Object::Application)
}

/// `ThisWorkbook`, as a value.
pub fn workbook() -> Variant {
    Variant::Object(Object::Workbook)
}

/// Looks at a `Workbook` variable before a statement uses its members, which are written out as
/// `ThisWorkbook`'s: error 91 for Nothing. `hidden`: the procedure has an `On Error`, which would go on in
/// the middle of the statement, so the macro stops whatever it says.
pub fn check_workbook(value: &Variant, hidden: bool) -> VbaResult<()> {
    let error = match value {
        Variant::Object(Object::Workbook) => return Ok(()),
        Variant::Object(Object::Nothing) => VbaError::new(OBJECT_NOT_SET),
        _ => return Err(crate::live::stop_with(VbaError::new(crate::error::TYPE_MISMATCH))),
    };
    Err(if hidden { crate::live::stop_with(error) } else { error })
}

/// The workbook reached a place that only knows it when the code runs.
pub(crate) fn member_of_workbook(member: &str) -> VbaError {
    crate::live::stop_with(VbaError::with_description(NO_SUCH_MEMBER, format!("Codcel can't use {member} of a workbook held as an Object or a Variant")))
}

/// `WorksheetFunction`, as a value.
pub fn worksheet_function() -> Variant {
    Variant::Object(Object::WorksheetFunction)
}

/// The items `For Each x In obj` visits: a dictionary's keys, a
/// collection's items.
pub fn for_each(target: &Object) -> Option<Vec<Variant>> {
    match target {
        Object::Dictionary(d) => Some(lock(&d.0).live().map(|(key, _)| key.clone()).collect()),
        Object::Collection(c) => {
            let data = lock(&c.0);
            Some((0..data.order.len()).map(|at| data.item(at)).collect())
        }
        Object::Matches(matches) => Some(matches.items()),
        Object::SubMatches(groups) => Some(groups.items()),
        Object::List(list) => list.items(),
        Object::Net(net) => net.items(),
        _ => None,
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn call0(target: &Variant, member: &str, args: Vec<Variant>) -> VbaResult<Variant> {
        call(target, member, args, Vec::new())
    }

    #[test]
    fn dictionary_keys_and_items() {
        let d = new_dictionary();
        call0(&d, "Add", vec![1.0.into(), "one".into()]).unwrap_or_default();
        call0(&d, "add", vec!["a".into(), "x".into()]).unwrap_or_default();
        // 1 (Long) is the key 1# already there.
        assert_eq!(call0(&d, "Exists", vec![Variant::Long(1)]), Ok(Variant::Boolean(true)));
        assert_eq!(call0(&d, "Exists", vec!["1".into()]), Ok(Variant::Boolean(false)));
        assert_eq!(call0(&d, "Exists", vec!["A".into()]), Ok(Variant::Boolean(false)));
        assert_eq!(call0(&d, "Add", vec![Variant::Integer(1), 2.0.into()]), Err(VbaError::new(KEY_EXISTS)));
        // Reading a missing key adds it.
        assert_eq!(call0(&d, "Item", vec!["new".into()]), Ok(Variant::Empty));
        assert_eq!(call0(&d, "Count", vec![]), Ok(Variant::Long(3)));
        let alias = d.clone();
        let_member(&alias, "item", vec!["a".into()], &"y".into(), false).unwrap_or_default();
        assert_eq!(call0(&d, "item", vec!["a".into()]), Ok("y".into()));
        assert_eq!(call0(&d, "Remove", vec!["zz".into()]), Err(VbaError::new(KEY_NOT_FOUND)));
        call0(&d, "remove", vec![1.0.into()]).unwrap_or_default();
        assert_eq!(call0(&d, "Keys", vec![Variant::Long(1)]), Err(VbaError::new(WRONG_ARGUMENTS)));
        assert_eq!(call0(&d, "Exists", vec![Variant::Single(0.1)]), Ok(Variant::Boolean(false)));
        assert_eq!(call0(&d, "Exists", vec![Variant::Empty]), Ok(Variant::Boolean(false)));
        assert_eq!(let_member(&d, "CompareMode", vec![], &Variant::Long(1), false), Err(VbaError::invalid_call()));
        assert_eq!(let_member(&d, "CompareMode", vec![], &Variant::Long(0), false), Ok(()));
        call0(&d, "RemoveAll", vec![]).unwrap_or_default();
        let_member(&d, "CompareMode", vec![], &Variant::Long(1), false).unwrap_or_default();
        call0(&d, "Add", vec!["Ab".into(), 1.0.into()]).unwrap_or_default();
        assert_eq!(call0(&d, "Exists", vec!["aB".into()]), Ok(Variant::Boolean(true)));
    }

    #[test]
    fn collection_indexes_and_keys() {
        let c = new_collection();
        call(&c, "Add", vec!["b".into()], vec![("Key", "KB".into())]).unwrap_or_default();
        call0(&c, "Add", vec!["a".into(), "ka".into(), Variant::Long(1)]).unwrap_or_default();
        call0(&c, "Add", vec!["c".into(), Variant::Missing, Variant::Missing, Variant::Long(2)]).unwrap_or_default();
        let order: Vec<Variant> = for_each(&Object::Collection(match &c {
            Variant::Object(Object::Collection(c)) => c.clone(),
            _ => Collection::default(),
        }))
        .unwrap_or_default();
        assert_eq!(order, vec!["a".into(), "b".into(), "c".into()]);
        assert_eq!(call0(&c, "Item", vec!["kb".into()]), Ok("b".into()));
        assert_eq!(call0(&c, "Item", vec![Variant::Long(4)]), Err(VbaError::subscript()));
        assert_eq!(call0(&c, "Item", vec!["zz".into()]), Err(VbaError::invalid_call()));
        assert_eq!(call0(&c, "Add", vec!["d".into(), 3.0.into()]), Err(VbaError::type_mismatch()));
        assert_eq!(call0(&c, "Add", vec!["d".into(), "KA".into()]), Err(VbaError::new(KEY_EXISTS)));
        call0(&c, "Remove", vec!["ka".into()]).unwrap_or_default();
        assert_eq!(call0(&c, "Count", vec![]), Ok(Variant::Long(2)));
        assert_eq!(call0(&c, "Exists", vec!["kb".into()]), Err(VbaError::new(NO_SUCH_MEMBER)));
        assert_eq!(call0(&Variant::Object(Object::Nothing), "Count", vec![]), Err(VbaError::new(OBJECT_NOT_SET)));
    }
}
