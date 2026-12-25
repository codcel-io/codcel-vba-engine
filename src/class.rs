//! Instances of the project's own class modules (`Set c = New Counter`).
//!
//! The converter writes one [`ClassDef`] for each class a converted function
//! uses: its fields, and functions that find a member by name. An instance is
//! a reference, as in VBA: `Set b = a` makes `b` the same object. Each field
//! is a cell of its own ([`Shared`]), locked only while it is read or
//! written, so a method can call another one of the same object.
//!
//! A call through a variable of the class (`Dim c As Counter`) is a plain
//! call of the member's Rust function. One through `Object`, `Variant` or a
//! collection's item finds the member when it runs, with VBA's errors: 438
//! for a member the class doesn't have, 449 for an argument left out, 450 for
//! one too many, 448 for a name that isn't a parameter.
//!
//! Objects that refer to each other in a circle are never freed, as in VBA.
//! In VBA they go when Excel closes; in a program that keeps running each
//! calculation making such a circle keeps its memory.

use crate::control::Shared;
use crate::error::{VbaError, VbaResult, ARGUMENT_NOT_OPTIONAL, OBJECT_NOT_SET, OBJECT_REQUIRED};
use crate::objects::{NAMED_ARGUMENT_NOT_FOUND, NO_SUCH_MEMBER, WRONG_ARGUMENTS};
use crate::variant::{Object, Variant};
use crate::convert::VbaType;
use std::sync::{Arc, Mutex, OnceLock, PoisonError, Weak};

/// A class module, as the generated code describes it.
pub struct ClassDef {
    pub name: &'static str,
    /// The initial value of each field.
    pub fields: &'static [fn() -> Variant],
    /// `Class_Initialize`.
    pub initialize: Option<fn(&Instance) -> VbaResult<Variant>>,
    /// Reads a property or field, or calls a method: (object, member in lower
    /// case, arguments).
    pub call: fn(&Instance, &str, Args) -> VbaResult<Variant>,
    /// Gives a property or field a value; `true` for `Set`.
    pub assign: fn(&Instance, &str, Args, &Variant, bool) -> VbaResult<()>,
    /// The default member (`VB_UserMemId = 0`), in lower case.
    pub default: Option<&'static str>,
    /// The member `For Each` asks for the items (`VB_UserMemId = -4`).
    pub enumerator: Option<&'static str>,
    /// Its `Sub`s and `Function`s, in lower case, for `CallByName`: every
    /// other member `call` finds is a property or field.
    pub methods: &'static [&'static str],
    /// The names `call` finds, in lower case.
    pub members: &'static [&'static str],
    /// The interfaces it `Implements`, in lower case. `call` and `assign`
    /// find their members as `interface.member`.
    pub implements: &'static [&'static str],
}

impl ClassDef {
    /// Whether `call` finds this member.
    pub(crate) fn has(&self, member: &str) -> bool {
        self.members.contains(&member)
    }
}

/// An object of a class module.
///
/// A reference taken through an interface (`Dim s As Shape: Set s = New
/// Circle`) keeps it: `Set o = s` then `o.Area`, with `o` an `Object`, is the
/// interface's member, as in VBA.
#[derive(Clone)]
pub struct Instance(Arc<InstanceData>, Option<&'static ClassDef>);

struct InstanceData {
    class: &'static ClassDef,
    fields: Vec<Shared>,
    /// The `WithEvents` fields that hold it, in the order they were given it.
    /// Made for the first one.
    sinks: OnceLock<Arc<Mutex<Vec<Sink>>>>,
}

/// A `WithEvents` field: its object, which it doesn't keep alive, and position.
#[derive(Clone)]
struct Sink {
    object: Weak<InstanceData>,
    field: usize,
}

/// A field no class has: what [`Instance::field`] gives for a wrong number,
/// which generated code never asks for.
static NO_FIELD: Shared = Shared::new(|| Variant::Empty);

impl Instance {
    pub fn class(&self) -> &'static ClassDef {
        self.0.class
    }

    /// The field at this position in [`ClassDef::fields`].
    pub fn field(&self, position: usize) -> &Shared {
        self.0.fields.get(position).unwrap_or(&NO_FIELD)
    }

    /// A `WithEvents` field at this position.
    pub fn event_field(&self, position: usize) -> EventField<'_> {
        EventField { object: self, position }
    }

    /// `RaiseEvent event(args)`: calls the handler of each `WithEvents` field
    /// that holds the object, one after the other, with what the one before
    /// left in the arguments (`Cancel`). An error in a handler ends only that
    /// handler, as in Excel.
    pub fn raise(&self, event: &str, mut args: Vec<Variant>, lent: &Lent) -> VbaResult<()> {
        let sinks = self.0.sinks.get().map(|sinks| lock(sinks).clone()).unwrap_or_default();
        for Sink { object, field } in sinks {
            let Some(object) = object.upgrade() else { continue };
            let sink = Instance(object, None);
            let given = Lent::new(&vec![None; args.len()]);
            let called = Args::new(args.clone()).lending(Some(given.clone()));
            match (sink.0.class.call)(&sink, &format!("{field}.{event}"), called) {
                Err(error) if error.is_pending() => return Err(error),
                _ => {}
            }
            for (position, arg) in args.iter_mut().enumerate() {
                if let Some(left) = given.take(position) {
                    *arg = left;
                }
            }
        }
        for (position, arg) in args.into_iter().enumerate() {
            if let Some(variable) = lock(&lent.0).get_mut(position) {
                variable.left = Some(arg);
            }
        }
        Ok(())
    }

    /// The class whose members the reference shows: the interface it was
    /// taken through, or its own.
    fn shown(&self) -> &'static ClassDef {
        self.1.unwrap_or(self.0.class)
    }

    /// `member`, as [`ClassDef::call`] finds it.
    pub(crate) fn full_name(&self, member: &str) -> String {
        match self.1 {
            Some(interface) => format!("{}.{member}", interface.name.to_ascii_lowercase()),
            None => member.to_string(),
        }
    }

    /// `member(args) = value`, found by name.
    pub(crate) fn assign(&self, member: &str, args: Args, value: &Variant, set: bool) -> VbaResult<()> {
        (self.0.class.assign)(self, &self.full_name(member), args, value, set)
    }

    /// The object as a value (`Me`).
    pub fn value(&self) -> Variant {
        Variant::Object(Object::Instance(self.clone()))
    }

    /// The object's address, which two variables share when they hold it.
    pub(crate) fn address(&self) -> usize {
        Arc::as_ptr(&self.0) as usize
    }

    /// `member(args)`, found by name.
    pub fn call(&self, member: &str, args: Args) -> VbaResult<Variant> {
        (self.0.class.call)(self, &self.full_name(member), args)
    }

    /// The default member's value for these arguments (`bag(1)`, `x = money`):
    /// error 438 for a class without one.
    pub fn default_member(&self, args: Vec<Variant>) -> VbaResult<Variant> {
        let member = self.shown().default.ok_or_else(no_such_member)?;
        let value = self.call(member, Args::new(args))?;
        match &value {
            // A default member may give an object with one of its own.
            Variant::Object(Object::Instance(other)) if other.address() != self.address() => Ok(value),
            Variant::Object(Object::Instance(_)) => Err(no_such_member()),
            _ => Ok(value),
        }
    }

    /// What `x = object` takes.
    pub fn default_value(&self) -> VbaResult<Variant> {
        self.default_member(Vec::new()).map(|v| v.default_value())
    }

    /// `object(args) = value`.
    pub fn assign_default(&self, args: Vec<Variant>, value: &Variant, set: bool) -> VbaResult<()> {
        let member = self.shown().default.ok_or_else(no_such_member)?;
        self.assign(member, Args::new(args), value, set)
    }

    /// The items `For Each` visits.
    pub fn items(&self) -> VbaResult<Vec<Variant>> {
        let member = self.shown().enumerator.ok_or_else(no_such_member)?;
        match self.call(member, Args::new(Vec::new()))? {
            Variant::Object(Object::Instance(other)) if other.address() == self.address() => Err(no_such_member()),
            items => crate::arrays::for_each(&items),
        }
    }
}

/// A `Private WithEvents x As Counter` field: an object given to it calls
/// its handlers (`x_Changed`) from then on, and the one it held no longer.
pub struct EventField<'a> {
    object: &'a Instance,
    position: usize,
}

impl EventField<'_> {
    pub fn get(&self) -> Variant {
        self.object.field(self.position).get()
    }

    pub fn read<T>(&self, f: impl FnOnce(&Variant) -> T) -> T {
        self.object.field(self.position).read(f)
    }

    pub fn set(&self, value: Variant) {
        if let Variant::Object(Object::Instance(source)) = self.get() {
            self.connect(&source, false);
        }
        if let Variant::Object(Object::Instance(source)) = &value {
            self.connect(source, true);
        }
        self.object.field(self.position).set(value);
    }

    fn connect(&self, source: &Instance, on: bool) {
        let sinks = source.0.sinks.get_or_init(Arc::default);
        let mut list = lock(sinks);
        crate::journal::changing(sinks, &list);
        let own = Arc::downgrade(&self.object.0);
        list.retain(|s| s.object.strong_count() > 0 && !(s.field == self.position && s.object.ptr_eq(&own)));
        if on {
            list.push(Sink { object: own, field: self.position });
        }
    }
}

fn lock<T>(mutex: &Mutex<T>) -> std::sync::MutexGuard<'_, T> {
    mutex.lock().unwrap_or_else(PoisonError::into_inner)
}

impl PartialEq for Instance {
    fn eq(&self, other: &Self) -> bool {
        Arc::ptr_eq(&self.0, &other.0)
    }
}

/// Only the class: objects may refer to each other in a circle.
impl std::fmt::Debug for Instance {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        write!(f, "{} object", self.0.class.name)
    }
}

/// Frees a chain of objects (a linked list) one after the other: each freed
/// inside the last one's `drop` would run out of stack for a long one.
impl Drop for InstanceData {
    fn drop(&mut self) {
        let mut waiting: Vec<Instance> = Vec::new();
        let take = |data: &mut InstanceData, waiting: &mut Vec<Instance>| {
            for field in &mut data.fields {
                if let Some(Variant::Object(Object::Instance(held))) = field.take() {
                    waiting.push(held);
                }
            }
        };
        take(self, &mut waiting);
        while let Some(Instance(held, _)) = waiting.pop() {
            if let Some(mut data) = Arc::into_inner(held) {
                take(&mut data, &mut waiting);
            }
        }
    }
}

/// Error 438.
pub fn no_such_member() -> VbaError {
    VbaError::new(NO_SUCH_MEMBER)
}

/// The arguments of a member found by name.
#[derive(Debug, Clone, Default)]
pub struct Args {
    given: Vec<Variant>,
    named: Vec<(String, Variant)>,
    lent: Option<Lent>,
}

/// The variables among the arguments of a call that finds its member as it
/// runs: a `ByRef` parameter changes the variable itself.
///
/// The caller gives a value for each and the type each was declared with, and
/// puts back what the method left in them, also when it failed.
#[derive(Debug, Clone, Default)]
pub struct Lent(Arc<Mutex<Vec<LentVariable>>>);

#[derive(Debug, Clone, Default)]
struct LentVariable {
    /// The type it was declared with; None for an argument that isn't a
    /// variable, or whose type isn't checked (an object, an array).
    declared: Option<VbaType>,
    left: Option<Variant>,
}

impl Lent {
    /// One for each argument: those without a name, then those with one.
    pub fn new(declared: &[Option<VbaType>]) -> Lent {
        let variables = declared.iter().map(|&declared| LentVariable { declared, left: None }).collect();
        Lent(Arc::new(Mutex::new(variables)))
    }

    /// What the method left in the argument; None when its parameter isn't
    /// `ByRef`, or the call never got to it.
    pub fn take(&self, argument: usize) -> Option<Variant> {
        self.0.lock().unwrap_or_else(PoisonError::into_inner).get_mut(argument)?.left.take()
    }
}

/// [`Lent`] by parameter.
pub struct LentParameters {
    lent: Option<Lent>,
    /// For each parameter, the argument it was given.
    arguments: Vec<Option<usize>>,
}

impl LentParameters {
    /// A variable given to a `ByRef` parameter of the type `parameter` must
    /// have been declared with it: error 13 otherwise. A value that isn't a
    /// variable is converted instead.
    pub fn check(&self, position: usize, parameter: VbaType) -> VbaResult<()> {
        let argument = self.arguments.get(position).copied().flatten();
        let declared = self.lent.as_ref().zip(argument).and_then(|(lent, argument)| {
            lent.0.lock().unwrap_or_else(PoisonError::into_inner).get(argument)?.declared
        });
        match declared {
            Some(declared) if declared != parameter => Err(VbaError::type_mismatch()),
            _ => Ok(()),
        }
    }

    /// The parameter's value after the call.
    pub fn give_back(&self, position: usize, value: Variant) {
        let argument = self.arguments.get(position).copied().flatten();
        if let Some((lent, argument)) = self.lent.as_ref().zip(argument) {
            if let Some(variable) = lent.0.lock().unwrap_or_else(PoisonError::into_inner).get_mut(argument) {
                variable.left = Some(value);
            }
        }
    }
}

impl Args {
    pub fn new(given: Vec<Variant>) -> Args {
        Args { given, named: Vec::new(), lent: None }
    }

    pub fn with_names(given: Vec<Variant>, named: Vec<(&str, Variant)>) -> Args {
        Args { given, named: named.into_iter().map(|(n, v)| (n.to_ascii_lowercase(), v)).collect(), lent: None }
    }

    pub(crate) fn lending(self, lent: Option<Lent>) -> Args {
        Args { lent, ..self }
    }

    /// The variables given to the parameters of these names (lower case).
    pub fn lent(&self, params: &[&str]) -> LentParameters {
        let argument = |(i, name): (usize, &&str)| match i < self.given.len() {
            true => Some(i),
            false => self.named.iter().position(|(n, _)| n == name).map(|at| self.given.len() + at),
        };
        LentParameters { lent: self.lent.clone(), arguments: params.iter().enumerate().map(argument).collect() }
    }

    /// The arguments in the order of `params` (name in lower case, whether it
    /// is `Optional`), one left out as Missing. With `rest` a last array holds
    /// those after them (`ParamArray`).
    pub fn bind(self, params: &[(&str, bool)], rest: bool) -> VbaResult<Vec<Variant>> {
        let mut given = self.given;
        let more = if given.len() > params.len() { given.split_off(params.len()) } else { Vec::new() };
        if !rest && !more.is_empty() {
            return Err(VbaError::new(WRONG_ARGUMENTS));
        }
        given.resize(params.len(), Variant::Missing);
        for (name, value) in self.named {
            let at = params
                .iter()
                .position(|(p, _)| *p == name)
                .filter(|&at| matches!(given[at], Variant::Missing))
                .ok_or_else(|| VbaError::new(NAMED_ARGUMENT_NOT_FOUND))?;
            given[at] = value;
        }
        if params.iter().zip(&given).any(|((_, optional), v)| !optional && matches!(v, Variant::Missing)) {
            return Err(VbaError::new(ARGUMENT_NOT_OPTIONAL));
        }
        if rest {
            given.push(crate::arrays::array_of(0, more));
        }
        Ok(given)
    }

    /// `value(args)` for a field, or a property without parameters: the
    /// arguments, if any, index what it holds (`bag.All(2)`).
    pub fn index(self, value: Variant) -> VbaResult<Variant> {
        if !self.named.is_empty() {
            return Err(VbaError::new(NAMED_ARGUMENT_NOT_FOUND));
        }
        if self.given.is_empty() {
            return Ok(value);
        }
        crate::control::index(&value, &self.given)
    }

    pub fn is_empty(&self) -> bool {
        self.given.is_empty() && self.named.is_empty()
    }

    /// `holder(args) = value`: an item of the object a member gives.
    pub fn assign(self, holder: Variant, value: &Variant, set: bool) -> VbaResult<()> {
        if !self.named.is_empty() {
            return Err(VbaError::new(NAMED_ARGUMENT_NOT_FOUND));
        }
        match &holder {
            Variant::Object(Object::Instance(instance)) => instance.assign_default(self.given, value, set),
            _ => crate::objects::let_member(&holder, "item", self.given, value, set),
        }
    }

    /// For a member that takes none.
    pub fn none(self) -> VbaResult<()> {
        if self.is_empty() {
            Ok(())
        } else {
            Err(VbaError::new(WRONG_ARGUMENTS))
        }
    }
}

/// `New Counter`: `Class_Initialize` runs before it returns.
pub fn create(class: &'static ClassDef) -> VbaResult<Variant> {
    let fields = class.fields.iter().map(|initial| Shared::field(*initial)).collect();
    let instance = Instance(Arc::new(InstanceData { class, fields, sinks: OnceLock::new() }), None);
    if let Some(initialize) = class.initialize {
        initialize(&instance)?;
    }
    Ok(instance.value())
}

/// The object in a variable `As New Counter`: made now if it holds Nothing.
pub fn auto(variable: &mut Variant, class: &'static ClassDef) -> VbaResult<Variant> {
    if matches!(variable, Variant::Object(Object::Nothing)) {
        *variable = create(class)?;
    }
    Ok(variable.clone())
}

/// [`auto`] for a module-level variable or a field. It isn't locked while
/// `Class_Initialize` runs, which may use it.
pub fn auto_shared(variable: &Shared, class: &'static ClassDef) -> VbaResult<Variant> {
    let value = variable.get();
    if !matches!(value, Variant::Object(Object::Nothing)) {
        return Ok(value);
    }
    let made = create(class)?;
    variable.set(made.clone());
    Ok(made)
}

/// The object a member of `class` is called on: error 91 for Nothing, 424 for
/// a value that isn't an object, 13 for an object of another class.
pub fn of(value: &Variant, class: &'static ClassDef) -> VbaResult<Instance> {
    match value {
        Variant::Object(Object::Instance(instance)) if std::ptr::eq(instance.0.class, class) => {
            Ok(Instance(instance.0.clone(), None))
        }
        Variant::Object(Object::Nothing) => Err(VbaError::new(OBJECT_NOT_SET)),
        Variant::Object(_) => Err(VbaError::type_mismatch()),
        _ => Err(VbaError::new(OBJECT_REQUIRED)),
    }
}

/// Whether the object is of the class, or implements it.
fn has_interface(instance: &Instance, class: &'static ClassDef) -> bool {
    std::ptr::eq(instance.0.class, class)
        || instance.0.class.implements.iter().any(|name| name.eq_ignore_ascii_case(class.name))
}

/// What `Set c = value` gives a variable declared `As` the class: the object,
/// taken through the class when it is an interface the object's implements.
pub fn checked(value: Variant, class: &'static ClassDef) -> VbaResult<Variant> {
    if matches!(value, Variant::Object(Object::Nothing)) {
        return Ok(value);
    }
    match &value {
        Variant::Object(Object::Instance(instance)) if has_interface(instance, class) => {
            let interface = (!std::ptr::eq(instance.0.class, class)).then_some(class);
            Ok(Instance(instance.0.clone(), interface).value())
        }
        _ => of(&value, class).map(|_| value),
    }
}

/// `TypeOf value Is Counter`: error 91 for Nothing.
pub fn is(value: &Variant, class: &'static ClassDef) -> VbaResult<Variant> {
    match value {
        Variant::Object(Object::Nothing) => Err(VbaError::new(OBJECT_NOT_SET)),
        Variant::Object(Object::Instance(instance)) => Ok(Variant::Boolean(has_interface(instance, class))),
        _ => Ok(Variant::Boolean(false)),
    }
}

/// Whether a member of `value` is a class module's, for a member name that
/// Ranges have too (`Value`, `Row`).
pub fn is_instance(value: &Variant) -> bool {
    matches!(value, Variant::Object(Object::Instance(_)))
}

#[cfg(test)]
mod tests {
    use super::*;

    /// `Public NextNode As Node`, `Public Size As Long`.
    static NODE: ClassDef = ClassDef {
        name: "Node",
        fields: &[|| Variant::Object(Object::Nothing), || Variant::Long(0)],
        initialize: None,
        call: |me, member, args| match member {
            "grow" => {
                let lent = args.lent(&["n"]);
                let mut given = args.bind(&[("n", false)], false)?.into_iter();
                let mut n = given.next().unwrap_or_default();
                lent.check(0, VbaType::Long)?;
                n = crate::ops::add(&n, &me.field(1).get(), crate::ops::Promote::No)?;
                lent.give_back(0, n);
                Err(VbaError::new(1000))
            }
            "size" => args.index(me.field(1).get()),
            _ => Err(no_such_member()),
        },
        assign: |me, member, args, value, _| match member {
            "size" => {
                args.none()?;
                me.field(1).set(value.clone());
                Ok(())
            }
            _ => Err(no_such_member()),
        },
        default: None,
        enumerator: None,
        methods: &["grow"],
        members: &["grow", "size"],
        implements: &[],
    };

    #[test]
    fn a_long_chain_is_freed_without_running_out_of_stack() {
        let mut head = Variant::Object(Object::Nothing);
        for _ in 0..200_000 {
            let node = create(&NODE).unwrap_or_default();
            if let Ok(node) = of(&node, &NODE) {
                node.field(0).set(head);
            }
            head = node;
        }
        assert!(is_instance(&head));
        drop(head);
    }

    #[test]
    fn members_are_found_by_name_with_the_errors_of_vba() {
        let node = create(&NODE).unwrap_or_default();
        let call = |member: &str, args| crate::objects::call(&node, member, args, vec![]).map_err(|e| e.number);
        assert_eq!(crate::objects::let_member(&node, "Size", vec![], &Variant::Long(4), false), Ok(()));
        assert_eq!(call("SIZE", vec![]), Ok(Variant::Long(4)));
        assert_eq!(call("colour", vec![]), Err(438));
        assert_eq!(node.type_name(), "Node");
        // What a method leaves in a variable it is lent, also when it fails.
        let grow = |declared| {
            let lent = Lent::new(&[declared]);
            let result = crate::objects::call_lending(&node, "Grow", vec![Variant::Long(3)], vec![], &lent);
            (result.map_err(|e| e.number), lent.take(0))
        };
        assert_eq!(grow(Some(VbaType::Long)), (Err(1000), Some(Variant::Long(7))));
        assert_eq!(grow(None), (Err(1000), Some(Variant::Long(7))));
        assert_eq!(grow(Some(VbaType::Variant)), (Err(13), None));
        let by_name = |member: &str, kind: i32, args| {
            crate::objects::call_by_name(&node, &member.into(), &kind.into(), args, &Lent::default()).map_err(|e| e.number)
        };
        assert_eq!(by_name("Size", 2, vec![]), Ok(Variant::Long(4)));
        assert_eq!(by_name("Size", 1, vec![]), Err(450));
        assert_eq!(by_name("Size", 0, vec![]), Err(438));
        assert_eq!(by_name("colour", 3, vec![]), Err(438));
        // No default member, and nothing for `For Each`.
        assert_eq!(crate::convert::c_lng(&node).map_err(|e| e.number), Err(438));
        assert_eq!(crate::arrays::for_each(&node).map_err(|e| e.number), Err(438));
    }

    #[test]
    fn arguments_go_to_their_parameters() {
        let params = [("amount", false), ("times", true)];
        let bind = |given, named, rest| Args::with_names(given, named).bind(&params, rest).map_err(|e| e.number);
        let (one, two) = (Variant::Long(1), Variant::Long(2));
        assert_eq!(bind(vec![one.clone()], vec![], false), Ok(vec![one.clone(), Variant::Missing]));
        assert_eq!(bind(vec![], vec![("Times", two.clone()), ("amount", one.clone())], false), Ok(vec![one.clone(), two.clone()]));
        assert_eq!(bind(vec![], vec![], false), Err(449));
        assert_eq!(bind(vec![one.clone(), two.clone(), two.clone()], vec![], false), Err(450));
        assert_eq!(bind(vec![one.clone()], vec![("wrong", two.clone())], false), Err(448));
        assert_eq!(bind(vec![one.clone(), two.clone(), two], vec![], true).map(|v| v.len()), Ok(3));
    }

    #[test]
    fn a_variable_as_new_makes_its_object_when_it_is_used() {
        let mut variable = Variant::Object(Object::Nothing);
        let first = auto(&mut variable, &NODE);
        assert_eq!(auto(&mut variable, &NODE), first);
        assert_eq!(checked(variable, &NODE), first);
        assert_eq!(checked(crate::objects::new_collection(), &NODE).map_err(|e| e.number), Err(13));
        assert_eq!(is(&Variant::Object(Object::Nothing), &NODE).map_err(|e| e.number), Err(91));
    }
}
