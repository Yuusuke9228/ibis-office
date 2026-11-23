// SPDX-License-Identifier: AGPL-3.0-only

//! In-memory execution of procedural VBA modules.

use crate::host::NoHost;
use crate::syntax::PropertyKind;
use crate::syntax::{
    Binary, CaseClause, Declaration, Expression, Instruction, LoopCondition, LoopKind, ModuleCode,
    Procedure, Statement, Type,
};
use crate::value::{Fault, literal};
use crate::{Host, HostError, Module, ObjectHandle, SourceRange, Value};
use std::{
    cell::RefCell,
    collections::BTreeMap,
    fmt,
    rc::{Rc, Weak},
};

const STATEMENT_BUDGET: usize = 100_000;
const MAX_CALL_DEPTH: usize = 64;
const MAX_CLASS_INSTANCES: usize = 4096;
const MAX_TEXT_BYTES: usize = 1024 * 1024;
const MAX_TRACE_EVENTS: usize = 1024;
const VB_OBJECT_ERROR: i32 = -2_147_221_504;

#[derive(Clone, Debug, PartialEq)]
pub struct RuntimeError {
    pub number: i32,
    pub range: Option<SourceRange>,
    pub message: String,
    raised: Option<Box<RaisedError>>,
}

#[derive(Clone, Debug, PartialEq)]
struct RaisedError {
    source: String,
    help_file: String,
    help_context: i32,
}

impl RuntimeError {
    pub fn new(number: i32, range: Option<SourceRange>, message: impl Into<String>) -> Self {
        Self {
            number,
            range,
            message: message.into(),
            raised: None,
        }
    }
}

impl fmt::Display for RuntimeError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        if let Some(range) = self.range {
            write!(f, "{}:{}: ", range.line, range.column)?;
        }
        write!(f, "VBA error {}: {}", self.number, self.message)
    }
}

impl std::error::Error for RuntimeError {}

fn default_error_description(number: i32) -> &'static str {
    match number {
        3 => "Return without GoSub",
        5 => "Invalid procedure call or argument",
        6 => "Overflow",
        9 => "Subscript out of range",
        11 => "Division by zero",
        13 => "Type mismatch",
        14 => "Out of string space",
        20 => "Resume without error",
        28 => "Out of stack space",
        35 => "Sub or Function not defined",
        91 => "Object variable or With block variable not set",
        93 => "Invalid pattern string",
        94 => "Invalid use of Null",
        424 => "Object required",
        429 => "ActiveX component can't create object",
        438 => "Object doesn't support this property or method",
        449 => "Argument not optional",
        450 => "Wrong number of arguments or invalid property assignment",
        _ => "Application-defined or object-defined error",
    }
}

#[derive(Debug, PartialEq)]
pub struct Evaluation {
    pub value: Value,
    pub immediate_output: Vec<String>,
}

type Slots = BTreeMap<String, Rc<RefCell<Variable>>>;

struct Variable {
    kind: Type,
    value: Value,
}

fn new_slot(kind: Type, value: Value) -> Rc<RefCell<Variable>> {
    Rc::new(RefCell::new(Variable { kind, value }))
}

fn declare(scope: &mut Slots, declaration: &Declaration) -> Result<(), RuntimeError> {
    if scope.contains_key(&declaration.name) {
        return Err(RuntimeError::new(
            35,
            None,
            format!("Duplicate declaration {}", declaration.name),
        ));
    }
    scope.insert(
        declaration.name.clone(),
        new_slot(
            declaration.kind.clone(),
            Value::default_for(&declaration.kind),
        ),
    );
    Ok(())
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum TraceKind {
    Call,
    Statement,
    Return,
    Error(i32),
}

#[derive(Debug, PartialEq, Eq)]
pub struct TraceEvent {
    pub procedure: Rc<str>,
    pub module: Option<Rc<str>>,
    pub depth: usize,
    pub location: Option<SourceRange>,
    pub kind: TraceKind,
}

#[derive(Default)]
pub struct ExecutionTrace {
    pub events: Vec<TraceEvent>,
    pub truncated: bool,
}

#[derive(Default)]
struct Recorder {
    trace: ExecutionTrace,
    stack: Vec<(Rc<str>, Option<Rc<str>>)>,
}

impl Recorder {
    fn record(&mut self, kind: TraceKind, location: Option<SourceRange>) {
        let Some((procedure, module)) = self.stack.last() else {
            return;
        };
        if self.trace.events.len() == MAX_TRACE_EVENTS {
            self.trace.truncated = true;
            return;
        }
        self.trace.events.push(TraceEvent {
            procedure: Rc::clone(procedure),
            module: module.clone(),
            depth: self.stack.len() - 1,
            location,
            kind,
        });
    }
}

/// An Automation class supplied by the host after it resolves a project reference.
#[derive(Clone)]
pub struct AutomationClass {
    pub name: String,
    pub program_id: String,
    pub object_type: String,
}

/// One loaded standard module. Module-scope variables survive separate invocations.
pub struct Session {
    module: Module,
    globals: Slots,
    statics: BTreeMap<(String, Option<PropertyKind>), Slots>,
    classes: BTreeMap<String, Module>,
    automation: BTreeMap<String, AutomationClass>,
    objects: Vec<Weak<ClassInstance>>,
    finalizers: Vec<ClassObject>,
    identity: Rc<()>,
    tracing: bool,
    trace: Option<ExecutionTrace>,
}

/// Reference to a class instance in a single loaded VBA project.
#[derive(Clone)]
pub struct ClassObject(Rc<ClassInstance>);

struct ClassInstance {
    class_name: String,
    module: Module,
    fields: RefCell<Slots>,
    statics: RefCell<BTreeMap<(String, Option<PropertyKind>), Slots>>,
    owner: Rc<()>,
}

impl ClassObject {
    pub fn class_name(&self) -> &str {
        &self.0.class_name
    }
}

impl fmt::Debug for ClassObject {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        f.debug_tuple("ClassObject")
            .field(&self.class_name())
            .finish()
    }
}

impl PartialEq for ClassObject {
    fn eq(&self, other: &Self) -> bool {
        Rc::ptr_eq(&self.0, &other.0)
    }
}

impl Drop for Session {
    fn drop(&mut self) {
        for instance in self.objects.iter().filter_map(Weak::upgrade) {
            instance.fields.borrow_mut().clear();
            instance.statics.borrow_mut().clear();
        }
    }
}

impl Module {
    pub fn load(&self) -> Result<Session, RuntimeError> {
        self.load_with_classes(&[])
    }

    /// Load a standard module and the separately parsed class modules available to it.
    pub fn load_with_classes(&self, classes: &[(&str, Module)]) -> Result<Session, RuntimeError> {
        self.load_with_bindings(classes, &[])
    }

    pub fn load_with_bindings(
        &self,
        classes: &[(&str, Module)],
        automation: &[AutomationClass],
    ) -> Result<Session, RuntimeError> {
        let mut class_map = BTreeMap::new();
        for (name, class) in classes {
            if class_map
                .insert(name.to_lowercase(), class.clone())
                .is_some()
            {
                return Err(RuntimeError::new(
                    35,
                    None,
                    format!("Duplicate VBA class {name}"),
                ));
            }
        }
        let automation: BTreeMap<_, _> = automation
            .iter()
            .cloned()
            .map(|class| (class.name.to_lowercase(), class))
            .filter(|(name, _)| !class_map.contains_key(name))
            .collect();
        let has_class = |name: &str| class_map.contains_key(name) || automation.contains_key(name);
        check_class_types(&self.code, &has_class)?;
        for class in class_map.values() {
            check_class_types(&class.code, &has_class)?;
        }
        let mut globals = Slots::new();
        for declaration in &self.code.declarations {
            declare(&mut globals, declaration)?;
        }
        Ok(Session {
            module: self.clone(),
            globals,
            statics: BTreeMap::new(),
            classes: class_map,
            automation,
            objects: Vec::new(),
            finalizers: Vec::new(),
            identity: Rc::new(()),
            tracing: false,
            trace: None,
        })
    }
}

impl Session {
    pub fn set_tracing(&mut self, enabled: bool) {
        self.tracing = enabled;
        self.trace = None;
    }

    pub fn execution_trace(&self) -> Option<&ExecutionTrace> {
        self.trace.as_ref()
    }

    pub fn has_procedure(&self, name: &str) -> bool {
        self.module.code.procedures.iter().any(|procedure| {
            procedure.name.eq_ignore_ascii_case(name) && procedure.property.is_none()
        })
    }

    pub fn invoke(
        &mut self,
        procedure: &str,
        arguments: &[Value],
    ) -> Result<Evaluation, RuntimeError> {
        self.invoke_with_host(procedure, arguments, &mut NoHost)
    }

    pub fn invoke_with_host(
        &mut self,
        procedure: &str,
        arguments: &[Value],
        host: &mut dyn Host,
    ) -> Result<Evaluation, RuntimeError> {
        let arguments = arguments.iter().cloned().map(Argument::Value).collect();
        self.execute(procedure, arguments, host)
    }

    pub fn invoke_in_out_with_host(
        &mut self,
        procedure: &str,
        arguments: &mut [Value],
        host: &mut dyn Host,
    ) -> Result<Evaluation, RuntimeError> {
        let slots = in_out_slots(arguments);
        let result = self.execute(
            procedure,
            slots.iter().cloned().map(Argument::Variable).collect(),
            host,
        );
        for (argument, slot) in arguments.iter_mut().zip(slots) {
            *argument = slot.borrow().value.clone();
        }
        result
    }

    fn execute(
        &mut self,
        procedure: &str,
        arguments: Vec<Argument>,
        host: &mut dyn Host,
    ) -> Result<Evaluation, RuntimeError> {
        Self::run(
            vec![self],
            BTreeMap::new(),
            0,
            Some(procedure),
            arguments,
            host,
        )
    }

    /// Dispatch the host's pending events across loaded modules in one execution budget.
    pub fn dispatch_routed_with_host(
        sessions: BTreeMap<u64, &mut Session>,
        entry: Option<(u64, &str, &mut [Value])>,
        host: &mut dyn Host,
    ) -> Result<Evaluation, RuntimeError> {
        let (routes, sessions): (BTreeMap<_, _>, Vec<_>) = sessions
            .into_iter()
            .enumerate()
            .map(|(index, (route, session))| ((route, index), session))
            .unzip();
        if sessions.is_empty() {
            return Ok(Evaluation {
                value: Value::Empty,
                immediate_output: Vec::new(),
            });
        }
        match entry {
            Some((route, procedure, arguments)) => {
                let active = routes.get(&route).copied().ok_or_else(|| {
                    RuntimeError::new(35, None, "The VBA entry module is unavailable")
                })?;
                let slots = in_out_slots(arguments);
                let result = Self::run(
                    sessions,
                    routes,
                    active,
                    Some(procedure),
                    slots.iter().cloned().map(Argument::Variable).collect(),
                    host,
                );
                for (argument, slot) in arguments.iter_mut().zip(slots) {
                    *argument = slot.borrow().value.clone();
                }
                result
            }
            None => Self::run(sessions, routes, 0, None, Vec::new(), host),
        }
    }

    fn run(
        sessions: Vec<&mut Session>,
        routes: BTreeMap<u64, usize>,
        active: usize,
        procedure: Option<&str>,
        arguments: Vec<Argument>,
        host: &mut dyn Host,
    ) -> Result<Evaluation, RuntimeError> {
        let tracing = sessions[active].tracing;
        let mut run = Run {
            sessions,
            routes,
            active,
            current: None,
            finalizing: false,
            host,
            remaining: STATEMENT_BUDGET,
            output: Vec::new(),
            output_bytes: 0,
            range: None,
            depth: 0,
            with_objects: Vec::new(),
            error_handler: ErrorHandler::default(),
            last_error: None,
            recorder: tracing.then(Recorder::default),
        };
        let result = if let Some(procedure) = procedure {
            run.call(&procedure.to_lowercase(), arguments)
                .and_then(|value| {
                    run.terminate_unreferenced()?;
                    Ok(value)
                })
        } else {
            run.dispatch_host_events().map(|()| Value::Empty)
        };
        run.sessions[active].trace = run.recorder.take().map(|recorder| recorder.trace);
        result.map(|value| Evaluation {
            value,
            immediate_output: run.output,
        })
    }
}

#[derive(PartialEq, Eq)]
enum Flow {
    Continue,
    ExitLoop(LoopKind),
    ExitProcedure,
    Jump(String),
    GoSub(String),
    Return,
    ResumeAt(String),
}

fn in_out_slots(arguments: &[Value]) -> Vec<Rc<RefCell<Variable>>> {
    arguments
        .iter()
        .map(|value| {
            let kind = match value {
                Value::Integer(_) => Type::Integer,
                Value::Long(_) => Type::Long,
                Value::Double(_) => Type::Double,
                Value::Boolean(_) => Type::Boolean,
                Value::Text(_) => Type::String,
                _ => Type::Variant,
            };
            new_slot(kind, value.clone())
        })
        .collect()
}

enum Argument {
    Value(Value),
    Variable(Rc<RefCell<Variable>>),
    Omitted,
    Named(String, Box<Argument>),
}

impl Argument {
    fn read(self) -> Result<Value, String> {
        Ok(match self {
            Self::Value(value) => value,
            Self::Variable(slot) => slot.borrow().value.clone(),
            Self::Omitted => Value::Missing,
            Self::Named(name, _) => return Err(name),
        })
    }
}

enum Intrinsic {
    Convert(Type),
    IsEmpty,
    IsNull,
    IsMissing,
    IsObject,
    TypeName,
    VarType,
    LTrim,
    RTrim,
    Trim,
    Left,
    Right,
    Mid,
    Len,
    LenB,
    Int,
    Fix,
    AscW,
    ChrW,
    Space,
}

impl Intrinsic {
    fn resolve(name: &str) -> Option<Self> {
        Some(match name {
            "cint" => Self::Convert(Type::Integer),
            "clng" => Self::Convert(Type::Long),
            "cdbl" => Self::Convert(Type::Double),
            "cbool" => Self::Convert(Type::Boolean),
            "cstr" => Self::Convert(Type::String),
            "isempty" => Self::IsEmpty,
            "isnull" => Self::IsNull,
            "ismissing" => Self::IsMissing,
            "isobject" => Self::IsObject,
            "typename" => Self::TypeName,
            "vartype" => Self::VarType,
            "ltrim" | "ltrim$" => Self::LTrim,
            "rtrim" | "rtrim$" => Self::RTrim,
            "trim" | "trim$" => Self::Trim,
            "left" | "left$" => Self::Left,
            "right" | "right$" => Self::Right,
            "mid" | "mid$" => Self::Mid,
            "len" => Self::Len,
            "lenb" => Self::LenB,
            "int" => Self::Int,
            "fix" => Self::Fix,
            "ascw" => Self::AscW,
            "chrw" => Self::ChrW,
            "space" | "space$" => Self::Space,
            _ => return None,
        })
    }
}

fn block_labels(statements: &[Statement]) -> BTreeMap<&str, usize> {
    statements
        .iter()
        .enumerate()
        .filter_map(|(index, statement)| {
            if let Instruction::Label(name) = &statement.kind {
                Some((name.as_str(), index))
            } else {
                None
            }
        })
        .collect()
}

#[derive(Default)]
enum ErrorMode {
    #[default]
    Disabled,
    ResumeNext,
    Label(String),
}

#[derive(Default)]
struct ErrorHandler {
    mode: ErrorMode,
    active: bool,
}

struct Run<'a> {
    sessions: Vec<&'a mut Session>,
    routes: BTreeMap<u64, usize>,
    active: usize,
    current: Option<ClassObject>,
    finalizing: bool,
    host: &'a mut dyn Host,
    remaining: usize,
    output: Vec<String>,
    output_bytes: usize,
    range: Option<SourceRange>,
    depth: usize,
    with_objects: Vec<Value>,
    error_handler: ErrorHandler,
    last_error: Option<RuntimeError>,
    recorder: Option<Recorder>,
}

impl Run<'_> {
    fn fail(&self, number: u16, message: impl Into<String>) -> RuntimeError {
        RuntimeError::new(i32::from(number), self.range, message)
    }

    fn fault(&self, (code, message): Fault) -> RuntimeError {
        self.fail(code, message)
    }

    fn host_error(&self, error: HostError) -> RuntimeError {
        self.fail(error.number, error.message)
    }

    fn scalar(&mut self, value: Value) -> Result<Value, RuntimeError> {
        if value == Value::Nothing {
            return Err(self.fail(91, "Object variable not set"));
        }
        if matches!(value, Value::Instance(_)) {
            return Err(self.fail(438, "This class has no default value member"));
        }
        if let Value::Object(object) = value {
            let result = self
                .host
                .member(object, "value", &[])
                .map_err(|error| self.host_error(error))?;
            match result {
                Some(Value::Object(_)) | None => {
                    Err(self.fail(13, "Expected a scalar object value"))
                }
                Some(value) => Ok(value),
            }
        } else {
            Ok(value)
        }
    }

    fn coerce(&self, value: Value, kind: &Type) -> Result<Value, RuntimeError> {
        if let (Value::Object(handle), Type::Class(name)) = (&value, kind)
            && self.host.object_type(*handle).is_some_and(|actual| {
                let expected = self.sessions[self.active]
                    .automation
                    .get(name)
                    .map_or(name.as_str(), |binding| binding.object_type.as_str());
                actual.eq_ignore_ascii_case(expected)
            })
        {
            return Ok(value);
        }
        value.convert(kind).map_err(|error| self.fault(error))
    }

    fn object(&self, value: Value) -> Result<ObjectHandle, RuntimeError> {
        match value {
            Value::Object(handle) => Ok(handle),
            Value::Nothing => Err(self.fail(91, "Object variable not set")),
            _ => Err(self.fail(424, "Object required")),
        }
    }

    fn evaluated_arguments(
        &mut self,
        scope: &mut Slots,
        expressions: &[Expression],
    ) -> Result<Vec<Value>, RuntimeError> {
        expressions
            .iter()
            .map(|expression| self.evaluate(scope, expression))
            .collect()
    }

    fn host_member_arguments(
        &mut self,
        scope: &mut Slots,
        object: ObjectHandle,
        name: &str,
        expressions: &[Expression],
    ) -> Result<Vec<Value>, RuntimeError> {
        if !expressions
            .iter()
            .any(|expression| matches!(expression, Expression::NamedArgument(..)))
        {
            return self.evaluated_arguments(scope, expressions);
        }
        let parameters = self.host.member_parameters(object, name);
        let mut bound = vec![None; parameters.len()];
        let mut named = false;
        for (position, expression) in expressions.iter().enumerate() {
            let (index, expression) = match expression {
                Expression::NamedArgument(name, value) => {
                    named = true;
                    let index = parameters
                        .iter()
                        .position(|parameter| *parameter == name)
                        .ok_or_else(|| {
                            self.fail(448, format!("Named argument not found: {name}"))
                        })?;
                    (index, value.as_ref())
                }
                _ if named => {
                    return Err(self.fail(450, "Positional argument after named argument"));
                }
                expression => (position, expression),
            };
            let slot = bound
                .get_mut(index)
                .ok_or_else(|| self.fail(450, "Wrong number of arguments"))?;
            if slot.is_some() {
                return Err(self.fail(
                    450,
                    format!("Argument specified twice: {}", parameters[index]),
                ));
            }
            *slot = Some(self.evaluate(scope, expression)?);
        }
        Ok(bound
            .into_iter()
            .map(|value| value.unwrap_or(Value::Missing))
            .collect())
    }

    fn store(
        &mut self,
        scope: &mut Slots,
        target: &Expression,
        value: Value,
    ) -> Result<(), RuntimeError> {
        let value = self.scalar(value)?;
        match target {
            Expression::Name(name) => {
                let previous = self
                    .variable(scope, name)
                    .map(|slot| slot.borrow().value.clone());
                if let Some(previous) = previous.filter(Value::is_object) {
                    let handle = self.object(previous)?;
                    self.host
                        .set_member(handle, "value", &[], value)
                        .map_err(|error| self.host_error(error))
                } else {
                    self.assign(scope, name, value)
                }
            }
            Expression::Member {
                object,
                name,
                arguments,
            } => {
                let receiver = self.evaluate(scope, object)?;
                if let Value::Instance(instance) = receiver {
                    let indexes = self.arguments(scope, arguments)?;
                    return self.set_class_member(
                        instance,
                        name,
                        indexes,
                        value,
                        PropertyKind::Let,
                    );
                }
                let handle = self.object(receiver)?;
                let arguments = self.evaluated_arguments(scope, arguments)?;
                self.host
                    .set_member(handle, name, &arguments, value)
                    .map_err(|error| self.host_error(error))
            }
            Expression::Call(name, expressions) => {
                if let Some(receiver) = self.indexed_object_variable(scope, name) {
                    let handle = self.object(receiver)?;
                    let arguments = self.evaluated_arguments(scope, expressions)?;
                    return self
                        .host
                        .set_default_member(handle, &arguments, value)
                        .map_err(|error| self.host_error(error));
                }
                let receiver = self.evaluate(scope, target)?;
                let handle = self.object(receiver)?;
                self.host
                    .set_member(handle, "value", &[], value)
                    .map_err(|error| self.host_error(error))
            }
            _ => Err(self.fail(424, "Invalid VBA assignment target")),
        }
    }

    fn set_class_member(
        &mut self,
        instance: ClassObject,
        name: &str,
        mut indexes: Vec<Argument>,
        value: Value,
        mode: PropertyKind,
    ) -> Result<(), RuntimeError> {
        self.check_instance(&instance)?;
        let module = Rc::clone(&instance.0.module.code);
        if let Some(setter) = module.procedures.iter().find(|procedure| {
            procedure.name == name
                && procedure.property == Some(mode)
                && (!procedure.private || Rc::ptr_eq(self.current_module(), &module))
        }) {
            let expected = setter.parameters.len() - 1;
            indexes = self.bind_named(indexes, &setter.parameters[..expected])?;
            if indexes.len() < expected {
                indexes.resize_with(expected, || Argument::Omitted);
            }
            indexes.push(Argument::Value(value));
            self.call_on_instance(instance, setter, indexes)?;
            return Ok(());
        }
        if indexes.is_empty() {
            return self.assign_class_field(&instance, name, value, mode == PropertyKind::Set);
        }
        Err(self.fail(
            438,
            format!("Class does not expose a writable property {name}"),
        ))
    }

    fn assign_class_field(
        &self,
        instance: &ClassObject,
        name: &str,
        value: Value,
        set: bool,
    ) -> Result<(), RuntimeError> {
        let slot = self
            .class_field(instance, name)?
            .ok_or_else(|| self.fail(438, format!("Class does not expose field {name}")))?;
        let kind = slot.borrow().kind.clone();
        if (set && !matches!(kind, Type::Variant | Type::Object | Type::Class(_)))
            || (!set && matches!(kind, Type::Object | Type::Class(_)))
        {
            return Err(self.fail(
                13,
                "Class field assignment does not match its declared type",
            ));
        }
        let value = self.coerce(value, &kind)?;
        slot.borrow_mut().value = value;
        Ok(())
    }

    fn set_reference(
        &mut self,
        scope: &mut Slots,
        target: &Expression,
        value: Value,
    ) -> Result<(), RuntimeError> {
        if !value.is_object() {
            return Err(self.fail(424, "Object required"));
        }
        if let Value::Instance(instance) = &value {
            self.check_instance(instance)?;
        }
        if let Expression::Member {
            object,
            name,
            arguments,
        } = target
            && let Value::Instance(instance) = self.evaluate(scope, object)?
        {
            let indexes = self.arguments(scope, arguments)?;
            return self.set_class_member(instance, name, indexes, value, PropertyKind::Set);
        }
        let Expression::Name(name) = target else {
            return Err(self.fail(438, "Object property assignment is unavailable"));
        };
        if let Some(slot) = self.variable(scope, name)
            && !matches!(
                slot.borrow().kind,
                Type::Variant | Type::Object | Type::Class(_)
            )
        {
            return Err(self.fail(13, "The variable cannot hold an object reference"));
        }
        self.assign(scope, name, value)
    }

    fn indexed_object_variable(&self, scope: &Slots, name: &str) -> Option<Value> {
        // An object-valued Function return slot must not intercept recursive calls.
        if self
            .current_module()
            .procedures
            .iter()
            .any(|procedure| procedure.name == name && readable_procedure(procedure))
        {
            return None;
        }
        self.variable(scope, name)
            .map(|slot| slot.borrow().value.clone())
            .filter(|value| matches!(value, Value::Object(_) | Value::Nothing))
    }

    fn tick(&mut self) -> Result<(), RuntimeError> {
        self.remaining = self
            .remaining
            .checked_sub(1)
            .ok_or_else(|| self.fail(28, "Execution limit exceeded"))?;
        Ok(())
    }

    fn variable(&self, scope: &Slots, name: &str) -> Option<Rc<RefCell<Variable>>> {
        scope.get(name).cloned().or_else(|| match &self.current {
            Some(instance) => instance.0.fields.borrow().get(name).cloned(),
            None => self.sessions[self.active].globals.get(name).cloned(),
        })
    }

    fn assign(&self, scope: &mut Slots, name: &str, value: Value) -> Result<(), RuntimeError> {
        if let Some(slot) = self.variable(scope, name) {
            let kind = slot.borrow().kind.clone();
            slot.borrow_mut().value = self.coerce(value, &kind)?;
        } else if self.current_module().explicit {
            return Err(self.fail(35, format!("Variable not defined: {name}")));
        } else {
            scope.insert(name.into(), new_slot(Type::Variant, value));
        }
        Ok(())
    }

    fn call(&mut self, name: &str, arguments: Vec<Argument>) -> Result<Value, RuntimeError> {
        if self.depth >= MAX_CALL_DEPTH {
            return Err(self.fail(28, "VBA procedure call depth exceeded"));
        }
        self.tick()?;
        let module = Rc::clone(self.current_module());
        if let Some(procedure) = module
            .procedures
            .iter()
            .find(|procedure| procedure.name == name && readable_procedure(procedure))
        {
            self.enter_procedure(procedure, arguments)
        } else if let Some(intrinsic) = Intrinsic::resolve(name) {
            self.intrinsic(name, intrinsic, arguments)
        } else {
            let values = arguments
                .into_iter()
                .map(|argument| self.read_argument(argument))
                .collect::<Result<Vec<_>, _>>()?;
            self.host
                .global(name, &values)
                .map_err(|error| self.host_error(error))?
                .ok_or_else(|| self.fail(35, format!("Sub or Function not defined: {name}")))
        }
    }

    fn current_module(&self) -> &Rc<ModuleCode> {
        self.current
            .as_ref()
            .map_or(&self.sessions[self.active].module.code, |instance| {
                &instance.0.module.code
            })
    }

    fn enter_procedure(
        &mut self,
        procedure: &Procedure,
        arguments: Vec<Argument>,
    ) -> Result<Value, RuntimeError> {
        if self.depth >= MAX_CALL_DEPTH {
            return Err(self.fail(28, "VBA procedure call depth exceeded"));
        }
        if self.recorder.is_some() {
            let module = self
                .current
                .as_ref()
                .map(ClassObject::class_name)
                .or(self.current_module().name.as_deref())
                .map(Rc::from);
            if let Some(recorder) = &mut self.recorder {
                recorder
                    .stack
                    .push((Rc::from(procedure.name.as_str()), module));
                recorder.record(
                    TraceKind::Call,
                    procedure.body.first().map(|statement| statement.range),
                );
            }
        }
        self.depth += 1;
        let previous = self.range;
        let previous_handler = std::mem::take(&mut self.error_handler);
        let result = self.call_procedure(procedure, arguments);
        if let Some(recorder) = &mut self.recorder {
            match &result {
                Ok(_) => recorder.record(TraceKind::Return, None),
                Err(error) => recorder.record(TraceKind::Error(error.number), error.range),
            }
            recorder.stack.pop();
        }
        self.error_handler = previous_handler;
        self.depth -= 1;
        self.range = previous;
        let value = result?;
        self.terminate_unreferenced()?;
        Ok(value)
    }

    fn new_instance(&mut self, name: &str) -> Result<Value, RuntimeError> {
        if !self.sessions[self.active].classes.contains_key(name)
            && let Some(binding) = self.sessions[self.active].automation.get(name)
        {
            let program_id = Value::Text(binding.program_id.clone());
            let value = self
                .host
                .global("createobject", &[program_id])
                .map_err(|error| self.host_error(error))?
                .ok_or_else(|| self.fail(429, "The host cannot create this Automation class"))?;
            return self.coerce(value, &Type::Class(name.into()));
        }
        let module = self.sessions[self.active]
            .classes
            .get(name)
            .cloned()
            .ok_or_else(|| self.fail(35, format!("Unknown VBA class {name}")))?;
        let session = &mut self.sessions[self.active];
        if session.objects.len() >= MAX_CLASS_INSTANCES {
            session
                .objects
                .retain(|instance| instance.strong_count() > 0);
        }
        if session.objects.len() >= MAX_CLASS_INSTANCES {
            return Err(self.fail(28, "VBA class instance limit exceeded"));
        }
        let mut fields = Slots::new();
        for declaration in &module.code.declarations {
            declare(&mut fields, declaration)?;
        }
        let instance = ClassObject(Rc::new(ClassInstance {
            class_name: name.to_string(),
            module: module.clone(),
            fields: RefCell::new(fields),
            statics: RefCell::new(BTreeMap::new()),
            owner: Rc::clone(&session.identity),
        }));
        session.objects.push(Rc::downgrade(&instance.0));
        if let Some(initializer) = lifecycle_handler(&module.code, "class_initialize") {
            self.call_on_instance(instance.clone(), initializer, Vec::new())?;
        }
        if lifecycle_handler(&instance.0.module.code, "class_terminate").is_some() {
            self.sessions[self.active].finalizers.push(instance.clone());
        }
        Ok(Value::Instance(instance))
    }

    fn terminate_unreferenced(&mut self) -> Result<(), RuntimeError> {
        if self.finalizing {
            return Ok(());
        }
        self.finalizing = true;
        let result = self.drain_finalizers();
        self.finalizing = false;
        result
    }

    fn drain_finalizers(&mut self) -> Result<(), RuntimeError> {
        while let Some(index) = self.sessions[self.active]
            .finalizers
            .iter()
            .rposition(|object| Rc::strong_count(&object.0) == 1)
        {
            self.tick()?;
            let instance = self.sessions[self.active].finalizers.remove(index);
            let code = Rc::clone(&instance.0.module.code);
            if let Some(handler) = lifecycle_handler(&code, "class_terminate") {
                self.call_on_instance(instance, handler, Vec::new())?;
            }
        }
        Ok(())
    }

    fn check_instance(&self, instance: &ClassObject) -> Result<(), RuntimeError> {
        if Rc::ptr_eq(&self.sessions[self.active].identity, &instance.0.owner) {
            Ok(())
        } else {
            Err(self.fail(91, "The VBA object belongs to a different project"))
        }
    }

    fn class_field(
        &self,
        instance: &ClassObject,
        name: &str,
    ) -> Result<Option<Rc<RefCell<Variable>>>, RuntimeError> {
        self.check_instance(instance)?;
        let field = instance
            .0
            .module
            .code
            .declarations
            .iter()
            .find(|field| field.name == name);
        if field.is_some_and(|field| {
            field.public || Rc::ptr_eq(self.current_module(), &instance.0.module.code)
        }) {
            Ok(instance.0.fields.borrow().get(name).cloned())
        } else {
            Ok(None)
        }
    }

    fn call_on_instance(
        &mut self,
        instance: ClassObject,
        procedure: &Procedure,
        arguments: Vec<Argument>,
    ) -> Result<Value, RuntimeError> {
        let previous = self.current.replace(instance);
        let result = self.enter_procedure(procedure, arguments);
        self.current = previous;
        result
    }

    fn class_member(
        &mut self,
        instance: ClassObject,
        name: &str,
        arguments: Vec<Argument>,
    ) -> Result<Value, RuntimeError> {
        self.check_instance(&instance)?;
        let module = Rc::clone(&instance.0.module.code);
        if let Some(procedure) = module.procedures.iter().find(|proc| {
            proc.name == name
                && readable_procedure(proc)
                && (!proc.private || Rc::ptr_eq(self.current_module(), &module))
        }) {
            return self.call_on_instance(instance, procedure, arguments);
        }
        if arguments.is_empty()
            && let Some(slot) = self.class_field(&instance, name)?
        {
            return Ok(slot.borrow().value.clone());
        }
        Err(self.fail(438, format!("Class does not expose member {name}")))
    }

    fn call_procedure(
        &mut self,
        procedure: &Procedure,
        arguments: Vec<Argument>,
    ) -> Result<Value, RuntimeError> {
        let arguments = self.bind_named(arguments, &procedure.parameters)?;
        if arguments.len() > procedure.parameters.len()
            || (self.depth == 1
                && procedure.parameters[arguments.len()..]
                    .iter()
                    .any(|parameter| parameter.default.is_none()))
        {
            return Err(self.fail(450, format!("Wrong argument count for {}", procedure.name)));
        }
        let mut scope = Slots::new();
        if let Some(kind) = &procedure.returns {
            scope.insert(
                procedure.name.clone(),
                new_slot(kind.clone(), Value::default_for(kind)),
            );
        }
        let mut arguments = arguments.into_iter();
        for parameter in &procedure.parameters {
            let Declaration { name, kind, .. } = &parameter.declaration;
            let actual = match arguments.next().unwrap_or(Argument::Omitted) {
                Argument::Omitted => {
                    let value = parameter.default.clone().ok_or_else(|| {
                        self.fail(449, format!("Argument is not optional: {name}"))
                    })?;
                    new_slot(kind.clone(), value)
                }
                Argument::Variable(variable) if !parameter.by_value => {
                    if *kind != Type::Variant && variable.borrow().kind != *kind {
                        return Err(self.fail(13, format!("ByRef argument type mismatch: {name}")));
                    }
                    variable
                }
                Argument::Variable(variable) => {
                    let value = variable.borrow().value.clone();
                    new_slot(kind.clone(), self.coerce(value, kind)?)
                }
                Argument::Value(value) => new_slot(kind.clone(), self.coerce(value, kind)?),
                Argument::Named(..) => unreachable!(),
            };
            if scope.insert(name.clone(), actual).is_some() {
                return Err(self.fail(35, format!("Duplicate parameter {name}")));
            }
        }
        if let Some(instance) = &self.current {
            let mut statics = instance.0.statics.borrow_mut();
            let locals = statics
                .entry((procedure.name.clone(), procedure.property))
                .or_default();
            declare_locals(&mut scope, locals, &procedure.body)?;
        } else {
            let statics = self.sessions[self.active]
                .statics
                .entry((procedure.name.clone(), procedure.property))
                .or_default();
            declare_locals(&mut scope, statics, &procedure.body)?;
        }
        self.execute_block(&mut scope, &procedure.body, true)?;
        Ok(procedure
            .returns
            .as_ref()
            .and_then(|_| scope.get(&procedure.name))
            .map_or(Value::Empty, |slot| slot.borrow().value.clone()))
    }

    fn bind_named(
        &self,
        arguments: Vec<Argument>,
        parameters: &[crate::syntax::Parameter],
    ) -> Result<Vec<Argument>, RuntimeError> {
        if !arguments
            .iter()
            .any(|arg| matches!(arg, Argument::Named(..)))
        {
            return Ok(arguments);
        }
        if arguments.len() > parameters.len() {
            return Err(self.fail(450, "Wrong number of arguments"));
        }
        let mut bound: Vec<_> = (0..parameters.len()).map(|_| None).collect();
        let mut has_named = false;
        for (position, argument) in arguments.into_iter().enumerate() {
            let (index, argument) = match argument {
                Argument::Named(name, argument) => {
                    has_named = true;
                    let index = parameters
                        .iter()
                        .position(|parameter| parameter.declaration.name == name)
                        .ok_or_else(|| {
                            self.fail(448, format!("Named argument not found: {name}"))
                        })?;
                    (index, *argument)
                }
                _ if has_named => {
                    return Err(self.fail(450, "Positional argument after named argument"));
                }
                _ => (position, argument),
            };
            if bound[index].replace(argument).is_some() {
                return Err(self.fail(
                    450,
                    format!(
                        "Argument specified twice: {}",
                        parameters[index].declaration.name
                    ),
                ));
            }
        }
        Ok(bound
            .into_iter()
            .map(|argument| argument.unwrap_or(Argument::Omitted))
            .collect())
    }

    fn read_argument(&self, argument: Argument) -> Result<Value, RuntimeError> {
        argument
            .read()
            .map_err(|name| self.fail(448, format!("Named argument not found: {name}")))
    }

    fn arguments(
        &mut self,
        scope: &mut Slots,
        expressions: &[Expression],
    ) -> Result<Vec<Argument>, RuntimeError> {
        expressions
            .iter()
            .map(|expr| self.argument(scope, expr))
            .collect()
    }

    fn argument(&mut self, scope: &mut Slots, expr: &Expression) -> Result<Argument, RuntimeError> {
        match expr {
            Expression::Omitted => Ok(Argument::Omitted),
            Expression::NamedArgument(name, value) => {
                let value = self.argument(scope, value)?;
                Ok(Argument::Named(name.clone(), Box::new(value)))
            }
            Expression::Name(name) if let Some(slot) = self.variable(scope, name) => {
                Ok(Argument::Variable(slot))
            }
            _ => self.evaluate(scope, expr).map(Argument::Value),
        }
    }

    fn intrinsic(
        &mut self,
        name: &str,
        intrinsic: Intrinsic,
        arguments: Vec<Argument>,
    ) -> Result<Value, RuntimeError> {
        if matches!(
            intrinsic,
            Intrinsic::Left | Intrinsic::Right | Intrinsic::Mid
        ) {
            return self.substring(name, intrinsic, arguments);
        }
        let Ok([argument]) = <[Argument; 1]>::try_from(arguments) else {
            return Err(self.fail(450, format!("Wrong argument count for {name}")));
        };
        if matches!(intrinsic, Intrinsic::Len | Intrinsic::LenB) {
            let argument = match argument {
                Argument::Named(name, value) if name == "expression" => *value,
                argument => argument,
            };
            return self.string_length(argument, matches!(intrinsic, Intrinsic::LenB));
        }
        let argument = match argument {
            Argument::Named(name, value)
                if name == "number"
                    && matches!(
                        intrinsic,
                        Intrinsic::Int | Intrinsic::Fix | Intrinsic::Space
                    ) =>
            {
                *value
            }
            argument => argument,
        };
        let value = self.read_argument(argument)?;
        match intrinsic {
            Intrinsic::IsEmpty => Ok(Value::Boolean(value == Value::Empty)),
            Intrinsic::IsNull => Ok(Value::Boolean(value == Value::Null)),
            Intrinsic::IsMissing => Ok(Value::Boolean(value == Value::Missing)),
            Intrinsic::IsObject => Ok(Value::Boolean(value.is_object())),
            Intrinsic::TypeName => {
                let name = match &value {
                    Value::Empty => "Empty",
                    Value::Null => "Null",
                    Value::Missing => "Error",
                    Value::Nothing => "Nothing",
                    Value::Integer(_) => "Integer",
                    Value::Long(_) => "Long",
                    Value::Double(_) => "Double",
                    Value::Boolean(_) => "Boolean",
                    Value::Text(_) => "String",
                    Value::Instance(instance) => instance.class_name(),
                    Value::Object(handle) => self.host.object_type(*handle).unwrap_or("Unknown"),
                };
                Ok(Value::Text(name.into()))
            }
            Intrinsic::VarType => {
                let value = match value {
                    Value::Object(object) => self
                        .host
                        .member(object, "value", &[])
                        .map_err(|error| self.host_error(error))?
                        .unwrap_or(value),
                    value => value,
                };
                Ok(Value::Integer(value.type_code()))
            }
            Intrinsic::Convert(target) => self
                .scalar(value)?
                .convert(&target)
                .map_err(|f| self.fault(f)),
            Intrinsic::LTrim | Intrinsic::RTrim | Intrinsic::Trim => {
                let value = self.scalar(value)?;
                if value == Value::Null {
                    return self.null_string_result(name);
                }
                let text = value.text();
                let trimmed = match intrinsic {
                    Intrinsic::LTrim => text.trim_start_matches(' '),
                    Intrinsic::RTrim => text.trim_end_matches(' '),
                    _ => text.trim_matches(' '),
                };
                Ok(Value::Text(trimmed.into()))
            }
            Intrinsic::Int | Intrinsic::Fix => {
                let value = self.scalar(value)?;
                match value {
                    Value::Null | Value::Integer(_) | Value::Long(_) => Ok(value),
                    Value::Double(_) | Value::Text(_) => {
                        let value = value
                            .convert(&Type::Double)
                            .map_err(|fault| self.fault(fault))?;
                        let Value::Double(number) = value else {
                            unreachable!()
                        };
                        Ok(Value::Double(if matches!(intrinsic, Intrinsic::Int) {
                            number.floor()
                        } else {
                            number.trunc()
                        }))
                    }
                    value => value
                        .convert(&Type::Integer)
                        .map_err(|fault| self.fault(fault)),
                }
            }
            Intrinsic::AscW => {
                let value = self.scalar(value)?;
                let Value::Text(text) = value.convert(&Type::String).map_err(|f| self.fault(f))?
                else {
                    unreachable!()
                };
                let unit = text
                    .encode_utf16()
                    .next()
                    .ok_or_else(|| self.fail(5, "AscW requires a non-empty string"))?;
                Ok(Value::Integer(unit as i16))
            }
            Intrinsic::ChrW => {
                let value = self.scalar(value)?;
                let Value::Long(number) = value.convert(&Type::Long).map_err(|f| self.fault(f))?
                else {
                    unreachable!()
                };
                if !(-32_768..=65_535).contains(&number) {
                    return Err(self.fail(5, "ChrW code is outside the 16-bit range"));
                }
                let character = char::from_u32(u32::from(number as u16))
                    .ok_or_else(|| self.fail(5, "ChrW result is an unpaired UTF-16 surrogate"))?;
                Ok(Value::Text(character.to_string()))
            }
            Intrinsic::Space => {
                let count = self.substring_quantity(value)?;
                if count > MAX_TEXT_BYTES {
                    return Err(self.fail(14, "VBA string exceeds the execution limit"));
                }
                Ok(Value::Text(" ".repeat(count)))
            }
            Intrinsic::Left
            | Intrinsic::Right
            | Intrinsic::Mid
            | Intrinsic::Len
            | Intrinsic::LenB => {
                unreachable!()
            }
        }
    }

    fn string_length(&mut self, argument: Argument, bytes: bool) -> Result<Value, RuntimeError> {
        if let Argument::Variable(slot) = &argument {
            let size = match slot.borrow().kind {
                Type::Boolean | Type::Integer => Some(2),
                Type::Long => Some(4),
                Type::Double => Some(8),
                _ => None,
            };
            if let Some(size) = size {
                return Ok(Value::Long(size));
            }
        }
        let value = self.read_argument(argument)?;
        let value = self.scalar(value)?;
        if value == Value::Null {
            return Ok(Value::Null);
        }
        let Value::Text(text) = value
            .convert(&Type::String)
            .map_err(|fault| self.fault(fault))?
        else {
            unreachable!()
        };
        let units = text.encode_utf16().count();
        let length = if bytes { units * 2 } else { units };
        i32::try_from(length)
            .map(Value::Long)
            .map_err(|_| self.fail(6, "Overflow"))
    }

    fn substring(
        &mut self,
        name: &str,
        intrinsic: Intrinsic,
        arguments: Vec<Argument>,
    ) -> Result<Value, RuntimeError> {
        let mid = matches!(intrinsic, Intrinsic::Mid);
        if arguments.len() != 2 && !(mid && arguments.len() == 3) {
            return Err(self.fail(450, format!("Wrong argument count for {name}")));
        }
        let arguments = arguments
            .into_iter()
            .map(|argument| self.read_argument(argument))
            .collect::<Result<Vec<_>, _>>()?;
        let mut arguments = arguments.into_iter();
        let value = self.scalar(arguments.next().unwrap())?;
        if value == Value::Null {
            return self.null_string_result(name);
        }
        let Value::Text(text) = value
            .convert(&Type::String)
            .map_err(|fault| self.fault(fault))?
        else {
            unreachable!()
        };
        let quantity = self.substring_quantity(arguments.next().unwrap())?;
        let length = if mid {
            match arguments.next() {
                None | Some(Value::Missing) => usize::MAX,
                Some(value) => self.substring_quantity(value)?,
            }
        } else {
            quantity
        };
        let units: Vec<u16> = text.encode_utf16().collect();
        let start = match intrinsic {
            Intrinsic::Left => 0,
            Intrinsic::Right => units.len().saturating_sub(quantity),
            Intrinsic::Mid => quantity
                .checked_sub(1)
                .ok_or_else(|| self.fail(5, "Invalid procedure call or argument"))?
                .min(units.len()),
            _ => unreachable!(),
        };
        let end = start.saturating_add(length).min(units.len());
        String::from_utf16(&units[start..end])
            .map(Value::Text)
            .map_err(|_| self.fail(5, "The result contains an unpaired UTF-16 surrogate"))
    }

    fn substring_quantity(&mut self, value: Value) -> Result<usize, RuntimeError> {
        let value = self
            .scalar(value)?
            .convert(&Type::Long)
            .map_err(|fault| self.fault(fault))?;
        let Value::Long(value) = value else {
            unreachable!()
        };
        usize::try_from(value).map_err(|_| self.fail(5, "Invalid procedure call or argument"))
    }

    fn null_string_result(&self, name: &str) -> Result<Value, RuntimeError> {
        if name.ends_with('$') {
            Err(self.fail(94, "Invalid use of Null"))
        } else {
            Ok(Value::Null)
        }
    }

    fn evaluate(
        &mut self,
        scope: &mut Slots,
        expression: &Expression,
    ) -> Result<Value, RuntimeError> {
        self.tick()?;
        let value = match expression {
            Expression::Number(text) => literal(text).map_err(|f| self.fault(f))?,
            Expression::Text(text) => Value::Text(text.clone()),
            Expression::Omitted => Value::Missing,
            Expression::NamedArgument(name, _) => {
                return Err(self.fail(448, format!("Named argument not found: {name}")));
            }
            Expression::New(name) => self.new_instance(name)?,
            Expression::WithObject => self
                .with_objects
                .last()
                .cloned()
                .ok_or_else(|| self.fail(424, "Object required"))?,
            Expression::Name(name) => {
                if let Some(slot) = self.variable(scope, name) {
                    slot.borrow().value.clone()
                } else {
                    match name.as_str() {
                        "true" => Value::Boolean(true),
                        "false" => Value::Boolean(false),
                        "empty" => Value::Empty,
                        "null" => Value::Null,
                        "nothing" => Value::Nothing,
                        "err" => self.error_number(),
                        "me" => {
                            if let Some(instance) = self.current.clone() {
                                Value::Instance(instance)
                            } else {
                                self.host
                                    .global("me", &[])
                                    .map_err(|error| self.host_error(error))?
                                    .ok_or_else(|| {
                                        self.fail(424, "Me is only available in an object module")
                                    })?
                            }
                        }
                        "vbempty" => Value::Integer(0),
                        "vbnull" => Value::Integer(1),
                        "vbinteger" => Value::Integer(2),
                        "vblong" => Value::Integer(3),
                        "vbdouble" => Value::Integer(5),
                        "vbstring" => Value::Integer(8),
                        "vbobject" => Value::Integer(9),
                        "vbboolean" => Value::Integer(11),
                        "vbcr" => Value::Text("\r".into()),
                        "vblf" => Value::Text("\n".into()),
                        "vbcrlf" => Value::Text("\r\n".into()),
                        "vbtab" => Value::Text("\t".into()),
                        "vbnullstring" => Value::Text(String::new()),
                        "vbobjecterror" => Value::Long(VB_OBJECT_ERROR),
                        _ if self.current_module().procedures.iter().any(|procedure| {
                            procedure.name == *name && readable_procedure(procedure)
                        }) =>
                        {
                            self.call(name, Vec::new())?
                        }
                        _ => {
                            let root = self
                                .host
                                .global(name, &[])
                                .map_err(|error| self.host_error(error))?;
                            if let Some(root) = root {
                                root
                            } else if self.current_module().explicit {
                                return Err(self.fail(35, format!("Variable not defined: {name}")));
                            } else {
                                Value::Empty
                            }
                        }
                    }
                }
            }
            Expression::Call(name, expressions) => {
                let receiver = self.indexed_object_variable(scope, name);
                match receiver {
                    Some(Value::Object(handle)) => {
                        let arguments = self.evaluated_arguments(scope, expressions)?;
                        self.host
                            .default_member(handle, &arguments)
                            .map_err(|error| self.host_error(error))?
                            .ok_or_else(|| {
                                self.fail(
                                    438,
                                    format!("Object {name} has no indexed default member"),
                                )
                            })?
                    }
                    Some(Value::Nothing) => {
                        return Err(self.fail(91, "Object variable not set"));
                    }
                    _ => {
                        let arguments = self.arguments(scope, expressions)?;
                        self.call(name, arguments)?
                    }
                }
            }
            Expression::Member {
                object,
                name,
                arguments,
            } if matches!(object.as_ref(), Expression::Name(library) if library == "vba")
                && self.variable(scope, "vba").is_none() =>
            {
                let intrinsic = Intrinsic::resolve(name)
                    .ok_or_else(|| self.fail(35, format!("Unknown VBA library member {name}")))?;
                let arguments = self.arguments(scope, arguments)?;
                self.intrinsic(name, intrinsic, arguments)?
            }
            Expression::Member {
                object,
                name,
                arguments,
            } if matches!(object.as_ref(), Expression::Name(name) if name == "err")
                && self.variable(scope, "err").is_none() =>
            {
                if name == "raise" {
                    let arguments = self.raise_arguments(scope, arguments)?;
                    return Err(self.raise_error(&arguments)?);
                }
                if !arguments.is_empty() {
                    return Err(self.fail(450, format!("Wrong argument count for Err.{name}")));
                }
                match name.as_str() {
                    "number" => self.error_number(),
                    "description" => Value::Text(
                        self.last_error
                            .as_ref()
                            .map_or_else(String::new, |error| error.message.clone()),
                    ),
                    "source" => Value::Text(
                        self.raised_error()
                            .map_or("", |error| error.source.as_str())
                            .into(),
                    ),
                    "helpfile" => Value::Text(
                        self.raised_error()
                            .map_or("", |error| error.help_file.as_str())
                            .into(),
                    ),
                    "helpcontext" => {
                        Value::Long(self.raised_error().map_or(0, |error| error.help_context))
                    }
                    "clear" => {
                        self.last_error = None;
                        Value::Empty
                    }
                    _ => return Err(self.fail(438, format!("Unknown Err member {name}"))),
                }
            }
            Expression::Member {
                object,
                name,
                arguments,
            } => {
                let receiver = self.evaluate(scope, object)?;
                if let Value::Instance(instance) = receiver {
                    let arguments = self.arguments(scope, arguments)?;
                    self.class_member(instance, name, arguments)?
                } else {
                    let handle = self.object(receiver)?;
                    let arguments = self.host_member_arguments(scope, handle, name, arguments)?;
                    self.host
                        .member(handle, name, &arguments)
                        .map_err(|error| self.host_error(error))?
                        .ok_or_else(|| {
                            self.fail(438, format!("Object does not support member {name}"))
                        })?
                }
            }
            Expression::Group(value) => self.evaluate(scope, value)?,
            Expression::Unary(operator, operand) => {
                let value = self.evaluate(scope, operand)?;
                self.scalar(value)?
                    .unary(*operator)
                    .map_err(|f| self.fault(f))?
            }
            Expression::Binary(crate::syntax::Binary::Is, left, right) => {
                let left = self.evaluate(scope, left)?;
                let right = self.evaluate(scope, right)?;
                if !left.is_object() || !right.is_object() {
                    return Err(self.fail(424, "The Is operator requires object references"));
                }
                Value::Boolean(left == right)
            }
            Expression::Binary(operator, left, right) => {
                let left = self.evaluate(scope, left)?;
                let left = self.scalar(left)?;
                let right = self.evaluate(scope, right)?;
                let right = self.scalar(right)?;
                left.binary(*operator, right).map_err(|f| self.fault(f))?
            }
        };
        if matches!(&value, Value::Text(text) if text.len() > MAX_TEXT_BYTES) {
            return Err(self.fail(14, "VBA string exceeds the execution limit"));
        }
        Ok(value)
    }

    fn condition(
        &mut self,
        scope: &mut Slots,
        expression: &Expression,
    ) -> Result<bool, RuntimeError> {
        let value = self.evaluate(scope, expression)?;
        let value = self.scalar(value)?;
        Ok(value != Value::Null && value.truth().map_err(|fault| self.fault(fault))?)
    }

    fn error_number(&self) -> Value {
        Value::Long(self.last_error.as_ref().map_or(0, |error| error.number))
    }

    fn raised_error(&self) -> Option<&RaisedError> {
        self.last_error.as_ref()?.raised.as_deref()
    }

    fn raise_arguments(
        &mut self,
        scope: &mut Slots,
        arguments: &[Expression],
    ) -> Result<[Value; 5], RuntimeError> {
        const NAMES: [&str; 5] = ["number", "source", "description", "helpfile", "helpcontext"];
        if arguments.len() > NAMES.len() {
            return Err(self.fail(450, "Wrong argument count for Err.Raise"));
        }
        let mut values = std::array::from_fn(|_| Value::Missing);
        let mut assigned = [false; 5];
        let mut has_named = false;
        for (position, argument) in arguments.iter().enumerate() {
            let (index, argument) = match argument {
                Expression::NamedArgument(name, value) => {
                    has_named = true;
                    let index = NAMES
                        .iter()
                        .position(|expected| *expected == name)
                        .ok_or_else(|| {
                            self.fail(448, format!("Named argument not found: {name}"))
                        })?;
                    (index, value.as_ref())
                }
                _ if has_named => {
                    return Err(self.fail(450, "Positional argument after named argument"));
                }
                _ => (position, argument),
            };
            if assigned[index] {
                return Err(self.fail(450, format!("Argument specified twice: {}", NAMES[index])));
            }
            assigned[index] = true;
            let value = self.evaluate(scope, argument)?;
            values[index] = self.scalar(value)?;
        }
        Ok(values)
    }

    fn raise_error(&self, arguments: &[Value]) -> Result<RuntimeError, RuntimeError> {
        let [number, optional @ ..] = arguments else {
            return Err(self.fail(449, "Argument not optional"));
        };
        if *number == Value::Missing {
            return Err(self.fail(449, "Argument not optional"));
        }
        if optional.len() > 4 {
            return Err(self.fail(450, "Wrong argument count for Err.Raise"));
        }
        let to_long = |value: &Value| match value
            .clone()
            .convert(&Type::Long)
            .map_err(|fault| self.fault(fault))?
        {
            Value::Long(value) => Ok(value),
            _ => unreachable!(),
        };
        let number = to_long(number)?;
        if !(1..=65_535).contains(&number)
            && !(VB_OBJECT_ERROR..=VB_OBJECT_ERROR + 65_535).contains(&number)
        {
            return Err(self.fail(5, "Invalid procedure call or argument"));
        }
        let optional = |i| optional.get(i).filter(|value| **value != Value::Missing);
        let text = |value: Option<&Value>, default: &str| {
            value.map_or_else(
                || Ok(default.to_owned()),
                |value| match value
                    .clone()
                    .convert(&Type::String)
                    .map_err(|fault| self.fault(fault))?
                {
                    Value::Text(value) => Ok(value),
                    _ => unreachable!(),
                },
            )
        };
        let previous = self.raised_error();
        let source = text(optional(0), previous.map_or("VBA", |error| &error.source))?;
        let description = text(
            optional(1),
            self.last_error.as_ref().map_or_else(
                || default_error_description(number),
                |error| error.message.as_str(),
            ),
        )?;
        let help_file = text(optional(2), previous.map_or("", |error| &error.help_file))?;
        let help_context = optional(3).map_or_else(
            || Ok(previous.map_or(0, |error| error.help_context)),
            to_long,
        )?;
        let mut error = RuntimeError::new(number, self.range, description);
        error.raised = Some(Box::new(RaisedError {
            source,
            help_file,
            help_context,
        }));
        Ok(error)
    }

    fn loop_continues(
        &mut self,
        scope: &mut Slots,
        test: &LoopCondition,
    ) -> Result<bool, RuntimeError> {
        self.range = Some(test.range);
        Ok(self.condition(scope, &test.expression)? != test.until)
    }

    fn matches_case(
        &mut self,
        scope: &mut Slots,
        value: &Value,
        clause: &CaseClause,
    ) -> Result<bool, RuntimeError> {
        let result = match clause {
            CaseClause::Comparison(comparison, expression) => {
                let candidate = self.evaluate(scope, expression)?;
                let candidate = self.scalar(candidate)?;
                value.clone().binary(*comparison, candidate)
            }
            CaseClause::Between(start, end) => {
                let start = self.evaluate(scope, start)?;
                let start = self.scalar(start)?;
                let lower = value
                    .clone()
                    .binary(Binary::GreaterEqual, start)
                    .map_err(|fault| self.fault(fault))?;
                let end = self.evaluate(scope, end)?;
                let end = self.scalar(end)?;
                let upper = value
                    .clone()
                    .binary(Binary::LessEqual, end)
                    .map_err(|fault| self.fault(fault))?;
                lower.binary(Binary::And, upper)
            }
        };
        Ok(result.map_err(|fault| self.fault(fault))? == Value::Boolean(true))
    }

    fn block(&mut self, scope: &mut Slots, statements: &[Statement]) -> Result<Flow, RuntimeError> {
        self.execute_block(scope, statements, false)
    }

    fn execute_block(
        &mut self,
        scope: &mut Slots,
        statements: &[Statement],
        procedure_root: bool,
    ) -> Result<Flow, RuntimeError> {
        let mut labels = None;
        let mut return_positions = Vec::new();
        let mut position = 0;
        while let Some(statement) = statements.get(position) {
            position += 1;
            self.range = Some(statement.range);
            self.tick()?;
            if let Some(recorder) = &mut self.recorder {
                recorder.record(TraceKind::Statement, self.range);
            }
            let result = self.execute_statement(scope, statement).and_then(|flow| {
                self.dispatch_host_events()?;
                match flow {
                    Flow::Return if procedure_root && return_positions.is_empty() => {
                        Err(self.fail(3, "Return without GoSub"))
                    }
                    _ => Ok(flow),
                }
            });
            match result {
                Ok(Flow::Continue) => {}
                Ok(Flow::Jump(label)) => {
                    let labels = labels.get_or_insert_with(|| block_labels(statements));
                    if let Some(target) = labels.get(label.as_str()) {
                        position = target + 1;
                    } else {
                        return Ok(Flow::Jump(label));
                    }
                }
                Ok(Flow::GoSub(label)) => {
                    if return_positions.len() >= MAX_CALL_DEPTH {
                        return Err(self.fail(28, "VBA GoSub depth exceeded"));
                    }
                    let labels = labels.get_or_insert_with(|| block_labels(statements));
                    return_positions.push(position);
                    position = labels[label.as_str()] + 1;
                }
                Ok(Flow::Return) => match return_positions.pop() {
                    Some(target) => position = target,
                    None => return Ok(Flow::Return),
                },
                Ok(Flow::ResumeAt(label)) if procedure_root => {
                    let labels = labels.get_or_insert_with(|| block_labels(statements));
                    position = labels[label.as_str()] + 1;
                }
                Ok(flow) => return Ok(flow),
                Err(error) => {
                    if self.error_handler.active
                        || error.raised.is_none() && matches!(error.number, 14 | 28 | 35)
                    {
                        return Err(error);
                    }
                    if !matches!(self.error_handler.mode, ErrorMode::Disabled)
                        && let Some(recorder) = &mut self.recorder
                    {
                        recorder.record(TraceKind::Error(error.number), error.range);
                    }
                    match &self.error_handler.mode {
                        ErrorMode::ResumeNext => self.last_error = Some(error),
                        ErrorMode::Label(label) if procedure_root => {
                            let labels = labels.get_or_insert_with(|| block_labels(statements));
                            position = labels[label.as_str()] + 1;
                            self.error_handler.active = true;
                            self.last_error = Some(error);
                        }
                        _ => return Err(error),
                    }
                }
            }
        }
        Ok(Flow::Continue)
    }

    fn dispatch_host_events(&mut self) -> Result<(), RuntimeError> {
        let events = self.host.take_pending_events();
        if events.is_empty() {
            return Ok(());
        }
        for event in events {
            self.tick()?;
            let target =
                match event.route {
                    Some(route) => self.routes.get(&route).copied().ok_or_else(|| {
                        self.fail(35, "The routed VBA event module is unavailable")
                    })?,
                    None => self.active,
                };
            let module = Rc::clone(&self.sessions[target].module.code);
            let name = event.procedure.to_lowercase();
            let callback = module.procedures.iter().find(|procedure| {
                procedure.name == name
                    && procedure.property.is_none()
                    && procedure.returns.is_none()
                    && procedure.parameters.len() == event.arguments.len()
            });
            if !self.host.enter_event(&event) {
                continue;
            }
            let result = if let Some(procedure) = callback {
                let previous = std::mem::replace(&mut self.active, target);
                let current = self.current.take();
                let with_objects = std::mem::take(&mut self.with_objects);
                let arguments = event
                    .arguments
                    .iter()
                    .cloned()
                    .map(Argument::Value)
                    .collect();
                let result = self.enter_procedure(procedure, arguments).map(|_| ());
                self.with_objects = with_objects;
                self.current = current;
                self.active = previous;
                result
            } else if event.route.is_some() {
                Err(self.fail(450, format!("Invalid VBA event handler signature: {name}")))
            } else {
                Ok(())
            };
            self.host.leave_event(&event);
            result?;
        }
        Ok(())
    }

    fn execute_statement(
        &mut self,
        scope: &mut Slots,
        statement: &Statement,
    ) -> Result<Flow, RuntimeError> {
        match &statement.kind {
            Instruction::Declare { .. } | Instruction::Label(_) => {}
            Instruction::GoTo(label) => return Ok(Flow::Jump(label.clone())),
            Instruction::GoSub(label) => return Ok(Flow::GoSub(label.clone())),
            Instruction::Return => return Ok(Flow::Return),
            Instruction::OnErrorResumeNext(enabled) => {
                self.error_handler.mode = if *enabled {
                    ErrorMode::ResumeNext
                } else {
                    ErrorMode::Disabled
                };
                self.last_error = None;
            }
            Instruction::OnErrorGoTo(label) => {
                self.error_handler.mode = ErrorMode::Label(label.clone());
                self.last_error = None;
            }
            Instruction::Error(number) => {
                let number = self.evaluate(scope, number)?;
                let number = self.scalar(number)?;
                let Value::Long(number) = number.convert(&Type::Long).map_err(|f| self.fault(f))?
                else {
                    unreachable!()
                };
                if !(1..=65_535).contains(&number) {
                    return Err(self.fail(5, "Error number must be in the range 1 to 65535"));
                }
                return Err(self.raise_error(&[Value::Long(number)])?);
            }
            Instruction::ResumeAt(label) => {
                if !self.error_handler.active {
                    return Err(self.fail(20, "Resume without error"));
                }
                self.error_handler.active = false;
                self.last_error = None;
                return Ok(Flow::ResumeAt(label.clone()));
            }
            Instruction::Assign(name, expression) => {
                let value = self.evaluate(scope, expression)?;
                self.store(scope, name, value)?;
            }
            Instruction::Set(target, expression) => {
                let value = self.evaluate(scope, expression)?;
                self.set_reference(scope, target, value)?;
                self.terminate_unreferenced()?;
            }
            Instruction::Evaluate(expression) => {
                self.evaluate(scope, expression)?;
            }
            Instruction::Print(items) => {
                let mut line = String::new();
                for (index, expression) in items.iter().enumerate() {
                    let value = self.evaluate(scope, expression)?;
                    let text = self.scalar(value)?.text();
                    if self.output_bytes + line.len() + text.len() + 2 > MAX_TEXT_BYTES {
                        return Err(self.fail(14, "Immediate output exceeds the execution limit"));
                    }
                    if index > 0 {
                        line.push('\t');
                    }
                    line.push_str(&text);
                }
                self.output_bytes += line.len() + 1;
                if self.output_bytes > MAX_TEXT_BYTES {
                    return Err(self.fail(14, "Immediate output exceeds the execution limit"));
                }
                self.output.push(line);
            }
            Instruction::Invoke(name, items) => {
                let arguments = self.arguments(scope, items)?;
                self.call(name, arguments)?;
            }
            Instruction::With { object, body } => {
                let value = self.evaluate(scope, object)?;
                if !value.is_object() {
                    return Err(self.fail(424, "Object required"));
                }
                self.with_objects.push(value);
                let result = self.block(scope, body);
                self.with_objects.pop();
                let flow = result?;
                self.terminate_unreferenced()?;
                if flow != Flow::Continue {
                    return Ok(flow);
                }
            }
            Instruction::Branch { arms, otherwise } => {
                let mut selected = otherwise.as_slice();
                for arm in arms {
                    self.range = Some(arm.range);
                    self.tick()?;
                    if self.condition(scope, &arm.test)? {
                        selected = &arm.body;
                        break;
                    }
                }
                let flow = self.block(scope, selected)?;
                if flow != Flow::Continue {
                    return Ok(flow);
                }
            }
            Instruction::Select {
                value,
                cases,
                otherwise,
            } => {
                let value = self.evaluate(scope, value)?;
                let value = self.scalar(value)?;
                if value != Value::Null {
                    for case in cases {
                        self.range = Some(case.range);
                        for clause in &case.clauses {
                            self.tick()?;
                            if self.matches_case(scope, &value, clause)? {
                                return self.block(scope, &case.body);
                            }
                        }
                    }
                }
                return self.block(scope, otherwise);
            }
            Instruction::Loop {
                condition,
                body,
                exit_do,
            } => {
                let before = condition.as_ref().filter(|test| !test.after_body);
                let after = condition.as_ref().filter(|test| test.after_body);
                loop {
                    self.range = Some(statement.range);
                    self.tick()?;
                    if let Some(test) = before
                        && !self.loop_continues(scope, test)?
                    {
                        break;
                    }
                    match self.block(scope, body)? {
                        Flow::Continue => {}
                        Flow::ExitLoop(LoopKind::Do) if *exit_do => break,
                        flow => return Ok(flow),
                    }
                    if let Some(test) = after
                        && !self.loop_continues(scope, test)?
                    {
                        break;
                    }
                }
            }
            Instruction::ForEach {
                name,
                collection,
                body,
            } => {
                match self.variable(scope, name) {
                    Some(slot)
                        if !matches!(
                            slot.borrow().kind,
                            Type::Variant | Type::Object | Type::Class(_)
                        ) =>
                    {
                        return Err(self.fail(13, "For Each requires a Variant or Object variable"));
                    }
                    None if self.current_module().explicit => {
                        return Err(self.fail(35, format!("Variable not defined: {name}")));
                    }
                    _ => {}
                }
                let collection = self.evaluate(scope, collection)?;
                let handle = self.object(collection)?;
                let items = self
                    .host
                    .collection_items(handle)
                    .map_err(|error| self.host_error(error))?
                    .ok_or_else(|| {
                        self.fail(438, "This object does not expose a VBA collection")
                    })?;
                for item in items {
                    self.tick()?;
                    self.assign(scope, name, item)?;
                    match self.block(scope, body)? {
                        Flow::Continue => {}
                        Flow::ExitLoop(LoopKind::For) => break,
                        flow => return Ok(flow),
                    }
                }
            }
            Instruction::For {
                name,
                start,
                end,
                step,
                body,
            } => {
                let initial = self.evaluate(scope, start)?;
                let end = self
                    .evaluate(scope, end)?
                    .number()
                    .map_err(|f| self.fault(f))?;
                let step = match step {
                    Some(expression) => self.evaluate(scope, expression)?,
                    None => Value::Integer(1),
                };
                let ascending = step.number().map_err(|f| self.fault(f))? >= 0.;
                self.assign(scope, name, initial)?;
                loop {
                    self.tick()?;
                    let slot = self
                        .variable(scope, name)
                        .ok_or_else(|| self.fail(35, "For counter is unavailable"))?;
                    let value = slot.borrow().value.clone();
                    let number = value.number().map_err(|f| self.fault(f))?;
                    if (ascending && number > end) || (!ascending && number < end) {
                        break;
                    }
                    match self.block(scope, body)? {
                        Flow::Continue => {}
                        Flow::ExitLoop(LoopKind::For) => break,
                        flow => return Ok(flow),
                    }
                    let value = slot.borrow().value.clone();
                    let next = value
                        .binary(crate::syntax::Binary::Add, step.clone())
                        .map_err(|f| self.fault(f))?;
                    self.assign(scope, name, next)?;
                }
            }
            Instruction::ExitLoop(kind) => return Ok(Flow::ExitLoop(*kind)),
            Instruction::ExitProcedure => return Ok(Flow::ExitProcedure),
        }
        Ok(Flow::Continue)
    }
}

fn check_class_types(
    code: &ModuleCode,
    has_class: &impl Fn(&str) -> bool,
) -> Result<(), RuntimeError> {
    fn check(kind: &Type, has_class: &impl Fn(&str) -> bool) -> Result<(), RuntimeError> {
        if let Type::Class(name) = kind
            && crate::syntax::host_type(name).is_none()
            && !has_class(name)
        {
            return Err(RuntimeError::new(
                35,
                None,
                format!("Unknown or unsupported VBA type {name}"),
            ));
        }
        Ok(())
    }

    fn inspect(body: &[Statement], has_class: &impl Fn(&str) -> bool) -> Result<(), RuntimeError> {
        for statement in body {
            match &statement.kind {
                Instruction::Declare { variables, .. } => {
                    for declaration in variables {
                        check(&declaration.kind, has_class).map_err(|mut error| {
                            error.range = Some(statement.range);
                            error
                        })?;
                    }
                }
                Instruction::Branch { arms, otherwise } => {
                    for arm in arms {
                        inspect(&arm.body, has_class)?;
                    }
                    inspect(otherwise, has_class)?;
                }
                Instruction::Select {
                    cases, otherwise, ..
                } => {
                    for case in cases {
                        inspect(&case.body, has_class)?;
                    }
                    inspect(otherwise, has_class)?;
                }
                Instruction::For { body, .. }
                | Instruction::ForEach { body, .. }
                | Instruction::Loop { body, .. }
                | Instruction::With { body, .. } => inspect(body, has_class)?,
                _ => {}
            }
        }
        Ok(())
    }

    for declaration in &code.declarations {
        check(&declaration.kind, has_class)?;
    }
    for procedure in &code.procedures {
        for parameter in &procedure.parameters {
            check(&parameter.declaration.kind, has_class)?;
        }
        if let Some(kind) = &procedure.returns {
            check(kind, has_class)?;
        }
        inspect(&procedure.body, has_class)?;
    }
    Ok(())
}

fn readable_procedure(procedure: &Procedure) -> bool {
    matches!(procedure.property, None | Some(PropertyKind::Get))
}

fn lifecycle_handler<'a>(module: &'a ModuleCode, name: &str) -> Option<&'a Procedure> {
    module.procedures.iter().find(|proc| {
        proc.name == name
            && proc.property.is_none()
            && proc.parameters.is_empty()
            && proc.returns.is_none()
    })
}

fn declare_locals(
    scope: &mut Slots,
    statics: &mut Slots,
    statements: &[Statement],
) -> Result<(), RuntimeError> {
    for statement in statements {
        match &statement.kind {
            Instruction::Declare {
                variables,
                persistent,
            } => {
                for declaration in variables {
                    if *persistent {
                        let name = &declaration.name;
                        if scope.contains_key(name) {
                            return Err(RuntimeError::new(
                                35,
                                Some(statement.range),
                                format!("Duplicate declaration {name}"),
                            ));
                        }
                        let slot = statics.entry(name.clone()).or_insert_with(|| {
                            new_slot(
                                declaration.kind.clone(),
                                Value::default_for(&declaration.kind),
                            )
                        });
                        scope.insert(name.clone(), Rc::clone(slot));
                    } else {
                        declare(scope, declaration)?;
                    }
                }
            }
            Instruction::Branch { arms, otherwise } => {
                for arm in arms {
                    declare_locals(scope, statics, &arm.body)?;
                }
                declare_locals(scope, statics, otherwise)?;
            }
            Instruction::Select {
                cases, otherwise, ..
            } => {
                for case in cases {
                    declare_locals(scope, statics, &case.body)?;
                }
                declare_locals(scope, statics, otherwise)?;
            }
            Instruction::For { body, .. }
            | Instruction::ForEach { body, .. }
            | Instruction::Loop { body, .. }
            | Instruction::With { body, .. } => {
                declare_locals(scope, statics, body)?;
            }
            _ => {}
        }
    }
    Ok(())
}
