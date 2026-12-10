// SPDX-License-Identifier: AGPL-3.0-only

use super::{Binding, Slots, trace_value, watched_value_eq};
use crate::{
    Value,
    array::SUBSCRIPT,
    collation::TextCollator,
    regional::Regional,
    syntax::{Binary, Expression, Type, standalone_expression},
    tokenize,
    value::{Fault, builtin_constant, literal},
};

const MAX_SOURCE_BYTES: usize = 4096;
const MAX_VALUE_BYTES: usize = 16 * 1024;

pub(super) struct DebugExpressionContext<'a> {
    scope: &'a Slots,
    owner: &'a Slots,
    owner_is_class: bool,
    regional: &'a Regional,
    text: Option<&'a TextCollator>,
}

impl<'a> DebugExpressionContext<'a> {
    pub(super) fn new(
        scope: &'a Slots,
        owner: &'a Slots,
        owner_is_class: bool,
        regional: &'a Regional,
        text: Option<&'a TextCollator>,
    ) -> Self {
        Self {
            scope,
            owner,
            owner_is_class,
            regional,
            text,
        }
    }

    pub(super) fn evaluate(&self, source: &str) -> Result<String, String> {
        self.scalar(&parse(source)?)
            .map(|(value, _)| trace_value(&value))
    }

    pub(super) fn test(&self, condition: &DebugCondition) -> Result<bool, String> {
        condition.matches_value(self.condition_value(condition)?)
    }

    pub(super) fn condition_value(&self, condition: &DebugCondition) -> Result<Value, String> {
        self.scalar(&condition.expression).map(|(value, _)| value)
    }

    pub(super) fn break_on_change(&self, source: &str) -> Result<DebugCondition, String> {
        let expression = parse(source)?;
        let initial = self.scalar(&expression)?.0;
        Ok(DebugCondition { expression, initial: Some(initial) })
    }

    // The Boolean is the declared Variant flag used by VBA operators. The value may
    // have a narrower subtype even when it came through a ByRef Variant binding.
    fn scalar(&self, expression: &Expression) -> Result<(Value, bool), String> {
        let (value, variant) = match expression {
            Expression::Number(text) => (literal(text).map_err(display_fault)?, false),
            Expression::Date(serial) => (Value::Date(*serial), false),
            Expression::Text(text) => (Value::Text(text.clone()), false),
            Expression::Name(name) => self.name(name)?,
            Expression::Call(name, arguments)
                if matches!(name.as_str(), "lbound" | "ubound") && self.binding(name).is_none() =>
            {
                (self.array_bound(arguments, name == "ubound")?, false)
            }
            Expression::Call(name, arguments) => self.array_element(name, arguments)?,
            Expression::Member { object, name, arguments }
                if matches!(name.as_str(), "lbound" | "ubound")
                    && matches!(object.as_ref(), Expression::Name(library)
                        if library == "vba" && self.binding(library).is_none()) =>
            {
                (self.array_bound(arguments, name == "ubound")?, false)
            }
            Expression::Member {
                object,
                name,
                arguments,
            } if self.owner_is_class
                && arguments.is_empty()
                && matches!(object.as_ref(), Expression::Name(receiver) if receiver == "me") =>
            {
                let (base, suffix) = Type::identifier_suffix(name);
                let field = self
                    .owner
                    .get(base)
                    .ok_or("Debugger expressions cannot invoke a class property getter")?;
                read_binding(field, base, suffix)?
            }
            Expression::Member { object, name, arguments } if arguments.is_empty() => {
                self.record_field(object, name)?
            }
            Expression::Group(inner) => return self.scalar(inner),
            Expression::Unary(operator, inner) => {
                let (value, variant) = self.scalar(inner)?;
                (
                    self.regional
                        .unary(*operator, value, variant)
                        .map_err(display_fault)?,
                    variant,
                )
            }
            Expression::Binary(operator, left, right) if !matches!(operator, Binary::Is) => {
                let (left, left_variant) = self.scalar(left)?;
                let (right, right_variant) = self.scalar(right)?;
                let variants = [left_variant, right_variant];
                let (left, right) = self
                    .regional
                    .prepare_binary(*operator, left, right, variants)
                    .map_err(display_fault)?;
                (
                    left.binary_with_variant(*operator, right, variants, self.text)
                        .map_err(display_fault)?,
                    left_variant || right_variant,
                )
            }
            _ => {
                return Err("Debugger expressions support only scalar values and operators".into());
            }
        };
        if matches!(value, Value::Array(_) | Value::Object(_) | Value::Instance(_) | Value::Nothing | Value::Record(_)) {
            return Err("Debugger expressions support only scalar values and operators".into());
        }
        if value.is_string() && value.string_byte_len() > MAX_VALUE_BYTES {
            return Err("Debugger expression exceeds the string size limit".into());
        }
        Ok((value, variant))
    }

    fn record_field(&self, object: &Expression, name: &str) -> Result<(Value, bool), String> {
        let owner = self.record_value(object)?;
        let (base, suffix) = Type::identifier_suffix(name);
        let (index, (_, kind)) = owner.layout.fields.iter().enumerate()
            .find(|(_, (field, _))| field == base)
            .ok_or_else(|| format!("Debugger cannot find record field {name}"))?;
        if suffix.is_some_and(|suffix| !kind.matches_identifier_suffix(&suffix)) {
            return Err(format!("Type-declaration character does not match {name}"));
        }
        if matches!(kind, Type::Array(_, _)) {
            return Err("Debugger cannot inspect an entire array field".into());
        }
        Ok((owner.read(index), *kind == Type::Variant))
    }

    fn record_value(&self, expression: &Expression) -> Result<crate::value::VbaRecord, String> {
        let field_record = |binding: &Binding| {
            binding.slot.borrow().inspect_stored(|value| {
                if let Value::Record(record) = value {
                    Some(record.clone())
                } else {
                    None
                }
            }).flatten().ok_or_else(|| "Debugger member access requires a stored record".to_owned())
        };
        let value = match expression {
            Expression::Name(name) => {
                return field_record(self.binding(name).ok_or("Debugger cannot find the record variable")?);
            }
            Expression::Member { object, name, arguments } if arguments.is_empty() => {
                if self.owner_is_class && matches!(object.as_ref(), Expression::Name(owner) if owner == "me") {
                    return field_record(self.owner.get(name).ok_or("Debugger cannot inspect a property getter")?);
                }
                self.record_field(object, name)?.0
            }
            Expression::Call(name, arguments) => self.array_element(name, arguments)?.0,
            Expression::Group(inner) => return self.record_value(inner),
            _ => return Err("Debugger member access requires a stored record".into()),
        };
        match value {
            Value::Record(record) => Ok(record),
            _ => Err("Debugger member access requires a stored record".into()),
        }
    }

    fn array_element(&self, name: &str, arguments: &[Expression]) -> Result<(Value, bool), String> {
        let (base, suffix) = Type::identifier_suffix(name);
        let binding = self
            .binding(base)
            .ok_or("Debugger expressions cannot call VBA procedures or host members")?;
        let declared = binding.declared_kind();
        if suffix.is_some_and(|suffix| !declared.matches_identifier_suffix(&suffix)) {
            return Err(format!("Type-declaration character does not match {base}"));
        }
        let variable = binding.slot.borrow();
        let Value::Array(array) = &variable.value else {
            return Err(format!("Debugger cannot index {base} as an array"));
        };
        if arguments.len() != array.bounds().len() {
            return Err(display_fault(SUBSCRIPT));
        }
        let indexes: Vec<_> = arguments
            .iter()
            .map(|expression| -> Result<i32, String> {
                let (value, _) = self.scalar(expression)?;
                match value.convert(&Type::Long).map_err(display_fault)? {
                    Value::Long(index) => Ok(index),
                    _ => unreachable!("conversion to Long returned a different type"),
                }
            })
            .collect::<Result<_, _>>()?;
        let variant = declared == Type::Variant || array.element == Type::Variant;
        let value = array
            .inspect_element(&indexes, |value| match value {
                Value::Array(_) | Value::Object(_) | Value::Instance(_) | Value::Nothing => None,
                _ if value.is_string() && value.string_byte_len() > MAX_VALUE_BYTES => None,
                _ => Some(value.clone()),
            })
            .map_err(display_fault)?
            .ok_or_else(|| format!("Debugger cannot inspect {base} element as a bounded scalar"))?;
        Ok((value, variant))
    }

    fn array_bound(&self, arguments: &[Expression], upper: bool) -> Result<Value, String> {
        let (array, dimension) = match arguments {
            [array] | [array, Expression::Omitted] => (array, 1),
            [array, dimension] => {
                let Value::Long(dimension) = self.scalar(dimension)?.0
                    .convert(&Type::Long)
                    .map_err(display_fault)?
                else {
                    unreachable!("conversion to Long returned a different type");
                };
                (array, dimension)
            }
            _ => return Err(display_fault((450, "Wrong number of arguments"))),
        };
        let (binding, name, suffix) = match array {
            Expression::Name(name) => {
                let (base, suffix) = Type::identifier_suffix(name);
                (self.binding(base), base, suffix)
            }
            Expression::Member { object, name, arguments }
                if self.owner_is_class && arguments.is_empty()
                    && matches!(object.as_ref(), Expression::Name(receiver) if receiver == "me") =>
            {
                let (base, suffix) = Type::identifier_suffix(name);
                (self.owner.get(base), base, suffix)
            }
            _ => return Err("Debugger bounds require a stored array variable".into()),
        };
        let binding = binding.ok_or("Debugger bounds require a stored array variable")?;
        if suffix.is_some_and(|suffix| !binding.declared_kind().matches_identifier_suffix(&suffix)) {
            return Err(format!("Type-declaration character does not match {name}"));
        }
        binding.slot.borrow().inspect_stored(|value| match value {
            Value::Array(array) => array.bound(dimension, upper).map(Value::Long),
            _ => Err((13, "Expected an array")),
        })
        .ok_or("Debugger bounds require a stored array variable")?
        .map_err(display_fault)
    }

    fn name(&self, name: &str) -> Result<(Value, bool), String> {
        match name {
            "true" => return Ok((Value::Boolean(true), false)),
            "false" => return Ok((Value::Boolean(false), false)),
            "empty" => return Ok((Value::Empty, true)),
            "null" => return Ok((Value::Null, true)),
            _ => {}
        }
        let (base, suffix) = Type::identifier_suffix(name);
        if let Some(binding) = self.binding(base) {
            return read_binding(binding, base, suffix);
        }
        builtin_constant(name)
            .map(|value| (value, false))
            .ok_or_else(|| format!("Unknown variable in the paused frame: {name}"))
    }

    fn binding(&self, name: &str) -> Option<&Binding> {
        self.scope.get(name).or_else(|| self.owner.get(name))
    }
}

/// A compiled read-only expression for a conditional debugger stop.
pub struct DebugCondition {
    expression: Expression,
    initial: Option<Value>,
}

impl DebugCondition {
    pub fn compile(source: &str) -> Result<Self, String> {
        Ok(Self {
            expression: parse(source)?,
            initial: None,
        })
    }

    /// Test a previously evaluated scalar using the same rules as Run Until.
    pub fn matches_value(&self, value: Value) -> Result<bool, String> {
        if let Some(initial) = &self.initial {
            return Ok(Self::value_changed(initial, &value));
        }
        match value {
            Value::Boolean(value) => Ok(value),
            Value::Empty => Ok(false),
            value => value.worksheet_number()
                .map(|number| number != 0.0)
                .ok_or_else(|| "Debugger break condition must return a Boolean or number".into()),
        }
    }

    /// Compare debugger snapshots using the same subtype-aware rules as a local watch.
    pub fn value_changed(before: &Value, after: &Value) -> bool {
        !watched_value_eq(before, after)
    }
}

fn parse(source: &str) -> Result<Expression, String> {
    if source.len() > MAX_SOURCE_BYTES {
        return Err("Debugger expression exceeds the source size limit".into());
    }
    let source = source.trim();
    let source = source.strip_prefix('?').unwrap_or(source);
    let tokens = tokenize(source).map_err(|error| error.to_string())?;
    let (end, tokens) = tokens.split_last().expect("tokenizer always emits EOF");
    standalone_expression(tokens, end).map_err(|error| error.to_string())
}

fn read_binding(
    binding: &Binding,
    name: &str,
    suffix: Option<Type>,
) -> Result<(Value, bool), String> {
    let declared = binding.declared_kind();
    if suffix.is_some_and(|suffix| !declared.matches_identifier_suffix(&suffix)) {
        return Err(format!("Type-declaration character does not match {name}"));
    }
    let value = binding
        .slot
        .borrow()
        .inspect_watchable(|value| {
            (!value.is_string() || value.string_byte_len() <= MAX_VALUE_BYTES)
                .then(|| value.clone())
        })
        .flatten()
        .ok_or_else(|| format!("Debugger cannot inspect {name} as a bounded scalar"))?;
    Ok((value, declared == Type::Variant))
}

fn display_fault((number, message): Fault) -> String {
    format!("VBA error {number}: {message}")
}
