// SPDX-License-Identifier: AGPL-3.0-only

use crate::syntax::{Binary, Type, Unary};
use crate::{ClassObject, ObjectHandle};

/// Scalar values supported by the interpreter.
#[derive(Clone, Debug, PartialEq)]
pub enum Value {
    Empty,
    Null,
    Missing,
    Nothing,
    Integer(i16),
    Long(i32),
    Double(f64),
    Boolean(bool),
    Text(String),
    Object(ObjectHandle),
    Instance(ClassObject),
}

pub(crate) type Fault = (u16, &'static str);

const OVERFLOW: Fault = (6, "Overflow");
const MISMATCH: Fault = (13, "Type mismatch");
const NULL_USE: Fault = (94, "Invalid use of Null");
const ZERO: Fault = (11, "Division by zero");
const MISSING: Fault = (448, "Named argument not found");

fn checked_long(value: f64) -> Result<i32, Fault> {
    let value = value.round_ties_even();
    if (f64::from(i32::MIN)..=f64::from(i32::MAX)).contains(&value) {
        Ok(value as i32)
    } else {
        Err(OVERFLOW)
    }
}

fn checked_double(value: f64) -> Result<Value, Fault> {
    value
        .is_finite()
        .then_some(Value::Double(value))
        .ok_or(OVERFLOW)
}

pub(crate) fn literal(source: &str) -> Result<Value, Fault> {
    let suffix = source
        .as_bytes()
        .last()
        .copied()
        .filter(|value| b"%&#@!^".contains(value));
    let digits = if suffix.is_some() {
        &source[..source.len() - 1]
    } else {
        source
    };
    let radix = match digits.as_bytes() {
        [b'&', b'H' | b'h', ..] => Some(16),
        [b'&', b'O' | b'o', ..] => Some(8),
        _ => None,
    };
    if let Some(radix) = radix {
        let value = u32::from_str_radix(&digits[2..], radix).map_err(|_| OVERFLOW)?;
        return match suffix {
            Some(b'&') => Ok(Value::Long(value as i32)),
            Some(b'%') if value <= u32::from(u16::MAX) => Ok(Value::Integer(value as i16)),
            None if value <= u32::from(u16::MAX) => Ok(Value::Integer(value as i16)),
            None => Ok(Value::Long(value as i32)),
            _ => Err(MISMATCH),
        };
    }
    let value = digits
        .replace(['D', 'd'], "E")
        .parse::<f64>()
        .map_err(|_| MISMATCH)?;
    match suffix {
        Some(b'%') => Value::Double(value).convert(&Type::Integer),
        Some(b'&') => Value::Double(value).convert(&Type::Long),
        Some(b'#') => checked_double(value),
        Some(_) => Err(MISMATCH),
        None if digits.bytes().all(|byte| byte.is_ascii_digit())
            && value <= f64::from(i16::MAX) =>
        {
            Ok(Value::Integer(value as i16))
        }
        None if digits.bytes().all(|byte| byte.is_ascii_digit())
            && value <= f64::from(i32::MAX) =>
        {
            Ok(Value::Long(value as i32))
        }
        None => checked_double(value),
    }
}

impl Value {
    pub(crate) fn is_object(&self) -> bool {
        matches!(self, Self::Object(_) | Self::Nothing | Self::Instance(_))
    }

    pub(crate) fn type_code(&self) -> i16 {
        match self {
            Self::Empty => 0,
            Self::Null => 1,
            Self::Integer(_) => 2,
            Self::Long(_) => 3,
            Self::Double(_) => 5,
            Self::Text(_) => 8,
            Self::Object(_) | Self::Nothing | Self::Instance(_) => 9,
            Self::Boolean(_) => 11,
            Self::Missing => 10,
        }
    }

    pub(crate) fn default_for(kind: &Type) -> Self {
        match kind {
            Type::Variant => Self::Empty,
            Type::Object | Type::Class(_) => Self::Nothing,
            Type::Integer => Self::Integer(0),
            Type::Long => Self::Long(0),
            Type::Double => Self::Double(0.),
            Type::Boolean => Self::Boolean(false),
            Type::String => Self::Text(String::new()),
        }
    }

    pub(crate) fn number(&self) -> Result<f64, Fault> {
        match self {
            Self::Empty => Ok(0.),
            Self::Null => Err(NULL_USE),
            Self::Missing => Err(MISSING),
            Self::Object(_) | Self::Nothing | Self::Instance(_) => Err(MISMATCH),
            Self::Integer(value) => Ok(f64::from(*value)),
            Self::Long(value) => Ok(f64::from(*value)),
            Self::Double(value) => Ok(*value),
            Self::Boolean(value) => Ok(if *value { -1. } else { 0. }),
            Self::Text(value) => {
                let number = value.trim().parse::<f64>().map_err(|_| MISMATCH)?;
                number.is_finite().then_some(number).ok_or(OVERFLOW)
            }
        }
    }

    pub(crate) fn text(&self) -> String {
        match self {
            Self::Empty => String::new(),
            Self::Null => "Null".into(),
            Self::Missing => "Error 448".into(),
            Self::Nothing => "Nothing".into(),
            Self::Integer(value) => value.to_string(),
            Self::Long(value) => value.to_string(),
            Self::Double(value) => value.to_string(),
            Self::Boolean(true) => "True".into(),
            Self::Boolean(false) => "False".into(),
            Self::Text(value) => value.clone(),
            Self::Object(_) => "Object".into(),
            Self::Instance(instance) => instance.class_name().into(),
        }
    }

    pub(crate) fn truth(&self) -> Result<bool, Fault> {
        if let Self::Text(text) = self {
            if text.eq_ignore_ascii_case("true") {
                return Ok(true);
            }
            if text.eq_ignore_ascii_case("false") {
                return Ok(false);
            }
        }
        Ok(self.number()? != 0.)
    }

    pub(crate) fn convert(self, kind: &Type) -> Result<Self, Fault> {
        if self == Self::Null && *kind != Type::Variant {
            return Err(NULL_USE);
        }
        if self == Self::Missing && *kind != Type::Variant {
            return Err(MISSING);
        }
        match kind {
            Type::Variant => Ok(self),
            Type::Object if self.is_object() => Ok(self),
            Type::Class(name)
                if self == Self::Nothing
                    || matches!(&self, Self::Instance(instance) if instance.class_name() == name) =>
            {
                Ok(self)
            }
            Type::Object | Type::Class(_) => Err(MISMATCH),
            Type::Integer => i16::try_from(checked_long(self.number()?)?)
                .map(Self::Integer)
                .map_err(|_| OVERFLOW),
            Type::Long => checked_long(self.number()?).map(Self::Long),
            Type::Double => checked_double(self.number()?),
            Type::Boolean => self.truth().map(Self::Boolean),
            Type::String => Ok(Self::Text(self.text())),
        }
    }

    pub(crate) fn unary(self, operator: Unary) -> Result<Self, Fault> {
        if self == Self::Null {
            return Ok(Self::Null);
        }
        match operator {
            Unary::Keep => Ok(self),
            Unary::Negate => match self {
                Self::Integer(value) => value.checked_neg().map(Self::Integer).ok_or(OVERFLOW),
                Self::Long(value) => value.checked_neg().map(Self::Long).ok_or(OVERFLOW),
                Self::Boolean(value) => Ok(Self::Integer(i16::from(value))),
                _ => checked_double(-self.number()?),
            },
            Unary::Not => match self {
                Self::Boolean(value) => Ok(Self::Boolean(!value)),
                Self::Integer(value) => Ok(Self::Integer(!value)),
                value => Ok(Self::Long(!checked_long(value.number()?)?)),
            },
        }
    }

    pub(crate) fn binary(self, operator: Binary, right: Self) -> Result<Self, Fault> {
        use Binary::*;
        if self == Self::Missing || right == Self::Missing {
            return Err(MISSING);
        }
        if matches!(operator, Concat) {
            if self == Self::Null && right == Self::Null {
                return Ok(Self::Null);
            }
            let mut left = if self == Self::Null {
                String::new()
            } else {
                self.text()
            };
            if right != Self::Null {
                left.push_str(&right.text());
            }
            return Ok(Self::Text(left));
        }
        if self == Self::Null || right == Self::Null {
            return match operator {
                And if self == Self::Boolean(false) || right == Self::Boolean(false) => {
                    Ok(Self::Boolean(false))
                }
                Or if self == Self::Boolean(true) || right == Self::Boolean(true) => {
                    Ok(Self::Boolean(true))
                }
                Imp => {
                    let operand = if self == Self::Null { &right } else { &self };
                    if *operand == Self::Null {
                        return Ok(Self::Null);
                    }
                    let bits = checked_long(operand.number()?)?;
                    let result = if self == Self::Null {
                        (bits != 0).then_some(bits)
                    } else {
                        (bits != -1).then_some(!bits)
                    };
                    Ok(result.map_or(Self::Null, |bits| match operand {
                        Self::Boolean(_) => Self::Boolean(bits != 0),
                        Self::Integer(_) | Self::Empty => Self::Integer(bits as i16),
                        _ => Self::Long(bits),
                    }))
                }
                _ => Ok(Self::Null),
            };
        }
        if matches!(operator, Like) {
            if self.is_object() || right.is_object() {
                return Err(MISMATCH);
            }
            return crate::like_pattern::matches(&self.text(), &right.text()).map(Self::Boolean);
        }
        if matches!(operator, And | Or | Xor | Eqv | Imp) {
            let left = checked_long(self.number()?)?;
            let other = checked_long(right.number()?)?;
            let value = match operator {
                And => left & other,
                Or => left | other,
                Xor => left ^ other,
                Eqv => !(left ^ other),
                Imp => !left | other,
                _ => unreachable!(),
            };
            return if matches!(self, Self::Boolean(_)) && matches!(right, Self::Boolean(_)) {
                Ok(Self::Boolean(value != 0))
            } else if matches!(self, Self::Integer(_) | Self::Boolean(_) | Self::Empty)
                && matches!(right, Self::Integer(_) | Self::Boolean(_) | Self::Empty)
            {
                Ok(Self::Integer(value as i16))
            } else {
                Ok(Self::Long(value))
            };
        }
        if matches!(
            operator,
            Equal | NotEqual | Less | LessEqual | Greater | GreaterEqual
        ) {
            let order = match (&self, &right) {
                (Self::Text(left), Self::Text(right)) => left.cmp(right),
                (Self::Empty, Self::Text(right)) => "".cmp(right),
                (Self::Text(left), Self::Empty) => left.as_str().cmp(""),
                _ => self
                    .number()?
                    .partial_cmp(&right.number()?)
                    .ok_or(MISMATCH)?,
            };
            return Ok(Self::Boolean(match operator {
                Equal => order.is_eq(),
                NotEqual => !order.is_eq(),
                Less => order.is_lt(),
                LessEqual => !order.is_gt(),
                Greater => order.is_gt(),
                GreaterEqual => !order.is_lt(),
                _ => unreachable!(),
            }));
        }
        if let (Self::Text(left), Self::Text(right)) = (&self, &right)
            && matches!(operator, Add)
        {
            return Ok(Self::Text(format!("{left}{right}")));
        }
        let left = self.number()?;
        let other = right.number()?;
        let calculation = match operator {
            Add => left + other,
            Subtract => left - other,
            Multiply => left * other,
            Divide => {
                if other == 0. {
                    return Err(ZERO);
                } else {
                    return checked_double(left / other);
                }
            }
            Power => return checked_double(left.powf(other)),
            IntegerDivide | Mod => {
                let lhs = checked_long(left)?;
                let rhs = checked_long(other)?;
                if rhs == 0 {
                    return Err(ZERO);
                }
                if matches!(operator, IntegerDivide) {
                    f64::from(lhs.checked_div(rhs).ok_or(OVERFLOW)?)
                } else {
                    f64::from(lhs.checked_rem(rhs).ok_or(OVERFLOW)?)
                }
            }
            _ => unreachable!(),
        };
        if matches!(self, Self::Integer(_)) && matches!(right, Self::Integer(_)) {
            return Value::Double(calculation).convert(&Type::Integer);
        }
        if matches!(self, Self::Integer(_) | Self::Long(_))
            && matches!(right, Self::Integer(_) | Self::Long(_))
        {
            return Value::Double(calculation).convert(&Type::Long);
        }
        checked_double(calculation)
    }
}
