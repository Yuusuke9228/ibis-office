// SPDX-License-Identifier: AGPL-3.0-only

//! Module preprocessing for MS-VBAL section 3.4.

use std::collections::{BTreeMap, BTreeSet};

use crate::{
    SourceError, Token, TokenKind, Value,
    collation::{TextCollator, system_collator, system_locale},
    syntax::{Binary, Expression, Type, conditional_expression},
    value::{Fault, literal},
};

const MAX_DEPTH: usize = 64;
const MAX_CONSTANT_STRING: usize = 1024 * 1024;
const INVALID: Fault = (5, "Invalid conditional compilation expression");

#[derive(Default)]
struct Branch {
    parent_included: bool,
    included: bool,
    matched: bool,
    else_seen: bool,
}

fn compiler_constant(name: &str) -> Option<Value> {
    let value = match name {
        "vba7" | "vba6" => true,
        "win16" => false,
        "mac" => cfg!(target_os = "macos"),
        "win32" => cfg!(windows),
        "win64" => cfg!(all(windows, target_pointer_width = "64")),
        _ => return None,
    };
    Some(Value::Boolean(value))
}

fn word<'a>(token: Option<&Token<'a>>) -> Option<&'a str> {
    match token?.kind {
        TokenKind::Word(name) => Some(name),
        _ => None,
    }
}

fn error(token: &Token<'_>, message: impl Into<String>) -> SourceError {
    SourceError {
        range: token.range,
        message: message.into(),
    }
}

pub(crate) fn preprocess<'a>(
    tokens: Vec<Token<'a>>,
    project_constants: &[(String, i16)],
) -> Result<Vec<Token<'a>>, SourceError> {
    if !tokens
        .iter()
        .any(|token| token.kind == TokenKind::Punctuation('#'))
    {
        return Ok(tokens);
    }
    let mut constants: BTreeMap<_, _> = project_constants
        .iter()
        .map(|(name, value)| (name.to_ascii_lowercase(), Value::Integer(*value)))
        .collect();
    let collator = system_collator(system_locale(None));
    let mut module_constants = BTreeSet::new();
    let mut branches: Vec<Branch> = Vec::new();
    let mut output = Vec::new();
    let mut lines = tokens
        .split_inclusive(|token| matches!(token.kind, TokenKind::EndLine | TokenKind::EndFile));
    for line in &mut lines {
        let (end, content) = line.split_last().expect("non-empty logical line");
        let included = branches.last().is_none_or(|branch| branch.included);
        let Some(hash) = content
            .first()
            .filter(|token| token.kind == TokenKind::Punctuation('#'))
        else {
            if included {
                output.extend_from_slice(content);
            }
            output.push(end.clone());
            continue;
        };
        let name = word(content.get(1))
            .unwrap_or_default()
            .to_ascii_lowercase();
        let args = content.get(2..).unwrap_or_default();
        match name.as_str() {
            "const" => {
                let binding = word(args.first())
                    .ok_or_else(|| error(hash, "Expected a conditional constant name"))?;
                let binding = binding
                    .trim_end_matches(['%', '&', '!', '#', '@', '$', '^'])
                    .to_ascii_lowercase();
                if !args
                    .get(1)
                    .is_some_and(|token| token.kind == TokenKind::Operator("="))
                {
                    return Err(error(hash, "Expected = in #Const"));
                }
                if compiler_constant(&binding).is_some()
                    || !module_constants.insert(binding.clone())
                {
                    return Err(error(
                        hash,
                        format!("Duplicate or reserved conditional constant {binding}"),
                    ));
                }
                // MS-VBAL defines module constants even in excluded blocks.
                let value = directive_value(&args[2..], end, hash, &constants, &collator)?;
                constants.insert(binding, value);
            }
            "if" => {
                if branches.len() == MAX_DEPTH {
                    return Err(error(
                        hash,
                        "Too many nested conditional compilation blocks",
                    ));
                }
                let matched = directive_condition(args, end, hash, &constants, &collator)?;
                branches.push(Branch {
                    parent_included: included,
                    included: included && matched,
                    matched,
                    else_seen: false,
                });
            }
            "elseif" | "else" => {
                let branch = branches
                    .last_mut()
                    .ok_or_else(|| error(hash, "Conditional branch has no matching #If"))?;
                if branch.else_seen {
                    return Err(error(hash, "A conditional branch cannot follow #Else"));
                }
                let matches = if name == "elseif" {
                    directive_condition(args, end, hash, &constants, &collator)?
                } else {
                    if !args.is_empty() {
                        return Err(error(hash, "Unexpected text after #Else"));
                    }
                    branch.else_seen = true;
                    true
                };
                branch.included = branch.parent_included && !branch.matched && matches;
                branch.matched |= matches;
            }
            "endif" | "end" => {
                let valid = if name == "end" {
                    args.len() == 1
                        && word(args.first()).is_some_and(|name| name.eq_ignore_ascii_case("if"))
                } else {
                    args.is_empty()
                };
                if !valid {
                    return Err(error(hash, "Expected #End If or #EndIf"));
                }
                branches
                    .pop()
                    .ok_or_else(|| error(hash, "#End If has no matching #If"))?;
            }
            _ => return Err(error(hash, "Unknown conditional compilation directive")),
        }
        output.push(end.clone());
    }
    if !branches.is_empty() {
        return Err(error(tokens.last().unwrap(), "Missing #End If"));
    }
    Ok(output)
}

fn directive_value<'a>(
    tokens: &[Token<'a>],
    end: &Token<'a>,
    directive: &Token<'a>,
    constants: &BTreeMap<String, Value>,
    collator: &TextCollator,
) -> Result<Value, SourceError> {
    let expression = conditional_expression(tokens, end)?;
    evaluate(&expression, constants, collator).map_err(|(_, message)| error(directive, message))
}

fn directive_condition<'a>(
    tokens: &[Token<'a>],
    end: &Token<'a>,
    directive: &Token<'a>,
    constants: &BTreeMap<String, Value>,
    collator: &TextCollator,
) -> Result<bool, SourceError> {
    let (then, expression) = tokens.split_last().ok_or_else(|| {
        error(
            directive,
            "Expected a conditional compilation expression and Then",
        )
    })?;
    if !word(Some(then)).is_some_and(|name| name.eq_ignore_ascii_case("then")) {
        return Err(error(then, "Expected Then at the end of the directive"));
    }
    directive_value(expression, end, directive, constants, collator)?
        .truth()
        .map_err(|(_, message)| error(directive, message))
}

fn variant_expression(expression: &Expression) -> bool {
    match expression {
        Expression::Name(name) => !matches!(name.as_str(), "true" | "false" | "nothing"),
        Expression::Call(name, _) => name == "cvar",
        Expression::Group(inner) | Expression::Unary(_, inner) => variant_expression(inner),
        Expression::Binary(_, left, right) => variant_expression(left) || variant_expression(right),
        _ => false,
    }
}

fn evaluate(
    expression: &Expression,
    constants: &BTreeMap<String, Value>,
    collator: &TextCollator,
) -> Result<Value, Fault> {
    let value = match expression {
        Expression::Number(source) => literal(source)?,
        Expression::Date(serial) => Value::Date(*serial),
        Expression::Text(text) => Value::Text(text.clone()),
        Expression::Name(name) => match name.as_str() {
            "true" => Value::Boolean(true),
            "false" => Value::Boolean(false),
            "nothing" => Value::Nothing,
            "null" => Value::Null,
            "empty" => Value::Empty,
            _ => {
                let name = name.trim_end_matches(['%', '&', '!', '#', '@', '$', '^']);
                compiler_constant(name)
                    .or_else(|| constants.get(name).cloned())
                    .unwrap_or(Value::Empty)
            }
        },
        Expression::Group(inner) => evaluate(inner, constants, collator)?,
        Expression::Unary(operator, operand) => evaluate(operand, constants, collator)?
            .unary_with_variant(*operator, variant_expression(operand))?,
        Expression::Binary(Binary::Is, left, right) => {
            match (
                evaluate(left, constants, collator)?,
                evaluate(right, constants, collator)?,
            ) {
                (Value::Nothing, Value::Nothing) => Value::Boolean(true),
                _ => return Err((424, "The Is operator requires object references")),
            }
        }
        Expression::Binary(operator, left, right) => {
            let variants = [variant_expression(left), variant_expression(right)];
            let left = evaluate(left, constants, collator)?;
            let right = evaluate(right, constants, collator)?;
            left.binary_with_variant(*operator, right, variants, Some(collator))?
        }
        Expression::Call(name, arguments) => {
            let [argument] = arguments.as_slice() else {
                return Err(INVALID);
            };
            let value = evaluate(argument, constants, collator)?;
            match name.as_str() {
                "cbool" => value.convert_explicitly(&Type::Boolean)?,
                "cbyte" => value.convert_explicitly(&Type::Byte)?,
                "cint" => value.convert_explicitly(&Type::Integer)?,
                "clng" => value.convert_explicitly(&Type::Long)?,
                "clnglng" if cfg!(target_pointer_width = "64") => {
                    value.convert_explicitly(&Type::LongLong)?
                }
                "clngptr" => value.convert_explicitly(&Type::LONG_PTR)?,
                "csng" => value.convert_explicitly(&Type::Single)?,
                "cdbl" => value.convert_explicitly(&Type::Double)?,
                "ccur" => value.convert_explicitly(&Type::Currency)?,
                "cdate" => value.convert_explicitly(&Type::Date)?,
                "cstr" => value.convert_explicitly(&Type::String)?,
                "cvar" => value,
                "len" | "lenb" if value == Value::Null => Value::Null,
                "len" | "lenb" => {
                    let text = value.convert(&Type::String)?;
                    let units = text.utf16().len() as i32;
                    Value::Long(if name == "len" { units } else { units * 2 })
                }
                "int" | "fix" => value.integral_part(name == "int")?,
                "abs" => value.absolute()?,
                "sgn" => value.sign()?,
                _ => return Err(INVALID),
            }
        }
        _ => return Err(INVALID),
    };
    if matches!(&value, Value::Text(text) if text.len() > MAX_CONSTANT_STRING) {
        return Err((14, "Conditional compilation string exceeds the size limit"));
    }
    Ok(value)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn conditional_relations_use_the_platform_text_collation() {
        let turkish = system_collator(Some("tr-TR".parse().unwrap()));
        let constants = BTreeMap::new();
        for (right, expected) in [("ı", true), ("i", false)] {
            let expression = Expression::Binary(
                Binary::Equal,
                Box::new(Expression::Text("I".into())),
                Box::new(Expression::Text(right.into())),
            );
            assert_eq!(
                evaluate(&expression, &constants, &turkish),
                Ok(Value::Boolean(expected)),
            );
        }
    }
}
