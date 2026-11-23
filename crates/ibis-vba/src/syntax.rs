// SPDX-License-Identifier: AGPL-3.0-only

//! Procedural modules and expressions from MS-VBAL section 5.

use std::collections::BTreeSet;
use std::rc::Rc;

use crate::value::literal;
use crate::{SourceError, SourceRange, Token, TokenKind, Value, tokenize};

#[derive(Clone, Debug, Eq, PartialEq)]
pub(crate) enum Type {
    Variant,
    Object,
    Class(String),
    Integer,
    Long,
    Double,
    Boolean,
    String,
}

pub(crate) fn host_type(name: &str) -> Option<&str> {
    let (library, name) = name
        .split_once('.')
        .map_or((None, name), |(lib, name)| (Some(lib), name));
    match (library, name) {
        (
            None | Some("excel"),
            "range" | "application" | "worksheet" | "workbook" | "worksheets" | "areas",
        ) => Some(name),
        (
            None | Some("msforms"),
            "userform" | "controls" | "frame" | "label" | "commandbutton" | "textbox" | "checkbox"
            | "optionbutton" | "togglebutton",
        ) => Some(name),
        _ => None,
    }
}

#[derive(Debug)]
pub(crate) struct Declaration {
    pub name: String,
    pub kind: Type,
    pub public: bool,
}

#[derive(Debug)]
pub(crate) struct Parameter {
    pub declaration: Declaration,
    pub by_value: bool,
    pub default: Option<Value>,
}

#[derive(Debug)]
pub(crate) struct Procedure {
    pub name: String,
    pub returns: Option<Type>,
    pub private: bool,
    pub property: Option<PropertyKind>,
    pub parameters: Vec<Parameter>,
    pub body: Vec<Statement>,
}

#[derive(Clone, Copy, Debug, PartialEq, Eq, PartialOrd, Ord)]
pub(crate) enum PropertyKind {
    Get,
    Let,
    Set,
}

#[derive(Debug)]
pub(crate) struct Statement {
    pub range: SourceRange,
    pub kind: Instruction,
}

#[derive(Debug)]
pub(crate) enum Instruction {
    Declare {
        variables: Vec<Declaration>,
        persistent: bool,
    },
    Assign(Expression, Expression),
    Set(Expression, Expression),
    Evaluate(Expression),
    Print(Vec<Expression>),
    Invoke(String, Vec<Expression>),
    OnErrorResumeNext(bool),
    Error(Expression),
    OnErrorGoTo(String),
    ResumeAt(String),
    Label(String),
    GoTo(String),
    GoSub(String),
    Return,
    With {
        object: Expression,
        body: Vec<Statement>,
    },
    Branch {
        arms: Vec<BranchArm>,
        otherwise: Vec<Statement>,
    },
    Select {
        value: Expression,
        cases: Vec<CaseArm>,
        otherwise: Vec<Statement>,
    },
    ForEach {
        name: String,
        collection: Expression,
        body: Vec<Statement>,
    },
    For {
        name: String,
        start: Expression,
        end: Expression,
        step: Option<Expression>,
        body: Vec<Statement>,
    },
    Loop {
        condition: Option<LoopCondition>,
        body: Vec<Statement>,
        exit_do: bool,
    },
    ExitLoop(LoopKind),
    ExitProcedure,
}

#[derive(Debug)]
pub(crate) struct BranchArm {
    pub range: SourceRange,
    pub test: Expression,
    pub body: Vec<Statement>,
}

#[derive(Debug)]
pub(crate) struct CaseArm {
    pub range: SourceRange,
    pub clauses: Vec<CaseClause>,
    pub body: Vec<Statement>,
}

#[derive(Debug)]
pub(crate) enum CaseClause {
    Comparison(Binary, Expression),
    Between(Expression, Expression),
}

#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub(crate) enum LoopKind {
    Do,
    For,
}

#[derive(Debug)]
pub(crate) struct LoopCondition {
    pub range: SourceRange,
    pub expression: Expression,
    pub until: bool,
    pub after_body: bool,
}

#[derive(Debug)]
pub(crate) enum Expression {
    Number(String),
    Text(String),
    Omitted,
    NamedArgument(String, Box<Expression>),
    Name(String),
    New(String),
    WithObject,
    Group(Box<Expression>),
    Call(String, Vec<Expression>),
    Member {
        object: Box<Expression>,
        name: String,
        arguments: Vec<Expression>,
    },
    Unary(Unary, Box<Expression>),
    Binary(Binary, Box<Expression>, Box<Expression>),
}

#[derive(Clone, Copy, Debug)]
pub(crate) enum Unary {
    Keep,
    Negate,
    Not,
}

#[derive(Clone, Copy, Debug)]
pub(crate) enum Binary {
    Add,
    Subtract,
    Multiply,
    Divide,
    IntegerDivide,
    Mod,
    Power,
    Concat,
    Is,
    Like,
    Equal,
    NotEqual,
    Less,
    LessEqual,
    Greater,
    GreaterEqual,
    And,
    Or,
    Xor,
    Eqv,
    Imp,
}

#[derive(Clone, Debug)]
pub struct Module {
    pub(crate) code: Rc<ModuleCode>,
}

#[derive(Debug)]
pub(crate) struct ModuleCode {
    pub(crate) name: Option<String>,
    pub(crate) explicit: bool,
    pub(crate) declarations: Vec<Declaration>,
    pub(crate) procedures: Vec<Procedure>,
}

pub fn parse_module(source: &str) -> Result<Module, SourceError> {
    Parser {
        tokens: tokenize(source)?,
        offset: 0,
        block_depth: 0,
        with_depth: 0,
        loops: Vec::new(),
        procedure_end: "Sub",
    }
    .module()
}

struct Parser<'a> {
    tokens: Vec<Token<'a>>,
    offset: usize,
    block_depth: u8,
    with_depth: u8,
    loops: Vec<LoopKind>,
    procedure_end: &'static str,
}

impl<'a> Parser<'a> {
    fn token(&self) -> &Token<'a> {
        &self.tokens[self.offset.min(self.tokens.len() - 1)]
    }

    fn error(&self, message: impl Into<String>) -> SourceError {
        SourceError {
            range: self.token().range,
            message: message.into(),
        }
    }

    fn word_is(&self, name: &str) -> bool {
        matches!(self.token().kind, TokenKind::Word(word) if word.eq_ignore_ascii_case(name))
    }

    fn eat_word(&mut self, name: &str) -> bool {
        if self.word_is(name) {
            self.offset += 1;
            true
        } else {
            false
        }
    }

    fn word(&mut self, expected: &str) -> Result<(), SourceError> {
        self.eat_word(expected)
            .then_some(())
            .ok_or_else(|| self.error(format!("Expected {expected}")))
    }

    fn eat_punctuation(&mut self, value: char) -> bool {
        if self.token().kind == TokenKind::Punctuation(value) {
            self.offset += 1;
            true
        } else {
            false
        }
    }

    fn punctuation(&mut self, value: char) -> Result<(), SourceError> {
        self.eat_punctuation(value)
            .then_some(())
            .ok_or_else(|| self.error(format!("Expected {value}")))
    }

    fn eat_operator(&mut self, value: &str) -> bool {
        if self.token().kind == TokenKind::Operator(value) {
            self.offset += 1;
            true
        } else {
            false
        }
    }

    fn name(&mut self) -> Result<String, SourceError> {
        let TokenKind::Word(name) = self.token().kind else {
            return Err(self.error("Expected a VBA identifier"));
        };
        let name = name.to_lowercase();
        self.offset += 1;
        Ok(name)
    }

    fn separator(&self) -> bool {
        matches!(
            self.token().kind,
            TokenKind::EndLine | TokenKind::Punctuation(':')
        )
    }

    fn skip_separators(&mut self) {
        while self.separator() {
            self.offset += 1;
        }
    }

    fn end_statement(&mut self) -> Result<(), SourceError> {
        if self.separator() || self.token().kind == TokenKind::EndFile {
            self.skip_separators();
            Ok(())
        } else {
            Err(self.error("Expected end of statement"))
        }
    }

    fn module(mut self) -> Result<Module, SourceError> {
        let mut compare_seen = false;
        let mut module = ModuleCode {
            name: None,
            explicit: false,
            declarations: Vec::new(),
            procedures: Vec::new(),
        };
        self.skip_separators();
        while self.token().kind != TokenKind::EndFile {
            if self.eat_word("Attribute") {
                let attribute = self.name()?;
                if !self.eat_operator("=") {
                    return Err(self.error("Expected = in a VBA module attribute"));
                }
                let value = &self.token().kind;
                let valid = match attribute.as_str() {
                    "vb_name" | "vb_description" | "vb_base" | "vb_control" => {
                        matches!(value, TokenKind::Text(_))
                    }
                    "vb_globalnamespace" | "vb_creatable" | "vb_predeclaredid" | "vb_exposed"
                    | "vb_templatederived" | "vb_customizable" => {
                        matches!(value, TokenKind::Word(word)
                        if word.eq_ignore_ascii_case("True") || word.eq_ignore_ascii_case("False"))
                    }
                    _ => false,
                };
                if !valid {
                    return Err(self.error(format!(
                        "Unsupported or invalid VBA module attribute {attribute}"
                    )));
                }
                if attribute == "vb_name"
                    && let TokenKind::Text(name) = value
                {
                    module.name = Some(name.clone());
                }
                self.offset += 1;
                self.end_statement()?;
            } else if self.eat_word("Option") {
                if !module.procedures.is_empty() || !module.declarations.is_empty() {
                    return Err(self.error("VBA Options must precede declarations"));
                }
                if self.eat_word("Compare") {
                    if compare_seen {
                        return Err(self.error("Duplicate Option Compare"));
                    }
                    self.word("Binary")?;
                    compare_seen = true;
                } else {
                    if module.explicit {
                        return Err(self.error("Duplicate Option Explicit"));
                    }
                    self.word("Explicit")?;
                    module.explicit = true;
                }
                self.end_statement()?;
            } else {
                let public = self.eat_word("Public");
                let private = !public && self.eat_word("Private");
                if self.word_is("Sub") || self.word_is("Function") || self.word_is("Property") {
                    let procedure = self.procedure(private)?;
                    if module.procedures.iter().any(|prior| {
                        prior.name == procedure.name
                            && (prior.property.is_none()
                                || procedure.property.is_none()
                                || prior.property == procedure.property)
                    }) {
                        return Err(self.error(format!("Duplicate procedure {}", procedure.name)));
                    }
                    module.procedures.push(procedure);
                } else if self.eat_word("Dim") || public || private {
                    if !module.procedures.is_empty() {
                        return Err(self.error("Module declarations must precede procedures"));
                    }
                    let mut declarations = self.declarations()?;
                    for declaration in &mut declarations {
                        declaration.public = public;
                    }
                    module.declarations.extend(declarations);
                    self.end_statement()?;
                } else {
                    return Err(self.error("Expected a module declaration, Sub or Function"));
                }
            }
        }
        Ok(Module {
            code: Rc::new(module),
        })
    }

    fn procedure(&mut self, private: bool) -> Result<Procedure, SourceError> {
        let property = if self.eat_word("Property") {
            Some(if self.eat_word("Get") {
                PropertyKind::Get
            } else if self.eat_word("Let") {
                PropertyKind::Let
            } else {
                self.word("Set")?;
                PropertyKind::Set
            })
        } else {
            None
        };
        let ending = if property.is_some() {
            "Property"
        } else if self.eat_word("Function") {
            "Function"
        } else {
            self.word("Sub")?;
            "Sub"
        };
        let name = self.name()?;
        let mut parameters = Vec::new();
        if self.eat_punctuation('(') && !self.eat_punctuation(')') {
            loop {
                let optional = self.eat_word("Optional");
                let by_value = self.eat_word("ByVal");
                if !by_value {
                    self.eat_word("ByRef");
                }
                let declaration = self.declaration()?;
                let default = if optional {
                    if self.eat_operator("=") {
                        let expression = self.expression(0, 0)?;
                        let value =
                            constant_value(&expression).map_err(|message| self.error(message))?;
                        Some(
                            value
                                .convert(&declaration.kind)
                                .map_err(|(_, message)| self.error(message))?,
                        )
                    } else if declaration.kind == Type::Variant {
                        Some(Value::Missing)
                    } else {
                        Some(Value::default_for(&declaration.kind))
                    }
                } else {
                    if self.token().kind == TokenKind::Operator("=") {
                        return Err(self.error("Only Optional parameters can have defaults"));
                    }
                    None
                };
                parameters.push(Parameter {
                    declaration,
                    by_value,
                    default,
                });
                if self.eat_punctuation(')') {
                    break;
                }
                self.punctuation(',')?;
            }
        }
        if matches!(property, Some(PropertyKind::Let | PropertyKind::Set)) && parameters.is_empty()
        {
            return Err(self.error("A property setter needs a value parameter"));
        }
        let has_setter_value = matches!(property, Some(PropertyKind::Let | PropertyKind::Set));
        let positional_count = parameters.len() - usize::from(has_setter_value);
        if parameters[..positional_count]
            .windows(2)
            .any(|pair| pair[0].default.is_some() && pair[1].default.is_none())
            || (has_setter_value && parameters[positional_count].default.is_some())
        {
            return Err(self.error("Required parameters must precede Optional parameters"));
        }
        if property == Some(PropertyKind::Set)
            && parameters.last().is_some_and(|p| {
                !matches!(
                    p.declaration.kind,
                    Type::Variant | Type::Object | Type::Class(_)
                )
            })
        {
            return Err(self.error("The Property Set value must accept an object reference"));
        }
        let returns = if ending == "Function" || property == Some(PropertyKind::Get) {
            Some(self.optional_type()?)
        } else {
            None
        };
        self.end_statement()?;
        self.procedure_end = ending;
        let body = self.block(&["End"])?;
        validate_labels(&body, &mut Vec::new(), &mut BTreeSet::new())?;
        self.word("End")?;
        self.word(ending)?;
        self.end_statement()?;
        Ok(Procedure {
            name,
            returns,
            private,
            property,
            parameters,
            body,
        })
    }

    fn declaration(&mut self) -> Result<Declaration, SourceError> {
        let name = self.name()?;
        let kind = self.optional_type()?;
        Ok(Declaration {
            name,
            kind,
            public: false,
        })
    }

    fn optional_type(&mut self) -> Result<Type, SourceError> {
        if !self.eat_word("As") {
            return Ok(Type::Variant);
        }
        let mut name = self.name()?;
        if self.eat_punctuation('.') {
            name.push('.');
            name.push_str(&self.name()?);
            return Ok(Type::Class(host_type(&name).unwrap_or(&name).to_owned()));
        }
        match name.as_str() {
            "variant" => Ok(Type::Variant),
            "integer" => Ok(Type::Integer),
            "long" => Ok(Type::Long),
            "double" => Ok(Type::Double),
            "boolean" => Ok(Type::Boolean),
            "string" => Ok(Type::String),
            "object" => Ok(Type::Object),
            name => Ok(Type::Class(name.to_string())),
        }
    }

    fn declarations(&mut self) -> Result<Vec<Declaration>, SourceError> {
        let mut declared = vec![self.declaration()?];
        while self.eat_punctuation(',') {
            declared.push(self.declaration()?);
        }
        Ok(declared)
    }

    fn block(&mut self, terminators: &[&str]) -> Result<Vec<Statement>, SourceError> {
        if self.block_depth >= 64 {
            return Err(self.error("Too many nested VBA blocks"));
        }
        self.block_depth += 1;
        let mut body = Vec::new();
        while !terminators.iter().any(|name| self.word_is(name)) {
            if self.token().kind == TokenKind::EndFile {
                return Err(self.error("Unclosed VBA block"));
            }
            if let Some(label) = self.line_label()? {
                body.push(label);
                self.skip_separators();
            } else {
                body.push(self.statement()?);
                self.end_statement()?;
            }
        }
        self.block_depth -= 1;
        Ok(body)
    }

    fn line_label(&mut self) -> Result<Option<Statement>, SourceError> {
        let range = self.token().range;
        if self.offset > 0 && self.tokens[self.offset - 1].range.line == range.line {
            return Ok(None);
        }
        let colon = self
            .tokens
            .get(self.offset + 1)
            .is_some_and(|next| next.kind == TokenKind::Punctuation(':'));
        if !(matches!(self.token().kind, TokenKind::Number(_))
            || colon && matches!(self.token().kind, TokenKind::Word(_)))
        {
            return Ok(None);
        }
        let label = self.label_name()?;
        self.eat_punctuation(':');
        Ok(Some(Statement {
            range,
            kind: Instruction::Label(label),
        }))
    }

    fn label_name(&mut self) -> Result<String, SourceError> {
        if let TokenKind::Number(text) = self.token().kind {
            let number = text
                .parse::<u16>()
                .map_err(|_| self.error("Invalid VBA line number"))?;
            self.offset += 1;
            Ok(number.to_string())
        } else {
            self.name()
        }
    }

    fn statement(&mut self) -> Result<Statement, SourceError> {
        let range = self.token().range;
        let kind = if self.word_is("Dim") || self.word_is("Static") {
            let persistent = self.eat_word("Static");
            if !persistent {
                self.word("Dim")?;
            }
            Instruction::Declare {
                variables: self.declarations()?,
                persistent,
            }
        } else if self.eat_word("Debug") {
            self.punctuation('.')?;
            self.word("Print")?;
            Instruction::Print(self.output_arguments()?)
        } else if self.eat_word("On") {
            self.word("Error")?;
            if self.eat_word("Resume") {
                self.word("Next")?;
                Instruction::OnErrorResumeNext(true)
            } else {
                self.word("GoTo")?;
                let label = self.label_name()?;
                if label == "0" {
                    Instruction::OnErrorResumeNext(false)
                } else {
                    Instruction::OnErrorGoTo(label)
                }
            }
        } else if self.eat_word("Error") {
            Instruction::Error(self.expression(0, 0)?)
        } else if self.eat_word("Resume") {
            if self.separator() || self.word_is("Else") || self.word_is("Next") {
                return Err(self.error("Resume requires an explicit label"));
            }
            Instruction::ResumeAt(self.label_name()?)
        } else if self.eat_word("GoTo") {
            Instruction::GoTo(self.label_name()?)
        } else if self.eat_word("GoSub") {
            Instruction::GoSub(self.label_name()?)
        } else if self.eat_word("Return") {
            Instruction::Return
        } else if self.eat_word("Exit") {
            let loop_kind = if self.eat_word("Do") {
                Some(LoopKind::Do)
            } else if self.eat_word("For") {
                Some(LoopKind::For)
            } else {
                None
            };
            if let Some(kind) = loop_kind {
                if !self.loops.contains(&kind) {
                    return Err(SourceError {
                        range,
                        message: format!("Exit {kind:?} requires a corresponding loop"),
                    });
                }
                Instruction::ExitLoop(kind)
            } else {
                self.word(self.procedure_end)?;
                Instruction::ExitProcedure
            }
        } else if self.eat_word("If") {
            self.if_statement(range)?
        } else if self.eat_word("Select") {
            self.select_statement()?
        } else if self.eat_word("With") {
            let object = self.expression(0, 0)?;
            self.end_statement()?;
            self.with_depth += 1;
            let body = self.block(&["End"])?;
            self.with_depth -= 1;
            self.word("End")?;
            self.word("With")?;
            Instruction::With { object, body }
        } else if self.eat_word("While") {
            let expression = self.expression(0, 0)?;
            self.end_statement()?;
            let body = self.block(&["Wend"])?;
            self.word("Wend")?;
            Instruction::Loop {
                condition: Some(LoopCondition {
                    range,
                    expression,
                    until: false,
                    after_body: false,
                }),
                body,
                exit_do: false,
            }
        } else if self.eat_word("Do") {
            let before = self.loop_condition(range, false)?;
            self.end_statement()?;
            self.loops.push(LoopKind::Do);
            let body = self.block(&["Loop"])?;
            self.loops.pop();
            let end_range = self.token().range;
            self.word("Loop")?;
            let after = self.loop_condition(end_range, true)?;
            if before.is_some() && after.is_some() {
                return Err(SourceError {
                    range: end_range,
                    message: "A Do loop can only have one condition".into(),
                });
            }
            Instruction::Loop {
                condition: before.or(after),
                body,
                exit_do: true,
            }
        } else if self.eat_word("For") {
            if self.eat_word("Each") {
                let name = self.name()?;
                self.word("In")?;
                let collection = self.expression(0, 0)?;
                let body = self.for_body(&name)?;
                return Ok(Statement {
                    range,
                    kind: Instruction::ForEach {
                        name,
                        collection,
                        body,
                    },
                });
            }
            let name = self.name()?;
            if !self.eat_operator("=") {
                return Err(self.error("Expected = in For statement"));
            }
            let start = self.expression(0, 0)?;
            self.word("To")?;
            let end = self.expression(0, 0)?;
            let step = self
                .eat_word("Step")
                .then(|| self.expression(0, 0))
                .transpose()?;
            let body = self.for_body(&name)?;
            Instruction::For {
                name,
                start,
                end,
                step,
                body,
            }
        } else {
            let call = self.eat_word("Call");
            let set = !call && self.eat_word("Set");
            let let_assignment = !call && !set && self.eat_word("Let");
            let head = if self.token().kind == TokenKind::Punctuation('.') {
                self.with_object()?
            } else {
                let name = self.name()?;
                if self.eat_punctuation('(') {
                    Expression::Call(name, self.arguments(')', 0)?)
                } else {
                    Expression::Name(name)
                }
            };
            let target = self.member_tail(head, 0)?;
            if !call && self.eat_operator("=") {
                let value = self.expression(0, 0)?;
                if set {
                    Instruction::Set(target, value)
                } else {
                    Instruction::Assign(target, value)
                }
            } else if set || let_assignment {
                return Err(self.error("Expected = in assignment"));
            } else if let Expression::Name(name) = target {
                let arguments = if call {
                    Vec::new()
                } else {
                    self.statement_arguments()?
                };
                Instruction::Invoke(name, arguments)
            } else {
                let mut target = target;
                if !call
                    && let Expression::Member { arguments, .. } = &mut target
                    && arguments.is_empty()
                {
                    *arguments = self.statement_arguments()?;
                }
                Instruction::Evaluate(target)
            }
        };
        Ok(Statement { range, kind })
    }

    fn statement_arguments(&mut self) -> Result<Vec<Expression>, SourceError> {
        let end = |parser: &Self| {
            parser.separator()
                || parser.word_is("Else")
                || parser.token().kind == TokenKind::EndFile
        };
        let mut arguments = Vec::new();
        if end(self) {
            return Ok(arguments);
        }
        loop {
            arguments.push(
                if end(self) || self.token().kind == TokenKind::Punctuation(',') {
                    Expression::Omitted
                } else {
                    self.argument(0)?
                },
            );
            if !self.eat_punctuation(',') {
                return Ok(arguments);
            }
        }
    }

    fn for_body(&mut self, name: &str) -> Result<Vec<Statement>, SourceError> {
        self.end_statement()?;
        self.loops.push(LoopKind::For);
        let body = self.block(&["Next"])?;
        self.loops.pop();
        self.word("Next")?;
        if matches!(self.token().kind, TokenKind::Word(_)) && self.name()? != name {
            return Err(self.error("Next must name the matching For counter"));
        }
        Ok(body)
    }

    fn if_statement(&mut self, range: SourceRange) -> Result<Instruction, SourceError> {
        let test = self.expression(0, 0)?;
        self.word("Then")?;
        let mut arms = Vec::new();
        let otherwise;
        if self.token().kind == TokenKind::EndLine {
            self.end_statement()?;
            let body = self.block(&["ElseIf", "Else", "End"])?;
            arms.push(BranchArm { range, test, body });
            while self.word_is("ElseIf") {
                let range = self.token().range;
                self.word("ElseIf")?;
                let test = self.expression(0, 0)?;
                self.word("Then")?;
                self.end_statement()?;
                let body = self.block(&["ElseIf", "Else", "End"])?;
                arms.push(BranchArm { range, test, body });
            }
            otherwise = if self.eat_word("Else") {
                self.end_statement()?;
                self.block(&["End"])?
            } else {
                Vec::new()
            };
            self.word("End")?;
            self.word("If")?;
        } else {
            let body = self.inline_statements()?;
            arms.push(BranchArm { range, test, body });
            otherwise = if self.eat_word("Else") {
                self.inline_statements()?
            } else {
                Vec::new()
            };
        }
        Ok(Instruction::Branch { arms, otherwise })
    }

    fn select_statement(&mut self) -> Result<Instruction, SourceError> {
        self.word("Case")?;
        let value = self.expression(0, 0)?;
        self.end_statement()?;
        let mut cases = Vec::new();
        let mut otherwise = Vec::new();
        while self.word_is("Case") {
            let range = self.token().range;
            self.word("Case")?;
            if self.eat_word("Else") {
                self.end_statement()?;
                otherwise = self.block(&["End", "Case"])?;
                break;
            }
            let mut clauses = vec![self.case_clause()?];
            while self.eat_punctuation(',') {
                clauses.push(self.case_clause()?);
            }
            self.end_statement()?;
            let body = self.block(&["Case", "End"])?;
            cases.push(CaseArm {
                range,
                clauses,
                body,
            });
        }
        self.word("End")?;
        self.word("Select")?;
        Ok(Instruction::Select {
            value,
            cases,
            otherwise,
        })
    }

    fn case_clause(&mut self) -> Result<CaseClause, SourceError> {
        let explicit_comparison = self.eat_word("Is");
        if let Some((
            comparison @ (Binary::Equal
            | Binary::NotEqual
            | Binary::Less
            | Binary::LessEqual
            | Binary::Greater
            | Binary::GreaterEqual),
            _,
        )) = precedence(&self.token().kind)
        {
            self.offset += 1;
            return Ok(CaseClause::Comparison(comparison, self.expression(0, 0)?));
        }
        if explicit_comparison {
            return Err(self.error("Expected a comparison operator after Case Is"));
        }
        let start = self.expression(0, 0)?;
        if self.eat_word("To") {
            Ok(CaseClause::Between(start, self.expression(0, 0)?))
        } else {
            Ok(CaseClause::Comparison(Binary::Equal, start))
        }
    }

    fn inline_statements(&mut self) -> Result<Vec<Statement>, SourceError> {
        let mut statements = vec![self.inline_statement()?];
        while self.eat_punctuation(':') {
            if self.separator() || self.word_is("Else") || self.token().kind == TokenKind::EndFile {
                break;
            }
            statements.push(self.inline_statement()?);
        }
        Ok(statements)
    }

    fn loop_condition(
        &mut self,
        range: SourceRange,
        after_body: bool,
    ) -> Result<Option<LoopCondition>, SourceError> {
        let until = self.eat_word("Until");
        if !until && !self.eat_word("While") {
            return Ok(None);
        }
        Ok(Some(LoopCondition {
            range,
            expression: self.expression(0, 0)?,
            until,
            after_body,
        }))
    }

    fn inline_statement(&mut self) -> Result<Statement, SourceError> {
        if self.block_depth >= 64 {
            return Err(self.error("Too many nested VBA statements"));
        }
        self.block_depth += 1;
        let result = self.statement();
        self.block_depth -= 1;
        result
    }

    fn output_arguments(&mut self) -> Result<Vec<Expression>, SourceError> {
        let mut items = Vec::new();
        if !self.separator() && !self.word_is("Else") && self.token().kind != TokenKind::EndFile {
            items.push(self.expression(0, 0)?);
            while self.eat_punctuation(',') {
                items.push(self.expression(0, 0)?);
            }
        }
        Ok(items)
    }

    fn arguments(&mut self, close: char, depth: u8) -> Result<Vec<Expression>, SourceError> {
        let mut arguments = Vec::new();
        if !self.eat_punctuation(close) {
            loop {
                if self.token().kind == TokenKind::Punctuation(',')
                    || self.token().kind == TokenKind::Punctuation(close)
                {
                    arguments.push(Expression::Omitted);
                } else {
                    arguments.push(self.argument(depth + 1)?);
                }
                if self.eat_punctuation(close) {
                    break;
                }
                self.punctuation(',')?;
            }
        }
        Ok(arguments)
    }

    fn argument(&mut self, depth: u8) -> Result<Expression, SourceError> {
        if matches!(self.token().kind, TokenKind::Word(_))
            && self
                .tokens
                .get(self.offset + 1)
                .is_some_and(|token| token.kind == TokenKind::Operator(":="))
        {
            let name = self.name()?;
            self.offset += 1;
            return Ok(Expression::NamedArgument(
                name,
                Box::new(self.expression(0, depth)?),
            ));
        }
        self.expression(0, depth)
    }

    fn member_tail(&mut self, mut root: Expression, depth: u8) -> Result<Expression, SourceError> {
        let mut members = 0;
        while self.eat_punctuation('.') {
            members += 1;
            if members > 64 {
                return Err(self.error("Too many VBA member accesses"));
            }
            let name = self.name()?;
            let arguments = if self.eat_punctuation('(') {
                self.arguments(')', depth + 1)?
            } else {
                Vec::new()
            };
            root = Expression::Member {
                object: Box::new(root),
                name,
                arguments,
            };
        }
        Ok(root)
    }

    fn with_object(&self) -> Result<Expression, SourceError> {
        if self.with_depth == 0 {
            return Err(self.error("Unqualified member requires a With block"));
        }
        Ok(Expression::WithObject)
    }

    fn expression(&mut self, minimum: u8, depth: u8) -> Result<Expression, SourceError> {
        if depth >= 64 {
            return Err(self.error("VBA expression is nested too deeply"));
        }
        let next = self.token().kind.clone();
        let mut left = match next {
            TokenKind::Number(value) => {
                self.offset += 1;
                Expression::Number(value.into())
            }
            TokenKind::Text(value) => {
                self.offset += 1;
                Expression::Text(value)
            }
            TokenKind::Operator("+" | "-") => {
                let operator = if next == TokenKind::Operator("-") {
                    Unary::Negate
                } else {
                    Unary::Keep
                };
                self.offset += 1;
                Expression::Unary(operator, Box::new(self.expression(80, depth + 1)?))
            }
            TokenKind::Word(word) if word.eq_ignore_ascii_case("Not") => {
                self.offset += 1;
                Expression::Unary(Unary::Not, Box::new(self.expression(27, depth + 1)?))
            }
            TokenKind::Word(word) if word.eq_ignore_ascii_case("New") => {
                self.offset += 1;
                let mut name = self.name()?;
                if self.eat_punctuation('.') {
                    name.push('.');
                    name.push_str(&self.name()?);
                }
                Expression::New(name)
            }
            TokenKind::Word(_) => {
                let name = self.name()?;
                if self.eat_punctuation('(') {
                    Expression::Call(name, self.arguments(')', depth)?)
                } else {
                    Expression::Name(name)
                }
            }
            TokenKind::Punctuation('.') => self.with_object()?,
            TokenKind::Punctuation('(') => {
                self.offset += 1;
                let value = self.expression(0, depth + 1)?;
                self.punctuation(')')?;
                Expression::Group(Box::new(value))
            }
            _ => return Err(self.error("Expected a VBA expression")),
        };
        left = self.member_tail(left, depth)?;
        let mut operations = 0;
        while let Some((operation, precedence)) = precedence(&self.token().kind) {
            if precedence < minimum {
                break;
            }
            operations += 1;
            if operations > 128 {
                return Err(self.error("Too many operators in one VBA expression"));
            }
            self.offset += 1;
            let right = self.expression(precedence + 1, depth + 1)?;
            left = Expression::Binary(operation, Box::new(left), Box::new(right));
        }
        Ok(left)
    }
}

fn constant_value(expression: &Expression) -> Result<Value, &'static str> {
    match expression {
        Expression::Number(value) => literal(value).map_err(|(_, message)| message),
        Expression::Text(value) => Ok(Value::Text(value.clone())),
        Expression::Name(name) if name == "true" => Ok(Value::Boolean(true)),
        Expression::Name(name) if name == "false" => Ok(Value::Boolean(false)),
        Expression::Name(name) if name == "nothing" => Ok(Value::Nothing),
        Expression::Group(inner) => constant_value(inner),
        Expression::Unary(op, inner) => constant_value(inner)?
            .unary(*op)
            .map_err(|(_, message)| message),
        Expression::Binary(op, left, right) => constant_value(left)?
            .binary(*op, constant_value(right)?)
            .map_err(|(_, message)| message),
        _ => Err("Expected a supported constant expression for the Optional default"),
    }
}

fn precedence(token: &TokenKind<'_>) -> Option<(Binary, u8)> {
    let entry = match token {
        TokenKind::Operator("^") => (Binary::Power, 90),
        TokenKind::Operator("*") => (Binary::Multiply, 70),
        TokenKind::Operator("/") => (Binary::Divide, 70),
        TokenKind::Operator("\\") => (Binary::IntegerDivide, 65),
        TokenKind::Word(name) if name.eq_ignore_ascii_case("Mod") => (Binary::Mod, 60),
        TokenKind::Operator("+") => (Binary::Add, 50),
        TokenKind::Operator("-") => (Binary::Subtract, 50),
        TokenKind::Operator("&") => (Binary::Concat, 45),
        TokenKind::Word(name) if name.eq_ignore_ascii_case("Is") => (Binary::Is, 30),
        TokenKind::Word(name) if name.eq_ignore_ascii_case("Like") => (Binary::Like, 30),
        TokenKind::Operator("=") => (Binary::Equal, 30),
        TokenKind::Operator("<>") => (Binary::NotEqual, 30),
        TokenKind::Operator("<") => (Binary::Less, 30),
        TokenKind::Operator("<=") => (Binary::LessEqual, 30),
        TokenKind::Operator(">") => (Binary::Greater, 30),
        TokenKind::Operator(">=") => (Binary::GreaterEqual, 30),
        TokenKind::Word(name) if name.eq_ignore_ascii_case("And") => (Binary::And, 25),
        TokenKind::Word(name) if name.eq_ignore_ascii_case("Or") => (Binary::Or, 20),
        TokenKind::Word(name) if name.eq_ignore_ascii_case("Xor") => (Binary::Xor, 15),
        TokenKind::Word(name) if name.eq_ignore_ascii_case("Eqv") => (Binary::Eqv, 14),
        TokenKind::Word(name) if name.eq_ignore_ascii_case("Imp") => (Binary::Imp, 13),
        _ => return None,
    };
    Some(entry)
}

fn validate_labels<'a>(
    body: &'a [Statement],
    ancestors: &mut Vec<BTreeSet<&'a str>>,
    declared: &mut BTreeSet<&'a str>,
) -> Result<(), SourceError> {
    let mut local = BTreeSet::new();
    for statement in body {
        if let Instruction::Label(label) = &statement.kind {
            if !declared.insert(label.as_str()) {
                return Err(SourceError {
                    range: statement.range,
                    message: format!("Duplicate VBA label: {label}"),
                });
            }
            local.insert(label.as_str());
        }
    }
    ancestors.push(local);
    for statement in body {
        match &statement.kind {
            Instruction::GoTo(label)
                if !ancestors.iter().any(|block| block.contains(label.as_str())) =>
            {
                return Err(SourceError {
                    range: statement.range,
                    message: format!(
                        "VBA jump target is not in this block or an enclosing block: {label}"
                    ),
                });
            }
            Instruction::GoSub(label) if !ancestors.last().unwrap().contains(label.as_str()) => {
                return Err(SourceError {
                    range: statement.range,
                    message: format!("VBA GoSub target must be in the same block: {label}"),
                });
            }
            Instruction::OnErrorGoTo(label) | Instruction::ResumeAt(label)
                if !ancestors[0].contains(label.as_str()) =>
            {
                return Err(SourceError {
                    range: statement.range,
                    message: format!("VBA error handler target must be a top-level label: {label}"),
                });
            }
            Instruction::Branch { arms, otherwise } => {
                for arm in arms {
                    validate_labels(&arm.body, ancestors, declared)?;
                }
                validate_labels(otherwise, ancestors, declared)?;
            }
            Instruction::Select {
                cases, otherwise, ..
            } => {
                for arm in cases {
                    validate_labels(&arm.body, ancestors, declared)?;
                }
                validate_labels(otherwise, ancestors, declared)?;
            }
            Instruction::With { body, .. }
            | Instruction::For { body, .. }
            | Instruction::ForEach { body, .. }
            | Instruction::Loop { body, .. } => {
                validate_labels(body, ancestors, declared)?;
            }
            _ => {}
        }
    }
    ancestors.pop();
    Ok(())
}
