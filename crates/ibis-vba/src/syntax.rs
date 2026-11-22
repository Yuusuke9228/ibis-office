// SPDX-License-Identifier: AGPL-3.0-only

//! Procedural modules and expressions from MS-VBAL section 5.

use crate::{SourceError, SourceRange, Token, TokenKind, tokenize};

#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub(crate) enum Type {
    Variant,
    Integer,
    Long,
    Double,
    Boolean,
    String,
}

#[derive(Debug)]
pub(crate) struct Declaration {
    pub name: String,
    pub kind: Type,
}

#[derive(Debug)]
pub(crate) struct Parameter {
    pub declaration: Declaration,
    pub by_value: bool,
}

#[derive(Debug)]
pub(crate) struct Procedure {
    pub name: String,
    pub returns: Option<Type>,
    pub parameters: Vec<Parameter>,
    pub body: Vec<Statement>,
}

#[derive(Debug)]
pub(crate) struct Statement {
    pub range: SourceRange,
    pub kind: Instruction,
}

#[derive(Debug)]
pub(crate) enum Instruction {
    Declare(Vec<Declaration>),
    Assign(Expression, Expression),
    Evaluate(Expression),
    Print(Vec<Expression>),
    Invoke(String, Vec<Expression>),
    Branch {
        test: Expression,
        yes: Vec<Statement>,
        no: Vec<Statement>,
    },
    For {
        name: String,
        start: Expression,
        end: Expression,
        step: Option<Expression>,
        body: Vec<Statement>,
    },
    ExitProcedure,
}

#[derive(Debug)]
pub(crate) enum Expression {
    Number(String),
    Text(String),
    Name(String),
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
    Equal,
    NotEqual,
    Less,
    LessEqual,
    Greater,
    GreaterEqual,
    And,
    Or,
    Xor,
}

#[derive(Debug)]
pub struct Module {
    pub(crate) explicit: bool,
    pub(crate) declarations: Vec<Declaration>,
    pub(crate) procedures: Vec<Procedure>,
}

pub fn parse_module(source: &str) -> Result<Module, SourceError> {
    Parser {
        tokens: tokenize(source)?,
        offset: 0,
        block_depth: 0,
    }
    .module()
}

struct Parser<'a> {
    tokens: Vec<Token<'a>>,
    offset: usize,
    block_depth: u8,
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
        let mut module = Module {
            explicit: false,
            declarations: Vec::new(),
            procedures: Vec::new(),
        };
        self.skip_separators();
        while self.token().kind != TokenKind::EndFile {
            if self.eat_word("Attribute") {
                self.word("VB_Name")?;
                if !self.eat_operator("=") || !matches!(self.token().kind, TokenKind::Text(_)) {
                    return Err(self.error("Expected a module name string"));
                }
                self.offset += 1;
                self.end_statement()?;
            } else if self.eat_word("Option") {
                if module.explicit
                    || !module.procedures.is_empty()
                    || !module.declarations.is_empty()
                {
                    return Err(self.error("Option Explicit must precede declarations"));
                }
                self.word("Explicit")?;
                module.explicit = true;
                self.end_statement()?;
            } else {
                let visibility = self.eat_word("Public") || self.eat_word("Private");
                if self.word_is("Sub") || self.word_is("Function") {
                    let procedure = self.procedure()?;
                    if module
                        .procedures
                        .iter()
                        .any(|prior| prior.name == procedure.name)
                    {
                        return Err(self.error(format!("Duplicate procedure {}", procedure.name)));
                    }
                    module.procedures.push(procedure);
                } else if self.eat_word("Dim") || visibility {
                    if !module.procedures.is_empty() {
                        return Err(self.error("Module declarations must precede procedures"));
                    }
                    module.declarations.extend(self.declarations()?);
                    self.end_statement()?;
                } else {
                    return Err(self.error("Expected a module declaration, Sub or Function"));
                }
            }
        }
        Ok(module)
    }

    fn procedure(&mut self) -> Result<Procedure, SourceError> {
        let function = self.eat_word("Function");
        if !function {
            self.word("Sub")?;
        }
        let name = self.name()?;
        let mut parameters = Vec::new();
        if self.eat_punctuation('(') && !self.eat_punctuation(')') {
            loop {
                let by_value = self.eat_word("ByVal");
                if !by_value {
                    self.eat_word("ByRef");
                }
                parameters.push(Parameter {
                    declaration: self.declaration()?,
                    by_value,
                });
                if self.eat_punctuation(')') {
                    break;
                }
                self.punctuation(',')?;
            }
        }
        let returns = if function {
            Some(self.optional_type()?)
        } else {
            None
        };
        self.end_statement()?;
        let body = self.block(&["End"])?;
        self.word("End")?;
        self.word(if function { "Function" } else { "Sub" })?;
        self.end_statement()?;
        Ok(Procedure {
            name,
            returns,
            parameters,
            body,
        })
    }

    fn declaration(&mut self) -> Result<Declaration, SourceError> {
        let name = self.name()?;
        let kind = self.optional_type()?;
        Ok(Declaration { name, kind })
    }

    fn optional_type(&mut self) -> Result<Type, SourceError> {
        if !self.eat_word("As") {
            return Ok(Type::Variant);
        }
        match self.name()?.as_str() {
            "variant" => Ok(Type::Variant),
            "integer" => Ok(Type::Integer),
            "long" => Ok(Type::Long),
            "double" => Ok(Type::Double),
            "boolean" => Ok(Type::Boolean),
            "string" => Ok(Type::String),
            name => Err(self.error(format!("Unsupported declared VBA type {name}"))),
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
            body.push(self.statement()?);
            self.end_statement()?;
        }
        self.block_depth -= 1;
        Ok(body)
    }

    fn statement(&mut self) -> Result<Statement, SourceError> {
        let range = self.token().range;
        let kind = if self.eat_word("Dim") {
            Instruction::Declare(self.declarations()?)
        } else if self.eat_word("Debug") {
            self.punctuation('.')?;
            self.word("Print")?;
            Instruction::Print(self.output_arguments()?)
        } else if self.eat_word("Exit") {
            if !self.eat_word("Function") {
                self.word("Sub")?;
            }
            Instruction::ExitProcedure
        } else if self.eat_word("If") {
            let test = self.expression(0, 0)?;
            self.word("Then")?;
            if self.token().kind == TokenKind::EndLine {
                self.end_statement()?;
                let yes = self.block(&["Else", "End"])?;
                let no = if self.eat_word("Else") {
                    self.end_statement()?;
                    self.block(&["End"])?
                } else {
                    Vec::new()
                };
                self.word("End")?;
                self.word("If")?;
                Instruction::Branch { test, yes, no }
            } else {
                let yes = vec![self.inline_statement()?];
                let no = if self.eat_word("Else") {
                    vec![self.inline_statement()?]
                } else {
                    Vec::new()
                };
                Instruction::Branch { test, yes, no }
            }
        } else if self.eat_word("For") {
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
            self.end_statement()?;
            let body = self.block(&["Next"])?;
            self.word("Next")?;
            if matches!(self.token().kind, TokenKind::Word(_)) && self.name()? != name {
                return Err(self.error("Next must name the matching For counter"));
            }
            Instruction::For {
                name,
                start,
                end,
                step,
                body,
            }
        } else {
            let call = self.eat_word("Call");
            let assignment = self.eat_word("Let");
            let name = self.name()?;
            let head = if self.eat_punctuation('(') {
                Expression::Call(name, self.arguments(')', 0)?)
            } else {
                Expression::Name(name)
            };
            let target = self.member_tail(head, 0)?;
            if !call && self.eat_operator("=") {
                Instruction::Assign(target, self.expression(0, 0)?)
            } else if assignment {
                return Err(self.error("Expected = in Let statement"));
            } else if let Expression::Name(name) = target {
                let arguments = if call
                    || self.separator()
                    || self.word_is("Else")
                    || self.token().kind == TokenKind::EndFile
                {
                    Vec::new()
                } else {
                    let mut arguments = vec![self.expression(0, 0)?];
                    while self.eat_punctuation(',') {
                        arguments.push(self.expression(0, 0)?);
                    }
                    arguments
                };
                Instruction::Invoke(name, arguments)
            } else {
                Instruction::Evaluate(target)
            }
        };
        Ok(Statement { range, kind })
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
        if !self.separator() && self.token().kind != TokenKind::EndFile {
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
                arguments.push(self.expression(0, depth + 1)?);
                if self.eat_punctuation(close) {
                    break;
                }
                self.punctuation(',')?;
            }
        }
        Ok(arguments)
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
            TokenKind::Word(_) => {
                let name = self.name()?;
                if self.eat_punctuation('(') {
                    Expression::Call(name, self.arguments(')', depth)?)
                } else {
                    Expression::Name(name)
                }
            }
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
        TokenKind::Operator("=") => (Binary::Equal, 30),
        TokenKind::Operator("<>") => (Binary::NotEqual, 30),
        TokenKind::Operator("<") => (Binary::Less, 30),
        TokenKind::Operator("<=") => (Binary::LessEqual, 30),
        TokenKind::Operator(">") => (Binary::Greater, 30),
        TokenKind::Operator(">=") => (Binary::GreaterEqual, 30),
        TokenKind::Word(name) if name.eq_ignore_ascii_case("And") => (Binary::And, 25),
        TokenKind::Word(name) if name.eq_ignore_ascii_case("Or") => (Binary::Or, 20),
        TokenKind::Word(name) if name.eq_ignore_ascii_case("Xor") => (Binary::Xor, 15),
        _ => return None,
    };
    Some(entry)
}
