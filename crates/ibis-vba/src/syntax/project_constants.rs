// SPDX-License-Identifier: AGPL-3.0-only

use super::{Token, TokenKind, Value, parser_with_bindings};
use crate::tokenize;
use std::{collections::BTreeMap, rc::Rc};

/// A standard module that can export compile-time constants to its project.
pub struct ConstantModule<'a> {
    pub name: &'a str,
    pub source: &'a str,
    pub compiler_constants: &'a [(String, i16)],
}

#[derive(Clone, Default)]
pub struct ProjectConstants(pub(super) Rc<BTreeMap<String, Value>>);

impl ProjectConstants {
    /// Resolve public declarations in dependency order. Failed declarations stay
    /// unresolved and are diagnosed when their owning module is compiled.
    pub fn from_modules(modules: &[ConstantModule<'_>], public_enums: &[String]) -> Self {
        let mut counts = BTreeMap::new();
        let mut pending = Vec::new();
        for module in modules {
            if !module
                .source
                .as_bytes()
                .windows(5)
                .any(|word| word.eq_ignore_ascii_case(b"const"))
            {
                continue;
            }
            let Ok(tokens) = tokenize(module.source).and_then(|tokens| {
                crate::conditional::preprocess(tokens, module.compiler_constants)
            }) else {
                continue;
            };
            let names = public_headers(&tokens);
            if names.is_empty() {
                continue;
            }
            for name in names {
                *counts.entry(name).or_insert(0usize) += 1;
            }
            pending.push((module.name.to_lowercase(), tokens));
        }
        let mut bindings = Self::default();
        while !pending.is_empty() {
            let before = pending.len();
            let mut exports = Vec::new();
            pending.retain(|(name, tokens)| {
                let Ok(module) =
                    parser_with_bindings(tokens.clone(), public_enums, &bindings).module(true)
                else {
                    return true;
                };
                exports.extend(module.code.declarations.iter().filter_map(|declaration| {
                    let value = declaration
                        .constant
                        .as_ref()
                        .filter(|_| declaration.public)?;
                    Some((name.clone(), declaration.name.clone(), value.clone()))
                }));
                false
            });
            if pending.len() == before {
                break;
            }
            let values = Rc::make_mut(&mut bindings.0);
            for (module, name, value) in exports {
                values.insert(format!("{module}.{name}"), value.clone());
                if counts.get(&name) == Some(&1) {
                    values.insert(name, value);
                }
            }
        }
        bindings
    }
}

fn public_headers(tokens: &[Token<'_>]) -> Vec<String> {
    let mut names = Vec::new();
    for statement in tokens.split(|token| {
        matches!(
            token.kind,
            TokenKind::EndLine | TokenKind::Punctuation(':') | TokenKind::EndFile
        )
    }) {
        let mut words = statement.iter().map(|token| &token.kind);
        let Some(TokenKind::Word(keyword)) = words.next() else {
            continue;
        };
        let public =
            keyword.eq_ignore_ascii_case("public") || keyword.eq_ignore_ascii_case("global");
        let scoped = public || keyword.eq_ignore_ascii_case("private");
        let mut keyword = *keyword;
        if scoped {
            let Some(TokenKind::Word(next)) = words.next() else {
                continue;
            };
            keyword = next;
        }
        if keyword.eq_ignore_ascii_case("static") {
            let Some(TokenKind::Word(next)) = words.next() else {
                continue;
            };
            keyword = next;
        }
        if ["sub", "function", "property"]
            .iter()
            .any(|word| keyword.eq_ignore_ascii_case(word))
        {
            break;
        }
        if !public || !keyword.eq_ignore_ascii_case("const") {
            continue;
        }
        let mut expect_name = true;
        let mut depth = 0u32;
        for token in words {
            match token {
                TokenKind::Word(name) if expect_name => {
                    names.push(name.to_lowercase());
                    expect_name = false;
                }
                TokenKind::Punctuation('(') => depth += 1,
                TokenKind::Punctuation(')') => depth = depth.saturating_sub(1),
                TokenKind::Punctuation(',') if depth == 0 => expect_name = true,
                _ => {}
            }
        }
    }
    names
}
