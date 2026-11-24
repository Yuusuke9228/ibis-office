// SPDX-License-Identifier: AGPL-3.0-only

use std::{cell::RefCell, collections::BTreeMap, ops::Range, rc::Rc};

use gpui_kit::component::input::{CompletionProvider, DefinitionProvider, EditorState, RopeExt};
use gpui_kit::{App, AppContext as _, Context, Task, Window};
use ibis_vba::{Token, TokenKind, tokenize};
use lsp_types::{
    CompletionContext, CompletionItem, CompletionItemKind, CompletionResponse, CompletionTextEdit,
    TextEdit,
};

use super::{Module, ModuleKind};
use crate::vba_host::ControlKind;

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
enum Kind {
    Application,
    Workbook,
    Worksheets,
    Worksheet,
    Range,
    Areas,
    Form,
    Frame,
    Controls,
    TextBox,
    Toggle,
    Control,
    Dictionary,
    Err,
}

#[derive(Clone, Copy)]
struct Member {
    name: &'static str,
    result: Option<Kind>,
    detail: &'static str,
}

const fn member(name: &'static str, result: Kind) -> Member {
    method(name, result, "")
}

const fn method(name: &'static str, result: Kind, detail: &'static str) -> Member {
    Member {
        name,
        result: Some(result),
        detail,
    }
}

const fn property(name: &'static str, detail: &'static str) -> Member {
    Member {
        name,
        result: None,
        detail,
    }
}

fn members(kind: Kind) -> &'static [Member] {
    use Kind::*;
    match kind {
        Err => {
            const {
                &[
                    property("Number", "Long"),
                    property("Description", "String"),
                    property("Source", "String"),
                    property("HelpFile", "String"),
                    property("HelpContext", "Long"),
                    property("Raise", "Sub"),
                    property("Clear", "Sub"),
                ]
            }
        }
        Application => {
            const {
                &[
                    member("ActiveWorkbook", Workbook),
                    member("ActiveSheet", Worksheet),
                    member("Worksheets", Worksheets),
                    member("Intersect", Range),
                    property("EnableEvents", "Boolean"),
                ]
            }
        }
        Workbook => {
            const {
                &[
                    member("Application", Application),
                    member("ActiveSheet", Worksheet),
                    member("Worksheets", Worksheets),
                ]
            }
        }
        Worksheets => {
            const {
                &[
                    member("Item", Worksheet),
                    member("Parent", Workbook),
                    member("Application", Application),
                    property("Count", "Long"),
                ]
            }
        }
        Worksheet => {
            const {
                &[
                    member("Application", Application),
                    member("Parent", Workbook),
                    member("Cells", Range),
                    member("Range", Range),
                    member("Rows", Range),
                    member("Columns", Range),
                    property("Name", "String"),
                ]
            }
        }
        Range => {
            const {
                &[
                    member("Areas", Areas),
                    member("Cells", Range),
                    member("Rows", Range),
                    member("Columns", Range),
                    method("Offset", Range, "([RowOffset], [ColumnOffset]) As Range"),
                    method("Resize", Range, "([RowSize], [ColumnSize]) As Range"),
                    property("Value", "Variant"),
                    property("Value2", "Variant"),
                    property("Formula", "Variant"),
                    property("HasFormula", "Variant"),
                    property("NumberFormat", "Variant"),
                    property("Text", "Variant"),
                    property(
                        "Address",
                        "([RowAbsolute], [ColumnAbsolute], [ReferenceStyle], [External], [RelativeTo]) As String",
                    ),
                    property("Count", "Long"),
                    property("CountLarge", "Double"),
                    property("ClearContents", "Sub"),
                ]
            }
        }
        Areas => const { &[member("Item", Range), property("Count", "Long")] },
        Form => const { &[member("Controls", Controls), property("Caption", "String")] },
        Frame => {
            const {
                &[
                    member("Controls", Controls),
                    property("Caption", "String"),
                    property("Name", "String"),
                    property("Enabled", "Boolean"),
                    property("Visible", "Boolean"),
                ]
            }
        }
        Controls => const { &[member("Item", Control), property("Count", "Long")] },
        TextBox => {
            const {
                &[
                    property("Name", "String"),
                    property("Text", "String"),
                    property("Value", "String"),
                    property("Enabled", "Boolean"),
                    property("Visible", "Boolean"),
                ]
            }
        }
        Toggle => {
            const {
                &[
                    property("Name", "String"),
                    property("Caption", "String"),
                    property("Value", "Variant"),
                    property("Enabled", "Boolean"),
                    property("Visible", "Boolean"),
                ]
            }
        }
        Control => {
            const {
                &[
                    property("Name", "String"),
                    property("Caption", "String"),
                    property("Enabled", "Boolean"),
                    property("Visible", "Boolean"),
                ]
            }
        }
        Dictionary => {
            const {
                &[
                    property("Add", "Add(Key, Item)"),
                    property("Exists", "Exists(Key) As Boolean"),
                    property("Item", "Item(Key) As Variant"),
                    property("Remove", "Remove(Key)"),
                    property("RemoveAll", "Sub"),
                    property("Count", "Long"),
                    property("CompareMode", "Long"),
                ]
            }
        }
    }
}

fn declared_kind(name: &str) -> Option<Kind> {
    let name = name.rsplit('.').next()?.to_ascii_lowercase();
    Some(match name.as_str() {
        "application" => Kind::Application,
        "workbook" => Kind::Workbook,
        "worksheets" => Kind::Worksheets,
        "worksheet" => Kind::Worksheet,
        "range" => Kind::Range,
        "areas" => Kind::Areas,
        "userform" => Kind::Form,
        "frame" => Kind::Frame,
        "controls" => Kind::Controls,
        "textbox" => Kind::TextBox,
        "checkbox" | "togglebutton" | "optionbutton" => Kind::Toggle,
        "label" | "commandbutton" => Kind::Control,
        "dictionary" => Kind::Dictionary,
        _ => return None,
    })
}

#[derive(Clone, Default)]
struct ModuleContext {
    me: Option<Kind>,
    controls: BTreeMap<String, (String, Kind)>,
}

#[derive(Default)]
pub(crate) struct EditorCompletions(RefCell<ModuleContext>);

impl EditorCompletions {
    pub(super) fn set_module(&self, module: &Module, workbook: bool) {
        let mut context = ModuleContext {
            me: match module.kind {
                ModuleKind::Document if workbook => Some(Kind::Workbook),
                ModuleKind::Document => Some(Kind::Worksheet),
                ModuleKind::Form => Some(Kind::Form),
                _ => None,
            },
            ..Default::default()
        };
        if let Some(Ok(design)) = &module.design
            && let Ok(form) = design.instantiate(
                &module.name,
                module.form_objects.as_deref().unwrap_or_default(),
            )
        {
            for control in form.controls {
                let kind = match control.kind {
                    ControlKind::Frame => Kind::Frame,
                    ControlKind::TextBox => Kind::TextBox,
                    ControlKind::CheckBox
                    | ControlKind::OptionButton
                    | ControlKind::ToggleButton => Kind::Toggle,
                    _ => Kind::Control,
                };
                context
                    .controls
                    .insert(control.name.to_lowercase(), (control.name, kind));
            }
        }
        *self.0.borrow_mut() = context;
    }
}

fn word<'a>(token: &Token<'a>) -> Option<&'a str> {
    match token.kind {
        TokenKind::Word(name) => Some(name),
        _ => None,
    }
}

fn is_word(token: &Token<'_>, name: &str) -> bool {
    word(token).is_some_and(|word| word.eq_ignore_ascii_case(name))
}

struct Symbol {
    name: String,
    kind: Option<Kind>,
    range: Range<usize>,
}

impl Symbol {
    fn from_token(token: &Token<'_>, line_start: usize, kind: Option<Kind>) -> Option<Self> {
        Some(Self {
            name: word(token)?.into(),
            kind,
            range: line_start + token.range.start..line_start + token.range.end,
        })
    }
}

#[derive(Default)]
struct Symbols {
    globals: BTreeMap<String, Symbol>,
    procedures: BTreeMap<String, Symbol>,
    locals: BTreeMap<String, Symbol>,
}

impl Symbols {
    fn declaration(&self, name: &str) -> Option<&Symbol> {
        self.locals.get(name).or_else(|| self.globals.get(name))
    }
}

fn symbols(source: &str, cursor: usize) -> Symbols {
    let mut result = Symbols::default();
    let mut offset = 0;
    let mut procedure: Option<usize> = None;
    let mut locals = BTreeMap::new();
    for line in source.split_inclusive('\n') {
        let start = offset;
        offset += line.len();
        let Ok(tokens) = tokenize(line) else { continue };
        let tokens: Vec<_> = tokens
            .iter()
            .take_while(|token| !matches!(token.kind, TokenKind::EndLine | TokenKind::EndFile))
            .collect();
        let mut head = 0;
        while tokens.get(head).is_some_and(|token| {
            ["Public", "Private", "Friend", "Static"]
                .iter()
                .any(|name| is_word(token, name))
        }) {
            head += 1;
        }
        let declaration = tokens.get(head);
        let is_procedure = declaration.is_some_and(|token| {
            ["Sub", "Function", "Property"]
                .iter()
                .any(|name| is_word(token, name))
        });
        if is_procedure {
            let name_index = head
                + if declaration.is_some_and(|token| is_word(token, "Property")) {
                    2
                } else {
                    1
                };
            if let Some(symbol) = tokens
                .get(name_index)
                .and_then(|token| Symbol::from_token(token, start, None))
            {
                result.procedures.insert(symbol.name.to_lowercase(), symbol);
                procedure = Some(start);
                locals.clear();
            }
        }
        if tokens.first().is_some_and(|token| is_word(token, "End"))
            && tokens.get(1).is_some_and(|token| {
                ["Sub", "Function", "Property"]
                    .iter()
                    .any(|name| is_word(token, name))
            })
        {
            if procedure.is_some_and(|begin| (begin..offset).contains(&cursor)) {
                result.locals = std::mem::take(&mut locals);
            }
            procedure = None;
            continue;
        }
        let dim = declaration.is_some_and(|token| is_word(token, "Dim"));
        if head == 0 && !is_procedure && !dim {
            continue;
        }
        let target = if procedure.is_some() {
            &mut locals
        } else {
            &mut result.globals
        };
        for (index, token) in tokens.iter().enumerate().skip(1) {
            if !is_word(token, "As") {
                continue;
            }
            let qualified = tokens
                .get(index + 2)
                .is_some_and(|token| token.kind == TokenKind::Punctuation('.'));
            let kind = tokens
                .get(index + if qualified { 3 } else { 1 })
                .and_then(|token| word(token))
                .and_then(declared_kind);
            if let Some(symbol) = Symbol::from_token(tokens[index - 1], start, kind) {
                target.insert(symbol.name.to_lowercase(), symbol);
            }
        }
        if !is_procedure
            && let Some(symbol) = tokens
                .get(head + usize::from(dim))
                .and_then(|token| Symbol::from_token(token, start, None))
        {
            target.entry(symbol.name.to_lowercase()).or_insert(symbol);
        }
    }
    if procedure.is_some_and(|begin| cursor >= begin) {
        result.locals = locals;
    }
    result
}

fn receiver_chain(line: &str) -> Option<Vec<(&str, bool)>> {
    let tokens = tokenize(line).ok()?;
    let mut end = tokens.len().checked_sub(1)?;
    let mut segments = Vec::new();
    loop {
        let mut called = false;
        if end > 0 && tokens[end - 1].kind == TokenKind::Punctuation(')') {
            called = true;
            let mut depth = 1;
            end -= 1;
            while depth != 0 {
                end = end.checked_sub(1)?;
                match tokens[end].kind {
                    TokenKind::Punctuation(')') => depth += 1,
                    TokenKind::Punctuation('(') => depth -= 1,
                    _ => {}
                }
            }
        }
        end = end.checked_sub(1)?;
        segments.push((word(&tokens[end])?, called));
        if end == 0 || tokens[end - 1].kind != TokenKind::Punctuation('.') {
            segments.reverse();
            return Some(segments);
        }
        end -= 1;
    }
}

fn receiver_type(
    chain: &[(&str, bool)],
    symbols: &Symbols,
    context: &ModuleContext,
) -> Option<Kind> {
    let (head, rest) = chain.split_first()?;
    let root = head.0.to_lowercase();
    let mut kind = if let Some(symbol) = symbols.declaration(&root) {
        symbol.kind?
    } else {
        match root.as_str() {
            "me" => context.me?,
            "application" => Kind::Application,
            "activeworkbook" | "thisworkbook" => Kind::Workbook,
            "err" => Kind::Err,
            "activesheet" => Kind::Worksheet,
            "worksheets" => Kind::Worksheets,
            "range" | "cells" | "rows" | "columns" => Kind::Range,
            name => context.controls.get(name)?.1,
        }
    };
    if head.1 && kind == Kind::Worksheets {
        kind = Kind::Worksheet;
    }
    if head.1 && kind == Kind::Areas {
        kind = Kind::Range;
    }
    for (name, called) in rest {
        kind = if kind == Kind::Form
            && let Some((_, kind)) = context.controls.get(&name.to_lowercase())
        {
            *kind
        } else {
            members(kind)
                .iter()
                .find(|entry| entry.name.eq_ignore_ascii_case(name))?
                .result?
        };
        if *called && kind == Kind::Worksheets {
            kind = Kind::Worksheet;
        }
        if *called && kind == Kind::Areas {
            kind = Kind::Range;
        }
        if *called && kind == Kind::Controls {
            kind = Kind::Control;
        }
    }
    Some(kind)
}

type Candidate = (String, &'static str, CompletionItemKind);

fn candidates(
    source: &str,
    offset: usize,
    context: &ModuleContext,
) -> Option<(usize, Vec<Candidate>)> {
    let before = source.get(..offset)?;
    let line = before.rsplit(['\n', '\r']).next()?;
    // Suppress completion after comments or while typing a quoted literal.
    let tokens = tokenize(line).ok()?;
    let last = tokens
        .iter()
        .rev()
        .find(|token| token.kind != TokenKind::EndFile);
    if !line[last.map_or(0, |token| token.range.end)..]
        .trim()
        .is_empty()
    {
        return None;
    }
    let start = before
        .char_indices()
        .rev()
        .find(|(_, ch)| !ch.is_alphanumeric() && *ch != '_')
        .map_or(0, |(index, ch)| index + ch.len_utf8());
    let prefix = &before[start..].to_lowercase();
    let preceding = before[..start].trim_end();
    let mut result = BTreeMap::new();
    let mut insert = |name: &str, detail, kind| {
        let key = name.to_lowercase();
        if key.starts_with(prefix) && key != *prefix {
            result.entry(key).or_insert((name.to_owned(), detail, kind));
        }
    };

    let symbols = symbols(source, offset);
    if let Some(receiver) = preceding.strip_suffix('.') {
        let line = receiver.rsplit(['\n', '\r']).next()?.trim_end();
        let chain = receiver_chain(line)?;
        if matches!(chain.as_slice(), [(name, false)] if name.eq_ignore_ascii_case("vba")) {
            for name in [
                "CByte",
                "CSng",
                "CInt",
                "CLng",
                "CLngPtr",
                "CLngLng",
                "CBool",
                "CDbl",
                "CCur",
                "CDate",
                "DateSerial",
                "TimeSerial",
                "DateAdd",
                "DateDiff",
                "Weekday",
                "WeekdayName",
                "MonthName",
                "DatePart",
                "FormatDateTime",
                "FormatCurrency",
                "FormatNumber",
                "FormatPercent",
                "DateValue",
                "TimeValue",
                "Year",
                "Month",
                "Day",
                "Hour",
                "Minute",
                "Second",
                "IsDate",
                "IsNumeric",
                "CDec",
                "CVar",
                "CStr",
                "IIf",
                "Choose",
                "Switch",
                "IsEmpty",
                "IsNull",
                "IsMissing",
                "IsObject",
                "TypeName",
                "VarType",
                "Trim",
                "LTrim",
                "RTrim",
                "Left",
                "Right",
                "Mid",
                "Len",
                "LenB",
                "Array",
                "IsArray",
                "LBound",
                "UBound",
                "Split",
                "Filter",
                "InStr",
                "InStrRev",
                "Replace",
                "StrComp",
                "LCase",
                "UCase",
                "Join",
                "Abs",
                "Sgn",
                "Atn",
                "Cos",
                "Exp",
                "Log",
                "Sin",
                "Sqr",
                "Tan",
                "Int",
                "Fix",
                "AscW",
                "ChrW",
                "Space",
            ] {
                insert(name, "VBA", CompletionItemKind::FUNCTION);
            }
        } else {
            let kind = receiver_type(&chain, &symbols, context)?;
            for entry in members(kind) {
                insert(entry.name, entry.detail, CompletionItemKind::PROPERTY);
            }
            if kind == Kind::Form {
                for (name, _) in context.controls.values() {
                    insert(name, "UserForm", CompletionItemKind::FIELD);
                }
            }
        }
    } else {
        if prefix.is_empty() {
            return None;
        }
        for symbol in symbols.locals.values().chain(symbols.globals.values()) {
            insert(&symbol.name, "VBA", CompletionItemKind::VARIABLE);
        }
        for symbol in symbols.procedures.values() {
            insert(&symbol.name, "VBA", CompletionItemKind::FUNCTION);
        }
        for name in [
            "Dim",
            "Set",
            "Static",
            "Property",
            "Sub",
            "Function",
            "If",
            "Else",
            "End",
            "Select",
            "Case",
            "For",
            "Each",
            "Next",
            "With",
            "Do",
            "Loop",
            "Exit",
            "On Error",
            "Error",
            "Resume",
            "GoTo",
            "GoSub",
            "Debug.Print",
            "Err",
            "vbObjectError",
            "Application",
            "ThisWorkbook",
            "ActiveSheet",
            "Worksheets",
            "Range",
            "Cells",
            "Variant",
            "Boolean",
            "Byte",
            "Single",
            "Double",
            "Currency",
            "Date",
            "Integer",
            "Long",
            "LongPtr",
            "LongLong",
            "String",
            "Object",
            "Workbook",
            "Worksheet",
            "CByte",
            "CSng",
            "CInt",
            "CLng",
            "CLngPtr",
            "CLngLng",
            "CBool",
            "CDbl",
            "CCur",
            "CDate",
            "DateSerial",
            "TimeSerial",
            "DateAdd",
            "DateDiff",
            "Weekday",
            "WeekdayName",
            "MonthName",
            "DatePart",
            "FormatDateTime",
            "FormatCurrency",
            "FormatNumber",
            "FormatPercent",
            "DateValue",
            "TimeValue",
            "Year",
            "Month",
            "Day",
            "Hour",
            "Minute",
            "Second",
            "IsDate",
            "IsNumeric",
            "CDec",
            "CVar",
            "CStr",
            "Trim",
            "Left",
            "Right",
            "Mid",
            "Len",
            "LenB",
            "Array",
            "IsArray",
            "LBound",
            "UBound",
            "Split",
            "Filter",
            "InStr",
            "InStrRev",
            "Replace",
            "StrComp",
            "LCase",
            "UCase",
            "Join",
            "IIf",
            "Choose",
            "Switch",
            "IsObject",
            "TypeName",
            "Abs",
            "Sgn",
            "Atn",
            "Cos",
            "Exp",
            "Log",
            "Sin",
            "Sqr",
            "Tan",
            "Int",
            "Fix",
            "AscW",
            "ChrW",
            "Space",
            "CreateObject",
        ] {
            insert(name, "VBA", CompletionItemKind::KEYWORD);
        }
    }
    Some((start, result.into_values().take(80).collect()))
}

fn items_at(
    rope: &ropey::Rope,
    offset: usize,
    context: &ModuleContext,
) -> Option<(usize, Vec<CompletionItem>)> {
    let text = rope.to_string();
    let (start, candidates) = super::embedded_sql::complete(&text, offset)
        .map(|(start, items)| {
            (
                start,
                items
                    .into_iter()
                    .map(|(label, kind)| {
                        use super::embedded_sql::SuggestionKind;
                        let kind = match kind {
                            SuggestionKind::Keyword => CompletionItemKind::KEYWORD,
                            SuggestionKind::Function => CompletionItemKind::FUNCTION,
                            SuggestionKind::Query => CompletionItemKind::REFERENCE,
                            SuggestionKind::Column => CompletionItemKind::FIELD,
                        };
                        (label, "SQL", kind)
                    })
                    .collect(),
            )
        })
        .or_else(|| candidates(&text, offset, context))?;
    let suffix = text.get(offset..)?;
    let end = offset
        + suffix
            .find(|ch: char| ch != '_' && !ch.is_alphanumeric())
            .unwrap_or(suffix.len());
    let range = lsp_types::Range::new(rope.offset_to_position(start), rope.offset_to_position(end));
    let items = candidates
        .into_iter()
        .map(|(label, detail, kind)| CompletionItem {
            text_edit: Some(CompletionTextEdit::Edit(TextEdit {
                range,
                new_text: label.clone(),
            })),
            label,
            kind: Some(kind),
            detail: (!detail.is_empty()).then(|| detail.to_owned()),
            ..Default::default()
        })
        .collect();
    Some((start, items))
}

impl EditorCompletions {
    pub(crate) fn install(
        self: &Rc<Self>,
        editor: &mut EditorState,
        cx: &mut Context<EditorState>,
    ) {
        editor.set_highlighter_factory(
            crate::code_highlighting::factory("vba", super::highlighting::spans),
            cx,
        );
        editor.lsp_mut().completion_provider = Some(self.clone());
        editor.lsp_mut().definition_provider = Some(self.clone());
    }

    pub(crate) fn present(
        &self,
        editor: &mut EditorState,
        window: &mut Window,
        cx: &mut Context<EditorState>,
    ) {
        if let Some((start, items)) = items_at(editor.text(), editor.cursor(), &self.0.borrow()) {
            editor.focus(window, cx);
            editor.present_completion_items(start, "", items, cx);
        } else {
            editor.dismiss_completion_overlay(cx);
        }
    }
}

impl CompletionProvider for EditorCompletions {
    fn completions(
        &self,
        rope: &ropey::Rope,
        offset: usize,
        _: CompletionContext,
        _: &mut Window,
        cx: &mut App,
    ) -> Task<anyhow::Result<CompletionResponse>> {
        let context = self.0.borrow().clone();
        let rope = rope.clone();
        cx.background_spawn(async move {
            let items = items_at(&rope, offset, &context).map_or_else(Vec::new, |(_, items)| items);
            Ok(CompletionResponse::Array(items))
        })
    }

    fn is_completion_trigger(&self, _: usize, text: &str, _: &mut App) -> bool {
        text.chars().next().is_some_and(|ch| {
            (ch == '.' || ch == '_' || ch.is_alphanumeric()) && text.chars().count() == 1
        })
    }
}

fn definition(source: &str, offset: usize) -> Option<(Range<usize>, Range<usize>)> {
    let before = source.get(..offset)?;
    let line_start = before.rfind('\n').map_or(0, |start| start + 1);
    let line_end = source[offset..]
        .find('\n')
        .map_or(source.len(), |end| offset + end);
    let line = &source[line_start..line_end];
    let tokens = tokenize(line).ok()?;
    let index = tokens.iter().position(|token| {
        word(token).is_some()
            && (line_start + token.range.start..=line_start + token.range.end).contains(&offset)
    })?;
    if index > 0 && tokens[index - 1].kind == TokenKind::Punctuation('.') {
        return None;
    }
    let token = &tokens[index];
    let name = word(token)?.to_lowercase();
    let symbols = symbols(source, offset);
    let target = symbols
        .declaration(&name)
        .or_else(|| symbols.procedures.get(&name))?;
    Some((
        line_start + token.range.start..line_start + token.range.end,
        target.range.clone(),
    ))
}

impl DefinitionProvider for EditorCompletions {
    fn definitions(
        &self,
        rope: &ropey::Rope,
        offset: usize,
        _: &mut Window,
        cx: &mut App,
    ) -> Task<anyhow::Result<Vec<lsp_types::LocationLink>>> {
        let rope = rope.clone();
        cx.background_spawn(async move {
            let to_lsp = |range: Range<usize>| {
                lsp_types::Range::new(
                    rope.offset_to_position(range.start),
                    rope.offset_to_position(range.end),
                )
            };
            Ok(definition(&rope.to_string(), offset)
                .into_iter()
                .map(|(origin, target)| {
                    let target = to_lsp(target);
                    lsp_types::LocationLink {
                        origin_selection_range: Some(to_lsp(origin)),
                        target_uri: "vba://current-module"
                            .parse()
                            .expect("static VBA document URI"),
                        target_range: target,
                        target_selection_range: target,
                    }
                })
                .collect())
        })
    }
}

#[cfg(test)]
mod tests {
    use super::{CompletionTextEdit, ModuleContext, RopeExt as _, candidates, items_at};

    #[test]
    fn sql_completion_replaces_the_whole_keyword_at_the_cursor() {
        let source = "sql = \"SELECT * FROM orders WHERE\"";
        let rope = ropey::Rope::from_str(source);
        let keyword = source.find("WHERE").unwrap();
        let (start, items) = items_at(&rope, keyword + 2, &ModuleContext::default()).unwrap();
        let item = items.iter().find(|item| item.label == "WHERE").unwrap();
        let Some(CompletionTextEdit::Edit(edit)) = &item.text_edit else {
            panic!("SQL completion is missing its text edit");
        };
        assert_eq!(start, keyword);
        assert_eq!(
            edit.range,
            lsp_types::Range::new(
                rope.offset_to_position(keyword),
                rope.offset_to_position(keyword + "WHERE".len()),
            ),
        );
    }

    fn labels(source: &str) -> Vec<String> {
        candidates(source, source.len(), &ModuleContext::default())
            .map_or_else(Vec::new, |(_, results)| {
                results.into_iter().map(|(name, _, _)| name).collect()
            })
    }

    #[test]
    fn completes_members_across_indexed_excel_chains_and_unicode_locals() {
        assert_eq!(
            labels("Sub Test()\nDim 集計 As Excel.Worksheet\nDebug.Print 集計.Range(\"A1\").Val"),
            ["Value", "Value2"]
        );
        assert_eq!(
            labels("Sub Test()\nDebug.Print ThisWorkbook.Worksheets(2).Na"),
            ["Name"]
        );
        assert_eq!(labels("Sub Test()\nDebug.Print VBA.Tr"), ["Trim"]);
    }

    #[test]
    fn suppresses_other_procedure_symbols_and_literals() {
        assert!(
            labels("Sub Hidden()\nDim LocalOnly As Long\nEnd Sub\nSub Test()\nLoco").is_empty()
        );
        assert!(labels("Sub Test()\nDebug.Print \"Range.Val").is_empty());
        assert!(labels("Sub Test()\n' Range.Val").is_empty());
    }
    #[test]
    fn definition_picks_shadowing_locals_and_ignores_member_names() {
        let source = "Private total As Long
Sub Main()
Dim total As Long
Debug.Print total
End Sub
";
        let use_at = source.rfind("total").unwrap();
        let (_, target) = super::definition(source, use_at + 1).unwrap();
        assert_eq!(target.start, source.find("Dim total").unwrap() + 4);
        let source = "Private Name As String
Sub Main()
Debug.Print ActiveSheet.Name
End Sub
";
        assert!(super::definition(source, source.rfind("Name").unwrap()).is_none());
    }
}
