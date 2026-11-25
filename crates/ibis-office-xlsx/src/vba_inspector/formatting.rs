// SPDX-License-Identifier: AGPL-3.0-only

use ibis_vba::{SourceError, Token, TokenKind, tokenize};
use std::ops::Range;

#[derive(Clone, Copy, PartialEq, Eq)]
enum Block {
    Procedure,
    If,
    Select(bool),
    For,
    Do,
    While,
    With,
    Type,
    Enum,
}

struct ConditionalBranch {
    entry: Vec<Block>,
    common: Option<Vec<Block>>,
    has_else: bool,
}

impl ConditionalBranch {
    fn record(&mut self, stack: &[Block]) {
        if let Some(common) = &mut self.common {
            let length = common
                .iter()
                .zip(stack)
                .take_while(|(left, right)| left == right)
                .count();
            common.truncate(length);
        } else {
            self.common = Some(stack.to_vec());
        }
    }
}

fn word(token: Option<&Token<'_>>, expected: &str) -> bool {
    matches!(token.map(|token| &token.kind), Some(TokenKind::Word(word)) if word.eq_ignore_ascii_case(expected))
}

fn depth(stack: &[Block]) -> usize {
    stack
        .iter()
        .map(|block| if *block == Block::Select(true) { 2 } else { 1 })
        .sum()
}

fn last_matching(stack: &[Block], closing: Block) -> Option<usize> {
    stack.iter().rposition(|block| {
        *block == closing || matches!((block, closing), (Block::Select(_), Block::Select(_)))
    })
}

fn statement(tokens: &[Token<'_>], stack: &mut Vec<Block>) -> usize {
    let mut head = 0;
    while tokens.get(head).is_some_and(|token| {
        ["Public", "Private", "Friend", "Static"]
            .iter()
            .any(|modifier| word(Some(token), modifier))
    }) {
        head += 1;
    }
    let first = tokens.get(head);
    let second = tokens.get(head + 1);

    if word(first, "Case")
        && let Some(index) = last_matching(stack, Block::Select(false))
    {
        stack.truncate(index + 1);
        stack[index] = Block::Select(false);
        let indent = depth(stack);
        stack[index] = Block::Select(true);
        return indent;
    }
    if word(first, "Else") || word(first, "ElseIf") {
        return depth(stack).saturating_sub(usize::from(stack.last() == Some(&Block::If)));
    }

    let closing = if word(first, "End") {
        [
            ("Sub", Block::Procedure),
            ("Function", Block::Procedure),
            ("Property", Block::Procedure),
            ("If", Block::If),
            ("Select", Block::Select(false)),
            ("With", Block::With),
            ("Type", Block::Type),
            ("Enum", Block::Enum),
        ]
        .into_iter()
        .find_map(|(name, block)| word(second, name).then_some(block))
    } else if word(first, "Loop") {
        Some(Block::Do)
    } else if word(first, "Wend") {
        Some(Block::While)
    } else {
        None
    };
    if let Some(block) = closing {
        if let Some(index) = last_matching(stack, block) {
            stack.truncate(index);
        }
        return depth(stack);
    }
    if word(first, "Next") {
        let count = 1 + tokens
            .iter()
            .filter(|token| token.kind == TokenKind::Punctuation(','))
            .count();
        for _ in 0..count {
            let Some(index) = last_matching(stack, Block::For) else {
                break;
            };
            stack.truncate(index);
        }
        return depth(stack);
    }

    let indent = depth(stack);
    let opening = if word(first, "Sub")
        || word(first, "Function")
        || (word(first, "Property") && ["Get", "Let", "Set"].iter().any(|name| word(second, name)))
    {
        Some(Block::Procedure)
    } else if word(first, "If") && word(tokens.last(), "Then") {
        Some(Block::If)
    } else if word(first, "Select") && word(second, "Case") {
        Some(Block::Select(false))
    } else if word(first, "For") {
        Some(Block::For)
    } else if word(first, "Do") {
        Some(Block::Do)
    } else if word(first, "While") {
        Some(Block::While)
    } else if word(first, "With") {
        Some(Block::With)
    } else if word(first, "Type") {
        Some(Block::Type)
    } else if word(first, "Enum") {
        Some(Block::Enum)
    } else {
        None
    };
    if let Some(block) = opening {
        stack.push(block);
    }
    indent
}

fn conditional_indentation(
    tokens: &[Token<'_>],
    stack: &mut Vec<Block>,
    branches: &mut Vec<ConditionalBranch>,
) -> usize {
    let directive = tokens.get(1);
    if word(directive, "If") {
        branches.push(ConditionalBranch {
            entry: stack.clone(),
            common: None,
            has_else: false,
        });
    } else if word(directive, "Else") || word(directive, "ElseIf") {
        if let Some(branch) = branches.last_mut() {
            branch.record(stack);
            branch.has_else |= word(directive, "Else");
            stack.clone_from(&branch.entry);
        }
    } else if word(directive, "End")
        && word(tokens.get(2), "If")
        && let Some(mut branch) = branches.pop()
    {
        let indent = depth(&branch.entry);
        branch.record(stack);
        if !branch.has_else {
            let entry = std::mem::take(&mut branch.entry);
            branch.record(&entry);
        }
        *stack = branch.common.unwrap_or_default();
        return indent;
    }
    depth(stack)
}

/// Indent physical lines using VBA's logical statements. Existing tokens, SQL,
/// comments, blank lines, and line endings are preserved.
pub(crate) fn format_source(source: &str) -> Result<String, SourceError> {
    let tokens = tokenize(source)?;
    let lines: Vec<_> = super::physical_lines(source).collect();
    let mut indentation = vec![0; lines.len()];
    let mut stack = Vec::new();
    let mut branches = Vec::new();
    let mut next_line = 0;
    for logical in
        tokens.split(|token| matches!(token.kind, TokenKind::EndLine | TokenKind::EndFile))
    {
        let Some(first) = logical.first() else {
            continue;
        };
        let first_line = first.range.line.saturating_sub(1) as usize;
        let last_line = logical.last().unwrap().range.line.saturating_sub(1) as usize;
        for line in &mut indentation[next_line..first_line] {
            *line = depth(&stack);
        }
        let mut parts = logical.split(|token| token.kind == TokenKind::Punctuation(':'));
        let first_part = parts.next().unwrap_or_default();
        let label_tokens = ibis_vba::line_label_prefix(logical);
        let level = if first.kind == TokenKind::Punctuation('#') {
            conditional_indentation(logical, &mut stack, &mut branches)
        } else {
            let level = if label_tokens != 0 {
                statement(&first_part[label_tokens..], &mut stack);
                0
            } else {
                statement(first_part, &mut stack)
            };
            for part in parts {
                statement(part, &mut stack);
            }
            level
        };
        indentation[first_line] = level;
        for line in &mut indentation[first_line + 1..last_line + 1] {
            *line = level + 1;
        }
        next_line = last_line + 1;
    }
    for line in &mut indentation[next_line..] {
        *line = depth(&stack);
    }
    let mut result = String::with_capacity(source.len());
    for (line, level) in lines.into_iter().zip(indentation) {
        if line.trim().is_empty() {
            result.push_str(line);
        } else {
            result.push_str(&"    ".repeat(level.min(128)));
            result.push_str(line.trim_start_matches([' ', '\t']));
        }
    }
    let checked = tokenize(&result)?;
    if checked
        .iter()
        .map(|token| &token.kind)
        .ne(tokens.iter().map(|token| &token.kind))
    {
        return Err(SourceError {
            range: tokens[0].range,
            message: "Formatting would change VBA tokens".into(),
        });
    }
    Ok(result)
}

/// Format complete selected lines in the context of the original module.
pub(crate) fn format_selection(
    source: &str,
    selection: Range<usize>,
) -> Result<String, SourceError> {
    let formatted = format_source(source)?;
    if selection.is_empty() {
        return Ok(formatted);
    }
    let mut result = String::with_capacity(formatted.len());
    let mut offset = 0;
    for (old, new) in super::physical_lines(source).zip(super::physical_lines(&formatted)) {
        let end = offset + old.len();
        let line = if offset < selection.end && selection.start < end {
            new
        } else {
            old
        };
        result.push_str(line);
        offset = end;
    }
    Ok(result)
}

/// Map an editor selection through the leading whitespace changes made by `format_source`.
pub(crate) fn formatted_selection(
    source: &str,
    formatted: &str,
    selection: Range<usize>,
) -> Range<usize> {
    let map = |offset: usize| {
        let mut old_start = 0;
        let mut new_start = 0;
        for (old, new) in super::physical_lines(source).zip(super::physical_lines(formatted)) {
            if offset < old_start + old.len() {
                let column = offset - old_start;
                let old_indent = old.len() - old.trim_start_matches([' ', '\t']).len();
                let new_indent = new.len() - new.trim_start_matches([' ', '\t']).len();
                let column = if column < old_indent {
                    column.min(new_indent)
                } else {
                    new_indent + column - old_indent
                };
                return new_start + column;
            }
            old_start += old.len();
            new_start += new.len();
        }
        formatted.len()
    };
    map(selection.start)..map(selection.end)
}

#[cfg(test)]
mod tests {
    use super::{format_source, formatted_selection};

    #[test]
    fn indents_blocks_in_started_statements_after_radix_labels() {
        let source =
            "Sub Test()\n &HFF&: If True Then\nDebug.Print 1\n &17 End If\n12% Exit Sub\nEnd Sub";
        let expected = "Sub Test()\n&HFF&: If True Then\n        Debug.Print 1\n&17 End If\n12% Exit Sub\nEnd Sub";
        assert_eq!(format_source(source).unwrap(), expected);
    }

    #[test]
    fn preserves_unicode_line_breaks_and_aligns_long_numeric_labels() {
        let source = "Sub Test()\u{2028}GoTo 70000\r\n   70000 Debug.Print 42\u{2029} End Sub";
        let expected = "Sub Test()\u{2028}    GoTo 70000\r\n70000 Debug.Print 42\u{2029}End Sub";
        assert_eq!(format_source(source).unwrap(), expected);
    }

    #[test]
    fn formats_only_selected_lines_with_their_enclosing_module_indentation() {
        let source =
            "   Sub Main()\r\nIf ready Then\r\nDebug.Print \"表\"\r\n\tEnd If\r\nEnd Sub\r\n";
        let start = source.find('表').unwrap();
        let end = source.find('\t').unwrap();
        let selected = super::format_selection(source, start..end).unwrap();
        assert_eq!(
            selected,
            "   Sub Main()\r\nIf ready Then\r\n        Debug.Print \"表\"\r\n\tEnd If\r\nEnd Sub\r\n"
        );
        let moved = formatted_selection(source, &selected, start..end);
        assert_eq!(&selected[moved], "表\"\r\n");
        assert_eq!(
            super::format_selection(&selected, 0..0).unwrap(),
            format_source(source).unwrap()
        );
    }

    #[test]
    fn tracks_utf8_selections_and_caret_across_indentation_changes() {
        let source = "Sub Test()\r\n\t\t\t\t\t\tDebug.Print \"表\"\r\nExit Sub\r\nEnd Sub\r\n";
        let formatted = format_source(source).unwrap();
        let start = source.find('表').unwrap();
        let end = source.find("Exit Sub").unwrap() + 4;
        let selected = formatted_selection(source, &formatted, start..end);
        assert_eq!(
            &formatted[selected],
            &source[start..end].replace("\r\n", "\r\n    ")
        );
        let indent = source.find('\t').unwrap() + 5;
        let moved = formatted_selection(source, &formatted, indent..indent);
        assert_eq!(
            moved,
            formatted.find("Debug").unwrap()..formatted.find("Debug").unwrap()
        );
        let eof = formatted_selection(source, &formatted, source.len()..source.len());
        assert_eq!(eof, formatted.len()..formatted.len());
    }

    #[test]
    fn isolates_conditional_branches_and_keeps_their_common_blocks() {
        let source = "Sub Test()\n#If Win64 Then\nIf Native() Then\n#Else\nIf Emulated() Then\n#End If\nDebug.Print 42\nEnd If\n#If Win32 Then\nFor j = 1 To 2\nNext j\n#Else\nDebug.Print 25\n#End If\nEnd Sub\n";
        let expected = "Sub Test()\n    #If Win64 Then\n    If Native() Then\n    #Else\n    If Emulated() Then\n    #End If\n        Debug.Print 42\n    End If\n    #If Win32 Then\n    For j = 1 To 2\n    Next j\n    #Else\n    Debug.Print 25\n    #End If\nEnd Sub\n";
        let formatted = format_source(source).unwrap();
        assert_eq!(formatted, expected);
        assert_eq!(format_source(&formatted).unwrap(), formatted);
    }

    #[test]
    fn indents_for_loops_closed_by_a_single_next_list() {
        let input = "Sub Test()\nFor i = 1 To 3\nFor j = 1 To 2\nDebug.Print i, j\nNext j, i\nDebug.Print i\nEnd Sub\n";
        assert_eq!(
            format_source(input).unwrap(),
            "Sub Test()\n    For i = 1 To 3\n        For j = 1 To 2\n            Debug.Print i, j\n    Next j, i\n    Debug.Print i\nEnd Sub\n"
        );
    }

    #[test]
    fn preserves_legacy_carriage_return_line_endings() {
        let source = "Sub Main()\rDebug.Print \"hello\"\rEnd Sub\r";
        assert_eq!(
            format_source(source).unwrap(),
            "Sub Main()\r    Debug.Print \"hello\"\rEnd Sub\r"
        );
    }

    #[test]
    fn formats_blocks_and_preserves_sql_text_and_line_endings() {
        let input = "Sub Probe()\r\nSelect Case x\r\nCase 1\r\nIf ready Then\r\nsql = \"SELECT  *  FROM Sales\" & _\r\n\" WHERE id = 2\"\r\nElse\r\n' keep   spaces\r\nEnd If\r\nEnd Select\r\nEnd Sub\r\n";
        let formatted = format_source(input).unwrap();
        assert_eq!(
            formatted,
            "Sub Probe()\r\n    Select Case x\r\n        Case 1\r\n            If ready Then\r\n                sql = \"SELECT  *  FROM Sales\" & _\r\n                    \" WHERE id = 2\"\r\n            Else\r\n                ' keep   spaces\r\n            End If\r\n    End Select\r\nEnd Sub\r\n"
        );
        assert_eq!(format_source(&formatted).unwrap(), formatted);
    }

    #[test]
    fn keeps_labels_and_inline_if_separate_from_surrounding_blocks() {
        let input =
            "Sub Model()\nIf ok Then GoTo Done: Debug.Print \"Else\"\nDone: Exit Sub\nEnd Sub\n";
        let formatted = format_source(input).unwrap();
        assert!(formatted.contains("\n    If ok Then GoTo Done: Debug.Print"));
        assert!(formatted.contains("\nDone: Exit Sub\nEnd Sub"));
        assert!(format_source("Sub A()\n Debug.Print \"unfinished").is_err());
    }

    #[test]
    fn indents_blocks_after_legacy_numbered_and_named_labels() {
        let source = "Sub Test()\r\n  10 If ready Then\r\nDebug.Print 1\r\n 20 End If\r\n StartLoop: For i = 1 To 2\r\nDebug.Print i\r\n 30: Next\r\nStop: Debug.Print 2\r\nEnd Sub\r\n";
        let expected = "Sub Test()\r\n10 If ready Then\r\n        Debug.Print 1\r\n20 End If\r\nStartLoop: For i = 1 To 2\r\n        Debug.Print i\r\n30: Next\r\n    Stop: Debug.Print 2\r\nEnd Sub\r\n";
        let formatted = format_source(source).unwrap();
        assert_eq!(formatted, expected);
        assert_eq!(format_source(&formatted).unwrap(), expected);
    }
}
