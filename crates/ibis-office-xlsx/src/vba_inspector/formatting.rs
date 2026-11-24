// SPDX-License-Identifier: AGPL-3.0-only

use ibis_vba::{SourceError, Token, TokenKind, tokenize};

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
        let starts_with_label = logical
            .get(1)
            .is_some_and(|token| token.kind == TokenKind::Punctuation(':'))
            && matches!(first.kind, TokenKind::Word(_) | TokenKind::Number(_));
        let level = if first.kind == TokenKind::Punctuation('#') {
            conditional_indentation(logical, &mut stack, &mut branches)
        } else {
            let level = if starts_with_label {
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

#[cfg(test)]
mod tests {
    use super::format_source;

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
}
