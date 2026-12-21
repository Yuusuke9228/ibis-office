// SPDX-License-Identifier: AGPL-3.0-only
// Additional terms under AGPL-3.0 section 7(b): see NOTICE.

use super::{App, EditorState, Entity, Keystroke, Window};
use std::ops::Range;

pub(crate) fn shortcut(key: &Keystroke) -> bool {
    let m = key.modifiers;
    (key.key == "/" || key.key == "slash") && (m.control ^ m.platform) && !m.alt && !m.shift
}

fn toggle(text: &str, range: Range<usize>) -> Option<(String, Range<usize>)> {
    text.get(range.clone())?;
    let breaks = ['\n', '\r', '\u{2028}', '\u{2029}'];
    let mut start = 0;
    let mut lines = Vec::new();
    for line in text.split_inclusive(breaks) {
        if start >= range.end && !range.is_empty() || start > range.end {
            break;
        }
        let end = start + line.len();
        if range.start < end {
            let body = line.trim_end_matches(breaks);
            let code = body.trim_start_matches([' ', '\t']);
            if !code.is_empty() {
                lines.push((start + body.len() - code.len(), code.starts_with('\'')));
            }
        }
        start = end;
    }
    if lines.is_empty() {
        return None;
    }
    let remove = lines.iter().all(|(_, commented)| *commented);
    let mut selection = range.clone();
    let mut result = String::with_capacity(text.len());
    let mut from = 0;
    for (at, _) in lines {
        result.push_str(&text[from..at]);
        let delta = if remove {
            from = at + 1;
            -1
        } else {
            from = at;
            result.push('\'');
            1
        };
        if at < range.start || (!remove && range.is_empty() && at == range.start) {
            selection.start = selection.start.saturating_add_signed(delta);
        }
        if at < range.end || (!remove && range.is_empty() && at == range.end) {
            selection.end = selection.end.saturating_add_signed(delta);
        }
    }
    result.push_str(&text[from..]);
    Some((result, selection))
}

pub(crate) fn apply(code: &Entity<EditorState>, window: &mut Window, cx: &mut App) {
    code.update(cx, |editor, cx| {
        if editor.is_editable()
            && let Some((after, selected)) = toggle(&editor.value(), editor.selected_range())
        {
            editor.replace_all(after, window, cx);
            editor.set_selected_range(selected, cx);
            editor.focus(window, cx);
        }
    });
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn vba_comment_preserves_mixed_lines_and_excludes_end_at_column_one() {
        let source = "  日本語 = 1\r\n\t'既存\r\n\r\nEnd Sub";
        let end = source.find("End").unwrap();
        let (changed, selection) = toggle(source, 0..end).unwrap();
        assert_eq!(changed, "  '日本語 = 1\r\n\t''既存\r\n\r\nEnd Sub");
        assert_eq!(toggle(&changed, selection), Some((source.into(), 0..end)));
    }

    #[test]
    fn vba_comment_keeps_caret_and_skips_blank_lines() {
        assert_eq!(toggle("x", 0..0), Some(("'x".into(), 1..1)));
        assert_eq!(toggle("'x", 1..1), Some(("x".into(), 0..0)));
        assert_eq!(toggle("  \n", 1..1), None);
        assert_eq!(toggle("売", 1..1), None);
    }
}
