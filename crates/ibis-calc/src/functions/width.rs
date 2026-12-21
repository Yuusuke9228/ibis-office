// SPDX-License-Identifier: AGPL-3.0-only

use std::borrow::Cow;

use icu_normalizer::ComposingNormalizer;

use super::Pat;

pub(super) fn is_width_variant(character: char) -> bool {
    matches!(character, '\u{3000}' | '\u{ff01}'..='\u{ffee}')
}

pub(super) fn normalize(text: &str) -> Cow<'_, str> {
    let Some(first) = text.find(is_width_variant) else {
        return Cow::Borrowed(text);
    };
    // Compatibility normalization applies only to runs of width variants. In
    // particular, ligatures and circled numbers elsewhere remain literal.
    let normalizer = ComposingNormalizer::new_nfkc();
    let mut result = String::with_capacity(text.len());
    result.push_str(&text[..first]);
    let mut start = first;
    for (offset, character) in text[first..].char_indices() {
        if !is_width_variant(character) {
            let end = first + offset;
            if start < end {
                result.push_str(&normalizer.normalize(&text[start..end]));
            }
            result.push(character);
            start = end + character.len_utf8();
        }
    }
    result.push_str(&normalizer.normalize(&text[start..]));
    Cow::Owned(result)
}

pub(super) fn normalize_literals(pattern: &[Pat<u16>]) -> Vec<Pat<u16>> {
    let mut output = Vec::with_capacity(pattern.len());
    for run in pattern.split_inclusive(|token| !matches!(token, Pat::Unit(_))) {
        let literal = run
            .iter()
            .map_while(|token| match token {
                Pat::Unit(unit) => Some(*unit),
                _ => None,
            })
            .collect::<Vec<_>>();
        let text = String::from_utf16_lossy(&literal);
        output.extend(normalize(&text).encode_utf16().map(Pat::Unit));
        output.extend(run.get(literal.len()).copied());
    }
    output
}
