// SPDX-License-Identifier: AGPL-3.0-only

use crate::regional::Regional;
use crate::value::{Fault, Value};

enum Token<'a> {
    Digit(bool),
    Decimal,
    Group,
    Percent,
    Literal(&'a str),
}

pub(crate) struct NumericPicture<'a>(Vec<Vec<Token<'a>>>);

impl<'a> NumericPicture<'a> {
    pub(crate) fn parse(mut picture: &'a str) -> Option<Self> {
        let mut sections = vec![Vec::new()];
        while let Some(ch) = picture.chars().next() {
            let (token, consumed) = match ch {
                '0' | '#' => (Token::Digit(ch == '0'), 1),
                '.' => (Token::Decimal, 1),
                ',' => (Token::Group, 1),
                '%' => (Token::Percent, 1),
                ';' if sections.len() < 4 => {
                    sections.push(Vec::new());
                    picture = &picture[1..];
                    continue;
                }
                '"' => {
                    let (literal, _) = picture[1..].split_once('"')?;
                    (Token::Literal(literal), literal.len() + 2)
                }
                '\\' => {
                    let escaped = picture.get(1..)?.chars().next()?;
                    let len = 1 + escaped.len_utf8();
                    (Token::Literal(&picture[1..len]), len)
                }
                '-' | '+' | '$' | '(' | ')' | ' ' => (Token::Literal(&picture[..1]), 1),
                _ => return None,
            };
            sections.last_mut()?.push(token);
            picture = &picture[consumed..];
        }
        sections
            .first()?
            .iter()
            .any(|token| matches!(token, Token::Digit(_)))
            .then_some(Self(sections))
    }

    pub(crate) fn format(
        &self,
        value: &Value,
        regional: &Regional,
    ) -> Result<Option<String>, Fault> {
        let number = if matches!(value, Value::Null) {
            let Some(null_section) = self.0.get(3) else {
                return Ok(None);
            };
            return literal_section(null_section).map(Some);
        } else {
            value.number()?
        };
        let selected = if number < 0. {
            1
        } else if number == 0. {
            2
        } else {
            0
        };
        let (section, dedicated) = self
            .0
            .get(selected)
            .filter(|section| !section.is_empty())
            .map_or((&self.0[0], false), |section| (section, selected != 0));
        let Some(start) = section.iter().position(numeric_token) else {
            return literal_section(section).map(Some);
        };
        let end = section
            .iter()
            .rposition(numeric_token)
            .expect("numeric token exists")
            + 1;
        let (prefix, tail) = section.split_at(start);
        let (number_tokens, suffix) = tail.split_at(end - start);
        let decimal = number_tokens
            .iter()
            .position(|token| matches!(token, Token::Decimal));
        let (whole, fraction) = decimal.map_or((number_tokens, &[][..]), |point| {
            (&number_tokens[..point], &number_tokens[point + 1..])
        });
        if !whole
            .iter()
            .all(|token| matches!(token, Token::Digit(_) | Token::Group))
            || !fraction
                .iter()
                .all(|token| matches!(token, Token::Digit(_)))
        {
            return Err((5, "Unsupported VBA numeric Format picture"));
        }
        let percent_count = prefix
            .iter()
            .chain(suffix)
            .filter(|token| matches!(token, Token::Percent))
            .count();
        if percent_count > 1 || fraction.len() > 99 {
            return Err((5, "Unsupported VBA numeric Format precision"));
        }

        let scale = whole
            .iter()
            .rev()
            .take_while(|token| matches!(token, Token::Group))
            .count();
        let grouping = whole[..whole.len() - scale]
            .iter()
            .any(|token| matches!(token, Token::Group));
        let min_whole = whole
            .iter()
            .filter(|token| matches!(token, Token::Digit(true)))
            .count();
        let min_fraction = fraction
            .iter()
            .rposition(|token| matches!(token, Token::Digit(true)))
            .map_or(0, |position| position + 1);
        let rendered = value.format_scaled_fixed(
            fraction.len() as u32,
            (if percent_count == 0 { 0 } else { 2 }) - (scale as i32 * 3),
        )?;
        let magnitude = rendered.strip_prefix('-').unwrap_or(&rendered);
        let (digits, fraction) = magnitude.split_once('.').unwrap_or((magnitude, ""));
        let digits = if digits == "0" && min_whole == 0 {
            ""
        } else {
            digits
        };
        let significant_fraction = fraction.trim_end_matches('0').len().max(min_fraction);
        let mut parts = "0".repeat(min_whole.saturating_sub(digits.len()));
        parts.push_str(digits);
        if significant_fraction != 0 {
            parts.push('.');
            parts.push_str(&fraction[..significant_fraction]);
        }
        let mut result = String::new();
        if number < 0. && !dedicated {
            result.push('-');
        }
        result.push_str(&literal_section(prefix)?);
        result.push_str(&regional.format_number(
            &parts,
            crate::regional::NumberStyle::Number,
            min_whole != 0,
            false,
            grouping,
        ));
        result.push_str(&literal_section(suffix)?);
        Ok(Some(result))
    }
}

fn numeric_token(token: &Token<'_>) -> bool {
    matches!(token, Token::Digit(_) | Token::Decimal | Token::Group)
}

fn literal_section(tokens: &[Token<'_>]) -> Result<String, Fault> {
    let mut result = String::new();
    for token in tokens {
        match token {
            Token::Literal(literal) => result.push_str(literal),
            Token::Percent => result.push('%'),
            _ => return Err((5, "Unsupported literals in VBA Format picture")),
        }
    }
    Ok(result)
}

enum TextToken<'a> {
    Character { pad: bool },
    FillFromLeft,
    Upper,
    Lower,
    Literal(&'a str),
}

pub(crate) struct TextPicture<'a>(Vec<Vec<TextToken<'a>>>);

impl<'a> TextPicture<'a> {
    pub(crate) fn parse(mut picture: &'a str) -> Option<Self> {
        let mut sections = vec![Vec::new()];
        while let Some(ch) = picture.chars().next() {
            let (token, consumed) = match ch {
                '@' | '&' => (TextToken::Character { pad: ch == '@' }, 1),
                '!' => (TextToken::FillFromLeft, 1),
                '<' => (TextToken::Lower, 1),
                '>' => (TextToken::Upper, 1),
                ';' if sections.len() == 1 => {
                    sections.push(Vec::new());
                    picture = &picture[1..];
                    continue;
                }
                '"' => {
                    let (literal, _) = picture[1..].split_once('"')?;
                    (TextToken::Literal(literal), literal.len() + 2)
                }
                '\\' => {
                    let escaped = picture.get(1..)?.chars().next()?;
                    let len = 1 + escaped.len_utf8();
                    (TextToken::Literal(&picture[1..len]), len)
                }
                '-' | '+' | '$' | '(' | ')' | ' ' => (TextToken::Literal(&picture[..1]), 1),
                _ => return None,
            };
            sections.last_mut()?.push(token);
            picture = &picture[consumed..];
        }
        sections
            .first()?
            .iter()
            .any(|token| !matches!(token, TextToken::Literal(_)))
            .then_some(Self(sections))
    }

    pub(crate) fn format(&self, value: &Value) -> Value {
        if matches!(value, Value::Null) && self.0.len() == 1 {
            return Value::Null;
        }
        let input = if matches!(value, Value::Null | Value::Empty) {
            std::borrow::Cow::Borrowed(&[][..])
        } else {
            value.utf16()
        };
        let section = if input.is_empty() {
            self.0.get(1).unwrap_or(&self.0[0])
        } else {
            &self.0[0]
        };
        let left = section
            .iter()
            .any(|token| matches!(token, TextToken::FillFromLeft));
        let case = section
            .iter()
            .rev()
            .find(|token| matches!(token, TextToken::Upper | TextToken::Lower));
        let input = match case {
            Some(TextToken::Upper) => apply_case(&input, true).into(),
            Some(TextToken::Lower) => apply_case(&input, false).into(),
            _ => input,
        };
        let placeholders = section
            .iter()
            .filter(|token| matches!(token, TextToken::Character { .. }))
            .count();
        let mut spaces = if left {
            0
        } else {
            placeholders.saturating_sub(input.len())
        };
        let mut remaining = input.iter().copied();
        let mut result = Vec::with_capacity(input.len());
        for token in section {
            match token {
                TextToken::Character { pad } => {
                    let next = if spaces == 0 {
                        remaining.next()
                    } else {
                        spaces -= 1;
                        None
                    };
                    result.extend(next.or(pad.then_some(u16::from(b' '))));
                }
                TextToken::Literal(literal) => result.extend(literal.encode_utf16()),
                TextToken::Upper | TextToken::Lower | TextToken::FillFromLeft => {}
            }
        }
        result.extend(remaining);
        Value::from_utf16(result)
    }
}

fn apply_case(units: &[u16], upper: bool) -> Vec<u16> {
    let mut result = Vec::with_capacity(units.len());
    for decoded in char::decode_utf16(units.iter().copied()) {
        match decoded {
            Ok(ch) if upper => {
                for c in ch.to_uppercase() {
                    result.extend_from_slice(c.encode_utf16(&mut [0; 2]));
                }
            }
            Ok(ch) => {
                for c in ch.to_lowercase() {
                    result.extend_from_slice(c.encode_utf16(&mut [0; 2]));
                }
            }
            Err(error) => result.push(error.unpaired_surrogate()),
        }
    }
    result
}
