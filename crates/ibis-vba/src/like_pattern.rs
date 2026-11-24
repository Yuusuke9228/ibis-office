// SPDX-License-Identifier: AGPL-3.0-only

use std::{iter::Peekable, ops::RangeInclusive, str::Chars};

use crate::{
    collation::{TextCollator, compare_chars},
    value::Fault,
};

const INVALID: Fault = (93, "Invalid pattern string");
const LIMIT: Fault = (28, "VBA Like comparison limit exceeded");
const MAX_COMPARISONS: usize = 4_000_000;

enum Element {
    Literal(char),
    Single,
    Digit,
    Any,
    Empty,
    Set(bool, Vec<RangeInclusive<char>>),
}

impl Element {
    fn next(
        pattern: &mut Peekable<Chars<'_>>,
        text: Option<&TextCollator>,
    ) -> Result<Option<Self>, Fault> {
        Ok(Some(match pattern.next() {
            None => return Ok(None),
            Some('*') => Self::Any,
            Some('?') => Self::Single,
            Some('#') => Self::Digit,
            Some('[') => Self::set(pattern, text)?,
            Some(ch) => Self::Literal(ch),
        }))
    }

    fn set(pattern: &mut Peekable<Chars<'_>>, text: Option<&TextCollator>) -> Result<Self, Fault> {
        if pattern.next_if_eq(&']').is_some() {
            return Ok(Self::Empty);
        }
        let negated = pattern.next_if_eq(&'!').is_some();
        let mut ranges = Vec::new();
        if pattern.next_if_eq(&'-').is_some() {
            ranges.push('-'..='-');
        }
        while let Some(first) = pattern.next() {
            match first {
                ']' => return Ok(Self::Set(negated, ranges)),
                '-' if pattern.peek() == Some(&']') => ranges.push('-'..='-'),
                '-' => return Err(INVALID),
                first => {
                    let last = if pattern.next_if_eq(&'-').is_some() {
                        if pattern.peek() == Some(&']') {
                            ranges.push('-'..='-');
                            first
                        } else {
                            pattern
                                .next()
                                .filter(|last| {
                                    *last != '-' && !compare_chars(*last, first, text).is_lt()
                                })
                                .ok_or(INVALID)?
                        }
                    } else {
                        first
                    };
                    ranges.push(first..=last);
                }
            }
        }
        Err(INVALID)
    }

    fn matches(
        &self,
        ch: char,
        budget: &mut usize,
        text: Option<&TextCollator>,
    ) -> Result<bool, Fault> {
        let cost = match self {
            Self::Set(_, ranges) => 1 + ranges.len(),
            _ => 1,
        };
        *budget = budget.checked_sub(cost).ok_or(LIMIT)?;
        Ok(match self {
            Self::Literal(expected) => compare_chars(*expected, ch, text).is_eq(),
            Self::Single => true,
            Self::Digit => ch.is_ascii_digit(),
            Self::Set(negated, ranges) => {
                ranges.iter().any(|range| {
                    !compare_chars(ch, *range.start(), text).is_lt()
                        && !compare_chars(ch, *range.end(), text).is_gt()
                }) != *negated
            }
            Self::Any | Self::Empty => unreachable!(),
        })
    }
}

pub(crate) fn matches(
    source: &str,
    pattern: &str,
    text: Option<&TextCollator>,
) -> Result<bool, Fault> {
    let mut source = source.chars();
    let mut pattern = pattern.chars().peekable();
    let mut budget = MAX_COMPARISONS;
    while let Some(element) = Element::next(&mut pattern, text)? {
        match element {
            Element::Empty => {}
            Element::Any => {
                // VBA validates the suffix as soon as it reaches the first *.
                let mut suffix = vec![Element::Any];
                while let Some(element) = Element::next(&mut pattern, text)? {
                    if !matches!(element, Element::Empty) {
                        suffix.push(element);
                    }
                }
                return match_suffix(&source.collect::<Vec<_>>(), &suffix, &mut budget, text);
            }
            element => {
                let Some(ch) = source.next() else {
                    return Ok(false);
                };
                if !element.matches(ch, &mut budget, text)? {
                    return Ok(false);
                }
            }
        }
    }
    Ok(source.next().is_none())
}

fn match_suffix(
    source: &[char],
    pattern: &[Element],
    budget: &mut usize,
    text: Option<&TextCollator>,
) -> Result<bool, Fault> {
    let mut cursor = 0;
    let mut index = 0;
    let mut retry = (0, 0);
    loop {
        match pattern.get(index) {
            Some(Element::Any) => retry = (cursor, index + 1),
            Some(element)
                if cursor < source.len() && element.matches(source[cursor], budget, text)? =>
            {
                cursor += 1;
            }
            None if cursor == source.len() => return Ok(true),
            _ if retry.0 == source.len() => return Ok(false),
            _ => {
                retry.0 += 1;
                cursor = retry.0;
                index = retry.1;
                continue;
            }
        }
        index += 1;
    }
}
