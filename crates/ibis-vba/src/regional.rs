// SPDX-License-Identifier: AGPL-3.0-only

use std::borrow::Cow;

use chrono::{NaiveDate, NaiveTime};
use icu_locale_core::Locale;

use crate::value::{Fault, MISMATCH};

#[derive(Clone, Copy, Default)]
pub(crate) enum DateOrder {
    #[default]
    MonthDayYear,
    DayMonthYear,
    YearMonthDay,
}

pub(crate) struct Regional {
    pub(crate) date_order: DateOrder,
    decimal: char,
    group: char,
    currency_symbols: &'static [char],
}

#[derive(Clone, Copy)]
pub(crate) enum NumberStyle {
    Number,
    Currency,
    Percent,
}

impl Regional {
    pub(crate) fn format_date(&self, date: NaiveDate, long: bool) -> String {
        let pattern = match (self.date_order, self.decimal, long) {
            (DateOrder::YearMonthDay, _, true) => "%Y年%-m月%-d日",
            (DateOrder::YearMonthDay, _, false) => "%Y/%m/%d",
            (DateOrder::DayMonthYear, ',', _) => "%d.%m.%Y",
            (DateOrder::DayMonthYear, _, true) => "%A, %-d %B %Y",
            (DateOrder::DayMonthYear, _, false) => "%d/%m/%Y",
            (DateOrder::MonthDayYear, _, true) => "%A, %B %-d, %Y",
            (DateOrder::MonthDayYear, _, false) => "%-m/%-d/%Y",
        };
        date.format(pattern).to_string()
    }

    pub(crate) fn format_time(&self, time: NaiveTime, long: bool) -> String {
        let pattern = match (self.date_order, long) {
            (_, false) => "%H:%M",
            (DateOrder::MonthDayYear, true) => "%-I:%M:%S %p",
            _ => "%H:%M:%S",
        };
        time.format(pattern).to_string()
    }

    pub(crate) fn currency_digits(&self) -> u32 {
        if matches!(self.date_order, DateOrder::YearMonthDay) {
            0
        } else {
            2
        }
    }

    pub(crate) fn format_number(
        &self,
        rendered: &str,
        style: NumberStyle,
        leading: bool,
        parentheses: bool,
        grouping: bool,
    ) -> String {
        let (negative, magnitude) = rendered
            .strip_prefix('-')
            .map_or((false, rendered), |text| (true, text));
        let (whole, fraction) = magnitude.split_once('.').unwrap_or((magnitude, ""));
        let symbol = if matches!(style, NumberStyle::Currency) {
            self.currency_symbols.first().copied()
        } else {
            None
        };
        let suffix = self.decimal == ',';
        let mut output = String::with_capacity(rendered.len() + 8);
        if negative {
            output.push(if parentheses { '(' } else { '-' });
        }
        if let Some(symbol) = symbol.filter(|_| !suffix) {
            output.push(symbol);
        }
        if whole != "0" || leading || fraction.is_empty() {
            for (index, ch) in whole.char_indices() {
                if grouping && index > 0 && (whole.len() - index).is_multiple_of(3) {
                    output.push(self.group);
                }
                output.push(ch);
            }
        }
        if !fraction.is_empty() {
            output.push(self.decimal);
            output.push_str(fraction);
        }
        if let Some(symbol) = symbol.filter(|_| suffix) {
            output.push(' ');
            output.push(symbol);
        }
        if matches!(style, NumberStyle::Percent) {
            output.push('%');
        }
        if negative && parentheses {
            output.push(')');
        }
        output
    }

    pub(crate) fn week_defaults(&self) -> (u32, u32) {
        match self.date_order {
            DateOrder::DayMonthYear => (1, 4),
            _ => (0, 1),
        }
    }

    pub(crate) fn from_locale(locale: Option<&Locale>) -> Self {
        let language = locale.map(|locale| locale.id.language.as_str());
        let region = locale
            .and_then(|locale| locale.id.region.as_ref())
            .map(|r| r.as_str());
        match (language, region) {
            (Some("ja"), _) => Self {
                date_order: DateOrder::YearMonthDay,
                decimal: '.',
                group: ',',
                currency_symbols: &['¥', '￥'],
            },
            (Some("en"), Some("GB")) => Self {
                date_order: DateOrder::DayMonthYear,
                decimal: '.',
                group: ',',
                currency_symbols: &['£'],
            },
            (Some("de"), Some("DE") | None) => Self {
                date_order: DateOrder::DayMonthYear,
                decimal: ',',
                group: '.',
                currency_symbols: &['€'],
            },
            _ => Self {
                date_order: DateOrder::MonthDayYear,
                decimal: '.',
                group: ',',
                currency_symbols: &['$'],
            },
        }
    }

    pub(crate) fn normalize_number<'a>(
        &self,
        text: &'a str,
        currency: bool,
    ) -> Result<Cow<'a, str>, Fault> {
        let mut number = text.trim();
        let (negative_parentheses, unwrapped) = if currency {
            number
                .strip_prefix('(')
                .and_then(|tail| tail.strip_suffix(')'))
                .map_or((false, number), |body| (true, body.trim()))
        } else {
            (false, number)
        };
        number = unwrapped;
        if negative_parentheses && number.starts_with(['-', '+']) {
            return Err(MISMATCH);
        }
        let sign = if let Some(rest) = number.strip_prefix('-') {
            number = rest.trim_start();
            "-"
        } else if let Some(rest) = number.strip_prefix('+') {
            number = rest.trim_start();
            "+"
        } else if negative_parentheses {
            "-"
        } else {
            ""
        };
        if currency {
            number = number
                .strip_prefix(self.currency_symbols)
                .or_else(|| number.strip_suffix(self.currency_symbols))
                .unwrap_or(number)
                .trim();
        }
        let (whole, fraction) = number.split_once(self.decimal).unwrap_or((number, ""));
        let has_group = whole.contains(self.group);
        if fraction.contains(self.group) {
            return Err(MISMATCH);
        }
        if has_group {
            let mut groups = whole.split(self.group);
            let first = groups.next().unwrap_or_default();
            if first.is_empty()
                || first.len() > 3
                || !first.bytes().all(|byte| byte.is_ascii_digit())
                || !groups.all(|group| {
                    group.len() == 3 && group.bytes().all(|byte| byte.is_ascii_digit())
                })
            {
                return Err(MISMATCH);
            }
        }
        if !has_group && self.decimal == '.' && number == text.trim() && sign.is_empty() {
            return Ok(Cow::Borrowed(number));
        }
        let mut canonical = String::with_capacity(text.len() + 1);
        canonical.push_str(sign);
        canonical.extend(
            number
                .chars()
                .filter(|ch| *ch != self.group)
                .map(|ch| if ch == self.decimal { '.' } else { ch }),
        );
        Ok(Cow::Owned(canonical))
    }
}
