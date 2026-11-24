// SPDX-License-Identifier: AGPL-3.0-only

use std::borrow::Cow;

use chrono::{Datelike, NaiveDate, NaiveTime};
use icu_locale_core::Locale;

use crate::syntax::{Binary, Type};
use crate::value::{Fault, MISMATCH, OVERFLOW, Value};

#[derive(Clone, Copy, Default)]
pub(crate) enum DateOrder {
    #[default]
    MonthDayYear,
    DayMonthYear,
    YearMonthDay,
}

#[derive(Clone, Copy, PartialEq, Eq)]
enum Language {
    English,
    French,
    German,
    Japanese,
    PortugueseBrazil,
}

pub(crate) struct Regional {
    language: Language,
    pub(crate) date_order: DateOrder,
    decimal: char,
    group: char,
    currency_symbols: &'static [&'static str],
    pub(crate) hijri: bool,
}

#[derive(Clone, Copy)]
pub(crate) enum NumberStyle {
    Number,
    Currency,
    Percent,
}

impl Regional {
    pub(crate) fn prepare_conversion(&self, value: Value, kind: &Type) -> Result<Value, Fault> {
        if let (Value::Date(serial), Type::String | Type::FixedString(_)) = (&value, kind) {
            return crate::date::format_datetime(*serial, 0, self).map(Value::Text);
        }
        if matches!(kind, Type::String | Type::FixedString(_)) && value.worksheet_number().is_some()
        {
            let text = self.format_number(&value.text(), NumberStyle::Number, true, false, false);
            return Ok(Value::Text(text));
        }
        let Value::Text(text) = value else {
            return Ok(value);
        };
        match kind {
            Type::Date => match crate::date::parse_localized(&text, self) {
                Ok(serial) => Ok(Value::Date(serial)),
                Err(MISMATCH) => {
                    // A normalized serial is numeric and must stay out of date parsing.
                    Value::Text(self.normalize_number(&text, false)?.into_owned())
                        .convert(&Type::Double)
                }
                Err(fault) => Err(fault),
            },
            Type::Byte
            | Type::Integer
            | Type::Long
            | Type::LongLong
            | Type::Single
            | Type::Double
            | Type::Currency
            | Type::Boolean => Ok(Value::Text(
                self.normalize_number(&text, *kind == Type::Currency)?
                    .into_owned(),
            )),
            _ => Ok(Value::Text(text)),
        }
    }

    pub(crate) fn prepare_binary(
        &self,
        operator: Binary,
        left: Value,
        right: Value,
    ) -> Result<(Value, Value), Fault> {
        if matches!(
            operator,
            Binary::Equal
                | Binary::NotEqual
                | Binary::Less
                | Binary::LessEqual
                | Binary::Greater
                | Binary::GreaterEqual
        ) {
            return match (&left, &right) {
                (Value::Date(_), Value::Text(_)) => {
                    Ok((left, self.prepare_conversion(right, &Type::Date)?))
                }
                (Value::Text(_), Value::Date(_)) => {
                    Ok((self.prepare_conversion(left, &Type::Date)?, right))
                }
                _ => Ok((left, right)),
            };
        }
        if !matches!(
            operator,
            Binary::Add
                | Binary::Subtract
                | Binary::Multiply
                | Binary::Divide
                | Binary::IntegerDivide
                | Binary::Mod
                | Binary::Power
        ) || (matches!(operator, Binary::Add) && left.is_string() && right.is_string())
            || matches!(left, Value::Null)
            || matches!(right, Value::Null)
        {
            return Ok((left, right));
        }
        Ok((
            self.prepare_conversion(left, &Type::Double)?,
            self.prepare_conversion(right, &Type::Double)?,
        ))
    }

    pub(crate) fn format_date(&self, date: NaiveDate, long: bool) -> Result<String, Fault> {
        if self.hijri {
            let (year, month, day) = crate::hijri::parts(date).ok_or(OVERFLOW)?;
            return Ok(if long {
                format!("{day} {} {year}", self.month_name(month, false))
            } else {
                match self.date_order {
                    DateOrder::MonthDayYear => format!("{month}/{day}/{year}"),
                    DateOrder::DayMonthYear => format!("{day:02}/{month:02}/{year}"),
                    DateOrder::YearMonthDay => format!("{year}/{month:02}/{day:02}"),
                }
            });
        }
        let pattern = match (self.language, self.date_order, long) {
            (Language::Japanese, _, true) => "%Y年%-m月%-d日",
            (Language::Japanese, _, false) => "%Y/%m/%d",
            (Language::German, _, true) => {
                let weekday = self.weekday_name(date.weekday().num_days_from_sunday(), false);
                let month = self.month_name(date.month(), false);
                return Ok(format!(
                    "{weekday}, {}. {month} {}",
                    date.day(),
                    date.year()
                ));
            }
            (Language::German, _, false) => "%d.%m.%Y",
            (Language::French, _, true) => {
                let weekday = self.weekday_name(date.weekday().num_days_from_sunday(), false);
                let month = self.month_name(date.month(), false);
                return Ok(format!("{weekday} {} {month} {}", date.day(), date.year()));
            }
            (Language::PortugueseBrazil, _, true) => {
                let weekday = self.weekday_name(date.weekday().num_days_from_sunday(), false);
                let month = self.month_name(date.month(), false);
                return Ok(format!(
                    "{weekday}, {} de {month} de {}",
                    date.day(),
                    date.year()
                ));
            }
            (_, DateOrder::DayMonthYear, true) => "%A, %-d %B %Y",
            (_, DateOrder::DayMonthYear, false) => "%d/%m/%Y",
            (_, _, true) => "%A, %B %-d, %Y",
            (_, _, false) => "%-m/%-d/%Y",
        };
        Ok(date.format(pattern).to_string())
    }

    // The caller validates Gregorian month numbers and Sunday-based indexes.
    pub(crate) fn month_name(&self, month: u32, abbreviated: bool) -> String {
        if self.hijri {
            return crate::hijri::MONTHS[(month - 1) as usize].into();
        }
        const GERMAN: [&str; 12] = [
            "Januar",
            "Februar",
            "März",
            "April",
            "Mai",
            "Juni",
            "Juli",
            "August",
            "September",
            "Oktober",
            "November",
            "Dezember",
        ];
        const GERMAN_SHORT: [&str; 12] = [
            "Jan", "Feb", "Mär", "Apr", "Mai", "Jun", "Jul", "Aug", "Sep", "Okt", "Nov", "Dez",
        ];
        const FRENCH: [&str; 12] = [
            "janvier",
            "février",
            "mars",
            "avril",
            "mai",
            "juin",
            "juillet",
            "août",
            "septembre",
            "octobre",
            "novembre",
            "décembre",
        ];
        const FRENCH_SHORT: [&str; 12] = [
            "janv.", "févr.", "mars", "avr.", "mai", "juin", "juil.", "août", "sept.", "oct.",
            "nov.", "déc.",
        ];
        const BRAZILIAN_PORTUGUESE: [&str; 12] = [
            "janeiro",
            "fevereiro",
            "março",
            "abril",
            "maio",
            "junho",
            "julho",
            "agosto",
            "setembro",
            "outubro",
            "novembro",
            "dezembro",
        ];
        const BRAZILIAN_PORTUGUESE_SHORT: [&str; 12] = [
            "jan.", "fev.", "mar.", "abr.", "mai.", "jun.", "jul.", "ago.", "set.", "out.", "nov.",
            "dez.",
        ];
        let index = (month - 1) as usize;
        match (self.language, abbreviated) {
            (Language::Japanese, _) => format!("{month}月"),
            (Language::German, true) => GERMAN_SHORT[index].into(),
            (Language::German, false) => GERMAN[index].into(),
            (Language::French, true) => FRENCH_SHORT[index].into(),
            (Language::French, false) => FRENCH[index].into(),
            (Language::PortugueseBrazil, true) => BRAZILIAN_PORTUGUESE_SHORT[index].into(),
            (Language::PortugueseBrazil, false) => BRAZILIAN_PORTUGUESE[index].into(),
            _ => NaiveDate::from_ymd_opt(2000, month, 1)
                .expect("validated Gregorian month")
                .format(if abbreviated { "%b" } else { "%B" })
                .to_string(),
        }
    }

    pub(crate) fn localized_month(&self, text: &str) -> Option<i32> {
        if !self.hijri
            && !matches!(
                self.language,
                Language::French | Language::German | Language::PortugueseBrazil
            )
        {
            return None;
        }
        let text = text.trim_end_matches('.').to_lowercase();
        (1..=12)
            .find(|&month| {
                [false, true].into_iter().any(|abbreviated| {
                    self.month_name(month, abbreviated)
                        .trim_end_matches('.')
                        .to_lowercase()
                        == text
                })
            })
            .map(|month| month as i32)
    }

    pub(crate) fn weekday_name(&self, weekday: u32, abbreviated: bool) -> String {
        const JAPANESE: [&str; 7] = ["日", "月", "火", "水", "木", "金", "土"];
        const GERMAN: [&str; 7] = [
            "Sonntag",
            "Montag",
            "Dienstag",
            "Mittwoch",
            "Donnerstag",
            "Freitag",
            "Samstag",
        ];
        const GERMAN_SHORT: [&str; 7] = ["So", "Mo", "Di", "Mi", "Do", "Fr", "Sa"];
        const FRENCH: [&str; 7] = [
            "dimanche", "lundi", "mardi", "mercredi", "jeudi", "vendredi", "samedi",
        ];
        const FRENCH_SHORT: [&str; 7] = ["dim.", "lun.", "mar.", "mer.", "jeu.", "ven.", "sam."];
        const BRAZILIAN_PORTUGUESE: [&str; 7] = [
            "domingo",
            "segunda-feira",
            "terça-feira",
            "quarta-feira",
            "quinta-feira",
            "sexta-feira",
            "sábado",
        ];
        const BRAZILIAN_PORTUGUESE_SHORT: [&str; 7] =
            ["dom.", "seg.", "ter.", "qua.", "qui.", "sex.", "sáb."];
        let index = weekday as usize;
        match (self.language, abbreviated) {
            (Language::Japanese, true) => JAPANESE[index].into(),
            (Language::Japanese, false) => format!("{}曜日", JAPANESE[index]),
            (Language::German, true) => GERMAN_SHORT[index].into(),
            (Language::German, false) => GERMAN[index].into(),
            (Language::French, true) => FRENCH_SHORT[index].into(),
            (Language::French, false) => FRENCH[index].into(),
            (Language::PortugueseBrazil, true) => BRAZILIAN_PORTUGUESE_SHORT[index].into(),
            (Language::PortugueseBrazil, false) => BRAZILIAN_PORTUGUESE[index].into(),
            _ => NaiveDate::from_ymd_opt(2024, 1, 7 + weekday)
                .expect("validated Gregorian weekday")
                .format(if abbreviated { "%a" } else { "%A" })
                .to_string(),
        }
    }

    pub(crate) fn format_time(&self, time: NaiveTime, long: bool) -> String {
        let pattern = match (self.date_order, long) {
            (_, false) => "%H:%M",
            (DateOrder::MonthDayYear, true) => "%-I:%M:%S %p",
            _ => "%H:%M:%S",
        };
        time.format(pattern).to_string()
    }

    pub(crate) fn dot_separated_dates(&self) -> bool {
        self.language == Language::German
    }

    pub(crate) fn date_connective(&self, text: &str) -> bool {
        self.language == Language::PortugueseBrazil && text.eq_ignore_ascii_case("de")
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
        let suffix = self.decimal == ',' && self.language != Language::PortugueseBrazil;
        let mut output = String::with_capacity(rendered.len() + 8);
        if negative {
            output.push(if parentheses { '(' } else { '-' });
        }
        if let Some(symbol) = symbol.filter(|_| !suffix) {
            output.push_str(symbol);
            if self.language == Language::PortugueseBrazil {
                output.push('\u{a0}');
            }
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
            output.push(if self.language == Language::French {
                '\u{a0}'
            } else {
                ' '
            });
            output.push_str(symbol);
        }
        if matches!(style, NumberStyle::Percent) {
            if self.language == Language::French {
                output.push('\u{a0}');
            }
            output.push('%');
        }
        if negative && parentheses {
            output.push(')');
        }
        output
    }

    pub(crate) fn week_defaults(&self) -> (u32, u32) {
        if self.language == Language::PortugueseBrazil {
            return (0, 1);
        }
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
                language: Language::Japanese,
                date_order: DateOrder::YearMonthDay,
                decimal: '.',
                group: ',',
                currency_symbols: &["¥", "￥"],
                hijri: false,
            },
            (Some("en"), Some("GB")) => Self {
                language: Language::English,
                date_order: DateOrder::DayMonthYear,
                decimal: '.',
                group: ',',
                currency_symbols: &["£"],
                hijri: false,
            },
            (Some("de"), Some("DE") | None) => Self {
                language: Language::German,
                date_order: DateOrder::DayMonthYear,
                decimal: ',',
                group: '.',
                currency_symbols: &["€"],
                hijri: false,
            },
            (Some("fr"), Some("FR") | None) => Self {
                language: Language::French,
                date_order: DateOrder::DayMonthYear,
                decimal: ',',
                group: '\u{202f}',
                currency_symbols: &["€"],
                hijri: false,
            },
            (Some("pt"), Some("BR") | None) => Self {
                language: Language::PortugueseBrazil,
                date_order: DateOrder::DayMonthYear,
                decimal: ',',
                group: '.',
                currency_symbols: &["R$"],
                hijri: false,
            },
            _ => Self {
                language: Language::English,
                date_order: DateOrder::MonthDayYear,
                decimal: '.',
                group: ',',
                currency_symbols: &["$"],
                hijri: false,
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
            number = self
                .currency_symbols
                .iter()
                .find_map(|symbol| {
                    number
                        .strip_prefix(symbol)
                        .or_else(|| number.strip_suffix(symbol))
                })
                .unwrap_or(number)
                .trim();
        }
        let is_group = |ch| ch == self.group || self.language == Language::French && ch == '\u{a0}';
        let mantissa = number.split(['e', 'E']).next().unwrap_or(number);
        let exponent = &number[mantissa.len()..];
        let (whole, fraction) = mantissa.split_once(self.decimal).unwrap_or((mantissa, ""));
        let has_group = whole.contains(is_group);
        if fraction.contains(is_group) || exponent.contains(is_group) {
            return Err(MISMATCH);
        }
        if has_group {
            let mut groups = whole.split(is_group);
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
            mantissa
                .chars()
                .filter(|ch| !is_group(*ch))
                .map(|ch| if ch == self.decimal { '.' } else { ch }),
        );
        canonical.push_str(exponent);
        Ok(Cow::Owned(canonical))
    }
}
