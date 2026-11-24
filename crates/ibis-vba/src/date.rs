// SPDX-License-Identifier: AGPL-3.0-only

use chrono::{Datelike, Days, Months, NaiveDate, NaiveTime, Timelike};

use crate::regional::{DateOrder, Regional};
use crate::value::{Fault, MISMATCH, OVERFLOW};

fn epoch() -> NaiveDate {
    NaiveDate::from_ymd_opt(1899, 12, 30).expect("valid Automation epoch")
}

const SECONDS_PER_DAY: f64 = 86_400.;

pub(crate) fn validate(serial: f64) -> Result<f64, Fault> {
    if serial > -657_435. && serial < 2_958_466. {
        Ok(serial)
    } else {
        Err(OVERFLOW)
    }
}

fn date_serial(date: NaiveDate, time: NaiveTime) -> Result<f64, Fault> {
    let days = date.signed_duration_since(epoch()).num_days();
    let seconds = f64::from(time.num_seconds_from_midnight()) + f64::from(time.nanosecond()) / 1e9;
    let fraction = seconds / SECONDS_PER_DAY;
    validate(days as f64 + if days < 0 { -fraction } else { fraction })
}

fn year_value(year: i32) -> i32 {
    match year {
        0..=29 => year + 2000,
        30..=99 => year + 1900,
        _ => year,
    }
}

fn default_year() -> i32 {
    let elapsed = web_time::UNIX_EPOCH.elapsed().unwrap_or_default();
    NaiveDate::from_ymd_opt(1970, 1, 1)
        .and_then(|date| date.checked_add_days(Days::new(elapsed.as_secs() / 86_400)))
        .map_or(1970, |date| date.year())
}

fn named_month(text: &str) -> Option<i32> {
    let text = text.to_ascii_lowercase();
    let months = [
        "january",
        "february",
        "march",
        "april",
        "may",
        "june",
        "july",
        "august",
        "september",
        "october",
        "november",
        "december",
    ];
    months
        .iter()
        .position(|month| text == *month || text == month[..3])
        .map(|index| index as i32 + 1)
}

fn parse_date(text: &str, order: DateOrder, regional: Option<&Regional>) -> Option<NaiveDate> {
    let dots = regional.is_some_and(Regional::dot_separated_dates)
        && !text.chars().any(char::is_alphabetic);
    let punctuation = |ch| matches!(ch, '/' | '-' | ',') || dots && ch == '.';
    let separator = |ch: char| ch.is_whitespace() || punctuation(ch);
    if text.starts_with(punctuation)
        || text.ends_with(punctuation)
        || dots && text.contains('.') && text.matches('.').count() != 2
    {
        return None;
    }
    let mut punctuation = false;
    for ch in text.chars() {
        if !separator(ch) {
            punctuation = false;
        } else if !ch.is_whitespace() {
            if punctuation {
                return None;
            }
            punctuation = true;
        }
    }
    let parts = text
        .split(separator)
        .filter(|part| !part.is_empty() && !regional.is_some_and(|r| r.date_connective(part)))
        .collect::<Vec<_>>();
    if !(2..=3).contains(&parts.len()) {
        return None;
    }
    let calendar = |year, month, day| NaiveDate::from_ymd_opt(year, month, day);
    let candidate = |year: i32, month: i32, day: i32| {
        calendar(
            year_value(year),
            u32::try_from(month).ok()?,
            u32::try_from(day).ok()?,
        )
    };
    let mut named = None;
    let mut numbers = Vec::new();
    for part in parts {
        if let Ok(number) = part.parse::<i32>() {
            numbers.push(number);
        } else if named.is_none() {
            named = Some(
                regional
                    .and_then(|regional| regional.localized_month(part))
                    .or_else(|| named_month(part))?,
            );
        } else {
            return None;
        }
    }
    match (named, numbers.as_slice()) {
        (None, [left, middle, right]) => {
            let preferred = match order {
                DateOrder::MonthDayYear => candidate(*right, *left, *middle),
                DateOrder::DayMonthYear => candidate(*right, *middle, *left),
                DateOrder::YearMonthDay => candidate(*left, *middle, *right),
            };
            preferred
                .or_else(|| candidate(*right, *left, *middle))
                .or_else(|| candidate(*left, *middle, *right))
                .or_else(|| candidate(*right, *middle, *left))
        }
        (None, [left, right]) => {
            let current = default_year();
            let preferred = if matches!(order, DateOrder::DayMonthYear) {
                candidate(current, *right, *left)
            } else {
                None
            };
            preferred
                .or_else(|| candidate(current, *left, *right))
                .or_else(|| candidate(current, *right, *left))
                .or_else(|| candidate(*right, *left, 1))
                .or_else(|| candidate(*left, *right, 1))
        }
        (Some(month), [left, right]) => {
            candidate(*right, month, *left).or_else(|| candidate(*left, month, *right))
        }
        (Some(month), [number]) => {
            candidate(default_year(), month, *number).or_else(|| candidate(*number, month, 1))
        }
        _ => None,
    }
}

fn parse_time(text: &str, japanese: bool) -> Option<NaiveTime> {
    let text = text.trim().to_ascii_lowercase();
    let text = if japanese {
        let (text, meridiem) = [("午前", " am"), ("午後", " pm")]
            .into_iter()
            .find_map(|(name, abbreviation)| {
                text.strip_prefix(name)
                    .or_else(|| text.strip_suffix(name))
                    .map(|time| (time.trim(), abbreviation))
            })
            .unwrap_or((&text, ""));
        if let Some(hour) = text.strip_suffix('時') {
            format!("{hour}:00{meridiem}")
        } else {
            let text = text.strip_suffix(['分', '秒']).unwrap_or(text);
            text.replace(['時', '分'], ":") + meridiem
        }
    } else {
        text
    };
    let (digits, meridiem) = ["am", "pm", "a", "p"]
        .into_iter()
        .find_map(|marker| {
            text.strip_suffix(marker)
                .map(|digits| (digits, Some(marker)))
        })
        .unwrap_or((&text, None));
    let parts = digits
        .split([':', '.'])
        .map(|part| part.trim().parse::<u32>())
        .collect::<Result<Vec<_>, _>>()
        .ok()?;
    let [hour, rest @ ..] = parts.as_slice() else {
        return None;
    };
    if rest.len() > 2 || rest.is_empty() && meridiem.is_none() {
        return None;
    }
    let hour = match (*hour, meridiem) {
        (0..=11, Some("pm" | "p")) => hour + 12,
        (12, Some("am" | "a")) => 0,
        (hour, _) => hour,
    };
    NaiveTime::from_hms_opt(
        hour,
        rest.first().copied().unwrap_or(0),
        rest.get(1).copied().unwrap_or(0),
    )
}

pub(crate) fn parse(text: &str) -> Result<f64, Fault> {
    parse_with_order(text, DateOrder::MonthDayYear, None)
}

pub(crate) fn parse_localized(text: &str, regional: &Regional) -> Result<f64, Fault> {
    let order = regional.date_order;
    if matches!(order, DateOrder::YearMonthDay) && text.contains(['年', '月', '日']) {
        let text = text.replace(['年', '月'], "/").replace('日', " ");
        return parse_with_order(&text, order, Some(regional));
    }
    parse_with_order(text, order, Some(regional))
}

fn parse_with_order(
    text: &str,
    order: DateOrder,
    regional: Option<&Regional>,
) -> Result<f64, Fault> {
    let japanese = matches!(order, DateOrder::YearMonthDay);
    let text = text.trim();
    let midnight = NaiveTime::MIN;
    if let Some(date) = parse_date(text, order, regional) {
        return date_serial(date, midnight);
    }
    if let Some(time) = parse_time(text, japanese) {
        return date_serial(epoch(), time);
    }
    for (index, separator) in text.match_indices(|ch: char| ch.is_whitespace() || ch == 'T') {
        if let (Some(date), Some(time)) = (
            parse_date(text[..index].trim_end(), order, regional),
            parse_time(&text[index + separator.len()..], japanese),
        ) {
            return date_serial(date, time);
        }
    }
    Err(MISMATCH)
}

pub(crate) fn chronological(serial: f64) -> f64 {
    serial.trunc() + serial.fract().abs()
}

pub(crate) fn add(interval: &str, count: i32, serial: f64) -> Result<f64, Fault> {
    validate(serial)?;
    let count = i64::from(count);
    let invalid = (5, "Invalid DateAdd interval or result");
    let (months, days) = match interval.to_ascii_lowercase().as_str() {
        "yyyy" => (count * 12, 0.),
        "q" => (count * 3, 0.),
        "m" => (count, 0.),
        "y" | "d" | "w" => (0, count as f64),
        "ww" => (0, count as f64 * 7.),
        "h" => (0, count as f64 / 24.),
        "n" => (0, count as f64 / 1_440.),
        "s" => (0, count as f64 / SECONDS_PER_DAY),
        _ => return Err(invalid),
    };
    if count == 0 {
        return Ok(serial);
    }
    let result = if months == 0 {
        chronological(serial) + days
    } else {
        let day = calendar_day(serial)?;
        let offset = Months::new(u32::try_from(months.unsigned_abs()).map_err(|_| invalid)?);
        let shifted = if months < 0 {
            day.checked_sub_months(offset)
        } else {
            day.checked_add_months(offset)
        }
        .ok_or(invalid)?;
        shifted.signed_duration_since(epoch()).num_days() as f64 + serial.fract().abs()
    };
    let day = result.floor();
    validate(if day < 0. {
        day - (result - day)
    } else {
        result
    })
    .map_err(|_| invalid)
}

pub(crate) fn from_parts(year: i16, month: i16, day: i16) -> Result<f64, Fault> {
    let year = match year {
        0..=9999 => year_value(i32::from(year)),
        _ => return Err((5, "Invalid DateSerial year")),
    };
    let month = i32::from(month) - 1;
    let start = NaiveDate::from_ymd_opt(
        year + month.div_euclid(12),
        month.rem_euclid(12) as u32 + 1,
        1,
    )
    .ok_or(OVERFLOW)?;
    let date = start
        .checked_add_signed(chrono::TimeDelta::days(i64::from(day) - 1))
        .ok_or(OVERFLOW)?;
    date_serial(date, NaiveTime::MIN)
}

#[derive(Clone, Copy)]
pub(crate) enum Component {
    Year,
    Month,
    Day,
    Hour,
    Minute,
    Second,
}

pub(crate) fn component(serial: f64, part: Component) -> Result<i16, Fault> {
    use Component::*;
    validate(serial)?;
    let value = match part {
        Year => calendar_day(serial)?.year(),
        Month => calendar_day(serial)?.month() as i32,
        Day => calendar_day(serial)?.day() as i32,
        Hour => time_of_day(serial).hour() as i32,
        Minute => time_of_day(serial).minute() as i32,
        Second => time_of_day(serial).second() as i32,
    };
    Ok(value as i16)
}

fn week_start(date: NaiveDate, first_day: u32) -> NaiveDate {
    let offset = (date.weekday().num_days_from_sunday() + 7 - first_day) % 7;
    date - Days::new(u64::from(offset))
}

fn first_week(year: i32, first_day: u32, min_days: u32) -> NaiveDate {
    let anchor = NaiveDate::from_ymd_opt(year, 1, min_days).expect("January week anchor");
    week_start(anchor, first_day)
}

pub(crate) fn part(
    interval: &str,
    serial: f64,
    first_day: u32,
    min_days: u32,
) -> Result<i16, Fault> {
    let day = calendar_day(serial)?;
    let value = match interval.to_ascii_lowercase().as_str() {
        "yyyy" => day.year(),
        "q" => (day.month0() / 3 + 1) as i32,
        "m" => day.month() as i32,
        "y" => day.ordinal() as i32,
        "d" => day.day() as i32,
        "w" => (day.weekday().num_days_from_sunday() + 7 - first_day) as i32 % 7 + 1,
        "ww" => {
            let next = first_week(day.year() + 1, first_day, min_days);
            let start = first_week(day.year(), first_day, min_days);
            if day >= next {
                1
            } else {
                let start = if day < start {
                    first_week(day.year() - 1, first_day, min_days)
                } else {
                    start
                };
                (day.signed_duration_since(start).num_days() / 7 + 1) as i32
            }
        }
        "h" => return component(serial, Component::Hour),
        "n" => return component(serial, Component::Minute),
        "s" => return component(serial, Component::Second),
        _ => return Err((5, "Invalid DatePart interval")),
    };
    Ok(value as i16)
}

pub(crate) fn difference(
    interval: &str,
    start: f64,
    end: f64,
    first_day: u32,
) -> Result<i32, Fault> {
    let first = calendar_day(start)?;
    let last = calendar_day(end)?;
    let days = last.signed_duration_since(first).num_days();
    let elapsed = match interval.to_ascii_lowercase().as_str() {
        "yyyy" => i64::from(last.year() - first.year()),
        "q" => i64::from(
            (last.year() - first.year()) * 4 + (last.month0() / 3) as i32
                - (first.month0() / 3) as i32,
        ),
        "m" => i64::from(
            (last.year() - first.year()) * 12 + last.month0() as i32 - first.month0() as i32,
        ),
        "y" | "d" => days,
        "w" => days / 7,
        "ww" => {
            week_start(last, first_day)
                .signed_duration_since(week_start(first, first_day))
                .num_days()
                / 7
        }
        "h" => {
            days * 24 + i64::from(time_of_day(end).hour()) - i64::from(time_of_day(start).hour())
        }
        "n" => {
            days * 1440 + i64::from(time_of_day(end).num_seconds_from_midnight() / 60)
                - i64::from(time_of_day(start).num_seconds_from_midnight() / 60)
        }
        "s" => {
            days * 86_400 + i64::from(time_of_day(end).num_seconds_from_midnight())
                - i64::from(time_of_day(start).num_seconds_from_midnight())
        }
        _ => return Err((5, "Invalid DateDiff interval")),
    };
    i32::try_from(elapsed).map_err(|_| OVERFLOW)
}

fn time_of_day(serial: f64) -> NaiveTime {
    let seconds = (serial.fract().abs() * SECONDS_PER_DAY).round() as u32;
    NaiveTime::from_num_seconds_from_midnight_opt(seconds.min(86_399), 0)
        .expect("valid time of day")
}

fn calendar_day(serial: f64) -> Result<NaiveDate, Fault> {
    let day = validate(serial)?.trunc() as i64;
    let days = Days::new(day.unsigned_abs());
    if day < 0 {
        epoch().checked_sub_days(days)
    } else {
        epoch().checked_add_days(days)
    }
    .ok_or(OVERFLOW)
}

pub(crate) fn format_datetime(
    serial: f64,
    style: i32,
    regional: &crate::regional::Regional,
) -> Result<String, Fault> {
    let date = calendar_day(serial)?;
    let time = time_of_day(serial);
    Ok(match style {
        0 if date == epoch() => regional.format_time(time, true),
        0 if time == NaiveTime::MIN => regional.format_date(date, false),
        0 => format!(
            "{} {}",
            regional.format_date(date, false),
            regional.format_time(time, true)
        ),
        1 => regional.format_date(date, true),
        2 => regional.format_date(date, false),
        3 => regional.format_time(time, true),
        4 => regional.format_time(time, false),
        _ => return Err((5, "Invalid FormatDateTime style")),
    })
}

pub(crate) fn format_medium_time(serial: f64) -> String {
    time_of_day(serial).format("%-I:%M %p").to_string()
}

pub(crate) struct DatePicture<'a>(Vec<DatePictureItem<'a>>);

enum DatePictureItem<'a> {
    Literal(&'a str),
    Separator,
    Token(&'a str),
}

impl<'a> DatePicture<'a> {
    pub(crate) fn parse(mut picture: &'a str) -> Option<Self> {
        const TOKENS: &[&str] = &[
            "dddddd", "ddddd", "ttttt", "am/pm", "ampm", "yyyy", "mmmm", "dddd", "mmm", "ddd",
            "a/p", "yy", "ww", "dd", "mm", "hh", "nn", "ss", "c", "d", "w", "m", "q", "y", "h",
            "n", "s",
        ];
        let mut items = Vec::new();
        while let Some(ch) = picture.chars().next() {
            let (item, consumed) = match ch {
                '"' => {
                    let (literal, _) = picture[1..].split_once('"')?;
                    (DatePictureItem::Literal(literal), literal.len() + 2)
                }
                '\\' => {
                    let escaped = picture.get(1..)?.chars().next()?;
                    let len = 1 + escaped.len_utf8();
                    (DatePictureItem::Literal(&picture[1..len]), len)
                }
                '/' => (DatePictureItem::Separator, 1),
                ch if ch.is_ascii_alphabetic() => {
                    let token = TOKENS
                        .iter()
                        .filter_map(|token| picture.get(..token.len()).map(|s| (*token, s)))
                        .find_map(|(token, original)| {
                            original.eq_ignore_ascii_case(token).then_some(original)
                        })?;
                    (DatePictureItem::Token(token), token.len())
                }
                ch if ch.is_ascii_digit()
                    || matches!(ch, '#' | '@' | '&' | '!' | '%' | ';' | '<' | '>') =>
                {
                    return None;
                }
                _ => (
                    DatePictureItem::Literal(&picture[..ch.len_utf8()]),
                    ch.len_utf8(),
                ),
            };
            items.push(item);
            picture = &picture[consumed..];
        }
        items
            .iter()
            .any(|item| matches!(item, DatePictureItem::Token(_)))
            .then_some(Self(items))
    }

    pub(crate) fn format(
        &self,
        serial: f64,
        regional: &Regional,
        first_day: u32,
        min_days: u32,
    ) -> Result<String, Fault> {
        let date = calendar_day(serial)?;
        let time = time_of_day(serial);
        let clock_12 = self.0.iter().any(|item| match item {
            DatePictureItem::Token(token) => {
                token.eq_ignore_ascii_case("am/pm")
                    || token.eq_ignore_ascii_case("a/p")
                    || token.eq_ignore_ascii_case("ampm")
            }
            _ => false,
        });
        let hour = if clock_12 {
            time.hour12().1
        } else {
            time.hour()
        };
        let mut after_hour = false;
        let mut text = String::new();
        for item in &self.0 {
            let token = match item {
                DatePictureItem::Literal(literal) => {
                    text.push_str(literal);
                    after_hour &= literal.chars().all(|ch| ch == ':' || ch.is_whitespace());
                    continue;
                }
                DatePictureItem::Separator => {
                    text.push(if regional.dot_separated_dates() {
                        '.'
                    } else {
                        '/'
                    });
                    after_hour = false;
                    continue;
                }
                DatePictureItem::Token(token) => *token,
            };
            let lower = token.to_ascii_lowercase();
            let rendered = match lower.as_str() {
                "c" => format_datetime(serial, 0, regional)?,
                "d" => date.day().to_string(),
                "dd" => format!("{:02}", date.day()),
                "ddd" | "dddd" => {
                    regional.weekday_name(date.weekday().num_days_from_sunday(), lower == "ddd")
                }
                "ddddd" | "dddddd" => regional.format_date(date, lower == "dddddd"),
                "w" | "ww" | "q" | "y" => part(&lower, serial, first_day, min_days)?.to_string(),
                "yyyy" => date.year().to_string(),
                "yy" => format!("{:02}", date.year() % 100),
                "m" if after_hour => time.minute().to_string(),
                "mm" if after_hour => format!("{:02}", time.minute()),
                "m" => date.month().to_string(),
                "mm" => format!("{:02}", date.month()),
                "mmm" | "mmmm" => regional.month_name(date.month(), lower == "mmm"),
                "h" => hour.to_string(),
                "hh" => format!("{hour:02}"),
                "n" => time.minute().to_string(),
                "nn" => format!("{:02}", time.minute()),
                "s" => time.second().to_string(),
                "ss" => format!("{:02}", time.second()),
                "ttttt" => regional.format_time(time, true),
                "am/pm" | "a/p" => {
                    let (am, pm) = token.split_once('/').expect("validated clock indicator");
                    (if time.hour() < 12 { am } else { pm }).into()
                }
                "ampm" if matches!(regional.date_order, DateOrder::MonthDayYear) => {
                    time.format("%p").to_string()
                }
                "ampm" => String::new(),
                _ => unreachable!("validated VBA date picture"),
            };
            text.push_str(&rendered);
            after_hour = matches!(lower.as_str(), "h" | "hh");
        }
        Ok(text)
    }
}

pub(crate) fn text(serial: f64) -> String {
    let Ok(date) = calendar_day(serial) else {
        return "Invalid date".into();
    };
    let time = time_of_day(serial);
    if time == NaiveTime::MIN {
        date.to_string()
    } else {
        if serial.trunc() == 0. {
            time.to_string()
        } else {
            format!("{date} {time}")
        }
    }
}
