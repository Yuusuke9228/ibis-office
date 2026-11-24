// SPDX-License-Identifier: AGPL-3.0-only

use icu_locale_core::Locale;
use windows::{
    Win32::Globalization::{
        GetLocaleInfoEx, LOCALE_ICURRDIGITS, LOCALE_ICURRENCY, LOCALE_IDATE, LOCALE_SCURRENCY,
        LOCALE_SDATE, LOCALE_SDECIMAL, LOCALE_SGROUPING, LOCALE_SMONDECIMALSEP,
        LOCALE_SMONGROUPING, LOCALE_SMONTHOUSANDSEP, LOCALE_STHOUSAND,
    },
    core::PCWSTR,
};

use super::{DateOrder, LocaleConventions, Separators};

pub(super) fn conventions(locale: Option<&Locale>) -> Option<LocaleConventions> {
    let name = locale.map(|locale| {
        locale
            .id
            .to_string()
            .encode_utf16()
            .chain([0])
            .collect::<Vec<_>>()
    });
    let name = name
        .as_ref()
        .map_or_else(PCWSTR::null, |name| PCWSTR::from_raw(name.as_ptr()));
    let text = |kind| locale_text(name, kind);
    let currency_arrangement = text(LOCALE_ICURRENCY)?.parse::<u8>().ok()?;
    let currency_digits = text(LOCALE_ICURRDIGITS)?.parse::<u32>().ok()?.min(28);
    let date_order = match text(LOCALE_IDATE)?.as_str() {
        "1" => DateOrder::DayMonthYear,
        "2" => DateOrder::YearMonthDay,
        _ => DateOrder::MonthDayYear,
    };
    Some(LocaleConventions {
        number: separators(
            text(LOCALE_SDECIMAL)?,
            text(LOCALE_STHOUSAND)?,
            text(LOCALE_SGROUPING)?,
        )?,
        money: separators(
            text(LOCALE_SMONDECIMALSEP)?,
            text(LOCALE_SMONTHOUSANDSEP)?,
            text(LOCALE_SMONGROUPING)?,
        )?,
        currency_symbol: text(LOCALE_SCURRENCY)?,
        currency_digits,
        currency_suffix: currency_arrangement & 1 != 0,
        currency_space: currency_arrangement & 2 != 0,
        date_order,
        date_separator: single_char(&text(LOCALE_SDATE)?).unwrap_or('/'),
    })
}

fn locale_text(name: PCWSTR, kind: u32) -> Option<String> {
    let mut buffer = [0u16; 128];
    // SAFETY: name is null or points to a NUL-terminated string owned by the caller.
    // The API receives a writable buffer and its length from the slice.
    let length = unsafe { GetLocaleInfoEx(name, kind, Some(&mut buffer)) };
    let length = usize::try_from(length.checked_sub(1)?).ok()?;
    String::from_utf16(buffer.get(..length)?).ok()
}

fn separators(decimal: String, group: String, grouping: String) -> Option<Separators> {
    let groups = grouping
        .split(';')
        .map(str::parse::<usize>)
        .collect::<Result<Vec<_>, _>>()
        .ok()?;
    let (first_group, repeated_group) = match groups.as_slice() {
        [0] | [] => (0, 0),
        [first] => (*first, 0),
        [first, 0] => (*first, *first),
        [first, second, 0] => (*first, *second),
        _ => return None,
    };
    Some(Separators {
        decimal: single_char(&decimal)?,
        group: if first_group == 0 {
            None
        } else {
            single_char(&group)
        },
        first_group,
        repeated_group,
    })
}

fn single_char(text: &str) -> Option<char> {
    let mut chars = text.chars();
    let first = chars.next()?;
    chars.next().is_none().then_some(first)
}
