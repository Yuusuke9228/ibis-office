// SPDX-License-Identifier: AGPL-3.0-only

use std::cmp::Ordering;

use icu_collator::{
    Collator, CollatorBorrowed, CollatorPreferences,
    options::{CollatorOptions, Strength},
};
use icu_locale_core::Locale;

pub(crate) type TextCollator = CollatorBorrowed<'static>;

pub(crate) fn system_locale(override_locale: Option<&str>) -> Option<Locale> {
    let system = override_locale
        .is_none()
        .then(sys_locale::get_locale)
        .flatten();
    override_locale
        .or(system.as_deref())
        .and_then(|tag| tag.parse::<Locale>().ok())
}

pub(crate) fn system_collator(locale: Option<Locale>) -> TextCollator {
    let locale = locale.map(CollatorPreferences::from).unwrap_or_default();
    let mut options = CollatorOptions::default();
    options.strength = Some(Strength::Secondary);
    Collator::try_new(locale, options)
        .or_else(|_| Collator::try_new(Default::default(), options))
        .expect("compiled ICU data includes the root collation")
}

pub(crate) fn compare(left: &str, right: &str, text: Option<&TextCollator>) -> Ordering {
    match text {
        Some(collator) => collator.compare(left, right),
        None => left.encode_utf16().cmp(right.encode_utf16()),
    }
}

pub(crate) fn compare_chars(left: char, right: char, text: Option<&TextCollator>) -> Ordering {
    match text {
        Some(collator) => collator.compare(
            left.encode_utf8(&mut [0; 4]),
            right.encode_utf8(&mut [0; 4]),
        ),
        None => left.cmp(&right),
    }
}
