// SPDX-License-Identifier: AGPL-3.0-only

use ibis_vba::{Host, HostError, Value};

use super::WorksheetHost;

pub(crate) const SETTINGS: &[(&str, i32)] = &[
    ("xlCountryCode", 1),
    ("xlCountrySetting", 2),
    ("xlDecimalSeparator", 3),
    ("xlThousandsSeparator", 4),
    ("xlListSeparator", 5),
    ("xlUpperCaseRowLetter", 6),
    ("xlUpperCaseColumnLetter", 7),
    ("xlLowerCaseRowLetter", 8),
    ("xlLowerCaseColumnLetter", 9),
    ("xlLeftBracket", 10),
    ("xlRightBracket", 11),
    ("xlLeftBrace", 12),
    ("xlRightBrace", 13),
    ("xlColumnSeparator", 14),
    ("xlRowSeparator", 15),
    ("xlAlternateArraySeparator", 16),
    ("xlDateSeparator", 17),
    ("xlTimeSeparator", 18),
    ("xlYearCode", 19),
    ("xlMonthCode", 20),
    ("xlDayCode", 21),
    ("xlHourCode", 22),
    ("xlMinuteCode", 23),
    ("xlSecondCode", 24),
    ("xlCurrencyCode", 25),
    ("xlGeneralFormatName", 26),
    ("xlCurrencyDigits", 27),
    ("xlCurrencyNegative", 28),
    ("xlNoncurrencyDigits", 29),
    ("xlMonthNameChars", 30),
    ("xlWeekdayNameChars", 31),
    ("xlDateOrder", 32),
    ("xl24HourClock", 33),
    ("xlNonEnglishFunctions", 34),
    ("xlMetric", 35),
    ("xlCurrencySpaceBefore", 36),
    ("xlCurrencyBefore", 37),
    ("xlCurrencyMinusSign", 38),
    ("xlCurrencyTrailingZeros", 39),
    ("xlCurrencyLeadingZeros", 40),
    ("xlMonthLeadingZero", 41),
    ("xlDayLeadingZero", 42),
    ("xl4DigitYears", 43),
    ("xlMDY", 44),
    ("xlTimeLeadingZero", 45),
];

pub(super) fn constant(name: &str) -> Option<i32> {
    SETTINGS
        .iter()
        .find(|(key, _)| key.eq_ignore_ascii_case(name))
        .map(|(_, value)| *value)
}

pub(super) fn separator(host: &impl Host, index: i32, fallback: char) -> char {
    let Some(Value::Text(value)) = host.worksheet_international(index) else {
        return fallback;
    };
    let mut units = value.chars();
    match (units.next(), units.next()) {
        (Some(unit), None) => unit,
        _ => fallback,
    }
}

impl WorksheetHost<'_> {
    pub(super) fn international(&self, arguments: &[Value]) -> Result<Value, HostError> {
        let index = match arguments {
            [] | [Value::Missing] => {
                return Err(HostError::new(449, "International requires Index"));
            }
            [value] => value
                .clone()
                .into_long()
                .map_err(|(number, message)| HostError::new(number, message))?,
            _ => return Err(HostError::new(450, "International takes only Index")),
        };
        let japanese = crate::shell::i18n::language() == crate::shell::i18n::Language::Japanese;
        let text = |value: &str| Value::Text(value.into());
        Ok(match index {
            1 => Value::Long(if japanese { 81 } else { 1 }),
            6 => text("R"),
            7 => text("C"),
            8 => text("r"),
            9 => text("c"),
            10 => text("["),
            11 => text("]"),
            12 => text("{"),
            13 => text("}"),
            19 => text("y"),
            20 | 23 => text("m"),
            21 => text("d"),
            22 => text("h"),
            24 => text("s"),
            26 => text(if japanese { "標準" } else { "General" }),
            34 => Value::Boolean(false),
            _ => self.worksheet_international(index).ok_or_else(|| {
                HostError::new(1004, "Unknown or unavailable international setting")
            })?,
        })
    }
}

#[cfg(test)]
mod tests {
    use super::super::{WorkbookEventRuntime, WorkbookExecution, WorkbookMacro};

    #[test]
    fn vba_application_international_reads_regional_settings_and_preserves_types() {
        let source = r#"
Sub Probe()
    Dim metric As Excel.XlApplicationInternational
    metric = xlDecimalSeparator
    Debug.Print Application.International(Index:=metric), Application.International(xlListSeparator)
    Debug.Print Application.International(xlCurrencyCode), VarType(Application.International(xlCurrencyDigits))
    Debug.Print Application.International(xlDateOrder), Application.International(xlDateSeparator)
    Debug.Print Application.International(xlLeftBrace), Application.International(xlMonthNameChars)
    On Error Resume Next
    Debug.Print Application.International(1000)
    Debug.Print Err.Number
End Sub
"#;
        for (locale, separators, dates) in [("en-US", ".\t,", "0\t/"), ("fr-CA", ",\t;", "2\t-")] {
            let mut document =
                ibis_doc_model::Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
            let sheet = document.presentation().slides[0].id;
            let mut runner = WorkbookMacro::load(source).unwrap();
            let mut runtime = WorkbookEventRuntime::default();
            runtime.set_regional_test_profile(locale, true);
            let result = runtime
                .dispatch(
                    &mut document,
                    sheet,
                    WorkbookExecution::Procedure {
                        runner: &mut runner,
                        procedure: "Probe",
                        form: None,
                        arguments: &mut [],
                    },
                    &mut Default::default(),
                    None,
                    &mut true,
                )
                .unwrap();
            assert_eq!(
                result.immediate_output,
                [separators, "$\t3", dates, "{\t3", "1004"]
            );
        }
    }
}
