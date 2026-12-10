// SPDX-License-Identifier: AGPL-3.0-only

use ibis_vba::{Host, HostError, Value};

use super::{WorksheetHost, address_flag};

#[derive(Default)]
pub(super) struct NumberSeparators {
    custom: bool,
    decimal: Option<char>,
    thousands: Option<char>,
}

pub(super) fn is_separator_setting(name: &str) -> bool {
    matches!(
        name,
        "usesystemseparators" | "decimalseparator" | "thousandsseparator"
    )
}

impl NumberSeparators {
    pub(super) fn input(&self, host: &impl Host) -> Option<ibis_calc::input::ImportNumberOptions> {
        self.display(host)
            .map(|separators| ibis_calc::input::ImportNumberOptions {
                decimal: separators.decimal,
                group: separators.grouping,
                trailing_minus: false,
            })
    }

    pub(super) fn display(&self, host: &impl Host) -> Option<ibis_calc::numfmt::NumberSeparators> {
        self.custom.then(|| ibis_calc::numfmt::NumberSeparators {
            decimal: separator(host, 3, '.'),
            grouping: separator(host, 4, ','),
        })
    }

    fn character(&self, host: &impl Host, index: i32) -> Option<Value> {
        let setting = match index {
            3 => self.decimal,
            4 => self.thousands,
            _ => return None,
        };
        setting
            .map(|character| Value::Text(character.to_string()))
            .or_else(|| host.system_worksheet_international(index))
    }

    pub(super) fn international(&self, host: &impl Host, index: i32) -> Option<Value> {
        if self.custom {
            if let Some(value) = self.character(host, index) {
                return Some(value);
            }
            if self.decimal == Some(',') {
                match index {
                    5 => return Some(Value::Text(";".into())),
                    14 => return Some(Value::Text("\\".into())),
                    _ => {}
                }
            }
        }
        host.system_worksheet_international(index)
    }

    pub(super) fn property(
        &self,
        host: &impl Host,
        name: &str,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if !arguments.is_empty() {
            return Err(HostError::new(
                450,
                "Separator properties take no arguments",
            ));
        }
        Ok(match name {
            "usesystemseparators" => Some(Value::Boolean(!self.custom)),
            "decimalseparator" => self.character(host, 3),
            "thousandsseparator" => self.character(host, 4),
            _ => None,
        })
    }

    pub(super) fn set(
        &mut self,
        name: &str,
        arguments: &[Value],
        value: Value,
    ) -> Result<(), HostError> {
        if !arguments.is_empty() {
            return Err(HostError::new(
                450,
                "Separator properties take no arguments",
            ));
        }
        if name == "usesystemseparators" {
            self.custom = !address_flag(Some(&value), false)?;
        } else {
            let Value::Text(value) = value else {
                return Err(HostError::new(13, "A numeric separator requires a String"));
            };
            let mut characters = value.chars();
            let separator = characters
                .next()
                .filter(|c| !c.is_control() && !c.is_alphanumeric())
                .filter(|_| characters.next().is_none())
                .ok_or_else(|| {
                    HostError::new(
                        1004,
                        "A numeric separator requires one punctuation or space character",
                    )
                })?;
            if name == "decimalseparator" {
                self.decimal = Some(separator);
            } else {
                self.thousands = Some(separator);
            }
        }
        Ok(())
    }
}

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
    fn vba_application_separator_overrides_parse_range_values_and_delimited_text() {
        let source = r#"
Sub Probe()
    Application.DecimalSeparator = ","
    Application.ThousandsSeparator = " "
    Application.UseSystemSeparators = False
    Range("A1").Value2 = "1 234,5"
    Range("A2:C2").Value2 = Array("-2,5", "not numeric,7", "2 400,25")
    Range("A3").NumberFormat = "@"
    Range("A3").Value2 = "1 234,5"
    Range("A4").Value2 = "'987"
    Range("A4").Replace What:="987", Replacement:="5 678,25", LookAt:=xlWhole
    Range("A5").Value2 = "'4 567,89|label"
    Range("A5").TextToColumns Destination:=Range("B5"), Other:=True, OtherChar:="|"
    Range("A6").Value2 = "'1.234;item"
    Range("A6").TextToColumns Destination:=Range("B6"), Semicolon:=True, DecimalSeparator:="."
    Debug.Print Range("A1").Value2, Range("A2").Value2, Range("B2").Value2, Range("C2").Value2
    Debug.Print Range("A3").Value2, VarType(Range("A3").Value2), Range("A4").Value2
    Debug.Print Range("B5").Value2, Range("C5").Value2, Range("B6").Value2, Range("C6").Value2
End Sub
"#;
        let mut document =
            ibis_doc_model::Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let result =
            super::super::run_workbook_macro(&mut document, sheet, source, "Probe", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "1234.5\t-2.5\tnot numeric,7\t2400.25",
                "1 234,5\t8\t5678.25",
                "4567.89\tlabel\t1.234\titem",
            ]
        );
    }

    #[test]
    fn vba_application_separator_overrides_follow_the_workbook_session() {
        let source = r##"
Sub Configure()
    Application.DecimalSeparator = ","
    Application.ThousandsSeparator = " "
    Debug.Print Application.UseSystemSeparators, Application.International(xlDecimalSeparator)
    Application.UseSystemSeparators = False
End Sub

Sub Inspect()
    Columns("A:B").ColumnWidth = 32
    Range("A1").NumberFormat = "#,##0.00"
    Range("A1").FormulaLocal = "=SUM(1,5;2,25)"
    Range("B1").Value2 = 1234.5
    Range("B1").NumberFormat = """., ""#,##0.00"
    Debug.Print Application.UseSystemSeparators, Application.DecimalSeparator
    Debug.Print Application.International(xlThousandsSeparator), Application.International(xlListSeparator)
    Debug.Print Range("A1").Formula, Range("A1").NumberFormatLocal, Range("A1").Value2
    Debug.Print Range("A1").Text, Range("B1").Text
    Debug.Print Format$(1.5, "0.00")
    On Error Resume Next
    Application.DecimalSeparator = ".."
    Debug.Print Err.Number, Application.DecimalSeparator
    Application.UseSystemSeparators = True
    Debug.Print Application.International(xlDecimalSeparator), Range("A1").NumberFormatLocal
    Debug.Print Range("A1").Text, Range("B1").Text
End Sub
"##;
        let mut document =
            ibis_doc_model::Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let mut runner = WorkbookMacro::load(source).unwrap();
        let mut runtime = WorkbookEventRuntime::default();
        runtime.set_regional_test_profile("en-US", true);
        for (procedure, expected) in [
            ("Configure", &["True\t."][..]),
            (
                "Inspect",
                &[
                    "False\t,",
                    " \t;",
                    "=SUM(1.5,2.25)\t# ##0,00\t3.75",
                    "3,75\t., 1 234,50",
                    "1.50",
                    "1004\t,",
                    ".\t#,##0.00",
                    "3.75\t., 1,234.50",
                ][..],
            ),
        ] {
            let result = runtime
                .dispatch(
                    &mut document,
                    sheet,
                    WorkbookExecution::Procedure {
                        runner: &mut runner,
                        procedure,
                        form: None,
                        arguments: &mut [],
                    },
                    &mut Default::default(),
                    None,
                    &mut true,
                )
                .unwrap();
            assert_eq!(result.immediate_output, expected);
        }
    }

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
