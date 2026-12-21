// SPDX-License-Identifier: AGPL-3.0-only

use ibis_vba::Host;

use super::international::separator;
use crate::shell::i18n::{Language, language};

const COLORS: [(&str, &str); 8] = [
    ("Black", "黒"),
    ("Blue", "青"),
    ("Cyan", "水"),
    ("Green", "緑"),
    ("Magenta", "紫"),
    ("Red", "赤"),
    ("White", "白"),
    ("Yellow", "黄"),
];

#[derive(Clone, Copy, PartialEq, Eq)]
pub(super) struct Notation {
    decimal: char,
    group: char,
    japanese: bool,
}

impl Notation {
    const INVARIANT: Self = Self {
        decimal: '.',
        group: ',',
        japanese: false,
    };

    pub(super) fn regional(host: &impl Host) -> Self {
        Self {
            decimal: separator(host, 3, '.'),
            group: separator(host, 4, ','),
            japanese: language() == Language::Japanese,
        }
    }

    pub(super) fn localize(self, format: &str) -> String {
        translate(format, Self::INVARIANT, self)
    }
}

pub(super) fn localize(host: &impl Host, format: &str) -> String {
    Notation::regional(host).localize(format)
}

pub(super) fn invariant(host: &impl Host, format: &str) -> String {
    translate(format, Notation::regional(host), Notation::INVARIANT)
}

fn translate(format: &str, from: Notation, to: Notation) -> String {
    if from == to {
        return format.to_owned();
    }
    let mut source = format;
    let mut translated = String::with_capacity(format.len());
    while let Some(character) = source.chars().next() {
        source = &source[character.len_utf8()..];
        match character {
            '"' => {
                let end = source.find('"').map_or(source.len(), |end| end + 1);
                translated.push('"');
                translated.push_str(&source[..end]);
                source = &source[end..];
            }
            '\\' | '_' | '*' => {
                translated.push(character);
                if let Some(literal) = source.chars().next() {
                    translated.push(literal);
                    source = &source[literal.len_utf8()..];
                }
            }
            '[' if let Some(end) = source.find(']') => {
                translated.push('[');
                translate_directive(&source[..end], from, to, &mut translated);
                translated.push(']');
                source = &source[end + 1..];
            }
            _ if from.japanese != to.japanese
                && if from.japanese {
                    character == '標'
                } else {
                    matches!(character, 'g' | 'G')
                } =>
            {
                let keyword = if from.japanese { "準" } else { "eneral" };
                if source
                    .get(..keyword.len())
                    .is_some_and(|s| s.eq_ignore_ascii_case(keyword))
                {
                    translated.push_str(if to.japanese { "標準" } else { "General" });
                    source = &source[keyword.len()..];
                } else {
                    translated.push(character);
                }
            }
            _ if character == from.decimal => translated.push(to.decimal),
            _ if character == from.group => translated.push(to.group),
            _ => translated.push(character),
        }
    }
    translated
}

fn translate_directive(directive: &str, from: Notation, to: Notation, output: &mut String) {
    if directive.starts_with(['<', '>', '=']) {
        // Decimal points in comparison thresholds are part of the format syntax.
        output.extend(
            directive
                .chars()
                .map(|c| if c == from.decimal { to.decimal } else { c }),
        );
        return;
    }
    if from.japanese != to.japanese {
        for (english, japanese) in COLORS {
            let (before, after) = if from.japanese {
                (japanese, english)
            } else {
                (english, japanese)
            };
            if directive.eq_ignore_ascii_case(before) {
                output.push_str(after);
                return;
            }
        }
    }
    output.push_str(directive);
}

#[cfg(test)]
mod tests {
    use super::{Notation, translate};
    use crate::vba_host::{WorkbookEventRuntime, WorkbookExecution, WorkbookMacro};

    #[test]
    fn vba_number_format_local_preserves_literals_and_excel_directives() {
        let local = Notation {
            decimal: ',',
            group: '\u{202f}',
            japanese: true,
        };
        let canonical = r#"[Red][>=1.25]#,##0.00"literal,."_.*,[$CAD-1009];[h]:mm:ss.0;General"#;
        let localized = "[赤][>=1,25]#\u{202f}##0,00\"literal,.\"_.*,[$CAD-1009];[h]:mm:ss,0;標準";
        assert_eq!(translate(canonical, Notation::INVARIANT, local), localized);
        assert_eq!(translate(localized, local, Notation::INVARIANT), canonical);
        assert_eq!(translate(r#"\,\."#, Notation::INVARIANT, local), r#"\,\."#);
    }

    #[test]
    fn vba_number_format_local_preserves_the_canonical_xlsx_format_and_mixed_null() {
        let opened =
            ibis_formats::open(ibis_formats::blank_file(ibis_formats::Kind::Workbook).unwrap())
                .unwrap();
        let mut document = ibis_doc_model::Document::new(opened.presentation);
        let sheet = document.presentation().slides[0].id;
        let mut runtime = WorkbookEventRuntime::default();
        runtime.set_regional_test_profile("fr-CA", true);
        let source = r###"
Option Explicit
Sub FormatCells()
    Dim grouping As String
    grouping = Application.International(xlThousandsSeparator)
    Range("A1:A2").NumberFormatLocal = "#" & grouping & "##0,00"
    Debug.Print Range("A1:A2").NumberFormat, Range("A1:A2").NumberFormatLocal
    Range("A1").Value2 = 1234.5
    Range("A2").NumberFormatLocal = "0,0"
    Debug.Print IsNull(Range("A1:A2").NumberFormatLocal), Range("A1").Value2
    On Error Resume Next
    Range("A1").NumberFormatLocal = Null
    Debug.Print Err.Number, Range("A1").NumberFormat
End Sub
"###;
        let mut runner = WorkbookMacro::load(source).unwrap();
        let output = runtime
            .dispatch(
                &mut document,
                sheet,
                WorkbookExecution::Procedure {
                    runner: &mut runner,
                    procedure: "FormatCells",
                    form: None,
                    arguments: &mut [],
                },
                &mut Default::default(),
                None,
                &mut true,
            )
            .unwrap();
        assert_eq!(
            output.immediate_output,
            ["#,##0.00\t#\u{00a0}##0,00", "True\t1234.5", "13\t#,##0.00",]
        );
        let bytes = opened
            .source
            .save(document.presentation(), Default::default())
            .unwrap();
        let reopened = ibis_formats::open(bytes).unwrap();
        let worksheet =
            ibis_doc_model::sheet_calc::sheet_of_slide(&reopened.presentation.slides[0]).unwrap();
        assert_eq!(
            worksheet.styles[worksheet.cell(0, 0).unwrap().style as usize].number_format,
            "#,##0.00"
        );
        assert_eq!(
            worksheet.styles[worksheet.cell(1, 0).unwrap().style as usize].number_format,
            "0.0"
        );
        assert_eq!(document.undo_len(), 1);
        assert!(document.undo());
    }
}
