// SPDX-License-Identifier: AGPL-3.0-only

use ibis_vba::{Host, Value};

use super::international::separator;

pub(super) fn canonical_member(name: &str) -> Option<&'static str> {
    match name {
        "formulalocal" => Some("formula"),
        "formula2local" => Some("formula2"),
        "formular1c1local" => Some("formular1c1"),
        "formula2r1c1local" => Some("formula2r1c1"),
        _ => None,
    }
}

#[derive(Clone, Copy, PartialEq, Eq)]
pub(super) struct Separators {
    decimal: char,
    list: char,
    column: char,
    row: char,
    axis_letters: [char; 2],
}

impl Separators {
    const INVARIANT: Self = Self {
        decimal: '.',
        list: ',',
        column: ',',
        row: ';',
        axis_letters: ['R', 'C'],
    };

    pub(super) fn for_host(host: &impl Host) -> Self {
        Self {
            decimal: separator(host, 3, '.'),
            list: separator(host, 5, ','),
            column: separator(host, 14, ','),
            row: separator(host, 15, ';'),
            axis_letters: [separator(host, 6, 'R'), separator(host, 7, 'C')],
        }
    }

    pub(super) fn axis_letters(self) -> [char; 2] {
        self.axis_letters
    }

    pub(super) fn localize(self, formula: String) -> String {
        translate(formula, Self::INVARIANT, self)
    }

    pub(super) fn invariant(self, formula: String) -> String {
        translate(formula, self, Self::INVARIANT)
    }

    pub(super) fn localize_references(self, mut formula: String, r1c1: bool) -> String {
        if r1c1 && self.axis_letters != Self::INVARIANT.axis_letters
            && let Some(relabeled) = ibis_calc::formula::relabel_r1c1_formula(&formula, Self::INVARIANT.axis_letters, self.axis_letters)
        {
            formula = relabeled;
        }
        self.localize(formula)
    }

    pub(super) fn invariant_references(self, formula: String, r1c1: bool) -> String {
        let formula = self.invariant(formula);
        if r1c1 && self.axis_letters != Self::INVARIANT.axis_letters
            && let Some(relabeled) = ibis_calc::formula::relabel_r1c1_formula(&formula, self.axis_letters, Self::INVARIANT.axis_letters)
        {
            return relabeled;
        }
        formula
    }

    pub(super) fn canonicalize(separators: Option<Self>, value: Value, r1c1: bool) -> Value {
        match (separators, value) {
            (Some(separators), Value::Text(formula)) if formula.starts_with('=') => {
                Value::Text(separators.invariant_references(formula, r1c1))
            }
            (_, value) => value,
        }
    }
}

fn translate(formula: String, from: Separators, to: Separators) -> String {
    if from == to {
        return formula;
    }
    let mut output = String::with_capacity(formula.len());
    let mut source = formula.chars().peekable();
    let mut arrays = 0usize;
    let mut brackets = 0usize;
    let mut word = false;
    let mut digit = false;
    while let Some(character) = source.next() {
        if brackets > 0 {
            output.push(character);
            match character {
                '[' => brackets += 1,
                ']' => brackets -= 1,
                // A structured reference can escape brackets and its escape character.
                '\'' if source.peek().is_some_and(|c| matches!(c, '[' | ']' | '\'')) => {
                    output.extend(source.next());
                }
                _ => {}
            }
            continue;
        }
        let decimal = character == from.decimal
            && !word
            && (digit || source.peek().is_some_and(char::is_ascii_digit));
        let converted = match character {
            '"' | '\'' => {
                output.push(character);
                while let Some(quoted) = source.next() {
                    output.push(quoted);
                    if quoted == character {
                        if source.peek() == Some(&character) {
                            output.extend(source.next());
                        } else {
                            break;
                        }
                    }
                }
                character
            }
            '[' => {
                brackets += 1;
                character
            }
            '{' => {
                arrays += 1;
                character
            }
            '}' => {
                arrays = arrays.saturating_sub(1);
                character
            }
            _ if decimal => to.decimal,
            _ if arrays > 0 && character == from.column => to.column,
            _ if arrays > 0 && character == from.row => to.row,
            _ if arrays == 0 && character == from.list => to.list,
            _ => character,
        };
        if !matches!(character, '"' | '\'') {
            output.push(converted);
        }
        let next_word = character.is_alphabetic()
            || matches!(character, '_' | '$')
            || (word && (character.is_ascii_digit() || character == '.'));
        digit = character.is_ascii_digit() && !word;
        word = next_word;
    }
    output
}

#[cfg(test)]
mod tests {
    use super::super::{WorkbookEventRuntime, WorkbookExecution, WorkbookMacro};
    use super::{Separators, translate};

    #[test]
    fn vba_formula_locale_preserves_quoted_names_strings_and_references() {
        let regional = Separators {
            decimal: ',',
            list: ';',
            column: '\\',
            row: ';',
            axis_letters: ['R', 'C'],
        };
        let canonical =
            r#"=SUM('S''heet;1.2'!R[1]C,0.5,.5,Name.2,Table1[Na',me.2],{1.2,3;4,5},"a,""b")"#;
        let local =
            r#"=SUM('S''heet;1.2'!R[1]C;0,5;,5;Name.2;Table1[Na',me.2];{1,2\3;4\5};"a,""b")"#;
        assert_eq!(regional.localize(canonical.into()), local);
        assert_eq!(
            translate(local.into(), regional, Separators::INVARIANT),
            canonical
        );
    }

    #[test]
    fn vba_formula_locale_round_trips_a1_r1c1_and_variant_arrays() {
        let mut document =
            ibis_doc_model::Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let mut runtime = WorkbookEventRuntime::default();
        runtime.set_regional_test_profile("fr-CA", true);
        let mut runner = WorkbookMacro::load(
            r#"
Option Explicit
Sub Probe()
    Dim formulas As Variant
    Range("A1").Formula2Local = "=SUM(1,25;2,75;SUM({3,5\4,5;5,5\6,5}))"
    Range("A2").Value2 = 8
    Range("B2").FormulaR1C1Local = "=LC[-1]+0,5"
    Range("A3:B3").FormulaLocal = Array("=10,25+0,75", "'=label,1")
    formulas = Range("A3:B3").FormulaLocal
    Debug.Print Range("A1").Formula2, Range("A1").Formula2Local, Range("A1").Value2
    Debug.Print Range("B2").Formula, Range("B2").FormulaR1C1Local, Range("B2").Value2
    Debug.Print formulas(1, 1), formulas(1, 2), Range("A3").Value2
    Range("D1").Formula2R1C1Local = "=SEQUENCE(1;2;LC[-3];0,5)"
    Debug.Print Range("D1").Formula2R1C1, Range("D1").Formula2R1C1Local, Range("E1").Value2
    Debug.Print Application.International(xlUpperCaseRowLetter), Application.International(xlLowerCaseColumnLetter)
    Debug.Print Range("D1").Address(ReferenceStyle:=xlR1C1), Range("D1").AddressLocal(ReferenceStyle:=xlR1C1), Range("D1").AddressLocal
    On Error Resume Next
    Range("A4:B4").Formula2Local = Array("=1", "=1+")
    Debug.Print Err.Number, IsEmpty(Range("A4").Value2)
End Sub
"#,
        )
        .unwrap();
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
            [
                "=SUM(1.25,2.75,SUM({3.5,4.5;5.5,6.5}))\t=SUM(1,25;2,75;SUM({3,5\\4,5;5,5\\6,5}))\t24",
                "=A2+0.5\t=LC[-1]+0,5\t8.5",
                "=10,25+0,75\t=label,1\t11",
                "=SEQUENCE(1,2,RC[-3],0.5)\t=SEQUENCE(1;2;LC[-3];0,5)\t24.5",
                "L\tc",
                "R1C4\tL1C4\t$D$1",
                "1004\tTrue",
            ]
        );
        assert_eq!(document.undo_len(), 1);
        assert!(document.undo());
    }
}
