// SPDX-License-Identifier: AGPL-3.0-only

use ibis_calc::formula::{formula_from_r1c1, formula_to_r1c1, parse, rewrite_references};
use ibis_vba::{HostError, Value};

use super::{WorksheetHost, range_count, range_geometry_argument};

pub(super) const PARAMETERS: &[&str] = &[
    "formula",
    "fromreferencestyle",
    "toreferencestyle",
    "toabsolute",
    "relativeto",
];

#[derive(Clone, Copy, PartialEq, Eq)]
enum Style {
    A1,
    R1C1,
}

impl Style {
    fn bind(value: Option<&Value>) -> Result<Option<Self>, HostError> {
        Ok(match range_geometry_argument(value)? {
            None => None,
            Some(1) => Some(Self::A1),
            Some(-4150) => Some(Self::R1C1),
            _ => return Err(HostError::new(1004, "Invalid formula reference style")),
        })
    }
}

impl WorksheetHost<'_> {
    pub(super) fn convert_formula(&self, arguments: &[Value]) -> Result<Value, HostError> {
        if arguments.len() > PARAMETERS.len() {
            return Err(HostError::new(
                450,
                "ConvertFormula takes at most five arguments",
            ));
        }
        let unavailable = || HostError::new(1004, "Excel could not convert the formula");
        let source = match arguments.first() {
            Some(Value::Text(text)) => text,
            None | Some(Value::Missing) => return Err(HostError::new(449, "Formula is required")),
            _ => return Err(HostError::new(13, "Formula must be a string")),
        };
        if source.encode_utf16().count() > 255 {
            return Err(unavailable());
        }
        let expression = source.strip_prefix('=').ok_or_else(unavailable)?;
        let from = Style::bind(arguments.get(1))?
            .ok_or_else(|| HostError::new(449, "FromReferenceStyle is required"))?;
        let to = Style::bind(arguments.get(2))?.unwrap_or(from);
        let absolute = match range_geometry_argument(arguments.get(3))? {
            None => None,
            Some(1) => Some((true, true)),
            Some(2) => Some((true, false)),
            Some(3) => Some((false, true)),
            Some(4) => Some((false, false)),
            _ => return Err(HostError::new(1004, "Invalid formula reference type")),
        };
        let anchor = match arguments.get(4) {
            None | Some(Value::Missing) => self
                .selection
                .as_ref()
                .map_or((0, 0), |selection| (selection.row, selection.column)),
            Some(Value::Object(handle)) => {
                let range = self.range(*handle)?;
                let [area] = &*range.areas else {
                    return Err(unavailable());
                };
                if range_count(*area) != 1 {
                    return Err(unavailable());
                }
                (area.first_row, area.first_column)
            }
            _ => return Err(HostError::new(13, "RelativeTo must be a single-cell Range")),
        };

        let a1 = if from == Style::R1C1 {
            formula_from_r1c1(expression, anchor).ok_or_else(unavailable)?
        } else {
            expression.to_owned()
        };
        parse(&a1).map_err(|_| unavailable())?;
        if from == to && absolute.is_none() {
            return Ok(Value::Text(source.clone()));
        }
        let a1 = if let Some((row_fixed, column_fixed)) = absolute {
            rewrite_references(&a1, |reference| {
                let mut reference = reference.clone();
                for corner in [&mut reference.start, &mut reference.end] {
                    corner.row_fixed = row_fixed;
                    corner.column_fixed = column_fixed;
                }
                Some(reference)
            })
        } else {
            a1
        };
        let result = if to == Style::R1C1 {
            formula_to_r1c1(&a1, Some(anchor)).ok_or_else(unavailable)?
        } else {
            a1
        };
        Ok(Value::Text(format!("={result}")))
    }
}

#[cfg(test)]
mod tests {
    use ibis_doc_model::Document;
    use ibis_formats::{Kind, blank_file, open};

    use crate::vba_host::run_workbook_macro;

    #[test]
    fn vba_converts_formula_reference_styles_and_fixed_axes_without_editing_cells() {
        let original = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut workbook = Document::new(original.presentation);
        let sheet = workbook.presentation().slides[0].id;
        let output = run_workbook_macro(
            &mut workbook,
            sheet,
            r#"
Sub Probe()
    Debug.Print Application.ConvertFormula("=SUM(R10C2:R15C2)", xlR1C1, xlA1)
    Debug.Print Application.ConvertFormula(RelativeTo:=Range("C3"), _
        Formula:="=A1+$B2+C$3+$D$4", FromReferenceStyle:=xlA1, ToReferenceStyle:=xlR1C1)
    Debug.Print Application.ConvertFormula("=A1+B2", xlA1, , xlRelRowAbsColumn)
    Debug.Print Application.ConvertFormula("=R[-1]C[1]+RC1", xlR1C1, , xlAbsolute, Range("C3"))
    Debug.Print Application.ConvertFormula("=""B2""&B2", xlA1, , xlAbsolute)
    Debug.Print Application.ConvertFormula("=SUM(A:A,2:2)", xlA1, , xlAbsolute)
    On Error Resume Next
    Debug.Print Application.ConvertFormula("=A1", xlA1, xlR1C1, , Range("A1:A2"))
    Debug.Print Err.Number
    Err.Clear
    Debug.Print Application.ConvertFormula("=A1+" & String$(252, "0"), xlA1)
    Debug.Print Err.Number
End Sub
"#,
            "Probe",
            &[],
        )
        .unwrap();
        assert_eq!(
            output.immediate_output,
            [
                "=SUM($B$10:$B$15)",
                "=R[-2]C[-2]+R[-1]C2+R3C+R4C4",
                "=$A1+$B2",
                "=R2C4+R3C1",
                r#"="B2"&$B$2"#,
                "=SUM($A:$A,$2:$2)",
                "1004",
                "1004",
            ]
        );
        assert!(!workbook.is_dirty());
    }
}
