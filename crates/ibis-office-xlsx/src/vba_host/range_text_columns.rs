// SPDX-License-Identifier: AGPL-3.0-only

use std::collections::BTreeMap;

use ibis_calc::input::{DateOrder, ImportNumberOptions};
use ibis_doc_model::{
    CellInput, CellValue, Command, SheetCommand, StyleChange, sheet::ranges_from_cells,
};
use ibis_vba::{HostError, Value};

use crate::{
    import_text::ColumnType,
    text_columns::{Split, convert_parts, split_text},
};

use super::{
    MAX_CELL_TEXT_BYTES, MAX_CELL_WRITES, MAX_COLUMN, MAX_ROW, RangeObject, RangeView,
    WorksheetHost, address_flag, ensure_writable, range_geometry_argument,
};

pub(super) const PARAMETERS: &[&str] = &[
    "destination",
    "datatype",
    "textqualifier",
    "consecutivedelimiter",
    "tab",
    "semicolon",
    "comma",
    "space",
    "other",
    "otherchar",
    "fieldinfo",
    "decimalseparator",
    "thousandsseparator",
    "trailingminusnumbers",
];

pub(super) fn constant(name: &str) -> Option<i32> {
    Some(match name {
        "xlmacintosh" | "xldelimited" | "xltextqualifierdoublequote" | "xlgeneralformat" => 1,
        "xlwindows" | "xlfixedwidth" | "xltextqualifiersinglequote" | "xltextformat" => 2,
        "xlmsdos" | "xlmdyformat" => 3,
        "xldmyformat" => 4,
        "xlymdformat" => 5,
        "xlmydformat" => 6,
        "xldymformat" => 7,
        "xlydmformat" => 8,
        "xlskipcolumn" => 9,
        "xlemdformat" => 10,
        "xltextqualifiernone" => -4142,
        _ => return None,
    })
}

impl WorksheetHost<'_> {
    pub(super) fn text_to_columns(
        &mut self,
        source: &RangeObject,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if arguments.len() > PARAMETERS.len() {
            return Err(HostError::new(
                450,
                "Too many Range.TextToColumns arguments",
            ));
        }
        let [area] = source.areas.as_ref() else {
            return Err(HostError::new(
                1004,
                "TextToColumns requires a single source column",
            ));
        };
        if area.first_column != area.last_column {
            return Err(HostError::new(
                1004,
                "TextToColumns requires a single source column",
            ));
        }
        let worksheet = source.worksheet;
        let destination = match arguments.first() {
            None | Some(Value::Missing) => *area,
            Some(Value::Object(handle)) => {
                let range = self.range(*handle)?;
                match range.areas.as_ref() {
                    [area] if range.worksheet == worksheet && range.view != RangeView::Areas => {
                        *area
                    }
                    _ => {
                        return Err(HostError::new(
                            1004,
                            "TextToColumns requires a destination on its source worksheet",
                        ));
                    }
                }
            }
            Some(Value::Nothing) => {
                return Err(HostError::new(91, "TextToColumns destination is Nothing"));
            }
            _ => {
                return Err(HostError::new(
                    13,
                    "TextToColumns destination must be a Range",
                ));
            }
        };
        let numbers = number_options(arguments, self.ranges.number_separators.input(self))?;
        let fixed = match range_geometry_argument(arguments.get(1))?.unwrap_or(1) {
            1 => false,
            2 => true,
            _ => return Err(HostError::new(1004, "Invalid TextToColumns data type")),
        };
        let fields = field_info(
            arguments.get(10),
            fixed,
            ibis_vba::Host::supports_taiwanese_era_dates(self),
        )?;
        let (split, fixed_types) = if fixed {
            if fields
                .first_key_value()
                .is_none_or(|(&position, _)| position != 0)
            {
                return Err(HostError::new(
                    1004,
                    "Fixed-width FieldInfo must start at position zero",
                ));
            }
            (
                Split::Fixed(fields.keys().skip(1).copied().collect()),
                fields.values().copied().collect::<Vec<_>>(),
            )
        } else {
            (delimited(arguments)?, Vec::new())
        };
        let sheet = self.sheet(worksheet)?;
        if sheet.protection.is_some() {
            return Err(HostError::new(
                1004,
                "TextToColumns cannot change a protected worksheet",
            ));
        }
        let date1904 = self
            .staged
            .presentation()
            .workbook
            .as_ref()
            .is_some_and(|book| book.date1904);
        let mut bytes = 0;
        let mut edits = Vec::new();
        let mut formats = BTreeMap::<String, Vec<_>>::new();
        for cell in sheet.cells_in_rows(area.first_row, area.last_row) {
            if cell.column != area.first_column || cell.value.is_empty() {
                continue;
            }
            let CellValue::Text(text) = &cell.value else {
                continue;
            };
            bytes += text.len();
            if bytes > MAX_CELL_TEXT_BYTES - self.text_bytes
                || text.encode_utf16().take(32_768).count() > 32_767
            {
                return Err(HostError::new(28, "VBA text column limit exceeded"));
            }
            let (parts, types): (Vec<_>, Vec<_>) = split_text(text, &split)
                .into_iter()
                .enumerate()
                .filter_map(|(index, text)| {
                    let kind = if fixed {
                        fixed_types.get(index)
                    } else {
                        fields.get(&(index + 1))
                    }
                    .copied()
                    .unwrap_or(ColumnType::Standard);
                    (kind != ColumnType::Skip).then_some((text, kind))
                })
                .unzip();
            if parts.is_empty() {
                continue;
            }
            let row = destination.first_row + (cell.row - area.first_row);
            let last_column = u64::from(destination.first_column) + parts.len() as u64 - 1;
            if row > MAX_ROW || last_column > u64::from(MAX_COLUMN) {
                return Err(HostError::new(
                    1004,
                    "TextToColumns results exceed the worksheet",
                ));
            }
            if parts.len() > MAX_CELL_WRITES - self.writes - edits.len() {
                return Err(HostError::new(28, "VBA text column limit exceeded"));
            }
            let (row_edits, row_formats) = convert_parts(
                &parts,
                &types,
                ColumnType::Standard,
                row,
                destination.first_column,
                None,
                date1904,
                Some(sheet),
                numbers,
            );
            for edit in &row_edits {
                ensure_writable(sheet, edit.row, edit.column)?;
                if sheet.merge_at(edit.row, edit.column).is_some()
                    || sheet
                        .tables
                        .iter()
                        .any(|table| table.range.contains_cell(edit.row, edit.column))
                    || sheet.pivots.iter().any(|pivot| {
                        crate::pivot_protect::area(pivot).contains_cell(edit.row, edit.column)
                    })
                    || sheet
                        .data_tables
                        .iter()
                        .any(|table| table.range.contains_cell(edit.row, edit.column))
                {
                    return Err(HostError::new(
                        1004,
                        "TextToColumns cannot overwrite structured worksheet cells",
                    ));
                }
                if self.display_alerts
                    && !area.contains_cell(edit.row, edit.column)
                    && sheet
                        .cell(edit.row, edit.column)
                        .is_some_and(|prior| !prior.value.is_empty() || prior.formula.is_some())
                {
                    return Err(HostError::new(
                        1004,
                        "TextToColumns requires confirmation to replace data",
                    ));
                }
                if let CellInput::Formula(formula) = &edit.input {
                    ibis_calc::formula::parse(formula)
                        .map_err(|_| HostError::new(1004, "Invalid worksheet formula"))?;
                }
            }
            edits.extend(row_edits);
            for (area, format) in row_formats {
                formats
                    .entry(format)
                    .or_default()
                    .push((area.first_row, area.first_column));
            }
        }
        if edits.is_empty() {
            return Err(HostError::new(
                1004,
                "TextToColumns found no imported fields",
            ));
        }
        let targets = ranges_from_cells(edits.iter().map(|edit| (edit.row, edit.column)).collect());
        let formats = formats
            .into_iter()
            .map(|(code, cells)| {
                Command::Sheet(SheetCommand::SetFormat {
                    sheet: worksheet,
                    ranges: ranges_from_cells(cells),
                    change: StyleChange::NumberFormat(code),
                })
            })
            .collect();
        self.apply_cell_edits(worksheet, Some(&targets), edits, bytes, formats)?;
        Ok(Some(Value::Empty))
    }
}

pub(super) fn number_options(
    arguments: &[Value],
    application: Option<ImportNumberOptions>,
) -> Result<Option<ImportNumberOptions>, HostError> {
    let separator = |index| match arguments.get(index) {
        None | Some(Value::Missing) => Ok(None),
        Some(Value::Text(text)) => {
            let mut chars = text.chars();
            let Some(separator) = chars.next().filter(|character| {
                !character.is_ascii_digit()
                    && !character.is_control()
                    && !matches!(character, '+' | '-' | '(' | ')' | '%' | 'E' | 'e')
            }) else {
                return Err(HostError::new(
                    1004,
                    "TextToColumns needs a number separator",
                ));
            };
            if chars.next().is_some() {
                return Err(HostError::new(
                    1004,
                    "A number separator must be one character",
                ));
            }
            Ok(Some(separator))
        }
        _ => Err(HostError::new(13, "A number separator must be text")),
    };
    let decimal = separator(11)?;
    let group = separator(12)?;
    let trailing_minus = address_flag(arguments.get(13), false)?;
    if decimal.is_some_and(char::is_whitespace) {
        return Err(HostError::new(
            1004,
            "A decimal separator cannot be whitespace",
        ));
    }
    Ok(
        (decimal.is_some() || group.is_some() || trailing_minus || application.is_some()).then_some(ImportNumberOptions {
            decimal: decimal.unwrap_or_else(|| application.map_or('.', |options| options.decimal)),
            group: group.unwrap_or_else(|| application.map_or(',', |options| options.group)),
            trailing_minus,
        }),
    )
}

pub(super) fn delimited(arguments: &[Value]) -> Result<Split, HostError> {
    let quote = match range_geometry_argument(arguments.get(2))?.unwrap_or(1) {
        1 => Some('"'),
        2 => Some('\''),
        -4142 => None,
        _ => return Err(HostError::new(1004, "Invalid TextToColumns text qualifier")),
    };
    let mut delimiters = Vec::new();
    for (index, delimiter) in (4..=7).zip(['\t', ';', ',', ' ']) {
        if address_flag(arguments.get(index), false)? {
            delimiters.push(delimiter);
        }
    }
    if address_flag(arguments.get(8), false)? {
        let delimiter = match arguments.get(9) {
            Some(Value::Text(text)) => text.chars().next(),
            _ => None,
        }
        .ok_or_else(|| {
            HostError::new(1004, "TextToColumns requires OtherChar when Other is True")
        })?;
        delimiters.push(delimiter);
    }
    Ok(Split::Delimited {
        delimiters,
        consecutive: address_flag(arguments.get(3), false)?,
        quote,
    })
}

pub(super) fn field_info(
    value: Option<&Value>,
    fixed: bool,
    taiwanese_era: bool,
) -> Result<BTreeMap<usize, ColumnType>, HostError> {
    let mut fields = BTreeMap::new();
    let array = match value {
        None | Some(Value::Missing) => return Ok(fields),
        Some(Value::Array(array)) => array,
        _ => {
            return Err(HostError::new(
                13,
                "TextToColumns FieldInfo must be a VBA array",
            ));
        }
    };
    let [(first, last)] = *array.bounds() else {
        return Err(HostError::new(
            1004,
            "TextToColumns FieldInfo must contain format pairs",
        ));
    };
    if (i64::from(last) - i64::from(first) + 1) > i64::from(MAX_COLUMN + 1) {
        return Err(HostError::new(28, "Too many TextToColumns fields"));
    }
    for index in first..=last {
        let invalid_pair =
            || HostError::new(1004, "TextToColumns FieldInfo needs two-element pairs");
        let Some(Value::Array(pair)) = array.value_at(&[index]) else {
            return Err(invalid_pair());
        };
        let [(first, last)] = *pair.bounds() else {
            return Err(invalid_pair());
        };
        if i64::from(last) - i64::from(first) != 1 {
            return Err(invalid_pair());
        }
        let position = range_geometry_argument(pair.value_at(&[first]).as_ref())?
            .filter(|&position| position >= i64::from(!fixed))
            .map(|position| position as usize)
            .ok_or_else(invalid_pair)?;
        let kind = match range_geometry_argument(pair.value_at(&[last]).as_ref())? {
            Some(1) => ColumnType::Standard,
            Some(2) => ColumnType::Text,
            Some(3) => ColumnType::Date(DateOrder::Mdy),
            Some(4) => ColumnType::Date(DateOrder::Dmy),
            Some(5) => ColumnType::Date(DateOrder::Ymd),
            Some(6) => ColumnType::Date(DateOrder::Myd),
            Some(7) => ColumnType::Date(DateOrder::Dym),
            Some(8) => ColumnType::Date(DateOrder::Ydm),
            Some(9) => ColumnType::Skip,
            Some(10) if taiwanese_era && !fixed => ColumnType::Date(DateOrder::Emd),
            _ => {
                return Err(HostError::new(
                    1004,
                    "Unsupported TextToColumns field format",
                ));
            }
        };
        if fields.insert(position, kind).is_some() {
            return Err(HostError::new(
                1004,
                "Duplicate TextToColumns field position",
            ));
        }
    }
    Ok(fields)
}

#[cfg(test)]
mod tests {
    use crate::vba_host::{WorkbookEventRuntime, WorkbookMacro, run_workbook_macro};
    use ibis_doc_model::Document;
    use ibis_formats::{Kind, blank_file, open};

    #[test]
    fn vba_text_to_columns_resolves_taiwanese_era_dates_under_the_taiwan_locale() {
        let source = r#"
Sub Seed()
    Range("A1").Value2 = "id;91/08/02"
    Range("A2").Value2 = "id;民國113年2月29日"
    Range("A3").Value2 = "id;112/02/29"
End Sub
Sub Convert()
    Range("A1:A3").TextToColumns Destination:=Range("C1"), Semicolon:=True, FieldInfo:=Array(Array(2, xlEMDFormat), Array(1, xlSkipColumn))
    Debug.Print Year(Range("C1").Value), Month(Range("C1").Value), Day(Range("C1").Value)
    Debug.Print Year(Range("C2").Value), Day(Range("C2").Value), Range("C3").Value2
End Sub
"#;
        let mut document = Document::new(ibis_formats::blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let mut runner = WorkbookMacro::load(source).unwrap();
        runner.invoke(&mut document, worksheet, "Seed", &[]).unwrap();
        let runtime = WorkbookEventRuntime::for_runner(&runner);
        runtime.set_regional_test_profile("zh-CN", false);
        assert!(runner.invoke(&mut document, worksheet, "Convert", &[]).is_err());
        runtime.set_regional_test_profile("zh-Hant-TW", false);
        let result = runner.invoke(&mut document, worksheet, "Convert", &[]).unwrap();
        assert_eq!(result.immediate_output, ["2002\t8\t2", "2024\t29\t112/02/29"]);
    }

    #[test]
    fn vba_text_to_columns_splits_delimited_and_fixed_width_fields_with_save_and_undo() {
        let opened = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(opened.presentation);
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Option Explicit
Sub Seed()
    Range("A2").Value2 = "001,""north,east"",37,2/4/2024"
    Range("A3").Value2 = "006,west,A,3/5/2024"
    Range("A6").Value2 = "ABC  xx  0042"
    Range("A7").Value2 = "left||right"
End Sub
Sub Convert()
    Range("A2:A3").TextToColumns Destination:=Range("D2:E4"), DataType:=xlDelimited, Comma:=True, FieldInfo:=Array(Array(4, xlDMYFormat), Array(3, xlSkipColumn), Array(1, xlTextFormat))
    Range("A6").TextToColumns Range("D6"), xlFixedWidth, FieldInfo:=Array(Array(9, xlGeneralFormat), Array(0, xlTextFormat), Array(5, xlSkipColumn))
    Range("A7").TextToColumns Destination:=Range("D7"), Other:=True, OtherChar:="|ignored", ConsecutiveDelimiter:=True
End Sub
Sub ReadFields()
    Debug.Print Range("D2").Value2, VarType(Range("D2").Value2), Range("E2").Value2, Month(Range("F2").Value), Day(Range("F2").Value)
    Debug.Print Range("D3").Value2, Range("E3").Value2, Month(Range("F3").Value)
    Debug.Print Range("D6").Value2, Range("E6").Value2, Range("D7").Value2, Range("E7").Value2, Range("A7").Value2
End Sub
"#;
        let run = |doc: &mut Document, sheet, name: &str| {
            run_workbook_macro(doc, sheet, source, name, &[])
                .unwrap()
                .immediate_output
        };
        run(&mut document, sheet, "Seed");
        let undo = document.undo_len();
        run(&mut document, sheet, "Convert");
        let expected = [
            "001\t8\tnorth,east\t4\t2",
            "006\twest\t5",
            "ABC\t42\tleft\tright\tleft||right",
        ];
        assert_eq!(run(&mut document, sheet, "ReadFields"), expected);
        let saved = opened
            .source
            .save(document.presentation(), Default::default())
            .unwrap();
        let mut reopened = Document::new(open(saved).unwrap().presentation);
        let reopened_sheet = reopened.presentation().slides[0].id;
        assert_eq!(run(&mut reopened, reopened_sheet, "ReadFields"), expected);
        assert_eq!(document.undo_len(), undo + 1);
        assert!(document.undo());
        let sheet =
            ibis_doc_model::sheet_calc::sheet_of_slide(&document.presentation().slides[0]).unwrap();
        assert!(sheet.cell(1, 3).is_none());
        assert_eq!(
            sheet.cell(1, 0).unwrap().text,
            "001,\"north,east\",37,2/4/2024"
        );
    }

    #[test]
    fn vba_text_to_columns_rejects_unsafe_targets_before_any_output_change() {
        let opened = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(opened.presentation);
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Option Explicit
Sub Seed()
    Range("A2").Value2 = "1,2"
    Range("E2").Value2 = "Preserve"
End Sub
Sub Reject()
    On Error Resume Next
    Range("A2").TextToColumns Destination:=Range("D2"), Comma:=True
    Debug.Print Err.Number, IsEmpty(Range("D2").Value2), Range("E2").Value2
    Err.Clear
    Range("A2").TextToColumns Destination:=Range("XFD2"), Comma:=True
    Debug.Print Err.Number, IsEmpty(Range("XFD2").Value2)
    Err.Clear
    Range("A2").TextToColumns Comma:=True, FieldInfo:=Array(Array(1, 2, 3))
    Debug.Print Err.Number, Range("A2").Value2
End Sub
Sub Confirm()
    Application.DisplayAlerts = False
    Range("A2").TextToColumns Destination:=Range("D2"), Comma:=True
    Debug.Print Range("D2").Value2, Range("E2").Value2
End Sub
"#;
        let run = |doc: &mut Document, name: &str| {
            run_workbook_macro(doc, sheet, source, name, &[])
                .unwrap()
                .immediate_output
        };
        run(&mut document, "Seed");
        let undo = document.undo_len();
        assert_eq!(
            run(&mut document, "Reject"),
            ["1004\tTrue\tPreserve", "1004\tTrue", "1004\t1,2"]
        );
        assert_eq!(document.undo_len(), undo);
        assert_eq!(run(&mut document, "Confirm"), ["1\t2"]);
    }

    #[test]
    fn vba_text_to_columns_respects_explicit_separators_and_trailing_negative_fields() {
        let opened = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(opened.presentation);
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Option Explicit
Sub Convert()
    Range("A2").Value2 = "123.123,45;123 123.45;42-;002"
    Range("A3").Value2 = "123.123,45;123,45;42-"
    Range("A4").Value2 = "123 123.45;1,234.5;10.5%"
    Range("A2").TextToColumns Destination:=Range("D2"), Semicolon:=True, DecimalSeparator:=",", ThousandsSeparator:=".", TrailingMinusNumbers:=True, FieldInfo:=Array(Array(4, xlTextFormat))
    Range("A3").TextToColumns Destination:=Range("D3"), Semicolon:=True, DecimalSeparator:=",", ThousandsSeparator:=","
    Range("A4").TextToColumns Destination:=Range("D4"), Semicolon:=True, DecimalSeparator:=".", ThousandsSeparator:=" "
    Debug.Print Range("D2").Value2, VarType(Range("D2").Value2), Range("E2").Value2, Range("F2").Value2, Range("G2").Value2
    Debug.Print Range("D3").Value2, VarType(Range("D3").Value2), Range("E3").Value2, Range("F3").Value2, VarType(Range("F3").Value2)
    Debug.Print Range("D4").Value2, Range("E4").Value2, VarType(Range("E4").Value2), Range("F4").Value2, Range("F4").NumberFormat
End Sub
"#;
        let result = run_workbook_macro(&mut document, sheet, source, "Convert", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "123123.45\t5\t123 123.45\t-42\t002",
                "123.123,45\t8\t123.45\t42-\t8",
                "123123.45\t1,234.5\t8\t0.105\t0.00%",
            ]
        );
    }
}
