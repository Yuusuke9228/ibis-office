// SPDX-License-Identifier: AGPL-3.0-only

//! Resolve local form binding references without evaluating expressions or opening files.

use std::sync::{Arc, Weak};

use ibis_calc::formula::{AreaRef, Expr, SheetRef, parse};
use ibis_doc_model::{
    CellValue, Presentation, Sheet, SlideId, Workbook,
    sheet_calc::{sheet_of_slide, worksheet_by_id},
};
use ibis_vba::{HostError, Value};

use super::ListBox;

#[derive(Clone)]
pub(super) struct RowSourceSnapshot {
    origin: SlideId,
    sheet: Weak<Sheet>,
    bounds: [u32; 4],
}

pub(super) fn refresh_rows(
    presentation: &Presentation,
    list: &mut ListBox,
) -> Result<bool, HostError> {
    let Some(snapshot) = &list.row_source_snapshot else {
        return Ok(false);
    };
    let origin = snapshot.origin;
    let address = list.row_source().to_owned();
    update_rows(presentation, origin, &address, list, true)
}

pub(crate) fn populate_rows(
    presentation: &Presentation,
    worksheet: SlideId,
    source: &str,
    list: &mut ListBox,
) -> Result<bool, HostError> {
    update_rows(presentation, worksheet, source, list, false)
}

fn update_rows(
    presentation: &Presentation,
    worksheet: SlideId,
    source: &str,
    list: &mut ListBox,
    refresh: bool,
) -> Result<bool, HostError> {
    if source.is_empty() {
        return if list.row_source().is_empty() {
            Ok(false)
        } else {
            let changed = list.load_source_rows(source, std::iter::empty())?;
            list.set_source_headers(Vec::new());
            list.row_source_snapshot = None;
            Ok(changed)
        };
    }
    let (workbook, index, reference) = local_reference(presentation, worksheet, source)
        .map_err(|error| HostError::new(380, format!("Invalid UserForm RowSource: {error}")))?;
    let entry = &workbook.sheets[index];
    let sheet = entry
        .slide
        .and_then(|id| presentation.slide(id))
        .and_then(sheet_of_slide)
        .or(entry.hidden.as_ref())
        .filter(|_| !entry.other)
        .ok_or_else(|| HostError::new(380, "RowSource worksheet is unavailable"))?;
    let first = reference.start.row.min(reference.end.row);
    let last = reference.start.row.max(reference.end.row);
    let first_column = reference.start.column.min(reference.end.column);
    let last_column = reference.start.column.max(reference.end.column);
    if reference.whole_columns
        || reference.whole_rows
        || last - first >= ListBox::MAX_SOURCE_ROWS as u32
        || last_column - first_column >= ListBox::MAX_SOURCE_COLUMNS as u32
    {
        return Err(HostError::new(
            380,
            "RowSource is outside the form list limits",
        ));
    }
    let bounds = [first, last, first_column, last_column];
    let sheet_ref = Arc::downgrade(sheet);
    if refresh && list.row_source_snapshot.as_ref().is_some_and(|previous| {
        previous.bounds == bounds && previous.sheet.ptr_eq(&sheet_ref)
    }) {
        return Ok(false);
    }
    let changed = list.load_source_matrix(
        source,
        (first..=last).map(|row| {
            (first_column..=last_column)
                .map(
                    |column| match sheet.cell(row, column).map(|cell| &cell.value) {
                        None | Some(CellValue::Empty) => String::new(),
                        Some(CellValue::Text(text)) => text.clone(),
                        Some(CellValue::Number(number)) => number.to_string(),
                        Some(CellValue::Bool(value)) => {
                            if *value { "True" } else { "False" }.into()
                        }
                        Some(CellValue::Error(error)) => error.to_string(),
                    },
                )
                .collect()
        }),
        refresh,
    )?;
    list.row_source_snapshot = Some(RowSourceSnapshot { origin: worksheet, sheet: sheet_ref, bounds });
    let mut remaining_bytes = 256 * 1024;
    let headers = (first_column..=last_column).map(|column| {
        let label = first.checked_sub(1)
            .and_then(|row| sheet.cell(row, column))
            .map_or("", |cell| cell.text.as_str());
        let mut end = label.len().min(remaining_bytes);
        while !label.is_char_boundary(end) { end -= 1; }
        remaining_bytes -= end;
        label[..end].to_owned()
    }).collect();
    list.set_source_headers(headers);
    Ok(refresh || changed)
}

pub(super) fn source_address(value: Value, property: &str) -> Result<String, HostError> {
    match value {
        Value::Text(text) => Ok(text),
        Value::Empty => Ok(String::new()),
        Value::Null => Err(HostError::new(94, "Invalid use of Null")),
        _ => Err(HostError::new(
            13,
            format!("UserForm {property} requires a string"),
        )),
    }
}

pub(crate) fn resolve_cell(
    presentation: &Presentation,
    worksheet: SlideId,
    source: &str,
) -> Result<(SlideId, u32, u32), String> {
    let (workbook, index, reference) = local_reference(presentation, worksheet, source)?;
    if reference.whole_rows
        || reference.whole_columns
        || reference.start.row != reference.end.row
        || reference.start.column != reference.end.column
    {
        return Err("The binding requires a single cell".into());
    }
    let entry = &workbook.sheets[index];
    let id = entry
        .worksheet_id()
        .filter(|&id| !entry.other && worksheet_by_id(presentation, id).is_some())
        .ok_or("The binding requires an available worksheet")?;
    Ok((id, reference.start.row, reference.start.column))
}

fn local_reference<'a>(
    presentation: &'a Presentation,
    worksheet: SlideId,
    source: &str,
) -> Result<(&'a Workbook, usize, AreaRef), String> {
    let workbook = presentation
        .workbook
        .as_deref()
        .ok_or("Workbook is unavailable")?;
    let context = workbook
        .sheets
        .iter()
        .position(|sheet| !sheet.other && sheet.worksheet_id() == Some(worksheet))
        .ok_or("Worksheet is unavailable")?;
    let (reference, context) = resolve(workbook, context, source)?;
    let index = sheet_index(workbook, context, reference.sheet.as_ref())?;
    Ok((workbook, index, reference))
}

fn resolve(workbook: &Workbook, context: usize, source: &str) -> Result<(AreaRef, usize), String> {
    let expr = parse_source(source)?;
    match expr {
        Expr::Ref(reference) => Ok((reference, context)),
        Expr::Name { sheet, name } => {
            let scope = sheet_index(workbook, context, sheet.as_ref())?;
            let name = name.to_lowercase();
            let definition = workbook
                .names
                .iter()
                .filter(|entry| {
                    entry.name.to_lowercase() == name
                        && (entry.sheet.is_none() || entry.sheet == Some(scope))
                })
                .max_by_key(|entry| entry.sheet.is_some())
                .ok_or("The binding's defined name is unavailable")?;
            let Expr::Ref(reference) = parse_source(&definition.formula)? else {
                return Err("The binding's name must refer directly to one absolute range".into());
            };
            if !reference.start.row_fixed
                || !reference.end.row_fixed
                || !reference.start.column_fixed
                || !reference.end.column_fixed
            {
                return Err("The binding's name must refer directly to one absolute range".into());
            }
            Ok((reference, definition.sheet.unwrap_or(scope)))
        }
        _ => Err("The binding must be a local A1 reference or defined name".into()),
    }
}

fn parse_source(source: &str) -> Result<Expr, String> {
    let source = source.trim();
    if source.len() > 4096 {
        return Err("The binding reference is too long".into());
    }
    parse(source.strip_prefix('=').unwrap_or(source))
        .map_err(|_| "The binding reference is invalid".into())
}

fn sheet_index(
    workbook: &Workbook,
    context: usize,
    sheet: Option<&SheetRef>,
) -> Result<usize, String> {
    let Some(sheet) = sheet else {
        return Ok(context);
    };
    if sheet.book.is_some() || sheet.path.is_some() || sheet.last.is_some() {
        return Err("The binding must refer to one local worksheet".into());
    }
    workbook
        .sheet_index(&sheet.first)
        .ok_or_else(|| "The binding worksheet is unavailable".into())
}

#[cfg(test)]
mod tests {
    use super::*;
    use ibis_doc_model::Document;

    #[test]
    fn vba_form_control_source_resolves_hidden_worksheet_identity() {
        let opened =
            ibis_formats::open(ibis_formats::blank_file(ibis_formats::Kind::Workbook).unwrap())
                .unwrap();
        let mut document = Document::new(opened.presentation);
        let anchor = document.presentation().slides[0].id;
        let result = super::super::run_workbook_macro(
            &mut document,
            anchor,
            r#"
Sub Main()
    Dim sheet As Worksheet
    Dim allTabs As Excel.Sheets, entry As Object
    Set allTabs = ThisWorkbook.Sheets
    Set sheet = allTabs.Add(After:=Worksheets(1))
    sheet.Name = "HiddenData"
    sheet.Range("B2").Value = "hidden text"
    Names.Add Name:="HiddenBinding", RefersTo:="=HiddenData!$B$2"
    sheet.Visible = xlSheetVeryHidden
    Debug.Print allTabs.Count, Sheets(Index:=2) Is sheet, allTabs.Item("hiddendata") Is sheet
    For Each entry In Application.Sheets
        Debug.Print entry.Name
    Next
End Sub
"#,
            "Main",
            &[],
        )
        .unwrap();
        assert_eq!(
            result.immediate_output,
            ["2\tTrue\tTrue", "Sheet1", "HiddenData"]
        );
        let presentation = document.presentation();
        let (hidden, row, column) = resolve_cell(presentation, anchor, "HiddenBinding").unwrap();
        assert!(presentation.slide(hidden).is_none());
        assert_eq!((row, column), (1, 1));
        assert_eq!(
            resolve_cell(presentation, hidden, "B2").unwrap(),
            (hidden, 1, 1)
        );
        assert_eq!(
            worksheet_by_id(presentation, hidden)
                .unwrap()
                .cell(row, column)
                .unwrap()
                .value,
            CellValue::Text("hidden text".into()),
        );
        let saved = opened
            .source
            .save(presentation, Default::default())
            .unwrap();
        let reopened = ibis_formats::open(saved).unwrap();
        let mut document = Document::new(reopened.presentation);
        let anchor = document.presentation().slides[0].id;
        assert_eq!(
            document.presentation().workbook.as_ref().unwrap().sheets[1].state,
            ibis_doc_model::SheetState::VeryHidden
        );
        let result = super::super::run_workbook_macro(
            &mut document,
            anchor,
            r#"
Sub RestoreVisibility()
    Dim sheet As Worksheet
    Set sheet = Worksheets("HiddenData")
    Debug.Print sheet.Visible, sheet.Range("B2").Value2
    sheet.Visible = xlSheetHidden
    Debug.Print sheet.Visible
    sheet.Visible = True
    Debug.Print sheet.Visible, sheet Is Worksheets("HiddenData"), sheet.Range("B2").Value2
    On Error Resume Next
    sheet.Visible = 3
    Debug.Print Err.Number, sheet.Visible
End Sub
"#,
            "RestoreVisibility",
            &[],
        )
        .unwrap();
        assert_eq!(
            result.immediate_output,
            ["2	hidden text", "0", "-1	True	hidden text", "1004	-1"]
        );
        assert!(document.undo());
        assert_eq!(
            document.presentation().workbook.as_ref().unwrap().sheets[1].state,
            ibis_doc_model::SheetState::VeryHidden
        );
    }
}
