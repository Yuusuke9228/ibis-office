// SPDX-License-Identifier: AGPL-3.0-only

use std::collections::BTreeMap;

use ibis_doc_model::sheet_command::{
    consolidation_external_reference, consolidation_external_sheet,
};
use ibis_doc_model::{
    CellRange, CellValue, Command, ConsolidateFunction, DataConsolidate, ExternalBook,
    ExternalSheet, SheetCommand,
};
use ibis_vba::{HostError, Value, VbaArray};

use super::{
    MAX_CELL_WRITES, MAX_RANGE_OBJECTS, RangeObject, WorksheetHost, address_flag, ensure_writable,
    range_count, range_geometry_argument,
};

pub(super) const PARAMETERS: &[&str] =
    &["sources", "function", "toprow", "leftcolumn", "createlinks"];

const FUNCTIONS: &[(ConsolidateFunction, i32)] = &[
    (ConsolidateFunction::Sum, -4157),
    (ConsolidateFunction::Average, -4106),
    (ConsolidateFunction::Count, -4112),
    (ConsolidateFunction::CountNums, -4113),
    (ConsolidateFunction::Max, -4136),
    (ConsolidateFunction::Min, -4139),
    (ConsolidateFunction::Product, -4149),
    (ConsolidateFunction::StdDev, -4155),
    (ConsolidateFunction::StdDevp, -4156),
    (ConsolidateFunction::Var, -4164),
    (ConsolidateFunction::Varp, -4165),
];

pub(super) fn function_from_code(code: i64) -> Option<ConsolidateFunction> {
    FUNCTIONS.iter().find(|(_, value)| i64::from(*value) == code).map(|(function, _)| *function)
}

fn function_code(function: ConsolidateFunction) -> i32 {
    FUNCTIONS
        .iter()
        .find(|(kind, _)| *kind == function)
        .expect("consolidation function code")
        .1
}

pub(super) fn worksheet_consolidation_member(
    settings: Option<&ibis_doc_model::DataConsolidate>,
    name: &str,
) -> Result<Value, HostError> {
    let values = match name {
        "consolidationfunction" => {
            return Ok(Value::Long(function_code(
                settings.map_or(ConsolidateFunction::Sum, |settings| settings.function),
            )));
        }
        "consolidationoptions" => settings
            .map_or([false; 3], |settings| {
                [settings.top_labels, settings.left_labels, settings.link]
            })
            .into_iter()
            .map(Value::Boolean)
            .collect::<Vec<_>>(),
        "consolidationsources" => {
            let Some(settings) = settings.filter(|s| !s.data_refs.is_empty()) else {
                return Ok(Value::Empty);
            };
            if settings.data_refs.len() > MAX_RANGE_OBJECTS {
                return Err(HostError::new(
                    28,
                    "VBA consolidation source limit exceeded",
                ));
            }
            settings
                .data_refs
                .iter()
                .map(|reference| {
                    let address = ibis_formats::parse_ref(reference)
                        .and_then(|(sheet, area)| {
                            let absolute = ibis_formats::format_ref(&sheet, area);
                            ibis_calc::formula::formula_to_r1c1(&absolute, None)
                        })
                        .unwrap_or_else(|| reference.clone());
                    Value::Text(address)
                })
                .collect()
        }
        _ => unreachable!("worksheet consolidation member"),
    };
    let bounds = vec![(1, values.len() as i32)];
    VbaArray::from_automation_values(bounds, values)
        .map(|array| Value::Array(Box::new(array)))
        .ok_or_else(|| HostError::new(1004, "Invalid worksheet consolidation settings"))
}

impl WorksheetHost<'_> {
    pub(super) fn consolidate_range(
        &mut self,
        range: &RangeObject,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let invalid = || HostError::new(1004, "Invalid Range.Consolidate source or destination");
        if arguments.len() > PARAMETERS.len() {
            return Err(HostError::new(
                450,
                "Range.Consolidate takes at most five arguments",
            ));
        }
        let [area] = range.areas.as_ref() else {
            return Err(invalid());
        };
        let target = self.sheet(range.worksheet)?;
        let previous = target.data_consolidate.as_ref();
        let mut data_refs = match arguments.first() {
            None | Some(Value::Missing) => previous
                .filter(|settings| !settings.data_refs.is_empty())
                .map(|settings| settings.data_refs.clone())
                .ok_or_else(invalid)?,
            Some(Value::Array(array)) => {
                let [(first, last)] = array.bounds() else {
                    return Err(invalid());
                };
                let count = i64::from(*last) - i64::from(*first) + 1;
                if !(1..=MAX_RANGE_OBJECTS as i64).contains(&count) {
                    return Err(invalid());
                }
                (*first..=*last)
                    .map(|index| {
                        let Some(Value::Text(reference)) = array.value_at(&[index]) else {
                            return Err(HostError::new(
                                13,
                                "Consolidation sources must be worksheet addresses",
                            ));
                        };
                        ibis_calc::formula::r1c1_reference_to_a1(reference.trim(), None)
                            .ok_or_else(invalid)
                    })
                    .collect::<Result<Vec<_>, _>>()?
            }
            _ => {
                return Err(HostError::new(
                    13,
                    "Range.Consolidate requires an array of sources",
                ));
            }
        };
        let function = match range_geometry_argument(arguments.get(1))? {
            None => ConsolidateFunction::Sum,
            Some(code) => function_from_code(code).ok_or_else(invalid)?,
        };
        let top_labels = address_flag(arguments.get(2), false)?;
        let left_labels = address_flag(arguments.get(3), false)?;
        let link = address_flag(arguments.get(4), false)?;
        let mut input_cells = 0u64;
        let mut max_rows = 0u64;
        let mut max_columns = 0u64;
        let presentation = self.staged.presentation();
        let mut external = BTreeMap::<String, Vec<_>>::new();
        for reference in &mut data_refs {
            let (sheet, source) = ibis_formats::parse_ref(reference).ok_or_else(invalid)?;
            if let Some(qualified) = consolidation_external_reference(reference) {
                let name = qualified.book.as_deref().ok_or_else(invalid)?;
                if qualified.path.is_none() && name.eq_ignore_ascii_case(&self.book_name) {
                    let sheet = ibis_calc::formula::quote_sheet(&qualified.first);
                    ibis_formats::sheet_of(presentation, &sheet).ok_or_else(invalid)?;
                    *reference = ibis_formats::format_ref(&sheet, source);
                } else {
                    external
                        .entry(name.to_ascii_lowercase())
                        .or_default()
                        .push((qualified, source));
                }
            } else {
                ibis_formats::sheet_of(presentation, &sheet).ok_or_else(invalid)?;
            }
            input_cells += range_count(source);
            let rows = u64::from(source.last_row - source.first_row + 1);
            let columns = u64::from(source.last_column - source.first_column + 1);
            max_rows = if left_labels {
                max_rows + rows
            } else {
                max_rows.max(rows)
            };
            max_columns = if top_labels {
                max_columns + columns
            } else {
                max_columns.max(columns)
            };
        }
        let available = (MAX_CELL_WRITES - self.writes) as u64;
        if input_cells > MAX_CELL_WRITES as u64 || max_rows.saturating_mul(max_columns) > available
        {
            return Err(HostError::new(28, "VBA consolidation cell limit exceeded"));
        }
        let mut additional = Vec::new();
        let mut planned = None;
        if !external.is_empty() {
            let planned = planned.insert(presentation.clone());
            let planned_book =
                std::sync::Arc::make_mut(planned.workbook.as_mut().ok_or_else(invalid)?);
            for (name, sources) in external {
                let old = planned_book
                    .external_books
                    .iter()
                    .position(|book| !book.broken && book.name.eq_ignore_ascii_case(&name));
                let old_path = old.map(|index| planned_book.external_books[index].path.as_str());
                if sources.iter().any(|(reference, _)| {
                    reference
                        .path
                        .as_ref()
                        .zip(old_path)
                        .is_some_and(|(dir, path)| {
                            let name = reference.book.as_deref().unwrap_or_default();
                            let folder = self
                                .book_path
                                .as_deref()
                                .and_then(|workbook| std::path::Path::new(workbook).parent());
                            ibis_formats::link_path(&format!("{dir}{name}"), folder)
                                != ibis_formats::link_path(path, folder)
                        })
                }) {
                    return Err(invalid());
                }
                if sources.iter().all(|(reference, area)| {
                    consolidation_external_sheet(presentation, reference).is_some_and(
                        |(_, sheet)| {
                            (area.first_row..=area.last_row).all(|row| {
                                (area.first_column..=area.last_column)
                                    .all(|column| sheet.cells.contains_key(&(row, column)))
                            })
                        },
                    )
                }) {
                    continue;
                }
                let book = match load_external_source(self.book_path.as_deref(), old_path, &sources)
                {
                    Ok(book) => book,
                    Err(error)
                        if matches!(error.number, 53 | 70)
                            && sources.iter().all(|(reference, _)| {
                                consolidation_external_sheet(presentation, reference).is_some()
                            }) =>
                    {
                        continue;
                    }
                    Err(error) => return Err(error),
                };
                if let Some(index) = old {
                    let sheets = &mut planned_book.external_books[index].sheets;
                    for fresh in book.sheets {
                        if let Some(cached) = sheets
                            .iter_mut()
                            .find(|sheet| sheet.name.eq_ignore_ascii_case(&fresh.name))
                        {
                            cached.cells.extend(fresh.cells);
                        } else {
                            sheets.push(fresh);
                        }
                    }
                    additional.push(Command::Sheet(SheetCommand::RefreshExternalBook {
                        index,
                        sheets: sheets.clone(),
                    }));
                } else {
                    planned_book.external_books.push(book.clone());
                    additional.push(Command::Sheet(SheetCommand::AddExternalBook { book }));
                }
            }
        }
        let settings = DataConsolidate {
            function,
            top_labels,
            left_labels,
            link,
            data_refs,
        };
        let destination = (area.first_row, area.first_column);
        let output = ibis_doc_model::sheet_command::consolidation_cells(
            planned.as_ref().unwrap_or(presentation),
            range.worksheet,
            destination,
            &settings,
        )
        .map_err(|_| invalid())?;
        if output.len() as u64 > available {
            return Err(HostError::new(28, "VBA consolidation cell limit exceeded"));
        }
        let mut changed: Option<CellRange> = None;
        for edit in &output {
            let (row, column) = (edit.row, edit.column);
            if row > super::MAX_ROW
                || column > super::MAX_COLUMN
                || target.merge_at(row, column).is_some()
                || target
                    .data_tables
                    .iter()
                    .any(|table| table.range.contains_cell(row, column))
                || target
                    .spills
                    .values()
                    .any(|spill| spill.contains_cell(row, column))
                || target
                    .legacy_array_regions
                    .values()
                    .any(|array| array.contains_cell(row, column))
            {
                return Err(invalid());
            }
            ensure_writable(target, row, column)?;
            let cells = changed.get_or_insert(super::corners(row, column, row, column));
            cells.last_row = cells.last_row.max(row);
            cells.last_column = cells.last_column.max(column);
            cells.first_row = cells.first_row.min(row);
            cells.first_column = cells.first_column.min(column);
        }
        additional.push(Command::Sheet(SheetCommand::Consolidate {
            sheet: range.worksheet,
            destination,
            consolidate: settings,
        }));
        self.apply_cell_edits(
            range.worksheet,
            changed.as_ref().map(std::slice::from_ref),
            Vec::new(),
            0,
            additional,
        )?;
        self.writes += output.len();
        Ok(Some(Value::Empty))
    }
}

fn load_external_source(
    workbook: Option<&str>,
    saved_path: Option<&str>,
    sources: &[(ibis_calc::formula::SheetRef, CellRange)],
) -> Result<ExternalBook, HostError> {
    let invalid = || HostError::new(1004, "Consolidation source workbook is unavailable");
    let (first, _) = sources.first().ok_or_else(invalid)?;
    let name = first.book.as_deref().ok_or_else(invalid)?;
    let explicit = sources
        .iter()
        .find_map(|(reference, _)| reference.path.as_deref());
    if sources
        .iter()
        .any(|(reference, _)| reference.path.is_some() && reference.path.as_deref() != explicit)
    {
        return Err(invalid());
    }
    let source_path = explicit
        .map(|dir| format!("{dir}{name}"))
        .unwrap_or_else(|| saved_path.unwrap_or(name).to_owned());
    let bytes = super::workbook_links::read_link_workbook(workbook, &source_path)?;
    let opened = ibis_formats::open(bytes).map_err(|_| invalid())?;
    let mut sheets = BTreeMap::<String, ExternalSheet>::new();
    for (reference, area) in sources {
        let sheet = ibis_formats::sheet_of(
            &opened.presentation,
            &ibis_calc::formula::quote_sheet(&reference.first),
        )
        .ok_or_else(invalid)?;
        let cached = sheets
            .entry(reference.first.to_lowercase())
            .or_insert_with(|| ExternalSheet {
                name: reference.first.clone(),
                cells: BTreeMap::new(),
            });
        for row in area.first_row..=area.last_row {
            for column in area.first_column..=area.last_column {
                let value = sheet
                    .cell(row, column)
                    .map_or(CellValue::Empty, |cell| cell.value.clone());
                cached.cells.insert((row, column), value);
            }
        }
    }
    Ok(ExternalBook {
        name: name.to_owned(),
        path: source_path,
        sheets: sheets.into_values().collect(),
        broken: false,
    })
}

#[cfg(test)]
mod tests {
    use ibis_doc_model::{CellValue, Document};
    use ibis_formats::{Kind, blank_file, open};
    use ibis_vba::Value;

    use super::super::run_workbook_macro;

    #[test]
    fn vba_consolidates_reordered_numeric_and_text_labels() {
        let opened = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(opened.presentation);
        let sheet = document.presentation().slides[0].id;
        let code = r#"
Sub Report()
    Dim output As Worksheet, first As Worksheet, second As Worksheet
    Set output = Worksheets(1)
    Set first = Worksheets.Add(After:=output)
    first.Name = "First"
    first.Range("A1:C1").Value2 = Array("Year", "Sales", "Costs")
    first.Range("A2:C2").Value2 = Array(2024, 4, 3)
    first.Range("A3:C3").Value2 = Array(2025, 8, 5)
    Set second = Worksheets.Add(After:=first)
    second.Name = "Second"
    second.Range("A1:C1").Value2 = Array("Year", "Costs", "Sales")
    second.Range("A2:C2").Value2 = Array(2025, 20, 40)
    second.Range("A3:C3").Value2 = Array(2024, 30, 60)
    output.Range("E2").Consolidate Sources:=Array("First!R1C1:R3C3", "Second!R1C1:R3C3"), _
        LeftColumn:=True, TopRow:=True
    Debug.Print output.Range("F2").Value2, output.Range("G2").Value2
    Debug.Print output.Range("E3").Value2, output.Range("F3").Value2, output.Range("G3").Value2
    Debug.Print output.Range("E4").Value2, output.Range("F4").Value2, output.Range("G4").Value2
    Debug.Print VarType(output.Range("E3").Value2)
End Sub
"#;
        let result = run_workbook_macro(&mut document, sheet, code, "Report", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            ["Sales\tCosts", "2024\t64\t33", "2025\t48\t25", "5"]
        );
    }

    #[test]
    fn vba_consolidates_with_live_links_and_an_outline() {
        let opened = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(opened.presentation);
        let sheet = document.presentation().slides[0].id;
        let code = r#"
Sub LinkReports()
    Dim first As Worksheet, second As Worksheet
    Set first = Worksheets.Add(After:=Worksheets(1))
    first.Name = "North!'24"
    first.Range("A1:B1").Value2 = Array("Region", "Sales")
    first.Range("A2:B2").Value2 = Array("East", 4)
    first.Range("A3").Value2 = "West"
    first.Visible = xlSheetVeryHidden
    Set second = Worksheets.Add(After:=Worksheets(1))
    second.Name = "South"
    second.Range("A1:B1").Value2 = Array("Region", "Sales")
    second.Range("A2:B2").Value2 = Array("West", 3)
    second.Range("A3:B3").Value2 = Array("East", 8)
    Worksheets(1).Range("D2").Consolidate _
        Sources:=Array("'North!''24'!R1C1:R3C2", "South!R1C1:R3C2"), _
        Function:=xlSum, TopRow:=True, LeftColumn:=True, CreateLinks:=True
    CheckTotals
End Sub
Sub CheckTotals()
    With Worksheets(1)
        Debug.Print .Range("F2").Value2, .Range("E3").Value2, .Range("E4").Value2
        Debug.Print .Range("D5").Value2, .Range("F5").Value2
        Debug.Print .Range("D8").Value2, .Range("F8").Value2
    End With
End Sub
Sub UpdateTotals()
    Worksheets("North!'24").Range("B2") = 40
    Worksheets("North!'24").Range("B3") = 6
    CheckTotals
End Sub
Sub ExpandDetails()
    Worksheets(1).Outline.ShowLevels RowLevels:=2
End Sub
"#;
        let result = run_workbook_macro(&mut document, sheet, code, "LinkReports", &[]).unwrap();
        let expected = ["Sales\tNorth!'24\tSouth", "East\t12", "West\t3"];
        assert_eq!(result.immediate_output, expected);
        let saved = opened
            .source
            .save(document.presentation(), Default::default())
            .unwrap();
        let row_state = |bytes: &[u8], row: &str| {
            let package = ibis_ooxml::Package::open(bytes.to_vec()).unwrap();
            let doc = package.xml("xl/worksheets/sheet1.xml").unwrap();
            let data = doc.child(doc.root_element().unwrap(), "sheetData").unwrap();
            let row = doc
                .children_named(data, "row")
                .find(|&node| doc.attr(node, "r") == Some(row))
                .unwrap();
            (
                doc.attr(row, "hidden") == Some("1"),
                doc.attr(row, "collapsed") == Some("1"),
            )
        };
        assert_eq!(row_state(&saved, "3"), (true, false));
        assert_eq!(row_state(&saved, "5"), (false, true));
        assert_eq!(row_state(&saved, "8"), (false, true));
        let opened = open(saved).unwrap();
        let mut reopened = Document::new(opened.presentation);
        let sheet = reopened.presentation().slides[0].id;
        let grid =
            ibis_doc_model::sheet_calc::sheet_of_slide(&reopened.presentation().slides[0]).unwrap();
        assert!(grid.data_consolidate.as_ref().unwrap().link);
        assert_eq!(
            grid.outline_rows.keys().copied().collect::<Vec<_>>(),
            [2, 3, 5, 6]
        );
        assert!(
            grid.cell(2, 5)
                .unwrap()
                .formula
                .as_ref()
                .unwrap()
                .contains("'North!''24'!B2")
        );
        let updated = run_workbook_macro(&mut reopened, sheet, code, "UpdateTotals", &[]).unwrap();
        assert_eq!(
            updated.immediate_output,
            ["Sales\tNorth!'24\tSouth", "East\t48", "West\t9"]
        );
        assert!(reopened.undo());
        let undone = run_workbook_macro(&mut reopened, sheet, code, "CheckTotals", &[]).unwrap();
        assert_eq!(undone.immediate_output, expected);
        run_workbook_macro(&mut reopened, sheet, code, "ExpandDetails", &[]).unwrap();
        let expanded = opened
            .source
            .save(reopened.presentation(), Default::default())
            .unwrap();
        assert_eq!(row_state(&expanded, "3"), (false, false));
        assert_eq!(row_state(&expanded, "5"), (false, false));
        assert_eq!(row_state(&expanded, "8"), (false, false));
    }

    #[test]
    fn vba_consolidates_an_external_workbook_and_refreshes_its_links() {
        let folder = tempfile::tempdir().unwrap();
        let source_path = folder.path().join("Budget Q1.xlsx");
        let destination_path = folder.path().join("Report.xlsx");
        let source = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut budget = Document::new(source.presentation);
        let sheet = budget.presentation().slides[0].id;
        let budget_code = r#"Sub Prepare()
    Worksheets(1).Name = "Jan!'24"
    Range("B1") = 7
End Sub
Sub Update()
    Range("B2") = 23
End Sub"#;
        run_workbook_macro(&mut budget, sheet, budget_code, "Prepare", &[]).unwrap();
        std::fs::write(
            &source_path,
            source
                .source
                .save(budget.presentation(), Default::default())
                .unwrap(),
        )
        .unwrap();

        let opened = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(opened.presentation);
        document.set_file(Some(destination_path.to_str().unwrap().into()));
        let sheet = document.presentation().slides[0].id;
        let code = r#"
Sub BuildReport()
    Debug.Print IsEmpty(ThisWorkbook.LinkSources(Type:=xlExcelLinks))
    Range("B2").Consolidate Sources:=Array("'[Budget Q1.xlsx]Jan!''24'!R1C2:R2C2"), CreateLinks:=True
    Range("G2").Consolidate Sources:=Array("'[Budget Q1.xlsx]Jan!''24'!R1C2:R2C2")
    Debug.Print Range("C3").Value2, Range("C5").Value2, Range("G2").Value2, IsEmpty(Range("G3").Value2)
End Sub
Sub ReadReport()
    Debug.Print Range("C3").Value2, Range("C5").Value2
    sources = ActiveSheet.ConsolidationSources
    Debug.Print sources(1)
End Sub
Sub RefreshBudget()
    Dim links As Variant
    links = ThisWorkbook.LinkSources(xlExcelLinks)
    Debug.Print LBound(links), UBound(links), links(1)
    ThisWorkbook.UpdateLink Type:=xlLinkTypeExcelLinks, Name:=Array(links(1), "Budget Q1.xlsx")
    ReadReport
End Sub
Sub BreakBudgetLink()
    ThisWorkbook.UpdateLink
    links = ThisWorkbook.LinkSources
    ThisWorkbook.BreakLink Type:=xlLinkTypeExcelLinks, Name:=links(1)
    ReadBrokenReport
End Sub
Sub ReadBrokenReport()
    Debug.Print IsEmpty(ThisWorkbook.LinkSources), IsEmpty(ActiveSheet.ConsolidationSources)
    Debug.Print Range("C4").HasFormula, Range("C5").Value2
End Sub
Sub ChangeBudgetLink(ByVal newName As String)
    links = ThisWorkbook.LinkSources
    ThisWorkbook.ChangeLink NewName:=newName, Name:=links(1)
    ReadReport
End Sub
Sub RejectMissingWorksheet()
    links = ThisWorkbook.LinkSources
    On Error Resume Next
    ThisWorkbook.ChangeLink Name:=links(1), NewName:="Wrong.xlsx"
    Debug.Print Err.Number
    ReadReport
End Sub
Sub RejectOutside(ByVal source As String)
    On Error Resume Next
    Range("D20").Consolidate Sources:=Array(source)
    Debug.Print Err.Number
End Sub
"#;
        let result = run_workbook_macro(&mut document, sheet, code, "BuildReport", &[]).unwrap();
        assert_eq!(result.immediate_output, ["True", "7\t0\t7\tTrue"]);
        let bytes = opened
            .source
            .save(document.presentation(), Default::default())
            .unwrap();
        let package = ibis_ooxml::Package::open(bytes.clone()).unwrap();
        let relationship = package
            .relationships("xl/worksheets/sheet1.xml")
            .unwrap()
            .into_iter()
            .find(|rel| rel.external && rel.kind.ends_with("/externalLinkPath"))
            .unwrap();
        assert_eq!(relationship.target, "Budget Q1.xlsx");
        let sheet_doc = package.xml("xl/worksheets/sheet1.xml").unwrap();
        let settings = sheet_doc
            .child(sheet_doc.root_element().unwrap(), "dataConsolidate")
            .unwrap();
        let refs = sheet_doc.child(settings, "dataRefs").unwrap();
        let location = sheet_doc.child(refs, "dataRef").unwrap();
        assert_eq!(sheet_doc.attr(location, "ref"), Some("B1:B2"));
        assert_eq!(sheet_doc.attr(location, "sheet"), Some("Jan!'24"));
        assert_eq!(
            sheet_doc.attr(location, "r:id"),
            Some(relationship.id.as_str())
        );

        let imported = open(bytes).unwrap();
        let mut reopened = Document::new(imported.presentation);
        let sheet = reopened.presentation().slides[0].id;
        let output = run_workbook_macro(&mut reopened, sheet, code, "ReadReport", &[]).unwrap();
        assert_eq!(
            output.immediate_output,
            ["7\t0", "'[Budget Q1.xlsx]Jan!''24'!R1C2:R2C2"]
        );
        let book = &reopened
            .presentation()
            .workbook
            .as_ref()
            .unwrap()
            .external_books[0];
        assert_eq!(book.sheets[0].cells.get(&(1, 1)), Some(&CellValue::Empty));
        let budget_sheet = budget.presentation().slides[0].id;
        run_workbook_macro(&mut budget, budget_sheet, budget_code, "Update", &[]).unwrap();
        let refreshed = source
            .source
            .save(budget.presentation(), Default::default())
            .unwrap();
        std::fs::write(&source_path, &refreshed).unwrap();
        reopened.set_file(Some(destination_path.to_str().unwrap().into()));
        let output = run_workbook_macro(&mut reopened, sheet, code, "RefreshBudget", &[]).unwrap();
        assert_eq!(
            output.immediate_output,
            [
                format!("1\t1\t{}", source_path.display()),
                "7\t23".into(),
                "'[Budget Q1.xlsx]Jan!''24'!R1C2:R2C2".into(),
            ],
        );
        assert!(reopened.undo());
        let output = run_workbook_macro(&mut reopened, sheet, code, "ReadReport", &[]).unwrap();
        assert_eq!(output.immediate_output[0], "7\t0");
        let result =
            run_workbook_macro(&mut reopened, sheet, code, "BreakBudgetLink", &[]).unwrap();
        assert_eq!(result.immediate_output, ["True\tTrue", "False\t23"]);
        let broken = imported
            .source
            .save(reopened.presentation(), Default::default())
            .unwrap();
        let mut stored = Document::new(open(broken).unwrap().presentation);
        let stored_sheet = stored.presentation().slides[0].id;
        let result =
            run_workbook_macro(&mut stored, stored_sheet, code, "ReadBrokenReport", &[]).unwrap();
        assert_eq!(result.immediate_output, ["True\tTrue", "False\t23"]);

        let outside = tempfile::tempdir().unwrap();
        std::fs::write(outside.path().join("Outside.xlsx"), refreshed).unwrap();
        reopened.set_file(Some(destination_path.to_str().unwrap().into()));
        let reference = format!("'{}/[Outside.xlsx]Jan!''24'!R1C2", outside.path().display());
        let output = run_workbook_macro(
            &mut reopened,
            sheet,
            code,
            "RejectOutside",
            &[Value::Text(reference)],
        )
        .unwrap();
        assert_eq!(output.immediate_output, ["70"]);
        assert_eq!(
            reopened
                .presentation()
                .workbook
                .as_ref()
                .unwrap()
                .external_books
                .len(),
            1
        );
        assert!(reopened.undo());
        std::fs::write(
            folder.path().join("Wrong.xlsx"),
            blank_file(Kind::Workbook).unwrap(),
        )
        .unwrap();
        let rejected =
            run_workbook_macro(&mut reopened, sheet, code, "RejectMissingWorksheet", &[]).unwrap();
        assert_eq!(
            rejected.immediate_output,
            ["1004", "7\t0", "'[Budget Q1.xlsx]Jan!''24'!R1C2:R2C2"]
        );
        run_workbook_macro(
            &mut budget,
            budget_sheet,
            "Sub Replace()\nRange(\"B2\") = 35\nEnd Sub",
            "Replace",
            &[],
        )
        .unwrap();
        let replacement = source
            .source
            .save(budget.presentation(), Default::default())
            .unwrap();
        std::fs::write(folder.path().join("Revised Budget.xlsx"), replacement).unwrap();
        let changed = run_workbook_macro(
            &mut reopened,
            sheet,
            code,
            "ChangeBudgetLink",
            &[Value::Text("Revised Budget.xlsx".into())],
        )
        .unwrap();
        let expected = ["7\t35", "'[Revised Budget.xlsx]Jan!''24'!R1C2:R2C2"];
        assert_eq!(changed.immediate_output, expected);
        let saved = imported
            .source
            .save(reopened.presentation(), Default::default())
            .unwrap();
        let mut final_book = Document::new(open(saved).unwrap().presentation);
        let final_sheet = final_book.presentation().slides[0].id;
        let result =
            run_workbook_macro(&mut final_book, final_sheet, code, "ReadReport", &[]).unwrap();
        assert_eq!(result.immediate_output, expected);
    }

    #[test]
    fn vba_consolidates_qualified_sources_and_reopens_the_saved_settings() {
        let opened = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(opened.presentation);
        let sheet = document.presentation().slides[0].id;
        let code = r#"
Sub CreateTotals()
    Dim first As Worksheet, second As Worksheet
    Set first = Worksheets.Add(After:=Worksheets(1))
    first.Name = "North!'24"
    first.Range("A1") = 2
    first.Range("B1") = 4
    first.Range("A2") = 6
    first.Range("B2") = 8
    first.Visible = xlSheetVeryHidden
    Set second = Worksheets.Add(After:=Worksheets(1))
    second.Name = "South"
    second.Range("A1") = 3
    second.Range("B1") = 5
    second.Range("A2") = 7
    second.Range("B2") = 9
    Worksheets(1).Range("D2").Consolidate Function:=xlSum, _
        Sources:=Array("'North!''24'!R1C1:R2C2", "South!R1C1:R2C2")
    InspectTotals
    On Error Resume Next
    Worksheets(1).Range("D2").Consolidate Sources:=Array("Unknown!R1C1")
    Debug.Print Err.Number
    Err.Clear
    Worksheets(1).Range("D2").Consolidate Sources:=Array("Sheet1!R1C1"), CreateLinks:=True
    Debug.Print Err.Number
End Sub
Sub InspectTotals()
    Dim sources As Variant
    With Worksheets(1)
        sources = .ConsolidationSources
        Debug.Print .Range("D2").Value2, .Range("E2").Value2, .Range("D3").Value2, .Range("E3").Value2
        Debug.Print .ConsolidationFunction, LBound(sources), UBound(sources)
        Debug.Print sources(1), sources(2)
    End With
End Sub
"#;
        let result = run_workbook_macro(&mut document, sheet, code, "CreateTotals", &[]).unwrap();
        let report = [
            "5\t9\t13\t17",
            "-4157\t1\t2",
            "'North!''24'!R1C1:R2C2\tSouth!R1C1:R2C2",
        ];
        assert_eq!(
            result.immediate_output,
            [report[0], report[1], report[2], "1004", "1004"]
        );
        let saved = opened
            .source
            .save(document.presentation(), Default::default())
            .unwrap();
        let mut reopened = Document::new(open(saved).unwrap().presentation);
        let sheet = reopened.presentation().slides[0].id;
        let result = run_workbook_macro(&mut reopened, sheet, code, "InspectTotals", &[]).unwrap();
        assert_eq!(result.immediate_output, report);
    }
}
