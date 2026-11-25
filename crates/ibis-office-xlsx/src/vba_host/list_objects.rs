// SPDX-License-Identifier: AGPL-3.0-only

use std::{collections::BTreeMap, sync::Arc};

use ibis_doc_model::{CellRange, SheetTable, SlideId};
use ibis_vba::{HostError, ObjectHandle, Value};

use super::{
    APPLICATION_OBJECT, MAX_RANGE_COMBINATION_CHECKS, MAX_RANGE_OBJECTS, RangeObject, RangeView,
    WORKSHEET_HANDLE_MASK, WorksheetHost, XL_CREATOR_CODE, excel_index,
};

const COLLECTION_BASE: u64 = 1 << 44;
const TABLE_BASE: u64 = COLLECTION_BASE + MAX_RANGE_OBJECTS as u64;

#[path = "list_objects/parts.rs"]
mod parts;

#[derive(Default)]
pub(super) struct TableObjects {
    names: Vec<(SlideId, String)>,
    handles: BTreeMap<(SlideId, String), ObjectHandle>,
    pub(super) parts: parts::Objects,
}

impl TableObjects {
    pub(super) fn key(&self, object: ObjectHandle) -> Option<&(SlideId, String)> {
        let index = usize::try_from(object.0.checked_sub(TABLE_BASE)?).ok()?;
        self.names.get(index)
    }

    fn object(&mut self, sheet: SlideId, name: String) -> Result<Value, HostError> {
        let key = (sheet, name.to_lowercase());
        if let Some(handle) = self.handles.get(&key) {
            return Ok(Value::Object(*handle));
        }
        if self.names.len() >= MAX_RANGE_OBJECTS {
            return Err(HostError::new(28, "VBA table object limit exceeded"));
        }
        let handle = ObjectHandle(TABLE_BASE + self.names.len() as u64);
        self.names.push(key.clone());
        self.handles.insert(key, handle);
        Ok(Value::Object(handle))
    }
}

impl WorksheetHost<'_> {
    pub(super) fn list_objects_sheet(&self, object: ObjectHandle) -> Option<SlideId> {
        let index = object.0.checked_sub(COLLECTION_BASE)?;
        if index >= MAX_RANGE_OBJECTS as u64 {
            return None;
        }
        self.ranges.sheets.get(index as usize).copied()
    }

    pub(super) fn worksheet_list_objects(
        &mut self,
        worksheet: SlideId,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if arguments.is_empty() {
            let index = self.worksheet_object(worksheet).0 - WORKSHEET_HANDLE_MASK;
            if index >= MAX_RANGE_OBJECTS as u64 {
                return Err(HostError::new(28, "VBA worksheet object limit exceeded"));
            }
            return Ok(Some(Value::Object(ObjectHandle(COLLECTION_BASE + index))));
        }
        self.list_objects_member(worksheet, "item", arguments)
    }

    pub(super) fn list_objects_member(
        &mut self,
        worksheet: SlideId,
        name: &str,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let tables = &self.sheet(worksheet)?.tables;
        match (name, arguments) {
            ("count", []) => Ok(Some(Value::Long(tables.len() as i32))),
            ("parent", []) => Ok(Some(Value::Object(self.worksheet_object(worksheet)))),
            ("application", []) => Ok(Some(Value::Object(APPLICATION_OBJECT))),
            ("creator", []) => Ok(Some(Value::Long(XL_CREATOR_CODE))),
            ("item", [] | [Value::Missing]) => {
                Err(HostError::new(449, "ListObjects.Item requires Index"))
            }
            ("item", [index]) => {
                let table = match index {
                    Value::Text(name) => {
                        let name = name.to_lowercase();
                        tables
                            .iter()
                            .find(|table| table.name.to_lowercase() == name)
                    }
                    value => {
                        let index = excel_index(value, i32::MAX as u32).map_err(|error| {
                            if error.number == 1004 {
                                missing_table()
                            } else {
                                error
                            }
                        })?;
                        tables.get(index as usize)
                    }
                }
                .ok_or_else(missing_table)?;
                let name = table.name.clone();
                self.ranges.tables.object(worksheet, name).map(Some)
            }
            ("item" | "count" | "parent" | "application" | "creator", _) => {
                Err(HostError::new(450, "Wrong number of ListObjects arguments"))
            }
            _ => Ok(None),
        }
    }

    pub(super) fn enumerate_tables(
        &mut self,
        worksheet: SlideId,
    ) -> Result<Option<Vec<Value>>, HostError> {
        let tables = &self.sheet(worksheet)?.tables;
        if tables.len() > MAX_RANGE_OBJECTS {
            return Err(HostError::new(28, "Too many worksheet tables to enumerate"));
        }
        let names = tables
            .iter()
            .map(|table| table.name.clone())
            .collect::<Vec<_>>();
        names
            .into_iter()
            .map(|name| self.ranges.tables.object(worksheet, name))
            .collect::<Result<Vec<_>, _>>()
            .map(Some)
    }

    pub(super) fn range_list_object(
        &mut self,
        range: &RangeObject,
    ) -> Result<Option<Value>, HostError> {
        let tables = &self.sheet(range.worksheet)?.tables;
        if tables.len().saturating_mul(range.areas.len()) > MAX_RANGE_COMBINATION_CHECKS {
            return Err(HostError::new(28, "VBA table range search limit exceeded"));
        }
        let mut matches = tables.iter().filter(|table| {
            range
                .areas
                .iter()
                .any(|area| area.intersection(table.range).is_some())
        });
        let Some(table) = matches.next() else {
            return Ok(Some(Value::Nothing));
        };
        if matches.next().is_some() {
            return Err(HostError::new(
                1004,
                "Range.ListObject intersects multiple tables",
            ));
        }
        let name = table.name.clone();
        self.ranges.tables.object(range.worksheet, name).map(Some)
    }

    pub(super) fn list_object_member(
        &mut self,
        object: ObjectHandle,
        member: &str,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let (worksheet, table) = self.table_from_handle(object)?;
        match (member, arguments) {
            ("name" | "displayname", []) => Ok(Some(Value::Text(table.name.clone()))),
            ("listcolumns", args) => self.list_part_collection(object, parts::Kind::Columns, args),
            ("listrows", args) => self.list_part_collection(object, parts::Kind::Rows, args),
            ("showheaders", []) => Ok(Some(Value::Boolean(table.header_rows != 0))),
            ("showtotals", []) => Ok(Some(Value::Boolean(table.totals_rows != 0))),
            ("parent", []) => Ok(Some(Value::Object(self.worksheet_object(worksheet)))),
            ("application", []) => Ok(Some(Value::Object(APPLICATION_OBJECT))),
            ("creator", []) => Ok(Some(Value::Long(XL_CREATOR_CODE))),
            ("range" | "headerrowrange" | "databodyrange" | "totalsrowrange", []) => {
                let Some(area) = table_member_range(table, member)? else {
                    return Ok(Some(Value::Nothing));
                };
                self.register_range(worksheet, Arc::from([area]), RangeView::Cells)
            }
            (
                "name" | "displayname" | "showheaders" | "showtotals" | "parent" | "application"
                | "creator" | "range" | "headerrowrange" | "databodyrange" | "totalsrowrange",
                _,
            ) => Err(HostError::new(
                450,
                "ListObject properties take no arguments",
            )),
            _ => Ok(None),
        }
    }

    fn table_from_handle(&self, object: ObjectHandle) -> Result<(SlideId, &SheetTable), HostError> {
        let (worksheet, name) = self.ranges.tables.key(object).ok_or_else(missing_table)?;
        let table = self
            .sheet(*worksheet)?
            .tables
            .iter()
            .find(|table| &table.name.to_lowercase() == name)
            .ok_or_else(missing_table)?;
        Ok((*worksheet, table))
    }
}

fn missing_table() -> HostError {
    HostError::new(9, "Worksheet table was not found")
}

fn table_member_range(table: &SheetTable, member: &str) -> Result<Option<CellRange>, HostError> {
    let area = table.range;
    let end = area
        .last_row
        .checked_add(1)
        .filter(|&end| end > area.first_row)
        .ok_or_else(|| HostError::new(1004, "The worksheet table has an invalid range"))?;
    let height = end - area.first_row;
    if table.header_rows.saturating_add(table.totals_rows) > height {
        return Err(HostError::new(
            1004,
            "The worksheet table has inconsistent row counts",
        ));
    }
    let start = area.first_row + table.header_rows;
    let totals = end - table.totals_rows;
    Ok(match member {
        "headerrowrange" if table.header_rows > 0 => Some(CellRange {
            last_row: start - 1,
            ..area
        }),
        "headerrowrange" => None,
        "databodyrange" if start < totals => Some(CellRange {
            first_row: start,
            last_row: totals - 1,
            ..area
        }),
        "databodyrange" => None,
        "totalsrowrange" if table.totals_rows > 0 => Some(CellRange {
            first_row: totals,
            ..area
        }),
        "totalsrowrange" => None,
        _ => Some(area),
    })
}

#[cfg(test)]
mod tests {
    use super::{CellRange, SheetTable};
    use crate::vba_host::run_workbook_macro;
    use ibis_doc_model::{Command, Document, SheetCommand};
    use ibis_formats::{Kind, SaveOptions, blank_file, open};

    #[test]
    fn vba_list_objects_resolve_real_saved_tables_and_expose_live_component_ranges() {
        let workbook = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(workbook.presentation);
        let worksheet = document.presentation().slides[0].id;
        let source = r#"
Option Explicit
Sub Seed()
    Range("B2:C2").Value2 = Array("Qty", "Revenue")
    Range("B3:C3").Value2 = Array(4, 12)
    Range("B4:C4").Value2 = Array(6, 18)
    Range("B5:C5").Value2 = Array(10, 30)
    Range("J2").Value2 = "Header"
End Sub
Sub WriteData()
    ActiveSheet.ListObjects("sales_data").DataBodyRange.Cells(1, 1).Value2 = 77
End Sub
Sub Inspect()
    Dim tables As Excel.ListObjects, table As Excel.ListObject, sales As ListObject, emptyTable As ListObject
    Set tables = Worksheets(1).ListObjects
    Set sales = tables("SALES_DATA")
    Debug.Print TypeName(tables), tables.Count, tables.Parent.Name, sales.Name, sales.DisplayName
    Debug.Print sales.Range.Address, sales.HeaderRowRange.Address, sales.DataBodyRange.Address, sales.TotalsRowRange.Address
    Debug.Print sales.ShowHeaders, sales.ShowTotals, sales.DataBodyRange.Cells(1, 1).Value2
    Debug.Print Range("B3").ListObject Is sales, Range("A1").ListObject Is Nothing
    Set emptyTable = ActiveSheet.ListObjects(Index:=2)
    Debug.Print emptyTable.DataBodyRange Is Nothing, emptyTable.TotalsRowRange Is Nothing
    For Each table In tables
        Debug.Print table.Name, table.Range.Address
    Next table
    On Error Resume Next
    Set table = tables.Item(Index:="missing")
    Debug.Print Err.Number
    Err.Clear
    Set table = Range("B2,J2").ListObject
    Debug.Print Err.Number
End Sub
"#;
        run_workbook_macro(&mut document, worksheet, source, "Seed", &[]).unwrap();
        let records = [
            SheetTable {
                name: "Sales_Data".into(),
                range: CellRange {
                    first_row: 1,
                    first_column: 1,
                    last_row: 4,
                    last_column: 2,
                },
                header_rows: 1,
                totals_rows: 1,
                columns: vec!["Qty".into(), "Revenue".into()],
                style: None,
                filter: None,
                totals: Vec::new(),
            },
            SheetTable {
                name: "Empty_Records".into(),
                range: CellRange {
                    first_row: 1,
                    first_column: 9,
                    last_row: 1,
                    last_column: 9,
                },
                header_rows: 1,
                totals_rows: 0,
                columns: vec!["Header".into()],
                style: None,
                filter: None,
                totals: Vec::new(),
            },
        ];
        document
            .execute(
                records
                    .into_iter()
                    .enumerate()
                    .map(|(index, table)| {
                        Command::Sheet(SheetCommand::SetTable {
                            sheet: worksheet,
                            index,
                            table: Some(table),
                            cells: Vec::new(),
                        })
                    })
                    .collect(),
            )
            .unwrap();
        let baseline = document.undo_len();
        run_workbook_macro(&mut document, worksheet, source, "WriteData", &[]).unwrap();
        assert_eq!(document.undo_len(), baseline + 1);
        let result = run_workbook_macro(&mut document, worksheet, source, "Inspect", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "ListObjects\t2\tSheet1\tSales_Data\tSales_Data",
                "$B$2:$C$5\t$B$2:$C$2\t$B$3:$C$4\t$B$5:$C$5",
                "True\tTrue\t77",
                "True\tTrue",
                "True\tTrue",
                "Sales_Data\t$B$2:$C$5",
                "Empty_Records\t$J$2",
                "9",
                "1004",
            ]
        );
        assert_eq!(document.undo_len(), baseline + 1);
        let saved = workbook
            .source
            .save(document.presentation(), SaveOptions::default())
            .unwrap();
        let mut reopened = Document::new(open(saved).unwrap().presentation);
        let sheet = reopened.presentation().slides[0].id;
        assert_eq!(
            run_workbook_macro(&mut reopened, sheet, source, "Inspect", &[])
                .unwrap()
                .immediate_output,
            result.immediate_output
        );
    }
}
