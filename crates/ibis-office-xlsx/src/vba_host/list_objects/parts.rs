// SPDX-License-Identifier: AGPL-3.0-only

use std::{collections::BTreeMap, sync::Arc};

use ibis_doc_model::{CellRange, SheetTable};
use ibis_vba::{HostError, ObjectHandle, Value};

use super::table_member_range;
use crate::vba_host::{
    APPLICATION_OBJECT, MAX_RANGE_OBJECTS, RangeView, WorksheetHost, XL_CREATOR_CODE, excel_index,
};

const BASE: u64 = 1 << 43;

#[derive(Clone, Copy, Debug, PartialEq, Eq, PartialOrd, Ord)]
pub(crate) enum Kind {
    Columns,
    Column(u32),
    Rows,
    Row(u32),
}

impl Kind {
    pub(crate) fn class(self) -> &'static str {
        match self {
            Self::Columns => "ListColumns",
            Self::Column(_) => "ListColumn",
            Self::Rows => "ListRows",
            Self::Row(_) => "ListRow",
        }
    }

    pub(crate) fn is_collection(self) -> bool {
        matches!(self, Self::Columns | Self::Rows)
    }

    fn at(self, index: u32) -> Self {
        match self {
            Self::Columns | Self::Column(_) => Self::Column(index),
            Self::Rows | Self::Row(_) => Self::Row(index),
        }
    }
}

#[derive(Clone, Copy, PartialEq, Eq, PartialOrd, Ord)]
pub(crate) struct TablePart {
    table: u64,
    pub(crate) kind: Kind,
}

#[derive(Default)]
pub(crate) struct Objects {
    entries: Vec<TablePart>,
    handles: BTreeMap<TablePart, ObjectHandle>,
}

impl Objects {
    pub(crate) fn part(&self, object: ObjectHandle) -> Option<TablePart> {
        let slot = usize::try_from(object.0.checked_sub(BASE)?).ok()?;
        self.entries.get(slot).copied()
    }

    fn object(&mut self, part: TablePart) -> Result<Value, HostError> {
        if let Some(handle) = self.handles.get(&part) {
            return Ok(Value::Object(*handle));
        }
        if self.entries.len() >= MAX_RANGE_OBJECTS {
            return Err(HostError::new(
                28,
                "VBA table row or column object limit exceeded",
            ));
        }
        let handle = ObjectHandle(BASE + self.entries.len() as u64);
        self.entries.push(part);
        self.handles.insert(part, handle);
        Ok(Value::Object(handle))
    }
}

impl WorksheetHost<'_> {
    pub(crate) fn list_part_collection(
        &mut self,
        table: ObjectHandle,
        kind: Kind,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let part = TablePart {
            table: table.0,
            kind,
        };
        if arguments.is_empty() {
            self.ranges.tables.parts.object(part).map(Some)
        } else {
            self.list_part_member(part, "item", arguments)
        }
    }

    pub(crate) fn list_part_member(
        &mut self,
        part: TablePart,
        member: &str,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let (worksheet, _, table) = self.table_from_handle(ObjectHandle(part.table))?;
        let body = table_member_range(table, "databodyrange")?;
        let columns = matches!(part.kind, Kind::Columns | Kind::Column(_));
        let count = if columns {
            column_count(table)?
        } else {
            body.map_or(0, |body| body.last_row - body.first_row + 1)
        };
        if let Kind::Column(index) | Kind::Row(index) = part.kind
            && index >= count
        {
            return Err(invalid_index());
        }
        let value = match (part.kind, member, arguments) {
            (_, "parent", []) => Value::Object(ObjectHandle(part.table)),
            (_, "application", []) => Value::Object(APPLICATION_OBJECT),
            (_, "creator", []) => Value::Long(XL_CREATOR_CODE),
            (Kind::Columns | Kind::Rows, "count", []) => Value::Long(count as i32),
            (Kind::Columns | Kind::Rows, "item", [] | [Value::Missing]) => {
                return Err(HostError::new(449, "Item requires Index"));
            }
            (Kind::Columns | Kind::Rows, "item", [value]) => {
                let index = match value {
                    Value::Text(name) if columns => {
                        let name = name.to_lowercase();
                        table
                            .columns
                            .iter()
                            .position(|column| column.to_lowercase() == name)
                            .ok_or_else(invalid_index)? as u32
                    }
                    value => part_index(value)?,
                };
                if index >= count {
                    return Err(invalid_index());
                }
                self.ranges.tables.parts.object(TablePart {
                    table: part.table,
                    kind: part.kind.at(index),
                })?
            }
            (Kind::Column(index) | Kind::Row(index), "index", []) => Value::Long(index as i32 + 1),
            (Kind::Column(index), "name", []) => Value::Text(table.columns[index as usize].clone()),
            (Kind::Column(index), "range" | "databodyrange", []) => {
                let area = if member == "range" {
                    Some(table.range)
                } else {
                    body
                };
                let Some(area) = area else {
                    return Ok(Some(Value::Nothing));
                };
                let column = area.first_column + index;
                return self.register_range(
                    worksheet,
                    Arc::from([CellRange {
                        first_column: column,
                        last_column: column,
                        ..area
                    }]),
                    RangeView::Cells,
                );
            }
            (Kind::Row(index), "range", []) => {
                let area = body.ok_or_else(invalid_index)?;
                let row = area.first_row + index;
                return self.register_range(
                    worksheet,
                    Arc::from([CellRange {
                        first_row: row,
                        last_row: row,
                        ..area
                    }]),
                    RangeView::Cells,
                );
            }
            (
                _,
                "parent" | "application" | "creator" | "count" | "item" | "index" | "name"
                | "range" | "databodyrange",
                [_first, ..],
            ) => {
                return Err(HostError::new(
                    450,
                    "Wrong number of table row or column arguments",
                ));
            }
            _ => return Ok(None),
        };
        Ok(Some(value))
    }

    pub(crate) fn enumerate_list_parts(
        &mut self,
        part: TablePart,
    ) -> Result<Option<Vec<Value>>, HostError> {
        let (_, _, table) = self.table_from_handle(ObjectHandle(part.table))?;
        let count = match part.kind {
            Kind::Columns => column_count(table)?,
            Kind::Rows => table_member_range(table, "databodyrange")?
                .map_or(0, |body| body.last_row - body.first_row + 1),
            _ => return Ok(None),
        };
        if count as usize > MAX_RANGE_OBJECTS {
            return Err(HostError::new(
                28,
                "Too many table rows or columns to enumerate",
            ));
        }
        (0..count)
            .map(|index| {
                self.ranges.tables.parts.object(TablePart {
                    table: part.table,
                    kind: part.kind.at(index),
                })
            })
            .collect::<Result<Vec<_>, _>>()
            .map(Some)
    }
}

fn column_count(table: &SheetTable) -> Result<u32, HostError> {
    let width = table
        .range
        .last_column
        .checked_sub(table.range.first_column)
        .and_then(|width| width.checked_add(1))
        .ok_or_else(|| HostError::new(1004, "The worksheet table has an invalid range"))?;
    if table.columns.len() != width as usize {
        return Err(HostError::new(
            1004,
            "The worksheet table has inconsistent columns",
        ));
    }
    Ok(width)
}

fn part_index(value: &Value) -> Result<u32, HostError> {
    excel_index(value, i32::MAX as u32).map_err(|error| {
        if error.number == 1004 {
            invalid_index()
        } else {
            error
        }
    })
}

fn invalid_index() -> HostError {
    HostError::new(9, "Worksheet table row or column was not found")
}

#[cfg(test)]
mod tests {
    use super::{CellRange, SheetTable};
    use crate::vba_host::run_workbook_macro;
    use ibis_doc_model::{Command, Document, SheetCommand};
    use ibis_formats::{Kind, blank};

    #[test]
    fn vba_list_parts_enumerate_rows_and_columns_and_keep_live_ranges() {
        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let sales = SheetTable {
            name: "Sales".into(),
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
        };
        let empty = SheetTable {
            name: "EmptySales".into(),
            range: CellRange {
                first_row: 0,
                first_column: 5,
                last_row: 0,
                last_column: 5,
            },
            header_rows: 1,
            totals_rows: 0,
            columns: vec!["Qty".into()],
            style: None,
            filter: None,
            totals: Vec::new(),
        };
        document
            .execute(
                [sales, empty]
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
        let source = r#"
Option Explicit
Sub Main()
    Dim sales As Excel.ListObject, cols As Excel.ListColumns, rows As Excel.ListRows
    Dim col As Excel.ListColumn, record As Excel.ListRow, blankTable As Excel.ListObject
    Set sales = ActiveSheet.ListObjects("Sales")
    Set cols = sales.ListColumns
    Set rows = sales.ListRows
    Debug.Print TypeName(cols), TypeName(rows), cols.Count, rows.Count, cols.Parent Is sales, rows.Parent Is sales
    Set col = cols.Item(Index:="revenue")
    Debug.Print col Is sales.ListColumns(2), col.Parent Is sales
    For Each col In cols
        Debug.Print col.Name, col.Index, col.Range.Address, col.DataBodyRange.Address
    Next col
    Set col = cols("Revenue")
    col.DataBodyRange.Cells(2).Value2 = 30
    Set record = rows(2)
    Debug.Print record Is sales.ListRows(Index:=2), record.Range.Cells(1, 2).Value2
    For Each record In rows
        Debug.Print record.Index, record.Range.Address
    Next record
    Set blankTable = ActiveSheet.ListObjects("EmptySales")
    Debug.Print blankTable.ListRows.Count, blankTable.ListColumns(1).DataBodyRange Is Nothing
    On Error Resume Next
    Set record = rows.Item(3)
    Debug.Print Err.Number
    Err.Clear
    Set col = cols.Item("Invalid")
    Debug.Print Err.Number
End Sub
"#;
        let result = run_workbook_macro(&mut document, worksheet, source, "Main", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "ListColumns\tListRows\t2\t2\tTrue\tTrue",
                "True\tTrue",
                "Qty\t1\t$B$2:$B$5\t$B$3:$B$4",
                "Revenue\t2\t$C$2:$C$5\t$C$3:$C$4",
                "True\t30",
                "1\t$B$3:$C$3",
                "2\t$B$4:$C$4",
                "0\tTrue",
                "9",
                "9",
            ]
        );
        assert_eq!(document.undo_len(), baseline + 1);
        assert!(document.undo());
        let sheet =
            ibis_doc_model::sheet_calc::sheet_of_slide(&document.presentation().slides[0]).unwrap();
        assert!(sheet.cell(3, 2).is_none());
    }
}
