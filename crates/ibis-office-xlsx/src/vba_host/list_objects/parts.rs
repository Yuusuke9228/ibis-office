// SPDX-License-Identifier: AGPL-3.0-only

use std::{collections::BTreeMap, sync::Arc};

use ibis_doc_model::{CellEdit, CellInput, CellRange, Command, SheetCommand, SheetTable};
use ibis_doc_model::sheet_command::{PutCell, shift_cell_band_formula};
use ibis_vba::{HostError, ObjectHandle, Value};

use super::table_member_range;
use crate::vba_host::{
    APPLICATION_OBJECT, MAX_CELL_TEXT_BYTES, MAX_CELL_WRITES, MAX_COLUMN, MAX_RANGE_OBJECTS,
    MAX_ROW, RangeView, WorksheetHost, XL_CREATOR_CODE, address_flag, excel_index,
    range_delete::delete_cost,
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

    pub(crate) fn at(self, index: u32) -> Self {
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

    fn check_space(&self, part: TablePart) -> Result<(), HostError> {
        if !self.handles.contains_key(&part) && self.entries.len() == MAX_RANGE_OBJECTS {
            return Err(HostError::new(
                28,
                "VBA table row or column object limit exceeded",
            ));
        }
        Ok(())
    }

    fn object(&mut self, part: TablePart) -> Result<Value, HostError> {
        if let Some(handle) = self.handles.get(&part) {
            return Ok(Value::Object(*handle));
        }
        self.check_space(part)?;
        let handle = ObjectHandle(BASE + self.entries.len() as u64);
        self.entries.push(part);
        self.handles.insert(part, handle);
        Ok(Value::Object(handle))
    }
}

impl WorksheetHost<'_> {
    pub(crate) fn set_list_part_member(
        &mut self,
        part: TablePart,
        member: &str,
        arguments: &[Value],
        value: Value,
    ) -> Result<(), HostError> {
        if let Kind::Column(column) = part.kind
            && member == "totalscalculation"
        {
            if !arguments.is_empty() {
                return Err(HostError::new(450, "TotalsCalculation takes no arguments"));
            }
            return self.set_list_column_total(ObjectHandle(part.table), column, value);
        }
        let (Kind::Column(column), "name") = (part.kind, member) else {
            return Err(HostError::new(
                438,
                "Table row or column property is read-only or unsupported",
            ));
        };
        if !arguments.is_empty() {
            return Err(HostError::new(450, "ListColumn.Name takes no arguments"));
        }
        let (sheet, index, table) = self.table_from_handle(ObjectHandle(part.table))?;
        let old = table
            .columns
            .get(column as usize)
            .ok_or_else(invalid_index)?;
        let name = match value {
            Value::Text(name) => name,
            Value::Null => return Err(HostError::new(94, "Invalid use of Null")),
            _ => return Err(HostError::new(13, "ListColumn.Name requires a string")),
        };
        if name.trim().is_empty() || name.encode_utf16().count() > 255 || name.contains('\0') {
            return Err(HostError::new(1004, "Invalid table column name"));
        }
        if &name == old {
            return Ok(());
        }
        let targets = (table.header_rows != 0).then(|| {
            [CellRange {
                first_row: table.range.first_row,
                last_row: table.range.first_row,
                first_column: table.range.first_column + column,
                last_column: table.range.first_column + column,
            }]
        });
        if name.len() > MAX_CELL_TEXT_BYTES - self.text_bytes
            || (targets.is_some() && self.writes == MAX_CELL_WRITES)
        {
            return Err(HostError::new(1004, "VBA cell write limit exceeded"));
        }
        let text_bytes = name.len();
        self.apply_cell_edits(
            sheet,
            targets.as_ref().map(|areas| areas.as_slice()),
            Vec::new(),
            text_bytes,
            vec![Command::Sheet(SheetCommand::RenameTableColumn {
                sheet,
                index,
                column: column as usize,
                name,
            })],
        )?;
        self.writes += usize::from(targets.is_some());
        Ok(())
    }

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
        let (worksheet, table_index, table) = self.table_from_handle(ObjectHandle(part.table))?;
        let count = part_count(table, part.kind)?;
        let value = match (part.kind, member, arguments) {
            (_, "parent", []) => Value::Object(ObjectHandle(part.table)),
            (_, "application", []) => Value::Object(APPLICATION_OBJECT),
            (_, "creator", []) => Value::Long(XL_CREATOR_CODE),
            (Kind::Columns, "add", arguments) => {
                let index = match arguments {
                    [] | [Value::Missing] => count,
                    [value] => part_index(value)?,
                    _ => return Err(HostError::new(450, "ListColumns.Add takes Position")),
                };
                if index > count {
                    return Err(invalid_index());
                }
                let new_column = TablePart {
                    table: part.table,
                    kind: Kind::Column(index),
                };
                self.ranges.tables.parts.check_space(new_column)?;
                let table = table.clone();
                self.edit_table_column(worksheet, table_index, table, index, true)?;
                self.ranges.tables.parts.object(new_column)?
            }
            (Kind::Column(index), "delete", []) => {
                let table = table.clone();
                self.edit_table_column(worksheet, table_index, table, index, false)?;
                Value::Empty
            }
            (Kind::Rows, "add", arguments) => {
                if arguments.len() > 2 {
                    return Err(HostError::new(
                        450,
                        "ListRows.Add takes Position and AlwaysInsert",
                    ));
                }
                let index = match arguments.first() {
                    None | Some(Value::Missing) => count,
                    Some(value) => part_index(value)?,
                };
                if index > count {
                    return Err(invalid_index());
                }
                let always_insert = address_flag(arguments.get(1), true)?;
                let new_row = TablePart {
                    table: part.table,
                    kind: Kind::Row(index),
                };
                self.ranges.tables.parts.check_space(new_row)?;
                let table = table.clone();
                self.edit_table_row(worksheet, table_index, table, index, Some(always_insert))?;
                self.ranges.tables.parts.object(new_row)?
            }
            (Kind::Row(index), "delete", []) => {
                let table = table.clone();
                self.edit_table_row(worksheet, table_index, table, index, None)?;
                Value::Empty
            }
            _ => match read_part(table, part.kind, member, arguments)? {
                PartValue::Scalar(value) => value,
                PartValue::Item(kind) => self.ranges.tables.parts.object(TablePart { table: part.table, kind })?,
                PartValue::Area(area) => return self.register_range(worksheet, Arc::from([area]), RangeView::Cells),
                PartValue::Unknown => return Ok(None),
            },
        };
        Ok(Some(value))
    }

    fn edit_table_column(
        &mut self,
        worksheet: ibis_doc_model::SlideId,
        table_index: usize,
        mut table: SheetTable,
        index: u32,
        insert: bool,
    ) -> Result<(), HostError> {
        let sheet = self.sheet(worksheet)?;
        if sheet.protection.is_some() {
            return Err(HostError::new(
                1004,
                "Worksheet protection restricts changing table columns",
            ));
        }
        let area = table.range;
        let column = area.first_column + index;
        let changed = CellRange {
            first_column: column,
            last_column: column,
            ..area
        };
        let old_width = table.columns.len();
        let ordinal = index as usize;
        let mut cells = Vec::new();
        let (mut commands, writes) = if insert {
            table.range.last_column = area
                .last_column
                .checked_add(1)
                .filter(|&last| last <= MAX_COLUMN)
                .ok_or_else(|| {
                    HostError::new(1004, "Table cannot extend past the last worksheet column")
                })?;
            let base = if ibis_formats::english_names() {
                "Column"
            } else {
                "列"
            };
            let name = (1..)
                .map(|i| format!("{base}{i}"))
                .find(|name| {
                    !table
                        .columns
                        .iter()
                        .any(|existing| existing.eq_ignore_ascii_case(name))
                })
                .ok_or_else(invalid_index)?;
            if table.header_rows > 0 {
                cells.push(ibis_doc_model::sheet_command::PutCell {
                    row: area.first_row,
                    column,
                    input: CellInput::Value(ibis_doc_model::CellValue::Text(name.clone())),
                    style: None,
                });
            }
            table.columns.insert(ordinal, name);
            if !table.totals.is_empty() {
                table.totals.resize(old_width, Default::default());
                table.totals.insert(ordinal, Default::default());
            }
            if let Some(filter) = table.filter.as_mut() {
                filter.remap_columns(|field| Some(field + u32::from(field >= column)));
            }
            self.prepare_partial_insert(worksheet, changed, false, ordinal == 0, Some(table_index))?
        } else {
            if old_width <= 1 {
                return Err(HostError::new(1004, "Cannot delete the sole table column"));
            }
            table.range.last_column -= 1;
            table.columns.remove(ordinal);
            if table.totals.len() > ordinal {
                table.totals.remove(ordinal);
            }
            if let Some(filter) = table.filter.as_mut() {
                filter.remap_columns(|field| (field != column).then(|| field - u32::from(field > column)));
            }
            let writes = delete_cost(
                sheet,
                changed,
                false,
                MAX_CELL_WRITES - self.writes,
                Some(table_index),
            )?;
            (
                vec![Command::Sheet(SheetCommand::InsertOrDeleteCells {
                    sheet: worksheet,
                    range: changed,
                    down: false,
                    insert: false,
                })],
                writes,
            )
        };
        commands.push(Command::Sheet(SheetCommand::SetTable {
            sheet: worksheet,
            index: table_index,
            table: Some(table),
            cells,
        }));
        self.apply_cell_edits(worksheet, Some(&[changed]), Vec::new(), 0, commands)?;
        self.writes += writes;
        Ok(())
    }

    fn edit_table_row(
        &mut self,
        worksheet: ibis_doc_model::SlideId,
        table_index: usize,
        mut table: SheetTable,
        index: u32,
        insert: Option<bool>,
    ) -> Result<(), HostError> {
        let sheet = self.sheet(worksheet)?;
        if sheet.protection.is_some() {
            return Err(HostError::new(
                1004,
                "Worksheet protection restricts changing table rows",
            ));
        }
        let area = table.range;
        let row = area.first_row + table.header_rows + index;
        let changed = CellRange {
            first_row: row,
            last_row: row,
            ..area
        };
        let mut cells = Vec::new();
        let (mut commands, writes) = if let Some(always_insert) = insert {
            let last = area
                .last_row
                .checked_add(1)
                .filter(|&last| last <= MAX_ROW)
                .ok_or_else(|| {
                    HostError::new(1004, "Table cannot extend past the last worksheet row")
                })?;
            let extension = CellRange {
                first_row: last,
                last_row: last,
                ..area
            };
            let content_below = sheet.cells_in_rows(last, last).iter().any(|cell| {
                extension.contains_cell(cell.row, cell.column)
                    && (!cell.value.is_empty() || cell.formula.is_some())
            });
            let shifts = always_insert || content_below || row <= area.last_row;
            let sheet_name = ibis_doc_model::sheet_calc::worksheet_tabs(self.staged.presentation())
                .find_map(|(id, name)| (id == Some(worksheet)).then_some(name))
                .unwrap_or_default();
            for column in area.first_column..=area.last_column {
                let Some((first, formula)) = table.calculated_column_formula(sheet, column) else {
                    continue;
                };
                let anchor = row.saturating_sub(1).max(first);
                let formula = ibis_calc::formula::shift(formula, i64::from(anchor - first), 0);
                let (anchor, formula) = if shifts {
                    (anchor + u32::from(anchor >= row),
                     shift_cell_band_formula(&formula, sheet_name, sheet_name, changed, true, true))
                } else {
                    (anchor, formula)
                };
                cells.push(PutCell {
                    row,
                    column,
                    input: CellInput::Formula(ibis_calc::formula::shift(
                        &formula, i64::from(row) - i64::from(anchor), 0,
                    )),
                    style: None,
                });
            }
            table.range.last_row = last;
            if shifts {
                self.prepare_partial_insert(
                    worksheet,
                    changed,
                    true,
                    index == 0 && row <= area.last_row,
                    Some(table_index),
                )?
            } else {
                if super::table_conflicts(sheet, extension, Some(table_index)) {
                    return Err(HostError::new(
                        1004,
                        "Table extension overlaps other worksheet content",
                    ));
                }
                let expansion = (last >= sheet.rows.len() as u32)
                    .then(|| {
                        Command::Sheet(SheetCommand::SetCells {
                            sheet: worksheet,
                            edits: vec![CellEdit {
                                row: last,
                                column: area.first_column,
                                input: CellInput::Clear,
                            }],
                        })
                    })
                    .into_iter()
                    .collect();
                let writes = cells.len();
                if writes > MAX_CELL_WRITES - self.writes {
                    return Err(HostError::new(28, "VBA cell write limit exceeded"));
                }
                (expansion, writes)
            }
        } else {
            if area.first_row == area.last_row {
                return Err(HostError::new(
                    1004,
                    "Cannot delete the only row of a headerless table",
                ));
            }
            let writes = delete_cost(
                sheet,
                changed,
                true,
                MAX_CELL_WRITES - self.writes,
                Some(table_index),
            )?;
            table.range.last_row -= 1;
            (
                vec![Command::Sheet(SheetCommand::InsertOrDeleteCells {
                    sheet: worksheet,
                    range: changed,
                    down: true,
                    insert: false,
                })],
                writes,
            )
        };
        commands.push(Command::Sheet(SheetCommand::SetTable {
            sheet: worksheet,
            index: table_index,
            table: Some(table),
            cells,
        }));
        self.apply_cell_edits(worksheet, Some(&[changed]), Vec::new(), 0, commands)?;
        self.writes += writes;
        Ok(())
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

pub(crate) enum PartValue {
    Scalar(Value),
    Item(Kind),
    Area(CellRange),
    Unknown,
}

pub(crate) fn part_count(table: &SheetTable, kind: Kind) -> Result<u32, HostError> {
    let body = table_member_range(table, "databodyrange")?;
    let columns = matches!(kind, Kind::Columns | Kind::Column(_));
    let count = if columns {
        column_count(table)?
    } else {
        body.map_or(0, |body| body.last_row - body.first_row + 1)
    };
    if let Kind::Column(index) | Kind::Row(index) = kind
        && index >= count
    {
        return Err(invalid_index());
    }
    Ok(count)
}

pub(crate) fn read_part(
    table: &SheetTable,
    kind: Kind,
    member: &str,
    arguments: &[Value],
) -> Result<PartValue, HostError> {
    let count = part_count(table, kind)?;
    let body = table_member_range(table, "databodyrange")?;
    let value = match (kind, member, arguments) {
        (Kind::Columns | Kind::Rows, "count", []) => Value::Long(count as i32),
        (Kind::Columns | Kind::Rows, "item", [] | [Value::Missing]) => {
            return Err(HostError::new(449, "Item requires Index"));
        }
        (Kind::Columns | Kind::Rows, "item", [value]) => {
            let index = match value {
                Value::Text(name) if kind == Kind::Columns => {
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
            return Ok(PartValue::Item(kind.at(index)));
        }
        (Kind::Column(index) | Kind::Row(index), "index", []) => Value::Long(index as i32 + 1),
        (Kind::Column(index), "name", []) => Value::Text(table.columns[index as usize].clone()),
        (Kind::Column(index), "totalscalculation", []) => {
            Value::Long(super::totals::calculation(table, index))
        }
        (Kind::Column(index), "range" | "databodyrange" | "total", []) => {
            let area = match member {
                "range" => Some(table.range),
                "total" => super::table_member_range(table, "totalsrowrange")?,
                _ => body,
            };
            let Some(area) = area else {
                return Ok(PartValue::Scalar(Value::Nothing));
            };
            let column = area.first_column + index;
            return Ok(PartValue::Area(CellRange {
                first_column: column,
                last_column: column,
                ..area
            }));
        }
        (Kind::Row(index), "range", []) => {
            let area = body.ok_or_else(invalid_index)?;
            let row = area.first_row + index;
            return Ok(PartValue::Area(CellRange {
                first_row: row,
                last_row: row,
                ..area
            }));
        }
        (
            _,
            "parent" | "application" | "creator" | "count" | "item" | "index" | "name" | "range"
            | "databodyrange",
            [_first, ..],
        ) => {
            return Err(HostError::new(
                450,
                "Wrong number of table row or column arguments",
            ));
        }
        _ => return Ok(PartValue::Unknown),
    };
    Ok(PartValue::Scalar(value))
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
    use ibis_formats::{Kind, blank, blank_file, open};

    #[test]
    fn vba_list_rows_fill_calculated_columns_on_insert_and_append() {
        let opened = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(opened.presentation);
        let worksheet = document.presentation().slides[0].id;
        let code = r#"
Sub Seed()
    Dim sales As ListObject
    Range("A1:D1").Value2 = Array("Units", "Doubled", "Fixed", "Override")
    Range("A2:A4").Value2 = 3
    Range("A8").Value2 = 11
    Range("B2:B4").FormulaR1C1 = "=RC[-1]*2"
    Range("C2:C4").Formula = "=$A$8*2"
    Range("D2").Value2 = 9
    Range("D3").Formula = "=A3*5"
    Set sales = ActiveSheet.ListObjects.Add(xlSrcRange, Range("A1:D4"), , xlYes)
    sales.Name = "Sales"
End Sub

Sub AddRows()
    Dim sales As ListObject
    Set sales = ActiveSheet.ListObjects("Sales")
    sales.ListRows.Add Position:=1
    Debug.Print Range("B2").Formula, Range("C2").Formula, IsEmpty(Range("D2").Value2)
    sales.ListRows.Add Position:=3
    Debug.Print Range("B4").Formula, Range("C4").Formula, IsEmpty(Range("D4").Value2)
    sales.ListRows.Add AlwaysInsert:=False
    Debug.Print Range("B7").Formula, Range("C7").Formula, IsEmpty(Range("D7").Value2)
    Debug.Print Range("C2").Value2, Range("C7").Value2, sales.ListRows.Count
End Sub

Sub Inspect()
    Debug.Print Range("B7").Formula, Range("C7").Formula, Range("C7").Value2, ActiveSheet.ListObjects("Sales").ListRows.Count
End Sub
"#;
        run_workbook_macro(&mut document, worksheet, code, "Seed", &[]).unwrap();
        let result = run_workbook_macro(&mut document, worksheet, code, "AddRows", &[]).unwrap();
        assert_eq!(result.immediate_output, [
            "=A2*2\t=$A$9*2\tTrue",
            "=A4*2\t=$A$10*2\tTrue",
            "=A7*2\t=$A$10*2\tTrue",
            "22\t22\t6",
        ]);
        assert!(document.undo());
        let result = run_workbook_macro(&mut document, worksheet, code, "Inspect", &[]).unwrap();
        assert_eq!(result.immediate_output, ["\t\t\t3"]);
        assert!(document.redo());

        let saved = opened.source.save(document.presentation(), Default::default()).unwrap();
        let reopened = open(saved).unwrap();
        let mut document = Document::new(reopened.presentation);
        let worksheet = document.presentation().slides[0].id;
        let result = run_workbook_macro(&mut document, worksheet, code, "Inspect", &[]).unwrap();
        assert_eq!(result.immediate_output, ["=A7*2\t=$A$10*2\t22\t6"]);
    }

    #[test]
    fn vba_rename_table_column_updates_header_and_structured_formulas_and_undo() {
        let opened = ibis_formats::open(ibis_formats::blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(opened.presentation);
        let sheet = document.presentation().slides[0].id;
        let code = r##"
Sub Seed()
    Range("A1").Value2 = "Amount"
    Range("B1").Value2 = "Double"
    Range("A2").Value2 = 17
    ActiveSheet.ListObjects.Add xlSrcRange, Range("A1:B2"), , xlYes
    Range("B2").Formula = "=[@Amount]*2"
    Range("E2").Formula = "=SUM(" & ActiveSheet.ListObjects(1).Name & "[Amount])"
End Sub

Sub RenameColumn()
    Dim col As ListColumn
    Set col = ActiveSheet.ListObjects(1).ListColumns("Amount")
    col.Name = "#Net [USD]"
    Debug.Print col.Name, Range("A1").Value2, Range("B2").Value2, Range("E2").Value2
    On Error Resume Next
    col.Name = "double"
    Debug.Print Err.Number, col.Name
End Sub
"##;
        run_workbook_macro(&mut document, sheet, code, "Seed", &[]).unwrap();
        let original = document.presentation().clone();
        let result = run_workbook_macro(&mut document, sheet, code, "RenameColumn", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            ["#Net [USD]\t#Net [USD]\t34\t17", "1004\t#Net [USD]"]
        );
        let bytes = opened
            .source
            .save(document.presentation(), Default::default())
            .unwrap();
        let reopened = ibis_formats::open(bytes).unwrap();
        let worksheet =
            ibis_doc_model::sheet_calc::sheet_of_slide(&reopened.presentation.slides[0]).unwrap();
        assert_eq!(worksheet.tables[0].columns[0], "#Net [USD]");
        assert!(
            worksheet
                .cell(1, 1)
                .unwrap()
                .formula
                .as_deref()
                .unwrap()
                .contains("'#Net '[USD']")
        );
        assert!(
            worksheet
                .cell(1, 4)
                .unwrap()
                .formula
                .as_deref()
                .unwrap()
                .contains("'#Net '[USD']")
        );
        assert!(document.undo());
        assert_eq!(document.presentation(), &original);
    }

    #[test]
    fn vba_list_column_edits_keep_existing_xml_column_metadata_attached_by_name() {
        let opened = ibis_formats::open(ibis_formats::blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(opened.presentation);
        let sheet = document.presentation().slides[0].id;
        let code = r#"
Sub Build()
    Range("A1").Value2 = "Item"
    Range("B1").Value2 = "Amount"
    Range("A2").Value2 = "A"
    Range("B2").Value2 = 17
    ActiveSheet.ListObjects.Add xlSrcRange, Range("A1:B2"), , xlYes
    Range("C2").Value2 = "shifted"
    Range("C4").Value2 = "unaffected"
End Sub

Sub Change()
    Dim table As ListObject, added As ListColumn
    Set table = ActiveSheet.ListObjects(1)
    Set added = table.ListColumns.Add(Position:=2)
    Debug.Print added.Range.Address, Range("C2").Value2, Range("D2").Value2, Range("C4").Value2
    table.ListColumns("Item").Delete
    Debug.Print table.ListColumns.Count, table.ListColumns("Amount").Index, Range("B2").Value2
End Sub
"#;
        run_workbook_macro(&mut document, sheet, code, "Build", &[]).unwrap();
        let bytes = opened
            .source
            .save(document.presentation(), Default::default())
            .unwrap();
        let mut package = ibis_ooxml::Package::open(bytes).unwrap();
        let part = package
            .names()
            .find(|name| name.starts_with("xl/tables/"))
            .unwrap()
            .to_owned();
        let table = package.xml_mut(&part).unwrap();
        let root = table.root_element().unwrap();
        let list = table.child(root, "tableColumns").unwrap();
        let amount = table.children_named(list, "tableColumn").nth(1).unwrap();
        let amount_id = table.attr(amount, "id").unwrap().to_owned();
        table.set_attr(amount, "uniqueName", "OriginalAmount");
        let opened = ibis_formats::open(package.save(Default::default()).unwrap()).unwrap();
        let mut document = Document::new(opened.presentation);
        let sheet = document.presentation().slides[0].id;
        let output = run_workbook_macro(&mut document, sheet, code, "Change", &[]).unwrap();
        assert_eq!(
            output.immediate_output,
            ["$B$1:$B$2\t17\tshifted\tunaffected", "2\t2\t17",]
        );
        let saved = opened
            .source
            .save(document.presentation(), Default::default())
            .unwrap();
        let saved = ibis_ooxml::Package::open(saved).unwrap();
        let table = saved.xml(&part).unwrap();
        let root = table.root_element().unwrap();
        let list = table.child(root, "tableColumns").unwrap();
        let columns: Vec<_> = table.children_named(list, "tableColumn").collect();
        assert_eq!(columns.len(), 2);
        assert_eq!(table.attr(columns[1], "name"), Some("Amount"));
        assert_eq!(table.attr(columns[1], "id"), Some(amount_id.as_str()));
        assert_eq!(table.attr(columns[1], "uniqueName"), Some("OriginalAmount"));
        assert_ne!(table.attr(columns[0], "id"), Some(amount_id.as_str()));
    }

    #[test]
    fn vba_list_rows_change_only_table_columns_and_respect_always_insert() {
        let opened = ibis_formats::open(ibis_formats::blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(opened.presentation);
        let sheet = document.presentation().slides[0].id;
        let output = run_workbook_macro(&mut document, sheet, r#"
Sub EditRows()
    Dim sales As ListObject, added As ListRow
    Range("A1").Value2 = "Qty"
    Range("B1").Value2 = "Amount"
    Range("A2").Value2 = 10
    Range("A3").Value2 = 20
    Set sales = ActiveSheet.ListObjects.Add(xlSrcRange, Range("A1:B3"), , xlYes)
    Range("A4").Value2 = "below"
    Range("C2").Value2 = "neighbor"
    Set added = sales.ListRows.Add(AlwaysInsert:=False, Position:=2)
    Debug.Print added.Index, added.Range.Address, Range("A4").Value2, Range("A5").Value2, Range("C2").Value2
    added.Delete
    Debug.Print sales.ListRows.Count, Range("A3").Value2, Range("A4").Value2
    Range("A4").ClearContents
    Range("A5").Value2 = "far"
    Set added = sales.ListRows.Add(AlwaysInsert:=False)
    added.Range.Cells(1, 1).Value2 = 50
    Debug.Print sales.ListRows.Count, added.Range.Address, Range("A5").Value2
End Sub
"#, "EditRows", &[]).unwrap().immediate_output;
        assert_eq!(
            output,
            [
                "2\t$A$3:$B$3\t20\tbelow\tneighbor",
                "2\t20\tbelow",
                "3\t$A$4:$B$4\tfar",
            ]
        );
        let saved = opened
            .source
            .save(document.presentation(), Default::default())
            .unwrap();
        let reopened = ibis_formats::open(saved).unwrap();
        let worksheet =
            ibis_doc_model::sheet_calc::sheet_of_slide(&reopened.presentation.slides[0]).unwrap();
        assert_eq!(worksheet.tables[0].range.last_row, 3);
        assert_eq!(
            worksheet.cell(3, 0).unwrap().value,
            ibis_doc_model::CellValue::Number(50.)
        );
        assert!(document.undo());
        assert!(
            ibis_doc_model::sheet_calc::sheet_of_slide(&document.presentation().slides[0])
                .unwrap()
                .tables
                .is_empty()
        );
    }

    #[test]
    fn vba_list_parts_enumerate_rows_and_columns_and_keep_live_ranges() {
        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let sales = SheetTable {
            object_name: None,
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
            object_name: None,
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
