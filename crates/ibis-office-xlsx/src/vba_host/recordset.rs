// SPDX-License-Identifier: AGPL-3.0-only

use ibis_doc_model::{CellInput, CellRange};
use ibis_vba::{HostError, ObjectHandle, Value, VbaArray};

use super::{MAX_CELL_WRITES, WorksheetHost, cell_input, range_geometry_argument};

pub(super) const PARAMETERS: &[&str] = &["data", "maxrows", "maxcolumns"];

impl WorksheetHost<'_> {
    pub(super) fn copy_from_recordset(
        &mut self,
        target: ObjectHandle,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if arguments.len() > 3 {
            return Err(HostError::new(
                450,
                "CopyFromRecordset takes up to three arguments",
            ));
        }
        let recordset = match arguments.first() {
            Some(Value::Object(object))
                if self.ranges.automation.type_name(*object) == Some("Recordset") =>
            {
                *object
            }
            Some(Value::Nothing) => {
                return Err(HostError::new(91, "Recordset object variable is not set"));
            }
            None | Some(Value::Missing) => {
                return Err(HostError::new(449, "CopyFromRecordset requires Data"));
            }
            _ => {
                return Err(HostError::new(
                    13,
                    "CopyFromRecordset requires an ADO Recordset",
                ));
            }
        };
        let limit = |index| -> Result<Option<usize>, HostError> {
            let Some(value) = range_geometry_argument(arguments.get(index))? else {
                return Ok(None);
            };
            usize::try_from(value)
                .ok()
                .filter(|&value| value > 0)
                .map(Some)
                .ok_or_else(|| HostError::new(1004, "CopyFromRecordset requires positive limits"))
        };
        let (max_rows, max_columns) = (limit(1)?, limit(2)?);
        let target = self.range(target)?;
        let area = target
            .areas
            .first()
            .ok_or_else(|| HostError::new(1004, "No destination cell"))?;
        let (first_row, first_column) = (area.first_row, area.first_column);
        let automation = &mut self.ranges.automation;
        if at_end(automation, recordset)? {
            return Ok(Some(Value::Long(0)));
        }
        let Some(Value::Object(fields)) = automation.member(recordset, "fields", &[])? else {
            return Err(invalid_recordset());
        };
        let Some(Value::Long(count)) = automation.member(fields, "count", &[])? else {
            return Err(invalid_recordset());
        };
        let count = usize::try_from(count)
            .ok()
            .filter(|&count| count > 0)
            .ok_or_else(invalid_recordset)?;
        let columns = max_columns.unwrap_or(count).min(count);
        let column_room = (ibis_calc::formula::MAX_COLUMN - first_column + 1) as usize;
        if columns > column_room {
            return Err(HostError::new(
                1004,
                "The recordset fields do not fit on the worksheet",
            ));
        }
        let row_room = (ibis_calc::formula::MAX_ROW - first_row + 1) as usize;
        let requested = max_rows.unwrap_or(row_room).min(row_room);
        let rows = requested.min((MAX_CELL_WRITES - self.writes) / columns);
        if rows == 0 {
            return Err(HostError::new(28, "VBA cell write limit exceeded"));
        }

        let mut fetch = vec![Value::Long(rows as i32)];
        if columns < count {
            let fields = VbaArray::from_automation_values(
                vec![(0, columns as i32 - 1)],
                (0..columns as i32).map(Value::Long).collect(),
            )
            .expect("zero-based field selection");
            fetch.extend([Value::Missing, Value::Array(Box::new(fields))]);
        }
        let Some(Value::Array(data)) = automation.member(recordset, "getrows", &fetch)? else {
            return Err(invalid_recordset());
        };
        let &[(first_field, last_field), (first_record, last_record)] = data.bounds() else {
            return Err(invalid_recordset());
        };
        let field_count = i64::from(last_field) - i64::from(first_field) + 1;
        let record_count = i64::from(last_record) - i64::from(first_record) + 1;
        if field_count != columns as i64 || !(0..=rows as i64).contains(&record_count) {
            return Err(invalid_recordset());
        }
        if record_count as usize == rows && rows < requested && !at_end(automation, recordset)? {
            return Err(HostError::new(28, "VBA cell write limit exceeded"));
        }
        if record_count == 0 {
            return Ok(Some(Value::Long(0)));
        }
        let area = CellRange {
            first_row,
            first_column,
            last_row: first_row + record_count as u32 - 1,
            last_column: first_column + columns as u32 - 1,
        };
        let date1904 = self
            .staged
            .presentation()
            .workbook
            .as_ref()
            .is_some_and(|book| book.date1904);
        self.write_range(target.worksheet, &[area], |_, row, column, format| {
            let field = first_field + (column - first_column) as i32;
            let record = first_record + (row - first_row) as i32;
            let value = data
                .value_at(&[field, record])
                .ok_or_else(invalid_recordset)?;
            if value == Value::Null {
                return Ok((CellInput::Clear, None));
            }
            if matches!(value, Value::Object(_) | Value::Nothing | Value::Array(_)) {
                return Err(HostError::new(
                    1004,
                    "OLE objects cannot be copied into worksheet cells",
                ));
            }
            let date = matches!(value, Value::Date(_));
            let auto_format =
                (date && format.eq_ignore_ascii_case("General")).then_some("m/d/yy h:mm");
            let property = if date { "value" } else { "recordset" };
            Ok((
                cell_input(value, property, date1904, (row, column))?,
                auto_format,
            ))
        })?;
        Ok(Some(Value::Long(record_count as i32)))
    }
}

fn at_end(
    automation: &mut crate::vba_com::Objects,
    recordset: ObjectHandle,
) -> Result<bool, HostError> {
    match automation.member(recordset, "eof", &[])? {
        Some(Value::Boolean(end)) => Ok(end),
        _ => Err(invalid_recordset()),
    }
}

fn invalid_recordset() -> HostError {
    HostError::new(1004, "ADO did not return a valid recordset")
}

#[cfg(test)]
mod tests {
    #[test]
    fn vba_copy_from_ado_recordset_copies_rows_in_order_without_interpreting_text() {
        let opened =
            ibis_formats::open(ibis_formats::blank_file(ibis_formats::Kind::Workbook).unwrap())
                .unwrap();
        let mut document = ibis_doc_model::Document::new(opened.presentation);
        let sheet = document.presentation().slides[0].id;
        let code = r#"
Sub ImportRecords()
    Dim records As Object
    Set records = CreateObject("ADODB.Recordset")
    records.CursorLocation = 3
    records.Fields.Append "Qty", 3
    records.Fields.Append "Description", 202, 40
    records.Open
    records.AddNew Array("Qty", "Description"), Array(11, "=1+2")
    records.AddNew Array("Qty", "Description"), Array(22, "Second")
    records.MoveFirst
    Debug.Print Range("B2").CopyFromRecordset(MaxColumns:=2, Data:=records), records.EOF
    Debug.Print Range("B2").Value2, Range("C2").Value2, Range("C2").HasFormula
    Debug.Print Range("B3").Value2, Range("C3").Value2
    Debug.Print Range("B4").CopyFromRecordset(records)
    records.Close
End Sub
"#;
        let result =
            crate::vba_host::run_workbook_macro(&mut document, sheet, code, "ImportRecords", &[])
                .unwrap();
        assert_eq!(
            result.immediate_output,
            ["2\tTrue", "11\t=1+2\tFalse", "22\tSecond", "0"]
        );
        assert!(document.undo());
        let sheet =
            ibis_doc_model::sheet_calc::sheet_of_slide(&document.presentation().slides[0]).unwrap();
        assert!(sheet.cell(1, 1).is_none_or(|cell| cell.value.is_empty()));
    }
}
