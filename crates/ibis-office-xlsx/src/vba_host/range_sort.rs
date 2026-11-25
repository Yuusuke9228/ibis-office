// SPDX-License-Identifier: AGPL-3.0-only

use ibis_doc_model::sheet_command::SortBy;
use ibis_doc_model::{CellRange, Command, SheetCommand, SlideId};
use ibis_vba::{HostError, Value};

use super::{
    MAX_CELL_WRITES, MAX_COLUMN, MAX_ROW, RangeObject, RangeView, WorksheetHost, address_flag,
    ensure_writable, parse_range_at, range_cells, range_count, range_geometry_argument,
};

pub(super) const PARAMETERS: &[&str] = &[
    "key1",
    "order1",
    "key2",
    "type",
    "order2",
    "key3",
    "order3",
    "header",
    "ordercustom",
    "matchcase",
    "orientation",
    "sortmethod",
    "dataoption1",
    "dataoption2",
    "dataoption3",
];

impl WorksheetHost<'_> {
    pub(super) fn sort_range(
        &mut self,
        range: &RangeObject,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if arguments.len() > PARAMETERS.len() {
            return Err(HostError::new(450, "Too many Range.Sort arguments"));
        }
        let &[mut area] = range.areas.as_ref() else {
            return Err(HostError::new(
                1004,
                "Range.Sort requires a contiguous range",
            ));
        };
        let workbook_sort = |argument, expected| {
            range_geometry_argument(arguments.get(argument))
                .map(|value| value.is_none_or(|value| value == expected))
        };
        if arguments
            .get(3)
            .is_some_and(|value| *value != Value::Missing)
            || !workbook_sort(8, 1)?
            || arguments
                .get(10)
                .is_some_and(|value| *value != Value::Missing)
            || arguments
                .get(11)
                .is_some_and(|value| *value != Value::Missing)
        {
            return Err(HostError::new(1004, "Unsupported Range.Sort options"));
        }
        let header = match range_geometry_argument(arguments.get(7))? {
            None | Some(2) => false,
            Some(1) => true,
            _ => {
                return Err(HostError::new(
                    1004,
                    "Range.Sort requires xlYes or xlNo for Header",
                ));
            }
        };
        let match_case = address_flag(arguments.get(9), false)?;
        let sheet = self.sheet(range.worksheet)?;
        if area.first_row == area.last_row && area.first_column == area.last_column {
            area = sheet.current_region(area.first_row, area.first_column);
        }
        let requested = area;
        if area.last_row == MAX_ROW || area.last_column == MAX_COLUMN {
            let mut last_row = area.first_row;
            let mut last_column = area.first_column;
            for cell in sheet.cells_in_rows(area.first_row, area.last_row) {
                if requested.contains_cell(cell.row, cell.column) {
                    last_row = last_row.max(cell.row);
                    last_column = last_column.max(cell.column);
                }
            }
            if area.last_row == MAX_ROW {
                area.last_row = last_row;
            }
            if area.last_column == MAX_COLUMN {
                area.last_column = last_column;
            }
        }
        let mut keys = Vec::with_capacity(3);
        for (key_index, order_index, data_index) in [(0, 1, 12), (2, 4, 13), (5, 6, 14)] {
            let order = match range_geometry_argument(arguments.get(order_index))? {
                None | Some(1) => true,
                Some(2) => false,
                _ => return Err(HostError::new(1004, "Invalid Range.Sort order")),
            };
            let column = match arguments.get(key_index) {
                None | Some(Value::Missing) if key_index == 0 => area.first_column,
                None | Some(Value::Missing) => continue,
                Some(key) => self.sort_key_column(range.worksheet, requested, key)?,
            };
            if keys.iter().any(|&(other, _)| other == column) {
                return Err(HostError::new(1004, "Duplicate Range.Sort key"));
            }
            let by = match range_geometry_argument(arguments.get(data_index))? {
                None | Some(0) => SortBy::Value(order),
                Some(1) => SortBy::ValueTextAsNumbers(order),
                _ => return Err(HostError::new(1004, "Invalid Range.Sort data option")),
            };
            keys.push((column, by));
        }
        if area.first_row + u32::from(header) >= area.last_row {
            return Ok(Some(Value::Boolean(true)));
        }
        let writes = range_count(area);
        if writes > (MAX_CELL_WRITES - self.writes) as u64 {
            return Err(HostError::new(28, "VBA cell write limit exceeded"));
        }
        let overlaps = |other: CellRange| area.intersection(other).is_some();
        if sheet.merges.iter().copied().any(overlaps)
            || sheet.legacy_array_regions.values().copied().any(overlaps)
            || sheet
                .spills
                .values()
                .any(|&spill| range_count(spill) > 1 && overlaps(spill))
            || sheet.pivots.iter().any(|pivot| {
                overlaps(pivot.location)
                    || crate::pivot_protect::page_block(pivot).is_some_and(overlaps)
            })
            || sheet
                .threads
                .iter()
                .any(|thread| area.contains_cell(thread.row, thread.column))
        {
            return Err(HostError::new(
                1004,
                "Range.Sort cannot move this worksheet content",
            ));
        }
        if let Some(protection) = &sheet.protection {
            if !protection.allowed.sort {
                return Err(HostError::new(
                    1004,
                    "Worksheet protection restricts sorting",
                ));
            }
            for (row, column) in range_cells(&[area]) {
                ensure_writable(sheet, row, column)?;
            }
        }
        let command = Command::Sheet(SheetCommand::SortByKeys {
            sheet: range.worksheet,
            range: area,
            keys,
            header,
            match_case,
        });
        self.apply_cell_edits(range.worksheet, Some(&[area]), Vec::new(), 0, vec![command])?;
        self.writes += writes as usize;
        Ok(Some(Value::Boolean(true)))
    }

    fn sort_key_column(
        &self,
        worksheet: SlideId,
        area: CellRange,
        key: &Value,
    ) -> Result<u32, HostError> {
        let invalid = || {
            HostError::new(
                1004,
                "Range.Sort key must identify a column in the sort range",
            )
        };
        let key = match key {
            Value::Object(handle) => {
                let key = self.range(*handle)?;
                if key.worksheet != worksheet
                    || key.view == RangeView::Areas
                    || key.areas.len() != 1
                {
                    return Err(invalid());
                }
                key.areas[0]
            }
            Value::Text(text) => match parse_range_at(text, None) {
                Ok(address) => address,
                Err(_) => match self.defined_range_on(worksheet, text)? {
                    Some((target, areas)) if target == worksheet && areas.len() == 1 => areas[0],
                    _ => return Err(invalid()),
                },
            },
            Value::Nothing => return Err(HostError::new(91, "Object variable not set")),
            _ => {
                return Err(HostError::new(
                    13,
                    "Expected a Range or range name for the sort key",
                ));
            }
        };
        if key.first_column != key.last_column || area.intersection(key).is_none() {
            return Err(invalid());
        }
        Ok(key.first_column)
    }
}

#[cfg(test)]
mod tests {
    use crate::vba_host::run_workbook_macro;
    use ibis_doc_model::Document;
    use ibis_formats::{Kind, blank};

    #[test]
    fn vba_range_sort_returns_a_boolean_variant() {
        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let result = run_workbook_macro(
            &mut document,
            worksheet,
            r#"
Sub Check()
    Dim sorted As Variant
    Range("A1").Value2 = 2
    Range("A2").Value2 = 1
    sorted = Range("A1:A2").Sort(Key1:=Range("A1"))
    Debug.Print VarType(sorted), sorted, Range("A1").Value2
End Sub
"#,
            "Check",
            &[],
        )
        .unwrap();
        assert_eq!(result.immediate_output, ["11\tTrue\t1"]);
    }
}
