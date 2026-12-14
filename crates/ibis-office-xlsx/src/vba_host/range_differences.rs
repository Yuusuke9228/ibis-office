// SPDX-License-Identifier: AGPL-3.0-only

use std::collections::BTreeMap;

use ibis_doc_model::{CellRange, CellValue, Sheet};
use ibis_vba::{HostError, Value};

use super::{
    MAX_RANGE_AREAS, MAX_RANGE_COMBINATION_CHECKS, RangeView, WorksheetHost, corners,
};

type Segment = (u32, u32);

fn differing_segments(
    start: u32,
    end: u32,
    matches: &[u32],
    different_by_default: bool,
) -> Vec<Segment> {
    let mut segments = Vec::new();
    if different_by_default {
        let mut position = start;
        for &matching in matches {
            if position < matching {
                segments.push((position, matching - 1));
            }
            position = matching + 1;
        }
        if position <= end {
            segments.push((position, end));
        }
    } else {
        for &different in matches {
            match segments.last_mut() {
                Some((_, end)) if *end + 1 == different => *end = different,
                _ => segments.push((different, different)),
            }
        }
    }
    segments
}

fn merge_lanes(sink: &mut Vec<CellRange>, lines: Segment, segments: &[Segment], across_rows: bool) {
    sink.extend(segments.iter().map(|&(start, end)| {
        if across_rows {
            corners(lines.0, start, lines.1, end)
        } else {
            corners(start, lines.0, end, lines.1)
        }
    }));
}

fn difference_areas(
    sheet: &Sheet,
    area: CellRange,
    comparison: CellRange,
    across_rows: bool,
    sink: &mut Vec<CellRange>,
) -> Result<(), HostError> {
    let (first, last) = if across_rows {
        (area.first_column, area.last_column)
    } else {
        (area.first_row, area.last_row)
    };
    let mut lanes: BTreeMap<u32, (&CellValue, Vec<u32>)> = BTreeMap::new();
    let references = if across_rows {
        sheet.cells_in_rows(area.first_row, area.last_row)
    } else {
        sheet.cells_in_rows(comparison.first_row, comparison.first_row)
    };
    let cells = sheet.cells_in_rows(area.first_row, area.last_row);
    if references.len().saturating_add(cells.len()) > MAX_RANGE_COMBINATION_CHECKS {
        return Err(HostError::new(
            28,
            "VBA range differences inspection limit exceeded",
        ));
    }
    for cell in references {
        let reference = if across_rows {
            cell.column == comparison.first_column
        } else {
            (area.first_column..=area.last_column).contains(&cell.column)
        };
        if reference && !cell.value.is_empty() {
            let lane = if across_rows { cell.row } else { cell.column };
            lanes.insert(lane, (&cell.value, Vec::new()));
        }
    }
    // Blank cells are implicit. Only nonempty cells affect the gaps or runs within a lane.
    let blank = CellValue::Empty;
    for cell in cells.iter().filter(|cell| {
        (area.first_column..=area.last_column).contains(&cell.column) && !cell.value.is_empty()
    }) {
        let (lane, position) = if across_rows {
            (cell.row, cell.column)
        } else {
            (cell.column, cell.row)
        };
        let (reference, positions) = lanes.entry(lane).or_insert_with(|| (&blank, Vec::new()));
        let equal = match (&cell.value, *reference) {
            (CellValue::Number(value), CellValue::Number(reference)) => value == reference,
            (value, reference) => value == reference,
        };
        if reference.is_empty() || equal {
            positions.push(position);
        }
    }

    let mut previous: Option<(Segment, Vec<Segment>)> = None;
    for (lane, (reference, positions)) in lanes {
        let segments = differing_segments(first, last, &positions, !reference.is_empty());
        if let Some((lines, last_segments)) = previous.as_mut()
            && lines.1 + 1 == lane
            && *last_segments == segments
        {
            lines.1 = lane;
            continue;
        }
        if let Some((lines, segments)) = previous.replace(((lane, lane), segments)) {
            merge_lanes(sink, lines, &segments, across_rows);
            if sink.len() > MAX_RANGE_AREAS {
                return Err(HostError::new(
                    1004,
                    "The difference range exceeds the area limit",
                ));
            }
        }
    }
    if let Some((lines, segments)) = previous {
        merge_lanes(sink, lines, &segments, across_rows);
    }
    Ok(())
}

impl WorksheetHost<'_> {
    pub(super) fn range_differences(
        &mut self,
        handle: ibis_vba::ObjectHandle,
        arguments: &[Value],
        across_rows: bool,
    ) -> Result<Option<Value>, HostError> {
        let [Value::Object(comparison)] = arguments else {
            return Err(HostError::new(
                if arguments.len() == 1 { 13 } else { 450 },
                "Differences requires a single comparison cell",
            ));
        };
        let range = self.function_range(handle)?;
        let comparison = self.function_range(*comparison)?;
        let &[area] = &*comparison.areas else {
            return Err(HostError::new(
                1004,
                "Comparison must be one cell on the same worksheet",
            ));
        };
        if comparison.source != range.source || comparison.view == RangeView::Areas
            || area.first_row != area.last_row
            || area.first_column != area.last_column
        {
            return Err(HostError::new(
                1004,
                "Comparison must be one cell on the same worksheet",
            ));
        }
        let sheet = range.sheet;
        let mut matches = Vec::new();
        for &search in &*range.areas {
            difference_areas(sheet, search, area, across_rows, &mut matches)?;
        }
        if matches.is_empty() {
            return Err(HostError::new(1004, "No differing cells were found"));
        }
        self.register_combined_range(range.source, matches)
    }
}

#[cfg(test)]
mod tests {
    use ibis_doc_model::Document;
    use ibis_formats::{Kind, blank};

    use super::super::run_workbook_macro;

    #[test]
    fn vba_range_differences_compares_each_axis_and_keeps_sparse_spans() {
        let mut workbook = Document::new(blank(Kind::Workbook));
        let sheet = workbook.presentation().slides[0].id;
        let source = r#"
Sub Run()
    Range("A1") = 1: Range("B1") = 1: Range("C1") = 9
    Range("A2") = 2: Range("B2") = 8: Range("C2") = 2
    Range("B3") = 7
    Debug.Print Range("A1:C3").RowDifferences(Comparison:=Range("A1")).Address
    Debug.Print Range("A1:C3").ColumnDifferences(Range("A1")).Address
    Debug.Print Columns("A").ColumnDifferences(Range("A1")).Address
    On Error Resume Next
    Debug.Print Range("A1:B1").RowDifferences(Range("A1")).Address
    Debug.Print Err.Number
    Err.Clear
    Debug.Print Range("A1:B1").RowDifferences(Range("A1:B1")).Address
    Debug.Print Err.Number
End Sub
"#;
        let result = run_workbook_macro(&mut workbook, sheet, source, "Run", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "$C$1,$B$2:$B$3",
                "$A$2:$C$3",
                "$A$2:$A$1048576",
                "1004",
                "1004"
            ]
        );
    }
}
