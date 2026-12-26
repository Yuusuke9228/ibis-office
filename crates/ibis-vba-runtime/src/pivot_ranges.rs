// SPDX-License-Identifier: AGPL-3.0-only
// Additional terms under AGPL-3.0 section 7(b): see NOTICE.

use super::*;

fn invalid() -> HostError {
    HostError::new(1004, "Invalid PivotTable layout")
}

impl ExcelHost {
    pub(super) fn pivot_range(
        &mut self,
        wb: usize,
        sheet: usize,
        index: usize,
        name: &str,
    ) -> Result<Value, HostError> {
        let p = self.workbooks[wb].sheets[sheet]
            .pivots
            .get(index)
            .ok_or_else(invalid)?;
        let (mut r1, mut c1, mut r2, mut c2) = (p.r1, p.c1, p.r2, p.c2);
        if name != "tablerange1" {
            let l = p.layout.as_ref().ok_or_else(invalid)?;
            let row = r1.checked_add(l.data_row).ok_or_else(invalid)?;
            let col = c1.checked_add(l.data_col).ok_or_else(invalid)?;
            match name {
                "tablerange2" | "pagerange" if l.pages > 0 => {
                    r1 = r1
                        .checked_sub(l.pages)
                        .and_then(|n| n.checked_sub(1))
                        .ok_or_else(invalid)?;
                    let right = c1.checked_add(1).ok_or_else(invalid)?;
                    if name == "pagerange" {
                        r2 = p.r1 - 2;
                        c2 = right;
                    } else {
                        c2 = c2.max(right);
                    }
                }
                "tablerange2" => {}
                "databodyrange" if l.measures > 0 => {
                    r1 = row;
                    c1 = col;
                }
                "rowrange" if l.rows => {
                    r1 = row.saturating_sub(1).max(r1);
                    c2 = col.checked_sub(1).ok_or_else(invalid)?;
                }
                "columnrange" if l.cols => {
                    c1 = col;
                    r2 = row.checked_sub(1).ok_or_else(invalid)?;
                }
                "datalabelrange" if l.values_column.is_some() => {
                    r1 = r1
                        .checked_add(l.values_column.unwrap_or_default())
                        .ok_or_else(invalid)?;
                    if r1 >= row {
                        return Err(invalid());
                    }
                    r2 = r1;
                    c1 = col;
                }
                "datalabelrange" if l.values_row.is_some() && l.data_col > 0 => {
                    c1 += l.values_row.unwrap_or_default().min(l.data_col - 1);
                    c2 = c1;
                }
                "datalabelrange" if l.cols && l.measures == 1 && l.data_col > 0 => {
                    r2 = r1;
                    c2 = c1;
                }
                _ => return Ok(Value::Nothing),
            }
        }
        if r1 > r2 || c1 > c2 || r2 >= 1048576 || c2 >= 16384 {
            return Err(invalid());
        }
        self.alloc(Obj::Range {
            wb,
            sheet,
            r1,
            c1,
            r2,
            c2,
        })
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::protocol::{PivotLayout, PivotSnapshot};
    #[test]
    fn native_excel_pivot_ranges() {
        let mut host = ExcelHost::new(
            WorkbookSnapshot {
                sheets: vec![SheetSnapshot {
                    name: "Data".into(),
                    visible: -1,
                    ..Default::default()
                }],
                ..Default::default()
            },
            SandboxConfig::default(),
            IbisVbaHostVtable::none(),
        );
        let mut session = ibis_vba::parse_module(
            r#"Function ReadParts(addr As String)
    Dim p As Object
    Set p = Range(addr).PivotTable
    ReadParts = p.TableRange1.Address & "|" & p.TableRange2.Address & "|" & p.DataBodyRange.Address
    ReadParts = ReadParts & "|" & AddressOfPart(p.RowRange) & "|" & AddressOfPart(p.ColumnRange)
    ReadParts = ReadParts & "|" & AddressOfPart(p.PageRange) & "|" & AddressOfPart(p.DataLabelRange)
End Function
Function AddressOfPart(ByVal part As Object)
    If part Is Nothing Then
        AddressOfPart = "-"
    Else
        AddressOfPart = part.Address
    End If
End Function"#,
        )
        .unwrap()
        .load()
        .unwrap();
        for (top, bottom, right, dr, dc, rows, cols, pages, axis, expected) in [
            (
                0,
                5,
                12,
                2,
                1,
                true,
                true,
                0,
                0,
                "J1:M6|J1:M6|K3:M6|J2:J6|K1:M2|-|J1",
            ),
            (
                0,
                4,
                11,
                1,
                1,
                true,
                true,
                0,
                1,
                "J1:L5|J1:L5|K2:L5|J1:J5|K1:L1|-|K1:L1",
            ),
            (
                0,
                9,
                11,
                1,
                2,
                true,
                false,
                0,
                0,
                "J1:L10|J1:L10|L2:L10|J1:K10|-|-|-",
            ),
            (
                0,
                9,
                10,
                1,
                1,
                true,
                false,
                0,
                0,
                "J1:K10|J1:K10|K2:K10|J1:J10|-|-|-",
            ),
            (
                0,
                2,
                12,
                2,
                1,
                false,
                true,
                0,
                0,
                "J1:M3|J1:M3|K3:M3|-|K1:M2|-|J1",
            ),
            (0, 1, 9, 1, 0, false, false, 0, 0, "J1:J2|J1:J2|J2|-|-|-|-"),
            (
                5,
                9,
                10,
                1,
                1,
                true,
                false,
                1,
                0,
                "J6:K10|J4:K10|K7:K10|J6:J10|-|J4:K4|-",
            ),
            (
                0,
                11,
                10,
                1,
                1,
                true,
                false,
                0,
                2,
                "J1:K12|J1:K12|K2:K12|J1:J12|-|-|J1:J12",
            ),
        ] {
            host.workbooks[0].sheets[0].pivots = vec![PivotSnapshot {
                name: "Totals".into(),
                r1: top,
                c1: 9,
                r2: bottom,
                c2: right,
                layout: Some(PivotLayout {
                    rows,
                    cols,
                    data_row: dr,
                    data_col: dc,
                    pages,
                    values_column: (axis == 1).then_some(0),
                    values_row: (axis == 2).then_some(1),
                    measures: if axis == 0 { 1 } else { 2 },
                }),
                ..Default::default()
            }];
            let value = session
                .invoke_with_host(
                    "ReadParts",
                    &[Value::Text(format!("J{}", top + 1))],
                    &mut host,
                )
                .unwrap();
            assert_eq!(value.value.text().replace('$', ""), expected);
        }
        assert!(
            session
                .invoke_with_host("ReadParts", &[Value::Text("A1".into())], &mut host)
                .is_err()
        );
    }

    #[test]
    fn deleting_whole_report_shifts_and_invalidates_only_its_handles() {
        let report = |name: &str, first| PivotSnapshot {
            name: name.to_owned(),
            r1: first,
            r2: first + 5,
            c1: 9,
            c2: 12,
            layout: Some(PivotLayout {
                rows: true,
                cols: true,
                data_row: 2,
                data_col: 1,
                measures: 1,
                ..Default::default()
            }),
            ..Default::default()
        };
        let mut host = ExcelHost::new(
            WorkbookSnapshot {
                sheets: vec![SheetSnapshot {
                    name: "Data".into(),
                    visible: -1,
                    pivots: vec![report("First", 0), report("Other", 8)],
                    cells: vec![CellSnapshot {
                        row: 6,
                        col: 10,
                        value: CellValJson::Number(42.),
                        ..Default::default()
                    }],
                    ..Default::default()
                }],
                applied_by_editor: true,
                ..Default::default()
            },
            SandboxConfig::default(),
            IbisVbaHostVtable::none(),
        );
        let mut session = ibis_vba::parse_module(
            r#"Function RemoveReport()
    Dim firstTable As Object, keep As Object
    Set firstTable = Range("J1").PivotTable
    Set keep = Range("J9").PivotTable
    firstTable.TableRange1.Delete -4162
    RemoveReport = Range("K1").Value & ":" & keep.Name & ":" & keep.TableRange1.Address
    On Error Resume Next
    Dim t As String
    t = firstTable.Name
    RemoveReport = RemoveReport & ":" & Err.Number
End Function"#,
        )
        .unwrap()
        .load()
        .unwrap();
        let result = session
            .invoke_with_host("RemoveReport", &[], &mut host)
            .unwrap();
        assert_eq!(result.value.text(), "42:Other:$J$3:$M$8:424");
        assert_eq!(host.workbooks[0].sheets[0].pivots.len(), 1);
    }
}
