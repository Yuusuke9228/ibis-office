// SPDX-License-Identifier: AGPL-3.0-only
// Additional terms under AGPL-3.0 section 7(b): see NOTICE.

use super::*;

fn invalid() -> HostError {
    HostError::new(1004, "Invalid area or no cells found")
}

impl RangeRect {
    pub(super) fn shifted(self, args: &[Value]) -> Result<Self, HostError> {
        let delta = |i: usize| match args.get(i) {
            Some(Value::Missing) | None => Ok(0),
            Some(v) => value_to_i32(v),
        };
        let (dr, dc) = (delta(0)?, delta(1)?);
        let r1 = self.r1.checked_add_signed(dr).ok_or_else(invalid)?;
        let c1 = self.c1.checked_add_signed(dc).ok_or_else(invalid)?;
        let r2 = self
            .r2
            .checked_add_signed(dr)
            .filter(|v| *v < 1048576)
            .ok_or_else(invalid)?;
        let c2 = self
            .c2
            .checked_add_signed(dc)
            .filter(|v| *v < 16384)
            .ok_or_else(invalid)?;
        Ok(Self {
            r1,
            c1,
            r2,
            c2,
            ..self
        })
    }
    pub(super) fn object(self) -> Obj {
        let Self {
            wb,
            sheet,
            r1,
            c1,
            r2,
            c2,
        } = self;
        Obj::Range {
            wb,
            sheet,
            r1,
            c1,
            r2,
            c2,
        }
    }
    fn count(self) -> u64 {
        (1 + u64::from(self.r2 - self.r1)) * (1 + u64::from(self.c2 - self.c1))
    }
    fn overlap(self, b: Self) -> Option<Self> {
        let a = Self {
            r1: self.r1.max(b.r1),
            r2: self.r2.min(b.r2),
            c1: self.c1.max(b.c1),
            c2: self.c2.min(b.c2),
            ..self
        };
        (a.r1 <= a.r2 && a.c1 <= a.c2).then_some(a)
    }
    fn merge(self, b: Self) -> Option<Self> {
        let union = Self {
            r1: self.r1.min(b.r1),
            r2: self.r2.max(b.r2),
            c1: self.c1.min(b.c1),
            c2: self.c2.max(b.c2),
            ..self
        };
        (union.count() == self.count() + b.count() - self.overlap(b).map_or(0, Self::count))
            .then_some(union)
    }
}

fn include(parts: &mut Vec<RangeRect>, mut next: RangeRect) -> Result<(), HostError> {
    if parts.len() >= 1024 {
        return Err(invalid());
    }
    let mut at = parts.len();
    while let Some((i, merged)) = parts
        .iter()
        .enumerate()
        .find_map(|(i, p)| p.merge(next).map(|m| (i, m)))
    {
        at = at.min(i);
        next = merged;
        parts.remove(i);
    }
    parts.insert(at.min(parts.len()), next);
    Ok(())
}

impl ExcelHost {
    fn area_result(&mut self, parts: Vec<RangeRect>) -> Result<Value, HostError> {
        match parts.as_slice() {
            [] => Ok(Value::Nothing),
            [a] => self.alloc(a.object()),
            [a, ..] => self.alloc(Obj::Multi {
                wb: a.wb,
                sheet: a.sheet,
                parts: parts.into(),
                collection: false,
                axis: None,
            }),
        }
    }
    pub(super) fn combine(
        &mut self,
        args: &[Value],
        intersection: bool,
    ) -> Result<Value, HostError> {
        if args.len() < 2 || args.len() > if intersection { 30 } else { 256 } {
            return Err(HostError::new(450, "Invalid range count"));
        }
        let mut result: Vec<RangeRect> = vec![];
        let mut origin = None;
        let mut work = 1_000_000usize;
        for (i, v) in args.iter().enumerate() {
            if i >= 2 && matches!(v, Value::Missing) {
                continue;
            }
            let Value::Object(h) = v else {
                return Err(HostError::new(13, "Expected Range"));
            };
            let ranges = match self.get_obj(*h) {
                Some(Obj::Range {
                    wb,
                    sheet,
                    r1,
                    c1,
                    r2,
                    c2,
                }) => vec![RangeRect {
                    wb,
                    sheet,
                    r1,
                    c1,
                    r2,
                    c2,
                }],
                Some(Obj::Multi {
                    wb,
                    sheet,
                    parts,
                    collection: false,
                    ..
                }) => parts
                    .iter()
                    .map(|a| RangeRect { wb, sheet, ..*a })
                    .collect(),
                _ => return Err(HostError::new(13, "Expected Range")),
            };
            let first = *ranges.first().ok_or_else(invalid)?;
            let key = (first.wb, first.sheet);
            if origin.replace(key).is_some_and(|o| o != key) {
                return Err(invalid());
            }
            work = work
                .checked_sub(ranges.len() * result.len().max(1))
                .ok_or_else(invalid)?;
            if i > 0 && intersection {
                let mut out = vec![];
                for a in result {
                    for b in &ranges {
                        if let Some(r) = a.overlap(*b) {
                            include(&mut out, r)?
                        }
                    }
                }
                result = out;
            } else {
                for a in ranges {
                    include(&mut result, a)?
                }
            }
        }
        self.area_result(result)
    }
    pub(super) fn areas_member(
        &mut self,
        parts: &[RangeRect],
        args: &[Value],
    ) -> Result<Value, HostError> {
        match args {
            [] => self.alloc(Obj::Multi {
                wb: parts[0].wb,
                sheet: parts[0].sheet,
                parts: parts.into(),
                collection: true,
                axis: None,
            }),
            [v] => {
                let index = usize::try_from(value_to_i32(v)?)
                    .ok()
                    .and_then(|n| n.checked_sub(1))
                    .ok_or_else(invalid)?;
                self.alloc(parts.get(index).ok_or_else(invalid)?.object())
            }
            _ => Err(invalid()),
        }
    }
    pub(super) fn axis_range(
        &mut self,
        parts: &[RangeRect],
        name: &str,
        args: &[Value],
    ) -> Result<Value, HostError> {
        let a = parts[0];
        let axis = if name == "rows" {
            Axis::Rows
        } else {
            Axis::Columns
        };
        if let Some(v) = args.first().filter(|v| !matches!(v, Value::Missing)) {
            let delta = match (axis, v) {
                (Axis::Columns, Value::Text(s))
                    if s.trim().bytes().all(|c| c.is_ascii_alphabetic()) =>
                {
                    let letters = s.trim();
                    if letters.is_empty() || letters.len() > 3 {
                        return Err(invalid());
                    }
                    crate::excel_calc::parse_col_letters(letters).ok_or_else(invalid)? as i32
                }
                _ => value_to_i32(v)?.checked_sub(1).ok_or_else(invalid)?,
            };
            let line = match axis {
                Axis::Rows => {
                    let r =
                        a.r1.checked_add_signed(delta)
                            .filter(|r| *r < 1048576)
                            .ok_or_else(invalid)?;
                    RangeRect { r1: r, r2: r, ..a }
                }
                Axis::Columns => {
                    let c =
                        a.c1.checked_add_signed(delta)
                            .filter(|c| *c < 16384)
                            .ok_or_else(invalid)?;
                    RangeRect { c1: c, c2: c, ..a }
                }
            };
            return self.alloc(line.object());
        }
        self.alloc(Obj::Multi {
            wb: a.wb,
            sheet: a.sheet,
            parts: parts.into(),
            collection: false,
            axis: Some(axis),
        })
    }

    pub(super) fn multi_member(
        &mut self,
        parts: &[RangeRect],
        collection: bool,
        axis: Option<Axis>,
        name: &str,
        args: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if collection {
            return match name {
                "count" => Ok(Some(Value::Long(parts.len() as i32))),
                "item" if !args.is_empty() => self.areas_member(parts, args).map(Some),
                "parent" => self.area_result(parts.to_vec()).map(Some),
                _ => Err(HostError::new(438, "Unknown Areas member")),
            };
        }
        let a = parts[0];
        match name {
            "areas" => self.areas_member(parts, args).map(Some),
            "rows" | "columns" => self.axis_range(parts, name, args).map(Some),
            "item" if !args.is_empty() && axis.is_some() => self
                .axis_range(
                    parts,
                    if matches!(axis, Some(Axis::Rows)) {
                        "rows"
                    } else {
                        "columns"
                    },
                    args,
                )
                .map(Some),
            // Preserve area order and overlaps even when projected rows coincide.
            "entirerow" | "entirecolumn" | "offset" => {
                let mapped = parts
                    .iter()
                    .map(|&p| match name {
                        "entirerow" => Ok(RangeRect {
                            c1: 0,
                            c2: 16383,
                            ..p
                        }),
                        "entirecolumn" => Ok(RangeRect {
                            r1: 0,
                            r2: 1048575,
                            ..p
                        }),
                        _ => p.shifted(args),
                    })
                    .collect::<Result<Vec<_>, HostError>>()?;
                self.area_result(mapped).map(Some)
            }
            "address" => {
                let mut out = String::new();
                for r in parts {
                    if !out.is_empty() {
                        out.push(',')
                    }
                    out += &self.range_address(*r, args)?.text();
                }
                Ok(Some(Value::Text(out)))
            }
            "count" | "countlarge" => {
                let n: u64 = match axis {
                    Some(Axis::Rows) => u64::from(a.r2 - a.r1 + 1),
                    Some(Axis::Columns) => u64::from(a.c2 - a.c1 + 1),
                    None => parts.iter().map(|a| a.count()).sum(),
                };
                Ok(Some(if name == "countlarge" {
                    Value::Double(n as f64)
                } else {
                    Value::Long(i32::try_from(n).map_err(|_| HostError::new(6, "Overflow"))?)
                }))
            }
            "cells" if args.is_empty() => self.area_result(parts.to_vec()).map(Some),
            "item" if args.is_empty() => self.range_member(a, "value", &[]),
            "item" | "cells" => self
                .resolve_cells(a.wb, a.sheet, (a.r1, a.c1), Some(a.c2 - a.c1 + 1), args)
                .map(Some),
            "value" | "value2" | "formula" | "row" | "column" | "parent" | "worksheet" => {
                self.range_member(a, name, args)
            }
            _ if parts.len() == 1 && axis.is_some() => self.range_member(a, name, args),
            "clearcontents" => {
                self.check_areas(parts)?;
                for p in parts {
                    self.range_member(*p, name, args)?;
                }
                Ok(Some(Value::Empty))
            }
            _ => Err(HostError::new(
                1004,
                "Cannot perform this operation on multiple selections",
            )),
        }
    }
    fn check_areas(&self, parts: &[RangeRect]) -> Result<(), HostError> {
        if parts.iter().map(|p| p.count()).sum::<u64>() > 65536 {
            return Err(invalid());
        }
        for p in parts {
            self.ensure_writable(p.wb, p.sheet, p.r1, p.c1, p.r2, p.c2)?
        }
        Ok(())
    }
    pub(super) fn multi_set(
        &mut self,
        parts: &[RangeRect],
        name: &str,
        value: Value,
    ) -> Result<(), HostError> {
        if !matches!(name, "value" | "value2") || matches!(value, Value::Object(_)) {
            return Err(invalid());
        }
        self.check_areas(parts)?;
        let wb = parts[0].wb;
        // A later area may reject a formula accepted as literal text by the
        // first. Restore both the preview and the pending editor operations.
        let saved = self.workbooks[wb].clone();
        let mark = self.mutations.len();
        let calculation = self.calculation;
        self.calculation = -4135;
        let result = parts
            .iter()
            .try_for_each(|p| self.assign_values(*p, &value));
        self.calculation = calculation;
        if let Err(e) = result {
            self.workbooks[wb] = saved;
            self.mutations.truncate(mark);
            return Err(e);
        }
        self.recalculate_after_batch(wb);
        Ok(())
    }
    pub(super) fn multi_items(
        &mut self,
        parts: &[RangeRect],
        collection: bool,
        axis: Option<Axis>,
    ) -> Result<Option<Vec<Value>>, HostError> {
        if let Some(axis) = axis {
            // Count uses the first area, but For Each visits every area.
            let mut result = Vec::new();
            for p in parts {
                let (name, n) = match axis {
                    Axis::Rows => ("rows", p.r2 - p.r1 + 1),
                    Axis::Columns => ("columns", p.c2 - p.c1 + 1),
                };
                if result.len() + n as usize > 16384 {
                    return Err(HostError::new(7, "Too many lines"));
                }
                for i in 1..=n {
                    result.push(self.axis_range(&[*p], name, &[Value::Long(i as i32)])?);
                }
            }
            return Ok(Some(result));
        }
        if !collection && parts.iter().map(|a| a.count()).sum::<u64>() > 16384 {
            return Err(HostError::new(7, "Too many cells"));
        }
        let mut items = vec![];
        for p in parts {
            if collection {
                items.push(self.alloc(p.object())?)
            } else {
                for r in p.r1..=p.r2 {
                    for c in p.c1..=p.c2 {
                        items.push(
                            self.alloc(
                                RangeRect {
                                    r1: r,
                                    r2: r,
                                    c1: c,
                                    c2: c,
                                    ..*p
                                }
                                .object(),
                            )?,
                        )
                    }
                }
            }
        }
        Ok(Some(items))
    }
    pub(super) fn special_cells(
        &mut self,
        mut a: RangeRect,
        args: &[Value],
    ) -> Result<Value, HostError> {
        let kind = args.first().and_then(try_i32).ok_or_else(invalid)?;
        let mask = args.get(1).and_then(try_i32).unwrap_or(23);
        if args.len() > 2 || !matches!(kind, 2 | 4 | 11 | 12 | -4123 | -4144) {
            return Err(invalid());
        }
        let sh = &self.workbooks[a.wb].sheets[a.sheet];
        let (bottom, right) = self.used_bounds(a.wb, a.sheet).unwrap_or((0, 0));
        if kind == 11 {
            return self.alloc(
                RangeRect {
                    r1: bottom,
                    r2: bottom,
                    c1: right,
                    c2: right,
                    ..a
                }
                .object(),
            );
        }
        if kind == 12 {
            let runs = |lo: u32, hi: u32, hidden: &[u32]| {
                let mut gaps: Vec<_> = hidden
                    .iter()
                    .copied()
                    .filter(|v| (lo..=hi).contains(v))
                    .collect();
                gaps.sort_unstable();
                gaps.dedup();
                let mut start = lo;
                let mut spans = vec![];
                for end in gaps.into_iter().chain([hi + 1]) {
                    if start < end {
                        spans.push((start, end - 1))
                    }
                    start = end + 1;
                }
                spans
            };
            let rows = runs(a.r1, a.r2, &sh.hidden_rows);
            let cols = runs(a.c1, a.c2, &sh.hidden_cols);
            if !(1..=1024).contains(&rows.len().saturating_mul(cols.len())) {
                return Err(invalid());
            }
            let mut areas = vec![];
            for (r1, r2) in rows {
                for &(c1, c2) in &cols {
                    areas.push(RangeRect {
                        r1,
                        r2,
                        c1,
                        c2,
                        ..a
                    })
                }
            }
            return self.area_result(areas);
        }
        if a.count() == 1 {
            a.r1 = 0;
            a.c1 = 0;
            a.r2 = bottom;
            a.c2 = right;
        }
        let mut points = std::collections::BTreeSet::new();
        for cell in &sh.cells {
            if !(a.r1..=a.r2).contains(&cell.row) || !(a.c1..=a.c2).contains(&cell.col) {
                continue;
            }
            let flag = match cell.value {
                CellValJson::Number(_) => 1,
                CellValJson::Text(_) => 2,
                CellValJson::Bool(_) => 4,
                CellValJson::Error(_) => 16,
                CellValJson::Empty => 0,
            };
            let selected = match kind {
                4 => cell.formula.is_some() || flag != 0,
                -4144 => cell.comment.is_some(),
                _ => (kind == -4123) == cell.formula.is_some() && mask & flag != 0,
            };
            if selected {
                points.insert((cell.row, cell.col));
            }
        }
        if kind == 4 {
            a.r2 = a.r2.min(bottom);
            a.c2 = a.c2.min(right);
            if a.r1 > a.r2 || a.c1 > a.c2 || a.count() > 1_000_000 {
                return Err(invalid());
            }
            let used = points;
            points = (a.r1..=a.r2)
                .flat_map(|r| (a.c1..=a.c2).map(move |c| (r, c)))
                .filter(|pos| !used.contains(pos))
                .collect();
        }
        if points.is_empty() {
            return Err(invalid());
        }
        let mut out = vec![];
        let mut iter = points.into_iter().peekable();
        while let Some((r, c)) = iter.next() {
            let mut end = c;
            while iter.peek() == Some(&(r, end + 1)) {
                iter.next();
                end += 1;
            }
            include(
                &mut out,
                RangeRect {
                    r1: r,
                    r2: r,
                    c1: c,
                    c2: end,
                    ..a
                },
            )?;
        }
        self.area_result(out)
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    fn host() -> ExcelHost {
        let mut sheet = SheetSnapshot {
            name: "Data".into(),
            visible: -1,
            ..Default::default()
        };
        for (row, col, value, formula) in [
            (0, 0, CellValJson::Number(7.), None),
            (1, 1, CellValJson::Text("a".into()), None),
            (2, 0, CellValJson::Number(4.), Some("=2+2".into())),
        ] {
            sheet.cells.push(CellSnapshot {
                row,
                col,
                value,
                formula,
                ..Default::default()
            });
        }
        ExcelHost::new(
            WorkbookSnapshot {
                sheets: vec![sheet],
                ..Default::default()
            },
            SandboxConfig::default(),
            IbisVbaHostVtable::none(),
        )
    }
    #[test]
    fn excel_area_projections_and_offset_bounds() {
        let mut host = host();
        let mut session = ibis_vba::parse_module(
            r#"Function Projection()
    Dim u As Range
    Set u = Application.Union(Range("B2:C4"), Range("E4:F6"))
    Projection = u.Rows.Address & "|" & u.Rows.Count & "|" & u.Columns.CountLarge
    Projection = Projection & "|" & u.Rows(2).Address & "|" & u.Columns.Item(2).Address
    Projection = Projection & "|" & u.EntireRow.Address & "|" & u.EntireColumn.Address
    Projection = Projection & "|" & u.Offset(1,1).Address
End Function
Function Bounds()
    Dim u As Range
    Set u = Application.Union(Range("B2"), Range("A1"))
    On Error Resume Next
    Set u = u.Offset(-1,0)
    Bounds = Err.Number & "|" & u.Address
End Function
Function Lines()
    Dim u As Range, line As Range
    Set u = Application.Union(Range("E6:F7"), Range("B2:C4"))
    For Each line In u.Rows
        Lines = Lines & line.Address
    Next
    Lines = Lines & "|" & u.EntireRow.Address & "|" & u.Columns("B").Address
End Function"#,
        )
        .unwrap()
        .load()
        .unwrap();
        for (name, expected) in [
            (
                "Projection",
                "$B$2:$C$4,$E$4:$F$6|3|2|$B$3:$C$3|$C$2:$C$4|$2:$4,$4:$6|$B:$C,$E:$F|$C$3:$D$5,$F$5:$G$7",
            ),
            ("Bounds", "1004|$B$2,$A$1"),
            (
                "Lines",
                "$E$6:$F$6$E$7:$F$7$B$2:$C$2$B$3:$C$3$B$4:$C$4|$6:$7,$2:$4|$F$6:$F$7",
            ),
        ] {
            assert_eq!(
                session
                    .invoke_with_host(name, &[], &mut host)
                    .unwrap()
                    .value
                    .text(),
                expected
            );
        }
    }

    #[test]
    fn excel_union_layouts_and_special_cells() {
        let mut host = host();
        let mut session=ibis_vba::parse_module(r#"Function Joined(a As String, b As String)
    Dim u As Range
    Set u = Application.Union(Range(a), Range(b))
    Joined = u.Address & ":" & u.Count & ":" & u.Areas.Count
End Function
Function Selected()
    Dim r As Range
    Set r = Range("A1:C3")
    Selected = r.SpecialCells(xlCellTypeConstants).Address & "|" & r.SpecialCells(xlCellTypeFormulas).Address
    Selected = Selected & "|" & r.SpecialCells(xlCellTypeBlanks).Address & "|" & r.SpecialCells(xlCellTypeVisible).Address
End Function
Function Separate()
    Dim u As Range, part As Range
    Set u = Range("A1,A3")
    For Each part In u.Areas
        Separate = Separate & part.Address
    Next
    u.Value2 = 12
    Separate = Separate & ":" & u.Areas(2).Value & ":" & Intersect(u,Range("A2:A3")).Address
End Function
Function NoMatch()
    NoMatch = Range("A1:C3").SpecialCells(xlCellTypeConstants, xlErrors).Count
End Function"#).unwrap().load().unwrap();
        for (a, b, expected) in [
            ("A1:B2", "B2:C3", "$A$1:$B$2,$B$2:$C$3:8:2"),
            ("B2", "A1", "$B$2,$A$1:2:2"),
            ("B2:C3", "A1:B2", "$B$2:$C$3,$A$1:$B$2:8:2"),
            ("A1:B2", "C1:C2", "$A$1:$C$2:6:1"),
            ("A1:A3", "A2:A4", "$A$1:$A$4:4:1"),
            ("A1:C1", "B1:B3", "$A$1:$C$1,$B$1:$B$3:6:2"),
            ("B1:B3", "A1:C1", "$B$1:$B$3,$A$1:$C$1:6:2"),
            ("A1", "A1", "$A$1:1:1"),
        ] {
            assert_eq!(
                session
                    .invoke_with_host(
                        "Joined",
                        &[Value::Text(a.into()), Value::Text(b.into())],
                        &mut host
                    )
                    .unwrap()
                    .value
                    .text(),
                expected
            );
        }
        assert_eq!(
            session
                .invoke_with_host("Selected", &[], &mut host)
                .unwrap()
                .value
                .text(),
            "$A$1,$B$2|$A$3|$B$1,$A$2,$B$3|$A$1:$C$3"
        );
        assert_eq!(
            session
                .invoke_with_host("NoMatch", &[], &mut host)
                .unwrap_err()
                .number,
            1004
        );
        assert_eq!(
            session
                .invoke_with_host("Separate", &[], &mut host)
                .unwrap()
                .value
                .text(),
            "$A$1$A$3:12:$A$3"
        );
    }
}

#[test]
fn repeated_array_and_failed_formula_are_atomic() {
    let sheet = SheetSnapshot {
        name: "Data".into(),
        visible: -1,
        ..Default::default()
    };
    let mut host = ExcelHost::new(
        WorkbookSnapshot {
            sheets: vec![sheet],
            ..Default::default()
        },
        SandboxConfig::default(),
        IbisVbaHostVtable::none(),
    );
    let mut session = ibis_vba::parse_module(
        r#"Function Matrix()
    Dim a(1 To 2, 1 To 2) As Variant
    a(1,1)=1
    a(2,1)=2
    a(1,2)=3
    a(2,2)=4
    Range("A1:B2,D2:E3").Value2=a
    Dim cell As Range
    For Each cell In Range("A1:B2,D2:E3")
        Matrix=Matrix & cell.Value2
    Next
End Function"#,
    )
    .unwrap()
    .load()
    .unwrap();
    assert_eq!(
        session
            .invoke_with_host("Matrix", &[], &mut host)
            .unwrap()
            .value
            .text(),
        "13241324"
    );
    let a = RangeRect {
        wb: 0,
        sheet: 0,
        r1: 0,
        c1: 0,
        r2: 0,
        c2: 0,
    };
    host.workbooks[0].sheets[0]
        .cells
        .iter_mut()
        .find(|v| v.row == 0 && v.col == 0)
        .unwrap()
        .number_format = Some("@".into());
    let before = host.mutations.len();
    assert!(
        host.multi_set(
            &[a, RangeRect { r1: 1, r2: 1, ..a }],
            "value",
            Value::Text("=1+(".into())
        )
        .is_err()
    );
    assert_eq!(before, host.mutations.len());
    assert_eq!(json_to_vba(&host.get_cell_val(0, 0, 0, 0)).text(), "1");
}
