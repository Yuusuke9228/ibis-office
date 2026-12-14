// SPDX-License-Identifier: AGPL-3.0-only

use std::{collections::BTreeMap, sync::Arc};

use ibis_doc_model::{CellRange, Sheet, SheetCommand, SheetTable, SlideId};
use ibis_vba::{HostError, ObjectHandle, Value};

use super::{
    APPLICATION_OBJECT, MAX_RANGE_COMBINATION_CHECKS, MAX_RANGE_OBJECTS, RangeObject, RangeView,
    WORKSHEET_HANDLE_MASK, WorksheetHost, XL_CREATOR_CODE, excel_index,
};

const COLLECTION_BASE: u64 = 1 << 44;
pub(super) const TABLE_BASE: u64 = COLLECTION_BASE + MAX_RANGE_OBJECTS as u64;

#[path = "list_objects/create.rs"]
mod create;
#[path = "list_objects/parts.rs"]
pub(super) mod parts;
#[path = "list_objects/totals.rs"]
pub(crate) mod totals;
#[path = "list_objects/style.rs"]
mod style;
pub(super) use create::PARAMETERS as ADD_PARAMETERS;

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
            ("add", arguments) => self.add_list_object(worksheet, arguments),
            ("item", args) => {
                let name = tables[table_index(tables, args)?].name.clone();
                self.ranges.tables.object(worksheet, name).map(Some)
            }
            ("count" | "parent" | "application" | "creator", _) => {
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
        let Some(index) = intersecting_table(tables, &range.areas)? else {
            return Ok(Some(Value::Nothing));
        };
        let name = tables[index].name.clone();
        self.ranges.tables.object(range.worksheet, name).map(Some)
    }

    pub(super) fn list_object_member(
        &mut self,
        object: ObjectHandle,
        member: &str,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let (worksheet, index, table) = self.table_from_handle(object)?;
        if let Some(property) = table_property(table, member, arguments)? {
            return Ok(Some(property));
        }
        match (member, arguments) {
            ("listcolumns", args) => self.list_part_collection(object, parts::Kind::Columns, args),
            ("listrows", args) => self.list_part_collection(object, parts::Kind::Rows, args),
            ("autofilter", []) => Ok(Some(self.table_auto_filter(object))),
            ("sort", []) => self.sort_object(super::sort_objects::Owner::Table(object.0)),
            ("parent", []) => Ok(Some(Value::Object(self.worksheet_object(worksheet)))),
            ("application", []) => Ok(Some(Value::Object(APPLICATION_OBJECT))),
            ("creator", []) => Ok(Some(Value::Long(XL_CREATOR_CODE))),
            ("resize", arguments) => {
                self.resize_list_object(worksheet, index, table.clone(), arguments)
            }
            ("unlist", []) => {
                if self.sheet(worksheet)?.protection.is_some() {
                    return Err(HostError::new(
                        1004,
                        "Worksheet protection restricts removing tables",
                    ));
                }
                self.execute_recalculating(SheetCommand::SetTable {
                    sheet: worksheet,
                    index,
                    table: None,
                    cells: Vec::new(),
                })?;
                Ok(Some(Value::Empty))
            }
            ("unlist", _) => Err(HostError::new(450, "ListObject.Unlist takes no arguments")),
            ("range" | "headerrowrange" | "databodyrange" | "totalsrowrange", []) => {
                let Some(area) = table_member_range(table, member)? else {
                    return Ok(Some(Value::Nothing));
                };
                self.register_range(worksheet, Arc::from([area]), RangeView::Cells)
            }
            (
                "parent" | "application"
                | "creator" | "range" | "headerrowrange" | "databodyrange" | "totalsrowrange"
                | "autofilter" | "sort",
                _,
            ) => Err(HostError::new(
                450,
                "ListObject properties take no arguments",
            )),
            _ => Ok(None),
        }
    }

    fn rename_list_object(&mut self, object: ObjectHandle, member: &str, value: Value) -> Result<(), HostError> {
        let Value::Text(name) = value else { return Err(HostError::new(13, "A ListObject name requires a string")); };
        if !crate::table_design::valid_table_name(&name) || !ibis_doc_model::sheet::valid_defined_name(&name) {
            return Err(HostError::new(1004, "A ListObject name is invalid"));
        }
        let (worksheet, index, table) = self.table_from_handle(object)?;
        if self.sheet(worksheet)?.protection.is_some() {
            return Err(HostError::new(1004, "Worksheet protection restricts renaming tables"));
        }
        let mut replacement = table.clone();
        if member == "name" && table.object_name.is_some() {
            replacement.object_name = (table.name != name).then_some(name);
        } else {
            replacement.name = name;
            if replacement.object_name.as_deref() == Some(&replacement.name) {
                replacement.object_name = None;
            }
        }
        if replacement == *table { return Ok(()); }
        let folded = replacement.name.to_lowercase();
        let object_name = replacement.object_name().to_lowercase();
        let presentation = self.staged.presentation();
        let workbook = presentation.workbook.as_deref().ok_or_else(|| HostError::new(1004, "Workbook is unavailable"))?;
        let collides = workbook.sheets.iter().filter_map(|sheet| sheet.slide.and_then(|id| presentation.slide(id))
                .and_then(ibis_doc_model::sheet_calc::sheet_of_slide).or(sheet.hidden.as_ref()))
            .flat_map(|sheet| &sheet.tables).filter(|other| !std::ptr::eq(*other, table))
            .any(|other| [other.name.to_lowercase(), other.object_name().to_lowercase()].iter().any(|name| *name == folded || *name == object_name));
        if collides || workbook.names.iter().any(|name| {
            let name = name.name.to_lowercase();
            name == folded || name == object_name
        }) {
            return Err(HostError::new(1004, "That table name is already in use"));
        }
        if self.writes >= super::MAX_CELL_WRITES {
            return Err(HostError::new(28, "VBA write limit exceeded"));
        }
        let slot = (object.0 - TABLE_BASE) as usize;
        let old_key = self.ranges.tables.names[slot].clone();
        self.execute_recalculating(SheetCommand::SetTable { sheet: worksheet, index, table: Some(replacement), cells: Vec::new() })?;
        self.writes += 1;
        let key = (worksheet, folded);
        self.ranges.tables.handles.remove(&old_key);
        self.ranges.tables.names[slot] = key.clone();
        self.ranges.tables.handles.insert(key, object);
        Ok(())
    }

    fn resize_list_object(
        &mut self,
        worksheet: SlideId,
        index: usize,
        mut table: SheetTable,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let range = match arguments {
            [Value::Object(handle)] => self.range(*handle)?,
            [] | [Value::Missing] => {
                return Err(HostError::new(449, "ListObject.Resize requires Range"));
            }
            [Value::Nothing] => return Err(HostError::new(91, "Object variable not set")),
            [_] => return Err(HostError::new(13, "ListObject.Resize requires a Range")),
            _ => return Err(HostError::new(450, "ListObject.Resize takes one argument")),
        };
        let &[new] = range.areas.as_ref() else {
            return Err(HostError::new(
                1004,
                "ListObject.Resize requires a contiguous range",
            ));
        };
        if range.worksheet != worksheet
            || range.view != RangeView::Cells
            || table.range.first_row != new.first_row
            || table.range.first_column != new.first_column
            || table.range.last_column != new.last_column
            || new.last_row - new.first_row + 1 <= table.header_rows
        {
            return Err(HostError::new(
                1004,
                "ListObject.Resize requires the existing anchor and columns with at least one data row",
            ));
        }
        if new == table.range {
            return Ok(Some(Value::Empty));
        }
        if table.totals_rows != 0 {
            return Err(HostError::new(
                1004,
                "ListObject.Resize cannot move the totals row",
            ));
        }
        let sheet = self.sheet(worksheet)?;
        if sheet.protection.is_some() {
            return Err(HostError::new(
                1004,
                "Worksheet protection restricts resizing tables",
            ));
        }
        if table_conflicts(sheet, new, Some(index)) {
            return Err(HostError::new(
                1004,
                "ListObject.Resize overlaps other worksheet content",
            ));
        }
        table.range = new;
        self.execute_recalculating(SheetCommand::SetTable {
            sheet: worksheet,
            index,
            table: Some(table),
            cells: Vec::new(),
        })?;
        Ok(Some(Value::Empty))
    }

    pub(super) fn table_from_handle(
        &self,
        object: ObjectHandle,
    ) -> Result<(SlideId, usize, &SheetTable), HostError> {
        let (worksheet, name) = self.ranges.tables.key(object).ok_or_else(missing_table)?;
        let (index, table) = self
            .sheet(*worksheet)?
            .tables
            .iter()
            .enumerate()
            .find(|(_, table)| &table.name.to_lowercase() == name)
            .ok_or_else(missing_table)?;
        Ok((*worksheet, index, table))
    }
}

fn table_conflicts(sheet: &Sheet, range: CellRange, except: Option<usize>) -> bool {
    let overlaps = |area: CellRange| area.intersection(range).is_some();
    sheet
        .tables
        .iter()
        .enumerate()
        .any(|(other, table)| Some(other) != except && overlaps(table.range))
        || sheet.merges.iter().copied().any(overlaps)
        || sheet
            .spills
            .values()
            .copied()
            .any(|spill| super::range_count(spill) > 1 && overlaps(spill))
        || sheet.data_tables.iter().any(|table| overlaps(table.range))
        || sheet.pivots.iter().any(|pivot| {
            overlaps(pivot.location)
                || crate::pivot_protect::page_block(pivot).is_some_and(overlaps)
        })
        || sheet
            .auto_filter
            .as_ref()
            .is_some_and(|filter| overlaps(filter.range))
}

fn missing_table() -> HostError {
    HostError::new(9, "Worksheet table was not found")
}

pub(super) fn table_property(
    table: &SheetTable,
    member: &str,
    arguments: &[Value],
) -> Result<Option<Value>, HostError> {
    let property = match member {
        "name" => Value::Text(table.object_name().to_owned()),
        "displayname" => Value::Text(table.name.clone()),
        "showheaders" => Value::Boolean(table.header_rows != 0),
        "showtotals" => Value::Boolean(table.totals_rows != 0),
        _ => {
            let Some(option) = style::StyleOption::from_member(member) else {
                return Ok(None);
            };
            option.get(table.style.as_ref())
        }
    };
    if !arguments.is_empty() {
        return Err(HostError::new(450, "ListObject properties take no arguments"));
    }
    Ok(Some(property))
}

pub(super) fn table_index(tables: &[SheetTable], args: &[Value]) -> Result<usize, HostError> {
    match args {
        [] | [Value::Missing] => Err(HostError::new(449, "ListObjects.Item requires Index")),
        [Value::Text(name)] => {
            let name = name.to_lowercase();
            tables.iter().position(|table| table.object_name().to_lowercase() == name)
                .or_else(|| tables.iter().position(|table| table.name.to_lowercase() == name))
                .ok_or_else(missing_table)
        }
        [value] => {
            let index = excel_index(value, i32::MAX as u32)
                .map_err(|error| if error.number == 1004 { missing_table() } else { error })?
                as usize;
            (index < tables.len()).then_some(index).ok_or_else(missing_table)
        }
        _ => Err(HostError::new(450, "Wrong number of ListObjects arguments")),
    }
}

pub(super) fn intersecting_table(tables: &[SheetTable], areas: &[CellRange]) -> Result<Option<usize>, HostError> {
    if tables.len().saturating_mul(areas.len()) > MAX_RANGE_COMBINATION_CHECKS {
        return Err(HostError::new(28, "VBA table range search limit exceeded"));
    }
    let mut matches = tables.iter().enumerate().filter(|(_, table)| {
        areas.iter().any(|area| area.intersection(table.range).is_some())
    });
    let index = matches.next().map(|(index, _)| index);
    if matches.next().is_some() {
        return Err(HostError::new(1004, "Range.ListObject intersects multiple tables"));
    }
    Ok(index)
}

pub(super) fn table_member_range(table: &SheetTable, member: &str) -> Result<Option<CellRange>, HostError> {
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
    fn vba_list_objects_resize_rows_keeps_cells_and_recalculates_structured_references() {
        let workbook = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(workbook.presentation);
        let worksheet = document.presentation().slides[0].id;
        let source = r#"
Option Explicit
Sub Seed()
    Range("B2:C2").Value2 = Array("Qty", "Cost")
    Range("B3:B5").Value2 = 4
    Range("B5").Value2 = 9
    Range("C5").NumberFormat = "0.00"
    Range("B7:C7").Merge
End Sub
Sub Expand()
    Dim table As ListObject
    Set table = ActiveSheet.ListObjects("Sales")
    Range("F2").Formula = "=SUM(Sales[Qty])"
    Debug.Print Range("F2").Value2
    table.Resize Range:=Range("B2:C5")
    Debug.Print table.Range.Address, table.ListRows.Count, Range("F2").Value2
    On Error Resume Next
    table.Resize Range("B2:C8")
    Debug.Print Err.Number
    Err.Clear
    table.Resize Range("B2:D5")
    Debug.Print Err.Number, table.Range.Address
End Sub
Sub Shrink()
    ActiveSheet.ListObjects(1).Resize Range("B2:C3")
End Sub
Sub Inspect()
    Debug.Print ActiveSheet.ListObjects(1).Range.Address, Range("F2").Value2, Range("B5").Value2, Range("C5").NumberFormat
End Sub
"#;
        let run = |doc: &mut Document, sheet, name: &str| {
            run_workbook_macro(doc, sheet, source, name, &[]).unwrap()
        };
        run(&mut document, worksheet, "Seed");
        document
            .execute(vec![Command::Sheet(SheetCommand::SetTable {
                sheet: worksheet,
                index: 0,
                table: Some(SheetTable {
                    object_name: None,
                    name: "Sales".into(),
                    range: CellRange {
                        first_row: 1,
                        first_column: 1,
                        last_row: 3,
                        last_column: 2,
                    },
                    header_rows: 1,
                    totals_rows: 0,
                    columns: vec!["Qty".into(), "Cost".into()],
                    style: None,
                    filter: None,
                    totals: Vec::new(),
                }),
                cells: Vec::new(),
            })])
            .unwrap();
        assert_eq!(
            run(&mut document, worksheet, "Expand").immediate_output,
            ["8", "$B$2:$C$5\t3\t17", "1004", "1004\t$B$2:$C$5"]
        );
        run(&mut document, worksheet, "Shrink");
        assert_eq!(
            run(&mut document, worksheet, "Inspect").immediate_output,
            ["$B$2:$C$3\t4\t9\t0.00"]
        );
        assert!(document.undo());
        let expected = ["$B$2:$C$5\t17\t9\t0.00"];
        assert_eq!(
            run(&mut document, worksheet, "Inspect").immediate_output,
            expected
        );
        let saved = workbook
            .source
            .save(document.presentation(), SaveOptions::default())
            .unwrap();
        let mut reopened = Document::new(open(saved).unwrap().presentation);
        let sheet = reopened.presentation().slides[0].id;
        assert_eq!(
            run(&mut reopened, sheet, "Inspect").immediate_output,
            expected
        );
    }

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
                object_name: None,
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
                object_name: None,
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

    #[test]
    fn vba_list_objects_unlist_preserves_data_formats_and_retargets_workbook_references() {
        let workbook = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(workbook.presentation);
        let worksheet = document.presentation().slides[0].id;
        let hidden_sheet = document.ids().new_slide_id();
        let hidden_shape = document.ids().new_shape_id();
        let source = r#"
Option Explicit
Sub SeedCells()
    Range("B2:C2").Value2 = Array("Qty", "Revenue")
    Range("B3").Value2 = 4
    Range("B4").Value2 = 6
    Range("B5").Value2 = "Total"
    Range("C3:C5").NumberFormat = "0.000"
End Sub
Sub SeedReferences()
    Range("C3").Formula = "=[@Qty]*3"
    Range("C4").Formula = "=[@Qty]*3"
    Range("C5").Formula = "=SUM(Sales[Revenue])"
    Range("F2").Formula = "=SUM(Sales[Qty])"
    Names.Add "SalesQuantity", "=Sales[Qty]"
End Sub
Sub SeedHidden()
    Range("A1").Formula = "=SUM(Sales[Qty])"
End Sub
Sub ProtectSheet()
    ActiveSheet.Protect
End Sub
Sub RefuseProtected()
    On Error Resume Next
    ActiveSheet.ListObjects("Sales").Unlist
    Debug.Print Err.Number, ActiveSheet.ListObjects.Count
End Sub
Sub UnlistTable()
    Dim table As Excel.ListObject, previous As Range
    Set table = ActiveSheet.ListObjects("Sales")
    Set previous = table.Range
    table.Unlist
    Debug.Print ActiveSheet.ListObjects.Count, Range("B3").ListObject Is Nothing, previous.Address
    On Error Resume Next
    Debug.Print table.Name
    Debug.Print Err.Number
End Sub
Sub ReadCells()
    Debug.Print ActiveSheet.ListObjects.Count
    Debug.Print Range("B5").Value2, Range("C3").Formula, Range("C3").Value2
    Debug.Print Range("C5").Formula, Range("C5").Value2, Range("C5").NumberFormat
    Debug.Print Range("F2").Formula, Range("F2").Value2
    Debug.Print Names("SalesQuantity").RefersTo
End Sub
"#;
        let run = |doc: &mut Document, sheet, name: &str| {
            run_workbook_macro(doc, sheet, source, name, &[]).unwrap()
        };
        run(&mut document, worksheet, "SeedCells");
        document
            .execute(vec![
                Command::Sheet(SheetCommand::SetTable {
                    sheet: worksheet,
                    index: 0,
                    table: Some(SheetTable {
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
                    }),
                    cells: Vec::new(),
                }),
                Command::Sheet(SheetCommand::AddSheet {
                    index: 1,
                    name: "Hidden".into(),
                    sheet: hidden_sheet,
                    shape: hidden_shape,
                }),
            ])
            .unwrap();
        run(&mut document, worksheet, "SeedReferences");
        run(&mut document, hidden_sheet, "SeedHidden");
        let seed = workbook
            .source
            .save(document.presentation(), SaveOptions::default())
            .unwrap();
        let workbook = open(seed).unwrap();
        let mut document = Document::new(workbook.presentation);
        let hidden = &document.presentation().slides[1];
        document
            .execute(vec![Command::Sheet(SheetCommand::HideSheet {
                sheet: hidden.id,
                index: 1,
                hidden: true,
                shape: hidden.shapes[0].id,
            })])
            .unwrap();
        let seed = workbook
            .source
            .save(document.presentation(), SaveOptions::default())
            .unwrap();
        let workbook = open(seed).unwrap();
        let mut document = Document::new(workbook.presentation);
        let worksheet = document.presentation().slides[0].id;
        run(&mut document, worksheet, "ProtectSheet");
        assert_eq!(
            run(&mut document, worksheet, "RefuseProtected").immediate_output,
            ["1004\t1"]
        );
        assert!(document.undo());
        let before = document.undo_len();
        let original = run(&mut document, worksheet, "ReadCells").immediate_output;
        let changed = run(&mut document, worksheet, "UnlistTable").immediate_output;
        assert_eq!(changed, ["0\tTrue\t$B$2:$C$5", "9"]);
        let references = run(&mut document, worksheet, "ReadCells").immediate_output;
        assert_eq!(
            references,
            [
                "0",
                "Total\t=$B3*3\t12",
                "=SUM($C$3:$C$4)\t30\t0.000",
                "=SUM($B$3:$B$4)\t10",
                "=Sheet1!$B$3:$B$4",
            ]
        );
        let hidden_formula = |document: &Document| {
            document.presentation().workbook.as_ref().unwrap().sheets[1]
                .hidden
                .as_ref()
                .unwrap()
                .cell(0, 0)
                .unwrap()
                .formula
                .clone()
                .unwrap()
        };
        assert_eq!(hidden_formula(&document), "SUM(Sheet1!$B$3:$B$4)");
        let bytes = workbook
            .source
            .save(document.presentation(), SaveOptions::default())
            .unwrap();
        let mut reopened = Document::new(open(bytes).unwrap().presentation);
        let reopened_sheet = reopened.presentation().slides[0].id;
        assert_eq!(
            run(&mut reopened, reopened_sheet, "ReadCells").immediate_output,
            references
        );
        assert_eq!(hidden_formula(&reopened), "SUM(Sheet1!$B$3:$B$4)");
        assert_eq!(document.undo_len(), before + 1);
        assert!(document.undo());
        assert_eq!(
            run(&mut document, worksheet, "ReadCells").immediate_output,
            original
        );
        assert_eq!(hidden_formula(&document), "SUM(Sales[Qty])");
    }
}
