// SPDX-License-Identifier: AGPL-3.0-only

use std::sync::Arc;

use ibis_doc_model::{
    CellEdit, CellInput, CellRange, CellValue, Command, Hyperlink, Rgb, SheetCommand, SlideId,
    StyleChange,
};
use ibis_vba::{HostError, ObjectHandle, Value};

use super::{
    APPLICATION_OBJECT, MAX_CELL_TEXT_BYTES, MAX_CELL_WRITES, MAX_RANGE_COMBINATION_CHECKS,
    MAX_RANGE_OBJECTS, RangeObject, RangeView, WORKSHEET_HANDLE_MASK, WorksheetHost,
    XL_CREATOR_CODE, ensure_unlocked, ensure_writable, excel_index, range_cells, range_count,
};

const RANGE_LINKS_BASE: u64 = 1 << 45;
const SHEET_LINKS_BASE: u64 = RANGE_LINKS_BASE + MAX_RANGE_OBJECTS as u64;
const LINK_BASE: u64 = SHEET_LINKS_BASE + MAX_RANGE_OBJECTS as u64;
pub(super) const ADD_PARAMETERS: &[&str] = &[
    "anchor",
    "address",
    "subaddress",
    "screentip",
    "texttodisplay",
];

#[derive(Clone, Copy)]
pub(super) enum Scope {
    Sheet(SlideId),
    Range(ObjectHandle),
}

impl WorksheetHost<'_> {
    pub(super) fn hyperlinks_scope(&self, object: ObjectHandle) -> Option<Scope> {
        if let Some(index) = object_index(object, RANGE_LINKS_BASE) {
            return self
                .ranges
                .entries
                .get(index as usize)
                .map(|_| Scope::Range(ObjectHandle(index)));
        }
        let index = object_index(object, SHEET_LINKS_BASE)?;
        self.ranges
            .sheets
            .get(index as usize)
            .copied()
            .map(Scope::Sheet)
    }

    pub(super) fn hyperlink_range(&self, object: ObjectHandle) -> Option<ObjectHandle> {
        let index = object_index(object, LINK_BASE)?;
        self.ranges
            .entries
            .get(index as usize)
            .map(|_| ObjectHandle(index))
    }

    pub(super) fn hyperlinks(
        &mut self,
        scope: Scope,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if !arguments.is_empty() {
            return self.hyperlinks_member(scope, "item", arguments);
        }
        let object = match scope {
            Scope::Sheet(worksheet) => {
                let index = self.worksheet_object(worksheet).0 - WORKSHEET_HANDLE_MASK;
                if index >= MAX_RANGE_OBJECTS as u64 {
                    return Err(HostError::new(28, "VBA worksheet object limit exceeded"));
                }
                ObjectHandle(SHEET_LINKS_BASE + index)
            }
            Scope::Range(range) => ObjectHandle(RANGE_LINKS_BASE + range.0),
        };
        Ok(Some(Value::Object(object)))
    }

    pub(super) fn hyperlinks_member(
        &mut self,
        scope: Scope,
        name: &str,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let worksheet = self.hyperlinks_worksheet(scope)?;
        self.sheet(worksheet)?;
        match (name, arguments) {
            ("count", []) => Ok(Some(Value::Long(self.hyperlink_areas(scope)?.len() as i32))),
            ("parent", []) => Ok(Some(Value::Object(match scope {
                Scope::Sheet(sheet) => self.worksheet_object(sheet),
                Scope::Range(range) => range,
            }))),
            ("application", []) => Ok(Some(Value::Object(APPLICATION_OBJECT))),
            ("creator", []) => Ok(Some(Value::Long(XL_CREATOR_CODE))),
            ("item", [] | [Value::Missing]) => {
                Err(HostError::new(449, "Hyperlinks.Item requires Index"))
            }
            ("item", [index]) => {
                let index = excel_index(index, i32::MAX as u32)?;
                let areas = self.hyperlink_areas(scope)?;
                let area = areas
                    .get(index as usize)
                    .ok_or_else(|| HostError::new(1004, "Hyperlinks index is out of range"))?;
                self.hyperlink_object(worksheet, *area).map(Some)
            }
            ("add", arguments) => self.add_hyperlink(scope, arguments).map(Some),
            ("delete", []) => {
                let areas = self.hyperlink_areas(scope)?;
                self.delete_hyperlinks(worksheet, areas)?;
                Ok(Some(Value::Empty))
            }
            ("count" | "parent" | "application" | "creator" | "item" | "delete", _) => {
                Err(HostError::new(450, "Wrong number of Hyperlinks arguments"))
            }
            _ => Ok(None),
        }
    }

    pub(super) fn hyperlink_member(
        &mut self,
        range: ObjectHandle,
        name: &str,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let range_object = self.range(range)?;
        let sheet = self.sheet(range_object.worksheet)?;
        let area = range_object.areas[0];
        if name == "delete" && arguments.is_empty() {
            if !sheet.hyperlinks.iter().any(|link| link.range == area) {
                return Err(HostError::new(
                    1004,
                    "The worksheet hyperlink is unavailable",
                ));
            }
            self.delete_hyperlinks(range_object.worksheet, vec![area])?;
            return Ok(Some(Value::Empty));
        }
        read_link(sheet, area, range, name, arguments)
    }

    pub(super) fn set_hyperlink_member(
        &mut self,
        range: ObjectHandle,
        name: &str,
        arguments: &[Value],
        value: Value,
    ) -> Result<(), HostError> {
        if !arguments.is_empty() {
            return Err(HostError::new(
                450,
                "Hyperlink properties take no arguments",
            ));
        }
        let range = self.range(range)?;
        let worksheet = range.worksheet;
        let area = range.areas[0];
        let sheet = self.sheet(worksheet)?;
        let (row, column) = (area.first_row, area.first_column);
        ensure_writable(sheet, row, column)?;
        if sheet
            .protection
            .as_ref()
            .is_some_and(|protection| !protection.allowed.insert_hyperlinks)
            || sheet
                .hyperlinks
                .iter()
                .any(|link| link.range != area && link.range.intersection(area).is_some())
        {
            return Err(HostError::new(
                1004,
                "Cannot update this worksheet hyperlink",
            ));
        }
        let original = sheet
            .hyperlinks
            .iter()
            .find(|link| link.range == area)
            .ok_or_else(|| HostError::new(1004, "The worksheet hyperlink is unavailable"))?;
        let text = hyperlink_text(Some(&value))?
            .ok_or_else(|| HostError::new(449, "Hyperlink property requires a value"))?;
        let nonempty = (!text.is_empty()).then(|| text.to_owned());
        let mut link = original.clone();
        let mut edits = Vec::new();
        match name {
            "address" => link.target = nonempty,
            "subaddress" => link.location = nonempty,
            "screentip" => link.tooltip = nonempty,
            "texttodisplay" => {
                link.display = Some(text.to_owned());
                let value = CellValue::Text(text.to_owned());
                if sheet
                    .cell(row, column)
                    .is_none_or(|cell| cell.formula.is_some() || cell.value != value)
                {
                    edits.push(CellEdit {
                        row,
                        column,
                        input: CellInput::Value(value),
                    });
                }
            }
            _ => {
                return Err(HostError::new(
                    438,
                    "The Hyperlink property is read-only or unavailable",
                ));
            }
        }
        if link.target.is_none() && link.location.is_none() {
            return Err(HostError::new(1004, "The hyperlink target is empty"));
        }
        if link == *original && edits.is_empty() {
            return Ok(());
        }
        if self.writes >= MAX_CELL_WRITES || text.len() > MAX_CELL_TEXT_BYTES - self.text_bytes {
            return Err(HostError::new(28, "VBA hyperlink write limit exceeded"));
        }
        let label_cell = [CellRange {
            last_row: row,
            last_column: column,
            ..area
        }];
        let value_changed = !edits.is_empty();
        self.apply_cell_edits(
            worksheet,
            value_changed.then_some(&label_cell[..]),
            edits,
            text.len(),
            vec![Command::Sheet(SheetCommand::SetHyperlink {
                sheet: worksheet,
                range: area,
                link: Some(link),
            })],
        )?;
        self.writes += usize::from(!value_changed);
        Ok(())
    }

    pub(super) fn enumerate_hyperlinks(
        &mut self,
        scope: Scope,
    ) -> Result<Option<Vec<Value>>, HostError> {
        let worksheet = self.hyperlinks_worksheet(scope)?;
        self.hyperlink_areas(scope)?
            .into_iter()
            .map(|area| self.hyperlink_object(worksheet, area))
            .collect::<Result<Vec<_>, _>>()
            .map(Some)
    }

    fn hyperlinks_worksheet(&self, scope: Scope) -> Result<SlideId, HostError> {
        match scope {
            Scope::Sheet(sheet) => Ok(sheet),
            Scope::Range(range) => self.range(range).map(|range| range.worksheet),
        }
    }

    fn hyperlink_areas(&self, scope: Scope) -> Result<Vec<CellRange>, HostError> {
        let sheet = self.sheet(self.hyperlinks_worksheet(scope)?)?;
        let range = match scope {
            Scope::Sheet(_) => None,
            Scope::Range(range) => Some(self.range(range)?),
        };
        matching_areas(sheet, range.as_ref().map(|range| range.areas.as_ref()))
    }

    fn delete_hyperlinks(
        &mut self,
        worksheet: SlideId,
        areas: Vec<CellRange>,
    ) -> Result<(), HostError> {
        if areas.is_empty() {
            return Ok(());
        }
        let count = areas.iter().copied().map(range_count).sum::<u64>();
        self.check_format_count(worksheet, count)?;
        let sheet = self.sheet(worksheet)?;
        if sheet.hyperlinks.len().saturating_mul(areas.len()) > MAX_RANGE_COMBINATION_CHECKS {
            return Err(HostError::new(28, "VBA hyperlink deletion limit exceeded"));
        }
        if sheet.protection.is_some() {
            for (row, column) in range_cells(&areas) {
                ensure_unlocked(sheet, row, column)?;
            }
        }
        let mut commands = self.clear_format_commands(worksheet, &areas)?;
        commands.push(Command::Sheet(SheetCommand::ClearHyperlinks {
            sheet: worksheet,
            ranges: areas,
        }));
        self.write_formats(commands, count as usize)
    }

    fn hyperlink_object(
        &mut self,
        worksheet: SlideId,
        area: CellRange,
    ) -> Result<Value, HostError> {
        match self.register_range(worksheet, Arc::from([area]), RangeView::Cells)? {
            Some(Value::Object(handle)) => Ok(Value::Object(ObjectHandle(LINK_BASE + handle.0))),
            _ => Err(HostError::new(1004, "The hyperlink anchor is unavailable")),
        }
    }

    fn add_hyperlink(&mut self, scope: Scope, arguments: &[Value]) -> Result<Value, HostError> {
        if arguments.len() > ADD_PARAMETERS.len() {
            return Err(HostError::new(450, "Too many Hyperlinks.Add arguments"));
        }
        let worksheet = self.hyperlinks_worksheet(scope)?;
        let anchor = match arguments.first() {
            None | Some(Value::Missing) => {
                return Err(HostError::new(449, "Hyperlinks.Add requires Anchor"));
            }
            Some(Value::Object(anchor)) => self.range(*anchor)?,
            Some(Value::Nothing) => return Err(HostError::new(91, "Object variable not set")),
            _ => return Err(HostError::new(13, "Hyperlinks.Add requires a Range anchor")),
        };
        let &[area] = anchor.areas.as_ref() else {
            return Err(HostError::new(
                1004,
                "Hyperlinks.Add requires a single-cell anchor",
            ));
        };
        if anchor.worksheet != worksheet
            || anchor.view == RangeView::Areas
            || range_count(area) != 1
        {
            return Err(HostError::new(
                1004,
                "Hyperlinks.Add requires a single cell on this worksheet",
            ));
        }
        if let Scope::Range(range) = scope
            && !contains_link(&self.range(range)?, area)
        {
            return Err(HostError::new(
                1004,
                "The anchor is outside the hyperlink collection",
            ));
        }
        let address = hyperlink_text(arguments.get(1))?
            .ok_or_else(|| HostError::new(449, "Hyperlinks.Add requires Address"))?;
        let location = hyperlink_text(arguments.get(2))?.filter(|value| !value.is_empty());
        let tooltip = hyperlink_text(arguments.get(3))?.filter(|value| !value.is_empty());
        let label = hyperlink_text(arguments.get(4))?;
        if address.is_empty() && location.is_none() {
            return Err(HostError::new(1004, "The hyperlink target is empty"));
        }
        let (row, column) = (area.first_row, area.first_column);
        let sheet = self.sheet(worksheet)?;
        ensure_writable(sheet, row, column)?;
        if sheet
            .protection
            .as_ref()
            .is_some_and(|protection| !protection.allowed.insert_hyperlinks)
            || sheet.merge_at(row, column).is_some()
            || sheet
                .hyperlinks
                .iter()
                .any(|link| link.range.intersection(area).is_some())
        {
            return Err(HostError::new(
                1004,
                "Hyperlinks.Add cannot replace this worksheet content",
            ));
        }
        let current = sheet.cell(row, column);
        let display = label.or_else(|| {
            current
                .is_none_or(|cell| cell.value.is_empty() && cell.formula.is_none())
                .then_some(if address.is_empty() {
                    location.unwrap_or_default()
                } else {
                    address
                })
        });
        let display = display.filter(|text| {
            current.is_none_or(|cell| {
                cell.formula.is_some() || cell.value != CellValue::Text((*text).to_owned())
            })
        });
        let bytes = address.len()
            + location.map_or(0, str::len)
            + tooltip.map_or(0, str::len)
            + display.map_or(0, str::len);
        if self.writes >= MAX_CELL_WRITES || bytes > MAX_CELL_TEXT_BYTES - self.text_bytes {
            return Err(HostError::new(28, "VBA hyperlink write limit exceeded"));
        }
        let object = self.hyperlink_object(worksheet, area)?;
        let edits = display
            .map(|text| CellEdit {
                row,
                column,
                input: CellInput::Value(CellValue::Text(text.to_owned())),
            })
            .into_iter()
            .collect();
        let commands = vec![
            Command::Sheet(SheetCommand::SetHyperlink {
                sheet: worksheet,
                range: area,
                link: Some(Hyperlink {
                    range: area,
                    target: (!address.is_empty()).then(|| address.to_owned()),
                    location: location.map(str::to_owned),
                    tooltip: tooltip.map(str::to_owned),
                    display: display.map(str::to_owned),
                }),
            }),
            Command::Sheet(SheetCommand::SetFormat {
                sheet: worksheet,
                ranges: vec![area],
                change: StyleChange::Color(Rgb(crate::links::LINK_COLOR)),
            }),
            Command::Sheet(SheetCommand::SetFormat {
                sheet: worksheet,
                ranges: vec![area],
                change: StyleChange::Underline(true),
            }),
        ];
        self.apply_cell_edits(
            worksheet,
            display.is_some().then_some(&[area][..]),
            edits,
            bytes,
            commands,
        )?;
        self.writes += usize::from(display.is_none());
        Ok(object)
    }
}

pub(super) fn read_link(
    sheet: &ibis_doc_model::Sheet,
    area: CellRange,
    range: ObjectHandle,
    name: &str,
    arguments: &[Value],
) -> Result<Option<Value>, HostError> {
    let link = sheet
        .hyperlinks
        .iter()
        .find(|link| link.range == area)
        .ok_or_else(|| HostError::new(1004, "The worksheet hyperlink is unavailable"))?;
    let value = match (name, arguments) {
        ("address", []) => Value::Text(link.target.clone().unwrap_or_default()),
        ("subaddress", []) => Value::Text(link.location.clone().unwrap_or_default()),
        ("screentip", []) => Value::Text(link.tooltip.clone().unwrap_or_default()),
        ("texttodisplay", []) => Value::Text(
            sheet
                .cell(area.first_row, area.first_column)
                .map(|cell| cell.text.clone())
                .or_else(|| link.display.clone())
                .or_else(|| link.target.clone())
                .or_else(|| link.location.clone())
                .unwrap_or_default(),
        ),
        ("range", []) => Value::Object(range),
        ("application", []) => Value::Object(APPLICATION_OBJECT),
        ("creator", []) => Value::Long(XL_CREATOR_CODE),
        (
            "address" | "subaddress" | "screentip" | "texttodisplay" | "range" | "application"
            | "creator" | "delete",
            _,
        ) => {
            return Err(HostError::new(450, "Wrong number of Hyperlink arguments"));
        }
        _ => return Ok(None),
    };
    Ok(Some(value))
}

pub(super) fn matching_areas(
    sheet: &ibis_doc_model::Sheet,
    range: Option<&[CellRange]>,
) -> Result<Vec<CellRange>, HostError> {
    let areas = range.map_or(1, <[CellRange]>::len);
    if areas.saturating_mul(sheet.hyperlinks.len()) > MAX_RANGE_COMBINATION_CHECKS {
        return Err(HostError::new(
            28,
            "VBA hyperlink collection limit exceeded",
        ));
    }
    let mut links = sheet
        .hyperlinks
        .iter()
        .filter(|link| {
            range.is_none_or(|areas| {
                areas
                    .iter()
                    .any(|area| area.intersection(link.range).is_some())
            })
        })
        .map(|link| link.range)
        .take(MAX_RANGE_OBJECTS + 1)
        .collect::<Vec<_>>();
    if links.len() > MAX_RANGE_OBJECTS {
        return Err(HostError::new(
            28,
            "VBA hyperlink collection limit exceeded",
        ));
    }
    links.sort_unstable_by_key(|area| {
        (
            area.first_row,
            area.first_column,
            area.last_row,
            area.last_column,
        )
    });
    Ok(links)
}

fn contains_link(range: &RangeObject, area: CellRange) -> bool {
    range
        .areas
        .iter()
        .any(|selection| selection.intersection(area).is_some())
}

fn object_index(object: ObjectHandle, base: u64) -> Option<u64> {
    let index = object.0.checked_sub(base)?;
    (index < MAX_RANGE_OBJECTS as u64).then_some(index)
}

fn hyperlink_text(value: Option<&Value>) -> Result<Option<&str>, HostError> {
    match value {
        None | Some(Value::Missing) => Ok(None),
        Some(Value::Text(text))
            if !text.chars().any(char::is_control) && !text.contains(['\u{FFFE}', '\u{FFFF}']) =>
        {
            Ok(Some(text))
        }
        Some(Value::Null) => Err(HostError::new(94, "Invalid use of Null")),
        Some(Value::Text(_) | Value::Utf16(_) | Value::ByteString(_)) => Err(HostError::new(
            1004,
            "Unsupported characters in worksheet hyperlink",
        )),
        _ => Err(HostError::new(13, "Expected hyperlink text")),
    }
}

#[cfg(test)]
mod tests {
    use crate::vba_host::run_workbook_macro;
    use ibis_doc_model::{CellValue, Document, sheet_calc::sheet_of_slide};
    use ibis_formats::{Kind, SaveOptions, blank_file, open};

    #[test]
    fn vba_hyperlink_properties_update_in_place_and_delete_preserves_the_cell() {
        let book = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(book.presentation);
        let source = r#"
Sub SeedLinks()
    ActiveSheet.Hyperlinks.Add Range("B2"), "https://example.org/original"
    ActiveSheet.Hyperlinks.Add Range("C2"), "https://example.org/other"
End Sub
Sub EditLink()
    Dim item As Excel.Hyperlink
    Set item = Range("B2").Hyperlinks(1)
    item.Address = "https://example.org/revised"
    item.SubAddress = "Sheet1!D2"
    item.ScreenTip = "明細"
    item.TextToDisplay = "=report"
    item.Address = ""
    On Error Resume Next
    item.SubAddress = ""
    Debug.Print Err.Number, item.Range.Address
End Sub
Sub InspectLink()
    Dim item As Excel.Hyperlink
    Set item = Range("B2").Hyperlinks(1)
    Debug.Print item.Address, item.SubAddress, item.ScreenTip, item.TextToDisplay
    Debug.Print Range("B2").Value2, Range("C2").Hyperlinks(1).Address
End Sub
Sub DeleteLink()
    Range("B2").Hyperlinks(1).Delete
    Debug.Print Range("B2").Value2, Range("B2").Hyperlinks.Count, Range("C2").Hyperlinks.Count
End Sub
"#;
        let run = |document: &mut Document, procedure| {
            let worksheet = document.presentation().slides[0].id;
            run_workbook_macro(document, worksheet, source, procedure, &[])
                .unwrap()
                .immediate_output
        };
        run(&mut document, "SeedLinks");
        assert_eq!(run(&mut document, "EditLink"), ["1004\t$B$2"]);
        let expected = [
            "\tSheet1!D2\t明細\t=report",
            "=report\thttps://example.org/other",
        ];
        assert_eq!(run(&mut document, "InspectLink"), expected);
        let saved = book
            .source
            .save(document.presentation(), SaveOptions::default())
            .unwrap();
        let mut reopened = Document::new(open(saved).unwrap().presentation);
        assert_eq!(run(&mut reopened, "InspectLink"), expected);
        assert_eq!(run(&mut reopened, "DeleteLink"), ["=report\t0\t1"]);
        assert!(reopened.undo());
        assert_eq!(run(&mut reopened, "InspectLink"), expected);
    }

    #[test]
    fn vba_hyperlinks_add_and_enumerate_real_external_and_internal_links() {
        let workbook = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(workbook.presentation);
        let worksheet = document.presentation().slides[0].id;
        let source = r#"
Option Explicit
Sub Seed()
    Range("E2").Formula = "=2+3"
End Sub
Sub AddLinks()
    Dim links As Excel.Hyperlinks, item As Excel.Hyperlink
    Set links = ActiveSheet.Hyperlinks
    Set item = links.Add(TextToDisplay:="=sales", Anchor:=Range("B2"), Address:="https://example.org/sales", ScreenTip:="Open sales", SubAddress:="Sheet1!A1")
    Debug.Print item.Range.Address, item.TextToDisplay, item.ScreenTip, Hex(item.Creator)
    Range("E2").Hyperlinks.Add Anchor:=Range("E2"), Address:="", SubAddress:="Sheet1!A1"
    Debug.Print TypeName(links), links.Count, links.Parent.Name, Range("A1:C3").Hyperlinks.Count
    Debug.Print Range("E2").Formula, Range("E2").Hyperlinks(Index:=1).Address, links(2).SubAddress
    For Each item In Range("E2,B2").Hyperlinks
        Debug.Print item.Range.Address, item.Address, item.TextToDisplay
    Next item
    On Error Resume Next
    links.Add Anchor:=Range("E2"), Address:="https://example.org/replacement"
    Debug.Print Err.Number
    Err.Clear
    links.Add Anchor:=Range("F2:G2"), Address:="https://example.org/range"
    Debug.Print Err.Number, links.Count
End Sub
"#;
        run_workbook_macro(&mut document, worksheet, source, "Seed", &[]).unwrap();
        let baseline = document.undo_len();
        let result = run_workbook_macro(&mut document, worksheet, source, "AddLinks", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "$B$2\t=sales\tOpen sales\t5843454C",
                "Hyperlinks\t2\tSheet1\t1",
                "=2+3\t\tSheet1!A1",
                "$B$2\thttps://example.org/sales\t=sales",
                "$E$2\t\t5",
                "1004",
                "1004\t2",
            ]
        );
        let sheet = sheet_of_slide(&document.presentation().slides[0]).unwrap();
        assert_eq!(
            sheet.cell(1, 1).unwrap().value,
            CellValue::Text("=sales".into())
        );
        assert_eq!(sheet.hyperlinks.len(), 2);
        let saved = workbook
            .source
            .save(document.presentation(), SaveOptions::default())
            .unwrap();
        let reopened = open(saved).unwrap();
        let restored = sheet_of_slide(&reopened.presentation.slides[0]).unwrap();
        assert_eq!(restored.hyperlinks, sheet.hyperlinks);
        assert_eq!(
            restored.cell(1, 1).unwrap().value,
            CellValue::Text("=sales".into())
        );
        assert_eq!(restored.cell(1, 4).unwrap().formula.as_deref(), Some("2+3"));
        assert_eq!(document.undo_len(), baseline + 1);
        assert!(document.undo());
        let original = sheet_of_slide(&document.presentation().slides[0]).unwrap();
        assert!(original.hyperlinks.is_empty());
        assert!(original.cell(1, 1).is_none());
        assert_eq!(original.cell(1, 4).unwrap().formula.as_deref(), Some("2+3"));
    }

    #[test]
    fn vba_hyperlinks_delete_clears_only_linked_formats_values_and_formulas_survive() {
        let original = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(original.presentation);
        let worksheet = document.presentation().slides[0].id;
        let source = r#"
Option Explicit
Sub Seed()
    Range("A2").Value2 = 10
    Range("B2").Value2 = 15
    Range("E2").Formula = "=2+3"
    ActiveSheet.Hyperlinks.Add Range("B2"), "https://example.org"
    ActiveSheet.Hyperlinks.Add Range("E2"), "", "Sheet1!A1"
    Range("A2:B2").NumberFormat = "0.00"
    Range("E2").NumberFormat = "0.000"
End Sub
Sub Denied()
    ActiveSheet.Protect
    On Error Resume Next
    ActiveSheet.Hyperlinks.Delete
    Debug.Print Err.Number, ActiveSheet.Hyperlinks.Count
    ActiveSheet.Unprotect
End Sub
Sub DeleteLinks()
    Dim oldLink As Hyperlink, links As Hyperlinks
    Set links = Range("A2:C2").Hyperlinks
    Set oldLink = links(1)
    links.Delete
    Debug.Print links.Count, ActiveSheet.Hyperlinks.Count
    On Error Resume Next
    Debug.Print oldLink.Address
    Debug.Print Err.Number
    On Error GoTo 0
    Range("E2").ClearHyperlinks
    ActiveSheet.Hyperlinks.Delete
End Sub
Sub Check()
    Debug.Print Range("A2").Value2, Range("A2").NumberFormat, Range("B2").Value2, Range("B2").NumberFormat
    Debug.Print Range("E2").Formula, Range("E2").Value2, Range("E2").NumberFormat, ActiveSheet.Hyperlinks.Count
End Sub
"#;
        let run = |doc: &mut Document, sheet, name: &str| {
            run_workbook_macro(doc, sheet, source, name, &[])
                .unwrap()
                .immediate_output
        };
        run(&mut document, worksheet, "Seed");
        let saved = original
            .source
            .save(document.presentation(), SaveOptions::default())
            .unwrap();
        let imported = open(saved).unwrap();
        let worksheet = imported.presentation.slides[0].id;
        let mut document = Document::new(imported.presentation);
        assert_eq!(run(&mut document, worksheet, "Denied"), ["1004\t2"]);
        let before = run(&mut document, worksheet, "Check");
        let undo = document.undo_len();
        assert_eq!(
            run(&mut document, worksheet, "DeleteLinks"),
            ["0\t1", "1004"]
        );
        let after = ["10\t0.00\t15\tGeneral", "=2+3\t5\t0.000\t0"];
        assert_eq!(run(&mut document, worksheet, "Check"), after);
        let saved = imported
            .source
            .save(document.presentation(), SaveOptions::default())
            .unwrap();
        let mut reopened = Document::new(open(saved).unwrap().presentation);
        let worksheet_after = reopened.presentation().slides[0].id;
        assert_eq!(run(&mut reopened, worksheet_after, "Check"), after);
        assert_eq!(document.undo_len(), undo + 1);
        assert!(document.undo());
        assert_eq!(run(&mut document, worksheet, "Check"), before);
    }
}
