// SPDX-License-Identifier: AGPL-3.0-only

use std::{collections::BTreeMap, sync::Arc};

use ibis_doc_model::{Command, ProtectedRange, SheetCommand, SlideId};
use ibis_vba::{HostError, ObjectHandle, Value};

use super::super::{
    MAX_CELL_TEXT_BYTES, MAX_CELL_WRITES, MAX_RANGE_OBJECTS, RangeView, WORKSHEET_HANDLE_MASK,
    WorksheetHost, excel_index, range_notes::note_string,
};
use super::{WORKSHEET_INDEX_MASK, WORKSHEET_PROTECTION_BASE, password, password_hash};

const COLLECTION_BASE: u64 = WORKSHEET_PROTECTION_BASE + (1 << 39);
const ITEM_BASE: u64 = WORKSHEET_PROTECTION_BASE + (2 << 39);

#[derive(Clone, PartialEq, Eq, PartialOrd, Ord)]
struct RangeKey {
    worksheet: SlideId,
    title: String,
}

#[derive(Default)]
pub(in crate::vba_host) struct EditRangeObjects {
    entries: Vec<RangeKey>,
    handles: BTreeMap<RangeKey, ObjectHandle>,
}

#[derive(Default)]
pub(in crate::vba_host) struct EditRangeChanges {
    bindings: BTreeMap<RangeKey, Option<ObjectHandle>>,
    renamed: BTreeMap<u64, RangeKey>,
}

impl EditRangeObjects {
    pub(in crate::vba_host) fn commit(&mut self, changes: EditRangeChanges) {
        for (handle, key) in changes.renamed {
            self.entries[(handle - ITEM_BASE) as usize] = key;
        }
        for (key, handle) in changes.bindings {
            if let Some(handle) = handle {
                self.handles.insert(key, handle);
            } else {
                self.handles.remove(&key);
            }
        }
    }

    fn key(&self, object: ObjectHandle) -> Option<&RangeKey> {
        let index = usize::try_from(object.0.checked_sub(ITEM_BASE)?).ok()?;
        self.entries.get(index)
    }

    pub(in crate::vba_host) fn contains(&self, object: ObjectHandle) -> bool {
        self.key(object).is_some()
    }
}

fn missing_range() -> HostError {
    HostError::new(9, "Worksheet protected range was not found")
}

fn edit_range_title(value: &Value) -> Result<&str, HostError> {
    let title = note_string(Some(value))?
        .ok_or_else(|| HostError::new(449, "A protected range title is required"))?;
    if title.trim().is_empty() {
        return Err(HostError::new(
            1004,
            "A protected range title cannot be blank",
        ));
    }
    Ok(title)
}

impl WorksheetHost<'_> {
    fn bound_edit_range(&self, key: &RangeKey) -> Option<ObjectHandle> {
        self.edit_range_changes
            .bindings
            .get(key)
            .copied()
            .unwrap_or_else(|| self.ranges.edit_ranges.handles.get(key).copied())
    }

    fn register_edit_range(&mut self, key: RangeKey) -> Result<Value, HostError> {
        if let Some(handle) = self.bound_edit_range(&key) {
            return Ok(Value::Object(handle));
        }
        let entries = &mut self.ranges.edit_ranges.entries;
        if entries.len() >= MAX_RANGE_OBJECTS {
            return Err(HostError::new(
                28,
                "VBA protected range object limit exceeded",
            ));
        }
        let handle = ObjectHandle(ITEM_BASE + entries.len() as u64);
        entries.push(key.clone());
        self.edit_range_changes.bindings.insert(key, Some(handle));
        Ok(Value::Object(handle))
    }

    pub(in crate::vba_host) fn edit_ranges_sheet(&self, object: ObjectHandle) -> Option<SlideId> {
        let index = object
            .0
            .checked_sub(COLLECTION_BASE)
            .filter(|&index| index <= WORKSHEET_INDEX_MASK)?;
        self.bound_worksheet(ObjectHandle(WORKSHEET_HANDLE_MASK | index))
    }

    pub(super) fn edit_ranges(
        &mut self,
        sheet: SlideId,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if !arguments.is_empty() {
            return self.edit_ranges_member(sheet, "item", arguments);
        }
        let index = self.worksheet_object(sheet).0 ^ WORKSHEET_HANDLE_MASK;
        Ok(Some(Value::Object(ObjectHandle(COLLECTION_BASE | index))))
    }

    pub(in crate::vba_host) fn edit_ranges_member(
        &mut self,
        sheet: SlideId,
        name: &str,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let ranges = &self.sheet(sheet)?.protected_ranges;
        match (name, arguments) {
            ("count", []) => Ok(Some(Value::Long(
                i32::try_from(ranges.len())
                    .map_err(|_| HostError::new(6, "Too many worksheet protected ranges"))?,
            ))),
            ("item", [] | [Value::Missing]) => {
                Err(HostError::new(449, "AllowEditRanges.Item requires Index"))
            }
            ("add", arguments) => self.add_edit_range(sheet, arguments).map(Some),
            ("item", [value]) => {
                let range = match value {
                    Value::Text(title) => {
                        let title = title.to_lowercase();
                        ranges
                            .iter()
                            .find(|range| range.name.to_lowercase() == title)
                    }
                    value => {
                        let index = excel_index(value, i32::MAX as u32).map_err(|error| {
                            if error.number == 1004 {
                                missing_range()
                            } else {
                                error
                            }
                        })? as usize;
                        ranges.get(index)
                    }
                }
                .ok_or_else(missing_range)?;
                let key = RangeKey {
                    worksheet: sheet,
                    title: range.name.clone(),
                };
                self.register_edit_range(key).map(Some)
            }
            ("count" | "item", _) => Err(HostError::new(
                450,
                "Wrong number of AllowEditRanges arguments",
            )),
            _ => Ok(None),
        }
    }

    pub(in crate::vba_host) fn edit_range_member(
        &mut self,
        object: ObjectHandle,
        name: &str,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let (key, range) = self.edit_range_state(object)?;
        match (name, arguments) {
            ("title", []) => Ok(Some(Value::Text(range.name.clone()))),
            ("range", []) => self.register_range(
                key.worksheet,
                Arc::from(range.ranges.as_slice()),
                RangeView::Cells,
            ),
            ("delete", []) => {
                let command = SheetCommand::RemoveProtectedRange {
                    sheet: key.worksheet,
                    expected: range.clone(),
                };
                self.stage_edit_range(command, 0)?;
                self.edit_range_changes.bindings.insert(key, None);
                Ok(Some(Value::Empty))
            }
            ("changepassword", [] | [Value::Missing]) => Err(HostError::new(
                449,
                "AllowEditRange.ChangePassword requires a password",
            )),
            ("changepassword", [_]) => {
                if self.sheet(key.worksheet)?.protection.is_some() {
                    return Err(HostError::new(
                        1004,
                        "Worksheet protection restricts changing edit ranges",
                    ));
                }
                let new_password = password(arguments)?;
                if new_password.is_empty() && range.hash.is_none() && range.legacy.is_none() {
                    return Ok(Some(Value::Empty));
                }
                self.check_edit_range_budget(0)?;
                let command = SheetCommand::SetProtectedRangePassword {
                    sheet: key.worksheet,
                    expected: range.clone(),
                    hash: password_hash(new_password),
                };
                self.stage_edit_range(command, 0)?;
                Ok(Some(Value::Empty))
            }
            ("title" | "range" | "delete" | "changepassword", _) => Err(HostError::new(
                450,
                "Wrong number of AllowEditRange arguments",
            )),
            _ => Ok(None),
        }
    }

    fn edit_range_state(
        &self,
        object: ObjectHandle,
    ) -> Result<(RangeKey, &ProtectedRange), HostError> {
        let key = self
            .edit_range_changes
            .renamed
            .get(&object.0)
            .or_else(|| self.ranges.edit_ranges.key(object))
            .cloned()
            .ok_or_else(missing_range)?;
        if self.bound_edit_range(&key) != Some(object) {
            return Err(missing_range());
        }
        let sheet = self.sheet(key.worksheet)?;
        let mut matching = sheet
            .protected_ranges
            .iter()
            .filter(|range| range.name == key.title);
        let range = matching.next().ok_or_else(missing_range)?;
        if matching.next().is_some() {
            return Err(HostError::new(
                1004,
                "Ambiguous worksheet protected range title",
            ));
        }
        Ok((key, range))
    }

    pub(in crate::vba_host) fn set_edit_range_member(
        &mut self,
        object: ObjectHandle,
        name: &str,
        arguments: &[Value],
        value: Value,
    ) -> Result<(), HostError> {
        if name != "title" {
            return Err(HostError::new(
                438,
                "This AllowEditRange property is read-only",
            ));
        }
        if !arguments.is_empty() {
            return Err(HostError::new(
                450,
                "AllowEditRange.Title takes no arguments",
            ));
        }
        let (key, range) = self.edit_range_state(object)?;
        let title = edit_range_title(&value)?;
        if title == range.name {
            return Ok(());
        }
        let command = SheetCommand::RenameProtectedRange {
            sheet: key.worksheet,
            expected: range.clone(),
            name: title.to_owned(),
        };
        self.stage_edit_range(command, title.len())?;
        let changed = RangeKey {
            worksheet: key.worksheet,
            title: title.to_owned(),
        };
        self.edit_range_changes.bindings.insert(key, None);
        self.edit_range_changes
            .bindings
            .insert(changed.clone(), Some(object));
        self.edit_range_changes.renamed.insert(object.0, changed);
        Ok(())
    }

    pub(in crate::vba_host) fn enumerate_edit_ranges(
        &mut self,
        sheet: SlideId,
    ) -> Result<Option<Vec<Value>>, HostError> {
        let ranges = &self.sheet(sheet)?.protected_ranges;
        if ranges.len() > MAX_RANGE_OBJECTS {
            return Err(HostError::new(28, "Too many protected ranges to enumerate"));
        }
        let keys = ranges
            .iter()
            .map(|range| RangeKey {
                worksheet: sheet,
                title: range.name.clone(),
            })
            .collect::<Vec<_>>();
        keys.into_iter()
            .map(|key| self.register_edit_range(key))
            .collect::<Result<Vec<_>, _>>()
            .map(Some)
    }

    fn add_edit_range(
        &mut self,
        worksheet: SlideId,
        arguments: &[Value],
    ) -> Result<Value, HostError> {
        if arguments.len() > 3 {
            return Err(HostError::new(
                450,
                "AllowEditRanges.Add takes Title, Range and optional Password",
            ));
        }
        let [title, range, rest @ ..] = arguments else {
            return Err(HostError::new(
                449,
                "AllowEditRanges.Add requires Title and Range",
            ));
        };
        let title = edit_range_title(title)?;
        let range = match range {
            Value::Object(handle) => self.range(*handle)?,
            Value::Nothing => return Err(HostError::new(91, "Object variable not set")),
            Value::Missing => {
                return Err(HostError::new(449, "AllowEditRanges.Add requires a Range"));
            }
            _ => return Err(HostError::new(13, "AllowEditRanges.Add requires a Range")),
        };
        if range.worksheet != worksheet || range.view == RangeView::Areas {
            return Err(HostError::new(
                1004,
                "The protected range must belong to this worksheet",
            ));
        }
        if self.sheet(worksheet)?.protection.is_some() {
            return Err(HostError::new(
                1004,
                "Worksheet protection restricts changing edit ranges",
            ));
        }
        if self.ranges.edit_ranges.entries.len() >= MAX_RANGE_OBJECTS {
            return Err(HostError::new(
                28,
                "VBA protected range object limit exceeded",
            ));
        }
        let supplied_password = password(rest)?;
        let title_size = title.len();
        self.check_edit_range_budget(title_size)?;
        let key = RangeKey {
            worksheet,
            title: title.to_owned(),
        };
        let command = SheetCommand::AddProtectedRange {
            sheet: worksheet,
            range: ProtectedRange {
                name: title.to_owned(),
                source_name: None,
                ranges: range.areas.to_vec(),
                hash: password_hash(supplied_password),
                legacy: None,
            },
        };
        self.stage_edit_range(command, title_size)?;
        self.edit_range_changes.bindings.insert(key.clone(), None);
        self.register_edit_range(key)
    }

    fn check_edit_range_budget(&self, text_bytes: usize) -> Result<(), HostError> {
        if self.writes >= MAX_CELL_WRITES || text_bytes > MAX_CELL_TEXT_BYTES - self.text_bytes {
            return Err(HostError::new(
                28,
                "VBA protected range write limit exceeded",
            ));
        }
        Ok(())
    }

    fn stage_edit_range(
        &mut self,
        command: SheetCommand,
        text_bytes: usize,
    ) -> Result<(), HostError> {
        self.check_edit_range_budget(text_bytes)?;
        let command = Command::Sheet(command);
        self.staged
            .execute(vec![command.clone()])
            .map_err(|error| HostError::new(1004, error.to_string()))?;
        self.commands.push(command);
        self.writes += 1;
        self.text_bytes += text_bytes;
        Ok(())
    }
}

#[cfg(test)]
mod tests {
    use ibis_doc_model::{Command, Document, ProtectedRange, SheetCommand};
    use ibis_formats::{Kind, blank_file, open};

    use crate::vba_host::{corners, run_workbook_macro};

    #[test]
    fn vba_allow_edit_ranges_reopen_and_report_metadata_without_granting_access() {
        let workbook = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(workbook.presentation);
        let sheet = document.presentation().slides[0].id;
        document
            .execute(vec![Command::Sheet(SheetCommand::SetProtectedRanges {
                sheet,
                ranges: vec![
                    ProtectedRange {
                        name: "Notes".into(),
                        ranges: vec![corners(0, 0, 0, 0), corners(2, 0, 2, 0)],
                        hash: crate::password::password_hash("test only"),
                        ..Default::default()
                    },
                    ProtectedRange {
                        name: "Reports".into(),
                        ranges: vec![corners(2, 1, 2, 1)],
                        ..Default::default()
                    },
                ],
            })])
            .unwrap();
        let code = r#"
Sub ProtectData()
    ActiveSheet.Protect
End Sub

Sub Inspect()
    Dim permitted As Excel.AllowEditRanges, area As Excel.AllowEditRange
    Set permitted = ActiveSheet.Protection.AllowEditRanges
    Debug.Print TypeName(permitted), permitted.Count, permitted Is ActiveSheet.Protection.AllowEditRanges
    Set area = permitted.Item(Index:="notes")
    Debug.Print TypeName(area), area Is permitted(1), area.Range.Address
    For Each area In permitted
        Debug.Print area.Title
    Next area
    On Error Resume Next
    permitted.Item(0).Range.Value2 = 1
    Debug.Print Err.Number
    permitted(1).Range.Cells(1, 1).Value2 = 17
    Debug.Print Err.Number, IsEmpty(Range("A1").Value2)
End Sub
"#;
        run_workbook_macro(&mut document, sheet, code, "ProtectData", &[]).unwrap();
        let saved = workbook
            .source
            .save(document.presentation(), Default::default())
            .unwrap();
        let reopened = open(saved).unwrap();
        let mut document = Document::new(reopened.presentation);
        let sheet = document.presentation().slides[0].id;
        let output = run_workbook_macro(&mut document, sheet, code, "Inspect", &[]).unwrap();
        assert_eq!(
            output.immediate_output,
            [
                "AllowEditRanges\t2\tTrue",
                "AllowEditRange\tTrue\t$A$1,$A$3",
                "Notes",
                "Reports",
                "9",
                "1004\tTrue",
            ]
        );
        assert_eq!(document.undo_len(), 0);
    }
    #[test]
    fn vba_edit_range_mutations_preserve_acl_metadata_and_object_identity() {
        use crate::vba_host::WorkbookMacro;

        let workbook = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(workbook.presentation);
        let sheet = document.presentation().slides[0].id;
        document
            .execute(vec![Command::Sheet(SheetCommand::SetProtectedRanges {
                sheet,
                ranges: vec![ProtectedRange {
                    name: "Inherited".into(),
                    ranges: vec![corners(0, 0, 0, 0)],
                    legacy: Some("CAFE".into()),
                    ..Default::default()
                }],
            })])
            .unwrap();
        let original = workbook
            .source
            .save(document.presentation(), Default::default())
            .unwrap();
        let mut package = ibis_ooxml::Package::open(original).unwrap();
        let part = package
            .names()
            .find(|name| name.starts_with("xl/worksheets/sheet"))
            .unwrap()
            .to_owned();
        let xml = package.xml_mut(&part).unwrap();
        let root = xml.root_element().unwrap();
        let inherited = xml
            .path(root, &["protectedRanges", "protectedRange"])
            .unwrap();
        let descriptor = "D:(A;;GA;;;BA)";
        xml.set_attr(inherited, "securityDescriptor", descriptor);

        let imported = open(package.save(Default::default()).unwrap()).unwrap();
        let mut document = Document::new(imported.presentation);
        let sheet = document.presentation().slides[0].id;
        let code = r#"
Private held As Excel.AllowEditRange

Sub Remember()
    Set held = ActiveSheet.Protection.AllowEditRanges("Inherited")
End Sub

Sub Abort()
    held.Delete
    Err.Raise 5
End Sub

Sub ReadHeld()
    Debug.Print held.Title, held Is ActiveSheet.Protection.AllowEditRanges(1)
End Sub

Sub Edit()
    Dim allowed As Excel.AllowEditRanges, removed As Excel.AllowEditRange
    Dim retained As Excel.AllowEditRange, replacement As Excel.AllowEditRange
    Set allowed = ActiveSheet.Protection.AllowEditRanges
    Set removed = allowed.Add(Title:="New", Range:=Range("B1"), Password:="unused")
    Set retained = allowed.Add("Other", Range("E1"))
    removed.Delete
    Set replacement = allowed.Add(Password:="stored", Range:=Range("C1,C3"), Title:="New")
    replacement.ChangePassword Password:="rotated"
    held.ChangePassword ""
    Debug.Print removed Is replacement, retained Is allowed.Item(2), replacement.Range.Address
    On Error Resume Next
    Debug.Print removed.Title
    Debug.Print Err.Number
    allowed.Add "Inherited", Range("E2")
    Debug.Print Err.Number
    ActiveSheet.Protect
    replacement.Delete
    Debug.Print Err.Number
    replacement.ChangePassword "rejected"
    Debug.Print Err.Number
    allowed.Add "Denied", Range("C5")
    Debug.Print Err.Number, allowed.Count
End Sub
"#;
        let mut project = WorkbookMacro::load(code).unwrap();
        project
            .invoke(&mut document, sheet, "Remember", &[])
            .unwrap();
        assert!(project.invoke(&mut document, sheet, "Abort", &[]).is_err());
        assert_eq!(document.undo_len(), 0);
        assert_eq!(
            project
                .invoke(&mut document, sheet, "ReadHeld", &[])
                .unwrap()
                .immediate_output,
            ["Inherited\tTrue"]
        );
        let output = project.invoke(&mut document, sheet, "Edit", &[]).unwrap();
        assert_eq!(
            output.immediate_output,
            [
                "False\tTrue\t$C$1,$C$3",
                "9",
                "1004",
                "1004",
                "1004",
                "1004\t3",
            ]
        );

        let saved = imported
            .source
            .save(document.presentation(), Default::default())
            .unwrap();
        let package = ibis_ooxml::Package::open(saved.clone()).unwrap();
        let xml = package.xml(&part).unwrap();
        let group = xml
            .child(xml.root_element().unwrap(), "protectedRanges")
            .unwrap();
        let nodes = xml
            .children_named(group, "protectedRange")
            .collect::<Vec<_>>();
        assert_eq!(nodes.len(), 3);
        assert_eq!(xml.attr(nodes[0], "name"), Some("Inherited"));
        assert_eq!(xml.attr(nodes[0], "securityDescriptor"), Some(descriptor));
        assert_eq!(xml.attr(nodes[0], "password"), None);
        assert_eq!(xml.attr(nodes[1], "name"), Some("Other"));
        assert_eq!(xml.attr(nodes[2], "name"), Some("New"));
        assert_eq!(xml.attr(nodes[2], "sqref"), Some("C1 C3"));
        assert!(xml.attr(nodes[2], "hashValue").is_some());
        assert_ne!(xml.attr(nodes[2], "hashValue"), Some("stored"));
        let loaded = open(saved).unwrap();
        let loaded =
            ibis_doc_model::sheet_calc::sheet_of_slide(&loaded.presentation.slides[0]).unwrap();
        assert!(crate::password::opens_range(
            &loaded.protected_ranges[2],
            "rotated"
        ));
        assert!(!crate::password::opens_range(
            &loaded.protected_ranges[2],
            "stored"
        ));
        assert!(!crate::password::opens_range(
            &loaded.protected_ranges[2],
            "rejected"
        ));
        assert_eq!(document.undo_len(), 1);
        assert!(document.undo());
        assert_eq!(
            project
                .invoke(&mut document, sheet, "ReadHeld", &[])
                .unwrap()
                .immediate_output,
            ["Inherited\tTrue"]
        );
    }
    #[test]
    fn vba_edit_range_title_keeps_its_acl_but_replacement_does_not_inherit_one() {
        let workbook = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut initial = Document::new(workbook.presentation);
        let sheet = initial.presentation().slides[0].id;
        initial
            .execute(vec![Command::Sheet(SheetCommand::SetProtectedRanges {
                sheet,
                ranges: vec![
                    ProtectedRange {
                        name: "Keep".into(),
                        ranges: vec![corners(0, 0, 0, 0)],
                        ..Default::default()
                    },
                    ProtectedRange {
                        name: "Reused".into(),
                        ranges: vec![corners(1, 1, 1, 1)],
                        ..Default::default()
                    },
                ],
            })])
            .unwrap();
        let original = workbook
            .source
            .save(initial.presentation(), Default::default())
            .unwrap();
        let mut package = ibis_ooxml::Package::open(original).unwrap();
        let part = package
            .names()
            .find(|name| name.starts_with("xl/worksheets/sheet"))
            .unwrap()
            .to_owned();
        let xml = package.xml_mut(&part).unwrap();
        let group = xml
            .child(xml.root_element().unwrap(), "protectedRanges")
            .unwrap();
        let nodes: Vec<_> = xml.children_named(group, "protectedRange").collect();
        let keep_acl = "D:(A;;GA;;;BA)";
        let old_acl = "D:(A;;GR;;;SY)";
        xml.set_attr(nodes[0], "securityDescriptor", keep_acl);
        xml.set_attr(nodes[1], "securityDescriptor", old_acl);
        let imported = open(package.save(Default::default()).unwrap()).unwrap();
        let mut document = Document::new(imported.presentation);
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub Edit()
    Dim allowed As Excel.AllowEditRanges, kept As Excel.AllowEditRange
    Dim removed As Excel.AllowEditRange, replacement As Excel.AllowEditRange
    Set allowed = ActiveSheet.Protection.AllowEditRanges
    Set kept = allowed.Item("Keep")
    kept.Title = "Renamed"
    Set removed = allowed.Item("Reused")
    removed.Delete
    Set replacement = allowed.Add(Title:="Reused", Range:=Range("B2"))
    Debug.Print kept.Title, kept Is allowed.Item("Renamed"), removed Is replacement
    Debug.Print kept.Range.Address, replacement.Range.Address
End Sub

Sub Read()
    Dim allowed As Excel.AllowEditRanges
    Set allowed = ActiveSheet.Protection.AllowEditRanges
    Debug.Print allowed(1).Title, allowed(2).Title
End Sub
"#;
        let result = run_workbook_macro(&mut document, sheet, source, "Edit", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            ["Renamed\tTrue\tFalse", "$A$1\t$B$2"]
        );
        let saved = imported
            .source
            .save(document.presentation(), Default::default())
            .unwrap();
        let package = ibis_ooxml::Package::open(saved.clone()).unwrap();
        let xml = package.xml(&part).unwrap();
        let group = xml
            .child(xml.root_element().unwrap(), "protectedRanges")
            .unwrap();
        let nodes: Vec<_> = xml.children_named(group, "protectedRange").collect();
        assert_eq!(xml.attr(nodes[0], "name"), Some("Renamed"));
        assert_eq!(xml.attr(nodes[0], "securityDescriptor"), Some(keep_acl));
        assert_eq!(xml.attr(nodes[1], "name"), Some("Reused"));
        assert_eq!(xml.attr(nodes[1], "securityDescriptor"), None);
        let reopened = open(saved).unwrap();
        let mut reopened = Document::new(reopened.presentation);
        let reopened_sheet = reopened.presentation().slides[0].id;
        assert_eq!(
            run_workbook_macro(&mut reopened, reopened_sheet, source, "Read", &[])
                .unwrap()
                .immediate_output,
            ["Renamed\tReused"]
        );

        assert_eq!(document.undo_len(), 1);
        assert!(document.undo());
        assert_eq!(
            run_workbook_macro(&mut document, sheet, source, "Read", &[])
                .unwrap()
                .immediate_output,
            ["Keep\tReused"]
        );
        let restored = imported
            .source
            .save(document.presentation(), Default::default())
            .unwrap();
        let package = ibis_ooxml::Package::open(restored).unwrap();
        let xml = package.xml(&part).unwrap();
        let group = xml
            .child(xml.root_element().unwrap(), "protectedRanges")
            .unwrap();
        let nodes: Vec<_> = xml.children_named(group, "protectedRange").collect();
        assert_eq!(xml.attr(nodes[0], "securityDescriptor"), Some(keep_acl));
        assert_eq!(xml.attr(nodes[1], "securityDescriptor"), Some(old_acl));
    }
}
