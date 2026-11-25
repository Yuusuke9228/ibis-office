// SPDX-License-Identifier: AGPL-3.0-only

use std::{collections::BTreeMap, sync::Arc};

use ibis_doc_model::SlideId;
use ibis_vba::{HostError, ObjectHandle, Value};

use super::super::{
    MAX_RANGE_OBJECTS, RangeView, WORKSHEET_HANDLE_MASK, WorksheetHost, excel_index,
};
use super::{WORKSHEET_INDEX_MASK, WORKSHEET_PROTECTION_BASE};

const COLLECTION_BASE: u64 = WORKSHEET_PROTECTION_BASE + (1 << 39);
const ITEM_BASE: u64 = WORKSHEET_PROTECTION_BASE + (2 << 39);

#[derive(Clone, PartialEq, Eq, PartialOrd, Ord)]
struct RangeKey {
    worksheet: SlideId,
    ordinal: usize,
    title: String,
}

#[derive(Default)]
pub(in crate::vba_host) struct EditRangeObjects {
    entries: Vec<RangeKey>,
    handles: BTreeMap<RangeKey, ObjectHandle>,
}

impl EditRangeObjects {
    fn item(&mut self, key: RangeKey) -> Result<Value, HostError> {
        if let Some(&handle) = self.handles.get(&key) {
            return Ok(Value::Object(handle));
        }
        if self.entries.len() >= MAX_RANGE_OBJECTS {
            return Err(HostError::new(
                28,
                "VBA protected range object limit exceeded",
            ));
        }
        let handle = ObjectHandle(ITEM_BASE + self.entries.len() as u64);
        self.entries.push(key.clone());
        self.handles.insert(key, handle);
        Ok(Value::Object(handle))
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

impl WorksheetHost<'_> {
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
            ("item", [value]) => {
                let (ordinal, range) = match value {
                    Value::Text(title) => {
                        let title = title.to_lowercase();
                        ranges
                            .iter()
                            .enumerate()
                            .find(|(_, range)| range.name.to_lowercase() == title)
                    }
                    value => {
                        let index = excel_index(value, i32::MAX as u32).map_err(|error| {
                            if error.number == 1004 {
                                missing_range()
                            } else {
                                error
                            }
                        })? as usize;
                        ranges.get(index).map(|range| (index, range))
                    }
                }
                .ok_or_else(missing_range)?;
                let key = RangeKey {
                    worksheet: sheet,
                    ordinal,
                    title: range.name.clone(),
                };
                self.ranges.edit_ranges.item(key).map(Some)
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
        let key = self
            .ranges
            .edit_ranges
            .key(object)
            .ok_or_else(missing_range)?;
        let range = self
            .sheet(key.worksheet)?
            .protected_ranges
            .get(key.ordinal)
            .filter(|range| range.name == key.title)
            .ok_or_else(missing_range)?;
        match (name, arguments) {
            ("title", []) => Ok(Some(Value::Text(range.name.clone()))),
            ("range", []) => self.register_range(
                key.worksheet,
                Arc::from(range.ranges.as_slice()),
                RangeView::Cells,
            ),
            ("title" | "range", _) => Err(HostError::new(
                450,
                "AllowEditRange properties take no arguments",
            )),
            _ => Ok(None),
        }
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
            .enumerate()
            .map(|(ordinal, range)| RangeKey {
                worksheet: sheet,
                ordinal,
                title: range.name.clone(),
            })
            .collect::<Vec<_>>();
        keys.into_iter()
            .map(|key| self.ranges.edit_ranges.item(key))
            .collect::<Result<Vec<_>, _>>()
            .map(Some)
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
}
