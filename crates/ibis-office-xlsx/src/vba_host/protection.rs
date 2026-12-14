// SPDX-License-Identifier: AGPL-3.0-only

use ibis_doc_model::{Command, ProtectionAllowed, SheetCommand, SlideId};
use ibis_vba::{HostError, ObjectHandle, Value};

use super::{WORKSHEET_HANDLE_MASK, WorksheetHost, address_flag, range_geometry_argument};
use crate::password::{opens, opens_workbook, password_hash};

#[path = "protection/edit_ranges.rs"]
mod edit_ranges;
pub(super) use edit_ranges::{EditRangeChanges, EditRangeObjects};

pub(super) const WORKSHEET_PARAMETERS: &[&str] = &[
    "password",
    "drawingobjects",
    "contents",
    "scenarios",
    "userinterfaceonly",
    "allowformattingcells",
    "allowformattingcolumns",
    "allowformattingrows",
    "allowinsertingcolumns",
    "allowinsertingrows",
    "allowinsertinghyperlinks",
    "allowdeletingcolumns",
    "allowdeletingrows",
    "allowsorting",
    "allowfiltering",
    "allowusingpivottables",
];
pub(super) const WORKBOOK_PARAMETERS: &[&str] = &["password", "structure", "windows"];
pub(super) const XL_NO_RESTRICTIONS: i32 = 0;
pub(super) const XL_UNLOCKED_CELLS: i32 = 1;
pub(super) const XL_NO_SELECTION: i32 = -4142;
const WORKSHEET_PROTECTION_BASE: u64 = 1 << 41;
const WORKSHEET_INDEX_MASK: u64 = u32::MAX as u64;

fn password(arguments: &[Value]) -> Result<&str, HostError> {
    match arguments.first() {
        None | Some(Value::Empty | Value::Missing) => Ok(""),
        Some(Value::Text(value)) => Ok(value),
        Some(Value::Null) => Err(HostError::new(94, "Invalid use of Null")),
        _ => Err(HostError::new(
            13,
            "Sheet or workbook protection requires a password string",
        )),
    }
}

fn argument_count(arguments: &[Value], max: usize) -> Result<(), HostError> {
    if arguments.len() > max {
        Err(HostError::new(450, "Invalid protection arguments"))
    } else {
        Ok(())
    }
}

fn wrong_password() -> HostError {
    HostError::new(1004, "The protection password is incorrect")
}

pub(super) fn read_option(
    sheet: &ibis_doc_model::Sheet,
    member: &str,
    arguments: &[Value],
) -> Result<Option<Value>, HostError> {
    argument_count(arguments, 0)?;
    let flags = sheet
        .protection
        .as_ref()
        .map(|protection| protection.allowed)
        .unwrap_or_default();
    Ok(Some(Value::Boolean(match member {
        "allowdeletingcolumns" => flags.delete_columns,
        "allowdeletingrows" => flags.delete_rows,
        "allowfiltering" => flags.auto_filter,
        "allowformattingcells" => flags.format_cells,
        "allowformattingcolumns" => flags.format_columns,
        "allowformattingrows" => flags.format_rows,
        "allowinsertingcolumns" => flags.insert_columns,
        "allowinsertinghyperlinks" => flags.insert_hyperlinks,
        "allowinsertingrows" => flags.insert_rows,
        "allowsorting" => flags.sort,
        "allowusingpivottables" => flags.pivot_tables,
        _ => return Ok(None),
    })))
}

pub(super) fn sheet_property(
    current: Option<&ibis_doc_model::SheetProtection>,
    selection: Option<(bool, bool)>,
    name: &str,
    arguments: &[Value],
) -> Result<Option<Value>, HostError> {
    match (name, arguments) {
        ("protectcontents", []) => Ok(Some(Value::Boolean(current.is_some()))),
        ("protectdrawingobjects", []) => {
            Ok(Some(Value::Boolean(
                current.is_some_and(|p| !p.allowed.objects),
            )))
        }
        ("protectscenarios", []) => {
            Ok(Some(Value::Boolean(
                current.is_some_and(|p| !p.allowed.scenarios),
            )))
        }
        ("enableselection", []) => {
            let permissions = current
                .map(|protection| {
                    (
                        protection.allowed.select_locked,
                        protection.allowed.select_unlocked,
                    )
                })
                .or(selection)
                .unwrap_or((true, true));
            let mode = match permissions {
                (true, true) => XL_NO_RESTRICTIONS,
                (false, true) => XL_UNLOCKED_CELLS,
                (false, false) => XL_NO_SELECTION,
                (true, false) => {
                    return Err(HostError::new(
                        1004,
                        "No EnableSelection value represents selecting only locked cells",
                    ));
                }
            };
            Ok(Some(Value::Long(mode)))
        }
        _ => Err(HostError::new(450, "Invalid worksheet protection arguments")),
    }
}

pub(super) fn workbook_property(
    current: Option<&ibis_doc_model::WorkbookProtection>,
    name: &str,
    arguments: &[Value],
) -> Result<Option<Value>, HostError> {
    match (name, arguments) {
        ("protectstructure", []) => Ok(Some(Value::Boolean(current.is_some_and(|p| p.lock_structure)))),
        ("protectwindows", []) => Ok(Some(Value::Boolean(current.is_some_and(|p| p.lock_windows)))),
        _ => Err(HostError::new(450, "Invalid workbook protection arguments")),
    }
}

impl WorksheetHost<'_> {
    pub(super) fn worksheet_protection(&mut self, worksheet: SlideId) -> Value {
        let index = self.worksheet_object(worksheet).0 ^ WORKSHEET_HANDLE_MASK;
        Value::Object(ObjectHandle(WORKSHEET_PROTECTION_BASE | index))
    }

    pub(super) fn worksheet_from_protection(&self, object: ObjectHandle) -> Option<SlideId> {
        let index = object
            .0
            .checked_sub(WORKSHEET_PROTECTION_BASE)
            .filter(|&index| index <= WORKSHEET_INDEX_MASK)?;
        self.bound_worksheet(ObjectHandle(WORKSHEET_HANDLE_MASK | index))
    }

    pub(super) fn protection_option(
        &mut self,
        worksheet: SlideId,
        member: &str,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if member == "alloweditranges" {
            return self.edit_ranges(worksheet, arguments);
        }
        read_option(self.sheet(worksheet)?, member, arguments)
    }

    pub(super) fn worksheet_protection_member(
        &mut self,
        worksheet: SlideId,
        name: &str,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let current = self.sheet(worksheet)?.protection.as_ref();
        let protection = match (name, arguments) {
            ("protectcontents" | "protectdrawingobjects" | "protectscenarios" | "enableselection", _) => {
                return sheet_property(current, self.selection_permissions.get(&worksheet).copied(), name, arguments);
            }
            ("unprotect", args) => {
                argument_count(args, 1)?;
                let Some(current) = current else {
                    return Ok(Some(Value::Empty));
                };
                if !opens(current, password(args)?) {
                    return Err(wrong_password());
                }
                let flags = (
                    current.allowed.select_locked,
                    current.allowed.select_unlocked,
                );
                self.commit_protection(SheetCommand::SetProtection {
                    sheet: worksheet,
                    protection: None,
                })?;
                self.selection_permissions.insert(worksheet, flags);
                return Ok(Some(Value::Empty));
            }
            ("protect", args) => {
                argument_count(args, WORKSHEET_PARAMETERS.len())?;
                let password = password(args)?;
                if current.is_some_and(|protection| !opens(protection, password)) {
                    return Err(wrong_password());
                }
                let flag = |index, fallback| address_flag(args.get(index), fallback);
                if !flag(2, true)? || flag(4, false)? {
                    return Err(HostError::new(
                        1004,
                        "Worksheet protection requires Contents and applies to macros",
                    ));
                }
                let mut updated = current.cloned().unwrap_or_default();
                if updated.hash.is_none() && updated.legacy.is_none() {
                    updated.hash = password_hash(password);
                }
                updated.allowed = ProtectionAllowed {
                    objects: !flag(1, true)?,
                    scenarios: !flag(3, true)?,
                    format_cells: flag(5, false)?,
                    format_columns: flag(6, false)?,
                    format_rows: flag(7, false)?,
                    insert_columns: flag(8, false)?,
                    insert_rows: flag(9, false)?,
                    insert_hyperlinks: flag(10, false)?,
                    delete_columns: flag(11, false)?,
                    delete_rows: flag(12, false)?,
                    sort: flag(13, false)?,
                    auto_filter: flag(14, false)?,
                    pivot_tables: flag(15, false)?,
                    ..updated.allowed
                };
                if current.is_none()
                    && let Some(&(locked, unlocked)) = self.selection_permissions.get(&worksheet)
                {
                    updated.allowed.select_locked = locked;
                    updated.allowed.select_unlocked = unlocked;
                }
                Some(updated)
            }
            _ => {
                return Err(HostError::new(
                    450,
                    "Protection properties take no arguments",
                ));
            }
        };
        if protection.as_ref() != current {
            self.commit_protection(SheetCommand::SetProtection {
                sheet: worksheet,
                protection,
            })?;
        }
        Ok(Some(Value::Empty))
    }

    pub(super) fn set_enable_selection(
        &mut self,
        worksheet: SlideId,
        arguments: &[Value],
        value: Value,
    ) -> Result<(), HostError> {
        argument_count(arguments, 0)?;
        let flags = match range_geometry_argument(Some(&value))? {
            Some(mode) if mode == i64::from(XL_NO_RESTRICTIONS) => (true, true),
            Some(mode) if mode == i64::from(XL_UNLOCKED_CELLS) => (false, true),
            Some(mode) if mode == i64::from(XL_NO_SELECTION) => (false, false),
            _ => return Err(HostError::new(1004, "Invalid EnableSelection value")),
        };
        if let Some(mut protection) = self.sheet(worksheet)?.protection.clone() {
            let old = (
                protection.allowed.select_locked,
                protection.allowed.select_unlocked,
            );
            if old != flags {
                (
                    protection.allowed.select_locked,
                    protection.allowed.select_unlocked,
                ) = flags;
                self.commit_protection(SheetCommand::SetProtection {
                    sheet: worksheet,
                    protection: Some(protection),
                })?;
            }
        } else {
            self.selection_permissions.insert(worksheet, flags);
        }
        Ok(())
    }

    pub(super) fn workbook_protection_member(
        &mut self,
        name: &str,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let current = self
            .staged
            .presentation()
            .workbook
            .as_deref()
            .and_then(|workbook| workbook.protection.as_ref());
        let protection = match (name, arguments) {
            ("protectstructure" | "protectwindows", _) => {
                return workbook_property(current, name, arguments);
            }
            ("unprotect", args) => {
                argument_count(args, 1)?;
                let Some(current) = current else {
                    return Ok(Some(Value::Empty));
                };
                if !opens_workbook(current, password(args)?) {
                    return Err(wrong_password());
                }
                None
            }
            ("protect", args) => {
                argument_count(args, WORKBOOK_PARAMETERS.len())?;
                let password = password(args)?;
                if current.is_some_and(|protection| !opens_workbook(protection, password)) {
                    return Err(wrong_password());
                }
                let structure = address_flag(args.get(1), false)?;
                let windows = address_flag(args.get(2), false)?;
                if !(structure || windows) {
                    return Ok(Some(Value::Empty));
                }
                let mut updated = current.cloned().unwrap_or_default();
                if updated.hash.is_none() && updated.legacy.is_none() {
                    updated.hash = password_hash(password);
                }
                updated.lock_structure = structure;
                updated.lock_windows = windows;
                Some(updated)
            }
            _ => {
                return Err(HostError::new(
                    450,
                    "Protection properties take no arguments",
                ));
            }
        };
        if protection.as_ref() != current {
            self.commit_protection(SheetCommand::SetWorkbookProtection { protection })?;
        }
        Ok(Some(Value::Empty))
    }

    fn commit_protection(&mut self, command: SheetCommand) -> Result<(), HostError> {
        let command = Command::Sheet(command);
        self.staged
            .execute(vec![command.clone()])
            .map_err(|error| HostError::new(1004, error.to_string()))?;
        self.commands.push(command);
        Ok(())
    }
}

#[cfg(test)]
mod tests {
    use ibis_doc_model::Document;
    use ibis_formats::{Kind, blank_file, open};

    use crate::vba_host::run_workbook_macro;

    #[test]
    fn vba_worksheet_protection_object_reports_permissions_after_save_and_reopen() {
        let book = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(book.presentation);
        let sheet = document.presentation().slides[0].id;
        let code = r#"
Sub Prepare()
    Dim flags As Excel.Protection
    Set flags = ActiveSheet.Protection
    Debug.Print TypeOf flags Is Excel.Protection, flags.AllowFiltering
    ActiveSheet.Protect Password:="sample", AllowFormattingCells:=True, AllowFormattingRows:=True, AllowInsertingColumns:=True, AllowInsertingHyperlinks:=True, AllowDeletingRows:=True, AllowFiltering:=True
    Debug.Print flags Is ActiveSheet.Protection, flags.AllowFiltering
End Sub

Sub ReadFlags()
    Dim flags As Excel.Protection
    Set flags = ActiveSheet.Protection
    Debug.Print flags.AllowFormattingCells, flags.AllowFormattingColumns, flags.AllowFormattingRows
    Debug.Print flags.AllowInsertingColumns, flags.AllowInsertingRows, flags.AllowInsertingHyperlinks
    Debug.Print flags.AllowDeletingColumns, flags.AllowDeletingRows
    Debug.Print flags.AllowSorting, flags.AllowFiltering, flags.AllowUsingPivotTables
End Sub
"#;
        let result = run_workbook_macro(&mut document, sheet, code, "Prepare", &[]).unwrap();
        assert_eq!(result.immediate_output, ["True\tFalse", "True\tTrue"]);
        let saved = book
            .source
            .save(document.presentation(), Default::default())
            .unwrap();
        let reopened = open(saved).unwrap();
        let mut copy = Document::new(reopened.presentation);
        let sheet = copy.presentation().slides[0].id;
        let result = run_workbook_macro(&mut copy, sheet, code, "ReadFlags", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "True\tFalse\tTrue",
                "True\tFalse\tTrue",
                "False\tTrue",
                "False\tTrue\tFalse",
            ]
        );
        assert_eq!(copy.undo_len(), 0);
        assert!(document.undo());
    }
}
