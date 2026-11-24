// SPDX-License-Identifier: AGPL-3.0-only

use ibis_doc_model::{Command, ProtectionAllowed, SheetCommand, SlideId};
use ibis_vba::{HostError, Value};

use super::{WorksheetHost, address_flag};
use crate::password::{opens, opens_workbook, password_hash};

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

impl WorksheetHost<'_> {
    pub(super) fn worksheet_protection_member(
        &mut self,
        worksheet: SlideId,
        name: &str,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let current = self.sheet(worksheet)?.protection.as_ref();
        let protection = match (name, arguments) {
            ("protectcontents", []) => return Ok(Some(Value::Boolean(current.is_some()))),
            ("protectdrawingobjects", []) => {
                return Ok(Some(Value::Boolean(
                    current.is_some_and(|p| !p.allowed.objects),
                )));
            }
            ("protectscenarios", []) => {
                return Ok(Some(Value::Boolean(
                    current.is_some_and(|p| !p.allowed.scenarios),
                )));
            }
            ("unprotect", args) => {
                argument_count(args, 1)?;
                let Some(current) = current else {
                    return Ok(Some(Value::Empty));
                };
                if !opens(current, password(args)?) {
                    return Err(wrong_password());
                }
                None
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
            ("protectstructure", []) => {
                return Ok(Some(Value::Boolean(
                    current.is_some_and(|p| p.lock_structure),
                )));
            }
            ("protectwindows", []) => {
                return Ok(Some(Value::Boolean(
                    current.is_some_and(|p| p.lock_windows),
                )));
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
