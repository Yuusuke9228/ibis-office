// SPDX-License-Identifier: AGPL-3.0-only

use super::{
    APPLICATION_OBJECT, Command, HostError, MAX_COLUMN, MAX_ROW, ObjectHandle, SheetCommand, Value,
    WINDOW_OBJECT, WINDOWS_OBJECT, WORKBOOK_OBJECT, WorksheetHost, address_flag, excel_index,
    range_geometry_argument,
};

pub(super) const NORMAL_VIEW: i32 = 1;
pub(super) const PAGE_BREAK_PREVIEW: i32 = 2;
pub(super) const PAGE_LAYOUT_VIEW: i32 = 3;

impl WorksheetHost<'_> {
    pub(super) fn active_workbook_window(&self) -> Result<Option<Value>, HostError> {
        Ok(Some(
            if self.staged.presentation().is_workbook_window_hidden() {
                Value::Nothing
            } else {
                Value::Object(WINDOW_OBJECT)
            },
        ))
    }

    pub(super) fn windows(&self, arguments: &[Value]) -> Result<Option<Value>, HostError> {
        match arguments {
            [] => return Ok(Some(Value::Object(WINDOWS_OBJECT))),
            [Value::Missing] => return Err(HostError::new(449, "Windows.Item requires Index")),
            [Value::Text(name)] if name.to_lowercase() == self.book_name.to_lowercase() => {}
            [Value::Text(_)] => return Err(HostError::new(9, "The window is unavailable")),
            [index] => {
                excel_index(index, 0).map_err(|error| {
                    if error.number == 1004 {
                        HostError::new(9, "The window is unavailable")
                    } else {
                        error
                    }
                })?;
            }
            _ => return Err(HostError::new(450, "Windows.Item accepts one Index")),
        }
        Ok(Some(Value::Object(WINDOW_OBJECT)))
    }

    pub(super) fn window_member(
        &mut self,
        object: ObjectHandle,
        name: &str,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if object == WINDOWS_OBJECT {
            return match (name, arguments) {
                ("item", []) => Err(HostError::new(449, "Windows.Item requires Index")),
                ("item", _) => self.windows(arguments),
                ("count", []) => Ok(Some(Value::Long(1))),
                ("creator", []) => Ok(Some(Value::Long(super::XL_CREATOR_CODE))),
                ("application", []) => Ok(Some(Value::Object(APPLICATION_OBJECT))),
                _ => Ok(None),
            };
        }
        if !arguments.is_empty() {
            return Err(HostError::new(450, "Window properties take no arguments"));
        }
        let sheet = self.sheet(self.active_worksheet)?;
        let (split_column, split_row) = sheet.frozen.or(sheet.split).unwrap_or_default();
        Ok(Some(match name {
            "activesheet" => Value::Object(self.worksheet_object(self.active_worksheet)),
            "activecell" | "selection" | "rangeselection" => {
                return self.active_selection(name == "activecell");
            }
            "parent" => Value::Object(WORKBOOK_OBJECT),
            "application" => Value::Object(APPLICATION_OBJECT),
            "creator" => Value::Long(super::XL_CREATOR_CODE),
            "caption" => Value::Text(self.book_name.clone()),
            "index" | "windownumber" => Value::Long(1),
            "visible" => Value::Boolean(!self.staged.presentation().is_workbook_window_hidden()),
            "displaygridlines" => Value::Boolean(sheet.grid_lines),
            "displayheadings" => Value::Boolean(sheet.headings),
            "displayformulas" => Value::Boolean(sheet.show_formulas),
            "displayzeros" => Value::Boolean(sheet.show_zeros),
            "displayruler" => Value::Boolean(sheet.show_ruler),
            "freezepanes" => Value::Boolean(sheet.frozen.is_some()),
            "split" => Value::Boolean(sheet.split.is_some()),
            "splitrow" => Value::Long(split_row as i32),
            "splitcolumn" => Value::Long(split_column as i32),
            "zoom" => Value::Long(i32::from(sheet.zoom.unwrap_or(100))),
            "view" => Value::Long(if sheet.page_layout {
                PAGE_LAYOUT_VIEW
            } else if sheet.page_break_preview {
                PAGE_BREAK_PREVIEW
            } else {
                NORMAL_VIEW
            }),
            _ => return Ok(None),
        }))
    }

    pub(super) fn set_window_member(
        &mut self,
        name: &str,
        arguments: &[Value],
        value: Value,
    ) -> Result<(), HostError> {
        if !arguments.is_empty() {
            return Err(HostError::new(450, "Window properties take no arguments"));
        }
        let sheet = self.active_worksheet;
        let flag = || address_flag(Some(&value), false);
        let current = self.sheet(sheet)?;
        let (columns, rows) = current.frozen.or(current.split).unwrap_or_default();
        let mut commands = Vec::new();
        let command = match name {
            "visible" => SheetCommand::SetWindowHidden { hidden: !flag()? },
            "displaygridlines" => SheetCommand::SetGridLines {
                sheet,
                shown: flag()?,
            },
            "displayheadings" => SheetCommand::SetHeadings {
                sheet,
                shown: flag()?,
            },
            "displayformulas" => SheetCommand::SetShowFormulas {
                sheet,
                shown: flag()?,
            },
            "displayzeros" => SheetCommand::SetShowZeros {
                sheet,
                shown: flag()?,
            },
            "displayruler" => SheetCommand::SetShowRuler {
                sheet,
                shown: flag()?,
            },
            "zoom" => {
                let zoom = window_integer(&value, 400)?;
                if zoom < 10 {
                    return Err(HostError::new(1004, "Zoom must be between 10 and 400"));
                }
                SheetCommand::SetZoom {
                    sheet,
                    zoom: Some(zoom as u16).filter(|&zoom| zoom != 100),
                }
            }
            "view" => match window_integer(&value, PAGE_LAYOUT_VIEW as u32)? as i32 {
                PAGE_LAYOUT_VIEW => SheetCommand::SetPageLayout { sheet, shown: true },
                PAGE_BREAK_PREVIEW => SheetCommand::SetPageBreakPreview { sheet, shown: true },
                NORMAL_VIEW if current.page_layout => SheetCommand::SetPageLayout {
                    sheet,
                    shown: false,
                },
                NORMAL_VIEW => SheetCommand::SetPageBreakPreview {
                    sheet,
                    shown: false,
                },
                _ => return Err(HostError::new(1004, "Invalid workbook window view")),
            },
            "splitrow" | "splitcolumn" => {
                let next = if name == "splitrow" {
                    (columns, window_integer(&value, MAX_ROW)?)
                } else {
                    (window_integer(&value, MAX_COLUMN)?, rows)
                };
                if current.frozen.is_some() {
                    SheetCommand::Freeze {
                        sheet,
                        frozen: Some(next),
                    }
                } else {
                    SheetCommand::Split {
                        sheet,
                        split: Some(next),
                    }
                }
            }
            "freezepanes" => {
                if flag()? {
                    if current.frozen.is_some() {
                        return Ok(());
                    }
                    let next = current
                        .split
                        .or_else(|| {
                            self.selection
                                .as_ref()
                                .map(|selection| (selection.column, selection.row))
                        })
                        .unwrap_or_default();
                    SheetCommand::Freeze {
                        sheet,
                        frozen: Some(next),
                    }
                } else {
                    if current.frozen.is_none() {
                        return Ok(());
                    }
                    SheetCommand::Split {
                        sheet,
                        split: Some((columns, rows)),
                    }
                }
            }
            "split" => {
                if flag()? {
                    if current.split.is_some() {
                        return Ok(());
                    }
                    let next = current
                        .frozen
                        .or_else(|| {
                            self.selection
                                .as_ref()
                                .map(|selection| (selection.column, selection.row))
                        })
                        .unwrap_or_default();
                    SheetCommand::Split {
                        sheet,
                        split: Some(next),
                    }
                } else {
                    if current.frozen.is_some() {
                        commands.push(Command::Sheet(SheetCommand::Freeze {
                            sheet,
                            frozen: None,
                        }));
                    }
                    SheetCommand::Split { sheet, split: None }
                }
            }
            _ => {
                return Err(HostError::new(
                    438,
                    "The window property is unavailable or read-only",
                ));
            }
        };
        commands.push(Command::Sheet(command));
        self.staged
            .execute(commands.clone())
            .map_err(|error| HostError::new(1004, error.to_string()))?;
        self.commands.extend(commands);
        Ok(())
    }
}

fn window_integer(value: &Value, maximum: u32) -> Result<u32, HostError> {
    let number = range_geometry_argument(Some(value))?
        .ok_or_else(|| HostError::new(449, "A window setting is required"))?;
    if !(0..=i64::from(maximum)).contains(&number) {
        return Err(HostError::new(
            1004,
            "The window property is outside its supported range",
        ));
    }
    Ok(number as u32)
}

#[cfg(test)]
mod tests {
    use ibis_doc_model::{Document, sheet_calc::worksheet_by_id};
    use ibis_formats::{Kind, SaveOptions, blank_file, open};

    use crate::vba_host::run_workbook_macro;

    #[test]
    fn vba_window_view_edits_are_persistent_and_collections_have_separate_identities() {
        let workbook = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(workbook.presentation);
        let worksheet = document.presentation().slides[0].id;
        let run = run_workbook_macro(
            &mut document,
            worksheet,
            r#"
Option Explicit
Sub Main()
    Dim win As Excel.Window, views As Excel.Windows, item As Excel.Window
    Set win = ActiveWindow
    Set views = ThisWorkbook.Windows
    Debug.Print Application.Workbooks.Count, views.Count, TypeName(Application.FindFormat)
    Debug.Print views.Item(Index:=1) Is win, Windows(1) Is win
    For Each item In views
        Debug.Print item Is win, item.Parent Is ThisWorkbook
    Next
    win.DisplayGridlines = False
    win.DisplayHeadings = False
    win.DisplayFormulas = True
    win.DisplayZeros = False
    win.Zoom = 130
    win.View = xlPageBreakPreview
    win.SplitRow = 2
    win.SplitColumn = 3
    win.FreezePanes = True
    Debug.Print win.SplitRow, win.SplitColumn, win.FreezePanes, win.View
    win.FreezePanes = False
    Debug.Print win.Split, win.FreezePanes
    win.FreezePanes = True
    On Error Resume Next
    win.Zoom = 401
    Debug.Print Err.Number, win.Zoom
    Set item = views(2)
    Debug.Print Err.Number
End Sub
"#,
            "Main",
            &[],
        )
        .unwrap();
        assert_eq!(
            run.immediate_output,
            [
                "1\t1\tCellFormat",
                "True\tTrue",
                "True\tTrue",
                "2\t3\tTrue\t2",
                "True\tFalse",
                "1004\t130",
                "9"
            ],
        );
        let bytes = workbook
            .source
            .save(document.presentation(), SaveOptions::default())
            .unwrap();
        let reopened = open(bytes).unwrap();
        let sheet =
            worksheet_by_id(&reopened.presentation, reopened.presentation.slides[0].id).unwrap();
        assert_eq!(sheet.frozen, Some((3, 2)));
        assert_eq!(sheet.zoom, Some(130));
        assert!(!sheet.grid_lines && !sheet.headings && sheet.show_formulas && !sheet.show_zeros);
        assert!(sheet.page_break_preview);
        assert!(document.undo());
        let sheet = worksheet_by_id(document.presentation(), worksheet).unwrap();
        assert!(sheet.frozen.is_none() && sheet.zoom.is_none() && sheet.grid_lines);
    }
}
