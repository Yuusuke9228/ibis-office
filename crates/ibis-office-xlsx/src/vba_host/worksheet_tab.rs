// SPDX-License-Identifier: AGPL-3.0-only

use ibis_doc_model::{Command, SheetCommand, SlideId};
use ibis_vba::{HostError, ObjectHandle, Value};

use super::range_format::{color_long, from_color_long};
use super::{
    APPLICATION_OBJECT, MAX_CELL_WRITES, WORKSHEET_HANDLE_MASK, WorksheetHost, XL_COLOR_INDEX_NONE,
    XL_CREATOR_CODE, range_geometry_argument,
};

const BASE: u64 = 1 << 43;
const INDEX_MASK: u64 = u32::MAX as u64;

impl WorksheetHost<'_> {
    pub(super) fn worksheet_tab(&mut self, worksheet: SlideId) -> Value {
        let index = self.worksheet_object(worksheet).0 ^ WORKSHEET_HANDLE_MASK;
        Value::Object(ObjectHandle(BASE | index))
    }

    pub(super) fn worksheet_tab_sheet(&self, handle: ObjectHandle) -> Option<SlideId> {
        let index = handle
            .0
            .checked_sub(BASE)
            .filter(|&index| index <= INDEX_MASK)?;
        self.bound_worksheet(ObjectHandle(WORKSHEET_HANDLE_MASK | index))
    }

    pub(super) fn worksheet_tab_member(
        &mut self,
        worksheet: SlideId,
        name: &str,
        args: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let color = self.sheet(worksheet)?.tab_color;
        Ok(Some(match (name, args) {
            ("application", []) => Value::Object(APPLICATION_OBJECT),
            ("parent", []) => Value::Object(self.worksheet_object(worksheet)),
            ("creator", []) => Value::Long(XL_CREATOR_CODE),
            ("color", []) => color.map_or(Value::Long(0), color_long),
            ("colorindex", []) => {
                let Some(color) = color else {
                    return Ok(Some(Value::Long(XL_COLOR_INDEX_NONE)));
                };
                let book = self
                    .staged
                    .presentation()
                    .workbook
                    .as_ref()
                    .ok_or_else(|| HostError::new(1004, "Workbook unavailable"))?;
                let index = (1..=56).find(|&index| book.legacy_color(index) == Some(color));
                Value::Long(index.ok_or_else(|| {
                    HostError::new(1004, "The tab color has no exact workbook palette index")
                })? as i32)
            }
            ("application" | "parent" | "creator" | "color" | "colorindex", _) => {
                return Err(HostError::new(
                    450,
                    "Worksheet tab properties take no arguments",
                ));
            }
            _ => return Ok(None),
        }))
    }

    pub(super) fn set_worksheet_tab_member(
        &mut self,
        worksheet: SlideId,
        name: &str,
        args: &[Value],
        value: Value,
    ) -> Result<(), HostError> {
        if !args.is_empty() {
            return Err(HostError::new(
                450,
                "Worksheet tab properties take no arguments",
            ));
        }
        let book = self
            .staged
            .presentation()
            .workbook
            .as_ref()
            .ok_or_else(|| HostError::new(1004, "Workbook unavailable"))?;
        if book
            .protection
            .as_ref()
            .is_some_and(|protection| protection.lock_structure)
        {
            return Err(HostError::new(1004, "Workbook structure is protected"));
        }
        let color = match name {
            "color" => Some(from_color_long(&value)?),
            "colorindex" => match range_geometry_argument(Some(&value))? {
                Some(index) if index == i64::from(XL_COLOR_INDEX_NONE) => None,
                Some(index @ 1..=56) => {
                    Some(book.legacy_color(index as usize).ok_or_else(|| {
                        HostError::new(1004, "Workbook palette index is unavailable")
                    })?)
                }
                _ => return Err(HostError::new(1004, "Invalid worksheet tab palette index")),
            },
            _ => return Err(HostError::new(438, "Unsupported worksheet tab property")),
        };
        if self.sheet(worksheet)?.tab_color == color {
            return Ok(());
        }
        if self.writes == MAX_CELL_WRITES {
            return Err(HostError::new(28, "VBA write limit exceeded"));
        }
        let command = Command::Sheet(SheetCommand::SetTabColor {
            sheet: worksheet,
            color,
        });
        self.staged
            .execute(vec![command.clone()])
            .map_err(|error| HostError::new(1004, error.to_string()))?;
        self.commands.push(command);
        self.writes += 1;
        Ok(())
    }
}

#[cfg(test)]
mod tests {
    use ibis_doc_model::{Document, Rgb, sheet_calc::sheet_of_slide};
    use ibis_formats::{Kind, blank_file, open};

    use super::super::run_workbook_macro;

    #[test]
    fn vba_worksheet_tab_color_keeps_identity_and_round_trips() {
        let opened = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(opened.presentation);
        let sheet = document.presentation().slides[0].id;
        let code = r#"
Sub Main()
    Dim sheetTab As Excel.Tab
    Set sheetTab = ActiveSheet.Tab
    Debug.Print TypeName(sheetTab), (sheetTab.Parent Is ActiveSheet), sheetTab.ColorIndex
    sheetTab.ColorIndex = 3
    Debug.Print sheetTab.Color, sheetTab.ColorIndex
    sheetTab.ColorIndex = xlColorIndexNone
    Debug.Print sheetTab.ColorIndex
    ActiveSheet.Name = "Audit"
    Debug.Print sheetTab Is Worksheets("Audit").Tab
    sheetTab.Color = RGB(17, 34, 51)
    Debug.Print sheetTab.Color
    On Error Resume Next
    sheetTab.ColorIndex = 57
    Debug.Print Err.Number, sheetTab.Color
    ThisWorkbook.Protect Structure:=True
    sheetTab.Color = RGB(1, 2, 3)
    Debug.Print Err.Number, sheetTab.Color
    ThisWorkbook.Unprotect
End Sub
"#;
        let output = run_workbook_macro(&mut document, sheet, code, "Main", &[])
            .unwrap()
            .immediate_output;
        assert_eq!(
            output,
            [
                "Tab\tTrue\t-4142",
                "255\t3",
                "-4142",
                "True",
                "3351057",
                "1004\t3351057",
                "1004\t3351057"
            ]
        );
        let saved = opened
            .source
            .save(document.presentation(), Default::default())
            .unwrap();
        let reopened = open(saved).unwrap();
        assert_eq!(
            sheet_of_slide(&reopened.presentation.slides[0])
                .unwrap()
                .tab_color,
            Some(Rgb(0x112233))
        );
        assert_eq!(document.undo_len(), 1);
        assert!(document.undo());
        assert_eq!(
            sheet_of_slide(&document.presentation().slides[0])
                .unwrap()
                .tab_color,
            None
        );
    }
}
