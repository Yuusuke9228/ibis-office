// SPDX-License-Identifier: AGPL-3.0-only

use ibis_doc_model::{Command, Rgb, SheetCommand, SlideId};
use ibis_vba::{HostError, ObjectHandle, Value};

use super::range_format::{color_long, from_color_long};
use super::{
    APPLICATION_OBJECT, MAX_CELL_WRITES, WORKSHEET_HANDLE_MASK, WorksheetHost, XL_COLOR_INDEX_NONE,
    XL_CREATOR_CODE, range_geometry_argument,
};

const BASE: u64 = 1 << 43;
const INDEX_MASK: u64 = u32::MAX as u64;

// Tab colors use the integer 0..240 HLS scale. Achromatic colors have hue 160.
fn tab_hls(color: Rgb) -> (i32, i32, i32) {
    let [_, r, g, b] = color.0.to_be_bytes().map(i32::from);
    let high = r.max(g).max(b);
    let low = r.min(g).min(b);
    let span = high - low;
    let total = high + low;
    let lightness = (240 * total + 255) / 510;
    if span == 0 {
        return (160, lightness, 0);
    }
    let denominator = if lightness <= 120 { total } else { 510 - total };
    let saturation = (240 * span + denominator / 2) / denominator;
    let delta = |channel| ((high - channel) * 40 + span / 2) / span;
    let hue = if high == r {
        delta(b) - delta(g)
    } else if high == g {
        80 + delta(r) - delta(b)
    } else {
        160 + delta(g) - delta(r)
    };
    (if hue < 0 { hue + 240 } else { hue }, lightness, saturation)
}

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
            ("color", []) => color.map_or(Value::Boolean(false), color_long),
            ("colorindex", []) => {
                let Some(color) = color else {
                    return Ok(Some(Value::Long(XL_COLOR_INDEX_NONE)));
                };
                if let Some(index) = self.sheet(worksheet)?.tab_color_index {
                    return Ok(Some(Value::Long(i32::from(index))));
                }
                let book = self
                    .staged
                    .presentation()
                    .workbook
                    .as_ref()
                    .ok_or_else(|| HostError::new(1004, "Workbook unavailable"))?;
                let (h, l, s) = tab_hls(color);
                let closest = (1..=56).filter_map(|index| {
                    let (hue, light, sat) = tab_hls(book.legacy_color(index)?);
                    let distance = 6 * (hue - h).pow(2) + 3 * (light - l).pow(2) + (sat - s).pow(2);
                    Some((distance, index))
                }).min().ok_or_else(|| HostError::new(1004, "Workbook palette is unavailable"))?;
                Value::Long(closest.1 as i32)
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
        let (color, index) = match name {
            "color" => (Some(from_color_long(&value)?), None),
            "colorindex" => match range_geometry_argument(Some(&value))? {
                Some(index) if index == i64::from(XL_COLOR_INDEX_NONE) => (None, None),
                Some(index @ 1..=56) => {
                    (Some(book.legacy_color(index as usize).ok_or_else(|| {
                        HostError::new(1004, "Workbook palette index is unavailable")
                    })?), Some(index as u8))
                }
                _ => return Err(HostError::new(9, "Invalid worksheet tab palette index")),
            },
            _ => return Err(HostError::new(438, "Unsupported worksheet tab property")),
        };
        let sheet = self.sheet(worksheet)?;
        if sheet.tab_color == color && sheet.tab_color_index == index {
            return Ok(());
        }
        if self.writes == MAX_CELL_WRITES {
            return Err(HostError::new(28, "VBA write limit exceeded"));
        }
        let command = Command::Sheet(match index {
            Some(index) => SheetCommand::SetIndexedTabColor { sheet: worksheet, index },
            None => SheetCommand::SetTabColor { sheet: worksheet, color },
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
    fn vba_worksheet_tab_duplicate_palette_slot_survives_save_and_reload() {
        let blank = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(blank.presentation);
        let sheet = document.presentation().slides[0].id;
        let source = "Sub Paint()\nActiveSheet.Tab.ColorIndex = 32\nEnd Sub\nSub ReadTab()\nDebug.Print ActiveSheet.Tab.ColorIndex\nEnd Sub";
        run_workbook_macro(&mut document, sheet, source, "Paint", &[]).unwrap();
        let saved = blank.source.save(document.presentation(), Default::default()).unwrap();
        let mut reopened = Document::new(open(saved).unwrap().presentation);
        let sheet = reopened.presentation().slides[0].id;
        let result = run_workbook_macro(&mut reopened, sheet, source, "ReadTab", &[]).unwrap();
        assert_eq!(result.immediate_output, ["32"]);
    }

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
                "9\t3351057",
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
