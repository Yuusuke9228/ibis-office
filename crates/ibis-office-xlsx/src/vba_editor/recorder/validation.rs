// SPDX-License-Identifier: AGPL-3.0-only

use ibis_doc_model::{CellRange, Presentation, SlideId, Validation};

use super::{Recording, boolean};
use crate::vba_host::validation_source;

impl Recording {
    pub(super) fn record_validation(
        &mut self,
        book: &Presentation,
        sheet: SlideId,
        ranges: &[CellRange],
        rule: &Validation,
    ) {
        let Some(source) = validation_source(rule) else {
            self.skipped += 1;
            return;
        };
        if !(1..=30).contains(&ranges.len()) {
            self.skipped += 1;
            return;
        }
        // The VBA Validation API takes A1 formulas. A relative recording can
        // keep literal lists and absolute references, which survive shifting.
        if self.origin(sheet).is_some()
            && [&source.formula1, &source.formula2]
                .into_iter()
                .filter_map(|formula| formula.as_deref()?.strip_prefix('='))
                .any(|formula| ibis_calc::formula::shift(formula, 1, 1) != formula)
        {
            self.skipped += 1;
            return;
        }
        if !self.select_sheet(book, sheet) {
            return;
        }
        let cells = ranges
            .iter()
            .map(|range| {
                let rows = range.last_row.saturating_sub(range.first_row) as usize + 1;
                let columns = range.last_column.saturating_sub(range.first_column) as usize + 1;
                rows.saturating_mul(columns)
            })
            .fold(0usize, usize::saturating_add);
        let mut writes = 5usize + usize::from(rule.kind == "list");
        writes += usize::from(rule.prompt.is_some()) * 2 + usize::from(rule.error.is_some()) * 2;
        if !self.reserve_writes(cells.saturating_mul(writes)) {
            return;
        }
        let receiver = self.areas_receiver(sheet, ranges);
        let validation = format!("{receiver}.Validation");
        self.write_statement(&format!("With {validation}"));
        self.write_statement("    .Delete");
        let mut arguments = format!(
            "Type:={}, AlertStyle:={}, Operator:={}",
            source.kind, source.alert, source.operator
        );
        if let Some(formula) = &source.formula1 {
            self.write_text(formula);
            arguments.push_str(", Formula1:=recordedText");
        }
        if let Some(formula) = &source.formula2 {
            self.secondary_text = true;
            self.write_text_to("recordedText2", formula);
            arguments.push_str(", Formula2:=recordedText2");
        }
        self.write_statement(&format!("    .Add {arguments}"));
        self.write_statement(&format!("    .IgnoreBlank = {}", boolean(rule.allow_blank)));
        if rule.kind == "list" {
            self.write_statement(&format!("    .InCellDropdown = {}", boolean(rule.dropdown)));
        }
        if let Some((title, message)) = &rule.prompt {
            self.write_validation_message("InputTitle", title);
            self.write_validation_message("InputMessage", message);
        }
        if let Some((_, title, message)) = &rule.error {
            self.write_validation_message("ErrorTitle", title);
            self.write_validation_message("ErrorMessage", message);
        }
        self.write_statement(&format!(
            "    .ShowInput = {}",
            boolean(rule.shows_prompt())
        ));
        self.write_statement(&format!("    .ShowError = {}", boolean(rule.shows_error())));
        self.write_statement("End With");
    }

    fn write_validation_message(&mut self, member: &str, text: &str) {
        self.write_text(text);
        self.write_statement(&format!("    .{member} = recordedText"));
    }
}

#[cfg(test)]
mod tests {
    use ibis_doc_model::{Command, Document, SheetCommand, sheet_calc::sheet_of_slide};
    use ibis_formats::{Kind, blank};

    use super::*;
    use crate::vba_host::{WorkbookSelection, run_workbook_macro};

    #[test]
    fn vba_recorder_replays_disjoint_validation_bounds_and_messages() {
        let mut expected = Document::new(blank(Kind::Workbook));
        let id = expected.presentation().slides[0].id;
        let range = |row, col| CellRange {
            first_row: row,
            last_row: row + 1,
            first_column: col,
            last_column: col,
        };
        let validation = Validation {
            kind: "whole".into(),
            operator: "between".into(),
            formula1: Some("2".into()),
            formula2: Some("10".into()),
            allow_blank: false,
            prompt: Some(("個数".into(), "2〜10を入力".into())),
            error: Some(("warning".into(), "再確認".into(), "範囲外です".into())),
            hide_prompt: true,
            ..Validation::default()
        };
        let make_rule = |ranges, rule| {
            Command::Sheet(SheetCommand::SetValidation {
                sheet: id,
                ranges,
                rule: Some(rule),
            })
        };
        expected
            .execute(vec![make_rule(
                vec![range(2, 4), range(2, 6)],
                validation.clone(),
            )])
            .unwrap();
        let original = expected.presentation().clone();
        let mut replacement = validation;
        replacement.formula2 = Some("12".into());
        replacement.hide_prompt = false;
        replacement.hide_error = true;
        let commands = vec![make_rule(vec![range(2, 2), range(2, 4)], replacement)];
        let captured = Recording::default().capture(&commands, &original);
        assert_eq!(captured.skipped(), 0);
        let (procedure, source) = captured.draft("").unwrap();
        assert!(source.contains("Application.Union"));
        assert!(source.contains("Formula2:=recordedText2"));
        assert!(source.contains(".ShowError = False"));
        expected.execute(commands).unwrap();
        let mut actual = Document::new(original.clone());
        run_workbook_macro(&mut actual, id, &source, &procedure, &[])
            .unwrap_or_else(|error| panic!("{error:?}\n{source}"));
        assert_eq!(
            sheet_of_slide(actual.presentation().slide(id).unwrap())
                .unwrap()
                .validations,
            sheet_of_slide(expected.presentation().slide(id).unwrap())
                .unwrap()
                .validations,
        );
        assert_eq!(actual.undo_len(), 1);
        assert!(actual.undo());
        assert_eq!(actual.presentation(), &original);
    }

    #[test]
    fn vba_recorder_skips_relative_validation_formulas_it_cannot_relocate() {
        let original = blank(Kind::Workbook);
        let sheet = original.slides[0].id;
        let area = CellRange {
            first_row: 0,
            last_row: 1,
            first_column: 0,
            last_column: 0,
        };
        let recording = Recording::relative(&WorkbookSelection {
            worksheet: sheet,
            row: 0,
            column: 0,
            areas: vec![area],
            goto_scroll: None,
        });
        let captured = recording.capture(
            &[Command::Sheet(SheetCommand::SetValidation {
                sheet,
                ranges: vec![area],
                rule: Some(Validation {
                    kind: "custom".into(),
                    operator: "between".into(),
                    formula1: Some("A1>0".into()),
                    ..Validation::default()
                }),
            })],
            &original,
        );
        assert_eq!(captured.skipped(), 1);
        assert!(captured.draft("").is_none());
    }
}
