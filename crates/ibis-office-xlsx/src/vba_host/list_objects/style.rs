// SPDX-License-Identifier: AGPL-3.0-only

use ibis_doc_model::{Command, SheetCommand, TableStyleInfo};
use ibis_vba::{HostError, ObjectHandle, Value};

use super::super::{MAX_CELL_WRITES, WorksheetHost, address_flag};

#[derive(Clone, Copy)]
pub(super) enum StyleOption {
    FirstColumn,
    LastColumn,
    RowStripes,
    ColumnStripes,
}

impl StyleOption {
    pub(super) fn from_member(name: &str) -> Option<Self> {
        Some(match name {
            "showtablestylefirstcolumn" => Self::FirstColumn,
            "showtablestylelastcolumn" => Self::LastColumn,
            "showtablestylerowstripes" => Self::RowStripes,
            "showtablestylecolumnstripes" => Self::ColumnStripes,
            _ => return None,
        })
    }

    fn flag(self, style: &TableStyleInfo) -> bool {
        match self {
            Self::FirstColumn => style.first_column,
            Self::LastColumn => style.last_column,
            Self::RowStripes => style.row_stripes,
            Self::ColumnStripes => style.column_stripes,
        }
    }

    fn set(self, style: &mut TableStyleInfo, flag: bool) {
        match self {
            Self::FirstColumn => style.first_column = flag,
            Self::LastColumn => style.last_column = flag,
            Self::RowStripes => style.row_stripes = flag,
            Self::ColumnStripes => style.column_stripes = flag,
        }
    }

    pub(super) fn get(self, style: Option<&TableStyleInfo>) -> Value {
        Value::Boolean(style.is_some_and(|style| self.flag(style)))
    }
}

impl WorksheetHost<'_> {
    pub(in crate::vba_host) fn set_list_object_member(
        &mut self,
        object: ObjectHandle,
        member: &str,
        arguments: &[Value],
        value: Value,
    ) -> Result<(), HostError> {
        if !arguments.is_empty() {
            return Err(HostError::new(
                450,
                "ListObject properties take no arguments",
            ));
        }
        if member == "showtotals" {
            return self.set_list_totals_visible(object, address_flag(Some(&value), false)?);
        }
        if matches!(member, "name" | "displayname") {
            return self.rename_list_object(object, member, value);
        }
        let option = StyleOption::from_member(member)
            .ok_or_else(|| HostError::new(438, "Unsupported writable ListObject property"))?;
        let (worksheet, _, table) = self.table_from_handle(object)?;
        if self.sheet(worksheet)?.protection.is_some() {
            return Err(HostError::new(
                1004,
                "Worksheet protection restricts table formatting",
            ));
        }
        let flag = address_flag(Some(&value), false)?;
        let Some(original) = table.style.as_ref() else {
            return Err(HostError::new(1004, "The table has no assigned style"));
        };
        if option.flag(original) == flag {
            return Ok(());
        }
        if self.writes == MAX_CELL_WRITES {
            return Err(HostError::new(28, "VBA write limit exceeded"));
        }
        let mut style = original.clone();
        option.set(&mut style, flag);
        let command = Command::Sheet(SheetCommand::SetTableStyle {
            sheet: worksheet,
            table: table.name.clone(),
            expected: original.clone(),
            style,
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
    use ibis_doc_model::{Document, sheet_calc::sheet_of_slide};
    use ibis_formats::{Kind, blank_file, open};

    use crate::vba_host::run_workbook_macro;

    #[test]
    fn vba_table_style_flags_round_trip_without_replacing_table_data() {
        let opened = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(opened.presentation);
        let sheet = document.presentation().slides[0].id;
        let code = r#"
Sub Build()
    Dim table As Excel.ListObject
    Range("A1").Value = "Item"
    Range("B1").Value = "Amount"
    Range("A2").Value = "A"
    Range("B2").Value = 17
    Set table = ActiveSheet.ListObjects.Add(xlSrcRange, Range("A1:B2"), , xlYes, , "TableStyleMedium9")
    Range("E1").Formula = "=SUM(Table1[Amount])"
End Sub

Sub Edit()
    Dim table As Excel.ListObject
    Set table = ActiveSheet.ListObjects(1)
    Debug.Print table.ShowTableStyleRowStripes, table.ShowTableStyleColumnStripes
    table.ShowTableStyleFirstColumn = True
    table.ShowTableStyleLastColumn = True
    table.ShowTableStyleRowStripes = False
    table.ShowTableStyleColumnStripes = True
    Debug.Print table.ShowTableStyleFirstColumn, table.ShowTableStyleLastColumn
    Debug.Print table.ShowTableStyleRowStripes, table.ShowTableStyleColumnStripes
    Debug.Print table.DataBodyRange.Cells(1, 2).Value, Range("E1").Value
End Sub
"#;
        run_workbook_macro(&mut document, sheet, code, "Build", &[]).unwrap();
        let starting_package = opened
            .source
            .save(document.presentation(), Default::default())
            .unwrap();
        let mut package = ibis_ooxml::Package::open(starting_package).unwrap();
        let part = package
            .names()
            .find(|name| name.starts_with("xl/tables/"))
            .unwrap()
            .to_owned();
        let table_xml = package.xml_mut(&part).unwrap();
        let table_root = table_xml.root_element().unwrap();
        table_xml.set_attr(table_root, "headerRowCount", "1");
        table_xml.set_attr(table_root, "insertRowShift", "1");
        let opened = open(package.save(Default::default()).unwrap()).unwrap();
        let mut document = Document::new(opened.presentation);
        let sheet = document.presentation().slides[0].id;
        let sheet_of = |document: &Document| {
            sheet_of_slide(&document.presentation().slides[0])
                .unwrap()
                .clone()
        };
        let original = sheet_of(&document);
        let output = run_workbook_macro(&mut document, sheet, code, "Edit", &[]).unwrap();
        assert_eq!(
            output.immediate_output,
            ["True\tFalse", "True\tTrue", "False\tTrue", "17\t17",]
        );
        let saved = opened
            .source
            .save(document.presentation(), Default::default())
            .unwrap();
        let package = ibis_ooxml::Package::open(saved.clone()).unwrap();
        let table_xml = package.xml(&part).unwrap();
        let table_root = table_xml.root_element().unwrap();
        assert_eq!(table_xml.attr(table_root, "headerRowCount"), Some("1"));
        assert_eq!(table_xml.attr(table_root, "insertRowShift"), Some("1"));
        let saved = open(saved).unwrap();
        let current = sheet_of_slide(&saved.presentation.slides[0]).unwrap();
        let style = current.tables[0].style.as_ref().unwrap();
        assert_eq!(style.name, "TableStyleMedium9");
        assert!(style.first_column && style.last_column && style.column_stripes);
        assert!(!style.row_stripes);
        let mut table = current.tables[0].clone();
        table.style.clone_from(&original.tables[0].style);
        assert_eq!(table, original.tables[0]);
        assert_eq!(current.cells, original.cells);
        assert_eq!(document.undo_len(), 1);
        assert!(document.undo());
        assert_eq!(sheet_of(&document).tables, original.tables);
    }
}
