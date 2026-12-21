// SPDX-License-Identifier: AGPL-3.0-only

use std::sync::Arc;

use ibis_calc::formula::Axis;
use ibis_doc_model::sheet_calc::sheet_of_slide;
use ibis_doc_model::{
    AutoFilter, CellEdit, CellInput, CellRange, CellValue, ColumnFilter, Command, Document,
    EmuRect, EmuSize, Presentation, Shape, ShapeKind, Sheet, SheetCommand, SheetTable, Slide,
    SlideId, Workbook, WorkbookSheet,
};

fn workbook() -> (Document, SlideId) {
    let mut presentation = Presentation::empty(EmuSize::WIDESCREEN);
    let id = presentation.new_slide_id();
    let mut slide = Slide::new(id);
    slide.name = Some("Sheet1".into());
    slide.shapes.push(Shape {
        id: presentation.new_shape_id(),
        frame: EmuRect::new(0, 0, 300, 500),
        rotation: 0,
        flip_h: false,
        flip_v: false,
        kind: ShapeKind::Sheet(Arc::new(Sheet {
            columns: vec![100; 3],
            rows: vec![100; 5],
            ..Sheet::default()
        })),
        floating: None,
    });
    presentation.slides.push(slide);
    presentation.workbook = Some(Arc::new(Workbook {
        sheets: vec![WorkbookSheet {
            name: "Sheet1".into(),
            state: Default::default(),
            slide: Some(id),
            hidden: None,
            other: false,
        }],
        ..Default::default()
    }));
    (Document::new(presentation), id)
}

fn sheet_of(presentation: &Presentation, id: SlideId) -> &Sheet {
    sheet_of_slide(presentation.slide(id).unwrap()).unwrap()
}

fn set(document: &mut Document, sheet: SlideId, row: u32, column: u32, input: CellInput) {
    document
        .execute(vec![Command::Sheet(SheetCommand::SetCells {
            sheet,
            edits: vec![CellEdit { row, column, input }],
        })])
        .unwrap();
}

#[test]
fn refilter_preserves_independent_row_hiding_and_subtotals() {
    for table in [false, true] {
        let (mut document, sheet) = workbook();
        let range = CellRange {
            first_row: 0,
            last_row: 3,
            first_column: 0,
            last_column: 0,
        };
        set(
            &mut document,
            sheet,
            0,
            0,
            CellInput::Value(CellValue::Text("Header".into())),
        );
        for (row, value) in [(1, 2.0), (2, 4.0), (3, 6.0)] {
            set(
                &mut document,
                sheet,
                row,
                0,
                CellInput::Value(CellValue::Number(value)),
            );
        }
        set(
            &mut document,
            sheet,
            0,
            1,
            CellInput::Formula("SUBTOTAL(9,A2:A4)".into()),
        );
        set(
            &mut document,
            sheet,
            0,
            2,
            CellInput::Formula("SUBTOTAL(109,A2:A4)".into()),
        );
        if table {
            document
                .execute(vec![Command::Sheet(SheetCommand::SetTable {
                    sheet,
                    index: 0,
                    table: Some(SheetTable {
                        object_name: None,
                        name: "Table1".into(),
                        range,
                        header_rows: 1,
                        totals_rows: 0,
                        columns: vec!["Header".into()],
                        style: None,
                        filter: None,
                        totals: Vec::new(),
                    }),
                    cells: Vec::new(),
                })])
                .unwrap();
        }
        let command = |filter| {
            Command::Sheet(if table {
                SheetCommand::SetTableFilter {
                    sheet,
                    index: 0,
                    filter,
                }
            } else {
                SheetCommand::SetAutoFilter { sheet, filter }
            })
        };
        let filter = |kept: &[&str]| {
            Some(AutoFilter {
                buttons: Default::default(),
                range,
                columns: vec![(
                    0,
                    ColumnFilter::Values(kept.iter().map(|value| (*value).into()).collect()),
                )],
            })
        };
        let check = |document: &Document, hidden, filtered, ordinary, visible| {
            let model = sheet_of(document.presentation(), sheet);
            assert_eq!(
                model.hidden_rows.keys().copied().collect::<Vec<_>>(),
                hidden
            );
            assert_eq!(
                model.filtered_rows.iter().copied().collect::<Vec<_>>(),
                filtered
            );
            assert_eq!(model.cell(0, 1).unwrap().value, CellValue::Number(ordinary));
            assert_eq!(model.cell(0, 2).unwrap().value, CellValue::Number(visible));
        };
        document
            .execute(vec![
                Command::Sheet(SheetCommand::SetSize {
                    sheet,
                    axis: Axis::Rows,
                    first: 1,
                    last: 1,
                    size: 31 * 36_000,
                }),
                Command::Sheet(SheetCommand::SetSize {
                    sheet,
                    axis: Axis::Rows,
                    first: 2,
                    last: 2,
                    size: 29 * 36_000,
                }),
                Command::Sheet(SheetCommand::SetHidden {
                    sheet,
                    axis: Axis::Rows,
                    first: 1,
                    last: 1,
                    hidden: true,
                }),
                command(filter(&["6"])),
            ])
            .unwrap();
        check(&document, vec![1, 2], vec![1, 2], 6., 6.);
        document
            .execute(vec![command(filter(&["2", "6"]))])
            .unwrap();
        check(&document, vec![1, 2], vec![2], 8., 6.);
        assert!(document.undo());
        check(&document, vec![1, 2], vec![1, 2], 6., 6.);
        assert!(document.redo());
        check(&document, vec![1, 2], vec![2], 8., 6.);
        document.execute(vec![command(filter(&["6"]))]).unwrap();
        document
            .execute(vec![Command::Sheet(SheetCommand::Insert {
                sheet,
                axis: Axis::Rows,
                at: 1,
                count: 1,
            })])
            .unwrap();
        check(&document, vec![2, 3], vec![2, 3], 6., 6.);
        document.execute(vec![command(None)]).unwrap();
        check(&document, vec![2], Vec::new(), 12., 10.);
        let model = sheet_of(document.presentation(), sheet);
        assert_eq!(model.rows[2], 0);
        assert_eq!(model.hidden_rows[&2], 31 * 36_000);
        assert_eq!(model.rows[3], 29 * 36_000);
        assert!(document.undo());
        check(&document, vec![2, 3], vec![2, 3], 6., 6.);
    }
}
