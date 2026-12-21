// SPDX-License-Identifier: AGPL-3.0-only

use std::sync::Arc;

use ibis_calc::formula::Axis;
use ibis_doc_model::sheet_calc::sheet_of_slide;
use ibis_doc_model::sheet_command::{observe_sheet_calculations, sheet_mut};
use ibis_doc_model::{
    CalcMode, CellEdit, CellInput, CellRange, CellValue, Command, Document, EmuRect, EmuSize,
    Presentation, Shape, ShapeKind, Sheet, SheetCell, SheetCommand, Slide, SlideId, Workbook,
    WorkbookSheet,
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

fn cell(document: &Document, sheet: SlideId, row: u32, column: u32) -> Option<&SheetCell> {
    sheet_of(document.presentation(), sheet).cell(row, column)
}

fn workbook_with_stale_formula_caches() -> (Document, SlideId) {
    let (mut doc, sheet) = workbook();
    doc.execute(vec![Command::Sheet(SheetCommand::SetCells {
        sheet,
        edits: vec![
            CellEdit {
                row: 0,
                column: 0,
                input: CellInput::Value(CellValue::Number(1.0)),
            },
            CellEdit {
                row: 0,
                column: 1,
                input: CellInput::Formula("A1+1".into()),
            },
            CellEdit {
                row: 0,
                column: 2,
                input: CellInput::Formula("B1*10".into()),
            },
            CellEdit {
                row: 0,
                column: 3,
                input: CellInput::Formula("A1*2".into()),
            },
        ],
    })])
    .unwrap();
    // Simulate a loaded workbook whose cached results date from before A1 changed.
    let mut presentation = doc.presentation().clone();
    let target = sheet_mut(&mut presentation, sheet).unwrap();
    let mut input = target.cell(0, 0).unwrap().clone();
    input.value = CellValue::Number(8.0);
    input.text = "8".into();
    target.put_cell(0, 0, Some(input));
    (Document::new(presentation), sheet)
}

#[test]
fn edited_workbook_copy_keeps_its_formula_index_separate() {
    let (mut original, sheet) = workbook();
    let set = |document: &mut Document, column, input| {
        document
            .execute(vec![Command::Sheet(SheetCommand::SetCells {
                sheet,
                edits: vec![CellEdit {
                    row: 0,
                    column,
                    input,
                }],
            })])
            .unwrap();
    };
    set(&mut original, 0, CellInput::Value(CellValue::Number(2.0)));
    set(&mut original, 1, CellInput::Value(CellValue::Number(7.0)));
    let mut staged = Document::new(original.presentation().clone());
    set(&mut staged, 1, CellInput::Formula("A1*2".into()));

    set(&mut original, 0, CellInput::Value(CellValue::Number(3.0)));
    let retained = cell(&original, sheet, 0, 1).unwrap();
    assert_eq!(retained.value, CellValue::Number(7.0));
    assert!(retained.formula.is_none());

    set(&mut staged, 0, CellInput::Value(CellValue::Number(5.0)));
    assert_eq!(
        cell(&staged, sheet, 0, 1).unwrap().value,
        CellValue::Number(10.0)
    );
}

#[test]
fn dirty_range_recalculates_selected_roots_and_dependents_in_auto_mode() {
    let (mut doc, sheet) = workbook_with_stale_formula_caches();
    let range = CellRange {
        first_row: 0,
        last_row: 1_048_575,
        first_column: 1,
        last_column: 1,
    };
    let (result, calculated) = observe_sheet_calculations(|| {
        doc.execute(vec![Command::Sheet(SheetCommand::DirtyRange {
            sheet,
            ranges: vec![range, range],
        })])
    });
    result.unwrap();
    assert_eq!(calculated, [sheet]);
    assert_eq!(
        cell(&doc, sheet, 0, 1).unwrap().value,
        CellValue::Number(9.0)
    );
    assert_eq!(
        cell(&doc, sheet, 0, 2).unwrap().value,
        CellValue::Number(90.0)
    );
    assert_eq!(
        cell(&doc, sheet, 0, 3).unwrap().value,
        CellValue::Number(2.0)
    );
    assert!(!sheet_of(doc.presentation(), sheet).has_pending_calculation());
    assert!(doc.undo());
    assert_eq!(
        cell(&doc, sheet, 0, 1).unwrap().value,
        CellValue::Number(2.0)
    );
    assert_eq!(
        cell(&doc, sheet, 0, 2).unwrap().value,
        CellValue::Number(20.0)
    );
}

#[test]
fn dirty_range_keeps_manual_caches_until_the_relevant_calculation() {
    let (mut doc, sheet) = workbook_with_stale_formula_caches();
    doc.execute(vec![Command::Sheet(SheetCommand::SetCalculationMode {
        mode: CalcMode::Manual,
    })])
    .unwrap();
    let before = sheet_of(doc.presentation(), sheet).cells.content_id();
    let b1 = CellRange {
        first_row: 0,
        last_row: 0,
        first_column: 1,
        last_column: 1,
    };
    let d1 = CellRange {
        first_row: 0,
        last_row: 0,
        first_column: 3,
        last_column: 3,
    };
    let (result, calculated) = observe_sheet_calculations(|| {
        doc.execute(vec![Command::Sheet(SheetCommand::DirtyRange {
            sheet,
            ranges: vec![b1, d1, b1],
        })])
    });
    result.unwrap();
    assert!(calculated.is_empty());
    let target = sheet_of(doc.presentation(), sheet);
    assert_eq!(target.cells.content_id(), before);
    assert_eq!(
        target.pending_formula_calculations.as_ref(),
        &[(0, 1), (0, 3)].into()
    );
    assert_eq!(
        cell(&doc, sheet, 0, 1).unwrap().value,
        CellValue::Number(2.0)
    );
    assert!(doc.undo());
    assert!(!sheet_of(doc.presentation(), sheet).has_pending_calculation());
    assert!(doc.redo());
    assert!(sheet_of(doc.presentation(), sheet).formula_calculation_is_pending(0, 1));

    doc.execute(vec![Command::Sheet(SheetCommand::CalculateRange {
        sheet,
        ranges: vec![b1],
        row_major: false,
    })])
    .unwrap();
    let target = sheet_of(doc.presentation(), sheet);
    assert!(!target.formula_calculation_is_pending(0, 1));
    assert!(target.formula_calculation_is_pending(0, 3));
    assert_eq!(
        cell(&doc, sheet, 0, 1).unwrap().value,
        CellValue::Number(9.0)
    );
    assert_eq!(
        cell(&doc, sheet, 0, 2).unwrap().value,
        CellValue::Number(20.0)
    );

    doc.execute(vec![Command::Sheet(SheetCommand::CalculateNow)])
        .unwrap();
    assert_eq!(
        cell(&doc, sheet, 0, 2).unwrap().value,
        CellValue::Number(90.0)
    );
    assert_eq!(
        cell(&doc, sheet, 0, 3).unwrap().value,
        CellValue::Number(16.0)
    );
    assert!(!sheet_of(doc.presentation(), sheet).has_pending_calculation());
}

#[test]
fn pending_formulas_follow_regular_manual_edits_and_structural_moves() {
    let (mut doc, sheet) = workbook_with_stale_formula_caches();
    doc.execute(vec![Command::Sheet(SheetCommand::SetCalculationMode {
        mode: CalcMode::Manual,
    })])
    .unwrap();
    let change = |column, input| {
        Command::Sheet(SheetCommand::SetCells {
            sheet,
            edits: vec![CellEdit {
                row: 0,
                column,
                input,
            }],
        })
    };
    doc.execute(vec![change(0, CellInput::Value(CellValue::Number(5.0)))])
        .unwrap();
    let target = sheet_of(doc.presentation(), sheet);
    assert_eq!(
        target.pending_formula_calculations.as_ref(),
        &[(0, 1), (0, 2), (0, 3)].into()
    );
    assert_eq!(
        cell(&doc, sheet, 0, 1).unwrap().value,
        CellValue::Number(2.0)
    );

    doc.execute(vec![change(1, CellInput::Clear)]).unwrap();
    assert!(!sheet_of(doc.presentation(), sheet).formula_calculation_is_pending(0, 1));
    assert!(doc.undo());
    assert!(sheet_of(doc.presentation(), sheet).formula_calculation_is_pending(0, 1));

    doc.execute(vec![Command::Sheet(SheetCommand::Insert {
        sheet,
        axis: Axis::Rows,
        at: 0,
        count: 1,
    })])
    .unwrap();
    let target = sheet_of(doc.presentation(), sheet);
    assert!(!target.formula_calculation_is_pending(0, 1));
    assert!(target.formula_calculation_is_pending(1, 1));
    doc.execute(vec![Command::Sheet(SheetCommand::CalculateSheet { sheet })])
        .unwrap();
    assert!(!sheet_of(doc.presentation(), sheet).has_pending_calculation());
    assert_eq!(
        cell(&doc, sheet, 1, 2).unwrap().value,
        CellValue::Number(60.0)
    );
}

#[test]
fn mixed_manual_edits_use_dirty_precedents_without_publishing_their_caches() {
    let (mut doc, sheet) = workbook_with_stale_formula_caches();
    doc.execute(vec![Command::Sheet(SheetCommand::SetCalculationMode {
        mode: CalcMode::Manual,
    })])
    .unwrap();
    doc.execute(vec![Command::Sheet(SheetCommand::SetCells {
        sheet,
        edits: vec![
            CellEdit {
                row: 0,
                column: 0,
                input: CellInput::Value(CellValue::Number(5.0)),
            },
            CellEdit {
                row: 0,
                column: 2,
                input: CellInput::Formula("B1*100".into()),
            },
        ],
    })])
    .unwrap();

    assert_eq!(
        cell(&doc, sheet, 0, 1).unwrap().value,
        CellValue::Number(2.0)
    );
    assert_eq!(
        cell(&doc, sheet, 0, 2).unwrap().value,
        CellValue::Number(600.0)
    );
    assert_eq!(
        cell(&doc, sheet, 0, 3).unwrap().value,
        CellValue::Number(2.0)
    );
    assert_eq!(
        sheet_of(doc.presentation(), sheet)
            .pending_formula_calculations
            .as_ref(),
        &[(0, 1), (0, 3)].into()
    );
    assert!(doc.undo());
    assert_eq!(
        cell(&doc, sheet, 0, 2).unwrap().value,
        CellValue::Number(20.0)
    );
    assert!(!sheet_of(doc.presentation(), sheet).has_pending_calculation());
}

#[test]
fn calculated_inputs_keep_external_values_and_refresh_only_dependents() {
    let (doc, sheet) = workbook_with_stale_formula_caches();
    let mut presentation = doc.presentation().clone();
    let target = sheet_mut(&mut presentation, sheet).unwrap();
    let mut cached = target.cell(0, 1).unwrap().clone();
    cached.value = CellValue::Number(77.0);
    cached.text = "77".into();
    target.put_cell(0, 1, Some(cached));
    let mut doc = Document::new(presentation);
    doc.execute(vec![Command::Sheet(SheetCommand::CalculateDependents {
        inputs: vec![(sheet, 0, 1)], spill_anchors: Vec::new(),
    })])
    .unwrap();
    assert_eq!(cell(&doc, sheet, 0, 1).unwrap().value, CellValue::Number(77.0));
    assert_eq!(cell(&doc, sheet, 0, 2).unwrap().value, CellValue::Number(770.0));
    assert_eq!(cell(&doc, sheet, 0, 3).unwrap().value, CellValue::Number(2.0));
    assert!(doc.undo());
    assert_eq!(cell(&doc, sheet, 0, 2).unwrap().value, CellValue::Number(20.0));
    assert!(doc.redo());
    assert_eq!(cell(&doc, sheet, 0, 2).unwrap().value, CellValue::Number(770.0));
}

#[test]
fn external_passes_follow_precedents_across_native_formulas_and_detect_cycles() {
    let (mut doc, sheet) = workbook_with_stale_formula_caches();
    let set_last = |doc: &mut Document, formula: &str| {
        doc.execute(vec![Command::Sheet(SheetCommand::SetCells {
            sheet,
            edits: vec![CellEdit {
                row: 0,
                column: 3,
                input: CellInput::Formula(formula.into()),
            }],
        })])
        .unwrap();
    };
    set_last(&mut doc, "C1+5");
    let view = ibis_doc_model::sheet_calc::BookView::new(doc.presentation());
    let cells = [(0, 0, 3), (0, 0, 1)];
    assert_eq!(view.external_formula_passes(&cells, true), Some(vec![1, 0]));
    assert_eq!(view.external_formula_passes(&cells, false), Some(vec![0, 0]));
    set_last(&mut doc, "D1+1");
    let view = ibis_doc_model::sheet_calc::BookView::new(doc.presentation());
    assert_eq!(view.external_formula_passes(&cells, true), None);
    let schedule = view.external_formula_schedule(&cells, true).unwrap();
    assert!(schedule[0].1.is_some());
    assert_eq!(schedule[1], (0, None));
}

#[test]
fn rectangular_formula_roots_cover_large_edits_without_enumerating_blank_cells() {
    let (doc, _) = workbook_with_stale_formula_caches();
    let view = ibis_doc_model::sheet_calc::BookView::new(doc.presentation());
    let mut column = ibis_doc_model::CellRange {
        first_row: 0, last_row: 1_048_575, first_column: 0, last_column: 0,
    };
    let roots = view.formula_roots_in_edit(0, column);
    assert!(roots.contains(&(0, 0, 1)));
    assert!(!roots.contains(&(0, 0, 2)));
    assert!(view.dirty_formula_cells(&roots).contains(&(0, 0, 2)));
    column.first_row = 1;
    assert!(!view.formula_roots_in_edit(0, column).contains(&(0, 0, 1)));
    column.first_row = 0;
    assert!(!view.formula_roots_in_edit(1, column).contains(&(0, 0, 1)));
}

#[test]
fn external_spills_reject_malformed_shapes_and_keep_formula_and_undo_state() {
    let (mut doc, sheet) = workbook();
    let cache = |columns, numbers: &[f64]| Command::Sheet(SheetCommand::CacheExternalArray {
        sheet, anchor: (0, 0), columns,
        values: numbers.iter().copied().map(CellValue::Number).collect(),
    });
    assert!(doc.execute(vec![cache(1, &[1.0])]).is_err());
    doc.execute(vec![Command::Sheet(SheetCommand::SetCells {
        sheet, edits: vec![CellEdit { row: 0, column: 0, input: CellInput::Formula("Custom()".into()) }],
    })]).unwrap();
    for malformed in [cache(0, &[1.0]), cache(1, &[]), cache(2, &[1.0, 2.0, 3.0])] {
        assert!(doc.execute(vec![malformed]).is_err());
    }
    doc.execute(vec![cache(2, &[1.0, 2.0, 3.0, 4.0])]).unwrap();
    assert_eq!(cell(&doc, sheet, 0, 0).unwrap().formula.as_deref(), Some("Custom()"));
    assert_eq!(cell(&doc, sheet, 1, 1).unwrap().value, CellValue::Number(4.0));
    doc.execute(vec![cache(1, &[7.0])]).unwrap();
    assert!(cell(&doc, sheet, 1, 1).is_none());
    assert!(doc.undo());
    assert_eq!(cell(&doc, sheet, 1, 1).unwrap().value, CellValue::Number(4.0));
    assert!(doc.redo());
    assert_eq!(cell(&doc, sheet, 0, 0).unwrap().value, CellValue::Number(7.0));
}

#[test]
fn blocked_external_spill_refreshes_only_anchor_dependents() {
    for blocked in [true, false] {
        let (mut doc, sheet) = workbook();
        let mut edits = vec![
            CellEdit { row: 0, column: 0, input: CellInput::Formula("Custom()".into()) },
            CellEdit { row: 0, column: 2, input: CellInput::Formula("B1+1".into()) },
            CellEdit { row: 0, column: 3, input: CellInput::Formula("ISERROR(A1)".into()) },
        ];
        if blocked {
            edits.push(CellEdit { row: 0, column: 1, input: CellInput::Value(CellValue::Number(8.0)) });
        }
        doc.execute(vec![Command::Sheet(SheetCommand::SetCells { sheet, edits })]).unwrap();
        let mut presentation = doc.presentation().clone();
        let target = sheet_mut(&mut presentation, sheet).unwrap();
        for col in [2, 3] {
            let mut cached = target.cell(0, col).unwrap().clone();
            cached.value = CellValue::Number(77.0);
            target.put_cell(0, col, Some(cached));
        }
        let mut doc = Document::new(presentation);
        doc.execute(vec![
            Command::Sheet(SheetCommand::CacheExternalArray {
                sheet, anchor: (0, 0), columns: 2,
                values: vec![CellValue::Number(1.0), CellValue::Number(2.0)],
            }),
            Command::Sheet(SheetCommand::CalculateDependents {
                inputs: Vec::new(), spill_anchors: vec![(sheet, 0, 0)],
            }),
        ]).unwrap();
        assert_eq!(cell(&doc, sheet, 0, 2).unwrap().value, CellValue::Number(if blocked { 77.0 } else { 3.0 }));
        assert_eq!(cell(&doc, sheet, 0, 3).unwrap().value, CellValue::Bool(blocked));
    }
}

#[test]
fn external_batch_rejects_invalid_anchors_before_releasing_children() {
    use ibis_doc_model::sheet_command::ExternalArray;
    let (mut doc, sheet) = workbook();
    let publish = |arrays| Command::Sheet(SheetCommand::CacheExternalArrays(arrays));
    let entry = |anchor, columns| ExternalArray {
        sheet, anchor, columns, values: vec![CellValue::Number(3.0), CellValue::Number(4.0)],
    };
    doc.execute(vec![Command::Sheet(SheetCommand::SetCells {
        sheet, edits: vec![CellEdit { row: 0, column: 0, input: CellInput::Formula("Custom()".into()) }],
    }), publish(vec![entry((0, 0), 2)])]).unwrap();
    let before = doc.undo_len();
    for invalid in [
        vec![],
        vec![entry((0, 0), 1), entry((0, 0), 2)],
        vec![entry((0, 0), 1), entry((0, 1), 2)],
        vec![entry((0, 0), 1), entry((1, 0), 0)],
    ] {
        assert!(doc.execute(vec![publish(invalid)]).is_err());
        assert_eq!(doc.undo_len(), before);
        assert_eq!(cell(&doc, sheet, 0, 1).unwrap().value, CellValue::Number(4.0));
        assert!(cell(&doc, sheet, 1, 0).is_none());
    }
}

#[test]
fn attached_workbook_calculation_keeps_formula_coordinates_and_caches_local() {
    use ibis_doc_model::sheet_calc::BookView;
    use ibis_doc_model::sheet_command::calculate_open_links;
    use std::path::Path;

    let (mut source, source_id) = workbook();
    let (mut dest, dest_id) = workbook();
    let write = |doc: &mut Document, sheet, first: &str, second: &str| {
        doc.execute(vec![Command::Sheet(SheetCommand::SetCells {
            sheet,
            edits: [first, second].into_iter().enumerate().map(|(column, formula)| CellEdit {
                row: 0,
                column: column as u32,
                input: CellInput::Formula(formula.into()),
            }).collect(),
        })]).unwrap();
    };
    write(&mut source, source_id, "6*7", "A1+3");
    write(&mut dest, dest_id, "'[Source.xlsx]Sheet1'!B1+1", "A1*2");
    let path = Path::new("Source.xlsx");
    let mut model = dest.presentation().clone();
    let mut view = BookView::new(&model);
    view.attach_open_workbook("Source.xlsx", path, source.presentation());
    assert_eq!(view.formula_cells(), [(0, 0, 0), (0, 0, 1)]);
    let original = source.presentation().clone();
    calculate_open_links(
        &mut model, &[(0, 0, 0)], &[("Source.xlsx", path, source.presentation())],
    ).unwrap();
    assert_eq!(sheet_of(&model, dest_id).cell(0, 1).unwrap().value, CellValue::Number(92.0));
    assert!(source.presentation() == &original);
    write(&mut source, source_id, "5*7", "A1+3");
    calculate_open_links(
        &mut model, &[(0, 0, 0)], &[("Source.xlsx", path, source.presentation())],
    ).unwrap();
    assert_eq!(sheet_of(&model, dest_id).cell(0, 1).unwrap().value, CellValue::Number(78.0));
}
