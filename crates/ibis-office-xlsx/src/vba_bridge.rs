// SPDX-License-Identifier: AGPL-3.0-only
// Copyright (c) ibis inc.
// Additional terms under AGPL-3.0 section 7(b): see NOTICE.

//! Thin host bridge inside `ibis-office-xlsx` connecting [`BaseEditor`] (`ibis-doc-model` +
//! `ibis-formats` + `shell::vba_trust`) to the on-demand `ibis_vba` dynamic library via
//! [`ibis_vba_abi::IbisVbaHostVtable`] (GitHub issue #252 Phase 2).
//!
//! This module depends **only** on `ibis-vba-abi` (never `ibis-vba` or `ibis-vba-runtime`,
//! enforced by rule test `RT1`). All workbook edits emitted by a macro run are translated into a
//! single `Document::execute(commands)` batch so Undo/Redo is strictly 1 step (`T15`).

use std::collections::HashMap;
use std::ffi::c_void;
use std::path::Path;

use gpui_kit::*;
use ibis_doc_model::sheet_command::Axis;
use ibis_doc_model::{
    Border, BorderLine, CellEdit, CellError, CellInput, CellRange, CellValue, Command, Edge, Presentation, Rgb,
    ShapeId, ShapeKind, Sheet, SheetCommand, SheetState, WorkbookSheet, SheetComment, SheetProtection, Slide, SlideId, StyleChange,
};
use ibis_vba_abi::{
    HOST_OP_APPLY_BATCH, HOST_OP_GET_WORKBOOK_SNAPSHOT, HOST_OP_MEASURE_TEXT, HOST_OP_REQUEST_EXTERNAL_ADODB,
    IBIS_VBA_ERR_HOST, IBIS_VBA_OK, IbisVbaBuf, IbisVbaHostVtable,
};
use serde_json::{Value as Json, json};

use crate::ext::*;
use crate::shell::editor::BaseEditor;
use crate::vba_loader::{self, VbaCallError, VbaLoadError, VbaRuntime};

/// Outcome of running a workbook macro inside `BaseEditor`.
#[derive(Clone, Debug)]
pub struct VbaMacroRunOutcome {
    pub value_text: String,
    pub immediate_output: Vec<String>,
    pub mutations_applied: usize,
    pub auto_macros_run: Vec<String>,
    pub external_adodb_blocked: Option<String>,
}

/// Combined error returned when enabling or running a workbook macro.
#[derive(Clone, Debug)]
pub enum VbaRunError {
    Load(VbaLoadError),
    Call(VbaCallError),
    Apply(String),
    NoVbaProject,
    /// The workbook's macros are disabled (`macros_are_disabled`).
    Disabled,
}

impl std::fmt::Display for VbaRunError {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        match self {
            Self::Load(e) => write!(f, "{e}"),
            Self::Call(e) => write!(f, "{e}"),
            Self::Apply(msg) => write!(f, "{msg}"),
            Self::NoVbaProject => write!(f, "workbook has no embedded VBA project"),
            Self::Disabled => write!(f, "{}", disabled_message()),
        }
    }
}

fn editor_path(editor: &BaseEditor) -> Option<&Path> {
    #[cfg(not(target_family = "wasm"))]
    {
        editor.path.as_deref()
    }
    #[cfg(target_family = "wasm")]
    {
        let _ = editor;
        None
    }
}

/// The sheet a slide shows: its place among the workbook's sheets, and its name. A hidden sheet and a chart sheet have a place and no slide, so a slide's
/// number is not its sheet's (#252: a macro wrote to the sheet beside the one it named).
pub(crate) fn sheet_of_slide(pres: &Presentation, slide: SlideId) -> Option<(usize, &str)> {
    pres.workbook.as_deref()?.sheets.iter().enumerate().find(|(_, s)| s.slide == Some(slide)).map(|(place, s)| (place, s.name.as_str()))
}

/// `sheet_of_slide`; for a slide the workbook has no sheet for, its own number `idx` and the name of that.
fn sheet_place_and_name(pres: &Presentation, idx: usize, slide: SlideId) -> (usize, String) {
    sheet_of_slide(pres, slide).map_or_else(|| (idx, format!("Sheet{}", idx + 1)), |(place, name)| (place, name.to_owned()))
}

/// The code names of the sheets (`Sheet1.Range(...)` in a macro), in the workbook's order.
enum CodeNames {
    /// A workbook with no file: `Sheet` and the place, as Excel names a new workbook's.
    ByPlace,
    /// As the file has them; empty for a sheet that has none.
    Of(Vec<String>),
    /// The sheets are not as the file has them any more, or could not be read; those the file has.
    Unknown(Vec<String>),
}

fn code_names(editor: &BaseEditor) -> CodeNames {
    let Some(wb) = editor.presentation().workbook.as_deref() else { return CodeNames::ByPlace };
    let Some(source) = editor.source.as_deref().filter(|s| !s.preserves_blank_baseline()) else { return CodeNames::ByPlace };
    let Ok(file) = code_names_of_file(source) else { return CodeNames::Unknown(Vec::new()) };
    if editor_path(editor).is_none() && file.iter().all(|(_, code)| code.is_empty()) {
        return CodeNames::ByPlace;
    }
    match follow_code_names(&file, &wb.structure, &wb.sheets) {
        Some(codes) => CodeNames::Of(codes),
        None => CodeNames::Unknown(file.into_iter().map(|(_, code)| code).collect()),
    }
}

/// Replay the same structural edits used by the writer. A deleted sheet's code
/// name must never pass to a new sheet with the old tab name or position.
fn follow_code_names(
    file: &[(String, String)],
    edits: &[ibis_doc_model::sheet_ops::StructureEdit],
    sheets: &[WorkbookSheet],
) -> Option<Vec<String>> {
    use ibis_doc_model::sheet_ops::StructureEdit as Edit;
    let mut order = file.to_vec();
    for edit in edits {
        match *edit {
            Edit::AddSheet { sheet, ref name, .. } if sheet <= order.len() => order.insert(sheet, (name.clone(), String::new())),
            Edit::DeleteSheet { sheet } if sheet < order.len() => { order.remove(sheet); }
            Edit::MoveSheet { sheet, to } if sheet < order.len() && to < order.len() => {
                let entry = order.remove(sheet);
                order.insert(to, entry);
            }
            Edit::RenameSheet { sheet, ref name } => order.get_mut(sheet)?.0.clone_from(name),
            Edit::Insert { .. } | Edit::Delete { .. } | Edit::HideSheet { .. } => {}
            _ => return None,
        }
    }
    if !order.iter().map(|(name, _)| name).eq(sheets.iter().map(|s| &s.name)) {
        return None;
    }
    let mut seen = std::collections::HashSet::new();
    if order.iter().any(|(_, code)| !code.is_empty() && !seen.insert(code.to_ascii_lowercase())) {
        return None;
    }
    Some(order.into_iter().map(|(_, code)| code).collect())
}

/// The name and the `codeName` of each sheet of the file as it was read (`source` saved with no change is the file itself).
fn code_names_of_file(source: &ibis_formats::Source) -> Result<Vec<(String, String)>, ibis_formats::ibis_ooxml::Error> {
    use ibis_formats::ibis_ooxml::{Error, package::Package, xml};
    let bytes = source.save(source.baseline(), Default::default()).map_err(|e| Error::new(e.to_string()))?;
    let package = Package::open(bytes)?;
    let none = || Error::new("the workbook's sheets are not found");
    let book = package.relationships("")?.iter().find(|r| r.kind.ends_with("/officeDocument")).and_then(|r| r.target_part("")).ok_or_else(none)?;
    let relationships = package.relationships(&book)?;
    let doc = package.xml(&book)?;
    let sheets = doc.root_element().and_then(|root| doc.child(root, "sheets")).ok_or_else(none)?;
    let sheet = |node| {
        let id = doc.attributes(node).iter().find(|a| a.name.ends_with(":id")).map(|a| a.value.as_str()).ok_or_else(none)?;
        let part = relationships.iter().find(|r| r.id == id).and_then(|r| r.target_part(&book)).ok_or_else(none)?;
        let bytes = package.read(&part)?;
        let code = xml::start_tag_attr(&xml::decode_lossy(&bytes), "sheetPr", "codeName").unwrap_or_default().to_owned();
        Ok((doc.attr(node, "name").unwrap_or_default().to_owned(), code))
    };
    doc.children_named(sheets, "sheet").map(sheet).collect()
}

/// The stored cells of the sheets a batch of a macro's edits is for, as far as the batch has come: what a `ClearCells` in it clears.
#[derive(Default)]
struct StoredCells(HashMap<SlideId, Vec<(u32, u32)>>);

impl StoredCells {
    fn of(pres: &Presentation) -> Self {
        let cells = |slide: &Slide| {
            slide.shapes.iter().find_map(|sh| match &sh.kind {
                ShapeKind::Sheet(sheet) => Some(sheet.cells.iter().map(|c| (c.row, c.column)).collect()),
                _ => None,
            })
        };
        Self(pres.slides.iter().filter_map(|slide| Some((slide.id, cells(slide)?))).collect())
    }

    fn add(&mut self, sheet: SlideId, row: u32, column: u32) {
        self.0.entry(sheet).or_default().push((row, column));
    }

    /// Rows or columns put in (`insert`) or taken out at `at`: the cells after them move.
    fn shift(&mut self, sheet: SlideId, axis: Axis, insert: bool, at: u32, count: u32) {
        let Some(cells) = self.0.get_mut(&sheet) else { return };
        cells.retain_mut(|(row, column)| {
            let place = if matches!(axis, Axis::Rows) { row } else { column };
            if *place < at {
                return true;
            }
            if insert {
                *place = place.saturating_add(count);
                return true;
            }
            let kept = *place - at >= count;
            if kept {
                *place -= count;
            }
            kept
        });
    }

    /// The cells within `range`, each once and in order; they are no longer among the stored ones.
    fn take(&mut self, sheet: SlideId, range: &CellRange) -> Vec<(u32, u32)> {
        let Some(cells) = self.0.get_mut(&sheet) else { return Vec::new() };
        let mut taken = Vec::new();
        cells.retain(|&(row, column)| {
            let inside = (range.first_row..=range.last_row).contains(&row) && (range.first_column..=range.last_column).contains(&column);
            if inside {
                taken.push((row, column));
            }
            !inside
        });
        taken.sort_unstable();
        taken.dedup();
        taken
    }
}

/// Build the JSON `WorkbookSnapshot` consumed by `ibis-vba-runtime` from `BaseEditor`.
pub fn snapshot_from_editor(editor: &BaseEditor) -> Json {
    let pres = editor.presentation();
    let active_sheet_idx = sheet_of_slide(pres, editor.current_slide)
        .map(|(place, _)| place)
        .or_else(|| pres.slides.iter().position(|s| s.id == editor.current_slide))
        .unwrap_or(0);

    let (sel_r1, sel_c1, sel_r2, sel_c2) = editor
        .sheet_state()
        .map(|st| {
            let (ac, ar) = st
                .cells
                .get(&editor.current_slide)
                .copied()
                .unwrap_or((0, 0));
            let (ec, er) = st
                .cell_ends
                .get(&editor.current_slide)
                .copied()
                .unwrap_or((ac, ar));
            (ar.min(er), ac.min(ec), ar.max(er), ac.max(ec))
        })
        .unwrap_or((0, 0, 0, 0));

    let wb_name = editor_path(editor)
        .and_then(Path::file_name)
        .map(|s| s.to_string_lossy().into_owned())
        .unwrap_or_else(|| "Book1.xlsx".to_owned());

    let wb_path = editor_path(editor).map(|p| p.to_string_lossy().into_owned());

    let shown = |slide: SlideId| {
        pres.slides.iter().find(|s| s.id == slide)?.shapes.iter().find_map(|sh| match &sh.kind {
            ShapeKind::Sheet(sheet) => Some(sheet.as_ref()),
            _ => None,
        })
    };
    let codes = code_names(editor);
    let code = |place: usize| match &codes {
        CodeNames::ByPlace => format!("Sheet{}", place + 1),
        CodeNames::Of(names) => names[place].clone(),
        CodeNames::Unknown(_) => String::new(),
    };
    // Every sheet in the workbook's order, the hidden ones too, so that a number is the same sheet as in Excel (#252).
    let sheets_json: Vec<Json> = match pres.workbook.as_deref() {
        Some(wb) => {
            let one = |(place, s): (usize, &WorkbookSheet)| {
                let visible = match s.state {
                    SheetState::Visible => -1,
                    SheetState::Hidden => 0,
                    SheetState::VeryHidden => 2,
                };
                let mut json = match s.slide.and_then(shown).or(s.hidden.as_deref()) {
                    Some(sheet) => snapshot_sheet(&s.name, sheet),
                    None => json!({ "name": s.name, "unread": true }),
                };
                if let Some(slide) = s.slide.and_then(|id| pres.slide(id)) {
                    let charts:Vec<_>=slide.shapes.iter().filter_map(|sh|match &sh.kind {
                        ShapeKind::Chart(c)=>Some((sh,c)), _=>None
                    }).enumerate().map(|(i,(sh,c))|json!({
                        "name":slide.shape_names.get(&sh.id).cloned().unwrap_or_else(||format!("Chart {}",i+1)),
                        "chart_type":chart_number(c),
                        "title":c.title.as_ref().map(|t| &t.text)
                    })).collect();
                    json["charts"] = Json::Array(charts);
                }
                json["code_name"] = code(place).into();
                json["visible"] = visible.into();
                json["other"] = s.other.into();
                json
            };
            wb.sheets.iter().enumerate().map(one).collect()
        }
        None => {
            let one = |(idx, slide): (usize, &Slide)| {
                let name = format!("Sheet{}", idx + 1);
                let mut json = shown(slide.id).map_or_else(|| json!({ "name": name }), |sheet| snapshot_sheet(&name, sheet));
                json["code_name"] = name.into();
                json
            };
            pres.slides.iter().enumerate().map(one).collect()
        }
    };

    let defined_names: Vec<Json> = pres
        .workbook
        .as_deref()
        .map(|wb| {
            wb.names
                .iter()
                .map(|dn| {
                    let scope_sheet = dn.sheet.and_then(|si| {
                        wb.sheets.get(si).map(|s| s.name.clone())
                    });
                    // A defined name's formula is the workbook's, not a cell's: 数式を表示しない does not hide it (Excel's 名前の管理 shows it on a protected sheet).
                    let refers_to = dn.formula.trim_start_matches('=');
                    json!({
                        "name": dn.name,
                        "refers_to": format!("={refers_to}"),
                        "scope_sheet": scope_sheet,
                    })
                })
                .collect()
        })
        .unwrap_or_default();

    json!({
        "name": wb_name,
        "path": wb_path,
        "read_only": editor.read_only,
        "active_sheet": active_sheet_idx,
        "selection": [sel_r1, sel_c1, sel_r2, sel_c2],
        "sheets": sheets_json,
        "queries": pres.workbook.as_ref().map(|w| w.queries.iter().map(|q| (&q.name,ibis_doc_model::query::query_to_m(q))).collect::<Vec<_>>()).unwrap_or_default(),
        "external_names": pres.workbook.as_ref().map(|w| w.external_books.iter().map(|b| &b.name).collect::<Vec<_>>()).unwrap_or_default(),
        "applied_by_editor": true,
        "code_names_unknown": matches!(codes, CodeNames::Unknown(_)),
        "file_code_names": match &codes {
            CodeNames::Of(names) | CodeNames::Unknown(names) => names.iter().filter(|n| !n.is_empty()).collect::<Vec<_>>(),
            CodeNames::ByPlace => Vec::new(),
        },
        "defined_names": defined_names,
        // The font of a cell that names none (#252 `Range.Text` measures in it).
        "standard_font": pres.workbook.as_deref().and_then(|wb| wb.default_style.as_ref()).and_then(|st| st.font.clone()),
        "standard_font_size": pres.workbook.as_deref().and_then(|wb| wb.default_style.as_ref()).map(|st| f64::from(st.font_size) / 100.0),
        // The font of a new workbook in the UI's language (Excel's Application.StandardFont): a book a macro opens from a text file is in it.
        "application_standard_font": ibis_formats::LocaleDefaults::for_locale(crate::shell::i18n::language().code()).xlsx_font,
        "application_standard_font_size": f64::from(ibis_formats::LocaleDefaults::for_locale(crate::shell::i18n::language().code()).xlsx_size_pt),
    })
}

// Keep the two axes independent. Sending a Cartesian product of all
// labels with every cell would inflate large VBA snapshots.
fn cube_coordinates(p: &ibis_doc_model::PivotTable) -> Option<Json> {
    p.cube_fields.as_ref()?;
    let axis = |indexes: &[i32], lines: &[ibis_doc_model::pivot::PivotLine]| {
        let levels = indexes.iter().filter(|&&index| index >= 0).map(|&index| {
            let field = p.fields.get(index as usize)?;
            let items = field.items.iter().map(|item| {
                let value = field.shared.get(item.x? as usize)?;
                match value {
                    CellValue::Text(s) => Some(s.clone()),
                    CellValue::Number(n) => Some(n.to_string()),
                    CellValue::Bool(b) => Some(b.to_string()),
                    _ => None,
                }
            }).collect::<Vec<_>>();
            Some(json!({"name":field.name,"items":items}))
        }).collect::<Option<Vec<_>>>()?;
        let lines = lines.iter().map(|l| (&l.kind,l.repeat,&l.items,l.data)).collect::<Vec<_>>();
        Some(json!({"levels":levels,"lines":lines}))
    };
    let measures = p.data_fields.iter().map(|d| p.fields.get(d.field as usize).map(|f| &f.name)).collect::<Option<Vec<_>>>()?;
    Some(json!({
        "measures":measures,"on_rows":p.data_on_rows,
        "rows":axis(&p.row_fields,&p.row_items)?,"cols":axis(&p.col_fields,&p.col_items)?,
        "row_offset":p.first_data_row,"col_offset":p.first_data_col,
    }))
}

fn snapshot_sheet(name: &str, sheet: &Sheet) -> Json {
    let mut comments_by_pos: HashMap<(u32, u32), String> = HashMap::new();
    for c in &sheet.comments {
        comments_by_pos.insert((c.row, c.column), c.text.clone());
    }
    let mut threaded_by_pos: HashMap<(u32, u32), String> = HashMap::new();
    for tc in &sheet.threads {
        let text = tc
            .posts
            .first()
            .map(|m| m.text.clone())
            .unwrap_or_default();
        threaded_by_pos.insert((tc.row, tc.column), text);
    }

    // The cells an array formula's result fills beside its own (a blocked one, `#SPILL!`, fills none).
    let mut spilled: std::collections::HashSet<(u32, u32)> = std::collections::HashSet::new();
    for (&(row, column), area) in &sheet.spills {
        if sheet.cell(row, column).is_some_and(|c| c.value == CellValue::Error(CellError::Spill)) {
            continue;
        }
        for r in area.first_row..=area.last_row {
            spilled.extend((area.first_column..=area.last_column).map(|c| (r, c)).filter(|at| *at != (row, column)));
        }
    }
    // limit-ok: bounded by already-open sheet's stored cell count
    let mut cells_json = Vec::with_capacity(sheet.cells.len());
    for cell in sheet.cells.iter() {
        let style = sheet.styles.get(cell.style as usize);
        let value_json = cell_value_to_json(&cell.value);
        // A hidden formula (数式を表示しない on a protected sheet) does not go to the macro: it reads the value only (#275, `Sheet::visible_formula`).
        let legacy = sheet.legacy_array_regions.values().find(|a| {
            (a.first_row..=a.last_row).contains(&cell.row)
                && (a.first_column..=a.last_column).contains(&cell.column)
        });
        let source = legacy
            .and_then(|a| sheet.cell(a.first_row, a.first_column))
            .unwrap_or(cell);
        let formula = sheet
            .visible_formula(source)
            .map(|f| format!("={}", f.trim_start_matches('=')));
        let locked = style.map_or(true, |st| !st.unlocked);
        let font_color = style.map(|st| rgb_to_u32(st.color));
        let fill_color = style.and_then(|st| st.fill).map(rgb_to_u32);
        let font_size = style.map(|st| st.font_size as f64 / 100.0);
        let number_format = style
            .map(|st| st.number_format.clone())
            .filter(|s| !s.is_empty());

        cells_json.push(json!({
            "row": cell.row,
            "col": cell.column,
            "value": value_json,
            "formula": formula,
            "array_formula": legacy.is_some(),
            "array_bounds": legacy.map(|a|[a.first_row,a.first_column,a.last_row,a.last_column]),
            // A formula the macro is not shown, or a cell another's array fills: no constant to sort or replace.
            "formula_hidden": formula.is_none() && (cell.formula.is_some() || spilled.contains(&(cell.row, cell.column))),
            "number_format": number_format,
            "bold": style.map(|st| st.bold),
            "italic": style.map(|st| st.italic),
            "font_name": style.and_then(|st| st.font.clone()),
            "font_size": font_size,
            "font_color": font_color,
            "fill_color": fill_color,
            "locked": locked,
            "comment": comments_by_pos.get(&(cell.row, cell.column)),
            "threaded_comment": threaded_by_pos.get(&(cell.row, cell.column)),
        }));
    }

    let merged: Vec<[u32; 4]> = sheet
        .merges
        .iter()
        .map(|m| [m.first_row, m.first_column, m.last_row, m.last_column])
        .collect();

    let hidden_rows: Vec<u32> = sheet
        .rows
        .iter()
        .enumerate()
        .filter_map(|(r, h)| (*h == 0).then_some(r as u32))
        .collect();
    let hidden_cols: Vec<u32> = sheet
        .columns
        .iter()
        .enumerate()
        .filter_map(|(c, w)| (*w == 0).then_some(c as u32))
        .collect();

    let tables: Vec<Json> = sheet
        .tables
        .iter()
        .map(|t| {
            json!({
                "name": t.name,
                "r1": t.range.first_row,
                "c1": t.range.first_column,
                "r2": t.range.last_row,
                "c2": t.range.last_column,
                "has_headers": t.header_rows > 0,
                "show_totals": t.totals_rows > 0,
                "filtered_rows": sheet.filtered_rows.range(t.range.first_row..=t.range.last_row).copied().collect::<Vec<_>>(),
                "filtered_columns": t.filter.iter().flat_map(|f| f.columns.iter().map(|(c, _)| *c)).collect::<Vec<_>>(),
            })
        })
        .collect();

    let auto_filter = sheet.auto_filter.as_ref().map(|af| {
        [
            af.range.first_row,
            af.range.first_column,
            af.range.last_row,
            af.range.last_column,
        ]
    });

    json!({
        "name": name,
        "protected": sheet.protection.is_some(),
        "cells": cells_json,
        "merged": merged,
        "tables": tables,
        "pivots": sheet.pivots.iter().map(|p| {
            use ibis_doc_model::PivotAxis;
            let cube = p.cube_fields.as_ref().map(|fields| fields.iter().map(|f| json!({
                "name":f.name, "caption":f.caption, "kind": if f.measure {2} else if f.set {3} else {1},
                "orientation":match f.axis {None=>0,Some(PivotAxis::Row)=>1,Some(PivotAxis::Column)=>2,Some(PivotAxis::Page)=>3,Some(PivotAxis::Values)=>4},
            })).collect::<Vec<_>>());
            json!({"name":p.name,"r1":p.location.first_row,"c1":p.location.first_column,"r2":p.location.last_row,"c2":p.location.last_column,"cube_fields":cube,"cube_data":cube_coordinates(p),
                "layout":{
                    "rows":!p.row_fields.is_empty(), "cols":!p.col_fields.is_empty(),
                    "data_row":p.first_data_row, "data_col":p.first_data_col,
                    "pages":p.page_fields.len(), "values_column":p.col_fields.iter().position(|&f| f == -2),
                    "values_row":p.row_fields.iter().position(|&f| f == -2),
                    "measures":p.data_fields.len()
                }})
        }).collect::<Vec<_>>(),
        "auto_filter": auto_filter,
        "hidden_rows": hidden_rows,
        "hidden_cols": hidden_cols,
        // The columns' widths in points (#252 `Range.Text`).
        "column_widths_pt": sheet.columns.iter().map(|w| *w as f64 / 12_700.0).collect::<Vec<f64>>(),
        "default_column_width_pt": (sheet.default_column > 0).then(|| sheet.default_column as f64 / 12_700.0),
    })
}

fn cell_value_to_json(v: &CellValue) -> Json {
    match v {
        CellValue::Empty => json!({ "k": "Empty" }),
        CellValue::Number(n) => json!({ "k": "Number", "v": n }),
        CellValue::Text(s) => json!({ "k": "Text", "v": s }),
        CellValue::Bool(b) => json!({ "k": "Bool", "v": b }),
        CellValue::Error(e) => json!({ "k": "Error", "v": cell_error_str(*e) }),
    }
}

fn json_to_cell_value(v: &Json) -> CellValue {
    match v.get("k").and_then(Json::as_str).unwrap_or("Empty") {
        "Number" => CellValue::Number(v.get("v").and_then(Json::as_f64).unwrap_or(0.0)),
        "Text" => CellValue::Text(v.get("v").and_then(Json::as_str).unwrap_or("").to_owned()),
        "Bool" => CellValue::Bool(v.get("v").and_then(Json::as_bool).unwrap_or(false)),
        "Error" => CellValue::Error(parse_cell_error(v.get("v").and_then(Json::as_str).unwrap_or("#VALUE!"))),
        _ => CellValue::Empty,
    }
}

fn cell_error_str(e: CellError) -> &'static str {
    match e {
        CellError::Null => "#NULL!",
        CellError::Div0 => "#DIV/0!",
        CellError::Value => "#VALUE!",
        CellError::Ref => "#REF!",
        CellError::Name => "#NAME?",
        CellError::Num => "#NUM!",
        CellError::NA => "#N/A",
        CellError::Spill => "#SPILL!",
        CellError::Calc => "#CALC!",
        _ => "#VALUE!",
    }
}

fn parse_cell_error(s: &str) -> CellError {
    match s {
        "#NULL!" => CellError::Null,
        "#DIV/0!" => CellError::Div0,
        "#VALUE!" => CellError::Value,
        "#REF!" => CellError::Ref,
        "#NAME?" => CellError::Name,
        "#NUM!" => CellError::Num,
        "#N/A" => CellError::NA,
        "#SPILL!" => CellError::Spill,
        "#CALC!" => CellError::Calc,
        _ => CellError::Value,
    }
}

fn rgb_to_u32(rgb: Rgb) -> u32 {
    ((rgb.r() as u32) << 16) | ((rgb.g() as u32) << 8) | (rgb.b() as u32)
}

fn u32_to_rgb(v: u32) -> Rgb {
    Rgb::from_rgb(((v >> 16) & 0xFF) as u8, ((v >> 8) & 0xFF) as u8, (v & 0xFF) as u8)
}

/// The scope of the name a mutation sets or deletes: the place of its sheet, `Some(None)` for the workbook. `None`: a sheet the macro has deleted, whose
/// names went with it (the workbook's name of the same name is another one).
fn name_scope(item: &Json, sheets: &[String]) -> Option<Option<usize>> {
    match item.get("scope_sheet").and_then(Json::as_str) {
        Some(sheet) => sheets.iter().position(|s| s.eq_ignore_ascii_case(sheet)).map(Some),
        None => Some(None),
    }
}

fn new_kind(id: i64) -> Result<ibis_formats::NewChartKind, String> {
    use ibis_formats::NewChartKind as Kind;
    Ok(match id {
        65 => Kind::Line,
        66 => Kind::StackedLine,
        67 => Kind::PercentStackedLine,
        69 => Kind::Pie,
        70 => Kind::Pie3D,
        73 => Kind::ScatterSmooth,
        75 => Kind::ScatterLines,
        80 => Kind::Doughnut,
        81 => Kind::Radar,
        87 => Kind::Bubble,
        92..=112 => return new_kind([54, 55, 56, 60, 61, 62, -4100][(id - 92) as usize % 7]),
        51 => Kind::ClusteredColumn,
        52 => Kind::StackedColumn,
        53 => Kind::PercentStackedColumn,
        54 => Kind::ClusteredColumn3D,
        55 => Kind::StackedColumn3D,
        56 => Kind::PercentStackedColumn3D,
        -4100 => Kind::Column3D,
        57 => Kind::ClusteredBar,
        58 => Kind::StackedBar,
        59 => Kind::PercentStackedBar,
        60 => Kind::ClusteredBar3D,
        61 => Kind::StackedBar3D,
        62 => Kind::PercentStackedBar3D,
        4 => Kind::Line,
        63 => Kind::StackedLine,
        64 => Kind::PercentStackedLine,
        -4101 => Kind::Line3D,
        1 => Kind::Area,
        76 => Kind::StackedArea,
        77 => Kind::PercentStackedArea,
        -4098 => Kind::Area3D,
        78 => Kind::StackedArea3D,
        79 => Kind::PercentStackedArea3D,
        5 => Kind::Pie,
        -4102 => Kind::Pie3D,
        -4120 => Kind::Doughnut,
        -4169 => Kind::Scatter,
        72 => Kind::ScatterSmooth,
        74 => Kind::ScatterLines,
        15 => Kind::Bubble,
        -4151 => Kind::Radar,
        82 => Kind::RadarFilled,
        68 => Kind::PieOfPie,
        71 => Kind::BarOfPie,
        88 => Kind::StockHLC,
        89 => Kind::StockOHLC,
        90 => Kind::StockVHLC,
        91 => Kind::StockVOHLC,
        83 => Kind::Surface3D,
        84 => Kind::Surface3DWireframe,
        85 => Kind::Contour,
        86 => Kind::ContourWireframe,
        113 => Kind::ComboColumnLine,
        114 => Kind::ComboColumnLineSecondaryAxis,
        115 => Kind::ComboAreaColumn,
        119 => Kind::Waterfall,
        118 => Kind::Histogram,
        122 => Kind::Pareto,
        123 => Kind::Funnel,
        121 => Kind::BoxWhisker,
        117 | 140 => Kind::Treemap,
        120 => Kind::Sunburst,
        _ => return Err("Unsupported chart type".into()),
    })
}

fn chart_number(chart: &ibis_doc_model::Chart) -> i32 {
    use ibis_doc_model::{ChartType, Grouping, RadarStyle, OfPieKind};
    match chart.ex.as_ref() {
        Some(ibis_doc_model::ChartEx::RegionMap(_)) => return 140,
        Some(ibis_doc_model::ChartEx::Treemap { .. }) => return 117,
        Some(ibis_doc_model::ChartEx::Sunburst(_)) => return 120,
        Some(ibis_doc_model::ChartEx::Box { .. }) => return 121,
        _ => (),
    }
    let Some(g) = chart.groups.first() else { return 0 };
    let d = g.three_d.is_some();
    let offset = match g.grouping {
        Grouping::Standard => 0,
        Grouping::Stacked => 1,
        Grouping::PercentStacked => 2,
    };
    match g.kind {
        ChartType::Bar { horizontal, .. } => 51 + 6 * i32::from(horizontal) + 3 * i32::from(d) + offset,
        ChartType::Line if d => -4101,
        ChartType::Line => [4,63,64][offset as usize],
        ChartType::Area if d => [-4098,78,79][offset as usize],
        ChartType::Area => [1,76,77][offset as usize],
        ChartType::Pie { .. } => if d { -4102 } else { 5 },
        ChartType::Doughnut { .. } => -4120,
        ChartType::Scatter { smooth } => if smooth { 72 } else { -4169 },
        ChartType::Bubble { .. } => 15,
        ChartType::Radar { style } => if style == Some(RadarStyle::Filled) { 82 } else { -4151 },
        ChartType::OfPie { kind } => if kind == Some(OfPieKind::Bar) { 71 } else { 68 },
        ChartType::Surface { is_3d, wireframe } => 83 + 2 * i32::from(!is_3d) + i32::from(wireframe),
        ChartType::Stock { up_down_bars, .. } => 88 + i32::from(up_down_bars),
    }
}

/// Translate the JSON mutation array returned by `ibis_vba.dll` into ONE `Vec<Command>` and apply
/// it atomically via `editor.document.execute(commands)` (guaranteeing exact 1-step Undo, T15).
pub fn apply_mutations_atomic(
    editor: &mut BaseEditor,
    mutations_json: &[u8],
    cx: &mut Context<BaseEditor>,
) -> Result<usize, String> {
    let items: Vec<Json> = serde_json::from_slice(mutations_json)
        .map_err(|e| format!("invalid host mutation batch JSON: {e}"))?;
    if items.is_empty() {
        return Ok(0);
    }

    let PreparedBatch {
        commands,
        active,
        chart_data,
        applied,
    } = prepare_batch(editor.presentation(), editor.source.as_deref(), editor_path(editor), items)?;
    if active.is_some() && editor.cell_edit().is_some() {
        return Err("Finish editing the current cell before activating a worksheet".to_owned());
    }
    if !commands.is_empty() {
        editor
            .document
            .execute(commands)
            .map_err(|e| format!("failed to execute VBA workbook transaction: {e}"))?;
    }
    if let Some(source) = editor.source.as_deref() {
        for (shape, data) in chart_data {
            if let Some(ShapeKind::Chart(chart)) = editor
                .presentation()
                .slides
                .iter()
                .flat_map(|s| &s.shapes)
                .find(|s| s.id == shape)
                .map(|s| &s.kind)
            {
                source.set_chart_data(shape, (**chart).clone(), data);
            }
        }
    }
    // View changes do not create an Undo entry. Never switch on a failed macro.
    if let Some((id, selection)) = active {
        editor.set_current_slide(id);
        editor.set_selection(Vec::new());
        if let Some(index) = editor.presentation().slide_index(id) {
            editor.list_scroll.scroll_to_item(index);
        }
        if let Some((r1, c1, r2, c2)) = selection {
            editor.set_cell(c1, r1);
            if (r1, c1) != (r2, c2) {
                editor.wb_mut().cell_ends.insert(id, (c2, r2));
            }
            editor.scroll_cell_into_view();
        }
    }
    cx.notify();
    Ok(applied)
}

struct PreparedBatch {
    commands: Vec<Command>,
    active: Option<(SlideId, Option<(u32, u32, u32, u32)>)>,
    chart_data: HashMap<ShapeId, ibis_formats::ChartData>,
    applied: usize,
}

#[cfg(any(target_os = "macos", windows, target_os = "linux"))]
#[path = "vba_web_query.rs"]
mod web_query;

// Workbook text cannot grant itself file access. Only inspect paths after matching
// both operator-selected strings (including on Windows, where stat can contact a share).
fn query_file_allowed(book: Option<&Path>, file: &str, extension: &str) -> bool {
    let (Some(book), Some(grant), Some(files)) = (book, std::env::var_os("IBIS_VBA_QUERY_BOOK"), std::env::var_os("IBIS_VBA_QUERY_FILES")) else {
        return false;
    };
    let path = Path::new(file);
    let canonical = |p: &Path| {
        p.is_absolute() && p.canonicalize().is_ok_and(|resolved| {
            #[cfg(windows)]
            let resolved = std::path::PathBuf::from(resolved.to_string_lossy().trim_start_matches(r"\\?\"));
            resolved == p
        })
    };
    book.as_os_str() == grant && std::env::split_paths(&files).any(|f| f.as_os_str() == path.as_os_str())
        && path.extension().is_some_and(|e| e.eq_ignore_ascii_case(extension))
        && canonical(book) && canonical(path) && book.is_file()
        && path.metadata().is_ok_and(|m| m.is_file() && m.len() <= 16 * 1024 * 1024)
}

/// Sources chosen in the query editor persist a display name only. Never
/// choose between duplicate basenames or infer an input from the current directory.
#[cfg(any(target_os = "macos", target_os = "windows", target_os = "linux"))]
fn selected_input(book: Option<&Path>, name: &str, extensions: &[&str]) -> Option<std::path::PathBuf> {
    let files = std::env::var_os("IBIS_VBA_QUERY_FILES")?;
    let mut matches = std::env::split_paths(&files)
        .filter(|p| p.file_name().and_then(|n| n.to_str()) == Some(name));
    let path = matches.next()?;
    let text = path.to_str()?;
    if matches.next().is_some() || !extensions.iter().any(|ext| query_file_allowed(book, text, ext)) {
        return None;
    }
    Some(path)
}

#[cfg(any(target_os = "macos", target_os = "windows", target_os = "linux"))]
fn selected_files(book: Option<&Path>, source: &ibis_doc_model::query::Source) -> Option<Vec<std::path::PathBuf>> {
    use ibis_doc_model::query::Source;
    let one = match source {
        Source::JsonArray { name, .. } => selected_input(book, name, &["json"]),
        Source::JsonLines { name } => selected_input(book, name, &["jsonl", "ndjson"]),
        Source::ArrowIpc { name } => selected_input(book, name, &["arrow", "ipc", "feather"]),
        Source::Avro { name } => selected_input(book, name, &["avro"]),
        Source::Sqlite { name, .. } => selected_input(book, name, &["sqlite", "sqlite3", "db"]),
        Source::Delimited { name, .. } => selected_input(book, name, &["csv", "tsv", "txt"]),
        Source::Parquet { names, .. } if (1..=16).contains(&names.len()) => {
            return names.iter().map(|n| selected_input(book, n, &["parquet"])).collect();
        }
        _ => None,
    };
    one.map(|p| vec![p])
}

#[cfg(any(target_os = "macos", target_os = "windows", target_os = "linux"))]
fn read_selected_files(source: &ibis_doc_model::query::Source, files: &[std::path::PathBuf]) -> Result<ibis_doc_model::query::QTable, String> {
    use ibis_doc_model::query::{self, Source};
    let path = files.first().ok_or("Missing approved input")?;
    match source {
        Source::JsonArray { key, .. } => query::read_json_array(path, key.as_deref()),
        Source::JsonLines { .. } => query::read_json_lines(path),
        Source::ArrowIpc { .. } => query::read_arrow_ipc(path),
        Source::Avro { .. } => query::read_avro(path),
        Source::Sqlite { table, .. } => query::read_sqlite_table(path, table),
        Source::Delimited { encoding, delimiter, start_row, headers, .. } =>
            crate::import_delimited::read_delimited_query(path, encoding, *delimiter, *start_row, *headers),
        Source::Parquet { columns, .. } => query::read_parquet_files(files, columns),
        _ => Err("Unsupported file source".into()),
    }
}

fn prepare_batch(
    pres: &Presentation,
    source: Option<&ibis_formats::Source>,
    book_path: Option<&Path>,
    items: Vec<Json>,
) -> Result<PreparedBatch, String> {
    // Build a live sheet-name -> SlideId lookup table, pre-allocating SlideId/ShapeId for newly
    // added sheets so subsequent cell edits targeting a newly added sheet succeed in the same
    // single Undo transaction!
    let mut sheet_ids: HashMap<String, SlideId> = HashMap::new();
    // Every sheet's name (the hidden ones' too) in the workbook's order: a name's scope is a place in it.
    let mut scopes: Vec<String> = pres.workbook.as_deref().map(|wb| wb.sheets.iter().map(|s| s.name.clone()).collect()).unwrap_or_default();
    for (idx, slide) in pres.slides.iter().enumerate() {
        let (_, name) = sheet_place_and_name(pres, idx, slide.id);
        sheet_ids.insert(name.to_ascii_lowercase(), slide.id);
    }
    let mut next_id = pres.next_free_id();
    // (Followed only where something is cleared.)
    let mut stored = items.iter().any(|i| i.get("op").and_then(Json::as_str) == Some("ClearCells")).then(|| StoredCells::of(pres));
    let mut commands: Vec<Command> = Vec::new();
    let mut pending_edits: Option<(SlideId, Vec<CellEdit>)> = None;

    let flush_edits = |pending: &mut Option<(SlideId, Vec<CellEdit>)>, cmds: &mut Vec<Command>| {
        if let Some((sheet, edits)) = pending.take() {
            if !edits.is_empty() {
                cmds.push(Command::Sheet(SheetCommand::SetCells { sheet, edits }));
            }
        }
    };

    // Nothing is applied when one of the edits cannot be (the commands are executed at the end, together).
    let resolve_sheet = |name: &str, ids: &HashMap<String, SlideId>| -> Result<SlideId, String> {
        let id = ids.get(&name.to_ascii_lowercase()).copied();
        id.ok_or_else(|| format!("The sheet '{name}' is hidden or is not a worksheet: a macro cannot change it yet"))
    };

    // Resolve at the point of activation, so later sheet renames keep the same identity.
    let mut hidden_cells = HashMap::new();
    if stored.is_some() && let Some(wb) = pres.workbook.as_deref() {
        for ws in &wb.sheets {
            if let Some(sheet) = &ws.hidden {
                hidden_cells.insert(ws.name.to_ascii_lowercase(), sheet.cells.iter().map(|c| (c.row, c.column)).collect::<Vec<_>>());
            }
        }
    }
    let mut active = None;
    // Materialize preceding commands on a private copy only for actions that need
    // the updated sheet data. Commit the real document just once, after validation.
    let mut preview: Option<Presentation> = None;
    let mut replayed = 0;
    let mut chart_data = HashMap::new();
    let mut applied = 0usize;
    // Chart commands are filtered from previews. A refresh ordinal stays
    // stable when the same prefix is replayed at final commit.
    #[cfg(any(target_os = "macos", windows, target_os = "linux"))]
    let mut web_index = 0;
    for item in &items {
        let op = item.get("op").and_then(Json::as_str).unwrap_or("");
        match op {
            "QueryEdit" => {
                use ibis_doc_model::query::{self, Query, Source};
                flush_edits(&mut pending_edits, &mut commands);
                let mut work = pres.clone();
                for c in &commands {
                    work.apply(c.clone()).map_err(|e| e.to_string())?;
                }
                let wb = work.workbook.as_ref().ok_or("Missing workbook")?;
                let mut queries = wb.queries.clone();
                let index = item["index"].as_u64().ok_or("Invalid query index")? as usize;
                let name = item["name"].as_str().ok_or("Missing query name")?;
                let action = item["action"].as_str().ok_or("Missing query action")?;
                let allowed = |q: &Query| match &q.source {
                    Source::Blank | Source::Range { .. } | Source::Table(_) => true,
                    Source::Csv { path, encoding: 65001, columns, .. } if *columns <= 16384 => query_file_allowed(book_path, path, "csv"),
                    Source::Workbook { path, .. } => query_file_allowed(book_path, path, "xlsx"),
                    #[cfg(any(target_os = "macos", target_os = "windows", target_os = "linux"))]
                    Source::JsonArray { name, .. } if name.contains("://") => web_query::approved(book_path, name),
                    #[cfg(any(target_os = "macos", target_os = "windows", target_os = "linux"))]
                    source => selected_files(book_path, source).is_some(),
                    #[cfg(not(any(target_os = "macos", target_os = "windows", target_os = "linux")))]
                    _ => false,
                };
                if action == "add" {
                    if index != queries.len() || name.trim().is_empty() || queries.iter().any(|q| q.name.eq_ignore_ascii_case(name)) {
                        return Err("Duplicate query".into());
                    }
                    queries.push(Query::new(name, Source::Blank));
                }
                let q = queries.get(index).filter(|q| q.name == name).ok_or("Unknown query")?;
                match action {
                    "add" | "formula" => {
                        let code = item["formula"].as_str().ok_or("Missing formula")?;
                        let parsed = query::m_to_query(code, q).map_err(|e| e.detail)?;
                        if !allowed(&parsed) {
                            return Err("External M sources require the query editor".into());
                        }
                        queries[index] = parsed;
                    }
                    "delete" => {
                        queries.remove(index);
                    }
                    "refresh" => {
                        // The resolver can follow other queries. Validate every source before evaluating any step.
                        if !queries.iter().all(allowed) {
                            return Err("External M sources require the query editor".into());
                        }
                        let inputs = queries.iter().filter_map(|q| match &q.source {
                            Source::Csv { path, .. } | Source::Workbook { path, .. } => Some(path.clone()),
                            _ => None,
                        }).collect();
                        let table = query::with_macro_inputs(inputs, || {
                            #[cfg(any(target_os = "macos", target_os = "windows", target_os = "linux"))]
                            if let Source::JsonArray { name, key } = &q.source && name.contains("://") {
                                let source = web_query::fetch(book_path, name, key.as_deref(), web_index)?;
                                web_index += 1;
                                return query::result_from_source(&work, q, &queries, &wb.query_parameters, 0, source);
                            }
                            #[cfg(any(target_os = "macos", target_os = "windows", target_os = "linux"))]
                            if let Some(files) = selected_files(book_path, &q.source) {
                                let source = read_selected_files(&q.source, &files)?;
                                return query::result_from_source(&work, q, &queries, &wb.query_parameters, 0, source);
                            }
                            query::result_of(&work, q, &queries, &wb.query_parameters, 0)
                        })?;
                        if let Some(output) = &q.output {
                            let sheet = resolve_sheet(output, &sheet_ids)?;
                            commands.push(Command::Sheet(SheetCommand::LoadQuery {
                                sheet,
                                query: q.clone(),
                                table,
                            }));
                        }
                        continue;
                    }
                    _ => return Err("Invalid query action".into()),
                }
                commands.push(Command::Sheet(SheetCommand::SetQueries {
                    queries,
                    parameters: wb.query_parameters.clone(),
                }));
                applied += 1;
            }
            "RefreshLink" => {
                flush_edits(&mut pending_edits, &mut commands);
                let index = item["index"].as_u64().ok_or("Invalid link")? as usize;
                let book = pres.workbook.as_ref().and_then(|w| w.external_books.get(index)).ok_or("Unknown external workbook")?;
                let data: Vec<u8> = serde_json::from_value(item["data"].clone()).map_err(|e| e.to_string())?;
                let sheets = ibis_formats::refreshed_sheets(book, &data).map_err(|e| e.to_string())?;
                commands.push(Command::Sheet(SheetCommand::RefreshExternalBook { index, sheets }));
            }
            "SetCellValue" => {
                let sname = item.get("sheet").and_then(Json::as_str).unwrap_or("");
                let sid = resolve_sheet(sname, &sheet_ids)?;
                let row = item.get("row").and_then(Json::as_u64).unwrap_or(0) as u32;
                let col = item.get("col").and_then(Json::as_u64).unwrap_or(0) as u32;
                let val = item.get("value").map(json_to_cell_value).unwrap_or(CellValue::Empty);
                let input = if matches!(val, CellValue::Empty) {
                    CellInput::Clear
                } else {
                    CellInput::Value(val)
                };
                if pending_edits.as_ref().is_some_and(|(s, _)| *s != sid) {
                    flush_edits(&mut pending_edits, &mut commands);
                }
                pending_edits
                    .get_or_insert_with(|| (sid, Vec::new()))
                    .1
                    .push(CellEdit { row, column: col, input });
                if let Some(stored) = &mut stored {
                    stored.add(sid, row, col);
                }
                applied += 1;
            }
            "SetCellFormula" => {
                let sname = item.get("sheet").and_then(Json::as_str).unwrap_or("");
                let sid = resolve_sheet(sname, &sheet_ids)?;
                let row = item.get("row").and_then(Json::as_u64).unwrap_or(0) as u32;
                let col = item.get("col").and_then(Json::as_u64).unwrap_or(0) as u32;
                let formula = item
                    .get("formula")
                    .and_then(Json::as_str)
                    .unwrap_or("")
                    .trim_start_matches('=')
                    .to_owned();
                if !item["array_range"].is_null() {
                    let (r, c, end, last): (u32, u32, u32, u32) =
                        serde_json::from_value(item["array_range"].clone())
                            .map_err(|e| e.to_string())?;
                    if (r, c) != (row, col)
                        || end < r
                        || last < c
                        || end >= 1048576
                        || last >= 16384
                        || u64::from(end - r + 1) * u64::from(last - c + 1) > 65536
                    {
                        return Err("Bad array bounds".into());
                    }
                    flush_edits(&mut pending_edits, &mut commands);
                    let range = CellRange {
                        first_row: r,
                        first_column: c,
                        last_row: end,
                        last_column: last,
                    };
                    commands.push(Command::Sheet(SheetCommand::SetLegacyArray {
                        sheet: sid,
                        range,
                        formula,
                    }));
                    if let Some(cells) = &mut stored {
                        for y in r..=end {
                            for x in c..=last {
                                cells.add(sid, y, x);
                            }
                        }
                    }
                    applied += 1;
                    continue;
                }
                if pending_edits.as_ref().is_some_and(|(s, _)| *s != sid) {
                    flush_edits(&mut pending_edits, &mut commands);
                }
                pending_edits
                    .get_or_insert_with(|| (sid, Vec::new()))
                    .1
                    .push(CellEdit {
                        row,
                        column: col,
                        input: CellInput::Formula(formula),
                    });
                if let Some(stored) = &mut stored {
                    stored.add(sid, row, col);
                }
                applied += 1;
            }
            "SetLocked" => {
                flush_edits(&mut pending_edits, &mut commands);
                let sheet = resolve_sheet(item["sheet"].as_str().unwrap_or(""), &sheet_ids)?;
                let coord = |key: &str| item[key].as_u64().and_then(|v| u32::try_from(v).ok()).ok_or("Invalid VBA range");
                let (r1, c1, r2, c2) = (coord("r1")?, coord("c1")?, coord("r2")?, coord("c2")?);
                if r1 > r2 || c1 > c2 || r2 >= 1_048_576 || c2 >= 16_384 {
                    return Err("Invalid VBA lock range".to_owned());
                }
                let locked = item["locked"].as_bool().ok_or("Missing Locked value")?;
                let range = CellRange { first_row: r1, first_column: c1, last_row: r2, last_column: c2 };
                commands.push(Command::Sheet(SheetCommand::SetFormat {
                    sheet, ranges: vec![range], change: StyleChange::Locked(locked),
                }));
                applied += 1;
            }
            "SetCellStyle" => {
                flush_edits(&mut pending_edits, &mut commands);
                let sname = item.get("sheet").and_then(Json::as_str).unwrap_or("");
                let sid = resolve_sheet(sname, &sheet_ids)?;
                let row = item.get("row").and_then(Json::as_u64).unwrap_or(0) as u32;
                let col = item.get("col").and_then(Json::as_u64).unwrap_or(0) as u32;
                let range = CellRange {
                    first_row: row,
                    first_column: col,
                    last_row: row,
                    last_column: col,
                };
                if let Some(b) = item.get("bold").and_then(Json::as_bool) {
                    commands.push(Command::Sheet(SheetCommand::SetFormat {
                        sheet: sid,
                        ranges: vec![range],
                        change: StyleChange::Bold(b),
                    }));
                }
                if let Some(b) = item.get("italic").and_then(Json::as_bool) {
                    commands.push(Command::Sheet(SheetCommand::SetFormat {
                        sheet: sid,
                        ranges: vec![range],
                        change: StyleChange::Italic(b),
                    }));
                }
                if let Some(fname) = item.get("font_name").and_then(Json::as_str) {
                    commands.push(Command::Sheet(SheetCommand::SetFormat {
                        sheet: sid,
                        ranges: vec![range],
                        change: StyleChange::Font(Some(fname.to_owned())),
                    }));
                }
                if let Some(sz) = item.get("font_size").and_then(Json::as_f64)
                    && sz.is_finite()
                    && sz > 0.0
                {
                    let centipoints = (sz * 100.0).round().clamp(100.0, 40900.0) as u32;
                    commands.push(Command::Sheet(SheetCommand::SetFormat {
                        sheet: sid,
                        ranges: vec![range],
                        change: StyleChange::FontSize(centipoints),
                    }));
                }
                if let Some(fc) = item.get("font_color").and_then(Json::as_u64) {
                    commands.push(Command::Sheet(SheetCommand::SetFormat {
                        sheet: sid,
                        ranges: vec![range],
                        change: StyleChange::Color(u32_to_rgb(fc as u32)),
                    }));
                }
                if let Some(fill) = item.get("fill_color").and_then(Json::as_u64) {
                    commands.push(Command::Sheet(SheetCommand::SetFormat {
                        sheet: sid,
                        ranges: vec![range],
                        change: StyleChange::Fill(Some(u32_to_rgb(fill as u32))),
                    }));
                }
                if let Some(nf) = item.get("number_format").and_then(Json::as_str) {
                    commands.push(Command::Sheet(SheetCommand::SetFormat {
                        sheet: sid,
                        ranges: vec![range],
                        change: StyleChange::NumberFormat(nf.to_owned()),
                    }));
                }
                if let Some(bs) = item.get("border_style").and_then(Json::as_i64) {
                    let border = if bs == -4142 {
                        None
                    } else {
                        Some(Border {
                            line: BorderLine::Thin,
                            color: Rgb::BLACK,
                        })
                    };
                    for edge in [Edge::Top, Edge::Bottom, Edge::Left, Edge::Right] {
                        commands.push(Command::Sheet(SheetCommand::SetFormat {
                            sheet: sid,
                            ranges: vec![range],
                            change: StyleChange::Border(edge, border),
                        }));
                    }
                }
                applied += 1;
            }
            "ClearCells" => {
                flush_edits(&mut pending_edits, &mut commands);
                let sname = item.get("sheet").and_then(Json::as_str).unwrap_or("");
                let sid = resolve_sheet(sname, &sheet_ids)?;
                let r1 = item.get("r1").and_then(Json::as_u64).unwrap_or(0) as u32;
                let c1 = item.get("c1").and_then(Json::as_u64).unwrap_or(0) as u32;
                let r2 = item.get("r2").and_then(Json::as_u64).unwrap_or(r1 as u64) as u32;
                let c2 = item.get("c2").and_then(Json::as_u64).unwrap_or(c1 as u64) as u32;
                let contents = item.get("contents").and_then(Json::as_bool).unwrap_or(true);
                let formats = item.get("formats").and_then(Json::as_bool).unwrap_or(false);
                let range = CellRange { first_row: r1, first_column: c1, last_row: r2, last_column: c2 };
                if contents && let Some(stored) = &mut stored {
                    // Whole columns are cleared to their last cell, and nothing is done to the cells that are not there.
                    let edits: Vec<CellEdit> = stored.take(sid, &range).into_iter().map(|(row, column)| CellEdit { row, column, input: CellInput::Clear }).collect();
                    if !edits.is_empty() {
                        commands.push(Command::Sheet(SheetCommand::SetCells { sheet: sid, edits }));
                    }
                }
                if formats {
                    commands.push(Command::Sheet(SheetCommand::ClearFormats {
                        sheet: sid,
                        ranges: vec![range],
                    }));
                }
                applied += 1;
            }
            "AddSheet" => {
                flush_edits(&mut pending_edits, &mut commands);
                let name = item.get("name").and_then(Json::as_str).unwrap_or("Sheet").to_owned();
                let new_slide = SlideId(next_id);
                next_id += 1;
                let new_shape = ShapeId(next_id);
                next_id += 1;
                // Before or after the sheet it names, else after the last of the workbook's sheets, the hidden ones too.
                let place = |key: &str| {
                    let Some(of) = item.get(key).and_then(Json::as_str) else { return Ok(None) };
                    let at = scopes.iter().position(|s| s.eq_ignore_ascii_case(of));
                    at.map(Some).ok_or_else(|| format!("There is no sheet '{of}' to add a sheet beside"))
                };
                let index = match (place("before")?, place("after")?) {
                    (Some(at), _) => at,
                    (None, Some(at)) => at + 1,
                    (None, None) => scopes.len(),
                };
                sheet_ids.insert(name.to_ascii_lowercase(), new_slide);
                scopes.insert(index, name.clone());
                commands.push(Command::Sheet(SheetCommand::AddSheet {
                    index,
                    name,
                    sheet: new_slide,
                    shape: new_shape,
                }));
                applied += 1;
            }
            "RenameSheet" => {
                flush_edits(&mut pending_edits, &mut commands);
                let old_name = item.get("old_name").and_then(Json::as_str).unwrap_or("");
                let new_name = item.get("new_name").and_then(Json::as_str).unwrap_or("").to_owned();
                let sid = resolve_sheet(old_name, &sheet_ids)?;
                sheet_ids.remove(&old_name.to_ascii_lowercase());
                scopes.iter_mut().filter(|s| s.eq_ignore_ascii_case(old_name)).for_each(|s| s.clone_from(&new_name));
                sheet_ids.insert(new_name.to_ascii_lowercase(), sid);
                commands.push(Command::Sheet(SheetCommand::RenameSheet { sheet: sid, name: new_name }));
                applied += 1;
            }
            "DeleteSheet" => {
                flush_edits(&mut pending_edits, &mut commands);
                let name = item.get("name").and_then(Json::as_str).unwrap_or("");
                let sid = resolve_sheet(name, &sheet_ids)?;
                sheet_ids.remove(&name.to_ascii_lowercase());
                scopes.retain(|s| !s.eq_ignore_ascii_case(name));
                commands.push(Command::Sheet(SheetCommand::DeleteSheet { sheet: sid }));
                applied += 1;
            }
            "AddChart" | "ChartTitle" | "ChartSource" | "ChartKind" | "RefreshPivot" | "EditPivotItem" => {
                use crate::shell::chart_panel::{ChartPreset, chart_with_preset};
                flush_edits(&mut pending_edits, &mut commands);
                let work = preview.get_or_insert_with(|| pres.clone());
                for cmd in &commands[replayed..] {
                    work.apply(cmd.clone()).map_err(|e| e.to_string())?;
                }
                replayed = commands.len();
                let name = item["sheet"].as_str().ok_or("Missing sheet")?;
                let id = resolve_sheet(name, &sheet_ids)?;
                let slide = work.slide(id).ok_or("Missing sheet slide")?;
                if matches!(op, "RefreshPivot" | "EditPivotItem") {
                    let old = slide
                        .shapes
                        .iter()
                        .find_map(|s| match &s.kind {
                            ShapeKind::Sheet(s) => Some(s),
                            _ => None,
                        })
                        .ok_or("Missing data sheet")?;
                    let pivot = item["name"].as_str().ok_or("Missing pivot name")?;
                    let index = old
                        .pivots
                        .iter()
                        .position(|p| p.name.eq_ignore_ascii_case(pivot))
                        .ok_or("Unknown PivotTable")?;
                    if old.pivots[index].cube_fields.is_some() {
                        if op != "RefreshPivot" {
                            return Err("Cannot split an OLAP pivot".into());
                        }
                        let replacement = web_query::xmla::refresh(book_path, name, old, index, web_index)?;
                        web_index += 1;
                        commands.push(Command::Sheet(SheetCommand::ReplaceSheet {
                            sheet: id, replacement: Box::new(replacement),
                        }));
                        continue;
                    }
                    let edit = if op == "EditPivotItem" {
                        let row = item["row"]
                            .as_u64()
                            .and_then(|n| u32::try_from(n).ok())
                            .ok_or("Invalid pivot row")?;
                        let insert = item["insert"].as_bool().ok_or("Missing item direction")?;
                        let mut p = old.pivots[index].clone();
                        if p.col_fields == [-2] && p.first_data_row == 1 {
                            p.first_header_row = 0;
                        }
                        let coordinate = |key: &str| {
                            item[key]
                                .as_u64()
                                .and_then(|n| u32::try_from(n).ok())
                                .ok_or("Invalid pivot coordinate")
                        };
                        let last = coordinate("last_row")?;
                        let col = coordinate("column")?;
                        let right = coordinate("last_column")?;
                        if col < p.location.first_column
                            || right > p.location.last_column
                            || col > right
                            || row < p.location.first_row
                            || last > p.location.last_row
                            || row > last
                            || p.row_fields.is_empty()
                            || p.row_fields.iter().any(|&f| f < 0)
                            || p.data_fields.is_empty()
                        {
                            return Err("Invalid pivot selection".into());
                        }
                        let first = p
                            .location
                            .first_row
                            .checked_add(p.first_data_row)
                            .ok_or("Invalid pivot header")?;
                        let width = p.first_data_col;
                        let start = col - p.location.first_column;
                        let end = right - p.location.first_column;
                        if width == 0 || p.first_data_row == 0 {
                            return Err("Missing pivot label band".into());
                        }
                        let column_label = start >= width && last < first;
                        // Deleting from the row item into its values hides the item
                        // even when the selection stops before the last value.
                        let full_row = !insert && start == 0
                            && row >= first && p.row_fields.len() == 1;
                        let column_header = !insert && column_label
                            && row == p.location.first_row && row == last
                            && p.first_data_row == 2 && start == width
                            && p.col_fields.len() == 1 && p.col_fields[0] >= 0
                            && (right < p.location.last_column
                                || !p.col_items.last().is_some_and(|line| line.kind.as_deref() == Some("grand")));
                        let value_header = !insert && column_label && row == last
                            && p.first_data_row == 1 && p.col_fields == [-2]
                            && p.data_fields.len() > 1 && start == width;
                        let row_header = !insert && row.checked_add(1) == Some(first)
                            && start == 0 && end == 0 && width == 1 && p.row_fields.len() == 1;
                        let caption = !insert && row == p.location.first_row && last == row
                            && start == 0 && end == 0 && p.first_data_row > 1 && p.data_fields.len() == 1;
                        if row == p.location.first_row && !(column_header || row_header || value_header || caption) {
                            return Err("Not a pivot field header".into());
                        }
                        if !column_label && !full_row && (start >= width
                            || (end >= width && (p.row_fields.len() > 1 || p.col_fields.iter().any(|&f| f >= 0))))
                        {
                            return Err("Selection includes pivot values".into());
                        }
                        if caption {
                            p.data_fields.clear();
                        } else if value_header {
                            // The same source field may supply several values.
                            // Removing the first caption keeps the other aggregations.
                            p.data_fields.remove(0);
                            if p.data_fields.len() == 1 {
                                p.col_fields.clear();
                            }
                        } else if column_header {
                            p.place(p.col_fields[0] as usize, None, 0);
                        } else if row_header {
                            p.place(p.row_fields[0] as usize, None, 0);
                        } else {
                            // A column label edits the column axis. Never interpret
                            // a rectangle that extends into values as a label.
                            let (axis, fields, first_index, last_index, compact) = if column_label {
                                if row != last || p.col_fields.is_empty() || p.col_fields.iter().any(|&f| f < 0) {
                                    return Err("Invalid pivot column label".into());
                                }
                                (&p.col_items, &p.col_fields, (start-width) as usize, (end-width) as usize, false)
                            } else {
                                let index = row.checked_sub(first).ok_or("Not a row label")?;
                                (&p.row_items, &p.row_fields, index as usize, (last-first) as usize, width == 1)
                            };
                            let lines = axis.get(first_index..=last_index).ok_or("Missing pivot lines")?;
                            let level = if column_label {
                                fields.len().checked_sub((first-row) as usize).ok_or("Not a column label")?
                            } else if compact {
                                lines[0].repeat as usize
                            } else {
                                end.min(width - 1) as usize
                            };
                            let f = *fields.get(level).ok_or("Missing axis field")? as usize;
                            let mut positions = std::collections::BTreeSet::new();
                            // Recover repeated labels once, even if the selection starts in the middle of a group.
                            let mut current = None;
                            for (idx, line) in axis
                                .iter()
                                .take(first_index + lines.len())
                                .enumerate()
                            {
                                if let Some(depth) = level.checked_sub(line.repeat as usize) {
                                    current = line.items.get(depth).copied();
                                }
                                if idx < first_index {
                                    continue;
                                }
                                if !insert && idx > first_index && line.kind.as_deref() == Some("grand") {
                                    continue;
                                }
                                if matches!(line.kind.as_deref(), Some("grand" | "blank")) {
                                    return Err("Not a pivot item".into());
                                }
                                if compact && line.repeat as usize != level {
                                    continue;
                                }
                                positions.insert(current.ok_or("Unknown pivot item")? as usize);
                            }
                            let field = p.fields.get_mut(f).ok_or("Missing pivot field")?;
                            if positions.is_empty()
                                || positions.iter().any(|&i| {
                                    !field
                                        .items
                                        .get(i)
                                        .is_some_and(|it| !it.hidden && it.kind.is_none() && it.x.is_some())
                                })
                            {
                                return Err("Unknown pivot label".into());
                            }
                            if insert {
                                let position = *positions.first().unwrap();
                                let name = (1..=field.shared.len() + 1)
                                    .map(|i| format!("数式{i}"))
                                    .find(|name| !field.shared.contains(&CellValue::Text(name.clone())))
                                    .ok_or("Duplicate item")?;
                                let x = field.shared.len() as u32;
                                field.shared.push(CellValue::Text(name.clone()));
                                field.items.insert(
                                    position,
                                    ibis_doc_model::pivot::PivotItem {
                                        x: Some(x),
                                        ..Default::default()
                                    },
                                );
                                p.calculated_items
                                    .push(ibis_doc_model::pivot::PivotCalculatedItem {
                                        field: f as u32,
                                        name,
                                        formula: String::new(),
                                    });
                            } else {
                                if field
                                    .items
                                    .iter()
                                    .filter(|it| !it.hidden && it.x.is_some())
                                    .count()
                                    <= positions.len()
                                {
                                    return Err("Cannot hide the last pivot item".into());
                                }
                                for pos in positions {
                                    field.items[pos].hidden = true;
                                }
                            }
                        }
                        Some(p)
                    } else { None };
                    let new = ibis_formats::rebuilt_pivot(work, id, index, edit)
                        .ok_or("Cannot refresh this PivotTable")?;
                    if crate::pivot::covers_others(old, &new, index) {
                        return Err("PivotTable would overwrite data".into());
                    }
                    commands.push(Command::Sheet(SheetCommand::ReplaceSheet {
                        sheet: id,
                        replacement: Box::new(new),
                    }));
                } else if op == "AddChart" {
                    let [x, y, w, h]: [f64; 4] =
                        serde_json::from_value(item["frame"].clone()).map_err(|e| e.to_string())?;
                    let points = |v: f64| (v * 12700.).round() as i64;
                    let frame =
                        ibis_doc_model::EmuRect::new(points(x), points(y), points(w), points(h));
                    let shape_id = ShapeId(next_id);
                    next_id += 1;
                    let source = source.ok_or("Missing chart source")?;
                    let kind = new_kind(item["chart_type"].as_i64().ok_or("Invalid chart type")?)?;
                    let refs = if let Some(addr) = item["source_range"].as_str() {
                        let tab = ibis_formats::quote_sheet(name);
                        let (_, range) = ibis_formats::parse_ref(&format!("{tab}!{addr}"))
                            .ok_or("Invalid chart area")?;
                        crate::chart_insert::refs_for_new_chart(work, &tab, range, kind)
                    } else {
                        vec![]
                    };
                    let shape = source
                        .new_sheet_chart_variant(work, id, shape_id, frame, kind, refs, item["chart_type"].as_i64().unwrap() as i32)
                        .map_err(|e| format!("Chart {kind:?}: {e}"))?;
                    commands.push(Command::InsertShape {
                        slide: id,
                        shapes: vec![(slide.shapes.len(), shape)],
                    });
                    commands.push(Command::SetShapeName {
                        slide: id,
                        shape: shape_id,
                        name: item["name"]
                            .as_str()
                            .ok_or("Missing chart name")?
                            .to_owned(),
                    });
                } else {
                    let index = item["index"].as_u64().ok_or("Missing chart index")? as usize;
                    let (shape, original) = slide
                        .shapes
                        .iter()
                        .filter_map(|s| match &s.kind {
                            ShapeKind::Chart(c) => Some((s.id, c)),
                            _ => None,
                        })
                        .nth(index)
                        .ok_or("Missing chart")?;
                    let mut chart = (**original).clone();
                    if op == "ChartTitle" {
                        if let Some(text) = item["title"].as_str() {
                            let style = chart.title.as_ref().map_or_else(
                                || chart.default_text_style(1400, work.effective_theme_fonts()),
                                |t| t.style.clone(),
                            );
                            let at = chart.title.as_ref().and_then(|t| t.at);
                            chart.title = Some(ibis_doc_model::ChartTitle {
                                text: text.into(),
                                style,
                                at,
                            });
                        } else {
                            chart.title = None;
                        }
                    } else if op == "ChartKind" {
                        let preset = match item["kind"].as_i64() {
                            Some(51) => ChartPreset::Column,
                            Some(52) => ChartPreset::ColumnStacked,
                            Some(53) => ChartPreset::ColumnPercent,
                            Some(58) => ChartPreset::BarStacked,
                            Some(59) => ChartPreset::BarPercent,
                            Some(76) => ChartPreset::AreaStacked,
                            Some(-4120) => ChartPreset::Doughnut,
                            Some(-4169) => ChartPreset::Scatter,
                            Some(72) => ChartPreset::ScatterSmooth,
                            Some(15) => ChartPreset::Bubble,

                            Some(57) => ChartPreset::Bar,
                            Some(4) => ChartPreset::Line,
                            Some(5) => ChartPreset::Pie,
                            Some(1) => ChartPreset::Area,
                            _ => return Err("Unsupported chart type".into()),
                        };
                        chart = chart_with_preset(chart, preset).map_err(str::to_owned)?;
                    } else {
                        let kind = new_kind(i64::from(chart_number(&chart)))?;
                        let (r, c, end, last): (u32, u32, u32, u32) =
                            serde_json::from_value(item["range"].clone())
                                .map_err(|e| e.to_string())?;
                        let range = CellRange {
                            first_row: r,
                            first_column: c,
                            last_row: end,
                            last_column: last,
                        };
                        let refs = crate::chart_insert::refs_for_new_chart(
                            work,
                            &ibis_formats::quote_sheet(name),
                            range,
                            kind,
                        );
                        if refs.is_empty() || chart.pivot_source.is_some() {
                            return Err("Invalid chart source".into());
                        }
                        chart = ibis_formats::sheet_chart_from_data(&chart, work, &refs);
                        chart_data.insert(
                            shape,
                            ibis_formats::ChartData {
                                workbook: Vec::new(),
                                series: refs,
                            },
                        );
                    }
                    commands.push(Command::SetShapeKind {
                        slide: id,
                        shape,
                        kind: Box::new(ShapeKind::Chart(Box::new(chart))),
                    });
                }
                applied += 1;
            }
            "SetTableCriterion" => {
                use ibis_doc_model::sheet::{AutoFilter, ColumnFilter};
                flush_edits(&mut pending_edits, &mut commands);
                let work = preview.get_or_insert_with(|| pres.clone());
                for cmd in &commands[replayed..] {
                    work.apply(cmd.clone()).map_err(|e| e.to_string())?;
                }
                replayed = commands.len();
                let sheet = resolve_sheet(item["sheet"].as_str().ok_or("Missing sheet")?, &sheet_ids)?;
                let name = item["name"].as_str().ok_or("Missing table")?;
                let col = item["column"].as_u64().and_then(|c| u32::try_from(c).ok()).ok_or("Invalid column")?;
                let data = work.slide(sheet).and_then(|s| s.shapes.iter().find_map(|shape| match &shape.kind {
                    ShapeKind::Sheet(data) => Some(data),
                    _ => None,
                })).ok_or("Missing sheet")?;
                let (index, table) = data.tables.iter().enumerate().find(|(_, t)| t.name == name).ok_or("Missing table")?;
                if !(table.range.first_column..=table.range.last_column).contains(&col) {
                    return Err("Invalid filter field".into());
                }
                let mut filter = table.filter.clone().unwrap_or_else(|| AutoFilter {
                    range: CellRange {last_row: table.range.last_row.saturating_sub(table.totals_rows), ..table.range},
                    columns: Vec::new(),
                });
                filter.columns.retain(|(c,_)| *c != col);
                let criteria: Vec<String> = serde_json::from_value(item["criteria"].clone()).map_err(|_|"Invalid filter values")?;
                let operator = item["operator"].as_i64().ok_or("Missing filter operator")?;
                if !criteria.is_empty() {
                    let op = [(">=","greaterThanOrEqual"),("<=","lessThanOrEqual"),("<>","notEqual"),(">","greaterThan"),("<","lessThan"),("=","equal")];
                    let rule = if operator==7 {
                        ColumnFilter::Values(criteria)
                    } else if operator==0 && !criteria[0].starts_with(['<','>']) && !criteria[0].contains(['*','?','~']) {
                        ColumnFilter::Values(vec![criteria[0].strip_prefix('=').unwrap_or(&criteria[0]).to_owned()])
                    } else {
                        let conditions = criteria.iter().map(|criterion| {
                            let (test,rhs) = op.iter().find_map(|(prefix,test)| criterion.strip_prefix(prefix).map(|v|(*test,v))).unwrap_or(("equal",criterion.as_str()));
                            (test.to_owned(),rhs.to_owned())
                        }).collect();
                        ColumnFilter::Custom {and:operator==1,conditions}
                    };
                    filter.columns.push((col,rule));
                }
                commands.push(Command::Sheet(SheetCommand::SetTableFilter {sheet,index,filter:Some(filter)}));
                applied += 1;
            }
            "ShiftCells" => {
                flush_edits(&mut pending_edits, &mut commands);
                let sheet =
                    resolve_sheet(item["sheet"].as_str().ok_or("Missing sheet")?, &sheet_ids)?;
                let (r, c, end, last): (u32, u32, u32, u32) =
                    serde_json::from_value(item["range"].clone()).map_err(|e| e.to_string())?;
                let down = item["down"].as_bool().ok_or("Missing shift axis")?;
                let insert = item["insert"].as_bool().ok_or("Missing shift direction")?;
                if r > end || c > last || end >= 1048576 || last >= 16384 {
                    return Err("Invalid shift range".into());
                }
                let range = CellRange {
                    first_row: r,
                    first_column: c,
                    last_row: end,
                    last_column: last,
                };
                if let Some(cells) = stored.as_mut().and_then(|s| s.0.get_mut(&sheet)) {
                    cells.retain_mut(|(row, col)| {
                        let (pos, n, start) = if down && (c..=last).contains(col) {
                            (row, end - r + 1, r)
                        } else if !down && (r..=end).contains(row) {
                            (col, last - c + 1, c)
                        } else {
                            return true;
                        };
                        if *pos < start {
                            return true;
                        }
                        if insert {
                            *pos += n;
                        } else if *pos < start + n {
                            return false;
                        } else {
                            *pos -= n;
                        }
                        true
                    });
                }
                commands.push(Command::Sheet(SheetCommand::InsertOrDeleteCells {
                    sheet,
                    range,
                    down,
                    insert,
                }));
                applied += 1;
            }
            "InsertRows" | "DeleteRows" | "InsertCols" | "DeleteCols" => {
                flush_edits(&mut pending_edits, &mut commands);
                let sname = item.get("sheet").and_then(Json::as_str).unwrap_or("");
                let sid = resolve_sheet(sname, &sheet_ids)?;
                let is_row = op.ends_with("Rows");
                let is_insert = op.starts_with("Insert");
                let at = item
                    .get(if is_row { "row" } else { "col" })
                    .and_then(Json::as_u64)
                    .unwrap_or(0) as u32;
                let count = item.get("count").and_then(Json::as_u64).unwrap_or(1) as u32;
                let axis = if is_row { Axis::Rows } else { Axis::Columns };
                if let Some(stored) = &mut stored {
                    stored.shift(sid, axis, is_insert, at, count);
                }
                commands.push(Command::Sheet(if is_insert {
                    SheetCommand::Insert { sheet: sid, axis, at, count }
                } else {
                    SheetCommand::Delete { sheet: sid, axis, at, count }
                }));
                applied += 1;
            }
            "MergeCells" | "UnmergeCells" => {
                flush_edits(&mut pending_edits, &mut commands);
                let sname = item.get("sheet").and_then(Json::as_str).unwrap_or("");
                let sid = resolve_sheet(sname, &sheet_ids)?;
                let range = CellRange {
                    first_row: item.get("r1").and_then(Json::as_u64).unwrap_or(0) as u32,
                    first_column: item.get("c1").and_then(Json::as_u64).unwrap_or(0) as u32,
                    last_row: item.get("r2").and_then(Json::as_u64).unwrap_or(0) as u32,
                    last_column: item.get("c2").and_then(Json::as_u64).unwrap_or(0) as u32,
                };
                commands.push(Command::Sheet(if op == "MergeCells" {
                    SheetCommand::Merge { sheet: sid, range, center: false }
                } else {
                    SheetCommand::Unmerge { sheet: sid, range }
                }));
                applied += 1;
            }
            "SetRowHidden" | "SetColHidden" => {
                flush_edits(&mut pending_edits, &mut commands);
                let sname = item.get("sheet").and_then(Json::as_str).unwrap_or("");
                let sid = resolve_sheet(sname, &sheet_ids)?;
                let is_row = op == "SetRowHidden";
                let idx = item
                    .get(if is_row { "row" } else { "col" })
                    .and_then(Json::as_u64)
                    .unwrap_or(0) as u32;
                let hidden = item.get("hidden").and_then(Json::as_bool).unwrap_or(false);
                commands.push(Command::Sheet(SheetCommand::SetHidden {
                    sheet: sid,
                    axis: if is_row { Axis::Rows } else { Axis::Columns },
                    first: idx,
                    last: idx,
                    hidden,
                }));
                applied += 1;
            }
            "SetSheetProtected" => {
                flush_edits(&mut pending_edits, &mut commands);
                let sname = item.get("sheet").and_then(Json::as_str).unwrap_or("");
                let sid = resolve_sheet(sname, &sheet_ids)?;
                let protected = item.get("protected").and_then(Json::as_bool).unwrap_or(false);
                commands.push(Command::Sheet(SheetCommand::SetProtection {
                    sheet: sid,
                    protection: protected.then(SheetProtection::default),
                }));
                applied += 1;
            }
            "SetDefinedName" => {
                flush_edits(&mut pending_edits, &mut commands);
                let name = item.get("name").and_then(Json::as_str).unwrap_or("").to_owned();
                let refers = item
                    .get("refers_to")
                    .and_then(Json::as_str)
                    .unwrap_or("")
                    .trim_start_matches('=')
                    .to_owned();
                let Some(sheet) = name_scope(item, &scopes) else { continue };
                commands.push(Command::Sheet(SheetCommand::SetName {
                    name,
                    sheet,
                    formula: Some(refers),
                }));
                applied += 1;
            }
            "DeleteDefinedName" => {
                flush_edits(&mut pending_edits, &mut commands);
                let name = item.get("name").and_then(Json::as_str).unwrap_or("").to_owned();
                let Some(sheet) = name_scope(item, &scopes) else { continue };
                commands.push(Command::Sheet(SheetCommand::SetName {
                    name,
                    sheet,
                    formula: None,
                }));
                applied += 1;
            }
            "SetComment" => {
                flush_edits(&mut pending_edits, &mut commands);
                let sname = item.get("sheet").and_then(Json::as_str).unwrap_or("");
                let sid = resolve_sheet(sname, &sheet_ids)?;
                let row = item.get("row").and_then(Json::as_u64).unwrap_or(0) as u32;
                let col = item.get("col").and_then(Json::as_u64).unwrap_or(0) as u32;
                let threaded = item.get("threaded").and_then(Json::as_bool).unwrap_or(false);
                let text = item.get("text").and_then(Json::as_str).map(str::to_owned);
                if threaded {
                    return Err("Changing a threaded comment is not supported yet by a macro".to_owned());
                }
                {
                    commands.push(Command::Sheet(SheetCommand::SetComment {
                        sheet: sid,
                        row,
                        column: col,
                        comment: text.map(|t| SheetComment {
                            row,
                            column: col,
                            author: "VBA".to_owned(),
                            text: t,
                            runs: Vec::new(),
                            rect: None,
                        }),
                    }));
                    applied += 1;
                }
            }
            "SetSheetHidden" => {
                flush_edits(&mut pending_edits, &mut commands);
                let name = item["sheet"].as_str().ok_or("Missing worksheet name")?;
                let key = name.to_ascii_lowercase();
                let index = scopes.iter().position(|s| s.eq_ignore_ascii_case(name)).ok_or("Unknown worksheet")?;
                let hidden = item["hidden"].as_bool().ok_or("Missing worksheet visibility")?;
                let sheet = if hidden {
                    let id = sheet_ids.remove(&key).ok_or("Sheet is already hidden")?;
                    if let Some(stored) = &mut stored {
                        hidden_cells.insert(key, stored.0.remove(&id).unwrap_or_default());
                    }
                    id
                } else {
                    let id = SlideId(next_id);
                    next_id += 1;
                    if sheet_ids.insert(key.clone(), id).is_some() {
                        return Err("Sheet is already visible".to_owned());
                    }
                    if let Some(stored) = &mut stored {
                        stored.0.insert(id, hidden_cells.remove(&key).unwrap_or_default());
                    }
                    id
                };
                let shape = ShapeId(next_id);
                next_id += 1;
                commands.push(Command::Sheet(SheetCommand::HideSheet { sheet, index, hidden, shape }));
                applied += 1;
            }
            "SetActiveSheet" => {
                let sheet = resolve_sheet(item.get("sheet").and_then(Json::as_str).unwrap_or(""), &sheet_ids)?;
                let selection = item.get("selection").map(|value| {
                    let range: (u32, u32, u32, u32) = serde_json::from_value(value.clone()).map_err(|e| e.to_string())?;
                    let (r1, c1, r2, c2) = range;
                    if r1 > r2 || c1 > c2 || r2 >= 1_048_576 || c2 >= 16_384 {
                        return Err("Invalid VBA selection".to_owned());
                    }
                    Ok(range)
                }).transpose()?;
                active = Some((sheet, selection));
            }
            _ => return Err(format!("The macro's operation '{op}' cannot be applied to the workbook yet")),
        }
    }

    flush_edits(&mut pending_edits, &mut commands);
    let active = active.filter(|(id, _)| sheet_ids.values().any(|v| v == id));
    Ok(PreparedBatch {
        commands,
        active,
        chart_data,
        applied,
    })
}

/// Replay the macro prefix on a private copy. The final refresh command holds
/// the computed sheet, so the DLL can read the new results before macro exit.
fn pivot_preview(pres: &Presentation, book_path: Option<&Path>, bytes: &[u8]) -> Option<Vec<u8>> {
    let mut items: Vec<Json> = serde_json::from_slice(bytes).ok()?;
    let target = items.last()?;
    let link = target["op"] == "RefreshLink" || target["op"] == "QueryEdit";
    let table_filter = target["op"] == "SetTableCriterion";
    if !link && !table_filter && target["op"] != "RefreshPivot" && target["op"] != "EditPivotItem" {
        return None;
    }
    let name = target["sheet"].as_str().unwrap_or_default().to_owned();
    items.retain(|i| {
        !matches!(
            i["op"].as_str(),
            Some("AddChart" | "ChartKind" | "ChartSource" | "ChartTitle")
        )
    });
    let batch = prepare_batch(pres, None, book_path, items).ok()?;
    if link {
        let mut work = pres.clone();
        for command in batch.commands {
            work.apply(command).ok()?;
        }
        let mut result = Vec::new();
        for (idx, slide) in work.slides.iter().enumerate() {
            let (_, sheet_name) = sheet_place_and_name(&work, idx, slide.id);
            for shape in &slide.shapes {
                if let ShapeKind::Sheet(sheet) = &shape.kind {
                    result.push(snapshot_sheet(&sheet_name, sheet));
                }
            }
        }
        return serde_json::to_vec(&result).ok();
    }
    if table_filter {
        let Command::Sheet(SheetCommand::SetTableFilter {sheet, ..}) = batch.commands.last()? else {return None};
        let id=*sheet;
        let mut work = pres.clone();
        for cmd in batch.commands { work.apply(cmd).ok()?; }
        let table = work.slide(id)?.shapes.iter().find_map(|sh| match &sh.kind {ShapeKind::Sheet(s)=>Some(s),_=>None})?;
        return serde_json::to_vec(&snapshot_sheet(&name,table)).ok()
    }
    let Command::Sheet(SheetCommand::ReplaceSheet { replacement, .. }) = batch.commands.last()?
    else {
        return None;
    };
    serde_json::to_vec(&snapshot_sheet(&name, replacement)).ok()
}

struct BridgeCallbackState {
    book_path: Option<std::path::PathBuf>,
    pivot_book: Option<Presentation>,
    snapshot_bytes: Vec<u8>,
    pending_batch: Option<Vec<u8>>,
    external_adodb_requested: Option<String>,
}

extern "C" fn host_free_buf(buf: IbisVbaBuf) {
    if !buf.ptr.is_null() && buf.cap > 0 {
        // SAFETY: `buf` was created by `vec_into_host_buf` in this process.
        unsafe {
            drop(Vec::from_raw_parts(buf.ptr, buf.len, buf.cap));
        }
    }
}

fn vec_into_host_buf(mut bytes: Vec<u8>) -> IbisVbaBuf {
    if bytes.capacity() == 0 {
        return IbisVbaBuf::empty();
    }
    let ptr = bytes.as_mut_ptr();
    let len = bytes.len();
    let cap = bytes.capacity();
    std::mem::forget(bytes);
    IbisVbaBuf { ptr, len, cap }
}

/// Decode only data. Do not attach a tab, run workbook events or grant trust.
fn read_xlsx_snapshot(bytes: &[u8]) -> Option<Vec<u8>> {
    if bytes.len() > 16 * 1024 * 1024 || !bytes.starts_with(b"PK\x03\x04") {
        return None;
    }
    let opened = ibis_formats::open(bytes.to_vec()).ok()?;
    if opened.source.workbook_vba_part().ok()?.is_some() { return None; }
    let pres = &opened.presentation;
    let wb = pres.workbook.as_deref()?;
    let active = wb.sheets.iter().position(|s| !s.other && s.slide.is_some())?;
    let mut sheets = Vec::new();
    let mut count = 0usize;
    for tab in &wb.sheets {
        let data = tab.slide.and_then(|id| pres.slide(id)).and_then(|slide| {
            slide.shapes.iter().find_map(|shape| match &shape.kind {
                ShapeKind::Sheet(sheet) => Some(sheet.as_ref()),
                _ => None,
            })
        }).or(tab.hidden.as_deref());
        let mut entry = if let Some(sheet) = data {
            count = count.checked_add(sheet.cells.len())?;
            if count > 65_536 { return None; }
            snapshot_sheet(&tab.name, sheet)
        } else {
            json!({"name": tab.name, "unread": true})
        };
        entry["visible"] = match tab.state {
            SheetState::Visible => json!(-1),
            SheetState::Hidden => json!(0),
            SheetState::VeryHidden => json!(2),
        };
        entry["other"] = tab.other.into();
        sheets.push(entry);
    }
    let names: Vec<_> = wb.names.iter().map(|n| json!({
        "name": n.name,
        "refers_to": format!("={}", n.formula.trim_start_matches('=')),
        "scope_sheet": n.sheet.and_then(|idx| wb.sheets.get(idx)).map(|s| &s.name),
    })).collect();
    serde_json::to_vec(&json!({
        "name": "", "read_only": true, "active_sheet": active, "sheets": sheets, "defined_names": names
    })).ok()
}

extern "C" fn host_callback_trampoline(
    user_data: *mut c_void,
    op: u32,
    req_ptr: *const u8,
    req_len: usize,
    resp_out: *mut IbisVbaBuf,
) -> i32 {
    let res = std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| {
        if user_data.is_null() {
            return (IBIS_VBA_ERR_HOST, b"null host bridge state".to_vec());
        }
        // SAFETY: `user_data` points to `BridgeCallbackState` alive for the entire DLL call.
        let state = unsafe { &mut *(user_data as *mut BridgeCallbackState) };
        let req = if req_ptr.is_null() || req_len == 0 {
            &[]
        } else {
            // SAFETY: DLL passes a valid readable slice for `req_len` bytes.
            unsafe { std::slice::from_raw_parts(req_ptr, req_len) }
        };
        match op {
            HOST_OP_GET_WORKBOOK_SNAPSHOT => (IBIS_VBA_OK, state.snapshot_bytes.clone()),
            HOST_OP_APPLY_BATCH => {
                state.pending_batch = Some(req.to_vec());
                (IBIS_VBA_OK, Vec::new())
            }
            HOST_OP_REQUEST_EXTERNAL_ADODB => {
                state.external_adodb_requested =
                    Some(String::from_utf8_lossy(req).into_owned());
                (IBIS_VBA_OK, Vec::new())
            }
            ibis_vba_abi::HOST_OP_PIVOT_PREVIEW => match state
                .pivot_book
                .as_ref()
                .and_then(|pres| pivot_preview(pres, state.book_path.as_deref(), req))
            {
                Some(snapshot) => (IBIS_VBA_OK, snapshot),
                None => (IBIS_VBA_ERR_HOST, Vec::new()),
            },
            ibis_vba_abi::HOST_OP_READ_XLSX => match read_xlsx_snapshot(req) {
                Some(snapshot) => (IBIS_VBA_OK, snapshot),
                None => (IBIS_VBA_ERR_HOST, Vec::new()),
            },
            HOST_OP_MEASURE_TEXT => match measure_text(req) {
                Some(answer) => (IBIS_VBA_OK, answer),
                None => (IBIS_VBA_ERR_HOST, b"bad measure request".to_vec()),
            },
            _ => (IBIS_VBA_ERR_HOST, b"unsupported host callback op".to_vec()),
        }
    }));
    match res {
        Ok((status, bytes)) => {
            if !resp_out.is_null() {
                // SAFETY: caller passes a valid writable `resp_out` pointer.
                unsafe {
                    *resp_out = vec_into_host_buf(bytes);
                }
            }
            status
        }
        Err(_) => IBIS_VBA_ERR_HOST,
    }
}

/// `HOST_OP_MEASURE_TEXT` (#252 `Range.Text`): the widths of the texts in the font, and the padding of a cell in its column, in pixels of a
/// 96 dpi screen at 100 % (what the sheet's screen fits a cell's text in, `sheet_view.rs`: ECMA-376's padding from the font's widest digit).
fn measure_text(req: &[u8]) -> Option<Vec<u8>> {
    let req: Json = serde_json::from_slice(req).ok()?;
    let font = req.get("font")?.as_str()?;
    let size = req.get("size")?.as_f64()?;
    let bold = req.get("bold").and_then(Json::as_bool).unwrap_or(false);
    let widths: Vec<f64> = req
        .get("texts")?
        .as_array()?
        .iter()
        .map(|t| {
            let t = t.as_str().unwrap_or("");
            ibis_formats::font_digit::text_width_at(font, size, bold, t, 96.0)
                .map(f64::from)
                .or_else(|| ibis_formats::font_digit::text_width_pt(font, size, bold, t).map(|pt| pt * 96.0 / 72.0))
                .unwrap_or_else(|| t.chars().count() as f64 * f64::from(ibis_formats::font_digit::digit_px(font, size, 96.0)))
        })
        .collect();
    // The padding is the cell's font's (as the sheet's screen lays a cell out); the column's characters are counted in the standard font's
    // widest digit (ECMA-376 Part 1 18.3.1.13).
    let padding = ibis_formats::font_digit::column_padding_px(f64::from(ibis_formats::font_digit::digit_px(font, size, 96.0)));
    let standard = req.get("standard_font").and_then(Json::as_str).unwrap_or(font);
    let standard_size = req.get("standard_size").and_then(Json::as_f64).unwrap_or(size);
    let digit = f64::from(ibis_formats::font_digit::digit_px(standard, standard_size, 96.0));
    serde_json::to_vec(&json!({ "widths": widths, "padding": padding, "standard_digit": digit })).ok()
}

/// What the runtime is told of the sandbox (`SandboxConfig` of `ibis-vba-runtime`). The library has no list of the formats: the extensions
/// of the books and of the comma delimited text come from the app's one list (`document_types`, K0189).
pub(crate) fn sandbox_config(workbook_path: Option<String>, read_only: bool, allow_external_adodb: bool) -> Json {
    use ibis_formats::document_types::{DocKind, GROUPS, is_csv, is_text_table};
    let workbooks = || GROUPS.iter().flat_map(|g| g.entries.iter()).filter(|e| e.kind == DocKind::Workbook).map(|e| e.extension);
    json!({
        "workbook_path": workbook_path,
        "read_only": read_only,
        "allow_external_adodb": allow_external_adodb,
        "book_extensions": workbooks().filter(|e| !is_text_table(e)).collect::<Vec<_>>(),
        "comma_extensions": workbooks().filter(|e| is_csv(e)).collect::<Vec<_>>(),
    })
}

/// Whether the workbook has macros that the user has not enabled: none of it is run then, by whatever way it is asked for, as in Excel. (A book without a project has only what is written
/// in it now, which is the user's own.)
pub fn macros_are_disabled(editor: &BaseEditor) -> bool {
    editor.source.as_deref().is_some_and(|src| src.has_vba_project()) && !editor.sheet_state().is_some_and(|st| st.vba_macros_enabled)
}

/// What is said when a macro of such a workbook is to be run.
pub(crate) fn disabled_message() -> String {
    crate::shell::i18n::format("xlsx.vba.macros-disabled", &[("enable", &crate::shell::i18n::text("xlsx.infobar.vba.enable"))])
}

/// Execute VBA modules (`modules_json`: `LoadModulesRequest` OR `vba_project_bin`: raw CFB bytes)
/// against `BaseEditor` through `rt`, committing any mutations in ONE single Undo step (`T15`).
pub fn run_macro_in_editor(
    editor: &mut BaseEditor,
    rt: &VbaRuntime,
    vba_project_bin: Option<&[u8]>,
    modules_json: Option<&Json>,
    mode: &str,
    proc_name: &str,
    cx: &mut Context<BaseEditor>,
) -> Result<VbaMacroRunOutcome, VbaRunError> {
    if macros_are_disabled(editor) {
        return Err(VbaRunError::Disabled);
    }
    // T32: If a cell is currently being edited (including pending IME text), commit it safely first.
    if editor.sheet_state().is_some_and(|st| st.cell_edit.is_some()) {
        editor.commit_cell_edit(cx);
    }

    let snapshot = snapshot_from_editor(editor);
    let snapshot_bytes = serde_json::to_vec(&snapshot)
        .map_err(|e| VbaRunError::Apply(format!("serialize snapshot: {e}")))?;

    #[cfg(any(target_os = "macos", windows, target_os = "linux"))]
    let _web_session = web_query::Session::start();
    let mut cb_state = BridgeCallbackState {
        book_path: editor_path(editor).map(Path::to_owned),
        pivot_book: (vba_project_bin.is_some()
            || modules_json.is_some_and(|m| m.to_string().as_bytes().windows(7).any(|w| w.eq_ignore_ascii_case(b"queries")))
            || editor.presentation().workbook.as_ref().is_some_and(|w| !w.external_books.is_empty() || !w.queries.is_empty()) || editor
            .presentation()
            .slides
            .iter()
            .any(|slide| {
                slide
                    .shapes
                    .iter()
                    .any(|s| matches!(&s.kind,ShapeKind::Sheet(sh) if !sh.pivots.is_empty() || !sh.tables.is_empty()))
            }))
            .then(|| editor.presentation().clone()),
        snapshot_bytes,
        pending_batch: None,
        external_adodb_requested: None,
    };

    let vtable = IbisVbaHostVtable {
        user_data: (&mut cb_state as *mut BridgeCallbackState).cast::<c_void>(),
        host_call: Some(host_callback_trampoline),
        free_host_buf: Some(host_free_buf),
    };

    let mut session = rt.new_session_with_host(vtable).map_err(VbaRunError::Call)?;

    let sandbox_cfg = sandbox_config(
        // Absolute: the sandbox refuses a relative workbook path (a book opened from the command line by a relative name, #252).
        editor_path(editor).map(|p| std::path::absolute(p).unwrap_or_else(|_| p.to_path_buf()).to_string_lossy().into_owned()),
        editor.read_only,
        editor.sheet_state().is_some_and(|st| st.vba_external_adodb_approved),
    );
    session
        .set_sandbox_config_json(&sandbox_cfg)
        .map_err(VbaRunError::Call)?;

    if let Some(bin) = vba_project_bin {
        session.load_vba_project(bin).map_err(VbaRunError::Call)?;
    } else if let Some(mods) = modules_json {
        session.load_modules_json(mods).map_err(VbaRunError::Call)?;
    } else {
        return Err(VbaRunError::NoVbaProject);
    }

    let req = json!({
        "mode": mode,
        "proc_name": proc_name,
        "return_snapshot": false,
    });
    let call_res = session.run_workbook_macro_json(&req);

    // Drop session before touching `cb_state` or `editor`.
    drop(session);

    if let Some(conn) = cb_state.external_adodb_requested.clone() {
        if let Some(st) = editor.sheet_state_mut() {
            st.vba_external_adodb_pending = Some(conn);
        }
        cx.notify();
    }

    let result_json = call_res.map_err(VbaRunError::Call)?;

    let mutations_applied = if let Some(batch) = cb_state.pending_batch {
        apply_mutations_atomic(editor, &batch, cx).map_err(VbaRunError::Apply)?
    } else {
        0
    };

    let value_text = result_json
        .get("value_text")
        .and_then(Json::as_str)
        .unwrap_or("")
        .to_owned();
    let immediate_output = result_json
        .get("immediate_output")
        .and_then(Json::as_array)
        .map(|arr| {
            arr.iter()
                .filter_map(|v| v.as_str().map(str::to_owned))
                .collect()
        })
        .unwrap_or_default();
    let auto_macros_run = result_json
        .get("auto_macros_run")
        .and_then(Json::as_array)
        .map(|arr| {
            arr.iter()
                .filter_map(|v| v.as_str().map(str::to_owned))
                .collect()
        })
        .unwrap_or_default();
    let external_adodb_blocked = result_json
        .get("external_adodb_blocked")
        .and_then(Json::as_str)
        .map(str::to_owned)
        .or(cb_state.external_adodb_requested);

    Ok(VbaMacroRunOutcome {
        value_text,
        immediate_output,
        mutations_applied,
        auto_macros_run,
        external_adodb_blocked,
    })
}

/// Enable VBA macros on the currently open workbook (triggered explicitly by clicking the InfoBar
/// "マクロを有効にする" button, `T18`). Loads `ibis_vba.dll` on demand, persists trust in
/// `vba-trust-v1/` when opened from an absolute disk path (`T19` / D5), and runs `Workbook_Open` /
/// `Auto_Open` once.
pub fn enable_workbook_macros(
    editor: &mut BaseEditor,
    dll_override: Option<&Path>,
    cx: &mut Context<BaseEditor>,
) -> Result<VbaMacroRunOutcome, VbaRunError> {
    let vba_bytes = editor
        .source
        .as_deref()
        .and_then(|src| src.vba_project_bytes().ok().flatten());

    let loaded_owned;
    let rt: &VbaRuntime = match dll_override {
        Some(path) => match vba_loader::load_for_editor_or_alert(editor, Some(path), cx) {
            Ok(Some(r)) => {
                loaded_owned = r;
                &loaded_owned
            }
            Ok(None) => return Err(VbaRunError::Load(VbaLoadError::UnsupportedPlatform)),
            Err(err) => return Err(VbaRunError::Load(err)),
        },
        None => match vba_loader::load_default() {
            Ok(r) => r,
            Err(err) => {
                let (title, body) = vba_loader::alert_for_load_error(&err);
                editor.show_alert(title.into(), body.into(), cx);
                return Err(VbaRunError::Load(err));
            }
        },
    };

    if let Some(st) = editor.sheet_state_mut() {
        st.vba_macros_enabled = true;
    }
    editor.infobar_forced.take_if(|kind| *kind == crate::shell::infobar::InfoBarKind::VbaMacrosDisabled);

    // D5 / T19: persist trust for this exact (absolute path, package SHA-256).
    if let (Some(path), Some(source)) = (editor_path(editor), editor.source.as_deref()) {
        let _ = crate::shell::vba_trust::remember(path, source);
    }

    cx.notify();

    let Some(bytes) = vba_bytes else {
        return Ok(VbaMacroRunOutcome {
            value_text: String::new(),
            immediate_output: Vec::new(),
            mutations_applied: 0,
            auto_macros_run: Vec::new(),
            external_adodb_blocked: None,
        });
    };

    run_macro_in_editor(editor, rt, Some(&bytes), None, "auto_open", "", cx)
}

#[cfg(test)]
mod tests {
    use ibis_doc_model::sheet::{CellKind, CellStyle, Sheet, SheetCell, SheetProtection};
    use ibis_doc_model::CellValue;

    /// #275 for the macros (#252): the snapshot a macro reads has a cell's formula, and not a hidden one (数式を表示しない on a protected sheet), whose
    /// value it still has.
    /// K0475: a name of a sheet the macro has deleted is not taken for the workbook's.
    #[test]
    fn the_scope_of_a_name() {
        let sheets = ["Sheet1".to_string(), "Data".to_string()];
        for (item, want) in [
            (serde_json::json!({ "name": "X" }), Some(None)),
            (serde_json::json!({ "name": "X", "scope_sheet": null }), Some(None)),
            (serde_json::json!({ "name": "X", "scope_sheet": "data" }), Some(Some(1))),
            (serde_json::json!({ "name": "X", "scope_sheet": "Gone" }), None),
        ] {
            assert_eq!(super::name_scope(&item, &sheets), want, "{item}");
        }
    }

    /// #252: what a macro's Clear clears follows the edits before it in the batch, and reaches past any number of rows.
    #[test]
    fn the_cells_a_clear_finds_follow_the_batch() {
        use ibis_doc_model::{CellRange, SlideId, sheet_command::Axis};
        let sheet = SlideId(7);
        let column_a = CellRange { first_row: 0, first_column: 0, last_row: 1_048_575, last_column: 0 };
        let mut stored = super::StoredCells::default();
        for row in [9_000, 0, 5, 5] {
            stored.add(sheet, row, 0);
        }
        stored.add(sheet, 3, 300);
        stored.shift(sheet, Axis::Rows, true, 5, 2);
        stored.shift(sheet, Axis::Rows, false, 0, 1);
        assert_eq!(stored.take(sheet, &column_a), [(6, 0), (9_001, 0)]);
        assert!(stored.take(sheet, &column_a).is_empty(), "they are cleared");
        stored.shift(sheet, Axis::Columns, false, 0, 300);
        assert_eq!(stored.take(sheet, &column_a), [(2, 0)]);
        assert!(stored.take(SlideId(8), &column_a).is_empty());
    }

    #[test]
    fn the_snapshot_a_macro_reads_leaves_a_hidden_formula_out() {
        let mut sheet = Sheet::default();
        sheet.styles.push(CellStyle::default());
        sheet.styles.push(CellStyle { formula_hidden: true, ..Default::default() });
        let hiding = (sheet.styles.len() - 1) as u32;
        let cell = |row: u32, style: u32| SheetCell { runs: None, phonetic: None, row, column: 0, value: CellValue::Number(3.0), text: "3".into(), kind: CellKind::Number, formula: Some("SECRET(1)".into()), style };
        sheet.put_cell(0, 0, Some(cell(0, 0)));
        sheet.put_cell(1, 0, Some(cell(1, hiding)));
        let formula_of = |json: &serde_json::Value, row: u64| {
            let cells = json["cells"].as_array().expect("cells");
            let c = cells.iter().find(|c| c["row"].as_u64() == Some(row)).expect("the cell");
            (c["formula"].clone(), c["value"].clone())
        };
        let open = super::snapshot_sheet("S", &sheet);
        assert_eq!(formula_of(&open, 1).0, serde_json::json!("=SECRET(1)"), "without protection the format hides nothing");
        sheet.protection = Some(SheetProtection::default());
        let protected = super::snapshot_sheet("S", &sheet);
        assert_eq!(formula_of(&protected, 0).0, serde_json::json!("=SECRET(1)"), "a formula that is not hidden");
        let (formula, value) = formula_of(&protected, 1);
        assert_eq!(formula, serde_json::Value::Null, "a hidden formula is left out");
        assert_ne!(value, serde_json::Value::Null, "its value is there");
    }
}

#[::core::prelude::v1::test]
#[ignore = "requires the disposable Excel data model fixture from compare-vba-cube-252.ps1"]
fn excel_cube_snapshot_roundtrip() {
    let root = std::path::PathBuf::from(std::env::var_os("IBIS_CUBE_252").expect("fixture directory"));
    let data = std::fs::read(root.join("cube321.xlsx")).unwrap();
    let snapshot = read_xlsx_snapshot(&data).expect("native cube");
    let json: Json = serde_json::from_slice(&snapshot).unwrap();
    let fields = json["sheets"][0]["pivots"][0]["cube_fields"].as_array().unwrap();
    assert_eq!(fields.len(), 5);
    assert_eq!(fields[0]["name"], "[IbisRows].[Region]");
    assert_eq!(fields[0]["orientation"], 1);
    assert_eq!(fields[4]["kind"], 2);
    assert_eq!(fields[4]["orientation"], 4);
    assert_eq!(fields[4]["caption"], "Total");
    let mut opened = ibis_formats::open(data).unwrap();
    let id = opened.presentation.workbook.as_ref().unwrap().sheets[0].slide.unwrap();
    let sheet = ibis_doc_model::sheet_command::sheet_mut(&mut opened.presentation, id).unwrap();
    let mut extra = sheet.cell(1, 1).unwrap().clone();
    extra.row = 9;
    extra.column = 0;
    extra.value = CellValue::Number(252.);
    extra.text = "252".into();
    sheet.cells.push(extra);
    let out = opened.source.save(&opened.presentation, Default::default()).unwrap();
    let check: Json = serde_json::from_slice(&read_xlsx_snapshot(&out).unwrap()).unwrap();
    assert_eq!(json["sheets"][0]["pivots"],check["sheets"][0]["pivots"]);
    if let Some(file) = std::env::var_os("IBIS_CUBE_RESAVED") {
        let after = read_xlsx_snapshot(&std::fs::read(file).unwrap()).unwrap();
        let again: Json = serde_json::from_slice(&after).unwrap();
        assert_eq!(again["sheets"][0]["pivots"], check["sheets"][0]["pivots"]);
        assert!(again["sheets"][0]["cells"].as_array().unwrap().iter().any(|c| c["row"] == 9 && c["col"] == 0 && c["value"]["v"].as_f64() == Some(252.)));
        std::fs::write(root.join("cube-host.json"), after).unwrap();
    } else {
        std::fs::write(root.join("cube-host.json"), snapshot).unwrap();
    }
    std::fs::write(root.join("cube-out.xlsx"), out).unwrap();
}

#[::core::prelude::v1::test]
#[ignore = "requires cross.xlsx from compare-vba-pivot-layouts-252.ps1 -Prepare"]
fn excel_cross_axis_deletions() {
    let root = std::path::PathBuf::from(std::env::var_os("IBIS_CROSS_252").unwrap());
    let data = std::fs::read(root.join("cross.xlsx")).unwrap();
    let snapshot: Json = serde_json::from_slice(&read_xlsx_snapshot(&data).unwrap()).unwrap();
    let layout = &snapshot["sheets"][0]["pivots"][0]["layout"];
    assert_eq!(layout["data_row"], 2);
    assert_eq!(layout["data_col"], 1);
    assert_eq!(layout["rows"], true);
    assert_eq!(layout["cols"], true);
    for (address,row,col,last,right,expected) in [
        ("K2",1,10,1,10,Some((5,11,22.))),
        ("L2",1,11,1,11,Some((4,11,8.))),
        ("K2_L2",1,10,1,11,None),
        ("K3",2,10,2,10,None),
        ("K3_L3",2,10,2,11,None),
        ("J3_L3",2,9,2,11,Some((4,12,24.))),
        ("K2_K3",1,10,2,10,None),
        ("K2_L4",1,10,3,11,None),
        ("J3_K3",2,9,2,10,Some((4,12,24.))),
        ("J3_K4",2,9,3,10,Some((3,11,10.))),
        ("J3_M4",2,9,3,12,Some((3,11,10.))),
        ("J4_K5",3,9,4,10,Some((3,12,6.))),
        ("J5_M5",4,9,4,12,Some((4,12,20.))),
        ("K1",0,10,0,10,Some((4,10,30.))),
        ("K1_L1",0,10,0,11,Some((4,10,30.))),
        ("K1_M1",0,10,0,12,None),
        ("K1_K2",0,10,1,10,None),
        ("L1",0,11,0,11,None),
        ("K2_K6",1,10,5,10,None),
        ("J3_J5",2,9,4,9,None),
        ("J6",5,9,5,9,None),
    ] {
        let mut opened = ibis_formats::open(data.clone()).unwrap();
        let edit = json!({"op":"EditPivotItem","sheet":"Data","name":"Totals","row":row,
            "column":col,"last_row":last,"last_column":right,"insert":false});
        let result=prepare_batch(&opened.presentation,None,None,vec![edit]);
        let Some((r,c,total))=expected else {
            assert!(result.is_err(),"{address}");
            continue;
        };
        for cmd in result.unwrap().commands { opened.presentation.apply(cmd).unwrap(); }
        let out=opened.source.save(&opened.presentation,Default::default()).unwrap();
        let sheet: Json=serde_json::from_slice(&read_xlsx_snapshot(&out).unwrap()).unwrap();
        let s=&sheet["sheets"][0];
        assert_eq!(s["pivots"][0]["r2"],r,"{address}");
        assert_eq!(s["pivots"][0]["c2"],c,"{address}");
        assert!(s["cells"].as_array().unwrap().iter().any(|v|v["row"]==r && v["col"]==c && v["value"]["v"].as_f64()==Some(total)),"{address}");
        std::fs::write(root.join(format!("axis-{address}.xlsx")),out).unwrap();
    }
}

#[::core::prelude::v1::test]
#[ignore = "requires multi.xlsx from compare-vba-pivot-layouts-252.ps1 -Prepare"]
fn excel_multiple_measure_deletions() {
    let root = std::path::PathBuf::from(std::env::var_os("IBIS_CROSS_252").unwrap());
    let data = std::fs::read(root.join("multi.xlsx")).unwrap();
    for (address, row, col, last, right, expected) in [
        ("J1",0,9,0,9,Some((1,10,5.))),
        ("J1_J3",0,9,2,9,Some((1,10,5.))),
        ("K1",0,10,0,10,Some((4,10,5.))),
        ("K1_L1",0,10,0,11,Some((4,10,5.))),
        ("L1",0,11,0,11,None),
        ("J1_K1",0,9,0,10,None),
        ("J2_L2",1,9,1,11,Some((3,11,3.))),
        ("J2_K3",1,9,2,10,Some((2,11,1.))),
        ("K2_L3",1,10,2,11,None),
        ("J2_J4",1,9,3,9,None),
        ("J5",4,9,4,9,None),
    ] {
        let mut opened = ibis_formats::open(data.clone()).unwrap();
        let edit = json!({"op":"EditPivotItem","sheet":"Data","name":"Totals","row":row,
            "column":col,"last_row":last,"last_column":right,"insert":false});
        let result = prepare_batch(&opened.presentation, None, None, vec![edit]);
        let Some((r,c,total)) = expected else {
            assert!(result.is_err(), "{address}");
            continue;
        };
        for cmd in result.unwrap().commands { opened.presentation.apply(cmd).unwrap(); }
        let out = opened.source.save(&opened.presentation, Default::default()).unwrap();
        let sheet: Json = serde_json::from_slice(&read_xlsx_snapshot(&out).unwrap()).unwrap();
        let s = &sheet["sheets"][0];
        assert_eq!(s["pivots"][0]["r2"],r,"{address}");
        assert_eq!(s["pivots"][0]["c2"],c,"{address}");
        assert!(s["cells"].as_array().unwrap().iter().any(|v|v["row"]==r && v["col"]==c && v["value"]["v"].as_f64()==Some(total)),"{address}");
        std::fs::write(root.join(format!("measure-{address}.xlsx")),out).unwrap();
    }
}

#[::core::prelude::v1::test]
#[ignore = "requires cross.xlsx from compare-vba-pivot-layouts-252.ps1 -Prepare"]
fn excel_cross_all_rectangles() {
    let root = std::path::PathBuf::from(std::env::var_os("IBIS_CROSS_252").unwrap());
    let data = std::fs::read(root.join("cross.xlsx")).unwrap();
    let mut cases = 0;
    let mut saved = 0;
    for r in 0..6 {
        for end in r..6 {
            for c in 9..13 {
                for last in c..13 {
                    cases += 1;
                    let mut opened = ibis_formats::open(data.clone()).unwrap();
                    let full = (r,c,end,last)==(0,9,5,12);
                    let edit = if full {
                        json!({"op":"ShiftCells","sheet":"Data","range":[r,c,end,last],"down":true,"insert":false})
                    } else {
                        json!({"op":"EditPivotItem","sheet":"Data","name":"Totals","row":r,
                        "column":c,"last_row":end,"last_column":last,"insert":false})
                    };
                    let result = prepare_batch(&opened.presentation,None,None,vec![edit]);
                    // Observed with the six-row Excel cross fixture. Total-only
                    // selections fail. A trailing total can extend a valid item.
                    let accepts = full || match (r,c) {
                        (0,9) => end==0 && last==9,
                        (0,10) => end==0 && last<=11,
                        (1,9) => last==9,
                        (1,10) => end==1 && last==10,
                        (1,11) => end==1,
                        (2,9) => end<4,
                        (3|4,9) => true,
                        _ => false,
                    };
                    assert_eq!(result.is_ok(), accepts, "{r},{c}..{end},{last}");
                    if let Ok(batch) = result {
                        for cmd in batch.commands {opened.presentation.apply(cmd).unwrap();}
                        let out=opened.source.save(&opened.presentation,Default::default()).unwrap();
                        let snap: Json=serde_json::from_slice(&read_xlsx_snapshot(&out).unwrap()).unwrap();
                        assert_eq!(snap["sheets"][0]["pivots"].as_array().unwrap().len(),usize::from(!full));
                        let address=format!("{}{}_{}{}",char::from(b'A'+c as u8),r+1,char::from(b'A'+last as u8),end+1);
                        std::fs::write(root.join(format!("rect-{address}.xlsx")),out).unwrap();
                        saved+=1;
                    }
                }
            }
        }
    }
    assert_eq!((cases,saved),(210,40));
}

#[::core::prelude::v1::test]
#[ignore = "requires the dedicated XMLA comparison server and cube321.xlsx"]
fn excel_xmla_preview_and_apply() {
    let book=std::path::PathBuf::from(std::env::var_os("IBIS_VBA_QUERY_BOOK").unwrap());
    let mut opened=ibis_formats::open(std::fs::read(&book).unwrap()).unwrap();
    let _session=web_query::Session::start();
    let edit=json!({"op":"RefreshPivot","sheet":"Source","name":"CubeTest"});
    assert!(prepare_batch(&opened.presentation,None,None,vec![edit.clone()]).is_err());
    let bytes=serde_json::to_vec(&vec![edit.clone()]).unwrap();
    let result=pivot_preview(&opened.presentation,Some(&book),&bytes).expect("XMLA preview");
    let preview:Json=serde_json::from_slice(&result).unwrap();
    let batch=prepare_batch(&opened.presentation,None,Some(&book),vec![edit]).unwrap();
    for command in batch.commands { opened.presentation.apply(command).unwrap(); }
    let data=opened.source.save(&opened.presentation,Default::default()).unwrap();
    let result:Json=serde_json::from_slice(&read_xlsx_snapshot(&data).unwrap()).unwrap();
    for s in [&preview,&result["sheets"][0]] {
        for (r,n) in [(1,14.),(2,18.),(3,32.)] {
            assert!(s["cells"].as_array().unwrap().iter().any(|v|v["row"]==r && v["col"]==5 && v["value"]["v"].as_f64()==Some(n)));
        }
    }
}
