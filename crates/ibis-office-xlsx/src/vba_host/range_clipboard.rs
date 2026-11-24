// SPDX-License-Identifier: AGPL-3.0-only

use std::rc::Rc;

use ibis_doc_model::{CellRange, SlideId};
use ibis_vba::{HostError, Value};

use crate::clipboard::{
    Clip, ClipCell, PasteOp, PasteSpecialOptions, PasteType, is_spill_ghost_within, merged_under,
    plan_paste_special, plan_paste_widths,
};

use super::{
    MAX_CELL_TEXT_BYTES, MAX_CELL_WRITES, MAX_COLUMN, MAX_ROW, RangeObject, RangeView,
    WorksheetHost, address_flag, corners, ensure_writable, range_cells, range_count,
    range_geometry_argument,
};

#[derive(Clone)]
pub(super) enum RangeClipboard {
    Copy(Rc<Clip>),
    Cut {
        sheet: SlideId,
        range: CellRange,
        content_id: usize,
    },
}

impl RangeClipboard {
    pub(super) fn mode(&self) -> Value {
        Value::Long(match self {
            Self::Copy(_) => 1,
            Self::Cut { .. } => 2,
        })
    }
}

const PASTE_TYPES: &[(&str, i32, PasteType)] = &[
    ("xlpasteall", -4104, PasteType::All),
    ("xlpasteallexceptborders", 7, PasteType::AllExceptBorders),
    ("xlpastecolumnwidths", 8, PasteType::ColumnWidths),
    ("xlpastecomments", -4144, PasteType::Comments),
    ("xlpasteformats", -4122, PasteType::Formats),
    ("xlpasteformulas", -4123, PasteType::Formulas),
    (
        "xlpasteformulasandnumberformats",
        11,
        PasteType::FormulasAndNumberFormats,
    ),
    ("xlpastevalidation", 6, PasteType::Validation),
    ("xlpastevalues", -4163, PasteType::Values),
    (
        "xlpastevaluesandnumberformats",
        12,
        PasteType::ValuesAndNumberFormats,
    ),
];

const PASTE_OPERATIONS: &[(&str, i32, PasteOp)] = &[
    ("xlpastespecialoperationnone", -4142, PasteOp::None),
    ("xlpastespecialoperationadd", 2, PasteOp::Add),
    ("xlpastespecialoperationsubtract", 3, PasteOp::Subtract),
    ("xlpastespecialoperationmultiply", 4, PasteOp::Multiply),
    ("xlpastespecialoperationdivide", 5, PasteOp::Divide),
];

pub(super) fn constant(name: &str) -> Option<i32> {
    match name {
        "xlcopy" => return Some(1),
        "xlcut" => return Some(2),
        _ => {}
    }
    PASTE_TYPES
        .iter()
        .map(|&(name, value, _)| (name, value))
        .chain(
            PASTE_OPERATIONS
                .iter()
                .map(|&(name, value, _)| (name, value)),
        )
        .find_map(|(symbol, value)| (symbol == name).then_some(value))
}

fn paste_options(arguments: &[Value]) -> Result<PasteSpecialOptions, HostError> {
    let paste = range_geometry_argument(arguments.first())?.unwrap_or(-4104);
    let operation = range_geometry_argument(arguments.get(1))?.unwrap_or(-4142);
    let paste_type = PASTE_TYPES
        .iter()
        .find_map(|&(_, value, kind)| (i64::from(value) == paste).then_some(kind))
        .ok_or_else(|| HostError::new(1004, "Invalid Paste Special type"))?;
    let operation = PASTE_OPERATIONS
        .iter()
        .find_map(|&(_, value, kind)| (i64::from(value) == operation).then_some(kind))
        .ok_or_else(|| HostError::new(1004, "Invalid Paste Special operation"))?;
    Ok(PasteSpecialOptions {
        paste_type,
        operation,
        skip_blanks: address_flag(arguments.get(2), false)?,
        transpose: address_flag(arguments.get(3), false)?,
    })
}

impl WorksheetHost<'_> {
    pub(super) fn committed_clipboard(&mut self) -> Option<RangeClipboard> {
        let mut clipboard = self.clipboard.take();
        if let Some(RangeClipboard::Cut {
            sheet, content_id, ..
        }) = &mut clipboard
            && self
                .sheet(*sheet)
                .is_ok_and(|staged| staged.cells.content_id() == *content_id)
            && let Some(committed) = self
                .document
                .presentation()
                .slide(*sheet)
                .and_then(ibis_doc_model::sheet_calc::sheet_of_slide)
        {
            // Replaying the staged commands assigns the committed cells a new identity.
            *content_id = committed.cells.content_id();
        }
        clipboard
    }

    pub(super) fn copy_range(
        &mut self,
        worksheet: SlideId,
        areas: &[CellRange],
        destination: Option<&Value>,
    ) -> Result<Option<Value>, HostError> {
        let [area] = areas else {
            return Err(HostError::new(
                1004,
                "Range.Copy requires contiguous source cells",
            ));
        };
        let clip = self.capture_clip(worksheet, *area)?;
        match destination {
            None | Some(Value::Missing) => {
                self.clipboard = Some(RangeClipboard::Copy(Rc::new(clip)))
            }
            Some(Value::Object(handle)) => {
                let target = self.range(*handle)?;
                if target.view == RangeView::Areas {
                    return Err(HostError::new(
                        13,
                        "Range.Copy requires a Range destination",
                    ));
                }
                self.paste_clip(
                    target.worksheet,
                    &target.areas,
                    &clip,
                    PasteSpecialOptions::default(),
                )?;
            }
            Some(Value::Nothing) => return Err(HostError::new(91, "Object variable not set")),
            _ => {
                return Err(HostError::new(
                    13,
                    "Range.Copy requires a Range destination",
                ));
            }
        }
        Ok(Some(Value::Empty))
    }

    pub(super) fn paste_copied_range(
        &mut self,
        worksheet: SlideId,
        areas: &[CellRange],
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let Some(RangeClipboard::Copy(clip)) = self.clipboard.clone() else {
            return Err(HostError::new(
                1004,
                "Range.PasteSpecial requires a copied range",
            ));
        };
        self.paste_clip(worksheet, areas, &clip, paste_options(arguments)?)?;
        Ok(Some(Value::Empty))
    }

    pub(super) fn paste_worksheet(
        &mut self,
        worksheet: SlideId,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if arguments.len() > 2 {
            return Err(HostError::new(450, "Worksheet.Paste takes two arguments"));
        }
        let destination = arguments.first().filter(|value| **value != Value::Missing);
        let link = arguments.get(1).filter(|value| **value != Value::Missing);
        if destination.is_some() && link.is_some() {
            return Err(HostError::new(
                1004,
                "Worksheet.Paste accepts either Destination or Link",
            ));
        }
        if address_flag(link, false)? {
            return Err(HostError::new(
                1004,
                "Linked worksheet paste is unavailable",
            ));
        }
        let destination = match destination {
            Some(Value::Object(handle)) => self.range(*handle)?,
            Some(Value::Nothing) => return Err(HostError::new(91, "Object variable not set")),
            Some(_) => {
                return Err(HostError::new(
                    13,
                    "Worksheet.Paste requires a Range destination",
                ));
            }
            None if self.active_worksheet == worksheet => {
                let areas = if let Some(selection) = &self.selection {
                    selection.areas.clone()
                } else {
                    let view = &self.sheet(worksheet)?.view;
                    let (column, row) = view.active_cell.unwrap_or_default();
                    vec![
                        view.selection
                            .unwrap_or_else(|| corners(row, column, row, column)),
                    ]
                };
                RangeObject {
                    worksheet,
                    areas: areas.into(),
                    view: RangeView::Cells,
                }
            }
            None => {
                return Err(HostError::new(
                    1004,
                    "Activate the worksheet or specify Destination",
                ));
            }
        };
        if destination.worksheet != worksheet || destination.view == RangeView::Areas {
            return Err(HostError::new(
                1004,
                "Worksheet.Paste destination belongs to a different worksheet",
            ));
        }
        match self.clipboard.clone() {
            Some(RangeClipboard::Copy(clip)) => {
                self.paste_clip(
                    worksheet,
                    &destination.areas,
                    &clip,
                    PasteSpecialOptions::default(),
                )?;
            }
            Some(RangeClipboard::Cut {
                sheet,
                range,
                content_id,
            }) => {
                if self.sheet(sheet)?.cells.content_id() != content_id {
                    self.clipboard = None;
                    return Err(HostError::new(
                        1004,
                        "The cut range changed before it was pasted",
                    ));
                }
                self.move_cut_range(sheet, range, &destination)?;
                self.clipboard = None;
            }
            None => {
                return Err(HostError::new(
                    1004,
                    "Worksheet.Paste requires a copied or cut range",
                ));
            }
        }
        Ok(Some(Value::Empty))
    }

    fn capture_clip(&self, worksheet: SlideId, range: CellRange) -> Result<Clip, HostError> {
        if range_count(range) > MAX_CELL_WRITES as u64 {
            return Err(HostError::new(28, "VBA copied range limit exceeded"));
        }
        let sheet = self.sheet(worksheet)?;
        let relative = |area: CellRange| CellRange {
            first_row: area.first_row - range.first_row,
            last_row: area.last_row - range.first_row,
            first_column: area.first_column - range.first_column,
            last_column: area.last_column - range.first_column,
        };
        let merges = merged_under(sheet, &[range])
            .ok_or_else(|| HostError::new(1004, "Cannot copy part of a merged cell"))?
            .into_iter()
            .map(relative)
            .collect();
        let mut cells = Vec::new();
        let mut spill_ghosts = Vec::new();
        let mut text_bytes = 0usize;
        for (row, column) in range_cells(&[range]) {
            if let Some(cell) = sheet.cell(row, column) {
                text_bytes = text_bytes
                    .saturating_add(cell.text.len())
                    .saturating_add(cell.formula.as_ref().map_or(0, String::len));
                if text_bytes > MAX_CELL_TEXT_BYTES {
                    return Err(HostError::new(14, "VBA cell text budget exceeded"));
                }
                let clip_row = row - range.first_row;
                let clip_column = column - range.first_column;
                cells.push(ClipCell {
                    row: clip_row,
                    column: clip_column,
                    cell: cell.clone(),
                    style: sheet
                        .styles
                        .get(cell.style as usize)
                        .cloned()
                        .unwrap_or_default(),
                    orig_row: row,
                    orig_column: column,
                });
                if is_spill_ghost_within(sheet, range, row, column) {
                    spill_ghosts.push((clip_row, clip_column));
                }
            }
        }
        let validations = sheet
            .validations
            .iter()
            .flat_map(|rule| {
                rule.ranges.iter().filter_map(move |area| {
                    let area = relative(area.intersection(range)?);
                    let mut rule = rule.clone();
                    rule.ranges = vec![area];
                    Some((area, rule))
                })
            })
            .collect();
        let comments = sheet
            .comments
            .iter()
            .filter(|comment| range.contains_cell(comment.row, comment.column))
            .map(|comment| {
                (
                    comment.row - range.first_row,
                    comment.column - range.first_column,
                    comment.clone(),
                )
            })
            .collect();
        Ok(Clip {
            slide: worksheet,
            range,
            cells,
            cut: false,
            text: String::new(),
            validations,
            comments,
            merges,
            cell_images: Vec::new(),
            col_widths: (range.first_column..=range.last_column)
                .map(|column| {
                    let width = sheet
                        .columns
                        .get(column as usize)
                        .copied()
                        .unwrap_or(sheet.default_column);
                    (column - range.first_column, width)
                })
                .collect(),
            source: None,
            foreign: false,
            origin: None,
            cut_elsewhere: false,
            spill_ghosts,
        })
    }

    fn paste_clip(
        &mut self,
        worksheet: SlideId,
        areas: &[CellRange],
        clip: &Clip,
        options: PasteSpecialOptions,
    ) -> Result<(), HostError> {
        let max = (MAX_CELL_WRITES - self.writes) as u64;
        let source_count = range_count(clip.range);
        let budget: u64 = areas
            .iter()
            .map(|&area| range_count(area).max(source_count))
            .sum();
        if budget > max {
            return Err(HostError::new(28, "VBA cell write limit exceeded"));
        }
        if options.paste_type == PasteType::ColumnWidths {
            let sheet = self.sheet(worksheet)?;
            if sheet
                .protection
                .as_ref()
                .is_some_and(|protection| !protection.allowed.format_columns)
            {
                return Err(HostError::new(
                    1004,
                    "Worksheet protection restricts column widths",
                ));
            }
            let commands = plan_paste_widths(clip, sheet, worksheet, areas, options.transpose)
                .ok_or_else(|| {
                    HostError::new(1004, "Cannot paste column widths into this range")
                })?;
            self.staged
                .execute(commands.clone())
                .map_err(|error| HostError::new(1004, error.to_string()))?;
            self.writes += commands.len();
            self.commands.extend(commands);
            return Ok(());
        }
        let source_text: usize = clip
            .cells
            .iter()
            .map(|source| {
                source
                    .cell
                    .text
                    .len()
                    .saturating_add(source.cell.formula.as_ref().map_or(0, String::len))
            })
            .sum();
        let copies = budget.div_ceil(source_count) as usize;
        let available_text = MAX_CELL_TEXT_BYTES - self.text_bytes;
        if source_text.saturating_mul(copies) > available_text {
            return Err(HostError::new(14, "VBA cell text budget exceeded"));
        }
        let sheet = self.sheet(worksheet)?;
        let plan = plan_paste_special(clip, sheet, worksheet, areas, options)
            .ok_or_else(|| HostError::new(1004, "The copy cannot be pasted into this range"))?;
        if plan.is_empty() {
            return Ok(());
        }
        for area in &plan.areas {
            if area.last_row > MAX_ROW || area.last_column > MAX_COLUMN {
                return Err(HostError::new(
                    1004,
                    "The paste reaches outside the worksheet",
                ));
            }
        }
        if plan.carries_contents
            && sheet.pivots.iter().any(|pivot| {
                plan.areas.iter().any(|area| {
                    area.intersection(pivot.location).is_some()
                        || crate::pivot_protect::page_block(pivot)
                            .is_some_and(|page| area.intersection(page).is_some())
                })
            })
        {
            return Err(HostError::new(1004, "The paste would change a PivotTable"));
        }
        for (row, column) in range_cells(&plan.areas) {
            ensure_writable(sheet, row, column)?;
        }
        let consumed = plan.cells.len();
        let text_bytes = plan
            .cells
            .iter()
            .map(|cell| match &cell.input {
                ibis_doc_model::CellInput::Value(ibis_doc_model::CellValue::Text(text))
                | ibis_doc_model::CellInput::Formula(text) => text.len(),
                _ => 0,
            })
            .sum::<usize>();
        if text_bytes > available_text {
            return Err(HostError::new(14, "VBA cell text budget exceeded"));
        }
        let targets = plan.areas.clone();
        let carries_contents = plan.carries_contents;
        let commands = plan.into_commands(worksheet);
        if carries_contents {
            self.apply_cell_edits(worksheet, Some(&targets), Vec::new(), text_bytes, commands)?;
        } else {
            self.staged
                .execute(commands.clone())
                .map_err(|error| HostError::new(1004, error.to_string()))?;
            self.commands.extend(commands);
            self.text_bytes += text_bytes;
        }
        self.writes += consumed;
        Ok(())
    }
}
