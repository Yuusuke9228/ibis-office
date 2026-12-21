// SPDX-License-Identifier: AGPL-3.0-only

use std::rc::Rc;

use ibis_doc_model::{
    CellRange, Command, Hyperlink, SheetCommand, SlideId,
    sheet::{CfKind, CfRule, CfValue, ConditionalFormat, ranges_from_cells},
};
use ibis_vba::{HostError, Value};

use crate::clipboard::{
    CellPastePlan, Clip, ClipCell, PasteOp, PasteSpecialOptions, PasteType, is_spill_ghost_within,
    merged_under, plan_paste_special, plan_paste_widths,
};
use crate::fill::FillDirection;

use super::external_copy::{ExternalRanges, LinkedSource, transferable_formula};
use super::{
    MAX_CELL_TEXT_BYTES, MAX_CELL_WRITES, MAX_COLUMN, MAX_RANGE_COMBINATION_CHECKS, MAX_ROW,
    RangeObject, RangeView, WorksheetHost, address_flag, corners, ensure_writable, range_cells,
    range_count, range_geometry_argument,
};

#[derive(Clone)]
pub(super) enum RangeClipboard {
    Copy(Rc<CopiedRange>),
    Cut {
        sheet: SlideId,
        range: CellRange,
        content_id: usize,
    },
}

pub(super) struct CopiedRange {
    clip: Clip,
    hyperlinks: Vec<Hyperlink>,
    conditional: Vec<ConditionalFormat>,
    linked_source: Option<LinkedSource>,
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
    ("xlpasteallusingsourcetheme", 13, PasteType::All),
    ("xlpasteallmergingconditionalformats", 14, PasteType::All),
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

pub(crate) fn recorded_options(options: PasteSpecialOptions) -> Option<(&'static str, &'static str)> {
    let paste = PASTE_TYPES.iter().find(|(_, _, kind)| *kind == options.paste_type)?.0;
    let operation = PASTE_OPERATIONS.iter().find(|(_, _, operation)| *operation == options.operation)?.0;
    Some((paste, operation))
}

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

fn paste_options(arguments: &[Value]) -> Result<(PasteSpecialOptions, bool), HostError> {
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
    let options = PasteSpecialOptions {
        paste_type,
        operation,
        skip_blanks: address_flag(arguments.get(2), false)?,
        transpose: address_flag(arguments.get(3), false)?,
    };
    Ok((options, paste == 14))
}

fn fill_edge(area: CellRange, direction: FillDirection) -> Option<(CellRange, CellRange)> {
    let vertical = matches!(direction, FillDirection::Down | FillDirection::Up);
    let reverse = matches!(direction, FillDirection::Up | FillDirection::Left);
    let (first, last, limit) = if vertical {
        (area.first_row, area.last_row, MAX_ROW)
    } else {
        (area.first_column, area.last_column, MAX_COLUMN)
    };
    let (edge, start, end) = match (reverse, first == last) {
        (false, false) => (first, first + 1, last),
        (true, false) => (last, first, last - 1),
        // With only one row or column, Excel takes the adjacent row or column.
        (false, true) => (first.checked_sub(1)?, first, last),
        (true, true) if last < limit => (last + 1, first, last),
        (true, true) => return None,
    };
    let span = |first, last| {
        if vertical {
            CellRange {
                first_row: first,
                last_row: last,
                ..area
            }
        } else {
            CellRange {
                first_column: first,
                last_column: last,
                ..area
            }
        }
    };
    Some((span(edge, edge), span(start, end)))
}

// A single strip fills from its neighbour. For a disjoint selection Excel
// shares an edge only if every area has the same perpendicular span. Gaps
// are never destinations and the address order does not choose the edge.
fn fill_segments(
    areas: &[CellRange],
    direction: FillDirection,
) -> Result<Vec<(CellRange, CellRange)>, HostError> {
    let missing = || HostError::new(1004, "Range fill source would be outside the worksheet");
    let first = *areas.first().ok_or_else(missing)?;
    let initial = fill_edge(first, direction).ok_or_else(missing)?;
    if areas.len() == 1 {
        return Ok(vec![initial]);
    }
    let vertical = matches!(direction, FillDirection::Down | FillDirection::Up);
    let reverse = matches!(direction, FillDirection::Up | FillDirection::Left);
    let axis = |r: CellRange| if vertical {
        (r.first_row, r.last_row)
    } else {
        (r.first_column, r.last_column)
    };
    let aligned = areas.iter().all(|r| if vertical {
        (r.first_column, r.last_column) == (first.first_column, first.last_column)
    } else {
        (r.first_row, r.last_row) == (first.first_row, first.last_row)
    });
    let shared = if reverse {
        areas.iter().map(|r| axis(*r).1).max()
    } else {
        areas.iter().map(|r| axis(*r).0).min()
    }.ok_or_else(missing)?;
    let mut segments = Vec::with_capacity(areas.len());
    for &area in areas {
        let (start, end) = axis(area);
        if aligned && (shared < start || shared > end) {
            let edge = if vertical {
                corners(shared, area.first_column, shared, area.last_column)
            } else {
                corners(area.first_row, shared, area.last_row, shared)
            };
            segments.push((edge, area));
        } else if start != end {
            segments.push(fill_edge(area, direction).ok_or_else(missing)?);
        }
    }
    Ok(segments)
}

impl WorksheetHost<'_> {
    pub(super) fn fill_range(
        &mut self,
        range: &RangeObject,
        direction: FillDirection,
    ) -> Result<Option<Value>, HostError> {
        let (commands, writes, text_bytes) = self.plan_range_fill(
            range.worksheet, self.sheet(range.worksheet)?, &range.areas, direction,
        )?;
        self.apply_cell_edits(
            range.worksheet,
            Some(&range.areas),
            Vec::new(),
            text_bytes,
            commands,
        )?;
        self.writes += writes;
        Ok(Some(Value::Boolean(true)))
    }

    pub(super) fn fill_added_range(
        &mut self,
        object: ibis_vba::ObjectHandle,
        direction: FillDirection,
    ) -> Result<Option<Value>, HostError> {
        let (book, id, sheet, areas) = self.ranges.opened_workbooks.paste_target(object)?;
        let (commands, writes, bytes) = self.plan_range_fill(id, sheet, &areas, direction)?;
        self.edit_added_workbook(book, commands, writes, self.text_bytes + bytes)?;
        Ok(Some(Value::Boolean(true)))
    }

    fn plan_range_fill(
        &self,
        worksheet: SlideId,
        sheet: &ibis_doc_model::Sheet,
        areas: &[CellRange],
        direction: FillDirection,
    ) -> Result<(Vec<Command>, usize, usize), HostError> {
        let mut commands = Vec::new();
        let mut writes = 0;
        let mut text_bytes = 0;
        for (source, destination) in fill_segments(areas, direction)? {
            let budget = range_count(destination);
            if budget > (MAX_CELL_WRITES - self.writes - writes) as u64 {
                return Err(HostError::new(28, "VBA cell write limit exceeded"));
            }
            let clip = Self::capture_sheet_clip(worksheet, sheet, source)?;
            let (plan, bytes) = self.prepare_paste_clip(
                (worksheet, sheet),
                &[destination],
                &clip,
                PasteSpecialOptions::default(),
                budget,
                MAX_CELL_TEXT_BYTES - self.text_bytes - text_bytes,
            )?;
            writes += plan.cells.len();
            text_bytes += bytes;
            commands.extend(plan.into_commands(worksheet));
        }
        Ok((commands, writes, text_bytes))
    }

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
        self.copy_clip(clip, destination)
    }

    pub(super) fn copy_open_workbook_range(
        &mut self,
        object: ibis_vba::ObjectHandle,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if arguments.len() > 1 {
            return Err(HostError::new(450, "Range.Copy takes one Destination"));
        }
        let source = self.ranges.opened_workbooks.copy_source(object)?;
        let mut clip = Self::capture_sheet_clip(source.worksheet, source.sheet, source.area)?;
        clip.clip.foreign = true;
        clip.linked_source = Some(LinkedSource {
            book: source.book_name.to_owned(),
            path: source.path.to_owned(),
            sheet: source.sheet_name.to_owned(),
            model: source.model,
        });
        self.copy_clip(clip, arguments.first())
    }

    fn copy_clip(
        &mut self,
        clip: CopiedRange,
        destination: Option<&Value>,
    ) -> Result<Option<Value>, HostError> {
        match destination {
            None | Some(Value::Missing) => {
                self.clipboard = Some(RangeClipboard::Copy(Rc::new(clip)))
            }
            Some(Value::Object(handle)) => {
                if self.ranges.opened_workbooks.class(*handle).is_some() {
                    self.paste_into_added(*handle, &clip, PasteSpecialOptions::default(), false)?;
                    return Ok(Some(Value::Empty));
                }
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
                    false,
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

    pub(super) fn paste_special_into_added(
        &mut self, target: ibis_vba::ObjectHandle, args: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let Some(RangeClipboard::Copy(clip)) = self.clipboard.clone() else {
            return Err(HostError::new(1004, "Range.PasteSpecial requires a copied range"));
        };
        let (options, merge) = paste_options(args)?;
        self.paste_into_added(target, &clip, options, merge)?;
        Ok(Some(Value::Empty))
    }

    fn paste_into_added(
        &mut self, target: ibis_vba::ObjectHandle, source: &CopiedRange,
        options: PasteSpecialOptions, merge: bool,
    ) -> Result<(), HostError> {
        let (book, id, sheet, areas) = self.ranges.opened_workbooks.paste_target(target)?;
        let size = range_count(source.clip.range);
        let budget = areas.iter().map(|&area| range_count(area).max(size)).sum::<u64>();
        if budget > (MAX_CELL_WRITES - self.writes) as u64 {
            return Err(HostError::new(28, "VBA cell write limit exceeded"));
        }
        if merge && !source.conditional.is_empty() {
            return Err(HostError::new(1004, "Cross-workbook conditional format merging is unavailable"));
        }
        if options.paste_type == PasteType::ColumnWidths {
            let commands = plan_paste_widths(&source.clip, sheet, id, &areas, options.transpose)
                .ok_or_else(|| HostError::new(1004, "Cannot paste column widths into this range"))?;
            let count = commands.len();
            return self.edit_added_workbook(book, commands, count, self.text_bytes);
        }
        // Never attach external cache or defined-name commands to the caller.
        // Without a link owner only workbook-independent formulas are portable.
        let mut clip = source.clip.clone();
        clip.foreign = true;
        let incoming = CopiedRange {
            clip, hyperlinks: source.hyperlinks.clone(), conditional: Vec::new(), linked_source: None,
        };
        let (plan, bytes) = self.prepare_paste_clip(
            (id, sheet), &areas, &incoming, options, budget, MAX_CELL_TEXT_BYTES - self.text_bytes,
        )?;
        if plan.is_empty() { return Ok(()); }
        let count = plan.cells.len();
        self.edit_added_workbook(book, plan.into_commands(id), count, self.text_bytes + bytes)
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
        let (options, merge_formats) = paste_options(arguments)?;
        self.paste_clip(worksheet, areas, &clip, options, merge_formats)?;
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
        let link = address_flag(link, false)?;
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
                    areas_parent: None,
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
            Some(RangeClipboard::Copy(clip)) if link => {
                self.paste_linked_cells(worksheet, &destination.areas, &clip)?;
            }
            Some(RangeClipboard::Cut { .. }) if link => {
                return Err(HostError::new(1004, "A linked paste requires a copied range"));
            }
            Some(RangeClipboard::Copy(clip)) => {
                self.paste_clip(
                    worksheet,
                    &destination.areas,
                    &clip,
                    PasteSpecialOptions::default(),
                    false,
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

    fn paste_linked_cells(
        &mut self,
        worksheet: SlideId,
        areas: &[CellRange],
        copied: &CopiedRange,
    ) -> Result<(), HostError> {
        let clip = &copied.clip;
        let source = clip.range;
        let count = range_count(source);
        let budget: u64 = areas.iter().map(|&area| range_count(area).max(count)).sum();
        if budget > (MAX_CELL_WRITES - self.writes) as u64 {
            return Err(HostError::new(28, "VBA cell write limit exceeded"));
        }
        let rows = source.last_row - source.first_row + 1;
        let cols = source.last_column - source.first_column + 1;
        let (_, targets) = crate::clipboard::paste_tiles(areas, rows, cols, false, false)
            .ok_or_else(|| HostError::new(1004, "Cannot paste links into this selection"))?;
        let sheet = self.sheet(worksheet)?;
        validate_paste_targets(sheet, &targets, true)?;
        let book = self.staged.presentation().workbook.as_ref()
            .ok_or_else(|| HostError::new(1004, "Workbook is unavailable"))?;
        let linked_name = if let Some(external) = &copied.linked_source {
            format!("[{}]{}", external.book, external.sheet)
        } else {
            book.sheets.iter().find(|sheet| sheet.worksheet_id() == Some(clip.slide))
                .ok_or_else(|| HostError::new(1004, "The copied worksheet is unavailable"))?
                .name.clone()
        };
        let mut edits = Vec::new();
        let mut bytes = 0;
        for area in &targets {
            let qualify = clip.foreign || clip.slide != worksheet || count == 1 && range_count(*area) > 1;
            for (row, column) in range_cells(std::slice::from_ref(area)) {
                let formula = crate::clipboard::linked_cell_formula(
                    source.first_row + (row - area.first_row) % rows,
                    source.first_column + (column - area.first_column) % cols,
                    count == 1, qualify.then_some(linked_name.as_str()),
                );
                bytes += formula.len();
                if bytes > MAX_CELL_TEXT_BYTES - self.text_bytes {
                    return Err(HostError::new(14, "VBA cell text budget exceeded"));
                }
                edits.push(ibis_doc_model::CellEdit {
                    row, column, input: ibis_doc_model::CellInput::Formula(formula),
                });
            }
        }
        if let Some(external) = &copied.linked_source
            && let Some(link) = self.plan_external_paste_link(external, clip)?
        {
            // The cache must exist when the staged SetCells first evaluates the formula.
            let count = edits.len();
            self.apply_cell_edits(
                worksheet, Some(&targets), Vec::new(), bytes,
                vec![link, Command::Sheet(SheetCommand::SetCells { sheet: worksheet, edits })],
            )?;
            self.writes += count;
            return Ok(());
        }
        self.apply_cell_edits(worksheet, Some(&targets), edits, bytes, Vec::new())
    }

    fn plan_external_paste_link(
        &self,
        source: &LinkedSource,
        clip: &Clip,
    ) -> Result<Option<Command>, HostError> {
        let areas = ExternalRanges::for_cell_range(&source.sheet, clip.range);
        let cells = clip.cells.iter()
            .map(|cell| ((cell.orig_row, cell.orig_column), cell.cell.value.clone()))
            .filter(|(_, value)| !value.is_empty())
            .collect();
        self.plan_external_cache(source, &areas, vec![ibis_doc_model::ExternalSheet {
            name: source.sheet.clone(), cells,
        }])
    }

    fn capture_clip(&self, worksheet: SlideId, range: CellRange) -> Result<CopiedRange, HostError> {
        Self::capture_sheet_clip(worksheet, self.sheet(worksheet)?, range)
    }

    fn capture_sheet_clip(
        worksheet: SlideId,
        sheet: &ibis_doc_model::Sheet,
        range: CellRange,
    ) -> Result<CopiedRange, HostError> {
        if range_count(range) > MAX_CELL_WRITES as u64 {
            return Err(HostError::new(28, "VBA copied range limit exceeded"));
        }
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
        let hyperlinks: Vec<_> = sheet.hyperlinks.iter().filter_map(|link| {
            link.range.intersection(range).map(|area| Hyperlink { range: relative(area), ..link.clone() })
        }).collect();
        if text_bytes.saturating_add(hyperlinks.iter().map(link_text_bytes).sum()) > MAX_CELL_TEXT_BYTES {
            return Err(HostError::new(14, "VBA cell text budget exceeded"));
        }
        let clip = Clip {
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
        };
        let conditional = sheet.conditional.iter().filter(|format| {
            !format.rules.is_empty()
                && format.ranges.iter().any(|&area| range.intersection(area).is_some())
        });
        let conditional_bytes = conditional.clone()
            .flat_map(|format| format.rules.iter())
            .map(conditional_text_bytes).sum::<usize>();
        if text_bytes.saturating_add(conditional_bytes) > MAX_CELL_TEXT_BYTES {
            return Err(HostError::new(14, "VBA conditional format copy exceeds the text budget"));
        }
        let conditional = conditional.cloned().collect();
        Ok(CopiedRange { clip, hyperlinks, conditional, linked_source: None })
    }

    fn paste_clip(
        &mut self,
        worksheet: SlideId,
        areas: &[CellRange],
        copied: &CopiedRange,
        options: PasteSpecialOptions,
        merge_formats: bool,
    ) -> Result<(), HostError> {
        if copied.clip.foreign && merge_formats && !copied.conditional.is_empty() {
            return Err(HostError::new(1004, "Cross-workbook conditional format merging is unavailable"));
        }
        let max = (MAX_CELL_WRITES - self.writes) as u64;
        let source_count = range_count(copied.clip.range);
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
            let commands = plan_paste_widths(&copied.clip, sheet, worksheet, areas, options.transpose)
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
        let (mut plan, mut text_bytes) = self.prepare_paste_clip(
            (worksheet, self.sheet(worksheet)?),
            areas,
            copied,
            options,
            budget,
            MAX_CELL_TEXT_BYTES - self.text_bytes,
        )?;
        if merge_formats && !copied.conditional.is_empty() {
            let sheet = self.sheet(worksheet)?;
            if sheet.protection.as_ref().is_some_and(|protection| !protection.allowed.format_cells) {
                return Err(HostError::new(1004, "Worksheet protection restricts conditional formatting"));
            }
            let (formats, format_bytes) = paste_conditional_formats(
                copied, &plan.areas, options.transpose, MAX_CELL_TEXT_BYTES - self.text_bytes - text_bytes,
            )?;
            if !formats.is_empty() {
                plan.append_metadata(vec![Command::Sheet(SheetCommand::AddConditionals { sheet: worksheet, formats })]);
                text_bytes += format_bytes;
            }
        }
        if plan.is_empty() {
            return Ok(());
        }
        let consumed = plan.cells.len();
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

    fn prepare_paste_clip(
        &self,
        (worksheet, sheet): (SlideId, &ibis_doc_model::Sheet),
        areas: &[CellRange],
        copied: &CopiedRange,
        options: PasteSpecialOptions,
        budget: u64,
        available_text: usize,
    ) -> Result<(CellPastePlan, usize), HostError> {
        let clip = &copied.clip;
        let copying_formulas = matches!(
            options.paste_type,
            PasteType::All | PasteType::AllExceptBorders | PasteType::Formulas | PasteType::FormulasAndNumberFormats
        );
        let names = copied.linked_source.as_ref().filter(|_| copying_formulas)
            .and_then(LinkedSource::constant_names).filter(|source| !source.names.is_empty());
        if clip.foreign {
            let depends_on_workbook = |formula: &String, qualify_sheets: bool| {
                let known_name = |name: &str| qualify_sheets && names.as_ref().is_some_and(|source| {
                    source.names.iter().any(|candidate| candidate.name.eq_ignore_ascii_case(name))
                });
                !ibis_calc::formula::parse(formula.trim_start_matches('='))
                    .is_ok_and(|expr| transferable_formula(&expr, qualify_sheets, &known_name))
            };
            if copying_formulas && clip.cells.iter().filter_map(|source| source.cell.formula.as_ref())
                .any(|formula| depends_on_workbook(formula, copied.linked_source.is_some()))
            {
                return Err(HostError::new(1004, "Use PasteSpecial Values for a formula with workbook-specific references"));
            }
            if matches!(
                options.paste_type, PasteType::All | PasteType::AllExceptBorders | PasteType::Validation
            ) && clip.validations.iter().flat_map(|(_, rule)| [&rule.formula1, &rule.formula2])
                .flatten().any(|formula| depends_on_workbook(formula, false))
            {
                return Err(HostError::new(1004, "Cannot paste validation with workbook-specific references"));
            }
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
        let copies = budget.div_ceil(range_count(clip.range)) as usize;
        if source_text.saturating_mul(copies) > available_text {
            return Err(HostError::new(14, "VBA cell text budget exceeded"));
        }
        let mut plan = plan_paste_special(clip, sheet, worksheet, areas, options)
            .ok_or_else(|| HostError::new(1004, "The copy cannot be pasted into this range"))?;
        if plan.is_empty() {
            return Ok((plan, 0));
        }
        validate_paste_targets(sheet, &plan.areas, plan.carries_contents)?;
        let mut dependencies = ExternalRanges::default();
        if let Some(external) = &copied.linked_source {
            for cell in &mut plan.cells {
                if let ibis_doc_model::CellInput::Formula(formula) = &mut cell.input {
                    *formula = dependencies.rewrite_formula(formula, external);
                }
            }
        }
        let mut text_bytes = plan
            .cells
            .iter()
            .map(|cell| match &cell.input {
                ibis_doc_model::CellInput::Value(ibis_doc_model::CellValue::Text(text))
                | ibis_doc_model::CellInput::Formula(text) => text.len(),
                _ => 0,
            })
            .sum::<usize>();
        if matches!(options.paste_type, PasteType::All | PasteType::AllExceptBorders) {
            let (commands, link_bytes) = paste_hyperlinks(copied, sheet, worksheet, &plan, options.transpose)?;
            text_bytes = text_bytes.saturating_add(link_bytes);
            plan.append_metadata(commands);
        }
        if text_bytes > available_text {
            return Err(HostError::new(14, "VBA cell text budget exceeded"));
        }
        if let Some(external) = &copied.linked_source
            && !dependencies.is_empty()
            && let Some(link) = self.plan_external_cache(external, &dependencies, dependencies.cache(external)?)?
        {
            plan.prepend_metadata(vec![link]);
        }
        if let Some(names) = &names {
            let formulas = plan.cells.iter().filter_map(|cell| match &cell.input {
                ibis_doc_model::CellInput::Formula(formula) => Some(formula.clone()),
                _ => None,
            }).collect::<Vec<_>>();
            let (commands, name_bytes) = self.plan_copied_names(
                worksheet, names, &formulas, available_text - text_bytes,
            )?;
            plan.prepend_metadata(commands);
            text_bytes += name_bytes;
        }
        Ok((plan, text_bytes))
    }
}

fn conditional_text_bytes(rule: &CfRule) -> usize {
    let threshold = |value: &CfValue| value.kind.len() + value.value.as_ref().map_or(0, String::len);
    let formula = match &rule.kind {
        CfKind::Expression(formula) => formula.len(),
        CfKind::TimePeriod { period, formula } => period.len() + formula.len(),
        CfKind::CellIs { operator, formulas } => operator.len() + formulas.iter().map(String::len).sum::<usize>(),
        CfKind::ColorScale(points) => points.iter().map(|(value, _)| threshold(value)).sum(),
        CfKind::DataBar { min, max, .. } => threshold(min) + threshold(max),
        CfKind::IconSet { set, values, icons, .. } => set.len()
            + values.iter().map(threshold).sum::<usize>()
            + icons.iter().flatten().map(|icon| icon.set.len()).sum::<usize>(),
        _ => 0,
    };
    formula + rule.style.as_ref().map_or(0, |style| {
        style.number_format.as_ref().map_or(0, String::len)
            + style.pattern.as_ref().map_or(0, |(name, _, _)| name.len())
    })
}

fn paste_conditional_formats(
    copied: &CopiedRange,
    areas: &[CellRange],
    transpose: bool,
    available_text: usize,
) -> Result<(Vec<ConditionalFormat>, usize), HostError> {
    let source = copied.clip.range;
    let height = source.last_row - source.first_row + 1;
    let width = source.last_column - source.first_column + 1;
    let (height, width) = if transpose { (width, height) } else { (height, width) };
    let (tiles, _) = crate::clipboard::paste_tiles(areas, height, width, false, false)
        .ok_or_else(|| HostError::new(1004, "Cannot merge conditional formatting into this selection"))?;
    let work = copied.conditional.iter().map(|format| {
        format.rules.len().saturating_mul(format.ranges.len() + 1)
    }).sum::<usize>();
    if work.saturating_mul(tiles.len()) > MAX_RANGE_COMBINATION_CHECKS {
        return Err(HostError::new(28, "VBA conditional format paste limit exceeded"));
    }
    let bytes = copied.conditional.iter().flat_map(|format| format.rules.iter())
        .map(conditional_text_bytes).sum::<usize>();
    let text_error = || HostError::new(14, "VBA conditional format paste exceeds the text budget");
    if bytes.saturating_mul(tiles.len()) > available_text {
        return Err(text_error());
    }
    let mut formats = Vec::new();
    let mut text_bytes = 0usize;
    for format in &copied.conditional {
        if format.rules.iter().any(|rule| matches!(rule.kind, CfKind::Other)) {
            return Err(HostError::new(1004, "The conditional rule cannot be copied safely"));
        }
        let Some(anchor) = format.ranges.first() else { continue; };
        let clipped = format.ranges.iter().filter_map(|&range| range.intersection(source)).collect::<Vec<_>>();
        for tile in &tiles {
            let map = |row: u32, column: u32| {
                let (row, column) = (row - source.first_row, column - source.first_column);
                let (row, column) = if transpose { (column, row) } else { (row, column) };
                (tile.row + row, tile.column + column)
            };
            let ranges = clipped.iter().map(|range| {
                let (first_row, first_column) = map(range.first_row, range.first_column);
                let (last_row, last_column) = map(range.last_row, range.last_column);
                CellRange { first_row, first_column, last_row, last_column }
            }).collect::<Vec<_>>();
            let Some(target) = ranges.first() else { continue; };
            let rows = i64::from(target.first_row) - i64::from(anchor.first_row);
            let columns = i64::from(target.first_column) - i64::from(anchor.first_column);
            let shift = |formula: &mut String| *formula = ibis_calc::formula::shift(formula, rows, columns);
            let shift_value = |value: &mut CfValue| {
                if value.kind.eq_ignore_ascii_case("formula")
                    && let Some(formula) = &mut value.value
                {
                    shift(formula);
                }
            };
            for mut rule in format.rules.iter().cloned() {
                match &mut rule.kind {
                    CfKind::Expression(formula) | CfKind::TimePeriod { formula, .. } => shift(formula),
                    CfKind::CellIs { formulas, .. } => formulas.iter_mut().for_each(shift),
                    CfKind::ColorScale(points) => points.iter_mut().for_each(|(value, _)| shift_value(value)),
                    CfKind::DataBar { min, max, .. } => {
                        shift_value(min);
                        shift_value(max);
                    }
                    CfKind::IconSet { values, .. } => values.iter_mut().for_each(shift_value),
                    _ => {}
                }
                text_bytes = text_bytes.saturating_add(conditional_text_bytes(&rule));
                if text_bytes > available_text {
                    return Err(text_error());
                }
                formats.push((rule.priority, ConditionalFormat {
                    source_index: None,
                    ranges: ranges.clone(),
                    rules: vec![rule],
                }));
            }
        }
    }
    formats.sort_by_key(|(priority, _)| *priority);
    Ok((formats.into_iter().map(|(_, format)| format).collect(), text_bytes))
}

fn link_text_bytes(link: &Hyperlink) -> usize {
    [&link.target, &link.location, &link.tooltip, &link.display]
        .into_iter().map(|text| text.as_ref().map_or(0, String::len)).sum()
}

fn paste_hyperlinks(
    copied: &CopiedRange,
    sheet: &ibis_doc_model::Sheet,
    worksheet: SlideId,
    plan: &CellPastePlan,
    transpose: bool,
) -> Result<(Vec<Command>, usize), HostError> {
    let old = &sheet.hyperlinks;
    let new = &copied.hyperlinks;
    if old.is_empty() && new.is_empty() {
        return Ok((Vec::new(), 0));
    }
    if (new.len() + old.len() + plan.areas.len()).saturating_mul(plan.cells.len())
        > MAX_RANGE_COMBINATION_CHECKS {
        return Err(HostError::new(28, "VBA hyperlink paste limit exceeded"));
    }
    let mut clear = Vec::new();
    let mut links = vec![Vec::new(); new.len()];
    let source = copied.clip.range;
    let height = source.last_row - source.first_row + 1;
    let width = source.last_column - source.first_column + 1;
    for cell in &plan.cells {
        let (row, column) = (cell.row, cell.column);
        if old.iter().any(|link| link.range.contains_cell(row, column)) {
            clear.push((row, column));
        }
        let Some(area) = plan.areas.iter().find(|area| area.contains_cell(row, column)) else {
            continue;
        };
        let (r, c) = (row - area.first_row, column - area.first_column);
        let (r, c) = if transpose { (c, r) } else { (r, c) };
        if let Some(index) = new.iter().position(|link| link.range.contains_cell(r % height, c % width)) {
            links[index].push((row, column));
        }
    }
    let mut commands = Vec::new();
    if !clear.is_empty() {
        commands.push(Command::Sheet(SheetCommand::ClearHyperlinks {
            sheet: worksheet, ranges: ranges_from_cells(clear),
        }));
    }
    let mut bytes = 0usize;
    for (link, cells) in new.iter().zip(links) {
        for range in ranges_from_cells(cells) {
            bytes = bytes.saturating_add(link_text_bytes(link));
            commands.push(Command::Sheet(SheetCommand::SetHyperlink {
                sheet: worksheet, range, link: Some(Hyperlink { range, ..link.clone() }),
            }));
        }
    }
    if !commands.is_empty() && sheet.protection.as_ref().is_some_and(|protection| {
        !protection.allowed.insert_hyperlinks
    }) {
        return Err(HostError::new(1004, "Worksheet protection restricts hyperlink pasting"));
    }
    Ok((commands, bytes))
}

fn validate_paste_targets(sheet: &ibis_doc_model::Sheet, targets: &[CellRange], contents: bool) -> Result<(), HostError> {
    for area in targets {
        if area.last_row > MAX_ROW || area.last_column > MAX_COLUMN {
            return Err(HostError::new(
                1004,
                "The paste reaches outside the worksheet",
            ));
        }
    }
    if contents
        && sheet.pivots.iter().any(|pivot| {
            targets.iter().any(|area| {
                area.intersection(pivot.location).is_some()
                    || crate::pivot_protect::page_block(pivot)
                        .is_some_and(|page| area.intersection(page).is_some())
            })
        })
    {
        return Err(HostError::new(1004, "The paste would change a PivotTable"));
    }
    for (row, column) in range_cells(targets) {
        ensure_writable(sheet, row, column)?;
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use std::collections::BTreeMap;

    use ibis_doc_model::Document;
    use ibis_formats::{Kind, blank};

    use super::super::{
        WorkbookEventRuntime, WorkbookExecution, WorkbookMacro, run_workbook_macro,
    };

    #[test]
    fn vba_copy_and_full_paste_preserve_hyperlinks_across_tiles_and_transpose() {
        let opened = ibis_formats::open(ibis_formats::blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(opened.presentation);
        let source = r#"
Sub Seed()
    ActiveSheet.Hyperlinks.Add Range("B2"), "https://example.org/source", "Sheet1!A1", "明細", "label"
    ActiveSheet.Hyperlinks.Add Range("E5"), "https://example.org/keep"
    ActiveSheet.Hyperlinks.Add Range("I3"), "https://example.org/clear"
End Sub
Sub PasteLinks()
    Range("B2:C2").Copy Destination:=Range("H1")
    Range("B2:C2").Copy
    Range("E4").PasteSpecial Paste:=xlPasteAll, Transpose:=True, SkipBlanks:=True
    Range("H3:K3").PasteSpecial Paste:=xlPasteAll
    Range("G1").PasteSpecial Paste:=xlPasteValues
End Sub
Sub InspectLinks()
    Debug.Print Range("H1").Hyperlinks(1).Address, Range("E4").Hyperlinks(1).SubAddress
    Debug.Print Range("E5").Hyperlinks(1).Address, Range("I3").Hyperlinks.Count
    Debug.Print Range("H3").Hyperlinks(1).ScreenTip, Range("J3").Hyperlinks(1).TextToDisplay
    Debug.Print Range("B2").Hyperlinks.Count, Range("G1").Hyperlinks.Count, Range("G1").Value2
End Sub
"#;
        let run = |document: &mut Document, procedure| {
            let sheet = document.presentation().slides[0].id;
            run_workbook_macro(document, sheet, source, procedure, &[])
                .unwrap().immediate_output
        };
        run(&mut document, "Seed");
        let original = document.presentation().clone();
        run(&mut document, "PasteLinks");
        let expected = [
            "https://example.org/source\tSheet1!A1", "https://example.org/keep\t0",
            "明細\tlabel", "1\t0\tlabel",
        ];
        assert_eq!(run(&mut document, "InspectLinks"), expected);
        let bytes = opened.source.save(document.presentation(), Default::default()).unwrap();
        let mut reopened = Document::new(ibis_formats::open(bytes).unwrap().presentation);
        assert_eq!(run(&mut reopened, "InspectLinks"), expected);
        assert!(document.undo());
        assert_eq!(document.presentation(), &original);
    }

    #[test]
    fn vba_paste_special_merges_conditional_formats_in_repeated_tiles() {
        use ibis_doc_model::sheet::CfKind;

        let opened = ibis_formats::open(ibis_formats::blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(opened.presentation);
        let sheet_id = document.presentation().slides[0].id;
        let source = r#"
Sub Seed()
    Range("B2:C2").Value2 = 7
    Range("A2:B2").FormatConditions.Add Type:=xlExpression, Formula1:="=A2>$A$1"
    Range("E4:H4").FormatConditions.Add Type:=xlExpression, Formula1:="=E4=0"
End Sub
Sub PasteWithRules()
    Range("B2:C2").Copy
    Range("E4:H4").PasteSpecial Paste:=xlPasteAllMergingConditionalFormats
    Range("E8").PasteSpecial Paste:=xlPasteAllUsingSourceTheme
    Debug.Print Range("E4").Value2, Range("H4").Value2, Range("F8").Value2
End Sub
"#;
        run_workbook_macro(&mut document, sheet_id, source, "Seed", &[]).unwrap();
        let original = document.presentation().clone();
        let result = run_workbook_macro(&mut document, sheet_id, source, "PasteWithRules", &[]).unwrap();
        assert_eq!(result.immediate_output, ["7\t7\t7"]);
        let check = |presentation: &ibis_doc_model::Presentation| {
            let formats = &ibis_doc_model::sheet_calc::sheet_of_slide(&presentation.slides[0]).unwrap().conditional;
            assert_eq!(formats.len(), 4);
            for (format, column, formula) in [(&formats[2], 4, "E4>$A$1"), (&formats[3], 6, "G4>$A$1")] {
                assert_eq!((format.ranges[0].first_row, format.ranges[0].first_column), (3, column));
                assert_eq!(format.ranges[0].first_column, format.ranges[0].last_column);
                let CfKind::Expression(expression) = &format.rules[0].kind else { panic!("expected copied formula"); };
                assert_eq!(expression.trim_start_matches('='), formula);
            }
            assert_eq!(formats[1].ranges[0].last_column, 7);
            assert!(formats[2].rules[0].priority < formats[3].rules[0].priority);
        };
        check(document.presentation());
        let bytes = opened.source.save(document.presentation(), Default::default()).unwrap();
        check(&ibis_formats::open(bytes).unwrap().presentation);
        assert!(document.undo());
        assert_eq!(document.presentation(), &original);
    }

    #[test]
    fn vba_conditional_paste_checks_the_entire_formula_budget_before_writing_cells() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub Seed()
    Range("A1").Value2 = 7
    Range("A1").FormatConditions.Add Type:=xlExpression, Formula1:="=LEN(""" & String(6000, "a") & """)>0"
End Sub
Sub TryPaste()
    Range("A1").Copy
    Range("B1:B2048").PasteSpecial Paste:=xlPasteAllMergingConditionalFormats
End Sub
"#;
        run_workbook_macro(&mut document, sheet, source, "Seed", &[]).unwrap();
        let original = document.presentation().clone();
        let error = run_workbook_macro(&mut document, sheet, source, "TryPaste", &[]).unwrap_err();
        assert!(matches!(error, super::super::WorkbookMacroError::Runtime(error) if error.number == 14));
        assert_eq!(document.presentation(), &original);
    }

    #[test]
    fn vba_linked_paste_rejects_partial_writes_at_the_sheet_boundary() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"Sub Verify()
    Range("A1:B1").Value2 = 10
    Range("XFD2").Value2 = "keep"
    Range("A1:B1").Copy
    Range("XFD2").Select
    On Error Resume Next
    ActiveSheet.Paste Link:=True
    Debug.Print Err.Number, Range("XFD2").Value2
    Err.Clear
    ActiveSheet.Paste Destination:=Range("XFD2"), Link:=True
    Debug.Print Err.Number, Range("XFD2").Value2
End Sub"#;
        let result = run_workbook_macro(&mut document, sheet, source, "Verify", &[]).unwrap();
        assert_eq!(result.immediate_output, ["1004\tkeep", "1004\tkeep"]);
    }

    #[test]
    fn vba_range_fill_combines_only_aligned_areas_and_leaves_gaps_intact() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub Verify()
    Range("A3").Value2 = 3
    Range("A4").Value2 = 4
    Range("A5").Value2 = 5
    Range("A5,A3").FillDown
    Debug.Print Range("A3").Value2, Range("A4").Value2, Range("A5").Value2
    Range("A6").Value2 = 6
    Range("A3:A4,A6").FillUp
    Debug.Print Range("A3").Value2, Range("A4").Value2, Range("A5").Value2
    Range("A3").Formula = "=A2+1"
    Range("D3,A3").FillRight
    Debug.Print Range("D3").Formula, IsEmpty(Range("C3").Value2)
    Range("F3").Value2 = 7
    Range("C3:D3,F3").FillLeft
    Debug.Print Range("C3").Value2, Range("D3").Value2, IsEmpty(Range("E3").Value2)
    Range("A3,A5,C2").FillDown
    Debug.Print Range("A5").Value2
End Sub
"#;
        let result = run_workbook_macro(&mut document, sheet, source, "Verify", &[]).unwrap();
        assert_eq!(result.immediate_output, ["3\t4\t3", "6\t6\t3", "=D2+1\tTrue", "7\t7\tTrue", "3"]);
    }

    #[test]
    fn vba_range_fill_checks_the_source_shape_and_destination_protection_before_writes() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub Verify()
    Range("A1").Value2 = "source"
    Range("A2").Value2 = "before"
    Range("B1:B2").Merge
    Range("B1").Value2 = "merged"
    Range("C2").Value2 = "also before"
    ActiveSheet.Protect
    On Error Resume Next
    Range("A1:A2").FillDown
    Debug.Print Err.Number, Range("A2").Value2
    Err.Clear
    ActiveSheet.Unprotect
    Range("B1:C3").FillDown
    Debug.Print Err.Number, Range("C2").Value2
End Sub
"#;
        let output = run_workbook_macro(&mut document, sheet, source, "Verify", &[]).unwrap();
        assert_eq!(
            output.immediate_output,
            ["1004\tbefore", "1004\talso before"]
        );
    }

    #[test]
    fn vba_range_fill_copies_each_edge_shifts_references_and_groups_undo() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Option Explicit
Sub Seed()
    Range("A1").Formula = "=C1+1"
    Range("A1").NumberFormat = "0.00"
    Range("B2:B3").Value2 = "clear this"
    Range("C1:C3").Value2 = 4
    Range("D3").Formula = "=E3+2"
    Range("E1:E3").Value2 = 5
    Range("A7").Formula = "=A8+3"
    Range("A8:C8").Value2 = 6
    Range("C10").Formula = "=C11+4"
    Range("A11:C11").Value2 = 7
    Range("G1").Value2 = 55
    Range("G2").Value2 = 99
    Range("I1").Value2 = "first"
    Range("K1").Value2 = "second"
End Sub
Sub Fill()
    Dim outcome As Variant
    Range("E1").Copy
    outcome = Range("A1:B3").FillDown
    Debug.Print outcome, VarType(outcome), Range("A3").Formula, Range("A3").NumberFormat, IsEmpty(Range("B3").Value2)
    Range("D1:D3").FillUp
    Range("A7:C7").FillRight
    Range("A10:C10").FillLeft
    Debug.Print Range("D1").Formula, Range("C7").Formula, Range("A10").Formula, Range("A10").Value2
    Debug.Print Application.CutCopyMode
    Range("G2").FillDown
    Debug.Print Range("G2").Value2
    On Error Resume Next
    Range("I1:I3,K1:K2").FillDown
    Debug.Print Err.Number, Range("I3").Value2, Range("K2").Value2
    Err.Clear
    Range("B1:C1").FillDown
    Debug.Print Err.Number
    Err.Clear
    Range("I1:I2").FillDown 1
    Debug.Print Err.Number, Range("I2").Value2
End Sub
Sub ReadBack()
    Debug.Print IsEmpty(Range("A3").Value2), Range("B3").Value2, IsEmpty(Range("D1").Value2)
End Sub
"#;
        run_workbook_macro(&mut document, sheet, source, "Seed", &[]).unwrap();
        let baseline = document.undo_len();
        let mut runner = WorkbookMacro::load(source).unwrap();
        let mut callbacks = BTreeMap::from([(
            sheet,
            WorkbookMacro::load(
                "Sub Worksheet_Change(ByVal Target As Range)\nDebug.Print Target.Address\nEnd Sub",
            )
            .unwrap(),
        )]);
        let mut runtime = WorkbookEventRuntime::default();
        let output = runtime
            .dispatch(
                &mut document,
                sheet,
                WorkbookExecution::Procedure {
                    runner: &mut runner,
                    procedure: "Fill",
                    form: None,
                    arguments: &mut [],
                },
                &mut callbacks,
                None,
                &mut true,
            )
            .unwrap();
        assert_eq!(
            output.immediate_output,
            [
                "$A$1:$B$3",
                "True\t11\t=C3+1\t0.00\tTrue",
                "$D$1:$D$3",
                "$A$7:$C$7",
                "$A$10:$C$10",
                "=E1+2\t=C8+3\t=A11+4\t11",
                "1",
                "$G$2",
                "55",
                "$I$1:$I$3,$K$1:$K$2",
                "0\tfirst\tsecond",
                "1004",
                "450\tfirst",
            ]
        );
        assert_eq!(document.undo_len(), baseline + 1);
        assert!(document.undo());
        let read_back = run_workbook_macro(&mut document, sheet, source, "ReadBack", &[]).unwrap();
        assert_eq!(read_back.immediate_output, ["True\tclear this\tTrue"]);
    }
}
