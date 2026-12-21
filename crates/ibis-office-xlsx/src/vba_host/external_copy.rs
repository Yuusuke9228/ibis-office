// SPDX-License-Identifier: AGPL-3.0-only

use std::{
    collections::{BTreeMap, BTreeSet},
    path::Path,
    sync::Arc,
};

use ibis_calc::formula::{Expr, rewrite_references};
use ibis_doc_model::{
    CellRange, Command, ExternalBook, ExternalSheet, Presentation, SheetCommand,
    sheet_calc::worksheet_by_id,
};
use ibis_vba::HostError;

use super::{MAX_CELL_TEXT_BYTES, MAX_CELL_WRITES, MAX_RANGE_COMBINATION_CHECKS, WorksheetHost};

pub(super) struct LinkedSource {
    pub(super) book: String,
    pub(super) path: std::path::PathBuf,
    pub(super) sheet: String,
    pub(super) model: Arc<Presentation>,
}

impl LinkedSource {
    pub(super) fn constant_names(&self) -> Option<crate::paste_names::NameSource> {
        let workbook = self.model.workbook.as_ref()?;
        let sheet = workbook.sheet_index(&self.sheet)?;
        let scoped_names: BTreeSet<_> = workbook
            .names
            .iter()
            .filter(|name| name.sheet == Some(sheet))
            .map(|name| name.name.to_lowercase())
            .collect();
        let names = workbook
            .names
            .iter()
            .filter(|name| !name.hidden && !name.name.starts_with("_xlnm."))
            .filter(|name| {
                name.sheet == Some(sheet)
                    || (name.sheet.is_none() && !scoped_names.contains(&name.name.to_lowercase()))
            })
            .filter(|name| {
                ibis_calc::formula::parse(name.formula.trim_start_matches('='))
                    .is_ok_and(|value| is_constant_expression(&value))
            })
            .cloned()
            .collect();
        Some(crate::paste_names::NameSource {
            names,
            sheet_names: workbook
                .sheets
                .iter()
                .map(|sheet| sheet.name.clone())
                .collect(),
            sheet: Some(sheet),
            book: None,
        })
    }
}

fn is_constant_expression(expr: &Expr) -> bool {
    match expr {
        Expr::Number(_) | Expr::Text(_) | Expr::Bool(_) | Expr::Error(_) => true,
        Expr::Binary(_, left, right) => {
            is_constant_expression(left) && is_constant_expression(right)
        }
        Expr::Neg(inner) | Expr::Plus(inner) | Expr::Percent(inner) => {
            is_constant_expression(inner)
        }
        _ => false,
    }
}

#[derive(Default)]
pub(super) struct ExternalRanges(BTreeMap<String, Vec<CellRange>>);

impl ExternalRanges {
    pub(super) fn for_cell_range(sheet: &str, range: CellRange) -> Self {
        Self(BTreeMap::from([(sheet.to_lowercase(), vec![range])]))
    }

    pub(super) fn rewrite_formula(&mut self, formula: &str, source: &LinkedSource) -> String {
        rewrite_references(formula, |reference| {
            let mut reference = reference.clone();
            let Some(sheet) = &mut reference.sheet else {
                return Some(reference);
            };
            if sheet.book.is_some() {
                return Some(reference);
            }
            let ranges = self.0.entry(sheet.first.to_lowercase()).or_default();
            let area = super::corners(
                reference.start.row,
                reference.start.column,
                reference.end.row,
                reference.end.column,
            );
            if ranges.last() != Some(&area) {
                ranges.push(area);
            }
            sheet.book = Some(source.book.clone());
            Some(reference)
        })
    }

    pub(super) fn is_empty(&self) -> bool {
        self.0.is_empty()
    }

    pub(super) fn cache(&self, source: &LinkedSource) -> Result<Vec<ExternalSheet>, HostError> {
        let workbook = source
            .model
            .workbook
            .as_ref()
            .ok_or_else(|| HostError::new(1004, "Copied workbook is unavailable"))?;
        let mut work = 0;
        let mut text_bytes = 0;
        let mut cached_count = 0;
        let mut cached = Vec::new();
        for (name, ranges) in &self.0 {
            let tab = workbook
                .sheet_index(name)
                .and_then(|index| workbook.sheets.get(index))
                .ok_or_else(|| {
                    HostError::new(1004, "Copied formula refers to an unavailable worksheet")
                })?;
            let sheet = tab
                .worksheet_id()
                .and_then(|id| worksheet_by_id(&source.model, id))
                .ok_or_else(|| {
                    HostError::new(1004, "Copied formula refers to an unavailable worksheet")
                })?;
            let mut cells = BTreeMap::new();
            for range in ranges {
                let start = sheet
                    .cells
                    .partition_point(|cell| cell.row < range.first_row);
                for cell in sheet
                    .cells
                    .iter()
                    .skip(start)
                    .take_while(|cell| cell.row <= range.last_row)
                {
                    work += 1;
                    if work > MAX_RANGE_COMBINATION_CHECKS {
                        return Err(HostError::new(
                            28,
                            "Copied workbook reference budget exceeded",
                        ));
                    }
                    if !range.contains_cell(cell.row, cell.column) || cell.value.is_empty() {
                        continue;
                    }
                    let key = (cell.row, cell.column);
                    if cells.contains_key(&key) {
                        continue;
                    }
                    if let ibis_doc_model::CellValue::Text(text) = &cell.value {
                        text_bytes += text.len();
                        if text_bytes > MAX_CELL_TEXT_BYTES {
                            return Err(HostError::new(
                                14,
                                "Copied workbook reference text budget exceeded",
                            ));
                        }
                    }
                    cached_count += 1;
                    if cached_count > MAX_CELL_WRITES {
                        return Err(HostError::new(
                            28,
                            "Copied workbook reference budget exceeded",
                        ));
                    }
                    cells.insert(key, cell.value.clone());
                }
            }
            cached.push(ExternalSheet {
                name: tab.name.clone(),
                cells,
            });
        }
        Ok(cached)
    }
}

impl WorksheetHost<'_> {
    pub(super) fn plan_copied_names(
        &self,
        worksheet: ibis_doc_model::SlideId,
        source: &crate::paste_names::NameSource,
        formulas: &[String],
        available_text: usize,
    ) -> Result<(Vec<Command>, usize), HostError> {
        let workbook = self
            .staged
            .presentation()
            .workbook
            .as_ref()
            .ok_or_else(|| HostError::new(1004, "Workbook is unavailable"))?;
        let index = self.workbook_sheet_index(worksheet)?;
        let sheet_names = workbook
            .sheets
            .iter()
            .map(|sheet| sheet.name.clone())
            .collect::<Vec<_>>();
        let imported = crate::paste_names::names_to_bring(
            source,
            formulas,
            &workbook.names,
            &sheet_names,
            index,
            false,
            &[],
        );
        let differs = |name: &String| {
            let source = source
                .names
                .iter()
                .find(|item| item.name.eq_ignore_ascii_case(name));
            let target = workbook
                .names
                .iter()
                .filter(|item| {
                    item.name.eq_ignore_ascii_case(name)
                        && (item.sheet.is_none() || item.sheet == Some(index))
                })
                .max_by_key(|item| item.sheet.is_some());
            source
                .zip(target)
                .is_none_or(|(source, target)| source.formula != target.formula)
        };
        if self.display_alerts && imported.conflicts.iter().any(differs) {
            return Err(HostError::new(
                1004,
                "A copied defined name already exists in the destination workbook",
            ));
        }
        let text_bytes = imported
            .names
            .iter()
            .map(|(name, _, formula)| name.len().saturating_add(formula.len()))
            .fold(0_usize, usize::saturating_add);
        if text_bytes > available_text {
            return Err(HostError::new(
                14,
                "Copied defined names exceed the text budget",
            ));
        }
        let commands = imported
            .names
            .into_iter()
            .map(|(name, sheet, formula)| {
                Command::Sheet(SheetCommand::SetName {
                    name,
                    sheet,
                    formula: Some(formula),
                })
            })
            .collect();
        Ok((commands, text_bytes))
    }

    pub(super) fn plan_external_cache(
        &self,
        source: &LinkedSource,
        ranges: &ExternalRanges,
        cached: Vec<ExternalSheet>,
    ) -> Result<Option<Command>, HostError> {
        let workbook = self
            .staged
            .presentation()
            .workbook
            .as_ref()
            .ok_or_else(|| HostError::new(1004, "Workbook is unavailable"))?;
        if let Some((index, existing)) =
            workbook
                .external_books
                .iter()
                .enumerate()
                .find(|(_, existing)| {
                    !existing.broken && existing.name.eq_ignore_ascii_case(&source.book)
                })
        {
            let folder = self
                .book_path
                .as_deref()
                .and_then(|path| Path::new(path).parent());
            let path = ibis_formats::link_path(&existing.path, folder);
            if path.as_deref() != Some(source.path.as_path()) {
                return Err(HostError::new(
                    1004,
                    "Another linked workbook has the same name",
                ));
            }
            let mut sheets = existing.sheets.clone();
            for fresh in cached {
                if let Some(sheet) = sheets
                    .iter_mut()
                    .find(|sheet| sheet.name.eq_ignore_ascii_case(&fresh.name))
                {
                    if let Some(affected) = ranges.0.get(&fresh.name.to_lowercase()) {
                        sheet.cells.retain(|&(row, column), _| {
                            !affected
                                .iter()
                                .any(|range| range.contains_cell(row, column))
                        });
                    }
                    sheet.cells.extend(fresh.cells);
                } else {
                    sheets.push(fresh);
                }
            }
            return Ok((sheets != existing.sheets)
                .then(|| Command::Sheet(SheetCommand::RefreshExternalBook { index, sheets })));
        }
        Ok(Some(Command::Sheet(SheetCommand::AddExternalBook {
            book: ExternalBook {
                name: source.book.clone(),
                path: source.path.to_string_lossy().into_owned(),
                sheets: cached,
                broken: false,
            },
        })))
    }
}

pub(super) fn transferable_formula(
    expr: &Expr,
    qualify_sheets: bool,
    known_name: &impl Fn(&str) -> bool,
) -> bool {
    match expr {
        Expr::Number(_) | Expr::Text(_) | Expr::Bool(_) | Expr::Error(_) | Expr::Missing => true,
        Expr::Ref(area) => area
            .sheet
            .as_ref()
            .is_none_or(|sheet| qualify_sheets && sheet.book.is_none() && sheet.last.is_none()),
        Expr::Name { sheet: None, name } => known_name(name),
        Expr::Name { .. } | Expr::Structured { .. } | Expr::Invoke { .. } => false,
        Expr::Array(rows) => rows
            .iter()
            .flatten()
            .all(|expr| transferable_formula(expr, qualify_sheets, known_name)),
        Expr::Call { name, args } => {
            ibis_calc::functions::table::function_info(name).is_some()
                && args
                    .iter()
                    .all(|expr| transferable_formula(expr, qualify_sheets, known_name))
        }
        Expr::Union(areas) => areas
            .iter()
            .all(|expr| transferable_formula(expr, qualify_sheets, known_name)),
        Expr::Neg(inner)
        | Expr::Plus(inner)
        | Expr::Percent(inner)
        | Expr::Implicit(inner)
        | Expr::Spill(inner) => transferable_formula(inner, qualify_sheets, known_name),
        Expr::Binary(_, left, right) | Expr::Range(left, right) | Expr::Intersect(left, right) => {
            transferable_formula(left, qualify_sheets, known_name)
                && transferable_formula(right, qualify_sheets, known_name)
        }
    }
}
