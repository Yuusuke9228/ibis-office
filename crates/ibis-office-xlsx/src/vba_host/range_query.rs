// SPDX-License-Identifier: AGPL-3.0-only

use std::sync::Arc;

use ibis_calc::formula::SheetRef;
use ibis_doc_model::{CellRange, CellStyle, Sheet};
use ibis_vba::{HostError, ObjectHandle};

use super::{RangeSheet, RangeView, WorksheetHost};

/// A read-only lookup retains the originating workbook even when slide IDs collide.
pub(super) struct RangeQuery<'a> {
    pub(super) source: RangeSheet,
    pub(super) default_style: Option<&'a CellStyle>,
    pub(super) sheet: &'a Sheet,
    pub(super) workbook_name: Option<&'a str>,
    pub(super) sheet_name: &'a str,
    pub(super) areas: Arc<[CellRange]>,
    pub(super) view: RangeView,
}

impl RangeQuery<'_> {
    pub(super) fn reference(&self) -> SheetRef {
        SheetRef {
            first: self.sheet_name.into(),
            last: None,
            book: self.workbook_name.map(str::to_owned),
            path: None,
        }
    }
}

impl WorksheetHost<'_> {
    pub(super) fn range_query(&self, handle: ObjectHandle) -> Result<RangeQuery<'_>, HostError> {
        if let Some(range) = self.ranges.opened_workbooks.range_query(handle)? {
            return Ok(range);
        }
        let range = self.range(handle)?;
        let model = self.staged.presentation();
        let sheet_name = ibis_doc_model::sheet_calc::worksheet_tabs(model)
            .find_map(|(id, name)| (id == Some(range.worksheet)).then_some(name))
            .ok_or_else(|| HostError::new(1004, "Worksheet is unavailable"))?;
        Ok(RangeQuery {
            source: RangeSheet::Current(range.worksheet),
            default_style: model
                .workbook
                .as_ref()
                .and_then(|book| book.default_style.as_ref()),
            sheet: self.sheet(range.worksheet)?,
            workbook_name: None,
            sheet_name,
            areas: range.areas,
            view: range.view,
        })
    }
}
