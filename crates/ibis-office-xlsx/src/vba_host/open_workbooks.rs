// SPDX-License-Identifier: AGPL-3.0-only

use std::path::{Path, PathBuf};
use std::sync::Arc;

use ibis_doc_model::{CellRange, Presentation, Sheet, SlideId};
use ibis_vba::{HostError, ObjectHandle, Value};

use super::list_objects::parts::{self, Kind as TablePart, PartValue};
use super::range_notes::{self, NoteKey};
use super::range_format::{RangeFormat, RangeStyleProperty, read_range_format, read_range_style};
use super::defined_names::{
    name_formula, name_item, names_indices, qualified_name, range_name_in_scope,
    resolve_name_range, unknown_name,
};
use super::{
    APPLICATION_OBJECT, MAX_COLUMN, MAX_RANGE_AREAS, MAX_ROW, RangeView, XL_CREATOR_CODE, address_flag,
    adjusted_range, cell_range_item, corners, excel_index, format_range_address, formula_local,
    parse_range_at, range_axis_selection, range_count, range_end_cell, range_geometry_argument,
    read_range_values, workbook_input, worksheet_used_range, worksheet_visibility,
};

const BASE: u64 = 1 << 37;
const MAX_OBJECTS: usize = 8192;
const MAX_BOOKS: usize = 8;
const MAX_BOOK_BYTES: u64 = 32 * 1024 * 1024;

#[derive(Default)]
pub(super) struct ReadSettings {
    pub(super) formula: Option<formula_local::Separators>,
    pub(super) numeric: Option<ibis_calc::numfmt::NumberSeparators>,
    pub(super) number_format: Option<super::number_format_local::Notation>,
}

pub(super) const OPEN_PARAMETERS: &[&str] = &[
    "filename",
    "updatelinks",
    "readonly",
    "format",
    "password",
    "writerespassword",
    "ignorereadonlyrecommended",
    "origin",
    "delimiter",
    "editable",
    "notify",
    "converter",
    "addtomru",
    "local",
    "corruptload",
];
pub(super) const CLOSE_PARAMETERS: &[&str] = &["savechanges", "filename", "routeworkbook"];
pub(super) const OPEN_TEXT_PARAMETERS: &[&str] = &[
    "filename",
    "origin",
    "startrow",
    "datatype",
    "textqualifier",
    "consecutivedelimiter",
    "tab",
    "semicolon",
    "comma",
    "space",
    "other",
    "otherchar",
    "fieldinfo",
    "textvisuallayout",
    "decimalseparator",
    "thousandsseparator",
    "trailingminusnumbers",
    "local",
];
const XL_CSV: i32 = 6;
const XL_CURRENT_PLATFORM_TEXT: i32 = -4158;

/// How a text file becomes the sheet of a workbook: its records, read as typed cell input.
struct TextImport {
    format: i32,
    encoding: ImportEncoding,
    split: crate::text_columns::Split,
    start: usize,
    fields: std::collections::BTreeMap<usize, crate::import_text::ColumnType>,
    numbers: Option<ibis_calc::input::ImportNumberOptions>,
}

#[path = "open_workbooks/encoding.rs"]
mod encoding;
use encoding::{ImportEncoding, decode_text, open_text_encoding};

fn text_workbook(bytes: &[u8], path: &Path, import: &TextImport) -> Result<Vec<u8>, HostError> {
    use crate::{import_text::ColumnType, text_columns::Split};
    use ibis_calc::input::{Typed, parse_date_in_order, parse_imported, parse_imported_with_numbers};
    use ibis_doc_model::CellValue;
    let failed = |error: ibis_formats::Error| HostError::new(1004, error.to_string());
    let text = decode_text(bytes, &import.encoding)?;
    if text.len() > super::MAX_CELL_TEXT_BYTES || text.contains('\0') {
        return Err(HostError::new(1004, "Invalid or oversized text workbook"));
    }
    let mut rows = Vec::new();
    let mut columns = Vec::new();
    let mut count = 0usize;
    let types: Vec<_> = import.fields.values().copied().collect();
    let mut append = |parts: Vec<String>| -> Result<(), HostError> {
        count += parts.len();
        if count > super::MAX_RANGE_INSPECT_CELLS as usize || parts.len() > MAX_COLUMN as usize + 1 {
            return Err(HostError::new(1004, "Text workbook exceeds import limits"));
        }
        let mut row = Vec::new();
        for (index, part) in parts.into_iter().enumerate() {
            // OpenText sorts sparse FieldInfo pairs and applies them consecutively.
            // Range.TextToColumns has a separate positional mapping.
            let kind = types.get(index).copied().unwrap_or(ColumnType::Standard);
            if kind == ColumnType::Skip {
                continue;
            }
            if part.encode_utf16().take(32768).count() > 32767 {
                return Err(HostError::new(1004, "Imported field exceeds the cell text limit"));
            }
            if row.len() == columns.len() {
                columns.push(kind);
            }
            row.push(part);
        }
        rows.push(row);
        Ok(())
    };
    match &import.split {
        Split::Fixed(breaks) => {
            let detected;
            let breaks = if breaks.is_empty() && import.fields.is_empty() {
                detected = ibis_formats::csv::detect_fixed_breaks(&text, import.start);
                &detected
            } else { breaks };
            for line in text.lines().skip(import.start - 1) {
                append(ibis_formats::csv::split_fixed(line, breaks))?;
            }
        }
        Split::Delimited { delimiters, consecutive, quote } => {
            let mut fields = Vec::new();
            let mut field = String::new();
            let mut chars = text.chars().peekable();
            let mut quoted = false;
            let mut separator = false;
            let mut record = 1;
            let mut pending = false;
            while let Some(c) = chars.next() {
                pending = true;
                if Some(c) == *quote && (quoted || field.is_empty()) {
                    if quoted && chars.peek() == Some(&c) {
                        field.push(c);
                        chars.next();
                    } else {
                        quoted = !quoted;
                    }
                } else if !quoted && matches!(c, '\n' | '\r') {
                    if c == '\r' && chars.peek() == Some(&'\n') { chars.next(); }
                    fields.push(std::mem::take(&mut field));
                    if record >= import.start { append(std::mem::take(&mut fields))?; }
                    fields.clear();
                    record += 1;
                    pending = false;
                } else if !quoted && delimiters.contains(&c) {
                    if !separator || !consecutive {
                        if fields.len() >= MAX_COLUMN as usize {
                            return Err(HostError::new(1004, "Too many imported columns"));
                        }
                        fields.push(std::mem::take(&mut field));
                    }
                    separator = true;
                    continue;
                } else {
                    field.push(c);
                }
                separator = false;
            }
            if pending && record >= import.start {
                fields.push(field);
                append(fields)?;
            }
        }
    }
    let stem = path.file_stem().and_then(|value| value.to_str()).unwrap_or("Sheet1");
    let sheet: String = stem.chars().filter(|c| !matches!(c, ':' | '\\' | '/' | '?' | '*' | '[' | ']')).take(31).collect();
    ibis_formats::csv::workbook_from_records(&rows, if sheet.is_empty() { "Sheet1" } else { &sheet }, None, |column, field| {
        match columns[column] {
            ColumnType::Text => Typed::Value(CellValue::Text(field.into()), Some("@")),
            ColumnType::Date(order) => parse_date_in_order(field, order, false)
                .map_or_else(|| Typed::Value(CellValue::Text(field.into()), Some("@")),
                    |serial| Typed::Value(CellValue::Number(serial), Some("yyyy/m/d"))),
            _ => import.numbers.map_or_else(|| parse_imported(field, false),
                |numbers| parse_imported_with_numbers(field, false, numbers)),
        }
    }).map_err(failed)
}

fn text_delimiter(value: &Value) -> Result<char, HostError> {
    match value {
        Value::Text(text) => text.chars().next().ok_or_else(|| HostError::new(1004, "The delimiter character is empty")),
        _ => Err(HostError::new(13, "The delimiter must be a string")),
    }
}

#[derive(Default)]
pub(super) struct OpenWorkbooks {
    pub(super) active: Option<ObjectHandle>,
    books: Vec<(ObjectHandle, OpenBook)>,
    next_book: usize,
    linked_formulas: bool,
    handles: Vec<(ObjectHandle, ObjectKind)>,
}

pub(super) struct CopySource<'a> {
    pub(super) worksheet: SlideId,
    pub(super) sheet: &'a Sheet,
    pub(super) area: CellRange,
    pub(super) book_name: &'a str,
    pub(super) path: &'a Path,
    pub(super) sheet_name: &'a str,
    pub(super) model: Arc<Presentation>,
}

struct OpenBook {
    identity: Arc<()>,
    previous: Option<ObjectHandle>,
    // Only Workbooks.Add creates an editable, unsaved in-memory document.
    temporary: bool,
    modified: bool,
    active_tab: Option<usize>,
    // VBA can activate a hidden sheet while the workbook window stays on a visible tab.
    window_tab: Option<usize>,
    selections: std::collections::BTreeMap<usize, super::WorkbookSelection>,
    path: PathBuf,
    name: String,
    model: Arc<Presentation>,
    file_format: Result<i32, HostError>,
    code_name: Result<Option<String>, HostError>,
    worksheet_codes: Result<std::collections::BTreeMap<SlideId, String>, HostError>,
}

#[derive(Clone, PartialEq, Eq)]
enum ObjectKind {
    Workbook,
    Sheets,
    Worksheets,
    Worksheet(usize),
    Protection(usize),
    PageSetup(usize),
    Graphic(usize, usize),
    PrintPage(usize, super::page_setup::PrintedPage, Option<(bool, usize)>),
    Hyperlinks(usize, ObjectHandle),
    Hyperlink(usize, CellRange),
    ListObjects(usize),
    ListObject(usize, usize),
    Part(usize, usize, TablePart),
    Comments(usize),
    Comment(usize, NoteKey),
    Validation(ObjectHandle),
    DisplayFormat(ObjectHandle),
    Format(ObjectHandle, RangeFormat),
    Borders(super::Borders),
    Names(Option<usize>),
    Name(usize),
    Areas(ObjectHandle),
    Range(usize, Arc<[CellRange]>, RangeView),
}

impl ObjectKind {
    // Collection positions move, but already issued worksheet and child
    // handles must continue to refer to the original sheet.
    fn insert_tabs(&mut self, at: usize, count: usize) {
        let index = match self {
            Self::Worksheet(i) | Self::Protection(i) | Self::PageSetup(i)
            | Self::Graphic(i, _) | Self::PrintPage(i, ..) | Self::Hyperlinks(i, _)
            | Self::Hyperlink(i, _) | Self::ListObjects(i) | Self::ListObject(i, _)
            | Self::Part(i, ..) | Self::Comments(i) | Self::Comment(i, _)
            | Self::Names(Some(i)) | Self::Range(i, ..) => i,
            Self::Workbook | Self::Sheets | Self::Worksheets | Self::Names(None)
            | Self::Name(_) | Self::Validation(_) | Self::DisplayFormat(_)
            | Self::Format(..) | Self::Borders(_) | Self::Areas(_) => return,
        };
        if *index >= at {
            *index += count;
        }
    }

    fn class(&self) -> &'static str {
        match self {
            Self::Workbook => "Workbook",
            Self::Sheets => "Sheets",
            Self::Worksheets => "Worksheets",
            Self::Worksheet(_) => "Worksheet",
            Self::Protection(_) => "Protection",
            Self::PageSetup(_) => "PageSetup",
            Self::Graphic(..) => "Graphic",
            Self::PrintPage(_, _, None) => "Page",
            Self::PrintPage(_, _, Some(_)) => "HeaderFooter",
            Self::Hyperlinks(..) => "Hyperlinks",
            Self::Hyperlink(..) => "Hyperlink",
            Self::ListObjects(_) => "ListObjects",
            Self::ListObject(..) => "ListObject",
            Self::Part(_, _, part) => part.class(),
            Self::Comments(_) => "Comments",
            Self::Comment(..) => "Comment",
            Self::Validation(_) => "Validation",
            Self::DisplayFormat(_) => "DisplayFormat",
            Self::Format(_, kind) => kind.name(),
            Self::Borders(borders) => borders.name(),
            Self::Names(_) => "Names",
            Self::Name(_) => "Name",
            Self::Areas(_) => "Areas",
            Self::Range(..) => "Range",
        }
    }
}

impl OpenWorkbooks {
    pub(super) fn handles(&self) -> impl Iterator<Item = ObjectHandle> + '_ {
        self.books.iter().map(|(handle, _)| *handle)
    }

    pub(super) fn named(&self, name: &str) -> Option<ObjectHandle> {
        let name = name.to_lowercase();
        self.books
            .iter()
            .find_map(|(handle, book)| (book.name.to_lowercase() == name).then_some(*handle))
    }

    pub(super) fn attach_open_workbooks<'a>(&'a self, book: &mut ibis_doc_model::sheet_calc::BookView<'a>) {
        for (_, opened) in &self.books {
            book.attach_open_workbook(&opened.name, &opened.path, &opened.model);
        }
    }

    pub(super) fn evaluated_range(
        &mut self,
        workbook: &str,
        worksheet: usize,
        ranges: Vec<CellRange>,
    ) -> Result<Option<Value>, HostError> {
        let book = self.named(workbook).ok_or_else(closed)?;
        self.combined_range(book, worksheet, ranges.into()).map(Some)
    }

    fn evaluate_in_workbook(
        &mut self,
        book: ObjectHandle,
        worksheet: usize,
        expr: &ibis_calc::formula::Expr,
    ) -> Result<Option<Value>, HostError> {
        use ibis_calc::eval::{Ctx, Stored, Value as CalcValue};
        use ibis_doc_model::{CellError, sheet_calc::BookView};

        let opened = self.book(book)?;
        let mut model = BookView::new(&opened.model);
        self.attach_open_workbooks(&mut model);
        let mut context = Ctx::new(&model, &Stored, worksheet, 0, 0);
        let result = context.eval(expr);
        if context.unsupported || context.image.is_some() {
            return super::evaluate::evaluate_error(CellError::Name);
        }
        if let CalcValue::Ref(areas) = result {
            let Some(first) = areas.first() else {
                return super::evaluate::evaluate_error(CellError::Null);
            };
            if areas.len() > MAX_RANGE_AREAS
                || areas.iter().any(|area| area.sheet != first.sheet || area.last_sheet != first.sheet)
            {
                return super::evaluate::evaluate_error(CellError::Ref);
            }
            let sheet_index = first.sheet;
            let areas = areas.iter().map(|area| {
                corners(area.first_row, area.first_column, area.last_row, area.last_column)
            }).collect::<Vec<_>>();
            if let Some((workbook, worksheet)) = model.open_workbook_sheet(sheet_index) {
                let workbook = workbook.to_owned();
                return self.evaluated_range(&workbook, worksheet, areas);
            }
            if sheet(opened, sheet_index).is_err() {
                return super::evaluate::evaluate_error(CellError::Ref);
            }
            self.register(book, cell_range(sheet_index, areas.into())).map(Some)
        } else {
            super::evaluate::evaluate_scalar(result)
        }
    }

    pub(super) fn existing_path(
        &self,
        workbook_path: Option<&str>,
        path: &str,
    ) -> Option<ObjectHandle> {
        if self.books.is_empty() {
            return None;
        }
        let qualified = workbook_input::qualified_path(workbook_path, path).ok()?;
        self.books.iter().find_map(|(handle, book)| {
            let same = if cfg!(windows) {
                book.path.to_string_lossy().to_lowercase()
                    == qualified.to_string_lossy().to_lowercase()
            } else {
                book.path == qualified
            };
            same.then_some(*handle)
        })
    }

    pub(super) fn open(
        &mut self,
        workbook_path: Option<&str>,
        arguments: &[Value],
        ansi_code_page: u16,
    ) -> Result<Value, HostError> {
        if arguments.len() > OPEN_PARAMETERS.len() {
            return Err(HostError::new(450, "Too many Workbooks.Open arguments"));
        }
        let name = match arguments.first() {
            None | Some(Value::Missing) => return Err(HostError::new(449, "FileName is required")),
            Some(Value::Text(name)) => name,
            _ => return Err(HostError::new(13, "FileName must be a string")),
        };
        let extension = Path::new(name).extension().and_then(|value| value.to_str());
        let text_format = extension.and_then(|value| match value.to_ascii_lowercase().as_str() {
            "csv" => Some(XL_CSV),
            "txt" | "prn" | "tsv" => Some(XL_CURRENT_PLATFORM_TEXT),
            _ => None,
        });
        let template = extension.is_some_and(|value| {
            value.eq_ignore_ascii_case("xltx") || value.eq_ignore_ascii_case("xltm")
        });
        if template {
            if !address_flag(arguments.get(9), false)? {
                return Err(HostError::new(1004, "Opening a template requires Editable:=True"));
            }
        } else if text_format.is_none() && !extension.is_some_and(|value| {
            value.eq_ignore_ascii_case("xlsx") || value.eq_ignore_ascii_case("xlsm")
        }) {
            return Err(HostError::new(1004, "Expected an Excel workbook or template package"));
        }
        if !matches!(range_geometry_argument(arguments.get(1))?, None | Some(0))
            || !address_flag(arguments.get(2), true)?
        {
            return Err(HostError::new(
                1004,
                "Workbooks.Open requires read-only access with no link updates",
            ));
        }
        // Format: 1 tabs, 2 commas, 3 spaces, 4 semicolons, 5 none, 6 the Delimiter character.
        let mut delimiter = text_format.map(|format| if format == XL_CSV { ',' } else { '\t' });
        for (index, value) in arguments.iter().enumerate().skip(3) {
            match (index, value) {
                (_, Value::Missing) => {}
                (3, _) if text_format.is_some() => {
                    delimiter = match range_geometry_argument(Some(value))? {
                        Some(1) => Some('\t'),
                        Some(2) => Some(','),
                        Some(3) => Some(' '),
                        Some(4) => Some(';'),
                        Some(5) => Some('\0'),
                        Some(6) => match arguments.get(8) {
                            Some(delimiter @ Value::Text(_)) => Some(text_delimiter(delimiter)?),
                            _ => return Err(HostError::new(1004, "Format 6 requires a Delimiter character")),
                        },
                        _ => return Err(HostError::new(1004, "Invalid text file Format")),
                    };
                }
                (7, _) if text_format.is_some() => {}
                (8, _) if text_format.is_some() => {
                    text_delimiter(value)?;
                }
                (6, _) => {
                    address_flag(Some(value), false)?;
                }
                (9, _) if template => {}
                (9 | 10 | 12 | 13, _) if !address_flag(Some(value), false)? => {}
                (14, _) if range_geometry_argument(Some(value))? == Some(0) => {}
                _ => {
                    return Err(HostError::new(
                        1004,
                        format!(
                            "Unsupported Workbooks.Open option {}",
                            OPEN_PARAMETERS[index]
                        ),
                    ));
                }
            }
        }
        let import = if let Some(format) = text_format {
            Some(TextImport {
                format,
                encoding: encoding::open_encoding(arguments.get(7), ansi_code_page)?,
                split: crate::text_columns::Split::Delimited {
                    delimiters: delimiter.into_iter().collect(), quote: Some('"'), consecutive: false,
                },
                start: 1,
                fields: Default::default(),
                numbers: None,
            })
        } else { None };
        self.open_file(workbook_path, name, template, import)
    }

    /// `Workbooks.OpenText`: a delimited or fixed-width text file as a new read-only workbook of one sheet.
    pub(super) fn open_text(
        &mut self,
        workbook_path: Option<&str>,
        arguments: &[Value],
        ansi_code_page: u16,
        local_numbers: Option<ibis_calc::input::ImportNumberOptions>,
    ) -> Result<Value, HostError> {
        if arguments.len() > OPEN_TEXT_PARAMETERS.len() {
            return Err(HostError::new(450, "Too many Workbooks.OpenText arguments"));
        }
        let present = |index: usize| arguments.get(index).filter(|value| **value != Value::Missing);
        let name = match present(0) {
            None => return Err(HostError::new(449, "FileName is required")),
            Some(Value::Text(name)) => name,
            _ => return Err(HostError::new(13, "FileName must be a string")),
        };
        let start_row = match range_geometry_argument(present(2))? {
            None => 1,
            Some(row @ 1..=1_048_576) => row as usize,
            Some(_) => return Err(HostError::new(1004, "Invalid StartRow")),
        };
        let fixed = match range_geometry_argument(present(3))? {
            None | Some(1) => false,
            Some(2) => true,
            Some(_) => return Err(HostError::new(1004, "Invalid DataType")),
        };
        use super::range_text_columns;
        use crate::text_columns::Split;
        let fields = range_text_columns::field_info(present(12), fixed, false)?;
        let split = if fixed {
            if fields.first_key_value().is_some_and(|(&position, _)| position != 0) {
                return Err(HostError::new(1004, "Fixed-width FieldInfo must start at zero"));
            }
            Split::Fixed(fields.keys().skip(1).copied().collect())
        } else {
            let mut split = range_text_columns::delimited(arguments.get(2..).unwrap_or_default())?;
            if let Split::Delimited { delimiters, .. } = &mut split
                && delimiters.is_empty() && (6..=10).all(|index| present(index).is_none())
            {
                delimiters.push('\t');
            }
            split
        };
        if !matches!(range_geometry_argument(present(13))?, None | Some(1 | 2)) {
            return Err(HostError::new(1004, "Invalid OpenText layout"));
        }
        let numbers = range_text_columns::number_options(arguments.get(3..).unwrap_or_default(), local_numbers)?;
        let encoding = open_text_encoding(present(1), ansi_code_page)?;
        let format = if Path::new(name).extension().is_some_and(|value| value.eq_ignore_ascii_case("csv")) {
            XL_CSV
        } else {
            XL_CURRENT_PLATFORM_TEXT
        };
        self.open_file(workbook_path, name, false, Some(TextImport {
            format, split, fields, start: start_row, numbers, encoding,
        }))
    }

    fn open_file(
        &mut self,
        workbook_path: Option<&str>,
        name: &str,
        template: bool,
        import: Option<TextImport>,
    ) -> Result<Value, HostError> {
        let path = workbook_input::qualified_path(workbook_path, name)?;
        if self.books.iter().any(|(_, book)| book.path == path) {
            return Err(HostError::new(1004, "Workbook is already open"));
        }
        let name = path
            .file_name()
            .and_then(|value| value.to_str())
            .ok_or_else(|| HostError::new(1004, "Workbook name is unavailable"))?
            .to_owned();
        if self.named(&name).is_some()
            || workbook_path
                .and_then(|path| Path::new(path).file_name())
                .is_some_and(|current| {
                    current.to_string_lossy().to_lowercase() == name.to_lowercase()
                })
        {
            return Err(HostError::new(
                1004,
                "A workbook with the same name is already open",
            ));
        }
        if self.books.len() == MAX_BOOKS {
            return Err(HostError::new(28, "Too many VBA workbooks are open"));
        }
        let (path, bytes) =
            workbook_input::read_sibling(workbook_path, &path.to_string_lossy(), MAX_BOOK_BYTES)?;
        let bytes = match &import {
            Some(import) => text_workbook(&bytes, &path, import)?,
            None => bytes,
        };
        // Open only OOXML packages here. Text import and legacy converters have distinct options.
        if !bytes.starts_with(b"PK\x03\x04") {
            return Err(HostError::new(
                1004,
                "The file is not an Excel workbook package",
            ));
        }
        let opened =
            ibis_formats::open(bytes).map_err(|error| HostError::new(1004, error.to_string()))?;
        if opened.source.kind() != ibis_formats::Kind::Workbook
            || opened.presentation.workbook.is_none()
        {
            return Err(HostError::new(1004, "The file is not an Excel workbook"));
        }
        let file_format = match &import {
            Some(import) => Ok(import.format),
            None => workbook_input::file_format(Some(&opened.source)),
        };
        if template && !matches!(&file_format, Ok(53 | 54)) {
            return Err(HostError::new(1004, "The file is not an Excel template"));
        }
        let object = self.next_handle()?;
        self.handles.push((object, ObjectKind::Workbook));
        self.books.push((
            object,
            OpenBook {
                identity: Arc::new(()),
                previous: self.active,
                temporary: false,
                modified: false,
                active_tab: None, window_tab: None,
                selections: Default::default(),
                path,
                name,
                file_format,
                code_name: opened.source.workbook_vba_code_name()
                    .map_err(|error| HostError::new(1004, error.to_string())),
                worksheet_codes: opened.source.worksheet_vba_code_names()
                    .map(|names| names.into_iter().collect())
                    .map_err(|error| HostError::new(1004, error.to_string())),
                model: Arc::new(opened.presentation),
            },
        ));
        if import.is_some() {
            self.active = Some(object);
        }
        Ok(Value::Object(object))
    }

    pub(super) fn add(&mut self, current: &str, args: &[Value]) -> Result<Option<Value>, HostError> {
        if args.len() > 1 { return Err(HostError::new(450, "Add takes at most one template")); }
        if !matches!(range_geometry_argument(args.first())?, None | Some(-4167)) {
            return Err(HostError::new(1004, "Only a worksheet template is supported"));
        }
        if self.books.len() >= MAX_BOOKS {
            return Err(HostError::new(28, "Too many VBA workbooks are open"));
        }
        let object = self.next_handle()?;
        let name = loop {
            self.next_book += 1;
            let candidate = format!("Book{}", self.next_book);
            if !candidate.eq_ignore_ascii_case(current) && self.named(&candidate).is_none() {
                break candidate;
            }
        };
        let bytes = ibis_formats::blank_file(ibis_formats::Kind::Workbook)
            .map_err(|error| HostError::new(1004, error.to_string()))?;
        let opened = ibis_formats::open(bytes).map_err(|error| HostError::new(1004, error.to_string()))?;
        self.handles.push((object, ObjectKind::Workbook));
        self.books.push((object, OpenBook {
            identity: Arc::new(()),
            previous: self.active,
            temporary: true, modified: false, active_tab: None, window_tab: None, selections: Default::default(),
            path: PathBuf::from(&name), name, file_format: Ok(51), code_name: Ok(None),
            worksheet_codes: Ok(Default::default()), model: Arc::new(opened.presentation),
        }));
        self.active = Some(object);
        Ok(Some(Value::Object(object)))
    }

    pub(super) fn class(&self, handle: ObjectHandle) -> Option<&'static str> {
        self.object(handle).map(|(_, kind)| kind.class())
    }

    pub(super) fn paste_target(&self, handle: ObjectHandle) -> Result<(ObjectHandle, SlideId, &ibis_doc_model::Sheet, Arc<[CellRange]>), HostError> {
        let (book, kind) = self.object(handle).ok_or_else(closed)?;
        let ObjectKind::Range(index, areas, view) = kind else {
            return Err(HostError::new(13, "Expected a Range destination"));
        };
        if *view == RangeView::Areas {
            return Err(HostError::new(13, "Expected a Range destination"));
        }
        let state = self.book(*book)?;
        if !state.temporary {
            return Err(self.read_only(handle));
        }
        let id = state.model.workbook.as_ref().and_then(|w| w.sheets.get(*index))
            .and_then(|tab| tab.worksheet_id()).ok_or_else(closed)?;
        Ok((*book, id, sheet(state, *index)?, Arc::clone(areas)))
    }

    pub(super) fn copy_source(&self, handle: ObjectHandle) -> Result<CopySource<'_>, HostError> {
        let (book, kind) = self.object(handle).ok_or_else(closed)?;
        let ObjectKind::Range(index, areas, _) = kind else {
            return Err(HostError::new(13, "Range.Copy requires a Range"));
        };
        let [area] = areas.as_ref() else {
            return Err(HostError::new(1004, "Range.Copy requires contiguous source cells"));
        };
        let book = self.book(*book)?;
        let tab = book.model.workbook.as_ref().and_then(|workbook| workbook.sheets.get(*index))
            .ok_or_else(|| HostError::new(1004, "Worksheet is unavailable"))?;
        let worksheet = tab.worksheet_id().ok_or_else(|| HostError::new(1004, "Worksheet is unavailable"))?;
        Ok(CopySource {
            worksheet,
            sheet: sheet(book, *index)?,
            area: *area,
            book_name: &book.name,
            path: &book.path,
            sheet_name: &tab.name,
            model: Arc::clone(&book.model),
        })
    }

    pub(super) fn range_query(
        &self,
        handle: ObjectHandle,
    ) -> Result<Option<super::range_query::RangeQuery<'_>>, HostError> {
        let Some((book, ObjectKind::Range(index, areas, view))) = self.object(handle) else {
            return Ok(None);
        };
        let opened = self.book(*book)?;
        let sheet = sheet(opened, *index)?;
        let model = opened.model.workbook.as_deref().expect("validated at open");
        Ok(Some(super::range_query::RangeQuery {
            source: super::RangeSheet::OpenWorkbook { book: *book, index: *index },
            default_style: model.default_style.as_ref(),
            sheet,
            sheet_name: &model.sheets[*index].name,
            workbook_name: Some(&opened.name),
            areas: Arc::clone(areas),
            view: *view,
        }))
    }

    pub(super) fn combined_range(
        &mut self,
        book: ObjectHandle,
        index: usize,
        areas: Arc<[CellRange]>,
    ) -> Result<Value, HostError> {
        self.register(book, cell_range(index, areas))
    }

    pub(super) fn range_dimension(
        &self,
        handle: ObjectHandle,
        name: &str,
        arguments: &[Value],
        work: usize,
    ) -> Result<(Option<Value>, usize), HostError> {
        use ibis_doc_model::sheet_command::Axis;
        use super::axis_visibility::{measure_axis_points, measure_axis_size};

        let (book, kind) = self.object(handle).ok_or_else(closed)?;
        let ObjectKind::Range(index, areas, _) = kind else { return Ok((None, work)) };
        if !arguments.is_empty() {
            return Err(HostError::new(450, "Range dimensions take no arguments"));
        }
        let book = self.book(*book)?;
        let sheet = sheet(book, *index)?;
        let axis = if matches!(name, "height" | "top" | "rowheight" | "usestandardheight") {
            Axis::Rows
        } else {
            Axis::Columns
        };
        let (value, work) = if matches!(name, "height" | "width" | "top" | "left") {
            measure_axis_points(sheet, areas[0], axis, matches!(name, "top" | "left"), work)?
        } else {
            measure_axis_size(
                &book.model, sheet, areas, axis,
                matches!(name, "usestandardheight" | "usestandardwidth"), work,
            )?
        };
        Ok((Some(value), work))
    }

    pub(super) fn read_only(&self, handle: ObjectHandle) -> HostError {
        self.object(handle)
            .and_then(|(book, _)| self.book(*book).ok())
            .map_or_else(closed, |_| {
                HostError::new(1004, "This VBA workbook is open as a read-only snapshot")
            })
    }

    pub(super) fn range_owner(&self, handle: ObjectHandle) -> Option<std::sync::Weak<()>> {
        let (book, ObjectKind::Range(..)) = self.object(handle)? else { return None };
        Some(Arc::downgrade(&self.book(*book).ok()?.identity))
    }

    pub(super) fn goto_name(
        &mut self, book: ObjectHandle, name: &str,
    ) -> Result<Option<ObjectHandle>, HostError> {
        let state = self.book(book)?;
        let model = state.model.workbook.as_deref().expect("validated at open");
        let active = state.active_tab.unwrap_or(model.active_tab);
        let Some(entry) = range_name_in_scope(model, Some(active), name) else {
            return Ok(None);
        };
        let context = model.sheets.get(active).and_then(|tab| tab.worksheet_id())
            .ok_or_else(chart_sheet_unavailable)?;
        let (owner, areas) = resolve_name_range(model, entry, context)?;
        let index = model.sheets.iter().position(|tab| tab.worksheet_id() == Some(owner))
            .ok_or_else(unknown_name)?;
        let Value::Object(handle) = self.register(book, cell_range(index, areas.into()))? else {
            unreachable!("registered range")
        };
        Ok(Some(handle))
    }

    pub(super) fn goto_address(
        &mut self, book: ObjectHandle, name: Option<&str>, area: CellRange,
    ) -> Result<ObjectHandle, HostError> {
        let state = self.book(book)?;
        let model = state.model.workbook.as_deref().expect("validated at open");
        let index = match name {
            Some(name) => model.sheets.iter().position(|s| s.name.to_lowercase() == name.to_lowercase())
                .ok_or_else(|| HostError::new(1004, "Unknown external worksheet"))?,
            None => state.active_tab.unwrap_or(model.active_tab),
        };
        let Value::Object(handle) = self.register(book, cell_range(index, Arc::from([area])))? else {
            unreachable!("registered range")
        };
        Ok(handle)
    }

    pub(super) fn goto_range(&mut self, handle: ObjectHandle, scroll: bool) -> Result<(), HostError> {
        let Some((book, ObjectKind::Range(index, areas, _))) = self.object(handle).cloned() else {
            return Err(HostError::new(13, "Expected an external range"));
        };
        let state = self.book(book)?;
        let model = state.model.workbook.as_deref().expect("validated at open");
        if model.is_add_in || model.sheets[index].state != ibis_doc_model::SheetState::Visible {
            return Err(HostError::new(1004, "Cannot activate this worksheet"));
        }
        super::WorksheetHost::check_range_selection(sheet(state, index)?, &areas)?;
        let mut selection = Self::sheet_selection(state, index)?;
        selection.row = areas[0].first_row;
        selection.column = areas[0].first_column;
        selection.areas = areas.to_vec();
        selection.goto_scroll = Some(scroll);
        let (_, target) = self.books.iter_mut().find(|(id, _)| *id == book).ok_or_else(closed)?;
        target.selections.insert(index, selection);
        target.active_tab = Some(index);
        target.window_tab = None;
        self.active = Some(book);
        Ok(())
    }

    pub(super) fn selection(&mut self, book: ObjectHandle, cell: bool) -> Result<Value, HostError> {
        let state = self.book(book)?;
        let model = state.model.workbook.as_deref().expect("validated at open");
        let index = state.active_tab.unwrap_or(model.active_tab);
        let selection = Self::sheet_selection(state, index)?;
        let (row, column) = (selection.row, selection.column);
        let areas = if cell { vec![corners(row, column, row, column)] } else { selection.areas };
        self.register(book, cell_range(index, areas.into()))
    }

    fn sheet_selection(state: &OpenBook, index: usize) -> Result<super::WorkbookSelection, HostError> {
        if let Some(saved) = state.selections.get(&index) {
            return Ok(saved.clone());
        }
        let view = &sheet(state, index)?.view;
        let worksheet = state.model.workbook.as_ref().and_then(|model| model.sheets.get(index))
            .and_then(|tab| tab.worksheet_id()).ok_or_else(chart_sheet_unavailable)?;
        let (column, row) = view.active_cell.unwrap_or_default();
        Ok(super::WorkbookSelection {
            worksheet, row, column, goto_scroll: None,
            areas: vec![view.selection.unwrap_or_else(|| corners(row, column, row, column))],
        })
    }

    pub(super) fn member(
        &mut self,
        handle: ObjectHandle,
        name: &str,
        args: &[Value],
        settings: ReadSettings,
    ) -> Result<Option<Value>, HostError> {
        let Some((book, kind)) = self.object(handle).cloned() else {
            return Ok(None);
        };
        let state = self.book(book)?;
        let model = state.model.workbook.as_deref().expect("validated at open");
        if name == "application" && args.is_empty() {
            return Ok(Some(Value::Object(APPLICATION_OBJECT)));
        }
        if name == "creator" && args.is_empty() {
            return Ok(Some(Value::Long(XL_CREATOR_CODE)));
        }

        if (name == "activate" && matches!(kind, ObjectKind::Workbook))
            || (matches!(name, "activate" | "select") && matches!(kind, ObjectKind::Worksheet(_)))
        {
            if !args.is_empty() {
                return Err(HostError::new(450, "Expected no arguments"));
            }
            if model.is_add_in {
                return Err(HostError::new(1004, "Cannot activate an add-in window"));
            }
            if let ObjectKind::Worksheet(index) = kind {
                let hidden = model.sheets[index].state != ibis_doc_model::SheetState::Visible;
                if hidden && name == "select" {
                    return Err(HostError::new(1004, "A hidden worksheet cannot be selected"));
                }
                let window = state.window_tab.or(state.active_tab).unwrap_or(model.active_tab);
                let (_, target) = self.books.iter_mut().find(|(id, _)| *id == book).ok_or_else(closed)?;
                target.window_tab = hidden.then_some(window);
                target.active_tab = Some(index);
            }
            self.active = Some(book);
            return Ok(Some(Value::Empty));
        }
        let value = match kind {
            ObjectKind::Workbook => match (name, args) {
                ("close", _) => {
                    if args.len() > CLOSE_PARAMETERS.len() {
                        return Err(HostError::new(450, "Too many Workbook.Close arguments"));
                    }
                    if state.modified && matches!(args.first(), None | Some(Value::Missing)) {
                        return Err(HostError::new(1004, "Closing an edited workbook requires an explicit SaveChanges choice"));
                    }
                    if address_flag(args.first(), false)?
                        || args.get(1).is_some_and(|value| *value != Value::Missing)
                        || address_flag(args.get(2), false)?
                    {
                        return Err(self.read_only(handle));
                    }
                    let previous = state.previous;
                    if self.active == Some(book) {
                        self.active = previous;
                    }
                    for (_, other) in &mut self.books {
                        if other.previous == Some(book) { other.previous = previous; }
                    }
                    self.books.retain(|(candidate, _)| *candidate != book);
                    Value::Empty
                }
                ("name", []) => Value::Text(state.name.clone()),
                ("fullname", []) => Value::Text(state.path.to_string_lossy().into_owned()),
                ("path", []) => Value::Text(
                    state
                        .path
                        .parent()
                        .expect("qualified path")
                        .to_string_lossy()
                        .into_owned(),
                ),
                ("fileformat", []) => Value::Long(state.file_format.clone()?),
                ("codename", []) => Value::Text(state.code_name.clone()?.unwrap_or_else(|| "ThisWorkbook".into())),
                ("isaddin", []) => Value::Boolean(model.is_add_in),
                ("readonly", []) => Value::Boolean(!state.temporary),
                ("saved", []) => Value::Boolean(!state.modified),
                ("protectstructure" | "protectwindows", _) => {
                    return super::protection::workbook_property(model.protection.as_ref(), name, args);
                }
                ("date1904", []) => Value::Boolean(model.date1904),
                ("parent", []) => Value::Object(APPLICATION_OBJECT),
                ("sheets", []) => self.register(book, ObjectKind::Sheets)?,
                ("worksheets", []) => self.register(book, ObjectKind::Worksheets)?,
                ("names", args) => return self.names(book, None, "names", args),
                ("worksheets" | "sheets", _) => {
                    let index = worksheet_index(model, args, name == "sheets")?;
                    self.register(book, ObjectKind::Worksheet(index))?
                }
                ("activesheet", []) => {
                    let index = state.active_tab.unwrap_or(model.active_tab);
                    if model.sheets.get(index).is_none_or(|sheet| sheet.other) {
                        return Err(HostError::new(438, "The active sheet is not a worksheet"));
                    }
                    self.register(book, ObjectKind::Worksheet(index))?
                }
                _ => return Ok(None),
            },
            ObjectKind::Worksheets | ObjectKind::Sheets => match (name, args) {
                ("count", []) => Value::Long(
                    model
                        .sheets
                        .iter()
                        .filter(|sheet| kind == ObjectKind::Sheets || !sheet.other)
                        .count() as i32,
                ),
                ("parent", []) => Value::Object(book),
                ("item", _) => {
                    let index = worksheet_index(model, args, kind == ObjectKind::Sheets)?;
                    self.register(book, ObjectKind::Worksheet(index))?
                }
                _ => return Ok(None),
            },
            ObjectKind::Hyperlinks(index, parent) => match (name, args) {
                ("count", []) => Value::Long(self.link_areas(book, index, parent)?.len() as i32),
                ("parent", []) => Value::Object(parent),
                ("item", _) => self.link_item(book, index, parent, args)?,
                ("add" | "delete", _) => return Err(self.read_only(handle)),
                ("count" | "parent", _) => return Err(HostError::new(450, "Invalid Hyperlinks arguments")),
                _ => return Ok(None),
            },
            ObjectKind::Hyperlink(index, area) => {
                if name == "delete" {
                    return Err(self.read_only(handle));
                }
                let Value::Object(range) = self.register(book, cell_range(index, Arc::from([area])))?
                else { unreachable!() };
                return super::range_hyperlinks::read_link(
                    sheet(self.book(book)?, index)?, area, range, name, args,
                );
            }
            ObjectKind::ListObjects(index) => match (name, args) {
                ("count", []) => Value::Long(sheet(state, index)?.tables.len() as i32),
                ("parent", []) => self.register(book, ObjectKind::Worksheet(index))?,
                ("item", _) => self.table_item(book, index, args)?,
                ("add", _) => return Err(self.read_only(handle)),
                ("count" | "parent", _) => return Err(HostError::new(450, "Invalid ListObjects arguments")),
                _ => return Ok(None),
            },
            ObjectKind::Part(index, position, part) => match (name, args) {
                ("parent", []) => self.register(book, ObjectKind::ListObject(index, position))?,
                ("add" | "delete", _) => return Err(self.read_only(handle)),
                _ => return self.read_table_part(book, index, position, part, name, args),
            },
            ObjectKind::ListObject(index, position) => {
                let table = &sheet(state, index)?.tables[position];
                if let Some(property) = super::list_objects::table_property(table, name, args)? {
                    return Ok(Some(property));
                }
                match (name, args) {
                    ("listrows" | "listcolumns", args) => {
                        let part = if name == "listrows" { TablePart::Rows } else { TablePart::Columns };
                        if !args.is_empty() {
                            return self.read_table_part(book, index, position, part, "item", args);
                        }
                        self.register(book, ObjectKind::Part(index, position, part))?
                    }
                    ("parent", []) => self.register(book, ObjectKind::Worksheet(index))?,
                    ("range" | "headerrowrange" | "databodyrange" | "totalsrowrange", []) => {
                        match super::list_objects::table_member_range(table, name)? {
                            Some(area) => self.register(book, cell_range(index, Arc::from([area])))?,
                            None => Value::Nothing,
                        }
                    }
                    ("delete" | "unlist" | "resize", _) => return Err(self.read_only(handle)),
                    ("parent" | "range"
                        | "headerrowrange" | "databodyrange" | "totalsrowrange", _) => {
                        return Err(HostError::new(450, "ListObject properties take no arguments"));
                    }
                    _ => return Ok(None),
                }
            }
            ObjectKind::Comments(index) => match (name, args) {
                ("count", []) => Value::Long(range_notes::legacy_notes(sheet(state, index)?).count() as i32),
                ("parent", []) => self.register(book, ObjectKind::Worksheet(index))?,
                ("item", _) => self.comment_item(book, index, args)?,
                ("count" | "parent", _) => return Err(HostError::new(450, "Invalid Comments arguments")),
                _ => return Ok(None),
            },
            ObjectKind::Comment(index, key) => {
                let note = key.note(sheet(state, index)?)
                    .ok_or_else(|| HostError::new(1004, "The worksheet note is unavailable"))?;
                match (name, args) {
                    ("parent", []) => self.register(book, cell_range(index, Arc::from([key.area()])))?,
                    ("author", []) => Value::Text(note.author.clone()),
                    ("text", args) if args.len() <= 3 && range_notes::note_string(args.first())?.is_none() => {
                        Value::Text(note.text.clone())
                    }
                    ("delete", []) | ("text", [_, ..]) if args.len() <= 3 => return Err(self.read_only(handle)),
                    ("parent" | "author" | "text" | "delete", _) => {
                        return Err(HostError::new(450, "Invalid Comment arguments"));
                    }
                    _ => return Ok(None),
                }
            }
            ObjectKind::Validation(parent) => {
                if matches!(name, "add" | "modify" | "delete") {
                    return Err(self.read_only(handle));
                }
                let (index, areas) = self.areas_parent(parent)?;
                let worksheet = model.sheets[index].worksheet_id().ok_or_else(chart_sheet_unavailable)?;
                return super::validation::read_property(
                    &state.model, sheet(state, index)?, worksheet, areas[0], parent, name, args,
                );
            }
            ObjectKind::DisplayFormat(parent) => match (name, args) {
                ("parent", []) => Value::Object(parent),
                ("borders", _) => {
                    let borders = super::Borders::new(handle).selection(args)?;
                    self.register(book, ObjectKind::Borders(borders))?
                }
                ("font" | "interior", []) => {
                    let kind = if name == "font" { RangeFormat::Font } else { RangeFormat::Interior };
                    self.register(book, ObjectKind::Format(handle, kind))?
                }
                (_, []) => {
                    let (index, areas) = self.areas_parent(parent)?;
                    return super::range_format::read_display_property(sheet(state, index)?, Some(model), &areas, name);
                }
                _ => return Err(HostError::new(450, "DisplayFormat properties take no arguments")),
            },
            ObjectKind::Borders(borders) => match (name, args) {
                ("count", []) if borders.is_collection() => Value::Long(4),
                ("item", []) if borders.is_collection() => {
                    return Err(HostError::new(449, "Borders.Item requires an index"));
                }
                ("item", _) if borders.is_collection() => {
                    self.register(book, ObjectKind::Borders(borders.selection(args)?))?
                }
                ("parent", []) => Value::Object(borders.range),
                (_, []) => {
                    return self.with_style_source(state, borders.range, |sheet, areas| {
                        borders.read_external(sheet, model, areas, name)
                    });
                }
                _ => return Err(HostError::new(450, "Invalid Borders arguments")),
            },
            ObjectKind::Format(parent, kind) => {
                if !args.is_empty() {
                    return Err(HostError::new(450, "Cell format properties take no arguments"));
                }
                if name == "parent" {
                    return Ok(Some(Value::Object(parent)));
                }
                return self.with_style_source(state, parent, |sheet, areas| {
                    read_range_format(sheet, Some(model), areas, kind, name)
                });
            }
            ObjectKind::Graphic(index, position) => {
                if name == "parent" && args.is_empty() {
                    self.register(book, ObjectKind::PageSetup(index))?
                } else {
                    return super::page_setup::read_picture(
                        &state.model, &sheet(state, index)?.print, position, name, args,
                    );
                }
            }
            ObjectKind::PageSetup(index) => match (name, args) {
                ("parent", []) => self.register(book, ObjectKind::Worksheet(index))?,
                (_, []) if let Some(position) = super::page_setup::picture_position(name) => {
                    self.register(book, ObjectKind::Graphic(index, position))?
                }
                ("firstpage" | "evenpage", []) => {
                    use super::page_setup::PrintedPage;
                    let page = if name == "firstpage" { PrintedPage::First } else { PrintedPage::Even };
                    self.register(book, ObjectKind::PrintPage(index, page, None))?
                }
                _ => {
                    let id = model.sheets[index].worksheet_id().ok_or_else(chart_sheet_unavailable)?;
                    return super::page_setup::read_setup(sheet(state, index)?, Some(model), id, name, args);
                }
            },
            ObjectKind::PrintPage(index, page, section) => {
                if !args.is_empty() {
                    return Err(HostError::new(450, "Page and HeaderFooter properties take no arguments"));
                }
                match section {
                    None => {
                        let Some(section) = super::page_setup::header_footer_section(name) else { return Ok(None) };
                        self.register(book, ObjectKind::PrintPage(index, page, Some(section)))?
                    }
                    Some((footer, section)) if name == "text" => {
                        super::page_setup::read_section(&sheet(state, index)?.print, page, footer, section)
                    }
                    _ => return Ok(None),
                }
            }
            ObjectKind::Protection(index) => {
                return super::protection::read_option(sheet(state, index)?, name, args);
            }
            ObjectKind::Worksheet(index) => match (name, args) {
                ("pagesetup", []) => self.register(book, ObjectKind::PageSetup(index))?,
                ("pagesetup", _) => return Err(HostError::new(450, "PageSetup takes no arguments")),
                ("protection", []) => self.register(book, ObjectKind::Protection(index))?,
                ("protection", _) => return Err(HostError::new(450, "Protection takes no arguments")),
                ("protectcontents" | "protectdrawingobjects" | "protectscenarios" | "enableselection", _) => {
                    return super::protection::sheet_property(
                        sheet(state, index)?.protection.as_ref(), None, name, args,
                    );
                }
                ("name", []) => Value::Text(model.sheets[index].name.clone()),
                ("visible", []) => worksheet_visibility(model.sheets[index].state),
                ("codename", []) => {
                    let names = state.worksheet_codes.as_ref().map_err(Clone::clone)?;
                    let name = model.sheets[index].worksheet_id().and_then(|id| names.get(&id));
                    Value::Text(name.cloned().unwrap_or_default())
                }
                ("index", []) => Value::Long(index as i32 + 1),
                ("parent", []) => Value::Object(book),
                ("next" | "previous", []) => {
                    let adjacent = if name == "next" { index.checked_add(1) } else { index.checked_sub(1) };
                    let Some((index, tab)) = adjacent.and_then(|index| model.sheets.get(index).map(|tab| (index, tab))) else {
                        return Ok(Some(Value::Nothing));
                    };
                    if tab.other || tab.worksheet_id().is_none() {
                        return Err(chart_sheet_unavailable());
                    }
                    self.register(book, ObjectKind::Worksheet(index))?
                }
                ("standardheight", []) => Value::Double(
                    sheet(state, index)?.default_row as f64 / ibis_doc_model::EMU_PER_POINT as f64,
                ),
                ("standardwidth", []) => Value::Double(
                    super::axis_visibility::column_width_characters(&state.model, sheet(state, index)?.default_column),
                ),
                ("next" | "previous" | "standardheight" | "standardwidth", _) => {
                    return Err(HostError::new(450, "Worksheet properties take no arguments"));
                }
                ("hyperlinks", []) => self.register(book, ObjectKind::Hyperlinks(index, handle))?,
                ("hyperlinks", _) => self.link_item(book, index, handle, args)?,
                ("listobjects", []) => self.register(book, ObjectKind::ListObjects(index))?,
                ("listobjects", _) => self.table_item(book, index, args)?,
                ("comments", []) => self.register(book, ObjectKind::Comments(index))?,
                ("comments", _) => self.comment_item(book, index, args)?,
                ("names", args) => return self.names(book, Some(index), "names", args),
                ("cells", _) => self.cells(book, index, args)?,
                ("rows" | "columns", _) => {
                    self.axis(book, index, corners(0, 0, MAX_ROW, MAX_COLUMN), name, args)?
                }
                ("usedrange", []) => {
                    let used = worksheet_used_range(sheet(state, index)?);
                    self.register(book, cell_range(index, Arc::from([used])))?
                }
                ("evaluate", args) => {
                    let Some(expr) = super::evaluate::evaluate_expression(args)? else {
                        return super::evaluate::evaluate_error(ibis_doc_model::CellError::Value);
                    };
                    return self.evaluate_in_workbook(book, index, &expr);
                }
                ("range", _) => {
                    let areas = self.read_address(book, index, None, args)?;
                    self.register(book, cell_range(index, areas))?
                }
                _ => return Ok(None),
            },
            ObjectKind::Names(scope) => return self.names(book, scope, name, args),
            ObjectKind::Name(index) => {
                if name == "delete" && args.is_empty() {
                    return Err(self.read_only(handle));
                }
                if !args.is_empty() {
                    return Err(HostError::new(450, "Name properties take no arguments"));
                }
                let entry = model.names.get(index).ok_or_else(unknown_name)?;
                match name {
                    "name" | "namelocal" => Value::Text(qualified_name(model, entry)),
                    "refersto" | "value" | "referstolocal" | "referstor1c1"
                    | "referstor1c1local" => name_formula(entry, name, settings.formula)?,
                    "visible" => Value::Boolean(!entry.hidden),
                    "parent" => match entry.sheet {
                        Some(index)
                            if model.sheets.get(index).is_some_and(|sheet| !sheet.other) =>
                        {
                            self.register(book, ObjectKind::Worksheet(index))?
                        }
                        _ => Value::Object(book),
                    },
                    "referstorange" => {
                        let context = model
                            .sheets
                            .get(state.active_tab.unwrap_or(model.active_tab))
                            .and_then(|sheet| sheet.worksheet_id())
                            .or_else(|| model.sheets.iter().find_map(|sheet| sheet.worksheet_id()))
                            .ok_or_else(unknown_name)?;
                        let (worksheet, areas) = resolve_name_range(model, entry, context)?;
                        let index = model
                            .sheets
                            .iter()
                            .position(|tab| tab.worksheet_id() == Some(worksheet))
                            .ok_or_else(unknown_name)?;
                        self.register(book, cell_range(index, areas.into()))?
                    }
                    _ => return Ok(None),
                }
            }
            ObjectKind::Areas(parent) => {
                let (index, areas) = self.areas_parent(parent)?;
                match (name, args) {
                    ("count", []) => Value::Long(areas.len() as i32),
                    ("parent", []) => Value::Object(parent),
                    ("item", _) => self.area_item(book, index, &areas, args)?,
                    ("count" | "parent", _) => {
                        return Err(HostError::new(450, "Invalid Areas arguments"));
                    }
                    _ => return Ok(None),
                }
            }
            ObjectKind::Range(index, areas, view) => {
                let sheet = sheet(state, index)?;
                let area = areas[0];
                match (name, args) {
                    ("select" | "activate", []) => {
                        if self.active != Some(book) || state.active_tab.unwrap_or(model.active_tab) != index {
                            return Err(HostError::new(1004, "Select requires an active worksheet"));
                        }
                        let mut selected = Self::sheet_selection(state, index)?;
                        let (row, col) = (area.first_row, area.first_column);
                        let (row, col) = sheet.merge_at(row, col)
                            .map_or((row, col), |merged| (merged.first_row, merged.first_column));
                        if name == "select" || !selected.areas.iter().any(|area| area.contains_cell(row, col)) {
                            super::WorksheetHost::check_range_selection(sheet, &areas)?;
                            selected.areas = areas.to_vec();
                        }
                        selected.row = row;
                        selected.column = col;
                        self.books.iter_mut().find(|(id, _)| *id == book).ok_or_else(closed)?
                            .1.selections.insert(index, selected);
                        Value::Empty
                    }
                    ("select" | "activate", _) => return Err(HostError::new(450, "Expected no arguments")),
                    (
                        "value" | "value2" | "formula" | "formula2" | "formular1c1"
                        | "formula2r1c1" | "formulalocal" | "formula2local" | "formular1c1local"
                        | "formula2r1c1local",
                        _,
                    ) => {
                        if name == "value" {
                            super::range_value_arguments(args)?;
                        } else if !args.is_empty() {
                            return Err(HostError::new(450, "Range property takes no arguments"));
                        }
                        let name = formula_local::canonical_member(name).unwrap_or(name);
                        return read_range_values(sheet, Some(model), area, name, settings.formula);
                    }
                    ("text", []) => {
                        let fallback = ibis_doc_model::CellStyle::default();
                        let default_style = model.default_style.as_ref().unwrap_or(&fallback);
                        super::range_display_text(
                            sheet,
                            &areas,
                            default_style,
                            model.date1904,
                            settings.numeric,
                        )?
                    }
                    ("hyperlinks", []) => self.register(book, ObjectKind::Hyperlinks(index, handle))?,
                    ("hyperlinks", _) => self.link_item(book, index, handle, args)?,
                    ("listobject", []) => match super::list_objects::intersecting_table(&sheet.tables, &areas)? {
                        Some(position) => self.register(book, ObjectKind::ListObject(index, position))?,
                        None => Value::Nothing,
                    },
                    ("listobject", _) => return Err(HostError::new(450, "ListObject takes no arguments")),
                    ("comment", []) | ("notetext", _) => {
                        let worksheet = model.sheets[index].worksheet_id().ok_or_else(chart_sheet_unavailable)?;
                        let key = NoteKey::at(worksheet, area);
                        let note = key.note(sheet);
                        if name == "notetext" {
                            if range_notes::note_string(args.first())?.is_some() {
                                return Err(self.read_only(handle));
                            }
                            range_notes::read_note_text(note, args)?
                        } else if note.is_some() {
                            self.register(book, ObjectKind::Comment(index, key))?
                        } else {
                            Value::Nothing
                        }
                    }
                    ("comment", _) => return Err(HostError::new(450, "Comment takes no arguments")),
                    ("addcomment", _) => return Err(self.read_only(handle)),
                    ("validation", []) => self.register(book, ObjectKind::Validation(handle))?,
                    ("validation", _) => return Err(HostError::new(450, "Validation takes no arguments")),
                    ("displayformat", []) => self.register(book, ObjectKind::DisplayFormat(handle))?,
                    ("displayformat", _) => return Err(HostError::new(450, "DisplayFormat takes no arguments")),
                    ("borders", _) => {
                        let borders = super::Borders::new(handle).selection(args)?;
                        self.register(book, ObjectKind::Borders(borders))?
                    }
                    ("font" | "interior", []) => {
                        let kind = if name == "font" { RangeFormat::Font } else { RangeFormat::Interior };
                        self.register(book, ObjectKind::Format(handle, kind))?
                    }
                    ("font" | "interior", _) => {
                        return Err(HostError::new(450, "Range format takes no arguments"));
                    }
                    _ if let Some(property) = RangeStyleProperty::from_member(name) => {
                        if !args.is_empty() {
                            return Err(HostError::new(450, "Range property takes no arguments"));
                        }
                        let fallback = ibis_doc_model::CellStyle::default();
                        read_range_style(sheet, &areas, model.default_style.as_ref().unwrap_or(&fallback), property)?
                    }
                    ("locked" | "formulahidden", []) => {
                        if areas.iter().copied().map(range_count).sum::<u64>()
                            > super::MAX_RANGE_INSPECT_CELLS
                        {
                            return Err(HostError::new(28, "VBA range inspection limit exceeded"));
                        }
                        let fallback = ibis_doc_model::CellStyle::default();
                        super::range_protection_flag(
                            sheet,
                            &areas,
                            model.default_style.as_ref().unwrap_or(&fallback),
                            name,
                        )
                    }
                    ("numberformat" | "numberformatlocal", []) => {
                        if areas.iter().copied().map(range_count).sum::<u64>()
                            > super::MAX_RANGE_INSPECT_CELLS
                        {
                            return Err(HostError::new(28, "VBA range inspection limit exceeded"));
                        }
                        let format_at = |row, column| {
                            sheet
                                .cell(row, column)
                                .and_then(|cell| sheet.styles.get(cell.style as usize))
                                .or(model.default_style.as_ref())
                                .map_or("General", |style| style.number_format.as_str())
                        };
                        let first = format_at(area.first_row, area.first_column);
                        if super::range_cells(&areas)
                            .all(|(row, column)| format_at(row, column) == first)
                        {
                            Value::Text(settings.number_format.map_or_else(
                                || first.to_owned(),
                                |notation| notation.localize(first),
                            ))
                        } else {
                            Value::Null
                        }
                    }
                    ("text" | "numberformat" | "numberformatlocal" | "locked" | "formulahidden", _) => {
                        return Err(HostError::new(
                            450,
                            "Range display properties take no arguments",
                        ));
                    }
                    ("hasspill", []) => super::spill_state(sheet, &areas)?,
                    ("spillparent" | "spillingtorange", []) => {
                        let range = super::spill_region(sheet, &areas, name)?;
                        self.register(book, cell_range(index, Arc::from([range])))?
                    }
                    ("hasspill" | "spillparent" | "spillingtorange", _) => {
                        return Err(HostError::new(450, "Spill properties take no arguments"));
                    }
                    ("hasarray" | "currentarray" | "formulaarray", _) => {
                        use super::legacy_arrays::{LegacyRead, read_property};
                        match read_property(sheet, &areas, name, args)? {
                            LegacyRead::Area(array) => {
                                self.register(book, cell_range(index, Arc::from([array])))?
                            }
                            LegacyRead::Scalar(value) => value,
                        }
                    }
                    ("hidden", []) => super::axis_visibility::axis_visibility(sheet, view, &areas)?,
                    ("outlinelevel", []) => super::outline::outline_level(sheet, view, &areas)?,
                    ("hidden" | "outlinelevel", _) => {
                        return Err(HostError::new(450, "Range property takes no arguments"));
                    }
                    ("hasformula", []) => super::formula_state(sheet, &areas)?,
                    ("mergecells", []) => super::merged_cell_state(sheet, &areas)?,
                    ("mergearea", []) => {
                        if areas.len() != 1 || range_count(area) != 1 {
                            return Err(HostError::new(1004, "MergeArea requires a single cell"));
                        }
                        let merged = sheet.merge_at(area.first_row, area.first_column).unwrap_or(area);
                        self.register(book, cell_range(index, Arc::from([merged])))?
                    }
                    ("entirerow" | "entirecolumn", []) => {
                        let expanded = super::entire_axes(&areas, name == "entirerow");
                        self.register(book, cell_range(index, expanded.into()))?
                    }
                    ("hasformula" | "mergecells" | "mergearea" | "entirerow" | "entirecolumn", _) => {
                        return Err(HostError::new(450, "Range property takes no arguments"));
                    }
                    ("row", []) => Value::Long(area.first_row as i32 + 1),
                    ("column", []) => Value::Long(area.first_column as i32 + 1),
                    ("count" | "countlarge", []) => {
                        let count = match view {
                            RangeView::Rows => u64::from(area.last_row - area.first_row + 1),
                            RangeView::Columns => {
                                u64::from(area.last_column - area.first_column + 1)
                            }
                            _ => areas.iter().copied().map(range_count).sum(),
                        };
                        if name == "countlarge" {
                            #[cfg(target_pointer_width = "64")]
                            let value = Value::LongLong(count as i64);
                            #[cfg(not(target_pointer_width = "64"))]
                            let value = Value::Double(count as f64);
                            value
                        } else {
                            Value::Long(
                                i32::try_from(count)
                                    .map_err(|_| HostError::new(6, "Range.Count overflow"))?,
                            )
                        }
                    }
                    ("areas", []) => self.register(book, ObjectKind::Areas(handle))?,
                    ("areas", _) => self.area_item(book, index, &areas, args)?,
                    ("range", _) => {
                        let relative = self.read_address(book, index, Some(area), args)?;
                        self.register(book, cell_range(index, relative))?
                    }
                    ("rows" | "columns", _) => self.axis(book, index, area, name, args)?,
                    ("end", _) => {
                        let cell = range_end_cell(sheet, area, args)?;
                        self.register(book, cell_range(index, Arc::from([cell])))?
                    }
                    ("offset" | "resize", _) => {
                        let areas = adjusted_range(&areas, name == "resize", args)?;
                        self.register(book, cell_range(index, areas.into()))?
                    }
                    ("currentregion", []) => {
                        if sheet.protection.is_some() {
                            return Err(HostError::new(
                                1004,
                                "CurrentRegion requires an unprotected worksheet",
                            ));
                        }
                        let region = sheet.current_region(area.first_row, area.first_column);
                        self.register(book, cell_range(index, Arc::from([region])))?
                    }
                    ("address" | "addresslocal", _) => Value::Text(format_range_address(
                        &areas,
                        args,
                        settings.formula,
                        || Ok((state.name.as_str(), model.sheets[index].name.as_str())),
                        |handle| self.relative_address_origin(handle),
                    )?),
                    ("parent" | "worksheet", []) => {
                        self.register(book, ObjectKind::Worksheet(index))?
                    }
                    ("item", _) if view != RangeView::Cells => {
                        let dimension = if view == RangeView::Rows {
                            "rows"
                        } else {
                            "columns"
                        };
                        match args {
                            [] | [Value::Missing] => {
                                return Err(HostError::new(449, "An axis index is required"));
                            }
                            _ => self.axis(book, index, area, dimension, args)?,
                        }
                    }
                    ("item" | "cells", _) => {
                        if name == "cells" && args.is_empty() {
                            self.register(book, cell_range(index, areas))?
                        } else {
                            let cell = cell_range_item(area, args)?;
                            self.register(book, cell_range(index, Arc::from([cell])))?
                        }
                    }
                    _ => return Ok(None),
                }
            }
        };
        Ok(Some(value))
    }

    fn with_style_source(
        &self,
        state: &OpenBook,
        parent: ObjectHandle,
        read: impl FnOnce(&Sheet, &[CellRange]) -> Result<Option<Value>, HostError>,
    ) -> Result<Option<Value>, HostError> {
        if let Some((_, ObjectKind::DisplayFormat(range))) = self.object(parent) {
            let (index, areas) = self.areas_parent(*range)?;
            let base = sheet(state, index)?;
            let applied = super::range_format::effective_format(base)?;
            read(applied.as_ref().map_or(base, |(sheet, _)| sheet), &areas)
        } else {
            let (index, areas) = self.areas_parent(parent)?;
            read(sheet(state, index)?, &areas)
        }
    }

    fn areas_parent(&self, parent: ObjectHandle) -> Result<(usize, Arc<[CellRange]>), HostError> {
        match self.object(parent) {
            Some((_, ObjectKind::Range(index, areas, _))) => Ok((*index, Arc::clone(areas))),
            _ => Err(HostError::new(91, "The parent Range is unavailable")),
        }
    }

    fn link_areas(
        &self, book: ObjectHandle, index: usize, parent: ObjectHandle,
    ) -> Result<Vec<CellRange>, HostError> {
        let areas = match self.object(parent) {
            Some((_, ObjectKind::Worksheet(_))) => None,
            Some((_, ObjectKind::Range(_, areas, _))) => Some(areas.as_ref()),
            _ => return Err(HostError::new(91, "The Hyperlinks parent is unavailable")),
        };
        super::range_hyperlinks::matching_areas(sheet(self.book(book)?, index)?, areas)
    }

    fn link_item(
        &mut self, book: ObjectHandle, index: usize, parent: ObjectHandle, args: &[Value],
    ) -> Result<Value, HostError> {
        let position = match args {
            [] | [Value::Missing] => return Err(HostError::new(449, "Hyperlinks.Item requires Index")),
            [value] => excel_index(value, i32::MAX as u32)? as usize,
            _ => return Err(HostError::new(450, "Invalid Hyperlinks.Item arguments")),
        };
        let links = self.link_areas(book, index, parent)?;
        let area = links.get(position).ok_or_else(|| HostError::new(1004, "Hyperlinks index is out of range"))?;
        self.register(book, ObjectKind::Hyperlink(index, *area))
    }

    fn read_table_part(
        &mut self,
        book: ObjectHandle,
        index: usize,
        position: usize,
        part: TablePart,
        name: &str,
        args: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let table = &sheet(self.book(book)?, index)?.tables[position];
        Ok(Some(match parts::read_part(table, part, name, args)? {
            PartValue::Item(kind) => self.register(book, ObjectKind::Part(index, position, kind))?,
            PartValue::Area(area) => self.register(book, cell_range(index, Arc::from([area])))?,
            PartValue::Scalar(value) => value,
            PartValue::Unknown => return Ok(None),
        }))
    }

    fn table_item(&mut self, book: ObjectHandle, index: usize, args: &[Value]) -> Result<Value, HostError> {
        let position = super::list_objects::table_index(&sheet(self.book(book)?, index)?.tables, args)?;
        self.register(book, ObjectKind::ListObject(index, position))
    }

    fn comment_item(&mut self, book: ObjectHandle, index: usize, args: &[Value]) -> Result<Value, HostError> {
        let position = match args {
            [] | [Value::Missing] => return Err(HostError::new(449, "Comments.Item requires Index")),
            [value] => excel_index(value, i32::MAX as u32)? as usize,
            _ => return Err(HostError::new(450, "Invalid Comments.Item arguments")),
        };
        let state = self.book(book)?;
        let worksheet = state.model.workbook.as_deref().expect("validated at open")
            .sheets[index].worksheet_id().ok_or_else(chart_sheet_unavailable)?;
        let keys = range_notes::sorted_note_keys(sheet(state, index)?, worksheet)?;
        let key = keys.get(position).ok_or_else(|| HostError::new(1004, "Comments index is out of range"))?;
        self.register(book, ObjectKind::Comment(index, *key))
    }

    fn area_item(
        &mut self,
        book: ObjectHandle,
        sheet: usize,
        areas: &[CellRange],
        args: &[Value],
    ) -> Result<Value, HostError> {
        match args {
            [] | [Value::Missing] => Err(HostError::new(449, "Areas.Item requires Index")),
            [selector] => {
                let index = excel_index(selector, areas.len() as u32 - 1)? as usize;
                self.register(book, cell_range(sheet, Arc::from([areas[index]])))
            }
            _ => Err(HostError::new(450, "Areas.Item takes one argument")),
        }
    }

    fn names(
        &mut self,
        book: ObjectHandle,
        scope: Option<usize>,
        name: &str,
        args: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let model = self
            .book(book)?
            .model
            .workbook
            .as_deref()
            .expect("validated at open");
        let value = match (name, args) {
            ("names", [] | [Value::Missing]) => self.register(book, ObjectKind::Names(scope))?,
            ("parent", []) => match scope {
                Some(index) => self.register(book, ObjectKind::Worksheet(index))?,
                None => Value::Object(book),
            },
            ("count", []) => Value::Long(names_indices(model, scope)?.len() as i32),
            ("item", [] | [Value::Missing]) => {
                return Err(HostError::new(449, "Names.Item requires Index"));
            }
            ("item" | "names", [index]) => {
                let index = name_item(model, scope, index)?;
                self.register(book, ObjectKind::Name(index))?
            }
            ("item" | "names" | "count", _) => {
                return Err(HostError::new(450, "Invalid Names arguments"));
            }
            ("add", _) => return Err(self.read_only(book)),
            _ => return Ok(None),
        };
        Ok(Some(value))
    }

    fn cells(
        &mut self,
        book: ObjectHandle,
        index: usize,
        args: &[Value],
    ) -> Result<Value, HostError> {
        let area = corners(0, 0, MAX_ROW, MAX_COLUMN);
        let area = if args.is_empty() {
            area
        } else {
            cell_range_item(area, args)?
        };
        self.register(book, cell_range(index, Arc::from([area])))
    }

    fn axis(
        &mut self,
        book: ObjectHandle,
        index: usize,
        area: CellRange,
        name: &str,
        args: &[Value],
    ) -> Result<Value, HostError> {
        let view = if name == "rows" {
            RangeView::Rows
        } else {
            RangeView::Columns
        };
        let (area, view) = range_axis_selection(area, view, args)?;
        self.register(book, ObjectKind::Range(index, Arc::from([area]), view))
    }

    pub(super) fn default_member(
        &mut self,
        handle: ObjectHandle,
        args: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let member = match (self.class(handle), args) {
            (Some("Range"), []) => "value",
            (Some("Name"), []) => "value",
            (Some("Worksheets" | "Sheets" | "Range" | "Names" | "Areas" | "Borders" | "Comments" | "Hyperlinks" | "ListObjects" | "ListRows" | "ListColumns"), _) => "item",
            _ => return Ok(None),
        };
        self.member(handle, member, args, ReadSettings::default())
    }

    pub(super) fn enumerate(
        &mut self,
        handle: ObjectHandle,
    ) -> Result<Option<Vec<Value>>, HostError> {
        let Some((book, kind)) = self.object(handle).cloned() else {
            return Ok(None);
        };
        let model = self
            .book(book)?
            .model
            .workbook
            .as_deref()
            .expect("validated at open");
        let kinds: Vec<_> = match kind {
            ObjectKind::Hyperlinks(index, parent) => self.link_areas(book, index, parent)?
                .into_iter().map(|area| ObjectKind::Hyperlink(index, area)).collect(),
            ObjectKind::Part(index, position, part) if part.is_collection() => {
                let table = &sheet(self.book(book)?, index)?.tables[position];
                let count = parts::part_count(table, part)?;
                if count as usize > MAX_OBJECTS {
                    return Err(HostError::new(28, "Too many external table parts to enumerate"));
                }
                (0..count).map(|n| ObjectKind::Part(index, position, part.at(n))).collect()
            }
            ObjectKind::ListObjects(index) => (0..sheet(self.book(book)?, index)?.tables.len())
                .map(|position| ObjectKind::ListObject(index, position)).collect(),
            ObjectKind::Comments(index) => {
                let worksheet = model.sheets[index].worksheet_id().ok_or_else(chart_sheet_unavailable)?;
                range_notes::sorted_note_keys(sheet(self.book(book)?, index)?, worksheet)?
                    .into_iter().map(|key| ObjectKind::Comment(index, key)).collect()
            }
            ObjectKind::Areas(parent) => {
                let (sheet, areas) = self.areas_parent(parent)?;
                areas
                    .iter()
                    .map(|&area| cell_range(sheet, Arc::from([area])))
                    .collect()
            }
            ObjectKind::Names(scope) => names_indices(model, scope)?
                .into_iter()
                .map(ObjectKind::Name)
                .collect(),
            ObjectKind::Worksheets | ObjectKind::Sheets => {
                if kind == ObjectKind::Sheets && model.sheets.iter().any(|sheet| sheet.other) {
                    return Err(chart_sheet_unavailable());
                }
                model
                    .sheets
                    .iter()
                    .enumerate()
                    .filter_map(|(index, sheet)| {
                        (!sheet.other).then_some(ObjectKind::Worksheet(index))
                    })
                    .collect()
            }
            ObjectKind::Range(index, areas, view) => {
                let area = areas[0];
                if view == RangeView::Rows {
                    let rows = area.first_row..=area.last_row;
                    if u64::from(area.last_row - area.first_row) + 1 > MAX_OBJECTS as u64 {
                        return Err(HostError::new(28, "Too many rows to enumerate"));
                    }
                    rows.map(|row| {
                        cell_range(
                            index,
                            Arc::from([CellRange {
                                first_row: row,
                                last_row: row,
                                ..area
                            }]),
                        )
                    })
                    .collect()
                } else if view == RangeView::Columns {
                    let columns = area.first_column..=area.last_column;
                    if u64::from(area.last_column - area.first_column) + 1 > MAX_OBJECTS as u64 {
                        return Err(HostError::new(28, "Too many columns to enumerate"));
                    }
                    columns
                        .map(|column| {
                            cell_range(
                                index,
                                Arc::from([CellRange {
                                    first_column: column,
                                    last_column: column,
                                    ..area
                                }]),
                            )
                        })
                        .collect()
                } else {
                    if areas.iter().copied().map(range_count).sum::<u64>() > MAX_OBJECTS as u64 {
                        return Err(HostError::new(28, "Too many cells to enumerate"));
                    }
                    super::range_cells(&areas)
                        .map(|(row, col)| {
                            cell_range(index, Arc::from([corners(row, col, row, col)]))
                        })
                        .collect()
                }
            }
            _ => return Ok(None),
        };
        kinds
            .into_iter()
            .map(|kind| self.register(book, kind))
            .collect::<Result<_, _>>()
            .map(Some)
    }

    fn read_address(
        &self,
        book: ObjectHandle,
        index: usize,
        origin: Option<CellRange>,
        args: &[Value],
    ) -> Result<Arc<[CellRange]>, HostError> {
        let address = match args {
            [Value::Text(address)] | [Value::Text(address), Value::Missing] => address,
            [Value::Object(_)] | [Value::Object(_), Value::Missing] => {
                if origin.is_some() {
                    return Err(HostError::new(1004, "A single relative address must be a string"));
                }
                return self
                    .endpoint(book, index, &args[0])
                    .map(|area| Arc::from([area]));
            }
            [] | [Value::Missing] | [Value::Missing, _] => {
                return Err(HostError::new(449, "Cell1 is required"));
            }
            [first, last] => {
                let first = self.endpoint(book, index, first)?;
                let last = self.endpoint(book, index, last)?;
                let bounds = corners(
                    first.first_row.min(last.first_row),
                    first.first_column.min(last.first_column),
                    first.last_row.max(last.last_row),
                    first.last_column.max(last.last_column),
                );
                let bounds = match origin {
                    Some(base) => super::shift_range(
                        bounds,
                        i64::from(base.first_row),
                        i64::from(base.first_column),
                    )?,
                    None => bounds,
                };
                return Ok(Arc::from([bounds]));
            }
            _ => return Err(HostError::new(450, "Invalid worksheet Range arguments")),
        };
        if address.len() > 4096 {
            return Err(HostError::new(
                28,
                "The worksheet address exceeds the size limit",
            ));
        }
        let state = self.book(book)?;
        let model = state.model.workbook.as_deref().expect("validated at open");
        if let Some(entry) = range_name_in_scope(model, Some(index), address) {
            let worksheet = model.sheets[index]
                .worksheet_id()
                .ok_or_else(chart_sheet_unavailable)?;
            let (owner, areas) = resolve_name_range(model, entry, worksheet)?;
            if owner != worksheet {
                return Err(HostError::new(1004, "The name refers to another worksheet"));
            }
            return Ok(areas.into());
        }
        if address.bytes().filter(|&b| b == b',').count() >= MAX_RANGE_AREAS {
            return Err(HostError::new(1004, "Too many Range areas"));
        }
        address
            .split(',')
            .map(|part| {
                if part.contains('#') {
                    super::spill_address(sheet(state, index)?, part, origin)
                } else {
                    parse_range_at(part, origin)
                }
            })
            .collect()
    }

    fn endpoint(
        &self,
        book: ObjectHandle,
        index: usize,
        value: &Value,
    ) -> Result<CellRange, HostError> {
        let wrong_sheet =
            || HostError::new(1004, "Range endpoints must be on the receiving worksheet");
        match value {
            Value::Text(address) => parse_range_at(address, None),
            Value::Object(handle) => {
                let Some((owner, ObjectKind::Range(sheet, areas, _))) = self.object(*handle) else {
                    return Err(wrong_sheet());
                };
                self.book(*owner)?;
                match areas.as_ref() {
                    [area] if *owner == book && *sheet == index => Ok(*area),
                    _ => Err(wrong_sheet()),
                }
            }
            _ => Err(HostError::new(13, "Expected a Range or address")),
        }
    }

    fn relative_address_origin(&self, handle: ObjectHandle) -> Result<CellRange, HostError> {
        let Some((book, ObjectKind::Range(_, areas, _))) = self.object(handle) else {
            return Err(HostError::new(
                13,
                "RelativeTo requires a Range from a read-only workbook",
            ));
        };
        self.book(*book)?;
        Ok(areas[0])
    }

    fn book(&self, book: ObjectHandle) -> Result<&OpenBook, HostError> {
        self.books
            .iter()
            .find_map(|(handle, state)| (*handle == book).then_some(state))
            .ok_or_else(closed)
    }

    fn object(&self, object: ObjectHandle) -> Option<&(ObjectHandle, ObjectKind)> {
        let index = usize::try_from(object.0.checked_sub(BASE)?).ok()?;
        self.handles.get(index)
    }

    fn next_handle(&self) -> Result<ObjectHandle, HostError> {
        if self.handles.len() == MAX_OBJECTS {
            return Err(HostError::new(
                28,
                "VBA opened workbook object limit exceeded",
            ));
        }
        Ok(ObjectHandle(BASE + self.handles.len() as u64))
    }

    fn register(&mut self, book: ObjectHandle, kind: ObjectKind) -> Result<Value, HostError> {
        if let Some(index) = self
            .handles
            .iter()
            .position(|(owner, existing)| *owner == book && *existing == kind)
        {
            return Ok(Value::Object(ObjectHandle(BASE + index as u64)));
        }
        let handle = self.next_handle()?;
        self.handles.push((book, kind));
        Ok(Value::Object(handle))
    }
}

fn closed() -> HostError {
    HostError::new(91, "The VBA workbook has been closed")
}

fn cell_range(index: usize, areas: Arc<[CellRange]>) -> ObjectKind {
    ObjectKind::Range(index, areas, RangeView::Cells)
}

fn sheet(state: &OpenBook, index: usize) -> Result<&ibis_doc_model::Sheet, HostError> {
    let unavailable = || HostError::new(1004, "Worksheet is unavailable");
    let book = state.model.workbook.as_deref().expect("validated at open");
    let id = book.sheets[index].worksheet_id().ok_or_else(unavailable)?;
    ibis_doc_model::sheet_calc::worksheet_by_id(&state.model, id)
        .map(Arc::as_ref)
        .ok_or_else(unavailable)
}

fn chart_sheet_unavailable() -> HostError {
    HostError::new(
        438,
        "Chart and legacy sheets are unavailable in a read-only VBA workbook",
    )
}

fn worksheet_index(
    model: &ibis_doc_model::Workbook,
    args: &[Value],
    all_sheets: bool,
) -> Result<usize, HostError> {
    let worksheets = model
        .sheets
        .iter()
        .enumerate()
        .filter(|(_, sheet)| all_sheets || !sheet.other);
    let not_found = || HostError::new(9, "Worksheet is not in the workbook");
    let index = match args {
        [] | [Value::Missing] => Err(HostError::new(449, "Worksheet Index is required")),
        [Value::Text(name)] => {
            let name = name.to_lowercase();
            worksheets
                .filter_map(|(index, sheet)| (sheet.name.to_lowercase() == name).then_some(index))
                .next()
                .ok_or_else(not_found)
        }
        [index] => {
            let index = excel_index(index, model.sheets.len() as u32).map_err(|error| {
                if error.number == 1004 {
                    not_found()
                } else {
                    error
                }
            })?;
            worksheets
                .skip(index as usize)
                .map(|(index, _)| index)
                .next()
                .ok_or_else(not_found)
        }
        _ => Err(HostError::new(450, "Worksheets.Item takes one argument")),
    }?;
    if model.sheets[index].other {
        return Err(chart_sheet_unavailable());
    }
    Ok(index)
}

impl super::WorksheetHost<'_> {
    pub(super) fn close_open_workbook(
        &mut self, book: ObjectHandle, args: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let state = self.ranges.opened_workbooks.book(book)?;
        if state.temporary && args.len() <= CLOSE_PARAMETERS.len() && address_flag(args.first(), false)? {
            if address_flag(args.get(2), false)? {
                return Err(HostError::new(1004, "Workbook routing is unavailable"));
            }
            if let Some(filename) = args.get(1).filter(|v| !matches!(v, Value::Missing)) {
                // Publish first. A denied path or existing file must leave
                // this workbook active and its unsaved contents intact.
                self.save_added_workbook(book, std::slice::from_ref(filename), false)?;
            } else if state.modified {
                return Err(HostError::new(1004, "Saving changes requires a new FileName"));
            }
            return self.ranges.opened_workbooks.member(book, "close", &[], ReadSettings::default());
        }
        self.ranges.opened_workbooks.member(book, "close", args, ReadSettings::default())
    }

    pub(super) fn save_added_workbook(
        &mut self, book: ObjectHandle, args: &[Value], copy: bool,
    ) -> Result<Option<Value>, HostError> {
        let state = self.ranges.opened_workbooks.book(book)?;
        if !state.temporary { return Err(self.ranges.opened_workbooks.read_only(book)); }
        if self.debugger.is_some() || self.calculating_project.is_some() || self.ranges.isolated_addin || self.caller.is_some() {
            return Err(HostError::new(70, "Workbook output is unavailable in this execution context"));
        }
        if args.len() > if copy { 1 } else { 2 } {
            return Err(HostError::new(450, "Unsupported workbook save options"));
        }
        let filename = match args.first() {
            Some(Value::Text(filename)) => filename,
            None | Some(Value::Missing) => return Err(HostError::new(449, "FileName is required")),
            _ => return Err(HostError::new(13, "FileName must be a string")),
        };
        if !Path::new(filename).extension().is_some_and(|ext| ext.eq_ignore_ascii_case("xlsx"))
            || !matches!(range_geometry_argument(args.get(1))?, None | Some(51))
        {
            return Err(HostError::new(1004, "An added workbook requires an XLSX destination"));
        }
        let target = workbook_input::prepare_copy_target(self.book_path.as_deref(), filename)?;
        let name = target.file_name().and_then(|n| n.to_str()).ok_or_else(closed)?.to_owned();
        if self.ranges.opened_workbooks.named(&name).is_some_and(|other| other != book) {
            return Err(HostError::new(1004, "Another workbook already uses that name"));
        }
        // Generate a clean package. Never use the caller's source, macros or
        // unrelated OOXML parts for a newly added workbook.
        let blank = ibis_formats::blank_file(ibis_formats::Kind::Workbook)
            .map_err(|e| HostError::new(1004, e.to_string()))?;
        let template = ibis_formats::open(blank).map_err(|e| HostError::new(1004, e.to_string()))?;
        let mut snapshot = (*state.model).clone();
        if let Some(index) = state.window_tab.or(state.active_tab) {
            let model = Arc::make_mut(snapshot.workbook.as_mut().ok_or_else(closed)?);
            if !model.sheets.get(index).is_some_and(|tab| tab.state == ibis_doc_model::SheetState::Visible) {
                return Err(HostError::new(1004, "The active worksheet must be visible"));
            }
            model.active_tab = index;
            model.selected_tabs.clear();
        }
        let bytes = template.source.save(&snapshot, Default::default())
            .map_err(|e| HostError::new(1004, e.to_string()))?;
        workbook_input::publish_copy(target.clone(), &bytes)?;
        if !copy {
            let (_, state) = self.ranges.opened_workbooks.books.iter_mut()
                .find(|(handle, _)| *handle == book).ok_or_else(closed)?;
            state.name = name;
            state.path = target;
            state.modified = false;
        }
        Ok(Some(Value::Empty))
    }

    pub(super) fn add_to_open_workbook(
        &mut self, collection: ObjectHandle, args: &[Value],
    ) -> Result<Option<Value>, HostError> {
        use super::{Command, SheetCommand};
        let books = &self.ranges.opened_workbooks;
        let (book, _) = *books.object(collection).ok_or_else(closed)?;
        let state = books.book(book)?;
        if !state.temporary {
            return Err(books.read_only(collection));
        }
        let count = self.worksheet_add_count(args)?;
        let anchor = |arg: Option<&Value>| match arg {
            None | Some(Value::Missing) => Ok(None),
            Some(Value::Nothing) => Err(HostError::new(91, "Object variable not set")),
            Some(Value::Object(handle)) => match books.object(*handle) {
                Some((owner, ObjectKind::Worksheet(i))) if *owner == book => Ok(Some(*i)),
                _ => Err(HostError::new(1004, "Expected a worksheet in the destination workbook")),
            },
            _ => Err(HostError::new(13, "Expected a Worksheet reference")),
        };
        let model = state.model.workbook.as_deref().ok_or_else(closed)?;
        let at = match (anchor(args.first())?, anchor(args.get(1))?) {
            (Some(_), Some(_)) => return Err(HostError::new(1004, "Specify either Before or After")),
            (Some(i), None) => i,
            (None, Some(i)) => i + 1,
            (None, None) => state.active_tab.unwrap_or(model.active_tab),
        };
        let handle = books.next_handle()?;
        let mut next = model.sheets.len() + 1;
        let mut document = ibis_doc_model::Document::new((*state.model).clone());
        let mut commands = Vec::with_capacity(count);
        for index in at..at + count {
            let name = loop {
                let candidate = format!("Sheet{next}");
                next += 1;
                if ibis_doc_model::sheet_ops::valid_sheet_name(&state.model, &candidate, None) {
                    break candidate;
                }
            };
            commands.push(Command::Sheet(SheetCommand::AddSheet {
                index,
                name,
                sheet: document.ids().new_slide_id(),
                shape: document.ids().new_shape_id(),
            }));
        }
        document.execute(commands).map_err(|error| HostError::new(1004, error.to_string()))?;
        let books = &mut self.ranges.opened_workbooks;
        let (_, target) = books.books.iter_mut().find(|(id, _)| *id == book).ok_or_else(closed)?;
        target.model = Arc::new(document.presentation().clone());
        target.modified = true;
        target.active_tab = Some(at);
        target.window_tab = None;
        for (i, selection) in target.selections.split_off(&at) {
            target.selections.insert(i + count, selection);
        }
        for (owner, kind) in &mut books.handles {
            if *owner == book {
                kind.insert_tabs(at, count);
            }
        }
        books.handles.push((book, ObjectKind::Worksheet(at)));
        books.active = Some(book);
        self.added_sheets += count;
        Ok(Some(Value::Object(handle)))
    }

    // Resolve only explicitly open sources. Build a private set of results
    // first, so a failed dependent cannot publish a partial chain of caches.
    pub(super) fn refresh_added_links(
        &mut self,
        edit: Option<(ObjectHandle, Arc<Presentation>)>,
    ) -> Result<(), HostError> {
        if !self.ranges.opened_workbooks.linked_formulas {
            return Ok(());
        }
        let books = &mut self.ranges.opened_workbooks.books;
        let mut models: Vec<_> = books.iter().map(|(id, state)| {
            edit.as_ref().filter(|(owner, _)| owner == id)
                .map_or_else(|| state.model.clone(), |(_, model)| model.clone())
        }).collect();
        let mut pending = Vec::new();
        let mut budget = super::MAX_CELL_WRITES;
        for (index, (_, state)) in books.iter().enumerate() {
            if !state.temporary { continue; }
            let mut roots = Vec::new();
            let mut dependencies = std::collections::BTreeSet::new();
            let model = &models[index];
            let Some(book) = model.workbook.as_ref() else { continue };
            for (tab, item) in book.sheets.iter().enumerate() {
                let Some(sheet) = item.worksheet_id().and_then(|id| ibis_doc_model::sheet_calc::worksheet_by_id(model, id)) else { continue };
                for cell in &sheet.cells {
                    let Some(formula) = cell.formula.as_deref().filter(|text| text.contains('[')) else { continue };
                    let names = ibis_calc::formula::unknown_books(formula, &[]);
                    if names.is_empty() { continue; }
                    budget = budget.checked_sub(1).ok_or_else(|| HostError::new(28, "Linked formula budget exceeded"))?;
                    roots.push((tab, cell.row, cell.column));
                    for name in names {
                        if let Some(owner) = books.iter().position(|(_, other)| other.name.eq_ignore_ascii_case(&name)) {
                            dependencies.insert(owner);
                        }
                    }
                }
            }
            if !roots.is_empty() {
                pending.push((index, roots, dependencies));
            }
        }
        let linked = !pending.is_empty();
        // A cycle in the workbook graph does not imply a circular cell
        // formula. A source can read a result into an unrelated column.
        let caller = self.staged.presentation();
        let calculate = |index: usize, roots: &[(usize, u32, u32)],
                         dependencies: &std::collections::BTreeSet<usize>,
                         models: &mut [Arc<Presentation>]| -> Result<(), HostError> {
            let mut target = models[index].as_ref().clone();
            let path = Path::new(self.book_path.as_deref().unwrap_or(&self.book_name));
            let mut sources = vec![(self.book_name.as_str(), path, caller)];
            for &owner in dependencies {
                let state = &books[owner].1;
                sources.push((state.name.as_str(), state.path.as_path(), models[owner].as_ref()));
            }
            ibis_doc_model::sheet_command::calculate_open_links(&mut target, roots, &sources)
                .map_err(|error| HostError::new(1004, error.to_string()))?;
            models[index] = Arc::new(target);
            Ok(())
        };
        while let Some(next) = pending.iter().position(|(_, _, dependencies)| {
            !pending.iter().any(|(owner, _, _)| dependencies.contains(owner))
        }) {
            let (index, roots, dependencies) = pending.remove(next);
            calculate(index, &roots, &dependencies, &mut models)?;
        }
        if !pending.is_empty() {
            // The local edit pass has no foreign sheets. Resolve its
            // provisional #REF! against the previous snapshots before
            // another participant can consume that placeholder.
            if let Some((id, _)) = &edit
                && let Some(first) = pending.iter().position(|(index, _, _)| books[*index].0 == *id)
            {
                pending.rotate_left(first);
            }
            let linked_cells = pending.iter().map(|(_, roots, _)| roots.len()).sum::<usize>();
            let mut stable = false;
            // An acyclic path can cross at most one boundary per linked
            // formula, plus a final pass to establish stability.
            // With iterative calculation enabled Excel retains the last
            // approximation when it reaches the configured iteration limit.
            let iteration = caller.workbook.as_deref().filter(|book| book.iterate);
            let limit = iteration.map_or(linked_cells.min(128) + 1, |book| book.max_iterations.max(1) as usize);
            let tolerance = iteration.map_or(0.0, |book| book.max_change.0);
            let differs = |a: &ibis_doc_model::CellValue, b: &ibis_doc_model::CellValue| {
                use ibis_doc_model::CellValue::Number;
                match (a, b) {
                    (Number(x), Number(y)) => x != y && (x - y).abs() >= tolerance,
                    _ => a != b,
                }
            };
            for _ in 0..limit {
                budget = budget.checked_sub(linked_cells)
                    .ok_or_else(|| HostError::new(28, "Linked formula budget exceeded"))?;
                let mut changed = false;
                for (index, roots, dependencies) in &pending {
                    let before = models[*index].clone();
                    calculate(*index, roots, dependencies, &mut models)?;
                    // A spill can change shape without changing its first
                    // value. Include dependent sheets and cleared children.
                    if !changed && let Some(book) = before.workbook.as_ref() {
                        changed = book.sheets.iter().filter_map(|item| item.worksheet_id()).any(|id| {
                            let old = ibis_doc_model::sheet_calc::worksheet_by_id(&before, id);
                            let new = ibis_doc_model::sheet_calc::worksheet_by_id(&models[*index], id);
                            match (old, new) {
                                (Some(a), Some(b)) => a.cells.len() != b.cells.len()
                                    || a.cells.iter().zip(&b.cells).any(|(a, b)| a.row != b.row || a.column != b.column || differs(&a.value, &b.value)),
                                _ => old.is_some() != new.is_some(),
                            }
                        });
                    }
                }
                if !changed {
                    stable = true;
                    break;
                }
            }
            if !stable && iteration.is_none() {
                return Err(HostError::new(1004, "Linked workbook calculation did not converge"));
            }
        }
        for ((_, state), model) in books.iter_mut().zip(models) {
            state.model = model;
        }
        self.ranges.opened_workbooks.linked_formulas = linked;
        Ok(())
    }

    pub(super) fn edit_added_workbook(
        &mut self, book: ObjectHandle, commands: Vec<super::Command>, count: usize, bytes: usize,
    ) -> Result<(), HostError> {
        let (_, state) = self.ranges.opened_workbooks.books.iter_mut()
            .find(|(id, _)| *id == book).ok_or_else(closed)?;
        if !state.temporary { return Err(HostError::new(1004, "This workbook is read-only")); }
        if count > super::MAX_CELL_WRITES - self.writes || bytes > super::MAX_CELL_TEXT_BYTES {
            return Err(HostError::new(14, "Workbook edit budget exceeded"));
        }
        let mut document = ibis_doc_model::Document::new((*state.model).clone());
        let link_edit = commands.iter().any(|command| match command {
            super::Command::Sheet(ibis_doc_model::SheetCommand::SetCells { edits, .. }) =>
                edits.iter().any(|edit| matches!(&edit.input, ibis_doc_model::CellInput::Formula(text)
                    if ibis_calc::formula::has_external_book(text))),
            super::Command::Sheet(ibis_doc_model::SheetCommand::SetLegacyArray { formula, .. }) =>
                ibis_calc::formula::has_external_book(formula),
            _ => false,
        });
        document.execute(commands).map_err(|error| HostError::new(1004, error.to_string()))?;
        let updated = Arc::new(document.presentation().clone());
        if !self.ranges.opened_workbooks.linked_formulas {
            self.ranges.opened_workbooks.linked_formulas = link_edit;
        }
        if self.ranges.opened_workbooks.linked_formulas {
            self.refresh_added_links(Some((book, updated)))?;
        } else if let Some((_, state)) = self.ranges.opened_workbooks.books.iter_mut().find(|(id, _)| *id == book) {
            state.model = updated;
        }
        if let Some((_, state)) = self.ranges.opened_workbooks.books.iter_mut().find(|(id, _)| *id == book) {
            state.modified = true;
        }
        self.writes += count;
        self.text_bytes = bytes;
        Ok(())
    }

    pub(super) fn merge_added_range(
        &mut self, object: ObjectHandle, across: Option<bool>,
    ) -> Result<(), HostError> {
        let (book, worksheet, data, areas) = self.ranges.opened_workbooks.paste_target(object)?;
        let (commands, count) = if let Some(across) = across {
            let (commands, _, count) = self.merge_plan(data, worksheet, &areas, across)?;
            (commands, count)
        } else {
            let commands = self.unmerge_plan(data, worksheet, &areas)?;
            let count = commands.len();
            (commands, count)
        };
        if commands.is_empty() { return Ok(()); }
        self.edit_added_workbook(book, commands, count, self.text_bytes)
    }

    pub(super) fn format_added_range(
        &mut self, object: ObjectHandle, name: &str, args: &[Value],
    ) -> Result<(), HostError> {
        let books = &self.ranges.opened_workbooks;
        let (book, worksheet, sheet, areas) = books.paste_target(object)?;
        let Some((_, ObjectKind::Range(_, _, view))) = books.object(object) else { return Err(closed()) };
        let model = &books.book(book)?.model;
        let range = super::RangeObject { worksheet, areas, view: *view, areas_parent: None };
        let (commands, count) = if name == "borderaround" {
            self.outline_commands(model, sheet, &range, args)?
        } else if name == "autofit" {
            let commands = self.autofit_commands(model, sheet, &range, args)?;
            let count = commands.len();
            (commands, count)
        } else {
            self.indent_commands(model, sheet, &range, args)?
        };
        if commands.is_empty() { return Ok(()); }
        self.edit_added_workbook(book, commands, count, self.text_bytes)
    }

    pub(super) fn clear_added_range(&mut self, object: ObjectHandle, name: &str) -> Result<(), HostError> {
        use super::{Command, SheetCommand};

        let (book, worksheet, data, areas) = self.ranges.opened_workbooks.paste_target(object)?;
        if name != "clearcontents" && data.protection.as_ref().is_some_and(|p| !p.allowed.format_cells) {
            return Err(HostError::new(1004, "Cell formatting is disabled on the protected worksheet"));
        }
        let (commands, count) = if name == "clearformats" {
            let count = areas.iter().copied().map(range_count).sum::<u64>();
            if count > (super::MAX_CELL_WRITES - self.writes) as u64 {
                return Err(HostError::new(28, "VBA cell write limit exceeded"));
            }
            (Self::clear_formats_for_sheet(data, worksheet, &areas)?, count as usize)
        } else {
            // Large selections such as Cells.ClearContents only visit stored values.
            let edits = self.clear_range_edits(data, &areas)?;
            let count = edits.len();
            let mut commands = Vec::new();
            if !edits.is_empty() {
                commands.push(Command::Sheet(SheetCommand::SetCells { sheet: worksheet, edits }));
            }
            if name == "clear" {
                commands.extend(Self::clear_range_metadata(data, worksheet, &areas)?);
            }
            (commands, count)
        };
        if commands.is_empty() {
            return Ok(());
        }
        self.edit_added_workbook(book, commands, count, self.text_bytes)
    }

    pub(super) fn set_added_range(&mut self, object: ObjectHandle, name: &str, args: &[Value], value: Value) -> Result<(), HostError> {
        use super::{CellEdit, CellInput, Command, SheetCommand};
        let books = &self.ranges.opened_workbooks;
        let (book, kind) = books.object(object).cloned().ok_or_else(closed)?;
        let state = books.book(book)?;
        if !state.temporary { return Err(books.read_only(object)); }
        if let ObjectKind::Borders(borders) = kind {
            if !args.is_empty() {
                return Err(HostError::new(450, "Border properties take no arguments"));
            }
            if borders.display || matches!(books.object(borders.range), Some((_, ObjectKind::DisplayFormat(_)))) {
                return Err(HostError::new(438, "DisplayFormat is read-only"));
            }
            let (_, worksheet, data, areas) = books.paste_target(borders.range)?;
            let range = super::RangeObject { worksheet, areas, view: RangeView::Cells, areas_parent: None };
            let (commands, count) = self.added_border_commands(
                &state.model, data, &range, borders, name, &value,
            )?;
            if commands.is_empty() {
                return Ok(());
            }
            return self.edit_added_workbook(book, commands, count, self.text_bytes);
        }
        if let ObjectKind::Format(parent, format) = kind {
            if !args.is_empty() {
                return Err(HostError::new(450, "Cell format properties take no arguments"));
            }
            if matches!(books.object(parent), Some((_, ObjectKind::DisplayFormat(_)))) {
                return Err(HostError::new(438, "DisplayFormat is read-only"));
            }
            let (_, worksheet, data, areas) = books.paste_target(parent)?;
            let count = areas.iter().copied().map(range_count).sum::<u64>();
            if count > (super::MAX_CELL_WRITES - self.writes) as u64 {
                return Err(HostError::new(28, "VBA cell write limit exceeded"));
            }
            if data.protection.as_ref().is_some_and(|p| !p.allowed.format_cells) {
                return Err(HostError::new(1004, "Cell formatting is disabled on the protected worksheet"));
            }
            let range = super::RangeObject { worksheet, areas, view: RangeView::Cells, areas_parent: None };
            let commands = Self::format_member_commands(&state.model, data, &range, format, name, value)?;
            if commands.is_empty() {
                return Ok(());
            }
            return self.edit_added_workbook(book, commands, count as usize, self.text_bytes);
        }
        if let ObjectKind::Worksheet(index) = kind && name == "visible" {
            use ibis_doc_model::SheetState;
            let visibility = super::requested_sheet_visibility(args, &value)?;
            let model = state.model.workbook.as_deref().ok_or_else(closed)?;
            let tab = model.sheets.get(index).ok_or_else(closed)?;
            if tab.state == visibility {
                return Ok(());
            }
            let sheet = tab.worksheet_id().ok_or_else(closed)?;
            let active = state.window_tab.or(state.active_tab).unwrap_or(model.active_tab);
            let next = if index == active && visibility != SheetState::Visible {
                (index + 1..model.sheets.len()).chain((0..index).rev())
                    .find(|&candidate| model.sheets[candidate].state == SheetState::Visible)
                    .ok_or_else(|| HostError::new(1004, "The workbook requires a visible worksheet"))?
            } else {
                active
            };
            let mut document = ibis_doc_model::Document::new((*state.model).clone());
            let shape = document.ids().new_shape_id();
            let command = Command::Sheet(SheetCommand::SetSheetVisibility {
                sheet, index, state: visibility, shape,
            });
            self.edit_added_workbook(book, vec![command], 1, self.text_bytes)?;
            let (_, target) = self.ranges.opened_workbooks.books.iter_mut()
                .find(|(handle, _)| *handle == book).ok_or_else(closed)?;
            if target.window_tab.is_some() && target.active_tab != Some(index) && index != active {
                target.window_tab = Some(next);
            } else {
                target.active_tab = Some(next);
                target.window_tab = None;
            }
            return Ok(());
        }
        if let ObjectKind::Worksheet(index) = &kind && name == "name" {
            if !args.is_empty() { return Err(HostError::new(450, "Worksheet.Name takes no arguments")); }
            let name = match value {
                Value::Text(name) => name,
                Value::Null => return Err(HostError::new(94, "Invalid use of Null")),
                Value::Empty => String::new(),
                _ => return Err(HostError::new(13, "Worksheet.Name requires a string")),
            };
            let sheet = state.model.workbook.as_ref().and_then(|w| w.sheets.get(*index))
                .and_then(|tab| tab.worksheet_id()).ok_or_else(closed)?;
            let bytes = self.text_bytes.saturating_add(name.len());
            return self.edit_added_workbook(book, vec![Command::Sheet(SheetCommand::RenameSheet { sheet, name })], 1, bytes);
        }
        // A default assignment to ws.Cells(r, c) arrives as an indexed
        // property write on the sheet. Resolve it using the same geometry
        // as a read and write only to the resulting Range.
        let indexed = match (&kind, name) {
            (ObjectKind::Worksheet(_), "cells" | "range") => Some(name),
            (ObjectKind::Range(..), "cells" | "item" | "range") => Some(name),
            _ => None,
        };
        if let Some(member) = indexed {
            let Some(Value::Object(target)) = self.ranges.opened_workbooks.member(
                object, member, args, ReadSettings::default(),
            )? else { return Err(HostError::new(1004, "Invalid range assignment")); };
            return self.set_added_range(target, "value", &[], value);
        }
        if !matches!(kind, ObjectKind::Range(..)) {
            return Err(HostError::new(438, "Expected a writable range"));
        }
        if name == "mergecells" {
            if !args.is_empty() { return Err(HostError::new(450, "MergeCells takes no arguments")); }
            return self.merge_added_range(object, address_flag(Some(&value), false)?.then_some(false));
        }
        let (_, id, data, areas) = books.paste_target(object)?;
        if matches!(name, "rowheight" | "columnwidth" | "usestandardheight" | "usestandardwidth" | "hidden") {
            if !args.is_empty() { return Err(HostError::new(450, "Axis properties take no arguments")); }
            let ObjectKind::Range(_, _, view) = kind else { unreachable!() };
            let range = super::RangeObject { worksheet: id, areas, view, areas_parent: None };
            let (commands, count) = self.added_axis_commands(&state.model, data, &range, name, &value)?;
            if commands.is_empty() { return Ok(()); }
            return self.edit_added_workbook(book, commands, count, self.text_bytes);
        }
        let local = formula_local::canonical_member(name);
        let separators = local.map(|_| formula_local::Separators::for_host(self));
        let name = local.unwrap_or(name);
        let property = RangeStyleProperty::from_member(name);
        if property.is_none() && !matches!(name, "value" | "value2" | "formula" | "formular1c1"
            | "formula2" | "formula2r1c1" | "formulaarray"
            | "numberformat" | "numberformatlocal" | "locked" | "formulahidden") {
            return Err(HostError::new(438, "Unsupported range property on an added workbook"));
        }
        if name == "value" {
            super::range_value_arguments(args)?;
        } else if !args.is_empty() {
            return Err(HostError::new(450, "Unexpected range property arguments"));
        }
        let count = areas.iter().copied().map(range_count).sum::<u64>();
        if count > (super::MAX_CELL_WRITES - self.writes) as u64 {
            return Err(HostError::new(28, "VBA cell write limit exceeded"));
        }
        if property.is_some() || matches!(name, "numberformat" | "numberformatlocal" | "locked" | "formulahidden") {
            let protection = matches!(name, "locked" | "formulahidden");
            if data.protection.as_ref().is_some_and(|p| protection || !p.allowed.format_cells) {
                return Err(HostError::new(1004, "Cannot format cells on a protected worksheet"));
            }
            let mut bytes = self.text_bytes;
            let change = if let Some(property) = property {
                property.change(&value)?
            } else if protection {
                let flag = address_flag(Some(&value), false)?;
                if name == "locked" { super::StyleChange::Locked(flag) }
                else { super::StyleChange::FormulaHidden(flag) }
            } else {
                let Value::Text(format) = value else { return Err(HostError::new(13, "Expected a number format")) };
                let format = if name == "numberformatlocal" {
                    super::number_format_local::invariant(self, &format)
                } else { format };
                bytes = bytes.saturating_add(format.len().saturating_mul(count as usize));
                super::StyleChange::NumberFormat(format)
            };
            return self.edit_added_workbook(book, vec![Command::Sheet(SheetCommand::SetFormat {
                sheet: id, ranges: areas.to_vec(), change,
            })], count as usize, bytes);
        }
        let date1904 = state.model.workbook.as_ref().is_some_and(|book| book.date1904);
        let name = if name == "formulaarray" {
            if let Value::Text(source) = &value
                && let ibis_calc::input::Typed::Formula(formula) =
                    ibis_calc::input::parse_input(source, date1904)
            {
                let range = super::RangeObject {
                    worksheet: id, areas, view: RangeView::Cells, areas_parent: None,
                };
                let bytes = self.text_bytes.saturating_add(formula.len());
                let (command, count) = self.legacy_array_command(
                    data, &range, formula, source.encode_utf16().count(),
                )?;
                return self.edit_added_workbook(book, vec![command], count, bytes);
            }
            "formula"
        } else {
            name
        };
        super::legacy_arrays::guard_legacy_array_replacement(data, &areas)?;
        let mut formats = std::collections::BTreeMap::<_, Vec<_>>::new();
        let numbers = self.ranges.number_separators.input(self);
        let mut bytes = self.text_bytes;
        let mut edits = Vec::with_capacity(count as usize);
        for &area in areas.iter() {
            for (row, column) in super::range_cells(&[area]) {
                super::ensure_writable_non_array(data, row, column)?;
                let item = if let Value::Array(array) = &value {
                    let x = (column - area.first_column) as i32;
                    let y = (row - area.first_row) as i32;
                    match *array.bounds() {
                        [(a, _)] => a.checked_add(x).and_then(|c| array.value_at(&[c])),
                        [(a, _), (b, _)] => a.checked_add(y).zip(b.checked_add(x))
                            .and_then(|(r, c)| array.value_at(&[r, c])),
                        _ => return Err(HostError::new(1004, "Expected a one- or two-dimensional array")),
                    }.unwrap_or(Value::Error(2042))
                } else { value.clone() };
                let input = match item {
                    Value::Text(text) if matches!(name, "value" | "value2") => {
                        let format = data.cell(row, column).and_then(|cell| data.styles.get(cell.style as usize))
                            .map_or("General", |style| style.number_format.as_str());
                        let (input, style) = super::range_value_text_for_format(&text, format, || {
                            super::parse_range_value_text(&text, date1904, 1004, numbers)
                        })?;
                        if let Some(style) = style { formats.entry(style).or_default().push((row, column)); }
                        input
                    }
                    item => {
                        let value = formula_local::Separators::canonicalize(
                            separators, item, super::r1c1_formula_property(name),
                        );
                        super::cell_input(value, name, date1904, (row, column))?
                    }
                };
                if let CellInput::Value(ibis_doc_model::CellValue::Text(text)) | CellInput::Formula(text) = &input {
                    bytes = bytes.saturating_add(text.len());
                    if bytes > super::MAX_CELL_TEXT_BYTES { return Err(HostError::new(14, "VBA cell text budget exceeded")); }
                }
                edits.push(CellEdit { row, column, input });
            }
        }
        let mut commands = vec![Command::Sheet(SheetCommand::SetCells { sheet: id, edits })];
        for (style, cells) in formats {
            commands.push(Command::Sheet(SheetCommand::SetFormat {
                sheet: id, ranges: ibis_doc_model::sheet::ranges_from_cells(cells),
                change: super::StyleChange::NumberFormat(style.into()),
            }));
        }
        self.edit_added_workbook(book, commands, count as usize, bytes)
    }
}

#[cfg(test)]
mod tests {
    use std::fs;

    use ibis_doc_model::{Document, sheet_calc::sheet_of_slide};
    use ibis_formats::{Kind, blank, blank_file, open};

    use super::super::run_workbook_macro;
    use super::*;

    #[test]
    fn vba_added_workbook_links_refresh_an_out_of_order_chain_and_caller() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub Probe()
    Dim src As Workbook, dest As Workbook, midBook As Workbook
    Dim a As Worksheet, b As Worksheet, c As Worksheet
    Range("A1").Value2 = 2
    Set dest = Workbooks.Add
    Set midBook = Workbooks.Add
    Set src = Workbooks.Add
    Set a = src.Worksheets(1)
    Set b = midBook.Worksheets(1)
    Set c = dest.Worksheets(1)
    a.Range("A1").Value2 = 7
    b.Range("A1").Formula = "='[" & src.Name & "]Sheet1'!A1*2"
    c.Range("A1").Formula = "='[" & midBook.Name & "]Sheet1'!A1+1"
    c.Range("B1").Formula = "=A1*3"
    Debug.Print b.Range("A1").Value2, c.Range("A1").Value2, c.Range("B1").Value2
    a.Range("C1").Formula = "='[" & dest.Name & "]Sheet1'!B1+2"
    Debug.Print a.Range("C1").Value2
    a.Range("A1").Value2 = 4
    Debug.Print b.Range("A1").Value2, c.Range("B1").Value2
    a.Range("A1").Formula = "='[" & ThisWorkbook.Name & "]Sheet1'!A1+1"
    ThisWorkbook.Activate
    Range("A1").Value2 = 10
    Debug.Print c.Range("B1").Value2, a.Range("C1").Value2
    Application.CalculateFull
    Debug.Print a.Range("A1").Value2, c.Range("B1").Value2, a.Range("C1").Value2
End Sub
"#;
        let output = run_workbook_macro(&mut document, sheet, source, "Probe", &[]).unwrap();
        assert_eq!(output.immediate_output, ["14\t15\t45", "47", "8\t27", "69\t71", "11\t69\t71"]);
    }

    #[test]
    fn vba_relative_spills_expand_before_translation_in_both_workbooks() {
        for owner in ["ThisWorkbook", "Workbooks.Add"] {
            let mut document = Document::new(blank(Kind::Workbook));
            let sheet = document.presentation().slides[0].id;
            let source = format!(r#"
Sub Probe()
    Dim book As Workbook, ws As Worksheet, r As Range
    Set book = {owner}
    Set ws = book.Worksheets(1)
    ws.Range("N4").Formula2 = "=SEQUENCE(2,2)"
    Set r = ws.Range("M3")
    Debug.Print ws.Range("N4#").Address
    Debug.Print r.Range("N4#").Address
    Debug.Print r.Range("N4#:O5").Address
    On Error Resume Next
    Debug.Print r.Range("B2#").Address
    Debug.Print Err.Number
    Err.Clear
    Debug.Print r.Range("N4:O5#").Address
    Debug.Print Err.Number
End Sub
"#);
            let run = run_workbook_macro(&mut document, sheet, &source, "Probe", &[]).unwrap();
            assert_eq!(run.immediate_output, [
                "$N$4:$O$5", "$Z$6:$AA$7", "$Z$6:$AA$7", "1004", "1004",
            ], "{owner}");
        }
    }

    #[test]
    fn vba_added_workbook_relative_range_uses_its_first_area_for_reads_and_writes() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub Probe()
    Dim book As Workbook, ws As Worksheet, r As Range
    Set book = Workbooks.Add
    Set ws = book.Worksheets(1)
    Set r = ws.Range("C3:D4,F7")
    Debug.Print r.Range("C3,E5").Address
    Debug.Print r.Range(Cell2:=ws.Range("E5"), Cell1:="A1").Address
    Debug.Print r.Range("A1", "B2").Address
    r.Range("B2") = 42
    Debug.Print ws.Range("D4").Value2
    On Error Resume Next
    Debug.Print r.Range(ws.Range("A1")).Address
    Debug.Print Err.Number
    Err.Clear
    r.Range("XFD1048576") = 99
    Debug.Print Err.Number
    On Error GoTo 0
    Debug.Print ws.Range("D4").Value2
    book.Close False
End Sub
"#;
        let run = run_workbook_macro(&mut document, sheet, source, "Probe", &[]).unwrap();
        assert_eq!(run.immediate_output, [
            "$E$5,$G$7", "$C$3:$G$7", "$C$3:$D$4", "42", "1004", "1004", "42",
        ]);
        assert!(sheet_of_slide(&document.presentation().slides[0]).unwrap().cell(3, 3).is_none());
    }

    #[test]
    fn vba_linked_books_respect_application_iteration() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub Probe()
    Dim dst As Workbook, src As Workbook
    Set dst = Workbooks.Add
    Set src = Workbooks.Add
    Application.Iteration = True
    Application.MaxIterations = 100
    Application.MaxChange = 0.00000001
    dst.Worksheets(1).Range("K1").Formula = "=('[" & src.Name & "]Sheet1'!K1+8)/2"
    src.Worksheets(1).Range("K1").Formula = "=('[" & dst.Name & "]Sheet1'!K1+2)/2"
    Debug.Print Round(dst.Worksheets(1).Range("K1").Value2, 6)
    Debug.Print Round(src.Worksheets(1).Range("K1").Value2, 6)
End Sub
"#;
        let output = run_workbook_macro(&mut document, sheet, source, "Probe", &[]).unwrap();
        assert_eq!(output.immediate_output, ["6", "4"]);
    }

    #[test]
    fn vba_linked_iteration_refreshes_a_circular_spill_tail() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub Probe()
    Dim dst As Workbook, src As Workbook
    Set dst = Workbooks.Add
    Set src = Workbooks.Add
    Application.Iteration = True
    Application.MaxIterations = 100
    Application.MaxChange = 0.00000001
    dst.Worksheets(1).Range("K1").Formula2 = "=SEQUENCE(2,1,('[" & src.Name & "]Sheet1'!K1+6)/2,1)"
    src.Worksheets(1).Range("K1").Formula = "=('[" & dst.Name & "]Sheet1'!K2+2)/2"
    Application.Calculate
    Debug.Print Round(dst.Worksheets(1).Range("K2").Value2, 6)
    Debug.Print Round(dst.Worksheets(1).Range("K1").Value2, 6)
    Debug.Print Round(src.Worksheets(1).Range("K1").Value2, 6)
End Sub
"#;
        let output = run_workbook_macro(&mut document, sheet, source, "Probe", &[]).unwrap();
        assert_eq!(output.immediate_output, ["6", "5", "4"]);
    }

    #[test]
    fn vba_reciprocal_links_refresh_when_only_the_spill_tail_changes() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub Probe()
    Dim dst As Workbook, src As Workbook
    Set dst = Workbooks.Add
    Set src = Workbooks.Add
    dst.Worksheets(1).Range("A1").Value2 = 2
    src.Worksheets(1).Range("B1").Formula2 = "=SEQUENCE('[" & dst.Name & "]Sheet1'!A1)"
    dst.Worksheets(1).Range("C1").Formula = "='[" & src.Name & "]Sheet1'!B3+10"
    Debug.Print dst.Worksheets(1).Range("C1").Value2
    dst.Worksheets(1).Range("A1").Value2 = 3
    Debug.Print dst.Worksheets(1).Range("C1").Value2
    dst.Worksheets(1).Range("A1").Value2 = 1
    Debug.Print dst.Worksheets(1).Range("C1").Value2
End Sub
"#;
        let output = run_workbook_macro(&mut document, sheet, source, "Probe", &[]).unwrap();
        assert_eq!(output.immediate_output, ["10", "13", "10"]);
    }

    #[test]
    fn vba_added_workbook_copy_and_paste_special_keep_destinations_isolated() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub Probe()
    Dim src As Worksheet, dst As Worksheet, book As Workbook
    Set src = ThisWorkbook.Worksheets(1)
    src.Range("A1:B1").Value2 = Array(6, 7)
    src.Range("C1").Formula = "=A1*B1"
    Set book = Workbooks.Add
    Set dst = book.Worksheets(1)
    src.Range("A1:C1").Copy Destination:=dst.Range("B2")
    Debug.Print dst.Range("D2").Value2, dst.Range("D2").Formula
    src.Range("A1:C1").Copy
    dst.Range("F1").PasteSpecial Paste:=xlPasteValues, Transpose:=True
    Debug.Print dst.Range("F1").Value2, dst.Range("F3").Value2, dst.Range("F3").HasFormula
    dst.Range("B2:D2").Copy Destination:=dst.Range("B3")
    Debug.Print dst.Range("D3").Value2, dst.Range("D3").Formula
    book.Close False
    Debug.Print src.Range("C1").Value2, IsEmpty(src.Range("B2").Value2)
End Sub
"#;
        let run = run_workbook_macro(&mut document, sheet, source, "Probe", &[]).unwrap();
        let original = sheet_of_slide(&document.presentation().slides[0]).unwrap();
        assert!(original.cell(1, 1).is_none());
        assert_eq!(run.immediate_output, ["42\t=B2*C2", "6\t42\tFalse", "42\t=B3*C3", "42\tTrue"]);
    }

    #[test]
    fn vba_added_workbook_inserts_tabs_without_retargeting_existing_ranges() {
        let folder = tempfile::tempdir().unwrap();
        let mut document = Document::new(blank(Kind::Workbook));
        document.set_file(Some(folder.path().join("Source.xlsx").to_string_lossy().into_owned()));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub Probe()
    Dim book As Workbook, original As Worksheet, first As Worksheet, saved As Range
    Set book = Workbooks.Add
    Set original = book.Worksheets(1)
    Set saved = original.Range("A1")
    saved.Value2 = 7
    Set first = book.Worksheets.Add(Count:=2)
    first.Name = "Start"
    Debug.Print book.ActiveSheet.Name, original.Index, book.Sheets.Count
    book.Sheets.Add After:=original
    saved.Value2 = 42
    Debug.Print book.Worksheets(3).Range("A1").Value2, book.ActiveSheet.Index
    On Error Resume Next
    book.Sheets.Add Before:=original, After:=first
    Debug.Print Err.Number, book.Sheets.Count
    Err.Clear
    book.Worksheets.Add Before:=ThisWorkbook.Worksheets(1)
    Debug.Print Err.Number, book.Sheets.Count
    On Error GoTo 0
    book.SaveAs "Tabs.xlsx"
End Sub
"#;
        let run = run_workbook_macro(&mut document, sheet, source, "Probe", &[]).unwrap();
        assert_eq!(run.immediate_output, ["Start\t3\t3", "42\t4", "1004\t4", "1004\t4"]);
        let saved = open(fs::read(folder.path().join("Tabs.xlsx")).unwrap()).unwrap();
        let tabs = &saved.presentation.workbook.as_ref().unwrap().sheets;
        assert_eq!(tabs.len(), 4);
        assert_eq!(tabs[0].name, "Start");
        assert_eq!(document.presentation().slides.len(), 1);
    }

    #[test]
    fn vba_workbooks_add_isolates_writes_and_rejects_closed_ranges() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub Probe()
    Dim book As Workbook, cellsOut As Range
    Range("A1").Value2 = 99
    Set book = Workbooks.Add()
    Debug.Print book.ReadOnly, book.Saved, Workbooks.Count, Len(book.Path)
    Set cellsOut = book.Worksheets(1).Range("A1:B1")
    cellsOut.Value2 = Array(12, 30)
    book.Worksheets(1).Range("C1").Formula = "=A1+B1"
    Debug.Print Range("C1").Value2, book.Saved, ThisWorkbook.Worksheets(1).Range("A1").Value2
    book.Close False
    Debug.Print Workbooks.Count, Range("A1").Value2
    On Error Resume Next
    cellsOut.Value2 = 8
    Debug.Print Err.Number <> 0
End Sub
"#;
        let run = run_workbook_macro(&mut document, sheet, source, "Probe", &[]).unwrap();
        assert_eq!(run.immediate_output, ["False\tTrue\t2\t0", "42\tFalse\t99", "1\t99", "True"]);
    }

    #[test]
    fn vba_workbooks_add_template_and_explicit_discard_keep_instances_separate() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub Probe()
    Dim first As Workbook, second As Workbook
    Set first = Workbooks.Add(Template:=xlWBATWorksheet)
    Set second = Workbooks.Add
    first.Worksheets(1).Cells(1, 1) = 11
    second.Worksheets(1).Cells(1, 1) = 22
    Debug.Print first.Name <> second.Name, Workbooks.Count, Range("A1").Value2
    On Error Resume Next
    first.Close
    Debug.Print Err.Number, Workbooks.Count
    Err.Clear
    first.Close SaveChanges:=False
    Debug.Print Err.Number, Workbooks.Count, second.Worksheets(1).Range("A1").Value2
    second.Close False
    Set first = Workbooks.Add(42)
    Debug.Print Err.Number, Workbooks.Count
End Sub
"#;
        let run = run_workbook_macro(&mut document, sheet, source, "Probe", &[]).unwrap();
        assert_eq!(run.immediate_output, ["True\t3\t22", "1004\t3", "0\t2\t22", "1004\t1"]);
    }

    #[test]
    fn vba_added_workbook_visibility_preserves_hidden_cells_and_active_sheet() {
        let folder = tempfile::tempdir().unwrap();
        let path = folder.path().join("Source.xlsx");
        let mut document = Document::new(blank(Kind::Workbook));
        document.set_file(Some(path.to_string_lossy().into_owned()));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub Main()
    Dim book As Workbook, first As Worksheet, other As Worksheet, saved As Range
    Set book = Workbooks.Add(xlWBATWorksheet)
    Set first = book.Worksheets(1)
    Set other = book.Worksheets.Add(After:=first)
    Set saved = other.Range("A1")
    saved.Value2 = 123
    other.Visible = xlSheetVeryHidden
    Debug.Print other.Visible, book.ActiveSheet.Index, saved.Value2
    On Error Resume Next
    first.Visible = False
    Debug.Print Err.Number, first.Visible
    Err.Clear
    other.Activate
    Debug.Print Err.Number, book.ActiveSheet.Index
    Err.Clear
    other.Select
    Debug.Print Err.Number, book.ActiveSheet.Index
    Err.Clear
    saved.Select
    Debug.Print Err.Number, book.ActiveSheet.Index
    Err.Clear
    other.Visible = 99
    Debug.Print Err.Number, other.Visible
    On Error GoTo 0
    saved.Value2 = 456
    book.SaveCopyAs "Hidden.xlsx"
    other.Visible = xlSheetHidden
    other.Visible = True
    Debug.Print other.Visible, saved.Value2, book.ActiveSheet.Index
    other.Select
    first.Visible = False
    book.SaveCopyAs "Second.xlsx"
    book.Close False
End Sub
"#;
        let run = run_workbook_macro(&mut document, sheet, source, "Main", &[]).unwrap();
        assert_eq!(run.immediate_output, ["2\t1\t123", "1004\t-1", "0\t2", "1004\t2", "0\t2", "1004\t2", "-1\t456\t1"]);
        let saved = open(fs::read(folder.path().join("Hidden.xlsx")).unwrap()).unwrap();
        let model = saved.presentation.workbook.as_ref().unwrap();
        assert_eq!(model.sheets.len(), 2);
        assert_eq!(model.sheets[1].state, ibis_doc_model::SheetState::VeryHidden);
        assert_eq!(model.sheets[1].hidden.as_ref().unwrap().cell(0, 0).unwrap().text, "456");
        let second = open(fs::read(folder.path().join("Second.xlsx")).unwrap()).unwrap();
        let second_model = second.presentation.workbook.as_ref().unwrap();
        assert_eq!(second_model.active_tab, 1);
        assert_eq!(second_model.sheets[0].state, ibis_doc_model::SheetState::Hidden);
        assert_eq!(sheet_of_slide(&second.presentation.slides[0]).unwrap().cell(0, 0).unwrap().text, "456");
        assert_eq!(document.presentation().slides.len(), 1);
    }

    #[test]
    fn vba_added_workbook_saves_a_new_package_without_overwriting_or_copying_the_caller() {
        let folder = tempfile::tempdir().unwrap();
        let path = folder.path().join("Source.xlsx");
        let bytes = blank_file(Kind::Workbook).unwrap();
        fs::write(&path, &bytes).unwrap();
        let mut document = Document::new(open(bytes.clone()).unwrap().presentation);
        document.set_file(Some(path.to_string_lossy().into_owned()));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub Probe()
    Dim book As Workbook
    Range("A1").Value2 = 789
    Set book = Workbooks.Add
    book.Worksheets(1).Range("A1:B1") = Array(3, 4)
    book.Worksheets(1).Range("C1").Formula = "=A1*B1"
    book.SaveAs FileFormat:=xlOpenXMLWorkbook, FileName:="New.xlsx"
    Debug.Print book.Saved, book.Name
    book.Worksheets(1).Cells(1, 2) = 7
    book.SaveCopyAs "Copy.xlsx"
    Debug.Print book.Saved, book.Name
    On Error Resume Next
    book.SaveAs "New.xlsx"
    Debug.Print Err.Number
    book.SaveCopyAs "../Escape.xlsx"
    Debug.Print Err.Number
    book.SaveAs "Source.xlsx"
    Debug.Print Err.Number
    book.Close False
End Sub
"#;
        let run = run_workbook_macro(&mut document, sheet, source, "Probe", &[]).unwrap();
        assert_eq!(run.immediate_output, ["True\tNew.xlsx", "False\tNew.xlsx", "58", "70", "70"]);
        assert_eq!(fs::read(&path).unwrap(), bytes);
        for (filename, expected) in [("New.xlsx", 12.), ("Copy.xlsx", 21.)] {
            let opened = open(fs::read(folder.path().join(filename)).unwrap()).unwrap();
            let data = sheet_of_slide(&opened.presentation.slides[0]).unwrap();
            assert_eq!(data.cell(0, 2).unwrap().value, ibis_doc_model::CellValue::Number(expected));
            assert!(data.cell(0, 2).unwrap().formula.is_some());
        }
    }

    #[test]
    fn vba_added_workbook_close_publishes_before_reactivating_the_previous_workbook() {
        let folder = tempfile::tempdir().unwrap();
        let path = folder.path().join("Caller.xlsx");
        let bytes = blank_file(Kind::Workbook).unwrap();
        fs::write(&path, &bytes).unwrap();
        let mut document = Document::new(open(bytes.clone()).unwrap().presentation);
        document.set_file(Some(path.to_string_lossy().into_owned()));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub Probe()
    Dim a As Workbook, b As Workbook
    Set a = Workbooks.Add
    Range("A1").Value2 = 3
    Set b = Workbooks.Add
    Range("A1").Value2 = 5
    On Error Resume Next
    b.Close True, "Caller.xlsx"
    Debug.Print Err.Number, Workbooks.Count, Range("A1").Value2
    On Error GoTo 0
    b.Close FileName:="Result.xlsx", SaveChanges:=True
    Debug.Print Workbooks.Count, Range("A1").Value2, ActiveWorkbook Is a
    a.Close False
End Sub
"#;
        let run = run_workbook_macro(&mut document, sheet, source, "Probe", &[]).unwrap();
        assert_eq!(run.immediate_output, ["70\t3\t5", "2\t3\tTrue"]);
        assert_eq!(fs::read(&path).unwrap(), bytes);
        let output = open(fs::read(folder.path().join("Result.xlsx")).unwrap()).unwrap();
        let data = sheet_of_slide(&output.presentation.slides[0]).unwrap();
        assert_eq!(data.cell(0, 0).unwrap().value, ibis_doc_model::CellValue::Number(5.));
    }

    #[test]
    fn vba_added_workbook_fill_uses_its_own_cells_and_validates_all_areas_first() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub Probe()
    Dim book As Workbook, ws As Worksheet, result As Variant
    Range("A1").Value2 = 999
    Set book = Workbooks.Add
    Set ws = book.Worksheets(1)
    ThisWorkbook.Activate
    ws.Range("A1").Value2 = 21
    ws.Range("B1").Formula = "=A1*2"
    ws.Range("B1").NumberFormat = "0.00"
    result = ws.Range("A1:B3").FillDown
    Debug.Print result, ws.Range("B3").Formula, ws.Range("B3").Value2, ws.Range("B3").NumberFormat
    ws.Range("A3:C3").FillRight
    ws.Range("C1:C3").FillUp
    ws.Range("B1:C1").FillLeft
    Debug.Print ws.Range("B1").Value2, ws.Range("C2").Value2, Range("A1").Value2
    On Error Resume Next
    ws.Range("C1,A3:A4").FillDown
    Debug.Print Err.Number, IsEmpty(ws.Range("A4").Value2)
    Err.Clear
    ws.Range("A3:A4,C1").FillDown
    Debug.Print Err.Number, ws.Range("A4").Value2
    Err.Clear
    ws.Range("A1:A2").FillDown 1
    Debug.Print Err.Number
    book.Close False
End Sub
"#;
        let run = run_workbook_macro(&mut document, sheet, source, "Probe", &[]).unwrap();
        assert_eq!(run.immediate_output, ["True\t=A3*2\t42\t0.00", "21\t21\t999", "1004\tTrue", "0\t21", "450"]);
    }

    #[test]
    fn vba_added_workbook_legacy_array_recalculates_and_refuses_partial_updates() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub Probe()
    Dim book As Workbook, ws As Worksheet, r As Range
    Set book = Workbooks.Add
    Set ws = book.Worksheets(1)
    Set r = ws.Range("B1:C2")
    ThisWorkbook.Activate
    ws.Range("A1").Value(10) = 5
    r.FormulaArray = "=A1+ROW(B1:C2)*10+COLUMN(B1:C2)"
    Debug.Print ws.Range("C2").CurrentArray.Address, ws.Range("C2").Value2
    ws.Range("A1").Value2 = 10
    On Error Resume Next
    ws.Range("C2").FormulaArray = "=99"
    Debug.Print Err.Number, ws.Range("C2").Value2
    Err.Clear
    ws.Range("A1").Value(11) = 42
    Debug.Print Err.Number, ws.Range("A1").Value2
    Err.Clear
    r.FormulaArray = "=3"
    Debug.Print Err.Number, ws.Range("C2").Value2, r.HasArray
    r.FormulaArray = Array(7, 8)
    Debug.Print r.HasArray, ws.Range("C2").Value2, IsEmpty(Range("C2").Value2)
End Sub
"#;
        let run = run_workbook_macro(&mut document, sheet, source, "Probe", &[]).unwrap();
        assert_eq!(run.immediate_output, [
            "$B$1:$C$2\t28", "1004\t33", "1004\t10", "0\t3\tTrue", "False\t8\tTrue",
        ]);
    }

    #[test]
    fn vba_added_workbook_formula2_spills_and_local_arrays_stay_in_their_workbook() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub Probe()
    Dim book As Workbook, ws As Worksheet
    Set book = Workbooks.Add
    Set ws = book.Worksheets(1)
    ThisWorkbook.Activate
    ws.Range("A1").Formula2 = "=SEQUENCE(2,2)"
    Debug.Print ws.Range("B2").SpillParent.Address, ws.Range("B2").Value2
    ws.Range("C1:C2").Formula2R1C1 = "=RC[-1]+1"
    Debug.Print ws.Range("C1").Formula2, ws.Range("C2").Value2
    ws.Range("D1:E1").Formula2Local = Array("=A1+1", "=B2+1")
    Debug.Print ws.Range("D1").Value2, ws.Range("E1").Value2
    On Error Resume Next
    ws.Range("B2").Formula2 = "=42"
    Debug.Print Err.Number, ws.Range("B2").Value2
    Err.Clear
    ws.Range("D1:E1").Formula2 = Array("=8", "=1+")
    Debug.Print Err.Number, ws.Range("D1").Value2
    Err.Clear
    ws.Range("A1").FormulaLocal = "=9"
    Debug.Print Err.Number, IsEmpty(ws.Range("B2").Value2), IsEmpty(Range("A1").Value2)
End Sub
"#;
        let run = run_workbook_macro(&mut document, sheet, source, "Probe", &[]).unwrap();
        assert_eq!(run.immediate_output, [
            "$A$1\t4", "=B1+1\t5", "2\t5", "1004\t4", "1004\t2", "0\tTrue\tTrue",
        ]);
    }

    #[test]
    fn vba_added_workbook_borderaround_validates_before_writing_only_the_perimeter() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub Probe()
    Dim book As Workbook, ws As Worksheet, r As Range
    Set book = Workbooks.Add
    Set ws = book.Worksheets(1)
    Set r = ws.Range("B2:D4")
    ThisWorkbook.Activate
    r.BorderAround Color:=RGB(30, 0, 0), Weight:=xlThick
    Debug.Print r.Borders(xlEdgeTop).Color, r.Borders(xlEdgeRight).Weight
    Debug.Print ws.Range("C3").Borders(xlEdgeBottom).LineStyle
    Debug.Print Range("B2").Borders(xlEdgeTop).LineStyle
    On Error Resume Next
    r.BorderAround ColorIndex:=3, Color:=0
    Debug.Print Err.Number, r.Borders(xlEdgeLeft).Color
    Err.Clear
    r.BorderAround ThemeColor:=xlThemeColorAccent2
    Debug.Print Err.Number, r.Borders(xlEdgeBottom).ThemeColor
End Sub
"#;
        let run = run_workbook_macro(&mut document, sheet, source, "Probe", &[]).unwrap();
        assert_eq!(run.immediate_output, ["30\t4", "-4142", "-4142", "1004\t30", "0\t6"]);
    }

    #[test]
    fn vba_added_workbook_merge_checks_partial_writes_and_preserves_the_owner() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub Probe()
    Dim book As Workbook, ws As Worksheet, r As Range
    Set book = Workbooks.Add
    Set ws = book.Worksheets(1)
    Set r = ws.Range("B2:C3")
    r.Merge Across:=True
    Debug.Print ws.Range("C3").MergeArea.Address
    ws.Range("B2").Value = "header"
    On Error Resume Next
    ws.Range("C2").Value = "blocked"
    Debug.Print Err.Number, ws.Range("B2").Value
    Err.Clear
    r.UnMerge
    ws.Range("C2").Value = "keep"
    r.MergeCells = True
    Debug.Print Err.Number, ws.Range("C2").Value
    Err.Clear
    Application.DisplayAlerts = False
    r.MergeCells = True
    Debug.Print Err.Number, ws.Range("C3").MergeArea.Address
    r.MergeCells = False
    Debug.Print r.MergeCells, ws.Range("B2").Value
End Sub
"#;
        let run = run_workbook_macro(&mut document, sheet, source, "Probe", &[]).unwrap();
        assert_eq!(run.immediate_output, [
            "$B$3:$C$3", "1004	header", "1004	keep", "0	$B$2:$C$3", "False	header",
        ]);
    }

    #[test]
    fn vba_added_workbook_autofit_and_relative_indentation_use_external_cells() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub Probe()
    Dim book As Workbook, r As Range
    Set book = Workbooks.Add
    Set r = book.Worksheets(1).Range("B2:B3")
    ThisWorkbook.Activate
    r.ColumnWidth = 2
    r.RowHeight = 5
    r.Value = "Text that needs a wide column"
    r.Columns.AutoFit
    r.Rows.AutoFit
    Debug.Print r.ColumnWidth > 2, r.RowHeight > 5
    r.Cells(1,1).IndentLevel = 13
    r.InsertIndent InsertAmount:=2
    Debug.Print r.Cells(1,1).IndentLevel, r.Cells(2,1).IndentLevel
    On Error Resume Next
    r.InsertIndent 1
    Debug.Print Err.Number, r.Cells(1,1).IndentLevel, r.Cells(2,1).IndentLevel
End Sub
"#;
        let run = run_workbook_macro(&mut document, sheet, source, "Probe", &[]).unwrap();
        assert_eq!(run.immediate_output, ["True	True", "15	2", "1004	15	2"]);
    }

    #[test]
    fn vba_added_workbook_axis_changes_use_only_the_target_sheet() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub Probe()
    Dim book As Workbook, ws As Worksheet, cols As Range, pair As Range
    Set book = Workbooks.Add
    Set ws = book.Worksheets(1)
    Set cols = ws.Columns("B:C")
    Set pair = ws.Rows("2:3")
    ThisWorkbook.Activate
    pair.RowHeight = 30
    cols.ColumnWidth = 20
    Debug.Print pair.RowHeight, cols.ColumnWidth > 19, pair.UseStandardHeight
    cols.Hidden = True
    Debug.Print cols.Hidden, ThisWorkbook.Worksheets(1).Columns("B:C").Hidden
    cols.Hidden = False
    cols.UseStandardWidth = True
    pair.UseStandardHeight = True
    Debug.Print cols.Hidden, cols.UseStandardWidth, pair.UseStandardHeight
    On Error Resume Next
    pair.RowHeight = 410
    Debug.Print Err.Number, pair.UseStandardHeight
    Err.Clear
    ws.Range("C3").Hidden = True
    Debug.Print Err.Number, cols.Hidden
End Sub
"#;
        let run = run_workbook_macro(&mut document, sheet, source, "Probe", &[]).unwrap();
        assert_eq!(run.immediate_output, [
            "30	True	False", "True	False", "False	True	True", "1004	True", "1004	False",
        ]);
    }

    #[test]
    fn vba_added_workbook_array_formula_roundtrip_preserves_groups_and_spill_ownership() {
        let folder = tempfile::tempdir().unwrap();
        let path = folder.path().join("Caller.xlsx");
        let bytes = blank_file(Kind::Workbook).unwrap();
        fs::write(&path, &bytes).unwrap();
        let mut document = Document::new(open(bytes.clone()).unwrap().presentation);
        document.set_file(Some(path.to_string_lossy().into_owned()));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Option Explicit
Sub Probe()
    Dim book As Workbook, ws As Worksheet
    Set book = Workbooks.Add
    Set ws = book.Worksheets(1)
    ws.Range("A1").Value2 = 5
    ws.Range("B1:C2").FormulaArray = "=A1+ROW(B1:C2)*10+COLUMN(B1:C2)"
    ws.Range("B1:C2").BorderAround Weight:=xlThick
    ws.Range("E1").Formula2 = "=SEQUENCE(2,2)"
    book.SaveAs FileName:="Arrays.xlsx", FileFormat:=xlOpenXMLWorkbook
    book.Close False
    Set book = Workbooks.Open(Filename:="Arrays.xlsx", ReadOnly:=True)
    Set ws = book.Worksheets(1)
    Debug.Print ws.Range("C2").CurrentArray.Address, ws.Range("C2").Value2
    Debug.Print ws.Range("B1:C2").Borders(xlEdgeTop).Weight, ws.Range("B1").HasSpill
    Debug.Print ws.Range("F2").SpillParent.Address, ws.Range("F2").Value2
    On Error Resume Next
    ws.Range("B1:C2").FormulaArray = "=7"
    Debug.Print Err.Number, ws.Range("C2").Value2
    book.Close False
End Sub
"#;
        let run = run_workbook_macro(&mut document, sheet, source, "Probe", &[]).unwrap();
        assert_eq!(run.immediate_output, ["$B$1:$C$2\t28", "4\tFalse", "$E$1\t4", "1004\t28"]);
        assert_eq!(fs::read(path).unwrap(), bytes);
    }

    #[test]
    fn vba_added_workbook_style_roundtrip_keeps_the_saved_copy_read_only() {
        let folder = tempfile::tempdir().unwrap();
        let path = folder.path().join("Caller.xlsx");
        let bytes = blank_file(Kind::Workbook).unwrap();
        fs::write(&path, &bytes).unwrap();
        let mut document = Document::new(open(bytes.clone()).unwrap().presentation);
        document.set_file(Some(path.to_string_lossy().into_owned()));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Option Explicit
Sub Probe()
    Dim book As Workbook, r As Range
    Set book = Workbooks.Add
    Set r = book.Worksheets(1).Range("B2:C3")
    r.Value = 17
    r.Font.Bold = True
    r.Interior.Color = RGB(11,22,33)
    r.Borders(xlEdgeBottom).LineStyle = xlDouble
    r.HorizontalAlignment = xlHAlignRight
    r.Locked = False
    r.WrapText = True
    r.Cells(1,1).ClearFormats
    r.Cells(1,2).ClearContents
    book.SaveAs FileName:="Styled.xlsx", FileFormat:=xlOpenXMLWorkbook
    book.Close False
    Set book = Workbooks.Open(Filename:="Styled.xlsx", ReadOnly:=True)
    Set r = book.Worksheets(1).Range("B2:C3")
    Debug.Print r.Cells(1,1).Font.Bold, r.Cells(1,1).Value2
    Debug.Print r.Cells(1,2).Font.Bold, IsEmpty(r.Cells(1,2).Value2)
    Debug.Print r.Cells(2,1).Interior.Color = RGB(11,22,33), r.Borders(xlEdgeBottom).LineStyle
    Debug.Print r.Cells(2,2).HorizontalAlignment, r.Cells(2,2).Locked, r.Cells(2,2).WrapText
    On Error Resume Next
    r.Clear
    Debug.Print Err.Number, r.Cells(2,2).Value2
    book.Close False
End Sub
"#;
        let run = run_workbook_macro(&mut document, sheet, source, "Probe", &[]).unwrap();
        assert_eq!(run.immediate_output, [
            "False	17", "True	True", "True	-4119", "-4152	False	True", "1004	17",
        ]);
        assert_eq!(fs::read(path).unwrap(), bytes);
    }

    #[test]
    fn vba_added_workbook_clear_distinguishes_formats_values_and_sparse_whole_sheet() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub Probe()
    Dim book As Workbook, tabOut As Worksheet, r As Range
    Range("A1") = "original"
    Set book = Workbooks.Add
    Set tabOut = book.Worksheets(1)
    Set r = tabOut.Range("A1:B2")
    r.Value = 45
    r.Font.Bold = True
    r.ClearFormats
    Debug.Print r.Cells(2,2).Value, r.Font.Bold
    r.Font.Italic = True
    tabOut.Range("Z500000") = 7
    tabOut.Cells.ClearContents
    Debug.Print IsEmpty(r.Cells(1,1).Value), IsEmpty(tabOut.Range("Z500000").Value), r.Font.Italic
    r.Value = "value"
    r.Clear
    Debug.Print IsEmpty(r.Cells(2,1).Value), r.Font.Italic, ThisWorkbook.Worksheets(1).Range("A1").Value
End Sub
"#;
        let run = run_workbook_macro(&mut document, sheet, source, "Probe", &[]).unwrap();
        assert_eq!(run.immediate_output, ["45	False", "True	True	True", "True	False	original"]);
    }

    #[test]
    fn vba_added_workbook_borders_keep_palette_and_display_format_separate() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub Probe()
    Dim book As Workbook, r As Range, edge As Object
    Set book = Workbooks.Add
    Set r = book.Worksheets(1).Range("B2:C3")
    Set edge = r.Borders(xlEdgeLeft)
    ThisWorkbook.Activate
    edge.LineStyle = xlContinuous
    edge.ColorIndex = 3
    Debug.Print edge.LineStyle, edge.ColorIndex, r.Borders(xlEdgeLeft).Color
    On Error Resume Next
    edge.ColorIndex = 90
    Debug.Print Err.Number, edge.ColorIndex
    Err.Clear
    r.DisplayFormat.Borders(xlEdgeLeft).Color = 0
    Debug.Print Err.Number, edge.ColorIndex
    Err.Clear
    r.Borders(xlEdgeLeft).LineStyle = xlNone
    Debug.Print Err.Number, edge.LineStyle
End Sub
"#;
        let run = run_workbook_macro(&mut document, sheet, source, "Probe", &[]).unwrap();
        assert_eq!(run.immediate_output, ["1	3	255", "1004	3", "438	3", "0	-4142"]);
    }

    #[test]
    fn vba_added_workbook_range_layout_and_protection_are_atomic() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub Probe()
    Dim book As Workbook, r As Range
    Set book = Workbooks.Add
    Set r = book.Worksheets(1).Range("B2:C3")
    r.IndentLevel = 2
    r.HorizontalAlignment = xlLeft
    r.VerticalAlignment = xlTop
    r.Orientation = -30
    r.WrapText = True
    r.Locked = False
    r.FormulaHidden = True
    r.NumberFormatLocal = "@"
    Debug.Print r.IndentLevel, r.HorizontalAlignment, r.VerticalAlignment, r.Orientation
    Debug.Print r.WrapText, r.Locked, r.FormulaHidden, r.NumberFormat
    On Error Resume Next
    r.Orientation = 100
    Debug.Print Err.Number, r.Orientation
End Sub
"#;
        let run = run_workbook_macro(&mut document, sheet, source, "Probe", &[]).unwrap();
        assert_eq!(run.immediate_output, [
            "2	-4131	-4160	-30", "True	False	True	@", "1004	-30",
        ]);
    }

    #[test]
    fn vba_added_workbook_styles_follow_their_owner_across_activation_and_tab_insertion() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub Probe()
    Dim book As Workbook, r As Range, f As Object, background As Object
    Set book = Workbooks.Add
    Set r = book.Worksheets(1).Range("B2:C3")
    Set f = r.Font
    Set background = r.Interior
    book.Worksheets.Add
    ThisWorkbook.Activate
    f.Bold = True
    f.Name = "Arial"
    f.Size = 15
    f.Italic = True
    background.Color = RGB(45, 23, 7)
    Debug.Print r.Font.Bold, r.Font.Name, r.Font.Size, r.Font.Italic, r.Interior.Color
    f.ThemeColor = 5
    f.TintAndShade = 0.25
    Debug.Print r.Font.ThemeColor, r.Font.TintAndShade
    background.ColorIndex = 3
    Debug.Print r.Interior.ColorIndex, IsEmpty(ThisWorkbook.Worksheets(1).Range("B2").Value)
    On Error Resume Next
    f.TintAndShade = 2
    Debug.Print Err.Number, f.TintAndShade
    Err.Clear
    r.DisplayFormat.Font.Bold = False
    Debug.Print Err.Number, f.Bold
End Sub
"#;
        let run = run_workbook_macro(&mut document, sheet, source, "Probe", &[]).unwrap();
        assert_eq!(run.immediate_output, [
            "True	Arial	15	True	464685", "5	0.25", "3	True", "1004	0.25", "438	True",
        ]);
        assert!(sheet_of_slide(&document.presentation().slides[0]).unwrap().cell(1, 1).is_none());
    }

    #[test]
    fn vba_added_workbook_formats_and_clears_text_without_changing_sheet_identity() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub Probe()
    Dim book As Workbook, tabOut As Worksheet, cell As Range
    Set book = Workbooks.Add
    Set tabOut = book.Worksheets(1)
    Set cell = tabOut.Range("B2")
    tabOut.Name = "明細"
    cell.NumberFormat = "@"
    cell.Value2 = "0012"
    Debug.Print book.Worksheets("明細").Range("B2").Value2, cell.Parent.Name
    cell.ClearContents
    Debug.Print IsEmpty(cell.Value2), cell.NumberFormat
    On Error Resume Next
    tabOut.Name = "Bad/Name"
    Debug.Print Err.Number, tabOut.Name
End Sub
"#;
        let run = run_workbook_macro(&mut document, sheet, source, "Probe", &[]).unwrap();
        assert_eq!(run.immediate_output, ["0012\t明細", "True\t@", "1004\t明細"]);
    }

    #[test]
    fn vba_workbook_file_format_uses_the_package_type_instead_of_the_file_name() {
        let folder = tempfile::tempdir().unwrap();
        let source = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let macro_book = folder.path().join("Macros.xlsm");
        crate::vba_inspector::save_new_project_copy(
            &source.source,
            &source.presentation,
            "Sub Auto_Open()\nRange(\"A1\").Value = 999\nEnd Sub\n",
            &macro_book,
        ).unwrap();
        fs::copy(&macro_book, folder.path().join("Renamed.xlsx")).unwrap();
        let macro_source = open(fs::read(&macro_book).unwrap()).unwrap();
        let template = macro_source.source
            .save_template(&macro_source.presentation, Default::default()).unwrap();
        fs::write(folder.path().join("Template.xltm"), template).unwrap();

        let mut document = Document::new(source.presentation);
        document.set_file(Some(folder.path().join("Caller.xlsx").to_string_lossy().into_owned()));
        let sheet = document.presentation().slides[0].id;
        let result = run_workbook_macro(
            &mut document, sheet,
            r#"
Sub ReadFormats()
    Dim external As Workbook, format As Excel.XlFileFormat
    Debug.Print ThisWorkbook.FileFormat = xlWorkbookDefault
    Set external = Workbooks.Open(Filename:="Renamed.xlsx", ReadOnly:=True)
    format = external.FileFormat
    Debug.Print format, format = Excel.xlOpenXMLWorkbookMacroEnabled, IsEmpty(external.Worksheets(1).Range("A1").Value)
    external.Close False
    On Error Resume Next
    Set external = Workbooks.Open(Filename:="Template.xltm", ReadOnly:=True)
    Debug.Print Err.Number, Workbooks.Count
    On Error GoTo 0
    Set external = Workbooks.Open(Filename:="Template.xltm", ReadOnly:=True, Editable:=True)
    Debug.Print external.FileFormat, external.FileFormat = xlOpenXMLTemplateMacroEnabled
End Sub
"#, "ReadFormats", &[],
        ).unwrap();
        assert_eq!(result.immediate_output, ["True", "52\tTrue\tTrue", "1004\t1", "53\tTrue"]);
    }

    #[test]
    fn vba_open_workbooks_copy_to_a_local_range_or_clipboard_without_changing_the_source() {
        let folder = tempfile::tempdir().unwrap();
        let input = folder.path().join("Source.xlsx");
        let opened = ibis_formats::open(ibis_formats::blank_file(ibis_formats::Kind::Workbook).unwrap()).unwrap();
        let mut source = Document::new(opened.presentation);
        let sheet = source.presentation().slides[0].id;
        let seed = r#"
Sub Seed()
    Range("A1").Value2 = 6
    Range("A1").Font.Bold = True
    Range("B1").Formula = "=A1*3"
    ThisWorkbook.Names.Add Name:="SourceLimit", RefersTo:="=Sheet1!$A$1"
    Range("C1").Formula = "=SourceLimit+1"
    Dim lookup As Worksheet
    Set lookup = Worksheets.Add(After:=Worksheets(1))
    lookup.Name = "Lookup"
    lookup.Range("A1").Value2 = 40
    lookup.StandardWidth = 18
    lookup.Visible = xlSheetHidden
    Worksheets(1).Range("D1").Formula = "=Lookup!$A$1+2"
    ThisWorkbook.Names.Add Name:="PricingConstant", RefersTo:="=25*2"
    Worksheets(1).Range("E1").Formula = "=PricingConstant+3"
    ThisWorkbook.Names.Add Name:="TaxConstant", RefersTo:="=4"
    Worksheets(1).Range("F1").Formula = "=TaxConstant+3"
End Sub
"#;
        super::super::run_workbook_macro(&mut source, sheet, seed, "Seed", &[]).unwrap();
        let bytes = opened.source.save(source.presentation(), Default::default()).unwrap();
        std::fs::write(&input, &bytes).unwrap();

        let local = ibis_formats::open(ibis_formats::blank_file(ibis_formats::Kind::Workbook).unwrap()).unwrap();
        let mut workbook = Document::new(local.presentation);
        workbook.set_file(Some(folder.path().join("Local.xlsm").to_string_lossy().into_owned()));
        let sheet = workbook.presentation().slides[0].id;
        let code = r#"
Sub CopyIn()
    Dim external As Workbook, origin As Worksheet
    Set external = Workbooks.Open(Filename:="Source.xlsx", ReadOnly:=True)
    Set origin = external.Worksheets(1)
    Debug.Print origin.Previous Is Nothing, origin.Next Is external.Worksheets("Lookup")
    Debug.Print origin.Next.Previous Is origin, origin.Next.Next Is Nothing, origin.Next.Visible
    Debug.Print origin.Next.StandardWidth > origin.StandardWidth, origin.StandardHeight > 0
    With origin.Range("B2")
        Debug.Print .Left > 0, .Top > 0, .Height = .RowHeight, .ColumnWidth > 0
        Debug.Print .UseStandardHeight, .UseStandardWidth
    End With
    Dim selected As Range
    Set selected = Application.Union(Arg1:=origin.Range("A1"), Arg2:=origin.Range("B1"), Arg4:=origin.Range("D1"))
    Debug.Print selected.Parent Is origin, selected.Address, selected.Areas.Count
    Set selected = Intersect(selected, origin.Range("B1:C1"))
    Debug.Print selected.Address, selected.Value2
    Debug.Print Intersect(selected, origin.Range("D1")) Is Nothing
    On Error Resume Next
    Set selected = Union(origin.Range("A1"), Range("A1"))
    Debug.Print Err.Number
    On Error GoTo 0
    origin.Range("A1:B1").Copy Destination:=Range("D2")
    Debug.Print Range("D2").Value2, Range("E2").Formula, Range("E2").Value2, Range("D2").Font.Bold
    origin.Range("A1:C1").Copy
    Debug.Print Application.CutCopyMode = xlCopy
    Range("G2:I2").PasteSpecial Paste:=xlPasteValues
    Debug.Print Range("G2").Value2, Range("H2").Value2, Range("I2").Value2, Range("I2").HasFormula
    On Error Resume Next
    origin.Range("A1:C1").Copy Destination:=Range("L2")
    Debug.Print Err.Number, IsEmpty(Range("L2").Value2)
    Err.Clear
    Range("D2").Copy Destination:=origin.Range("A1")
    Debug.Print Err.Number, origin.Range("A1").Value2
    On Error GoTo 0
    origin.Range("D1").Copy Destination:=Range("D3")
    Debug.Print Range("D3").Value2, InStr(Range("D3").Formula, "Source.xlsx") > 0
    origin.Range("E1").Copy Destination:=Range("E3")
    origin.Range("E1").Copy Destination:=Range("F3")
    Debug.Print Range("E3").Value2, Range("F3").Value2, ThisWorkbook.Names.Item("PricingConstant").RefersTo
    ThisWorkbook.Names.Add Name:="TaxConstant", RefersTo:="=100"
    On Error Resume Next
    origin.Range("F1").Copy Destination:=Range("G3")
    Debug.Print Err.Number, IsEmpty(Range("G3").Value2)
    On Error GoTo 0
    Application.DisplayAlerts = False
    origin.Range("F1").Copy Destination:=Range("G3")
    Application.DisplayAlerts = True
    Debug.Print Range("G3").Value2
    origin.Range("A1:B1").Copy
    external.Close
    Range("D5").Select
    ActiveSheet.Paste Link:=True
    Debug.Print Range("D5").Value2, Range("E5").Value2, IsArray(ThisWorkbook.LinkSources)
End Sub
"#;
        let output = super::super::run_workbook_macro(&mut workbook, sheet, code, "CopyIn", &[]).unwrap();
        assert_eq!(
            output.immediate_output,
            ["True\tTrue", "True\tTrue\t0", "True\tTrue", "True\tTrue\tTrue\tTrue", "True\tTrue", "True\t$A$1:$B$1,$D$1\t2", "$B$1\t18", "True", "1004", "6\t=D2*3\t18\tTrue", "True", "6\t18\t7\tFalse", "1004\tTrue", "1004\t6", "42\tTrue", "53\t53\t=25*2", "1004\tTrue", "103", "6\t18\tTrue"],
        );
        let saved = local.source.save(workbook.presentation(), Default::default()).unwrap();
        let reopened = ibis_formats::open(saved).unwrap().presentation;
        let tabs = reopened.workbook.as_ref().unwrap();
        let [link] = tabs.external_books.as_slice() else { panic!("expected one workbook link") };
        assert_eq!(link.name, "Source.xlsx");
        let worksheet = ibis_doc_model::sheet_calc::sheet_of_slide(&reopened.slides[0]).unwrap();
        let linked = worksheet.cell(4, 4).unwrap();
        assert_eq!(linked.value, ibis_doc_model::CellValue::Number(18.));
        assert!(linked.formula.as_ref().unwrap().contains("Source.xlsx"));
        let formula_copy = worksheet.cell(2, 3).unwrap();
        assert_eq!(formula_copy.value, ibis_doc_model::CellValue::Number(42.));
        assert!(formula_copy.formula.as_ref().unwrap().contains("Lookup"));
        assert_eq!(link.sheets.len(), 2);
        assert_eq!(worksheet.cell(2, 4).unwrap().value, ibis_doc_model::CellValue::Number(53.));
        assert!(tabs.names.iter().any(|name| name.name == "PricingConstant"));
        assert!(workbook.undo());
        assert!(workbook.presentation().workbook.as_ref().unwrap().external_books.is_empty());
        assert_eq!(std::fs::read(input).unwrap(), bytes);
    }

    #[test]
    fn vba_open_workbooks_resolve_read_only_global_and_local_names() {
        let folder = tempfile::tempdir().unwrap();
        let source = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut data = Document::new(source.presentation);
        let sheet = data.presentation().slides[0].id;
        run_workbook_macro(
            &mut data,
            sheet,
            r#"
Sub Seed()
    Worksheets(1).Name = "Input Data"
    Range("A1:B1").Value2 = Array(10, 25)
    Range("B1").NumberFormat = "0.00"
    ThisWorkbook.Names.Add Name:="Amount", RefersTo:="='Input Data'!$A$1"
    Worksheets(1).Names.Add Name:="Amount", RefersTo:="='Input Data'!$B$1", Visible:=False
    ThisWorkbook.Names.Add Name:="Pair", RefersTo:="='Input Data'!$A$1,'Input Data'!$B$1"
    ThisWorkbook.Names.Add Name:="Scalar", RefersTo:="=42"
End Sub
"#,
            "Seed",
            &[],
        )
        .unwrap();
        let data_path = folder.path().join("Data.xlsx");
        let bytes = source
            .source
            .save(data.presentation(), Default::default())
            .unwrap();
        std::fs::write(&data_path, &bytes).unwrap();
        let mut caller = Document::new(blank(Kind::Workbook));
        caller.set_file(Some(
            folder
                .path()
                .join("Caller.xlsm")
                .to_string_lossy()
                .into_owned(),
        ));
        let sheet = caller.presentation().slides[0].id;
        let result = run_workbook_macro(
            &mut caller,
            sheet,
            r#"
Sub ReadNames()
    Dim book As Workbook, entries As Names, item As Name, scoped As Name, ref As Range
    Dim pieces As Areas, piece As Range
    Set book = Workbooks.Open("Data.xlsx")
    Set entries = book.Names
    Set item = entries.Item(Index:="Amount")
    Set scoped = book.Worksheets(1).Names("Amount")
    Debug.Print entries.Count, book.Worksheets(1).Names.Count, item.Parent Is book, scoped.Visible
    Debug.Print item.RefersTo, scoped.RefersToR1C1, scoped Is book.Names("'Input Data'!Amount")
    Set ref = scoped.RefersToRange
    Debug.Print item.RefersToRange.Value2, ref.Value2, ref.Parent.Name
    Application.DecimalSeparator = ","
    Application.UseSystemSeparators = False
    Debug.Print ref.Text, ref.NumberFormat, ref.NumberFormatLocal
    Debug.Print IsNull(book.Worksheets(1).Range("A1:B1").Text), IsNull(book.Worksheets(1).Range("A1:B1").NumberFormat)
    Application.UseSystemSeparators = True
    Debug.Print book.Worksheets(1).Range("Amount").Value2
    Set ref = book.Worksheets(1).Range("Pair")
    Set pieces = ref.Areas
    Debug.Print ref.CountLarge, pieces.Count, pieces.Parent Is ref, pieces.Item(Index:=2).Value2
    For Each piece In pieces
        Debug.Print piece.Address, piece.Value2
    Next
    For Each item In entries
        Debug.Print item.Name
    Next
    On Error Resume Next
    Set ref = book.Names("Scalar").RefersToRange
    Debug.Print Err.Number
    Err.Clear
    scoped.Name = "Other"
    Debug.Print Err.Number
    Err.Clear
    book.Close
    Debug.Print scoped.Name
    Debug.Print Err.Number
End Sub
"#,
            "ReadNames",
            &[],
        )
        .unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "4\t1\tTrue\tFalse",
                "='Input Data'!$A$1\t='Input Data'!R1C2\tTrue",
                "10\t25\tInput Data",
                "25,00\t0.00\t0,00",
                "True\tTrue",
                "25",
                "2\t2\tTrue\t25",
                "$A$1\t10",
                "$B$1\t25",
                "'Input Data'!Amount",
                "Amount",
                "Pair",
                "Scalar",
                "1004",
                "1004",
                "91",
            ]
        );
        assert_eq!(std::fs::read(data_path).unwrap(), bytes);
        assert_eq!(caller.undo_len(), 0);
    }

    fn assert_external_query(seed: &str, query: &str, expected: &[&str]) {
        let dir = tempfile::tempdir().unwrap();
        let source = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut report = Document::new(source.presentation);
        let sheet = report.presentation().slides[0].id;
        let setup = format!("Sub Seed()\n{seed}\nEnd Sub");
        run_workbook_macro(&mut report, sheet, &setup, "Seed", &[]).unwrap();
        let bytes = source.source.save(report.presentation(), Default::default()).unwrap();
        let path = dir.path().join("Data.xlsx");
        fs::write(&path, &bytes).unwrap();
        let mut local = Document::new(blank(Kind::Workbook));
        local.set_file(Some(dir.path().join("Local.xlsm").to_str().unwrap().into()));
        let id = local.presentation().slides[0].id;
        let code = format!(r#"Sub Query()
    Dim book As Workbook, data As Worksheet
    Set book = Workbooks.Open("Data.xlsx", ReadOnly:=True)
    Set data = book.Worksheets(1)
{query}
End Sub"#);
        let output = run_workbook_macro(&mut local, id, &code, "Query", &[]).unwrap();
        assert_eq!(output.immediate_output, expected);
        assert_eq!(fs::read(path).unwrap(), bytes);
    }

    #[test]
    fn vba_open_workbooks_goto_resolves_local_names_before_cross_sheet_names() {
        assert_external_query(
            r#"
    Worksheets(1).Name = "Input"
    Worksheets.Add After:=Worksheets(1)
    ActiveSheet.Name = "Report"
    ThisWorkbook.Names.Add Name:="JumpTo", RefersTo:="=Report!$D$4"
    Worksheets(1).Names.Add Name:="JumpTo", RefersTo:="=Input!$B$2"
    ThisWorkbook.Names.Add Name:="OutputCell", RefersTo:="=Report!$C$3"
    ThisWorkbook.Names.Add Name:="NoRange", RefersTo:="=42"
"#,
            r#"
    data.Activate
    Application.Goto "JumpTo"
    Debug.Print ActiveSheet.Name, ActiveCell.Address
    Application.Goto "OutputCell"
    Debug.Print ActiveSheet.Name, ActiveCell.Address
    Application.Goto "JumpTo"
    Debug.Print ActiveSheet.Name, ActiveCell.Address
    On Error Resume Next
    Application.Goto "NoRange"
    Debug.Print Err.Number, ActiveCell.Address, Application.PreviousSelections(1).Address
"#,
            &["Input\t$B$2", "Report\t$C$3", "Report\t$D$4", "1004\t$D$4\t$C$3"],
        );
    }

    #[test]
    fn vba_open_workbooks_closed_snapshots_do_not_consume_history_capacity() {
        assert_external_query(
            "",
            r#"
    Range("C5").Select
    Application.Goto data.Range("A1")
    Application.Goto data.Range("B2")
    Application.Goto ThisWorkbook.Worksheets(1).Range("D4")
    book.Close False
    Application.Goto Range("E5")
    Application.Goto Range("F6")
    Debug.Print Application.PreviousSelections(3).Address
"#,
            &["$C$5"],
        );
    }

    fn run_local_import(document: &mut Document, source: &str, locale: &'static str) {
        use super::super::{WorkbookEventRuntime, WorkbookExecution, WorkbookMacro};
        let sheet = document.presentation().slides[0].id;
        let mut runner = WorkbookMacro::load(source).unwrap();
        let mut runtime = WorkbookEventRuntime::default();
        runtime.set_regional_test_profile(locale, true);
        runtime.dispatch(
            document,
            sheet,
            WorkbookExecution::Procedure {
                runner: &mut runner,
                procedure: "ReadLocalFields",
                form: None,
                arguments: &mut [],
            },
            &mut Default::default(),
            None,
            &mut true,
        ).unwrap();
    }

    #[test]
    fn vba_local_import_uses_the_host_decimal_and_respects_explicit_overrides() {
        let directory = tempfile::tempdir().unwrap();
        let root = std::fs::canonicalize(directory.path()).unwrap();
        fs::write(root.join("LocalFields.txt"), b"12,5\t12.5\r\n").unwrap();
        let source = r#"
Sub ReadLocalFields()
    Dim path As String, results As Worksheet
    Set results = ThisWorkbook.Worksheets(1)
    path = ThisWorkbook.Path & Application.PathSeparator & "LocalFields.txt"
    Workbooks.OpenText FileName:=path, Tab:=True, Local:=True
    results.Range("A1").Value2 = ActiveSheet.Range("A1").Value2
    ActiveWorkbook.Close False
    Workbooks.OpenText FileName:=path, Tab:=True, Local:=True, DecimalSeparator:=".", ThousandsSeparator:=","
    results.Range("A2").Value2 = ActiveSheet.Range("B1").Value2
    ActiveWorkbook.Close False
End Sub
"#;
        let mut document = Document::new(blank(Kind::Workbook));
        document.set_file(Some(root.join("Book.xlsm").to_string_lossy().into_owned()));
        run_local_import(&mut document, source, "fr-CA");
        let sheet = sheet_of_slide(&document.presentation().slides[0]).unwrap();
        for row in 0..2 {
            assert_eq!(sheet.cell(row, 0).unwrap().value, ibis_doc_model::CellValue::Number(12.5));
        }
    }

    #[test]
    fn vba_opentext_local_and_layout_native_probe() {
        use ibis_doc_model::CellValue::{Empty, Number, Text};
        let directory = tempfile::tempdir().unwrap();
        let path = std::env::var_os("IBIS_VBA_LOCALE_IMPORT_PATH")
            .map(PathBuf::from).unwrap_or_else(|| directory.path().join("LocalImport.xlsm"));
        let root = std::fs::canonicalize(path.parent().unwrap()).unwrap();
        let mut file = fs::File::create_new(root.join("LocalFields.txt")).unwrap();
        std::io::Write::write_all(&mut file, b"1.234,5\t1,234.5\t12,5\t12.5\r\n").unwrap();
        drop(file);
        let source = r#"
Public Sub ReadLocalFields()
    Dim path As String, results As Worksheet
    On Error GoTo Failed
    Set results = ThisWorkbook.Worksheets(1)
    path = ThisWorkbook.Path & Application.PathSeparator & "LocalFields.txt"
    Workbooks.OpenText FileName:=path, Origin:=65001, Tab:=True, Local:=True
    results.Range("A1").Value2 = TypeName(ActiveSheet.Range("A1").Value2)
    results.Range("A2").Value2 = ActiveSheet.Range("B1").Value2
    results.Range("A3").Value2 = TypeName(ActiveSheet.Range("C1").Value2)
    results.Range("A4").Value2 = ActiveSheet.Range("D1").Value2
    ActiveWorkbook.Close False
    Workbooks.OpenText FileName:=path, Origin:=65001, Tab:=True, Local:=True, DecimalSeparator:=",", ThousandsSeparator:="."
    results.Range("A5").Value2 = ActiveSheet.Range("A1").Value2
    results.Range("A6").Value2 = TypeName(ActiveSheet.Range("B1").Value2)
    results.Range("A7").Value2 = ActiveSheet.Range("C1").Value2
    ActiveWorkbook.Close False
    ProbeLayout path, 1, 8
    ProbeLayout path, 2, 9
    ProbeLayout path, 3, 10
    ProbeLayout path, 0, 11
    Exit Sub
Failed:
    results.Range("A12").Value2 = Err.Number
End Sub

Private Sub ProbeLayout(ByVal path As String, ByVal layout As Long, ByVal rowIndex As Long)
    On Error GoTo Failed
    Workbooks.OpenText FileName:=path, Origin:=65001, Tab:=True, TextVisualLayout:=layout
    ThisWorkbook.Worksheets(1).Cells(rowIndex, 1).Value2 = ActiveSheet.Range("B1").Value2
    ActiveWorkbook.Close False
    Exit Sub
Failed:
    ThisWorkbook.Worksheets(1).Cells(rowIndex, 1).Value2 = Err.Number
End Sub
"#;
        let blank = ibis_formats::open(blank_file(Kind::Workbook).unwrap()).unwrap();
        crate::vba_inspector::save_new_project_copy(&blank.source, &blank.presentation, source, &path).unwrap();
        let mut document = Document::new(blank.presentation);
        document.set_file(Some(path.to_string_lossy().into_owned()));
        run_local_import(&mut document, source, "ja-JP");
        let read = |book: &Presentation| {
            let sheet = sheet_of_slide(&book.slides[0]).unwrap();
            std::array::from_fn::<_, 12, _>(|row| sheet.cell(row as u32, 0).map_or(Empty, |cell| cell.value.clone()))
        };
        let result = read(document.presentation());
        if let Some(path) = std::env::var_os("IBIS_VBA_LOCALE_IMPORT_RESULT") {
            let native = ibis_formats::open(fs::read(path).unwrap()).unwrap();
            assert_eq!(read(&native.presentation), result);
        }
        assert_eq!(result, [
            Text("String".into()), Number(1234.5), Text("String".into()), Number(12.5),
            Number(1234.5), Text("String".into()), Number(12.5),
            Number(1234.5), Number(1234.5), Number(1004.), Number(1004.), Empty,
        ]);
    }

    #[test]
    fn vba_text_import_native_probe() {
        let directory = tempfile::tempdir().unwrap();
        let path = std::env::var_os("IBIS_VBA_TEXT_IMPORT_PROBE_PATH")
            .map(std::path::PathBuf::from)
            .unwrap_or_else(|| directory.path().join("TextProbe.xlsm"));
        let root = std::fs::canonicalize(path.parent().unwrap()).unwrap();
        let write = |name: &str, bytes: &[u8]| {
            use std::io::Write;
            std::fs::File::create_new(root.join(name)).unwrap().write_all(bytes).unwrap();
        };
        write("ParityFields.txt", b"skip\r\n001;;'a;b'|omit;1.234,5-\r\n002;;'a''b'|omit;30\r\n");
        write("ParityFixed.txt", b"007ABC2024/02/29\r\n");
        write("Parity932.txt", &[0x93, 0xfa, 0x96, 0x7b]);
        write("ParityCsv.csv", b"name,qty\r\napples,3\r\n");
        let source = r#"
Public Sub ReadTextProbe()
    Dim path As String, results As Worksheet, wb As Workbook
    On Error GoTo Failed
    Set results = ThisWorkbook.Worksheets(1)
    path = ThisWorkbook.Path & Application.PathSeparator
    Workbooks.OpenText FileName:=path & "ParityFields.txt", StartRow:=2, Origin:=65001, Semicolon:=True, Other:=True, OtherChar:="|", ConsecutiveDelimiter:=True, TextQualifier:=xlTextQualifierSingleQuote, FieldInfo:=Array(Array(1, xlTextFormat), Array(3, xlSkipColumn)), DecimalSeparator:=",", ThousandsSeparator:=".", TrailingMinusNumbers:=True
    results.Range("A1") = "id:" & ActiveSheet.Range("A1").Value2
    results.Range("A2") = ActiveSheet.Range("B1").Value2
    results.Range("A3") = ActiveSheet.Range("B2").Value2
    results.Range("A4") = ActiveSheet.Range("C1").Value2
    ActiveWorkbook.Close False
    Workbooks.OpenText path & "ParityFixed.txt", DataType:=xlFixedWidth, FieldInfo:=Array(Array(0, xlTextFormat), Array(3, xlSkipColumn), Array(6, xlYMDFormat))
    results.Range("A5") = "id:" & ActiveSheet.Range("A1").Value2
    results.Range("A6") = ActiveSheet.Range("B1").Value2
    ActiveWorkbook.Close False
    Workbooks.OpenText path & "Parity932.txt", Origin:=932
    results.Range("A7") = ActiveSheet.Range("A1").Value2
    ActiveWorkbook.Close False
    Set wb = Workbooks.Open(path & "ParityCsv.csv", ReadOnly:=True)
    results.Range("A8") = ActiveWorkbook.Name
    results.Range("A9") = wb.Worksheets(1).Range("B2").Value2
    wb.Close False
    Exit Sub
Failed:
    results.Range("A10") = Err.Number
End Sub
"#;
        let blank = ibis_formats::open(ibis_formats::blank_file(ibis_formats::Kind::Workbook).unwrap()).unwrap();
        crate::vba_inspector::save_new_project_copy(&blank.source, &blank.presentation, source, &path).unwrap();
        let mut document = ibis_doc_model::Document::new(blank.presentation);
        document.set_file(Some(path.to_string_lossy().into_owned()));
        let sheet = document.presentation().slides[0].id;
        super::super::run_workbook_macro(&mut document, sheet, source, "ReadTextProbe", &[]).unwrap();
        let read = |book: &ibis_doc_model::Presentation| {
            let sheet = ibis_doc_model::sheet_calc::sheet_of_slide(&book.slides[0]).unwrap();
            std::array::from_fn::<_, 10, _>(|row| sheet.cell(row as u32, 0)
                .map_or(ibis_doc_model::CellValue::Empty, |cell| cell.value.clone()))
        };
        let result = read(document.presentation());
        if let Some(path) = std::env::var_os("IBIS_VBA_TEXT_IMPORT_EXCEL_RESULT") {
            let native = ibis_formats::open(std::fs::read(path).unwrap()).unwrap();
            assert_eq!(read(&native.presentation), result);
        }
        use ibis_doc_model::CellValue::{Empty, Number, Text};
        assert_eq!(result, [
            Text("id:001".into()), Text("omit".into()), Text("omit".into()), Number(-1234.5),
            Text("id:007".into()), Number(45351.), Text("日本".into()), Text("ParityCsv.csv".into()),
            Number(3.), Empty,
        ]);
    }

    #[test]
    fn vba_opentext_matches_japanese_windows_excel_origins() {
        let cases = include_str!("../../../../test/fixtures/portable-office/opentext.tsv");
        assert_eq!(cases.lines().skip(1).count(), 40);
        for row in cases.lines().skip(1) {
            let fields: Vec<_> = row.split('\t').collect();
            let origin = Value::Long(fields[0].parse().unwrap());
            let bytes: Vec<u8> = fields[1].split(',').map(|n| n.parse().unwrap()).collect();
            let opened = encoding::open_encoding(Some(&origin), 932).and_then(|enc| decode_text(&bytes, &enc));
            if matches!(origin, Value::Long(1..=3)) {
                assert_eq!(opened.unwrap(), fields[2], "Open: {row}");
            } else {
                assert_eq!(opened.unwrap_err().number, 1004, "Open: {row}");
            }
            let result = open_text_encoding(Some(&origin), 932).and_then(|enc| decode_text(&bytes, &enc));
            if fields[3] == "0" {
                assert_eq!(result.unwrap(), fields[2], "{row}");
            } else {
                assert_eq!(result.unwrap_err().number, fields[3].parse::<i32>().unwrap(), "{row}");
            }
        }
    }

    #[test]
    fn vba_opentext_legacy_origins_use_the_japanese_windows_code_page() {
        for page in [1252, 10000] {
            let origin = Value::Long(page);
            let encoding = super::open_text_encoding(Some(&origin), 932).unwrap();
            assert!(matches!(encoding, super::ImportEncoding::Standard(ibis_formats::csv::TextEncoding::ShiftJis)));
            assert!(matches!(super::open_text_encoding(Some(&origin), 1252).unwrap(), super::ImportEncoding::CodePage(_)));
        }
    }

    #[test]
    fn vba_open_rejects_numeric_code_pages_without_adding_a_workbook() {
        let folder = tempfile::tempdir().unwrap();
        let root = std::fs::canonicalize(folder.path()).unwrap();
        std::fs::write(root.join("letters.txt"), "Letters").unwrap();
        let mut document = Document::new(blank(Kind::Workbook));
        document.set_file(Some(root.join("Local.xlsm").to_string_lossy().into_owned()));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub Main()
    Dim path As String, wb As Workbook
    path = ThisWorkbook.Path & Application.PathSeparator & "letters.txt"
    Set wb = Workbooks.Open(FileName:=path, Origin:=xlMSDOS)
    Debug.Print ActiveSheet.Range("A1").Value2
    wb.Close False
    On Error Resume Next
    Set wb = Workbooks.Open(FileName:=path, Origin:=65001)
    Debug.Print Err.Number, Workbooks.Count
    Err.Clear
    Workbooks.OpenText FileName:=path, Origin:=65001
    Debug.Print ActiveSheet.Range("A1").Value2
    ActiveWorkbook.Close False
End Sub
"#;
        let output = run_workbook_macro(&mut document, sheet, source, "Main", &[]).unwrap();
        assert_eq!(output.immediate_output, ["Letters", "1004\t1", "Letters"]);
    }

    #[test]
    fn vba_opentext_decodes_explicit_code_pages_before_adding_a_book() {
        let folder = tempfile::tempdir().unwrap();
        let root = std::fs::canonicalize(folder.path()).unwrap();
        std::fs::write(root.join("chinese.txt"), [214, 208, 206, 196]).unwrap();
        std::fs::write(root.join("arabic.txt"), [0xe3, 0xd1, 0xcd, 0xc8, 0xc7]).unwrap();
        std::fs::write(root.join("big.txt"), [0xfe, 0xff, 0x65, 0xe5, 0x67, 0x2c]).unwrap();
        std::fs::write(root.join("bad.txt"), [0x81]).unwrap();
        let mut document = ibis_doc_model::Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        document.set_file(Some(root.join("Local.xlsm").to_string_lossy().into_owned()));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub Main()
    Dim path As String
    path = ThisWorkbook.Path & Application.PathSeparator
    Debug.Print xlMacintosh, xlWindows, xlMSDOS
    Workbooks.OpenText path & "chinese.txt", Origin:=936
    Debug.Print ActiveSheet.Range("A1").Value2
    ActiveWorkbook.Close False
    Workbooks.OpenText path & "arabic.txt", Origin:=1256
    Debug.Print ActiveSheet.Range("A1").Value2
    ActiveWorkbook.Close False
    On Error Resume Next
    Workbooks.OpenText path & "big.txt", Origin:=1201
    Debug.Print Err.Number, Workbooks.Count
    Err.Clear
    Workbooks.OpenText path & "bad.txt", Origin:=936
    Debug.Print Err.Number, Workbooks.Count
    Err.Clear
    Workbooks.OpenText path & "bad.txt", Origin:=99999
    Debug.Print Err.Number, Workbooks.Count
End Sub
"#;
        let output = super::super::run_workbook_macro(&mut document, sheet, source, "Main", &[]).unwrap();
        assert_eq!(output.immediate_output, ["1\t2\t3", "中文", "مرحبا", "1004\t1", "1004\t1", "1004\t1"]);
    }

    #[test]
    fn vba_opentext_preserves_fields_and_rejects_invalid_options_atomically() {
        let folder = tempfile::tempdir().unwrap();
        let root = std::fs::canonicalize(folder.path()).unwrap();
        std::fs::write(root.join("records.txt"), "skip\r\n001;;'a;b'|omit;1.234,5-\r\n002;;'a''b'|omit;30\r\n").unwrap();
        std::fs::write(root.join("fixed.txt"), "007ABC2024/02/29\n").unwrap();
        std::fs::write(root.join("jp.txt"), [0x93, 0xfa, 0x96, 0x7b]).unwrap();
        let mut document = ibis_doc_model::Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        document.set_file(Some(root.join("Local.xlsm").to_string_lossy().into_owned()));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub Main()
    Dim path As String
    path = ThisWorkbook.Path & Application.PathSeparator
    Workbooks.OpenText Filename:=path & "records.txt", StartRow:=2, Origin:=65001, Semicolon:=True, Other:=True, OtherChar:="|", ConsecutiveDelimiter:=True, TextQualifier:=xlTextQualifierSingleQuote, FieldInfo:=Array(Array(1, xlTextFormat), Array(2, xlGeneralFormat), Array(3, xlSkipColumn)), DecimalSeparator:=",", ThousandsSeparator:=".", TrailingMinusNumbers:=True
    With ActiveSheet
        Debug.Print .Range("A1").Value2, .Range("B1").Value2, .Range("B2").Value2, .Range("C1").Value2
    End With
    ActiveWorkbook.Close False
    Workbooks.OpenText path & "fixed.txt", DataType:=xlFixedWidth, FieldInfo:=Array(Array(0, xlTextFormat), Array(3, xlSkipColumn), Array(6, xlYMDFormat))
    Debug.Print ActiveSheet.Range("A1").Value2, TypeName(ActiveSheet.Range("B1").Value)
    ActiveWorkbook.Close False
    Workbooks.OpenText path & "jp.txt", Origin:=932
    Debug.Print ActiveSheet.Range("A1").Value2
    ActiveWorkbook.Close False
    On Error Resume Next
    Workbooks.OpenText path & "jp.txt", Origin:=65001
    Debug.Print Err.Number, Workbooks.Count
    Err.Clear
    Workbooks.OpenText path & "fixed.txt", DataType:=xlFixedWidth, FieldInfo:=Array(Array(1, xlTextFormat))
    Debug.Print Err.Number, Workbooks.Count
    Err.Clear
    Workbooks.OpenText path & "records.txt", Other:=True
    Debug.Print Err.Number, Workbooks.Count
End Sub
"#;
        let output = super::super::run_workbook_macro(&mut document, sheet, source, "Main", &[]).unwrap();
        assert_eq!(output.immediate_output, [
            "001\ta;b\ta'b\t-1234.5", "007\tDate", "日本", "1004\t1", "1004\t1", "1004\t1"
        ]);
    }

    #[test]
    fn vba_opens_csv_and_text_files_as_read_only_one_sheet_workbooks() {
        let folder = tempfile::tempdir().unwrap();
        let root = std::fs::canonicalize(folder.path()).unwrap();
        std::fs::write(root.join("data.csv"), "name,qty,when\nb,2,2020/1/3\n\"a,1\",1.5,\n").unwrap();
        std::fs::write(root.join("data.txt"), "skip\nname;qty\nb;2\n").unwrap();
        let mut document = ibis_doc_model::Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        document.set_file(Some(root.join("Local.xlsm").to_string_lossy().into_owned()));
        let sheet = document.presentation().slides[0].id;
        let code = r#"
Sub Main()
    Dim wb
    Set wb = Workbooks.Open(ThisWorkbook.Path & Application.PathSeparator & "data.csv")
    With wb.Sheets(1)
        Debug.Print wb.Name, .Name, .Range("B2").Value, .Range("A3").Value, TypeName(.Range("C2").Value), wb.FileFormat, ActiveWorkbook.Name
    End With
    On Error Resume Next
    wb.Sheets(1).Range("A1").Value = "x"
    Debug.Print Err.Number <> 0
    On Error GoTo 0
    wb.Close False
    Workbooks.OpenText ThisWorkbook.Path & Application.PathSeparator & "data.txt", StartRow:=2, DataType:=xlDelimited, Semicolon:=True
    Debug.Print ActiveWorkbook.Name, ActiveSheet.Range("A1").Value, ActiveSheet.Range("B2").Value, ActiveWorkbook.FileFormat
    ActiveWorkbook.Close False
    Debug.Print ActiveWorkbook.Name
End Sub
"#;
        let result = super::super::run_workbook_macro(&mut document, sheet, code, "Main", &[]).unwrap();
        assert_eq!(result.immediate_output, [
            "data.csv\tdata\t2\ta,1\tDate\t6\tdata.csv",
            "True",
            "data.txt\tname\t2\t-4158",
            "Local.xlsm",
        ]);
        assert_eq!(std::fs::read_to_string(root.join("data.csv")).unwrap(), "name,qty,when\nb,2,2020/1/3\n\"a,1\",1.5,\n");
    }

    #[test]
    fn vba_open_workbooks_goto_switches_windows_and_expires_closed_history() {
        assert_external_query(
            r#"Worksheets(1).Name = "Imported""#,
            r#"
    Range("C5").Select
    Application.Goto Reference:=data.Range("A1:B2"), Scroll:=True
    Debug.Print ActiveWorkbook.Name, Selection.Address, Application.PreviousSelections(1).Address
    Application.Goto "[Data.xlsx]Imported!R6C7"
    Debug.Print ActiveCell.Address, Application.PreviousSelections(1).Address
    Application.Goto ThisWorkbook.Worksheets(1).Range("D4")
    Debug.Print ActiveWorkbook.Name, Application.PreviousSelections(1).Parent.Name
    book.Close False
    Debug.Print Application.PreviousSelections(1).Address
"#,
            &["Data.xlsx\t$A$1:$B$2\t$C$5", "$G$6\t$A$1:$B$2", "Local.xlsm\tImported", "$C$5"],
        );
    }

    #[test]
    fn vba_open_workbooks_selections_are_window_local_and_evaluate_uses_active_snapshot() {
        assert_external_query(
            r#"Range("A1") = 35"#,
            r#"
    Range("A1") = 19
    Range("B3").Select
    On Error Resume Next
    data.Range("A1").Select
    Debug.Print Err.Number
    On Error GoTo 0
    data.Activate
    Range("C1:E3,G6").Select
    Range("D2").Activate
    Debug.Print Selection.Address, ActiveCell.Address
    Debug.Print Application.Evaluate("A1+7"), Evaluate("A1+1")
    ThisWorkbook.Activate
    Debug.Print Selection.Address, ActiveCell.Address
    data.Activate
    Debug.Print Application.Selection.Address, Application.ActiveCell.Address
"#,
            &["1004", "$C$1:$E$3,$G$6\t$D$2", "42\t36", "$B$3\t$B$3", "$C$1:$E$3,$G$6\t$D$2"],
        );
    }

    #[test]
    fn vba_open_workbooks_explicit_activation_retargets_reads_and_protects_local_cells() {
        assert_external_query(
            r#"
    Worksheets(1).Name = "Source"
    Range("A1") = 93
    Worksheets.Add After:=Worksheets(1)
    ActiveSheet.Name = "Second"
    Worksheets("Second").Range("A1") = 71
"#,
            r#"
    Range("A1") = 12
    data.Activate
    Debug.Print ActiveWorkbook.Name, ActiveSheet.Name, Cells(1, 1).Value2
    Debug.Print Application.Range("A1").Value2, ActiveCell.Parent.Name, Selection.Parent.Name
    On Error Resume Next
    Range("A1") = 88
    Debug.Print Err.Number
    On Error GoTo 0
    Worksheets("Second").Activate
    Debug.Print Application.ActiveSheet.Name, ActiveSheet.Cells(1, 1).Value2
    ThisWorkbook.Activate
    Debug.Print ActiveWorkbook.Name, Range("A1").Value2
    book.Activate
    Debug.Print ActiveSheet.Name, ThisWorkbook.ActiveSheet.Range("A1").Value2
    book.Close False
    Debug.Print ActiveWorkbook.Name, Cells(1, 1).Value2
"#,
            &["Data.xlsx	Source	93", "93	Source	Source", "1004", "Second	71",
                "Local.xlsm	12", "Second	12", "Local.xlsm	12"],
        );
    }

    #[test]
    fn vba_open_workbooks_read_indexed_borders_without_aliasing_local_handles() {
        assert_external_query(
            r#"
    Range("A1:B1").Borders(xlEdgeBottom).LineStyle = xlContinuous
    Range("A1:B1").Borders(xlEdgeBottom).Color = RGB(20, 40, 60)
"#,
            r#"
    Dim edges As Object, edge As Object
    Set edges = data.Range("A1:B1").Borders
    Set edge = edges.Item(xlEdgeBottom)
    Debug.Print edges.Count, edge.Parent.Address, edge.Parent.Parent.Parent.Name
    Debug.Print edge.LineStyle = xlContinuous, edges(xlEdgeBottom).Color = RGB(20, 40, 60)
    Debug.Print data.Range("A1:B1").Borders(xlEdgeTop).LineStyle = xlLineStyleNone
    On Error Resume Next
    edge.LineStyle = xlDouble
    Debug.Print Err.Number, edge.LineStyle = xlContinuous
    Err.Clear
    Set edge = edges.Item(99)
    Debug.Print Err.Number
    Err.Clear
    book.Close False
    Debug.Print edges.Count
    Debug.Print Err.Number
"#,
            &["4\t$A$1:$B$1\tData.xlsx", "True\tTrue", "True", "1004\tTrue", "1004", "91"],
        );
    }

    #[test]
    fn vba_external_page_setup_uses_source_definitions_and_printed_sections() {
        assert_external_query(
            r#"
    With ActiveSheet.PageSetup
        .Orientation = xlLandscape
        .PrintArea = "$B$2:$C$4"
        .PrintTitleRows = "$1:$2"
        .CenterHeader = "regular"
        .FirstPage.LeftHeader.Text = "cover"
        .EvenPage.RightFooter.Text = "even"
        .DifferentFirstPageHeaderFooter = True
        .OddAndEvenPagesHeaderFooter = True
        .PrintGridlines = True
        .PrintQuality = Array(300, 600)
    End With
"#,
            r#"
    Dim setup As PageSetup, cover As Object
    Set setup = data.PageSetup
    Set cover = setup.FirstPage.LeftHeader
    Debug.Print setup.Parent Is data, setup.Orientation = xlLandscape, setup.PrintGridlines
    Debug.Print setup.PrintArea, setup.PrintTitleRows, setup.PrintQuality(1), setup.PrintQuality(Index:=2)
    Debug.Print setup.CenterHeader, cover.Text, setup.EvenPage.RightFooter.Text
    On Error Resume Next
    cover.Text = "changed"
    Debug.Print Err.Number, cover.Text
    Err.Clear
    book.Close False
    Debug.Print setup.PrintArea
    Debug.Print Err.Number
"#,
            &["True\tTrue\tTrue", "$B$2:$C$4\t$1:$2\t300\t600", "regular\tcover\teven", "1004\tcover", "91"],
        );
    }

    #[test]
    fn vba_external_tables_retain_source_identity_and_reject_edits() {
        assert_external_query(
            r#"
    Dim t As ListObject
    Range("B2").Value = "Code"
    Range("B3").Value = 42
    Set t = ActiveSheet.ListObjects.Add(xlSrcRange, Range("B2:B4"), , xlYes)
    t.Name = "Sales"
"#,
            r#"
    Dim t As ListObject, tables As ListObjects
    Set tables = data.ListObjects
    Debug.Print tables.Count, tables(1).Name, data.ListObjects("sales").Range.Address
    For Each t In tables
        Debug.Print t.HeaderRowRange.Address, t.DataBodyRange.Address, t.DataBodyRange.Cells(1, 1).Value2
        Debug.Print t Is data.Range("B3").ListObject, t.Parent Is data
    Next
    Set t = tables.Item(Index:=1)
    Dim column As ListColumn, row As ListRow
    Debug.Print t.ShowHeaders, t.ShowTotals, TypeName(t.ShowTableStyleRowStripes)
    Set column = t.ListColumns("code")
    Debug.Print column.Index, column.DataBodyRange.Address, column.Parent Is t
    Debug.Print t.ListColumns(1).Name, t.ListRows.Count, t.ListRows(1).Range.Value2
    For Each row In t.ListRows
        Debug.Print row.Index, row.Range.Address
    Next
    On Error Resume Next
    column.Delete
    Debug.Print Err.Number
    Err.Clear
    t.Unlist
    Debug.Print Err.Number, tables.Count
    Err.Clear
    Debug.Print tables("unknown").Name
    Debug.Print Err.Number
    Err.Clear
    book.Close False
    Debug.Print t.Name
    Debug.Print Err.Number
"#,
            &["1\tSales\t$B$2:$B$4", "$B$2\t$B$3:$B$4\t42", "True\tTrue", "True\tFalse\tBoolean",
              "1\t$B$3:$B$4\tTrue", "Code\t2\t42", "1\t$B$3", "2\t$B$4", "1004", "1004\t1", "9", "91"],
        );
    }

    #[test]
    fn vba_external_hyperlinks_filter_multi_area_ranges_and_preserve_source_bytes() {
        assert_external_query(
            r#"
    ActiveSheet.Hyperlinks.Add Anchor:=Range("D2"), Address:="", SubAddress:="Sheet1!A1", TextToDisplay:="Top"
    ActiveSheet.Hyperlinks.Add Anchor:=Range("A1"), Address:="https://example.org/", ScreenTip:="Read", TextToDisplay:="Info"
"#,
            r#"
    Dim links As Hyperlinks, item As Hyperlink
    Set links = data.Hyperlinks
    Debug.Print links.Count, links(1).Address, data.Hyperlinks(2).SubAddress
    Debug.Print data.Range("A1:B2").Hyperlinks.Count, data.Range("A1").Hyperlinks(1).ScreenTip
    For Each item In data.Range("D2,A1").Hyperlinks
        Debug.Print item.Range.Address, item.TextToDisplay
    Next
    Set item = links(1)
    On Error Resume Next
    item.Delete
    Debug.Print Err.Number, links.Count
    Err.Clear
    book.Close False
    Debug.Print item.Address
    Debug.Print Err.Number
"#,
            &["2\thttps://example.org/\tSheet1!A1", "1\tRead", "$A$1\tInfo", "$D$2\tTop", "1004\t2", "91"],
        );
    }

    #[test]
    fn vba_external_comments_keep_note_ownership_order_and_utf16_boundaries() {
        assert_external_query(
            r#"
    Range("A3").AddComment "third"
    Range("B1").AddComment "a😀b"
"#,
            r#"
    Dim notes As Comments, item As Comment
    Set notes = data.Comments
    Debug.Print notes.Count, notes(1).Parent.Address, data.Comments(2).Text
    Debug.Print data.Range("B1").NoteText(, 2, 2), data.Range("C3").Comment Is Nothing
    For Each item In notes
        Debug.Print item.Parent.Address, item.Text
    Next
    Set item = data.Range("B1").Comment
    On Error Resume Next
    item.Text "replacement"
    Debug.Print Err.Number, item.Text
    Err.Clear
    item.Delete
    Debug.Print Err.Number, notes.Count
    Err.Clear
    book.Close False
    Debug.Print item.Text
    Debug.Print Err.Number
"#,
            &["2\t$B$1\tthird", "😀\tTrue", "$B$1\ta😀b", "$A$3\tthird", "1004\ta😀b", "1004\t2", "91"],
        );
    }

    #[test]
    fn vba_external_validation_reads_the_source_rule_and_checks_the_source_value() {
        assert_external_query(
            r#"
    Range("A1").Value2 = 3
    Range("A2").Value2 = 9
    Range("A1:A2").Validation.Add xlValidateWholeNumber, xlValidAlertStop, xlBetween, 2, 5
    Range("A1:A2").Validation.InputTitle = "Allowed"
"#,
            r#"
    Dim rule As Validation
    Range("A1").Value2 = 99
    Set rule = data.Range("A1").Validation
    Debug.Print rule.Parent.Address, rule.Type = xlValidateWholeNumber, rule.InputTitle
    Debug.Print rule.Value, data.Range("A2").Validation.Value, data.Range("B1").Validation.Value
    Debug.Print rule.Formula1, rule.Formula2
    On Error Resume Next
    rule.Delete
    Debug.Print Err.Number, rule.InputTitle
    Err.Clear
    Debug.Print data.Range("B1").Validation.Type
    Debug.Print Err.Number
    Err.Clear
    book.Close False
    Debug.Print rule.Value
    Debug.Print Err.Number
"#,
            &["$A$1\tTrue\tAllowed", "True\tFalse\tTrue", "2\t5", "1004\tAllowed", "1004", "91"],
        );
    }

    #[test]
    fn vba_external_display_format_resolves_rules_against_the_source_sheet() {
        assert_external_query(
            r#"
    Dim rule As FormatCondition
    Range("A1").Value2 = 5
    Range("A2").Value2 = 7
    Set rule = Range("A1:A2").FormatConditions.Add(Type:=xlExpression, Formula1:="=A1=5")
    rule.Font.Bold = True
    rule.Interior.Color = RGB(255, 0, 0)
    Range("A1").Borders(xlEdgeBottom).LineStyle = xlContinuous
"#,
            r#"
    Dim df As DisplayFormat
    Set df = data.Range("A1").DisplayFormat
    Debug.Print df.Font.Bold, df.Interior.Color, data.Range("A1").Font.Bold
    Debug.Print df.Font.Parent.Parent.Address, df.Borders(xlEdgeBottom).LineStyle = xlContinuous
    Debug.Print IsNull(data.Range("A1:A2").DisplayFormat.Font.Bold), df.Locked
    On Error Resume Next
    df.Font.Bold = False
    Debug.Print Err.Number, df.Font.Bold
    Err.Clear
    book.Close False
    Debug.Print df.Locked
    Debug.Print Err.Number
"#,
            &["True\t255\tFalse", "$A$1\tTrue", "True\tTrue", "1004\tTrue", "91"],
        );
    }

    #[test]
    fn vba_open_workbooks_keep_external_format_objects_read_only() {
        assert_external_query(
            r#"
    Range("A1:B1").Font.Bold = True
    Range("A1").Font.Italic = True
    Range("A1").Interior.Color = RGB(10, 20, 30)
    Range("A1").HorizontalAlignment = xlCenter
    Range("A1").WrapText = True
"#,
            r#"
    Dim style As Object
    Set style = data.Range("A1:B1").Font
    Debug.Print style.Bold, IsNull(style.Italic), style.Parent.Address
    Debug.Print data.Range("A1").Interior.Color = RGB(10, 20, 30)
    Debug.Print data.Range("A1").HorizontalAlignment = xlCenter, IsNull(data.Range("A1:B1").WrapText)
    On Error Resume Next
    style.Bold = False
    Debug.Print Err.Number, style.Bold
    Err.Clear
    book.Close False
    Debug.Print style.Bold
    Debug.Print Err.Number
"#,
            &["True\tTrue\t$A$1:$B$1", "True", "True\tTrue", "1004\tTrue", "91"],
        );
    }

    #[test]
    fn vba_open_workbooks_find_continuation_keeps_workbook_identity_and_validates_after() {
        assert_external_query(
            r#"
    Range("A1") = "key"
    Range("A2") = "keyboard"
    Range("B2") = "KEY"
"#,
            r#"
    Range("A2") = "key"
    Dim source As Range, hit As Range
    Set source = data.Range("A1:B2")
    Set hit = source.Find(What:="key", After:=data.Range("A1"), LookAt:=xlWhole, SearchOrder:=xlByRows)
    Debug.Print hit.Address, hit.Parent.Parent.Name
    Set hit = source.FindNext(hit)
    Debug.Print hit.Address, source.FindPrevious(hit).Address
    On Error Resume Next
    Set hit = source.Find("key", Range("A1"))
    Debug.Print Err.Number
    Err.Clear
    Set hit = Range("A1:B2").Find("key", data.Range("A1"))
    Debug.Print Err.Number
    On Error GoTo 0
    book.Close False
"#,
            &["$B$2\tData.xlsx", "$A$1\t$B$2", "1004", "1004"],
        );
    }

    #[test]
    fn vba_open_workbooks_read_saved_protection_without_unlocking_the_source() {
        assert_external_query(
            r#"
    ActiveSheet.Protect AllowFiltering:=True, AllowFormattingRows:=True, Scenarios:=False
    ActiveSheet.EnableSelection = xlUnlockedCells
    ThisWorkbook.Protect Structure:=True
"#,
            r#"
    Debug.Print book.ProtectStructure, book.ProtectWindows
    Debug.Print data.ProtectContents, data.ProtectDrawingObjects, data.ProtectScenarios, data.EnableSelection
    Dim flags As Object
    Set flags = data.Protection
    Debug.Print flags.AllowFiltering, flags.AllowFormattingRows, flags.AllowFormattingColumns
    On Error Resume Next
    Debug.Print flags.AllowFiltering(1)
    Debug.Print Err.Number
    Err.Clear
    On Error GoTo 0
    book.Close False
    On Error Resume Next
    Debug.Print flags.AllowFiltering
    Debug.Print Err.Number
"#,
            &["True\tFalse", "True\tTrue\tFalse\t1", "True\tTrue\tFalse", "450", "91",],
        );
    }

    #[test]
    fn vba_open_workbooks_pass_qualified_external_ranges_to_worksheet_functions() {
        assert_external_query(
            r#"
    Range("A1") = 5
    Range("A2") = 7
    Range("B1") = 3
    Range("B2") = 2
"#,
            r#"
    Range("A1:A2") = 100
    Debug.Print WorksheetFunction.Sum(data.Range("A1:A2"), Range("A1"))
    Debug.Print Application.Sum(data.Range("B1,A2"))
    Debug.Print WorksheetFunction.SumProduct(data.Range("A1:A2"), data.Range("B1:B2"))
    Debug.Print Application.Index(data.Range("A1:B2"), 2, 1)
    Dim hit As Range
    Set hit = Application.Index(data.Range("A1:A2,B1:B2"), 2, 1, 2)
    Debug.Print hit.Address, hit.Value2, hit.Parent.Parent.Name
    book.Close False
    On Error Resume Next
    Debug.Print Application.Sum(hit)
    Debug.Print Err.Number
"#,
            &["112", "10", "29", "7", "$B$2\t2\tData.xlsx", "91",],
        );
    }

    #[test]
    fn vba_open_workbooks_retain_source_for_special_cells_and_axis_differences() {
        assert_external_query(
            r#"
    Range("A1:B2") = 4
    Range("B2").Formula = "=A1+1"
    Rows(2).Hidden = True
"#,
            r#"
    Dim source As Range, result As Range
    Set source = data.Range("A1:B2")
    Set result = source.SpecialCells(Type:=xlCellTypeFormulas, Value:=xlNumbers)
    Debug.Print result.Address, result.Value2, result.Parent.Parent.Name
    Debug.Print source.SpecialCells(xlCellTypeVisible).Address
    Debug.Print source.SpecialCells(xlCellTypeConstants).Count
    Debug.Print source.RowDifferences(Comparison:=data.Range("A1")).Address
    Debug.Print source.ColumnDifferences(data.Range("A1")).Address
    On Error Resume Next
    Debug.Print source.RowDifferences(Range("A1")).Address
    Debug.Print Err.Number
    Err.Clear
    Debug.Print source.SpecialCells(xlCellTypeBlanks).Address
    Debug.Print Err.Number
    On Error GoTo 0
    book.Close False
"#,
            &["$B$2\t5\tData.xlsx", "$A$1:$B$1", "3", "$B$2", "$B$2", "1004", "1004",],
        );
    }

    #[test]
    fn vba_open_workbooks_read_outline_levels_and_hidden_axes_from_the_external_sheet() {
        assert_external_query(
            r#"
    Rows(2).Group
    Rows(2).Hidden = True
    Columns(3).Group
    Columns(3).Hidden = True
"#,
            r#"
    Debug.Print data.Rows(2).Hidden, data.Rows(2).OutlineLevel, data.Rows(1).OutlineLevel
    Debug.Print data.Columns(3).Hidden, data.Columns(3).OutlineLevel, data.Columns(2).Hidden
    Debug.Print IsNull(data.Range("A1:A2").EntireRow.Hidden), IsNull(data.Range("B1:C1").EntireColumn.OutlineLevel)
    On Error Resume Next
    Debug.Print data.Range("A1").Hidden
    Debug.Print Err.Number
    Err.Clear
    Debug.Print data.Range("A1").OutlineLevel
    Debug.Print Err.Number
    On Error GoTo 0
    book.Close False
"#,
            &["True\t2\t1", "True\t2\tFalse", "True\tTrue", "1004", "1004",],
        );
    }

    #[test]
    fn vba_open_workbooks_keep_spill_anchors_in_the_source_workbook() {
        assert_external_query(
            r#"
    Range("B2").Formula2 = "=SEQUENCE(2,2)"
    Range("E3").Value2 = 99
    Range("E2").Formula2 = "=SEQUENCE(2)"
"#,
            r#"
    Dim anchor As Range
    Set anchor = data.Range("C3").SpillParent
    Debug.Print anchor.Address, anchor.SpillingToRange.Address, anchor.Parent.Parent.Name
    Debug.Print data.Range("B2:C3").HasSpill, IsNull(data.Range("A1:C3").HasSpill)
    Debug.Print data.Range("E2").HasSpill, data.Range("E3").Value2
    On Error Resume Next
    Debug.Print data.Range("C3").SpillingToRange.Address
    Debug.Print Err.Number
    Err.Clear
    Debug.Print data.Range("B2:C2").SpillParent.Address
    Debug.Print Err.Number
    On Error GoTo 0
    book.Close False
"#,
            &["$B$2\t$B$2:$C$3\tData.xlsx", "True\tTrue", "False\t99", "1004", "1004"],
        );
    }

    #[test]
    fn vba_open_workbooks_read_legacy_arrays_and_merges_from_the_external_sheet() {
        assert_external_query(
            r#"
    Range("B1:C2").FormulaArray = "=3"
    Range("D2:E3").Merge
"#,
            r#"
    Debug.Print data.Range("C2").CurrentArray.Address, data.Range("C2").FormulaArray
    Debug.Print data.Range("C2").HasArray, IsNull(data.Range("A1:C2").HasArray)
    Debug.Print data.Range("E3").MergeArea.Address, IsNull(data.Range("D2:F3").MergeCells)
    On Error Resume Next
    Debug.Print data.Range("A1").CurrentArray.Address
    Debug.Print Err.Number
    Err.Clear
    Debug.Print data.Range("D2:E3").MergeArea.Address
    Debug.Print Err.Number
    On Error GoTo 0
    book.Close False
"#,
            &["$B$1:$C$2\t=3", "True\tTrue", "$D$2:$E$3\tTrue", "1004", "1004",],
        );
    }

    #[test]
    fn vba_open_workbooks_reads_macro_workbook_data_without_running_its_code() {
        let dir = tempfile::tempdir().unwrap();
        let source = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut report = Document::new(source.presentation);
        let sheet = report.presentation().slides[0].id;
        run_workbook_macro(
            &mut report,
            sheet,
            r#"Sub Seed()
    Worksheets(1).Name = "Data"
    Range("A1").Value2 = 12
    Range("B1").Formula = "=A1*2"
    Range("A1").Locked = False
    Range("B1").FormulaHidden = True
    Worksheets.Add(After:=Worksheets(1)).Name = "Private Data"
    Worksheets("Private Data").Range("A1").Value2 = "hidden data"
    Worksheets("Private Data").Visible = xlSheetVeryHidden
End Sub"#,
            "Seed",
            &[],
        )
        .unwrap();
        let import = dir.path().join("Report.xlsm");
        crate::vba_inspector::save_new_project_copy(
            &source.source,
            report.presentation(),
            "Sub Auto_Open()\nRange(\"A1\").Value2 = 999\nEnd Sub\n",
            &import,
        )
        .unwrap();
        let original_bytes = fs::read(&import).unwrap();
        let mut destination = Document::new(blank(Kind::Workbook));
        destination.set_file(Some(
            dir.path().join("Dashboard.xlsm").to_str().unwrap().into(),
        ));
        let sheet = destination.presentation().slides[0].id;
        let result = run_workbook_macro(
            &mut destination, sheet,
            r#"Sub ImportReport()
    Dim external As Workbook, found As Workbook, data As Worksheet, values As Variant, row As Range
    Set external = Workbooks.Open(Filename:="Report.xlsm", ReadOnly:=True, UpdateLinks:=0)
    Set found = Workbooks("report.xlsm")
    Debug.Print (external Is found), Workbooks(2).Name, external.ReadOnly, Workbooks.Count, external.Worksheets.Count
    Set found = GetObject(PathName:=external.FullName, Class:="Excel.SheetMacroEnabled.12")
    Debug.Print (external Is found)
    Set found = GetObject("./Report.xlsm")
    Debug.Print (external Is found)
    For Each found In Workbooks
        Debug.Print found.Name
    Next found
    Set data = external.Worksheets("data")
    Debug.Print data.Range("B1").HasFormula, data.Range("A1").HasFormula, IsNull(data.Range("A1:B1").HasFormula)
    Debug.Print data.Range("A1").Locked, data.Range("B1").FormulaHidden
    Debug.Print IsNull(data.Range("A1,B1").Locked), IsNull(data.Range("A1:B1").FormulaHidden)
    Debug.Print data.Range("Z1").Locked, data.Range("Z1").FormulaHidden
    Debug.Print data.Range("A1").MergeCells, data.Range("B1").MergeArea.Address
    Debug.Print data.Range("A1:B1").EntireColumn.Address, data.Range("A1").EntireRow.Address
    values = data.Range("A1:B1").Value2
    Debug.Print data.Cells(1, "A").Value, data.Range("B1").Formula, data.Range("A1:B1").Address
    Debug.Print external.CodeName, data.CodeName, external.Worksheets("Private Data").Visible
    Debug.Print external.Worksheets("Private Data").Cells(1, 1).Value2
    Debug.Print external.Sheets.Count, external.Sheets(2).Name
    Debug.Print data.UsedRange.Rows.Count, data.UsedRange.Columns.Count, data.Rows.Count
    Debug.Print data.Cells(data.Rows.Count, 1).End(xlUp).Address
    Debug.Print data.Range(data.Cells(1, 1), data.Cells(1, 2)).Address
    Debug.Print data.Range("A1,B2").Address(External:=True)
    Debug.Print data.Range("A1,B2").Address(RowAbsolute:=False, ColumnAbsolute:=False, ReferenceStyle:=xlR1C1, RelativeTo:=data.Range("B2"))
    Debug.Print data.Range("A1").CurrentRegion.Offset(1).Resize(3, 1).Address
    For Each row In data.UsedRange.Rows
        Debug.Print row.Address
    Next row
    Debug.Print ThisWorkbook.Name, ActiveWorkbook.Name
    ThisWorkbook.Worksheets(1).Range("A1:B1").Value2 = values
    external.Close SaveChanges:=False
    Debug.Print Workbooks.Count
    On Error Resume Next
    Debug.Print data.Name
    Debug.Print Err.Number
    Err.Clear
    Debug.Print Workbooks("Report.xlsm").Name
    Debug.Print Err.Number
    Err.Clear
    Set found = GetObject("Report.xlsm")
    Debug.Print Err.Number
End Sub"#,
            "ImportReport", &[],
        ).unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "True\tReport.xlsm\tTrue\t2\t2",
                "True",
                "True",
                "Dashboard.xlsm",
                "Report.xlsm",
                "True\tFalse\tTrue",
                "False\tTrue",
                "True\tTrue",
                "True\tFalse",
                "False\t$B$1",
                "$A:$B\t$1:$1",
                "12\t=A1*2\t$A$1:$B$1",
                "ThisWorkbook\tSheet1\t2",
                "hidden data",
                "2\tPrivate Data",
                "1\t2\t1048576",
                "$A$1",
                "$A$1:$B$1",
                "[Report.xlsm]Data!$A$1,$B$2",
                "R[-1]C[-1],RC",
                "$A$2:$A$4",
                "$A$1:$B$1",
                "Dashboard.xlsm\tDashboard.xlsm",
                "1",
                "91",
                "9",
                "432",
            ]
        );
        let grid = sheet_of_slide(destination.presentation().slide(sheet).unwrap()).unwrap();
        assert_eq!(
            grid.cell(0, 0).unwrap().value,
            ibis_doc_model::CellValue::Number(12.0)
        );
        assert_eq!(
            grid.cell(0, 1).unwrap().value,
            ibis_doc_model::CellValue::Number(24.0)
        );
        assert_eq!(destination.undo_len(), 1);
        assert_eq!(fs::read(import).unwrap(), original_bytes);
    }

    #[test]
    fn vba_open_workbooks_rejects_writes_bad_options_and_paths_without_changing_the_collection() {
        let folder = tempfile::tempdir().unwrap();
        let outside = tempfile::tempdir().unwrap();
        let bytes = blank_file(Kind::Workbook).unwrap();
        fs::write(folder.path().join("Local.xlsx"), &bytes).unwrap();
        fs::write(folder.path().join("bad.xlsx"), b"a,b\n1,2").unwrap();
        fs::write(outside.path().join("Outside.xlsx"), &bytes).unwrap();
        #[cfg(unix)]
        std::os::unix::fs::symlink(
            outside.path().join("Outside.xlsx"),
            folder.path().join("Link.xlsx"),
        )
        .unwrap();
        let mut books = OpenWorkbooks::default();
        let workbook = folder.path().join("Current.xlsm");
        let root = workbook.to_str();
        assert_eq!(
            books
                .open(root, &[Value::Text("../Outside.xlsx".into())], 1252)
                .unwrap_err()
                .number,
            70
        );
        assert_eq!(
            books
                .open(root, &[Value::Text("bad.xlsx".into())], 1252)
                .unwrap_err()
                .number,
            1004
        );
        #[cfg(unix)]
        assert_eq!(
            books
                .open(root, &[Value::Text("Link.xlsx".into())], 1252)
                .unwrap_err()
                .number,
            70
        );
        assert_eq!(books.handles().count(), 0);

        let mut document = Document::new(blank(Kind::Workbook));
        document.set_file(root.map(str::to_owned));
        let sheet = document.presentation().slides[0].id;
        let result = run_workbook_macro(
            &mut document,
            sheet,
            r#"
Sub CheckScope()
    Dim book As Workbook, oldSheet As Worksheet
    On Error Resume Next
    Set book = Workbooks.Open(Filename:="Local.xlsx", UpdateLinks:=3)
    Debug.Print Err.Number, Workbooks.Count
    Err.Clear
    Set book = Workbooks.Open(Filename:="Local.xlsx", ReadOnly:=False)
    Debug.Print Err.Number, Workbooks.Count
    Err.Clear
    Set book = Workbooks.Open("Local.xlsx")
    Set oldSheet = book.Worksheets(1)
    oldSheet.Range("A1").Value2 = 9
    Debug.Print Err.Number, Workbooks.Count
    Err.Clear
    book.Close SaveChanges:=True
    Debug.Print Err.Number, Workbooks.Count
    Err.Clear
    book.Close
    Set book = Workbooks.Open("Local.xlsx")
    Debug.Print book.Worksheets(1).Range("A1").Value2
    Debug.Print oldSheet.Name
    Debug.Print Err.Number, Workbooks.Count
End Sub"#,
            "CheckScope",
            &[],
        )
        .unwrap();
        assert_eq!(
            result.immediate_output,
            ["1004\t1", "1004\t1", "1004\t2", "1004\t2", "", "91\t2"]
        );
        assert_eq!(document.undo_len(), 0);
        assert_eq!(fs::read(folder.path().join("Local.xlsx")).unwrap(), bytes);
    }
}
