// SPDX-License-Identifier: AGPL-3.0-only

use ibis_calc::formula::{Expr, parse};
use ibis_doc_model::{
    Command, EMU_PER_POINT, Emu, Media, MediaFormat, SheetCommand, SheetHeaderFooter, SheetPrint,
    SlideId, sheet::{HeaderFooterPictureColor, SheetHeaderFooterPicture},
};
use ibis_vba::{HostError, ObjectHandle, Value, VbaArray};

use crate::header_footer::{PrintTitles, replace_section, split_sections};

use super::{
    APPLICATION_OBJECT, MAX_CELL_WRITES, MAX_COLUMN, MAX_ROW, RangeAddress, RangeObject,
    WORKSHEET_HANDLE_MASK, WorksheetHost, XL_CREATOR_CODE, address_flag, parse_range_at,
    range_geometry_argument,
};

const BASE: u64 = 1 << 60;
const GRAPHIC_BASE: u64 = BASE | (1 << 55);
const GRAPHIC_SHEET_BITS: u32 = 52;
const GRAPHIC_SHEET_MASK: u64 = (1 << GRAPHIC_SHEET_BITS) - 1;
const SHEET_INDEX_BITS: u32 = 56;
const SHEET_INDEX_MASK: u64 = (1 << SHEET_INDEX_BITS) - 1;
const XL_AUTOMATIC: i32 = -4105;
const XL_PORTRAIT: i32 = 1;
const XL_LANDSCAPE: i32 = 2;
const XL_DOWN_THEN_OVER: i32 = 1;
const XL_OVER_THEN_DOWN: i32 = 2;
const XL_PAPER_USER: i32 = 256;
const XL_PAGE_BREAK_MANUAL: i32 = -4135;
const XL_PAGE_BREAK_NONE: i32 = -4142;
const MAX_MANUAL_PAGE_BREAKS: usize = 1026;
const PRINT_ERRORS: [&str; 4] = ["displayed", "blank", "dash", "NA"];
const HEADER_FOOTER_LIMIT: usize = 255;
const PRINT_TITLES: &str = "_xlnm.Print_Titles";

pub(crate) const PAPER_SIZE_ENUM: &[(&str, i32)] = &[
    ("xlPaperLetter", 1),
    ("xlPaperLetterSmall", 2),
    ("xlPaperTabloid", 3),
    ("xlPaperLedger", 4),
    ("xlPaperLegal", 5),
    ("xlPaperStatement", 6),
    ("xlPaperExecutive", 7),
    ("xlPaperA3", 8),
    ("xlPaperA4", 9),
    ("xlPaperA4Small", 10),
    ("xlPaperA5", 11),
    ("xlPaperB4", 12),
    ("xlPaperB5", 13),
    ("xlPaperFolio", 14),
    ("xlPaperQuarto", 15),
    ("xlPaper10x14", 16),
    ("xlPaper11x17", 17),
    ("xlPaperNote", 18),
    ("xlPaperEnvelope9", 19),
    ("xlPaperEnvelope10", 20),
    ("xlPaperEnvelope11", 21),
    ("xlPaperEnvelope12", 22),
    ("xlPaperEnvelope14", 23),
    ("xlPaperCsheet", 24),
    ("xlPaperDsheet", 25),
    ("xlPaperEsheet", 26),
    ("xlPaperEnvelopeDL", 27),
    ("xlPaperEnvelopeC5", 28),
    ("xlPaperEnvelopeC3", 29),
    ("xlPaperEnvelopeC4", 30),
    ("xlPaperEnvelopeC6", 31),
    ("xlPaperEnvelopeC65", 32),
    ("xlPaperEnvelopeB4", 33),
    ("xlPaperEnvelopeB5", 34),
    ("xlPaperEnvelopeB6", 35),
    ("xlPaperEnvelopeItaly", 36),
    ("xlPaperEnvelopeMonarch", 37),
    ("xlPaperEnvelopePersonal", 38),
    ("xlPaperFanfoldUS", 39),
    ("xlPaperFanfoldStdGerman", 40),
    ("xlPaperFanfoldLegalGerman", 41),
    ("xlPaperUser", XL_PAPER_USER),
];

pub(super) fn constant(name: &str) -> Option<i32> {
    Some(match name {
        "xlautomatic" => XL_AUTOMATIC,
        "xlpagebreakautomatic" => XL_AUTOMATIC,
        "xlpagebreakmanual" => XL_PAGE_BREAK_MANUAL,
        "xlpagebreaknone" => XL_PAGE_BREAK_NONE,
        "xlportrait" => XL_PORTRAIT,
        "xllandscape" => XL_LANDSCAPE,
        "xldownthenover" => XL_DOWN_THEN_OVER,
        "xloverthendown" => XL_OVER_THEN_DOWN,
        "xlprinterrorsdisplayed" => 0,
        "xlprinterrorsblank" => 1,
        "xlprinterrorsdash" => 2,
        "xlprinterrorsna" => 3,
        _ => return PAPER_SIZE_ENUM.iter()
            .find_map(|(member, code)| name.eq_ignore_ascii_case(member).then_some(*code)),
    })
}

fn quality_axis(arguments: &[Value]) -> Result<Option<usize>, HostError> {
    match arguments {
        [] | [Value::Missing] => Ok(None),
        [index] => match range_geometry_argument(Some(index))? {
            Some(index @ (1 | 2)) => Ok(Some(index as usize - 1)),
            _ => Err(HostError::new(1004, "PrintQuality index must be 1 or 2")),
        },
        _ => Err(HostError::new(450, "PrintQuality takes one optional index")),
    }
}

fn quality_value(dpi: Option<u32>) -> Value {
    match dpi {
        None => Value::Empty,
        Some(dpi) => i32::try_from(dpi)
            .map(Value::Long)
            .unwrap_or_else(|_| Value::Double(f64::from(dpi))),
    }
}

fn quality_dpi(value: &Value) -> Result<Option<u32>, HostError> {
    let dpi = required_number(value)?.round_ties_even();
    if (1.0..=f64::from(u32::MAX)).contains(&dpi) {
        Ok(Some(dpi as u32))
    } else {
        Err(HostError::new(1004, "PrintQuality requires a positive DPI"))
    }
}

fn picture_points(data: &[u8], width: u32, height: u32) -> (f64, f64) {
    ibis_doc_model::raster_size_points(data)
        .unwrap_or((0.75 * f64::from(width), 0.75 * f64::from(height)))
}

fn graphic_pixels(format: MediaFormat, data: &[u8]) -> Option<(u32, u32)> {
    if format != MediaFormat::Tiff {
        return crate::shell::shape_items::validated_picture_size(format, data);
    }
    let image = image::ImageReader::with_format(
        std::io::Cursor::new(data), image::ImageFormat::Tiff,
    );
    let dimensions = image.into_dimensions().ok()?;
    let (width, height) = dimensions;
    (width > 0 && height > 0).then_some(dimensions)
}

fn required_number(value: &Value) -> Result<f64, HostError> {
    let number = match value {
        Value::Null => return Err(HostError::new(94, "Invalid use of Null")),
        Value::Empty | Value::Boolean(false) => Some(0.0),
        Value::Boolean(true) => Some(-1.0),
        Value::Text(text) => text.trim().parse().ok(),
        value => value.worksheet_number(),
    };
    number
        .filter(|number| number.is_finite())
        .ok_or_else(|| HostError::new(13, "Page measurement requires a number"))
}

pub(super) fn measurement(name: &str, arguments: &[Value]) -> Result<Option<Value>, HostError> {
    let number = match arguments {
        [] | [Value::Missing] => return Err(HostError::new(449, "A measurement is required")),
        [value] => required_number(value)?,
        _ => return Err(HostError::new(450, "A single measurement is required")),
    };
    let points = number
        * if name == "inchestopoints" {
            72.0
        } else {
            72.0 / 2.54
        };
    if !points.is_finite() {
        return Err(HostError::new(6, "Page measurement overflow"));
    }
    Ok(Some(Value::Double(points)))
}

fn margin(value: &Value, maximum: Emu) -> Result<Emu, HostError> {
    let size = required_number(value)? * EMU_PER_POINT as f64;
    if !(0.0..=maximum as f64).contains(&size) || size >= i64::MAX as f64 {
        return Err(HostError::new(1004, "Invalid page margin"));
    }
    Ok(size.round() as Emu)
}

fn margin_index(name: &str) -> Option<usize> {
    ["leftmargin", "rightmargin", "topmargin", "bottommargin"]
        .iter()
        .position(|&member| name == member)
}

fn fit_pages_value(pages: u32) -> Value {
    if pages == 0 {
        Value::Boolean(false)
    } else {
        Value::Long(pages as i32)
    }
}

pub(super) fn header_footer_section(name: &str) -> Option<(bool, usize)> {
    let (section, footer) = if let Some(section) = name.strip_suffix("header") {
        (section, false)
    } else {
        (name.strip_suffix("footer")?, true)
    };
    ["left", "center", "right"]
        .iter()
        .position(|&known| section == known)
        .map(|index| (footer, index))
}

pub(super) fn picture_position(name: &str) -> Option<usize> {
    let (footer, section) = header_footer_section(name.strip_suffix("picture")?)?;
    Some(usize::from(footer) * 3 + section)
}

fn header_footer_text(code: &Option<String>, section: usize) -> String {
    let (left, center, right) = split_sections(code.as_deref().unwrap_or_default());
    match section {
        0 => left,
        1 => center,
        _ => right,
    }
}

fn set_header_footer_text(
    code: &mut Option<String>,
    section: usize,
    value: &Value,
) -> Result<(), HostError> {
    let text = match value {
        Value::Text(text) => text,
        Value::Empty => "",
        Value::Null => return Err(HostError::new(94, "Invalid use of Null")),
        _ => return Err(HostError::new(13, "Header or footer text must be a String")),
    };
    let too_long = || HostError::new(1004, "Header or footer text exceeds 255 characters");
    if text.encode_utf16().take(HEADER_FOOTER_LIMIT + 1).count() > HEADER_FOOTER_LIMIT {
        return Err(too_long());
    }
    let updated = replace_section(code.as_deref().unwrap_or_default(), section, text);
    if updated
        .as_ref()
        .is_some_and(|code| code.encode_utf16().count() > HEADER_FOOTER_LIMIT)
    {
        return Err(too_long());
    }
    *code = updated;
    Ok(())
}

#[derive(Clone, Copy, PartialEq, Eq)]
pub(super) enum PrintedPage {
    First,
    Even,
}

pub(super) struct PrintedPageObject {
    worksheet: SlideId,
    page: PrintedPage,
    section: Option<(bool, usize)>,
}

impl PrintedPageObject {
    pub(super) fn is_page(&self) -> bool {
        self.section.is_none()
    }

    pub(super) fn class(&self) -> &'static str {
        if self.is_page() {
            "Page"
        } else {
            "HeaderFooter"
        }
    }
}

fn original_graphic_points(
    model: &ibis_doc_model::Presentation,
    graphic: &SheetHeaderFooterPicture,
) -> Result<(f64, f64), HostError> {
    let media = model
        .media(graphic.media)
        .ok_or_else(|| HostError::new(91, "The graphic's media is unavailable"))?;
    let (width, height) = graphic_pixels(media.format, &media.data)
        .filter(|&(width, height)| width > 0 && height > 0)
        .ok_or_else(|| HostError::new(481, "The graphic's dimensions are unavailable"))?;
    Ok(picture_points(&media.data, width, height))
}

pub(super) fn read_picture(
    model: &ibis_doc_model::Presentation,
    print: &SheetPrint,
    position: usize,
    name: &str,
    arguments: &[Value],
) -> Result<Option<Value>, HostError> {
    if !arguments.is_empty() {
        return Err(HostError::new(450, "Graphic properties take no arguments"));
    }
    let settings = &print.header_footer;
    let graphic = settings.pictures[position].as_ref();
    let value = match name {
        "filename" => Value::Text(
            graphic
                .and_then(|graphic| graphic.filename.clone())
                .unwrap_or_default(),
        ),
        "width" => {
            Value::Single(graphic.map_or(0., |graphic| graphic.width as f32 / EMU_PER_POINT as f32))
        }
        "height" => Value::Single(
            graphic.map_or(0., |graphic| graphic.height as f32 / EMU_PER_POINT as f32),
        ),
        "lockaspectratio" => Value::Long(
            if graphic.is_some_and(|graphic| graphic.lock_aspect_ratio) {
                -1
            } else {
                0
            },
        ),
        "cropleft" | "cropright" | "croptop" | "cropbottom" => {
            let Some(graphic) = graphic else {
                return Ok(Some(Value::Single(0.)));
            };
            let (horizontal, fraction) = match name {
                "cropleft" => (true, graphic.crop.left),
                "cropright" => (true, graphic.crop.right),
                "croptop" => (false, graphic.crop.top),
                _ => (false, graphic.crop.bottom),
            };
            let (width, height) = original_graphic_points(model, graphic)?;
            let original = if horizontal { width } else { height };
            Value::Single((original * f64::from(fraction) / 100_000.) as f32)
        }
        "brightness" => Value::Single(graphic.map_or(0.5, |p| {
            (0.5 + p.black_level as f32 / 65_536.).clamp(0., 1.)
        })),
        "contrast" => Value::Single(graphic.map_or(0.5, |p| match p.gain {
            i32::MAX => 1.,
            gain if gain <= 65_536 => gain as f32 / 131_072.,
            gain => 1. - 32_768. / gain as f32,
        })),
        "colortype" => Value::Long(
            match graphic.map(|graphic| graphic.color).unwrap_or_default() {
                HeaderFooterPictureColor::Automatic => 1,
                HeaderFooterPictureColor::Grayscale => 2,
                HeaderFooterPictureColor::BlackAndWhite => 3,
            },
        ),
        "application" => Value::Object(APPLICATION_OBJECT),
        "creator" => Value::Long(XL_CREATOR_CODE),
        _ => return Ok(None),
    };
    Ok(Some(value))
}

fn read_titles(
    book: &ibis_doc_model::Workbook,
    worksheet: SlideId,
) -> Result<(usize, &str, PrintTitles), HostError> {
    let index = book
        .sheets
        .iter()
        .position(|sheet| sheet.worksheet_id() == Some(worksheet))
        .ok_or_else(|| HostError::new(1004, "The worksheet is unavailable"))?;
    let sheet_name = &book.sheets[index].name;
    let titles = book
        .names
        .iter()
        .find(|entry| entry.sheet == Some(index) && entry.name.eq_ignore_ascii_case(PRINT_TITLES))
        .map(|entry| {
            PrintTitles::parse(&entry.formula, Some(sheet_name)).ok_or_else(|| {
                HostError::new(
                    1004,
                    "The worksheet contains an invalid print titles definition",
                )
            })
        })
        .transpose()?
        .unwrap_or_default();
    Ok((index, sheet_name, titles))
}

pub(super) fn read_section(
    print: &SheetPrint,
    page: PrintedPage,
    footer: bool,
    section: usize,
) -> Value {
    let settings = &print.header_footer;
    let code = match (page, footer) {
        (PrintedPage::First, false) => &settings.first_header,
        (PrintedPage::First, true) => &settings.first_footer,
        (PrintedPage::Even, false) => &settings.even_header,
        (PrintedPage::Even, true) => &settings.even_footer,
    };
    Value::Text(header_footer_text(code, section))
}

pub(super) fn read_setup(
    sheet: &ibis_doc_model::Sheet,
    book: Option<&ibis_doc_model::Workbook>,
    worksheet: SlideId,
    name: &str,
    arguments: &[Value],
) -> Result<Option<Value>, HostError> {
    if name == "printquality" {
        let dpi = sheet.print.print_dpi;
        let value = match quality_axis(arguments)? {
            Some(axis) => quality_value(dpi[axis]),
            None => Value::Array(Box::new(
                VbaArray::from_automation_values(vec![(1, 2)], dpi.map(quality_value).to_vec())
                    .expect("two print quality values have fixed bounds"),
            )),
        };
        return Ok(Some(value));
    }
    if !arguments.is_empty() {
        return Err(HostError::new(
            450,
            "PageSetup properties take no arguments",
        ));
    }
    let print = &sheet.print;
    let points = |emu| Value::Double(emu as f64 / EMU_PER_POINT as f64);
    let result = match name {
        "application" => Value::Object(APPLICATION_OBJECT),
        "creator" => Value::Long(XL_CREATOR_CODE),
        "orientation" => Value::Long(if print.landscape {
            XL_LANDSCAPE
        } else {
            XL_PORTRAIT
        }),
        "papersize" => Value::Long(print.excel_paper_code().unwrap_or(XL_PAPER_USER)),
        "zoom" => {
            if print.fit_to.is_some() {
                Value::Boolean(false)
            } else {
                Value::Long(print.scale as i32)
            }
        }
        "fittopageswide" => fit_pages_value(print.fit_page_counts().0),
        "fittopagestall" => fit_pages_value(print.fit_page_counts().1),
        "order" => Value::Long(if print.over_then_down {
            XL_OVER_THEN_DOWN
        } else {
            XL_DOWN_THEN_OVER
        }),
        "firstpagenumber" => Value::Long(
            print
                .first_page_number
                .filter(|_| print.use_first_page_number)
                .and_then(|page| i32::try_from(page).ok())
                .unwrap_or(XL_AUTOMATIC),
        ),
        "printerrors" => Value::Long(
            PRINT_ERRORS
                .iter()
                .position(|&mode| Some(mode) == print.cell_errors.as_deref())
                .unwrap_or(0) as i32,
        ),
        "headermargin" => points(print.header_margin),
        "footermargin" => points(print.footer_margin),
        _ if let Some(index) = margin_index(name) => points(print.margins[index]),
        "centerhorizontally" => Value::Boolean(print.centered.0),
        "centervertically" => Value::Boolean(print.centered.1),
        "printgridlines" => Value::Boolean(print.grid_lines),
        "printheadings" => Value::Boolean(print.headings),
        "blackandwhite" => Value::Boolean(print.black_and_white),
        "draft" => Value::Boolean(print.draft),
        "differentfirstpageheaderfooter" => Value::Boolean(print.header_footer.different_first),
        "oddandevenpagesheaderfooter" => Value::Boolean(print.header_footer.different_odd_even),
        "scalewithdocheaderfooter" => Value::Boolean(print.header_footer.scale_with_doc),
        "alignmarginsheaderfooter" => Value::Boolean(print.header_footer.align_with_margins),
        "printtitlerows" | "printtitlecolumns" => Value::Text(
            read_titles(
                book.ok_or_else(|| HostError::new(1004, "The workbook is unavailable"))?,
                worksheet,
            )?
            .2
            .address(name == "printtitlerows")
            .unwrap_or_default(),
        ),
        _ if let Some((footer, section)) = header_footer_section(name) => {
            let code = if footer {
                &print.header_footer.odd_footer
            } else {
                &print.header_footer.odd_header
            };
            Value::Text(header_footer_text(code, section))
        }
        "printarea" => {
            let address = RangeAddress {
                row_absolute: true,
                column_absolute: true,
                r1c1: false,
                origin: (0, 0),
                axis_letters: ['R', 'C'],
            };
            let defined = book
                .and_then(|book| {
                    let scope = book
                        .sheets
                        .iter()
                        .position(|entry| entry.worksheet_id() == Some(worksheet));
                    super::defined_names::range_name_in_scope(book, scope, "_xlnm.Print_Area").map(
                        |entry| super::defined_names::resolve_name_range(book, entry, worksheet),
                    )
                })
                .transpose()?;
            let areas = match defined {
                Some((origin, areas)) if origin == worksheet => areas,
                Some(_) => {
                    return Err(HostError::new(
                        1004,
                        "The print area refers to another worksheet",
                    ));
                }
                None => sheet.print_area.into_iter().collect(),
            };
            Value::Text(
                areas
                    .into_iter()
                    .map(|area| address.format(area))
                    .collect::<Vec<_>>()
                    .join(","),
            )
        }
        _ => return Ok(None),
    };
    Ok(Some(result))
}

impl WorksheetHost<'_> {
    pub(super) fn reset_manual_page_breaks(&mut self, worksheet: SlideId) -> Result<(), HostError> {
        let sheet = self.sheet(worksheet)?;
        if sheet.print.row_breaks.is_empty() && sheet.print.column_breaks.is_empty() {
            return Ok(());
        }
        if sheet.protection.is_some() {
            return Err(HostError::new(
                1004,
                "Cannot change breaks on a protected worksheet",
            ));
        }
        let mut print = sheet.print.clone();
        print.row_breaks.clear();
        print.column_breaks.clear();
        self.commit_page_setup(SheetCommand::SetPrint {
            sheet: worksheet,
            print,
            area: None,
        })
    }

    pub(super) fn set_manual_page_break(
        &mut self,
        range: &RangeObject,
        value: &Value,
    ) -> Result<(), HostError> {
        let manual = match range_geometry_argument(Some(value))? {
            Some(value) if value == i64::from(XL_PAGE_BREAK_MANUAL) => true,
            Some(value) if value == i64::from(XL_PAGE_BREAK_NONE) => false,
            _ => {
                return Err(HostError::new(
                    1004,
                    "PageBreak accepts xlPageBreakManual or xlPageBreakNone",
                ));
            }
        };
        let [area] = range.areas.as_ref() else {
            return Err(HostError::new(
                1004,
                "PageBreak requires a single complete row or column",
            ));
        };
        let full_width = area.first_column == 0 && area.last_column == MAX_COLUMN;
        let full_height = area.first_row == 0 && area.last_row == MAX_ROW;
        if full_width && full_height && !manual {
            return self.reset_manual_page_breaks(range.worksheet);
        }
        let (row, index) = if full_width && area.first_row == area.last_row {
            (true, area.first_row)
        } else if full_height && area.first_column == area.last_column {
            (false, area.first_column)
        } else {
            return Err(HostError::new(
                1004,
                "PageBreak requires a single complete row or column",
            ));
        };
        let sheet = self.sheet(range.worksheet)?;
        if sheet.protection.is_some() {
            return Err(HostError::new(
                1004,
                "Cannot change breaks on a protected worksheet",
            ));
        }
        let mut print = sheet.print.clone();
        let breaks = if row {
            &mut print.row_breaks
        } else {
            &mut print.column_breaks
        };
        if let Some(position) = breaks.iter().position(|&prior| prior == index) {
            if manual {
                return Ok(());
            }
            breaks.remove(position);
        } else if manual {
            if index == 0 || breaks.len() >= MAX_MANUAL_PAGE_BREAKS {
                return Err(HostError::new(
                    1004,
                    "The manual page break cannot be inserted",
                ));
            }
            breaks.push(index);
            breaks.sort_unstable();
        } else {
            return Ok(());
        }
        self.commit_page_setup(SheetCommand::SetPrint {
            sheet: range.worksheet,
            print,
            area: None,
        })
    }

    pub(super) fn page_setup(&mut self, worksheet: SlideId) -> Value {
        let sheet = self.worksheet_object(worksheet);
        Value::Object(ObjectHandle(BASE | (sheet.0 ^ WORKSHEET_HANDLE_MASK)))
    }

    pub(super) fn page_setup_worksheet(&self, object: ObjectHandle) -> Option<SlideId> {
        let index = object.0.checked_sub(BASE)?;
        if index > SHEET_INDEX_MASK {
            return None;
        }
        self.bound_worksheet(ObjectHandle(WORKSHEET_HANDLE_MASK | index))
    }

    fn header_footer_picture_handle(&mut self, worksheet: SlideId, position: usize) -> Value {
        let index = self.worksheet_object(worksheet).0 ^ WORKSHEET_HANDLE_MASK;
        Value::Object(ObjectHandle(
            GRAPHIC_BASE | ((position as u64) << GRAPHIC_SHEET_BITS) | index,
        ))
    }

    pub(super) fn header_footer_picture_object(
        &self,
        object: ObjectHandle,
    ) -> Option<(SlideId, usize)> {
        let index = object.0.checked_sub(GRAPHIC_BASE)?;
        let position = (index >> GRAPHIC_SHEET_BITS) as usize;
        if position >= 6 {
            return None;
        }
        let worksheet = self.bound_worksheet(ObjectHandle(
            WORKSHEET_HANDLE_MASK | (index & GRAPHIC_SHEET_MASK),
        ))?;
        Some((worksheet, position))
    }

    pub(super) fn header_footer_picture_member(
        &mut self,
        worksheet: SlideId,
        position: usize,
        name: &str,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if name == "parent" && arguments.is_empty() {
            return Ok(Some(self.page_setup(worksheet)));
        }
        read_picture(
            self.staged.presentation(), &self.sheet(worksheet)?.print, position, name, arguments,
        )
    }

    pub(super) fn set_header_footer_picture_member(
        &mut self,
        worksheet: SlideId,
        position: usize,
        name: &str,
        arguments: &[Value],
        value: Value,
    ) -> Result<(), HostError> {
        if !arguments.is_empty() {
            return Err(HostError::new(450, "Graphic properties take no arguments"));
        }
        let previous = self.sheet(worksheet)?.print.clone();
        let mut print = previous.clone();
        let graphic = &mut print.header_footer.pictures[position];
        let mut commands = Vec::new();
        let mut written = self.drawing_media_bytes;
        match name {
            "filename" => {
                let Value::Text(filename) = value else {
                    return Err(HostError::new(13, "Graphic.FileName requires a String"));
                };
                if filename.is_empty() {
                    *graphic = None;
                } else {
                    const LIMIT: u64 = 8 * 1024 * 1024;
                    let (_, bytes) = super::workbook_input::read_sibling(
                        self.book_path.as_deref(),
                        &filename,
                        LIMIT,
                    )?;
                    written += bytes.len();
                    if written > 4 * LIMIT as usize {
                        return Err(HostError::new(28, "VBA embedded picture budget exceeded"));
                    }
                    let format = MediaFormat::sniff(&bytes)
                        .unwrap_or_else(|| MediaFormat::from_path(&filename));
                    if !matches!(
                        format,
                        MediaFormat::Png
                            | MediaFormat::Jpeg
                            | MediaFormat::Gif
                            | MediaFormat::Bmp
                            | MediaFormat::Tiff
                    ) {
                        return Err(HostError::new(
                            481,
                            "Unsupported header/footer image format",
                        ));
                    }
                    let (width, height) =
                        graphic_pixels(format, &bytes)
                            .filter(|&(width, height)| {
                                u64::from(width) * u64::from(height) <= 16 * 1024 * 1024
                            })
                            .ok_or_else(|| HostError::new(481, "Invalid header/footer image"))?;
                    if format == MediaFormat::Tiff {
                        let mut reader = image::ImageReader::with_format(
                            std::io::Cursor::new(&bytes), image::ImageFormat::Tiff,
                        );
                        let mut limits = image::Limits::default();
                        limits.max_alloc = Some(256 * 1024 * 1024);
                        reader.limits(limits);
                        reader.decode().map_err(|_| HostError::new(481, "Invalid header/footer image"))?;
                    }
                    let (width, height) = picture_points(&bytes, width, height);
                    let id = self.document.ids().new_media_id();
                    commands.push(Command::InsertMedia(Media {
                        id,
                        format,
                        data: bytes.into(),
                    }));
                    *graphic = Some(SheetHeaderFooterPicture {
                        media: id,
                        width: (width * EMU_PER_POINT as f64).round().max(1.) as i64,
                        height: (height * EMU_PER_POINT as f64).round().max(1.) as i64,
                        lock_aspect_ratio: false,
                        color: HeaderFooterPictureColor::Automatic,
                        black_level: 0,
                        gain: 65_536,
                        crop: Default::default(),
                        filename: Some(filename),
                    });
                }
            }
            "cropleft" | "cropright" | "croptop" | "cropbottom" => {
                let graphic = graphic.as_mut()
                    .ok_or_else(|| HostError::new(1004, "The header/footer picture is empty"))?;
                let horizontal = matches!(name, "cropleft" | "cropright");
                let (width, height) = original_graphic_points(self.staged.presentation(), graphic)?;
                let original = if horizontal { width } else { height };
                let crop = (required_number(&value)? / original * 100_000.).round();
                if !(-1_000_000. ..1_000_000.).contains(&crop) {
                    return Err(HostError::new(1004, "Graphic crop is outside the supported image extent"));
                }
                let crop = crop as i32;
                let (selected, opposite) = match name {
                    "cropleft" => (&mut graphic.crop.left, graphic.crop.right),
                    "cropright" => (&mut graphic.crop.right, graphic.crop.left),
                    "croptop" => (&mut graphic.crop.top, graphic.crop.bottom),
                    _ => (&mut graphic.crop.bottom, graphic.crop.top),
                };
                if crop + opposite >= 100_000 {
                    return Err(HostError::new(1004, "Graphic crop leaves no visible image"));
                }
                *selected = crop;
            }
            "brightness" | "contrast" => {
                let picture = graphic.as_mut()
                    .ok_or_else(|| HostError::new(1004, "The header/footer picture is empty"))?;
                let level = required_number(&value)?;
                if !(0.0..=1.0).contains(&level) {
                    return Err(HostError::new(1004, "Picture adjustment must be between zero and one"));
                }
                if name == "brightness" {
                    picture.black_level = ((level - 0.5) * 65_536.).round() as i32;
                } else {
                    picture.gain = if level <= 0.5 {
                        (level * 131_072.).round() as i32
                    } else if level == 1. {
                        i32::MAX
                    } else {
                        (32_768. / (1. - level)).round() as i32
                    };
                }
            }
            "width" | "height" | "lockaspectratio" | "colortype" => {
                let graphic = graphic
                    .as_mut()
                    .ok_or_else(|| HostError::new(1004, "The header/footer picture is empty"))?;
                if name == "lockaspectratio" {
                    graphic.lock_aspect_ratio = address_flag(Some(&value), false)?;
                } else if name == "colortype" {
                    graphic.color = match range_geometry_argument(Some(&value))? {
                        Some(1) => HeaderFooterPictureColor::Automatic,
                        Some(2) => HeaderFooterPictureColor::Grayscale,
                        Some(3) => HeaderFooterPictureColor::BlackAndWhite,
                        _ => return Err(HostError::new(1004, "Unavailable graphic color transformation")),
                    };
                } else {
                    let size = margin(&value, i64::from(i32::MAX))?;
                    let change_width = name == "width";
                    if graphic.lock_aspect_ratio {
                        let (width, height) = original_graphic_points(self.staged.presentation(), graphic)?;
                        let factor = if change_width { height / width } else { width / height };
                        let other = (size as f64 * factor).round();
                        if other > f64::from(i32::MAX) {
                            return Err(HostError::new(
                                1004,
                                "The scaled graphic exceeds the print dimension limit",
                            ));
                        }
                        if change_width {
                            graphic.height = other as i64;
                        } else {
                            graphic.width = other as i64;
                        }
                    }
                    if change_width {
                        graphic.width = size;
                    } else {
                        graphic.height = size;
                    }
                }
            }
            _ => {
                return Err(HostError::new(
                    438,
                    "Graphic property unavailable for assignment",
                ));
            }
        }
        if print == previous {
            return Ok(());
        }
        commands.push(Command::Sheet(SheetCommand::SetPrint {
            sheet: worksheet,
            print,
            area: None,
        }));
        let command = Command::Batch(commands);
        self.staged
            .execute(vec![command.clone()])
            .map_err(|error| HostError::new(1004, error.to_string()))?;
        self.commands.push(command);
        self.drawing_media_bytes = written;
        Ok(())
    }

    fn print_page_handle(
        &mut self,
        worksheet: SlideId,
        page: PrintedPage,
        section: Option<(bool, usize)>,
    ) -> ObjectHandle {
        let sheet_index = self.worksheet_object(worksheet).0 ^ WORKSHEET_HANDLE_MASK;
        // Each page kind has one Page object and six HeaderFooter objects.
        let kind = match page {
            PrintedPage::First => 1,
            PrintedPage::Even => 8,
        };
        let part = section.map_or(0, |(footer, index)| {
            1 + u64::from(footer) * 3 + index as u64
        });
        ObjectHandle(BASE | ((kind + part) << SHEET_INDEX_BITS) | sheet_index)
    }

    pub(super) fn print_page_object(&self, handle: ObjectHandle) -> Option<PrintedPageObject> {
        let encoded = handle.0.checked_sub(BASE)?;
        let kind = (encoded >> SHEET_INDEX_BITS).checked_sub(1)?;
        let page = match kind {
            0..=6 => PrintedPage::First,
            7..=13 => PrintedPage::Even,
            _ => return None,
        };
        let worksheet = self.bound_worksheet(ObjectHandle(
            WORKSHEET_HANDLE_MASK | (encoded & SHEET_INDEX_MASK),
        ))?;
        let section = (kind % 7)
            .checked_sub(1)
            .map(|index| (index >= 3, (index % 3) as usize));
        Some(PrintedPageObject {
            worksheet,
            page,
            section,
        })
    }

    pub(super) fn print_page_member(
        &mut self,
        object: PrintedPageObject,
        name: &str,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if !arguments.is_empty() {
            return Err(HostError::new(
                450,
                "Page and HeaderFooter properties take no arguments",
            ));
        }
        let sheet = self.sheet(object.worksheet)?;
        let value = match object.section {
            None => {
                let Some(section) = header_footer_section(name) else {
                    return Ok(None);
                };
                Value::Object(self.print_page_handle(object.worksheet, object.page, Some(section)))
            }
            Some((footer, section)) if name == "text" => {
                read_section(&sheet.print, object.page, footer, section)
            }
            _ => return Ok(None),
        };
        Ok(Some(value))
    }

    pub(super) fn set_print_page_member(
        &mut self,
        object: PrintedPageObject,
        name: &str,
        arguments: &[Value],
        value: Value,
    ) -> Result<(), HostError> {
        if !arguments.is_empty() {
            return Err(HostError::new(
                450,
                "Page and HeaderFooter properties take no arguments",
            ));
        }
        let Some((footer, section)) = object.section.filter(|_| name == "text") else {
            return Err(HostError::new(
                438,
                "This Page or HeaderFooter property is unavailable for assignment",
            ));
        };
        let sheet = self.sheet(object.worksheet)?;
        let mut print = sheet.print.clone();
        let settings: &mut SheetHeaderFooter = &mut print.header_footer;
        let code = match (object.page, footer) {
            (PrintedPage::First, false) => &mut settings.first_header,
            (PrintedPage::First, true) => &mut settings.first_footer,
            (PrintedPage::Even, false) => &mut settings.even_header,
            (PrintedPage::Even, true) => &mut settings.even_footer,
        };
        set_header_footer_text(code, section, &value)?;
        if print == sheet.print {
            return Ok(());
        }
        self.commit_page_setup(SheetCommand::SetPrint {
            sheet: object.worksheet,
            print,
            area: None,
        })
    }

    fn print_titles(&self, worksheet: SlideId) -> Result<(usize, &str, PrintTitles), HostError> {
        let book = self
            .staged
            .presentation()
            .workbook
            .as_ref()
            .ok_or_else(|| HostError::new(1004, "The workbook is unavailable"))?;
        read_titles(book, worksheet)
    }

    fn set_print_titles(
        &mut self,
        worksheet: SlideId,
        rows: bool,
        value: Value,
    ) -> Result<(), HostError> {
        let (index, sheet_name, existing) = self.print_titles(worksheet)?;
        let span = match value {
            Value::Boolean(false) | Value::Empty => None,
            Value::Text(text) if text.is_empty() => None,
            Value::Text(text) => {
                let invalid = || {
                    HostError::new(
                        1004,
                        "Print titles require a contiguous range on the current worksheet",
                    )
                };
                let Expr::Ref(reference) = parse(text.trim()).map_err(|_| invalid())? else {
                    return Err(invalid());
                };
                if reference.sheet.as_ref().is_some_and(|qualifier| {
                    qualifier.last.is_some()
                        || qualifier.book.is_some()
                        || qualifier.path.is_some()
                        || qualifier.first.to_lowercase() != sheet_name.to_lowercase()
                }) {
                    return Err(invalid());
                }
                let (start, end) = (reference.start, reference.end);
                let (first, last) = if rows {
                    (start.row, end.row)
                } else {
                    (start.column, end.column)
                };
                Some((first.min(last), first.max(last)))
            }
            Value::Null => return Err(HostError::new(94, "Invalid use of Null")),
            _ => {
                return Err(HostError::new(
                    1004,
                    "Expected an A1 print titles range or False",
                ));
            }
        };
        let mut updated = existing;
        if rows {
            updated.rows = span;
        } else {
            updated.columns = span;
        }
        if existing == updated {
            return Ok(());
        }
        let formula = updated.formula(sheet_name);
        self.commit_page_setup(SheetCommand::SetName {
            name: PRINT_TITLES.into(),
            sheet: Some(index),
            formula,
        })
    }

    pub(super) fn page_setup_member(
        &mut self,
        worksheet: SlideId,
        name: &str,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let result = match (name, arguments) {
            ("parent", []) => Value::Object(self.worksheet_object(worksheet)),
            ("firstpage", []) => Value::Object(self.print_page_handle(worksheet, PrintedPage::First, None)),
            ("evenpage", []) => Value::Object(self.print_page_handle(worksheet, PrintedPage::Even, None)),
            (_, []) if let Some(position) = picture_position(name) => {
                self.header_footer_picture_handle(worksheet, position)
            }
            _ => return read_setup(
                self.sheet(worksheet)?, self.staged.presentation().workbook.as_deref(), worksheet, name, arguments,
            ),
        };
        Ok(Some(result))
    }

    pub(super) fn set_page_setup_member(
        &mut self,
        worksheet: SlideId,
        name: &str,
        arguments: &[Value],
        value: Value,
    ) -> Result<(), HostError> {
        if name != "printquality" && !arguments.is_empty() {
            return Err(HostError::new(
                450,
                "PageSetup properties take no arguments",
            ));
        }
        if matches!(name, "printtitlerows" | "printtitlecolumns") {
            return self.set_print_titles(worksheet, name == "printtitlerows", value);
        }
        let sheet = self.sheet(worksheet)?;
        let mut print = sheet.print.clone();
        let (width, height) = print.page_size();
        let mut area = None;
        let invalid = || HostError::new(1004, "Invalid PageSetup property value");
        let flag = || address_flag(Some(&value), false);
        let code = || range_geometry_argument(Some(&value))?.ok_or_else(invalid);
        match name {
            "printquality" => {
                if let Some(axis) = quality_axis(arguments)? {
                    print.print_dpi[axis] = quality_dpi(&value)?;
                } else {
                    let Value::Array(array) = value else {
                        return Err(HostError::new(13, "PrintQuality requires a two-element array"));
                    };
                    let [(lower, upper)] = array.bounds() else {
                        return Err(invalid());
                    };
                    if lower.checked_add(1) != Some(*upper) {
                        return Err(invalid());
                    }
                    let horizontal = array.value_at(&[*lower]).ok_or_else(invalid)?;
                    let vertical = array.value_at(&[*upper]).ok_or_else(invalid)?;
                    print.print_dpi = [quality_dpi(&horizontal)?, quality_dpi(&vertical)?];
                }
            }
            "zoom" => match value {
                Value::Boolean(false) => {
                    print.fit_to = Some(print.fit_page_counts());
                    print.inactive_fit_to = None;
                }
                Value::Boolean(true) => print.set_scale_percent(print.scale),
                _ => {
                    let scale = code()?;
                    if !(10..=400).contains(&scale) {
                        return Err(invalid());
                    }
                    print.set_scale_percent(scale as u32);
                }
            },
            "fittopageswide" | "fittopagestall" => {
                let pages = code()?;
                if !(0..=i64::from(SheetPrint::MAX_FIT_PAGES)).contains(&pages) {
                    return Err(invalid());
                }
                let (width, height) = print.fit_page_counts();
                let counts = if name == "fittopageswide" {
                    (pages as u32, height)
                } else {
                    (width, pages as u32)
                };
                if print.fit_to.is_some() {
                    print.fit_to = Some(counts);
                } else {
                    print.inactive_fit_to = Some(counts);
                }
            }
            "papersize" => {
                let code = i32::try_from(code()?).map_err(|_| invalid())?;
                print.paper = SheetPrint::paper_for_excel_code(code)
                    .ok_or_else(|| HostError::new(1004, "This paper size is unavailable"))?;
                print.paper_size_code = Some(code);
                print.letter_on_a4 = false;
            }
            "orientation" => {
                print.landscape = match code()? {
                    code if code == i64::from(XL_PORTRAIT) => false,
                    code if code == i64::from(XL_LANDSCAPE) => true,
                    _ => return Err(invalid()),
                }
            }
            "order" => {
                print.over_then_down = match code()? {
                    code if code == i64::from(XL_DOWN_THEN_OVER) => false,
                    code if code == i64::from(XL_OVER_THEN_DOWN) => true,
                    _ => return Err(invalid()),
                }
            }
            "firstpagenumber" => {
                let page = code()?;
                print.first_page_number = if page == i64::from(XL_AUTOMATIC) {
                    None
                } else if page > 0 {
                    Some(page as u32)
                } else {
                    return Err(invalid());
                };
                print.use_first_page_number = print.first_page_number.is_some();
            }
            "printerrors" => {
                let index = usize::try_from(code()?).map_err(|_| invalid())?;
                let mode = PRINT_ERRORS.get(index).ok_or_else(invalid)?;
                print.cell_errors = (index != 0).then(|| (*mode).to_owned());
            }
            "headermargin" => print.header_margin = margin(&value, height)?,
            "footermargin" => print.footer_margin = margin(&value, height)?,
            _ if let Some(index) = margin_index(name) => {
                print.margins[index] = margin(&value, if index < 2 { width } else { height })?;
            }
            "centerhorizontally" => print.centered.0 = flag()?,
            "centervertically" => print.centered.1 = flag()?,
            "printgridlines" => print.grid_lines = flag()?,
            "printheadings" => print.headings = flag()?,
            "blackandwhite" => print.black_and_white = flag()?,
            "draft" => print.draft = flag()?,
            "differentfirstpageheaderfooter" => print.header_footer.different_first = flag()?,
            "oddandevenpagesheaderfooter" => print.header_footer.different_odd_even = flag()?,
            "scalewithdocheaderfooter" => print.header_footer.scale_with_doc = flag()?,
            "alignmarginsheaderfooter" => print.header_footer.align_with_margins = flag()?,
            _ if let Some((footer, section)) = header_footer_section(name) => {
                let code = if footer {
                    &mut print.header_footer.odd_footer
                } else {
                    &mut print.header_footer.odd_header
                };
                set_header_footer_text(code, section, &value)?;
            }
            "printarea" => {
                area = Some(match &value {
                    Value::Boolean(false) | Value::Empty => None,
                    Value::Text(text) if text.is_empty() => None,
                    Value::Text(text) => Some(parse_range_at(text, None)?),
                    Value::Null => return Err(HostError::new(94, "Invalid use of Null")),
                    _ => return Err(invalid()),
                });
            }
            _ => return Err(HostError::new(438, "Unsupported PageSetup property")),
        }
        if area.is_none() && print == sheet.print {
            return Ok(());
        }
        self.commit_page_setup(SheetCommand::SetPrint {
            sheet: worksheet,
            print,
            area,
        })
    }

    fn commit_page_setup(&mut self, command: SheetCommand) -> Result<(), HostError> {
        if self.writes == MAX_CELL_WRITES {
            return Err(HostError::new(28, "VBA write limit exceeded"));
        }
        let command = Command::Sheet(command);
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
    use ibis_doc_model::{Command, Document, SheetCommand, SheetPrint, sheet_calc::sheet_of_slide};
    use ibis_formats::{Kind, blank_file, open};

    use super::super::run_workbook_macro;

    #[test]
    fn vba_header_footer_picture_is_saved_with_its_media_and_print_dimensions() {
        use crate::vba_host::run_workbook_macro;
        use ibis_doc_model::Document;
        use ibis_formats::{Kind, blank_file, open};
        use std::io::Cursor;

        let directory = tempfile::tempdir().unwrap();
        let filename = directory.path().join("Book.xlsx");
        let original_bytes = blank_file(Kind::Workbook).unwrap();
        std::fs::write(&filename, &original_bytes).unwrap();
        let original = open(original_bytes).unwrap();
        let mut bytes = Cursor::new(Vec::new());
        image::DynamicImage::ImageRgba8(image::RgbaImage::from_pixel(
            20,
            10,
            image::Rgba([129, 42, 21, 255]),
        ))
        .write_to(&mut bytes, image::ImageFormat::Png)
        .unwrap();
        let graphic = bytes.into_inner();
        std::fs::write(directory.path().join("logo.png"), &graphic).unwrap();
        let mut document = Document::new(original.presentation);
        document.set_file(Some(filename.to_str().unwrap().to_owned()));
        let id = document.presentation().slides[0].id;
        let macro_source = r#"
Sub Probe()
    Dim setup As PageSetup, logo As Graphic
    Set setup = Worksheets(1).PageSetup
    Set logo = setup.LeftHeaderPicture
    logo.FileName = "logo.png"
    logo.LockAspectRatio = msoTrue
    logo.Width = 24
    logo.ColorType = msoPictureGrayscale
    logo.Brightness = 0.25
    logo.Contrast = 0.75
    On Error Resume Next
    logo.Contrast = 1.01
    Debug.Print Err.Number, logo.Brightness, logo.Contrast
    On Error GoTo 0
    logo.CropLeft = 3.75
    logo.CropRight = -1.875
    logo.CropTop = 1.875
    logo.CropBottom = 0.9375
    setup.LeftHeader = "&G"
    Debug.Print TypeName(logo), logo.Width, logo.Height, logo.ColorType
    Debug.Print logo Is setup.LeftHeaderPicture, logo.FileName
End Sub
"#;
        let output = run_workbook_macro(&mut document, id, macro_source, "Probe", &[]).unwrap();
        assert_eq!(
            output.immediate_output,
            ["1004\t0.25\t0.75", "Graphic\t24\t12\t2", "True\tlogo.png"]
        );
        let saved = original
            .source
            .save(
                document.presentation(),
                ibis_formats::SaveOptions::default(),
            )
            .unwrap();
        let copy = directory.path().join("Printed.xlsx");
        std::fs::write(&copy, &saved).unwrap();
        let output = run_workbook_macro(&mut document, id, r#"
Sub External()
    Dim source As Workbook, art As Graphic
    Set source = Workbooks.Open("Printed.xlsx", ReadOnly:=True)
    Set art = source.Worksheets(1).PageSetup.LeftHeaderPicture
    Debug.Print TypeName(art), art.Parent.Parent.Parent Is source
    Debug.Print art.Width, art.Height, art.Brightness, art.Contrast, art.ColorType
    Debug.Print art.CropLeft, art.CropRight, art.CropTop, art.CropBottom
    On Error Resume Next
    art.Width = 99
    Debug.Print Err.Number, art.Width
    Err.Clear
    source.Close False
    Debug.Print art.Height
    Debug.Print Err.Number
End Sub
"#, "External", &[]).unwrap();
        assert_eq!(output.immediate_output, [
            "Graphic\tTrue", "24\t12\t0.25\t0.75\t2", "3.75\t-1.875\t1.875\t0.9375", "1004\t24", "91",
        ]);
        assert_eq!(std::fs::read(copy).unwrap(), saved);
        let reopened = open(saved).unwrap();
        let id = reopened.presentation.slides[0].id;
        let sheet =
            ibis_doc_model::sheet_calc::worksheet_by_id(&reopened.presentation, id).unwrap();
        let picture = sheet.print.header_footer.pictures[0].as_ref().unwrap();
        assert_eq!(picture.width, 24 * ibis_doc_model::EMU_PER_POINT);
        assert_eq!(picture.height, 12 * ibis_doc_model::EMU_PER_POINT);
        assert!(picture.lock_aspect_ratio);
        assert_eq!(picture.black_level, -16_384);
        assert_eq!(picture.gain, 131_072);
        assert_eq!(picture.color, ibis_doc_model::sheet::HeaderFooterPictureColor::Grayscale);
        assert_eq!(
            &*reopened.presentation.media(picture.media).unwrap().data,
            graphic.as_slice()
        );
        let marks = crate::header_footer::page_graphics(&sheet.print, 1., 1);
        assert_eq!(marks.len(), 1);
        assert_eq!(marks[0].bounds.2, 24.);
        assert_eq!(marks[0].color, ibis_doc_model::sheet::HeaderFooterPictureColor::Grayscale);
        assert_eq!(marks[0].crop, ibis_doc_model::Crop {
            left: 25_000, right: -12_500, top: 25_000, bottom: 12_500,
        });
        let mut restored = Document::new(reopened.presentation);
        let output = run_workbook_macro(&mut restored, id, r#"
Sub Recolor()
    With Worksheets(1).PageSetup.LeftHeaderPicture
        Debug.Print .ColorType
        Debug.Print .CropLeft, .CropRight, .CropTop, .CropBottom
        .ColorType = msoPictureBlackAndWhite
        Debug.Print .ColorType
        On Error Resume Next
        .ColorType = 99
        Debug.Print Err.Number, .ColorType
    End With
End Sub
"#, "Recolor", &[]).unwrap();
        assert_eq!(
            output.immediate_output,
            ["2", "3.75\t-1.875\t1.875\t0.9375", "3", "1004\t3"]
        );
        let saved = reopened.source.save(restored.presentation(), Default::default()).unwrap();
        let recolored = open(saved).unwrap();
        let sheet = sheet_of_slide(&recolored.presentation.slides[0]).unwrap();
        assert_eq!(sheet.print.header_footer.pictures[0].as_ref().unwrap().color,
            ibis_doc_model::sheet::HeaderFooterPictureColor::BlackAndWhite);
        assert!(document.undo());
        let id = document.presentation().slides[0].id;
        let sheet =
            ibis_doc_model::sheet_calc::worksheet_by_id(document.presentation(), id).unwrap();
        assert!(sheet.print.header_footer.pictures[0].is_none());
    }

    #[test]
    fn vba_header_footer_picture_honors_embedded_density_for_size_and_crop() {
        let directory = tempfile::tempdir().unwrap();
        let filename = directory.path().join("Book.xlsx");
        let original = blank_file(Kind::Workbook).unwrap();
        std::fs::write(&filename, &original).unwrap();
        let mut png = std::io::Cursor::new(Vec::new());
        image::DynamicImage::ImageRgba8(image::RgbaImage::from_pixel(
            20, 10, image::Rgba([129, 42, 21, 255]),
        )).write_to(&mut png, image::ImageFormat::Png).unwrap();
        let mut png = png.into_inner();
        let mut payload = b"pHYs".to_vec();
        payload.extend(10_000_u32.to_be_bytes());
        payload.extend(5_000_u32.to_be_bytes());
        payload.push(1);
        let mut checksum = u32::MAX;
        for byte in &payload {
            checksum ^= u32::from(*byte);
            for _ in 0..8 {
                let mask = 0_u32.wrapping_sub(checksum & 1);
                checksum = (checksum >> 1) ^ (0xedb8_8320 & mask);
            }
        }
        let mut physical = 9_u32.to_be_bytes().to_vec();
        physical.extend(payload);
        physical.extend((!checksum).to_be_bytes());
        png.splice(33..33, physical);
        std::fs::write(directory.path().join("density.png"), &png).unwrap();

        let opened = open(original).unwrap();
        let mut document = Document::new(opened.presentation);
        document.set_file(Some(filename.to_str().unwrap().to_owned()));
        let id = document.presentation().slides[0].id;
        let code = r#"
Sub Insert()
    With ActiveSheet.PageSetup.LeftHeaderPicture
        .FileName = "density.png"
        Debug.Print Round(.Width, 3), Round(.Height, 3)
        .CropLeft = .Width / 10
        .LockAspectRatio = msoTrue
        .Width = .Width * 2
    End With
End Sub

Sub Read()
    With ActiveSheet.PageSetup.LeftHeaderPicture
        Debug.Print Round(.Width, 3), Round(.Height, 3), Round(.CropLeft, 3)
    End With
End Sub
"#;
        let result = run_workbook_macro(&mut document, id, code, "Insert", &[]).unwrap();
        assert_eq!(result.immediate_output, ["5.669\t5.669"]);
        let bytes = opened.source.save(document.presentation(), Default::default()).unwrap();
        let reopened = open(bytes).unwrap();
        let id = reopened.presentation.slides[0].id;
        let picture = sheet_of_slide(&reopened.presentation.slides[0]).unwrap()
            .print.header_footer.pictures[0].as_ref().unwrap();
        assert_eq!(picture.width, 144_000);
        assert_eq!(picture.height, 144_000);
        // A VML crop uses 65,536 fractional units, while the model uses 100,000.
        assert!(picture.crop.left.abs_diff(10_000) <= 1);
        assert_eq!(reopened.presentation.media(picture.media).unwrap().data.as_ref(), png);
        let mut document = Document::new(reopened.presentation);
        let result = run_workbook_macro(&mut document, id, code, "Read", &[]).unwrap();
        assert_eq!(result.immediate_output, ["11.339\t11.339\t0.567"]);
    }

    #[test]
    fn vba_header_footer_picture_loads_and_preserves_tiff_media() {
        let directory = tempfile::tempdir().unwrap();
        let filename = directory.path().join("Book.xlsx");
        let original = blank_file(Kind::Workbook).unwrap();
        std::fs::write(&filename, &original).unwrap();
        let mut tiff = std::io::Cursor::new(Vec::new());
        image::DynamicImage::ImageRgba8(image::RgbaImage::from_pixel(
            20, 10, image::Rgba([129, 42, 21, 255]),
        )).write_to(&mut tiff, image::ImageFormat::Tiff).unwrap();
        let tiff = tiff.into_inner();
        std::fs::write(directory.path().join("logo.tif"), &tiff).unwrap();

        let opened = open(original).unwrap();
        let mut document = Document::new(opened.presentation);
        document.set_file(Some(filename.to_str().unwrap().to_owned()));
        let id = document.presentation().slides[0].id;
        let result = run_workbook_macro(&mut document, id, r#"
Sub Insert()
    With ActiveSheet.PageSetup
        .LeftHeaderPicture.FileName = "logo.tif"
        .LeftHeader = "&G"
        Debug.Print .LeftHeaderPicture.Width > 0, .LeftHeaderPicture.Height > 0
    End With
End Sub
"#, "Insert", &[]).unwrap();
        assert_eq!(result.immediate_output, ["True\tTrue"]);
        let saved = opened.source.save(document.presentation(), Default::default()).unwrap();
        let reopened = open(saved).unwrap();
        let photo = sheet_of_slide(&reopened.presentation.slides[0]).unwrap()
            .print.header_footer.pictures[0].as_ref().unwrap();
        let media = reopened.presentation.media(photo.media).unwrap();
        assert_eq!(media.format, ibis_doc_model::MediaFormat::Tiff);
        assert_eq!(media.data.as_ref(), tiff);
    }

    #[test]
    fn vba_page_break_writes_persist_and_manual_reset_preserves_print_settings() {
        let opened = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(opened.presentation);
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Option Explicit
Sub Seed()
    With ActiveSheet.PageSetup
        .PrintArea = "$A$1:$K$35"
        .Orientation = xlLandscape
    End With
End Sub
Sub AddBreaks()
    Rows(25).PageBreak = xlPageBreakManual
    Columns("J").PageBreak = xlPageBreakManual
    Rows(25).PageBreak = xlPageBreakManual
End Sub
Sub ClearRow()
    Rows(25).PageBreak = xlPageBreakNone
End Sub
Sub ClearAll()
    Cells.PageBreak = xlPageBreakNone
End Sub
Sub Reset()
    Worksheets(1).ResetAllPageBreaks
    Debug.Print Worksheets(1).PageSetup.PrintArea, Worksheets(1).PageSetup.Orientation
End Sub
Sub Invalid()
    On Error Resume Next
    Rows(1).PageBreak = xlPageBreakManual
    Debug.Print Err.Number
    Err.Clear
    Columns("J").PageBreak = xlPageBreakAutomatic
    Debug.Print Err.Number
    Err.Clear
    Range("F25").PageBreak = xlPageBreakManual
    Debug.Print Err.Number
End Sub
"#;
        let run = |doc: &mut Document, sheet, name: &str| {
            run_workbook_macro(doc, sheet, source, name, &[])
                .unwrap()
                .immediate_output
        };
        let breaks = |doc: &Document| {
            let sheet = sheet_of_slide(&doc.presentation().slides[0]).unwrap();
            (
                sheet.print.row_breaks.clone(),
                sheet.print.column_breaks.clone(),
            )
        };
        run(&mut document, sheet, "Seed");
        let undo = document.undo_len();
        assert_eq!(
            run(&mut document, sheet, "Invalid"),
            ["1004", "1004", "1004"]
        );
        assert_eq!(document.undo_len(), undo);
        run(&mut document, sheet, "AddBreaks");
        assert_eq!(breaks(&document), (vec![24], vec![9]));
        assert_eq!(document.undo_len(), undo + 1);
        let saved = opened
            .source
            .save(document.presentation(), Default::default())
            .unwrap();
        let mut reopened = Document::new(open(saved).unwrap().presentation);
        let reopened_sheet = reopened.presentation().slides[0].id;
        assert_eq!(breaks(&reopened), (vec![24], vec![9]));
        run(&mut reopened, reopened_sheet, "ClearRow");
        assert_eq!(breaks(&reopened), (vec![], vec![9]));
        run(&mut reopened, reopened_sheet, "ClearAll");
        assert_eq!(breaks(&reopened), (vec![], vec![]));
        assert!(reopened.undo());
        assert_eq!(breaks(&reopened), (vec![], vec![9]));
        assert_eq!(
            run(&mut reopened, reopened_sheet, "Reset"),
            ["$A$1:$K$35\t2"]
        );
        assert_eq!(breaks(&reopened), (vec![], vec![]));
        assert!(document.undo());
        assert_eq!(breaks(&document), (vec![], vec![]));
    }

    #[test]
    fn vba_page_setup_edits_first_and_even_header_footers_independently() {
        let opened = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(opened.presentation);
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub SetPageText()
    Dim cover As Excel.Page, section As Excel.HeaderFooter, other As Worksheet
    Set cover = Worksheets(1).PageSetup.FirstPage
    Set section = cover.LeftHeader
    section.Text = "&""A &C Font,Bold"" Report && summary"
    Cover.CenterHeader.Text = "First page"
    Cover.RightFooter.Text = "&P/&N"
    Debug.Print TypeName(cover), TypeName(section), TypeOf cover Is Excel.Page, TypeOf cover Is MSForms.Page
    Debug.Print section Is Worksheets(1).PageSetup.FirstPage.LeftHeader
    Debug.Print Worksheets(1).PageSetup.DifferentFirstPageHeaderFooter
    With Worksheets(1).PageSetup
        .CenterHeader = "Odd page"
        .EvenPage.LeftFooter.Text = "&F"
        .EvenPage.CenterFooter.Text = " " & "report" & " "
        .EvenPage.RightHeader.Text = "Even page"
        .DifferentFirstPageHeaderFooter = True
        .OddAndEvenPagesHeaderFooter = True
    End With
    Set other = Worksheets.Add(After:=Worksheets(1))
    other.PageSetup.FirstPage.LeftHeader.Text = "Second worksheet"
    Call ReadPageText
End Sub
Sub ReadPageText()
    With Worksheets(1).PageSetup
        Debug.Print .CenterHeader, .FirstPage.CenterHeader.Text, .EvenPage.RightHeader.Text
        Debug.Print .FirstPage.LeftHeader.Text, .FirstPage.RightFooter.Text
        Debug.Print .EvenPage.LeftFooter.Text, "[" & .EvenPage.CenterFooter.Text & "]", .DifferentFirstPageHeaderFooter, .OddAndEvenPagesHeaderFooter
    End With
    Debug.Print Worksheets(2).PageSetup.FirstPage.LeftHeader.Text
End Sub
Sub ClearEvenText()
    Worksheets(1).PageSetup.EvenPage.CenterFooter.Text = Empty
    Debug.Print Len(Worksheets(1).PageSetup.EvenPage.CenterFooter.Text), Worksheets(1).PageSetup.EvenPage.LeftFooter.Text
End Sub
"#;
        let expected = [
            "Odd page\tFirst page\tEven page",
            "&\"A &C Font,Bold\" Report && summary\t&P/&N",
            "&F\t[ report ]\tTrue\tTrue",
            "Second worksheet",
        ];
        let result = run_workbook_macro(&mut document, sheet, source, "SetPageText", &[]).unwrap();
        assert_eq!(
            result.immediate_output[..3],
            ["Page\tHeaderFooter\tTrue\tFalse", "True", "False"]
        );
        assert_eq!(result.immediate_output[3..], expected);
        assert_eq!(document.undo_len(), 1);
        assert!(document.undo());
        assert!(
            sheet_of_slide(&document.presentation().slides[0])
                .unwrap()
                .print
                .header_footer
                .is_empty()
        );
        assert!(document.redo());
        let bytes = opened
            .source
            .save(document.presentation(), Default::default())
            .unwrap();
        let mut reopened = Document::new(open(bytes).unwrap().presentation);
        let sheet = reopened.presentation().slides[0].id;
        let result = run_workbook_macro(&mut reopened, sheet, source, "ReadPageText", &[]).unwrap();
        assert_eq!(result.immediate_output, expected);
        let result =
            run_workbook_macro(&mut reopened, sheet, source, "ClearEvenText", &[]).unwrap();
        assert_eq!(result.immediate_output, ["0\t&F"]);
    }

    #[test]
    fn vba_page_setup_validates_text_limits_on_each_print_page() {
        let opened = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(opened.presentation);
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub CheckPageText()
    With ActiveSheet.PageSetup
        .FirstPage.LeftHeader.Text = String(253, "x")
        .EvenPage.RightHeader.Text = "ok"
        On Error Resume Next
        .FirstPage.CenterHeader.Text = "Too long"
        Debug.Print Err.Number, Len(.FirstPage.LeftHeader.Text), Len(.FirstPage.CenterHeader.Text)
        Err.Clear
        .EvenPage.RightHeader.Text = Null
        Debug.Print Err.Number, .EvenPage.RightHeader.Text
        Err.Clear
        .EvenPage.RightFooter.Text = 7
        Debug.Print Err.Number, Len(.EvenPage.RightFooter.Text)
    End With
End Sub
"#;
        let result =
            run_workbook_macro(&mut document, sheet, source, "CheckPageText", &[]).unwrap();
        assert_eq!(result.immediate_output, ["1004\t253\t0", "94\tok", "13\t0"]);
        assert_eq!(document.undo_len(), 1);
    }

    #[test]
    fn vba_page_setup_print_quality_preserves_dpi_axes_in_xlsx() {
        let opened = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(opened.presentation);
        let sheet = document.presentation().slides[0].id;
        let code = r#"
Sub WriteQuality()
    With ActiveSheet.PageSetup
        Debug.Print IsEmpty(.PrintQuality(1))
        .PrintQuality = Array(600, 300)
        .PrintQuality(Index:=2) = 1200
        On Error Resume Next
        .PrintQuality = Array(450, 0)
        Debug.Print Err.Number
        Err.Clear
        .PrintQuality(3) = 900
        Debug.Print Err.Number
    End With
    ReadQuality
End Sub
Sub ReadQuality()
    Dim dpi As Variant
    With ActiveSheet.PageSetup
        dpi = .PrintQuality
        Debug.Print LBound(dpi), UBound(dpi), dpi(1), dpi(2)
        Debug.Print .PrintQuality(Index:=1), .PrintQuality(2)
    End With
End Sub
"#;
        let result = run_workbook_macro(&mut document, sheet, code, "WriteQuality", &[]).unwrap();
        assert_eq!(result.immediate_output, ["True", "1004", "1004", "1\t2\t600\t1200", "600\t1200"]);
        assert_eq!(document.undo_len(), 1);

        let saved = opened.source.save(document.presentation(), Default::default()).unwrap();
        let reopened = open(saved).unwrap();
        let mut document = Document::new(reopened.presentation);
        let sheet = document.presentation().slides[0].id;
        let result = run_workbook_macro(&mut document, sheet, code, "ReadQuality", &[]).unwrap();
        assert_eq!(result.immediate_output, ["1\t2\t600\t1200", "600\t1200"]);
    }

    #[test]
    fn vba_page_setup_scale_and_fit_settings_survive_modes_undo_and_excel_file_formats() {
        let opened = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(opened.presentation);
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub ConfigureScaling()
    With ActiveSheet.PageSetup
        .Zoom = 125
        .FitToPagesWide = 2
        .FitToPagesTall = False
    End With
    Call ReadScaling
    ActiveSheet.PageSetup.Zoom = False
    Call ReadScaling
    ActiveSheet.PageSetup.Zoom = 200
    Call ReadScaling
End Sub
Sub ReadScaling()
    With ActiveSheet.PageSetup
        Debug.Print .Zoom, .FitToPagesWide, .FitToPagesTall
    End With
End Sub
Sub ResumeFitting()
    ActiveSheet.PageSetup.Zoom = False
    Call ReadScaling
End Sub
Sub ResumePercentage()
    ActiveSheet.PageSetup.Zoom = True
    Call ReadScaling
End Sub
"#;
        let result =
            run_workbook_macro(&mut document, sheet, source, "ConfigureScaling", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            ["125\t2\tFalse", "False\t2\tFalse", "200\t2\tFalse"]
        );
        assert_eq!(document.undo_len(), 1);
        assert!(document.undo());
        let result = run_workbook_macro(&mut document, sheet, source, "ReadScaling", &[]).unwrap();
        assert_eq!(result.immediate_output, ["100\t1\t1"]);
        assert!(document.redo());

        let xlsx = opened
            .source
            .save(document.presentation(), Default::default())
            .unwrap();
        let xls = ibis_formats::write_xls(document.presentation()).unwrap();
        for bytes in [xlsx, xls] {
            let reopened = open(bytes).unwrap();
            let mut document = Document::new(reopened.presentation);
            let sheet = document.presentation().slides[0].id;
            let grid = sheet_of_slide(&document.presentation().slides[0]).unwrap();
            assert!(grid.print.fit_to.is_none());
            assert_eq!(grid.print.inactive_fit_to, Some((2, 0)));
            assert_eq!(grid.print.scale, 200);
            let result =
                run_workbook_macro(&mut document, sheet, source, "ResumeFitting", &[]).unwrap();
            assert_eq!(result.immediate_output, ["False\t2\tFalse"]);
            let grid = sheet_of_slide(&document.presentation().slides[0]).unwrap();
            assert_eq!(grid.print.fit_to, Some((2, 0)));
            assert!(grid.print.inactive_fit_to.is_none());
            let bytes = reopened
                .source
                .save(document.presentation(), Default::default())
                .unwrap();
            let mut document = Document::new(open(bytes).unwrap().presentation);
            let sheet = document.presentation().slides[0].id;
            let grid = sheet_of_slide(&document.presentation().slides[0]).unwrap();
            assert_eq!(grid.print.fit_to, Some((2, 0)));
            assert_eq!(grid.print.scale, 200);
            let result =
                run_workbook_macro(&mut document, sheet, source, "ResumePercentage", &[]).unwrap();
            assert_eq!(result.immediate_output, ["200\t2\tFalse"]);
        }
    }

    #[test]
    fn vba_page_setup_validates_zoom_and_fit_limits_without_overwriting_settings() {
        let opened = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(opened.presentation);
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub VerifyScaling()
    With ActiveSheet.PageSetup
        .Zoom = 10
        Debug.Print .Zoom
        .Zoom = 400
        .FitToPagesWide = 32767
        .FitToPagesTall = 0
        On Error Resume Next
        .Zoom = 9
        Debug.Print Err.Number, .Zoom
        Err.Clear
        .Zoom = 401
        Debug.Print Err.Number, .Zoom
        Err.Clear
        .FitToPagesWide = 32768
        Debug.Print Err.Number, .FitToPagesWide
        Err.Clear
        .FitToPagesTall = -1
        Debug.Print Err.Number, .FitToPagesTall
        Err.Clear
        .FitToPagesTall = Null
        Debug.Print Err.Number, .FitToPagesTall
    End With
End Sub
"#;
        let result =
            run_workbook_macro(&mut document, sheet, source, "VerifyScaling", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "10",
                "1004\t400",
                "1004\t400",
                "1004\t32767",
                "1004\tFalse",
                "94\tFalse"
            ]
        );
        assert_eq!(document.undo_len(), 1);
    }

    #[test]
    fn vba_page_setup_paper_sizes_preserve_enum_aliases_and_dimensions_after_reload() {
        let opened = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(opened.presentation);
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub ChangePaper()
    Dim size As Excel.XlPaperSize
    With ActiveSheet.PageSetup
        For size = 1 To 41
            .PaperSize = size
            If .PaperSize <> size Then Err.Raise 5
        Next size
        .PaperSize = xlPaperA4Small
        .Orientation = xlLandscape
    End With
    Call ReadPaper
End Sub
Sub UseEnvelope()
    ActiveSheet.PageSetup.PaperSize = xlPaperEnvelopeDL
    Call ReadPaper
End Sub
Sub ReadPaper()
    Debug.Print ActiveSheet.PageSetup.PaperSize, ActiveSheet.PageSetup.Orientation
End Sub
"#;
        let result = run_workbook_macro(&mut document, sheet, source, "ChangePaper", &[]).unwrap();
        assert_eq!(result.immediate_output, ["10\t2"]);
        assert_eq!(document.undo_len(), 1);
        assert!(document.undo());
        let result = run_workbook_macro(&mut document, sheet, source, "ReadPaper", &[]).unwrap();
        assert_eq!(result.immediate_output, ["9\t1"]);
        assert!(document.redo());
        let bytes = opened
            .source
            .save(document.presentation(), Default::default())
            .unwrap();
        let reloaded = open(bytes).unwrap();
        let mut document = Document::new(reloaded.presentation);
        let sheet = document.presentation().slides[0].id;
        let result = run_workbook_macro(&mut document, sheet, source, "ReadPaper", &[]).unwrap();
        assert_eq!(result.immediate_output, ["10\t2"]);
        let result = run_workbook_macro(&mut document, sheet, source, "UseEnvelope", &[]).unwrap();
        assert_eq!(result.immediate_output, ["27\t2"]);
        let bytes = reloaded
            .source
            .save(document.presentation(), Default::default())
            .unwrap();
        let reloaded = open(bytes).unwrap();
        let grid = sheet_of_slide(&reloaded.presentation.slides[0]).unwrap();
        assert_eq!(grid.print.excel_paper_code(), Some(27));
        assert_eq!(grid.print.paper, (110 * 36_000, 220 * 36_000));
        assert_eq!(grid.print.page_size(), (220 * 36_000, 110 * 36_000));
    }

    #[test]
    fn vba_page_setup_preserves_an_imported_printer_specific_code_when_editing_margins() {
        let opened = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(opened.presentation);
        let sheet = document.presentation().slides[0].id;
        let print = SheetPrint {
            paper_size_code: Some(257),
            ..Default::default()
        };
        document
            .execute(vec![Command::Sheet(SheetCommand::SetPrint {
                sheet,
                print,
                area: None,
            })])
            .unwrap();
        let bytes = opened
            .source
            .save(document.presentation(), Default::default())
            .unwrap();
        let reloaded = open(bytes).unwrap();
        let mut document = Document::new(reloaded.presentation);
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub CheckPaper()
    On Error Resume Next
    With ActiveSheet.PageSetup
        .PaperSize = xlPaperUser
        Debug.Print Err.Number, .PaperSize
        Err.Clear
        .PageSize = 100
        Debug.Print Err.Number, .PaperSize
        Err.Clear
        .LeftMargin = 36
        Debug.Print Err.Number, .PaperSize
    End With
End Sub
"#;
        let result = run_workbook_macro(&mut document, sheet, source, "CheckPaper", &[]).unwrap();
        assert_eq!(result.immediate_output, ["1004\t257", "438\t257", "0\t257"]);
        let bytes = reloaded
            .source
            .save(document.presentation(), Default::default())
            .unwrap();
        let final_file = open(bytes).unwrap();
        let grid = sheet_of_slide(&final_file.presentation.slides[0]).unwrap();
        assert_eq!(grid.print.paper_size_code, Some(257));
        assert_eq!(grid.print.margins[0], 36 * ibis_doc_model::EMU_PER_POINT);
    }

    #[test]
    fn vba_page_setup_print_titles_expand_cells_and_survive_save_undo_and_reload() {
        let opened = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(opened.presentation);
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub ConfigureTitles()
    Worksheets(1).Name = "March, O'Brien"
    Dim other As Worksheet
    Set other = Worksheets.Add(After:=Worksheets(1))
    other.PageSetup.PrintTitleRows = "9:9"
    With Worksheets(1).PageSetup
        .PrintTitleRows = "'March, O''Brien'!$D$2:$F$3"
        .PrintTitleColumns = "F7:D8"
        .PrintTitleRows = "B100:B101"
    End With
    Call ReadTitles
End Sub
Sub ReadTitles()
    With Worksheets("March, O'Brien").PageSetup
        Debug.Print .PrintTitleRows, .PrintTitleColumns
    End With
    Debug.Print Worksheets(2).PageSetup.PrintTitleRows, Len(Worksheets(2).PageSetup.PrintTitleColumns)
End Sub
Sub ClearTitles()
    With Worksheets(1).PageSetup
        .PrintTitleRows = False
        Debug.Print Len(.PrintTitleRows), .PrintTitleColumns
        .PrintTitleColumns = ""
        Debug.Print Len(.PrintTitleColumns)
    End With
End Sub
"#;
        let expected = ["$100:$101\t$D:$F", "$9:$9\t0"];
        let result =
            run_workbook_macro(&mut document, sheet, source, "ConfigureTitles", &[]).unwrap();
        assert_eq!(result.immediate_output, expected);
        assert_eq!(document.undo_len(), 1);
        assert!(document.undo());
        assert!(
            document
                .presentation()
                .workbook
                .as_ref()
                .unwrap()
                .names
                .is_empty()
        );
        assert!(document.redo());

        let bytes = opened
            .source
            .save(document.presentation(), Default::default())
            .unwrap();
        let mut reopened = Document::new(open(bytes).unwrap().presentation);
        let sheet = reopened.presentation().slides[0].id;
        let saved_names = &reopened.presentation().workbook.as_ref().unwrap().names;
        let current_names = &document.presentation().workbook.as_ref().unwrap().names;
        assert_eq!(saved_names.len(), current_names.len());
        for (index, (saved, current)) in saved_names.iter().zip(current_names).enumerate() {
            // An imported name acquires the index of its persisted XML entry.
            let mut persisted = current.clone();
            persisted.source_index = Some(index);
            assert_eq!(saved, &persisted);
        }
        let result = run_workbook_macro(&mut reopened, sheet, source, "ReadTitles", &[]).unwrap();
        assert_eq!(result.immediate_output, expected);
        let result = run_workbook_macro(&mut reopened, sheet, source, "ClearTitles", &[]).unwrap();
        assert_eq!(result.immediate_output, ["0\t$D:$F", "0"]);
        let book = reopened.presentation().workbook.as_ref().unwrap();
        let titles: Vec<_> = book
            .names
            .iter()
            .filter(|entry| entry.name == super::PRINT_TITLES)
            .collect();
        assert_eq!(titles.len(), 1);
        assert_eq!(titles[0].sheet, Some(1));
    }

    #[test]
    fn vba_hidden_worksheet_page_setup_keeps_print_definitions_through_save_and_undo() {
        let opened = ibis_formats::open(ibis_formats::blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(opened.presentation);
        let active = document.presentation().slides[0].id;
        let source = r#"
Sub Hide()
    With Worksheets.Add(After:=Worksheets(1))
        .Name = "Hidden Ledger"
        .Visible = xlSheetVeryHidden
    End With
End Sub
Sub Configure()
    With Worksheets("Hidden Ledger").PageSetup
        .PrintArea = "$B$2:$E$10"
        .PrintTitleRows = "$1:$2"
        .PrintTitleColumns = "$A:$A"
        .LeftHeader = "Quarterly report"
        .Orientation = xlLandscape
    End With
End Sub
Sub Inspect()
    With Worksheets("Hidden Ledger").PageSetup
        Debug.Print .PrintArea, .PrintTitleRows, .PrintTitleColumns, .LeftHeader, .Orientation
    End With
    Debug.Print ActiveSheet.Name, Worksheets("Hidden Ledger").Visible
End Sub
"#;
        run_workbook_macro(&mut document, active, source, "Hide", &[]).unwrap();
        let original = run_workbook_macro(&mut document, active, source, "Inspect", &[]).unwrap();
        run_workbook_macro(&mut document, active, source, "Configure", &[]).unwrap();
        let changed = run_workbook_macro(&mut document, active, source, "Inspect", &[]).unwrap();
        let expected = ["$B$2:$E$10\t$1:$2\t$A:$A\tQuarterly report\t2", "Sheet1\t2"];
        assert_eq!(changed.immediate_output, expected);
        let bytes = opened.source.save(document.presentation(), Default::default()).unwrap();
        let reopened = ibis_formats::open(bytes).unwrap();
        let mut reopened_document = Document::new(reopened.presentation);
        let active_reopened = reopened_document.presentation().slides[0].id;
        let read_back = run_workbook_macro(&mut reopened_document, active_reopened, source, "Inspect", &[]).unwrap();
        assert_eq!(read_back.immediate_output, expected);
        assert!(document.undo());
        let restored = run_workbook_macro(&mut document, active, source, "Inspect", &[]).unwrap();
        assert_eq!(restored.immediate_output, original.immediate_output);
    }

    #[test]
    fn vba_page_setup_print_titles_enforce_worksheet_boundaries_without_editing() {
        let opened = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(opened.presentation);
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub CheckTitles()
    With ActiveSheet.PageSetup
        .PrintTitleRows = "XFD1048576"
        .PrintTitleColumns = "XFD1048576"
        Debug.Print .PrintTitleRows, .PrintTitleColumns
        On Error Resume Next
        .PrintTitleRows = "Misspelled!$1:$2"
        Debug.Print Err.Number
        Err.Clear
        .PrintTitleRows = "1048577:1048577"
        Debug.Print Err.Number
        Err.Clear
        .PrintTitleColumns = "A1,C1"
        Debug.Print Err.Number
        Err.Clear
        .PrintTitleColumns = Null
        Debug.Print Err.Number
        Debug.Print .PrintTitleRows, .PrintTitleColumns
    End With
End Sub
"#;
        let result = run_workbook_macro(&mut document, sheet, source, "CheckTitles", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "$1048576:$1048576\t$XFD:$XFD",
                "1004",
                "1004",
                "1004",
                "94",
                "$1048576:$1048576\t$XFD:$XFD"
            ]
        );
        assert_eq!(document.undo_len(), 1);
    }

    #[test]
    fn vba_page_setup_header_footer_text_preserves_siblings_and_roundtrips() {
        let opened = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(opened.presentation);
        let sheet = document.presentation().slides[0].id;
        let original = "&R  right && text  &L&\"C &R Font,Bold\"  left &L more &C old ";
        let original_grid = sheet_of_slide(document.presentation().slide(sheet).unwrap()).unwrap();
        let mut print = original_grid.print.clone();
        print.header_footer.different_first = true;
        print.header_footer.different_odd_even = true;
        print.header_footer.odd_header = Some(original.into());
        print.header_footer.first_header = Some("&C&P".into());
        print.header_footer.even_footer = Some("&R even ".into());
        document
            .execute(vec![Command::Sheet(SheetCommand::SetPrint {
                sheet,
                print,
                area: None,
            })])
            .unwrap();
        let source = r#"
Sub ModifyText()
    With ActiveSheet.PageSetup
        .CenterHeader = " &P / &N "
        .LeftFooter = "&F"
        .RightFooter = "&A"
        .CenterFooter = "  center  "
        .RightFooter = Empty
    End With
    Call Verify
End Sub
Sub Verify()
    With ActiveSheet.PageSetup
        Debug.Print "[" & .LeftHeader & "]", "[" & .CenterHeader & "]", "[" & .RightHeader & "]"
        Debug.Print "[" & .LeftFooter & "]", "[" & .CenterFooter & "]", "[" & .RightFooter & "]"
    End With
End Sub
"#;
        let expected = [
            "[&\"C &R Font,Bold\"  left  more ]\t[ &P / &N ]\t[  right && text  ]",
            "[&F]\t[  center  ]\t[]",
        ];
        let result = run_workbook_macro(&mut document, sheet, source, "ModifyText", &[]).unwrap();
        assert_eq!(result.immediate_output, expected);
        let modified = "&R  right && text  &L&\"C &R Font,Bold\"  left &L more &C &P / &N ";
        let get_print = |document: &Document, sheet| {
            sheet_of_slide(document.presentation().slide(sheet).unwrap())
                .unwrap()
                .print
                .clone()
        };
        assert_eq!(
            get_print(&document, sheet)
                .header_footer
                .odd_header
                .as_deref(),
            Some(modified)
        );
        assert!(document.undo());
        assert_eq!(
            get_print(&document, sheet)
                .header_footer
                .odd_header
                .as_deref(),
            Some(original)
        );
        assert!(document.redo());
        let bytes = opened
            .source
            .save(document.presentation(), Default::default())
            .unwrap();
        let mut reopened = Document::new(open(bytes).unwrap().presentation);
        let sheet = reopened.presentation().slides[0].id;
        let result = run_workbook_macro(&mut reopened, sheet, source, "Verify", &[]).unwrap();
        assert_eq!(result.immediate_output, expected);
        let print = get_print(&reopened, sheet);
        assert_eq!(print.header_footer.odd_header.as_deref(), Some(modified));
        assert_eq!(print.header_footer.first_header.as_deref(), Some("&C&P"));
        assert_eq!(print.header_footer.even_footer.as_deref(), Some("&R even "));
    }

    #[test]
    fn vba_page_setup_header_footer_limit_applies_to_all_three_fields() {
        let opened = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(opened.presentation);
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub Limits()
    With ActiveSheet.PageSetup
        .LeftHeader = String(253, "x")
        On Error Resume Next
        .RightHeader = "Y"
        Debug.Print Err.Number, Len(.LeftHeader), Len(.RightHeader)
        Err.Clear
        .CenterFooter = Null
        Debug.Print Err.Number
        Err.Clear
        .CenterFooter = String(256, "x")
        Debug.Print Err.Number, Len(.CenterFooter)
    End With
End Sub
"#;
        let result = run_workbook_macro(&mut document, sheet, source, "Limits", &[]).unwrap();
        assert_eq!(result.immediate_output, ["1004\t253\t0", "94", "1004\t0"]);
        assert_eq!(document.undo_len(), 1);
    }

    #[test]
    fn vba_page_setup_changes_are_undoable_and_survive_a_workbook_roundtrip() {
        let opened = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(opened.presentation);
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub Configure()
    Dim setup As Excel.PageSetup
    Set setup = Worksheets(1).PageSetup
    Debug.Print TypeName(setup), TypeName(setup.Application), setup.Parent.Index, Hex(setup.Creator)
    Debug.Print setup.Orientation, setup.FirstPageNumber, Len(setup.PrintArea)
    With setup
        .Orientation = Excel.xlLandscape
        .LeftMargin = Application.InchesToPoints(Inches:=0.5)
        .RightMargin = Application.CentimetersToPoints(Centimeters:=2.54)
        .TopMargin = 30.25
        .HeaderMargin = 15
        .PrintGridlines = True
        .PrintHeadings = True
        .CenterHorizontally = True
        .BlackAndWhite = True
        .Draft = True
        .DifferentFirstPageHeaderFooter = True
        .OddAndEvenPagesHeaderFooter = True
        .ScaleWithDocHeaderFooter = False
        .AlignMarginsHeaderFooter = False
        .PrintErrors = xlPrintErrorsDash
        .FirstPageNumber = 4
        .Order = xlOverThenDown
        .PrintArea = "B3:D7"
    End With
    Call Verify
End Sub
Sub Verify()
    With ActiveSheet.PageSetup
        Debug.Print .Orientation, .LeftMargin, .RightMargin, .TopMargin, .HeaderMargin, .PrintArea
        Debug.Print .PrintGridlines, .PrintHeadings, .CenterHorizontally, .BlackAndWhite, .Draft
        Debug.Print .DifferentFirstPageHeaderFooter, .OddAndEvenPagesHeaderFooter, .ScaleWithDocHeaderFooter, .AlignMarginsHeaderFooter
        Debug.Print .PrintErrors, .FirstPageNumber, .Order
    End With
End Sub
Sub ClearArea()
    ActiveSheet.PageSetup.PrintArea = False
    Debug.Print Len(ActiveSheet.PageSetup.PrintArea)
    ActiveSheet.PageSetup.FirstPageNumber = xlAutomatic
    Debug.Print ActiveSheet.PageSetup.FirstPageNumber
End Sub
"#;
        let expected = [
            "2\t36\t72\t30.25\t15\t$B$3:$D$7",
            "True\tTrue\tTrue\tTrue\tTrue",
            "True\tTrue\tFalse\tFalse",
            "2\t4\t2",
        ];
        let result = run_workbook_macro(&mut document, sheet, source, "Configure", &[]).unwrap();
        assert_eq!(
            result.immediate_output[..2],
            ["PageSetup\tApplication\t1\t5843454C", "1\t-4105\t0"]
        );
        assert_eq!(result.immediate_output[2..], expected);
        assert_eq!(document.undo_len(), 1);
        assert!(document.undo());
        let grid = sheet_of_slide(document.presentation().slide(sheet).unwrap()).unwrap();
        assert!(!grid.print.landscape);
        assert!(grid.print_area.is_none());
        assert!(document.redo());

        let bytes = opened
            .source
            .save(document.presentation(), Default::default())
            .unwrap();
        let mut reopened = Document::new(open(bytes).unwrap().presentation);
        let sheet = reopened.presentation().slides[0].id;
        let result = run_workbook_macro(&mut reopened, sheet, source, "Verify", &[]).unwrap();
        assert_eq!(result.immediate_output, expected);
        let result = run_workbook_macro(&mut reopened, sheet, source, "ClearArea", &[]).unwrap();
        assert_eq!(result.immediate_output, ["0", "-4105"]);
        assert!(
            !reopened
                .presentation()
                .workbook
                .as_ref()
                .unwrap()
                .names
                .iter()
                .any(|name| name.name == "_xlnm.Print_Area")
        );
    }

    #[test]
    fn vba_page_setup_rejects_invalid_values_and_leaves_the_workbook_intact() {
        let opened = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(opened.presentation);
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub Verify()
    On Error Resume Next
    Dim setup As PageSetup, points As Double
    Set setup = ActiveSheet.PageSetup
    setup.Orientation = 3
    Debug.Print Err.Number
    Err.Clear
    setup.LeftMargin = -0.0001
    Debug.Print Err.Number
    Err.Clear
    setup.TopMargin = "wide"
    Debug.Print Err.Number
    Err.Clear
    setup.PrintArea = "A1,B2"
    Debug.Print Err.Number
    Err.Clear
    setup.PrintErrors = 4
    Debug.Print Err.Number
    Err.Clear
    points = Application.InchesToPoints
    Debug.Print Err.Number
    Err.Clear
    points = Application.CentimetersToPoints(1E308)
    Debug.Print Err.Number
End Sub
"#;
        let result = run_workbook_macro(&mut document, sheet, source, "Verify", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            ["1004", "1004", "13", "1004", "1004", "449", "6"]
        );
        assert_eq!(document.undo_len(), 0);
    }

    #[test]
    fn vba_page_setup_reads_all_areas_of_an_existing_print_name() {
        let opened = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(opened.presentation);
        let sheet = document.presentation().slides[0].id;
        document
            .execute(vec![Command::Sheet(SheetCommand::SetName {
                name: "_xlnm.Print_Area".into(),
                sheet: Some(0),
                formula: Some("$A$1:$B$2,$D$3:$F$4".into()),
            })])
            .unwrap();
        let source = r#"
Sub ReadArea()
    Debug.Print ActiveSheet.PageSetup.PrintArea
End Sub
"#;
        let result = run_workbook_macro(&mut document, sheet, source, "ReadArea", &[]).unwrap();
        assert_eq!(result.immediate_output, ["$A$1:$B$2,$D$3:$F$4"]);
        assert_eq!(document.undo_len(), 1);
    }
}
