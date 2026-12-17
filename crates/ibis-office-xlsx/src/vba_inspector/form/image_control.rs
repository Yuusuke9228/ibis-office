// SPDX-License-Identifier: AGPL-3.0-only

//! Image controls persisted as ImageControl and StdPicture records in MS-OFORMS.

use std::{io::Cursor, sync::Arc};

use gpui_kit::{RenderImage, SvgRenderer, SvgSize};
use ibis_doc_model::MediaFormat;

use super::{ControlKind, ControlRendering, Reader, invalid, to_points};
use crate::vba_host::{FormPicture, PictureMetrics};

const FIELDS: [usize; 15] = [0, 0, 0, 4, 4, 1, 1, 1, 1, 0, 2, 1, 0, 4, 2];
const SIZE: u32 = 1 << 9;
const PICTURE: u32 = 1 << 10;
const MOUSE_ICON: u32 = 1 << 14;

pub(super) fn empty(size: [u8; 8]) -> Result<Vec<u8>, String> {
    // An empty Image stores Size as required by MS-OFORMS, with no StdPicture.
    let mut body = SIZE.to_le_bytes().to_vec();
    body.extend(size);
    super::persisted_record(0x0200, &body)
}

fn read_data_block<'a>(
    stream: &mut Reader<'a>,
) -> Result<(Reader<'a>, u32, [u32; FIELDS.len()]), String> {
    let mut record = stream.record(0x0200)?;
    let (mask, fields) = record.fields(&FIELDS)?;
    if mask & 3 != 0 || mask & SIZE == 0 {
        return Err(invalid());
    }
    Ok((record, mask, fields))
}

pub(super) fn size_offset(bytes: &[u8]) -> Result<usize, String> {
    let (mut record, _, _) = read_data_block(&mut Reader::new(bytes))?;
    let offset = 4 + record.cursor;
    record.take(8)?;
    Ok(offset)
}

pub(super) fn has_picture(bytes: &[u8]) -> Result<bool, String> {
    let (_, mask, _) = read_data_block(&mut Reader::new(bytes))?;
    Ok(mask & PICTURE != 0)
}

fn validate_import(picture: Option<&[u8]>) -> Result<(), String> {
    if let Some(data) = picture {
        if !is_wmf(data)
            && !matches!(
                image::guess_format(data),
                Ok(image::ImageFormat::Bmp
                    | image::ImageFormat::Gif
                    | image::ImageFormat::Ico
                    | image::ImageFormat::Jpeg)
            )
        {
            return Err("UserForm Image import accepts BMP, GIF, ICO, JPEG, and WMF files".into());
        }
        decode_picture(data, 16 * 1024 * 1024)?;
    }
    Ok(())
}

pub(super) fn set_caption_picture(
    bytes: &[u8], class: u16, picture: Option<&[u8]>,
) -> Result<Vec<u8>, String> {
    let (fields, bit) = super::caption_picture_field(class).ok_or_else(invalid)?;
    validate_import(picture)?;
    let mut stream = Reader::new(bytes);
    let mut record = stream.record(0x0200)?;
    let mask = record.word(4)?;
    // Morph controls store MouseIcon before Picture. Caption controls
    // store it after Picture, so it is part of the unmodified tail.
    if bit == 28 && mask & (1 << 27) != 0 {
        stream.skip_picture()?;
    }
    let start = stream.cursor;
    let original = if mask & (1 << bit) != 0 { Some(stream.picture()?) } else { None };
    if original == picture {
        return Ok(bytes.to_vec());
    }
    let end = stream.cursor;
    let key = if picture.is_some() { u16::MAX } else { 0 };
    let mut edited = super::write_optional_word(&bytes[..start], fields, bit, key)?;
    if let Some(data) = picture {
        edited.extend(super::STD_PICTURE);
        edited.extend(0x746cu32.to_le_bytes());
        edited.extend((data.len() as u32).to_le_bytes());
        edited.extend_from_slice(data);
    }
    edited.extend_from_slice(&bytes[end..]);
    Ok(edited)
}

pub(super) fn set_picture(bytes: &[u8], picture: Option<&[u8]>) -> Result<Vec<u8>, String> {
    validate_import(picture)?;
    let mut stream = Reader::new(bytes);
    let (mut record, mask, fields) = read_data_block(&mut stream)?;
    record.take(8)?; // Required Size follows the property fields.
    let picture_start = stream.cursor;
    let mut original = None;
    if mask & PICTURE != 0 {
        if fields[10] != u32::from(u16::MAX) {
            return Err(invalid());
        }
        original = Some(stream.picture()?);
    }
    let picture_end = stream.cursor;
    if mask & MOUSE_ICON != 0 {
        if fields[14] != u32::from(u16::MAX) {
            return Err(invalid());
        }
        stream.skip_picture()?;
    }
    if original == picture {
        return Ok(bytes.to_vec());
    }
    let mut edited = if original.is_some() == picture.is_some() {
        bytes[..picture_start].to_vec()
    } else {
        let mask_after = (mask & !PICTURE) | if picture.is_some() { PICTURE } else { 0 };
        rewrite_picture_field(record.bytes, mask, mask_after)?
    };
    if let Some(data) = picture {
        edited.extend(super::STD_PICTURE);
        edited.extend(0x746cu32.to_le_bytes());
        edited.extend((data.len() as u32).to_le_bytes());
        edited.extend_from_slice(data);
    }
    edited.extend_from_slice(&bytes[picture_end..]);
    Ok(edited)
}

fn rewrite_picture_field(body: &[u8], old_mask: u32, new_mask: u32) -> Result<Vec<u8>, String> {
    let mut data = new_mask.to_le_bytes().to_vec();
    let mut old = Reader::new(body);
    old.take(4)?;
    for (bit, &width) in FIELDS.iter().enumerate().filter(|(_, width)| **width != 0) {
        let field = 1 << bit;
        let (padding, before) = if old_mask & field != 0 {
            let padding = old.take(old.cursor.next_multiple_of(width) - old.cursor)?;
            (padding, Some(old.take(width)?))
        } else {
            (&[][..], None)
        };
        if new_mask & field != 0 {
            super::preserve_field_padding(&mut data, width, padding);
            if let Some(before) = before {
                data.extend_from_slice(before);
            } else if field == PICTURE {
                data.extend(u16::MAX.to_le_bytes());
            } else {
                return Err(invalid());
            }
        }
    }
    let padding = old.take(old.cursor.next_multiple_of(4) - old.cursor)?;
    super::preserve_field_padding(&mut data, 4, padding);
    data.extend_from_slice(&body[old.cursor..]);
    super::persisted_record(0x0200, &data)
}

pub(super) fn read(
    bytes: &[u8],
    remaining_pixels: u64,
) -> Result<(ControlRendering, FormPicture), String> {
    let mut stream = Reader::new(bytes);
    let (mut record, mask, fields) = read_data_block(&mut stream)?;
    let width = to_points(record.word(4)?);
    let height = to_points(record.word(4)?);
    if width < 0. || height < 0. {
        return Err(invalid());
    }
    let defaults = FormPicture::default();
    let size_mode = fields[7] as u8;
    let special_effect = fields[8] as u8;
    let alignment = if mask & (1 << 11) == 0 {
        defaults.alignment
    } else {
        fields[11] as u8
    };
    if !matches!(size_mode, 0 | 1 | 3)
        || !matches!(special_effect, 0 | 1 | 2 | 3 | 6)
        || alignment > 4
    {
        return Err(invalid());
    }
    let mut picture = FormPicture {
        size_mode,
        alignment,
        tiled: mask & (1 << 12) != 0,
        bordered: special_effect == 0 && (mask & (1 << 5) == 0 || fields[5] == 1),
        special_effect,
        auto_size: mask & (1 << 2) != 0,
        opaque: mask & (1 << 13) == 0 || fields[13] & 8 != 0,
        border_color: if mask & (1 << 3) == 0 {
            defaults.border_color
        } else {
            fields[3]
        },
        back_color: if mask & (1 << 4) == 0 {
            defaults.back_color
        } else {
            fields[4]
        },
        ..defaults
    };
    if mask & (1 << 10) != 0 {
        if fields[10] != u32::from(u16::MAX) {
            return Err(invalid());
        }
        let data = stream.picture()?;
        picture.decode_data(data, remaining_pixels, (96, 96))?;
    }
    if mask & (1 << 14) != 0 {
        if fields[14] != u32::from(u16::MAX) {
            return Err(invalid());
        }
        stream.skip_picture()?;
    }
    let enabled = mask & (1 << 13) == 0 || fields[13] & 2 != 0;
    Ok((
        (
            ControlKind::Image,
            String::new(),
            String::new(),
            width,
            height,
            enabled,
            String::new(),
        ),
        picture,
    ))
}

impl FormPicture {
    pub(crate) fn repeated_image(&self) -> Option<(Arc<RenderImage>, (u32, u32))> {
        let raster = self.raster.as_ref()?;
        let (width, height) = self.pixel_size;
        const BLOCK_SIDE: u32 = 32;
        let repeats = (BLOCK_SIDE.div_ceil(width), BLOCK_SIDE.div_ceil(height));
        if repeats == (1, 1) {
            return Some((raster.clone(), repeats));
        }
        let source = raster.as_bytes(0)?;
        let block = self.tile_block.get_or_init(|| {
            let (block_width, block_height) = (width * repeats.0, height * repeats.1);
            let stride = width as usize * 4;
            let mut pixels = Vec::with_capacity(block_width as usize * block_height as usize * 4);
            for _ in 0..repeats.1 {
                for row in source.chunks_exact(stride) {
                    for _ in 0..repeats.0 {
                        pixels.extend_from_slice(row);
                    }
                }
            }
            let block = image::RgbaImage::from_raw(block_width, block_height, pixels)
                .expect("repeated raster has the expected pixel count");
            (
                Arc::new(RenderImage::new([image::Frame::new(block)])),
                repeats,
            )
        });
        Some(block.clone())
    }
}

fn is_wmf(bytes: &[u8]) -> bool {
    MediaFormat::sniff(bytes) == Some(MediaFormat::Wmf)
        || bytes.starts_with(&[1, 0, 9, 0])
        || bytes.starts_with(&[2, 0, 9, 0])
}

/// Placeable WMFs carry a bounding box in logical units and the number of units per inch.
fn placeable_size(bytes: &[u8], units_per_inch: u32) -> Option<(u32, u32)> {
    let header = bytes.get(..22)?;
    let signed = |offset| i32::from(i16::from_le_bytes([header[offset], header[offset + 1]]));
    let units = u32::from(u16::from_le_bytes([header[14], header[15]]));
    if units == 0 {
        return None;
    }
    let pixels = |span: i32| {
        (span != 0).then(|| ((span.unsigned_abs() * units_per_inch + units / 2) / units).max(1))
    };
    Some((
        pixels(signed(10) - signed(6))?,
        pixels(signed(12) - signed(8))?,
    ))
}

// OleLoadPictureEx requests icon dimensions in pixels. IPicture returns HIMETRIC.
fn icon_frame(data: &[u8], [width, height, flags]: [i64; 3]) -> Result<(Vec<u8>, (u32, u32)), u16> {
    let axis = |size| match size {
        0 => Ok(32u32),
        16 | 32 | 48 => Ok(size as u32),
        _ => Err(5u16),
    };
    let size = (axis(width)?, axis(height)?);
    let depth: u16 = match flags {
        0 => 32,
        1 => 1,
        2 => 4,
        4 => 8,
        _ => return Err(5u16),
    };
    if !data.starts_with(&[0, 0, 1, 0]) || data.len() < 6 {
        return Err(481);
    }
    let end = 6 + usize::from(u16::from_le_bytes([data[4], data[5]])) * 16;
    let entries = data.get(6..end).ok_or(481u16)?;
    let span = |byte: u8| if byte == 0 { 256 } else { u32::from(byte) };
    let entry = entries
        .chunks_exact(16)
        .min_by_key(|item| {
            let distance = span(item[0]).abs_diff(size.0) + span(item[1]).abs_diff(size.1);
            let bits = u16::from_le_bytes([item[6], item[7]]);
            (distance, depth.abs_diff(bits))
        })
        .ok_or(481u16)?;
    let length = u32::from_le_bytes(entry[8..12].try_into().unwrap()) as usize;
    let offset = u32::from_le_bytes(entry[12..16].try_into().unwrap()) as usize;
    if offset < end || length == 0 {
        return Err(481);
    }
    let bytes = data
        .get(offset..offset.checked_add(length).ok_or(481u16)?)
        .ok_or(481u16)?;
    let mut frame = vec![0, 0, 1, 0, 1, 0];
    frame.extend_from_slice(&entry[..12]);
    frame.extend_from_slice(&22u32.to_le_bytes());
    frame.extend_from_slice(bytes);
    Ok((frame, size))
}

impl FormPicture {
    pub(crate) fn decode_icon(
        &mut self,
        data: &[u8],
        remaining_pixels: u64,
        dpi: (u32, u32),
        options: [i64; 3],
    ) -> Result<(), u16> {
        let (frame, target) = icon_frame(data, options)?;
        let (raster, size) =
            decode_sized_picture(&frame, remaining_pixels, Some(target)).map_err(|_| 481u16)?;
        self.set_raster(&frame, dpi, raster, size).map_err(|_| 481u16)
    }

    pub(crate) fn decode_data(
        &mut self,
        data: &[u8],
        remaining_pixels: u64,
        dpi: (u32, u32),
    ) -> Result<(), String> {
        let (raster, size) = decode_picture(data, remaining_pixels)?;
        self.set_raster(data, dpi, raster, size)
    }

    fn set_raster(
        &mut self,
        data: &[u8],
        dpi: (u32, u32),
        raster: Arc<RenderImage>,
        size: (u32, u32),
    ) -> Result<(), String> {
        let kind = if is_wmf(data) {
            2
        } else if image::guess_format(data).ok() == Some(image::ImageFormat::Ico) {
            3
        } else {
            1
        };
        let metric_size = if MediaFormat::sniff(data) == Some(MediaFormat::Wmf) {
            placeable_size(data, 2540)
        } else {
            Some((
                (size.0 * 2540 + dpi.0 / 2) / dpi.0,
                (size.1 * 2540 + dpi.1 / 2) / dpi.1,
            ))
        }
        .ok_or("Invalid UserForm picture dimensions")?;
        self.metrics = Some(PictureMetrics {
            kind,
            width: metric_size.0 as i32,
            height: metric_size.1 as i32,
        });

        self.raster = Some(raster);
        self.pixel_size = size;
        Ok(())
    }
}

fn decode_picture(
    bytes: &[u8],
    remaining_pixels: u64,
) -> Result<(Arc<RenderImage>, (u32, u32)), String> {
    decode_sized_picture(bytes, remaining_pixels, None)
}

fn decode_sized_picture(
    bytes: &[u8],
    remaining_pixels: u64,
    target: Option<(u32, u32)>,
) -> Result<(Arc<RenderImage>, (u32, u32)), String> {
    if bytes.len() > 8 * 1024 * 1024 {
        return Err("UserForm picture exceeds the preview size limit".into());
    }
    if is_wmf(bytes) {
        let (gpui_kit::ImageFormat::Svg, svg) =
            ibis_office_render::preload::metafile_picture(MediaFormat::Wmf, bytes)
                .ok_or("Unsupported UserForm metafile")?
        else {
            return Err("Unsupported UserForm metafile".into());
        };
        let native_size = if MediaFormat::sniff(bytes) == Some(MediaFormat::Wmf) {
            placeable_size(bytes, 96)
        } else {
            crate::shell::shape_items::picture_size(&svg)
        };
        let (width, height) = native_size
            .filter(|&(w, h)| {
                w > 0
                    && h > 0
                    && w <= 4096
                    && h <= 4096
                    && u64::from(w) * u64::from(h) <= remaining_pixels
            })
            .ok_or("Invalid or oversized UserForm picture")?;
        let renderer = SvgRenderer::new(Arc::new(()));
        let parsed = renderer
            .parse_svg(&svg)
            .map_err(|_| "Invalid UserForm metafile")?;
        let size = gpui_kit::size(width.into(), height.into());
        let image = renderer
            .render_parsed(&parsed, SvgSize::ExactSize(size))
            .map_err(|_| "Unable to render UserForm metafile")?;
        return Ok((image, (width, height)));
    }
    let format = image::guess_format(bytes)
        .map_err(|_| "Unsupported raster format in UserForm Image control")?;
    if !matches!(
        format,
        image::ImageFormat::Bmp
            | image::ImageFormat::Ico
            | image::ImageFormat::Gif
            | image::ImageFormat::Jpeg
            | image::ImageFormat::Png
            | image::ImageFormat::Tiff
    ) {
        return Err("Unsupported raster format in UserForm Image control".into());
    }
    let mut reader = image::ImageReader::with_format(Cursor::new(bytes), format);
    let mut limits = image::Limits::default();
    limits.max_image_width = Some(4096);
    limits.max_image_height = Some(4096);
    limits.max_alloc = Some((remaining_pixels * 4).min(32 * 1024 * 1024));
    reader.limits(limits);
    let mut pixels = reader
        .decode()
        .map_err(|_| "Invalid or oversized UserForm picture")?
        .into_rgba8();
    let size = pixels.dimensions();
    if size.0 == 0 || size.1 == 0 || u64::from(size.0) * u64::from(size.1) > remaining_pixels {
        return Err("Invalid or oversized UserForm picture".into());
    }
    if let Some((width, height)) = target.filter(|&requested| requested != size) {
        if u64::from(width) * u64::from(height) > remaining_pixels {
            return Err("Oversized UserForm icon".into());
        }
        pixels = image::imageops::resize(
            &pixels,
            width,
            height,
            image::imageops::FilterType::Triangle,
        );
    }
    let size = pixels.dimensions();
    for pixel in pixels.chunks_exact_mut(4) {
        pixel.swap(0, 2);
    }
    Ok((
        Arc::new(RenderImage::new([image::Frame::new(pixels)])),
        size,
    ))
}

#[cfg(test)]
mod tests {
    use super::*;

    fn bitmap() -> Vec<u8> {
        let image = image::RgbImage::from_pixel(3, 2, image::Rgb([250, 32, 74]));
        let mut bytes = Cursor::new(Vec::new());
        image::DynamicImage::ImageRgb8(image)
            .write_to(&mut bytes, image::ImageFormat::Bmp)
            .unwrap();
        bytes.into_inner()
    }

    fn rectangle_wmf() -> Vec<u8> {
        // METAHEADER, META_SETWINDOWEXT, META_RECTANGLE, META_EOF.
        let words: &[u16] = &[
            1, 9, 0x300, 24, 0, 0, 7, 0, 0, 5, 0, 0x020c, 12, 20, 7, 0, 0x041b, 11, 19, 1, 1, 3, 0,
            0,
        ];
        words.iter().flat_map(|word| word.to_le_bytes()).collect()
    }

    #[test]
    fn wmf_rectangles_render_within_budget_and_keep_the_original_picture_stream() {
        let data = rectangle_wmf();
        let (raster, size) = decode_picture(&data, 240).unwrap();
        assert_eq!(size, (20, 12));
        assert!(
            raster
                .as_bytes(0)
                .unwrap()
                .chunks_exact(4)
                .any(|pixel| pixel[3] != 0)
        );
        assert!(decode_picture(&data, 239).is_err());
        assert!(decode_picture(&data[..12], 240).is_err());
        let stored = set_picture(&empty([0; 8]).unwrap(), Some(&data)).unwrap();
        let mut reader = Reader::new(&stored);
        read_data_block(&mut reader).unwrap();
        assert_eq!(reader.picture().unwrap(), data);
    }

    #[test]
    fn placeable_wmf_scales_logical_coordinates_to_96_dpi() {
        let words: [u16; 11] = [0xcdd7, 0x9ac6, 0, 0, 0, 20, 12, 192, 0, 0, 0];
        let mut bytes: Vec<_> = words.iter().flat_map(|w| w.to_le_bytes()).collect();
        bytes.extend(rectangle_wmf());
        assert_eq!(decode_picture(&bytes, 60).unwrap().1, (10, 6));
        assert!(decode_picture(&bytes, 59).is_err());
        bytes[14..16].copy_from_slice(&0u16.to_le_bytes());
        assert!(decode_picture(&bytes, 240).is_err());
    }

    #[test]
    fn vba_native_form_wmf_picture() {
        use super::super::super::{MAX_PROJECT_BYTES, inspect_project, persist_vba_copy, writer};
        use super::super::{ControlEdit, ControlTarget, NewControl};
        use ibis_doc_model::{CellValue, sheet_calc::sheet_of_slide};
        use ibis_formats::{Kind, blank_file, open};
        use std::path::Path;

        // An Aldus placeable header supplies the physical size for StdPicture.
        let mut header: Vec<u16> = vec![0xcdd7, 0x9ac6, 0, 0, 0, 20, 12, 96, 0, 0];
        header.push(header.iter().fold(0, |a, word| a ^ word));
        let mut picture: Vec<u8> = header.iter().flat_map(|word| word.to_le_bytes()).collect();
        picture.extend(rectangle_wmf());
        let startup = r#"Sub Auto_Open()
    On Error GoTo Failed
    Load UserForm1
    Range("D1") = UserForm1.Image1.Picture.Type
    Range("D2") = UserForm1.Image1.Picture.Width
    Range("D3") = UserForm1.Image1.Picture.Height
    Dim held As Object, emptyImage As Object
    Set held = UserForm1.Image1.Picture
    Range("D5") = TypeName(held)
    Set emptyImage = UserForm1.Image2.Picture
    Range("D6") = TypeName(emptyImage)
    Range("D7") = held Is UserForm1.Image1.Picture
    Set UserForm1.Image2.Picture = held
    Range("D9") = UserForm1.Image2.Picture Is held
    Set UserForm1.Image1.Picture = Nothing
    Range("D10") = TypeName(UserForm1.Image1.Picture)
    Range("D11") = UserForm1.Image2.Picture.Width
    Set UserForm1.Image2.Picture = Nothing
    Range("D12") = TypeName(UserForm1.Image2.Picture)
    Unload UserForm1
    Range("D8") = held.Width
    Range("D4") = "unloaded"
    ThisWorkbook.Save
    Exit Sub
Failed:
    Range("D4") = Err.Number
    ThisWorkbook.Save
End Sub"#;
        let blank = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let bytes = blank
            .source
            .save_with_new_workbook_vba_project(&blank.presentation, |book, sheets| {
                writer::create_workbook_project(startup, book, sheets)
                    .and_then(writer::append_blank_form)
                    .and_then(|mut project| {
                        for _ in 0..2 {
                            project = writer::edit_form_controls(
                                project,
                                "UserForm1",
                                &ControlEdit::Append(NewControl::Image),
                            )?;
                        }
                        Ok(project)
                    })
                    .and_then(|p| {
                        writer::edit_form_controls(
                            p,
                            "UserForm1",
                            &ControlEdit::Picture {
                                target: ControlTarget::Root("Image1".into()),
                                bytes: Some(picture.clone()),
                            },
                        )
                    })
                    .map_err(ibis_formats::Error::new)
            })
            .unwrap();
        if let Some(path) = std::env::var_os("IBIS_VBA_FORM_WMF_PROBE_PATH") {
            persist_vba_copy(Path::new(&path), &bytes, "xlsm").unwrap();
        }
        let assignments = std::env::var_os("IBIS_VBA_PICTURE_ASSIGN_EXCEL_RESULT");
        let extended_native = std::env::var_os("IBIS_VBA_STDPICTURE_EXCEL_RESULT");
        let legacy_native = std::env::var_os("IBIS_VBA_FORM_WMF_EXCEL_RESULT");
        for (path, extended) in [
            (legacy_native.as_ref(), false),
            (extended_native.as_ref(), true),
            (assignments.as_ref(), true),
        ] {
            let Some(path) = path else { continue };
            let book = open(std::fs::read(path).unwrap()).unwrap();
            let sheet = sheet_of_slide(&book.presentation.slides[0]).unwrap();
            assert_eq!(
                sheet.cell(3, 3).unwrap().value,
                CellValue::Text("unloaded".into())
            );
            assert_eq!(sheet.cell(0, 3).unwrap().value, CellValue::Number(2.0));
            assert_eq!(sheet.cell(1, 3).unwrap().value, CellValue::Number(529.0));
            assert_eq!(sheet.cell(2, 3).unwrap().value, CellValue::Number(318.0));
            if extended {
                assert_eq!(
                    sheet.cell(4, 3).unwrap().value,
                    CellValue::Text("Picture".into())
                );
                assert_eq!(
                    sheet.cell(5, 3).unwrap().value,
                    CellValue::Text("Nothing".into())
                );
                assert_eq!(sheet.cell(6, 3).unwrap().value, CellValue::Bool(true));
                assert_eq!(sheet.cell(7, 3).unwrap().value, CellValue::Number(529.0));
            }
            if assignments.as_ref() == Some(path) {
                assert_eq!(sheet.cell(8, 3).unwrap().value, CellValue::Bool(true));
                assert_eq!(
                    sheet.cell(9, 3).unwrap().value,
                    CellValue::Text("Nothing".into())
                );
                assert_eq!(sheet.cell(10, 3).unwrap().value, CellValue::Number(529.0));
                assert_eq!(
                    sheet.cell(11, 3).unwrap().value,
                    CellValue::Text("Nothing".into())
                );
            }
            let modules = inspect_project(
                book.source
                    .workbook_vba_project(MAX_PROJECT_BYTES)
                    .unwrap()
                    .unwrap(),
            )
            .unwrap();
            let form = modules.iter().find(|m| m.name == "UserForm1").unwrap();
            let design = form.design.as_ref().unwrap().as_ref().unwrap();
            let live = design
                .instantiate("UserForm1", form.form_objects.as_ref().unwrap())
                .unwrap();
            let image = live.controls.iter().find(|c| c.name == "Image1").unwrap();
            assert_eq!(image.picture.as_ref().unwrap().pixel_size, (20, 12));
        }
        let book = open(
            assignments
                .or(extended_native)
                .map_or(bytes, |path| std::fs::read(path).unwrap()),
        )
        .unwrap();
        let modules = inspect_project(
            book.source
                .workbook_vba_project(MAX_PROJECT_BYTES)
                .unwrap()
                .unwrap(),
        )
        .unwrap();
        let form = modules.iter().find(|m| m.name == "UserForm1").unwrap();
        let design = form.design.as_ref().unwrap().as_ref().unwrap();
        let index = design
            .sites
            .iter()
            .position(|s| s.name == "Image1")
            .unwrap();
        let objects = form.form_objects.as_ref().unwrap();
        let range = design.streamed_object(objects, index).unwrap();
        let (_, decoded) = read(&objects[range], 16 * 1024 * 1024).unwrap();
        assert_eq!(decoded.pixel_size, (20, 12));
        let mut live = design.instantiate("UserForm1", objects).unwrap();
        let mut doc = ibis_doc_model::Document::new(book.presentation);
        let sheet = doc.presentation().slides[0].id;
        let mut runner = crate::vba_host::WorkbookMacro::load(
            r#"Public kept As stdole.IPictureDisp
Sub Capture()
    Set kept = Image1.Picture
    Debug.Print TypeName(kept), kept.Type, kept.Width, kept.Height
    Debug.Print TypeName(Image2.Picture), kept Is Image1.Picture
    Set Image2.Picture = kept
    Debug.Print Image2.Picture Is kept
    Set Image1.Picture = Nothing
    Debug.Print TypeName(Image1.Picture), Image2.Picture.Width
    Set Image2.Picture = Nothing
    Debug.Print TypeName(Image2.Picture)
End Sub
Sub AfterClose()
    Debug.Print kept.Width
End Sub"#,
        )
        .unwrap();
        let result = runner
            .invoke_form(&mut doc, sheet, "Capture", &mut live, &mut true)
            .unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "Picture\t2\t529\t318",
                "Nothing\tTrue",
                "True",
                "Nothing\t529",
                "Nothing"
            ]
        );
        drop(live);
        assert_eq!(
            runner
                .invoke(&mut doc, sheet, "AfterClose", &[])
                .unwrap()
                .immediate_output,
            ["529"]
        );
    }

    #[test]
    fn vba_loadpicture_file_probe() {
        use super::super::super::save_new_project_copy;
        use ibis_formats::{Kind, blank_file, open};
        let source = r#"Sub Auto_Open()
    Dim p As Object
    On Error Resume Next
    Set p = LoadPicture()
    Range("D1") = Err.Number
    Range("D2") = TypeName(p)
    Err.Clear
    Set p = LoadPicture(ThisWorkbook.Path & Application.PathSeparator & "ThreePixels.bmp")
    Range("D3") = Err.Number
    Range("D4") = TypeName(p)
    Range("D5") = p.Type
    Range("D6") = p.Width
    Range("D7") = p.Height
    Err.Clear
    Set p = LoadPicture(ThisWorkbook.Path & Application.PathSeparator & "absent.bmp")
    Range("D8") = Err.Number
    Err.Clear
    Set p = LoadPicture(ThisWorkbook.Path & Application.PathSeparator & "invalid.bmp")
    Range("D9") = Err.Number
    Dim blankPicture As Object, otherPicture As Object
    Err.Clear
    Set blankPicture = LoadPicture()
    Range("D10") = blankPicture.Type
    Range("D11") = blankPicture.Width
    Range("D12") = blankPicture.Height
    Range("D13") = Err.Number
    Err.Clear
    Set otherPicture = LoadPicture("")
    Range("D14") = TypeName(otherPicture)
    Range("D15") = Err.Number
    Range("D16") = (blankPicture Is otherPicture)
    ThisWorkbook.Save
End Sub"#;
        fn fixtures(parent: &std::path::Path) {
            use std::io::Write;
            for (name, bytes) in [
                ("ThreePixels.bmp", bitmap()),
                ("invalid.bmp", b"not an image".to_vec()),
            ] {
                let path = parent.join(name);
                match std::fs::File::create_new(&path) {
                    Ok(mut file) => file.write_all(&bytes).unwrap(),
                    Err(e) if e.kind() == std::io::ErrorKind::AlreadyExists => {
                        assert_eq!(std::fs::read(path).unwrap(), bytes)
                    }
                    Err(e) => panic!("{e}"),
                }
            }
        }
        if let Some(path) = std::env::var_os("IBIS_VBA_LOADPICTURE_PROBE_PATH") {
            let path = std::path::Path::new(&path);
            fixtures(path.parent().unwrap());
            let blank = open(blank_file(Kind::Workbook).unwrap()).unwrap();
            save_new_project_copy(&blank.source, &blank.presentation, source, path).unwrap();
        }
        let temp = tempfile::tempdir().unwrap();
        fixtures(temp.path());
        let mut doc = ibis_doc_model::Document::new(ibis_formats::blank(Kind::Workbook));
        doc.set_file(Some(
            temp.path().join("Probe.xlsm").to_str().unwrap().to_owned(),
        ));
        let sheet = doc.presentation().slides[0].id;
        let mut runner = crate::vba_host::WorkbookMacro::load(
            r#"Sub Main()
    Dim p As Object, q As Object
    Set p = LoadPicture()
    Set q = LoadPicture("")
    Debug.Print TypeName(p), p.Type, p.Width, p.Height, p Is q
    Set p = LoadPicture("ThreePixels.bmp")
    Debug.Print TypeName(p), p.Type, p.Width, p.Height
    On Error Resume Next
    Set q = LoadPicture("absent.bmp")
    Debug.Print Err.Number
    Err.Clear
    Set q = LoadPicture("invalid.bmp")
    Debug.Print Err.Number
    Err.Clear
    Set q = LoadPicture("../outside.bmp")
    Debug.Print Err.Number
End Sub"#,
        )
        .unwrap();
        let lines = runner
            .invoke(&mut doc, sheet, "Main", &[])
            .unwrap()
            .immediate_output;
        assert_eq!(lines[0], "Picture\t0\t0\t0\tFalse");
        let (x, y) = crate::vba_host::picture_screen_dpi();
        assert_eq!(
            lines[1],
            format!(
                "Picture\t1\t{}\t{}",
                (3 * 2540 + x / 2) / x,
                (2 * 2540 + y / 2) / y
            )
        );
        assert_eq!(lines[2..], ["53", "481", "70"]);
        if let Some(path) = std::env::var_os("IBIS_VBA_LOADPICTURE_WINDOWS_RESULT") {
            use ibis_doc_model::{CellValue, sheet_calc::sheet_of_slide};
            let book = open(std::fs::read(path).unwrap()).unwrap();
            let native = sheet_of_slide(&book.presentation.slides[0]).unwrap();
            for (row, expected) in [
                (0, 0.),
                (2, 0.),
                (4, 1.),
                (7, 53.),
                (8, 481.),
                (9, 0.),
                (10, 0.),
                (11, 0.),
                (12, 0.),
                (14, 0.),
            ] {
                assert_eq!(
                    native.cell(row, 3).unwrap().value,
                    CellValue::Number(expected)
                );
            }
            assert_eq!(native.cell(15, 3).unwrap().value, CellValue::Bool(false));
            #[cfg(windows)]
            for (row, dimension) in [(5, (3 * 2540 + x / 2) / x), (6, (2 * 2540 + y / 2) / y)] {
                assert_eq!(
                    native.cell(row, 3).unwrap().value,
                    CellValue::Number(f64::from(dimension))
                );
            }
        }
    }

    #[test]
    fn vba_loadpicture_selects_icon_frames_before_scaling_and_rejects_bad_offsets() {
        use ibis_doc_model::{CellValue, sheet_calc::sheet_of_slide};
        let mut icon = vec![0, 0, 1, 0, 2, 0];
        let mut data = Vec::new();
        for side in [16u8, 48] {
            let mut bytes = Cursor::new(Vec::new());
            image::RgbaImage::from_pixel(side.into(), side.into(), image::Rgba([side, 0, 0, 255]))
                .write_to(&mut bytes, image::ImageFormat::Png)
                .unwrap();
            icon.extend_from_slice(&[side, side, 0, 0, 1, 0, 32, 0]);
            icon.extend_from_slice(&(bytes.get_ref().len() as u32).to_le_bytes());
            icon.extend_from_slice(&(38 + data.len() as u32).to_le_bytes());
            data.extend(bytes.into_inner());
        }
        icon.extend(data);
        assert_eq!(icon_frame(&icon, [16, 16, 0]).unwrap().0[6], 16);
        assert_eq!(icon_frame(&icon, [48, 48, 4]).unwrap().0[6], 48);
        assert_eq!(icon_frame(&icon, [17, 16, 0]).unwrap_err(), 5);
        assert_eq!(icon_frame(&icon, [16, 16, 3]).unwrap_err(), 5);
        assert_eq!(icon_frame(&icon[..37], [16, 16, 0]).unwrap_err(), 481);
        let dir = tempfile::tempdir().unwrap();
        std::fs::write(dir.path().join("frames.ico"), &icon).unwrap();
        icon[18..22].copy_from_slice(&6u32.to_le_bytes());
        assert_eq!(icon_frame(&icon, [16, 16, 0]).unwrap_err(), 481);
        icon[18..22].copy_from_slice(&u32::MAX.to_le_bytes());
        assert_eq!(icon_frame(&icon, [16, 16, 0]).unwrap_err(), 481);
        let mut doc =
            ibis_doc_model::Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        doc.set_file(Some(dir.path().join("icons.xlsm").to_str().unwrap().into()));
        let sheet = doc.presentation().slides[0].id;
        let source = r#"Sub InspectIcon()
    Dim p As Object, file As String
    file = ThisWorkbook.Path & Application.PathSeparator & "frames.ico"
    Set p = LoadPicture(file, HeightDesired:=16, WidthDesired:=16)
    Range("A1").Value2 = p.Type
    Range("A2").Value2 = p.Width
    Set p = stdole.LoadPicture(file, 32, 48, 0)
    Range("A3").Value2 = p.Width
    Range("A4").Value2 = p.Height
End Sub"#;
        crate::vba_host::run_workbook_macro(&mut doc, sheet, source, "InspectIcon", &[]).unwrap();
        let result = sheet_of_slide(&doc.presentation().slides[0]).unwrap();
        let (x, y) = crate::vba_host::picture_screen_dpi();
        for (row, value) in [
            (0, 3),
            (1, (16 * 2540 + x / 2) / x),
            (2, (32 * 2540 + x / 2) / x),
            (3, (48 * 2540 + y / 2) / y),
        ] {
            assert_eq!(
                result.cell(row, 0).unwrap().value,
                CellValue::Number(f64::from(value))
            );
        }
    }

    #[test]
    fn vba_loadpicture_optional_sizes_probe() {
        use super::super::super::save_new_project_copy;
        use ibis_formats::{Kind, blank_file, open};
        let source = r#"Sub ProbeDimensions()
    Dim p As Object, n As Long, w As Variant
    On Error Resume Next
    For Each w In Array(0, 1, 30, 300, -1, 2147483647)
        n = n + 1
        Set p = Nothing
        Err.Clear
        Set p = stdole.StdFunctions.LoadPicture(ThisWorkbook.Path & Application.PathSeparator & "ThreePixels.bmp", w, 5, 0)
        Cells(n, 1).Value2 = "e" & Err.Number & ":" & TypeName(p)
        If Not (p Is Nothing) Then Cells(n, 2).Value2 = CStr(p.Width) & "/" & CStr(p.Height)
    Next
    Set p = Nothing
    Err.Clear
    Set p = stdole.LoadPicture("")
    Range("A7").Value2 = "e" & Err.Number & ":" & TypeName(p)
    Range("C1").Value2 = Application.PathSeparator
    Range("C2").Value2 = ThisWorkbook.Path
End Sub"#;
        if let Some(path) = std::env::var_os("IBIS_VBA_LOADPICTURE_SIZE_PROBE_PATH") {
            let blank = open(blank_file(Kind::Workbook).unwrap()).unwrap();
            let native = format!(
                "{source}\nSub Auto_Open()\n    ProbeDimensions\n    ThisWorkbook.Save\nEnd Sub"
            );
            save_new_project_copy(
                &blank.source,
                &blank.presentation,
                &native,
                std::path::Path::new(&path),
            )
            .unwrap();
        }
        use ibis_doc_model::{CellValue, sheet_calc::sheet_of_slide};
        let dir = tempfile::tempdir().unwrap();
        std::fs::write(dir.path().join("ThreePixels.bmp"), bitmap()).unwrap();
        let mut doc = ibis_doc_model::Document::new(ibis_formats::blank(Kind::Workbook));
        doc.set_file(Some(dir.path().join("probe.xlsm").to_str().unwrap().into()));
        let sheet = doc.presentation().slides[0].id;
        crate::vba_host::run_workbook_macro(&mut doc, sheet, source, "ProbeDimensions", &[])
            .unwrap();
        let output = sheet_of_slide(&doc.presentation().slides[0]).unwrap();
        assert_eq!(
            output.cell(0, 2).unwrap().value,
            CellValue::Text(std::path::MAIN_SEPARATOR_STR.into())
        );
        let (x, y) = crate::vba_host::picture_screen_dpi();
        for row in 0..7 {
            assert_eq!(
                output.cell(row, 0).unwrap().value,
                CellValue::Text("e0:Picture".into())
            );
            if row < 6 {
                assert_eq!(
                    output.cell(row, 1).unwrap().value,
                    CellValue::Text(format!(
                        "{}/{}",
                        (3 * 2540 + x / 2) / x,
                        (2 * 2540 + y / 2) / y
                    ))
                );
            }
        }
        #[cfg(windows)]
        if let Some(path) = std::env::var_os("IBIS_VBA_PICTURE_SIZES_WINDOWS_RESULT") {
            let saved = open(std::fs::read(path).unwrap()).unwrap();
            let native = sheet_of_slide(&saved.presentation.slides[0]).unwrap();
            for row in 0..7 {
                for col in 0..2 {
                    assert_eq!(
                        output.cell(row, col).map(|c| &c.value),
                        native.cell(row, col).map(|c| &c.value)
                    );
                }
            }
        }
        let shadow = r#"Function LoadPicture() As String
    LoadPicture = "local procedure"
End Function
Sub Probe()
    Debug.Print LoadPicture(), TypeName(stdole.LoadPicture()), TypeName(StdFunctions.LoadPicture())
End Sub
Sub Shadowed()
    Dim stdole As Object
    On Error Resume Next
    Debug.Print TypeName(stdole.LoadPicture())
    Debug.Print Err.Number
End Sub"#;
        let mut runner = crate::vba_host::WorkbookMacro::load(shadow).unwrap();
        assert_eq!(
            runner
                .invoke(&mut doc, sheet, "Probe", &[])
                .unwrap()
                .immediate_output,
            ["local procedure\tPicture\tPicture"]
        );
        assert_eq!(
            runner
                .invoke(&mut doc, sheet, "Shadowed", &[])
                .unwrap()
                .immediate_output,
            ["91"]
        );
    }

    #[test]
    fn changes_picture_without_touching_mouse_icon_or_covering_format() {
        let original = stored_image();
        let bmp = bitmap();
        let mut pictures = Reader::new(&original);
        let (_, mask, fields) = read_data_block(&mut pictures).unwrap();
        let picture_start = pictures.cursor;
        let original_png = pictures.picture().unwrap();
        let mouse_icon = &original[pictures.cursor..];
        assert!(set_picture(&original, Some(original_png)).is_err()); // PNG is for preview only.
        assert!(set_picture(&original, Some(&bmp[..bmp.len() - 2])).is_err());
        let replaced = set_picture(&original, Some(&bmp)).unwrap();
        assert_eq!(&replaced[..picture_start], &original[..picture_start]);
        assert!(replaced.ends_with(mouse_icon));
        let (_, preview) = read(&replaced, 16).unwrap();
        assert_eq!(preview.pixel_size, (3, 2));
        assert_eq!((preview.size_mode, preview.alignment), (3, 4));
        let cleared = set_picture(&replaced, None).unwrap();
        assert!(!has_picture(&cleared).unwrap());
        let mut pictures = Reader::new(&cleared);
        let (mut record, new_mask, new_fields) = read_data_block(&mut pictures).unwrap();
        assert_eq!(new_mask, mask & !PICTURE);
        for index in (0..FIELDS.len()).filter(|&index| index != 10) {
            assert_eq!(new_fields[index], fields[index]);
        }
        assert_eq!(
            record.take(8).unwrap(),
            &original[picture_start - 8..picture_start]
        );
        assert_eq!(&cleared[pictures.cursor..], mouse_icon);
        let restored = set_picture(&cleared, Some(&bmp)).unwrap();
        assert!(restored.ends_with(mouse_icon));
        assert!(has_picture(&restored).unwrap());
    }

    #[test]
    #[ignore = "requires IBIS_VBA_MULTIPAGE_NATIVE_FIXTURE with Excel-authored Image and MultiPage1"]
    fn persists_picture_in_native_root_and_page_images_and_preserves_other_streams() {
        use super::super::super::{MAX_PROJECT_BYTES, inspect_project, read_stream, writer};
        use super::super::{ControlEdit, ControlTarget, NewControl};
        let path = std::env::var_os("IBIS_VBA_MULTIPAGE_NATIVE_FIXTURE").unwrap();
        let book = ibis_formats::open(std::fs::read(path).unwrap()).unwrap();
        let project = book
            .source
            .workbook_vba_project(MAX_PROJECT_BYTES)
            .unwrap()
            .unwrap();
        let modules = inspect_project(project.clone()).unwrap();
        let module = modules
            .iter()
            .find(|module| module.name == "UserForm1")
            .unwrap();
        let design = module.design.as_ref().unwrap().as_ref().unwrap();
        let page_index = design
            .sites
            .iter()
            .position(|site| site.name == "MultiPage1")
            .unwrap();
        let pages = design.editable_pages(page_index);
        let page_id = pages.iter().find(|(_, name)| *name == "Page2").unwrap().0;
        let root_image = design
            .sites
            .iter()
            .find(|site| site.kind == 12)
            .unwrap()
            .name
            .clone();
        let mut project = writer::edit_form_controls(
            project,
            "UserForm1",
            &ControlEdit::AppendInPage {
                multi_page: "MultiPage1".into(),
                page_id,
                control: NewControl::Image,
            },
        )
        .unwrap();
        let modules = inspect_project(project.clone()).unwrap();
        let design = modules
            .iter()
            .find(|module| module.name == "UserForm1")
            .unwrap()
            .design
            .as_ref()
            .unwrap()
            .as_ref()
            .unwrap();
        let children = design.nested_geometries(page_index, Some(page_id));
        let page_image = children.last().unwrap().name.to_owned();
        let picture_size = |project: &[u8], target: &ControlTarget| {
            let modules = inspect_project(project.to_vec()).unwrap();
            let module = modules
                .iter()
                .find(|module| module.name == "UserForm1")
                .unwrap();
            let design = module.design.as_ref().unwrap().as_ref().unwrap();
            let (design, objects, name) = match target {
                ControlTarget::Root(name) => {
                    (design, module.form_objects.as_deref().unwrap(), name)
                }
                ControlTarget::Nested { page_id, child, .. } => {
                    let (layout, objects) = design.nested_layout(page_index, *page_id).unwrap();
                    (layout, objects, child)
                }
            };
            let index = design
                .sites
                .iter()
                .position(|site| site.name == *name)
                .unwrap();
            let range = design.streamed_object(objects, index).unwrap();
            let (_, picture) = read(&objects[range], 16 * 1024 * 1024).unwrap();
            picture.pixel_size
        };
        for (target, directory) in [
            (ControlTarget::Root(root_image), "/UserForm1".to_owned()),
            (
                ControlTarget::Nested {
                    container: "MultiPage1".into(),
                    page_id: Some(page_id),
                    child: page_image,
                },
                format!("/UserForm1/i09/i{page_id:02}"),
            ),
        ] {
            let saved = writer::edit_form_controls(
                project.clone(),
                "UserForm1",
                &ControlEdit::Picture {
                    target: target.clone(),
                    bytes: Some(bitmap()),
                },
            )
            .unwrap();
            assert_eq!(picture_size(&saved, &target), (3, 2));
            let mut before = cfb::CompoundFile::open(Cursor::new(project)).unwrap();
            let mut after = cfb::CompoundFile::open(Cursor::new(saved.clone())).unwrap();
            let paths: Vec<_> = before
                .walk()
                .filter(|entry| entry.is_stream())
                .map(|entry| entry.path().to_owned())
                .collect();
            assert_eq!(
                paths.len(),
                after.walk().filter(|entry| entry.is_stream()).count()
            );
            for path in paths {
                if path != std::path::Path::new(&directory).join("f")
                    && path != std::path::Path::new(&directory).join("o")
                {
                    assert_eq!(
                        read_stream(&mut before, &path, MAX_PROJECT_BYTES).unwrap(),
                        read_stream(&mut after, &path, MAX_PROJECT_BYTES).unwrap(),
                        "{}",
                        path.display()
                    );
                }
            }
            project = writer::edit_form_controls(
                saved,
                "UserForm1",
                &ControlEdit::Picture {
                    target: target.clone(),
                    bytes: None,
                },
            )
            .unwrap();
            assert_eq!(picture_size(&project, &target), (0, 0));
        }
    }

    fn append_std_picture(stream: &mut Vec<u8>, payload: &[u8]) {
        stream.extend_from_slice(&super::super::STD_PICTURE);
        stream.extend_from_slice(&0x746c_u32.to_le_bytes());
        stream.extend_from_slice(&(payload.len() as u32).to_le_bytes());
        stream.extend_from_slice(payload);
    }

    #[test]
    fn vba_form_background_picture_follows_the_mouse_icon_and_survives_rename() {
        use super::super::FormDesign;
        let mut bytes = vec![0, 4, 16, 0];
        let mask = 1u32 << 6 | 1 << 15 | 1 << 21 | 1 << 23 | 1 << 24 | 1 << 25;
        bytes.extend(mask.to_le_bytes());
        bytes.extend((1u32 << 15).to_le_bytes());
        bytes.extend([255, 255, 255, 255, 4, 3, 0, 0]);
        append_std_picture(&mut bytes, b"mouse");
        append_std_picture(&mut bytes, &bitmap());
        bytes.extend([0; 8]);
        let mut design = FormDesign::read(bytes).unwrap();
        design.rename_caption("Test").unwrap();
        let saved = FormDesign::read(design.bytes).unwrap();
        let form = saved.instantiate("Form1", &[]).unwrap();
        let picture = &form.visibility.background;
        assert_eq!(picture.pixel_size, (3, 2));
        assert!(picture.tiled);
        assert_eq!((picture.alignment, picture.size_mode), (4, 3));
    }

    #[test]
    fn vba_caption_picture_separates_mouse_icons_and_enforces_decode_limits() {
        use super::super::{caption_picture, picture_position};
        for (class, mask) in [(17, 1u32 << 7), (21, 1 << 10), (26, 3 << 27), (27, 3 << 27), (28, 3 << 27)] {
            let mut bytes = vec![0, 2, 4, 0];
            bytes.extend(mask.to_le_bytes());
            if class >= 26 {
                append_std_picture(&mut bytes, b"mouse");
            }
            append_std_picture(&mut bytes, &bitmap());
            let picture = caption_picture(&bytes, class, 6).unwrap().unwrap();
            assert_eq!(picture.pixel_size, (3, 2));
            assert!(caption_picture(&bytes, class, 5).is_err());
            bytes.pop();
            assert!(caption_picture(&bytes, class, 6).is_err());
        }
        assert_eq!(picture_position(0x00070001), Some(7));
        assert_eq!(picture_position(0x00040004), Some(12));
        assert_eq!(picture_position(0xffff_ffff), None);
    }

    #[test]
    fn vba_caption_pictures_round_trip_through_the_designer_without_changing_sibling_records() {
        use super::super::{ControlTarget, FormDesign, NewControl};
        let mut blank = vec![0, 4, 4, 0];
        blank.extend([0; 14]);
        let mut design = FormDesign::read(blank).unwrap();
        let mut objects = Vec::new();
        for kind in [NewControl::CommandButton, NewControl::Label, NewControl::CheckBox,
            NewControl::OptionButton, NewControl::ToggleButton] {
            let (data, next) = design.append_control(&objects, kind).unwrap();
            design = FormDesign::read(data).unwrap();
            objects = next;
        }
        for (index, site) in design.sites.iter().enumerate() {
            let target = ControlTarget::Root(site.name.clone());
            assert_eq!(design.control_picture_state(&objects, index), Some(false));
            let changed = design.edit_picture(&objects, &target, Some(&bitmap())).unwrap();
            let layout = FormDesign::read(changed.design).unwrap();
            assert_eq!(layout.control_picture_state(&changed.objects, index), Some(true));
            let form = layout.instantiate("Preview", &changed.objects).unwrap();
            assert_eq!(form.controls[index].editing.caption_picture.as_ref().unwrap().pixel_size, (3, 2));
            assert!(layout.edit_picture_position(&changed.objects, &target, 13).is_err());
            for position in 0..=12 {
                let aligned = layout.edit_picture_position(&changed.objects, &target, position).unwrap();
                let view = FormDesign::read(aligned.design).unwrap();
                assert_eq!(view.control_picture_position(&aligned.objects, index), Some(position));
                let preview = view.instantiate("Preview", &aligned.objects).unwrap();
                let editing = &preview.controls[index].editing;
                assert_eq!(editing.picture_position.unwrap_or(7), position);
                assert_eq!(editing.caption_picture.as_ref().unwrap().pixel_size, (3, 2));
                let reset = view.edit_picture_position(&aligned.objects, &target, 7).unwrap();
                assert_eq!(reset.objects, changed.objects);
            }
            let same = layout.edit_picture(&changed.objects, &target, Some(&bitmap())).unwrap();
            assert_eq!(same.objects, changed.objects);
            let cleared = layout.edit_picture(&changed.objects, &target, None).unwrap();
            assert_eq!(cleared.objects, objects);
            assert_eq!(cleared.design, design.bytes);
        }
    }

    fn stored_image() -> Vec<u8> {
        let bitmap = image::RgbaImage::from_pixel(2, 1, image::Rgba([250, 32, 74, 255]));
        let mut png = Cursor::new(Vec::new());
        image::DynamicImage::ImageRgba8(bitmap)
            .write_to(&mut png, image::ImageFormat::Png)
            .unwrap();

        let mut bytes = Vec::new();
        bytes.extend_from_slice(&0x0200_u16.to_le_bytes());
        bytes.extend_from_slice(&36_u16.to_le_bytes());
        let mask = (1_u32 << 3)
            | (1 << 4)
            | (1 << 7)
            | (1 << 9)
            | (1 << 10)
            | (1 << 11)
            | (1 << 13)
            | (1 << 14);
        bytes.extend_from_slice(&mask.to_le_bytes());
        bytes.extend_from_slice(&0x0020_40a0_u32.to_le_bytes());
        bytes.extend_from_slice(&0x00f0_e0d0_u32.to_le_bytes());
        bytes.extend_from_slice(&[3, 0, 0xff, 0xff, 4, 0, 0, 0]);
        bytes.extend_from_slice(&0_u32.to_le_bytes());
        bytes.extend_from_slice(&[0xff, 0xff, 0, 0]);
        bytes.extend_from_slice(&2540_u32.to_le_bytes());
        bytes.extend_from_slice(&1270_u32.to_le_bytes());
        append_std_picture(&mut bytes, png.get_ref());
        append_std_picture(&mut bytes, &[0; 4]);
        bytes
    }

    #[test]
    fn image_records_decode_picture_before_mouse_icon_and_enforce_image_bounds() {
        let bytes = stored_image();
        let ((kind, _, _, width, height, enabled, _), picture) = read(&bytes, 1024 * 1024).unwrap();
        assert!(kind == ControlKind::Image);
        assert_eq!((width, height), (72., 36.));
        assert!(!enabled);
        assert!(!picture.opaque);
        assert!(picture.bordered);
        assert_eq!(
            crate::vba_host::form_color_rgb(picture.border_color),
            Some(0xa04020)
        );
        assert_eq!(
            crate::vba_host::form_color_rgb(picture.back_color),
            Some(0xd0e0f0)
        );
        assert_eq!((picture.size_mode, picture.alignment), (3, 4));
        assert_eq!(picture.pixel_size, (2, 1));
        assert!(picture.raster.is_some());
        assert!(read(&bytes, 1).is_err());
        assert!(read(&bytes[..bytes.len() - 1], 1024 * 1024).is_err());

        let mut autosized = bytes.clone();
        // A saved manual size can override AutoSize.
        autosized[4] |= 1 << 2;
        let ((_, _, _, width, height, _, _), picture) = read(&autosized, 1024 * 1024).unwrap();
        assert!(picture.auto_size);
        assert_eq!((width, height), (72., 36.));

        let mut edged = bytes.clone();
        edged[5] |= 1;
        edged[17] = 2;
        let (_, picture) = read(&edged, 1024 * 1024).unwrap();
        assert_eq!(picture.special_effect, 2);
        assert!(!picture.bordered);

        let mut tiled = bytes.clone();
        // PictureTiling is a Boolean flag in the property mask.
        tiled[5] |= 0x10;
        let (_, picture) = read(&tiled, 1024 * 1024).unwrap();
        assert!(picture.tiled);
        let (pattern, repeats) = picture.repeated_image().unwrap();
        assert_eq!(repeats, (16, 32));
        assert_eq!(pattern.as_bytes(0).unwrap().len(), 32 * 32 * 4);
        assert!(
            pattern
                .as_bytes(0)
                .unwrap()
                .chunks_exact(4)
                .all(|pixel| pixel == [74, 32, 250, 255])
        );
        let (cached, _) = picture.repeated_image().unwrap();
        assert!(Arc::ptr_eq(&pattern, &cached));
    }

    #[test]
    fn image_formatting_works_in_a_form_and_the_original_picture_stream_survives() {
        let objects = stored_image();
        let mut site = Vec::new();
        for value in [0x01a5, 0x8000_0004, 7, objects.len() as u32] {
            site.extend_from_slice(&value.to_le_bytes());
        }
        site.extend_from_slice(&[12, 0, 0, 0]);
        site.extend_from_slice(b"Logo");
        for position in [2540_u32, 1270] {
            site.extend_from_slice(&position.to_le_bytes());
        }
        let mut form_bytes = vec![0, 4, 4, 0, 0, 0, 0, 0, 0, 0];
        form_bytes.extend_from_slice(&1_u32.to_le_bytes());
        form_bytes.extend_from_slice(&(8 + site.len() as u32).to_le_bytes());
        form_bytes.extend_from_slice(&[0, 1, 0, 0, 0, 0]);
        form_bytes.extend_from_slice(&(site.len() as u16).to_le_bytes());
        form_bytes.extend(site);
        let mut design = super::super::FormDesign::read(form_bytes).unwrap();
        design.move_site(0, 18., -36.).unwrap();
        let resized = design
            .set_control_size(&objects, "Logo", 144., 108.)
            .unwrap();
        let offset = size_offset(&objects).unwrap();
        assert_eq!(resized[..offset], objects[..offset]);
        assert_eq!(resized[offset + 8..], objects[offset + 8..]);
        assert_eq!(design.control_size(&resized, 0).unwrap(), (144., 108.));
        let resized_form = design.instantiate("PictureForm", &resized).unwrap();
        assert_eq!(
            (
                resized_form.controls[0].width,
                resized_form.controls[0].height
            ),
            (144., 108.)
        );
        assert_eq!(
            resized_form.controls[0]
                .picture
                .as_ref()
                .unwrap()
                .pixel_size,
            (2, 1)
        );
        let mut form = design.instantiate("PictureForm", &objects).unwrap();
        assert_eq!((form.controls[0].left, form.controls[0].top), (18., -36.));
        let mut document =
            ibis_doc_model::Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub ConfigureImage()
    Dim pic As MSForms.Image, align As MSForms.fmPictureAlignment
    Dim effect As MSForms.fmSpecialEffect
    Set pic = Me.Controls("Logo")
    align = fmPictureAlignmentTopRight
    pic.PictureAlignment = align
    pic.PictureSizeMode = fmPictureSizeModeStretch
    Debug.Print pic.BackColor, pic.BorderColor, pic.BackStyle, pic.BorderStyle
    Debug.Print pic.PictureTiling
    pic.PictureTiling = True
    Debug.Print pic.PictureTiling
    pic.BackStyle = fmBackStyleOpaque
    pic.BorderStyle = fmBorderStyleNone
    pic.BackColor = RGB(255, 0, 0)
    Debug.Print pic.BackColor, pic.BackStyle, pic.BorderStyle
    Debug.Print TypeName(pic), pic.PictureAlignment, pic.PictureSizeMode
    On Error Resume Next
    pic.PictureSizeMode = 2
    Debug.Print Err.Number, pic.PictureSizeMode
    On Error GoTo 0
    effect = fmSpecialEffectSunken
    pic.BorderStyle = fmBorderStyleSingle
    pic.SpecialEffect = effect
    Debug.Print pic.SpecialEffect, pic.BorderStyle
    pic.BorderStyle = fmBorderStyleSingle
    Debug.Print pic.SpecialEffect, pic.BorderStyle
    On Error Resume Next
    pic.SpecialEffect = 5
    Debug.Print Err.Number, pic.SpecialEffect, pic.BorderStyle
    On Error GoTo 0
    Debug.Print pic.AutoSize
    pic.AutoSize = True
    Debug.Print pic.AutoSize, pic.Width, pic.Height
    pic.Width = 80
    Debug.Print pic.AutoSize, pic.Width
    pic.AutoSize = False
    Debug.Print pic.AutoSize, pic.Width
End Sub
"#;
        let result = crate::vba_host::WorkbookMacro::load(source)
            .unwrap()
            .invoke_form(&mut document, sheet, "ConfigureImage", &mut form, &mut true)
            .unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "15786192\t2113696\t0\t1",
                "False",
                "True",
                "255\t1\t0",
                "Image\t1\t1",
                "380\t1",
                "2\t0",
                "0\t1",
                "380\t0\t1",
                "False",
                "True\t1.5\t0.75",
                "True\t80",
                "False\t80"
            ]
        );
        let source = r#"
Sub AssignPicture()
    Dim btn As MSForms.CommandButton
    Set btn = Me.Controls.Add("Forms.CommandButton.1", "Preview")
    Debug.Print btn.PicturePosition
    Set btn.Picture = Me.Controls("Logo").Picture
    btn.PicturePosition = fmPicturePositionLeftCenter
    Debug.Print btn.PicturePosition, btn.Picture.Width = Me.Controls("Logo").Picture.Width
    On Error Resume Next
    btn.PicturePosition = 13
    Debug.Print Err.Number, btn.PicturePosition
    On Error GoTo 0
    Set btn.Picture = Nothing
    Debug.Print btn.Picture Is Nothing
End Sub
"#;
        let result = crate::vba_host::WorkbookMacro::load(source)
            .unwrap()
            .invoke_form(&mut document, sheet, "AssignPicture", &mut form, &mut true)
            .unwrap();
        assert_eq!(result.immediate_output, ["7", "1\tTrue", "380\t1", "True"]);
        let reopened = design.instantiate("PictureForm", &objects).unwrap();
        let saved = reopened.controls[0].picture.as_ref().unwrap();
        assert_eq!(
            (saved.back_color, saved.border_color),
            (0x00f0_e0d0, 0x0020_40a0)
        );
        assert!(saved.bordered && !saved.opaque);
        assert_eq!(
            (saved.alignment, saved.size_mode, saved.pixel_size),
            (4, 3, (2, 1))
        );
    }
}
