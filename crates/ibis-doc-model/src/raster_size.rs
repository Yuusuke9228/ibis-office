// SPDX-License-Identifier: AGPL-3.0-only

/// Natural size of a PNG, JPEG, BMP or TIFF picture in points. Honor absolute
/// resolution metadata, falling back to 96 dpi when it is absent.
pub fn raster_size_points(data: &[u8]) -> Option<(f64, f64)> {
    let (width, height, density) = if data.starts_with(b"\x89PNG\r\n\x1a\n") {
        png_size(data)?
    } else if data.starts_with(&[0xff, 0xd8, 0xff]) {
        jpeg_size(data)?
    } else if data.starts_with(b"BM") {
        bmp_size(data)?
    } else if data.starts_with(b"II*\0") || data.starts_with(b"MM\0*") {
        tiff_size(data)?
    } else {
        return None;
    };
    if width == 0 || height == 0 {
        return None;
    }
    let (x_dpi, y_dpi) = density.unwrap_or((96., 96.));
    Some((
        f64::from(width) * 72. / x_dpi,
        f64::from(height) * 72. / y_dpi,
    ))
}

type RasterSize = (u32, u32, Option<(f64, f64)>);

fn png_size(data: &[u8]) -> Option<RasterSize> {
    if data.get(8..16)? != b"\0\0\0\x0dIHDR" {
        return None;
    }
    let width = u32::from_be_bytes(data.get(16..20)?.try_into().ok()?);
    let height = u32::from_be_bytes(data.get(20..24)?.try_into().ok()?);
    let mut chunks = data.get(33..)?;
    let mut density = None;
    while let Some(header) = chunks.get(..8) {
        let length = u32::from_be_bytes(header[..4].try_into().ok()?) as usize;
        let count = length.checked_add(12)?;
        let Some(chunk) = chunks.get(..count) else {
            break;
        };
        match &header[4..8] {
            b"pHYs" if length == 9 && chunk[16] == 1 => {
                let x = u32::from_be_bytes(chunk[8..12].try_into().ok()?);
                let y = u32::from_be_bytes(chunk[12..16].try_into().ok()?);
                density = pixels_per_metres(x, y);
                break;
            }
            b"IDAT" | b"IEND" => break,
            _ => chunks = &chunks[count..],
        }
    }
    Some((width, height, density))
}

fn jpeg_size(data: &[u8]) -> Option<RasterSize> {
    let mut segments = data.get(2..)?;
    let mut density = None;
    let mut exif_density = None;
    while segments.first() == Some(&0xff) {
        let start = segments.iter().position(|&byte| byte != 0xff)?;
        let marker = segments[start];
        segments = &segments[start + 1..];
        if matches!(marker, 0xd9 | 0xda) {
            break;
        }
        if matches!(marker, 0x01 | 0xd0..=0xd7) {
            continue;
        }
        let length = usize::from(u16::from_be_bytes(segments.get(..2)?.try_into().ok()?));
        let segment = segments.get(2..length)?;
        if marker == 0xe0 && segment.starts_with(b"JFIF\0") && segment.len() >= 12 {
            let units = segment[7];
            let x = f64::from(u16::from_be_bytes(segment[8..10].try_into().ok()?));
            let y = f64::from(u16::from_be_bytes(segment[10..12].try_into().ok()?));
            if x > 0. && y > 0. {
                density = match units {
                    1 => Some((x, y)),
                    2 => Some((x * 2.54, y * 2.54)),
                    _ => density,
                };
            }
        }
        if marker == 0xe1
            && let Some(tiff) = segment.strip_prefix(b"Exif\0\0")
        {
            exif_density = tiff_size(tiff)
                .and_then(|(_, _, density)| density)
                .or(exif_density);
        }
        if (0xc0..=0xcf).contains(&marker) && !matches!(marker, 0xc4 | 0xc8 | 0xcc) {
            let height = u16::from_be_bytes(segment.get(1..3)?.try_into().ok()?);
            let width = u16::from_be_bytes(segment.get(3..5)?.try_into().ok()?);
            return Some((width.into(), height.into(), density.or(exif_density)));
        }
        segments = &segments[length..];
    }
    None
}

fn bmp_size(data: &[u8]) -> Option<RasterSize> {
    if u32::from_le_bytes(data.get(14..18)?.try_into().ok()?) < 40 {
        return None;
    }
    let width = i32::from_le_bytes(data.get(18..22)?.try_into().ok()?)
        .try_into()
        .ok()?;
    let height = i32::from_le_bytes(data.get(22..26)?.try_into().ok()?).unsigned_abs();
    let x = i32::from_le_bytes(data.get(38..42)?.try_into().ok()?);
    let y = i32::from_le_bytes(data.get(42..46)?.try_into().ok()?);
    let density = if x > 0 && y > 0 {
        pixels_per_metres(x as u32, y as u32)
    } else {
        None
    };
    Some((width, height, density))
}

fn tiff_size(data: &[u8]) -> Option<RasterSize> {
    let (u16_at, u32_at): (fn([u8; 2]) -> u16, fn([u8; 4]) -> u32) = match data.get(..4)? {
        b"II*\0" => (u16::from_le_bytes, u32::from_le_bytes),
        b"MM\0*" => (u16::from_be_bytes, u32::from_be_bytes),
        _ => return None,
    };
    let offset = u32_at(data.get(4..8)?.try_into().ok()?) as usize;
    let directory = data.get(offset..)?;
    let count = usize::from(u16_at(directory.get(..2)?.try_into().ok()?));
    let entries = directory.get(2..2 + count * 12)?.chunks_exact(12);
    let (mut width, mut height, mut x, mut y) = (0, 0, None, None);
    let mut unit = 2;
    for entry in entries {
        let tag = u16_at(entry[0..2].try_into().ok()?);
        let kind = u16_at(entry[2..4].try_into().ok()?);
        if u32_at(entry[4..8].try_into().ok()?) != 1 {
            continue;
        }
        let raw = u32_at(entry[8..12].try_into().ok()?);
        let short = u16_at(entry[8..10].try_into().ok()?);
        let dimension = match kind {
            3 => u32::from(short),
            4 => raw,
            _ => 0,
        };
        match tag {
            256 => width = dimension,
            257 => height = dimension,
            296 if kind == 3 => unit = short,
            282 | 283 if kind == 5 => {
                let Some(rational) = data.get(raw as usize..).and_then(|value| value.get(..8))
                else {
                    continue;
                };
                let numerator = u32_at(rational[..4].try_into().ok()?);
                let denominator = u32_at(rational[4..].try_into().ok()?);
                if numerator != 0 && denominator != 0 {
                    let resolution = Some(f64::from(numerator) / f64::from(denominator));
                    if tag == 282 {
                        x = resolution;
                    } else {
                        y = resolution;
                    }
                }
            }
            _ => {}
        }
    }
    let density = x.zip(y).and_then(|(x, y)| match unit {
        2 => Some((x, y)),
        3 => Some((x * 2.54, y * 2.54)),
        _ => None,
    });
    Some((width, height, density))
}

fn pixels_per_metres(x: u32, y: u32) -> Option<(f64, f64)> {
    (x > 0 && y > 0).then_some((f64::from(x) * 0.0254, f64::from(y) * 0.0254))
}

#[cfg(test)]
mod tests {
    use super::raster_size_points;

    #[test]
    fn reads_absolute_jfif_density_and_ignores_relative_aspect_units() {
        let mut jpeg = vec![
            0xff, 0xd8, 0xff, 0xe0, 0, 16, b'J', b'F', b'I', b'F', 0, 1, 1, 1, 0, 120, 0, 60, 0, 0,
            0xff, 0xc0, 0, 11, 8, 0, 60, 0, 120, 1, 1, 0x11, 0,
        ];
        assert_eq!(raster_size_points(&jpeg), Some((72., 72.)));
        jpeg[13] = 0;
        assert_eq!(raster_size_points(&jpeg), Some((90., 45.)));
        assert_eq!(raster_size_points(&jpeg[..12]), None);
    }

    #[test]
    fn reads_tiff_and_exif_resolution_units() {
        let mut tiff = b"II*\0\x08\0\0\0\x05\0".to_vec();
        for (tag, field_type, value) in [
            (256_u16, 4_u16, 120_u32),
            (257, 4, 60),
            (282, 5, 74),
            (283, 5, 82),
            (296, 3, 2),
        ] {
            tiff.extend(tag.to_le_bytes());
            tiff.extend(field_type.to_le_bytes());
            tiff.extend(1_u32.to_le_bytes());
            tiff.extend(value.to_le_bytes());
        }
        tiff.extend(0_u32.to_le_bytes());
        for value in [120_u32, 1, 60, 1] {
            tiff.extend(value.to_le_bytes());
        }
        assert_eq!(raster_size_points(&tiff), Some((72., 72.)));
        let length = u16::try_from(tiff.len() + 8).unwrap().to_be_bytes();
        let mut jpeg = vec![0xff, 0xd8, 0xff, 0xe1, length[0], length[1]];
        jpeg.extend(b"Exif\0\0");
        jpeg.extend(&tiff);
        jpeg.extend([0xff, 0xc0, 0, 11, 8, 0, 60, 0, 120, 1, 1, 0x11, 0]);
        assert_eq!(raster_size_points(&jpeg), Some((72., 72.)));
        tiff[66..68].copy_from_slice(&1_u16.to_le_bytes());
        assert_eq!(raster_size_points(&tiff), Some((90., 45.)));
    }

    #[test]
    fn reads_top_down_bmp_density_and_rejects_nonpositive_resolution() {
        let mut bytes = [0_u8; 54];
        bytes[..2].copy_from_slice(b"BM");
        bytes[14..18].copy_from_slice(&40_u32.to_le_bytes());
        bytes[18..22].copy_from_slice(&20_i32.to_le_bytes());
        bytes[22..26].copy_from_slice(&(-10_i32).to_le_bytes());
        bytes[38..42].copy_from_slice(&10_000_i32.to_le_bytes());
        bytes[42..46].copy_from_slice(&5_000_i32.to_le_bytes());
        let (width, height) = raster_size_points(&bytes).unwrap();
        assert!((width - 72_000. / 12_700.).abs() < 1e-12);
        assert_eq!(width, height);
        bytes[38..42].copy_from_slice(&(-1_i32).to_le_bytes());
        assert_eq!(raster_size_points(&bytes), Some((15., 7.5)));
    }
}
