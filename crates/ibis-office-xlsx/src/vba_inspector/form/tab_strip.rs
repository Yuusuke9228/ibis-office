// SPDX-License-Identifier: AGPL-3.0-only

use crate::vba_host::{ControlKind, FormTab, FormTabStrip};

use super::{ControlRendering, Reader, invalid, to_points};

const FIELDS: [usize; 25] = [
    4, 4, 4, 0, 0, 4, 1, 0, 4, 4, 0, 4, 4, 0, 0, 4, 0, 4, 4, 0, 4, 4, 4, 4, 2,
];
const MAX_TABS: usize = 1024;

pub(super) fn new_control(
    size: [u8; 8],
    captions: [&str; 2],
    names: [&str; 2],
) -> Result<Vec<u8>, String> {
    // Store both captions and names, followed by TextProps and one
    // visible/enabled flag record for each tab.
    let mask = 1u32 | (1 << 4) | (1 << 5) | (1 << 17) | (1 << 19) | (1 << 20) | (1 << 22);
    let captions = encode_tab_strings(captions);
    let encoded_names = encode_tab_strings(names);
    let count = names.len() as u32;
    let mut body = Vec::new();
    for field in [
        mask,
        0,
        captions.len() as u32,
        encoded_names.len() as u32,
        count,
        count,
    ] {
        body.extend(field.to_le_bytes());
    }
    body.extend(size);
    body.extend(captions);
    body.extend(encoded_names);
    let mut object = super::persisted_record(0x0200, &body)?;
    object.extend(super::persisted_record(0x0200, &[0; 4])?);
    for _ in names {
        object.extend(3u32.to_le_bytes());
    }
    Ok(object)
}

fn encode_tab_strings(values: [&str; 2]) -> Vec<u8> {
    let mut strings = Vec::new();
    for value in values {
        strings.extend((0x8000_0000 | value.len() as u32).to_le_bytes());
        strings.extend(value.bytes());
        strings.resize(strings.len().next_multiple_of(4), 0);
    }
    strings
}

fn read_data_block<'a>(
    stream: &mut Reader<'a>,
) -> Result<(Reader<'a>, u32, [u32; FIELDS.len()]), String> {
    let mut record = stream.record(0x0200)?;
    let (mask, fields) = record.fields(&FIELDS)?;
    if mask & ((1 << 4) | (1 << 19)) != ((1 << 4) | (1 << 19))
        || mask & ((1 << 3) | (1 << 7) | (1 << 14) | (1 << 16)) != 0
    {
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

pub(super) fn read(bytes: &[u8]) -> Result<(ControlRendering, FormTabStrip), String> {
    let mut stream = Reader::new(bytes);
    let (mut record, mask, fields) = read_data_block(&mut stream)?;
    let width = to_points(record.word(4)?);
    let height = to_points(record.word(4)?);
    let captions = strings(record.take(fields[5] as usize)?)?;
    let mut property_strings = |index: usize| {
        if mask & (1 << index) == 0 {
            return Ok(vec![String::new(); captions.len()]);
        }
        let values = strings(record.take(fields[index] as usize)?)?;
        if values.len() != captions.len() {
            return Err(invalid());
        }
        Ok(values)
    };
    let tooltip = property_strings(15)?;
    let names = property_strings(17)?;
    let tags = property_strings(21)?;
    let accelerators = property_strings(23)?;
    if record.cursor != record.bytes.len() {
        return Err(invalid());
    }
    if mask & (1 << 24) != 0 {
        if fields[24] != 0xffff {
            return Err(invalid());
        }
        stream.skip_picture()?;
    }
    stream.record(0x0200)?;
    if mask & (1 << 22) != 0 && fields[22] as usize != captions.len() {
        return Err(invalid());
    }
    let items = captions
        .into_iter()
        .zip(names)
        .zip(tooltip)
        .zip(tags)
        .zip(accelerators)
        .enumerate()
        .map(|(id, ((((caption, name), tooltip), tag), accelerator))| {
            let flags = if mask & (1 << 22) != 0 {
                stream.packed_word(4)?
            } else {
                3
            };
            if flags > 3 {
                return Err(invalid());
            }
            Ok(FormTab {
                id: id as u32,
                created_at_runtime: false,
                name,
                caption,
                tooltip,
                tag,
                accelerator,
                page: None,
                enabled: flags & 2 != 0,
                visible: flags & 1 != 0,
            })
        })
        .collect::<Result<Vec<_>, String>>()?;
    let selected = if mask & 1 != 0 { fields[0] as i32 } else { -1 };
    if selected < -1 || i64::from(selected) >= items.len() as i64 || fields[8] > 3 || fields[9] > 2
    {
        return Err(invalid());
    }
    let enabled = mask & (1 << 18) == 0 || fields[18] & 2 != 0;
    Ok((
        (
            ControlKind::TabStrip,
            String::new(),
            String::new(),
            width,
            height,
            enabled,
            String::new(),
        ),
        FormTabStrip {
            next_id: items.len() as u32,
            items,
            selected,
            orientation: fields[8] as u8,
            multi_row: mask & (1 << 10) != 0,
            style: fields[9] as u8,
            fixed_width: to_points(fields[11]),
            fixed_height: to_points(fields[12]),
        },
    ))
}

fn strings(bytes: &[u8]) -> Result<Vec<String>, String> {
    let mut reader = Reader::new(bytes);
    let mut strings = Vec::new();
    while reader.cursor < bytes.len() {
        if strings.len() == MAX_TABS {
            return Err(invalid());
        }
        let length = reader.word(4)?;
        let bytes = if length & 0x8000_0000 == 0 {
            length
                .checked_mul(2)
                .filter(|&value| value < 0x8000_0000)
                .ok_or_else(invalid)?
        } else {
            length
        };
        strings.push(reader.string(bytes)?);
    }
    Ok(strings)
}

#[cfg(test)]
mod tests {
    #[test]
    fn reads_both_encodings_and_keeps_tab_flags_in_stream_order() {
        let mut record = Vec::new();
        let mask: u32 = 1 | 1 << 4 | 1 << 5 | 1 << 8 | 1 << 19 | 1 << 22;
        for field in [mask, 1, 16, 2, 2, 5080, 2540] {
            record.extend(field.to_le_bytes());
        }
        record.extend(0x8000_0002u32.to_le_bytes());
        record.extend([b'A', b'B', 0, 0]);
        record.extend(1u32.to_le_bytes());
        record.extend([0xe5, 0x65, 0, 0]);
        let mut bytes = vec![0, 2];
        bytes.extend((record.len() as u16).to_le_bytes());
        bytes.extend(record);
        bytes.extend([0, 2, 4, 0, 0, 0, 0, 0]);
        bytes.extend(3u32.to_le_bytes());
        bytes.extend(1u32.to_le_bytes());
        let (rendered, tabs) = super::read(&bytes).unwrap();
        assert_eq!((rendered.3, rendered.4, rendered.5), (144., 72., true));
        assert_eq!(tabs.selected, 1);
        assert_eq!(tabs.orientation, 2);
        assert_eq!(tabs.items[0].caption, "AB");
        assert!(tabs.items[0].visible && tabs.items[0].enabled);
        assert_eq!(tabs.items[1].caption, "日");
        assert!(tabs.items[1].visible && !tabs.items[1].enabled);
        assert!(super::read(&bytes[..bytes.len() - 1]).is_err());
        bytes[8..12].copy_from_slice(&2u32.to_le_bytes());
        assert!(super::read(&bytes).is_err());
    }
}
