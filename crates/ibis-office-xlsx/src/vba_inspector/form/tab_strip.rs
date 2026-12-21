// SPDX-License-Identifier: AGPL-3.0-only

use crate::vba_host::{ControlKind, FormTab, FormTabStrip, form_tab_accelerator};

use super::{ControlRendering, Reader, invalid, to_points};

const FIELDS: [usize; 25] = [
    4, 4, 4, 0, 0, 4, 1, 0, 4, 4, 0, 4, 4, 0, 0, 4, 0, 4, 4, 0, 4, 4, 4, 4, 2,
];
const MAX_TABS: usize = 1024;
const ITEMS: u32 = 1 << 5;
const STRING_ARRAYS: [usize; 5] = [5, 15, 17, 21, 23];

#[derive(Clone, Copy)]
pub(crate) enum TabFlag {
    Visible,
    Enabled,
}

impl TabFlag {
    fn mask(self) -> u32 {
        match self {
            Self::Visible => 1,
            Self::Enabled => 2,
        }
    }

    pub(crate) fn checked(self, tab: &FormTab) -> bool {
        match self {
            Self::Visible => tab.visible,
            Self::Enabled => tab.enabled,
        }
    }
}

#[derive(Clone, Copy)]
pub(crate) enum TabTextProperty {
    Caption,
    ControlTipText,
    Accelerator,
}

impl TabTextProperty {
    fn field(self) -> usize {
        match self {
            Self::Caption => 5,
            Self::ControlTipText => 15,
            Self::Accelerator => 23,
        }
    }

    pub(crate) fn text(self, tab: &FormTab) -> &str {
        match self {
            Self::Caption => &tab.caption,
            Self::ControlTipText => &tab.tooltip,
            Self::Accelerator => &tab.accelerator,
        }
    }
}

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

fn field_offsets(bytes: &[u8], mask: u32) -> Result<[usize; FIELDS.len()], String> {
    let mut record = Reader::new(bytes);
    record.take(4)?;
    let mut offsets = [0; FIELDS.len()];
    for (index, width) in FIELDS.into_iter().enumerate() {
        if width != 0 && mask & (1 << index) != 0 {
            offsets[index] = record.cursor.next_multiple_of(width);
            record.word(width)?;
        }
    }
    Ok(offsets)
}

pub(super) fn size_offset(bytes: &[u8]) -> Result<usize, String> {
    let (mut record, _, _) = read_data_block(&mut Reader::new(bytes))?;
    let offset = 4 + record.cursor;
    record.take(8)?;
    Ok(offset)
}

fn flag_data(bytes: &[u8]) -> Result<Option<(usize, usize)>, String> {
    let mut stream = Reader::new(bytes);
    let (_, mask, fields) = read_data_block(&mut stream)?;
    if mask & (1 << 22) == 0 {
        return Ok(None);
    }
    if mask & (1 << 24) != 0 {
        stream.skip_picture()?;
    }
    stream.record(0x0200)?;
    let offset = stream.cursor;
    let count = usize::try_from(fields[22]).map_err(|_| invalid())?;
    if count > MAX_TABS {
        return Err(invalid());
    }
    stream.take(count * 4)?;
    Ok(Some((offset, count)))
}

pub(super) fn flags_editable(bytes: &[u8]) -> bool {
    flag_data(bytes).ok().flatten().is_some()
}

pub(super) fn set_flag(
    bytes: &[u8],
    index: usize,
    flag: TabFlag,
    value: bool,
) -> Result<Vec<u8>, String> {
    let (_, tabs) = read(bytes)?;
    if index >= tabs.items.len() {
        return Err("The selected UserForm tab is missing".into());
    }
    let (offset, count) = flag_data(bytes)?.ok_or("The TabStrip has no saved tab flags")?;
    if count != tabs.items.len() {
        return Err(invalid());
    }
    let offset = offset + index * 4;
    let previous = u32::from_le_bytes(bytes[offset..offset + 4].try_into().unwrap());
    let flags = if value {
        previous | flag.mask()
    } else {
        previous & !flag.mask()
    };
    let mut result = bytes.to_vec();
    result[offset..offset + 4].copy_from_slice(&flags.to_le_bytes());
    Ok(result)
}

pub(super) fn set_text(
    bytes: &[u8],
    index: usize,
    property: TabTextProperty,
    value: &str,
) -> Result<Vec<u8>, String> {
    let value = if matches!(property, TabTextProperty::Accelerator) {
        form_tab_accelerator(value).ok_or("The UserForm tab accelerator is invalid")?
    } else {
        value
    };
    if value.len() > 4096
        || value.contains('\0')
        || matches!(property, TabTextProperty::Caption) && value.contains(['\r', '\n'])
    {
        return Err("The UserForm tab text is invalid or too long".into());
    }
    let (_, tabs) = read(bytes)?;
    let tab = tabs
        .items
        .get(index)
        .ok_or("The selected UserForm tab is missing")?;
    if property.text(tab) == value {
        return Ok(bytes.to_vec());
    }
    let (mut record, mask, fields) = read_data_block(&mut Reader::new(bytes))?;
    record.take(8)?; // Size precedes the string arrays.
    let field = property.field();
    for previous in STRING_ARRAYS.into_iter().take_while(|&item| item < field) {
        record.take(fields[previous] as usize)?;
    }
    let array_start = 4 + record.cursor;
    let (mut changed, end, content) = if mask & (1 << field) != 0 {
        let array = record.take(fields[field] as usize)?;
        let mut strings = Reader::new(array);
        for _ in 0..index {
            tab_string(&mut strings)?;
        }
        let start = array_start + strings.cursor;
        tab_string(&mut strings)?;
        let end = array_start + strings.cursor;
        let item = encode_tab_string(value);
        let mut changed = bytes[..start].to_vec();
        let field_offset = 4 + field_offsets(record.bytes, mask)?[field];
        let length = array.len() - (end - start) + item.len();
        changed[field_offset..field_offset + 4].copy_from_slice(&(length as u32).to_le_bytes());
        (changed, end, item)
    } else {
        let mut data = Reader::new(record.bytes);
        data.take(4)?;
        for (previous, &width) in FIELDS[..field].iter().enumerate() {
            if width != 0 && mask & (1 << previous) != 0 {
                data.word(width)?;
            }
        }
        // The omitted field is a four-byte array length. Inserting it at
        // its aligned slot preserves alignment and padding of later fields.
        let offset = 4 + data.cursor.next_multiple_of(4);
        let content: Vec<_> = (0..tabs.items.len())
            .flat_map(|item| encode_tab_string(if item == index { value } else { "" }))
            .collect();
        let mut changed = bytes[..array_start].to_vec();
        changed[4..8].copy_from_slice(&(mask | (1 << field)).to_le_bytes());
        changed.splice(offset..offset, (content.len() as u32).to_le_bytes());
        (changed, array_start, content)
    };
    let updated_record_size =
        u16::try_from(record.bytes.len() + changed.len() - end + content.len())
            .map_err(|_| "The edited TabStrip record is too large")?;
    changed[2..4].copy_from_slice(&updated_record_size.to_le_bytes());
    changed.extend(content);
    changed.extend_from_slice(&bytes[end..]);
    if read(&changed)?
        .1
        .items
        .get(index)
        .is_none_or(|tab| property.text(tab) != value)
    {
        return Err(invalid());
    }
    Ok(changed)
}

fn encode_tab_string(value: &str) -> Vec<u8> {
    let mut bytes = (value.encode_utf16().count() as u32).to_le_bytes().to_vec();
    bytes.extend(value.encode_utf16().flat_map(u16::to_le_bytes));
    bytes.resize(bytes.len().next_multiple_of(4), 0);
    bytes
}

pub(super) fn append_tab(bytes: &[u8], name: &str, caption: &str) -> Result<Vec<u8>, String> {
    let (_, before) = read(bytes)?;
    let previous_count = before.items.len();
    if previous_count == MAX_TABS || name.len() > 4096 || caption.len() > 4096 {
        return Err("The UserForm tab limit would be exceeded".into());
    }
    let mut stream = Reader::new(bytes);
    let (mut record, mask, fields) = read_data_block(&mut stream)?;
    if mask & (ITEMS | (1 << 17)) != (ITEMS | (1 << 17)) {
        return Err("The internal TabStrip has no editable caption or name array".into());
    }
    let offsets = field_offsets(record.bytes, mask)?;
    record.take(8)?;
    let mut body = record.bytes[..record.cursor].to_vec();
    for (field, value) in [(5, caption), (15, ""), (17, name), (21, ""), (23, "")] {
        if mask & (1 << field) == 0 {
            continue;
        }
        let array = record.take(fields[field] as usize)?;
        let entry = encode_tab_string(value);
        let length = (array.len() + entry.len()) as u32;
        let offset = offsets[field];
        body[offset..offset + 4].copy_from_slice(&length.to_le_bytes());
        body.extend(array);
        body.extend(entry);
    }
    if record.cursor != record.bytes.len() {
        return Err(invalid());
    }
    for field in [20, 22] {
        if mask & (1 << field) != 0 {
            let count = fields[field].checked_add(1).ok_or_else(invalid)?;
            let offset = offsets[field];
            body[offset..offset + 4].copy_from_slice(&count.to_le_bytes());
        }
    }
    let stream_data = stream.cursor;
    if mask & (1 << 24) != 0 {
        stream.skip_picture()?;
    }
    stream.record(0x0200)?;
    stream.take(fields[22] as usize * 4)?;
    let mut updated = super::persisted_record(0x0200, &body)?;
    updated.extend(&bytes[stream_data..stream.cursor]);
    if mask & (1 << 22) != 0 {
        updated.extend(3u32.to_le_bytes());
    }
    updated.extend(&bytes[stream.cursor..]);
    let (_, after) = read(&updated)?;
    if after.items.len() != previous_count + 1
        || after.items[previous_count].name != name
        || after.items[previous_count].caption != caption
        || after.selected != before.selected
    {
        return Err(invalid());
    }
    Ok(updated)
}

pub(super) fn swap_tabs(bytes: &[u8], first: usize, second: usize) -> Result<Vec<u8>, String> {
    let (_, original) = read(bytes)?;
    if first >= second || second >= original.items.len() {
        return Err(invalid());
    }
    let mut edited = bytes.to_vec();
    let mut stream = Reader::new(bytes);
    let (mut record, mask, fields) = read_data_block(&mut stream)?;
    record.take(8)?;
    for field in STRING_ARRAYS {
        if mask & (1 << field) == 0 {
            continue;
        }
        let offset = 4 + record.cursor;
        let mut strings = Reader::new(record.take(fields[field] as usize)?);
        let mut first_range = None;
        for index in 0..=second {
            let start = offset + strings.cursor;
            tab_string(&mut strings)?;
            let range = start..offset + strings.cursor;
            if index == first {
                first_range = Some(range);
            } else if index == second {
                super::swap_record_ranges(
                    &mut edited,
                    first_range.take().ok_or_else(invalid)?,
                    range,
                );
            }
        }
    }
    let selected = match original.selected {
        index if index == first as i32 => second as i32,
        index if index == second as i32 => first as i32,
        index => index,
    };
    if original.selected != selected {
        // ListIndex is the first field after the version, size and property mask.
        edited[8..12].copy_from_slice(&selected.to_le_bytes());
    }
    if mask & (1 << 24) != 0 {
        stream.skip_picture()?;
    }
    stream.record(0x0200)?;
    if mask & (1 << 22) != 0 {
        let offset = stream.cursor;
        super::swap_record_ranges(
            &mut edited,
            offset + first * 4..offset + first * 4 + 4,
            offset + second * 4..offset + second * 4 + 4,
        );
    }
    let (_, verified) = read(&edited)?;
    if verified.selected != selected || verified.items.len() != original.items.len() {
        return Err(invalid());
    }
    Ok(edited)
}

pub(super) fn remove_tab(bytes: &[u8], index: usize) -> Result<(Vec<u8>, i32), String> {
    let (_, original) = read(bytes)?;
    let previous_count = original.items.len();
    if previous_count <= 1 || index >= previous_count {
        return Err(invalid());
    }
    let selected = match original.selected {
        selected if selected == index as i32 => index.min(previous_count - 2) as i32,
        selected if selected > index as i32 => selected - 1,
        selected => selected,
    };
    let mut stream = Reader::new(bytes);
    let (mut record, mask, fields) = read_data_block(&mut stream)?;
    let offsets = field_offsets(record.bytes, mask)?;
    record.take(8)?;
    let mut body = record.bytes[..record.cursor].to_vec();
    for field in STRING_ARRAYS {
        if mask & (1 << field) == 0 {
            continue;
        }
        let array = record.take(fields[field] as usize)?;
        let mut entries = Reader::new(array);
        for _ in 0..index {
            tab_string(&mut entries)?;
        }
        let start = entries.cursor;
        tab_string(&mut entries)?;
        let end = entries.cursor;
        let length = (array.len() - (end - start)) as u32;
        let offset = offsets[field];
        body[offset..offset + 4].copy_from_slice(&length.to_le_bytes());
        body.extend_from_slice(&array[..start]);
        body.extend_from_slice(&array[end..]);
    }
    if selected != original.selected {
        body[offsets[0]..offsets[0] + 4].copy_from_slice(&selected.to_le_bytes());
    }
    let stream_data = stream.cursor;
    let skip_flag = if mask & (1 << 22) != 0 {
        let count = fields[22].checked_sub(1).ok_or_else(invalid)?;
        body[offsets[22]..offsets[22] + 4].copy_from_slice(&count.to_le_bytes());
        if mask & (1 << 24) != 0 {
            stream.skip_picture()?;
        }
        stream.record(0x0200)?;
        Some(stream.cursor + index * 4)
    } else {
        None
    };
    let mut edited = super::persisted_record(0x0200, &body)?;
    if let Some(flag) = skip_flag {
        edited.extend_from_slice(&bytes[stream_data..flag]);
        edited.extend_from_slice(&bytes[flag + 4..]);
    } else {
        edited.extend_from_slice(&bytes[stream_data..]);
    }
    let (_, after) = read(&edited)?;
    if after.items.len() + 1 != previous_count || after.selected != selected {
        return Err(invalid());
    }
    Ok((edited, selected))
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
                transition_effect: 0,
                transition_period: 0,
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
        strings.push(tab_string(&mut reader)?);
    }
    Ok(strings)
}

fn tab_string(reader: &mut Reader<'_>) -> Result<String, String> {
    let length = reader.word(4)?;
    let bytes = if length & 0x8000_0000 == 0 {
        length
            .checked_mul(2)
            .filter(|&value| value < 0x8000_0000)
            .ok_or_else(invalid)?
    } else {
        length
    };
    reader.string(bytes)
}

#[cfg(test)]
mod tests {
    #[test]
    fn appends_a_tab_and_preserves_other_tab_properties_and_stream_data() {
        use super::*;

        let mut original = new_control(
            super::super::encode_size(144., 90.).unwrap(),
            ["First", "Second"],
            ["Original1", "Original2"],
        )
        .unwrap();
        let mut stream = Reader::new(&original);
        let (mut record, mask, fields) = read_data_block(&mut stream).unwrap();
        let extras_start = record.cursor;
        record
            .take(8 + fields[5] as usize + fields[17] as usize)
            .unwrap();
        let mut body = (mask | (1 << 15) | (1 << 21) | (1 << 23))
            .to_le_bytes()
            .to_vec();
        let tips: Vec<u8> = ["First tip", "Second tip"]
            .into_iter()
            .flat_map(encode_tab_string)
            .collect();
        let tags: Vec<u8> = ["First tag", "Second tag"]
            .into_iter()
            .flat_map(encode_tab_string)
            .collect();
        let keys: Vec<u8> = ["A", "B"].into_iter().flat_map(encode_tab_string).collect();
        for field in [
            1,
            fields[5],
            tips.len() as u32,
            fields[17],
            5,
            tags.len() as u32,
            2,
            keys.len() as u32,
        ] {
            body.extend(field.to_le_bytes());
        }
        body.extend(&record.bytes[extras_start..extras_start + 8 + fields[5] as usize]);
        body.extend(tips);
        body.extend(&record.bytes[record.cursor - fields[17] as usize..record.cursor]);
        body.extend(tags);
        body.extend(keys);
        let end = stream.cursor;
        original.splice(
            ..end,
            super::super::persisted_record(0x0200, &body).unwrap(),
        );
        let end = original.len();
        original[end - 8..end - 4].copy_from_slice(&1u32.to_le_bytes());
        original.extend([0x7f, 0x82]);

        let updated = append_tab(&original, "Tab3", "明細 🙂").unwrap();
        let (_, after) = read(&updated).unwrap();
        assert_eq!(after.selected, 1);
        let (first, second, last) = (&after.items[0], &after.items[1], &after.items[2]);
        assert_eq!(
            (
                &*first.name,
                &*first.caption,
                &*first.tooltip,
                &*first.tag,
                &*first.accelerator
            ),
            ("Original1", "First", "First tip", "First tag", "A")
        );
        assert!(first.visible && !first.enabled);
        assert_eq!(
            (
                &*second.name,
                &*second.caption,
                &*second.tooltip,
                &*second.tag,
                &*second.accelerator
            ),
            ("Original2", "Second", "Second tip", "Second tag", "B")
        );
        assert!(second.visible && second.enabled);
        assert_eq!(
            (
                &*last.name,
                &*last.caption,
                &*last.tooltip,
                &*last.tag,
                &*last.accelerator
            ),
            ("Tab3", "明細 🙂", "", "", "")
        );
        assert!(last.visible && last.enabled);
        let (_, _, fields) = read_data_block(&mut Reader::new(&updated)).unwrap();
        assert_eq!((fields[20], fields[22]), (6, 3));
        assert!(updated.ends_with(&[0x7f, 0x82]));
        let reordered = swap_tabs(&updated, 0, 1).unwrap();
        let (_, tabs) = read(&reordered).unwrap();
        assert_eq!(tabs.selected, 0);
        assert_eq!(tabs.items[0].name, "Original2");
        assert_eq!(tabs.items[0].tag, "Second tag");
        assert!(tabs.items[0].enabled);
        assert_eq!(tabs.items[1].caption, "First");
        assert_eq!(tabs.items[1].tooltip, "First tip");
        assert_eq!(tabs.items[1].accelerator, "A");
        assert!(!tabs.items[1].enabled);
        assert_eq!(swap_tabs(&reordered, 0, 1).unwrap(), updated);
        let (removed, selected) = remove_tab(&updated, 1).unwrap();
        let (_, retained) = read(&removed).unwrap();
        assert_eq!(selected, 1);
        assert_eq!(retained.items[0].tooltip, "First tip");
        assert!(!retained.items[0].enabled);
        assert_eq!(retained.items[1].caption, "明細 🙂");
        assert!(retained.items[1].enabled);
        assert!(removed.ends_with(&[0x7f, 0x82]));
        assert_eq!(
            read_data_block(&mut Reader::new(&removed)).unwrap().2[20],
            6
        );
        let (last, selected) = remove_tab(&removed, 0).unwrap();
        assert_eq!(selected, 0);
        assert!(remove_tab(&last, 0).is_err());
    }

    #[test]
    fn changes_one_tab_caption_while_preserving_names_selection_and_flags() {
        use super::*;
        let set_caption = |bytes: &[u8], index, text: &str| {
            set_text(bytes, index, TabTextProperty::Caption, text)
        };
        let original = new_control(
            super::super::encode_size(144., 90.).unwrap(),
            ["First", "Second"],
            ["Original1", "Original2"],
        )
        .unwrap();
        assert!(set_caption(&original, 2, "Missing tab").is_err());
        assert!(set_caption(&original, 0, "NUL\0").is_err());
        assert_eq!(set_caption(&original, 0, "First").unwrap(), original);
        let result = set_caption(&original, 1, "明細 🙂").unwrap();
        let (_, tabs) = read(&result).unwrap();
        assert_eq!(tabs.selected, 0);
        assert_eq!(tabs.items[0].caption, "First");
        assert_eq!(tabs.items[1].caption, "明細 🙂");
        for (tab, name) in tabs.items.iter().zip(["Original1", "Original2"]) {
            assert_eq!(tab.name, name);
            assert!(tab.visible && tab.enabled);
        }
        let outside_caption = |bytes: &[u8]| {
            let (mut record, _, fields) = read_data_block(&mut Reader::new(bytes)).unwrap();
            record.take(8).unwrap();
            let first = record.cursor;
            tab_string(&mut record).unwrap();
            let second = record.cursor;
            let mut preserved = record.bytes[first..second].to_vec();
            preserved.extend(&bytes[first + fields[5] as usize + 4..]);
            preserved
        };
        assert_eq!(outside_caption(&original), outside_caption(&result));
        let cleared = set_caption(&result, 1, "").unwrap();
        assert!(read(&cleared).unwrap().1.items[1].caption.is_empty());
    }

    #[test]
    fn adds_then_updates_one_tab_control_tip_and_keeps_other_bytes() {
        use super::*;

        let mut original = new_control([0; 8], ["First", "Second"], ["One", "Two"]).unwrap();
        original.extend([0x7f, 0x82]);
        let property = TabTextProperty::ControlTipText;
        assert_eq!(set_text(&original, 1, property, "").unwrap(), original);
        assert!(set_text(&original, 2, property, "Missing tab").is_err());
        let updated = set_text(&original, 1, property, "Nästa\n詳細 🙂").unwrap();
        let revised = set_text(&updated, 0, property, "First tip").unwrap();
        let (_, tabs) = read(&revised).unwrap();
        assert_eq!(tabs.items[0].tooltip, "First tip");
        assert_eq!(tabs.items[1].tooltip, "Nästa\n詳細 🙂");
        let cleared = set_text(&revised, 0, property, "").unwrap();
        assert_eq!(cleared, updated);

        let (mut record, mask, fields) = read_data_block(&mut Reader::new(&updated)).unwrap();
        let length_offset = 4 + field_offsets(record.bytes, mask).unwrap()[15];
        record.take(8 + fields[5] as usize).unwrap();
        let array_offset = 4 + record.cursor;
        let mut without_tooltips = updated;
        without_tooltips.drain(array_offset..array_offset + fields[15] as usize);
        without_tooltips.drain(length_offset..length_offset + 4);
        without_tooltips[..8].copy_from_slice(&original[..8]);
        assert_eq!(without_tooltips, original);
    }

    #[test]
    fn changes_only_the_selected_tab_flag_bits() {
        use super::*;

        let mut original = new_control([0; 8], ["First", "Second"], ["One", "Two"]).unwrap();
        original.extend([0x7f, 0x82]);
        let (offset, count) = flag_data(&original).unwrap().unwrap();
        assert_eq!(count, 2);
        let hidden = set_flag(&original, 1, TabFlag::Visible, false).unwrap();
        let disabled = set_flag(&hidden, 1, TabFlag::Enabled, false).unwrap();
        assert_eq!(disabled[offset + 4], 0);
        assert_eq!(hidden[offset + 4], 2);
        assert_eq!(hidden[..offset + 4], original[..offset + 4]);
        assert_eq!(hidden[offset + 5..], original[offset + 5..]);
        assert_eq!(
            set_flag(&disabled, 1, TabFlag::Enabled, true).unwrap(),
            hidden
        );
        assert_eq!(
            set_flag(&hidden, 1, TabFlag::Visible, true).unwrap(),
            original
        );
        assert!(set_flag(&original, 2, TabFlag::Enabled, false).is_err());
        assert!(flag_data(&original[..offset + 4]).is_err());
    }

    #[test]
    fn saves_and_clears_one_accelerator_as_a_single_character() {
        use super::*;

        let original = new_control([0; 8], ["First", "Second"], ["One", "Two"]).unwrap();
        let property = TabTextProperty::Accelerator;
        assert!(set_text(&original, 0, property, "\n").is_err());
        let first = set_text(&original, 0, property, "Ωmega").unwrap();
        let second = set_text(&first, 1, property, "S").unwrap();
        let (_, tabs) = read(&second).unwrap();
        assert_eq!(tabs.items[0].accelerator, "Ω");
        assert_eq!(tabs.items[1].accelerator, "S");
        assert_eq!(set_text(&second, 1, property, "").unwrap(), first);
    }

    #[test]
    #[ignore = "requires IBIS_VBA_MULTIPAGE_NATIVE_FIXTURE with native TabStrip1 and MultiPage1"]
    fn edits_excel_authored_tab_and_page_properties_without_replacing_other_streams() {
        use super::super::super::{MAX_PROJECT_BYTES, inspect_project, read_stream, writer};
        use super::super::{ControlEdit, TabPropertyEdit, TabTarget, named_site};
        use super::{TabFlag, TabTextProperty};
        use std::{io::Cursor, path::Path};
        let path = std::env::var_os("IBIS_VBA_MULTIPAGE_NATIVE_FIXTURE").unwrap();
        let book = ibis_formats::open(std::fs::read(path).unwrap()).unwrap();
        let mut project = book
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
        let (index, multi_page) = named_site(&design.sites, "MultiPage1").unwrap();
        let page_id = design
            .editable_pages(index)
            .into_iter()
            .find(|(_, name)| *name == "Page2")
            .unwrap()
            .0;
        let page_storage = Path::new("/UserForm1").join(format!("i{:02}", multi_page.id));
        for (target, storage, caption) in [
            (
                TabTarget::TabStrip {
                    site: "TabStrip1".into(),
                    tab: 1,
                },
                Path::new("/UserForm1").to_owned(),
                "売上明細",
            ),
            (
                TabTarget::Page {
                    multi_page: "MultiPage1".into(),
                    page_id,
                },
                page_storage,
                "確認 🙂",
            ),
        ] {
            let edited = writer::edit_form_controls(
                project.clone(),
                "UserForm1",
                &ControlEdit::TabProperty {
                    target: target.clone(),
                    edit: TabPropertyEdit::Text(TabTextProperty::Caption, caption.into()),
                },
            )
            .unwrap();
            let tip = format!("選択: {caption}");
            let edited = writer::edit_form_controls(
                edited,
                "UserForm1",
                &ControlEdit::TabProperty {
                    target: target.clone(),
                    edit: TabPropertyEdit::Text(TabTextProperty::ControlTipText, tip.clone()),
                },
            )
            .unwrap();
            let edited = writer::edit_form_controls(
                edited,
                "UserForm1",
                &ControlEdit::TabProperty {
                    target: target.clone(),
                    edit: TabPropertyEdit::Flag(TabFlag::Enabled, false),
                },
            )
            .unwrap();
            let edited = writer::edit_form_controls(
                edited,
                "UserForm1",
                &ControlEdit::TabProperty {
                    target: target.clone(),
                    edit: TabPropertyEdit::Text(
                        TabTextProperty::Accelerator,
                        "Tab mnemonic".into(),
                    ),
                },
            )
            .unwrap();
            let mut before = cfb::CompoundFile::open(Cursor::new(project)).unwrap();
            let mut after = cfb::CompoundFile::open(Cursor::new(edited.clone())).unwrap();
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
                if path != storage.join("f") && path != storage.join("o") {
                    assert_eq!(
                        read_stream(&mut before, &path, MAX_PROJECT_BYTES).unwrap(),
                        read_stream(&mut after, &path, MAX_PROJECT_BYTES).unwrap(),
                        "{}",
                        path.display(),
                    );
                }
            }
            let modules = inspect_project(edited.clone()).unwrap();
            let module = modules
                .iter()
                .find(|module| module.name == "UserForm1")
                .unwrap();
            let design = module.design.as_ref().unwrap().as_ref().unwrap();
            match target {
                TabTarget::TabStrip { site, tab } => {
                    let (index, _) = named_site(&design.sites, &site).unwrap();
                    let tabs =
                        design.tab_strip_items(module.form_objects.as_deref().unwrap(), index);
                    assert_eq!(tabs[tab].caption, caption);
                    assert_eq!(tabs[tab].tooltip, tip);
                    assert_eq!(tabs[tab].accelerator, "T");
                    assert!(!tabs[tab].enabled);
                }
                TabTarget::Page {
                    multi_page,
                    page_id,
                } => {
                    let (index, _) = named_site(&design.sites, &multi_page).unwrap();
                    let tab = design.page_tab(index, page_id).unwrap();
                    assert_eq!(tab.caption, caption);
                    assert_eq!(tab.tooltip, tip);
                    assert_eq!(tab.accelerator, "T");
                    assert!(!tab.enabled);
                    assert!(design.editable_pages(index).contains(&(page_id, "Page2")));
                }
            }
            project = edited;
        }
    }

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
