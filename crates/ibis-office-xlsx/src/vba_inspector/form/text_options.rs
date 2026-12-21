// SPDX-License-Identifier: AGPL-3.0-only

use super::{
    MORPH_AUTO_TAB, MORPH_COLUMN_HEADS, MORPH_DEFAULT_FLAGS, MORPH_ENTER_KEY, MORPH_MULTI_LINE,
    MORPH_TAB_KEY, MORPH_WORD_WRAP, Reader, invalid, read_morph_fields,
};

const LOCKED: u32 = 1 << 2;
const MATCH_REQUIRED: u32 = 1 << 12;
const LINE_FLAGS: u32 = MORPH_ENTER_KEY | MORPH_MULTI_LINE | MORPH_TAB_KEY | MORPH_WORD_WRAP;

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(in crate::vba_inspector) struct LineOptions {
    pub multiline: bool,
    pub enter_key_behavior: bool,
    pub tab_key_behavior: bool,
    pub word_wrap: bool,
}

impl LineOptions {
    fn from_flags(flags: u32) -> Self {
        Self {
            multiline: flags & MORPH_MULTI_LINE != 0,
            enter_key_behavior: flags & MORPH_ENTER_KEY != 0,
            tab_key_behavior: flags & MORPH_TAB_KEY != 0,
            word_wrap: flags & MORPH_WORD_WRAP != 0,
        }
    }

    fn flags(self) -> u32 {
        (u32::from(self.multiline) * MORPH_MULTI_LINE)
            | (u32::from(self.enter_key_behavior) * MORPH_ENTER_KEY)
            | (u32::from(self.tab_key_behavior) * MORPH_TAB_KEY)
            | (u32::from(self.word_wrap) * MORPH_WORD_WRAP)
    }
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(in crate::vba_inspector) struct TextOptions {
    pub locked: bool,
    pub auto_tab: bool,
    pub maximum_length: i32,
    pub match_required: Option<bool>,
    pub line: Option<LineOptions>,
}

pub(super) fn read(bytes: &[u8], kind: u16) -> Result<TextOptions, String> {
    if !matches!(kind, 23 | 25) {
        return Err("The control does not have persisted text input options".into());
    }
    let mut object = Reader::new(bytes);
    let mut record = object.record(0x0200)?;
    let (mask, _, properties) = read_morph_fields(&mut record)?;
    let flags = if mask & 1 != 0 {
        properties[0]
    } else {
        MORPH_DEFAULT_FLAGS
    };
    Ok(TextOptions {
        locked: flags & LOCKED != 0,
        auto_tab: flags & MORPH_AUTO_TAB != 0,
        maximum_length: i32::try_from(properties[3]).map_err(|_| invalid())?,
        match_required: (kind == 25).then_some(flags & MATCH_REQUIRED != 0),
        line: (kind == 23).then(|| LineOptions::from_flags(flags)),
    })
}

pub(super) fn write(bytes: &[u8], kind: u16, options: TextOptions) -> Result<Vec<u8>, String> {
    let previous = read(bytes, kind)?;
    if options.maximum_length < 0
        || options.match_required.is_some() != (kind == 25)
        || options.line.is_some() != (kind == 23)
    {
        return Err("Invalid UserForm text input options".into());
    }
    if previous == options {
        return Ok(bytes.to_vec());
    }
    let mut object = Reader::new(bytes);
    let mut record = object.record(0x0200)?;
    let (mask, _, properties) = read_morph_fields(&mut record)?;
    let flags = if mask & 1 != 0 {
        properties[0]
    } else {
        MORPH_DEFAULT_FLAGS
    };
    let mut new_flags = (flags & !LOCKED) | u32::from(options.locked) * LOCKED;
    new_flags = (new_flags & !MORPH_AUTO_TAB) | u32::from(options.auto_tab) * MORPH_AUTO_TAB;
    if let Some(required) = options.match_required {
        new_flags = (new_flags & !MATCH_REQUIRED) | u32::from(required) * MATCH_REQUIRED;
    }

    if let Some(line) = options.line {
        new_flags = (new_flags & !LINE_FLAGS) | line.flags();
    }

    let edited = write_dwords(
        bytes,
        mask,
        object.cursor,
        &[
            (3, properties[3], options.maximum_length as u32, 0),
            (0, flags, new_flags, MORPH_DEFAULT_FLAGS),
        ],
    )?;
    if read(&edited, kind)? != options {
        return Err(invalid());
    }
    Ok(edited)
}

pub(super) fn column_heads(bytes: &[u8]) -> Result<bool, String> {
    let mut stream = Reader::new(bytes);
    let (mask, _, properties) = read_morph_fields(&mut stream.record(0x0200)?)?;
    Ok(mask & 1 != 0 && properties[0] & MORPH_COLUMN_HEADS != 0)
}

pub(super) fn write_column_heads(bytes: &[u8], enabled: bool) -> Result<Vec<u8>, String> {
    let mut stream = Reader::new(bytes);
    let (mask, _, properties) = read_morph_fields(&mut stream.record(0x0200)?)?;
    let flags = if mask & 1 != 0 {
        properties[0]
    } else {
        MORPH_DEFAULT_FLAGS
    };
    let next = (flags & !MORPH_COLUMN_HEADS) | if enabled { MORPH_COLUMN_HEADS } else { 0 };
    write_dwords(
        bytes,
        mask,
        stream.cursor,
        &[(0, flags, next, MORPH_DEFAULT_FLAGS)],
    )
}

fn write_dwords(
    bytes: &[u8],
    mask: u32,
    record_end: usize,
    fields: &[(usize, u32, u32, u32)],
) -> Result<Vec<u8>, String> {
    let mut edited = bytes.to_vec();
    let mut new_mask = mask;
    // Both fields are DWORDs before the first mixed-size property. Replacing
    // from right to left leaves every untouched field and its padding intact.
    for &(bit, previous, value, default) in fields {
        if previous == value {
            continue;
        }
        let present = mask & (1 << bit) != 0;
        let offset = 12 + 4 * (mask & ((1 << bit) - 1)).count_ones() as usize;
        let previous_width = usize::from(present) * 4;
        let width = usize::from(value != default) * 4;
        new_mask = (new_mask & !(1 << bit)) | (u32::from(width != 0) << bit);
        edited.splice(
            offset..offset + previous_width,
            value.to_le_bytes()[..width].iter().copied(),
        );
    }
    let unchanged_tail = bytes.len() - record_end;
    let length = u16::try_from(edited.len() - unchanged_tail - 4).map_err(|_| invalid())?;
    edited[2..4].copy_from_slice(&length.to_le_bytes());
    edited[4..8].copy_from_slice(&new_mask.to_le_bytes());
    Ok(edited)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn inserts_and_removes_dwords_without_changing_padding_or_unknown_suffix() {
        let mut body = ((1u32 << 4) | (1 << 6) | (1 << 8)).to_le_bytes().to_vec();
        body.extend([0; 4]);
        body.extend([1, 3, 0xab, 0xcd]); // BorderStyle, DisplayStyle, and padding.
        body.extend([0xa4, 0x12, 0, 0, 0x7b, 2, 0, 0]); // Size.
        let mut original = super::super::persisted_record(0x0200, &body).unwrap();
        original.extend([0xfe, 0xed, 0xbb]);
        let defaults = read(&original, 25).unwrap();
        let edit = TextOptions {
            locked: true,
            auto_tab: true,
            maximum_length: i32::MAX,
            match_required: Some(true),
            line: None,
        };
        let updated = write(&original, 25, edit).unwrap();
        assert_eq!(read(&updated, 25).unwrap(), edit);
        assert_eq!(&updated[20..], &original[12..]);
        assert_eq!(write(&updated, 25, defaults).unwrap(), original);
        assert!(write(&original, 23, edit).is_err());
        assert!(
            write(
                &original,
                25,
                TextOptions {
                    maximum_length: -1,
                    ..edit
                }
            )
            .is_err()
        );
        assert!(write(&original, 17, edit).is_err());
    }

    #[test]
    fn vba_column_heads_insert_and_remove_only_the_morph_flags() {
        let mut body = ((1u32 << 6) | (1 << 8)).to_le_bytes().to_vec();
        body.extend([0, 0, 0, 0, 7, 0xa3, 0xb5, 0xc8]);
        body.extend([0xa4, 0x12, 0, 0, 0x7b, 2, 0, 0]);
        let mut original = super::super::persisted_record(0x0200, &body).unwrap();
        original.extend([0xfe, 0xed, 0xbb]);
        assert!(!column_heads(&original).unwrap());
        let updated = write_column_heads(&original, true).unwrap();
        assert!(column_heads(&updated).unwrap());
        assert_eq!(&updated[16..], &original[12..]);
        assert_eq!(write_column_heads(&updated, false).unwrap(), original);
    }

    #[test]
    fn vba_text_box_line_options_change_only_the_morph_flags() {
        let original =
            super::super::new_control_object(super::super::NewControl::TextBox, "Notes").unwrap();
        let defaults = read(&original, 23).unwrap();
        let line = defaults.line.unwrap();
        assert!(
            !line.multiline && !line.enter_key_behavior && !line.tab_key_behavior && line.word_wrap
        );
        let options = TextOptions {
            line: Some(LineOptions {
                multiline: true,
                enter_key_behavior: true,
                tab_key_behavior: true,
                word_wrap: false,
            }),
            ..defaults
        };
        let updated = write(&original, 23, options).unwrap();
        assert_eq!(&original[..12], &updated[..12]);
        assert_eq!(&original[16..], &updated[16..]);
        assert_eq!(read(&updated, 23).unwrap(), options);
        assert_eq!(write(&updated, 23, defaults).unwrap(), original);
        let mut reader = super::super::Reader::new(&updated);
        let mut record = reader.record(0x0200).unwrap();
        let (_, runtime) =
            super::super::read_morph_control(&mut record, crate::vba_host::ControlKind::TextBox)
                .unwrap();
        assert!(
            runtime.editing.multiline
                && runtime.editing.enter_key_behavior
                && runtime.editing.tab_key_behavior
        );
        assert_eq!(runtime.editing.caption_wrap, Some(false));
    }

    #[test]
    #[ignore = "requires IBIS_VBA_MULTIPAGE_NATIVE_FIXTURE with native TextBox and MultiPage"]
    fn saves_native_root_and_nested_text_options_without_rewriting_other_data() {
        use super::super::super::{MAX_PROJECT_BYTES, inspect_project, read_stream, writer};
        use super::super::{ControlEdit, ControlTarget, FormDesign, NewControl, named_site};
        use std::{
            io::Cursor,
            path::{Path, PathBuf},
        };

        let path = std::env::var_os("IBIS_VBA_MULTIPAGE_NATIVE_FIXTURE").unwrap();
        let workbook = ibis_formats::open(std::fs::read(path).unwrap()).unwrap();
        let project = workbook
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
        let root = Path::new("/UserForm1");
        let (text_index, text_box) = design
            .sites
            .iter()
            .enumerate()
            .find(|(_, site)| site.kind == 23)
            .unwrap();
        let (multi_index, multi) = named_site(&design.sites, "MultiPage1").unwrap();
        let page_id = design
            .editable_pages(multi_index)
            .into_iter()
            .find(|(_, name)| *name == "Page2")
            .unwrap()
            .0;
        let initial_objects = module.form_objects.as_deref().unwrap();
        let initial = design
            .control_text_options(initial_objects, text_index)
            .unwrap();
        let root_options = TextOptions {
            locked: !initial.locked,
            auto_tab: !initial.auto_tab,
            maximum_length: 131072,
            match_required: None,
            line: Some(LineOptions {
                multiline: true,
                enter_key_behavior: true,
                tab_key_behavior: false,
                word_wrap: false,
            }),
        };

        let edit = |project: Vec<u8>,
                    target: ControlTarget,
                    storage: PathBuf,
                    layout: &FormDesign,
                    objects: &[u8],
                    control_index: usize,
                    options: TextOptions| {
            let (original_object, size_offset) = layout
                .stored_object_with_size(objects, control_index)
                .unwrap();
            let updated = writer::edit_form_controls(
                project.clone(),
                "UserForm1",
                &ControlEdit::TextOptions { target, options },
            )
            .unwrap();
            let mut old = cfb::CompoundFile::open(Cursor::new(project)).unwrap();
            let mut new = cfb::CompoundFile::open(Cursor::new(updated.clone())).unwrap();
            let streams: Vec<_> = old
                .walk()
                .filter(|entry| entry.is_stream())
                .map(|entry| entry.path().to_owned())
                .collect();
            assert_eq!(
                streams.len(),
                new.walk().filter(|entry| entry.is_stream()).count()
            );
            for stream in streams {
                let old_bytes = read_stream(&mut old, &stream, MAX_PROJECT_BYTES).unwrap();
                let new_bytes = read_stream(&mut new, &stream, MAX_PROJECT_BYTES).unwrap();
                if stream == storage.join("f") {
                    assert_eq!(old_bytes[..size_offset], new_bytes[..size_offset]);
                    assert_eq!(old_bytes[size_offset + 4..], new_bytes[size_offset + 4..]);
                } else if stream == storage.join("o") {
                    assert!(new_bytes.starts_with(&old_bytes[..original_object.start]));
                    assert!(new_bytes.ends_with(&old_bytes[original_object.end..]));
                } else {
                    assert_eq!(old_bytes, new_bytes, "{}", stream.display());
                }
            }
            updated
        };
        let root_changed = edit(
            project,
            ControlTarget::Root(text_box.name.clone()),
            root.to_owned(),
            design,
            initial_objects,
            text_index,
            root_options,
        );
        let attached = writer::edit_form_controls(
            root_changed,
            "UserForm1",
            &ControlEdit::AppendInPage {
                multi_page: multi.name.clone(),
                page_id,
                control: NewControl::ComboBox,
            },
        )
        .unwrap();
        let modules = inspect_project(attached.clone()).unwrap();
        let module = modules
            .iter()
            .find(|module| module.name == "UserForm1")
            .unwrap();
        let design = module.design.as_ref().unwrap().as_ref().unwrap();
        let (page, objects) = design.nested_layout(multi_index, Some(page_id)).unwrap();
        let combo_index = page.sites.len() - 1;
        let name = page.sites[combo_index].name.clone();
        let page_options = TextOptions {
            locked: true,
            auto_tab: true,
            maximum_length: 36,
            match_required: Some(true),
            line: None,
        };
        let finished = edit(
            attached,
            ControlTarget::Nested {
                container: multi.name.clone(),
                page_id: Some(page_id),
                child: name.clone(),
            },
            root.join(format!("i{:02}/i{page_id:02}", multi.id)),
            page,
            objects,
            combo_index,
            page_options,
        );
        let saved = workbook
            .source
            .save_with_workbook_vba_project(&workbook.presentation, finished, Default::default())
            .unwrap();
        let reopened = ibis_formats::open(saved).unwrap();
        let project = reopened
            .source
            .workbook_vba_project(MAX_PROJECT_BYTES)
            .unwrap()
            .unwrap();
        let modules = inspect_project(project).unwrap();
        let module = modules
            .iter()
            .find(|module| module.name == "UserForm1")
            .unwrap();
        let design = module.design.as_ref().unwrap().as_ref().unwrap();
        assert_eq!(
            design.control_text_options(module.form_objects.as_deref().unwrap(), text_index),
            Some(root_options)
        );
        let (page, objects) = design.nested_layout(multi_index, Some(page_id)).unwrap();
        assert_eq!(page.sites[combo_index].name, name);
        assert_eq!(
            page.control_text_options(objects, combo_index),
            Some(page_options)
        );
    }
}
