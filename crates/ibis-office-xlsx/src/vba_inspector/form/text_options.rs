// SPDX-License-Identifier: AGPL-3.0-only

use super::{Reader, invalid, read_morph_fields};

const LOCKED: u32 = 1 << 2;
const MATCH_REQUIRED: u32 = 1 << 12;
const DEFAULT_FLAGS: u32 = 0x2c80_081b;

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(in crate::vba_inspector) struct TextOptions {
    pub locked: bool,
    pub maximum_length: i32,
    pub match_required: Option<bool>,
}

pub(super) fn read(bytes: &[u8], kind: u16) -> Result<TextOptions, String> {
    if !matches!(kind, 23 | 25) {
        return Err("The control does not have persisted text input options".into());
    }
    let mut object = Reader::new(bytes);
    let mut record = object.record(0x0200)?;
    let (_, _, properties) = read_morph_fields(&mut record)?;
    Ok(TextOptions {
        locked: properties[0] & LOCKED != 0,
        maximum_length: i32::try_from(properties[3]).map_err(|_| invalid())?,
        match_required: (kind == 25).then_some(properties[0] & MATCH_REQUIRED != 0),
    })
}

pub(super) fn write(bytes: &[u8], kind: u16, options: TextOptions) -> Result<Vec<u8>, String> {
    let previous = read(bytes, kind)?;
    if options.maximum_length < 0 || options.match_required.is_some() != (kind == 25) {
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
        DEFAULT_FLAGS
    };
    let mut new_flags = (flags & !LOCKED) | u32::from(options.locked) * LOCKED;
    if let Some(required) = options.match_required {
        new_flags = (new_flags & !MATCH_REQUIRED) | u32::from(required) * MATCH_REQUIRED;
    }

    let mut edited = bytes.to_vec();
    let mut new_mask = mask;
    // Both fields are DWORDs before the first mixed-size property. Replacing
    // from right to left leaves every untouched field and its padding intact.
    for (bit, previous, value, default) in [
        (3, properties[3], options.maximum_length as u32, 0),
        (0, flags, new_flags, DEFAULT_FLAGS),
    ] {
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
    let unchanged_tail = bytes.len() - object.cursor;
    let length = u16::try_from(edited.len() - unchanged_tail - 4).map_err(|_| invalid())?;
    edited[2..4].copy_from_slice(&length.to_le_bytes());
    edited[4..8].copy_from_slice(&new_mask.to_le_bytes());
    if read(&edited, kind)? != options {
        return Err(invalid());
    }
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
            maximum_length: i32::MAX,
            match_required: Some(true),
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
            maximum_length: 131072,
            match_required: None,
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
            maximum_length: 36,
            match_required: Some(true),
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
