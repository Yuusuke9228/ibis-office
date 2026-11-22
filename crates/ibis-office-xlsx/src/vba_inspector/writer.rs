// SPDX-License-Identifier: AGPL-3.0-only

//! Write edited source using the portable module representation in MS-OVBA.

use std::collections::BTreeMap;
use std::io::{Cursor, Write};
use std::path::{Path, PathBuf};

use super::{
    MAX_DIRECTORY_BYTES, MAX_MODULE_BYTES, MAX_PROJECT_BYTES, inspect_project, project_is_unlocked,
    read_stream, validate_compressed,
};

pub(super) fn replace_source(bytes: Vec<u8>, name: &str, edited: &str) -> Result<Vec<u8>, String> {
    if edited.len() > super::MAX_SOURCE_BYTES || edited.contains('\0') {
        return Err("The edited VBA source is too large or contains NUL".into());
    }
    let modules = inspect_project(bytes.clone())?;
    let original = modules
        .iter()
        .find(|module| module.name == name)
        .ok_or("The selected VBA module is missing")?;
    if attributes(&original.source) != attributes(edited) {
        return Err("The VBA module attributes must be preserved".into());
    }
    if original.source.lines().eq(edited.lines()) {
        return Ok(bytes);
    }
    std::panic::catch_unwind(|| write_source(bytes, name, edited))
        .map_err(|_| "Invalid or unsupported VBA project directory".to_string())?
}

pub(super) fn replace_form_design(
    bytes: Vec<u8>,
    name: &str,
    design: &[u8],
) -> Result<Vec<u8>, String> {
    let modules = inspect_project(bytes.clone())?;
    let module = modules
        .iter()
        .find(|module| module.name == name && module.kind == super::ModuleKind::Form)
        .ok_or("The UserForm is missing")?;
    if module.read_only {
        return Err("The selected UserForm is read-only".into());
    }
    let original = module
        .design
        .as_ref()
        .and_then(|design| design.as_ref().ok())
        .ok_or("The original UserForm design could not be verified")?;
    let edited = super::form::FormDesign::read(design.to_vec())?;
    let project = std::panic::catch_unwind(|| super::open_directory(&bytes))
        .map_err(|_| "Invalid VBA project directory".to_string())??;
    let module = project
        .modules
        .iter()
        .find(|module| module.name == name)
        .ok_or("The UserForm is missing")?;
    let mut file =
        cfb::CompoundFile::open(Cursor::new(bytes)).map_err(|error| error.to_string())?;
    let storage = Path::new("/").join(&module.stream_name);
    let mut properties = Vec::new();
    if original.caption() != edited.caption() {
        let caption = edited
            .caption()
            .ok_or("The edited form caption is missing")?;
        properties.push(("Caption", format!("\"{}\"", caption.replace('"', "\"\""))));
    }
    if original.displayed_size() != edited.displayed_size() {
        let (width, height) = edited
            .displayed_size()
            .ok_or("The edited form size is missing")?;
        properties.push(("ClientWidth", ((width * 20.).round() as i32).to_string()));
        properties.push(("ClientHeight", ((height * 20.).round() as i32).to_string()));
    }
    if !properties.is_empty() {
        // Excel reads designer properties from VBFrame as well as the Forms stream.
        let path = storage.join("\u{3}VBFrame");
        let frame = read_stream(&mut file, &path, MAX_DIRECTORY_BYTES)?;
        let frame = update_form_frame(&frame, project.information.code_page, &properties)?;
        write_stream(&mut file, &path, &frame)?;
    }
    write_stream(&mut file, &storage.join("f"), design)?;
    file.flush().map_err(|error| error.to_string())?;
    let result = file.into_inner().into_inner();
    if result.len() > MAX_PROJECT_BYTES {
        return Err("Edited VBA project exceeds 4 MiB".into());
    }
    Ok(result)
}

fn update_form_frame(
    frame: &[u8],
    code_page: u16,
    properties: &[(&str, String)],
) -> Result<Vec<u8>, String> {
    let encoding = codepage::to_encoding(code_page).ok_or("Unsupported VBFrame code page")?;
    let (decoded, invalid) = encoding.decode_without_bom_handling(frame);
    if invalid || encoding.encode(&decoded).0.as_ref() != frame {
        return Err("The original VBFrame cannot be preserved in its project code page".into());
    }
    let mut ranges = BTreeMap::new();
    let mut offset = 0;
    for line in decoded.split_inclusive('\n') {
        if let Some((key, value)) = line.split_once('=')
            && let Some((name, _)) = properties
                .iter()
                .find(|(name, _)| key.trim().eq_ignore_ascii_case(name))
        {
            let token = value.trim_start_matches([' ', '\t']);
            let count = if *name == "Caption" {
                let mut chars = token.char_indices().peekable();
                if chars.next().map(|(_, ch)| ch) != Some('"') {
                    return Err("Invalid VBFrame Caption".into());
                }
                loop {
                    let (index, ch) = chars.next().ok_or("Unterminated VBFrame Caption")?;
                    if ch == '"' {
                        if matches!(chars.peek(), Some((_, '"'))) {
                            chars.next();
                        } else {
                            break index + 1;
                        }
                    }
                }
            } else {
                token.bytes().take_while(u8::is_ascii_digit).count()
            };
            let trailing = token[count..].trim_start();
            if count == 0 || !(trailing.is_empty() || trailing.starts_with('\'')) {
                return Err(format!("Invalid VBFrame {name}"));
            }
            let start = offset + line.len() - token.len();
            if ranges.insert(*name, start..start + count).is_some() {
                return Err(format!("Duplicate VBFrame {name}"));
            }
        }
        offset += line.len();
    }
    let mut replacements = properties
        .iter()
        .map(|(name, value)| {
            let range = ranges
                .remove(name)
                .ok_or_else(|| format!("Missing VBFrame {name}"))?;
            Ok((range, value))
        })
        .collect::<Result<Vec<_>, String>>()?;
    replacements.sort_by_key(|(range, _)| std::cmp::Reverse(range.start));
    let mut result = decoded.into_owned();
    for (range, value) in replacements {
        result.replace_range(range, value);
    }
    let (frame, _, loss) = encoding.encode(&result);
    if loss {
        return Err("The edited UserForm cannot be written in the workbook's VBA code page".into());
    }
    Ok(frame.into_owned())
}

#[cfg(test)]
mod frame_tests {
    use super::update_form_frame;

    #[test]
    fn changes_vbframe_properties_only_when_the_project_code_page_is_lossless() {
        let original = b"   Caption = \"Old\"\t' preserved\r\n   ClientWidth = 1200\r\n";
        let edit = [
            ("Caption", "\"日本語\"".into()),
            ("ClientWidth", "1520".into()),
        ];
        assert!(update_form_frame(original, 1252, &edit).is_err());
        let updated = update_form_frame(original, 932, &edit).unwrap();
        let encoding = codepage::to_encoding(932).unwrap();
        assert_eq!(
            encoding.decode_without_bom_handling(&updated).0,
            "   Caption = \"日本語\"\t' preserved\r\n   ClientWidth = 1520\r\n"
        );
        assert!(update_form_frame(b"Caption = \"Old\"", 932, &edit).is_err());
    }
}

fn attributes(source: &str) -> Vec<&str> {
    source
        .lines()
        .map(str::trim_start)
        .filter(|line| {
            line.split_ascii_whitespace()
                .next()
                .is_some_and(|keyword| keyword.eq_ignore_ascii_case("Attribute"))
        })
        .collect()
}

fn write_source(bytes: Vec<u8>, name: &str, edited: &str) -> Result<Vec<u8>, String> {
    let mut file =
        cfb::CompoundFile::open(Cursor::new(bytes.clone())).map_err(|error| error.to_string())?;
    if !project_is_unlocked(&read_stream(&mut file, "/PROJECT", MAX_DIRECTORY_BYTES)?) {
        return Err("The VBA project is protected".into());
    }
    let project = super::open_directory(&bytes)?;
    let index = project
        .modules
        .iter()
        .position(|module| module.name == name)
        .ok_or("The selected VBA module is missing")?;
    if project.modules[index].read_only {
        return Err("The selected VBA module is read-only".into());
    }
    let encoding = codepage::to_encoding(project.information.code_page)
        .ok_or("Unsupported VBA source code page")?;
    let edited = edited.lines().collect::<Vec<_>>().join("\r\n") + "\r\n";
    let (encoded, _, loss) = encoding.encode(&edited);
    if loss || encoded.len() > MAX_MODULE_BYTES {
        return Err("The source cannot be written in the workbook's VBA code page or exceeds its size limit".into());
    }
    let mut directory = project
        .decompress_stream_from("/VBA/dir", 0)
        .map_err(|error| error.to_string())?;
    let (_, end, _) = directory_layout(&directory, &project.modules)
        .ok_or("Could not verify the VBA module directory")?;
    directory.truncate(end + 6);
    let replacements = BTreeMap::from([(index, compress(&encoded))]);
    let result = write_portable_project(file, &project, directory, replacements)?;
    let verified = inspect_project(result.clone())?;
    if !verified
        .iter()
        .any(|module| module.name == name && module.source.trim_end_matches('\0') == edited)
    {
        return Err("The edited module did not pass verification after writing".into());
    }
    Ok(result)
}

fn write_portable_project(
    mut container: cfb::CompoundFile<Cursor<Vec<u8>>>,
    project: &ovba::Project,
    mut directory: Vec<u8>,
    mut replacements: std::collections::BTreeMap<usize, Vec<u8>>,
) -> Result<Vec<u8>, String> {
    let (_, _, offsets) = directory_layout(&directory, &project.modules)
        .ok_or_else(|| "Could not locate the VBA module offsets".to_string())?;

    // MS-OVBA's portable representation is source only, with zero module
    // offsets, an empty project performance cache and no SRP streams.
    let mut stream_names = std::collections::BTreeSet::new();
    for (index, module) in project.modules.iter().enumerate() {
        let name = Path::new(&module.stream_name);
        let key = module.stream_name.to_uppercase();
        if module.stream_name.contains(['/', '\\'])
            || name.components().count() != 1
            || name.file_name() != Some(name.as_os_str())
            || matches!(key.as_str(), "DIR" | "_VBA_PROJECT")
            || key.starts_with("__SRP_")
            || !stream_names.insert(key)
        {
            return Err(format!(
                "Invalid module stream name: {}",
                module.stream_name
            ));
        }
        let path = Path::new("/VBA").join(name);
        let stream = if let Some(source) = replacements.remove(&index) {
            source
        } else {
            let stream = read_stream(&mut container, &path, MAX_PROJECT_BYTES)?;
            let source = stream
                .get(module.text_offset..)
                .ok_or_else(|| "Invalid VBA module source offset".to_string())?;
            validate_compressed(source, MAX_PROJECT_BYTES)?;
            source.to_vec()
        };
        write_stream(&mut container, &path, &stream)?;
        directory[offsets[index]..offsets[index] + 4].fill(0);
    }
    if directory.len() > MAX_DIRECTORY_BYTES {
        return Err("Edited VBA directory exceeds 1 MiB".into());
    }
    write_stream(&mut container, Path::new("/VBA/dir"), &compress(&directory))?;
    write_stream(
        &mut container,
        Path::new("/VBA/_VBA_PROJECT"),
        &[0xcc, 0x61, 0xff, 0xff, 0, 1, 0],
    )?;
    let cache_paths: Vec<PathBuf> = container
        .read_storage("/VBA")
        .map_err(|error| error.to_string())?
        .filter(|entry| entry.is_stream() && entry.name().starts_with("__SRP_"))
        .map(|entry| entry.path().to_path_buf())
        .collect();
    for path in cache_paths {
        container
            .remove_stream(path)
            .map_err(|error| error.to_string())?;
    }
    container.flush().map_err(|error| error.to_string())?;
    let result = container.into_inner().into_inner();
    if result.len() > MAX_PROJECT_BYTES {
        return Err("Edited VBA project exceeds 4 MiB".into());
    }
    Ok(result)
}

fn write_stream(
    container: &mut cfb::CompoundFile<Cursor<Vec<u8>>>,
    path: &Path,
    bytes: &[u8],
) -> Result<(), String> {
    container
        .create_stream(path)
        .and_then(|mut stream| stream.write_all(bytes).and_then(|()| stream.flush()))
        .map_err(|error| error.to_string())
}

/// Find the PROJECTMODULES suffix and verify its records against the parsed
/// project. The preceding reference records use several length conventions.
fn directory_layout(
    directory: &[u8],
    modules: &[ovba::Module],
) -> Option<(usize, usize, Vec<usize>)> {
    let count = u16::try_from(modules.len()).ok()?;
    let mut candidate = [0x0f, 0, 2, 0, 0, 0, 0, 0, 0x13, 0, 2, 0, 0, 0];
    candidate[6..8].copy_from_slice(&count.to_le_bytes());
    let mut matching = directory
        .windows(candidate.len())
        .enumerate()
        .filter_map(|(pos, bytes)| {
            if bytes != candidate {
                return None;
            }
            let (end, offsets) = offsets_from_records(directory, pos + 16, modules)?;
            Some((pos, end, offsets))
        });
    let offsets = matching.next()?;
    matching.next().is_none().then_some(offsets)
}

fn offsets_from_records(
    directory: &[u8],
    mut pos: usize,
    modules: &[ovba::Module],
) -> Option<(usize, Vec<usize>)> {
    fn record<'a>(bytes: &'a [u8], pos: &mut usize, expected: u16) -> Option<&'a [u8]> {
        let header = bytes.get(*pos..)?.first_chunk::<6>()?;
        let id = u16::from_le_bytes(*header.first_chunk()?);
        if id != expected {
            return None;
        }
        let len = u32::from_le_bytes(*header.last_chunk()?) as usize;
        let start = *pos + 6;
        let end = start.checked_add(len)?;
        let content = bytes.get(start..end)?;
        *pos = end;
        Some(content)
    }

    let mut offsets = Vec::with_capacity(modules.len());
    for module in modules {
        record(directory, &mut pos, 0x19)?;
        record(directory, &mut pos, 0x47);
        record(directory, &mut pos, 0x1a)?;
        record(directory, &mut pos, 0x32)?;
        record(directory, &mut pos, 0x1c)?;
        record(directory, &mut pos, 0x48)?;
        let value = record(directory, &mut pos, 0x31)?;
        if u32::from_le_bytes(value.try_into().ok()?) as usize != module.text_offset {
            return None;
        }
        offsets.push(pos - 4);
        record(directory, &mut pos, 0x1e)?;
        record(directory, &mut pos, 0x2c)?;
        let kind = if matches!(module.module_type, ovba::ModuleType::Procedural) {
            0x21
        } else {
            0x22
        };
        record(directory, &mut pos, kind)?;
        if module.read_only {
            record(directory, &mut pos, 0x25)?;
        }
        if module.private {
            record(directory, &mut pos, 0x28)?;
        }
        record(directory, &mut pos, 0x2b)?;
    }
    record(directory, &mut pos, 0x10)?;
    directory
        .get(pos..)?
        .iter()
        .all(|&byte| byte == 0)
        .then_some((pos - 6, offsets))
}

/// Encode 4 KiB chunks with MS-OVBA literal/copy tokens or raw data.
pub(super) fn compress(bytes: &[u8]) -> Vec<u8> {
    let mut result = vec![1];
    for chunk in bytes.chunks(4096) {
        let tokens = encode_tokens(chunk);
        if tokens.len() <= 4096 {
            result.extend_from_slice(&(0xb000 | (tokens.len() - 1) as u16).to_le_bytes());
            result.extend(tokens);
        } else {
            result.extend_from_slice(&0x3fffu16.to_le_bytes());
            result.extend_from_slice(chunk);
            result.resize(result.len() + 4096 - chunk.len(), 0);
        }
    }
    result
}

fn encode_tokens(chunk: &[u8]) -> Vec<u8> {
    let mut last = std::collections::HashMap::<[u8; 3], usize>::new();
    let mut out = Vec::new();
    let mut pos = 0usize;
    while pos < chunk.len() {
        let flags = out.len();
        out.push(0);
        for bit in 0..8 {
            if pos == chunk.len() {
                break;
            }
            let triplet = chunk[pos..].first_chunk::<3>();
            let past = triplet.and_then(|key| last.get(key)).copied();
            let mut size = 1;
            if let Some(past) = past {
                let offset_bits = (usize::BITS - (pos - 1).leading_zeros()).max(4);
                let length_bits = 16 - offset_bits;
                let limit = (1 << length_bits) + 2;
                size = chunk[past..]
                    .iter()
                    .zip(&chunk[pos..])
                    .take(limit)
                    .take_while(|(a, b)| a == b)
                    .count();
                let token = ((pos - past - 1) << length_bits) | (size - 3);
                out[flags] |= 1 << bit;
                out.extend_from_slice(&(token as u16).to_le_bytes());
            } else {
                out.push(chunk[pos]);
            }
            for position in pos..pos + size {
                if let Some(key) = chunk[position..].first_chunk::<3>() {
                    last.insert(*key, position);
                }
            }
            pos += size;
        }
    }
    out
}
