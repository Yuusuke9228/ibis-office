// SPDX-License-Identifier: AGPL-3.0-only

//! Write edited source using the portable module representation in MS-OVBA.

use std::collections::BTreeMap;
use std::fmt::Write as _;
use std::io::{Cursor, Write};
use std::path::{Path, PathBuf};

use super::{
    MAX_DIRECTORY_BYTES, MAX_MODULE_BYTES, MAX_PROJECT_BYTES, inspect_project, project_is_unlocked,
    read_stream, validate_compressed,
};

pub(super) fn create_workbook_project(
    source: &str,
    workbook_name: &str,
    sheet_names: &[String],
) -> Result<Vec<u8>, String> {
    const STANDARD_MODULE: &str = "Module1";

    if source.len() > super::MAX_SOURCE_BYTES
        || source.contains('\0')
        || !attributes(source).is_empty()
    {
        return Err("The VBA draft is too large or contains unsupported module attributes".into());
    }
    if sheet_names.len() + 2 > super::MAX_MODULES {
        return Err("Too many worksheets for a VBA project".into());
    }
    let source = format!(
        "Attribute VB_Name = \"{STANDARD_MODULE}\"\r\n{}",
        source_crlf(source)
    );
    let (code_page, source) = [1252, 932]
        .into_iter()
        .find_map(|code_page| {
            let encoding = codepage::to_encoding(code_page)?;
            let (bytes, _, loss) = encoding.encode(&source);
            if loss || bytes.len() > MAX_MODULE_BYTES {
                return None;
            }
            let (decoded, failed) = encoding.decode_without_bom_handling(&bytes);
            (!failed && decoded == source).then(|| (code_page, bytes.into_owned()))
        })
        .ok_or("The draft cannot be represented losslessly in the supported VBA code pages")?;
    let project_id = format!(
        "{{{}}}",
        uuid::Uuid::new_v4().hyphenated().to_string().to_uppercase()
    );
    let mut project = format!("ID=\"{project_id}\"\r\n");
    let mut directory = Vec::new();
    for (id, value) in [(0x01, 1u32), (0x02, 0x409), (0x14, 0x409)] {
        write_record(&mut directory, id, &value.to_le_bytes());
    }
    write_record(&mut directory, 0x03, &code_page.to_le_bytes());
    write_record(&mut directory, 0x04, b"VBAProject");
    for id in [0x05, 0x40, 0x06, 0x3d] {
        write_record(&mut directory, id, &[]);
    }
    for id in [0x07, 0x08, 0x09] {
        write_record(&mut directory, id, &0u32.to_le_bytes());
    }
    directory.extend(0u16.to_le_bytes()); // PROJECTVERSION minor version.
    for id in [0x0c, 0x3c] {
        write_record(&mut directory, id, &[]);
    }
    write_record(
        &mut directory,
        0x0f,
        &((sheet_names.len() + 2) as u16).to_le_bytes(),
    );
    write_record(&mut directory, 0x13, &u16::MAX.to_le_bytes());

    let mut file =
        cfb::CompoundFile::create(Cursor::new(Vec::new())).map_err(|error| error.to_string())?;
    file.create_storage("/VBA")
        .map_err(|error| error.to_string())?;
    let mut names = Vec::new();
    for (index, name) in [workbook_name, STANDARD_MODULE]
        .into_iter()
        .chain(sheet_names.iter().map(String::as_str))
        .enumerate()
    {
        if name.is_empty()
            || name.len() > 31
            || !name.as_bytes()[0].is_ascii_alphabetic()
            || !name
                .bytes()
                .all(|byte| byte.is_ascii_alphanumeric() || byte == b'_')
            || index >= 2
                && (name.eq_ignore_ascii_case(workbook_name)
                    || name.eq_ignore_ascii_case(STANDARD_MODULE))
        {
            return Err("Invalid worksheet code name for the VBA project".into());
        }
        let path = Path::new("/VBA").join(name);
        if file.exists(&path) {
            return Err(format!("Duplicate VBA module name: {name}"));
        }
        let standard = index == 1;
        let encoded;
        let module_source = if standard {
            project.push_str(&format!("Module={name}\r\n"));
            source.as_slice()
        } else {
            project.push_str(&format!("Document={name}/&H00000000\r\n"));
            let clsid = if index == 0 { "00020819" } else { "00020820" };
            encoded = format!(
                concat!(
                    "Attribute VB_Name = \"{}\"\r\n",
                    "Attribute VB_Base = \"0{{{}-0000-0000-C000-000000000046}}\"\r\n",
                    "Attribute VB_GlobalNameSpace = False\r\n",
                    "Attribute VB_Creatable = False\r\n",
                    "Attribute VB_PredeclaredId = True\r\n",
                    "Attribute VB_Exposed = True\r\n"
                ),
                name, clsid,
            );
            encoded.as_bytes()
        };
        write_stream(&mut file, &path, &compress(module_source))?;
        let unicode: Vec<_> = name.encode_utf16().flat_map(u16::to_le_bytes).collect();
        names.extend_from_slice(name.as_bytes());
        names.push(0);
        names.extend_from_slice(&unicode);
        names.extend([0, 0]);
        let module_type = if standard { 0x21 } else { 0x22 };
        for (id, data) in [
            (0x19, name.as_bytes()),
            (0x47, &unicode),
            (0x1a, name.as_bytes()),
            (0x32, &unicode),
            (0x1c, &[]),
            (0x48, &[]),
            (0x31, &[0; 4]),
            (0x1e, &[0; 4]),
            (0x2c, &[255; 2]),
            (module_type, &[]),
            (0x2b, &[]),
        ] {
            write_record(&mut directory, id, data);
        }
    }
    names.extend([0, 0]);
    write_record(&mut directory, 0x10, &[]);
    project.push_str(
        "Name=\"VBAProject\"\r\nHelpContextID=\"0\"\r\nVersionCompatible32=\"393222000\"\r\n",
    );
    for (name, data) in [("CMG", &[0; 4][..]), ("DPB", &[0][..]), ("GC", &[0xff][..])] {
        let value = project_property(&project_id, data);
        project.push_str(&format!("{name}=\"{value}\"\r\n"));
    }
    project.push_str("\r\n[Host Extender Info]\r\n&H00000001={3832D640-CF90-11CF-8E43-00A0C911005A};VBE;&H00000000\r\n");
    write_stream(&mut file, Path::new("/PROJECT"), project.as_bytes())?;
    write_stream(&mut file, Path::new("/PROJECTwm"), &names)?;
    // Excel supplies VBA and Excel intrinsically. Its two other default references
    // are records in the project; GUID-based identifiers also work across installations.
    for (name, libid) in [
        ("stdole", r"*\G{00020430-0000-0000-C000-000000000046}#2.0#0##OLE Automation"),
        ("Office", r"*\G{2DF8D04C-5BFA-101B-BDE5-00AA0044DE52}#2.0#0##Microsoft Office Object Library"),
    ] {
        super::references::apply(&mut directory, &super::references::Edit::AddRegistered {
            name: name.to_owned(), libid: libid.to_owned(),
        })?;
    }
    write_stream(&mut file, Path::new("/VBA/dir"), &compress(&directory))?;
    write_stream(
        &mut file,
        Path::new("/VBA/_VBA_PROJECT"),
        &[0xcc, 0x61, 0xff, 0xff, 0, 1, 0],
    )?;
    file.flush().map_err(|error| error.to_string())?;
    let result = file.into_inner().into_inner();
    if result.len() > MAX_PROJECT_BYTES {
        return Err("New VBA project exceeds the size limit".into());
    }
    let modules = inspect_project(result.clone())?;
    if modules.len() != sheet_names.len() + 2 || modules.iter().any(|module| module.read_only) {
        return Err("The new VBA project did not pass module and protection checks".into());
    }
    Ok(result)
}

fn write_record(directory: &mut Vec<u8>, id: u16, data: &[u8]) {
    directory.extend(id.to_le_bytes());
    directory.extend((data.len() as u32).to_le_bytes());
    directory.extend(data);
}

// MS-OVBA 2.4.3.2. Only generates default properties for a new project.
fn project_property(project_id: &str, data: &[u8]) -> String {
    let key = project_id.bytes().fold(0u8, u8::wrapping_add);
    let seed = 1u8;
    let mut earlier = seed ^ 2;
    let mut previous = seed ^ key;
    let mut plain = key;
    let mut result = format!("{seed:02X}{earlier:02X}{previous:02X}");
    for byte in (data.len() as u32)
        .to_le_bytes()
        .into_iter()
        .chain(data.iter().copied())
    {
        let encoded = byte ^ earlier.wrapping_add(plain);
        write!(result, "{encoded:02X}").expect("writing to a String is infallible");
        earlier = previous;
        previous = encoded;
        plain = byte;
    }
    result
}

const CLASS_MODULE_HEADER: &str = "VERSION 1.0 CLASS\r\nBEGIN\r\n  MultiUse = -1\r\nEND\r\n";

pub(super) fn module_export(project: Vec<u8>, name: &str, edited: &str) -> Result<Vec<u8>, String> {
    if edited.len() > super::MAX_SOURCE_BYTES || edited.contains('\0') {
        return Err("The VBA source is too large or contains NUL".into());
    }
    let modules = inspect_project(project.clone())?;
    let original = modules
        .iter()
        .find(|module| module.name == name && module.kind.source_extension().is_some())
        .ok_or("The selected standard or class VBA module is missing")?;
    if attributes(&original.source) != attributes(edited) {
        return Err("The VBA module attributes must be preserved".into());
    }
    let code_page = super::open_directory(&project)?.information.code_page;
    let header = if original.kind == super::ModuleKind::Class {
        CLASS_MODULE_HEADER
    } else {
        ""
    };
    let edited = format!("{header}{}", source_crlf(edited));
    let encoding = codepage::to_encoding(code_page).ok_or("Unsupported VBA source code page")?;
    let (bytes, _, loss) = encoding.encode(&edited);
    if loss
        || bytes.len() > MAX_MODULE_BYTES
        || encoding.decode_without_bom_handling(&bytes).0 != edited
    {
        return Err("The source cannot be exported losslessly in the workbook's VBA code page or exceeds its size limit".into());
    }
    Ok(bytes.into_owned())
}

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
    if source_lines(&original.source).eq(source_lines(edited)) {
        return Ok(bytes);
    }
    std::panic::catch_unwind(|| write_source(bytes, name, edited))
        .map_err(|_| "Invalid or unsupported VBA project directory".to_string())?
}

fn description_attribute(line: &str) -> Option<&str> {
    let (attribute, value) = line.split_once('=')?;
    let (keyword, name) = attribute
        .trim()
        .split_once(|ch: char| ch.is_ascii_whitespace())?;
    (keyword.eq_ignore_ascii_case("Attribute")
        && name.trim().eq_ignore_ascii_case("VB_Description"))
    .then(|| value.trim())
}

pub(super) fn module_description(source: &str) -> Option<String> {
    let literal = source_lines(source).find_map(description_attribute)?;
    let mut literal = literal.strip_prefix('"')?.chars().peekable();
    let mut value = String::new();
    while let Some(ch) = literal.next() {
        if ch == '"' && literal.next_if_eq(&'"').is_none() {
            let trailing: String = literal.collect();
            let trailing = trailing.trim_start();
            return (trailing.is_empty() || trailing.starts_with('\'')).then_some(value);
        }
        value.push(ch);
    }
    None
}

pub(super) fn set_module_description(
    bytes: Vec<u8>,
    name: &str,
    description: &str,
) -> Result<Vec<u8>, String> {
    const MAX_VBA_LINE: usize = 1023;
    if description.chars().count() > MAX_VBA_LINE
        || description.contains(super::VBA_LINE_BREAKS)
        || description.contains('\0')
    {
        return Err("The VBA module description must fit on a single source line".into());
    }
    let attribute = format!(
        "Attribute VB_Description = \"{}\"",
        description.replace('"', "\"\"")
    );
    if attribute.chars().count() > MAX_VBA_LINE {
        return Err("The VBA module description must fit on a single source line".into());
    }
    let modules = inspect_project(bytes.clone())?;
    let module = modules
        .iter()
        .find(|module| module.name == name)
        .ok_or("The selected VBA module is missing")?;
    if module.read_only {
        return Err("The selected VBA module is read-only".into());
    }
    let mut lines: Vec<_> = source_lines(&module.source).collect();
    let mut positions = lines
        .iter()
        .enumerate()
        .filter_map(|(index, line)| description_attribute(line).map(|_| index));
    let existing = positions.next();
    let current = module_description(&module.source);
    if positions.next().is_some() || existing.is_some() && current.is_none() {
        return Err("The VBA module has an invalid or ambiguous description".into());
    }
    if current.as_deref().unwrap_or_default() == description {
        return Ok(bytes);
    }
    if let Some(index) = existing {
        if description.is_empty() {
            lines.remove(index);
        } else {
            lines[index] = &attribute;
        }
    } else {
        let index = lines
            .iter()
            .take_while(|line| {
                line.trim_start()
                    .split_ascii_whitespace()
                    .next()
                    .is_some_and(|keyword| keyword.eq_ignore_ascii_case("Attribute"))
            })
            .count();
        lines.insert(index, &attribute);
    }
    std::panic::catch_unwind(|| write_source(bytes, name, &lines.join("\r\n")))
        .map_err(|_| "Invalid or unsupported VBA project directory".to_string())?
}

pub(super) fn append_blank_form(bytes: Vec<u8>) -> Result<Vec<u8>, String> {
    append_component(bytes, super::ModuleKind::Form)
}

pub(super) fn append_component(bytes: Vec<u8>, kind: super::ModuleKind) -> Result<Vec<u8>, String> {
    append_component_source(bytes, kind, None)
}

pub(super) fn append_module_file(
    project: Vec<u8>,
    kind: super::ModuleKind,
    bytes: &[u8],
) -> Result<Vec<u8>, String> {
    if bytes.len() > MAX_MODULE_BYTES {
        return Err("The VBA module file exceeds the import size limit".into());
    }
    let code_page = std::panic::catch_unwind(|| super::open_directory(&project))
        .map_err(|_| "Invalid or unsupported VBA project directory".to_string())??
        .information
        .code_page;
    let decoded = if let Some(text) = bytes.strip_prefix(&[0xef, 0xbb, 0xbf]) {
        std::str::from_utf8(text)
            .map_err(|error| error.to_string())?
            .into()
    } else if let Some((bytes, little_endian)) = bytes
        .strip_prefix(&[0xff, 0xfe])
        .map(|bytes| (bytes, true))
        .or_else(|| {
            bytes
                .strip_prefix(&[0xfe, 0xff])
                .map(|bytes| (bytes, false))
        })
    {
        let (pairs, remaining) = bytes.as_chunks::<2>();
        if !remaining.is_empty() {
            return Err("The UTF-16 module has a truncated code unit".into());
        }
        let decode: fn([u8; 2]) -> u16 = if little_endian {
            u16::from_le_bytes
        } else {
            u16::from_be_bytes
        };
        let units = pairs.iter().copied().map(decode).collect::<Vec<_>>();
        String::from_utf16(&units)
            .map_err(|_| "The module contains invalid UTF-16")?
            .into()
    } else {
        let encoding =
            codepage::to_encoding(code_page).ok_or("Unsupported VBA source code page")?;
        let (source, failed) = encoding.decode_without_bom_handling(bytes);
        if failed {
            return Err("The module file is invalid in the workbook's VBA code page".into());
        }
        source
    };
    if decoded.contains('\0') {
        return Err("The module file contains NUL".into());
    }
    let normalized = source_crlf(&decoded);
    let source = match kind {
        super::ModuleKind::Standard => normalized.as_str(),
        super::ModuleKind::Class => class_module_body(&normalized)?,
        _ => return Err("Only standard and class module source files can be imported".into()),
    };
    let mut lines = source.lines();
    let name = lines
        .next()
        .and_then(name_attribute)
        .and_then(|value| value.strip_prefix('"'))
        .and_then(|value| value.strip_suffix('"'))
        .ok_or("The module file needs a VB_Name attribute")?;
    if lines.any(|line| name_attribute(line).is_some()) {
        return Err("The module file declares VB_Name more than once".into());
    }
    if name.encode_utf16().count() > 31
        || !name.chars().next().is_some_and(char::is_alphabetic)
        || !name.chars().all(|ch| ch.is_alphanumeric() || ch == '_')
    {
        return Err("The VB_Name attribute is not a valid VBA module stream name".into());
    }
    append_component_source(project, kind, Some((name, source)))
}

pub(super) fn remove_module(bytes: Vec<u8>, name: &str) -> Result<Vec<u8>, String> {
    std::panic::catch_unwind(|| edit_module_identity(bytes, name, None))
        .map_err(|_| "Invalid or unsupported VBA project directory".to_string())?
}

// MS-VBAL, Reserved Identifiers, reserves these identifiers independent of letter case.
fn reserved_component_name(name: &str) -> bool {
    const WORDS: &str = "Call Case Close Const Declare DefBool DefByte DefCur DefDate DefDbl DefInt
        DefLng DefLngLng DefLngPtr DefObj DefSng DefStr DefVar Dim Do Else ElseIf End EndIf Enum Erase
        Event Exit For Friend Function Get Global GoSub GoTo If Implements Input Let Lock Loop LSet
        Next On Open Option Print Private Public Put RaiseEvent ReDim Resume Return RSet Seek Select
        Set Static Stop Sub Type Unlock Wend While With Write Rem Any As ByRef ByVal Each In New
        Shared Until WithEvents Optional ParamArray Preserve Spc Tab Then To AddressOf And Eqv Imp
        Is Like Mod Not Or TypeOf Xor Abs CBool CByte CCur CDate CDbl CDec CInt CLng CLngLng CLngPtr
        CSng CStr CVar CVErr Date Debug DoEvents Fix Int Len LenB Me PSet Scale Sgn String Array Circle
        InputB LBound UBound Boolean Byte Currency Double Integer Long LongLong LongPtr Single Variant
        True False Nothing Empty Null Attribute LineInput VB_Base VB_Control VB_Creatable VB_Customizable
        VB_Description VB_Exposed VB_Ext_KEY VB_GlobalNameSpace VB_HelpID VB_Invoke_Func VB_Invoke_Property
        VB_Invoke_PropertyPut VB_Invoke_PropertyPutRef VB_MemberFlags VB_Name VB_PredeclaredId VB_ProcData
        VB_TemplateDerived VB_UserMemId VB_VarDescription VB_VarHelpID VB_VarMemberFlags VB_VarProcData
        VB_VarUserMemId CDecl Decimal DefDec";
    WORDS
        .split_ascii_whitespace()
        .any(|word| word.eq_ignore_ascii_case(name))
}

pub(super) fn rename_module(
    bytes: Vec<u8>,
    name: &str,
    replacement: &str,
) -> Result<Vec<u8>, String> {
    if reserved_component_name(replacement)
        || replacement.encode_utf16().count() > 31
        || !replacement.chars().next().is_some_and(char::is_alphabetic)
        || !replacement
            .chars()
            .all(|ch| ch.is_alphanumeric() || ch == '_')
    {
        return Err("Invalid VBA component name".into());
    }
    std::panic::catch_unwind(|| edit_module_identity(bytes, name, Some(replacement)))
        .map_err(|_| "Invalid or unsupported VBA project directory".to_string())?
}

fn edit_module_identity(
    bytes: Vec<u8>,
    name: &str,
    replacement: Option<&str>,
) -> Result<Vec<u8>, String> {
    let original = inspect_project(bytes.clone())?;
    let selected = original
        .iter()
        .find(|module| module.name == name)
        .ok_or("The selected VBA module is missing")?;
    let kind = match selected.kind {
        super::ModuleKind::Standard => "Module",
        super::ModuleKind::Class => "Class",
        _ => {
            return Err("Only standard and class module identities can be edited in a copy".into());
        }
    };
    if selected.read_only {
        return Err("The selected VBA module is read-only".into());
    }
    if let Some(new_name) = replacement {
        if new_name == name {
            return Ok(bytes);
        }
        if super::references::has_library_name(&bytes, new_name)? {
            return Err("A referenced library already uses that name".into());
        }
        if original
            .iter()
            .any(|item| item.name != name && item.name.to_lowercase() == new_name.to_lowercase())
        {
            return Err("A VBA component already uses that name".into());
        }
    }
    let project = super::open_directory(&bytes)?;
    let directory = project
        .decompress_stream_from("/VBA/dir", 0)
        .map_err(|error| error.to_string())?;
    let portable = write_portable_project(
        cfb::CompoundFile::open(Cursor::new(bytes)).map_err(|error| error.to_string())?,
        &project,
        directory,
        BTreeMap::new(),
    )?;
    let project = super::open_directory(&portable)?;
    let index = project
        .modules
        .iter()
        .position(|module| module.name == name)
        .ok_or("The VBA module directory entry is missing")?;
    let mut directory = project
        .decompress_stream_from("/VBA/dir", 0)
        .map_err(|error| error.to_string())?;
    let (count, _, _, records) =
        directory_layout(&directory, &project.modules).ok_or("Invalid VBA module directory")?;
    let mut file =
        cfb::CompoundFile::open(Cursor::new(portable)).map_err(|error| error.to_string())?;
    let encoding = codepage::to_encoding(project.information.code_page)
        .ok_or("Unsupported project code page")?;
    let mut renamed_source = None;
    let mut new_map_record = Vec::new();
    if let Some(new_name) = replacement {
        let (encoded, _, loss) = encoding.encode(new_name);
        if loss {
            return Err("The VBA component name cannot be encoded in the project code page".into());
        }
        let wide: Vec<_> = new_name.encode_utf16().flat_map(u16::to_le_bytes).collect();
        let mut updated = Vec::new();
        let mut rest = &directory[records[index].clone()];
        while !rest.is_empty() {
            let (id, len, data) =
                super::directory_record_header(rest).ok_or("Invalid module name record")?;
            let old = data.get(..len).ok_or("Truncated module record")?;
            let value = match id {
                0x19 | 0x1a => encoded.as_ref(),
                0x47 | 0x32 => wide.as_slice(),
                _ => old,
            };
            write_record(&mut updated, id, value);
            rest = &data[len..];
        }
        directory.splice(records[index].clone(), updated);
        new_map_record.extend_from_slice(&encoded);
        new_map_record.push(0);
        new_map_record.extend(wide);
        new_map_record.extend([0, 0]);
        let mut source = String::new();
        let mut attributes = 0;
        for line in selected.source.split_inclusive('\n') {
            let bare = line.trim_end_matches(['\r', '\n']);
            if name_attribute(bare).is_some() {
                attributes += 1;
                write!(
                    &mut source,
                    "Attribute VB_Name = \"{new_name}\"{}",
                    &line[bare.len()..]
                )
                .unwrap();
            } else {
                source.push_str(line);
            }
        }
        if attributes != 1 {
            return Err("The module must contain one VB_Name attribute".into());
        }
        renamed_source = Some(source);
    } else {
        directory.drain(records[index].clone());
        directory[count + 6..count + 8]
            .copy_from_slice(&((project.modules.len() - 1) as u16).to_le_bytes());
    }
    let metadata = read_stream(&mut file, "/PROJECT", MAX_DIRECTORY_BYTES)?;
    let (metadata_text, failed) = encoding.decode_without_bom_handling(&metadata);
    if failed || encoding.encode(&metadata_text).0.as_ref() != metadata {
        return Err("Invalid or non-round-trippable VBA project metadata".into());
    }
    if let Some(new_name) = replacement {
        if metadata_text
            .lines()
            .filter_map(|line| line.strip_prefix("Name="))
            .any(|value| value.trim_matches('"').eq_ignore_ascii_case(new_name))
        {
            return Err("The VBA project already uses that name".into());
        }
    }
    let text = edit_module_metadata(&metadata_text, kind, name, replacement)?;
    let (text, _, loss) = encoding.encode(&text);
    if loss {
        return Err("Invalid VBA project metadata encoding".into());
    }
    write_stream(&mut file, Path::new("/PROJECT"), &text)?;

    if file.exists("/PROJECTwm") {
        let mut names = read_stream(&mut file, "/PROJECTwm", MAX_DIRECTORY_BYTES)?;
        let records = project.modules.iter().map(|module| {
            let (encoded, _, loss) = encoding.encode(&module.name);
            if loss {
                return Err("Invalid VBA module name encoding".to_string());
            }
            let mut expected = encoded.into_owned();
            expected.push(0);
            expected.extend(module.name.encode_utf16().flat_map(u16::to_le_bytes));
            expected.extend_from_slice(&[0, 0]);
            Ok(expected)
        });
        let mut offset = 0;
        let mut removed = None;
        for (entry, record) in records.enumerate() {
            let record = record?;
            if !names[offset..].starts_with(&record) {
                return Err("The VBA name map does not match the module directory".into());
            }
            let end = offset + record.len();
            if entry == index {
                removed = Some(offset..end);
            }
            offset = end;
        }
        if names[offset..] != [0, 0] {
            return Err("The VBA name map is missing its terminator".into());
        }
        names.splice(
            removed.ok_or("The VBA module name is missing from the name map")?,
            new_map_record,
        );
        write_stream(&mut file, Path::new("/PROJECTwm"), &names)?;
    }

    file.remove_stream(Path::new("/VBA").join(&project.modules[index].stream_name))
        .map_err(|error| error.to_string())?;
    if let (Some(new_name), Some(source)) = (replacement, &renamed_source) {
        let path = Path::new("/VBA").join(new_name);
        if file.exists(&path) {
            return Err("A VBA stream already uses that name".into());
        }
        let (encoded, _, loss) = encoding.encode(source);
        if loss {
            return Err("The renamed source cannot be encoded".into());
        }
        write_stream(&mut file, &path, &compress(&encoded))?;
    }
    write_stream(&mut file, Path::new("/VBA/dir"), &compress(&directory))?;
    file.flush().map_err(|error| error.to_string())?;
    let result = file.into_inner().into_inner();
    let verified = inspect_project(result.clone())?;
    if verified.len() + usize::from(replacement.is_none()) != original.len() {
        return Err("Unexpected number of VBA components after edit".into());
    }
    for (actual, expected) in verified.iter().zip(
        original
            .iter()
            .filter(|module| replacement.is_some() || module.name != name),
    ) {
        let changed = expected.name == name;
        let expected_name = if changed {
            replacement.unwrap_or(name)
        } else {
            &expected.name
        };
        let expected_source = if changed {
            renamed_source.as_deref().unwrap_or(&expected.source)
        } else {
            &expected.source
        };
        if actual.name != expected_name
            || actual.kind != expected.kind
            || actual.read_only != expected.read_only
            || actual.source != expected_source
        {
            return Err("Module edit changed unexpected VBA component data".into());
        }
    }
    Ok(result)
}

fn edit_module_metadata(
    project: &str,
    kind: &str,
    name: &str,
    replacement: Option<&str>,
) -> Result<String, String> {
    let mut section = "";
    let mut count = 0;
    let mut result = String::with_capacity(project.len());
    for line in project.split_inclusive('\n') {
        let value = line.trim_end_matches(['\r', '\n']);
        if value.starts_with('[') {
            section = value;
        }
        let ending = &line[value.len()..];
        if let Some((key, value)) = value.split_once('=') {
            if section.is_empty() && key.eq_ignore_ascii_case(kind) && value == name {
                count += 1;
                if let Some(new_name) = replacement {
                    write!(&mut result, "{key}={new_name}{ending}").unwrap();
                }
                continue;
            }
            if section.eq_ignore_ascii_case("[Workspace]") && key == name {
                if let Some(new_name) = replacement {
                    write!(&mut result, "{new_name}={value}{ending}").unwrap();
                }
                continue;
            }
        }
        result.push_str(line);
    }
    if count != 1 {
        return Err("Could not identify a unique VBA component declaration".into());
    }
    Ok(result)
}

fn class_module_body(source: &str) -> Result<&str, String> {
    let mut lines = source.split_inclusive('\n');
    let version = lines.next().unwrap_or_default();
    let begin = lines.next().unwrap_or_default();
    let multi_use = lines.next().unwrap_or_default();
    let end = lines.next().unwrap_or_default();
    let header_length = [version, begin, multi_use, end]
        .iter()
        .map(|line| line.len())
        .sum();
    let multi_use = multi_use
        .split('\'')
        .next()
        .unwrap_or_default()
        .split_once('=');
    if !version.trim().eq_ignore_ascii_case("VERSION 1.0 CLASS")
        || !begin.trim().eq_ignore_ascii_case("BEGIN")
        || !end.trim().eq_ignore_ascii_case("END")
        || !multi_use.is_some_and(|(property, value)| {
            property.trim().eq_ignore_ascii_case("MultiUse") && value.trim() == "-1"
        })
    {
        return Err("The class module has an unsupported file header".into());
    }
    Ok(&source[header_length..])
}

fn name_attribute(line: &str) -> Option<&str> {
    let (attribute, value) = line.split_once('=')?;
    let mut parts = attribute.split_ascii_whitespace();
    (parts.next()?.eq_ignore_ascii_case("Attribute")
        && parts.next()?.eq_ignore_ascii_case("VB_Name")
        && parts.next().is_none())
    .then(|| value.trim())
}

fn append_component_source(
    bytes: Vec<u8>,
    kind: super::ModuleKind,
    imported: Option<(&str, &str)>,
) -> Result<Vec<u8>, String> {
    use super::ModuleKind;

    let (prefix, entry, module_type) = match kind {
        ModuleKind::Standard => ("Module", "Module", 0x21),
        ModuleKind::Class => ("Class", "Class", 0x22),
        ModuleKind::Form => ("UserForm", "BaseClass", 0x22),
        _ => return Err("Unsupported module type for insertion".into()),
    };
    let is_form = kind == ModuleKind::Form;
    let modules = inspect_project(bytes.clone())?;
    let template = modules
        .iter()
        .find(|module| is_form && module.kind == ModuleKind::Form);
    if modules.len() >= super::MAX_MODULES {
        return Err("Too many VBA modules".into());
    }
    let project = super::open_directory(&bytes)?;
    let template = template
        .map(|template| {
            project
                .modules
                .iter()
                .find(|module| module.name == template.name)
                .ok_or("The UserForm template stream is missing")
        })
        .transpose()?;
    let directory = project
        .decompress_stream_from("/VBA/dir", 0)
        .map_err(|error| error.to_string())?;
    let portable = write_portable_project(
        cfb::CompoundFile::open(Cursor::new(bytes)).map_err(|error| error.to_string())?,
        &project,
        directory,
        BTreeMap::new(),
    )?;
    let portable_project = super::open_directory(&portable)?;
    let mut directory = portable_project
        .decompress_stream_from("/VBA/dir", 0)
        .map_err(|error| error.to_string())?;
    let (count, end, _, _) = directory_layout(&directory, &portable_project.modules)
        .ok_or("Invalid VBA module directory")?;
    let mut file =
        cfb::CompoundFile::open(Cursor::new(portable)).map_err(|error| error.to_string())?;
    let unused = |name: &str| {
        !modules
            .iter()
            .any(|module| module.name.to_lowercase() == name.to_lowercase())
            && !file.exists(Path::new("/VBA").join(name))
            && !file.exists(Path::new("/").join(name))
    };
    let name = if let Some((name, _)) = imported {
        if !unused(name) {
            return Err("A VBA component already uses the imported module name".into());
        }
        name.to_owned()
    } else {
        (1..=super::MAX_MODULES + 1)
            .map(|index| format!("{prefix}{index}"))
            .find(|name| unused(name))
            .ok_or("No free VBA module name")?
    };
    let encoding = codepage::to_encoding(project.information.code_page)
        .ok_or("Unsupported project code page")?;
    let (name_bytes, _, loss) = encoding.encode(&name);
    if loss || encoding.decode_without_bom_handling(&name_bytes).0 != name {
        return Err(
            "The imported name is not representable in the workbook's VBA code page".into(),
        );
    }
    let metadata = read_stream(&mut file, "/PROJECT", MAX_DIRECTORY_BYTES)?;
    let (decoded, failed) = encoding.decode_without_bom_handling(&metadata);
    const FORMS_PACKAGE: &str = "Package={AC9F2F90-E877-11CE-9F68-00AA00574A4F}";
    if failed || encoding.encode(&decoded).0.as_ref() != metadata {
        return Err("Invalid or non-round-trippable VBA project metadata".into());
    }
    if !decoded.lines().any(|line| line.starts_with("ID=")) {
        return Err("The VBA project identifier is missing".into());
    }
    let has_package = decoded
        .lines()
        .any(|line| line.eq_ignore_ascii_case(FORMS_PACKAGE));
    let insertion = decoded
        .split_inclusive('\n')
        .take_while(|line| {
            [
                "ID=",
                "Module=",
                "Class=",
                "Document=",
                "BaseClass=",
                "Package=",
            ]
            .iter()
            .any(|prefix| line.starts_with(prefix))
        })
        .map(str::len)
        .sum();
    let mut edited = decoded.into_owned();
    let mut declaration = String::new();
    // Adding to an existing designer project preserves its package declarations.
    if is_form && template.is_none() && !has_package {
        declaration.push_str(FORMS_PACKAGE);
        declaration.push_str("\r\n");
    }
    declaration.push_str(&format!("{entry}={name}\r\n"));
    edited.insert_str(insertion, &declaration);
    let (metadata, _, failed) = encoding.encode(&edited);
    if failed {
        return Err("Invalid VBA project metadata encoding".into());
    }
    write_stream(&mut file, Path::new("/PROJECT"), &metadata)?;

    let mut names = if file.exists("/PROJECTwm") {
        let mut names = read_stream(&mut file, "/PROJECTwm", MAX_DIRECTORY_BYTES)?;
        if !names.ends_with(&[0, 0, 0, 0]) {
            return Err("Invalid VBA project name map".into());
        }
        names.truncate(names.len() - 2);
        names
    } else {
        let mut names = Vec::new();
        for module in &portable_project.modules {
            let (encoded, _, loss) = encoding.encode(&module.name);
            if loss {
                return Err("A module name cannot be written in the VBA code page".into());
            }
            names.extend_from_slice(&encoded);
            names.push(0);
            names.extend(module.name.encode_utf16().flat_map(u16::to_le_bytes));
            names.extend([0, 0]);
        }
        names
    };
    names.extend_from_slice(&name_bytes);
    names.push(0);
    let unicode: Vec<_> = name.encode_utf16().flat_map(u16::to_le_bytes).collect();
    names.extend(&unicode);
    names.extend([0, 0, 0, 0]);
    write_stream(&mut file, Path::new("/PROJECTwm"), &names)?;

    let mut record = Vec::new();
    for (id, bytes) in [
        (0x19u16, name_bytes.as_ref()),
        (0x47, &unicode),
        (0x1a, name_bytes.as_ref()),
        (0x32, &unicode),
        (0x1c, &[]),
        (0x48, &[]),
        (0x31, &[0; 4]),
        (0x1e, &[0; 4]),
        (0x2c, &[255; 2]),
        (module_type, &[]),
    ] {
        record.extend(id.to_le_bytes());
        record.extend((bytes.len() as u32).to_le_bytes());
        record.extend_from_slice(bytes);
    }
    // Excel marks newly generated designer modules private within their VBA project.
    if is_form {
        record.extend(0x0028u16.to_le_bytes());
        record.extend(0u32.to_le_bytes());
    }
    record.extend(0x002bu16.to_le_bytes());
    record.extend(0u32.to_le_bytes());
    directory[count + 6..count + 8].copy_from_slice(&((modules.len() + 1) as u16).to_le_bytes());
    directory.splice(end..end, record);
    if is_form {
        super::references::ensure_forms_reference(&mut directory)?;
    }
    write_stream(&mut file, Path::new("/VBA/dir"), &compress(&directory))?;
    let mut source = format!("Attribute VB_Name = \"{name}\"\r\n");
    if is_form {
        // A designer module owns two generated type identifiers in VB_Base
        // (MS-OVBA 3.1.5). They are distinct from the shared MSForms CLSID.
        let class_id = uuid::Uuid::new_v4().hyphenated().to_string().to_uppercase();
        let interface_id = uuid::Uuid::new_v4().hyphenated().to_string().to_uppercase();
        write!(
            source,
            "Attribute VB_Base = \"0{{{class_id}}}{{{interface_id}}}\"\r\n"
        )
        .unwrap();
    }
    if kind == ModuleKind::Class {
        // Excel uses its VBA class-module base for ordinary (non-designer) classes.
        source.push_str("Attribute VB_Base = \"0{FCFB3D2A-A0FA-1068-A738-08002B3371B5}\"\r\n");
    }
    if kind != ModuleKind::Standard {
        let predeclared = if is_form { "True" } else { "False" };
        write!(
            source,
            concat!(
                "Attribute VB_GlobalNameSpace = False\r\n",
                "Attribute VB_Creatable = False\r\n",
                "Attribute VB_PredeclaredId = {}\r\n",
                "Attribute VB_Exposed = False\r\n"
            ),
            predeclared,
        )
        .unwrap();
    }
    if kind != ModuleKind::Standard {
        source.push_str(concat!(
            "Attribute VB_TemplateDerived = False\r\n",
            "Attribute VB_Customizable = False\r\n",
        ));
    }
    source.push_str("Option Explicit\r\n");
    if let Some((_, imported)) = imported {
        if kind == ModuleKind::Class {
            // Exported .cls files can omit class attributes that Excel supplies on import.
            let (name_line, rest) = imported.split_once("\r\n").unwrap_or((imported, ""));
            let mut body = format!("{name_line}\r\n");
            let attribute_name = |line: &str| {
                let (key, _) = line.split_once('=')?;
                let mut words = key.split_ascii_whitespace();
                let is_attribute = words.next()?.eq_ignore_ascii_case("Attribute");
                let name = words.next()?;
                (is_attribute && words.next().is_none()).then(|| name.to_ascii_lowercase())
            };
            let present: std::collections::BTreeSet<_> = rest.lines().filter_map(attribute_name).collect();
            for default in source.lines().skip(1) {
                let Some(key) = attribute_name(default) else { break };
                if !present.contains(&key) {
                    body.push_str(default);
                    body.push_str("\r\n");
                }
            }
            body.push_str(rest);
            source = body;
        } else {
            source = imported.to_owned();
        }
    }
    let (encoded, _, loss) = encoding.encode(&source);
    if loss
        || encoded.len() > MAX_MODULE_BYTES
        || encoding.decode_without_bom_handling(&encoded).0 != source
    {
        return Err("The module source cannot be imported losslessly in the workbook's VBA code page or exceeds its size limit".into());
    }
    write_stream(
        &mut file,
        &Path::new("/VBA").join(&name),
        &compress(&encoded),
    )?;
    if is_form {
        write_inserted_form(
            &mut file,
            &name,
            template.map(|module| (module.stream_name.as_str(), module.name.as_str())),
            project.information.code_page,
        )?;
    }
    file.flush().map_err(|error| error.to_string())?;
    let result = file.into_inner().into_inner();
    let verified = inspect_project(result.clone())?;
    if verified.len() != modules.len() + 1 {
        return Err("The updated VBA module count did not pass verification".into());
    }
    let created = verified
        .iter()
        .find(|module| module.name == name && module.kind == kind && !module.read_only)
        .ok_or("The new VBA module was not found after saving")?;
    if imported.is_some() && created.source.trim_end_matches('\0') != source {
        return Err("The imported source did not pass verification after writing".into());
    }
    if is_form {
        let design = created
            .design
            .as_ref()
            .and_then(|design| design.as_ref().ok())
            .ok_or("The new UserForm layout did not pass verification")?;
        design.instantiate(&name, created.form_objects.as_deref().unwrap_or_default())?;
    }
    Ok(result)
}

fn write_inserted_form(
    file: &mut cfb::CompoundFile<Cursor<Vec<u8>>>,
    name: &str,
    template: Option<(&str, &str)>,
    code_page: u16,
) -> Result<(), String> {
    let storage = Path::new("/").join(name);
    if let Some((stream_name, template_name)) = template {
        let template = Path::new("/").join(stream_name);
        let clsid = *file
            .entry(&template)
            .map_err(|error| error.to_string())?
            .clsid();
        let component = read_stream(file, template.join("\u{1}CompObj"), MAX_DIRECTORY_BYTES)?;
        file.create_storage(&storage)
            .and_then(|()| file.set_storage_clsid(&storage, clsid))
            .map_err(|error| error.to_string())?;
        write_stream(file, &storage.join("\u{1}CompObj"), &component)?;
        let mut frame = read_stream(file, template.join("\u{3}VBFrame"), MAX_DIRECTORY_BYTES)?;
        rename_form_designer(&mut frame, code_page, template_name, name)?;
        let frame = update_form_frame(&frame, code_page, &[("Caption", format!("\"{name}\""))])?;
        write_stream(file, &storage.join("\u{3}VBFrame"), &frame)?;
        let layout = read_stream(file, template.join("f"), MAX_DIRECTORY_BYTES)?;
        let layout = super::form::FormDesign::read(layout)?.empty_template(name)?;
        write_stream(file, &storage.join("f"), &layout)?;
    } else {
        write_blank_form_storage(file, &storage, name)?;
    }
    write_stream(file, &storage.join("o"), &[])
}

fn rename_form_designer(
    frame: &mut Vec<u8>,
    code_page: u16,
    original_name: &str,
    new_name: &str,
) -> Result<(), String> {
    let encoding = codepage::to_encoding(code_page).ok_or("Unsupported VBFrame code page")?;
    let (original, _, original_loss) = encoding.encode(original_name);
    let (replacement, _, replacement_loss) = encoding.encode(new_name);
    if original_loss || replacement_loss {
        return Err(
            "The UserForm name is not representable in the workbook's VBA code page".into(),
        );
    }
    let mut offset = 0;
    for line in frame.split_inclusive(|byte| *byte == b'\n') {
        if line
            .get(..5)
            .is_some_and(|word| word.eq_ignore_ascii_case(b"Begin"))
            && matches!(line.get(5), Some(b' ' | b'\t'))
            && let Some(clsid_end) = line.iter().position(|byte| *byte == b'}')
        {
            let name = &line[clsid_end + 1..];
            let leading = name
                .iter()
                .take_while(|byte| matches!(byte, b' ' | b'\t'))
                .count();
            if leading > 0
                && let Some(trailing) = name[leading..].strip_prefix(original.as_ref())
                && trailing.iter().all(u8::is_ascii_whitespace)
            {
                let start = offset + clsid_end + 1 + leading;
                frame.splice(start..start + original.len(), replacement.iter().copied());
                return Ok(());
            }
        }
        offset += line.len();
    }
    Err("The UserForm template designer name is missing".into())
}

const INITIAL_FORM_TYPE_INFO_REVISION: u32 = 1;

fn write_blank_form_storage(
    file: &mut cfb::CompoundFile<Cursor<Vec<u8>>>,
    storage: &Path,
    name: &str,
) -> Result<(), String> {
    write_form_component(
        file,
        storage,
        uuid::uuid!("C62A69F0-16DC-11CE-9E98-00AA00574A4F"),
        "Microsoft Forms 2.0 Form",
        "Forms.Form.1",
    )?;

    let width_twips = 4800u32;
    let height_twips = 3600u32;
    let frame = format!(
        concat!(
            "VERSION 5.00\r\n",
            "Begin {{C62A69F0-16DC-11CE-9E98-00AA00574A4F}} {}\r\n",
            "   Caption = \"{}\"\r\n",
            "   ClientHeight = {}\r\n",
            "   ClientWidth = {}\r\n",
            "   StartUpPosition = 1\r\n",
            "   TypeInfoVer = {}\r\n",
            "End\r\n"
        ),
        name, name, height_twips, width_twips, INITIAL_FORM_TYPE_INFO_REVISION,
    );
    write_stream(file, &storage.join("\u{3}VBFrame"), frame.as_bytes())?;
    write_stream(
        file,
        &storage.join("f"),
        &blank_form_layout(name, width_twips, height_twips, true),
    )
}

fn blank_form_layout(name: &str, width_twips: u32, height_twips: u32, userform: bool) -> Vec<u8> {
    const NEXT_AVAILABLE_ID: u32 = 1 << 3;
    const DISPLAYED_SIZE: u32 = 1 << 10;
    const LOGICAL_SIZE: u32 = 1 << 11;
    const CAPTION: u32 = 1 << 19;
    const FONT: u32 = 1 << 20;
    const SHAPE_COOKIE: u32 = 1 << 26;
    const DRAW_BUFFER: u32 = 1 << 27;

    // The top-level UserForm carries its designer's shape and sizing state.
    // Nested Frame storages keep their own minimal layout.
    let padded = name.len().next_multiple_of(4);
    let record_size = 20 + 20 * usize::from(userform) + padded;
    let mut form = vec![0, 4];
    form.extend((record_size as u16).to_le_bytes());
    let designer_mask = if userform {
        NEXT_AVAILABLE_ID | LOGICAL_SIZE | FONT | SHAPE_COOKIE
    } else {
        0
    };
    form.extend((DISPLAYED_SIZE | CAPTION | designer_mask | DRAW_BUFFER).to_le_bytes());
    if userform {
        form.extend(1u32.to_le_bytes()); // Next available site ID.
    }
    form.extend((0x8000_0000 | name.len() as u32).to_le_bytes());
    if userform {
        // MS-OFORMS FormDataBlock.Font is the 0xFFFF marker for GuidAndFont.
        form.extend(u16::MAX.to_le_bytes());
        form.extend([0; 2]);
        // Initialize the MS-OFORMS ShapeCookie with the VBFrame TypeInfoVer.
        form.extend(INITIAL_FORM_TYPE_INFO_REVISION.to_le_bytes());
    }
    form.extend(32_000u32.to_le_bytes());
    for twips in [width_twips, height_twips] {
        form.extend(((twips * 127 + 36) / 72).to_le_bytes());
    }
    if userform {
        form.extend([0; 8]); // The logical size follows the displayed size.
    }
    form.extend_from_slice(name.as_bytes());
    form.resize(4 + record_size, 0);
    if userform {
        // Persist the default face with the variable pitch recorded by Excel.
        // See MS-OFORMS FormStreamData, FormFont, and TextPropsDataBlock.
        const FONT_PITCH_AND_FAMILY: u32 = 1 << 5;
        const VARIABLE_PITCH: u8 = 2;
        form.extend(super::form::TEXT_PROPS);
        form.extend([0, 2]);
        form.extend(8u16.to_le_bytes());
        form.extend(FONT_PITCH_AND_FAMILY.to_le_bytes());
        form.extend([VARIABLE_PITCH, 0, 0, 0]);
    }
    form.extend([0; 10]); // No site classes or control records.
    form
}

fn write_frame_storage(
    file: &mut cfb::CompoundFile<Cursor<Vec<u8>>>,
    storage: &Path,
    name: &str,
) -> Result<(), String> {
    // An embedded Frame uses its own storage (MS-OFORMS 2.1.2.2.2).
    write_form_component(
        file,
        storage,
        uuid::uuid!("6E182020-F460-11CE-9BCD-00AA00608E01"),
        "Microsoft Forms 2.0 Frame",
        "Forms.Frame.1",
    )?;
    write_stream(
        file,
        &storage.join("f"),
        &blank_form_layout(name, 2400, 1440, false),
    )?;
    write_stream(file, &storage.join("o"), &[])
}

fn write_form_component(
    file: &mut cfb::CompoundFile<Cursor<Vec<u8>>>,
    storage: &Path,
    clsid: uuid::Uuid,
    user_type: &str,
    prog_id: &str,
) -> Result<(), String> {
    file.create_storage(storage)
        .and_then(|()| file.set_storage_clsid(storage, clsid))
        .map_err(|error| error.to_string())?;
    // MS-OLEDS CompObj: header, ANSI user type, clipboard format and ProgID.
    let mut component = vec![1, 0, 0xfe, 0xff, 3, 0x0a, 0, 0, 0xff, 0xff, 0xff, 0xff];
    component.extend(clsid.to_bytes_le());
    for text in [user_type, "Embedded Object", prog_id] {
        component.extend((text.len() as u32 + 1).to_le_bytes());
        component.extend(text.bytes());
        component.push(0);
    }
    component.extend(0x71b2_39f4u32.to_le_bytes());
    component.extend([0; 12]);
    write_stream(file, &storage.join("\u{1}CompObj"), &component)
}

fn write_multi_page_storage(
    file: &mut cfb::CompoundFile<Cursor<Vec<u8>>>,
    storage: &Path,
    id: u32,
) -> Result<(), String> {
    let streams = super::form::multi_page::new_container(id)?;
    // The MultiPage and its Pages use the Forms Form user type in the
    // CompObj stream. Their registered component CLSIDs remain distinct.
    write_form_component(
        file,
        storage,
        uuid::uuid!("46E31370-3F7A-11CE-BED6-00AA00611080"),
        "Microsoft Forms 2.0 Form",
        "Forms.MultiPage.1",
    )?;
    write_stream(file, &storage.join("f"), &streams.design)?;
    write_stream(file, &storage.join("o"), &streams.objects)?;
    write_stream(file, &storage.join("x"), &streams.properties)?;
    for page in streams.page_ids {
        write_page_storage(file, storage, page, &streams.page_design)?;
    }
    Ok(())
}

fn write_page_storage(
    file: &mut cfb::CompoundFile<Cursor<Vec<u8>>>,
    storage: &Path,
    page: u32,
    design: &[u8],
) -> Result<(), String> {
    let page = storage.join(format!("i{page:02}"));
    write_form_component(
        file,
        &page,
        uuid::uuid!("C62A69F0-16DC-11CE-9E98-00AA00574A4F"),
        "Microsoft Forms 2.0 Form",
        "Forms.Form.1",
    )?;
    write_stream(file, &page.join("f"), design)?;
    write_stream(file, &page.join("o"), &[])
}

fn write_appended_container(
    file: &mut cfb::CompoundFile<Cursor<Vec<u8>>>,
    parent: &Path,
    container: super::form::AppendedContainer,
) -> Result<(), String> {
    let child = parent.join(format!("i{:02}", container.id));
    match container.kind {
        super::form::NewControl::Frame => write_frame_storage(file, &child, &container.name),
        super::form::NewControl::MultiPage => write_multi_page_storage(file, &child, container.id),
        _ => Err("The selected control has no independent UserForm storage".into()),
    }
}

pub(super) fn edit_form_controls(
    bytes: Vec<u8>,
    name: &str,
    edit: &super::form::ControlEdit,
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
    let objects = module
        .form_objects
        .as_deref()
        .ok_or("The UserForm object stream is missing")?;
    let project = std::panic::catch_unwind(|| super::open_directory(&bytes))
        .map_err(|_| "Invalid VBA project directory".to_string())??;
    let module = project
        .modules
        .iter()
        .find(|module| module.name == name)
        .ok_or("The UserForm is missing")?;
    let storage = Path::new("/").join(&module.stream_name);
    let mut file =
        cfb::CompoundFile::open(Cursor::new(bytes)).map_err(|error| error.to_string())?;
    if let super::form::ControlEdit::CommandRole {
        target,
        flag,
        enabled,
    } = edit
    {
        for (path, design) in original.edit_command_role(target, *flag, *enabled)? {
            write_stream(&mut file, &storage.join(path), &design)?;
        }
        return finish_form_edit(file);
    }
    let site_edit = match edit {
        super::form::ControlEdit::Cycle { target, within } => {
            Some(original.edit_cycle(target, *within)?)
        }
        super::form::ControlEdit::SiteText {
            target,
            tag,
            tooltip,
        } => Some(original.edit_site_text(target, tag, tooltip)?),
        super::form::ControlEdit::SiteSource {
            target,
            binding,
            source,
        } => Some(original.edit_site_source(target, *binding, source)?),
        super::form::ControlEdit::SiteFlags {
            target,
            visible,
            tab_stop,
        } => Some(original.edit_site_flags(target, *visible, *tab_stop)?),
        super::form::ControlEdit::SiteTabOrder { target, direction } => {
            Some(original.edit_site_tab_order(target, *direction)?)
        }
        _ => None,
    };
    if let Some(edited) = site_edit {
        let mut storage = storage;
        if let Some(id) = edited.container_id {
            storage = storage.join(format!("i{id:02}"));
        }
        if let Some(id) = edited.page_id {
            storage = storage.join(format!("i{id:02}"));
        }
        write_stream(&mut file, &storage.join("f"), &edited.design)?;
        return finish_form_edit(file);
    }
    if let super::form::ControlEdit::TabProperty { target, edit } = edit {
        let (container_id, design, objects) = original.edit_tab_property(objects, target, edit)?;
        let storage = container_id.map_or(storage.clone(), |id| storage.join(format!("i{id:02}")));
        write_stream(&mut file, &storage.join("f"), &design)?;
        write_stream(&mut file, &storage.join("o"), &objects)?;
        return finish_form_edit(file);
    }
    if let super::form::ControlEdit::AppendPage { multi_page } = edit {
        let (id, outer, page) = original.append_page(multi_page, |id| {
            read_stream(
                &mut file,
                storage.join(format!("i{id:02}/x")),
                super::MAX_DIRECTORY_BYTES,
            )
        })?;
        write_stream(&mut file, &storage.join("f"), &outer)?;
        let container = storage.join(format!("i{id:02}"));
        for (name, contents) in [
            ("f", &page.design),
            ("o", &page.objects),
            ("x", &page.properties),
        ] {
            write_stream(&mut file, &container.join(name), contents)?;
        }
        write_page_storage(&mut file, &container, page.id, &page.page_design)?;
        return finish_form_edit(file);
    }
    if let super::form::ControlEdit::MovePage {
        multi_page,
        page_id,
        direction,
    } = edit
    {
        let (id, objects, properties) =
            original.move_page_order(multi_page, *page_id, *direction, |id| {
                read_stream(
                    &mut file,
                    storage.join(format!("i{id:02}/x")),
                    super::MAX_DIRECTORY_BYTES,
                )
            })?;
        let container = storage.join(format!("i{id:02}"));
        write_stream(&mut file, &container.join("o"), &objects)?;
        write_stream(&mut file, &container.join("x"), &properties)?;
        return finish_form_edit(file);
    }
    if let super::form::ControlEdit::PageTransition {
        multi_page,
        page_id,
        effect,
        period,
    } = edit
    {
        let (id, properties) =
            original.set_page_transition(multi_page, *page_id, *effect, *period, |id| {
                read_stream(
                    &mut file,
                    storage.join(format!("i{id:02}/x")),
                    MAX_DIRECTORY_BYTES,
                )
            })?;
        write_stream(&mut file, &storage.join(format!("i{id:02}/x")), &properties)?;
        return finish_form_edit(file);
    }
    if let super::form::ControlEdit::FormFont { family, height_twips } = edit {
        let design = original.edit_form_font(family, *height_twips)?;
        write_stream(&mut file, &storage.join("f"), &design)?;
        return finish_form_edit(file);
    }
    let object_edit = match edit {
        super::form::ControlEdit::PicturePosition { target, position } => {
            Some(original.edit_picture_position(objects, target, *position)?)
        }
        super::form::ControlEdit::Picture { target, bytes } => {
            Some(original.edit_picture(objects, target, bytes.as_deref())?)
        }
        super::form::ControlEdit::ColumnHeads { target, enabled } => {
            Some(original.edit_column_heads(objects, target, *enabled)?)
        }
        super::form::ControlEdit::CaptionWrap { target, enabled } => {
            Some(original.edit_caption_wrap(objects, target, *enabled)?)
        }
        super::form::ControlEdit::Accelerator { target, key } => {
            Some(original.edit_accelerator(objects, target, *key)?)
        }
        super::form::ControlEdit::TextAlignment { target, alignment } => {
            Some(original.edit_text_alignment(objects, target, *alignment)?)
        }
        super::form::ControlEdit::Font { target, family, height_twips } => {
            Some(original.edit_font(objects, target, family, *height_twips)?)
        }
        super::form::ControlEdit::TextOptions { target, options } => {
            Some(original.edit_text_options(objects, target, *options)?)
        }
        super::form::ControlEdit::CommandFocus { target, enabled } => {
            Some(original.edit_command_focus(objects, target, *enabled)?)
        }
        _ => None,
    };
    if let Some(edited) = object_edit {
        let mut storage = storage;
        for id in edited.storage_ids {
            storage = storage.join(format!("i{id:02}"));
        }
        write_stream(&mut file, &storage.join("f"), &edited.design)?;
        write_stream(&mut file, &storage.join("o"), &edited.objects)?;
        return finish_form_edit(file);
    }
    let finish_with_source_recompile = |file| {
        // Recompile references to form members when Excel opens the copy.
        let mut directory = project
            .decompress_stream_from("/VBA/dir", 0)
            .map_err(|error| error.to_string())?;
        let (_, end, _, _) = directory_layout(&directory, &project.modules)
            .ok_or("Could not verify the VBA module directory")?;
        directory.truncate(end + 6);
        write_portable_project(file, &project, directory, BTreeMap::new())
    };
    if let super::form::ControlEdit::RemovePage {
        multi_page,
        page_id,
    } = edit
    {
        let (id, edited) = original.remove_page(multi_page, *page_id, |id| {
            read_stream(
                &mut file,
                storage.join(format!("i{id:02}/x")),
                super::MAX_DIRECTORY_BYTES,
            )
        })?;
        let container = storage.join(format!("i{id:02}"));
        let page = container.join(format!("i{page_id:02}"));
        if file
            .entry(&page)
            .map_err(|error| error.to_string())?
            .clsid()
            != &uuid::uuid!("C62A69F0-16DC-11CE-9E98-00AA00574A4F")
            || file
                .read_storage(&page)
                .map_err(|error| error.to_string())?
                .any(|entry| {
                    !entry.is_stream() || !matches!(entry.name(), "f" | "o" | "\u{1}CompObj")
                })
        {
            return Err(
                "The Page contains unrecognized storage and cannot be removed safely".into(),
            );
        }
        for (name, contents) in [
            ("f", &edited.design),
            ("o", &edited.objects),
            ("x", &edited.properties),
        ] {
            write_stream(&mut file, &container.join(name), contents)?;
        }
        file.remove_storage_all(page)
            .map_err(|error| error.to_string())?;
        return finish_with_source_recompile(file);
    }
    if let super::form::ControlEdit::RenameControl { target, name } = edit {
        let Some(edited) = original.rename_control(target, name)? else {
            return finish_form_edit(file);
        };
        let mut storage = storage;
        if let Some(id) = edited.container_id {
            storage = storage.join(format!("i{id:02}"));
        }
        if let Some(id) = edited.page_id {
            storage = storage.join(format!("i{id:02}"));
        }
        write_stream(&mut file, &storage.join("f"), &edited.design)?;
        return finish_with_source_recompile(file);
    }
    let nested = match edit {
        super::form::ControlEdit::NestedGeometry {
            container,
            page_id,
            child,
            position,
            size,
        } => Some((
            original.edit_nested_geometry(container, *page_id, child, *position, *size)?,
            *page_id,
        )),
        super::form::ControlEdit::RemoveNested {
            container,
            page_id,
            child,
        } => Some((
            original.remove_nested_control(container, *page_id, child)?,
            *page_id,
        )),
        super::form::ControlEdit::NestedText {
            container,
            page_id,
            child,
            text,
        } => Some((
            original.edit_nested_text(container, *page_id, child, text)?,
            *page_id,
        )),
        _ => None,
    };
    if let Some((changed, page_id)) = nested {
        let mut storage = storage.join(format!("i{:02}", changed.parent_id));
        if let Some(id) = page_id {
            storage = storage.join(format!("i{id:02}"));
        }
        if let Some(design) = changed.design {
            write_stream(&mut file, &storage.join("f"), &design)?;
        }
        if let Some(objects) = changed.objects {
            write_stream(&mut file, &storage.join("o"), &objects)?;
        }
        return if matches!(edit, super::form::ControlEdit::RemoveNested { .. }) {
            finish_with_source_recompile(file)
        } else {
            finish_form_edit(file)
        };
    }
    if let Some((id, design)) = original.edit_frame_property(edit)? {
        let child = storage.join(format!("i{id:02}"));
        write_stream(&mut file, &child.join("f"), &design)?;
        return finish_form_edit(file);
    }
    let mut container = None;
    let mut nested_contents = None;
    let (design, objects) = match edit {
        super::form::ControlEdit::Append(control) if control.is_container() => {
            let (design, id, name) = original.append_container(objects, *control)?;
            container = Some(super::form::AppendedContainer {
                kind: *control,
                id,
                name,
            });
            (design, objects.to_vec())
        }
        super::form::ControlEdit::Append(control) => original.append_control(objects, *control)?,
        super::form::ControlEdit::AppendInFrame { frame, control } => {
            let appended = original.append_in_frame(frame, *control)?;
            nested_contents = Some((
                appended.id,
                appended.design,
                appended.objects,
                appended.page,
                appended.container,
            ));
            (appended.parent_design, Vec::new())
        }
        super::form::ControlEdit::AppendInPage {
            multi_page,
            page_id,
            control,
        } => {
            let appended = original.append_in_page(multi_page, *page_id, *control)?;
            nested_contents = Some((
                appended.id,
                appended.design,
                appended.objects,
                appended.page,
                appended.container,
            ));
            (appended.parent_design, Vec::new())
        }
        super::form::ControlEdit::Remove(name) => original.remove_control(objects, name)?,
        super::form::ControlEdit::Text { site, text } => {
            original.set_control_text(objects, site, text)?
        }
        super::form::ControlEdit::Resize {
            site,
            width,
            height,
        } => (
            original.bytes.clone(),
            original.set_control_size(objects, site, *width, *height)?,
        ),
        super::form::ControlEdit::NestedGeometry { .. }
        | super::form::ControlEdit::RemoveNested { .. }
        | super::form::ControlEdit::NestedText { .. }
        | super::form::ControlEdit::PicturePosition { .. }
        | super::form::ControlEdit::Picture { .. }
        | super::form::ControlEdit::ColumnHeads { .. }
        | super::form::ControlEdit::CaptionWrap { .. }
        | super::form::ControlEdit::Accelerator { .. }
        | super::form::ControlEdit::TextAlignment { .. }
        | super::form::ControlEdit::Font { .. }
        | super::form::ControlEdit::FormFont { .. }
        | super::form::ControlEdit::TextOptions { .. }
        | super::form::ControlEdit::TabProperty { .. }
        | super::form::ControlEdit::AppendPage { .. }
        | super::form::ControlEdit::MovePage { .. }
        | super::form::ControlEdit::RemovePage { .. }
        | super::form::ControlEdit::PageTransition { .. }
        | super::form::ControlEdit::Cycle { .. }
        | super::form::ControlEdit::SiteText { .. }
        | super::form::ControlEdit::SiteSource { .. }
        | super::form::ControlEdit::SiteFlags { .. }
        | super::form::ControlEdit::CommandFocus { .. }
        | super::form::ControlEdit::CommandRole { .. }
        | super::form::ControlEdit::SiteTabOrder { .. }
        | super::form::ControlEdit::RenameControl { .. } => unreachable!(),
    };
    write_stream(&mut file, &storage.join("f"), &design)?;
    if let Some(container) = container {
        write_appended_container(&mut file, &storage, container)?;
    } else if let Some((id, design, objects, page, container)) = nested_contents {
        let mut child = storage.join(format!("i{id:02}"));
        if let Some(page) = page {
            write_stream(&mut file, &child.join("f"), &page.multi_page_design)?;
            child = child.join(format!("i{:02}", page.id));
        }
        write_stream(&mut file, &child.join("f"), &design)?;
        let objects_stream = child.join("o");
        if container.is_none() || !file.is_stream(&objects_stream) {
            write_stream(&mut file, &objects_stream, &objects)?;
        }
        if let Some(container) = container {
            write_appended_container(&mut file, &child, container)?;
        }
    } else {
        write_stream(&mut file, &storage.join("o"), &objects)?;
    }
    if matches!(edit, super::form::ControlEdit::Remove(_)) {
        return finish_with_source_recompile(file);
    }
    finish_form_edit(file)
}

fn finish_form_edit(mut file: cfb::CompoundFile<Cursor<Vec<u8>>>) -> Result<Vec<u8>, String> {
    file.flush().map_err(|error| error.to_string())?;
    let result = file.into_inner().into_inner();
    if result.len() > MAX_PROJECT_BYTES {
        return Err("Edited VBA project exceeds 4 MiB".into());
    }
    Ok(result)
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
    if original.stored_caption() != edited.stored_caption() {
        let caption = edited
            .stored_caption()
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

fn read_frame_property(frame: &[u8], code_page: u16, property: &str) -> Option<String> {
    let encoding = codepage::to_encoding(code_page)?;
    let (decoded, invalid) = encoding.decode_without_bom_handling(frame);
    if invalid {
        return None;
    }
    let mut values = decoded.lines().filter_map(|line| {
        let (key, value) = line.split_once('=')?;
        key.trim()
            .eq_ignore_ascii_case(property)
            .then_some(value.trim_start())
    });
    let text = values.next()?;
    if values.next().is_some() {
        return None;
    }
    Some(text.to_owned())
}

pub(super) fn read_frame_text(frame: &[u8], code_page: u16, property: &str) -> Option<String> {
    let text = read_frame_property(frame, code_page, property)?;
    let end = frame_caption_end(&text).ok()?;
    let rest = text[end..].trim_start();
    (rest.is_empty() || rest.starts_with('\'')).then(|| text[1..end - 1].replace("\"\"", "\""))
}

pub(super) fn frame_modeless(frame: &[u8], code_page: u16) -> bool {
    read_frame_property(frame, code_page, "ShowModal")
        .is_some_and(|value| value.split('\'').next().is_some_and(|token| token.trim() == "0"))
}

pub(super) fn set_form_show_modal(
    bytes: Vec<u8>, name: &str, modal: bool,
) -> Result<Vec<u8>, String> {
    let modules = inspect_project(bytes.clone())?;
    let form = modules.iter()
        .find(|module| module.name == name && module.kind == super::ModuleKind::Form && !module.read_only)
        .and_then(|module| module.design.as_ref()?.as_ref().ok())
        .ok_or("The UserForm is missing or read-only")?;
    if form.modeless_by_default != modal {
        return Ok(bytes);
    }
    let project = std::panic::catch_unwind(|| super::open_directory(&bytes))
        .map_err(|_| "Invalid VBA project directory".to_string())??;
    let module = project.modules.iter().find(|module| module.name == name)
        .ok_or("The UserForm is missing")?;
    if module.stream_name.contains(['/', '\\']) {
        return Err("Invalid UserForm storage name".into());
    }
    let mut file = cfb::CompoundFile::open(Cursor::new(bytes)).map_err(|error| error.to_string())?;
    let path = Path::new("/").join(&module.stream_name).join("\u{3}VBFrame");
    let frame = read_stream(&mut file, &path, MAX_DIRECTORY_BYTES)?;
    let frame = update_form_frame(
        &frame, project.information.code_page, &[("ShowModal", if modal { "-1" } else { "0" }.into())],
    )?;
    write_stream(&mut file, &path, &frame)?;
    file.flush().map_err(|error| error.to_string())?;
    let bytes = file.into_inner().into_inner();
    if bytes.len() > MAX_PROJECT_BYTES {
        return Err("Edited VBA project exceeds 4 MiB".into());
    }
    Ok(bytes)
}

fn frame_caption_end(token: &str) -> Result<usize, String> {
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
                return Ok(index + 1);
            }
        }
    }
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
    let mut frame_end = None;
    let mut offset = 0;
    for line in decoded.split_inclusive('\n') {
        if line.trim().eq_ignore_ascii_case("End") {
            let line_ending = if line.ends_with("\r\n") { "\r\n" } else { "\n" };
            frame_end = Some((offset, line_ending));
        }
        if let Some((key, value)) = line.split_once('=')
            && let Some((name, _)) = properties
                .iter()
                .find(|(name, _)| key.trim().eq_ignore_ascii_case(name))
        {
            let token = value.trim_start_matches([' ', '\t']);
            let count = if *name == "Caption" {
                frame_caption_end(token)?
            } else if *name == "ShowModal" {
                let value = token.split('\'').next().unwrap_or_default().trim_end();
                if !matches!(value, "0" | "-1") {
                    return Err("Invalid VBFrame ShowModal".into());
                }
                value.len()
            } else {
                let whole = token.bytes().take_while(u8::is_ascii_digit).count();
                // Excel may serialize a fractional twip value in VBFrame.
                if whole > 0 && token.as_bytes().get(whole) == Some(&b'.') {
                    let fraction = token[whole + 1..]
                        .bytes()
                        .take_while(u8::is_ascii_digit)
                        .count();
                    if fraction == 0 {
                        whole
                    } else {
                        whole + 1 + fraction
                    }
                } else {
                    whole
                }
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
            if let Some(range) = ranges.remove(name) {
                Ok((range, value.clone()))
            } else if matches!(*name, "Caption" | "ShowModal")
                && let Some((end, line_ending)) = frame_end
            {
                Ok((end..end, format!("   {name} = {value}{line_ending}")))
            } else {
                Err(format!("Missing VBFrame {name}"))
            }
        })
        .collect::<Result<Vec<_>, String>>()?;
    replacements.sort_by_key(|(range, _)| std::cmp::Reverse(range.start));
    let mut result = decoded.into_owned();
    for (range, value) in replacements {
        result.replace_range(range, &value);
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
    fn vba_new_designer_module_is_private_in_the_project_directory() {
        let project =
            super::create_workbook_project("", "ThisWorkbook", &["Sheet1".into()]).unwrap();
        let project = super::append_blank_form(project).unwrap();
        let directory = super::super::open_directory(&project).unwrap();
        let form = directory
            .modules
            .iter()
            .find(|module| module.name == "UserForm1")
            .unwrap();
        let standard = directory
            .modules
            .iter()
            .find(|module| module.name == "Module1")
            .unwrap();
        assert!(form.private);
        assert!(!standard.private);
    }

    #[test]
    fn vba_userform_design_uses_its_text_caption_when_the_binary_caption_is_omitted() {
        use std::{io::Cursor, path::Path};

        let project =
            super::create_workbook_project("", "ThisWorkbook", &["Sheet1".into()]).unwrap();
        let project = super::append_blank_form(project).unwrap();
        let mut file = cfb::CompoundFile::open(Cursor::new(project)).unwrap();
        let form = super::blank_form_layout("UserForm1", 4800, 3600, false);
        let mut without_caption = form[..4].to_vec();
        without_caption[2..4].copy_from_slice(&16u16.to_le_bytes());
        without_caption.extend(((1u32 << 10) | (1 << 27)).to_le_bytes());
        without_caption.extend_from_slice(&form[12..24]);
        without_caption.extend_from_slice(&form[36..]);
        super::write_stream(&mut file, Path::new("/UserForm1/f"), &without_caption).unwrap();
        let frame = br#"VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserForm1
   Caption = "Fallback ""title""" ' comment
   ClientHeight = 3600
   ClientWidth = 4800
End
"#;
        super::write_stream(&mut file, Path::new("/UserForm1/\u{3}VBFrame"), frame).unwrap();
        file.flush().unwrap();
        let project = file.into_inner().into_inner();

        let load_design = |bytes: Vec<u8>| {
            super::inspect_project(bytes)
                .unwrap()
                .into_iter()
                .find(|module| module.name == "UserForm1")
                .unwrap()
                .design
                .unwrap()
                .unwrap()
        };
        let copied = super::append_blank_form(project.clone()).unwrap();
        let copied = super::inspect_project(copied).unwrap();
        let new_form = copied
            .iter()
            .find(|module| module.name == "UserForm2")
            .unwrap()
            .design
            .as_ref()
            .unwrap()
            .as_ref()
            .unwrap();
        assert_eq!(new_form.caption(), Some("UserForm2"));
        assert!(new_form.sites.is_empty());

        let mut original = load_design(project.clone());
        assert_eq!(original.caption(), Some(r#"Fallback "title""#));
        assert_eq!(original.stored_caption(), None);
        assert_eq!(
            original.instantiate("UserForm1", &[]).unwrap().caption,
            r#"Fallback "title""#
        );
        original.resize(180., 120.).unwrap();
        let resized = super::replace_form_design(project, "UserForm1", &original.bytes).unwrap();
        let mut updated = load_design(resized.clone());
        assert_eq!(updated.caption(), Some(r#"Fallback "title""#));
        assert_eq!(updated.stored_caption(), None);
        updated.rename_caption("Revised title").unwrap();
        let renamed = super::replace_form_design(resized, "UserForm1", &updated.bytes).unwrap();
        assert_eq!(
            load_design(renamed.clone()).caption(),
            Some("Revised title")
        );
        let mut file = cfb::CompoundFile::open(Cursor::new(renamed)).unwrap();
        let frame = super::read_stream(
            &mut file,
            "/UserForm1/\u{3}VBFrame",
            super::MAX_DIRECTORY_BYTES,
        )
        .unwrap();
        assert_eq!(
            super::read_frame_text(&frame, 1252, "Caption").as_deref(),
            Some("Revised title")
        );
    }

    #[test]
    fn vba_generated_userforms_have_distinct_designer_type_identifiers() {
        let modules =
            super::create_workbook_project("", "ThisWorkbook", &["Sheet1".into()]).unwrap();
        let first = super::append_blank_form(modules).unwrap();
        let second = super::append_blank_form(first.clone()).unwrap();
        let form_ids = |project| {
            let mut ids = Vec::new();
            for module in super::inspect_project(project).unwrap() {
                if module.kind != super::super::ModuleKind::Form {
                    continue;
                }
                let base = module
                    .source
                    .lines()
                    .find_map(|line| {
                        line.strip_prefix("Attribute VB_Base = \"0{")?
                            .strip_suffix("}\"")
                    })
                    .unwrap();
                let (class, interface) = base.split_once("}{").unwrap();
                ids.push(uuid::Uuid::parse_str(class).unwrap());
                ids.push(uuid::Uuid::parse_str(interface).unwrap());
                assert!(
                    module
                        .source
                        .contains("Attribute VB_TemplateDerived = False\r\n")
                );
                assert!(
                    module
                        .source
                        .contains("Attribute VB_Customizable = False\r\n")
                );
            }
            ids
        };
        let original = form_ids(first);
        let current = form_ids(second);
        assert_eq!(original.len(), 2);
        assert_eq!(current.len(), 4);
        assert_eq!(original, current[..2]);
        assert_eq!(
            current
                .iter()
                .collect::<std::collections::BTreeSet<_>>()
                .len(),
            4
        );
    }

    #[test]
    fn writes_the_required_draw_buffer_for_new_form_and_frame_layouts() {
        let layout = super::blank_form_layout("Example1", 2400, 1440, false);
        let mask = u32::from_le_bytes(layout[4..8].try_into().unwrap());
        assert_ne!(mask & (1 << 27), 0);
        assert_eq!(
            u32::from_le_bytes(layout[12..16].try_into().unwrap()),
            32_000
        );
        let design = super::super::form::FormDesign::read(layout).unwrap();
        assert_eq!(design.caption(), Some("Example1"));
        assert!(design.sites.is_empty());
    }

    #[test]
    fn vba_userform_designer_preserves_std_font_metadata() {
        let mut layout = super::blank_form_layout("UserForm1", 4800, 3600, true);
        let font_start = 4 + usize::from(u16::from_le_bytes(layout[2..4].try_into().unwrap()));
        let site_start = font_start + 16 + 4 + 8;
        let mut font = uuid::uuid!("0BE35203-8F91-11CE-9DE3-00AA004BB851").to_bytes_le().to_vec();
        font.push(1);
        font.extend(128u16.to_le_bytes());
        font.push(2);
        font.extend(700u16.to_le_bytes());
        font.extend(100_000u32.to_le_bytes());
        font.extend([5, b'A', b'r', b'i', b'a', b'l']);
        layout.splice(font_start..site_start, font);
        let design = super::super::form::FormDesign::read(layout.clone()).unwrap();
        assert!(design.edit_form_font("游ゴシック", 200).is_err());
        assert!(design.edit_form_font("Calibri", 0).is_err());
        let changed = design.edit_form_font("Calibri", 225).unwrap();
        assert_eq!(&changed[..font_start + 22], &layout[..font_start + 22]);
        assert_eq!(&changed[changed.len() - 10..], &layout[layout.len() - 10..]);
        let edited = super::super::form::FormDesign::read(changed).unwrap();
        let font = edited.font().unwrap();
        assert_eq!((font.family.as_str(), font.size, font.charset, font.weight), ("Calibri", 112_500, 128, 700));
        assert!(font.italic);
    }

    #[test]
    fn vba_generated_designer_form_serializes_its_default_font() {
        let layout = super::blank_form_layout("UserForm1", 4800, 3600, true);
        let body_end = 4 + usize::from(u16::from_le_bytes(layout[2..4].try_into().unwrap()));
        let mask = u32::from_le_bytes(layout[4..8].try_into().unwrap());
        assert_ne!(mask & (1 << 20), 0);
        assert_eq!(
            mask & ((1 << 3) | (1 << 11) | (1 << 26)),
            (1 << 3) | (1 << 11) | (1 << 26)
        );
        assert_eq!(&layout[8..12], &1u32.to_le_bytes());
        assert_eq!(&layout[16..20], &[255, 255, 0, 0]);
        assert_eq!(&layout[20..24], &1u32.to_le_bytes());
        assert_eq!(&layout[36..44], &[0; 8]);
        assert_eq!(
            &layout[body_end..body_end + 16],
            &super::super::form::TEXT_PROPS
        );
        assert_eq!(
            &layout[body_end + 16..body_end + 28],
            &[0, 2, 8, 0, 32, 0, 0, 0, 2, 0, 0, 0]
        );
        let design = super::super::form::FormDesign::read(layout).unwrap();
        assert_eq!(design.caption(), Some("UserForm1"));
        let (width, height) = design.displayed_size().unwrap();
        assert!((width - 240.).abs() < 0.02 && (height - 180.).abs() < 0.02);
        assert!(design.sites.is_empty());
    }

    #[test]
    fn vba_edits_to_new_form_preserve_designer_revision_and_logical_size() {
        use super::super::form::{ControlEdit, NewControl};
        use std::io::Cursor;

        let project =
            super::create_workbook_project("", "ThisWorkbook", &["Sheet1".into()]).unwrap();
        let project = super::append_blank_form(project).unwrap();
        let initial = {
            let mut file = cfb::CompoundFile::open(Cursor::new(&project)).unwrap();
            super::read_stream(&mut file, "/UserForm1/f", super::MAX_DIRECTORY_BYTES).unwrap()
        };
        let mut design = super::super::form::FormDesign::read(initial.clone()).unwrap();
        design.resize(270., 190.).unwrap();
        design.rename_caption("Edited form").unwrap();
        let project = super::replace_form_design(project, "UserForm1", &design.bytes).unwrap();
        let project = super::edit_form_controls(
            project,
            "UserForm1",
            &ControlEdit::Append(NewControl::Label),
        )
        .unwrap();
        let mut file = cfb::CompoundFile::open(Cursor::new(project)).unwrap();
        let edited =
            super::read_stream(&mut file, "/UserForm1/f", super::MAX_DIRECTORY_BYTES).unwrap();
        let frame = super::read_stream(
            &mut file,
            "/UserForm1/\u{3}VBFrame",
            super::MAX_DIRECTORY_BYTES,
        )
        .unwrap();

        assert_eq!(&edited[20..24], &initial[20..24]); // ShapeCookie
        assert_eq!(&edited[36..44], &initial[36..44]); // LogicalSize
        let frame = String::from_utf8(frame).unwrap();
        assert!(frame.contains("   TypeInfoVer = 1\r\n"));
        assert!(frame.contains("   ClientHeight = 3800\r\n"));
        assert!(frame.contains("   ClientWidth = 5400\r\n"));
        assert!(frame.contains("   Caption = \"Edited form\"\r\n"));
        let design = super::super::form::FormDesign::read(edited).unwrap();
        assert_eq!(design.caption(), Some("Edited form"));
        assert_eq!(design.sites.len(), 1);
    }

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

    #[test]
    fn vba_inserts_an_omitted_vbframe_caption_in_the_project_code_page() {
        let frame = b"VERSION 5.00\r\nBegin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserForm1\r\n   ClientWidth = 1200\r\nEnd\r\n";
        let properties = [
            ("Caption", "\"日本語\"".into()),
            ("ClientWidth", "1440".into()),
        ];
        assert!(update_form_frame(frame, 1252, &properties).is_err());
        let edited = update_form_frame(frame, 932, &properties).unwrap();
        let encoding = codepage::to_encoding(932).unwrap();
        assert_eq!(
            encoding.decode_without_bom_handling(&edited).0,
            "VERSION 5.00\r\nBegin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserForm1\r\n   ClientWidth = 1440\r\n   Caption = \"日本語\"\r\nEnd\r\n"
        );
    }

    #[test]
    fn vba_resizes_vbframe_dimensions_stored_as_fractional_twips() {
        let original = b"   ClientHeight = 4668.0002\r\n   ClientWidth = 9168.001 ' saved\r\n";
        let edit = [("ClientWidth", "1520".into())];
        assert_eq!(
            update_form_frame(original, 1252, &edit).unwrap(),
            b"   ClientHeight = 4668.0002\r\n   ClientWidth = 1520 ' saved\r\n"
        );
        assert!(update_form_frame(b"ClientWidth = 9168.\r\n", 1252, &edit).is_err());
        assert!(update_form_frame(b"ClientWidth = 9168.001junk\r\n", 1252, &edit).is_err());
    }

    #[test]
    fn vba_clones_a_vbframe_designer_name_in_its_original_code_page() {
        let original = "VERSION 5.00\r\nBegin\t{C62A69F0-16DC-11CE-9E98-00AA00574A4F}\t見積表 \r\n   Caption = \"見積表\"\r\nEnd\r\n";
        let encoding = codepage::to_encoding(932).unwrap();
        let mut frame = encoding.encode(original).0.into_owned();
        assert!(super::rename_form_designer(&mut frame, 932, "見積", "UserForm1").is_err());
        super::rename_form_designer(&mut frame, 932, "見積表", "UserForm1").unwrap();
        assert_eq!(
            encoding.decode_without_bom_handling(&frame).0,
            original.replace("}\t見積表 ", "}\tUserForm1 ")
        );
    }

    #[test]
    fn vba_extends_an_existing_forms_project_without_inserting_a_package_record() {
        use std::{io::Cursor, path::Path};

        let project =
            super::create_workbook_project("", "ThisWorkbook", &["Sheet1".into()]).unwrap();
        let project = super::append_blank_form(project).unwrap();
        let mut file = cfb::CompoundFile::open(Cursor::new(project)).unwrap();
        let metadata =
            super::read_stream(&mut file, "/PROJECT", super::MAX_DIRECTORY_BYTES).unwrap();
        let metadata = String::from_utf8(metadata).unwrap();
        let metadata = metadata
            .split_inclusive('\n')
            .filter(|line| !line.starts_with("Package="))
            .collect::<String>();
        let expected = metadata.replace(
            "BaseClass=UserForm1\r\n",
            "BaseClass=UserForm1\r\nBaseClass=UserForm2\r\n",
        );
        super::write_stream(&mut file, Path::new("/PROJECT"), metadata.as_bytes()).unwrap();
        file.flush().unwrap();
        let copied = super::append_blank_form(file.into_inner().into_inner()).unwrap();
        let mut file = cfb::CompoundFile::open(Cursor::new(copied)).unwrap();
        let metadata =
            super::read_stream(&mut file, "/PROJECT", super::MAX_DIRECTORY_BYTES).unwrap();
        assert_eq!(String::from_utf8(metadata).unwrap(), expected);
    }
}

fn source_lines(source: &str) -> impl Iterator<Item = &str> {
    super::physical_lines(source).map(|line| line.trim_end_matches(super::VBA_LINE_BREAKS))
}

fn source_crlf(source: &str) -> String {
    if source.is_empty() {
        return "\r\n".into();
    }
    source_lines(source)
        .flat_map(|line| [line, "\r\n"])
        .collect()
}

fn attributes(source: &str) -> Vec<&str> {
    source_lines(source)
        .map(str::trim_start)
        .filter(|line| {
            line.split_ascii_whitespace()
                .next()
                .is_some_and(|keyword| keyword.eq_ignore_ascii_case("Attribute"))
        })
        .collect()
}

pub(super) fn edit_references(
    bytes: Vec<u8>,
    edit: &super::references::Edit,
) -> Result<Vec<u8>, String> {
    std::panic::catch_unwind(|| {
        inspect_project(bytes.clone())?;
        let project = super::open_directory(&bytes)?;
        let file =
            cfb::CompoundFile::open(Cursor::new(bytes)).map_err(|error| error.to_string())?;
        let mut directory = project
            .decompress_stream_from("/VBA/dir", 0)
            .map_err(|error| error.to_string())?;
        let (_, end, _, _) = directory_layout(&directory, &project.modules)
            .ok_or("Could not verify the VBA module directory")?;
        directory.truncate(end + 6);
        super::references::apply(&mut directory, edit)?;
        let result = write_portable_project(file, &project, directory, BTreeMap::new())?;
        inspect_project(result.clone())?;
        super::references::inspect(&result)?;
        Ok(result)
    })
    .map_err(|_| "Invalid or unsupported VBA reference records".to_string())?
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
    let edited = source_crlf(edited);
    let (encoded, _, loss) = encoding.encode(&edited);
    if loss || encoded.len() > MAX_MODULE_BYTES {
        return Err("The source cannot be written in the workbook's VBA code page or exceeds its size limit".into());
    }
    let mut directory = project
        .decompress_stream_from("/VBA/dir", 0)
        .map_err(|error| error.to_string())?;
    let (_, end, _, _) = directory_layout(&directory, &project.modules)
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
    let (_, _, offsets, _) = directory_layout(&directory, &project.modules)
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
) -> Option<(usize, usize, Vec<usize>, Vec<std::ops::Range<usize>>)> {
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
            let (end, offsets, records) = offsets_from_records(directory, pos + 16, modules)?;
            Some((pos, end, offsets, records))
        });
    let offsets = matching.next()?;
    matching.next().is_none().then_some(offsets)
}

fn offsets_from_records(
    directory: &[u8],
    mut pos: usize,
    modules: &[ovba::Module],
) -> Option<(usize, Vec<usize>, Vec<std::ops::Range<usize>>)> {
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
    let mut records = Vec::with_capacity(modules.len());
    for module in modules {
        let start = pos;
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
        records.push(start..pos);
    }
    record(directory, &mut pos, 0x10)?;
    directory
        .get(pos..)?
        .iter()
        .all(|&byte| byte == 0)
        .then_some((pos - 6, offsets, records))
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
