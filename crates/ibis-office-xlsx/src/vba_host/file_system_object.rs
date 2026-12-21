// SPDX-License-Identifier: AGPL-3.0-only

use ibis_vba::{HostError, ObjectHandle, Value};

const BASE: u64 = (1 << 58) | (1 << 49);
const MAX_OBJECTS: u64 = 4096;
const STREAM_BASE: u64 = BASE | (1 << 32);
const FILE_BASE: u64 = BASE | (1 << 33);
const FOLDER_BASE: u64 = BASE | (1 << 34);
const FILES_BASE: u64 = BASE | (1 << 35);
const FOLDERS_BASE: u64 = BASE | (1 << 36);
const ORDINARY_FILE_ATTRIBUTES: i32 = 1 | 2 | 4 | 32 | 64;
const MAX_STREAM_BYTES: usize = 8 * 1024 * 1024;

#[derive(Default)]
pub(super) struct Objects {
    roots: u64,
    streams: Vec<Option<TextStream>>,
    files: Vec<std::path::PathBuf>,
    folders: Vec<std::path::PathBuf>,
    open_units: usize,
}

impl Objects {
    pub(super) fn create(&mut self) -> Result<Value, HostError> {
        if self.roots == MAX_OBJECTS {
            return Err(HostError::new(28, "VBA FileSystemObject limit exceeded"));
        }
        let handle = ObjectHandle(BASE + self.roots);
        self.roots += 1;
        Ok(Value::Object(handle))
    }

    pub(super) fn contains(&self, handle: ObjectHandle) -> bool {
        (BASE..BASE + self.roots).contains(&handle.0)
    }

    pub(super) fn folder_object_type(&self, handle: ObjectHandle) -> Option<&'static str> {
        [
            (FOLDER_BASE, "Folder"),
            (FILES_BASE, "Files"),
            (FOLDERS_BASE, "Folders"),
        ]
        .into_iter()
        .find_map(|(base, class)| self.folder_index(handle, base).map(|_| class))
    }

    fn folder_index(&self, handle: ObjectHandle, base: u64) -> Option<usize> {
        let index = usize::try_from(handle.0.checked_sub(base)?).ok()?;
        (index < self.folders.len()).then_some(index)
    }

    pub(super) fn folder(
        &mut self,
        workbook: Option<&str>,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let input = match arguments {
            [] | [Value::Missing] => {
                return Err(HostError::new(449, "GetFolder requires FolderSpec"));
            }
            [Value::Text(path)] => path,
            [_] => return Err(HostError::new(13, "GetFolder requires a folder path")),
            _ => return Err(HostError::new(450, "GetFolder takes one argument")),
        };
        let (path, _, _) = super::workbook_input::folder_info(workbook, input)?;
        if let Some(index) = self.folders.iter().position(|existing| *existing == path) {
            return Ok(Some(Value::Object(ObjectHandle(
                FOLDER_BASE + index as u64,
            ))));
        }
        if self.folders.len() == MAX_OBJECTS as usize {
            return Err(HostError::new(28, "VBA Folder object limit exceeded"));
        }
        let handle = ObjectHandle(FOLDER_BASE + self.folders.len() as u64);
        self.folders.push(path);
        Ok(Some(Value::Object(handle)))
    }

    pub(super) fn folder_member(
        &mut self,
        handle: ObjectHandle,
        workbook: Option<&str>,
        name: &str,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if let Some(index) = self.folder_index(handle, FOLDER_BASE) {
            if !arguments.is_empty() {
                return Err(HostError::new(450, "Folder properties take no arguments"));
            }
            let folder = self.folders[index].to_string_lossy();
            let (path, metadata, attributes) =
                super::workbook_input::folder_info(workbook, &folder)?;
            let collection = match name {
                "files" => Some(FILES_BASE),
                "subfolders" => Some(FOLDERS_BASE),
                _ => None,
            };
            if let Some(base) = collection {
                self.validate_folder_collection(workbook, index)?;
                return Ok(Some(Value::Object(ObjectHandle(base + index as u64))));
            }
            if name == "parentfolder" {
                let parent = path
                    .parent()
                    .ok_or_else(|| HostError::new(76, "No parent folder is available"))?;
                return self.folder(
                    workbook,
                    &[Value::Text(parent.to_string_lossy().into_owned())],
                );
            }
            return metadata_value(&path, &metadata, attributes, name);
        }
        let folders = self.folder_index(handle, FOLDERS_BASE).is_some();
        let index = self
            .folder_index(handle, if folders { FOLDERS_BASE } else { FILES_BASE })
            .ok_or_else(|| HostError::new(91, "Folder collection is unavailable"))?;
        self.validate_folder_collection(workbook, index)?;
        match (name, arguments) {
            ("count", []) => {
                let names = list_folder_items(workbook, folders)?;
                Ok(Some(Value::Long(names.len() as i32)))
            }
            ("item", [Value::Text(key)]) => {
                let path = super::workbook_input::qualified_path(workbook, key)?;
                if path == self.folders[index] {
                    return Err(HostError::new(9, "The collection key must name a child"));
                }
                if folders {
                    self.folder(workbook, arguments)
                } else {
                    self.file(workbook, arguments)
                }
            }
            ("item", [] | [Value::Missing]) => {
                Err(HostError::new(449, "A folder collection key is required"))
            }
            ("item", [_]) => Err(HostError::new(
                13,
                "The folder collection requires a file or folder name",
            )),
            ("count" | "item", _) => {
                Err(HostError::new(450, "Invalid folder collection arguments"))
            }
            _ => Ok(None),
        }
    }

    pub(super) fn folder_collection_items(
        &mut self,
        handle: ObjectHandle,
        workbook: Option<&str>,
    ) -> Result<Option<Vec<Value>>, HostError> {
        let (index, folders) = if let Some(index) = self.folder_index(handle, FILES_BASE) {
            (index, false)
        } else if let Some(index) = self.folder_index(handle, FOLDERS_BASE) {
            (index, true)
        } else {
            return Ok(None);
        };
        self.validate_folder_collection(workbook, index)?;
        let names = list_folder_items(workbook, folders)?;
        if names.len() > MAX_OBJECTS as usize {
            return Err(HostError::new(
                28,
                "Too many VBA folder entries to enumerate",
            ));
        }
        names
            .into_iter()
            .map(|name| {
                let args = [Value::Text(name)];
                if folders {
                    self.folder(workbook, &args)
                } else {
                    self.file(workbook, &args)
                }
                .map(|item| item.expect("a folder entry produces a handle"))
            })
            .collect::<Result<_, _>>()
            .map(Some)
    }

    fn validate_folder_collection(
        &self,
        workbook: Option<&str>,
        index: usize,
    ) -> Result<(), HostError> {
        if super::workbook_input::qualified_path(workbook, ".")? == self.folders[index] {
            return Ok(());
        }
        Err(HostError::new(
            70,
            "VBA can enumerate only the workbook folder",
        ))
    }

    pub(super) fn file_index(&self, handle: ObjectHandle) -> Option<usize> {
        let index = usize::try_from(handle.0.checked_sub(FILE_BASE)?).ok()?;
        (index < self.files.len()).then_some(index)
    }

    pub(super) fn file(
        &mut self,
        workbook: Option<&str>,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let input = match arguments {
            [] | [Value::Missing] => return Err(HostError::new(449, "GetFile requires FileSpec")),
            [Value::Text(path)] => path,
            [_] => return Err(HostError::new(13, "GetFile requires a file path")),
            _ => return Err(HostError::new(450, "GetFile takes one argument")),
        };
        let (path, _, _) = super::workbook_input::file_info(workbook, input)?;
        if self.files.len() == MAX_OBJECTS as usize {
            return Err(HostError::new(28, "VBA File object limit exceeded"));
        }
        let handle = ObjectHandle(FILE_BASE + self.files.len() as u64);
        self.files.push(path);
        Ok(Some(Value::Object(handle)))
    }

    pub(super) fn file_member(
        &mut self,
        index: usize,
        workbook: Option<&str>,
        name: &str,
        arguments: &[Value],
        code_page: u16,
        allow_writes: bool,
    ) -> Result<Option<Value>, HostError> {
        let input = self.files[index]
            .to_str()
            .ok_or_else(|| HostError::new(75, "Invalid file name"))?;
        if name == "openastextstream" {
            if arguments.len() > 2 {
                return Err(HostError::new(
                    450,
                    "OpenAsTextStream takes at most two arguments",
                ));
            }
            #[cfg(not(target_family = "wasm"))]
            return self.open_text_file(
                workbook,
                "opentextfile",
                &[
                    Value::Text(input.to_owned()),
                    arguments.first().cloned().unwrap_or(Value::Missing),
                    Value::Boolean(false),
                    arguments.get(1).cloned().unwrap_or(Value::Missing),
                ],
                code_page,
                allow_writes,
            );
            #[cfg(target_family = "wasm")]
            {
                let _ = (code_page, allow_writes);
                return Err(HostError::new(70, "The file system is unavailable"));
            }
        }
        let (path, metadata, attributes) = super::workbook_input::file_info(workbook, input)?;
        if !arguments.is_empty() {
            return Err(HostError::new(450, "File properties take no arguments"));
        }
        if name == "parentfolder" {
            let parent = path
                .parent()
                .ok_or_else(|| HostError::new(76, "No parent folder is available"))?;
            return self.folder(
                workbook,
                &[Value::Text(parent.to_string_lossy().into_owned())],
            );
        }
        metadata_value(&path, &metadata, attributes, name)
    }

    pub(super) fn stream_index(&self, handle: ObjectHandle) -> Option<usize> {
        let index = usize::try_from(handle.0.checked_sub(STREAM_BASE)?).ok()?;
        (index < self.streams.len()).then_some(index)
    }

    #[cfg(not(target_family = "wasm"))]
    pub(super) fn open_text_file(
        &mut self,
        workbook: Option<&str>,
        name: &str,
        arguments: &[Value],
        code_page: u16,
        allow_writes: bool,
    ) -> Result<Option<Value>, HostError> {
        let (path, rest) = arguments
            .split_first()
            .ok_or_else(|| HostError::new(449, "OpenTextFile requires FileName"))?;
        if rest.len() > 3 {
            return Err(HostError::new(450, "OpenTextFile takes four arguments"));
        }
        let Value::Text(path) = path else {
            return Err(HostError::new(13, "OpenTextFile requires a file path"));
        };
        let number = |index, default| match rest.get(index) {
            None | Some(Value::Missing) => Ok(default),
            Some(value) => value
                .clone()
                .into_long()
                .map_err(|(number, message)| HostError::new(number, message)),
        };
        let (mode, create, overwrite, format) = if name == "createtextfile" {
            if rest.len() > 2 {
                return Err(HostError::new(450, "CreateTextFile takes three arguments"));
            }
            (
                2,
                true,
                number(0, -1)? != 0,
                if number(1, 0)? == 0 { 0 } else { -1 },
            )
        } else {
            (number(0, 1)?, number(1, 0)? != 0, true, number(2, 0)?)
        };
        if !matches!(mode, 1 | 2 | 8) || !matches!(format, -2..=0) {
            return Err(HostError::new(5, "Invalid TextStream mode or format"));
        }
        if self.streams.len() == MAX_OBJECTS as usize {
            return Err(HostError::new(28, "VBA text stream object limit exceeded"));
        }
        if !allow_writes && (mode != 1 || create) {
            return Err(HostError::new(
                70,
                "Workbook copy debugging cannot write files",
            ));
        }
        if mode != 1 {
            let mut file =
                super::workbook_input::text_output(workbook, path, mode == 8, create, overwrite)?;
            let unicode = format == -1;
            if unicode && file.metadata().map_err(stream_io_error)?.len() == 0 {
                std::io::Write::write_all(&mut file, &[0xff, 0xfe]).map_err(stream_io_error)?;
            }
            let handle = ObjectHandle(STREAM_BASE + self.streams.len() as u64);
            self.streams.push(Some(TextStream {
                text: Vec::new(),
                offset: 0,
                line: 1,
                column: 1,
                writer: Some(StreamWriter {
                    file,
                    unicode,
                    code_page,
                    written_bytes: 0,
                    last_cr: false,
                }),
            }));
            return Ok(Some(Value::Object(handle)));
        }
        let bytes =
            match super::workbook_input::read_sibling(workbook, path, MAX_STREAM_BYTES as u64) {
                Ok((_, bytes)) => bytes,
                Err(error) if error.number == 53 && create => {
                    super::workbook_input::create_output(workbook, path, false)?;
                    Vec::new()
                }
                Err(error) => return Err(error),
            };
        let text = match format {
            -1 => {
                let bytes = bytes.strip_prefix(&[0xff, 0xfe]).unwrap_or(&bytes);
                let (units, remainder) = bytes.as_chunks::<2>();
                if !remainder.is_empty() {
                    return Err(HostError::new(5, "Invalid Unicode text file"));
                }
                units
                    .iter()
                    .copied()
                    .map(u16::from_le_bytes)
                    .collect::<Vec<_>>()
            }
            _ => {
                let encoding = codepage::to_encoding_no_replacement(code_page)
                    .ok_or_else(|| HostError::new(5, "The text file code page is unavailable"))?;
                encoding
                    .decode_without_bom_handling(&bytes)
                    .0
                    .encode_utf16()
                    .collect()
            }
        };
        let open_units = self
            .open_units
            .checked_add(text.len())
            .filter(|&units| units <= MAX_STREAM_BYTES / 2)
            .ok_or_else(|| HostError::new(28, "VBA open text streams exceed the byte limit"))?;
        let handle = ObjectHandle(STREAM_BASE + self.streams.len() as u64);
        self.streams.push(Some(TextStream {
            text,
            offset: 0,
            line: 1,
            column: 1,
            writer: None,
        }));
        self.open_units = open_units;
        Ok(Some(Value::Object(handle)))
    }

    pub(super) fn stream_member(
        &mut self,
        index: usize,
        name: &str,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let stream = self.streams[index]
            .as_mut()
            .ok_or_else(|| HostError::new(62, "The TextStream is closed"))?;
        if name == "close" && arguments.is_empty() {
            if let Some(writer) = &mut stream.writer {
                std::io::Write::flush(&mut writer.file).map_err(stream_io_error)?;
            }
            self.open_units -= stream.text.len();
            self.streams[index] = None;
            return Ok(Some(Value::Empty));
        }
        stream.member(name, arguments)
    }
}

fn list_folder_items(workbook: Option<&str>, folders: bool) -> Result<Vec<String>, HostError> {
    let attributes = ORDINARY_FILE_ATTRIBUTES | if folders { 16 } else { 0 };
    let mut names = super::workbook_input::matching_files(workbook, "*", attributes)?;
    if folders {
        names.retain(|name| super::workbook_input::folder_info(workbook, name).is_ok());
    }
    Ok(names)
}

fn metadata_value(
    path: &std::path::Path,
    metadata: &std::fs::Metadata,
    attributes: i16,
    name: &str,
) -> Result<Option<Value>, HostError> {
    let timestamp = |time: std::io::Result<std::time::SystemTime>| {
        let time = time.map_err(|error| HostError::new(75, error.to_string()))?;
        Value::from_system_time(time).map_err(|(number, message)| HostError::new(number, message))
    };
    Ok(Some(match name {
        "name" => Value::Text(
            path.file_name()
                .unwrap_or_else(|| path.as_os_str())
                .to_string_lossy()
                .into_owned(),
        ),
        "path" => Value::Text(path.to_string_lossy().into_owned()),
        "size" if metadata.is_file() => i32::try_from(metadata.len())
            .map_or_else(|_| Value::Double(metadata.len() as f64), Value::Long),
        "attributes" => Value::Long(i32::from(attributes)),
        "datecreated" => timestamp(metadata.created())?,
        "datelastmodified" => timestamp(metadata.modified())?,
        "datelastaccessed" => timestamp(metadata.accessed())?,
        _ => return Ok(None),
    }))
}

struct TextStream {
    text: Vec<u16>,
    offset: usize,
    line: i32,
    column: i32,
    writer: Option<StreamWriter>,
}

struct StreamWriter {
    file: std::fs::File,
    unicode: bool,
    code_page: u16,
    written_bytes: usize,
    last_cr: bool,
}

fn stream_io_error(error: std::io::Error) -> HostError {
    HostError::new(75, format!("TextStream file write failed: {error}"))
}

impl StreamWriter {
    #[cfg(not(target_family = "wasm"))]
    fn write(&mut self, units: &[u16]) -> Result<(), HostError> {
        let bytes = if self.unicode {
            units
                .iter()
                .flat_map(|&unit| u16::to_le_bytes(unit))
                .collect::<Vec<_>>()
        } else {
            let encoding = codepage::to_encoding_no_replacement(self.code_page)
                .ok_or_else(|| HostError::new(5, "The text file code page is unavailable"))?;
            let text = String::from_utf16_lossy(units);
            let (bytes, _, replaced) = encoding.encode(&text);
            if replaced {
                let mut result = Vec::with_capacity(text.len());
                for character in text.chars() {
                    let mut utf8 = [0; 4];
                    let (encoded, _, replaced) = encoding.encode(character.encode_utf8(&mut utf8));
                    if replaced {
                        result.push(b'?');
                    } else {
                        result.extend_from_slice(&encoded);
                    }
                }
                result
            } else {
                bytes.into_owned()
            }
        };
        let count = self
            .written_bytes
            .checked_add(bytes.len())
            .filter(|&len| len <= MAX_STREAM_BYTES)
            .ok_or_else(|| HostError::new(28, "VBA TextStream write exceeds the byte limit"))?;
        std::io::Write::write_all(&mut self.file, &bytes).map_err(stream_io_error)?;
        self.written_bytes = count;
        Ok(())
    }

    #[cfg(target_family = "wasm")]
    fn write(&mut self, _: &[u16]) -> Result<(), HostError> {
        Err(HostError::new(70, "The file system is unavailable"))
    }
}

impl TextStream {
    fn line_end(&self) -> usize {
        self.text[self.offset..]
            .iter()
            .position(|&unit| matches!(unit, 10 | 13))
            .map_or(self.text.len(), |length| self.offset + length)
    }

    fn advance(&mut self, end: usize) {
        for index in self.offset..end {
            match self.text[index] {
                10 if index > 0 && self.text[index - 1] == 13 => {}
                10 | 13 => {
                    self.line += 1;
                    self.column = 1;
                }
                _ => self.column += 1,
            }
        }
        self.offset = end;
    }

    fn member(&mut self, name: &str, arguments: &[Value]) -> Result<Option<Value>, HostError> {
        if let Some(writer) = &mut self.writer {
            if matches!(
                name,
                "read"
                    | "readline"
                    | "readall"
                    | "skip"
                    | "skipline"
                    | "atendofline"
                    | "atendofstream"
            ) {
                return Err(HostError::new(54, "The TextStream is open for writing"));
            }
            if matches!(name, "write" | "writeline" | "writeblanklines") {
                let mut units = match (name, arguments) {
                    ("writeblanklines", [count]) => {
                        let count = count
                            .clone()
                            .into_long()
                            .map_err(|(number, message)| HostError::new(number, message))?;
                        let count = usize::try_from(count)
                            .ok()
                            .filter(|&count| count <= MAX_STREAM_BYTES / 4)
                            .ok_or_else(|| HostError::new(5, "Invalid line count"))?;
                        [13_u16, 10].repeat(count)
                    }
                    ("writeline", [] | [Value::Missing | Value::Empty]) => Vec::new(),
                    ("write" | "writeline", [Value::Text(text)]) => text.encode_utf16().collect(),
                    ("write" | "writeline", [Value::Utf16(text)]) => text.clone(),
                    ("write", [Value::Empty]) => Vec::new(),
                    (_, [] | [Value::Missing]) => {
                        return Err(HostError::new(449, "Missing TextStream write argument"));
                    }
                    (_, [Value::Null]) => return Err(HostError::new(94, "Invalid use of Null")),
                    (_, [_]) => {
                        return Err(HostError::new(13, "Invalid TextStream write argument"));
                    }
                    _ => {
                        return Err(HostError::new(
                            450,
                            "TextStream write methods take one argument",
                        ));
                    }
                };
                if name == "writeline" {
                    units.extend([13, 10]);
                }
                writer.write(&units)?;
                for unit in units {
                    match unit {
                        10 if writer.last_cr => {}
                        10 | 13 => {
                            self.line += 1;
                            self.column = 1;
                        }
                        _ => self.column += 1,
                    }
                    writer.last_cr = unit == 13;
                }
                return Ok(Some(Value::Empty));
            }
        }
        let current = self.offset;
        if matches!(name, "atendofline" | "atendofstream" | "line" | "column") {
            if !arguments.is_empty() {
                return Err(HostError::new(
                    450,
                    "TextStream properties take no arguments",
                ));
            }
            return Ok(Some(match name {
                "atendofline" => Value::Boolean(self.line_end() == current),
                "atendofstream" => Value::Boolean(current == self.text.len()),
                "line" => Value::Long(self.line),
                _ => Value::Long(self.column),
            }));
        }
        let eof = || HostError::new(62, "Input past end of file");
        let (end, advance) = match name {
            "read" | "skip" => {
                let [count] = arguments else {
                    return Err(HostError::new(
                        if arguments.is_empty() { 449 } else { 450 },
                        "Specify one character count",
                    ));
                };
                let count = count
                    .clone()
                    .into_long()
                    .map_err(|(number, message)| HostError::new(number, message))?;
                let count = usize::try_from(count)
                    .map_err(|_| HostError::new(5, "Invalid character count"))?;
                if count > 0 && current == self.text.len() {
                    return Err(eof());
                }
                let end = current.saturating_add(count).min(self.text.len());
                (end, end)
            }
            "readline" | "skipline" => {
                if !arguments.is_empty() {
                    return Err(HostError::new(
                        450,
                        "TextStream line methods take no arguments",
                    ));
                }
                if current == self.text.len() {
                    return Err(eof());
                }
                let end = self.line_end();
                let newline = match self.text.get(end..) {
                    Some([13, 10, ..]) => 2,
                    Some([13 | 10, ..]) => 1,
                    _ => 0,
                };
                (end, end + newline)
            }
            "readall" => {
                if !arguments.is_empty() {
                    return Err(HostError::new(450, "ReadAll takes no arguments"));
                }
                (self.text.len(), self.text.len())
            }
            "close" => return Err(HostError::new(450, "Close takes no arguments")),
            "write" | "writeline" | "writeblanklines" => {
                return Err(HostError::new(54, "The TextStream is open for reading"));
            }
            _ => return Ok(None),
        };
        let value = if matches!(name, "skip" | "skipline") {
            Value::Empty
        } else {
            Value::from_utf16(self.text[current..end].to_vec())
        };
        self.advance(advance);
        Ok(Some(value))
    }
}

pub(super) fn parameters(name: &str) -> &'static [&'static str] {
    match name {
        "buildpath" => &["path", "name"],
        "opentextfile" => &["filename", "iomode", "create", "format"],
        "createtextfile" => &["filename", "overwrite", "unicode"],
        "fileexists" | "getfile" => &["filespec"],
        "folderexists" | "getfolder" => &["folderspec"],
        "getabsolutepathname"
        | "getbasename"
        | "getdrivename"
        | "getextensionname"
        | "getfilename"
        | "getparentfoldername" => &["pathspec"],
        _ => &[],
    }
}

pub(super) fn member(
    workbook: Option<&str>,
    name: &str,
    arguments: &[Value],
) -> Result<Option<Value>, HostError> {
    let parameters = parameters(name);
    if parameters.is_empty() {
        return Ok(None);
    }
    if arguments.len() > parameters.len() {
        return Err(HostError::new(450, "Too many FileSystemObject arguments"));
    }
    let text = |index| match arguments.get(index) {
        Some(Value::Text(text)) => Ok(text.as_str()),
        Some(Value::Empty) => Ok(""),
        Some(Value::Null) => Err(HostError::new(94, "Invalid use of Null")),
        Some(Value::Missing) | None => {
            Err(HostError::new(449, "Missing FileSystemObject argument"))
        }
        _ => Err(HostError::new(13, "A file path must be a string")),
    };
    let path = text(0)?;
    let drive = drive_name(path);
    let tail = path[drive.len()..].trim_end_matches(['/', '\\']);
    let leaf = tail.rsplit(['/', '\\']).next().unwrap_or_default();
    let (base, extension) = leaf.rsplit_once('.').unwrap_or((leaf, ""));
    Ok(Some(match name {
        "getfilename" => Value::Text(leaf.into()),
        "getbasename" => Value::Text(base.into()),
        "getextensionname" => Value::Text(extension.into()),
        "getdrivename" => Value::Text(drive.into()),
        "getparentfoldername" => {
            let parent = tail
                .rfind(['/', '\\'])
                .map_or(drive, |index| &path[..drive.len() + index.max(1)]);
            Value::Text(parent.into())
        }
        "buildpath" => {
            let name = text(1)?;
            let separator = if !cfg!(windows) && path.contains('/') && !path.contains('\\') {
                '/'
            } else {
                '\\'
            };
            let mut result = path.to_owned();
            if !path.is_empty()
                && !name.is_empty()
                && !path.ends_with(['/', '\\', ':'])
                && !name.starts_with(['/', '\\'])
            {
                result.push(separator);
            }
            result.push_str(name);
            Value::Text(result)
        }
        "fileexists" | "folderexists" => {
            Value::Boolean(path_exists(workbook, path, name == "folderexists"))
        }
        "getabsolutepathname" => Value::Text(absolute_path(workbook, path)?),
        _ => unreachable!(),
    }))
}

fn drive_name(path: &str) -> &str {
    let bytes = path.as_bytes();
    if let [letter, b':', ..] = bytes
        && letter.is_ascii_alphabetic()
    {
        return &path[..2];
    }
    if let Some(tail) = path
        .strip_prefix("\\\\")
        .or_else(|| path.strip_prefix("//"))
    {
        let mut components = tail.splitn(3, ['/', '\\']);
        if let (Some(server), Some(share)) = (components.next(), components.next())
            && !server.is_empty()
            && !share.is_empty()
        {
            return &path[..3 + server.len() + share.len()];
        }
    }
    ""
}

#[cfg(not(target_family = "wasm"))]
fn absolute_path(workbook: Option<&str>, path: &str) -> Result<String, HostError> {
    Ok(super::workbook_input::qualified_path(workbook, path)?
        .to_string_lossy()
        .into_owned())
}

#[cfg(target_family = "wasm")]
fn absolute_path(_: Option<&str>, _: &str) -> Result<String, HostError> {
    Err(HostError::new(70, "The file system is unavailable"))
}

#[cfg(not(target_family = "wasm"))]
fn path_exists(workbook: Option<&str>, input: &str, want_directory: bool) -> bool {
    use std::path::Path;
    if want_directory
        && (input == "."
            || workbook.and_then(|path| Path::new(path).parent()) == Some(Path::new(input)))
    {
        return super::workbook_input::qualified_path(workbook, input).is_ok();
    }
    super::workbook_input::attributes(workbook, input)
        .is_ok_and(|attributes| (attributes & 16 != 0) == want_directory)
}

#[cfg(target_family = "wasm")]
fn path_exists(_: Option<&str>, _: &str, _: bool) -> bool {
    false
}

#[cfg(all(test, not(target_family = "wasm")))]
mod tests {
    use super::super::run_workbook_macro;

    #[test]
    fn vba_file_system_object_writes_overwrites_and_appends_workbook_local_text() {
        let folder = tempfile::tempdir().unwrap();
        let workbook = folder.path().join("Protected.xlsm");
        std::fs::write(&workbook, b"original").unwrap();
        std::fs::write(folder.path().join("older.txt"), b"old data").unwrap();
        let mut document =
            ibis_doc_model::Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        document.set_file(Some(workbook.to_string_lossy().into_owned()));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub Probe()
    Dim fs As Object, stream As Object
    Set fs = CreateObject("Scripting.FileSystemObject")
    Set stream = fs.CreateTextFile(Unicode:=True, FileName:="unicode.txt")
    stream.Write "先"
    Debug.Print stream.Line, stream.Column
    stream.WriteLine
    stream.WriteBlankLines 1
    stream.Close
    Set stream = fs.OpenTextFile("unicode.txt", 8, False, -1)
    stream.WriteLine "後"
    stream.Close
    Set stream = fs.OpenTextFile("older.txt", 2)
    stream.Write "new"
    stream.Close
    On Error Resume Next
    Set stream = fs.CreateTextFile("older.txt", False)
    Debug.Print Err.Number
    Err.Clear
    Set stream = fs.CreateTextFile("Protected.xlsm")
    Debug.Print Err.Number
    Err.Clear
    Set stream = fs.OpenTextFile("absent.txt", 8)
    Debug.Print Err.Number
End Sub
"#;
        let result = run_workbook_macro(&mut document, sheet, source, "Probe", &[]).unwrap();
        assert_eq!(result.immediate_output, ["1\t2", "58", "70", "53"]);
        let expected: Vec<_> = [0xfeff]
            .into_iter()
            .chain("先\r\n\r\n後\r\n".encode_utf16())
            .flat_map(u16::to_le_bytes)
            .collect();
        assert_eq!(
            std::fs::read(folder.path().join("unicode.txt")).unwrap(),
            expected
        );
        assert_eq!(
            std::fs::read(folder.path().join("older.txt")).unwrap(),
            b"new"
        );
        assert_eq!(std::fs::read(workbook).unwrap(), b"original");
        assert!(!folder.path().join("absent.txt").exists());
    }

    #[test]
    fn vba_file_system_object_reads_unicode_text_streams_and_tracks_crlf() {
        let folder = tempfile::tempdir().unwrap();
        let bytes: Vec<_> = [0xfeff]
            .into_iter()
            .chain("先\r\n後😀\nEnd".encode_utf16())
            .flat_map(u16::to_le_bytes)
            .collect();
        std::fs::write(folder.path().join("input.txt"), bytes).unwrap();
        let mut document =
            ibis_doc_model::Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        document.set_file(Some(
            folder
                .path()
                .join("Macros.xlsm")
                .to_string_lossy()
                .into_owned(),
        ));
        let sheet = document.presentation().slides[0].id;
        let result = run_workbook_macro(
            &mut document,
            sheet,
            r#"
Sub Check()
    Dim fs As Object, stream As Object
    Set fs = CreateObject("Scripting.FileSystemObject")
    Set stream = fs.OpenTextFile(Format:=-1, FileName:="input.txt")
    Debug.Print TypeName(stream), stream.Line, stream.Column
    Debug.Print stream.ReadLine, stream.Line, stream.Column
    Debug.Print stream.Read(1), stream.Column, Len(stream.ReadLine)
    stream.Skip 2
    Debug.Print stream.ReadAll, stream.AtEndOfStream
    On Error Resume Next
    Debug.Print stream.ReadLine
    Debug.Print Err.Number
    stream.Close
    Err.Clear
    Debug.Print stream.AtEndOfStream
    Debug.Print Err.Number
End Sub
"#,
            "Check",
            &[],
        )
        .unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "TextStream\t1\t1",
                "先\t2\t1",
                "後\t2\t2",
                "d\tTrue",
                "62",
                "62"
            ]
        );
    }

    #[test]
    fn vba_file_system_object_enumerates_scoped_files_and_subfolders() {
        let directory = tempfile::tempdir().unwrap();
        let workbook = directory.path().join("Book.xlsm");
        std::fs::write(directory.path().join("first.txt"), b"123").unwrap();
        std::fs::write(directory.path().join(".hidden.txt"), b"45").unwrap();
        std::fs::create_dir(directory.path().join("sub")).unwrap();
        std::fs::write(directory.path().join("sub/private.txt"), b"private").unwrap();
        #[cfg(unix)]
        std::os::unix::fs::symlink("first.txt", directory.path().join("link.txt")).unwrap();
        let mut document =
            ibis_doc_model::Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        document.set_file(Some(workbook.to_str().unwrap().into()));
        let sheet = document.presentation().slides[0].id;
        let result = super::super::run_workbook_macro(
            &mut document,
            sheet,
            r#"
Sub Probe()
    Dim fs As Object, root As Object, files As Object, children As Object, item As Object
    Dim bytes As Long
    Set fs = CreateObject("Scripting.FileSystemObject")
    Set root = fs.GetFolder(FolderSpec:=ThisWorkbook.Path)
    Set files = root.Files
    Set children = root.SubFolders
    Debug.Print TypeName(root), TypeName(files), TypeName(children), files.Count, children.Count
    For Each item In files
        bytes = bytes + item.Size
    Next item
    Debug.Print bytes, files("first.txt").Name, files.Item(Key:=".hidden.txt").Size
    For Each item In children
        Debug.Print item.Name, (item.ParentFolder Is root)
    Next item
    Set item = children("sub")
    Debug.Print item.Attributes And 16, (files("first.txt").ParentFolder Is root)
    On Error Resume Next
    Set item = fs.GetFolder("missing")
    Debug.Print Err.Number
    Err.Clear
    Set item = fs.GetFolder("../outside")
    Debug.Print Err.Number
    Err.Clear
    Debug.Print children.Item(Key:="sub").Files.Count
    Debug.Print Err.Number
End Sub
"#,
            "Probe",
            &[],
        )
        .unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "Folder\tFiles\tFolders\t2\t1",
                "5\tfirst.txt\t2",
                "sub\tTrue",
                "16\tTrue",
                "76",
                "70",
                "70",
            ]
        );
    }

    #[test]
    fn vba_file_system_object_getfile_reads_live_properties_and_opens_text_stream() {
        let directory = tempfile::tempdir().unwrap();
        let workbook = directory.path().join("Book.xlsm");
        let data = directory.path().join("Report.txt");
        std::fs::write(&data, "stage").unwrap();
        let mut document =
            ibis_doc_model::Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        document.set_file(Some(workbook.to_str().unwrap().into()));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Private item As Object
Sub Remember()
    Dim fs As Object, stream As Object
    Set fs = CreateObject("Scripting.FileSystemObject")
    Set item = fs.GetFile(FileSpec:="Report.txt")
    Debug.Print TypeName(item), item.Name, item.Size, VarType(item.DateLastModified)
    Debug.Print item.DateLastModified = FileDateTime("Report.txt")
    Set stream = item.OpenAsTextStream(IOMode:=1)
    Debug.Print stream.ReadAll()
    stream.Close
    On Error Resume Next
    Set item = fs.GetFile("Missing.txt")
    Debug.Print Err.Number
    Err.Clear
    Set stream = fs.GetFile("../Private.txt")
    Debug.Print Err.Number
End Sub
Sub CheckSize()
    Debug.Print item.Size
End Sub
Sub CheckDenied()
    On Error Resume Next
    Dim size As Long
    size = item.Size
    Debug.Print Err.Number
End Sub
"#;
        let mut runner = super::super::WorkbookMacro::load(source).unwrap();
        let first = runner
            .invoke(&mut document, sheet, "Remember", &[])
            .unwrap();
        assert_eq!(
            first.immediate_output,
            ["File\tReport.txt\t5\t7", "True", "stage", "53", "70"]
        );
        std::fs::write(&data, "updated report").unwrap();
        let changed = runner
            .invoke(&mut document, sheet, "CheckSize", &[])
            .unwrap();
        assert_eq!(changed.immediate_output, ["14"]);
        #[cfg(unix)]
        {
            let outside = tempfile::NamedTempFile::new().unwrap();
            std::fs::remove_file(&data).unwrap();
            std::os::unix::fs::symlink(outside.path(), &data).unwrap();
            let denied = runner
                .invoke(&mut document, sheet, "CheckDenied", &[])
                .unwrap();
            assert_eq!(denied.immediate_output, ["70"]);
        }
    }

    #[test]
    fn vba_file_system_object_supports_named_path_arguments_and_workbook_local_metadata() {
        let folder = tempfile::tempdir().unwrap();
        std::fs::write(folder.path().join("source.csv"), b"x\n").unwrap();
        std::fs::create_dir(folder.path().join("sub")).unwrap();
        let mut document =
            ibis_doc_model::Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        document.set_file(Some(
            folder
                .path()
                .join("Macros.xlsm")
                .to_string_lossy()
                .into_owned(),
        ));
        let sheet = document.presentation().slides[0].id;
        let code = r#"
Sub Check()
    Dim fs As Object, other As Object
    Set fs = CreateObject("Scripting.FileSystemObject")
    Set other = CreateObject("Scripting.FileSystemObject")
    Debug.Print TypeName(fs), fs Is other
    Debug.Print fs.GetFileName(PathSpec:="C:\temp\a.test.csv"), fs.GetBaseName("C:\temp\a.test.csv")
    Debug.Print fs.GetExtensionName("C:\temp\a.test.csv"), fs.GetParentFolderName("C:\temp\a.test.csv")
    Debug.Print fs.GetDriveName("\\srv\share\report.xlsx"), fs.GetFileName("C:")
    Debug.Print fs.BuildPath(Name:="source.csv", Path:="C:\temp"), fs.FileExists(FileSpec:="source.csv")
    Debug.Print fs.FolderExists("sub"), fs.FolderExists("."), fs.FileExists("sub")
    Debug.Print fs.FileExists("../source.csv"), fs.GetFileName(fs.GetAbsolutePathName("source.csv"))
    On Error Resume Next
    Debug.Print fs.GetAbsolutePathName("../source.csv")
    Debug.Print Err.Number
End Sub
"#;
        let result = run_workbook_macro(&mut document, sheet, code, "Check", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "FileSystemObject\tFalse",
                "a.test.csv\ta.test",
                "csv\tC:\\temp",
                "\\\\srv\\share\t",
                "C:\\temp\\source.csv\tTrue",
                "True\tTrue\tFalse",
                "False\tsource.csv",
                "70",
            ]
        );
    }
}
