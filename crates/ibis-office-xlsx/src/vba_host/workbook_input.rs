// SPDX-License-Identifier: AGPL-3.0-only

use std::ffi::OsStr;
use std::fs::{self, File, Metadata, OpenOptions};
use std::io::{self, BufReader, Read as _, Write as _};
use std::path::{Component, Path, PathBuf};
use std::time::SystemTime;

use ibis_vba::{HostError, SequentialInput};

pub(super) fn open(workbook: Option<&str>, input: &str) -> Result<SequentialInput, HostError> {
    let (file, metadata) = open_permitted(workbook, input)?;
    let length = i32::try_from(metadata.len())
        .map_err(|_| HostError::new(6, "Sequential input length exceeds a VBA Long"))?;
    Ok(SequentialInput {
        reader: Box::new(BufReader::new(file)),
        length: length as u32,
    })
}

pub(super) fn read_sibling(
    workbook: Option<&str>, input: &str, byte_limit: u64,
) -> Result<(PathBuf, Vec<u8>), HostError> {
    let root = workbook_root(workbook)?;
    let filename = permitted_name(&root, Path::new(input))?;
    let (file, metadata) = open_permitted(workbook, input)?;
    if metadata.len() > byte_limit {
        return Err(HostError::new(28, "The workbook input exceeds the byte limit"));
    }
    let mut bytes = Vec::new();
    file.take(byte_limit + 1).read_to_end(&mut bytes).map_err(file_error)?;
    if bytes.len() as u64 > byte_limit {
        return Err(HostError::new(28, "The workbook input exceeds the byte limit"));
    }
    Ok((root.join(filename), bytes))
}

pub(super) fn create_output(
    workbook: Option<&str>,
    input: &str,
    readable: bool,
) -> Result<File, HostError> {
    let mode = if readable {
        LocalFileMode::CreateReadWrite
    } else {
        LocalFileMode::Create
    };
    output(workbook, input, mode)
}

pub(super) fn append_output(workbook: Option<&str>, input: &str) -> Result<File, HostError> {
    output(workbook, input, LocalFileMode::Append)
}

pub(super) fn text_output(
    workbook: Option<&str>, path: &str, append: bool, create: bool, overwrite: bool,
) -> Result<File, HostError> {
    if !append && create && !overwrite {
        return create_output(workbook, path, false);
    }
    let mode = if append {
        if create { LocalFileMode::Append } else { LocalFileMode::AppendExisting }
    } else {
        LocalFileMode::WriteExisting
    };
    let file = match output(workbook, path, mode) {
        Ok(file) => file,
        Err(error) if error.number == 53 && create => create_output(workbook, path, false)?,
        Err(error) => return Err(error),
    };
    if !append {
        file.set_len(0).map_err(file_error)?;
    }
    Ok(file)
}


pub(super) fn copy_file(
    workbook: Option<&str>,
    source: &str,
    destination: &str,
    budget: u32,
) -> Result<u32, HostError> {
    let (input, metadata) = open_permitted(workbook, source)?;
    let budget_error = || HostError::new(28, "VBA file copy exceeds its execution limit");
    if metadata.len() > u64::from(budget) {
        return Err(budget_error());
    }
    let root = workbook_root(workbook)?;
    let filename = writable_name(workbook, &root, destination)?;
    let mut temporary = tempfile::NamedTempFile::new_in(&root).map_err(file_error)?;
    let copied =
        io::copy(&mut input.take(u64::from(budget) + 1), &mut temporary).map_err(file_error)?;
    if copied > u64::from(budget) {
        return Err(budget_error());
    }
    publish_new_file(temporary, &root.join(filename))?;
    Ok(copied as u32)
}

pub(super) fn prepare_copy_target(
    workbook: Option<&str>,
    destination: &str,
) -> Result<PathBuf, HostError> {
    let root = workbook_root(workbook)?;
    let filename = writable_name(workbook, &root, destination)?;
    let path = root.join(filename);
    match fs::symlink_metadata(&path) {
        Ok(_) => Err(HostError::new(58, "File already exists")),
        Err(error) if error.kind() == io::ErrorKind::NotFound => Ok(path),
        Err(error) => Err(file_error(error)),
    }
}

pub(super) fn publish_copy(target: PathBuf, bytes: &[u8]) -> Result<(), HostError> {
    let root = target.parent().ok_or_else(permission_denied)?;
    let mut temporary = tempfile::NamedTempFile::new_in(root).map_err(file_error)?;
    temporary.write_all(bytes).map_err(file_error)?;
    publish_new_file(temporary, &target)
}

fn publish_new_file(mut temporary: tempfile::NamedTempFile, path: &Path) -> Result<(), HostError> {
    temporary.flush().map_err(file_error)?;
    temporary.persist_noclobber(path).map_err(|error| {
        if error.error.kind() == io::ErrorKind::AlreadyExists {
            HostError::new(58, "File already exists")
        } else {
            file_error(error.error)
        }
    })?;
    Ok(())
}

fn output(workbook: Option<&str>, input: &str, mode: LocalFileMode) -> Result<File, HostError> {
    let root = workbook_root(workbook)?;
    let filename = writable_name(workbook, &root, input)?;
    let file = open_local(&root, filename, mode).map_err(|error| {
        if error.kind() == io::ErrorKind::AlreadyExists {
            HostError::new(58, "File already exists")
        } else {
            file_error(error)
        }
    })?;
    if matches!(mode, LocalFileMode::Append | LocalFileMode::AppendExisting | LocalFileMode::WriteExisting) {
        let info = file.metadata().map_err(file_error)?;
        if !info.is_file()
            || is_reparse_point(&info)
            || !has_single_link(&file, &info).map_err(file_error)?
        {
            return Err(permission_denied());
        }
        if let Some(workbook) = workbook
            && same_file(&file, Path::new(workbook)).map_err(file_error)?
        {
            return Err(permission_denied());
        }
    }
    Ok(file)
}

fn writable_name<'a>(
    workbook: Option<&str>,
    root: &Path,
    input: &'a str,
) -> Result<&'a OsStr, HostError> {
    let filename = permitted_name(root, Path::new(input))?;
    if workbook
        .and_then(|path| Path::new(path).file_name())
        .is_some_and(|workbook| {
            workbook
                .to_string_lossy()
                .eq_ignore_ascii_case(&filename.to_string_lossy())
        })
    {
        return Err(permission_denied());
    }
    Ok(filename)
}

pub(super) fn folder_info(
    workbook: Option<&str>,
    input: &str,
) -> Result<(PathBuf, Metadata, i16), HostError> {
    let path = qualified_path(workbook, input)?;
    let metadata = fs::symlink_metadata(&path).map_err(path_error)?;
    if metadata.is_symlink() || is_reparse_point(&metadata) {
        return Err(permission_denied());
    }
    if !metadata.is_dir() {
        return Err(HostError::new(76, "The VBA folder does not exist"));
    }
    let name = path.file_name().unwrap_or_else(|| path.as_os_str());
    let attributes = attribute_bits(name, &metadata);
    Ok((path, metadata, attributes))
}

pub(super) fn file_info(
    workbook: Option<&str>,
    input: &str,
) -> Result<(PathBuf, Metadata, i16), HostError> {
    let path = qualified_path(workbook, input)?;
    let (_file, metadata) = open_permitted(workbook, input)?;
    let name = path.file_name().ok_or_else(permission_denied)?;
    let attributes = attribute_bits(name, &metadata);
    Ok((path, metadata, attributes))
}

pub(super) fn modified_time(workbook: Option<&str>, input: &str) -> Result<SystemTime, HostError> {
    let (_file, metadata) = open_permitted(workbook, input)?;
    metadata
        .modified()
        .or_else(|_| metadata.created())
        .map_err(file_error)
}

const XLSX_FORMAT: i32 = 51;
const XLSM_FORMAT: i32 = 52;
const XLTM_FORMAT: i32 = 53;
const XLTX_FORMAT: i32 = 54;
const XLAM_FORMAT: i32 = 55;

pub(super) fn file_format_constant(name: &str) -> Option<i32> {
    Some(match name {
        "xlopenxmlworkbook" | "xlworkbookdefault" => XLSX_FORMAT,
        "xlopenxmlworkbookmacroenabled" => XLSM_FORMAT,
        "xlopenxmltemplatemacroenabled" => XLTM_FORMAT,
        "xlopenxmltemplate" => XLTX_FORMAT,
        "xlopenxmladdin" => XLAM_FORMAT,
        _ => return None,
    })
}

pub(super) fn file_format(source: Option<&ibis_formats::Source>) -> Result<i32, HostError> {
    let Some(source) = source else { return Ok(XLSX_FORMAT) };
    let mime = source.workbook_content_type()
        .map_err(|error| HostError::new(1004, error.to_string()))?;
    match mime.as_deref() {
        Some("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml") => Ok(XLSX_FORMAT),
        Some("application/vnd.ms-excel.sheet.macroEnabled.main+xml") => Ok(XLSM_FORMAT),
        Some("application/vnd.ms-excel.template.macroEnabled.main+xml") => Ok(XLTM_FORMAT),
        Some("application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml") => Ok(XLTX_FORMAT),
        Some("application/vnd.ms-excel.addin.macroEnabled.main+xml") => Ok(XLAM_FORMAT),
        _ => Err(HostError::new(1004, "The workbook file format is unavailable")),
    }
}

pub(super) fn qualified_path(workbook: Option<&str>, input: &str) -> Result<PathBuf, HostError> {
    let root = workbook_root(workbook)?;
    let request = Path::new(input);
    if request == Path::new(".")
        || request == root
        || workbook.and_then(|path| Path::new(path).parent()) == Some(request)
    {
        return Ok(root);
    }
    Ok(root.join(permitted_name(&root, request)?))
}

pub(super) fn attributes(workbook: Option<&str>, input: &str) -> Result<i16, HostError> {
    let root = workbook_root(workbook)?;
    let name = permitted_name(&root, Path::new(input))?;
    let metadata = fs::symlink_metadata(root.join(name)).map_err(file_error)?;
    if metadata.is_symlink()
        || is_reparse_point(&metadata)
        || !(metadata.is_file() || metadata.is_dir())
    {
        return Err(permission_denied());
    }
    Ok(attribute_bits(name, &metadata))
}

pub(super) fn matching_files(
    workbook: Option<&str>,
    input: &str,
    attributes: i32,
) -> Result<Vec<String>, HostError> {
    const MAX_DIRECTORY_ENTRIES: usize = 65_536;
    const MAX_WILDCARD_WORK: usize = 8_000_000;
    let root = workbook_root(workbook)?;
    if attributes == 8 {
        return Err(HostError::new(
            5,
            "The volume label is unavailable in this host",
        ));
    }
    let input = Path::new(input);
    let wildcard = permitted_name(&root, input)?
        .to_str()
        .ok_or_else(permission_denied)?;
    let wildcard = if cfg!(windows) && wildcard == "*.*" {
        "*"
    } else {
        wildcard
    };
    let pattern: Vec<_> = if cfg!(windows) {
        wildcard.to_lowercase()
    } else {
        wildcard.to_owned()
    }
    .chars()
    .collect();
    let mut matches = Vec::new();
    let mut comparisons = 0usize;
    for (index, entry) in fs::read_dir(&root).map_err(path_error)?.enumerate() {
        if index == MAX_DIRECTORY_ENTRIES {
            return Err(HostError::new(
                28,
                "VBA directory search exceeds its size limit",
            ));
        }
        let entry = entry.map_err(file_error)?;
        let name = entry.file_name();
        let Some(text) = name.to_str() else { continue };
        let compare = if cfg!(windows) {
            text.to_lowercase()
        } else {
            text.to_owned()
        };
        let compare: Vec<_> = compare.chars().collect();
        comparisons =
            comparisons.saturating_add(pattern.len().saturating_mul(compare.len().max(1)));
        if comparisons > MAX_WILDCARD_WORK {
            return Err(HostError::new(
                28,
                "VBA directory pattern exceeds its comparison limit",
            ));
        }
        if !wildcard_matches(&pattern, &compare) {
            continue;
        }
        let metadata = entry.metadata().map_err(file_error)?;
        if metadata.is_symlink()
            || is_reparse_point(&metadata)
            || !(metadata.is_file() || metadata.is_dir())
        {
            continue;
        }
        let special = i32::from(attribute_bits(&name, &metadata)) & (1 | 2 | 4 | 16 | 64);
        if special & !attributes == 0 {
            matches.push(text.to_owned());
        }
    }
    if cfg!(windows) {
        matches.sort_by_cached_key(|item| item.to_lowercase());
    } else {
        matches.sort();
    }
    Ok(matches)
}

fn wildcard_matches(pattern: &[char], name: &[char]) -> bool {
    let (mut prefix, mut cursor) = (0, 0);
    let mut star = None;
    while cursor < name.len() {
        match pattern.get(prefix) {
            Some('*') => {
                prefix += 1;
                star = Some((prefix, cursor));
            }
            Some(character) if *character == '?' || *character == name[cursor] => {
                prefix += 1;
                cursor += 1;
            }
            _ => {
                let Some((next, consumed)) = &mut star else {
                    return false;
                };
                *consumed += 1;
                prefix = *next;
                cursor = *consumed;
            }
        }
    }
    pattern[prefix..].iter().all(|&character| character == '*')
}

#[cfg(windows)]
fn attribute_bits(_: &OsStr, metadata: &Metadata) -> i16 {
    use std::os::windows::fs::MetadataExt as _;
    (metadata.file_attributes() & (1 | 2 | 4 | 16 | 32)) as i16
}

#[cfg(not(windows))]
fn attribute_bits(name: &OsStr, metadata: &Metadata) -> i16 {
    i16::from(metadata.permissions().readonly())
        | (i16::from(name.to_string_lossy().starts_with('.')) << 1)
        | (i16::from(metadata.is_dir()) << 4)
}

pub(super) fn read_workbook_link(workbook: Option<&str>, path: &str) -> Result<Vec<u8>, HostError> {
    const MAX_SOURCE_BYTES: u64 = 32 * 1024 * 1024;
    let (file, metadata) = open_permitted(workbook, path)?;
    if metadata.len() > MAX_SOURCE_BYTES {
        return Err(HostError::new(28, "VBA linked workbook size limit exceeded"));
    }
    let mut bytes = Vec::new();
    file.take(MAX_SOURCE_BYTES + 1).read_to_end(&mut bytes).map_err(file_error)?;
    if bytes.len() as u64 > MAX_SOURCE_BYTES {
        return Err(HostError::new(28, "VBA linked workbook size limit exceeded"));
    }
    Ok(bytes)
}

fn open_permitted(workbook: Option<&str>, input: &str) -> Result<(File, Metadata), HostError> {
    let root = workbook_root(workbook)?;
    let filename = permitted_name(&root, Path::new(input))?;
    let file = open_local(&root, filename, LocalFileMode::Read).map_err(file_error)?;
    let metadata = file.metadata().map_err(file_error)?;
    if !metadata.is_file() || is_reparse_point(&metadata) {
        return Err(permission_denied());
    }
    Ok((file, metadata))
}

fn workbook_root(workbook: Option<&str>) -> Result<PathBuf, HostError> {
    let workbook = workbook
        .map(Path::new)
        .filter(|path| path.is_absolute())
        .ok_or_else(|| HostError::new(70, "Save the workbook before opening a VBA input file"))?;
    fs::canonicalize(workbook.parent().ok_or_else(permission_denied)?).map_err(path_error)
}

fn permitted_name<'a>(root: &Path, request: &'a Path) -> Result<&'a OsStr, HostError> {
    let filename = request
        .file_name()
        .filter(|name| !name.to_string_lossy().contains(':'))
        .ok_or_else(permission_denied)?;
    let same_folder = if request.is_absolute() {
        let parent = request.parent().ok_or_else(permission_denied)?;
        !request
            .components()
            .any(|part| part == Component::ParentDir)
            && fs::canonicalize(parent).map_err(path_error)? == root
    } else {
        request
            .components()
            .filter(|part| *part != Component::CurDir)
            .eq([Component::Normal(filename)])
    };
    if !same_folder {
        return Err(permission_denied());
    }

    Ok(filename)
}

fn permission_denied() -> HostError {
    HostError::new(
        70,
        "VBA input must be a regular file in the workbook folder",
    )
}

fn path_error(error: io::Error) -> HostError {
    if error.kind() == io::ErrorKind::NotFound {
        HostError::new(76, "Path not found")
    } else {
        file_error(error)
    }
}

fn file_error(error: io::Error) -> HostError {
    #[cfg(unix)]
    if error.raw_os_error() == Some(libc::ELOOP) {
        return permission_denied();
    }
    match error.kind() {
        io::ErrorKind::NotFound => HostError::new(53, "File not found"),
        io::ErrorKind::PermissionDenied => permission_denied(),
        _ => HostError::new(75, "Path/File access error"),
    }
}

#[derive(Clone, Copy)]
enum LocalFileMode {
    Read,
    Create,
    CreateReadWrite,
    Append,
    AppendExisting,
    WriteExisting,
}

#[cfg(unix)]
fn open_local(root: &Path, filename: &OsStr, mode: LocalFileMode) -> io::Result<File> {
    use std::ffi::CString;
    use std::os::fd::{AsRawFd, FromRawFd};
    use std::os::unix::{ffi::OsStrExt as _, fs::OpenOptionsExt as _};

    let directory = OpenOptions::new()
        .read(true)
        .custom_flags(libc::O_DIRECTORY | libc::O_NOFOLLOW)
        .open(root)?;
    let filename = CString::new(filename.as_bytes())?;
    let access = match mode {
        LocalFileMode::Read => libc::O_RDONLY,
        LocalFileMode::Create => libc::O_WRONLY | libc::O_CREAT | libc::O_EXCL,
        LocalFileMode::CreateReadWrite => libc::O_RDWR | libc::O_CREAT | libc::O_EXCL,
        LocalFileMode::Append => libc::O_WRONLY | libc::O_CREAT | libc::O_APPEND,
        LocalFileMode::AppendExisting => libc::O_WRONLY | libc::O_APPEND,
        LocalFileMode::WriteExisting => libc::O_WRONLY,
    };
    // SAFETY: the directory and NUL-terminated name remain live for the call.
    // When creating a file, openat receives the private file mode.
    let descriptor = unsafe {
        libc::openat(
            directory.as_raw_fd(),
            filename.as_ptr(),
            access | libc::O_CLOEXEC | libc::O_NOFOLLOW | libc::O_NONBLOCK,
            0o600 as libc::c_uint,
        )
    };
    if descriptor == -1 {
        return Err(io::Error::last_os_error());
    }
    // SAFETY: openat returned an owned descriptor, transferred to this File once.
    Ok(unsafe { File::from_raw_fd(descriptor) })
}

#[cfg(windows)]
fn open_local(root: &Path, filename: &OsStr, mode: LocalFileMode) -> io::Result<File> {
    use std::os::windows::fs::OpenOptionsExt as _;

    // FILE_FLAG_OPEN_REPARSE_POINT prevents following a link at the file name.
    let create = matches!(mode, LocalFileMode::Create | LocalFileMode::CreateReadWrite);
    let append = matches!(mode, LocalFileMode::Append | LocalFileMode::AppendExisting);
    let write = create || matches!(mode, LocalFileMode::WriteExisting);
    let mut options = OpenOptions::new();
    if append || write {
        options.share_mode(1);
    }
    options
        .read(matches!(
            mode,
            LocalFileMode::Read | LocalFileMode::CreateReadWrite
        ))
        .write(write)
        .append(append)
        .create(matches!(mode, LocalFileMode::Append))
        .create_new(create)
        .custom_flags(0x0020_0000)
        .open(root.join(filename))
}

#[cfg(not(any(unix, windows)))]
fn open_local(_: &Path, _: &OsStr, _: LocalFileMode) -> io::Result<File> {
    Err(io::ErrorKind::PermissionDenied.into())
}

#[cfg(unix)]
fn has_single_link(_: &File, metadata: &Metadata) -> io::Result<bool> {
    use std::os::unix::fs::MetadataExt as _;
    Ok(metadata.nlink() == 1)
}

#[cfg(unix)]
fn same_file(file: &File, path: &Path) -> io::Result<bool> {
    use std::os::unix::fs::MetadataExt as _;
    let metadata = file.metadata()?;
    match fs::metadata(path) {
        Ok(other) => Ok(metadata.dev() == other.dev() && metadata.ino() == other.ino()),
        Err(error) if error.kind() == io::ErrorKind::NotFound => Ok(false),
        Err(error) => Err(error),
    }
}

#[cfg(windows)]
fn file_identity(
    file: &File,
) -> io::Result<windows::Win32::Storage::FileSystem::BY_HANDLE_FILE_INFORMATION> {
    use std::os::windows::io::AsRawHandle as _;
    use windows::Win32::{Foundation::HANDLE, Storage::FileSystem::GetFileInformationByHandle};
    let mut information = Default::default();
    // SAFETY: the File owns a live handle and the result storage is valid for the call.
    unsafe { GetFileInformationByHandle(HANDLE(file.as_raw_handle()), &mut information) }
        .map_err(|error| io::Error::from_raw_os_error((error.code().0 & 0xffff) as i32))?;
    Ok(information)
}

#[cfg(windows)]
fn has_single_link(file: &File, _: &Metadata) -> io::Result<bool> {
    Ok(file_identity(file)?.nNumberOfLinks == 1)
}

#[cfg(windows)]
fn same_file(file: &File, path: &Path) -> io::Result<bool> {
    use std::os::windows::fs::OpenOptionsExt as _;
    let other = match OpenOptions::new().access_mode(0).open(path) {
        Ok(file) => file,
        Err(error) if error.kind() == io::ErrorKind::NotFound => return Ok(false),
        Err(error) => return Err(error),
    };
    let identity = |file: &File| {
        file_identity(file).map(|info| {
            (
                info.dwVolumeSerialNumber,
                info.nFileIndexHigh,
                info.nFileIndexLow,
            )
        })
    };
    Ok(identity(file)? == identity(&other)?)
}

#[cfg(not(any(unix, windows)))]
fn has_single_link(_: &File, _: &Metadata) -> io::Result<bool> {
    Ok(false)
}

#[cfg(not(any(unix, windows)))]
fn same_file(_: &File, _: &Path) -> io::Result<bool> {
    Ok(false)
}

#[cfg(windows)]
fn is_reparse_point(metadata: &fs::Metadata) -> bool {
    use std::os::windows::fs::MetadataExt as _;

    metadata.file_attributes() & 0x0400 != 0
}

#[cfg(not(windows))]
fn is_reparse_point(_: &fs::Metadata) -> bool {
    false
}

#[cfg(test)]
mod tests {
    use super::*;
    use ibis_doc_model::{CellValue, Document};

    #[test]
    fn vba_file_copy_publishes_only_complete_new_files_inside_the_workbook_folder() {
        let folder = tempfile::tempdir().unwrap();
        let book = folder.path().join("Copy.xlsm");
        let bytes = [0, 1, 4, 255, 99, 32];
        fs::write(folder.path().join("source.bin"), bytes).unwrap();
        let mut document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        document.set_file(Some(book.to_string_lossy().into_owned()));
        let sheet = document.presentation().slides[0].id;
        let result = super::super::run_workbook_macro(
            &mut document,
            sheet,
            r#"
Sub CopyBytes()
    FileCopy "source.bin", "cloned.bin"
    Debug.Print FileLen("cloned.bin")
    Open "source.bin" For Binary Access Read As #1
    On Error Resume Next
    VBA.FileSystem.FileCopy Source:="source.bin", Destination:="open.bin"
    Debug.Print Err.Number
    Close #1
    Err.Clear
    FileCopy "source.bin", "cloned.bin"
    Debug.Print Err.Number
    Err.Clear
    FileCopy "source.bin", "../outside.bin"
    Debug.Print Err.Number
End Sub
"#,
            "CopyBytes",
            &[],
        )
        .unwrap();
        assert_eq!(result.immediate_output, ["6", "55", "58", "70"]);
        assert_eq!(fs::read(folder.path().join("cloned.bin")).unwrap(), bytes);
        assert_eq!(fs::read(folder.path().join("source.bin")).unwrap(), bytes);
        assert_eq!(fs::read_dir(folder.path()).unwrap().count(), 2);
    }

    #[test]
    fn vba_append_preserves_existing_bytes_and_rejects_workbook_aliases() {
        let folder = tempfile::tempdir().unwrap();
        let book = folder.path().join("Test.xlsm");
        let output = folder.path().join("log.txt");
        fs::write(&book, b"original workbook").unwrap();
        fs::hard_link(&book, folder.path().join("alias.txt")).unwrap();
        fs::write(&output, b"start\r\n").unwrap();
        let mut document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        document.set_file(Some(book.to_str().unwrap().into()));
        let sheet = document.presentation().slides[0].id;
        let result = super::super::run_workbook_macro(
            &mut document,
            sheet,
            r#"
Sub AppendRows()
    Open "log.txt" For Append Access Write As #1
    Debug.Print FileAttr(1), LOF(1)
    Print #1, "tail"
    Write #1, "done"
    Debug.Print LOF(1)
    Close #1
    Open "new.txt" For Append As #1
    Print #1, "first"
    Close #1
    On Error Resume Next
    Open "alias.txt" For Append As #1
    Debug.Print Err.Number
    Err.Clear
    Open "Test.xlsm" For Append As #1
    Debug.Print Err.Number
End Sub
"#,
            "AppendRows",
            &[],
        )
        .unwrap();
        assert_eq!(result.immediate_output, ["8\t7", "21", "70", "70"]);
        assert_eq!(fs::read(output).unwrap(), b"start\r\ntail\r\n\"done\"\r\n");
        assert_eq!(
            fs::read(folder.path().join("new.txt")).unwrap(),
            b"first\r\n"
        );
        assert_eq!(fs::read(book).unwrap(), b"original workbook");
    }

    #[test]
    fn vba_binary_put_and_random_records_round_trip_and_respect_position() {
        let folder = tempfile::tempdir().unwrap();
        let book = folder.path().join("Test.xlsm");
        let mut document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        document.set_file(Some(book.to_str().unwrap().into()));
        let sheet = document.presentation().slides[0].id;
        let result = super::super::run_workbook_macro(
            &mut document,
            sheet,
            r#"
Sub WriteRecords()
    Dim amount As Long, last As Integer, values() As Integer
    amount = 305419896
    last = -5
    Open "binary.bin" For Binary Access Read Write As #1
    Put #1, , amount
    Seek #1, 8
    Put #1, , last
    Debug.Print LOF(1), Seek(1), FileAttr(1)
    Get #1, 1, amount
    Get #1, 8, last
    Debug.Print amount, last
    Close #1
    ReDim values(-1 To 1)
    values(-1) = 9
    values(1) = 20
    Open "random.bin" For Random Access Write As #1 Len = 20
    Put #1, 2, values
    Debug.Print LOF(1), Seek(1), FileAttr(1)
    Close #1
    Erase values
    Open "random.bin" For Random Access Read As #1 Len = 20
    Get #1, 2, values
    Debug.Print LBound(values), UBound(values), values(-1), values(1)
    Close #1
End Sub
"#,
            "WriteRecords",
            &[],
        )
        .unwrap();
        assert_eq!(
            result.immediate_output,
            ["9\t10\t32", "305419896\t-5", "40\t3\t4", "-1\t1\t9\t20",]
        );
        assert_eq!(
            &fs::read(folder.path().join("binary.bin")).unwrap()[..],
            &[0x78, 0x56, 0x34, 0x12, 0, 0, 0, 0xfb, 0xff]
        );
        assert_eq!(
            fs::metadata(folder.path().join("random.bin"))
                .unwrap()
                .len(),
            40
        );
    }

    #[test]
    fn vba_sequential_output_round_trips_records_and_preserves_existing_files() {
        let folder = tempfile::tempdir().unwrap();
        let book = folder.path().join("Test.xlsm");
        let existing = folder.path().join("existing.txt");
        fs::write(&existing, b"keep").unwrap();
        let mut document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        document.set_file(Some(book.to_str().unwrap().into()));
        let sheet = document.presentation().slides[0].id;
        let result = super::super::run_workbook_macro(
            &mut document,
            sheet,
            r#"
Sub ExportData()
    Dim title As String, amount As Long, selected As Boolean
    Open "records.txt" For Output Access Write As #1
    Write #1, "A,1", 27, True
    Debug.Print FileAttr(1), LOF(1), FreeFile
    Close #1
    Open "records.txt" For Input As #1
    Input #1, title, amount, selected
    Debug.Print title, amount, selected
    Close #1
    Open "print.txt" For Output As #1
    Width #1, 5
    Print #1, "abc";
    Print #1, "def"
    Width #1, 0
    Print #1, "A"; Tab(4); "B"
    Close #1
    On Error Resume Next
    Open "existing.txt" For Output As #1
    Debug.Print Err.Number
    Err.Clear
    Open "../outside.txt" For Output As #1
    Debug.Print Err.Number
    Err.Clear
    Open "Test.xlsm" For Output As #1
    Debug.Print Err.Number
End Sub
"#,
            "ExportData",
            &[],
        )
        .unwrap();
        assert_eq!(
            result.immediate_output,
            ["2\t17\t2", "A,1\t27\tTrue", "58", "70", "70"]
        );
        assert_eq!(
            fs::read(folder.path().join("records.txt")).unwrap(),
            b"\"A,1\",27,#TRUE#\r\n"
        );
        assert_eq!(
            fs::read(folder.path().join("print.txt")).unwrap(),
            b"abcde\r\nf\r\nA  B\r\n"
        );
        assert_eq!(fs::read(existing).unwrap(), b"keep");
        assert!(!book.exists());
    }

    #[test]
    fn vba_directory_search_and_attributes_respect_the_workbook_directory() {
        let folder = tempfile::tempdir().unwrap();
        let outside = tempfile::tempdir().unwrap();
        let book = folder.path().join("Test.xlsm");
        fs::write(folder.path().join("batch1.csv"), b"first").unwrap();
        fs::write(folder.path().join("batch2.csv"), b"second").unwrap();
        fs::write(folder.path().join("batch22.csv"), b"no match").unwrap();
        fs::create_dir(folder.path().join("reports")).unwrap();
        let denied = outside.path().join("private.csv");
        fs::write(&denied, b"no access").unwrap();
        #[cfg(unix)]
        std::os::unix::fs::symlink(&denied, folder.path().join("batch3.csv")).unwrap();
        let mut document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        document.set_file(Some(book.to_str().unwrap().into()));
        let sheet = document.presentation().slides[0].id;
        let result = super::super::run_workbook_macro(
            &mut document,
            sheet,
            r#"
Sub FindExports(ByVal denied As String)
    Debug.Print VBA.FileSystem.Dir(PathName:="batch?.csv"), Dir()
    Debug.Print Len(Dir())
    On Error Resume Next
    Debug.Print Dir()
    Debug.Print Err.Number
    Err.Clear
    Debug.Print Dir("reports", vbDirectory), GetAttr("reports") And vbDirectory
    Debug.Print VarType(GetAttr("batch1.csv")), FileLen("batch1.csv")
    Debug.Print Dir(denied)
    Debug.Print Err.Number
End Sub
"#,
            "FindExports",
            &[ibis_vba::Value::Text(denied.to_str().unwrap().into())],
        )
        .unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "batch1.csv\tbatch2.csv",
                "0",
                "5",
                "reports\t16",
                "2\t5",
                "70"
            ]
        );
        assert!(wildcard_matches(
            &['*', 'a', '?', 'b', '*'],
            &['z', 'a', '木', 'b']
        ));
        assert!(!wildcard_matches(&['*', 'a', '?', 'b'], &['a', 'b']));
    }

    #[test]
    fn vba_file_datetime_reads_real_mtime_with_workbook_file_permissions() {
        let folder = tempfile::tempdir().unwrap();
        let outside = tempfile::tempdir().unwrap();
        let workbook = folder.path().join("Test.xlsm");
        let first = folder.path().join("first.txt");
        let second = folder.path().join("second.txt");
        let denied = outside.path().join("private.txt");
        let before = SystemTime::UNIX_EPOCH + std::time::Duration::from_secs(1_674_124_800);
        let after = before + std::time::Duration::from_secs(1_800);
        for (path, modified) in [(&first, before), (&second, after), (&denied, before)] {
            let file = File::create(path).unwrap();
            file.set_times(std::fs::FileTimes::new().set_modified(modified))
                .unwrap();
        }
        let mut document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        document.set_file(Some(workbook.to_str().unwrap().into()));
        let sheet = document.presentation().slides[0].id;
        let source = r#"Sub ReadTimes(ByVal outside As String)
    Dim first As Date, second As Date
    first = VBA.FileSystem.FileDateTime("first.txt")
    second = FileDateTime("second.txt")
    Debug.Print VarType(first), Year(first), DateDiff("s", first, second)
    On Error Resume Next
    first = FileDateTime("missing.txt")
    Debug.Print Err.Number
    first = FileDateTime(outside)
    Debug.Print Err.Number
End Sub"#;
        let result = super::super::run_workbook_macro(
            &mut document,
            sheet,
            source,
            "ReadTimes",
            &[ibis_vba::Value::Text(denied.to_str().unwrap().into())],
        )
        .unwrap();
        assert_eq!(result.immediate_output, ["7\t2023\t1800", "53", "70"]);
        assert_eq!(first.metadata().unwrap().modified().unwrap(), before);
        assert_eq!(second.metadata().unwrap().modified().unwrap(), after);
        assert_eq!(denied.metadata().unwrap().modified().unwrap(), before);
    }

    #[test]
    fn vba_workbook_input_runs_against_a_real_workbook_sibling() {
        let folder = tempfile::tempdir().unwrap();
        let workbook_path = folder.path().join("Test.xlsm");
        let input = folder.path().join("input.txt");
        fs::write(&input, b"first\r\nsecond\r\n").unwrap();
        let mut document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        document.set_file(Some(workbook_path.to_str().unwrap().into()));
        let sheet = document.presentation().slides[0].id;
        let source = r#"Sub ReadLocal()
    Dim file As Integer, line As String
    file = FreeFile
    Open "input.txt" For Input As #file
    Line Input #file, line
    Range("A1").Value2 = line
    Line Input #file, line
    Range("A2").Value2 = line
    Debug.Print LOF(file), EOF(file)
    Close #file
End Sub"#;
        let result =
            super::super::run_workbook_macro(&mut document, sheet, source, "ReadLocal", &[])
                .unwrap();
        let data = ibis_doc_model::sheet_calc::sheet_of_slide(
            document.presentation().slide(sheet).unwrap(),
        )
        .unwrap();
        assert_eq!(result.immediate_output, ["15\tTrue"]);
        assert_eq!(
            data.cell(0, 0).unwrap().value,
            CellValue::Text("first".into())
        );
        assert_eq!(
            data.cell(1, 0).unwrap().value,
            CellValue::Text("second".into())
        );
        assert_eq!(fs::read(input).unwrap(), b"first\r\nsecond\r\n");
    }

    #[test]
    fn vba_workbook_input_enforces_the_file_scope() {
        let folder = tempfile::tempdir().unwrap();
        let outside = tempfile::tempdir().unwrap();
        let book = folder.path().join("Book.xlsm");
        let file = folder.path().join("input.txt");
        let foreign = outside.path().join("private.txt");
        fs::write(&file, b"allowed").unwrap();
        fs::write(&foreign, b"denied").unwrap();
        fs::create_dir(folder.path().join("subdir")).unwrap();
        let book = book.to_str();
        assert_eq!(open(book, file.to_str().unwrap()).unwrap().length, 7);
        assert_eq!(open(book, "./input.txt").unwrap().length, 7);
        for rejected in [
            foreign.to_str().unwrap(),
            "../private.txt",
            "subdir/input.txt",
            "subdir",
        ] {
            assert_eq!(open(book, rejected).err().unwrap().number, 70, "{rejected}");
        }
        assert_eq!(open(book, "missing.txt").err().unwrap().number, 53);
        assert_eq!(open(None, "input.txt").err().unwrap().number, 70);
        #[cfg(unix)]
        {
            std::os::unix::fs::symlink(foreign, folder.path().join("other.txt")).unwrap();
            assert_eq!(open(book, "other.txt").err().unwrap().number, 70);
        }
    }
}
