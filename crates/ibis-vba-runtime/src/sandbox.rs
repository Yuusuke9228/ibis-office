// SPDX-License-Identifier: AGPL-3.0-only
// Copyright (c) ibis inc. and Yuusuke9228 (contributed under the ibisOffice CLA, https://github.com/ibisjp/ibis-office/issues/252#issuecomment-7037009926)
// Additional terms under AGPL-3.0 section 7(b): see NOTICE.

//! Workbook-folder file I/O sandbox, `Scripting.FileSystemObject`, and D2 `ADODB` sandbox
//! (GitHub issue #252: T20, T22, T25, R11, R14, D2).
//!
//! Security policy (fail-closed, VBA runtime error 70 = Permission denied):
//! 1. Only a saved workbook with an absolute path has a permitted directory.
//! 2. Only ordinary files directly inside that workbook's folder are permitted.
//! 3. Parent traversal (`..`), sibling/subdirectory escapes, other drives, NUL bytes, Windows
//!    Alternate Data Streams (`file.txt:stream`), symlinks / NTFS junctions (`REPARSE_POINT`),
//!    and overwriting/deleting the currently open workbook itself are all rejected with Error 70.
//! 4. `ADODB.Connection` / `ADODB.Recordset` (D2): local data sources must satisfy the exact same
//!    workbook-folder sandbox; any external/network/server connection notifies the host via
//!    `HOST_OP_REQUEST_EXTERNAL_ADODB` (InfoBar confirmation gate) and is denied by default with
//!    zero network traffic.

use std::fs::{self, File, OpenOptions};
use std::io::{BufReader, Write};
use std::path::{Component, Path, PathBuf};
use std::time::SystemTime;

use ibis_vba::{HostError, ObjectHandle, SequentialInput, Value};

use crate::protocol::SandboxConfig;

#[path="ado_command.rs"]
mod commands;
const FSO_ROOT: u64 = (1 << 58) | (1 << 49);
const FSO_STREAM_BASE: u64 = FSO_ROOT | (1 << 32);
const FSO_FILE_BASE: u64 = FSO_ROOT | (1 << 33);
const FSO_FOLDER_BASE: u64 = FSO_ROOT | (1 << 34);
const ADODB_CONN_BASE: u64 = (1 << 58) | (1 << 52);
const ADODB_RS_BASE: u64 = ADODB_CONN_BASE | (1 << 32);

const MAX_OBJECTS: usize = 4096;
const MAX_STREAM_BYTES: usize = 8 * 1024 * 1024;

#[cfg(windows)]
const FILE_ATTRIBUTE_REPARSE_POINT: u32 = 0x0400;

/// Resolve a VBA file path strictly within the saved workbook's own immediate folder.
///
/// If `for_write` is true, also blocks targeting the currently open workbook file itself.
pub(crate) fn resolve_sandbox_file(
    config: &SandboxConfig,
    input: &str,
    for_write: bool,
) -> Result<PathBuf, HostError> {
    let deny = |msg: &str| HostError::new(70, format!("Permission denied: {msg}"));

    let Some(wb_raw) = config.workbook_path.as_deref().filter(|s| !s.trim().is_empty()) else {
        return Err(deny("unsaved workbook has no permitted folder"));
    };
    let wb_path = Path::new(wb_raw);
    if !wb_path.is_absolute() {
        return Err(deny("workbook path must be absolute"));
    }
    let Some(wb_dir_raw) = wb_path.parent() else {
        return Err(deny("workbook has no parent folder"));
    };
    reject_symlink_or_reparse(wb_dir_raw)?;
    let wb_dir = fs::canonicalize(wb_dir_raw).map_err(|_| deny("workbook folder unavailable"))?;
    let wb_canon = fs::canonicalize(wb_path).ok();

    let trimmed = input.trim();
    if trimmed.is_empty() || trimmed.contains('\0') {
        return Err(deny("invalid file path"));
    }
    // Block Windows Alternate Data Streams (`file.txt:stream` or `:stream`).
    if has_alternate_data_stream(trimmed) {
        return Err(deny("alternate data streams are not allowed"));
    }
    // Block UNC / device paths (`\\server\share`, `\\?\`, `\\.\`).
    if trimmed.starts_with(r"\\") || trimmed.starts_with("//") {
        return Err(deny("network or device paths are not allowed"));
    }

    let raw_path = Path::new(trimmed);
    // Reject any `..` component unconditionally (even if lexically normalized back into folder).
    for comp in raw_path.components() {
        if matches!(comp, Component::ParentDir) {
            return Err(deny("parent directory traversal is not allowed"));
        }
    }

    let candidate = if raw_path.is_absolute() {
        raw_path.to_path_buf()
    } else {
        wb_dir.join(raw_path)
    };

    // Parent must resolve to the exact workbook folder (no subdirectories or escapes).
    let Some(parent) = candidate.parent() else {
        return Err(deny("invalid parent folder"));
    };
    let Some(file_name) = candidate.file_name() else {
        return Err(deny("path must name a file"));
    };
    let name_str = file_name.to_string_lossy();
    if name_str.is_empty() || name_str == "." || name_str == ".." || name_str.contains(':') {
        return Err(deny("invalid file name"));
    }

    reject_symlink_or_reparse(parent)?;
    let canon_parent = fs::canonicalize(parent).map_err(|_| deny("target folder outside workbook folder"))?;
    if !same_canonical_dir(&canon_parent, &wb_dir) {
        return Err(deny("path outside workbook folder"));
    }

    let final_path = wb_dir.join(file_name);

    // If the target already exists, reject symlinks, junctions, directories, and self-overwrite.
    if let Ok(meta) = fs::symlink_metadata(&final_path) {
        if meta.file_type().is_symlink() || is_reparse_point(&meta) {
            return Err(deny("symlinks and junctions are not allowed"));
        }
        if meta.is_dir() {
            return Err(deny("target is a directory"));
        }
        if for_write {
            if let Some(ref wb_c) = wb_canon
                && let Ok(target_c) = fs::canonicalize(&final_path)
                    && same_canonical_dir(&target_c, wb_c) {
                        return Err(deny("cannot overwrite the currently open workbook"));
                    }
            if let Some(wb_name) = wb_path.file_name()
                && eq_filename(file_name, wb_name) {
                    return Err(deny("cannot overwrite the currently open workbook"));
                }
        }
    } else if for_write {
        // Even if the workbook isn't yet materialized at that exact canonical path, compare names.
        if let Some(wb_name) = wb_path.file_name()
            && eq_filename(file_name, wb_name) {
                return Err(deny("cannot overwrite the currently open workbook"));
            }
    }

    if for_write && config.read_only {
        return Err(deny("workbook is read-only"));
    }

    Ok(final_path)
}

/// Resolve the saved workbook's own folder for `GetFolder` / `FolderExists`.
pub(crate) fn resolve_sandbox_folder(config: &SandboxConfig, input: &str) -> Result<PathBuf, HostError> {
    let deny = |msg: &str| HostError::new(70, format!("Permission denied: {msg}"));
    let Some(wb_raw) = config.workbook_path.as_deref().filter(|s| !s.trim().is_empty()) else {
        return Err(deny("unsaved workbook has no permitted folder"));
    };
    let wb_path = Path::new(wb_raw);
    let Some(wb_dir_raw) = wb_path.parent() else {
        return Err(deny("workbook has no parent folder"));
    };
    reject_symlink_or_reparse(wb_dir_raw)?;
    let wb_dir = fs::canonicalize(wb_dir_raw).map_err(|_| deny("workbook folder unavailable"))?;

    let trimmed = input.trim();
    if trimmed.is_empty() || trimmed.contains('\0') || has_alternate_data_stream(trimmed) {
        return Err(deny("invalid folder path"));
    }
    let raw = Path::new(trimmed);
    for comp in raw.components() {
        if matches!(comp, Component::ParentDir) {
            return Err(deny("parent directory traversal is not allowed"));
        }
    }
    let candidate = if raw.is_absolute() {
        raw.to_path_buf()
    } else if trimmed == "." {
        wb_dir.clone()
    } else {
        wb_dir.join(raw)
    };
    reject_symlink_or_reparse(&candidate)?;
    let canon = fs::canonicalize(&candidate).map_err(|_| deny("folder outside workbook folder"))?;
    if !same_canonical_dir(&canon, &wb_dir) {
        return Err(deny("folder outside workbook folder"));
    }
    Ok(wb_dir)
}

fn has_alternate_data_stream(path: &str) -> bool {
    let bytes = path.as_bytes();
    // Allow a single Windows drive-letter colon at index 1 (e.g. `C:\...`), reject any other `:`.
    let start = if bytes.len() >= 2 && bytes[0].is_ascii_alphabetic() && bytes[1] == b':' {
        2
    } else {
        0
    };
    path[start..].contains(':')
}

fn is_reparse_point(meta: &fs::Metadata) -> bool {
    #[cfg(windows)]
    {
        use std::os::windows::fs::MetadataExt;
        (meta.file_attributes() & FILE_ATTRIBUTE_REPARSE_POINT) != 0
    }
    #[cfg(not(windows))]
    {
        let _ = meta;
        false
    }
}

fn reject_symlink_or_reparse(path: &Path) -> Result<(), HostError> {
    if let Ok(meta) = fs::symlink_metadata(path)
        && (meta.file_type().is_symlink() || is_reparse_point(&meta)) {
            return Err(HostError::new(
                70,
                "Permission denied: symlinks and junctions are not allowed",
            ));
        }
    Ok(())
}

fn same_canonical_dir(a: &Path, b: &Path) -> bool {
    #[cfg(windows)]
    {
        a.to_string_lossy()
            .eq_ignore_ascii_case(&b.to_string_lossy())
    }
    #[cfg(not(windows))]
    {
        a == b
    }
}

fn eq_filename(a: &std::ffi::OsStr, b: &std::ffi::OsStr) -> bool {
    #[cfg(windows)]
    {
        a.to_string_lossy()
            .eq_ignore_ascii_case(&b.to_string_lossy())
    }
    #[cfg(not(windows))]
    {
        a == b
    }
}

// --- Direct VBA file I/O helpers (`Host` trait methods) ---

fn shared_options(lock: ibis_vba::FileLock) -> OpenOptions {
    let options = OpenOptions::new();
    #[cfg(windows)]
    {
        use std::os::windows::fs::OpenOptionsExt;
        let mut options = options;
        // FILE_SHARE_READ and FILE_SHARE_WRITE describe allowed access.
        options.share_mode(u32::from(!lock.read) | (u32::from(!lock.write) << 1));
        options
    }
    #[cfg(not(windows))]
    {
        let _ = lock;
        options
    }
}

fn open_error(e: std::io::Error) -> HostError {
    if e.kind() == std::io::ErrorKind::PermissionDenied
        || (cfg!(windows) && matches!(e.raw_os_error(), Some(32 | 33)))
    {
        HostError::new(70, "Permission denied")
    } else if e.kind() == std::io::ErrorKind::NotFound {
        HostError::new(53, "File not found")
    } else {
        HostError::new(75, "Path/File access error")
    }
}

pub(crate) fn open_sequential_input(
    config: &SandboxConfig,
    path: &str,
    lock: ibis_vba::FileLock,
) -> Result<SequentialInput, HostError> {
    let resolved = resolve_sandbox_file(config, path, false)?;
    let file = shared_options(lock).read(true).open(resolved).map_err(open_error)?;
    let len = file
        .metadata()
        .map_err(|_| HostError::new(53, "File metadata unavailable"))?
        .len();
    if len > MAX_STREAM_BYTES as u64 {
        return Err(HostError::new(7, "File exceeds VBA sequential read limit"));
    }
    Ok(SequentialInput {
        reader: Box::new(BufReader::new(file)),
        length: len as u32,
    })
}

pub(crate) fn open_shared_output(
    config: &SandboxConfig,
    path: &str,
    mode: ibis_vba::FileWriteMode,
    lock: ibis_vba::FileLock,
) -> Result<File, HostError> {
    let resolved = resolve_sandbox_file(config, path, true)?;
    let mut options = shared_options(lock);
    options.create(true);
    match mode {
        ibis_vba::FileWriteMode::Update { readable } => options.read(readable).write(true).truncate(false),
        ibis_vba::FileWriteMode::Output { readable } => options.read(readable).write(true).truncate(true),
        ibis_vba::FileWriteMode::Append => options.append(true),
    };
    options.open(resolved).map_err(open_error)
}

pub(crate) fn copy_file(
    config: &SandboxConfig,
    source: &str,
    destination: &str,
    limit: u32,
) -> Result<u32, HostError> {
    let src = resolve_sandbox_file(config, source, false)?;
    let dst = resolve_sandbox_file(config, destination, true)?;
    copy_resolved_files(&src, &dst, limit)
}

fn copy_resolved_files(src: &Path, dst: &Path, limit: u32) -> Result<u32, HostError> {
    if same_canonical_dir(src, dst) {
        return Err(HostError::new(70, "Permission denied: source and destination are the same file"));
    }
    let meta = fs::metadata(src).map_err(|_| HostError::new(53, "File not found"))?;
    let cap = (limit as u64).min(MAX_STREAM_BYTES as u64);
    if meta.len() > cap {
        return Err(HostError::new(7, "File exceeds VBA copy limit"));
    }
    let bytes = fs::read(src).map_err(|_| HostError::new(53, "File not found"))?;
    fs::write(dst, &bytes).map_err(|e| HostError::new(75, format!("File copy failed: {e}")))?;
    Ok(bytes.len() as u32)
}

pub(crate) fn file_modified_time(config: &SandboxConfig, path: &str) -> Result<SystemTime, HostError> {
    let resolved = resolve_sandbox_file(config, path, false)?;
    fs::metadata(&resolved)
        .and_then(|m| m.modified())
        .map_err(|_| HostError::new(53, "File not found"))
}

pub(crate) fn file_attributes(config: &SandboxConfig, path: &str) -> Result<i16, HostError> {
    let resolved = resolve_sandbox_file(config, path, false)?;
    let meta = fs::metadata(&resolved).map_err(|_| HostError::new(53, "File not found"))?;
    let mut flags = 0i16;
    if meta.permissions().readonly() {
        flags |= 1; // vbReadOnly
    }
    if meta.is_dir() {
        flags |= 16; // vbDirectory
    }
    Ok(flags)
}

pub(crate) fn matching_files(config: &SandboxConfig, pattern: &str) -> Result<Vec<String>, HostError> {
    let wb_dir = resolve_sandbox_folder(config, ".")?;
    let trimmed = pattern.trim();
    if trimmed.contains("..") || has_alternate_data_stream(trimmed) {
        return Err(HostError::new(70, "Permission denied"));
    }
    let pat_path = Path::new(trimmed);
    let glob = if let Some(parent) = pat_path.parent().filter(|p| !p.as_os_str().is_empty()) {
        let _ = resolve_sandbox_folder(config, &parent.to_string_lossy())?;
        pat_path
            .file_name()
            .map(|s| s.to_string_lossy().into_owned())
            .unwrap_or_else(|| "*".to_owned())
    } else {
        trimmed.to_owned()
    };
    let mut names = Vec::new();
    let entries = fs::read_dir(&wb_dir).map_err(|_| HostError::new(76, "Path not found"))?;
    for entry in entries.flatten() {
        if let Ok(meta) = entry.metadata()
            && meta.is_file() && !meta.file_type().is_symlink() && !is_reparse_point(&meta) {
                let name = entry.file_name().to_string_lossy().into_owned();
                if wildcard_match(&glob.to_ascii_lowercase(), &name.to_ascii_lowercase()) {
                    names.push(name);
                }
            }
    }
    names.sort();
    Ok(names)
}

fn wildcard_match(pattern: &str, text: &str) -> bool {
    let p: Vec<char> = pattern.chars().collect();
    let t: Vec<char> = text.chars().collect();
    let (mut pi, mut ti) = (0usize, 0usize);
    let (mut star_p, mut star_t) = (None, 0usize);
    while ti < t.len() {
        if pi < p.len() && (p[pi] == '?' || p[pi] == t[ti]) {
            pi += 1;
            ti += 1;
        } else if pi < p.len() && p[pi] == '*' {
            star_p = Some(pi);
            pi += 1;
            star_t = ti;
        } else if let Some(sp) = star_p {
            pi = sp + 1;
            star_t += 1;
            ti = star_t;
        } else {
            return false;
        }
    }
    while pi < p.len() && p[pi] == '*' {
        pi += 1;
    }
    pi == p.len()
}

// --- Sandboxed `Scripting.FileSystemObject` + D2 `ADODB` Objects ---

enum TextStreamState {
    Read { lines: Vec<String>, pos: usize, all: String, closed: bool },
    Write { file: Option<File>, bytes_written: usize },
}

struct AdodbConnection {
    #[cfg(any(windows,feature="odbc"))]
    transaction: bool,
    db: Option<std::sync::Arc<crate::ado::Source>>,
    connection_string: String,
    state: i32, // 0 = adStateClosed, 1 = adStateOpen
}

type AdodbRecordset = Option<crate::ado::Cursor>;
const FIELD_BASE: u64 = ADODB_RS_BASE + (1 << 32);
const FIELDS_BASE: u64 = FIELD_BASE + (1 << 32);

#[derive(Default)]
pub(crate) struct SandboxObjects {
    commands: commands::Objects,
    streams: Vec<TextStreamState>,
    files: Vec<PathBuf>,
    folders: Vec<PathBuf>,
    adodb_conns: Vec<AdodbConnection>,
    adodb_rs: Vec<AdodbRecordset>,
    pub(crate) records_affected: i32,
    pub(crate) external_adodb_blocked: Option<String>,
}

impl SandboxObjects {
    pub(crate) fn create_fso(&self) -> Value {
        Value::Object(ObjectHandle(FSO_ROOT))
    }

    pub(crate) fn create_adodb_connection(&mut self) -> Result<Value, HostError> {
        if self.adodb_conns.len() >= MAX_OBJECTS {
            return Err(HostError::new(28, "ADODB Connection limit exceeded"));
        }
        let h = ObjectHandle(ADODB_CONN_BASE + self.adodb_conns.len() as u64);
        self.adodb_conns.push(AdodbConnection {
            #[cfg(any(windows,feature="odbc"))]
            transaction:false,
            db: None,
            connection_string: String::new(),
            state: 0,
        });
        Ok(Value::Object(h))
    }

    pub(crate) fn create_adodb_recordset(&mut self) -> Result<Value, HostError> {
        if self.adodb_rs.len() >= MAX_OBJECTS {
            return Err(HostError::new(28, "ADODB Recordset limit exceeded"));
        }
        let h = ObjectHandle(ADODB_RS_BASE + self.adodb_rs.len() as u64);
        self.adodb_rs.push(None);
        Ok(Value::Object(h))
    }

    pub(crate) fn object_type(&self, handle: ObjectHandle) -> Option<&'static str> {
        if (FIELD_BASE..FIELDS_BASE).contains(&handle.0) {
            return Some("Field");
        }
        if (FIELDS_BASE..FIELDS_BASE + MAX_OBJECTS as u64).contains(&handle.0) {
            return Some("Fields");
        }
        if handle.0 == FSO_ROOT {
            return Some("FileSystemObject");
        }
        if self.stream_index(handle).is_some() {
            return Some("TextStream");
        }
        if self.file_index(handle).is_some() {
            return Some("File");
        }
        if self.folder_index(handle).is_some() {
            return Some("Folder");
        }
        if let Some(t)=self.commands.kind(handle) { return Some(t); }
        if self.adodb_conn_index(handle).is_some() {
            return Some("Connection");
        }
        if self.adodb_rs_index(handle).is_some() {
            return Some("Recordset");
        }
        None
    }

    fn stream_index(&self, h: ObjectHandle) -> Option<usize> {
        let i = usize::try_from(h.0.checked_sub(FSO_STREAM_BASE)?).ok()?;
        (i < self.streams.len()).then_some(i)
    }

    fn file_index(&self, h: ObjectHandle) -> Option<usize> {
        let i = usize::try_from(h.0.checked_sub(FSO_FILE_BASE)?).ok()?;
        (i < self.files.len()).then_some(i)
    }

    fn folder_index(&self, h: ObjectHandle) -> Option<usize> {
        let i = usize::try_from(h.0.checked_sub(FSO_FOLDER_BASE)?).ok()?;
        (i < self.folders.len()).then_some(i)
    }

    fn adodb_conn_index(&self, h: ObjectHandle) -> Option<usize> {
        let i = usize::try_from(h.0.checked_sub(ADODB_CONN_BASE)?).ok()?;
        (i < self.adodb_conns.len()).then_some(i)
    }

    fn adodb_rs_index(&self, h: ObjectHandle) -> Option<usize> {
        let i = usize::try_from(h.0.checked_sub(ADODB_RS_BASE)?).ok()?;
        (i < self.adodb_rs.len()).then_some(i)
    }

    pub(crate) fn output_position(&self, h: ObjectHandle, name: &str) -> Option<usize> {
        match name {
            "execute" if self.commands.kind(h)==Some("Command") => Some(0),
            "execute" if self.adodb_conn_index(h).is_some() => Some(1),
            "nextrecordset" if self.adodb_rs_index(h).is_some() => Some(0),
            _ => None,
        }
    }

    pub(crate) fn member(
        &mut self,
        config: &SandboxConfig,
        host_vtable: &ibis_vba_abi::IbisVbaHostVtable,
        handle: ObjectHandle,
        name: &str,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if self.commands.kind(handle).is_some(){return self.command_member(config,handle,name,arguments).map(Some);}
        if (FIELD_BASE..FIELDS_BASE).contains(&handle.0) {
            let key = (handle.0 - FIELD_BASE) as usize;
            let cursor = self.cursor(key / 256)?;
            let col = key % 256;
            return match name {
                "" | "value" => cursor
                    .rows
                    .get(cursor.pos)
                    .and_then(|r| r.get(col))
                    .cloned()
                    .map(Some)
                    .ok_or_else(|| HostError::new(3021, "No current record")),
                "actualsize" => cursor.actual_size(col).map(|n| Some(Value::Long(n))),
                "definedsize" | "precision" | "numericscale" => {
                    let field = cursor.metadata.get(col).ok_or_else(|| HostError::new(3251, "Field metadata unavailable"))?;
                    Ok(Some(match name {
                        "definedsize" => Value::Long(field.size),
                        "precision" => Value::Byte(field.precision),
                        _ => Value::Byte(field.scale),
                    }))
                }
                "type" => cursor.field_types.get(col).copied().map(|n| Some(Value::Long(n)))
                    .ok_or_else(|| HostError::new(3265, "Unknown field type")),
                "name" => cursor
                    .names
                    .get(col)
                    .map(|v| Some(Value::Text(v.clone())))
                    .ok_or_else(|| HostError::new(3265, "Unknown field")),
                _ => Err(HostError::new(438, "Unknown Field member")),
            };
        }
        if (FIELDS_BASE..FIELDS_BASE + MAX_OBJECTS as u64).contains(&handle.0) {
            let i = (handle.0 - FIELDS_BASE) as usize;
            if name == "count" {
                return Ok(Some(Value::Long(self.cursor(i)?.names.len() as i32)));
            }
            if matches!(name, "" | "item") {
                return self.field(i, arguments);
            }
            return Err(HostError::new(438, "Unknown Fields member"));
        }
        if handle.0 == FSO_ROOT {
            return self.fso_member(config, name, arguments);
        }
        if let Some(idx) = self.stream_index(handle) {
            return self.stream_member(idx, name, arguments);
        }
        if let Some(idx) = self.file_index(handle) {
            return self.file_member(idx, name, arguments);
        }
        if let Some(idx) = self.folder_index(handle) {
            return self.folder_member(idx, name);
        }
        if let Some(idx) = self.adodb_conn_index(handle) {
            return self.adodb_conn_member(config, host_vtable, idx, name, arguments);
        }
        if let Some(idx) = self.adodb_rs_index(handle) {
            return self.adodb_rs_member(config, host_vtable, idx, name, arguments);
        }
        Ok(None)
    }

    pub(crate) fn set_member(
        &mut self,
        handle: ObjectHandle,
        name: &str,
        value: Value,
    ) -> Result<bool, HostError> {
        if self.commands.kind(handle).is_some(){return self.set_command(handle,name,value).map(|_|true);}
        if let Some(idx) = self.adodb_conn_index(handle)
            && name == "connectionstring"
        {
            if self.adodb_conns[idx].db.is_some() {
                return Err(HostError::new(3705, "Connection already open"));
            }
            self.adodb_conns[idx].connection_string = value.text();
            return Ok(true);
        }
        Ok(false)
    }

    fn fso_member(
        &mut self,
        config: &SandboxConfig,
        name: &str,
        args: &[Value],
    ) -> Result<Option<Value>, HostError> {
        match name {
            "fileexists" => {
                let p = arg_str(args, 0, "FileExists")?;
                let exists = resolve_sandbox_file(config, &p, false)
                    .map(|resolved| resolved.is_file())
                    .unwrap_or(false);
                Ok(Some(Value::Boolean(exists)))
            }
            "folderexists" => {
                let p = arg_str(args, 0, "FolderExists")?;
                let exists = resolve_sandbox_folder(config, &p)
                    .map(|resolved| resolved.is_dir())
                    .unwrap_or(false);
                Ok(Some(Value::Boolean(exists)))
            }
            "getfile" => {
                let p = arg_str(args, 0, "GetFile")?;
                let resolved = resolve_sandbox_file(config, &p, false)?;
                if !resolved.is_file() {
                    return Err(HostError::new(53, "File not found"));
                }
                if self.files.len() >= MAX_OBJECTS {
                    return Err(HostError::new(28, "FSO File object limit exceeded"));
                }
                let h = ObjectHandle(FSO_FILE_BASE + self.files.len() as u64);
                self.files.push(resolved);
                Ok(Some(Value::Object(h)))
            }
            "getfolder" => {
                let p = arg_str(args, 0, "GetFolder")?;
                let resolved = resolve_sandbox_folder(config, &p)?;
                if self.folders.len() >= MAX_OBJECTS {
                    return Err(HostError::new(28, "FSO Folder object limit exceeded"));
                }
                let h = ObjectHandle(FSO_FOLDER_BASE + self.folders.len() as u64);
                self.folders.push(resolved);
                Ok(Some(Value::Object(h)))
            }
            "createtextfile" => {
                let p = arg_str(args, 0, "CreateTextFile")?;
                let overwrite = args.get(1).is_none_or(value_truthy);
                let resolved = resolve_sandbox_file(config, &p, true)?;
                if !overwrite && resolved.exists() {
                    return Err(HostError::new(58, "File already exists"));
                }
                let file = OpenOptions::new()
                    .write(true)
                    .create(true)
                    .truncate(true)
                    .open(&resolved)
                    .map_err(|e| HostError::new(70, format!("Permission denied: {e}")))?;
                if self.streams.len() >= MAX_OBJECTS {
                    return Err(HostError::new(28, "FSO TextStream limit exceeded"));
                }
                let h = ObjectHandle(FSO_STREAM_BASE + self.streams.len() as u64);
                self.streams.push(TextStreamState::Write {
                    file: Some(file),
                    bytes_written: 0,
                });
                Ok(Some(Value::Object(h)))
            }
            "opentextfile" => {
                let p = arg_str(args, 0, "OpenTextFile")?;
                let io_mode = args.get(1).and_then(value_i32).unwrap_or(1);
                let create = args.get(2).is_some_and(value_truthy);
                if self.streams.len() >= MAX_OBJECTS {
                    return Err(HostError::new(28, "FSO TextStream limit exceeded"));
                }
                let h = ObjectHandle(FSO_STREAM_BASE + self.streams.len() as u64);
                match io_mode {
                    1 => {
                        let resolved = resolve_sandbox_file(config, &p, false)?;
                        if !resolved.is_file() {
                            return Err(HostError::new(53, "File not found"));
                        }
                        let meta = fs::metadata(&resolved).map_err(|_| HostError::new(53, "File not found"))?;
                        if meta.len() > MAX_STREAM_BYTES as u64 {
                            return Err(HostError::new(7, "TextStream exceeds size limit"));
                        }
                        let text = fs::read_to_string(&resolved)
                            .map_err(|_| HostError::new(62, "Failed to read UTF-8 text file"))?;
                        let lines: Vec<String> = text.lines().map(str::to_owned).collect();
                        self.streams.push(TextStreamState::Read {
                            lines,
                            pos: 0,
                            all: text,
                            closed: false,
                        });
                    }
                    2 | 8 => {
                        let resolved = resolve_sandbox_file(config, &p, true)?;
                        if !create && !resolved.exists() {
                            return Err(HostError::new(53, "File not found"));
                        }
                        let mut opts = OpenOptions::new();
                        opts.write(true).create(create);
                        if io_mode == 2 {
                            opts.truncate(true);
                        } else {
                            opts.append(true);
                        }
                        let file = opts
                            .open(&resolved)
                            .map_err(|e| HostError::new(70, format!("Permission denied: {e}")))?;
                        self.streams.push(TextStreamState::Write {
                            file: Some(file),
                            bytes_written: 0,
                        });
                    }
                    _ => return Err(HostError::new(5, "Invalid OpenTextFile IOMode")),
                }
                Ok(Some(Value::Object(h)))
            }
            "copyfile" => {
                let src = arg_str(args, 0, "CopyFile")?;
                let dst = arg_str(args, 1, "CopyFile")?;
                let overwrite = args.get(2).is_none_or(value_truthy);
                let src_p = resolve_sandbox_file(config, &src, false)?;
                let dst_p = resolve_sandbox_file(config, &dst, true)?;
                if !overwrite && dst_p.exists() {
                    return Err(HostError::new(58, "File already exists"));
                }
                let _ = copy_resolved_files(&src_p, &dst_p, MAX_STREAM_BYTES as u32)?;
                Ok(Some(Value::Empty))
            }
            "deletefile" => {
                let p = arg_str(args, 0, "DeleteFile")?;
                let resolved = resolve_sandbox_file(config, &p, true)?;
                fs::remove_file(&resolved).map_err(|_| HostError::new(53, "File not found"))?;
                Ok(Some(Value::Empty))
            }
            "buildpath" => {
                let base = arg_str(args, 0, "BuildPath")?;
                let child = arg_str(args, 1, "BuildPath")?;
                let joined = Path::new(&base).join(&child);
                Ok(Some(Value::Text(joined.to_string_lossy().into_owned())))
            }
            "getfilename" => {
                let p = arg_str(args, 0, "GetFileName")?;
                let name = Path::new(&p)
                    .file_name()
                    .map(|s| s.to_string_lossy().into_owned())
                    .unwrap_or_default();
                Ok(Some(Value::Text(name)))
            }
            "getbasename" => {
                let p = arg_str(args, 0, "GetBaseName")?;
                let name = Path::new(&p)
                    .file_stem()
                    .map(|s| s.to_string_lossy().into_owned())
                    .unwrap_or_default();
                Ok(Some(Value::Text(name)))
            }
            "getextensionname" => {
                let p = arg_str(args, 0, "GetExtensionName")?;
                let ext = Path::new(&p)
                    .extension()
                    .map(|s| s.to_string_lossy().into_owned())
                    .unwrap_or_default();
                Ok(Some(Value::Text(ext)))
            }
            "getparentfoldername" => {
                let p = arg_str(args, 0, "GetParentFolderName")?;
                let parent = Path::new(&p)
                    .parent()
                    .map(|s| s.to_string_lossy().into_owned())
                    .unwrap_or_default();
                Ok(Some(Value::Text(parent)))
            }
            _ => Err(HostError::new(
                438,
                format!("FileSystemObject does not support member '{name}'"),
            )),
        }
    }

    fn stream_member(
        &mut self,
        idx: usize,
        name: &str,
        args: &[Value],
    ) -> Result<Option<Value>, HostError> {
        match (&mut self.streams[idx], name) {
            (TextStreamState::Read { lines, pos, closed, .. }, "readline") => {
                if *closed || *pos >= lines.len() {
                    return Err(HostError::new(62, "Input past end of file"));
                }
                let line = lines[*pos].clone();
                *pos += 1;
                Ok(Some(Value::Text(line)))
            }
            (TextStreamState::Read { lines, pos, all, closed }, "readall") => {
                if *closed {
                    return Err(HostError::new(54, "Bad file mode"));
                }
                *pos = lines.len();
                Ok(Some(Value::Text(all.clone())))
            }
            (TextStreamState::Read { lines, pos, closed, .. }, "atendofstream") => {
                Ok(Some(Value::Boolean(*closed || *pos >= lines.len())))
            }
            (TextStreamState::Read { closed, .. }, "close") => {
                *closed = true;
                Ok(Some(Value::Empty))
            }
            (TextStreamState::Write { file, bytes_written }, "write") => {
                let text = arg_str(args, 0, "Write")?;
                let Some(f) = file.as_mut() else {
                    return Err(HostError::new(54, "Stream is closed"));
                };
                if *bytes_written + text.len() > MAX_STREAM_BYTES {
                    return Err(HostError::new(7, "TextStream write limit exceeded"));
                }
                f.write_all(text.as_bytes())
                    .map_err(|e| HostError::new(75, format!("Write failed: {e}")))?;
                *bytes_written += text.len();
                Ok(Some(Value::Empty))
            }
            (TextStreamState::Write { file, bytes_written }, "writeline") => {
                let text = args.first().map(|v| v.text()).unwrap_or_default();
                let Some(f) = file.as_mut() else {
                    return Err(HostError::new(54, "Stream is closed"));
                };
                let chunk = format!("{text}\r\n");
                if *bytes_written + chunk.len() > MAX_STREAM_BYTES {
                    return Err(HostError::new(7, "TextStream write limit exceeded"));
                }
                f.write_all(chunk.as_bytes())
                    .map_err(|e| HostError::new(75, format!("WriteLine failed: {e}")))?;
                *bytes_written += chunk.len();
                Ok(Some(Value::Empty))
            }
            (TextStreamState::Write { file, .. }, "close") => {
                if let Some(mut f) = file.take() {
                    let _ = f.flush();
                }
                Ok(Some(Value::Empty))
            }
            _ => Err(HostError::new(
                438,
                format!("TextStream does not support member '{name}' in current mode"),
            )),
        }
    }

    fn file_member(
        &self,
        idx: usize,
        name: &str,
        _args: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let p = &self.files[idx];
        match name {
            "name" => Ok(Some(Value::Text(
                p.file_name()
                    .map(|s| s.to_string_lossy().into_owned())
                    .unwrap_or_default(),
            ))),
            "path" => Ok(Some(Value::Text(p.to_string_lossy().into_owned()))),
            "size" => {
                let len = fs::metadata(p).map_err(|_| HostError::new(53, "File not found"))?.len();
                Ok(Some(Value::Long(len as i32)))
            }
            _ => Err(HostError::new(438, format!("File does not support '{name}'"))),
        }
    }

    fn folder_member(&self, idx: usize, name: &str) -> Result<Option<Value>, HostError> {
        let p = &self.folders[idx];
        match name {
            "name" => Ok(Some(Value::Text(
                p.file_name()
                    .map(|s| s.to_string_lossy().into_owned())
                    .unwrap_or_default(),
            ))),
            "path" => Ok(Some(Value::Text(p.to_string_lossy().into_owned()))),
            _ => Err(HostError::new(438, format!("Folder does not support '{name}'"))),
        }
    }

    pub(crate) fn cursor(&self, i: usize) -> Result<&crate::ado::Cursor, HostError> {
        self.adodb_rs
            .get(i)
            .and_then(Option::as_ref)
            .filter(|c| c.affected.is_none())
            .ok_or_else(|| HostError::new(3704, "Recordset is closed"))
    }

    pub(crate) fn copy_rows(
        &mut self,
        h: ObjectHandle,
        rows: usize,
        cols: usize,
        advance: bool,
    ) -> Result<Vec<Vec<Value>>, HostError> {
        let idx = self
            .adodb_rs_index(h)
            .ok_or_else(|| HostError::new(13, "Expected Recordset"))?;
        let c = self.adodb_rs[idx]
            .as_mut()
            .filter(|c| c.affected.is_none())
            .ok_or_else(|| HostError::new(3704, "Recordset is closed"))?;
        let end = c.pos.saturating_add(rows).min(c.rows.len());
        if advance {
            c.pos = end;
            return Ok(Vec::new());
        }
        Ok(c.rows[c.pos..end]
            .iter()
            .map(|r| r[..cols.min(r.len())].to_vec())
            .collect())
    }

    fn field(&self, i: usize, args: &[Value]) -> Result<Option<Value>, HostError> {
        let c = self.cursor(i)?;
        let col = match args.first() {
            Some(Value::Text(s)) => c.names.iter().position(|n| n.eq_ignore_ascii_case(s)),
            Some(v) => value_i32(v).and_then(|n| usize::try_from(n).ok()),
            None => None,
        }
        .filter(|&n| n < c.names.len())
        .ok_or_else(|| HostError::new(3265, "Unknown field"))?;
        Ok(Some(Value::Object(ObjectHandle(
            FIELD_BASE + (i * 256 + col) as u64,
        ))))
    }

    fn connect_ado(
        &mut self,
        config: &SandboxConfig,
        host: &ibis_vba_abi::IbisVbaHostVtable,
        s: &str,
    ) -> Result<std::sync::Arc<crate::ado::Source>, HostError> {
        self.validate_adodb_connection(config, host, s)?;
        if let Some((key, name)) = s.trim().trim_end_matches(';').split_once('=')
            && key.trim().eq_ignore_ascii_case("dsn")
        {
            return crate::ado::dsn(name.trim(),crate::ado::write_grant(config,name.trim())).map(std::sync::Arc::new);
        }
        let lower = s.to_ascii_lowercase();
        if lower.contains("server=")
            || lower.contains("driver=")
            || lower.contains("host=")
            || lower.contains("password=")
            || lower.contains("pwd=")
            || lower.contains("hdr=no")
        {
            return Err(HostError::new(3706, "Unsupported provider options"));
        }
        let ds = extract_data_source(s)
            .ok_or_else(|| HostError::new(3706, "Unsupported data provider"))?;
        let path = resolve_sandbox_file(config, &ds, false)?;
        crate::ado::connect(&path, host).map(std::sync::Arc::new)
    }

    fn adodb_conn_member(
        &mut self,
        config: &SandboxConfig,
        host_vtable: &ibis_vba_abi::IbisVbaHostVtable,
        idx: usize,
        name: &str,
        args: &[Value],
    ) -> Result<Option<Value>, HostError> {
        #[cfg(any(windows, feature = "odbc"))]
        {
            let c = &mut self.adodb_conns[idx];
            if matches!(name, "begintrans" | "committrans" | "rollbacktrans") {
                let db = c.db.as_ref().ok_or_else(|| HostError::new(3704, "Connection is closed"))?;
                let dsn = c
                    .connection_string
                    .trim()
                    .trim_end_matches(';')
                    .split_once('=')
                    .filter(|(k, _)| k.trim().eq_ignore_ascii_case("dsn"))
                    .map(|(_, v)| v.trim())
                    .unwrap_or("");
                if !crate::ado::write_grant(config, dsn) {
                    return Err(HostError::new(70, "No database write grant"));
                }
                if !args.is_empty() || c.transaction == (name == "begintrans") {
                    return Err(HostError::new(3251, "Invalid transaction state"));
                }
                db.transaction(name)?;
                c.transaction = name == "begintrans";
                return Ok(Some(if c.transaction { Value::Long(1) } else { Value::Empty }));
            }
            if name == "close" && c.transaction {
                c.db.as_ref().unwrap().transaction("rollbacktrans")?;
                c.transaction = false;
            }
            if name == "execute" && c.transaction {
                let sql = arg_str(args, 0, name)?;
                // Native mode is an explicit grant of the dedicated database role.
                // Check the actual open DSN and the workbook again on every execution.
                let native = std::env::var("IBIS_VBA_NATIVE_SQL_DSN").ok();
                let dsn = c.connection_string.trim().trim_end_matches(';').split_once('=')
                    .filter(|(key, _)| key.trim().eq_ignore_ascii_case("dsn"))
                    .map(|(_, value)| value.trim());
                if let Some(dsn) = dsn && native.as_deref() == Some(dsn) && crate::ado::write_grant(config, dsn) {
                    if args.len() != 1 {
                        return Err(HostError::new(450, "Unsupported Execute options"));
                    }
                    let Some(rows) = crate::ado::Cursor::execute_native(c.db.as_ref().unwrap(), &sql, idx)? else {
                        return Ok(Some(Value::Empty));
                    };
                    let value = self.create_adodb_recordset()?;
                    self.records_affected = rows.affected.unwrap_or(-1);
                    *self.adodb_rs.last_mut().unwrap() = Some(rows);
                    return Ok(Some(value));
                }
                if crate::ado::approved_sql(&sql, std::env::var("IBIS_VBA_NATIVE_QUERY").ok().as_deref()) {
                    if args.len() != 1 {
                        return Err(HostError::new(450, "Unsupported Execute options"));
                    }
                    let rows = crate::ado::Cursor::approved_rows(c.db.as_ref().unwrap(), &sql, idx)?;
                    let value = self.create_adodb_recordset()?;
                    self.records_affected = rows.affected.unwrap_or(-1);
                    *self.adodb_rs.last_mut().unwrap() = Some(rows);
                    return Ok(Some(value));
                }
                if !sql.trim_start().to_ascii_lowercase().starts_with("select") {
                    if args.len() != 1 {
                        return Err(HostError::new(450, "Unsupported Execute options"));
                    }
                    let conn = c.db.as_ref().unwrap();
                    if crate::ado::approved_sql(&sql, std::env::var("IBIS_VBA_NATIVE_DML").ok().as_deref()) {
                        self.records_affected = conn.execute_approved(&sql)?;
                    } else {
                        self.records_affected = conn.write(&sql)?;
                    }
                    return Ok(Some(Value::Empty));
                }
            }
        }
        match name {
            "execute" => {
                let conn = self.adodb_conns[idx]
                    .db
                    .as_ref()
                    .ok_or_else(|| HostError::new(3704, "Connection is closed"))?;
                let c =
                    crate::ado::Cursor::query(conn, &arg_str(args, 0, name)?, Some(idx), false)?;
                let v = self.create_adodb_recordset()?;
                *self.adodb_rs.last_mut().unwrap() = Some(c);
                Ok(Some(v))
            }
            "connectionstring" => Ok(Some(Value::Text(
                self.adodb_conns[idx].connection_string.clone(),
            ))),
            "state" => Ok(Some(Value::Long(self.adodb_conns[idx].state))),
            "open" => {
                let conn_str = args
                    .first()
                    .map(|v| v.text())
                    .filter(|s| !s.is_empty())
                    .unwrap_or_else(|| self.adodb_conns[idx].connection_string.clone());
                if self.adodb_conns[idx].db.is_some() {
                    return Err(HostError::new(3705, "Connection already open"));
                }
                self.adodb_conns[idx].db =
                    Some(self.connect_ado(config, host_vtable, &conn_str)?);
                self.adodb_conns[idx].connection_string = conn_str;
                self.adodb_conns[idx].state = 1;
                Ok(Some(Value::Empty))
            }
            "close" => {
                if self.adodb_conns[idx].db.take().is_none() {
                    return Err(HostError::new(3704, "Connection is closed"));
                }
                for rs in &mut self.adodb_rs {
                    if rs.as_ref().is_some_and(|c| c.owner == Some(idx)) {
                        *rs = None;
                    }
                }
                self.adodb_conns[idx].state = 0;
                Ok(Some(Value::Empty))
            }
            _ => Err(HostError::new(
                438,
                format!("ADODB.Connection does not support '{name}'"),
            )),
        }
    }

    fn adodb_rs_member(
        &mut self,
        config: &SandboxConfig,
        host_vtable: &ibis_vba_abi::IbisVbaHostVtable,
        idx: usize,
        name: &str,
        args: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if name == "state" {
            return Ok(Some(Value::Long(i32::from(self.adodb_rs[idx].as_ref().is_some_and(|c| c.affected.is_none())))));
        }
        if name == "nextrecordset" {
            if !args.is_empty() {
                return Err(HostError::new(450, "NextRecordset takes no input arguments"));
            }
            let rs = self.adodb_rs[idx].as_ref().ok_or_else(|| HostError::new(3704, "Recordset is closed"))?;
            self.records_affected = rs.next.as_ref().and_then(|c| c.affected).unwrap_or(-1);
            if rs.next.is_none() {
                self.adodb_rs[idx] = None;
                return Ok(Some(Value::Nothing));
            }
            let handle = self.create_adodb_recordset()?;
            let next = self.adodb_rs[idx].take().unwrap().next.unwrap();
            *self.adodb_rs.last_mut().unwrap() = Some(*next);
            return Ok(Some(handle));
        }
        if name == "open" {
            if self.adodb_rs[idx].is_some() {
                return Err(HostError::new(3705, "Recordset is open"));
            }
            let (conn, owner) = match args.get(1) {
                Some(Value::Object(h)) => {
                    let owner = self
                        .adodb_conn_index(*h)
                        .ok_or_else(|| HostError::new(13, "Expected Connection"))?;
                    (
                        self.adodb_conns[owner]
                            .db
                            .clone()
                            .ok_or_else(|| HostError::new(3704, "Connection is closed"))?,
                        Some(owner),
                    )
                }
                Some(Value::Text(s)) => (self.connect_ado(config, host_vtable, s)?, None),
                _ => {
                    return Err(HostError::new(
                        70,
                        "Recordset requires a permitted connection",
                    ));
                }
            };
            let mode = args.get(2).and_then(value_i32).unwrap_or(0);
            if !matches!(mode, 0 | 3) || args.get(3).and_then(value_i32).is_some_and(|n| n != 1) {
                return Err(HostError::new(3251, "Unsupported cursor or lock mode"));
            }
            self.adodb_rs[idx] = Some(crate::ado::Cursor::query(
                &conn,
                &arg_str(args, 0, name)?,
                owner,
                mode == 3,
            )?);
            return Ok(Some(Value::Empty));
        }
        let c = self.adodb_rs[idx]
            .as_mut()
            .filter(|c| c.affected.is_none())
            .ok_or_else(|| HostError::new(3704, "Recordset is closed"))?;
        Ok(Some(match name {
            "getrows" => {
                if args.len() > 1 {
                    return Err(HostError::new(
                        3251,
                        "GetRows Start and Fields are not supported",
                    ));
                }
                let count = match args.first() {
                    None | Some(Value::Missing) => c.rows.len(),
                    Some(v) => match value_i32(v) {
                        Some(-1) => c.rows.len(),
                        Some(n) if n > 0 => n as usize,
                        _ => return Err(HostError::new(3001, "Invalid row count")),
                    },
                };
                let end = c.rows.len().min(c.pos + count);
                let a = ibis_vba::VbaArray::recordset(c.names.len(), &c.rows[c.pos..end])
                    .ok_or_else(|| HostError::new(7, "Invalid result dimensions"))?;
                c.pos = end;
                Value::Array(Box::new(a))
            }
            "eof" => Value::Boolean(c.pos >= c.rows.len()),
            "bof" => Value::Boolean(c.rows.is_empty()),
            "recordcount" => Value::Long(if c.static_cursor {
                c.rows.len() as i32
            } else {
                -1
            }),
            "fields" if args.is_empty() => Value::Object(ObjectHandle(FIELDS_BASE + idx as u64)),
            "fields" | "" | "item" => return self.field(idx, args),
            "movenext" if c.pos < c.rows.len() => {
                c.pos += 1;
                Value::Empty
            }
            "moveprevious" if c.static_cursor && c.pos > 0 => {
                c.pos -= 1;
                Value::Empty
            }
            "moveprevious" => return Err(HostError::new(3251, "Cannot move before first record")),
            "movefirst" if !c.rows.is_empty() => {
                c.pos = 0;
                Value::Empty
            }
            "movelast" if !c.rows.is_empty() && c.static_cursor => {
                c.pos = c.rows.len() - 1;
                Value::Empty
            }
            "movefirst" | "movelast" | "movenext" => {
                return Err(HostError::new(3021, "No current record"));
            }
            "close" => {
                self.adodb_rs[idx] = None;
                Value::Empty
            }
            _ => return Err(HostError::new(438, "Unknown Recordset member")),
        }))
    }

    /// D2 ADODB sandbox: local `Data Source=<file>` must be inside the workbook's own folder;
    /// any external/network/server connection notifies the host (InfoBar gate) and defaults to deny.
    fn validate_adodb_connection(
        &mut self,
        config: &SandboxConfig,
        host_vtable: &ibis_vba_abi::IbisVbaHostVtable,
        conn_str: &str,
    ) -> Result<(), HostError> {
        let lower = conn_str.to_ascii_lowercase();
        let is_external = lower
            .split_once('=')
            .is_some_and(|(k, _)| k.trim() == "dsn")
            || lower.contains("http://")
            || lower.contains("https://")
            || lower.contains("server=")
            || lower.contains("host=")
            || lower.contains("sqloledb")
            || lower.contains("msdasql")
            || lower.contains("driver=")
            || lower.contains(r"\\");

        if is_external {
            if !config.allow_external_adodb {
                self.external_adodb_blocked = Some("External ADODB".to_owned());
                let _ = host_vtable.invoke(
                    ibis_vba_abi::HOST_OP_REQUEST_EXTERNAL_ADODB,
                    b"External ADODB",
                );
                return Err(HostError::new(
                    70,
                    "Permission denied: external ADODB connection requires user approval via InfoBar",
                ));
            }
            return Ok(());
        }

        // Extract `Data Source=...` and enforce the exact workbook-folder sandbox.
        if let Some(ds) = extract_data_source(conn_str) {
            let _ = resolve_sandbox_file(config, &ds, false)?;
            return Ok(());
        }

        Err(HostError::new(
            70,
            "Permission denied: ADODB connection must target a file inside the workbook folder",
        ))
    }
}

fn extract_data_source(conn_str: &str) -> Option<String> {
    for part in conn_str.split(';') {
        if let Some((k, v)) = part.split_once('=')
            && (k.trim().eq_ignore_ascii_case("data source")
                || k.trim().eq_ignore_ascii_case("dbq"))
            {
                let v = v.trim().trim_matches('"').trim_matches('\'');
                if !v.is_empty() {
                    return Some(v.to_owned());
                }
            }
    }
    None
}

fn arg_str(args: &[Value], idx: usize, member: &str) -> Result<String, HostError> {
    match args.get(idx) {
        Some(Value::Missing) | None => Err(HostError::new(449, format!("{member} argument is required"))),
        Some(v) => Ok(v.text()),
    }
}

fn value_truthy(v: &Value) -> bool {
    match v {
        Value::Boolean(b) => *b,
        Value::Long(n) => *n != 0,
        Value::Integer(n) => *n != 0,
        Value::Double(f) => *f != 0.0,
        Value::Missing => true,
        _ => false,
    }
}

fn value_i32(v: &Value) -> Option<i32> {
    match v {
        Value::Long(n) => Some(*n),
        Value::Integer(n) => Some(i32::from(*n)),
        Value::Byte(n) => Some(i32::from(*n)),
        Value::Double(f) => Some(*f as i32),
        _ => None,
    }
}

#[cfg(test)]
mod ado_tests {
    use super::*;
    use ibis_vba_abi::IbisVbaHostVtable;

    #[test]
    fn affected_count_is_byref_and_a_closed_result_can_advance() {
        use ibis_vba::Host;
        let mut host = crate::excel_host::ExcelHost::new(
            Default::default(), Default::default(), IbisVbaHostVtable::none());
        let sb = &mut host.sandbox_objects;
        let Value::Object(first) = sb.create_adodb_recordset().unwrap() else { panic!() };
        sb.adodb_rs[0] = Some(crate::ado::Cursor {
            affected: Some(2),
            next: Some(Box::new(crate::ado::Cursor {
                affected: Some(5),
                next: Some(Box::new(crate::ado::Cursor {
                    names: vec!["total".into()], rows: vec![vec![Value::Long(33)]],
                    ..Default::default()
                })),
                ..Default::default()
            })),
            ..Default::default()
        });
        assert_eq!(host.writable_parameters(first, "nextrecordset", 1).unwrap(), vec![(0,12,true)]);
        assert_eq!(host.member(first,"state",&[]).unwrap(),Some(Value::Long(0)));
        assert!(host.member(first,"eof",&[]).is_err());
        let (Value::Object(second), updates) = host.member_with_references(
            first, "nextrecordset", &[Value::Empty], &[Some(0)], &[&Value::Empty]).unwrap() else { panic!() };
        assert_eq!(updates, vec![Value::Long(5)]);
        let (Value::Object(third), updates) = host.member_with_references(
            second, "nextrecordset", &[Value::Empty], &[Some(0)], &[&Value::Long(5)]).unwrap() else { panic!() };
        assert_eq!(updates, vec![Value::Long(-1)]);
        assert_eq!(host.member(third,"state",&[]).unwrap(),Some(Value::Long(1)));
        assert_eq!(host.sandbox_objects.copy_rows(third,1,1,false).unwrap()[0][0],Value::Long(33));
    }

    #[test]
    fn next_recordset_closes_previous_and_keeps_empty_set() {
        let mut sb = SandboxObjects::default();
        let cfg = SandboxConfig::default();
        let vt = IbisVbaHostVtable::none();
        let Value::Object(first) = sb.create_adodb_recordset().unwrap() else { panic!() };
        sb.adodb_rs[0] = Some(crate::ado::Cursor {
            next: Some(Box::new(crate::ado::Cursor {
                names: vec!["EmptyResult".into()],
                ..Default::default()
            })),
            ..Default::default()
        });
        let Some(Value::Object(second)) = sb.member(&cfg, &vt, first, "nextrecordset", &[]).unwrap() else { panic!() };
        assert!(matches!(sb.member(&cfg, &vt, first, "state", &[]), Ok(Some(Value::Long(0)))));
        assert!(sb.member(&cfg, &vt, first, "nextrecordset", &[]).is_err());
        assert!(matches!(sb.member(&cfg, &vt, second, "eof", &[]), Ok(Some(Value::Boolean(true)))));
        assert!(matches!(sb.member(&cfg, &vt, second, "nextrecordset", &[]), Ok(Some(Value::Nothing))));
        assert!(matches!(sb.member(&cfg, &vt, second, "state", &[]), Ok(Some(Value::Long(0)))));
    }

    #[test]
    fn connection_failure_never_opens_and_secrets_stay_private() {
        let mut sb = SandboxObjects::default();
        let cfg = SandboxConfig::default();
        let vt = IbisVbaHostVtable::none();
        let Value::Object(h) = sb.create_adodb_connection().unwrap() else {
            panic!()
        };
        for connection in [
            "DSN=IBIS252",
            "Server=localhost;Password=secret;",
            "Data Source=missing.sqlite",
        ] {
            assert!(
                sb.member(&cfg, &vt, h, "open", &[Value::Text(connection.into())])
                    .is_err()
            );
            assert!(matches!(
                sb.member(&cfg, &vt, h, "state", &[]),
                Ok(Some(Value::Long(0)))
            ));
            assert!(
                !sb.external_adodb_blocked
                    .as_deref()
                    .unwrap_or_default()
                    .contains("secret")
            );
        }
    }

    #[cfg(any(windows, feature = "odbc"))]
    #[test]
    #[ignore = "requires the private transactional WRITE252 fixture"]
    fn write_transaction() {
        let mut sb = SandboxObjects::default();
        let cfg = SandboxConfig {
            allow_external_adodb: true,
            workbook_path: Some(std::env::var("IBIS_VBA_WRITE_BOOK").unwrap()),
            ..Default::default()
        };
        let vt = IbisVbaHostVtable::none();
        let Value::Object(h) = sb.create_adodb_connection().unwrap() else { panic!() };
        let ds = Value::Text("DSN=WRITE252".into());
        assert!(
            sb.member(
                &SandboxConfig {
                    allow_external_adodb: true,
                    ..Default::default()
                },
                &vt,
                h,
                "open",
                std::slice::from_ref(&ds)
            )
            .is_err()
        );
        sb.member(&cfg, &vt, h, "open", &[ds]).unwrap();
        let mut run = |verb: &str, sql: &str| {
            let args = if sql.is_empty() { vec![] } else { vec![Value::Text(sql.into())] };
            sb.member(&cfg, &vt, h, verb, &args)
        };
        let insert = "INSERT INTO Changes (Id,Amount,Team) VALUES (252,16,'North')";
        assert!(run("execute", insert).is_err());
        run("begintrans", "").unwrap();
        assert!(run("begintrans", "").is_err());
        for bad in [
            "DELETE FROM Changes",
            "UPDATE Changes SET Amount=0",
            "DELETE FROM Changes WHERE Id=252 OR 1=1",
            "DELETE FROM Changes WHERE Id=252; DROP TABLE Changes",
        ] {
            assert!(run("execute", bad).is_err());
        }
        run("execute", insert).unwrap();
        run("rollbacktrans", "").unwrap();
        run("begintrans", "").unwrap();
        run("execute", insert).unwrap();
        let expression = "UPDATE Changes SET Amount=Amount+2 WHERE Id IN (252,253)";
        if std::env::var("IBIS_VBA_NATIVE_DML").as_deref() == Ok(expression) {
            assert!(run("execute", &format!("{expression} OR 1=1")).is_err());
            run("execute", expression).unwrap();
        } else {
            run("execute", "UPDATE Changes SET Amount=18 WHERE Id=252").unwrap();
        }
        run("committrans", "").unwrap();
        run("close", "").unwrap();
        run("open", "DSN=WRITE252").unwrap();
        let Some(Value::Object(rs)) = run("execute", "SELECT Amount FROM Changes WHERE Id=252").unwrap() else {
            panic!()
        };
        assert_eq!(sb.copy_rows(rs, 1, 1, false).unwrap()[0][0].text(), "18");
        sb.member(&cfg, &vt, h, "begintrans", &[]).unwrap();
        let query = "WITH sales AS (SELECT Amount FROM Changes WHERE Id=252) SELECT Amount*2 FROM sales";
        if std::env::var("IBIS_VBA_NATIVE_QUERY").as_deref() == Ok(query) {
            let Some(Value::Object(rs)) = sb.member(&cfg, &vt, h, "execute", &[Value::Text(query.into())]).unwrap() else {
                panic!()
            };
            assert_eq!(sb.copy_rows(rs, 1, 1, false).unwrap()[0][0].text(), "36");
        }
        sb.member(&cfg, &vt, h, "execute", &[Value::Text("DELETE FROM Changes WHERE Id=252".into())])
            .unwrap();
        sb.member(&cfg, &vt, h, "committrans", &[]).unwrap();
        sb.member(&cfg, &vt, h, "close", &[]).unwrap();
    }

    #[cfg(any(windows, feature = "odbc"))]
    #[test]
    #[ignore = "requires a separate disposable native SQL DSN and transaction"]
    fn native_sql_transaction() {
        let mut sb = SandboxObjects::default();
        let cfg = SandboxConfig {
            allow_external_adodb: true,
            workbook_path: Some(std::env::var("IBIS_VBA_WRITE_BOOK").unwrap()),
            ..Default::default()
        };
        let vt = IbisVbaHostVtable::none();
        let Value::Object(h) = sb.create_adodb_connection().unwrap() else { panic!() };
        let mut run = |verb: &str, sql: &str| {
            let args = if sql.is_empty() { vec![] } else { vec![Value::Text(sql.into())] };
            sb.member(&cfg, &vt, h, verb, &args)
        };
        run("open", "DSN=NATIVE252").unwrap();
        let insert = "INSERT INTO Changes (Id,Amount,Team) VALUES (1,6,'a'),(2,9,'b'),(3,10,'a')";
        assert!(run("execute", insert).is_err());
        run("begintrans", "").unwrap();
        run("execute", insert).unwrap();
        run("execute", "UPDATE Changes SET Amount=Amount+2 WHERE Amount IN (6,10)").unwrap();
        let Some(Value::Object(rs)) = run("execute", "WITH sales AS (SELECT Amount FROM Changes WHERE Team='a') SELECT SUM(Amount)*2 FROM sales").unwrap() else { panic!() };
        assert_eq!(sb.copy_rows(rs, 1, 1, false).unwrap()[0][0].text(), "40");
        sb.member(&cfg, &vt, h, "rollbacktrans", &[]).unwrap();
        sb.member(&cfg, &vt, h, "close", &[]).unwrap();
    }

    #[cfg(any(windows, feature = "odbc"))]
    #[test]
    #[ignore = "requires the dedicated read-only IBIS252 ODBC fixture"]
    fn approved_database() {
        let mut sb = SandboxObjects::default();
        let cfg = SandboxConfig {
            allow_external_adodb: true,
            ..Default::default()
        };
        let vt = IbisVbaHostVtable::none();
        let Value::Object(h) = sb.create_adodb_connection().unwrap() else {
            panic!()
        };
        for conn in ["DSN=NotAllowed", "DSN=IBIS252;Driver=other"] {
            assert!(
                sb.member(&cfg, &vt, h, "open", &[Value::Text(conn.into())])
                    .is_err()
            );
        }
        sb.member(&cfg, &vt, h, "open", &[Value::Text("DSN=IBIS252".into())])
            .unwrap();
        for sql in [
            "DELETE FROM Data",
            "SELECT 1; SELECT 2",
            "SELECT SLEEP(5)",
            "SELECT Amount INTO Other FROM Data",
        ] {
            assert!(
                sb.member(&cfg, &vt, h, "execute", &[Value::Text(sql.into())])
                    .is_err()
            );
        }
        let sql = "SELECT Team, SUM(Amount) AS Total FROM Data GROUP BY Team ORDER BY Team";
        let Some(Value::Object(rs)) = sb
            .member(&cfg, &vt, h, "execute", &[Value::Text(sql.into())])
            .unwrap()
        else {
            panic!()
        };
        let rows = sb.copy_rows(rs, 2, 2, false).unwrap();
        assert_eq!(rows.len(), 2);
        assert_eq!(rows[0][0].text(), "North");
        assert_eq!(rows[0][1].text(), "16");
        assert_eq!(rows[1][1].text(), "9");
        sb.member(&cfg, &vt, h, "close", &[]).unwrap();
        assert!(sb.copy_rows(rs, 1, 1, false).is_err());
    }
}
