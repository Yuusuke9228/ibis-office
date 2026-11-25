// SPDX-License-Identifier: AGPL-3.0-only

use std::ffi::OsStr;
use std::fs::{self, File, OpenOptions};
use std::io::{self, BufReader};
use std::path::{Component, Path};

use ibis_vba::{HostError, SequentialInput};

pub(super) fn open(workbook: Option<&str>, input: &str) -> Result<SequentialInput, HostError> {
    let workbook = workbook
        .map(Path::new)
        .filter(|path| path.is_absolute())
        .ok_or_else(|| HostError::new(70, "Save the workbook before opening a VBA input file"))?;
    let root = workbook.parent().ok_or_else(permission_denied)?;
    let root = fs::canonicalize(root).map_err(path_error)?;
    let request = Path::new(input);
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

    let file = open_local(&root, filename).map_err(file_error)?;
    let metadata = file.metadata().map_err(file_error)?;
    if !metadata.is_file() || is_reparse_point(&metadata) {
        return Err(permission_denied());
    }
    let length = i32::try_from(metadata.len())
        .map_err(|_| HostError::new(6, "Sequential input length exceeds a VBA Long"))?;
    Ok(SequentialInput {
        reader: Box::new(BufReader::new(file)),
        length: length as u32,
    })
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

#[cfg(unix)]
fn open_local(root: &Path, filename: &OsStr) -> io::Result<File> {
    use std::ffi::CString;
    use std::os::fd::{AsRawFd, FromRawFd};
    use std::os::unix::{ffi::OsStrExt as _, fs::OpenOptionsExt as _};

    let directory = OpenOptions::new()
        .read(true)
        .custom_flags(libc::O_DIRECTORY | libc::O_NOFOLLOW)
        .open(root)?;
    let filename = CString::new(filename.as_bytes())?;
    // SAFETY: the directory and NUL-terminated name remain live for the call. The
    // read-only flags do not require a mode, and success gives us a new descriptor.
    let descriptor = unsafe {
        libc::openat(
            directory.as_raw_fd(),
            filename.as_ptr(),
            libc::O_RDONLY | libc::O_CLOEXEC | libc::O_NOFOLLOW | libc::O_NONBLOCK,
        )
    };
    if descriptor == -1 {
        return Err(io::Error::last_os_error());
    }
    // SAFETY: openat returned an owned descriptor, transferred to this File once.
    Ok(unsafe { File::from_raw_fd(descriptor) })
}

#[cfg(windows)]
fn open_local(root: &Path, filename: &OsStr) -> io::Result<File> {
    use std::os::windows::fs::OpenOptionsExt as _;

    // FILE_FLAG_OPEN_REPARSE_POINT prevents following a link at the file name.
    OpenOptions::new()
        .read(true)
        .custom_flags(0x0020_0000)
        .open(root.join(filename))
}

#[cfg(not(any(unix, windows)))]
fn open_local(_: &Path, _: &OsStr) -> io::Result<File> {
    Err(io::ErrorKind::PermissionDenied.into())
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
