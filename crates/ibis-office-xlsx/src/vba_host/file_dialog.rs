// SPDX-License-Identifier: AGPL-3.0-only

//! `Application.GetOpenFilename`, `Application.GetSaveAsFilename` and
//! `Application.FileDialog(msoFileDialog…)`.
//!
//! They only ask for paths: the answer is the chosen path (or `False` / `0`
//! when cancelled), and nothing is opened or written here. Reading or writing
//! the chosen file afterwards goes through the usual file statements and
//! their workbook-folder policy. The dialog itself is the platform's own file
//! chooser, shown by the editor through [`super::DebugDialogs::file_dialog`];
//! a run without dialogs raises error 5, like MsgBox.

use std::path::{Path, PathBuf};

use ibis_vba::{ObjectHandle, VbaArray};

use super::application_environment::{boolean, text};
use super::{HostError, Value, WorksheetHost};

const MSO_FILE_DIALOG_OPEN: i32 = 1;
const MSO_FILE_DIALOG_SAVE_AS: i32 = 2;
const MSO_FILE_DIALOG_FILE_PICKER: i32 = 3;
const MSO_FILE_DIALOG_FOLDER_PICKER: i32 = 4;
// Keep removed filter identities retired for the lifetime of the host.
const MAX_FILTERS: usize = 65_536;
const FILTER_END: u64 = 200 + MAX_FILTERS as u64 - 1;

pub(super) const GET_OPEN_PARAMETERS: &[&str] = &[
    "filefilter",
    "filterindex",
    "title",
    "buttontext",
    "multiselect",
];
pub(super) const GET_SAVE_AS_PARAMETERS: &[&str] = &[
    "initialfilename",
    "filefilter",
    "filterindex",
    "title",
    "buttontext",
];
pub(super) const FILE_DIALOG_PARAMETERS: &[&str] = &["filedialogtype"];
const FILTERS_ADD_PARAMETERS: &[&str] = &["description", "extensions", "position"];

pub(super) fn constant(name: &str) -> Option<i32> {
    Some(match name {
        "msofiledialogopen" => MSO_FILE_DIALOG_OPEN,
        "msofiledialogsaveas" => MSO_FILE_DIALOG_SAVE_AS,
        "msofiledialogfilepicker" => MSO_FILE_DIALOG_FILE_PICKER,
        "msofiledialogfolderpicker" => MSO_FILE_DIALOG_FOLDER_PICKER,
        _ => return None,
    })
}

/// What the chooser asks for.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(crate) enum FileDialogKind {
    Open,
    Save,
    Folder,
}

/// One "Description (*.ext)" choice of a chooser. No extensions: any file.
#[derive(Clone, Debug, PartialEq, Eq)]
pub(crate) struct FileFilter {
    pub(crate) description: String,
    pub(crate) patterns: String,
    pub(crate) extensions: Vec<String>,
}

/// A file chooser the editor shows for a macro.
#[derive(Clone, Debug, PartialEq, Eq)]
pub(crate) struct FileDialogRequest {
    pub(crate) kind: FileDialogKind,
    pub(crate) title: Option<String>,
    pub(crate) button: Option<String>,
    pub(crate) multiple: bool,
    pub(crate) directory: Option<PathBuf>,
    pub(crate) suggested_name: Option<String>,
    pub(crate) filters: Vec<FileFilter>,
    /// The filter in effect (0-based index into `filters`).
    pub(crate) filter: usize,
}

impl FileDialogRequest {
    /// The extensions the chooser lets through (empty: any file).
    pub(crate) fn extensions(&self) -> Vec<String> {
        self.filters
            .get(self.filter)
            .map(|filter| filter.extensions.clone())
            .unwrap_or_default()
    }
}

/// Known extensions a wildcard such as `*.xls*` stands for.
const KNOWN_EXTENSIONS: &[&str] = &[
    "xls", "xlsx", "xlsm", "xlsb", "xlt", "xltx", "xltm", "xla", "xlam", "csv", "txt", "prn",
    "xml", "htm", "html", "doc", "docx", "docm", "ppt", "pptx", "pptm", "pdf", "json", "ods",
];

fn filter(description: &str, patterns: &str) -> Result<FileFilter, HostError> {
    let mut extensions = Vec::new();
    for pattern in patterns
        .split([';', ','])
        .map(str::trim)
        .filter(|pattern| !pattern.is_empty())
    {
        let extension = pattern
            .rsplit_once('.')
            .map(|(_, extension)| extension)
            .ok_or_else(|| HostError::new(5, format!("Invalid file filter '{pattern}'")))?
            .to_ascii_lowercase();
        if extension.is_empty() || extension == "*" {
            return Ok(FileFilter {
                description: description.into(),
                patterns: patterns.into(),
                extensions: Vec::new(),
            });
        }
        if let Some(prefix) = extension
            .strip_suffix('*')
            .filter(|prefix| !prefix.contains(['*', '?']))
        {
            extensions.extend(
                KNOWN_EXTENSIONS
                    .iter()
                    .filter(|known| known.starts_with(prefix))
                    .map(|known| known.to_string()),
            );
        } else if extension.contains(['*', '?']) {
            return Ok(FileFilter {
                description: description.into(),
                patterns: patterns.into(),
                extensions: Vec::new(),
            });
        } else {
            extensions.push(extension);
        }
    }
    extensions.dedup();
    Ok(FileFilter {
        description: description.into(),
        patterns: patterns.into(),
        extensions,
    })
}

/// `"Excel Files (*.xls*),*.xls*,Text (*.txt),*.txt"`.
fn filter_list(source: &str) -> Result<Vec<FileFilter>, HostError> {
    let parts: Vec<&str> = source.split(',').collect();
    if !parts.len().is_multiple_of(2) {
        return Err(HostError::new(
            1004,
            "FileFilter needs description and pattern pairs",
        ));
    }
    parts
        .chunks(2)
        .map(|pair| filter(pair[0].trim(), pair[1]))
        .collect()
}

fn all_files() -> FileFilter {
    FileFilter {
        description: "All Files (*.*)".into(),
        patterns: "*.*".into(),
        extensions: Vec::new(),
    }
}

fn default_filters(kind: i32) -> Vec<FileFilter> {
    match kind {
        MSO_FILE_DIALOG_OPEN => vec![
            all_files(),
            filter(
                "Excel Files",
                "*.xl*;*.xlsx;*.xlsm;*.xlsb;*.xlam;*.xltx;*.xltm;*.xls;*.xla;*.xlt;*.xlm;*.xlw",
            )
            .unwrap(),
        ],
        MSO_FILE_DIALOG_SAVE_AS => vec![
            filter("Excel Workbook", "*.xlsx").unwrap(),
            filter("Excel Macro-Enabled Workbook", "*.xlsm").unwrap(),
            filter("CSV UTF-8 (Comma delimited)", "*.csv").unwrap(),
        ],
        _ => Vec::new(),
    }
}

/// Excel reuses one dialog and resets its options when its type changes.
#[derive(Clone, Debug)]
struct DialogState {
    title: Option<String>,
    button: Option<String>,
    initial: String,
    multiple: bool,
    filters: Vec<usize>,
    filter_index: i32,
    selected: Vec<String>,
}

impl DialogState {
    fn new(kind: i32, filters: Vec<usize>) -> Self {
        Self {
            title: None,
            button: None,
            initial: String::new(),
            multiple: kind != MSO_FILE_DIALOG_SAVE_AS && kind != MSO_FILE_DIALOG_FOLDER_PICKER,
            filters,
            filter_index: 0,
            selected: Vec::new(),
        }
    }
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
enum Part {
    Dialog,
    Filters,
    Selected,
    Filter(usize),
}

fn handle(part: Part) -> ObjectHandle {
    ObjectHandle(
        u64::MAX
            - match part {
                Part::Dialog => 100,
                Part::Filters => 101,
                Part::Selected => 102,
                Part::Filter(id) => 200 + id as u64,
            },
    )
}

fn decode(object: ObjectHandle) -> Option<Part> {
    match u64::MAX - object.0 {
        100 => Some(Part::Dialog),
        101 => Some(Part::Filters),
        102 => Some(Part::Selected),
        offset @ 200..=FILTER_END => Some(Part::Filter((offset - 200) as usize)),
        _ => None,
    }
}

#[derive(Default)]
pub(super) struct FileDialogs {
    kind: i32,
    current: Option<DialogState>,
    // Excel keeps previously returned filters readable even after Delete.
    catalog: Vec<FileFilter>,
    retained_bytes: usize,
}

impl FileDialogs {
    fn select(&mut self, kind: i32) -> Result<(), HostError> {
        if kind != self.kind {
            let defaults = default_filters(kind);
            let start = self.catalog.len();
            if start + defaults.len() > MAX_FILTERS {
                return Err(HostError::new(7, "Out of memory"));
            }
            self.catalog.extend(defaults);
            self.current = Some(DialogState::new(
                kind,
                (start..self.catalog.len()).collect(),
            ));
            self.kind = kind;
        }
        Ok(())
    }

    fn state(&mut self) -> Result<&mut DialogState, HostError> {
        self.current
            .as_mut()
            .ok_or_else(|| HostError::new(91, "File dialog not set"))
    }

    pub(super) fn object_type(object: ObjectHandle) -> Option<&'static str> {
        decode(object).map(|part| match part {
            Part::Dialog => "FileDialog",
            Part::Filters => "FileDialogFilters",
            Part::Selected => "FileDialogSelectedItems",
            Part::Filter(_) => "FileDialogFilter",
        })
    }

    pub(super) fn parameters(object: ObjectHandle, name: &str) -> Option<&'static [&'static str]> {
        match (decode(object)?, name) {
            (Part::Filters, "add") => Some(FILTERS_ADD_PARAMETERS),
            _ => Some(&[]),
        }
    }

    pub(super) fn collection_items(&mut self, object: ObjectHandle) -> Option<Vec<Value>> {
        let part = decode(object)?;
        let state = self.current.as_ref()?;
        Some(match part {
            Part::Selected => state.selected.iter().cloned().map(Value::Text).collect(),
            Part::Filters => state
                .filters
                .iter()
                .map(|id| Value::Object(handle(Part::Filter(*id))))
                .collect(),
            _ => return None,
        })
    }
}

fn index(value: &Value, count: usize) -> Result<usize, HostError> {
    let number = value
        .worksheet_number()
        .ok_or_else(|| HostError::new(13, "Type mismatch"))?
        .round_ties_even();
    if !(1.0..=count as f64).contains(&number) {
        return Err(HostError::new(5, "Invalid procedure call or argument"));
    }
    Ok(number as usize)
}

fn present(arguments: &[Value], index: usize) -> Option<&Value> {
    arguments
        .get(index)
        .filter(|value| !matches!(value, Value::Missing))
}

fn one_based(values: Vec<Value>) -> Result<Value, HostError> {
    let count = i32::try_from(values.len()).map_err(|_| HostError::new(6, "Overflow"))?;
    VbaArray::from_automation_values(vec![(1, count)], values)
        .map(|array| Value::Array(Box::new(array)))
        .ok_or_else(|| HostError::new(7, "Out of memory"))
}

fn path_text(path: &Path) -> String {
    path.to_string_lossy().into_owned()
}

impl WorksheetHost<'_> {
    fn workbook_folder(&self) -> Option<PathBuf> {
        self.book_path
            .as_deref()
            .map(Path::new)
            .filter(|path| path.is_absolute())
            .and_then(Path::parent)
            .map(Path::to_path_buf)
    }

    /// Split `InitialFileName` into the folder to show and the name to suggest.
    fn initial_location(&self, initial: &str) -> (Option<PathBuf>, Option<String>) {
        let folder = self.workbook_folder();
        let initial = initial.trim();
        if initial.is_empty() {
            return (folder, None);
        }
        // Do not probe network shares, devices or drive-relative paths
        // supplied by a macro before the user opens the native picker.
        if initial.starts_with(r"\\") || initial.starts_with("//") {
            return (folder, None);
        }
        let path = Path::new(initial);
        if path.is_relative() && initial.contains(':') {
            return (folder, None);
        }
        let path = if path.is_absolute() {
            path.to_path_buf()
        } else if let Some(folder) = &folder {
            folder.join(path)
        } else {
            path.to_path_buf()
        };
        if initial.ends_with(['/', '\\']) {
            return (Some(path), None);
        }
        let name = path
            .file_name()
            .map(|name| name.to_string_lossy().into_owned())
            .filter(|name| !name.contains(['*', '?']));
        let directory = path
            .parent()
            .map(Path::to_path_buf)
            .filter(|parent| parent.is_absolute())
            .or(folder);
        (directory, name)
    }

    fn show_file_dialog(
        &mut self,
        request: FileDialogRequest,
    ) -> Result<Option<Vec<PathBuf>>, HostError> {
        if self.caller.is_some() || self.calculating_project.is_some() || self.ranges.isolated_addin
        {
            return Err(HostError::new(
                1004,
                "File dialogs are unavailable in this execution context",
            ));
        }
        self.dialogs
            .as_deref_mut()
            .ok_or_else(|| HostError::new(5, "File dialogs are unavailable in this host"))?
            .file_dialog(request)
    }

    fn filter_choice(filters: &[FileFilter], index: Option<&Value>) -> Result<usize, HostError> {
        let Some(index) = index else { return Ok(0) };
        let number = index
            .worksheet_number()
            .ok_or_else(|| HostError::new(13, "FilterIndex requires a number"))?
            .round_ties_even();
        // Excel falls back to the first filter for an index out of range.
        Ok(if number >= 1.0 && number <= filters.len() as f64 {
            number as usize - 1
        } else {
            0
        })
    }

    /// `Application.GetOpenFilename([FileFilter], [FilterIndex], [Title], [ButtonText], [MultiSelect])`.
    pub(super) fn get_open_filename(
        &mut self,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if arguments.len() > GET_OPEN_PARAMETERS.len() {
            return Err(HostError::new(450, "Too many GetOpenFilename arguments"));
        }
        let filters = match present(arguments, 0) {
            Some(value) => filter_list(&text(value, "GetOpenFilename")?)?,
            None => vec![all_files()],
        };
        let filter = Self::filter_choice(&filters, present(arguments, 1))?;
        let title = present(arguments, 2)
            .map(|value| text(value, "GetOpenFilename"))
            .transpose()?;
        let multiple = present(arguments, 4)
            .map(|value| boolean(value, "GetOpenFilename"))
            .transpose()?
            .unwrap_or(false);
        let request = FileDialogRequest {
            kind: FileDialogKind::Open,
            title,
            button: present(arguments, 3)
                .map(|v| text(v, "GetOpenFilename"))
                .transpose()?,
            multiple,
            directory: self.workbook_folder(),
            suggested_name: None,
            filters,
            filter,
        };
        let chosen = self
            .show_file_dialog(request)?
            .filter(|paths| !paths.is_empty());
        Ok(Some(match chosen {
            None => Value::Boolean(false),
            Some(paths) if multiple => one_based(
                paths
                    .iter()
                    .map(|path| Value::Text(path_text(path)))
                    .collect(),
            )?,
            Some(paths) => Value::Text(path_text(&paths[0])),
        }))
    }

    /// `Application.GetSaveAsFilename([InitialFilename], [FileFilter], [FilterIndex], [Title], [ButtonText])`.
    pub(super) fn get_save_as_filename(
        &mut self,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if arguments.len() > GET_SAVE_AS_PARAMETERS.len() {
            return Err(HostError::new(450, "Too many GetSaveAsFilename arguments"));
        }
        let initial = present(arguments, 0)
            .map(|value| text(value, "GetSaveAsFilename"))
            .transpose()?
            .unwrap_or_default();
        let filters = match present(arguments, 1) {
            Some(value) => filter_list(&text(value, "GetSaveAsFilename")?)?,
            None => vec![all_files()],
        };
        let filter = Self::filter_choice(&filters, present(arguments, 2))?;
        let title = present(arguments, 3)
            .map(|value| text(value, "GetSaveAsFilename"))
            .transpose()?;
        let (directory, suggested_name) = self.initial_location(&initial);
        let request = FileDialogRequest {
            kind: FileDialogKind::Save,
            title,
            button: present(arguments, 4)
                .map(|v| text(v, "GetSaveAsFilename"))
                .transpose()?,
            multiple: false,
            directory,
            suggested_name,
            filters,
            filter,
        };
        Ok(Some(
            match self
                .show_file_dialog(request)?
                .and_then(|paths| paths.into_iter().next())
            {
                None => Value::Boolean(false),
                Some(path) => Value::Text(path_text(&path)),
            },
        ))
    }

    /// `Application.FileDialog(Type)`.
    pub(super) fn application_file_dialog(
        &mut self,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let [kind] = arguments else {
            return Err(HostError::new(449, "Argument not optional"));
        };
        let kind = kind
            .worksheet_number()
            .ok_or_else(|| HostError::new(13, "Type mismatch"))?
            .round_ties_even();
        if !(1.0..=4.0).contains(&kind) {
            return Err(HostError::new(5, "Invalid procedure call or argument"));
        }
        self.ranges.file_dialogs.select(kind as i32)?;
        Ok(Some(Value::Object(handle(Part::Dialog))))
    }

    pub(super) fn file_dialog_member(
        &mut self,
        object: ObjectHandle,
        name: &str,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let kind = self.ranges.file_dialogs.kind;
        let Some(part) = decode(object) else {
            return Ok(None);
        };
        match part {
            Part::Dialog => self.dialog_member(kind, name, arguments),
            Part::Filters => self.filters_member(kind, name, arguments),
            Part::Selected => {
                let state = self.ranges.file_dialogs.state()?;
                match (name, arguments) {
                    ("count", []) => Ok(Some(Value::Long(state.selected.len() as i32))),
                    ("item" | "", [position]) => {
                        let position = index(position, state.selected.len())?;
                        Ok(Some(Value::Text(state.selected[position - 1].clone())))
                    }
                    ("parent", []) => Ok(Some(Value::Object(handle(Part::Dialog)))),
                    _ => Err(HostError::new(
                        438,
                        "Object doesn't support this property or method",
                    )),
                }
            }
            Part::Filter(id) => {
                let filter = self
                    .ranges
                    .file_dialogs
                    .catalog
                    .get(id)
                    .ok_or_else(|| HostError::new(5, "The filter was removed"))?;
                match (name, arguments) {
                    ("description", []) => Ok(Some(Value::Text(filter.description.clone()))),
                    ("extensions", []) => Ok(Some(Value::Text(filter.patterns.clone()))),
                    _ => Err(HostError::new(
                        438,
                        "Object doesn't support this property or method",
                    )),
                }
            }
        }
    }

    fn dialog_member(
        &mut self,
        kind: i32,
        name: &str,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let state = self.ranges.file_dialogs.state()?;
        let value = match (name, arguments) {
            ("title", []) => Value::Text(state.title.clone().unwrap_or_default()),
            ("buttonname", []) => Value::Text(state.button.clone().unwrap_or_default()),
            ("initialfilename", []) => Value::Text(state.initial.clone()),
            ("allowmultiselect", []) => Value::Boolean(state.multiple),
            ("filterindex", []) => Value::Long(state.filter_index),
            ("dialogtype", []) => Value::Long(kind),
            ("filters", []) => Value::Object(handle(Part::Filters)),
            ("filters", [position]) => {
                let position = index(position, state.filters.len())?;
                Value::Object(handle(Part::Filter(state.filters[position - 1])))
            }
            ("selecteditems", []) => Value::Object(handle(Part::Selected)),
            ("selecteditems", [position]) => {
                let position = index(position, state.selected.len())?;
                Value::Text(state.selected[position - 1].clone())
            }
            ("show", []) => return self.show_application_file_dialog(kind).map(Some),
            ("execute", []) => {
                return Err(HostError::new(
                    1004,
                    "FileDialog.Execute is not supported; open or save the chosen path with Workbooks.Open or Workbook.SaveAs",
                ));
            }
            _ => {
                return Err(HostError::new(
                    438,
                    "Object doesn't support this property or method",
                ));
            }
        };
        Ok(Some(value))
    }

    fn filters_member(
        &mut self,
        kind: i32,
        name: &str,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let editable = matches!(kind, MSO_FILE_DIALOG_OPEN | MSO_FILE_DIALOG_FILE_PICKER);
        let FileDialogs {
            current,
            catalog,
            retained_bytes,
            ..
        } = &mut self.ranges.file_dialogs;
        let state = current
            .as_mut()
            .ok_or_else(|| HostError::new(91, "File dialog not set"))?;
        match (name, arguments) {
            ("count", []) => Ok(Some(Value::Long(state.filters.len() as i32))),
            ("item" | "", [position]) => {
                let position = index(position, state.filters.len())?;
                Ok(Some(Value::Object(handle(Part::Filter(
                    state.filters[position - 1],
                )))))
            }
            ("clear", []) if editable => {
                state.filters.clear();
                Ok(Some(Value::Empty))
            }
            ("delete", arguments) if editable && arguments.len() <= 1 => {
                match present(arguments, 0) {
                    None => state.filters.clear(),
                    Some(position) => {
                        let position = index(position, state.filters.len())?;
                        state.filters.remove(position - 1);
                    }
                }
                Ok(Some(Value::Empty))
            }
            ("add", arguments) if editable && (2..=3).contains(&arguments.len()) => {
                let description = text(&arguments[0], "FileDialogFilters.Add")?;
                let patterns = text(&arguments[1], "FileDialogFilters.Add")?;
                let added = filter(&description, &patterns)?;
                let bytes = description.len().saturating_add(patterns.len());
                if catalog.len() >= MAX_FILTERS
                    || retained_bytes.saturating_add(bytes) > 8 * 1024 * 1024
                {
                    return Err(HostError::new(7, "Out of memory"));
                }
                let position = match present(arguments, 2) {
                    Some(position) => index(position, state.filters.len() + 1)?,
                    None => state.filters.len() + 1,
                };
                state.filters.insert(position - 1, catalog.len());
                catalog.push(added);
                *retained_bytes += bytes;
                Ok(Some(Value::Object(handle(Part::Filter(
                    state.filters[position - 1],
                )))))
            }
            ("clear" | "delete" | "add", _) if !editable => Err(HostError::new(
                5,
                "This file dialog's filters cannot be changed",
            )),
            _ => Err(HostError::new(
                438,
                "Object doesn't support this property or method",
            )),
        }
    }

    pub(super) fn set_file_dialog_member(
        &mut self,
        object: ObjectHandle,
        name: &str,
        arguments: &[Value],
        value: Value,
    ) -> Result<(), HostError> {
        let kind = self.ranges.file_dialogs.kind;
        let Some(Part::Dialog) = decode(object) else {
            return Err(HostError::new(
                438,
                "Object doesn't support this property or method",
            ));
        };
        if !arguments.is_empty() {
            return Err(HostError::new(
                450,
                "Wrong number of arguments or invalid property assignment",
            ));
        }
        let state = self.ranges.file_dialogs.state()?;
        match name {
            "title" => {
                state.title =
                    Some(text(&value, "FileDialog.Title")?).filter(|title| !title.is_empty())
            }
            "buttonname" => {
                state.button =
                    Some(text(&value, "FileDialog.ButtonName")?).filter(|button| !button.is_empty())
            }
            "initialfilename" => state.initial = text(&value, "FileDialog.InitialFileName")?,
            "allowmultiselect" => {
                let multiple = boolean(&value, "FileDialog.AllowMultiSelect")?;
                if multiple
                    && matches!(
                        kind,
                        MSO_FILE_DIALOG_SAVE_AS | MSO_FILE_DIALOG_FOLDER_PICKER
                    )
                {
                    return Ok(());
                }
                state.multiple = multiple;
            }
            "filterindex" => {
                state.filter_index = value
                    .worksheet_number()
                    .ok_or_else(|| HostError::new(13, "Type mismatch"))?
                    .round_ties_even() as i32;
            }
            _ => {
                return Err(HostError::new(
                    438,
                    "Object doesn't support this property or method",
                ));
            }
        }
        Ok(())
    }

    fn show_application_file_dialog(&mut self, kind: i32) -> Result<Value, HostError> {
        let state = self.ranges.file_dialogs.state()?.clone();
        let (directory, suggested_name) = self.initial_location(&state.initial);
        let filter = usize::try_from(state.filter_index.saturating_sub(1))
            .ok()
            .filter(|index| *index < state.filters.len())
            .unwrap_or(0);
        let request = FileDialogRequest {
            kind: match kind {
                MSO_FILE_DIALOG_SAVE_AS => FileDialogKind::Save,
                MSO_FILE_DIALOG_FOLDER_PICKER => FileDialogKind::Folder,
                _ => FileDialogKind::Open,
            },
            title: state.title,
            button: state.button,
            multiple: state.multiple,
            directory,
            suggested_name: if kind == MSO_FILE_DIALOG_SAVE_AS {
                suggested_name
            } else {
                None
            },
            filters: state
                .filters
                .into_iter()
                .map(|id| self.ranges.file_dialogs.catalog[id].clone())
                .collect(),
            filter,
        };
        let chosen = self
            .show_file_dialog(request)?
            .filter(|paths| !paths.is_empty());
        let state = self.ranges.file_dialogs.state()?;
        state.selected = chosen
            .iter()
            .flatten()
            .map(|path| path_text(path))
            .collect();
        Ok(Value::Long(if chosen.is_some() { -1 } else { 0 }))
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn filters_parse_excel_filter_strings() {
        let filters =
            filter_list("Excel Files (*.xls*),*.xls*,Text (*.txt; *.csv),*.txt;*.csv,All,*.*")
                .unwrap();
        assert_eq!(filters.len(), 3);
        assert!(filters[0].extensions.contains(&"xlsx".to_string()));
        assert!(filters[0].extensions.contains(&"xlsm".to_string()));
        assert!(!filters[0].extensions.contains(&"csv".to_string()));
        assert_eq!(filters[1].extensions, ["txt", "csv"]);
        assert!(filters[2].extensions.is_empty());
        assert!(filter_list("Excel Files,*.xlsx,Orphan").is_err());
    }

    #[test]
    fn handles_round_trip() {
        for part in [
            Part::Dialog,
            Part::Filters,
            Part::Selected,
            Part::Filter(1),
            Part::Filter(MAX_FILTERS - 1),
        ] {
            assert_eq!(decode(handle(part)), Some(part));
        }
        assert_eq!(decode(ObjectHandle(u64::MAX)), None);
        assert_eq!(decode(ObjectHandle(u64::MAX - 21)), None);
    }
}
