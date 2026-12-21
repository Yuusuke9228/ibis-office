// SPDX-License-Identifier: AGPL-3.0-only

use std::{
    cell::RefCell,
    collections::BTreeMap,
    io::{Read as _, Write as _},
    path::{Path, PathBuf},
    rc::{Rc, Weak},
    sync::{
        Arc,
        atomic::{AtomicU64, Ordering},
    },
};

use ibis_doc_model::Document;
use ibis_vba::{Host, HostError, ObjectHandle, Value};

use super::{APPLICATION_OBJECT, WorksheetHost, XL_CREATOR_CODE, address_flag, excel_index};
use crate::vba_inspector::{WorkbookEvents, saved_workbook_events, trust};

pub(super) const COLLECTION: ObjectHandle = ObjectHandle(u64::MAX - 21);
const BASE: u64 = (1 << 47) + (1 << 32);
const MAX_ADDINS: usize = 32;
const MAX_FILE_BYTES: u64 = 32 * 1024 * 1024;

thread_local! {
    static ACTIVE: RefCell<Registry> = RefCell::new(Registry::restore());
}

struct Loaded {
    document: Document,
    events: WorkbookEvents,
    source: Arc<ibis_formats::Source>,
}

struct Addin {
    path: PathBuf,
    title: String,
    installed: bool,
    running: bool,
    loaded: Option<Box<Loaded>>,
}

#[derive(Default)]
struct Registry {
    entries: Vec<Addin>,
    active_calls: usize,
    read_error: bool,
    initialized: bool,
}

type SavedAddin = (PathBuf, String, bool);

fn registry_path() -> Option<PathBuf> {
    ibis_office_base::app_data::base()
        .map(|root| root.join("ibisOffice").join("workbook-addins-v1.json"))
}

impl Addin {
    fn name(&self) -> &str {
        self.path
            .file_name()
            .and_then(|name| name.to_str())
            .unwrap_or_default()
    }
}

impl Registry {
    fn restore() -> Self {
        if cfg!(test) {
            return Self::default();
        }
        let Some(path) = registry_path() else {
            return Self::default();
        };
        let loaded = (|| -> Result<Vec<SavedAddin>, std::io::Error> {
            let file = match std::fs::File::open(path) {
                Ok(file) => file,
                Err(error) if error.kind() == std::io::ErrorKind::NotFound => return Ok(Vec::new()),
                Err(error) => return Err(error),
            };
            let mut bytes = Vec::new();
            file.take(65_537).read_to_end(&mut bytes)?;
            if bytes.len() > 65_536 {
                return Err(std::io::Error::other(
                    "Workbook add-in registry is too large",
                ));
            }
            serde_json::from_slice(&bytes).map_err(std::io::Error::other)
        })();
        match loaded {
            Ok(entries) => Self {
                entries: entries
                    .into_iter()
                    .take(MAX_ADDINS)
                    .filter(|(path, _, _)| path.is_absolute())
                    .map(|(path, title, installed)| Addin {
                        path,
                        title,
                        installed,
                        running: false,
                        loaded: None,
                    })
                    .collect(),
                ..Self::default()
            },
            Err(error) => {
                log::warn!("Cannot read workbook add-in registry: {error}");
                Self {
                    read_error: true,
                    ..Self::default()
                }
            }
        }
    }

    fn persist(&self) -> Result<(), HostError> {
        if cfg!(test) {
            return Ok(());
        }
        let store_error = || HostError::new(75, "The workbook add-in registry could not be saved");
        if self.read_error {
            return Err(store_error());
        }
        let path = registry_path().ok_or_else(store_error)?;
        let parent = path.parent().ok_or_else(store_error)?;
        let entries: Vec<_> = self
            .entries
            .iter()
            .map(|entry| (entry.path.clone(), entry.title.clone(), entry.installed))
            .collect();
        let bytes = serde_json::to_vec(&entries).map_err(|_| store_error())?;
        if bytes.len() > 65_536 {
            return Err(store_error());
        }
        std::fs::create_dir_all(parent).map_err(|_| store_error())?;
        let mut file = tempfile::NamedTempFile::new_in(parent).map_err(|_| store_error())?;
        file.write_all(&bytes).map_err(|_| store_error())?;
        file.as_file().sync_all().map_err(|_| store_error())?;
        file.persist(&path).map_err(|_| store_error())?;
        Ok(())
    }

    fn register(&mut self, path: PathBuf, title: Option<String>) -> Result<usize, HostError> {
        let name = path
            .file_name()
            .and_then(|name| name.to_str())
            .ok_or_else(|| HostError::new(1004, "The add-in file name is unavailable"))?;
        if let Some(index) = self.entries.iter().position(|entry| entry.path == path) {
            return Ok(index);
        }
        if self
            .entries
            .iter()
            .any(|entry| entry.name().eq_ignore_ascii_case(name))
        {
            return Err(HostError::new(
                1004,
                "An add-in with this file name is already registered",
            ));
        }
        if self.entries.len() == MAX_ADDINS {
            return Err(HostError::new(28, "Too many registered workbook add-ins"));
        }
        let title = title.filter(|title| !title.is_empty()).unwrap_or_else(|| {
            path.file_stem()
                .and_then(|stem| stem.to_str())
                .unwrap_or(name)
                .to_owned()
        });
        let index = self.entries.len();
        self.entries.push(Addin {
            path,
            title,
            installed: false,
            running: false,
            loaded: None,
        });
        if let Err(error) = self.persist() {
            self.entries.pop();
            return Err(error);
        }
        Ok(index)
    }

    fn index(&self, value: &Value) -> Result<usize, HostError> {
        if let Value::Text(title) = value {
            return self
                .entries
                .iter()
                .position(|entry| entry.title.eq_ignore_ascii_case(title))
                .ok_or_else(|| HostError::new(9, "The add-in title was not found"));
        }
        let maximum = (self.entries.len() as u32).saturating_sub(1);
        let index = excel_index(value, maximum)? as usize;
        if index >= self.entries.len() {
            return Err(HostError::new(9, "The add-in index is out of range"));
        }
        Ok(index)
    }
}

fn handle(index: usize) -> Value {
    Value::Object(ObjectHandle(BASE + index as u64))
}

pub(super) fn index(object: ObjectHandle) -> Option<usize> {
    let index = object.0.checked_sub(BASE)?;
    (index < MAX_ADDINS as u64).then_some(index as usize)
}

fn invalid() -> HostError {
    HostError::new(91, "The workbook add-in is unavailable")
}

fn read(workbook: Option<&str>, name: &str) -> Result<(PathBuf, ibis_formats::Opened), HostError> {
    if !Path::new(name)
        .extension()
        .and_then(|extension| extension.to_str())
        .is_some_and(|extension| extension.eq_ignore_ascii_case("xlam"))
    {
        return Err(HostError::new(
            1004,
            "Expected a local Excel .xlam workbook add-in",
        ));
    }
    let (path, bytes) = super::workbook_input::read_sibling(workbook, name, MAX_FILE_BYTES)?;
    let opened =
        ibis_formats::open(bytes).map_err(|error| HostError::new(1004, error.to_string()))?;
    if !opened.source.workbook_is_add_in().unwrap_or(false) {
        return Err(HostError::new(
            1004,
            "The Excel package is not a workbook add-in",
        ));
    }
    Ok((path, opened))
}

fn title(opened: &ibis_formats::Opened) -> Option<String> {
    opened
        .presentation
        .workbook
        .as_ref()
        .and_then(|book| book.properties.title.clone())
}

fn load_project(
    path: &Path,
    opened: ibis_formats::Opened,
    events_enabled: bool,
    approved: impl FnOnce(&Path, &ibis_formats::Source) -> bool,
) -> Result<Box<Loaded>, HostError> {
    if !approved(path, &opened.source) {
        return Err(HostError::new(
            70,
            "The saved workbook add-in has not been trusted",
        ));
    }
    let mut document = Document::new(opened.presentation);
    document.set_file(path.to_str().map(str::to_owned));
    let source = Arc::new(opened.source);
    let mut events =
        saved_workbook_events(&source).map_err(|message| HostError::new(1004, message))?;
    let worksheet = document
        .presentation()
        .slides
        .first()
        .ok_or_else(invalid)?
        .id;
    events.set_addin_execution(Arc::clone(&source), events_enabled);
    events
        .run_open(&mut document, worksheet)
        .map_err(|error| HostError::new(1004, error.to_string()))?;
    Ok(Box::new(Loaded {
        document,
        events,
        source,
    }))
}

fn with_entry<T>(
    index: usize,
    operation: impl FnOnce(
        &Path,
        bool,
        &mut Option<Box<Loaded>>,
    ) -> Result<(Option<bool>, T), HostError>,
) -> Result<T, HostError> {
    let (path, installed, mut loaded) = ACTIVE.with(|global| {
        let mut registry = global.borrow_mut();
        if registry.active_calls >= 16 {
            return Err(HostError::new(28, "The workbook add-in call stack is full"));
        }
        let entry = registry.entries.get_mut(index).ok_or_else(invalid)?;
        if entry.running {
            return Err(HostError::new(
                28,
                "A workbook add-in cannot reenter its active project",
            ));
        }
        entry.running = true;
        let state = (entry.path.clone(), entry.installed, entry.loaded.take());
        registry.active_calls += 1;
        Ok(state)
    })?;
    let result = operation(&path, installed, &mut loaded);
    let saved = ACTIVE.with(|global| {
        let mut registry = global.borrow_mut();
        registry.active_calls -= 1;
        let entry = &mut registry.entries[index];
        entry.running = false;
        entry.loaded = loaded;
        if let Ok((Some(installed), _)) = &result {
            let previous = std::mem::replace(&mut entry.installed, *installed);
            if let Err(error) = registry.persist() {
                registry.entries[index].installed = previous;
                return Err(error);
            }
        }
        Ok(())
    });
    saved?;
    result.map(|(_, value)| value)
}

pub(super) fn split_macro(specification: &str) -> Option<(String, &str)> {
    let (workbook, procedure) = specification.rsplit_once('!')?;
    let workbook = workbook.trim();
    let workbook = match workbook
        .strip_prefix('\'')
        .and_then(|name| name.strip_suffix('\''))
    {
        Some(quoted) => quoted.replace("''", "'"),
        None => workbook.to_owned(),
    };
    let workbook = workbook
        .strip_prefix('[')
        .and_then(|name| name.strip_suffix(']'))
        .unwrap_or(&workbook);
    let procedure = procedure.trim();
    if workbook.is_empty() || procedure.is_empty() || procedure.len() > 512 {
        return None;
    }
    Some((workbook.to_owned(), procedure))
}

fn portable_value(value: &Value, depth: u8) -> bool {
    match value {
        Value::Object(_) | Value::Instance(_) | Value::Record(_) => false,
        Value::Array(array) => {
            depth > 0
                && array.indices().all(|index| {
                    array
                        .value_at(&index)
                        .is_some_and(|value| portable_value(&value, depth - 1))
                })
        }
        _ => true,
    }
}

// A handle is usable only while the active caller owns its registry. A different
// caller must never resolve a saved handle to a cell in the wrong workbook.
const CALLER_OBJECT_PREFIX: u64 = 0x7ffd_u64 << 48;
static NEXT_CALLER_OBJECT: AtomicU64 = AtomicU64::new(1);

pub(super) fn is_caller_object(object: ObjectHandle) -> bool {
    object.0 >> 48 == CALLER_OBJECT_PREFIX >> 48
}

pub(super) fn caller_closed() -> HostError {
    HostError::new(91, "The caller workbook object is no longer available")
}

pub(super) fn uses_caller(name: &str) -> bool {
    matches!(
        name,
        "activeworkbook"
            | "activesheet"
            | "range"
            | "cells"
            | "rows"
            | "columns"
            | "selection"
            | "activecell"
            | "worksheets"
            | "sheets"
            | "names"
    )
}

pub(crate) struct CallerContext<'a> {
    pub(crate) host: &'a mut dyn Host,
    pub(crate) lifetime: Rc<()>,
}

#[derive(Default)]
struct CallerObjects {
    to_caller: BTreeMap<u64, ObjectHandle>,
    from_caller: BTreeMap<u64, ObjectHandle>,
}

#[derive(Default)]
pub(super) struct CallerRegistry(Vec<(Weak<()>, Rc<RefCell<CallerObjects>>)>);

impl CallerRegistry {
    pub(super) fn bind<'a>(
        &mut self,
        lifetime: &Rc<()>,
        host: &'a mut dyn Host,
    ) -> Result<Caller<'a>, HostError> {
        let caller = Rc::downgrade(lifetime);
        self.0.retain(|(identity, _)| identity.strong_count() != 0);
        let objects = if let Some((_, objects)) =
            self.0.iter().find(|(identity, _)| identity.ptr_eq(&caller))
        {
            Rc::clone(objects)
        } else {
            if self.0.len() >= 32 {
                return Err(HostError::new(28, "Too many workbooks using this add-in"));
            }
            let objects = Rc::new(RefCell::new(CallerObjects::default()));
            self.0.push((caller, Rc::clone(&objects)));
            objects
        };
        Ok(Caller { host, objects })
    }
}

pub(super) struct Caller<'a> {
    pub(super) host: &'a mut dyn Host,
    objects: Rc<RefCell<CallerObjects>>,
}

impl Caller<'_> {
    pub(super) fn target(&self, object: ObjectHandle) -> Option<ObjectHandle> {
        self.objects.borrow().to_caller.get(&object.0).copied()
    }

    fn wrap(&mut self, value: Value) -> Result<Value, HostError> {
        match value {
            Value::Object(object) if object == APPLICATION_OBJECT => Ok(value),
            Value::Object(object) => {
                let mut objects = self.objects.borrow_mut();
                if let Some(proxy) = objects.from_caller.get(&object.0) {
                    return Ok(Value::Object(*proxy));
                }
                if objects.to_caller.len() >= 16_384 {
                    return Err(HostError::new(28, "Too many caller workbook objects"));
                }
                let id = NEXT_CALLER_OBJECT.fetch_add(1, Ordering::Relaxed);
                if id >= (1 << 48) {
                    return Err(HostError::new(
                        28,
                        "Caller workbook object identifiers exhausted",
                    ));
                }
                let proxy = ObjectHandle(CALLER_OBJECT_PREFIX | id);
                objects.to_caller.insert(proxy.0, object);
                objects.from_caller.insert(object.0, proxy);
                Ok(Value::Object(proxy))
            }
            value if portable_value(&value, 8) => Ok(value),
            _ => Err(HostError::new(
                13,
                "Unsupported value from the caller workbook",
            )),
        }
    }

    fn unwrap(&self, value: Value) -> Result<Value, HostError> {
        match value {
            Value::Object(object) if object == APPLICATION_OBJECT => Ok(value),
            Value::Object(object) if is_caller_object(object) => self
                .target(object)
                .map(Value::Object)
                .ok_or_else(caller_closed),
            value if portable_value(&value, 8) => Ok(value),
            _ => Err(HostError::new(
                13,
                "The value belongs to the add-in workbook",
            )),
        }
    }

    fn arguments(&self, values: &[Value]) -> Result<Vec<Value>, HostError> {
        values
            .iter()
            .cloned()
            .map(|value| self.unwrap(value))
            .collect()
    }

    pub(super) fn global(
        &mut self,
        name: &str,
        args: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let args = self.arguments(args)?;
        self.host
            .global(name, &args)?
            .map(|value| self.wrap(value))
            .transpose()
    }

    pub(super) fn member(
        &mut self,
        object: ObjectHandle,
        name: &str,
        args: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let target = self.target(object).ok_or_else(caller_closed)?;
        let args = self.arguments(args)?;
        if name == "runautomacros" && self.host.object_type(target) == Some("Workbook") {
            // This member needs to enter the caller's VBA interpreter, which is
            // suspended while Application.Run is executing the add-in.
            return Err(HostError::new(
                1004,
                "Cannot dispatch a caller legacy macro from an add-in",
            ));
        }
        self.host
            .member(target, name, &args)?
            .map(|value| self.wrap(value))
            .transpose()
    }

    pub(super) fn default_member(
        &mut self,
        object: ObjectHandle,
        args: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let target = self.target(object).ok_or_else(caller_closed)?;
        let args = self.arguments(args)?;
        self.host
            .default_member(target, &args)?
            .map(|value| self.wrap(value))
            .transpose()
    }

    pub(super) fn set_default_member(
        &mut self,
        object: ObjectHandle,
        args: &[Value],
        value: Value,
    ) -> Result<(), HostError> {
        let target = self.target(object).ok_or_else(caller_closed)?;
        let args = self.arguments(args)?;
        let value = self.unwrap(value)?;
        self.host.set_default_member(target, &args, value)
    }

    pub(super) fn collection_items(
        &mut self,
        object: ObjectHandle,
    ) -> Result<Option<Vec<Value>>, HostError> {
        let target = self.target(object).ok_or_else(caller_closed)?;
        self.wrap_collection(target)
    }

    pub(super) fn enumerate_workbooks(&mut self) -> Result<Option<Vec<Value>>, HostError> {
        self.wrap_collection(super::WORKBOOKS_OBJECT)
    }

    fn wrap_collection(&mut self, target: ObjectHandle) -> Result<Option<Vec<Value>>, HostError> {
        self.host
            .collection_items(target)?
            .map(|items| items.into_iter().map(|value| self.wrap(value)).collect())
            .transpose()
    }

    pub(super) fn set_member(
        &mut self,
        object: ObjectHandle,
        name: &str,
        args: &[Value],
        value: Value,
    ) -> Result<(), HostError> {
        let target = self.target(object).ok_or_else(caller_closed)?;
        let args = self.arguments(args)?;
        let value = self.unwrap(value)?;
        self.host.set_member(target, name, &args, value)
    }
}

pub(crate) fn registered() -> Vec<(usize, String, bool)> {
    ACTIVE.with(|global| {
        global
            .borrow()
            .entries
            .iter()
            .enumerate()
            .map(|(index, entry)| (index, entry.title.clone(), entry.installed))
            .collect()
    })
}

pub(crate) fn register_selected(path: &Path) -> Result<usize, HostError> {
    let name = path.to_str().ok_or_else(invalid)?;
    let (path, package) = read(Some(name), name)?;
    ACTIVE.with(|global| global.borrow_mut().register(path, title(&package)))
}

pub(crate) fn saved_approval(
    index: usize,
) -> Result<Option<(PathBuf, ibis_formats::Source)>, HostError> {
    let path = ACTIVE
        .with(|global| {
            global
                .borrow()
                .entries
                .get(index)
                .map(|entry| entry.path.clone())
        })
        .ok_or_else(invalid)?;
    let name = path.to_str().ok_or_else(invalid)?;
    let (_, package) = read(Some(name), name)?;
    Ok((!trust::recognizes(&path, &package.source)).then_some((path, package.source)))
}

fn open_addin(
    path: &Path,
    events_enabled: bool,
    approved: impl FnOnce(&Path, &ibis_formats::Source) -> bool,
) -> Result<Box<Loaded>, HostError> {
    let name = path.to_str().ok_or_else(invalid)?;
    let (_, package) = read(Some(name), name)?;
    load_project(path, package, events_enabled, approved)
}

#[cfg(not(target_family = "wasm"))]
pub(crate) fn initialize_installed_addins() {
    initialize_installed(trust::recognizes);
}

fn initialize_installed(approved: impl Fn(&Path, &ibis_formats::Source) -> bool) {
    let entries = ACTIVE.with(|global| {
        let mut registry = global.borrow_mut();
        if std::mem::replace(&mut registry.initialized, true) {
            return Vec::new();
        }
        registry
            .entries
            .iter()
            .enumerate()
            .filter(|(_, entry)| entry.installed && entry.loaded.is_none() && !entry.running)
            .map(|(index, _)| index)
            .collect()
    });
    for index in entries {
        if let Err(error) = with_entry(index, |path, installed, loaded| {
            if installed && loaded.is_none() {
                *loaded = Some(open_addin(path, true, &approved)?);
            }
            Ok((None, ()))
        }) {
            log::warn!(
                "Workbook add-in startup failed ({}): {}",
                error.number,
                error.message
            );
        }
    }
}

pub(crate) fn set_installed(
    index: usize,
    install: bool,
    events_enabled: bool,
) -> Result<(), HostError> {
    with_entry(index, |path, installed, loaded| {
        if install == installed {
            return Ok((None, ()));
        }
        if install
            && loaded
                .as_ref()
                .is_some_and(|addin| !trust::recognizes(path, &addin.source))
        {
            *loaded = None;
        }
        if install && loaded.is_none() {
            *loaded = Some(open_addin(path, events_enabled, trust::recognizes)?);
        }
        if let Some(addin) = loaded
            .as_mut()
            .filter(|addin| trust::recognizes(path, &addin.source))
        {
            addin
                .events
                .addin_event(&mut addin.document, install, events_enabled)
                .map_err(|error| HostError::new(1004, error))?;
        }
        Ok((Some(install), ()))
    })
}

impl WorksheetHost<'_> {
    pub(super) fn addin_collection(&self, arguments: &[Value]) -> Result<Option<Value>, HostError> {
        match arguments {
            [] => Ok(Some(Value::Object(COLLECTION))),
            [Value::Missing] => Err(HostError::new(449, "AddIns.Item requires Index")),
            [index] => ACTIVE.with(|global| {
                global
                    .borrow()
                    .index(index)
                    .map(|index| Some(handle(index)))
            }),
            _ => Err(HostError::new(450, "AddIns takes one index")),
        }
    }

    pub(super) fn enumerate_addins(&self) -> Vec<Value> {
        ACTIVE.with(|global| (0..global.borrow().entries.len()).map(handle).collect())
    }

    pub(super) fn addin_member(
        &mut self,
        object: ObjectHandle,
        name: &str,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if object == COLLECTION {
            return match (name, arguments) {
                ("item", [] | [Value::Missing]) => {
                    Err(HostError::new(449, "AddIns.Item requires Index"))
                }
                ("item", arguments) => self.addin_collection(arguments),
                ("add", [] | [Value::Missing]) => {
                    Err(HostError::new(449, "AddIns.Add requires FileName"))
                }
                ("add", [Value::Text(name)] | [Value::Text(name), _]) => {
                    if self.debugger.is_some() {
                        return Err(HostError::new(
                            70,
                            "Add-in registration is unavailable in the debugger copy",
                        ));
                    }
                    let (path, opened) = read(self.book_path.as_deref(), name)?;
                    ACTIVE.with(|global| {
                        global
                            .borrow_mut()
                            .register(path, title(&opened))
                            .map(|index| Some(handle(index)))
                    })
                }
                ("add", [_] | [_, _]) => {
                    Err(HostError::new(13, "AddIns.Add requires a file name string"))
                }
                ("add", _) => Err(HostError::new(
                    450,
                    "AddIns.Add takes FileName and CopyFile",
                )),
                ("count", []) => Ok(Some(Value::Long(
                    ACTIVE.with(|global| global.borrow().entries.len() as i32),
                ))),
                ("application" | "parent", []) => Ok(Some(Value::Object(APPLICATION_OBJECT))),
                ("creator", []) => Ok(Some(Value::Long(XL_CREATOR_CODE))),
                _ => Ok(None),
            };
        }
        let Some(index) = index(object) else {
            return Ok(None);
        };
        if !arguments.is_empty() {
            return Err(HostError::new(
                450,
                "Workbook add-in properties take no arguments",
            ));
        }
        ACTIVE.with(|global| {
            let registry = global.borrow();
            let entry = registry.entries.get(index).ok_or_else(invalid)?;
            Ok(Some(match name {
                "application" | "parent" => Value::Object(APPLICATION_OBJECT),
                "creator" => Value::Long(XL_CREATOR_CODE),
                "name" => Value::Text(entry.name().into()),
                "title" => Value::Text(entry.title.clone()),
                "path" => Value::Text(
                    entry
                        .path
                        .parent()
                        .map_or_else(String::new, |path| path.to_string_lossy().into_owned()),
                ),
                "fullname" => Value::Text(entry.path.to_string_lossy().into_owned()),
                "installed" => Value::Boolean(entry.installed),
                "isopen" => Value::Boolean(
                    entry.running
                        || entry
                            .loaded
                            .as_ref()
                            .is_some_and(|addin| trust::recognizes(&entry.path, &addin.source)),
                ),
                _ => return Ok(None),
            }))
        })
    }

    pub(super) fn set_addin_member(
        &mut self,
        index: usize,
        name: &str,
        arguments: &[Value],
        value: Value,
    ) -> Result<(), HostError> {
        if name != "installed" {
            return Err(HostError::new(
                438,
                "The workbook add-in property is read-only",
            ));
        }
        if !arguments.is_empty() {
            return Err(HostError::new(450, "Installed takes no arguments"));
        }
        if self.debugger.is_some() {
            return Err(HostError::new(
                70,
                "The debugger copy cannot install workbook add-ins",
            ));
        }
        let install = address_flag(Some(&value), false)?;
        set_installed(index, install, *self.events_enabled)
    }

    pub(super) fn invoke_unqualified_addin(
        &mut self,
        qualifier: Option<&str>,
        procedure: &str,
        values: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let candidate = ACTIVE.with(|global| {
            let registry = global.borrow();
            let mut candidate = None;
            for entry in registry
                .entries
                .iter()
                .filter(|entry| entry.installed && !entry.running)
            {
                let Some(addin) = &entry.loaded else {
                    continue;
                };
                if !trust::recognizes(&entry.path, &addin.source)
                    || !addin
                        .events
                        .find_addin_entry(qualifier, procedure)
                        .map_err(|error| HostError::new(1004, error))?
                {
                    continue;
                }
                if candidate.is_some() {
                    return Err(HostError::new(
                        1004,
                        "Multiple workbook add-ins expose the same macro",
                    ));
                }
                candidate = Some(entry.name().to_owned());
            }
            Ok(candidate)
        })?;
        if let Some(book) = candidate {
            let qualified = qualifier.map_or_else(
                || procedure.to_owned(),
                |module| format!("{module}.{procedure}"),
            );
            self.invoke_addin(&book, &qualified, values)
        } else {
            Ok(None)
        }
    }

    pub(super) fn invoke_addin(
        &mut self,
        workbook: &str,
        procedure: &str,
        values: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if self.debugger.is_some() {
            return Err(HostError::new(
                70,
                "The debugger copy cannot run installed workbook add-ins",
            ));
        }
        if values.iter().any(|value| !portable_value(value, 8)) {
            return Err(HostError::new(
                13,
                "This add-in call requires scalar or array values",
            ));
        }
        let index = ACTIVE
            .with(|global| {
                global
                    .borrow()
                    .entries
                    .iter()
                    .position(|entry| entry.name().eq_ignore_ascii_case(workbook))
            })
            .ok_or_else(|| HostError::new(1004, "The named workbook add-in is not registered"))?;
        let events_enabled = *self.events_enabled;
        let lifetime = Rc::clone(&self.ranges.addin_caller_lifetime);
        let (value, output) = with_entry(index, |path, installed, loaded| {
            if installed && loaded.is_none() {
                *loaded = Some(open_addin(path, events_enabled, trust::recognizes)?);
            }
            let addin = loaded.as_mut().filter(|_| installed).ok_or_else(|| {
                HostError::new(1004, "The named workbook add-in is not installed")
            })?;
            if !trust::recognizes(path, &addin.source) {
                return Err(HostError::new(
                    70,
                    "The workbook add-in approval was revoked",
                ));
            }
            addin
                .events
                .set_addin_execution(Arc::clone(&addin.source), events_enabled);
            let result = addin
                .events
                .call_addin_entry_with_caller(
                    &mut addin.document,
                    procedure,
                    values.to_vec(),
                    false,
                    Some(CallerContext {
                        host: self,
                        lifetime,
                    }),
                )
                .map_err(|error| match error {
                    super::WorkbookMacroError::Runtime(error) => {
                        HostError::new(u16::try_from(error.number).unwrap_or(1004), error.message)
                    }
                    error => HostError::new(1004, error.to_string()),
                })?
                .ok_or_else(|| {
                    HostError::new(1004, "The public workbook add-in macro was not found")
                })?;
            if !portable_value(&result.value, 8) {
                return Err(HostError::new(
                    13,
                    "The returned add-in object cannot cross workbook hosts",
                ));
            }
            Ok((None, (result.value, result.immediate_output)))
        })?;
        for line in &output {
            super::append_event_line(&mut self.ranges.event_output, line);
        }
        Ok(Some(value))
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use ibis_formats::{Kind, blank, blank_file, open};

    fn scratch_addin(path: &Path) {
        let source = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        crate::vba_inspector::save_new_project_copy(
            &source.source,
            &source.presentation,
            r#"
Private total As Long
Public Sub Auto_Open()
    total = 10
End Sub
Public Sub Auto_Add()
    total = total + 100
End Sub
Public Sub Auto_Remove()
    total = total - 100
End Sub
Public Function Increment(ByVal amount As Long) As Long
    total = total + amount
    Increment = total
End Function
Private Function PrivateOnly() As Long
    PrivateOnly = 99
End Function
Public Function UpdateCaller() As String
    Static previous As Range
    If Not previous Is Nothing Then
        On Error Resume Next
        previous.Value2 = previous.Value2 + 10
        Debug.Print Err.Number
        On Error GoTo 0
    End If
    Dim target As Range
    Set target = ActiveWorkbook.ActiveSheet.Range(Cell1:="A1")
    target.Value2 = target.Value2 + 1
    Set previous = target
    If Workbooks.Count <> 1 Then Err.Raise 5
    If Not Workbooks.Item(1) Is ActiveWorkbook Then Err.Raise 5
    If Not Workbooks.Item(ThisWorkbook.Name) Is ThisWorkbook Then Err.Raise 5
    Dim book As Workbook, visited As Long
    For Each book In Workbooks
        If Not book Is ActiveWorkbook Then Err.Raise 5
        visited = visited + 1
    Next
    If visited <> 1 Then Err.Raise 5
    UpdateCaller = ThisWorkbook.Name & "|" & target.Parent.Parent.Name
End Function
Public Function WorkbookIdentity() As String
    WorkbookIdentity = ThisWorkbook.Name
End Function
"#,
            path,
        )
        .unwrap();
    }

    #[test]
    fn vba_addins_add_registers_xlam_but_does_not_approve_macros() {
        let directory = tempfile::tempdir().unwrap();
        let workbook = directory.path().join("Caller.xlsm");
        let addin = directory.path().join("Inventory tools.xlam");
        scratch_addin(&addin);
        let mut document = Document::new(blank(Kind::Workbook));
        document.set_file(Some(workbook.to_str().unwrap().into()));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub Probe()
    Dim item As Excel.AddIn
    Set item = Application.AddIns.Add(FileName:="Inventory tools.xlam", CopyFile:=False)
    Debug.Print AddIns.Count, item.Name, item.Title, item.IsOpen
    Debug.Print AddIns.Item(Index:="Inventory tools") Is item, item.Installed
    On Error Resume Next
    item.Installed = True
    Debug.Print Err.Number, item.Installed
    Err.Clear
    Debug.Print Application.Run("'Inventory tools.xlam'!Increment", 4)
    Debug.Print Err.Number
End Sub
"#;
        let outcome =
            super::super::run_workbook_macro(&mut document, sheet, source, "Probe", &[]).unwrap();
        assert_eq!(
            outcome.immediate_output,
            [
                "1\tInventory tools.xlam\tInventory tools\tFalse",
                "True\tFalse",
                "70\tFalse",
                "1004",
            ]
        );
    }

    #[test]
    fn vba_previously_installed_addins_start_once_and_require_the_current_saved_approval() {
        let directory = tempfile::tempdir().unwrap();
        let trusted = directory.path().join("Trusted.xlam");
        let untrusted = directory.path().join("Untrusted.xlam");
        scratch_addin(&trusted);
        scratch_addin(&untrusted);
        ACTIVE.with(|global| {
            *global.borrow_mut() = Registry {
                entries: [trusted.clone(), untrusted]
                    .into_iter()
                    .map(|path| Addin {
                        title: path.file_stem().unwrap().to_string_lossy().into_owned(),
                        path,
                        installed: true,
                        running: false,
                        loaded: None,
                    })
                    .collect(),
                ..Registry::default()
            };
        });
        initialize_installed(|path, _| path == trusted);
        initialize_installed(|_, _| panic!("The add-ins were already initialized"));
        ACTIVE.with(|global| {
            let mut registry = global.borrow_mut();
            assert!(registry.entries[1].loaded.is_none());
            let addin = registry.entries[0].loaded.as_mut().unwrap();
            let result = addin
                .events
                .call_addin_entry(
                    &mut addin.document,
                    "Increment",
                    vec![Value::Long(1)],
                    false,
                )
                .unwrap()
                .unwrap();
            assert_eq!(result.value, Value::Long(11));
        });
    }

    #[test]
    fn vba_workbook_addin_preserves_caller_range_identity_only_for_that_workbook() {
        const SHEET: ObjectHandle = ObjectHandle(101);
        const RANGE: ObjectHandle = ObjectHandle(102);

        struct CallerGrid {
            value: i16,
        }

        impl Host for CallerGrid {
            fn global(
                &mut self,
                name: &str,
                arguments: &[Value],
            ) -> Result<Option<Value>, HostError> {
                Ok(match (name, arguments) {
                    ("activeworkbook", []) | ("workbooks", [Value::Integer(1)]) => {
                        Some(Value::Object(super::super::WORKBOOK_OBJECT))
                    }
                    _ => None,
                })
            }

            fn collection_items(
                &mut self,
                object: ObjectHandle,
            ) -> Result<Option<Vec<Value>>, HostError> {
                Ok((object == super::super::WORKBOOKS_OBJECT)
                    .then(|| vec![Value::Object(super::super::WORKBOOK_OBJECT)]))
            }

            fn object_type(&self, object: ObjectHandle) -> Option<&'static str> {
                match object {
                    super::super::WORKBOOK_OBJECT => Some("Workbook"),
                    SHEET => Some("Worksheet"),
                    RANGE => Some("Range"),
                    _ => None,
                }
            }

            fn member_parameters(
                &self,
                object: ObjectHandle,
                name: &str,
            ) -> &'static [&'static str] {
                if object == SHEET && name == "range" {
                    &["cell1", "cell2"]
                } else {
                    &[]
                }
            }

            fn member(
                &mut self,
                object: ObjectHandle,
                name: &str,
                arguments: &[Value],
            ) -> Result<Option<Value>, HostError> {
                Ok(Some(match (object, name) {
                    (super::super::WORKBOOKS_OBJECT, "count") => Value::Long(1),
                    (super::super::WORKBOOK_OBJECT, "name") => Value::Text("Caller.xlsm".into()),
                    (super::super::WORKBOOK_OBJECT, "activesheet") | (RANGE, "parent") => {
                        Value::Object(SHEET)
                    }
                    (SHEET, "parent") => Value::Object(super::super::WORKBOOK_OBJECT),
                    (SHEET, "range") if arguments.first() == Some(&Value::Text("A1".into())) => {
                        Value::Object(RANGE)
                    }
                    (RANGE, "value2") => Value::Integer(self.value),
                    _ => return Ok(None),
                }))
            }

            fn set_member(
                &mut self,
                object: ObjectHandle,
                name: &str,
                arguments: &[Value],
                value: Value,
            ) -> Result<(), HostError> {
                if let (RANGE, "value2", [], Value::Integer(value)) =
                    (object, name, arguments, value)
                {
                    self.value = value;
                    Ok(())
                } else {
                    Err(HostError::new(438, "Unexpected caller property"))
                }
            }
        }

        let directory = tempfile::tempdir().unwrap();
        let path = directory.path().join("Inventory.xlam");
        scratch_addin(&path);
        let package = open(std::fs::read(&path).unwrap()).unwrap();
        let mut addin = load_project(&path, package, true, |_, _| true).unwrap();
        let mut caller = CallerGrid { value: 3 };
        let lifetime = Rc::new(());
        for (expected, message) in [(4, Vec::<String>::new()), (15, vec!["0".to_owned()])] {
            let result = addin
                .events
                .call_addin_entry_with_caller(
                    &mut addin.document,
                    "UpdateCaller",
                    Vec::new(),
                    false,
                    Some(CallerContext {
                        host: &mut caller,
                        lifetime: Rc::clone(&lifetime),
                    }),
                )
                .unwrap()
                .unwrap();
            assert_eq!(caller.value, expected);
            assert_eq!(
                result.value,
                Value::Text("Inventory.xlam|Caller.xlsm".into())
            );
            assert_eq!(result.immediate_output, message);
        }
        drop(lifetime);
        let mut other = CallerGrid { value: 8 };
        let result = addin
            .events
            .call_addin_entry_with_caller(
                &mut addin.document,
                "UpdateCaller",
                Vec::new(),
                false,
                Some(CallerContext {
                    host: &mut other,
                    lifetime: Rc::new(()),
                }),
            )
            .unwrap()
            .unwrap();
        assert_eq!(result.immediate_output, ["91"]);
        assert_eq!(other.value, 9);
        assert_eq!(caller.value, 15);
    }

    #[test]
    fn vba_approved_workbook_addin_keeps_its_state_and_private_members_out_of_dispatch() {
        let directory = tempfile::tempdir().unwrap();
        let path = directory.path().join("Inventory tools.xlam");
        scratch_addin(&path);
        let read = || open(std::fs::read(&path).unwrap()).unwrap();
        let unapproved = load_project(&path, read(), true, |_, _| false)
            .err()
            .unwrap();
        assert_eq!(unapproved.number, 70);
        let mut addin = load_project(&path, read(), true, |actual, _| actual == path).unwrap();
        addin
            .events
            .addin_event(&mut addin.document, true, true)
            .unwrap();
        let result = addin
            .events
            .call_addin_entry(
                &mut addin.document,
                "Increment",
                vec![Value::Long(4)],
                false,
            )
            .unwrap()
            .unwrap();
        assert_eq!(result.value, Value::Long(114));
        let identity = addin
            .events
            .call_addin_entry(&mut addin.document, "WorkbookIdentity", Vec::new(), false)
            .unwrap()
            .unwrap();
        assert_eq!(identity.value, Value::Text("Inventory tools.xlam".into()));
        assert!(
            addin
                .events
                .call_addin_entry(&mut addin.document, "PrivateOnly", Vec::new(), false)
                .unwrap()
                .is_none()
        );
        addin
            .events
            .addin_event(&mut addin.document, false, true)
            .unwrap();
        let result = addin
            .events
            .call_addin_entry(
                &mut addin.document,
                "Increment",
                vec![Value::Long(1)],
                false,
            )
            .unwrap()
            .unwrap();
        assert_eq!(result.value, Value::Long(15));
    }
}
